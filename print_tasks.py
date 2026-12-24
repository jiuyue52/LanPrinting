"""Short-lived receipts for photo jobs submitted to the Windows spooler."""

import secrets
import threading
import time

import win32print


def read_queue(printer):
    """An inaccessible queue is different from an empty one."""
    handle = win32print.OpenPrinter(printer)
    try:
        return [
            dict(job_id=job['JobId'], printer=printer, document=job.get('pDocument') or '',
                 user=job.get('pUserName') or '', status=job['Status'],
                 pages=job.get('PagesPrinted') or 0, size=job.get('Size'))
            for job in win32print.EnumJobs(handle, 0, -1, 1)
        ]
    finally:
        win32print.ClosePrinter(handle)


def describe(status):
    # JOB_INFO_1.Status is a bitmask. COMPLETE means sent, not printed.
    for flag, text in (
        (0x100, '任务已删除'), (0x04, '任务正在删除'), (0x40, '打印机缺纸'),
        (0x20, '打印机离线'), (0x400, '需要人工处理'), (0x200, '队列受阻'),
        (0x02, '打印机报错'), (0x01, '已暂停'), (0x80, '驱动报告已打印'),
        (0x1000, '已发送至打印机'), (0x10, '正在打印'), (0x08, '正在缓冲'),
        (0x800, '正在重新启动'),
    ):
        if status & flag:
            return text
    return '排队中' if not status else '等待驱动更新'


class PrintTasks:
    """Poll only printers with active jobs, independently of mobile browser sleep."""

    def __init__(self):
        self._tasks = {}
        self._lock = threading.Lock()
        self._running = False

    def add(self, printer, document, job_id):
        receipt = dict(token=secrets.token_urlsafe(16), printer=printer, document=document,
                       job_id=job_id, description='已提交至 Windows', done=False)
        with self._lock:
            self._tasks[receipt['token']] = dict(receipt, expires=time.monotonic() + 900,
                                                 missing=0)
            if not self._running:
                threading.Thread(target=self._watch, daemon=True).start()
                self._running = True
        return receipt

    def get(self, tokens):
        with self._lock:
            return [{k: v for k, v in self._tasks[t].items() if k not in ('expires', 'missing')}
                    for t in tokens if t in self._tasks]

    def _watch(self):
        while True:
            with self._lock:
                now = time.monotonic()
                self._tasks = {t: job for t, job in self._tasks.items() if job['expires'] > now}
                if not self._tasks:
                    self._running = False
                    return
                groups = {}
                for token, task in self._tasks.items():
                    if not task['done']:
                        groups.setdefault(task['printer'], []).append(token)
            for printer, tokens in groups.items():
                self._refresh(printer, tokens)
            time.sleep(1 if groups else 5)

    def _refresh(self, printer, tokens):
        try:
            jobs = {job['job_id']: job for job in read_queue(printer)}
        except Exception:
            jobs = None
        with self._lock:
            for token in tokens:
                task = self._tasks[token]
                if jobs is None:
                    task.update(description='暂时无法读取队列，正在重试', missing=0)
                    continue
                job = jobs.get(task['job_id'])
                if not job or (job['document'] and job['document'] != task['document']):
                    # Short jobs can leave before the first poll. Never infer success.
                    task['missing'] += 1
                    if task['missing'] >= 2:
                        task.update(description='已离开 Windows 队列，请确认出纸或是否已取消',
                                    done=True)
                    continue
                text = describe(job['status'])
                task.update(description=text, missing=0,
                            done=text in ('任务已删除', '驱动报告已打印'))
                if job['status'] & 0x10:
                    task['started'] = True
