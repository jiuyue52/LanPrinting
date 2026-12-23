# 内网打印及扫描服务（增强版）

一个运行在 Windows 上的局域网打印 / 扫描 Web 服务，浏览器访问即可打印文件、操作扫描仪。本项目基于 [a937750307/lan-printing](https://github.com/a937750307/lan-printing) 的 `2.6` 分支进行功能增强。

> 上游仓库：`https://github.com/YXuuan/lan-printing_fork`

## 功能

1. **可定义的扫描选项**
   - 扫描页提供单/双面、扫描格式（JPEG/PNG）、扫描方案、DPI（100/150/200/300）、JPEG 品质（60/75/85/95）、批次名称输入。
   - WIA 双面真机适配：写入 `Document Handling Select(3088)=FEEDER|DUPLEX`，不改写 `Pages(3096)`，自动识别 ADF 送纸器。

2. **批次命名与管理**
   - 文件名格式：默认 `scan_YYYYMMDD_001.jpg`；输入批次名（如"合同"）则为 `合同_001.jpg`、`合同_002.jpg`……
   - 「扫描文件管理」按批次成组，每组可独立全选并下载 ZIP；历史文件按文件名日期归组。

3. **扫描结果保持原始方向**
   - 不做自动转正、不做倾斜矫正。扫描出来的页面方向即原始方向，由摆放方式决定。

4. **自动裁剪灰底，校正为 A4**
   - 动态识别白色纸张主体进行裁剪，干净去除扫描灰底背景；按原始宽高比输出固定 A4 分辨率，等比缩放不拉伸；自动剔除空白页。

5. **异步逐页扫描（实时进度、连续进纸）**
   - 点击后立即返回，后台逐页采集；WIA 一张接一张连续进纸，后处理在独立线程池并行执行。
   - 进度与结果全部在「开始扫描」按钮上显示：点击后禁用并显示进度，完成显示"扫描完成，共扫描 X 张"，失败显示错误信息，随后恢复可点击。
   - 扫描上限默认 9999（靠"送纸器无纸"自然结束），可用环境变量 `LAN_PRINT_MAX_PAGES` 调整。

6. **扫描方案可切换（换电脑/扫描仪兼容）**
   - 下拉可选：自动（依次尝试）、WIA 静默（速度快）、VBS 兼容（老设备）、scanimage（SANE）。

7. **下载后自动清理**
   - 单文件/批量下载完成后自动删除本次已下载源文件（下载即取走）。

8. **服务端扫描文件自动清理（托盘菜单）**
   - 托盘右键「扫描文件清理」可选择保留时长：1天/3天/1周/2周/1月/3月/6月/1年，策略持久化到配置，后台按策略定时清理；也可"立即清理一次"。默认保留1周。

9. **默认 JPEG 压缩至约 1~2MB**；默认进入「扫描」页。

## 构建与发布

上游 README 曾列出 `lan-printing_32bit.exe`、`lan-printing_64bit.exe` 和离线包，但当前源码没有可见的 GitHub Actions 构建流程，也没有锁定打包依赖的 requirements 文件。因此，无法从仓库确认这些二进制是怎样构建的，也不能据此复现同一产物。

仓库中的 `print_server2.6.spec` 使用 PyInstaller 的 `EXE` 与 `COLLECT`，生成的是目录式程序包，程序名为 `print_server2.6`；它与上游 README 所称的单文件 `lan-printing_64bit.exe` 不一致。配置还只会在 Poppler 已解压到 `poppler/Library/bin` 时打包其文件，而仓库当前保存的是 `poppler.rar`。构建前必须先解决这些差异并验证产物。

构建 64 位程序需要在 64 位 Python 环境中安装与目标 Python 版本兼容的依赖，再用 PyInstaller 打包。若要支持 Windows 7，必须在 Windows 7 64 位设备上实际启动并验证打印、扫描和 PDF 转换；只在较新的 Windows 构建或测试并不能证明 Win7 可用。本分支目前没有生成或验证新的 exe。

## 源码运行

需要 Python 3.7 环境及依赖（Flask、Pillow、pywin32、comtypes、WMI、pystray、pdf2image、requests、pysnmp 等）：

```bash
python print_server2.6.py --port=5000
# 详细日志
set LAN_PRINT_DEBUG=1 && python print_server2.6.py --port=5000
```

源码说明：

- `print_server2.6.py`：主程序（Web 服务、WIA 扫描、打印、下载清理、托盘）。
- `scan_image_utils.py`：扫描后处理（灰底裁剪 / A4 校正 / JPEG 压缩），纯 Pillow 实现；方向调整默认关闭。

Web 页面需要支持 Fetch API 的现代浏览器；IE 11 不支持页面所需的浏览器接口。

## 上游作者记录的验证环境

- Windows 10 32 位 / 64 位
- 扫描仪：WinMage M3260（WIA 2.0，硬件双面 ADF）
- Python 3.7.9

## 本分支验证范围

- `tests/test_file_paths.py` 覆盖上传文件名清理、路径穿越、Windows 路径长度预算和目录链接预算；当前修订尚未在可用的 Python 环境中复跑。
- 当前没有在 Windows 7 实机或连接打印机、扫描仪的环境中验证本分支；Win7 运行结果仍需在目标电脑上确认。
- 托盘的静态 IP / DHCP 项目会打开 Windows 网卡设置页，由用户按公司网络参数手动设置。程序不会再猜网关或子网掩码，也不会自动修改网卡。

## 致谢

功能增强基于原项目 `a937750307/lan-printing` 的 2.6 分支。
