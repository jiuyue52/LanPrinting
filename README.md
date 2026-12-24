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

10. **手机打印状态可见**
    - 上传时显示传输进度，并持续查看 Windows 打印机队列。
    - 上传文件列表与打印机实际队列分开展示；任务离开 Windows 队列时网页会提示。
    - 队列状态由打印驱动提供，不能保证纸张已经实际输出；成功提交的照片暂存副本会立即删除，其他上传文件通常在超过10分钟后由后台清理。

11. **图片打印路径优化**
    - JPG/PNG 等图片直接交给 GDI 和所选打印机处理，按可打印区域等比例排版，不经服务端有损压缩。
    - 会请求应用所选纸张、分辨率和单双面设置；驱动不支持的设置可能被忽略或调整。
    - 原图像素不足或已经模糊时，单纯提高打印机分辨率不能恢复细节。PDF、Office 文档仍由各自打印程序处理。

## 构建与发布

可在 64 位 Windows 构建机上运行 `.\build-win7.ps1`。脚本使用锁定的 Python 3.8.10 和依赖版本，先运行测试，再由 PyInstaller 生成目录式程序并打包为 `dist\lan-printing-win7-x64.zip`。压缩包解压后只有常用入口和文件夹放在 `LanPrinting` 根目录：双击 `LanPrinting.exe` 启动，`scanned_files` 保存扫描结果，`uploads` 暂存上传文件；程序依赖集中在 `runtime` 文件夹，勿单独移动或删除。`debug.cmd` 用于故障诊断，`使用说明.txt` 提供简明操作说明。上传到 `main` 后，GitHub Actions 也会自动构建同名 ZIP，可从该次工作流的 Artifacts 下载。

### Windows 7 部署

下载 Actions 的 `lan-printing-win7-x64.zip`，完整解压后双击 `LanPrinting\LanPrinting.exe`。这是目录式便携包：目标电脑不需要另装 Python，也不需要逐个安装项目依赖。请将整个 `LanPrinting` 文件夹留在有写入权限且长期保留的位置；配置、扫描件和上传文件都保存在这个文件夹中。

首次启动会自动在根目录生成 `config.json`，内容默认如下：

```json
{
  "port": 5000,
  "scan_retention_days": 7
}
```

目前支持的配置项只有 `port`（网页服务端口）和 `scan_retention_days`（扫描文件保留天数）。普通使用不需要手动创建或编辑配置；可通过托盘菜单调整端口和扫描保留时长。更改端口后需要退出并重新启动程序。升级时保留根目录已有的 `config.json`、`scanned_files` 和 `uploads`，只替换程序文件；发布包不会包含一个会覆盖用户设置的 `config.json`。PDF 回退打印使用的 Poppler 路径通过单独的 `POPPLER_PATH` 环境变量设置，不是 `config.json` 配置项。

目标系统是 Windows 7 SP1 x64，并需要 Universal C Runtime（UCRT）。KB2999226 是给旧版 Windows 提供 UCRT 的更新；Win7 SP1 上可能已由 Windows Update 安装。只有系统尚未安装时才需要安装该更新，按微软说明完成后重启电脑。Windows 10/11 已包含 UCRT，不用为本程序单独安装 KB2999226。

PyInstaller 是将 Python 程序和依赖打包成可执行文件的工具；这个包使用 PyInstaller 4.10。该版本的 Windows 文档说明 Windows 7 理论上可能运行，但不在官方支持范围内。这表示在 Win7 上运行需要实际验证，并不等于程序一定无法启动。此项目会继续以 Win7 SP1 x64 为兼容目标，但不会把此目标说成 PyInstaller 官方支持的平台。

### PDF 与 Poppler

Poppler 是一组 PDF 转换工具。多数情况下程序会优先交给浏览器、Adobe Reader 或系统默认 PDF 阅读器打印，不会用到 Poppler；只有这些路径不可用而启动 PDF 转高分辨率位图的备用方案时，才需要它。这个 Windows 包没有附带 Poppler。

如需该备用方案，可准备包含 `pdftoppm.exe` 和 `pdfinfo.exe` 的 Poppler `bin` 文件夹，并在启动程序前设置 `POPPLER_PATH` 指向这个文件夹。请将 LanPrinting 解压到当前用户有写入权限、且会长期保留的位置（例如用户目录下的文件夹），因为程序会在其目录中保存配置和临时文件。下面的路径只是示例，需替换成实际的 Poppler `bin` 文件夹；启动时仍运行 LanPrinting 根目录的入口程序：

```powershell
$env:POPPLER_PATH = "$env:USERPROFILE\Tools\poppler\Library\bin"
Set-Location "$env:USERPROFILE\LanPrinting"
.\LanPrinting.exe
```

设置环境变量后要重新启动 LanPrinting 才会读取。Poppler 只供 PDF 位图回退使用；下载某个较新的 Poppler 压缩包不代表它已在 Win7 上验证。

### 打印机显示和能力

打印机列表会保留 Windows 检测到的虚拟打印机（例如 OneNote 和 Microsoft Print to PDF），打印机能力由当前选中的驱动报告。若 OneNote 或其他虚拟打印机的驱动只报告单面能力，网页只显示单面，这是正常现象；这与实体打印机是否支持双面无关。连接实际打印机并安装驱动后，在页面点击“刷新”。

构建机上的测试和自检只能验证程序包本身，不能证明目标 Win7 的打印机、扫描仪和 PDF 环境可用，仍须在实际设备上确认。首页提供日志管理入口；同一私有局域网内的设备可以查看并清理服务电脑上的打印日志，请只在可信任的公司或家庭网络中使用。端口设置仍仅允许服务电脑本机访问。静态 IP 和 DHCP 菜单会打开 Windows 网卡设置，具体网络参数仍需按公司提供的数据手动填写。

## 源码运行

源码运行使用 64 位 Python 3.8.10 和锁定依赖：

```bash
python -m pip install --require-hashes -r requirements-win7.txt
python print_server2.6.py --port=5000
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

- Windows x64 Python 3.8.10 环境中，31 项自动化测试通过，2 项符号链接测试因当前权限跳过；主程序自检通过。
- 图片打印逻辑还在 Microsoft Print to PDF 上做过 GDI 检查；这不等同于公司 Win7 实机或实体打印机验证。
- 当前没有在 Windows 7 实机或连接打印机、扫描仪的环境中验证本分支；Win7 运行结果仍需在目标电脑上确认。
- 托盘的静态 IP / DHCP 项目会打开 Windows 网卡设置页，由用户按公司网络参数手动设置。程序不会猜网关或子网掩码，也不会自动修改网卡。根目录 `LanPrinting.exe` 启动时不会创建可见控制台；通过托盘重新打开控制台仍可能受 Windows Terminal 宿主影响。

## 代码来源与致谢

本项目基于 [YXuuan/lan-printing_fork](https://github.com/YXuuan/lan-printing_fork)，感谢 YXuuan 对原项目的维护与增强。本地分支在此基础上继续修复 Windows 7 托盘交互、手机端界面，并改进打印队列反馈和图片打印路径。

该上游项目源自 [a937750307/lan-printing](https://github.com/a937750307/lan-printing) 的 2.6 分支。仓库保留上游 BSD 2-Clause 许可证和原版权声明；分发源码或二进制时请一并保留许可文本。
