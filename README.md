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

可在 64 位 Windows 构建机上分别运行 `.\build-windows.ps1 -Architecture x64` 和 `.\build-windows.ps1 -Architecture x86`。两个命令使用匹配架构的 Python 3.8.10 和依赖锁，运行测试后用 PyInstaller 生成目录式程序，并输出 `dist\lan-printing-windows-x64.zip` 或 `dist\lan-printing-windows-x86.zip`。推送到 `main` 或手动启动 GitHub Actions 时，工作流会并行构建两种 Windows 产物。在对应构建记录的 Artifacts 中下载 ZIP。旧的 `build-win7.ps1` 仍作为 x64 构建的兼容入口。

ZIP 解压后，`LanPrinting.exe` 是启动入口，`scanned_files` 保存扫描结果，`uploads` 暂存打印文件。程序依赖集中在 `runtime` 文件夹，请保留整个 `LanPrinting` 文件夹，不要单独移动或删除 `runtime` 中的文件。`debug.cmd` 用于故障诊断，`使用说明.txt` 提供简明操作说明。便携包不会附带可覆盖用户设置的 `config.json`。

### Windows 部署与兼容范围

Windows x64 电脑使用 `lan-printing-windows-x64.zip`，Windows x86 电脑使用 `lan-printing-windows-x86.zip`。目标电脑不需要另装 Python 或逐个安装项目依赖。首次启动会在 `LanPrinting` 根目录生成 `config.json`，扫描件、上传文件和可选文件区也都保存在这里。请把整个目录放在有写入权限且会长期保留的位置。

项目继续以 Windows 7 SP1 为兼容目标，同时面向 Windows 10/11 等较新 Windows 设备。构建机上的测试和包内自检不能替代真实 Win7 设备验证。当前没有在 Win7 实机上确认打印机、扫描仪和 Poppler 的兼容情况。x64 产物用于 64 位 Windows。x86 产物由 32 位 Python 构建，面向 32 位 Windows，也可在 64 位 Windows 上运行。

Windows 7 SP1 可能需要 Universal C Runtime（UCRT）更新 KB2999226。只有系统尚未安装时才需要安装并按系统提示重启。Windows 10/11 已包含 UCRT。此项目使用 PyInstaller 4.10。PyInstaller 文档提到 Windows 7 可能可运行，但不属于其官方支持范围，因此这里把 Win7 作为项目兼容目标，不宣称获得 PyInstaller 官方 Win7 支持。

升级时请先退出旧程序，保留根目录已有的 `config.json`、`scanned_files` 和 `uploads`，再替换程序文件。可选启用文件传输或模板库时，升级也请保留 `shared_files` 或 `templates` 文件夹。

### 配置文件

首次启动生成的 `config.json` 使用下面的默认值。托盘菜单可修改端口和扫描文件保留时长。其余项目可在退出程序后用文本编辑器修改，保存后重新启动。

```json
{
  "port": 5000,
  "scan_retention_days": 7,
  "poppler_enabled": false,
  "poppler_path": "",
  "file_transfer_enabled": false,
  "file_transfer_retention_days": 7,
  "templates_enabled": false,
  "template_retention_days": 0
}
```

`poppler_enabled` 与 `poppler_path` 控制 PDF 位图回退是否使用指定 Poppler。启用后，路径要指向同时含有 `pdftoppm.exe` 和 `pdfinfo.exe` 的 `bin` 文件夹，例如 `"poppler_path": "C:/Tools/poppler/Library/bin"`。JSON 中也可用双反斜杠表示路径（例如 `"C:\\Tools\\poppler\\Library\\bin"`）；不能只写单个反斜杠，否则整个 JSON 会解析失败并回退默认设置。`POPPLER_PATH` 环境变量仍可覆盖配置文件路径。改变 Poppler 设置后重启程序。

`file_transfer_enabled` 默认关闭。改为 JSON 布尔值 `true`（不要加引号）并保存后，刷新首页即可看到“文件中转”入口。局域网手机或电脑可以把文件暂存到根目录的 `shared_files` 文件夹，并在网页下载、删除或直接打印；支持打印的格式与打印页相同（图片、PDF、TXT 和 Office 文档）。从中转区转存到模板库后，文件会离开临时目录，不再受中转区的保留期限影响。单次上传请求最大 100 MB。`file_transfer_retention_days` 设置自动清理天数，默认 7 天，设为 `0` 表示不自动清理；后台每 30 分钟检查一次。该功能允许可信任局域网内的设备上传、下载、打印和删除文件，不要求账户登录，只适合可信任的公司或家庭网络。

`templates_enabled` 默认关闭。改为 JSON 布尔值 `true`（不要加引号）并保存后，刷新首页即可看到“模板库”入口。把模板文件放入根目录的 `templates` 文件夹，或从文件中转页转存，局域网设备即可下载、打印或从网页删除。`template_retention_days` 设置自动清理天数，默认 `0` 表示模板会一直保留到手动删除；如果设为大于 `0`，后台会按该期限清理。

文件中转页顶部可选择打印机和份数。图片会使用单面、A4、600×600 的默认设置；PDF、Office 和 TXT 使用各自打印程序的默认处理方式。打印只提交任务，最终效果和完成状态仍取决于打印机驱动。

如果配置文件格式错误，首页会显示黄色提示并继续使用默认设置；按提示修正根目录 `config.json` 后刷新页面即可。

发布包包含 `runtime\config.default.json` 作为默认值参考。用户配置始终保存在根目录的 `config.json`。老配置缺少新增选项时，程序会补用默认值，不会覆盖已有设置。

### PDF 与 Poppler

Poppler 是一组 PDF 转换工具。多数情况下程序会优先交给浏览器、Adobe Reader 或系统默认 PDF 阅读器打印，不会用到 Poppler；只有这些路径不可用而启动 PDF 转高分辨率位图的备用方案时，才需要它。这个 Windows 包没有附带 Poppler。

如需该备用方案，可准备包含 `pdftoppm.exe` 和 `pdfinfo.exe` 的 Poppler `bin` 文件夹，再在 `config.json` 中把 `poppler_enabled` 改为 `true`，并将 `poppler_path` 设置为该 `bin` 文件夹。程序重启后读取设置。下面也给出通过 `POPPLER_PATH` 环境变量设置的方式，该环境变量优先于配置文件。

```powershell
$env:POPPLER_PATH = "$env:USERPROFILE\Tools\poppler\Library\bin"
Set-Location "$env:USERPROFILE\LanPrinting"
.\LanPrinting.exe
```

Poppler 只供 PDF 位图回退使用。下载较新的 Poppler 压缩包不代表它已在 Win7 上验证。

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

- Windows x64 与 x86 Python 3.8.10 环境各运行 34 项自动化测试，其中 32 项通过，2 项符号链接测试因当前权限跳过。两种架构均已完成构建、PE 架构核对和压缩包内程序自检。
- 图片打印逻辑还在 Microsoft Print to PDF 上做过 GDI 检查；这不等同于公司 Win7 实机或实体打印机验证。
- 当前没有在 Windows 7 实机或连接打印机、扫描仪的环境中验证本分支；Win7 运行结果仍需在目标电脑上确认。
- 托盘的静态 IP / DHCP 项目会打开 Windows 网卡设置页，由用户按公司网络参数手动设置。程序不会猜网关或子网掩码，也不会自动修改网卡。根目录 `LanPrinting.exe` 启动时不会创建可见控制台；通过托盘重新打开控制台仍可能受 Windows Terminal 宿主影响。

## 代码来源与致谢

本项目基于 [YXuuan/lan-printing_fork](https://github.com/YXuuan/lan-printing_fork)，感谢 YXuuan 对原项目的维护与增强。本地分支在此基础上继续修复 Windows 7 托盘交互、手机端界面，并改进打印队列反馈和图片打印路径。

该上游项目源自 [a937750307/lan-printing](https://github.com/a937750307/lan-printing) 的 2.6 分支。仓库保留上游 BSD 2-Clause 许可证和原版权声明；分发源码或二进制时请一并保留许可文本。
