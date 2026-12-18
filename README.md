# homeffice办公

[下载 Windows x64 版](https://github.com/choasli165-ui/homeffice/releases/latest/download/homeffice-win-x64.exe) · [查看发行说明](https://github.com/choasli165-ui/homeffice/releases/latest)

在 Windows 上本地阅读和编辑文档。2.0 版内置 Word、Excel、PPT 和 PDF 编辑器，日常使用无需安装 Microsoft Office 或 LibreOffice。将文件拖到窗口即可阅读，也可以在资源管理器的「打开方式」中选择下载的 EXE。程序支持多个标签页，不会接管文件关联。

![homeffice办公工作台](docs/home.png)

截图使用示例文件。工作台的「最近打开」显示本机保留的文件记录数，同一路径重复打开只计一次。「我的收藏」显示已加星标的文件数。工作台最多列出六条最近记录，点击「查看全部」可浏览完整列表。

## 新建与编辑

在工作台点「新建」下的文件类型，或打开已有文件后点「编辑」。编辑器会在当前标签中打开。底部显示保存状态、文件名和「返回阅读」按钮。

| 文档 | 内置编辑能力 | 保存与交换 |
| --- | --- | --- |
| Word | 字体和段落、标题、列表、图片、链接、表格、查找替换、页边距与纸张设置 | 保存为 DOCX，可导出 HTML 或纯文本 |
| Excel | 多工作表、公式重算、排序筛选、合并、单元格格式和图表 | 保存为 XLSX，可导出 CSV。新建图表在 Excel 中作为图片显示，在本应用中可重新编辑 |
| PPT | 添加和排序幻灯片、编辑文字、图片与形状、背景、主题、备注和放映 | 保存为 PPTX |
| PDF | 添加文字、高亮、手写、签名图片和水印。插入、删除、旋转、重排、合并或提取页面 | 保存为 PDF。可以提取文字转成 Word，扫描件无 OCR |

**首次保存会保护导入的原件。** 新建空白文件按 Ctrl + S 选择保存位置。打开磁盘上的已有文件并编辑，首次保存需要另选文件名。此后在同一标签中按 Ctrl + S 更新已保存的文件，Ctrl + Shift + S 另存。从模板创建时会先选择一个新文件。关闭有改动的标签时可选择保存、放弃或取消。

编辑器会根据支持的内容重新生成 Office 文件。加密 Office 文件需先用原软件另存未加密副本。宏、修订、数字签名、复杂公式、动画、原生图表、控件和厂商专有对象可能变化或丢失。请保留原件，重要文件在交付前用收件方的软件核对。PDF 的新批注可在当前会话调整，保存后重新打开会合并到页面中。暂不支持直接改写 PDF 原有正文。**白色遮盖仍会保留底层内容，不能用于脱敏。** 手写签名没有数字证书效力。

<details>
<summary>查看四类内置编辑器</summary>

![Word 文档编辑](docs/word.png)

![表格公式与图表](docs/sheet.png)

![演示文稿编辑](docs/slides.png)

![PDF 添加文字和高亮](docs/pdf.png)

</details>

## 日常使用

- **查找文件**　按 Ctrl + O 打开一个或多个文件。按 Ctrl + K 输入文件名或文件夹路径，按类型筛选结果。可切换列表和网格，点击列表表头可按名称、大小或上次打开时间排序。
- **阅读和跳页**　阅读 PDF、Word 文档和演示文稿时，点击左侧缩略图跳页。点击工具栏左端的按钮可收起缩略图。Ctrl + F 查找内容，Ctrl + 鼠标滚轮调整大小，Ctrl + W 关闭当前标签。
- **切换外观**　点击右上角的月亮或太阳切换深浅色，或在「偏好设置」中选择「跟随系统」。文档页面保留原有配色。
- **从模板新建**　选择「会议纪要」「工作周报」「通知公告」「收支预算」「库存清单」或「项目汇报」，选好保存位置后，应用会打开新文件。模板是普通的 DOCX、XLSX 和 PPTX 文件。
- **查看表格**　拖选或用 Shift + 方向键扩选，查看计数、求和与平均值。Ctrl + G 可输入单格地址或区域，例如 `B3` 或 `A1:C5`。Ctrl + C 复制选区中的显示值，可粘贴到电子表格。单次最多复制 10 万格、约 800 万字符。
- **放映演示**　在演示文稿的快速预览中按 F5 从当前页放映，Shift + F5 从头放映。方向键切页，Esc 退出并回到停留页。放映会跳过隐藏页。
- **编辑文本**　在工作台按 Ctrl + N 新建文本。Ctrl + H 查找和替换原文，支持撤销和切换自动换行。Ctrl + S 保存，Ctrl + Shift + S 另存。TXT、LOG 和 Markdown 使用内置编辑器，保存编码为 UTF-8，非 UTF-8 源文件会提示另存。
- **处理 PDF**　在工作台的「PDF 工具」中将多张图片排序并生成 PDF，合并 PDF、按指定顺序提取页面、旋转选定页，或者将 Office 文档导出成 PDF。打印时按 Ctrl + P 调出打印界面，选择打印机后再确认。
- **保留原件**　程序根据文件内容选择阅读方式。名称后缀不符时，可将文件原样另存为正确后缀的副本。此操作不更改文件内部格式。对含有宏、厂商专有对象和数字签名的文档，建议保留原件，使用原软件编辑副本。

![中文文档阅读视图](docs/reader.png)

<details>
<summary>查看深色工作台与阅读页</summary>

![深色工作台](docs/home-dark.png)

![深色阅读页](docs/reader-dark.png)

</details>

## 环境

在 Windows 11 x64 上测试。需要 .NET Framework 4.8 和 [Microsoft Edge WebView2 运行时](https://developer.microsoft.com/microsoft-edge/webview2/)。下载 EXE 后可直接启动，无需安装 Node.js 或 Microsoft Office。个人构建未做代码签名，校验值见发行页。

桌面窗口和文件读写由 C# 与 WebView2 承担。各标签的编辑器在本地运行，改编自[轻页 Office 的编辑模块](editor/NOTICE.md)。程序随附文档解析、计算和导出所需的库。

### 可选兼容引擎

如需转换旧版 DOC、PPT、ODT、ODP 和 RTF 等格式，可安装 [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/) 并重启应用。程序自动识别标准安装路径，在「偏好设置」可关闭「允许使用本机 LibreOffice 进行兼容转换」。启用后，旧格式、打印版式、部分预览失败的文件和 Office 转 PDF 可调用本机的 `soffice.exe --headless`。转换后在内置编辑器中编辑副本。没有兼容引擎时，现代 Office 文件仍可直接编辑，通过打印界面选择 Microsoft Print to PDF 输出 PDF。

## 兼容范围

| 输入 | 处理方式 | 适用范围和限制 |
| --- | --- | --- |
| PDF | 内置 PDF.js | 支持页码、缩放、旋转视图、选择和查找文字。扫描页没有 OCR。加密 PDF 可以尝试输入密码阅读，页面处理工具只接收未加密文件。 |
| DOCX、DOCM、DOTX、DOTM | 内置 Word 快速预览 | 显示段落、表格和部分嵌入图片。复杂浮动对象、字体和分页可能不同。预览失败时尝试已启用的打印版式或正文提取。 |
| PPTX、PPTM、PPSX 等 | 内置幻灯片预览 | 支持文本、图片、基础形状、部分母版和表格。复杂图表、SmartArt、动画、音视频和矢量图的还原有限。 |
| XLS、XLSX、XLSB、XLSM、ODS、CSV、TSV | 内置工作表 | 多表切换、定位、查找、合并区域和已保存的值。快速预览不重算公式，编辑器支持 152 个函数。ODS 条件数字格式可能显示不完整。复杂图表可尝试「打印版式」。CSV 和 TSV 请在编辑窗口中打印。 |
| DOC、PPT、RTF、ODT、ODP 等 | LibreOffice 本地转换 | 可预览打印版式，或先转换为现代格式，再用内置编辑器编辑副本。 |
| WPS、ET、DPS 等 | 内容识别，再尝试兼容引擎 | 可以识别内部为常见 OOXML 或 OLE 文档的文件。原生私有格式并非全部可读，失败时使用「用其他应用打开」。 |
| TXT、LOG、MD、Markdown | 内置编辑和阅读 | 尝试 UTF-8、带 BOM 的 UTF-16 和 GB18030。Markdown 仅渲染安全的文本、列表和表格等内容。 |
| JPG、PNG、BMP、GIF、WebP | 本地图片预览 | 支持缩放和打印。 |

快速预览适合阅读，检查图表和分页时可以切换「打印版式」。两种引擎均无法保证所有第三方私有格式、加密文档、公式、控件、修订、嵌入对象与原软件完全一致。PDF 另存可能丢失书签、表单或签名有效性。打印 PDF 时会将页面栅格化。

单个文件上限 512 MiB，文本编辑上限 8 MiB，表格快速预览上限 32 MiB、50 万个非空单元格、单表 20 万行。内置 Office 编辑器的输入上限为 64 MiB。压缩文档最多 12000 个条目，单个条目解压后最多 96 MiB，合计最多 256 MiB。文档快速预览对压缩包的展开量、页数和图片有限制，预览失败可尝试原软件。PDF 工具合计输入上限 256 MiB。

图片转 PDF 支持 JPG、PNG、BMP、WebP 和 GIF 首帧。每张图对应一页 A4 纸，按图片比例选择横向或纵向。透明区域铺白，图片以 JPEG 压缩，长边最多 3200 像素。每次最多 100 张，单图不超过 32 MiB、5000 万像素和 16384 像素边长，处理后图片合计不超过 96 MiB。

## 数据与运行方式

界面、字体映射和解析器随程序打包，打开文档无需上传文件。最近记录、收藏及阅读进度存放在当前 Windows 用户的本地 WebView2 配置中，记录含文件路径。可在「偏好设置」关闭记录或清空最近记录和阅读进度。清空时会保留收藏和磁盘上的文件，取消收藏请再次点击星标。自 1.2 版起，素页办公更名为 homeffice办公。为延续旧版的本地记录、收藏和偏好，保留原有目录 `%LOCALAPPDATA%\SuyeOffice` 和 WebView2 配置。

保存文本和编辑后的文档时先在目标目录写临时文件，再检查原文件的时间、大小和内容指纹。发现外部修改会停止覆盖，可另存一份副本。内置编辑器保存及导出 PDF 时，前端按块发送数据，Windows 端写入临时文件并确认后才继续接收。

LibreOffice 转换使用独立的临时配置和文档副本，关闭宏执行，最多两个并发任务。按文档 SHA-256 和实际格式复用当前进程内的转换结果，缓存上限 12 份、128 MiB。正常退出清理会话临时目录，异常退出后 `%TEMP%\SuyeOffice` 可能有残留。

## 从源码构建

使用 Windows x64、PowerShell 7、Node.js 24 和 .NET Framework 4.8 自带编译器。构建需要 NuGet 包 Microsoft.Web.WebView2 1.0.4022.49。构建脚本会检查本机 NuGet 缓存，也可传入已解压的包目录。

```powershell
npm ci
$version = '1.0.4022.49'
$dir = Join-Path $PWD 'bin/webview2'
New-Item -ItemType Directory -Path $dir -Force | Out-Null
Invoke-WebRequest "https://api.nuget.org/v3-flatcontainer/microsoft.web.webview2/$version/microsoft.web.webview2.$version.nupkg" -OutFile 'bin/webview2.zip'
Expand-Archive -LiteralPath 'bin/webview2.zip' -DestinationPath $dir -Force
./build.ps1 -WebView2Dir $dir
```

构建产物为 `bin/homeffice办公.exe`。发行附件使用 ASCII 文件名便于下载。第三方组件的许可说明打包在应用的 `www/licenses` 目录。

### 运行回归测试

```powershell
npm test
npm run test:ui
npm run test:files
npm run test:desktop
```

- `npm test` 检查格式识别、旧版记录、阅读进度、PDF 分块传输和表格公式。
- `npm run test:ui` 使用本机 Chrome 测试选区、超大表格、缩略图、长文档定位、放映与取消。使用 Edge 时先将 `GRID_BROWSER` 和 `CHROME_CHANNEL` 环境变量均设为 `msedge`。
- `npm run test:files` 需要本机安装 LibreOffice、WebView2 SDK 和运行时，检查存盘冲突、锁定、转换缓存、取消和清理。未安装 LibreOffice 时可运行 `./tests/file-safety.ps1` 跳过转换测试。
- `npm run test:desktop` 需要先构建应用。测试复用已构建的界面资源，在隔离目录编译测试宿主，模拟未安装 LibreOffice 并代选保存路径。它会检查四种文件的新建、编辑、取消、保存、返回阅读、重开、内容和原件保护。WebView2 SDK 位于自定义目录时可用 `./tests/editor-smoke.ps1 -WebView2Dir $dir`。测试输出保存在 `bin/smoke-*`。
