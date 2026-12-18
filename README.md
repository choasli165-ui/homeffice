# homeffice办公

[下载 Windows x64 版](https://github.com/choasli165-ui/homeffice/releases/latest/download/homeffice-win-x64.exe) · [查看发行说明](https://github.com/choasli165-ui/homeffice/releases/latest)

面向个人使用的 Windows 文档工作台，支持本地预览、表格选区统计、幻灯片放映、文本编辑与 PDF 处理。将文件拖到窗口即可阅读，也可以在资源管理器的「打开方式」中选择下载的 EXE。程序支持多个标签页，不会接管文件关联。

![homeffice办公工作台](docs/home.png)

截图使用示例文件。工作台的「最近打开」显示本机保留的文件记录数，同一路径重复打开只计一次。「我的收藏」显示已加星标的文件数。工作台最多列出六条最近记录，点击「查看全部」可浏览完整列表。

## 日常使用

- **查找文件**　按 Ctrl + O 打开一个或多个文件。按 Ctrl + K 输入文件名或文件夹路径，按类型筛选结果。可切换列表和网格，点击列表表头可按名称、大小或上次打开时间排序。
- **阅读和跳页**　阅读 PDF、Word 文档和演示文稿时，点击左侧缩略图跳页。点击工具栏左端的按钮可收起缩略图。Ctrl + F 查找内容，Ctrl + 鼠标滚轮调整大小，Ctrl + W 关闭当前标签。
- **切换外观**　点击右上角的月亮或太阳切换深浅色，或在「偏好设置」中选择「跟随系统」。文档页面保留原有配色。
- **从模板新建**　选择「会议纪要」「工作周报」「通知公告」「收支预算」「库存清单」或「项目汇报」，选好保存位置后，应用会打开新文件。模板是普通的 DOCX、XLSX 和 PPTX 文件。
- **查看表格**　拖选或用 Shift + 方向键扩选，查看计数、求和与平均值。Ctrl + G 可输入单格地址或区域，例如 `B3` 或 `A1:C5`。Ctrl + C 复制选区中的显示值，可粘贴到电子表格。单次最多复制 10 万格、约 800 万字符。
- **放映演示**　在演示文稿的快速预览中按 F5 从当前页放映，Shift + F5 从头放映。方向键切页，Esc 退出并回到停留页。放映会跳过隐藏页。
- **编辑 Office 文件**　新建空白文字文档、表格、演示及完整编辑会打开独立的 LibreOffice 窗口。保存后回到 homeffice办公刷新。与 Office 用户共享时，在编辑窗口里选择另存为 DOCX、XLSX 或 PPTX。
- **编辑文本**　按 Ctrl + N 新建文本。Ctrl + H 查找和替换原文，支持撤销和切换自动换行。Ctrl + S 保存，Ctrl + Shift + S 另存。TXT、LOG 和 Markdown 使用内置编辑器，保存编码为 UTF-8，非 UTF-8 源文件会提示另存。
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

[LibreOffice](https://www.libreoffice.org/download/download-libreoffice/) 提供旧版 Office 预览、打印版式、Office 转 PDF 和完整编辑。已安装的标准 Windows 版本会自动识别。没有安装时，内置 PDF、DOCX、PPTX、表格、文本和图片阅读仍可使用。

## 兼容范围

| 输入 | 处理方式 | 适用范围和限制 |
| --- | --- | --- |
| PDF | 内置 PDF.js | 支持页码、缩放、旋转视图、选择和查找文字。扫描页没有 OCR。加密 PDF 可以尝试输入密码阅读，页面处理工具只接收未加密文件。 |
| DOCX、DOCM、DOTX、DOTM | 内置 Word 快速预览 | 显示段落、表格和部分嵌入图片。复杂浮动对象、字体和分页可能不同。预览失败会尝试打印版式和正文提取。 |
| PPTX、PPTM、PPSX 等 | 内置幻灯片预览 | 支持文本、图片、基础形状、部分母版和表格。复杂图表、SmartArt、动画、音视频和矢量图的还原有限。 |
| XLS、XLSX、XLSB、XLSM、ODS、CSV、TSV | 内置工作表 | 多表切换、定位、查找、合并区域和已保存的值。不会重算公式，复杂图表请切换「打印版式」。CSV 和 TSV 请在编辑窗口中打印。 |
| DOC、PPT、RTF、ODT、ODP 等 | LibreOffice 本地转换 | 仅显示打印结果。打印区域、替代字体和分页受文件设置影响。 |
| WPS、ET、DPS 等 | 内容识别，再尝试兼容引擎 | 可以识别内部为常见 OOXML 或 OLE 文档的文件。原生私有格式并非全部可读，失败时使用「用其他应用打开」。 |
| TXT、LOG、MD、Markdown | 内置编辑和阅读 | 尝试 UTF-8、带 BOM 的 UTF-16 和 GB18030。Markdown 仅渲染安全的文本、列表和表格等内容。 |
| JPG、PNG、BMP、GIF、WebP | 本地图片预览 | 支持缩放和打印。 |

快速预览适合阅读，检查图表和分页时可以切换「打印版式」。两种引擎均无法保证所有第三方私有格式、加密文档、公式、控件、修订、嵌入对象与原软件完全一致。PDF 另存可能丢失书签、表单或签名有效性。打印 PDF 时会将页面栅格化。

单个文件上限 512 MiB，文本编辑上限 8 MiB，表格快速预览上限 32 MiB、50 万个非空单元格、单表 20 万行。文档快速预览对压缩包的展开量、页数和图片有限制，预览失败可尝试原软件。PDF 工具合计输入上限 256 MiB。

图片转 PDF 支持 JPG、PNG、BMP、WebP 和 GIF 首帧。每张图对应一页 A4 纸，按图片比例选择横向或纵向。透明区域铺白，图片以 JPEG 压缩，长边最多 3200 像素。每次最多 100 张，单图不超过 32 MiB、5000 万像素和 16384 像素边长，处理后图片合计不超过 96 MiB。

## 数据与运行方式

界面、字体映射和解析器随程序打包，打开文档无需上传文件。最近记录、收藏及阅读进度存放在当前 Windows 用户的本地 WebView2 配置中，记录含文件路径。可在「偏好设置」关闭记录或清空最近记录和阅读进度。清空时会保留收藏和磁盘上的文件，取消收藏请再次点击星标。自 1.2 版起，素页办公更名为 homeffice办公。为延续旧版的本地记录、收藏和偏好，保留原有目录 `%LOCALAPPDATA%\SuyeOffice` 和 WebView2 配置。

保存文本时先在目标目录写临时文件，再检查原文件的时间、大小和内容指纹。发现外部修改会停止覆盖，可另存一份副本。导出 PDF 时，前端按块发送数据，Windows 端写入临时文件并确认后才继续接收。

LibreOffice 转换使用独立的临时配置和文档副本，关闭宏执行，最多两个并发任务。按文档 SHA-256 和实际格式复用当前进程内的转换结果，缓存上限 12 份、128 MiB。正常退出清理会话临时目录，异常退出后 `%TEMP%\SuyeOffice` 可能有残留。独立编辑窗口使用本机编辑器的设置。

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
```

- `npm test` 检查格式识别、旧版记录、阅读进度和 PDF 分块传输。
- `npm run test:ui` 使用本机 Chrome 测试选区、超大表格、缩略图、长文档定位、放映与取消。使用 Edge 时先将 `GRID_BROWSER` 和 `CHROME_CHANNEL` 环境变量均设为 `msedge`。
- `npm run test:files` 需要本机安装 LibreOffice、WebView2 SDK 和运行时，检查存盘冲突、锁定、转换缓存、取消和清理。未安装 LibreOffice 时可运行 `./tests/file-safety.ps1` 跳过转换测试。
