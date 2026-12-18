# 内置编辑器浏览器组件

以下文件取自 npm 官方注册表中的浏览器分发包，保留上游原始字节和 MIT 许可。Windows 应用只使用浏览器版，无需安装对应的 Node.js 服务端依赖。`editor-libs.ps1` 会在构建时检查每份分发文件的 SHA-256，并将许可证与程序一起打包。

| 组件 | 包内路径 | SHA-256 |
| --- | --- | --- |
| [ExcelJS 4.4.0](https://registry.npmjs.org/exceljs/-/exceljs-4.4.0.tgz) | `package/dist/exceljs.min.js` | `7e49da68588e250dbb8bba190d2caa8ab3787cc0284bda1d8b2f805c4df742c9` |
| [PptxGenJS 4.0.1](https://registry.npmjs.org/pptxgenjs/-/pptxgenjs-4.0.1.tgz) | `package/dist/pptxgen.min.js` | `097f0b92e15035a72bba72b59ef1ece62ab45ec6075ac85fe0e2d80d3f59b8e3` |

可在临时目录中执行 `npm pack exceljs@4.4.0 pptxgenjs@4.0.1 --ignore-scripts`，分别解压两个包并核对分发文件与各自的 `package/LICENSE`。其余依赖及完整性校验值见根目录的 `package-lock.json`。编辑器与阅读器共用 PDF.js、工作线程、中文字符映射和标准字体。
