# Excel 列提取工具

从多张 Excel / CSV 表格中定位同一列，按文件顺序把该列的数据合并进一个新的 Excel 文件。

最初的需求场景：一批 CAN 总线采集数据被切分成多个 CSV（每个近 2000 列），需要把每张表里
`左驾控制台-CAN1通讯状态` 这一列全部抽出来、按顺序拼成一张汇总表。手动做这件事既慢又容易错位，
于是做成一个可复用的桌面工具。

## 下载

Windows x64 便携版（v1.0.1）：
[ExcelColumnExtractor-win32-x64-v1.0.1.zip](https://github.com/yinsiyuan83/excel-column-extractor/releases/download/v1.0.1/ExcelColumnExtractor-win32-x64-v1.0.1.zip)

SHA-256：`e2452865a598aba99c5bb8243afb18c1074c309d553f6ac7714a1afc6d796dd4`

解压后双击 `ExcelColumnExtractor.exe` 运行，无需安装。请保留整个文件夹，Electron 运行时在里面。

v1.0.1 修了 XLSX 解析/导出的几处正确性问题（列名超过 Z、Excel 相对路径、公式取值、数字被写成文本），
并让表头识别跳过开头的空行。旧版本导出的表格在源文件超过 26 个时可能无法打开，建议升级。

## 功能

- **批量上传**：一次选择或拖入多个文件，支持 `.xlsx` 与 `.csv`；按上传顺序合并，可随时移除某个文件
- **按列名定位**：输入表头名称即可，支持逐字精确匹配与「包含即可」的模糊匹配；表头不必在第 1 行，开头的空行会自动跳过
- **逐张校验**：每个文件都会显示是否命中、命中所在的工作表、列位置、数据行数与前几行样例；
  未命中的文件会列出它自身的表头供核对
- **一键导出**：生成的新 Excel 含两张工作表
  - `汇总`：各源文件的该列并排，列顺序即上传顺序
  - `列来源`：标注每一列来自哪个文件、哪个工作表、共多少行
- **完全离线**：解析与生成都在本地完成，文件不会上传到任何服务器

## 界面

左右两栏的工作台：左边上传文件、填写列名、生成，右边逐张显示解析结果与合并预览。
强调色只有一种，专门用来标记「被抽走的那一列」，其余交给表格线和等宽数字。

桌面版使用无边框标题栏，顶栏就是标题栏，窗口按钮浮在右上角；用浏览器直接打开时自动退回普通顶栏。
命中失败时会列出该文件真实表头的前几项，避免反复试列名。

## 技术实现

单页应用，前端零依赖——没有用 SheetJS 之类的第三方库，XLSX 的读写逻辑直接内置：

| 模块 | 实现 |
| --- | --- |
| ZIP 读取 | 解析中央目录，支持 `stored` 与 `deflate-raw`，解压走浏览器原生 `DecompressionStream` |
| XML 解析 | 自实现的轻量解析器，兼容浏览器与 Node，无 DOM 依赖 |
| XLSX 读取 | 解析 `workbook.xml` / `relationships` / `sharedStrings` / `worksheet`，
兼容 `sharedStrings` 与 `inlineStr` 两种字符串存储 |
| XLSX 写出 | 手工构造 `[Content_Types].xml`、rels、worksheet、sharedStrings、styles，按 CRC32 写入 ZIP |
| CSV 读取 | 自动识别分隔符、引号转义，UTF-8 失败时回退 GBK，处理 BOM |

之所以不用现成库：工具要能完全离线、双击即用，也便于打包成体积极小的桌面程序。

## 目录结构

```
excel-column-extractor-app/
├── main.js            # Electron 主进程（窗口、菜单、关于对话框）
├── index.html         # 全部界面与业务逻辑（单文件，含 XLSX 核心）
├── icon.ico           # 应用图标
├── package.json
├── package-lock.json
├── README.md
├── LICENSE
└── .gitignore
```

## 开发

```bash
npm install
npm start
```

## 打包为 Windows 桌面应用

```bash
npx electron-packager . ExcelColumnExtractor --platform=win32 --arch=x64 --icon=icon.ico --out=dist --overwrite --asar
```

产物在 `dist/ExcelColumnExtractor-win32-x64/`，整个文件夹即免安装的便携版，
双击 `ExcelColumnExtractor.exe` 运行。

> 打包产物约 380 MB（Electron 运行时占绝大部分），已通过 `.gitignore` 排除在仓库之外。
> 需要分发可执行文件时，请使用 GitHub Releases 上传压缩包，而不是提交进 Git 历史。

## 使用限制

- 旧版 `.xls`（二进制格式）不支持，会提示先另存为 `.xlsx`
- 列名以文件第一行表头为准；表头不在第一行时需先调整原文件
- 数据统一按文本读取，不做数字或日期类型转换，保留原始写法（包括前导空格）

## License

MIT
