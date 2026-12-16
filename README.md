# tMerge — 桌面端 Excel 合表工具

独立封装的 Windows 桌面应用（`tMerge.exe`），基于第一列 **ID** 精准比对两张 Excel 表格（`.xlsx` / `.xls` / `.csv`），提供高对比度暗色/浅色专业工作台界面，通过系统原生文件管理器选表、逐格选择版本、决定新增行去留，并通过系统原生保存对话框输出全新 Excel 表格。

## 下载与运行（Windows）

1. 打开 [GitHub Releases](https://github.com/torge0414/tMerge/releases/latest)，在 **Assets** 中下载 `tMerge.exe`，无需下载 **Source code** 压缩包。
2. 双击下载的 `tMerge.exe` 即可运行。

如果从源码自行打包，生成的程序位于 `release/tMerge.exe`。构建步骤见下方「本地开发与重新打包」。

测试样例位于 [`samples/`](./samples) 目录（`示例_表A.xlsx` 与 `示例_表B.xlsx`），可在应用内分别选为表 A 和表 B，体验比对和合并。

## 核心能力

- **原生桌面应用**：基于 Windows Edge WebView2 与原生文件打开/保存对话框，自动同步 Windows 11 原生标题栏深浅色；导出完成后可直接点击「打开」或「位置」在资源管理器中定位文件。
- **原生文件管理器导入**：点击按钮调用系统文件选择器载入表 A / 表 B，记忆上次打开目录，支持多工作表切换。
- **SVN 提交溯源**：当所选文件位于本地 SVN 工作副本内时，鼠标悬停在任意 **A / B 选项**（单元格差异、列名差异、单元格/表头批注差异）上即可查看该处改动对应的 SVN 提交版本号、作者、时间与提交说明（最多回溯最近 100 条提交，并识别本地未提交修改）；非 SVN 工作副本文件不产生悬停提示。
- **UI 架构**：采用 **Tailwind CSS v4 + Base UI (`@base-ui/react`) + coss UI / shadcn OKLCH Zinc** 设计体系，左侧导航栏搭配右侧圆角内嵌工作区面板。
- **比对规则**。同名工作表按首列 ID 对齐，ID 去掉首尾空格后匹配，普通数据严格比较类型和内容。重复列名按同名列出现顺序对应，保留原始表头。CSV 按文本读取，保留 ID 前导零。
- **空 ID 与说明行**。两表同一行号的空 ID 行按列比对，单侧存在时可以保留或忽略。界面标注原行号，导出仍留空首列并保留空白分隔行。重复的非空 ID 和错误值 ID 仍会提示修正。
- **决断**。双方独有的页签、行、列都需要决定保留或忽略。不同的 ID 列名、单元格内容和批注需要决定采用 A 或 B；普通内容与批注差异直接在对应单元格内分别选择，全部处理完后单元格左边框才变绿。F8 或 Alt+↓ 跳转下一项，Shift+F8 或 Alt+↑ 跳转上一项。
- **导出**。全部决断且至少保留一个页签后才可导出。输出顺序以 A 为先，再追加 B 独有项。可附加带唯一序号的变更日志。
- **公式与格式**。导入表格时自动将所有公式转为缓存的计算结果值进行比对与导出，不再受公式引用位置变动影响。保留所用单元格的批注、数字格式及常用 XLSX 样式，只保留不遮盖数据的兼容合并区域。纯样式改动不单独列为待决项。
 
## 本地开发与重新打包

```bash
# 运行回归测试
npm test

# 1. 构建前端资源
npm run build

# 2. 重新打包独立 exe（输出至 release/tMerge.exe）
npm run build:exe
```

## Code Signing Policy

Free code signing provided by [SignPath.io](https://signpath.io/), certificate by [SignPath Foundation](https://signpath.org/).

### Team Roles

- **Committers / Authors**: [@torge0414](https://github.com/torge0414)
- **Reviewers**: [@torge0414](https://github.com/torge0414)
- **Approvers**: [@torge0414](https://github.com/torge0414)

### Build & Signing Process

- Official Windows release binaries (`tMerge.exe`) are built automatically from tagged commits on GitHub-hosted Windows runners via [`.github/workflows/release.yml`](./.github/workflows/release.yml).
- Unsigned build artifacts are submitted directly from GitHub Actions to SignPath for code signing before being published to [GitHub Releases](https://github.com/torge0414/tMerge/releases).
- This program does not transfer user spreadsheet data or personal information to any remote server. See [PRIVACY.md](./PRIVACY.md) for full details.

## License

This project is licensed under the [MIT License](./LICENSE).
