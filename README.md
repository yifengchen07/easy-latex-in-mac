# Easy LaTeX · Mac 版 Word / PowerPoint 公式加载项

在 Mac 版 Word 或 PowerPoint 的侧栏输入 LaTeX，实时预览，再把公式插入文档或当前幻灯片。适合在课程作业、论文、报告和学术 PPT 中使用 **Computer Modern** 或 **Times New Roman** 排版公式。

两者共用同一个本地 TeX 排版引擎、编辑器和剪贴板功能。Word 公式保存为带有 PNG 备用图的 SVG，源码保存在图片信息中；PowerPoint 插入 SVG 图形，源码和导言区保存在该图形的自定义标签中，可随 `.pptx` 保存、复制并在加载项里读回修改。

## 1. 准备环境

| 需要什么                                 | 如何安装或确认                                                                                                                                                                                           |
| ---------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **Mac 版 Microsoft Word 桌面应用** | 在 Word 的 **开始** 选项卡找到 **加载项**。当前安装方式使用本地开发人员加载项。 [微软安装说明](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac) |
| **Mac 版 Microsoft PowerPoint 桌面应用（需要制作 PPT 时）** | 使用较新的桌面版本，需支持 PowerPointApi 1.5 和 ImageCoercion 1.2。Word 和 PowerPoint 可以只使用其中一个。 |
| **Node.js 22 或更新版本**          | 在官方下载页选择 **LTS** 和 macOS 的 `.pkg` 安装包。装好后打开一个新的终端窗口，运行 `node -v`。 [下载 Node.js](https://nodejs.org/en/download)                                                 |
| **完整的 MacTeX**                  | 在官网选择 **MacTeX Download**，下载并运行 `.pkg`。已有完整 MacTeX 的用户可跳过安装。 [下载 MacTeX](https://tug.org/mactex/)                                                                      |

已测试的开发环境为 Apple 芯片 Mac、macOS 15.3、Word 16.98、PowerPoint 16.98、Node.js 24 和 MacTeX 2025。Windows 版、网页版和 iPad 版 Office 暂无安装流程。

### 检查环境

打开 macOS 的「终端」，逐行运行以下命令。第一行应显示 Node.js 版本，接下来三行应各自显示版本信息，最后一行应显示字体文件的路径。

```sh
node -v
/Library/TeX/texbin/latex --version
/Library/TeX/texbin/xelatex --version
/Library/TeX/texbin/dvisvgm --version
/Library/TeX/texbin/kpsewhich texgyretermes-math.otf
```

项目没有 npm 第三方依赖。装好所需的 Office 应用、Node.js 和 MacTeX 后，直接运行启动文件即可。

## 2. 下载并安装到 Word

1. 打开 GitHub 项目主页，选择 **Code → Download ZIP**。解压 ZIP，并在 Finder 中打开包含 `启动 Easy LaTeX.command` 的目录。 [Easy LaTeX 项目主页](https://github.com/yifengchen07/easy-latex-in-mac)
2. 双击 **启动 Easy LaTeX.command**。它会为当前用户分别注册 Word 和 PowerPoint 加载项，并启动两者共用的本机服务。看到 `Easy LaTeX 已启动` 后，保留这个终端窗口。只需启动一次，不必为两个应用各开一份服务。
3. 如果 Word 已经开着，保存文档后按 **⌘Q** 完全退出，再重新打开 Word。
4. 新建空白文档，选择 **开始 → 加载项 → 开发人员加载项 → Easy LaTeX**。公式编辑器会显示在侧栏。

若 Finder 报告启动文件没有执行权限，可在终端进入解压后的目录，再用 `zsh` 运行。进入目录的一种方式是在终端键入 `cd `（末尾保留一个空格），把目录从 Finder 拖进终端，按回车。

```sh
zsh "./启动 Easy LaTeX.command"
```

### 在 PowerPoint 中安装和使用

1. 首次运行新版启动文件后，若 PowerPoint 已打开，先保存演示文稿，用 **⌘Q** 退出 PowerPoint，再重新打开。
2. 新建或打开可编辑的演示文稿，选择一张幻灯片。在 **开始 → 加载项 → 开发人员加载项** 中打开 **Easy LaTeX**。部分版本的入口在 **插入 → 加载项 / 我的加载项**。
3. 输入公式，选择 Computer Modern 或 Times New Roman，并点击 **插入公式**。PowerPoint 默认使用行间数学样式、24 pt；也可选择行内、原样 LaTeX 和 **8–144 pt** 的整数字号。常用的 48、60、72、96 pt 均可直接输入。Word 的字号范围仍为 8–36 pt。
4. 公式作为独立的 SVG 图形插入，可直接拖动、旋转和缩放。PowerPoint 不创建三列表格，也不额外添加自动编号。
5. 单独选中公式图，点击 **读取所选公式**，修改源码、导言区、字体或字号，再点击 **更新所选公式**。更新保留位置、旋转和手动缩放比例；源码或字号改变时，图形的自然尺寸会相应变化。
6. 保存为 **`.pptx`**。再次打开后，选中公式图仍可读回源码。普通查看和播放不需要运行本机服务；编辑公式时需要启动服务。

PowerPoint 的「行内 / 行间」只控制数学排版样式。新公式放在幻灯片左上区域，过大时等比例缩小，之后可自行摆放。读取或更新前请单独选中公式图；将图形转成普通图片、转换为形状、取消组合或移除自定义标签后，不保证能继续读回源码。更新通过新 SVG 替换旧图，原图的动画和其他图形效果不会迁移，建议完成公式修改后再设置动画。

## 3. 插入并修改第一个公式

1. 将 Word 光标放在要插入公式的位置，打开 Easy LaTeX。
2. 在 **LaTeX 公式** 输入框粘贴下面一行。

   ```latex
   \frac{x_i+\alpha}{\sqrt{1+y^2}}
   ```
3. 选择字体、数学样式和字号。确认预览后点 **插入公式**，或在公式框按 **⌘ Return**。
4. 保存为 `.docx`。要修改公式时，在 Word 正文里选中它，点 **读取所选公式**，改完后点 **更新所选公式**。

公式框和导言区都有 **复制** 和 **粘贴** 按钮。复制时优先复制选中的文字，未选中文字时会复制整栏。粘贴在光标处插入，或替换选区。

### 字体与排版

- **Computer Modern** 使用经典 LaTeX 数学字形和 AMS 扩展符号。
- **Times New Roman** 使用本机字体排版常规字母、数字和普通文本，根号、伸缩括号及部分数学字形由 TeX Gyre Termes Math 补足。
- **行内**按行内数学样式插入图片；**行间**自动生成无边框的一行三列表格，左列留空、中列居中放公式、右列靠右显示 Word 自动编号。字号为 8–36 pt。
- `align`、`gather`、`equation` 等环境可以直接粘贴。使用行间公式的 Word 编号时，建议用 `align*`、`gather*`、`equation*` 等无编号环境，并去掉 `\tag{…}`，避免图片内外重复编号。每次插入的一张公式图对应一个 Word 编号。
- 对 TikZ 和自定义环境，选择 **原样 LaTeX**。原样模式只插入图片，普通公式用 `\[ … \]` 等定界符包起来。

### 行间公式与自动编号

- 表格占当前可用宽度，左右两列等宽，使公式相对正文居中。公式过宽时会等比例缩小到中列范围；需要保持字号时，可先用 `aligned` 等环境手动换行。
- 右侧的 `(1)`、`(2)` 等使用 Word 原生 `SEQ Equation` 域，编号文字为 Times New Roman，字号与插入时的公式字号一致。每次插入或更新公式后，会按文档顺序刷新正文中的未锁定 `Equation` 编号域；已有的同名编号域会共用这一序列。
- 修改时选中**中间的公式图片**，点击 **读取所选公式 → 更新所选公式**，原表格和编号会保留。旧版插入的独立公式图在更新为行间样式时会转为三列表格。
- 手动删除、移动或复制公式表格后，点击 **更新公式编号**，或使用 Word 的更新域功能。编号不会在每次手动编辑正文时自动刷新。
- 若旧版编号在刷新后变成其他字体，点击新版的 **更新公式编号**，会同时修正本插件表格内编号及括号的字体，并为编号域启用更新时保留格式。
- 表格本身没有打印边框；Word 编辑时可能显示灰色虚线网格。连续公式之间保留一个很小的分隔段落，避免 Word 把表格合并。
- 行间公式和编号刷新要求 Word 支持 **WordApi 1.5**；若提示版本不足，请先更新 Word。

### 宏包与自定义命令

展开 **导言区**，填入要加载的宏包和自定义命令。

```latex
\usepackage{mathtools,cancel}
\DeclarePairedDelimiter{\abs}{\lvert}{\rvert}
```

再在公式框输入 `\abs*{\cancel{x^2}+1}`。宏包从 MacTeX 安装目录读取。可用命令取决于已安装的宏包、所选排版引擎和 SVG 转换能力。每次插入生成一张图，依赖 LuaLaTeX、外部程序或跨页结构的工作流需在完整的 TeX 工程中运行。

## 4. 日常使用、更新和卸载

- **日常使用**。使用前双击启动文件并保留终端窗口。Word 和 PowerPoint 共用这一个服务。结束后可在终端按 **Control+C** 停止服务。已插入的公式图保存在文件中，查看无需启动服务。
- **更新**。停止旧服务。重新下载并解压新版，再运行新版目录里的启动文件，关闭并重新打开对应应用的加载项窗格。
- **卸载**。停止服务并退出对应的 Office 应用。在 Finder 按 **⌘⇧G**，前往 `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/`（Word）或 `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/`（PowerPoint），将其中的 `EasyLaTeX.xml` 移到废纸篓。重新打开应用。如果菜单仍显示旧条目，可参考微软的加载项缓存排错说明。 [微软说明](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac#remove-a-sideloaded-add-in)

## 5. 安装排错

| 现象                                         | 处理方法                                                                                                                                                                                                                                                                                            |
| -------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 终端提示安装 Node.js                         | 在新终端运行 `node -v`。确认版本至少为 22。如果终端找得到 Node.js、双击却找不到，在项目目录用上面的 `zsh` 命令启动。                                                                                                                                                                            |
| 找不到 `latex`、`xelatex` 或 `dvisvgm` | 按「检查环境」逐项检查 `/Library/TeX/texbin`，确认激活的是完整的 MacTeX。                                                                                                                                                                                                                         |
| Word 菜单里没有 Easy LaTeX                   | 确认启动文件已运行，以及 `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/EasyLaTeX.xml` 存在。保存文档，用 **⌘Q** 退出 Word 后重开。                                                                                                                                           |
| PowerPoint 菜单里没有 Easy LaTeX | 运行新版启动文件，确认 `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/EasyLaTeX.xml` 存在。保存演示文稿，用 **⌘Q** 退出 PowerPoint 后重开；若仍没有，更新 PowerPoint，并检查开发人员加载项入口。 |
| 窗格白屏、提示「页面不存在」或无法连接       | 停止旧服务，重新运行启动文件并打开窗格。如果仍有问题，可在浏览器打开 [本机预览页](http://127.0.0.1:43127/)。浏览器里可以检查排版，插入功能在 Word 中使用。若网页能打开但 Word 仍连不上，检查当前网络能否访问 [微软的 Office.js 服务](https://officeapis.public.onecdn.static.microsoft/1/office.js)。 |
| 终端提示 `EADDRINUSE`                      | 先检查是否已经有一个 Easy LaTeX 终端窗口在运行。按 **Control+C** 停止旧实例，再启动新版。                                                                                                                                                                                                     |
| LaTeX 提示命令未定义或缺少宏包               | 查看报错的行号。把 `\usepackage{…}` 放进导言区，并确认该宏包已安装在当前 MacTeX 中。                                                                                                                                                                                                             |
| 复制或粘贴快捷键无响应                       | 使用公式框或导言区下方的 **复制**、**粘贴** 按钮。                                                                                                                                                                                                                                      |

如果遇到其他问题，可在 [GitHub Issues](https://github.com/yifengchen07/easy-latex-in-mac/issues) 提供 macOS 版本、所用 Word / PowerPoint 版本、终端或侧栏的报错，以及能复现问题的最短公式。

## 本机运行与许可

公式和导言区通过本机服务 `127.0.0.1:43127` 交给 TeX 排版。Office 窗格会加载微软提供的 Office.js，因此打开窗格时需能访问微软的服务。分享 `.docx` 或 `.pptx` 时，公式源码和导言区也会随公式图一起分享。

项目源码公开，可免费用于学习、研究和工作，也可按许可修改和免费分享。自引入组合许可的提交起，项目采用 [MIT + Commons Clause 1.0](LICENSE)。向他人收费提供价值全部或主要来自 Easy LaTeX 功能的产品或服务，需要另行取得授权。 [Commons Clause 原文与 FAQ](https://commonsclause.com/)

开发者可在 macOS 的普通终端运行 `npm test`。
