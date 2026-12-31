# TrioBridge AI · 三桥 AI

[English](README.md) | **简体中文**

在 Word、Excel 和 PowerPoint 里使用自己的模型。可在独立窗口中打开工作台，也可在 Office 侧边栏中边编辑边预览结果。

从连接模型、在输入框提出要求到写入文件，按图操作 Word、Excel 和 PowerPoint。[下载中文图解使用指南（PowerPoint，40 页）](https://kobe8bryant24lakers.github.io/triobridge-ai/assets/TrioBridge-AI-User-Guide-zh-CN.pptx)

工作台默认使用简体中文。在顶栏右侧点 文A 语言按钮，或在 Office 侧边栏等窄窗口的 ⋯ 菜单中选 English，即可切换为 **English**；用同样的方式回到 **简体中文**。安装版的 Word、Excel 和 PowerPoint 共用此偏好。

## 下载与安装

| 系统和芯片 | 安装包 |
| --- | --- |
| Windows · Intel/AMD x64 | [TrioBridge-AI-Windows-x64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.21.0/TrioBridge-AI-Windows-x64.zip) |
| Windows · ARM64 | [TrioBridge-AI-Windows-arm64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.21.0/TrioBridge-AI-Windows-arm64.zip) |
| Mac · Apple silicon | [TrioBridge-AI-Mac-arm64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.21.0/TrioBridge-AI-Mac-arm64.zip) |
| Mac · Intel | [TrioBridge-AI-Mac-x64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.21.0/TrioBridge-AI-Mac-x64.zip) |

**Windows** 保存文档，完全退出三款 Office，解压 ZIP，再双击 **Install.cmd**。安装后用同一 Windows 账户以普通权限打开文档，在“三桥 AI”功能区选择“打开侧边栏”或“打开独立窗口”。Intel / AMD 电脑选 x64，ARM 电脑选 ARM64。

**Mac** 在“关于本机”确认芯片，解压 ZIP，双击 **Install.command**。在目标应用的菜单栏选择 **Word / Excel / PowerPoint → 服务 → 打开三桥 AI**。首次使用时，macOS 可能询问是否允许访问对应的 Office 应用，以及是否允许 **node** 使用已保存的密钥。node 是三桥 AI 中负责连接模型的部分，请选“始终允许”，以后更新应该不会再问。Mac 需要 macOS 13.5 或更高版本。

Mac 安装包未经 Apple 公证，首次使用时，macOS 可能先后拦截服务入口和工作台。每次都打开 **系统设置 → 隐私与安全性**，点 **仍要打开**，再从服务菜单重试。也可以直接打开个人目录下“应用程序”文件夹中的 TrioBridge AI，再选择正在使用的 Office 应用。

### 使用内嵌侧边栏

Windows 安装后，在 Word、Excel 或 PowerPoint 的 **三桥 AI → 打开侧边栏** 打开当前文档的工作台。选择 **打开独立窗口** 可同时使用大窗口。两个入口共用模型设置。两者都从安装目录加载页面，连接本地模型时可以断网使用。它们需要 Microsoft Edge WebView2，Windows 11 和绝大多数 Windows 10 电脑已经自带。如果缺少，会说明并提供从微软下载的按钮。不能上网的电脑，请在另一台电脑从[微软网站](https://developer.microsoft.com/microsoft-edge/webview2)下载 Evergreen Standalone Installer，复制过来运行。

Mac 的内嵌窗格可按需启用。退出三款 Office，双击 **Enable-Embedded-Taskpane.command**，按提示信任本机 HTTPS 证书。重新打开 Office，在“我的加载项”中选择名称含“三桥 AI”和“本机共享”的加载项。如果“开始”选项卡显示“打开三桥 AI”按钮，关闭窗格后可点击该按钮重新打开。该窗格通过本机服务访问模型，加载 Office.js 需要网络。独立窗口仍可从“服务”菜单打开并离线使用。

Mac 包使用临时签名，Windows 包未签署 Authenticode。系统可能提示无法验证发布者，受管设备需符合组织的软件安装策略。

### 更新

有新版本时，工作台和侧边栏会提示。点 **更新** 会从 GitHub 下载，校验它是否由本项目签名，然后安装。那个窗口里的对话不会保留，已保存的模型、密钥、主题和模板都会保留。

- **Mac** 独立窗口会自动重新打开；Office 内的窗格会重新载入，Office 不用关闭。更新其中一个时，另一个也会一起更新；正打开着的独立窗口除外，它会自己提示更新。macOS 不会再要求 **仍要打开**，但可能再次询问是否允许 TrioBridge AI 控制 Office 应用。
- **Windows** 更新准备好后，请保存文档，关闭 Word、Excel、PowerPoint 和三桥 AI，更新会自动安装，完成后会提示。

三桥 AI 每天检查一次新版本，只从 GitHub 读取一个很小的文件，不发送与你或文档有关的任何内容。在 **模型设置 → 关于** 中可以关闭，也可以立即检查。

v0.20.0 及更早的版本没有这项功能。从这些版本升级，或手动升级时，先关闭工作台和 Office，再从新的 ZIP 安装；Mac 窗格还需再运行一次 **Enable-Embedded-Taskpane.command**。

卸载请运行包内的 **Uninstall**，模型配置与密钥会保留。完整卸载 Mac 的两个入口时，先运行 **Disable-Embedded-Taskpane.command**，再运行 **Uninstall.command**。

## 模型设置

打开“模型设置”，选择用哪家的模型：DeepSeek、通义千问、OpenAI、Claude、OpenRouter、“本机模型”或“其他兼容服务”。列表中的服务只需粘贴密钥，地址和推荐的模型已经填好，页面会说明在哪里创建密钥。点 **连接并开始** 会发一句测试文字，保存模型，再回到输入框。

使用本机模型时，先启动推理程序。Ollama 和 LM Studio 会填好常用地址；其他程序请填写服务地址（例如 `http://127.0.0.1:8001/v1`）和模型 ID，服务不需要密钥时留空。**接口格式** 在“高级设置”中：以上述地址为例，OpenAI（Chat Completions）请求 `/v1/chat/completions`，Claude（Anthropic Messages）请求 `/v1/messages`。请求超时也在这里；服务推荐的模型比已保存的更新时，这里会提供改用的按钮。

Word、Excel 和 PowerPoint 共用模型列表和当前选择，密钥保存在 macOS 钥匙串或 Windows 凭据管理器。

云端推理需要联网。本机推理使用你已运行的模型 API，安装包包含工作台与桌面集成，模型权重由你自己的推理程序提供。

## 在文档中工作

每个应用只有一个输入框，固定在对话下方。可以从建议开始，也可以直接输入要求。在 Excel 和 PowerPoint 中，助手处理整个工作簿或整份演示稿。在 Word 中，“自动”会根据要求和选区选择操作，“+”旁边的操作按钮可以指定操作。

- **发送时才读取。** 点“发送”时才读取：Excel 读取整个工作簿，PowerPoint 读取整份演示稿，Word 读取选中的内容，或从“+”粘贴的文字。你的消息上会显示读取了什么，结果显示在消息下方。
- **在 Word 中，卡片上的按钮直接写入，** 写入后说明写了什么，可用 Office 撤销。
- **继续修改。** 在输入框中继续提要求，或点卡片下方的“更简短”“更正式”等快速修改。
- **出错时，** 卡片会说明原因并给出解决办法：“更新密钥”打开被拒绝的密钥，“重试”按原来的要求再发一次。
- **提问与追问。** 在 Excel 和 PowerPoint 中，关于工作簿或演示稿的问题直接问。在 Word 中，选中内容后提问，回答根据选中的内容；没有选中内容时直接回答，也能解答插件怎么用；“对话”不读取文档。回答之后继续输入，会连同之前的问答一起发送。

在 Excel 和 PowerPoint 中，助手记得前面说过和改过的内容，并自己决定怎么做：

- “先问我”会列出改动，由你挑选后应用，点一下或者回复“好”都行。“自动编辑”直接修改，并自己一步步做完整个要求。在“+”旁边选择，选好后一直有效。
- 点回答下方的“撤销”，或者说“改回去”，就把那次要求的改动全部还原；你在这之后改过的内容保持原样。
- 处理时显示**思考过程**：读了什么，怎么判断、为什么，哪里重新考虑过，检查的结果怎样。做完后收成一行，点开可以再看。
- 问问题时只回答，“自动编辑”时也一样。

各应用中：

- **Word** 改写、摘要或翻译选中的文字，从一个想法起草，或写报告。改写以修订形式显示，本机核对会列出缺少或新增的数字。“替换选区”和“插入到光标处”会把标题、列表、表格和加粗等格式写入 Word。报告可从“+”添加参考文件（Word、Excel、PPT、PDF、文本），每节注明依据的文件；选“写报告”后打开“先列提纲”，可以先确认各节再写。
- **Excel** 直接说要做什么，例如“整理这张表”“加一列毛利率，并画一张柱形图”“按部门汇总，放到新工作表”“B145 为什么报错？”，然后一直接着说：“改成折线图”“只看 2026 年”。不用先选中什么。助手会回答问题，写数值和公式，加列加行，从别的工作表带入数据，整理，排序，汇总一张或几张工作表，设置格式，按条件标颜色，做图表、表格、下拉选项和新工作表。
  - **数字在本机按全部行计算，** 不靠模型心算：回答里的合计、整理时改了哪些、公式会得出什么。新增的列和汇总都用公式，数据改了会跟着变。回答里提到的单元格可以点。
  - 每项改动都会列出前几格修改前后的内容，看过再应用。改完后它会再看一遍：新出现的错误、丢了引用的公式、该是数字却成了文字的单元格。能改好的自己改好，其余的列出来。
  - “撤销”会还原数值、公式、格式、行列和行的顺序。删掉的工作表无法还原，所以删除工作表总会先问。
  - 每次发送都会把工作簿的内容发给你的模型：小表格完整发送，大表格发送表头、首尾几行和各列的概况。“+”里的“只看选中的单元格”只发送这些单元格。
  - “+”里还有两个专门的工具：为选中的单元格“写公式…”，卡片可以整列填充；“新建表格…”，先检查和修改，再放进新工作表。
  - 不能做数据透视表和宏，不能保护工作表，也不能打印。Mac 上的侧边栏需要 Excel 2021 或 Microsoft 365，较旧的版本保留针对选区的单项操作。
- **PowerPoint** 直接说要做什么，例如“第 3 页太挤了”“把所有标题改成结论句”“在第 5 页后面加一页下一步计划”“哪里没有讲清楚？”，然后一直接着说：它记得前面说过和改过的内容。不用先选操作，助手会看整份演示稿和你选中的内容，自己决定怎么做：回答问题，修改文字、颜色和位置，用卡片、图表、数据看板、流程或对比重做页面（沿用原稿的外观），增加、复制、移动或删除页面，或者做一份完整的演示稿。
  - 新页面在应用之前直接画出来。“撤销”也会还原删除和重做的页。
  - 改完后它会再看一遍：放不下的文字、重叠的对象、不见了的数字、没有出处的数字和说法。能改好的自己改好，其余的列出来。
  - 在一页上选中几个对象后再说，就只改这几个对象，除非你要求更多。
  - 每次发送都会把整份演示稿的文字和版面发给你的模型；很长的演示稿只发要点，要改的页完整发送。图片、备注和批注不发送。只想发送选中的页时，用“+”里的“修改选中的页”。
  - “+”里还有四个专门的工具：带页面规划的“做一份 PPT”（可以在公司模板中生成）、“修改选中的页”、保留原页的“重做选中的页”和“数据图表”。

PowerPoint 的“+”中有“更多工具…”，包含页面工具、工作副本和图表工具：可以跨页查找替换，统一整稿或指定页的背景，把主题应用到打开的演示文稿，套用参考页样式、插页和拆页、刷新原图表及其内嵌工作簿，并按批注和版面问题逐项修改。[PowerPoint 使用说明](docs/POWERPOINT.md)

桌面集成面向 Windows 和 Mac 版 Office。Windows 桌面 Office 交互按人工验收。 [验证记录](docs/TESTING.md) · [下载与安装说明](https://kobe8bryant24lakers.github.io/triobridge-ai/zh-CN.html#install)

## 开发与验证

```sh
npm ci
npm run check
npm run build:installer
npm run verify:installer
```

在与目标系统和芯片相符的机器上打包。安装文件生成在 `dist-install/`。GitHub Pages 发布双语说明和下载链接。

## License

[MIT License](LICENSE).
