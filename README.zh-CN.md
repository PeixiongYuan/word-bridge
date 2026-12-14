# word-bridge

让远程机器上的 Claude Code **直接修改你 Mac 上 Word 里开着的文档**。改动以修订形式立刻出现在你眼前的窗口里，由你逐条接受或拒绝。不替换文件，也不需要关闭重开。

[English](README.md)

![远程主机上的 Claude Code 对话，以及片刻之后 Mac 上 Word 里的同一份文档](docs/demo.png)

*上：远程主机上的 Claude Code 对话，根据一次真实运行的记录排版，有删节。下：Mac 上 Word 窗口的截图，显示这次运行产生的修订、被替换的图片和批注。*

## 为什么做这个

在 Mac 上用 Word 写稿、同时让远程服务器上的 AI 帮忙改，最直接的想法是同步 `.docx` 文件。但这条路走不通：

- 磁盘上的文件被替换后，Word 不会重新加载。窗口里还是旧内容，你下一次保存就把新版本覆盖了。
- 放在 OneDrive 并开启自动保存更糟：实测中 Word 一直没有刷新，而且一打字就把替换进来的文件悄悄覆盖了。
- Word 的实时协作只接受 Word 客户端加入，没有给程序用的接口。

word-bridge 换了个方向：远程的 Claude 不碰文件，只发“把这句改成那句”的指令，由 Word 自己修改它内存里的那份文档。

## 工作原理

```
远程主机上的 Claude Code
   │  调用 MCP 工具，例如 word_replace_text
   ▼
client.py（远程主机上的 stdio MCP 服务）
   │  远程主机上的 Unix 套接字
   ▼
SSH 反向隧道（藏在你已经打开的那条 SSH 连接里）
   │
   ▼
Mac 上的 server.py          核对口令和文档白名单
   │  osascript
   ▼
word_ops.applescript        开启修订、定位文字、改写
   ▼
Microsoft Word              打开的窗口立刻更新
```

隧道里只传指令、文档文本和用来替换的图片。`.docx` 文件本身从不传输。

## 工具

| 工具 | 作用 |
|---|---|
| `word_list_documents` | 列出允许操作的文档，以及是否已在 Word 中打开 |
| `word_read_document` | 按段落返回当前内容，包括未保存的修改 |
| `word_find_text` | 查找一段文字，返回每处的上下文 |
| `word_replace_text` | 以修订模式替换文字（替换为空即删除） |
| `word_insert_text` | 以修订模式在定位文字前后插入 |
| `word_add_comment` | 在一段文字上加批注 |
| `word_format_text` | 把文字设为粗体、斜体、下划线、字体颜色、高亮、上标或下标（或取消），记为格式修订 |
| `word_list_images` | 列出嵌入式图片，以及每张的尺寸和上下方文字 |
| `word_insert_image` | 以修订模式在定位文字旁插入一张新图片 |
| `word_replace_image` | 以修订模式把一张图片整张替换成新图 |
| `word_insert_equation` | 在定位文字旁插入一个真正的 Word 公式，公式用 LaTeX 书写 |
| `word_delete_equation` | 以修订模式删除定位文字旁的公式 |
| `word_format_equation` | 修改某个公式、全部公式，或只修改某种字体部分的字体和/或字号，记为格式修订 |
| `word_list_changes` | 列出待处理的修订和批注 |

所有写入都是修订或批注，署名取自 `config.json`（默认 `Claude`）。桥接从不保存、关闭、打开文档，也从不接受或拒绝修订。

## 环境要求

- 装有 Microsoft Word 的 macOS，`/usr/bin/python3` 为 Python 3.9 或更高
- 一台通过 SSH 连接的远程主机，SSH 开启了连接复用（`ControlMaster`），有 Python 3.9 或更高
- 远程主机上的 Claude Code（其他能启动 stdio 服务的 MCP 客户端应该也可以）

## 安装

**1. 在 Mac 上**

```bash
git clone https://github.com/PeixiongYuan/word-bridge.git
cd word-bridge
scripts/install-mac.sh
```

脚本把代码装到 `~/.word-bridge`，生成访问口令，并按示例创建 `config.json`。然后编辑 `~/.word-bridge/config.json`：

- `allowed_documents`：允许操作的文档。只写文件名（`report.docx`）时，任何同名的已打开文档都算匹配。写完整路径（`~/Documents/paper/report.docx`），或者 Word 为 OneDrive、SharePoint 文档显示的网址，这一条就只对应那一个文件。运行 `/usr/bin/python3 ~/.word-bridge/server.py --list-open` 可以列出每个已打开文档的位置，照样填进来即可。
- `ssh_host`：运行 Claude Code 的那台主机在 `~/.ssh/config` 里的 `Host` 名
- `remote_socket`：隧道在远程主机上的位置（下一步会打印正确的值）

**2. 在远程主机上**（保持已登录状态）：

```bash
scripts/install-remote.sh myserver
```

脚本会复制 `client.py` 和口令，并打印需要在远程项目目录里执行的 `claude mcp add` 命令。

**3. 启动服务**

```bash
/usr/bin/python3 ~/.word-bridge/server.py
```

或者设为每次登录自动启动：

```bash
scripts/install-mac.sh --launch-agent
```

服务第一次访问 Word 时，macOS 可能会询问是否允许它控制 Microsoft Word。

**4. 可选：免去逐次确认**，在远程项目的 `.claude/settings.local.json` 里允许这些工具：

```json
{ "permissions": { "allow": ["mcp__word-bridge__word_read_document", "mcp__word-bridge__word_replace_text"] } }
```

## 格式

`word_format_text` 只改文字的样子，不动文字本身：粗体、斜体、单下划线、字体颜色（任意十六进制 RGB，或恢复为自动）、高亮（Word 的高亮色，或去掉）、上标和下标。每项都可以开或关，一次调用可以同时改几项。

- **选定文字。** `find` 和其他工具一样用来定位段落；`target` 是其中要改格式的那一部分，这样常见词也能借助上下文只选中其中一处。
- **记为修订。** Word 会把它记成格式修订（页边显示"带格式的: 字体: 加粗"之类）。bridge 事后会检查这条修订是否存在。如果 Word 改了格式却没有记录（Word 修订选项里的"跟踪格式"关闭时会这样），结果会给出警告。AppleScript 既读不到也改不了这个选项。
- **读回校验。** 每项格式都会从 Word 读回并与要求比对，文档文字也会与调用前比对。文字已经具备的格式会跳过并在结果中说明。
- **保护。** 公式会被拒绝。引文等域也会被拒绝，因为 Word 或文献管理软件会重新生成域的文字，手动设置的格式会丢失；传入 `allow_field_changes: true` 可以强制修改。

## 图片

`word_insert_image` 和 `word_replace_image` 接收的是远程主机上的文件路径。客户端在那边读取文件并随调用发送；Mac 端服务通过回环地址（`127.0.0.1`）上的一次性地址把图片交给 Word，所以 Mac 上不涉及任何文件权限。

- 默认目标是 **900 dpi 的 PNG**。给 PDF 时按这个分辨率渲染成 PNG（取第一页，远程主机上需要有 `pdftocairo` 或 `pdftoppm`）。给的 PNG 分辨率不足、而旁边有同名 PDF 时，改用该 PDF 渲染；没有同名 PDF 就按原样使用，并在结果里说明。可以用 `dpi` 参数改目标分辨率。
- **插入。** `word_insert_image` 把新图放在定位文字的前面或后面，默认独占一个段落：只在原本没有段落标记的一侧补上段落标记。用图注开头的文字作定位，就能把图放在图注上方。图片保持原始尺寸，超过版心宽度时缩到版心宽度；也可以用 `width_cm` 指定显示宽度。
- **替换。** `word_replace_image` 沿用旧图的显示宽度，高度按新图的比例调整。新图记为插入，旧图以删除修订保留，直到你接受。用 `near_text`（通常取图注开头的文字）或 `word_list_images` 给出的序号指明换哪一张。
- 两者都是带修订的修改。

**Word 保存时可能把图片压小。** 文档没有关闭图片压缩时，Word 保存会把图片降到约 220 ppi；实测中一张 6375 像素宽的图被存成了 440 像素。要保留原始分辨率，需要为这份文档在 Word 的 偏好设置 → 编辑 → 图像大小和质量 中勾选“不压缩文件中的图像”。桥接读不到也改不了这个设置。

## 公式

`word_insert_equation` 以修订模式写入真正的 Word 公式，也就是“插入 > 公式”得到的那种对象。Claude 传入 LaTeX，桥接把它转换成 Word 公式引擎能读的线性格式，由 Word 自己把公式建出来，再把结果读回核对。

- **行内或独立成行。** 默认公式嵌在句子里。加上 `own_paragraph` 后公式独占一个段落，Word 会把它显示为居中的独立公式。
- **支持的 LaTeX 写法。** 分式、根式、上下标、带上下限的求和、连乘和积分、希腊字母和常用符号、重音符、`\text`、`\mathrm`、`\mathbf`、`\mathbb`、`\mathcal`、`\log` 和 `\operatorname` 这类函数、`\left` 与 `\right`、矩阵、`cases` 和 `aligned`。超出这个范围的命令会被拒绝，并在提示里指出是哪一个，不会猜着转换。LaTeX 模式覆盖不到的公式，可以用 `format: "unicodemath"` 直接传 Word 的线性格式。
- **Word 建不出来的公式会被撤回。** Word 建完公式后，如果其中仍有一部分是未转换的原始文字，桥接会把刚写入的内容删掉并报错，文档里不会留下半成品。
- **已有的公式受保护。** 不会往公式里写任何东西：定位文字落在公式内部或跨过公式的修改会被拒绝；紧贴另一个公式插入新公式也会被拒绝，因为 Word 会把两者并成一个。紧跟在公式后面插入的文字，按 Word 的默认行为会被并进公式；桥接改用另一种写法让它保持为普通文字，代价是修订里会多出一个被重新键入的字符。
- **读取。** Word 读出的公式是一串字符，每个结构边界处有一个段落标记，一个简单的分式就会读成三行。公式不超过 40 个的文档，桥接会逐个找出公式，把每个公式显示成一行 `⟦…⟧`。公式更多的文档保持 Word 给出的原样，因为 Word 报告每个公式的位置大约要 50 毫秒。
- **改错。** `word_delete_equation` 删除定位文字旁边的公式。如果那是 Claude 自己插入、你还没有接受的公式，删除后不留修订痕迹。
- **字体和字号。** `word_format_equation` 修改定位文字旁那个公式的字体和/或字号，`all_equations` 则作用于文档中全部公式。`only_font` 只改目前是某种字体的部分，例如把用 DejaVu Math TeX Gyre 输入的公式改成 Cambria Math，其余不动。`dry_run` 只列出公式用了哪些字体、会改哪些，不做修改。修改记为格式修订；已经是目标字体的部分不动，已被修订删除的公式跳过。请用数学字体（Cambria Math、STIX Two Math 等）：如果用 Times New Roman 这类正文字体，Word 仍会用数学字体绘制字母、运算符和结构。字体设在 Word 用于西文的字体槽，公式正是按这个字体绘制的，所以 Word 归为亚洲文字的 ×、≥ 等符号也一并生效。文档的默认公式字体（公式选项）无法通过 Word 的脚本接口修改，结果中会报告它。

不支持：公式编号、原地修改公式、直立粗体（`\mathbf` 和 `\boldsymbol` 都显示为粗斜体）。读回核对能确认公式的位置，以及 Word 已把整个公式建出来；它确认不了公式的排版是否正确，所以新公式请在 Word 里看一眼。

## 引文和其他域

用文献管理软件写的稿件里到处是域：每条引文背后藏着几千字符的隐藏代码，参考文献列表本身也是一个大域。桥接这样处理它们：

- 引文旁边的文字可以改，引文仍然是可更新的域。替换的范围跨过引文时，只要新文字原样保留引文显示的内容（编号或标签），改动会拆成引文两侧各自独立的修订。
- 插入的文字不会落进域里。紧挨引文时，会放在域的前面或后面。
- 会改写或删除域的修改，以及落在域显示内容之内的修改（参考文献列表、目录、交叉引用、超链接），一律拒绝。确实要这样做时，给 `word_replace_text` 传 `allow_field_changes: true`。
- 每次写入核对两次。写之前，把算出的位置上的文字读回来，与要改的文字比对；写之后，再把全文读一遍，与预期结果比对。工具返回的结果里会给出这段文字现在的样子，两者不一致时给出警告。

## SSH 隧道

服务会自己维持反向隧道。它只复用你已经打开的 SSH 主连接；主连接不在时什么也不做，绝不自己发起登录。这对需要动态口令的主机很重要：你重新登录之后，隧道大约 30 秒内自动恢复。

SSH 配置里需要为这台主机开启连接复用，例如：

```
Host myserver
    ControlMaster auto
    ControlPath ~/.ssh/sockets/%r@%h-%p
    ControlPersist 8h
```

## 安全模型

- Mac 端和远程端都是只有你本人可访问的 Unix 套接字（`0700` 目录里的 `0600` 文件）。在共享的登录节点或计算节点上，其他用户连不上。
- 每条连接必须先出示口令，否则直接断开。
- 只有写在 `allowed_documents` 里、并且此刻在 Word 里打开的文档才能被读取或修改。条目写成路径或网址时只放行那一个文件，同名的其他文件会被拒绝。
- 所有写操作记入 `~/.word-bridge/audit.log`。
- 替换图片期间，图片在 `127.0.0.1` 的随机端口、一次性随机路径下提供，Word 取走后立即关闭。
- 远程的 Claude 能读到白名单文档的文字内容，不想让它看到的文档不要加进白名单。

## 局限

- **不能改表格结构和版式。** 表格读出来是展平的文字。图片可以整张插入或替换，不能裁剪或移动，并且只支持嵌入式图片，不支持浮动图片。
- **公式只能整个插入或删除。** 不能原地修改，也不能加编号；公式超过 40 个的文档，Claude 读到的文字里公式不会被归并显示。
- **严格匹配。** 定位文字必须逐字符一致且唯一，否则拒绝执行。定位文字的边缘带有脚注标记或已有修订时，复核可能不通过，这时桥接不做任何修改。
- **同一个文件名只能打开一份。** Word 的脚本接口无法分别操作两个同名的已打开文档，它会把两者都解析成同一份。所以同名文档同时打开时，桥接拒绝操作这个文件名，直到关掉其中一份。之后 Word 可能还需要把剩下那份关掉重开，脚本才能重新找到它；遇到这种情况桥接会明确提示。
- **署名靠临时切换 Word 用户名实现**，每次写入时切换、写完恢复。恰好在那一瞬间你也在打字的话，那几个字可能被记到 Claude 名下。
- **读取不含已被修订删除的文字**，相当于接受全部修订之后的样子。
- **只在一套环境上测试过：** Word for Mac 16.114 和 16.115、macOS 上的 OpenSSH 10、Linux 远程主机、Claude Code 2.1。不支持 Windows 版 Word（桥接用的是 AppleScript）。

## 排查问题

- 在远程主机上运行 `python3 ~/.word-bridge/client.py --ping`，整条链路正常时输出 `ok`。
- Mac 上的 `~/.word-bridge/server.log` 会记录隧道状态（`up`、`no-master`、`forward-failed`）。
- 远程主机拒绝 Unix 套接字转发时，说明它的 `sshd` 关闭了 `AllowStreamLocalForwarding`。

## 许可证

MIT
