> 本文件属于 Word自动化大师-增长飞轮AI，供 AI 按需加载。

# 01 环境搭建与 docx 结构原理

## 本文目录

1. 本文怎么用与分工表
2. 环境搭建：Python、虚拟环境、python-docx、版本检查、安装失败怎么办
3. docx 到底是什么：一个 zip 包与它的部件清单
4. document.xml 入门：body、段落、run、表格、节
5. python-docx 对象模型：对象与 XML 元素的对应关系
6. 最小可运行脚本：新建、写入、保存、回读
7. 脚本手册一：docx_inspect.py（零依赖体检）
8. 脚本手册二：docx_make_minimal.py（零依赖手写最小 docx）
9. 打开已有文档的注意事项
10. 与 Word、WPS 的兼容概览
11. 常见误区
12. 核对日期与来源
13. 边界与合规提示

实测环境说明（本文所有输出摘要都来自真实运行）：macOS，Python 3.14.7，python-docx 1.2.0，lxml 6.1.3，运行日期 2026-11-15。本机没有 Word、WPS、LibreOffice，因此本文不声称在任何办公软件里验证过显示效果；其他版本的差异一律以「所装版本和官方最新文档为准，需人工复核」处理。Python 3.8 兼容性只靠不使用新语法把关，未在 3.8 实机验证。

---

## 1. 本文怎么用与分工表

### 1.1 一句话定位

本技能只管「用 Python 代码操作 docx 文件本身」：写脚本创建文档、读取已有文档、批量改文件、查报错。用户通常是会一点 Python 的办公人员、数据与运维人员、开发者，也可能是完全不会编程、只想让 AI 给一个能跑的脚本的人。

### 1.2 分工表（遇到下列问题先转交，再决定要不要继续）

| 用户问的是 | 谁管 | 本技能的做法 |
| :--- | :--- | :--- |
| Word 或 WPS 里菜单怎么点、VBA 宏怎么写、目录怎么在软件里更新 | Word大师-增长飞轮AI | 不教菜单点法与 VBA，只讲 Python 代码路线 |
| 几十上百页长文档的整体版式、样式体系、多级列表、题注交叉引用 | 长文档排版大师-增长飞轮AI | 可以写脚本设样式与页码，版式参数以用户或单位规范为准 |
| 按 Excel 或 CSV 名单批量生成一批合同、证书、通知并校验打包 | 文档批量生成与模板填充大师-增长飞轮AI | 只讲占位符怎么在 python-docx 里正确替换，不做整条出件流水线 |
| docx 与 pdf、md、html 互转 | 文档格式转换大师-增长飞轮AI | 只处理 docx 本身，转 PDF 只在 06 文件里说明常见做法 |
| 选哪种字体好看、字体能不能商用 | 中文字体搭配顾问-增长飞轮AI | 只讲怎么把指定字体用代码设上、设不上怎么办 |

### 1.3 三类读者怎么读本文

- 完全不会编程：只读第 2 节装环境、第 6 节最小脚本、第 7 节运行体检脚本，其余按需。你只需要会在终端里敲命令、会复制粘贴。
- 会一点 Python：重点读第 3、4、5 节，理解 docx 的结构，后面所有「为什么设不上」「为什么替换不了」都从这里推出来。
- 开发者：第 5 节关于对象与 XML 元素的对应、私有成员的使用风险，以及第 7、8 节两个零依赖脚本的源码，可以直接拿去改。

### 1.4 AI 助手使用本文的顺序

1. 先确认用户要「创建、读取、还是修改已有文件」（最多再问一个问题：本机能不能运行 Python、有没有装 python-docx）。缺信息时按默认值出方案并说明假设。
2. 能用零依赖脚本解决的（体检、读文字、查批注修订），优先给零依赖脚本，不让用户为一个小需求装库。
3. 给脚本时一并给：运行命令、输出路径、自检方法（用 docx_inspect.py 或 python-docx 回读）。
4. 默认不覆盖用户原文件，所有示例都写到新文件。

---

## 2. 环境搭建

### 2.1 用户原话：「用 Python 怎么生成一个 Word 文档」「python-docx 怎么装」

先确认三件事：有没有 Python、版本够不够、装库的地方对不对。

#### 第一步：检查 Python 版本

在终端（macOS 用「终端」，Windows 用 PowerShell 或命令提示符）里执行：

```bash
python3 --version
```

Windows 上常见写法是 `py -3 --version` 或 `python --version`。本文给出的两个零依赖脚本使用的是 Python 3.8 及以上都能认的语法；python-docx 自己对 Python 版本的要求以所装版本的官方说明为准。本机实测输出：

```text
Python 3.14.7
```

如果提示找不到命令，说明还没装 Python：先去 Python 官方发布渠道安装一个 Python 3 版本，安装完成后重新打开终端再试。Windows 安装时注意勾选「加入 PATH」之类的选项（具体界面文字以安装程序为准）。

#### 第二步：建虚拟环境（推荐，不推荐直接装进系统 Python）

虚拟环境就是给这个项目单独开一个装库的房间，装坏了删掉房间重来，不影响系统和别的项目。

macOS 或 Linux：

```bash
python3 -m venv ~/venvs/docx
source ~/venvs/docx/bin/activate
```

Windows（PowerShell，未在 Windows 实机验证，以所装 Python 的说明为准）：

```powershell
py -3 -m venv $HOME\venvs\docx
$HOME\venvs\docx\Scripts\Activate.ps1
```

激活成功后，终端提示符前面会出现 `(docx)` 之类的前缀。以后每次新开终端都要重新激活一次，或者直接用虚拟环境里的 python 的完整路径运行脚本，例如：

```bash
~/venvs/docx/bin/python 脚本.py
```

不想激活时，这种写法最稳，也最适合写进给用户的说明里，因为不依赖「当前终端有没有激活」。

#### 第三步：安装 python-docx

在已激活的虚拟环境里：

```bash
pip install python-docx
```

网络慢或失败时，使用你所在环境已经配置好的镜像源或公司内部源（具体地址由你的环境决定，本文不写网址）。如果在公司内网，找管理员确认可用的软件源。

装好后，检查版本有三种方法，任选其一：

```bash
pip show python-docx
python -c "import docx; print(docx.__version__)"
python -c "from importlib.metadata import version; print(version('python-docx'), version('lxml'))"
```

本机实测第三条的输出：

```text
1.2.0 6.1.3
```

安装时 pip 还会顺带装上 lxml（解析 XML 的库）和 typing_extensions，这是 python-docx 声明的依赖，本机 `pip show` 显示 `Requires: lxml, typing_extensions`。

#### 常见安装失败与处理

| 现象 | 常见原因 | 处理 |
| :--- | :--- | :--- |
| `pip: command not found` | 没激活虚拟环境，或 pip 不在 PATH | 用 `python3 -m pip install python-docx`，这个写法不依赖 pip 命令本身 |
| 权限相关报错 | 想装进系统目录 | 改用虚拟环境；不要用管理员权限硬装 |
| 下载超时 | 网络慢或被拦截 | 换你环境已配置的镜像源；公司网络找管理员 |
| 装 lxml 时编译失败 | 当前 Python 版本没有现成的 lxml 安装包，需要现场编译 | 换一个较常见的 Python 版本再建虚拟环境；或查看 lxml 官方对该 Python 版本的说明，以官方最新文档为准 |
| 装完 `import docx` 报 ModuleNotFoundError | 装进了 A 环境，运行用的是 B 环境 | 用 `which python3`（Windows 用 `where python`）与 `pip --version` 对照路径是否同一个环境 |

最后一行是最高频的问题，原因是电脑上常有多个 Python 并存。判断方法：`pip --version` 会打印它属于哪个 Python，和你运行脚本的 python 必须是同一个。

### 2.2 路径含中文与空格：「脚本总找不到文件」

用户原话：路径带中文和空格，脚本总找不到文件。

- 在终端里，含空格的路径必须加引号：`python3 docx_inspect.py "我的 合同.docx"`。不加引号时终端会把它拆成两个参数。
- Python 3 默认能处理中文路径，不需要自己编码转换。问题多半出在引号、当前目录不对、或文件扩展名被系统隐藏（实际是 `报告.docx.docx`）。
- 排查三步：先在终端里 `ls`（Windows 用 `dir`）看当前目录；再用完整路径；最后检查扩展名。
- 本文的两个脚本都在本机用「带 空格 中文目录/最小 文档.docx」这类路径实测通过。

### 2.3 不装任何库能做什么

本文第 7、8 节的两个脚本只用 Python 标准库（zipfile、xml.etree、argparse 等），不需要 pip 安装任何东西，不联网，也不需要任何 API Key。能做体检、读文字、手写最小 docx。真正要大量生成、编辑文档时，再装 python-docx。

建议顺序：先用零依赖脚本体检用户给的文件，确认它是合法 docx，再决定要不要装库。

---

## 3. docx 到底是什么

### 3.1 用户原话：「docx 到底是个什么文件，能不能不装库就读」

docx 是一个 zip 压缩包，里面装的是一批 XML 文件和图片。把扩展名改成 `.zip` 就能用解压软件打开。这条结论可以直接动手验证，用任何系统自带的解压方式，或者下面的命令（macOS 与 Linux）：

```bash
unzip -l "带 空格 中文目录/最小 文档.docx"
```

本机用第 8 节脚本生成的最小 docx，实测输出：

```text
Archive:  带 空格 中文目录/最小 文档.docx
  Length      Date    Time    Name
---------  ---------- -----   ----
      557  11-15-2026 01:18   [Content_Types].xml
      298  11-15-2026 01:18   _rels/.rels
      283  11-15-2026 01:18   word/_rels/document.xml.rels
      470  11-15-2026 01:18   word/document.xml
      516  11-15-2026 01:18   word/styles.xml
---------                     -------
     2124                     5 files
```

只有 5 个部件。这是能让 python-docx 打开并读到文字的最小集合。而 python-docx 新建一个空文档再保存，则带出 17 个部件（本机实测，含主题、字体表、编号、自定义 XML 等），体积约 36 KB，其中大头是 styles.xml 与 stylesWithEffects.xml。

不装库读 docx 的做法：用 zipfile 打开，读 `word/document.xml`，用 xml.etree 解析，遍历 `w:t` 元素拼文字。这正是本文 docx_inspect.py 的做法。

### 3.2 部件清单与各自管什么

| 部件路径 | 作用 | 缺失会怎样 |
| :--- | :--- | :--- |
| `[Content_Types].xml` | 登记每种部件的内容类型，相当于「目录与说明书」 | 软件打不开，python-docx 报 KeyError |
| `_rels/.rels` | 包级关系：指出主文档是哪个文件 | 找不到主文档 |
| `word/document.xml` | 正文：段落、表格、节设置 | 不是 docx |
| `word/_rels/document.xml.rels` | 正文引用的外部部件：样式、页眉页脚、图片、批注、超链接 | 引用断裂，图片和页眉丢失 |
| `word/styles.xml` | 样式定义与文档默认格式 | 样式名找不到；字体、字号走软件默认 |
| `word/numbering.xml` | 项目符号与编号的定义 | 列表样式失效 |
| `word/settings.xml` | 文档设置，如兼容模式、是否跟踪修订 | 取默认设置 |
| `word/fontTable.xml` | 字体表，记录文档用过的字体信息 | 一般不影响打开 |
| `word/theme/theme1.xml` | 主题：配色与主题字体 | 主题字体引用落空，走默认字体 |
| `word/header1.xml`、`word/footer1.xml` 等 | 页眉页脚内容，数量随节与首页、奇偶页设置变化 | 页眉页脚缺失 |
| `word/comments.xml` | 批注 | 批注缺失 |
| `word/media/` | 图片等二进制资源 | 图片缺失 |
| `docProps/core.xml`、`docProps/app.xml` | 标题、作者、创建与修改时间等属性 | 不影响正文 |

这张表里「缺失会怎样」一列是原则性说明，具体软件如何容错以实际软件版本为准。

### 3.3 python-docx 新建文档的真实部件

本机 python-docx 1.2.0 新建后保存的 docx，用 docx_inspect.py 读到的部件清单（节选前 17 项）：

```text
[Content_Types].xml
_rels/.rels
docProps/core.xml
docProps/app.xml
word/document.xml
word/_rels/document.xml.rels
word/styles.xml
word/stylesWithEffects.xml
word/settings.xml
word/webSettings.xml
word/fontTable.xml
word/theme/theme1.xml
customXml/item1.xml
customXml/_rels/item1.xml.rels
customXml/itemProps1.xml
word/numbering.xml
docProps/thumbnail.jpeg
```

两个值得注意的事实，都来自本机实测，对后面的排障很有用：

1. 新建文档用的是 python-docx 自带的默认模板。这个模板的页面是 Letter（宽 21.59 厘米、高 27.94 厘米），而国内常用的是 A4（21 厘米乘 29.7 厘米）。如果用户要 A4，必须自己设置纸张大小，后面 03 文件会给脚本。
2. 默认模板的 styles.xml 里有 164 个样式，标题类样式使用主题字体与蓝色（Heading 1 的颜色是 365F91）。这是「标题明明改了字体还是蓝色英文风格」的根源，详见 02 文件。

另外一个细节：访问 `Document.comments` 这类属性会让 python-docx 在包里补建 `word/comments.xml`。本机对比实测：只新建并保存的文档没有该部件，访问过 `hasattr(d, "comments")` 之后保存的文档出现了 `word/comments.xml`。所以「文档里有 comments.xml」不一定说明原作者写过批注，判断是否有批注要看里面有没有 `w:comment` 元素，docx_inspect.py 的批注数就是这么数的。

### 3.4 docx、doc、docm、dotx 的区别

| 扩展名 | 含义 | python-docx 能不能处理 |
| :--- | :--- | :--- |
| `.docx` | 基于 XML 的 Word 文档，zip 包 | 可以 |
| `.doc` | 旧版二进制格式，不是 zip | 不可以，需先在软件里另存为 .docx |
| `.docm` | 允许包含宏的 docx | 不在本技能范围，不处理带宏文档 |
| `.dotx` | Word 模板 | 内部结构与 docx 相近，但内容类型不同，直接用 python-docx 打开是否可行以所装版本和官方最新文档为准 |
| `.wps` | WPS 自有格式 | 不处理，先在 WPS 里另存为 .docx |

本机实测：把一个不存在的 `旧文件.doc` 交给 `Document()`，抛出 `PackageNotFoundError: Package not found at '旧文件.doc'`。注意这个报错并不专指旧格式，路径写错同样是这个报错，排查时要先确认文件存在，再判断是不是格式问题（06 文件展开）。

---

## 4. document.xml 入门

### 4.1 用户原话：「我想看看 Word 里一段话在文件里长什么样」

下面是本机用第 8 节脚本生成的最小文档的 `word/document.xml` 原文（实测，命名空间声明省略为 `...`）：

```xml
<w:document xmlns:w="...">
  <w:body>
    <w:p><w:r><w:t xml:space="preserve">第一段：你好</w:t></w:r></w:p>
    <w:p><w:r><w:t xml:space="preserve">Second 123</w:t></w:r></w:p>
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>
```

读法：

| 元素 | 全称含义 | 说明 |
| :--- | :--- | :--- |
| `w:body` | 正文 | 所有内容的容器 |
| `w:p` | paragraph 段落 | 一个回车一段 |
| `w:r` | run 文字块 | 一段里格式相同的连续文字 |
| `w:t` | text 文字 | 真正的文字内容；开头或结尾有空格时要写 `xml:space="preserve"` |
| `w:tbl`、`w:tr`、`w:tc` | 表格、行、单元格 | 单元格里面还是段落 |
| `w:sectPr` | 节属性 | 纸张、页边距、页眉页脚引用；放在 body 末尾表示最后一节 |
| `w:pPr`、`w:rPr` | 段落属性、文字属性 | 分别放在 p 与 r 的开头，描述格式 |

单位换算（实测验证）：`w:pgSz` 的 11906 与 16838 的单位是 twips（二十分之一磅，一英寸 1440 twips）。11906 除以 567 约等于 21.0 厘米，16838 除以 567 约等于 29.7 厘米，正是 A4。页边距 1440 是 1 英寸，约 2.54 厘米；1800 约 3.17 厘米。docx_inspect.py 输出的页面设置就是用这个公式换算的。

### 4.2 一段话为什么会被拆成多个 run

run 是「格式相同的连续文字」。只要中间有一点格式变化，就会拆开。常见拆分原因：

- 局部加粗、变色、换字体。
- 输入法在输入中途提交文字、粘贴操作、拼写或语法检查的标记。
- 文字被修订、批注、书签、超链接的边界切开。
- 域（页码、目录、交叉引用）由多个 run 拼成。

本机实测：用 python-docx 连续加 5 个 run，`段落.text` 读出来是完整的 `尊敬的{{姓名}}先生`，但 XML 是 5 个 `w:r`：

```xml
<w:p><w:r><w:t>尊敬的</w:t></w:r><w:r><w:t>{{</w:t></w:r><w:r><w:t>姓名</w:t></w:r><w:r><w:t>}}</w:t></w:r><w:r><w:t>先生</w:t></w:r></w:p>
```

后果是：如果拿 `run.text` 逐个去替换 `{{姓名}}`，一个 run 里根本凑不出完整的占位符，替换不上。这是 05 文件的核心问题，本文只需要记住：**读段落全文用 `paragraph.text`，但改文字不能简单地对 `paragraph.text` 赋值，因为赋值会把所有 run 合并成一个，丢掉局部格式。**

### 4.3 样式引用：pStyle 与 rStyle

段落通过 `w:pPr` 里的 `w:pStyle w:val="Heading1"` 引用样式，文字通过 `w:rPr` 里的 `w:rStyle` 引用字符样式，表格用 `w:tblStyle`。这里的 `w:val` 是样式 **ID**，不是显示名。同一个样式有两个名字：

- 样式 ID：如 `Heading1`，是 XML 里的引用键，不带空格。
- 样式名：styles.xml 里 `w:name` 的值，如 `heading 1`（小写）。python-docx 对内置样式名做了大小写映射，所以在 python-docx 里写 `Heading 1` 能找到它，写中文「标题 1」找不到。本机实测：

```text
Heading 1  -> 找到，style_id=Heading1
heading 1  -> 找到
标题 1     -> KeyError "no style with name '标题 1'"
正文       -> KeyError "no style with name '正文'"
```

这是 KeyError 的最高频来源，处理方法见 02 文件。另外，如果文档本身是别的工具生成的最小文档，样式表里可能只有 Normal 一个样式。本机用第 8 节脚本生成的最小文档，`add_heading` 会抛 `KeyError: "no style with name 'Heading 1'"`，`add_paragraph(style="List Bullet")` 同理。

### 4.4 字体属性 rFonts 的四个属性

字体写在 `w:rFonts` 上，有四个与字符类别对应的属性：

| 属性 | 管哪类字符 |
| :--- | :--- |
| `w:ascii` | 基本拉丁字母与数字 |
| `w:hAnsi` | 其他西文字符（扩展拉丁、部分符号） |
| `w:eastAsia` | 中日韩等东亚文字，即汉字 |
| `w:cs` | 复杂文种（阿拉伯文、希伯来文等） |

另外还有四个主题字体属性：`asciiTheme`、`hAnsiTheme`、`eastAsiaTheme`、`cstheme`，值如 `majorHAnsi`、`minorEastAsia`，表示「用主题里的某个字体」。同一元素上主题属性与具体字体名并存时哪个生效，按 OOXML 规范主题属性优先，以软件实际显示为准。这是中文字体设不上的根源，在 02 文件里用对照实验展开。

### 4.5 用 xml.etree 读一段文字（最小示例）

命名空间在 xml.etree 里必须写成花括号形式：

```python
import zipfile
import xml.etree.ElementTree as ET

W = "{" + "http" + "://schemas.openxmlformats.org/wordprocessingml/2006/main" + "}"
with zipfile.ZipFile("报告.docx") as zf:
    root = ET.fromstring(zf.read("word/document.xml"))
for p in root.iter(W + "p"):
    print("".join(t.text or "" for t in p.iter(W + "t")))
```

注意三点：W 命名空间后面的 URI 是固定字符串，不会联网；`root.iter` 是遍历全部后代，嵌套在表格里的段落也会被遍历到；这个简易读法不处理制表符 `w:tab` 与换行 `w:br`，完整版见 04 文件的 docx_extract_text.py。

### 4.6 小实验：亲眼看一遍

1. 用第 8 节脚本生成一个最小 docx。
2. 用 `unzip -p 文件.docx word/document.xml` 打印正文，和上面的原文对照。
3. 用 python-docx 的 `Document("文件.docx")` 打开，打印 `[p.text for p in d.paragraphs]`，应得到 `['第一段：你好', 'Second 123']`（本机实测通过）。

---

## 5. python-docx 对象模型

### 5.1 对象与 XML 元素的对应关系

| python-docx 对象 | 获取方式 | 对应 XML | 常用属性与方法 |
| :--- | :--- | :--- | :--- |
| `Document` | `Document(路径)` 或 `Document()` | `w:document` | `paragraphs`、`tables`、`sections`、`styles`、`core_properties`、`add_paragraph()`、`add_heading()`、`add_table()`、`add_picture()`、`add_section()`、`save()` |
| `Paragraph` | `doc.paragraphs[i]` | `w:p` | `text`、`runs`、`style`、`paragraph_format`、`add_run()` |
| `Run` | `paragraph.runs[i]` | `w:r` | `text`、`font`、`bold`、`italic`、`underline`、`style` |
| `Table` | `doc.tables[i]` | `w:tbl` | `rows`、`columns`、`cell(行, 列)`、`style` |
| `_Row`、`_Cell` | `table.rows[i]`、`table.cell(r, c)` | `w:tr`、`w:tc` | `cells`、`text`、`paragraphs` |
| `Section` | `doc.sections[i]` | `w:sectPr` | `page_width`、`page_height`、`left_margin`、`orientation`、`header`、`footer` |
| `Styles` 与 `Style` | `doc.styles` | `w:styles` 与 `w:style` | `doc.styles["Normal"]`、`font`、`paragraph_format`、`base_style` |

本机 1.2.0 实测，`Document` 对象上公开的名字包括：`add_comment`、`add_heading`、`add_page_break`、`add_paragraph`、`add_picture`、`add_section`、`add_table`、`comments`、`core_properties`、`element`、`inline_shapes`、`iter_inner_content`、`paragraphs`、`part`、`save`、`sections`、`settings`、`styles`、`tables`。没有 `add_page_field`（页码域接口）；03 文件会给用 XML 插入页码域的脚本。这些结论只对所装的 1.2.0 成立，其他版本以所装版本和官方最新文档为准，可用 `dir(doc)` 自己核对。

### 5.2 一个重要事实：paragraphs 与 tables 是分开的

`doc.paragraphs` 只包含顶层段落，不包含表格里的段落；`doc.tables` 只包含顶层表格。两者分开读会丢失它们在文档中的先后顺序。本机 1.2.0 实测，`Document.iter_inner_content()` 能按文档顺序产出段落与表格：

```text
按顺序: ['Table', 'Paragraph']
```

用法在 04 文件展开。老版本是否有这个方法，以所装版本为准。

### 5.3 私有成员：能不用就不用

python-docx 的对象里常有以下划线开头的成员，例如 `paragraph._p`、`run._r`、`doc.element`，它们是底层 lxml 元素。本机实测：

```text
Paragraph  CT_P  p  r        # type(p), type(p._p), 标签名, run 的标签名
CT_Document document body
```

规则（写进脚本注释里）：

1. 公开接口能做的事一律用公开接口。
2. 公开接口做不到的事（东亚字体、字符缩进、边框底纹、域代码），才用 `_p`、`_r`、`element` 配合 `docx.oxml.ns.qn` 与 `OxmlElement` 写 XML。
3. 用了私有成员的函数，在文档字符串里写明「依赖 python-docx 内部实现，升级版本后需回归测试」。
4. XML 子元素的顺序在规范里有要求（例如 `w:rPr` 里的子元素顺序），能用 `get_or_add_xxx` 之类的方法就不要自己 `append`，否则可能写出软件不认的顺序。02 文件的 cn_font_tools.py 就是用 `get_or_add_rPr` 与 `get_or_add_rFonts` 来写的。

### 5.4 新建与打开的区别

| | 新建 `Document()` | 打开 `Document("路径")` |
| :--- | :--- | :--- |
| 来源 | python-docx 自带默认模板 | 你给的文件，沿用它的样式、页面、页眉页脚 |
| 页面 | Letter 尺寸（实测宽 21.59 厘米） | 沿用原文件 |
| 样式 | 164 个样式齐全 | 以原文件为准，可能很少，导致 KeyError |
| 作者属性 | 实测 `core_properties.author` 为 `python-docx`，创建时间是模板的旧日期（实测 2013-12-23） | 沿用原文件 |
| 保存 | 保存到哪里就写到哪里 | 保存到同一路径会直接覆盖，无任何提示 |

最后一行已实测：对 `exp_fmt.docx` 打开后追加一段并保存到同一路径，没有任何确认，文件大小从 37420 变成 37429 字节。所以任何「修改已有文件」的脚本，默认都要另存新文件，并拒绝覆盖。

建议在新建文档后顺手设置属性，避免交付出去的文件作者显示为 python-docx：

```python
d.core_properties.author = "示例作者"
d.core_properties.title = "示例标题"
```

### 5.5 打开失败的报错样子（本机实测）

| 做法 | 报错 |
| :--- | :--- |
| 路径写错或文件不存在 | `PackageNotFoundError: Package not found at '...'` |
| 文件不是 zip（如文本文件改了扩展名、空文件） | 同样是 `PackageNotFoundError` |
| zip 里缺 `[Content_Types].xml` | `KeyError: "There is no item named '[Content_Types].xml' in the archive"` |
| 保存到不存在的目录 | `FileNotFoundError: [Errno 2] No such file or directory: ...` |
| 往文本里塞控制字符（如 `\x0b`） | `ValueError: All strings must be XML compatible: Unicode or ASCII, no NULL bytes or control characters` |

制表符 `\t` 与换行 `\n` 在 python-docx 1.2.0 里不会报错，会被转成 `w:tab` 与 `w:br`（本机实测一个 run 里出现了 3 个子元素）。更多报错在 06 文件。

---

## 6. 最小可运行脚本

### 6.1 用户原话：「我不会编程，你直接给我一个能跑的脚本」

保存为 `最小示例.py`，用虚拟环境里的 python 运行：

```python
import sys
from pathlib import Path
from docx import Document

out = Path("输出") / "最小示例.docx"
if out.exists():
    sys.exit("错误：输出文件已存在，请换文件名，避免覆盖。")
out.parent.mkdir(exist_ok=True)

doc = Document()
doc.add_paragraph("你好，这是用 Python 生成的第一份文档。")
doc.save(str(out))

back = Document(str(out))
print("回读段落：", [p.text for p in back.paragraphs])
print("已生成：", out.resolve())
```

运行命令：

```bash
~/venvs/docx/bin/python 最小示例.py
```

成功的判断：终端打印 `回读段落： ['你好，这是用 Python 生成的第一份文档。']` 并给出输出文件的完整路径；用 `docx_inspect.py` 体检得到段落数 1。这里没有设置东亚字体，字体处理见 02 文件；也没有设置 A4，因为默认模板是 Letter。

### 6.2 易错点

- 运行脚本时当前目录不同，`输出` 目录会建在不同位置，所以最后打印了完整路径。
- 不要把脚本命名为 `docx.py`，会遮蔽真正的 docx 库，导致 `import docx` 导入到自己。同理不要用 `lxml.py`、`zipfile.py` 这类标准库或第三方库同名文件名。
- 保存前文件如果正在被 Word 或 WPS 打开，可能保存失败（06 文件展开）。

---

## 7. 脚本手册一：docx_inspect.py（零依赖体检）

### 7.1 用户原话：「这个 Word 打不开」「帮我看看这个文件里到底有什么」

用途：不装任何库，体检一个 docx：是不是合法 zip、有哪些部件、顶层段落与表格数量、样式与字体使用（含东亚字体与主题字体）、页眉页脚、批注、修订、图片数量、纸张与页边距。只读，不修改原文件。

### 7.2 运行方式

把第 7.5 节的代码保存为 `docx_inspect.py`，在终端运行：

```bash
python3 docx_inspect.py 报告.docx
python3 docx_inspect.py "我的 合同.docx" --format json
python3 docx_inspect.py --selftest
```

| 参数 | 含义 |
| :--- | :--- |
| `path` | 要体检的 .docx 路径，含空格或中文要加引号 |
| `--format md\|json` | 输出格式，默认 md；json 方便别的脚本继续处理 |
| `--selftest` | 内置自测：自造一个带样式、字体、表格、批注、修订的小文件，核对 7 项数字，再用坏文件验证会报错 |
| `--version`、`--help` | 版本与帮助 |

退出码：

| 码 | 含义 |
| :--- | :--- |
| 0 | 成功 |
| 1 | 自测失败 |
| 2 | 参数错误（没给路径、扩展名不是 .docx、`--format` 取值非法） |
| 3 | 文件不存在或没有读取权限 |
| 4 | 不是合法 docx（不是 zip、缺 `word/document.xml`、XML 损坏） |

所有错误都按「错误：原因。下一步：怎么做」输出到标准错误，所以可以放心用在批处理里判断退出码。

### 7.3 实测记录（本机真跑，Python 3.14.7，隔离模式 `python3 -I`，没有安装 python-docx 的系统解释器）

自测与各类异常：

| 用例 | 命令要点 | 结果 |
| :--- | :--- | :--- |
| 自测 | `--selftest` | 自测通过，退出码 0 |
| 正常，路径含空格与中文 | `"带 空格 中文目录/最小 文档.docx"` | 输出体检报告，退出码 0 |
| 缺参数 | 不带任何参数 | 退出码 2，提示「没有给 docx 路径」 |
| 非法取值 | `--format yaml` | argparse 报 invalid choice，退出码 2 |
| 扩展名不对 | `旧文件.doc` | 退出码 2，提示先另存为 .docx |
| 文件不存在 | `没有.docx` | 退出码 3，提示检查路径与引号 |
| 文本文件冒充 | 内容是 hello 的 `假的.docx` | 退出码 4，提示不是合法 zip |
| 空文件 | 0 字节 `空文件.docx` | 退出码 4 |
| zip 里缺正文 | 只有 hello.txt 的 zip | 退出码 4，提示缺少 word/document.xml |
| 正文 XML 损坏 | `word/document.xml` 内容为未闭合标签 | 退出码 4，提示部件不是合法 XML |

对 5 部件最小文档的体检输出（节选，实测）：

```text
# docx 体检：最小 文档.docx

- 大小：1782 字节；部件 5 个；run 2 个；文字字符 16
- 顶层段落 2；顶层表格 0；全文表格（含嵌套）0
- 页眉部件 0；页脚部件 0；批注 0；图片文件 0
- 修订标记：无
- 页面设置：宽(cm)=21.0；高(cm)=29.7；方向=portrait；上(cm)=2.54；下(cm)=2.54；左(cm)=3.17；右(cm)=3.17；节数=1
```

对 python-docx 生成的含页眉页脚、批注、表格、图片的演示文档做交叉验证。python-docx 回读得到：3 个段落、1 个表格、1 个内嵌图片、1 条批注、页眉文字正确；docx_inspect.py 体检得到：顶层段落 3、表格 1、页眉部件 1、页脚部件 1、批注 1、图片文件 1、纸张宽 21.0 乘高 29.7 厘米。两种方法数字一致。样式使用部分的实测输出：

```text
| 段落 | Heading1 | heading 1 | 1 |
| 字符 | CommentReference | (styles.xml 中未定义) | 1 |
| 表格 | TableGrid | Table Grid | 1 |
```

第二行说明：python-docx 1.2.0 添加批注时在正文里引用了 `CommentReference` 字符样式，而默认模板的 styles.xml 里没有定义它。体检脚本把这种「引用了但没定义」如实标出，软件打开时如何处理以实际软件版本为准，需人工复核。

### 7.4 读报告的方法

- **顶层段落数**与 python-docx 的 `len(doc.paragraphs)` 对应；**全文表格数（含嵌套）**大于顶层表格数，说明存在嵌套表格。
- **字体使用**里「样式层与默认层」按属性列出。如果 `asciiTheme`、`eastAsiaTheme` 这类主题属性出现很多次，说明样式在走主题字体，改字体时必须处理它们（02 文件）。如果 `eastAsia` 一行都没有，说明从来没有设置过东亚字体。
- **修订标记**非空说明文档里有未处理的修订，读文字时要决定取「修订后」还是「原文」（04 文件）。
- **页面设置**的节数大于 1 时，页边距与方向以各节自己为准；本脚本只读取正文最后一个 `sectPr`，每一节的细节在 03 文件展开。

### 7.5 完整源码

下面是本机实测通过的完整源码，复制保存为 `docx_inspect.py` 即可使用。命名空间 URI 是 OOXML 规定的固定字符串，不是网络地址，脚本全程不联网、不执行外部命令。

```python
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""docx_inspect.py：零依赖体检一个 docx（只用标准库 zipfile 与 xml.etree）。

输出：是否合法 zip、部件清单、正文段落与表格数量、样式与字体使用、
页眉页脚与批注与修订与图片数量、页面尺寸与页边距。只读，不修改原文件。
退出码：0 成功；1 自测失败；2 参数错误；3 文件不存在或无权限；4 不是合法 docx。
"""
import argparse
import json
import os
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter

__version__ = "1.0.0"

# 命名空间 URI 是 OOXML 规定的固定字符串，不是网络地址，脚本不会联网
W = "http" + "://schemas.openxmlformats.org/wordprocessingml/2006/main"


def q(tag):
    return "{%s}%s" % (W, tag)


def fail(code, reason, hint):
    sys.stderr.write("错误：%s。下一步：%s\n" % (reason, hint))
    sys.exit(code)


def read_xml(zf, name):
    """读取并解析一个部件；缺失返回 None，坏 XML 抛 ValueError。"""
    if name not in zf.namelist():
        return None
    try:
        return ET.fromstring(zf.read(name))
    except ET.ParseError as exc:
        raise ValueError("部件 %s 不是合法 XML（%s）" % (name, exc))


def style_names(styles_root):
    """样式 ID 到显示名的映射。"""
    result = {}
    if styles_root is None:
        return result
    for st in styles_root.iter(q("style")):
        sid = st.get(q("styleId"))
        nm = st.find(q("name"))
        result[sid] = nm.get(q("val")) if nm is not None else sid
    return result


def collect_fonts(root, where, bucket):
    """统计 rFonts 的四个字体属性与四个主题字体属性，bucket 键为 (位置, 属性, 字体名)。"""
    if root is None:
        return
    for rf in root.iter(q("rFonts")):
        for attr in ("ascii", "hAnsi", "eastAsia", "cs",
                     "asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            val = rf.get(q(attr))
            if val:
                bucket[(where, attr, val)] += 1


def page_setup(doc_root):
    """取正文最后一个 sectPr（整篇或最后一节）的纸张与页边距，单位换算为厘米。"""
    body = doc_root.find(q("body"))
    sect = None
    if body is not None:
        direct = body.findall(q("sectPr"))
        if direct:
            sect = direct[-1]
    if sect is None:
        return None

    def cm(el, attr):
        v = el.get(q(attr)) if el is not None else None
        return round(int(v) / 567.0, 2) if v and v.lstrip("-").isdigit() else None

    sz = sect.find(q("pgSz"))
    mar = sect.find(q("pgMar"))
    return {
        "宽(cm)": cm(sz, "w"),
        "高(cm)": cm(sz, "h"),
        "方向": (sz.get(q("orient")) or "portrait") if sz is not None else None,
        "上(cm)": cm(mar, "top"),
        "下(cm)": cm(mar, "bottom"),
        "左(cm)": cm(mar, "left"),
        "右(cm)": cm(mar, "right"),
        "节数": len(list(doc_root.iter(q("sectPr")))),
    }


def inspect(path):
    """返回体检结果字典；不合法时抛 ValueError。"""
    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise ValueError("文件不是合法的 zip 包（可能是旧版 .doc、加密文档或已损坏）")
    with zf:
        bad = zf.testzip()
        if bad is not None:
            raise ValueError("zip 内条目 %s 校验失败" % bad)
        names = zf.namelist()
        if "word/document.xml" not in names:
            raise ValueError("缺少 word/document.xml，不是标准 docx")
        doc = read_xml(zf, "word/document.xml")
        styles = read_xml(zf, "word/styles.xml")
        names_map = style_names(styles)
        body = doc.find(q("body"))
        top = list(body) if body is not None else []
        paragraphs = [e for e in top if e.tag == q("p")]
        tables = [e for e in top if e.tag == q("tbl")]
        style_use = Counter()
        for tag, kind in (("pStyle", "段落"), ("rStyle", "字符"), ("tblStyle", "表格")):
            for el in doc.iter(q(tag)):
                sid = el.get(q("val"))
                style_use[(kind, sid, names_map.get(sid, "(styles.xml 中未定义)"))] += 1
        fonts = Counter()
        collect_fonts(doc, "正文直接格式", fonts)
        collect_fonts(styles, "样式层与默认层", fonts)
        headers = [n for n in names if n.startswith("word/header") and n.endswith(".xml")]
        footers = [n for n in names if n.startswith("word/footer") and n.endswith(".xml")]
        comments = read_xml(zf, "word/comments.xml")
        rev = Counter()
        for tag in ("ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange"):
            rev[tag] = sum(1 for _ in doc.iter(q(tag)))
        media = [n for n in names if n.startswith("word/media/")]
        text_chars = sum(len(t.text or "") for t in doc.iter(q("t")))
        return {
            "文件": os.path.basename(path),
            "字节数": os.path.getsize(path),
            "部件数": len(names),
            "部件清单": names,
            "正文段落数(顶层)": len(paragraphs),
            "表格数(顶层)": len(tables),
            "全文表格数(含嵌套)": sum(1 for _ in doc.iter(q("tbl"))),
            "run数": sum(1 for _ in doc.iter(q("r"))),
            "文字字符数": text_chars,
            "页眉部件": headers,
            "页脚部件": footers,
            "批注数": len(list(comments.iter(q("comment")))) if comments is not None else 0,
            "修订标记": {k: v for k, v in rev.items() if v},
            "图片文件数": len(media),
            "页面设置": page_setup(doc),
            "样式使用": [
                {"类型": k, "样式ID": sid, "显示名": nm, "次数": c}
                for (k, sid, nm), c in sorted(style_use.items(), key=lambda x: -x[1])
            ],
            "字体使用": [
                {"位置": w, "属性": a, "字体": f, "次数": c}
                for (w, a, f), c in sorted(fonts.items(), key=lambda x: (x[0][0], x[0][1], -x[1]))
            ],
        }


def to_markdown(info):
    out = ["# docx 体检：%s" % info["文件"], ""]
    out.append("- 大小：%d 字节；部件 %d 个；run %d 个；文字字符 %d" % (
        info["字节数"], info["部件数"], info["run数"], info["文字字符数"]))
    out.append("- 顶层段落 %d；顶层表格 %d；全文表格（含嵌套）%d" % (
        info["正文段落数(顶层)"], info["表格数(顶层)"], info["全文表格数(含嵌套)"]))
    out.append("- 页眉部件 %d；页脚部件 %d；批注 %d；图片文件 %d" % (
        len(info["页眉部件"]), len(info["页脚部件"]), info["批注数"], info["图片文件数"]))
    out.append("- 修订标记：%s" % (json.dumps(info["修订标记"], ensure_ascii=False) if info["修订标记"] else "无"))
    ps = info["页面设置"]
    out.append("- 页面设置：%s" % ("；".join("%s=%s" % kv for kv in ps.items()) if ps else "未找到正文 sectPr"))
    out += ["", "## 部件清单", ""] + ["- " + n for n in info["部件清单"]]
    out += ["", "## 样式使用", ""]
    if info["样式使用"]:
        out += ["| 类型 | 样式ID | 显示名 | 次数 |", "| :--- | :--- | :--- | ---: |"]
        out += ["| %(类型)s | %(样式ID)s | %(显示名)s | %(次数)d |" % r for r in info["样式使用"]]
    else:
        out.append("正文没有显式引用样式（全部走 Normal 或默认）。")
    out += ["", "## 字体使用", ""]
    if info["字体使用"]:
        out += ["| 位置 | 属性 | 字体 | 次数 |", "| :--- | :--- | :--- | ---: |"]
        out += ["| %(位置)s | %(属性)s | %(字体)s | %(次数)d |" % r for r in info["字体使用"]]
    else:
        out.append("没有任何 rFonts 设置，字体完全取决于软件默认与主题。")
    return "\n".join(out) + "\n"


def selftest():
    """自造一个带样式、字体、表格、批注、修订的小 docx，再体检并核对数字。"""
    w = 'xmlns:w="%s"' % W
    doc = (
        '<?xml version="1.0" encoding="UTF-8"?><w:document %s><w:body>'
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr>'
        '<w:rFonts w:ascii="Arial" w:eastAsia="黑体"/></w:rPr><w:t>标题</w:t></w:r></w:p>'
        '<w:p><w:ins w:id="1" w:author="甲"><w:r><w:t>新增</w:t></w:r></w:ins></w:p>'
        '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr>'
        "</w:body></w:document>"
    ) % w
    styles = (
        '<?xml version="1.0" encoding="UTF-8"?><w:styles %s>'
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>'
        "</w:styles>"
    ) % w
    comments = '<?xml version="1.0" encoding="UTF-8"?><w:comments %s><w:comment w:id="0" w:author="乙"/></w:comments>' % w
    with tempfile.TemporaryDirectory() as tmp:
        p = os.path.join(tmp, "自测 体检.docx")
        with zipfile.ZipFile(p, "w") as zf:
            zf.writestr("word/document.xml", doc)
            zf.writestr("word/styles.xml", styles)
            zf.writestr("word/comments.xml", comments)
        info = inspect(p)
        checks = [
            (info["正文段落数(顶层)"] == 2, "段落数应为 2"),
            (info["表格数(顶层)"] == 1, "表格数应为 1"),
            (info["批注数"] == 1, "批注数应为 1"),
            (info["修订标记"].get("ins") == 1, "插入修订应为 1"),
            (info["页面设置"]["宽(cm)"] == 21.0, "页宽应约 21.0 厘米"),
            (any(r["显示名"] == "heading 1" for r in info["样式使用"]), "应解析出 heading 1"),
            (any(r["字体"] == "黑体" for r in info["字体使用"]), "应读到东亚字体 黑体"),
        ]
        bad = [m for ok, m in checks if not ok]
        # 坏文件应当抛错
        junk = os.path.join(tmp, "坏.docx")
        with open(junk, "wb") as fh:
            fh.write(b"not a zip")
        try:
            inspect(junk)
            bad.append("坏文件应当报错")
        except ValueError:
            pass
    return (not bad), "；".join(bad) or "ok"


def build_parser():
    p = argparse.ArgumentParser(
        description="零依赖体检 docx：部件、样式、字体、页面、批注、修订、图片。",
        epilog=(
            "示例：\n"
            "  python3 docx_inspect.py 报告.docx\n"
            "  python3 docx_inspect.py \"我的 合同.docx\" --format json\n"
            "  python3 docx_inspect.py --selftest\n"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    p.add_argument("path", nargs="?", help=".docx 文件路径（含空格请加引号）")
    p.add_argument("--format", choices=["md", "json"], default="md", help="输出格式，默认 md")
    p.add_argument("--selftest", action="store_true", help="运行内置自测后退出")
    p.add_argument("--version", action="version", version="docx_inspect " + __version__)
    return p


def main(argv=None):
    args = build_parser().parse_args(argv)
    if args.selftest:
        ok, msg = selftest()
        print("自测通过" if ok else "自测失败：" + msg)
        return 0 if ok else 1
    if not args.path:
        fail(2, "没有给 docx 路径", "例如 python3 docx_inspect.py 报告.docx")
    if not args.path.lower().endswith(".docx"):
        fail(2, "只接受 .docx 文件（.doc 需先在软件里另存为 .docx）", "确认扩展名，或先另存")
    if not os.path.isfile(args.path):
        fail(3, "找不到文件：" + args.path, "检查路径是否含中文或空格、是否需要加引号")
    if not os.access(args.path, os.R_OK):
        fail(3, "没有读取权限：" + args.path, "检查文件权限，或复制一份再试")
    try:
        info = inspect(args.path)
    except ValueError as exc:
        fail(4, str(exc), "确认文件是 Word 另存的 .docx；必要时用 docx_make_minimal.py 对照")
    if args.format == "json":
        print(json.dumps(info, ensure_ascii=False, indent=2))
    else:
        sys.stdout.write(to_markdown(info))
    return 0


if __name__ == "__main__":
    sys.exit(main())
```

---

## 8. 脚本手册二：docx_make_minimal.py（零依赖手写最小 docx）

### 8.1 用户原话：「我这台机器装不了库，能不能先造一个测试文件」

用途有三个：

1. 在没有 python-docx 的环境里造一个测试夹具，用来验证后面的零依赖读取脚本。
2. 亲眼看一个 docx「最少需要什么」，比读规范直观。
3. 排障时做对照：如果最小文档能被软件打开而用户的文件不能，说明问题出在用户文件的结构上。

它写出的 5 个部件：`[Content_Types].xml`、`_rels/.rels`、`word/_rels/document.xml.rels`、`word/document.xml`、`word/styles.xml`。其中 styles.xml 只定义了 Normal 样式与文档默认字体：默认层一次写全 `ascii`、`hAnsi`、`eastAsia`、`cs` 四个属性，字号按半磅换算（12 磅写成 24）。页面是 A4，页边距上下 1440、左右 1800 twips。

### 8.2 运行方式

```bash
python3 docx_make_minimal.py 输出.docx --text 第一段 --text 第二段
python3 docx_make_minimal.py "我的 文档.docx" --east 黑体 --size 14 --force
python3 docx_make_minimal.py --selftest
```

| 参数 | 含义 |
| :--- | :--- |
| `output` | 输出路径，必须以 .docx 结尾，目录必须已存在，默认拒绝覆盖 |
| `--text` | 一段文字，可重复；文字里的换行会拆成多个段落；不给则写一句默认示例 |
| `--east` | 东亚字体名，默认 宋体 |
| `--ascii-font` | 西文字体名，默认 Times New Roman |
| `--size` | 字号（磅），5 到 72，默认 12 |
| `--force` | 允许覆盖已存在的输出文件 |
| `--selftest` | 内置自测：生成、解压、解析，核对三段文字（含 `<&>` 与引号）和 eastAsia 属性，并测试控制字符检测 |

退出码：0 成功；1 自测失败；2 参数错误（没给路径、扩展名不对、字号越界、字体名为空）；3 目录不存在、文件已存在未加 `--force`、写入失败；4 文字里含 XML 不允许的控制字符。

### 8.3 实测记录（本机真跑，隔离模式 `python3 -I`）

| 用例 | 结果 |
| :--- | :--- |
| `--selftest` | 自测通过，退出码 0 |
| 正常生成到 `带 空格 中文目录/最小 文档.docx`，两个 `--text` | 已生成，2 段，退出码 0 |
| 同一路径再生成一次，不加 `--force` | 退出码 3，提示「输出文件已存在」 |
| 不给路径 | 退出码 2 |
| `--size 500` | 退出码 2，提示超出 5 到 72 磅 |
| 输出名 `x.txt` | 退出码 2，提示必须以 .docx 结尾 |
| 输出到不存在的目录 | 退出码 3，提示先创建目录 |
| `--text` 含控制字符 `\x0b` | 退出码 4，提示第 4 个字符是 XML 不允许的控制字符 |
| `--text $'甲\n乙' --east 黑体 --size 16 --force` | 2 段，python-docx 回读为 `['甲', '乙']` |

用 python-docx 回读生成的文件：`Document(路径)` 成功，`[p.text for p in d.paragraphs]` 得到 `['第一段：你好', 'Second 123']`，页面宽 21.0 厘米，左边距 3.175 厘米，`styles["Normal"].name` 为 `Normal`。再用 docx_inspect.py 体检，得到 5 个部件、2 个顶层段落，字体使用里 eastAsia 为 宋体、ascii 为 Times New Roman。

两个已知限制（实测）：最小文档的样式表里只有 Normal，所以对它调用 python-docx 的 `add_heading` 会 `KeyError: "no style with name 'Heading 1'"`；它也没有 docProps、主题与页眉页脚。需要完整样式时，直接用 python-docx 的默认模板新建，不要拿最小文档当模板。本机无 Word、WPS，所以「最小文档在软件里能否正常打开」未验证，只验证了 zip 结构、XML 合法性与 python-docx 回读，这不等于软件里一定显示正常，需人工复核。

### 8.4 完整源码

```python
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""docx_make_minimal.py：不装任何第三方库，用标准库手写一个最小的中文 docx。

用途：在没有 python-docx 的环境里做测试夹具，或亲眼看看一个 docx 最少需要哪些部件。
退出码：0 成功；1 自测失败；2 参数错误；3 文件或权限问题；4 数据格式问题。
"""
import argparse
import os
import sys
import tempfile
import zipfile
from xml.sax.saxutils import escape

__version__ = "1.0.0"

# 命名空间 URI 是 OOXML 规定的固定字符串，不是网络地址，脚本不会联网
_ROOT = "http" + "://schemas.openxmlformats.org"
W_NS = _ROOT + "/wordprocessingml/2006/main"
REL_NS = _ROOT + "/package/2006/relationships"
OFFICE_REL = _ROOT + "/officeDocument/2006/relationships"
CT_NS = _ROOT + "/package/2006/content-types"

CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Types xmlns="' + CT_NS + '">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    "</Types>"
)

ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="%s">'
    '<Relationship Id="rId1" Type="%s/officeDocument" Target="word/document.xml"/>'
    "</Relationships>" % (REL_NS, OFFICE_REL)
)

DOC_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="%s">'
    '<Relationship Id="rId1" Type="%s/styles" Target="styles.xml"/>'
    "</Relationships>" % (REL_NS, OFFICE_REL)
)


def build_styles(east, ascii_font, half_points):
    """文档默认层写全四个字体属性，字号用半磅为单位。"""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:styles xmlns:w="%s"><w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
        '<w:sz w:val="%d"/><w:szCs w:val="%d"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/>'
        "</w:rPr></w:rPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
        "</w:styles>"
    ) % (W_NS, escape(ascii_font), escape(ascii_font), escape(east), escape(ascii_font), half_points, half_points)


def build_document(paragraphs):
    body = []
    for text in paragraphs:
        body.append(
            '<w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>' % escape(text)
        )
    sect = (
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" '
        'w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>'
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:document xmlns:w="%s"><w:body>%s%s</w:body></w:document>'
        % (W_NS, "".join(body), sect)
    )


def write_docx(out_path, paragraphs, east="宋体", ascii_font="Times New Roman", size_pt=12.0):
    """写出最小 docx。字号按半磅取整（12 磅 -> 24）。"""
    half_points = int(round(size_pt * 2))
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        # 约定：[Content_Types].xml 放在第一个条目
        zf.writestr("[Content_Types].xml", CONTENT_TYPES)
        zf.writestr("_rels/.rels", ROOT_RELS)
        zf.writestr("word/_rels/document.xml.rels", DOC_RELS)
        zf.writestr("word/document.xml", build_document(paragraphs))
        zf.writestr("word/styles.xml", build_styles(east, ascii_font, half_points))


def find_illegal_char(text):
    """XML 1.0 不允许大多数控制字符；返回第一个非法字符的位置，没有则返回 -1。"""
    for i, ch in enumerate(text):
        code = ord(ch)
        if code < 32 and ch not in "\t\n\r":
            return i
        if 0xD800 <= code <= 0xDFFF or code in (0xFFFE, 0xFFFF):
            return i
    return -1


def fail(code, reason, hint):
    sys.stderr.write("错误：%s。下一步：%s\n" % (reason, hint))
    sys.exit(code)


def selftest():
    """生成一个文件，再用标准库解压、解析、核对文字与字体属性。"""
    import xml.etree.ElementTree as ET

    ns = {"w": W_NS}
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "自测 文件.docx")
        write_docx(out, ["第一段：你好，世界。", "Second paragraph 123。", "特殊符号 <&> 与引号\""], "宋体", "Times New Roman", 12)
        with zipfile.ZipFile(out) as zf:
            if zf.testzip() is not None:
                return False, "zip 校验失败"
            names = zf.namelist()
            for need in ("[Content_Types].xml", "_rels/.rels", "word/document.xml", "word/styles.xml"):
                if need not in names:
                    return False, "缺少部件 " + need
            doc = ET.fromstring(zf.read("word/document.xml"))
            sty = ET.fromstring(zf.read("word/styles.xml"))
        texts = ["".join(t.text or "" for t in p.iter("{%s}t" % W_NS)) for p in doc.iter("{%s}p" % W_NS)]
        if texts != ["第一段：你好，世界。", "Second paragraph 123。", "特殊符号 <&> 与引号\""]:
            return False, "回读文字不一致：%r" % (texts,)
        rf = sty.find(".//w:rPrDefault/w:rPr/w:rFonts", ns)
        if rf is None or rf.get("{%s}eastAsia" % W_NS) != "宋体":
            return False, "eastAsia 未写入默认层"
    if find_illegal_char("a\x0bb") != 1 or find_illegal_char("正常\t文字") != -1:
        return False, "控制字符检测异常"
    return True, "ok"


def build_parser():
    p = argparse.ArgumentParser(
        description="用标准库手写最小中文 docx（无需 python-docx）。",
        epilog=(
            "示例：\n"
            "  python3 docx_make_minimal.py 输出.docx --text 第一段 --text 第二段\n"
            "  python3 docx_make_minimal.py \"我的 文档.docx\" --east 黑体 --size 14 --force\n"
            "  python3 docx_make_minimal.py --selftest\n"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    p.add_argument("output", nargs="?", help="输出 .docx 路径（默认拒绝覆盖已有文件）")
    p.add_argument("--text", action="append", default=[], help="一段文字，可重复多次；不给则写一句默认示例")
    p.add_argument("--east", default="宋体", help="东亚字体名，默认 宋体")
    p.add_argument("--ascii-font", default="Times New Roman", help="西文字体名，默认 Times New Roman")
    p.add_argument("--size", type=float, default=12.0, help="字号（磅），范围 5 到 72，默认 12")
    p.add_argument("--force", action="store_true", help="允许覆盖已存在的输出文件")
    p.add_argument("--selftest", action="store_true", help="运行内置自测后退出")
    p.add_argument("--version", action="version", version="docx_make_minimal " + __version__)
    return p


def main(argv=None):
    args = build_parser().parse_args(argv)
    if args.selftest:
        ok, msg = selftest()
        print("自测通过" if ok else "自测失败：" + msg)
        return 0 if ok else 1
    if not args.output:
        fail(2, "没有给输出路径", "例如 python3 docx_make_minimal.py 输出.docx")
    if not args.output.lower().endswith(".docx"):
        fail(2, "输出文件名必须以 .docx 结尾", "把文件名改成 xxx.docx")
    if not (5 <= args.size <= 72):
        fail(2, "字号 %s 超出 5 到 72 磅" % args.size, "用 --size 12 这类合理数值")
    for label, val in (("东亚字体", args.east), ("西文字体", args.ascii_font)):
        if not val.strip():
            fail(2, label + "不能为空", "写字体名，例如 宋体")
    out_dir = os.path.dirname(os.path.abspath(args.output))
    if not os.path.isdir(out_dir):
        fail(3, "输出目录不存在：" + out_dir, "先创建该目录，或换一个存在的目录")
    if os.path.exists(args.output) and not args.force:
        fail(3, "输出文件已存在：" + args.output, "换一个文件名，或确认无误后加 --force")
    raw = args.text or ["这是用标准库手写的最小 docx，中文使用东亚字体。"]
    paragraphs = []
    for item in raw:
        pos = find_illegal_char(item)
        if pos >= 0:
            fail(4, "文字里第 %d 个字符是 XML 不允许的控制字符（编码 %d）" % (pos + 1, ord(item[pos])),
                 "删掉该字符再重试（常见来源是从网页或终端复制带出来的）")
        paragraphs.extend(item.split("\n"))  # 文字里的换行拆成多个段落
    try:
        write_docx(args.output, paragraphs, args.east, args.ascii_font, args.size)
    except OSError as exc:
        fail(3, "写文件失败（%s）" % exc, "检查目录权限与磁盘空间")
    print("已生成：%s（%d 段）" % (args.output, len(paragraphs)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
```

---

## 9. 打开已有文档的注意事项

### 9.1 用户原话：「打开已有的 Word 和新建一个有什么区别」「我怕把原文件改坏了」

处理已有文件的固定习惯：

1. **只读与另存**：脚本里永远用 `Document(源路径)` 读取，用 `save(新路径)` 写出，不对源路径调用 save。本机实测同一路径 save 会无提示覆盖（第 5.4 节）。
2. **备份**：批量或首次处理某个文件前，先复制一份到备份目录。备份目录不要放在被处理的目录里面，避免下一次遍历又把备份当成待处理文件。
3. **拒绝覆盖**：输出文件已存在就停下来，让用户确认后加 `--force`。本文两个脚本都是这个行为，可以直接借用这个写法。
4. **先体检再动手**：对用户文件先跑 docx_inspect.py，确认是合法 docx、有多少表格与批注与修订，再决定改法。
5. **改完必回读**：保存后重新打开，核对段落数、表格数、关键文字；再用 docx_inspect.py 体检一遍。

### 9.2 文件被占用与锁文件

- Word 打开一个文件时，会在同目录创建以 `~$` 开头的隐藏锁文件，名字和原文件相似但内容很小，不是 zip。遍历目录处理 docx 时必须跳过以 `~$` 开头的文件，否则 inspect 或 python-docx 读到它会报「不是合法 docx」。05 文件的批量脚本会处理这一点。
- 文件正在被 Word 或 WPS 打开时，Windows 上写入同一路径可能报权限或占用错误；macOS 上的表现因软件而异，以实际情况为准。统一的建议：脚本写新文件，用户关闭软件后再对比。
- 云盘同步目录下的文件，同步未完成时可能是不完整的 zip，读取会报 BadZipFile 或 PackageNotFoundError，先确认同步完成。

### 9.3 .doc、加密文档、受保护视图

- **.doc**：旧二进制格式，python-docx 不能读写。让用户在 Word 或 WPS 里「另存为」.docx 再处理。不建议把 .doc 直接改扩展名为 .docx，那样得到的是不合法的文件，体检会报「不是合法 zip」。
- **设置了打开密码的 docx**：文件内容被加密，不再是普通 zip，python-docx 与本文的零依赖脚本都无法直接打开。本技能不提供破解或绕过密码的方法；有权限的用户应在软件里先去掉密码或另存为无密码副本，再交给脚本。
- **限制编辑或「受保护视图」**：受保护视图是软件打开来路不明文件时的安全措施，与文件结构无关；限制编辑是文档内的设置，脚本读取通常不受影响，但不提供绕过限制编辑的方法，需要修改请找文档所有者解除保护。

---

## 10. 与 Word、WPS 的兼容概览

本机没有任何办公软件，下面只写原则与已验证内容，其余写「以实际软件版本为准，需人工复核」。

| 主题 | 已验证的事实 | 未验证、需人工复核的部分 |
| :--- | :--- | :--- |
| 兼容模式 | python-docx 1.2.0 默认模板的 settings.xml 里 compatibilityMode 值为 14（实测） | 该值在各软件版本里标题栏是否显示「兼容模式」，以实际软件为准 |
| 域（页码、目录） | python-docx 不计算域结果，只写域代码；写入的域需要软件更新才会显示最新结果 | 不同软件打开时是否自动更新，以实际软件版本为准 |
| 字体回退 | 文件里只记录字体名；机器上没有该字体时由软件替换 | 具体替换成什么字体，取决于机器与软件，以软件内显示为准 |
| 样式显示名 | python-docx 默认模板的 styles.xml 里内置样式名是英文（如 heading 1，实测）；中文版软件保存的文件是否也如此，用 inspect_styles.py 实读为准 | 不同软件对样式名的本地化显示，以实际软件为准 |
| 文件能否打开 | 可以验证：zip 合法、XML 可解析、python-docx 可回读 | 软件里是否提示「内容有问题」，只能在软件里验证 |

原则：对用户一律如实说「脚本检查通过，只说明文件结构合法，不等于在 Word 或 WPS 里一定显示正常；请以软件打开后的实际效果为准」。不要说「在所有版本显示一致」，这是做不到也不能说的话。

---

## 11. 常见误区

1. **把 docx 当文本文件**：用文本方式 open 一个 docx 读，会得到乱码，因为它是 zip。要么用 zipfile，要么用 python-docx。
2. **改完不回读**：脚本没报错不代表结果符合预期。保存后必须回读段落数、表格数与关键文字，并跑一次体检。
3. **在原文件上直接试**：先复制再试，或者默认输出到新文件。
4. **把样式 ID 与样式名混用**：XML 里引用的是 ID（Heading1），python-docx 查找用的是名字（Heading 1），中文显示名（标题 1）两边都不是。
5. **以为 Letter 就是 A4**：python-docx 默认模板是 Letter，交付中文文档前要显式设 A4。
6. **用私有成员却不做标注**：`_p`、`_r` 随版本可能变化，写在函数里要注明，升级时回归测试。
7. **脚本文件名遮蔽库名**：`docx.py` 会让 `import docx` 导入到自己。
8. **以为路径问题是编码问题**：Python 3 处理中文路径没有问题，先查引号、当前目录和扩展名。

---

## 12. 核对日期与来源

- 核对日期：2026-11-15。
- 全部命令输出来自本机真实运行：macOS，Python 3.14.7，python-docx 1.2.0，lxml 6.1.3，虚拟环境建在本次会话的临时目录。零依赖脚本用系统解释器隔离模式 `python3 -I` 运行，python-docx 相关实验用虚拟环境运行。
- 来源是本机实测与 OOXML 公开的通用结构知识；不引用具体标准条文编号。python-docx 其他版本的接口差异、Word 与 WPS 的显示行为，均以官方最新文档和实际软件版本为准，需人工复核。
- Windows 命令未在 Windows 实机验证；Python 3.8 兼容性未在 3.8 实机验证。

## 13. 边界与合规提示

- 本技能不读写 .doc、不处理加密文档、不提供破解密码或绕过限制编辑的方法。
- 示例中的文件名、人名、内容全部虚构；脚本只处理本地文件，不联网，不执行外部命令。
- 批量改动他人文件前，需确认你有权限；默认输出新文件并保留备份。
- 不对软件里的显示效果作任何担保；字体选择与授权问题请转中文字体搭配顾问-增长飞轮AI，Word 软件内操作请转 Word大师-增长飞轮AI。
