# PPT ↔ Keynote 双向转换

一个给 Codex 使用的中文 Skill。把 PowerPoint 转成 Keynote（`.key`），或把 Keynote 导出为 PowerPoint（`.pptx`）。适合需要保留可编辑图层、核对字体字重，或使用发布会超宽屏画布的演示文稿。

**先看运行环境**　仓库自带的双向转换命令需要 **macOS 和已安装的 Keynote**。Windows 可以检查文件、预处理 PPTX，再把副本交给 Mac 完成转换。

[安装](#install) · [在 Codex 中使用](#usage) · [命令行教程](#cli) · [常见问题](#faq)

## 能做什么

| 环节 | 处理方式 |
| --- | --- |
| 确认画布 | 每次新转换先读取页数、宽高、比例，再请你确认。保留原比例时使用文件中的原始精度。 |
| 调整文本框 | 让 PPTX 普通文本框随文字调整大小，关闭自动换行，保留原有手动换行和段落。 |
| 保留分层 | 优先保留可编辑文字、图片、形状和组合，检查人物、产品、图标是否被合并到底图。 |
| 核对字重与颜色 | 区分字体自带的 Heavy、SemiBold 等字重和额外加粗，检查中英文字体、局部红字及母版颜色覆盖。 |
| 转换后验收 | 对比页序、裁切、遮罩、渐变、视频和动画，说明发生变化的页码和无法验证的项目。 |

[SKILL.md](SKILL.md) 定义 Codex 的操作和验收流程。[deck.py](scripts/deck.py) 提供读取、文本框预处理和调用 Keynote 三项命令。分层、字体与动画还需要对照原稿检查，脚本不会自动修复所有视觉差异。

<a id="install"></a>
## 安装

### 1. 将 Skill 放入 Codex 的个人技能目录

**最简单的方式**是[下载 ZIP](https://github.com/Fiona-Wang33/ppt-keynote-convert/archive/refs/heads/main.zip)，解压后把 `ppt-keynote-convert-main` 改名为 `ppt-keynote-convert`，放到下方对应目录。确保 `SKILL.md` 直接位于该文件夹内。

- macOS 或 Linux：`$HOME/.agents/skills/ppt-keynote-convert/`
- Windows：`%USERPROFILE%\.agents\skills\ppt-keynote-convert\`

也可以用 Git 安装。任选一种方式即可。

**macOS / Linux**

```bash
mkdir -p "$HOME/.agents/skills"
git clone https://github.com/Fiona-Wang33/ppt-keynote-convert.git "$HOME/.agents/skills/ppt-keynote-convert"
cd "$HOME/.agents/skills/ppt-keynote-convert"
```

**Windows PowerShell**

```powershell
New-Item -ItemType Directory -Force "$HOME\.agents\skills" | Out-Null
git clone https://github.com/Fiona-Wang33/ppt-keynote-convert.git "$HOME\.agents\skills\ppt-keynote-convert"
Set-Location "$HOME\.agents\skills\ppt-keynote-convert"
```

### 2. 准备 Python 环境

安装 Python 3。在上一步的技能目录中执行以下命令。用 ZIP 安装的用户请先在解压后的技能文件夹打开终端。

**macOS / Linux**

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install lxml keynote-parser
python scripts/deck.py --help
```

**Windows PowerShell**

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install lxml keynote-parser
.\.venv\Scripts\python.exe scripts/deck.py --help
```

看到 `inspect`、`prepare`、`native` 三个子命令，说明脚本可运行。只读 PPTX 无需额外依赖。`lxml` 用于调整文本框，`keynote-parser` 用于读取现代单文件 KEY。安装这些依赖不会为 Windows 增加 Keynote 原生转换能力。

<a id="usage"></a>
## 在 Codex 中使用

打开新对话，输入 `$ppt-keynote-convert` 选择技能，附上文件或提供本地路径。如果技能尚未出现，重启 Codex 后再试。使用上面的虚拟环境时，可告诉 Codex 使用技能目录内的 `.venv`。

### 示例一 · PPT 转 Keynote

> $ppt-keynote-convert 请把附件发布会.pptx 转成 .key。先向我确认画布比例。人物、产品、标题都要能独立编辑，重点核对红色数字和粗体标题。

Codex 会先报告原稿尺寸并询问比例。你可以回复“保持原比例”，也可以给出目标尺寸，例如“改成 3840 × 1080，内容等比居中，左右延展背景”。如果原稿和目标比例不同，先确认留边或裁切方案。

### 示例二 · Keynote 转 PPT

> $ppt-keynote-convert 把附件样稿.key 转成 .pptx。文本框随文字调整大小，关闭自动换行，保留手动换行。检查视频封面和图片裁切，列出无法还原的页码。

### 示例三 · 修复转换偏差

> $ppt-keynote-convert 对比原稿和转换稿。第 8 页标题变细，第 9 页红字变黑。请只修复这两页的文字样式，保持其他内容和画布不变。

修复时请附上原稿和转换稿。如果只有某台电脑显示异常，再附上该设备的截图和缺失字体提示。

<a id="cli"></a>
## 命令行教程

也可以只使用脚本。以下示例在技能目录执行，假设已激活虚拟环境。请把路径换成自己的文件路径。Windows 上可将 `python` 换为 `.\.venv\Scripts\python.exe` 运行前两种操作。

### 1. 只读检查

```bash
python scripts/deck.py inspect "$HOME/Desktop/发布会.pptx"
python scripts/deck.py inspect "$HOME/Desktop/样稿.key"
```

返回的 `slides` 是页数，`pt` 和 `cm` 分别是以点和厘米表示的宽高，`ratio` 是宽除以高。例如 `4.75` 表示约 4.75∶1。

### 2. PPTX → Keynote

下面的命令仅适用于**已经确认保持原比例**的情况。`--confirmed-original-ratio` 表示确认，不会更改尺寸。自定义比例请走上面的 Codex 对话流程。

```bash
python scripts/deck.py prepare "$HOME/Desktop/发布会.pptx" "$HOME/Desktop/发布会-排版副本.pptx" --confirmed-original-ratio
python scripts/deck.py native "$HOME/Desktop/发布会-排版副本.pptx" "$HOME/Desktop/发布会-交付.key" --confirmed-original-ratio
```

第一步只生成 PPTX 副本。建议先打开副本，检查长标题和多栏正文。第二步在 Mac 上调用 Keynote 另存。旧版 `.ppt` 可尝试直接使用 `native` 导入，如需预处理请先另存为 `.pptx`。

### 3. Keynote → PPTX

```bash
python scripts/deck.py native "$HOME/Desktop/样稿.key" "$HOME/Desktop/样稿-导出.pptx" --confirmed-original-ratio
python scripts/deck.py prepare "$HOME/Desktop/样稿-导出.pptx" "$HOME/Desktop/样稿-交付.pptx" --confirmed-original-ratio
```

转换前请保存并关闭正在编辑的源文件。首次调用 Keynote 时，macOS 可能会请求自动化权限。请使用已存在的输出目录和新的文件名，脚本会拒绝覆盖已有文件。

<a id="faq"></a>
## 常见问题

**为什么关掉自动换行后，长句跑到画布外了？**

原稿可能依赖文本框宽度自动折行。`prepare` 会保留已有的手动换行，但不会把所有视觉折行变成手动换行。可先在副本中固定需要的断行，再转换。表格、图表和母版中的文字请单独检查。

**为什么字体名称相同，粗细仍然不同？**

请核对两台设备上的字体版本和具体字重。使用 Heavy 字面时，加粗按钮也可能是关闭的。仓库不附带商业字体，请在目标设备上安装有使用权限的对应字体。

**能把整张背景图里的元素拆开吗？**

如果原稿已经是一张合成图，转换只能保留现有图片。要单独编辑其中的人物、文字或图标，需要原始分层素材。

**Keynote 无法打开文件怎么办？**

保留原稿和失败副本，优先在 Mac 上用 Keynote 打开源文件并另存。旧式包目录、加密文件或部分版本的 KEY 可能无法用 `inspect` 读取。交付前请在目标应用中重新打开文件，逐页检查并实际播放视频和动画。
