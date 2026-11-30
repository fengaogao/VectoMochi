<div align="center">

# 🎨 FigCraft

**让图片里的图表，变成可以继续编辑的 PPT。**

🧩 原生矢量重绘 · 🔍 图例对照优化 · 🖥️ PowerPoint / WPS · 🔑 无需额外识图 API

**作者：[fengao](https://github.com/fengaogao)** · [MIT License](LICENSE)

[效果展示](#-效果展示) · [工作流程](#-工作流程) · [快速开始](#-快速开始) · [技术说明](#-技术说明)

</div>

FigCraft 是一个面向多模态智能体的本地技能，将流程图、研究框架图和信息图重建为可编辑的形状、连线与文字。图片理解由当前智能体完成，本地脚本负责绘制与校验；无需另行配置识图服务或 API Key。

## 🖼️ 效果展示

以「协作旅行规划」为例，从原图重绘，再对人物、机器人和建筑等复杂图例进行局部优化。

### ① 原始图片

![原始图片：协作旅行规划](docs/images/01-source.png)

### ② 初始绘制 · 可编辑矢量版

重建布局、文字、箭头和图形，便于后续修改内容与样式。

![初始绘制的可编辑矢量版预览](docs/images/02-editable-vector.png)

### ③ 对照优化 · 图例保真版

保留可编辑的主体结构，在副本中用原图局部裁片替换差异明显的复杂图例，使人物与建筑等更接近原图。

![优化后的图例保真版预览](docs/images/03-refined-fidelity.png)

> **可编辑范围：** 第二版中的文字、连线和其余矢量图形仍可编辑；替换的图例属于局部位图，不能逐节点编辑。上面三张 PNG 是效果预览，实际编辑在生成的 PPT 文稿中进行。

## 🛠️ 工作流程

**上传图片 → 选择软件 → 矢量重绘 → 原图对照 → 局部优化 → 双页交付**

| 步骤 | FigCraft 做什么 |
| :--- | :--- |
| 📥 理解原图 | 识别布局、文字、连接关系与复杂图例，确认使用 PowerPoint 或 WPS。 |
| ✏️ 绘制矢量 | 在新文稿中分步创建原生对象，保留可编辑文字与图形。 |
| 🔎 对照检查 | 检查实际渲染，放大比较图例；先修正文字、布局和简单几何差异。 |
| 🪄 局部优化 | 复制矢量页，仅对仍有明显差异的复杂图例使用原图裁片。 |
| 📑 交付两页 | 第 1 页保留矢量版，第 2 页提供图例保真版，并检查位置、遮挡与背景边缘。 |

默认提供两页；也可明确要求只生成一页或仅使用矢量。没有图例需要替换时，第二页保留矢量副本。

**💾 实时绘图默认不自动保存。** 完成后文稿保持打开，请按 **Ctrl+S** 保存；明确要求保存或使用文件输出模式时，才会生成已保存的 PPTX。

## 🚀 快速开始

### 1. 安装技能

将仓库克隆到技能目录，文件夹名称使用小写 `figcraft`：

```powershell
git clone https://github.com/fengaogao/FigCraft.git "$HOME/.codex/skills/figcraft"
Set-Location "$HOME/.codex/skills/figcraft"
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-runtime.txt
.\.venv\Scripts\python.exe -X utf8 scripts/configure_runtime.py --output runtime-profile.json --json
```

如果使用自定义技能目录，请替换安装位置。运行配置在本机生成，不要复制其他电脑的 `.venv` 或 `runtime-profile.json`。

### 2. 上传图片并调用

```text
$figcraft 使用微软 PowerPoint，把这张图重绘为可编辑矢量图，
并在第二页制作经过原图对照的图例保真版。
```

也可以指定「使用 WPS PPT」或「只要一页纯矢量版」。未指定软件时，智能体会先询问。

## ⚙️ 技术说明

- **运行环境：** 能读取本地技能、理解图片并执行脚本的多模态智能体，以及 Python 和项目依赖。脚本本身不具备独立识图能力。
- **实时绘图：** Windows + Microsoft PowerPoint / WPS 演示的 COM 接口；当前版本已验证 PowerPoint 16，WPS 的图例保真流程需在目标版本中验证。
- **文件输出：** 提供不启动桌面软件的 OOXML 路线，生成可编辑 PPTX，仍需渲染检查。
- **保真边界：** 字体、细节与渐变可能存在近似；裁片清晰度受原图分辨率限制。照片与实测数据图保留真实源图，不编造矢量内容。

📚 [绘图流程](references/workflow.md) · [实时绘制](references/live-authoring.md) · [双页保真与局部替换](references/visual-fidelity.md) · [WPS 适配](references/wps-compatibility.md)

运行图例保真回归测试：

```powershell
.\.venv\Scripts\python.exe -B -X utf8 -m unittest discover -s scripts -p test_fidelity.py -v
```

源码中的 `.gitignore` 已排除虚拟环境、本机运行配置、缓存和任务产物；`docs/images/` 仅保存展示用示例图。

---

**FigCraft · 作者 fengao · [MIT License](LICENSE)**
