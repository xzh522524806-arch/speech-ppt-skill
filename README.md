# 演讲pptskill（keynote-mg-deck）

> 将演讲文稿转化为舞台级高动效 PPT 的可复用 AI Agent Skill：融合 **Remotion 1080p 60fps 内嵌 MG 动画**、**原生 PowerPoint / WPS Morph 平滑切换** 与 **去 AI 塑料味的建筑极简排印**。

---

## 核心特性

- **先对齐再制作（5 项核心决策）**：拿到演讲稿后，先与作者确认视觉风格、品牌色调、MG 动画数量、原生 Morph 动效密度、舞台安全区与放映端，并先出《分镜与动效规划表》，绝不盲目套模板。
- **去 AI 塑料模板味**：拒绝廉价圆角灰框卡片套娃、英文装饰眉标与侧边彩条；采用 1px 建筑细线、超大字号对比、大片呼吸留白与 `No structure twice` 节奏排印。
- **高舞台底部 1/5 防遮挡安全区**：大会堂模式默认底部 20% 绝对留白，内置脚本自动扫描越界文本与元素。
- **内嵌视频双保险（零剧透 + 尾帧永久锁死）**：
  - 底层视频采用 `frame=0` 纯净首帧封面 + `showWhenStopped="1"`，切入 0 剧透；
  - 顶层叠加逐像素一致的 1080p 高清尾帧图并注册进 OOXML `<p:bldLst>`，在视频尾段静止瞬间无感接管并 `fill="hold"`，彻底根治 PowerPoint / WPS 播完弹回白屏或首帧的顽疾；
  - 循环演示视频采用数学闭合周期 + 去音轨拼接为 60–90 秒连续流，彻底消除短周期循环 `seek(0)` 导致的闪烁；
  - 支持与上一页静态 PPT 1:1 像素级重合的瞬切镜头推进转场。
- **原生 Morph 无冲突封装**：自动处理 `<mc:AlternateContent>` / `<p159:morph option="byObject"/>` 与 `<p:timing>` 的严格 OOXML 元素顺序，避免动效失效或降级。
- **全片自动化质检 + 预览图抽检**：内置 `audit_deck.py` 一键检测 XML 合法性、安全区越界、禁词扫描，并导出带安全红虚线的 PNG 供肉眼复核。

---

## 目录结构

```text
speech-ppt-skill/
├── SKILL.md                           # Agent Skill 主控 SOP（5 阶段完整工作流）
├── references/
│   ├── design-craft.md                # 去 AI 塑料味规范、4 套风格 Preset 与舞台安全区标准
│   ├── ooxml-motion-playbook.md       # 原生 Morph 与视频双保险（零剧透/定格/防闪/瞬切）手册
│   └── remotion-mg-patterns.md        # 6 大演讲 MG 镜头原型、60fps 黄金阅读时长与像素换算表
├── scripts/
│   ├── pptx_motion_helpers.py         # 开箱即用的 python-pptx OOXML 动效与跨平台排印库
│   └── audit_deck.py                  # 全片自动化质检与 PIL 预览图抽检命令行工具
├── LICENSE
└── README.md
```

---

## 安装方式

### 1. Antigravity 全局安装（推荐）

```bash
git clone https://github.com/xzh522524806-arch/speech-ppt-skill.git ~/.gemini/config/skills/keynote-mg-deck
```

### 2. Claude Code / Cursor / Codex 等支持 Agent Skills 标准的工具

```bash
# Claude Code 全局安装示例
git clone https://github.com/xzh522524806-arch/speech-ppt-skill.git ~/.claude/skills/keynote-mg-deck
```

### 3. 运行环境依赖（仅制作时按需安装）

- **Python 3.10+**：`python-pptx`、`lxml`、`pillow`（处理 `.docx`/`.pdf` 时可选 `python-docx`、`pymupdf`）
- **Node.js 18+**：`remotion`（用于渲染 1080p 60fps 内嵌 MG 动画 MP4）

---

## 使用示例

安装完成后，在新对话中直接附上你的演讲稿，发送类似指令即可自动激活：

> 「请用 `keynote-mg-deck` 帮我把这份演讲稿做成舞台级高动效 PPT，先跟我确认风格、色调和 MG 动画方案。」

### 自动化质检脚本单独使用

```bash
python scripts/audit_deck.py \
  --pptx "/path/to/deck.pptx" \
  --safe-bottom-in 6.08 \
  --forbidden "禁词1,禁词2" \
  --preview-dir "./previews" \
  --preview-slides "1,8,14,26"
```

---

## License

MIT License
