# image-to-editable-ppt · 图片转可编辑 PPT

把用户提供的幻灯片截图、PNG、JPG、WebP、扫描页或 PDF 页面，按原版式重建为**可编辑的 PowerPoint**。

**版本**：v1.0.0 · **语言**：中文

## 它做什么

给一张幻灯片截图，输出一份对象级可编辑的 `.pptx`：标题与正文是原生文本框，流程节点是原生形状，箭头是吸附到端点的原生连接线，表格是原生表格，照片是从原图裁出来的独立图片对象。不是把整页截图贴进去，也不是文字转轮廓。

适用：把这个图解析成可编辑的PPT、还原成原生PPT、照图做一页、按 Office 默认母版大小转换、多张截图逐页复刻。
不适用：只提取文字、从零设计方案、单纯生成图片。

## 核心特性

- **先测量，再重建**：给出 16:9 / 4:3 的物理尺寸与 EMU 对照表、缩放公式 `s=min(W/w,H/h)`、字号换算 `源图字号像素 × s × 0.75`，带数字算例。
- **对象级对象映射表**：标题/正文→独立文本框，流程节点→原生形状，有向箭头→吸附端点的连接线，照片→原图分区裁出的独立图片，表格/图表→原生对象。
- **`plan.json` 清单 + 生成脚本**：`scripts/rebuild.mjs` 按测量值摆对象，`scripts/audit.py` 做零依赖的结构审计（尺寸、原生文本、图片数、连接端点）。
- **降级路径**：没有 `@oai/artifact-tool` / `sharp` 时改用本机可用的演示文稿库（如 python-pptx），逐项保留 fill/stroke/strokePx/连接线吸附/字号换算等测量字段。
- **反作弊与坑位纪律**：严禁整页截图充当成品、文字转轮廓、用可编辑文字覆盖仍含旧字的底图；不能凭柱高虚构数据；不得虚称「已在 PowerPoint 验证」。

## 安装

```bash
# GitHub
git clone https://github.com/WikkyGao/image-to-editable-ppt.git ~/.agents/skills/image-to-editable-ppt

# Gitee（国内）
git clone https://gitee.com/saugage/image-to-editable-ppt.git ~/.agents/skills/image-to-editable-ppt

# 其他 Agent 软链接入（按需）
ln -sfn ~/.agents/skills/image-to-editable-ppt ~/.claude/skills/image-to-editable-ppt
ln -sfn ~/.agents/skills/image-to-editable-ppt ~/.codex/skills/image-to-editable-ppt
```

SkillHub：`skillhub install image-to-editable-ppt-wikky --namespace user_90addaef` · 页面 https://skillhub.cn/skills/user_90addaef/image-to-editable-ppt-wikky

## 目录结构

```
SKILL.md                主流程（frontmatter + 5 节工作流）
references/layout.md    plan.json 字段规范、执行与复核、不要这样做
scripts/rebuild.mjs     plan.json → 可编辑 PPTX（Node）
scripts/audit.py        零依赖 PPTX 结构审计（Python 3 标准库）
agents/openai.yaml      Agent 界面元数据
test-prompts.json       测试集（Darwin 质量评测用）
trigger-tests.json      触发测试集
```

## 使用示例

```
把这张幻灯片截图还原成可编辑的 PPT，采用 Office 默认宽屏尺寸，文字和流程节点都要能改。
```

## 依赖

- Python 3 标准库（`scripts/audit.py`，无第三方依赖）
- Node.js + `@oai/artifact-tool`、`sharp`（`scripts/rebuild.mjs` 的主路径；缺失时按 SKILL.md 第 4 节降级为 python-pptx）
- Python 3 + Pillow / python-pptx（降级路径）

## License

MIT
