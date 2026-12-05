# PPT Style · 中文演示风格

把一套中文演示的做法固化成可执行的文件：三蓝配色、固定页眉、12 种页型、单页单义。
不是 prompt，是一份 `SKILL.md` + 一套只用令牌的画布 + 一个会把花哨拦下来的质检。

风格来源：一份数据挖掘课程的 20 份课件、998 页，逐页量出来的色值、字号和坐标。
不限教学场景——讲课、培训、组会、答辩、项目汇报都用同一套版式，靠 `density` 切换密度。

> 效果预览：`examples/starter/deck.yaml` 跑一遍就是一份三页的成品。

## 它解决的问题

AI 做的 PPT 花哨，不是因为模型不会设计，是因为没人给它边界：颜色随便挑、每页自由排版、装饰随手加。
这里把边界写死——**颜色只有 8 个值，字号只有 8 档，每页只能选一种页型**。生成器没有"加个渐变"的接口，也就加不出来。

## 30 秒上手

```bash
pip install python-pptx pyyaml

python scripts/build.py examples/starter/deck.yaml -o out/demo.pptx
python scripts/check.py examples/starter/deck.yaml --pptx out/demo.pptx
```

`build.py` 和 `check.py` 只依赖 python-pptx + pyyaml，装完就能跑。

导出 PDF / 预览图另需 LibreOffice，路径用环境变量给（不写死在代码里）：

```bash
export LOK_NODE=/path/to/node
export LOK_CLI=/path/to/libreoffice-kit/lib/cli.js
python scripts/render.py out/demo.pptx --pdf out/demo.pdf --png out/preview
```

没有 LibreOffice Kit 时，`render.py` 会退回系统 `soffice`（只支持导 PDF）。

生成出来的是原生对象：文本框是文本框，卡片是形状，表格是一格一格。在 WPS / PowerPoint 里双击就能改字。

## 怎么接到自己的 AI 里

这不是一个 pip 包，没有 `install` 命令——它是一份 skill，靠"放进 skills 目录"生效：

```bash
git clone https://github.com/Luning-Yang-3/pptStyle ~/.claude/skills/pptstyle     # Claude Code
# 或者放进你所用工具的 skills 目录（如 DSH 的技能目录）
```

之后你对 AI 说"用这个风格做一份 XX 的 PPT"，它会读 `SKILL.md`、按五步流程走。

## 写一份演示

```yaml
palette: navy        # navy / ink / warm
density: teaching    # teaching(≤320字/页) / report(≤600字/页)

pages:
  - type: cover
    title: 一份不花哨的演示
    subtitle: 用 pptStyle 生成
    author: 你的名字 · 你的单位
    thesis: 先把结构理清，再谈设计

  - type: compare
    title: 旧做法 vs 新做法：差在哪
    kicker: 第二部分 · 对比
    cols: ["旧做法", "新做法"]
    rows:
      - [改一个数, 要翻十几页, 改一处源文件]
      - [加一页, 重新排版, 选个页型填字]
    takeaway: 差别不在快慢，在改完之后还敢不敢再改。
```

你只写中文内容，一个像素都不用碰。

## 页型

`cover` `map` `section` `concept` `compare` `cards` `flow` `code` `chart` `takeaway` `task` `next`

12 个页型全部实现，每个页型一个函数，坐标写在 `scripts/archetypes.py` 里。

## 参数

| 参数 | 取值 | 说明 |
|---|---|---|
| `palette` | `navy` / `ink` / `warm` | 整套换色，不新增第四种颜色 |
| `density` | `teaching` / `report` | 每页字数上限 320 / 600 |

想改具体色值，改 `tokens.yaml` 的 `palette`——所有页型都从这里取色，改一处全篇生效。

## 目录

```
tokens.yaml              设计令牌：色值、字号、网格
scripts/theme.py         令牌 + 绘图原语
scripts/archetypes.py    页型渲染函数
scripts/build.py         yaml -> pptx
scripts/check.py         质检：色值 / 字体 / 标题 / 密度 / 禁词
scripts/render.py        pptx -> pdf / png
references/voice.md      语言规则（含 34 万字语料的词频证据）
references/chart-rules.md 图表规则
examples/starter/        最小示例，三页，改代码先跑它
```

## 质检拦什么

- 颜色不在 `palette` 里（比如 #FF5722）
- 字体不在令牌里
- 标题超 18 个全角宽，或以"图/表"开头
- 每页字数超密度上限
- 出现禁词：赋能、助力、首先、综上所述、值得注意的是……

## 已知限制

- **字体**：原作是汉仪旗黑（商业字体，不能随仓库分发）。默认落思源黑体 / Noto Sans SC，想用旗黑就在 `tokens.yaml` 里改 `font.heading`，本机装了才生效。
- **页型**：12 个全部实现，用两份真实课件（共 26 页）验证过；换学科（比如文科、医学）的版式密集度可能要再调。
- **没有母版**：目前每页直接画形状，好处是可控，坏处是没法用 PowerPoint 的"新建幻灯片"复用版式。后续补一个 `templates/base.pptx`。

## 许可

MIT。字体不随本仓库分发。
