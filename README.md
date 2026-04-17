# 通用 PPT 生成器

用一个文本文件描述你的 PPT 内容，脚本自动生成 `.pptx` 文件。

---

## 第一次使用：安装环境

打开终端，运行一次即可，之后不需要再装：

```bash
pip install python-pptx pyyaml
```

---

## 使用流程

### 第一步：写内容文件

新建一个 `.yaml` 文件，描述你的 PPT 内容。
建议让ai直接生成 需要提供example.yaml或者readme.md参考

**最简单的例子：**

```yaml
meta:
  theme: blue

slides:
  - type: cover
    title: "我的演示"
    subtitle: "副标题"
    date: "2026年4月"

  - type: bullets
    title: "核心要点"
    items:
      - "第一个要点"
      - "第二个要点"
      - "第三个要点"

  - type: closing
    title: "谢谢"
```

### 第二步：运行脚本

```bash
python3 ~/claude_works/ppt_generator/ppt_gen.py 你的文件.yaml 输出.pptx
```

比如：

```bash
python3 ~/claude_works/ppt_generator/ppt_gen.py ~/Desktop/我的PPT.yaml ~/Desktop/我的PPT.pptx
```

### 第三步：用 PowerPoint 或 Keynote 打开生成的 `.pptx` 文件

---

## 主题颜色

在文件开头的 `meta` 里设置：

```yaml
meta:
  theme: blue    # 蓝色（默认）
```

| 主题名 | 效果 |
|--------|------|
| `blue` | 深蓝配绿，商务感 |
| `dark` | 深色背景，科技感 |
| `green` | 绿色系，清爽 |
| `red`  | 红色系，醒目 |

---

## 幻灯片类型速查

### `cover` — 封面

```yaml
- type: cover
  title: "主标题"
  subtitle: "副标题"
  date: "2026年4月"
  tag: "可选标签"
```

---

### `bullets` — 要点列表

```yaml
- type: bullets
  title: "这张幻灯片的标题"
  items:
    - "第一个要点"
    - "第二个要点"
    - ""              # 空行，用于分隔
    - "第三个要点"
  highlight: "底部强调语（可选，删掉这行就没有）"
```

---

### `data_cards` — 数据卡片

适合展示 2-4 个重要数字或指标。

```yaml
- type: data_cards
  title: "关键数据"
  cards:
    - number: "351万"
      label: "参与人数"
      sub: "补充说明（可选）"
      color: primary
    - number: "94.4%"
      label: "支持率"
      color: danger
```

---

### `two_column` — 两栏对比

```yaml
- type: two_column
  title: "对比标题"
  vs: true          # 是否显示中间的 VS，不需要改成 false
  left:
    title: "左栏标题"
    color: primary
    items:
      - "要点一"
      - "要点二"
  right:
    title: "右栏标题"
    color: danger
    items:
      - "要点一"
      - "要点二"
```

---

### `table` — 表格

```yaml
- type: table
  title: "表格标题"
  headers: ["列名1", "列名2", "列名3"]
  rows:
    - ["数据A", "数据B", "数据C"]
    - ["数据D", "数据E", "数据F"]
```

---

### `timeline` — 时间线

5个以内横向排列，6个以上自动变成纵向列表。

```yaml
- type: timeline
  title: "发展历程"
  stages:
    - label: "阶段名称"
      period: "时间"
      desc: "这个阶段的简短描述"
      color: primary
    - label: "第二阶段"
      period: "时间"
      desc: "描述"
      color: accent
```

---

### `grid` — 四格卡片

适合「四要素」「四步骤」类内容，固定 2×2 布局。

```yaml
- type: grid
  title: "四大要素"
  cards:
    - number: "01"
      title: "要素名称"
      desc: "详细说明"
      color: primary
    - number: "02"
      title: "要素名称"
      desc: "详细说明"
      color: accent
    - number: "03"
      title: "要素名称"
      desc: "详细说明"
      color: danger
    - number: "04"
      title: "要素名称"
      desc: "详细说明"
      color: purple
```

---

### `quote` — 引言/金句

```yaml
- type: quote
  text: "放一句重要的话，20到50字效果最好。"
  author: "说这句话的人或来源"
  context: "背景说明（可选）"
```

---

### `comparison` — 多对象横向对比

适合比较 3-6 个对象。

```yaml
- type: comparison
  title: "横向对比"
  rows:
    - label: "对象A"
      diff: "与其他对象的核心差异描述"
      tag: "标签（可选）"
      color: primary
    - label: "对象B"
      diff: "差异描述"
      color: accent
```

---

### `closing` — 结语

```yaml
- type: closing
  title: "结束语"
  subtitle: "副标题"
  lines:
    - "补充信息"
    - "联系方式等"
```

---

## 颜色可选值

所有支持 `color` 的地方，可填以下任意一个：

| 值 | 显示效果 |
|----|---------|
| `primary` | 主题主色 |
| `secondary` | 主题次色 |
| `accent` | 强调色（通常是绿色） |
| `danger` | 警示色（通常是红色） |
| `purple` | 紫色 |
| `blue` | 固定蓝色 |
| `green` | 固定绿色 |
| `red` | 固定红色 |
| `teal` | 蓝绿色 |
| `orange` | 橙色 |

---

## 完整示例文件

参考 `example.yaml`，里面包含所有类型的演示。

```bash
python3 ~/claude_works/ppt_generator/ppt_gen.py \
  ~/claude_works/ppt_generator/example.yaml \
  ~/Desktop/示例.pptx
```

---

## 常见问题

**Q：运行后提示「No module named 'pptx'」**
```bash
pip install python-pptx pyyaml
```

**Q：中文显示乱码或方框**
在 PowerPoint/Keynote 中手动替换字体为系统已安装的中文字体（如苹方、微软雅黑）。

**Q：想修改已有 PPT 内容**
直接编辑 `.yaml` 文件，重新运行脚本覆盖输出文件即可。

**Q：YAML 文件格式报错**
YAML 对缩进要求严格，用**空格**缩进（不能用 Tab），每级缩进 2 个空格。
