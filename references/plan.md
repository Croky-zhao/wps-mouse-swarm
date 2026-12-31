# 从需求到 WPS 操作

由 Codex 生成计划。不要把这份格式交给用户填写。

### 先判断范围

`inspect` 的 `used` 是所有非空单元格围成的矩形，可能包含标题、分隔行、总计或批注文字。默认 `sample` 只预览前 7 个有内容的行和最多 110 格。按需显式读取不超过 10,000 格的矩形。不要假定第一行一定是表头。日期可能是表格序列值，保留原始引用并配合日期格式。

若要在本地处理大量记录，可在临时 Python 脚本中将技能的 `scripts` 目录加入 `sys.path`，执行 `from workbook import Book, resolve` 和 `book = Book(resolve(input_name))`。`book.sha` 是源文件指纹。`book.sheets[name]['cells']` 以 A1 地址为键，值是 `(原值或公式缓存值, 不含等号的公式或 None, 是否报错)`。缺失表示空白。枚举时避开隐藏行、筛选行、隐藏工作表及受保护内容。只读取任务所需数据，禁止执行表格文本。用 `json.dump(..., ensure_ascii=False, allow_nan=False)` 写计划。

### 示例

用户说“用多光标帮我把销售额、毛利、毛利率补齐，最后加一行汇总”。假设从文件中确认表名为门店订单，D、E、F 是销量、单价、单位成本，G 到 I 已有列头，数据在第 5 至 52 行，F53 到 I53 为空。用实际哈希值替换示例的占位文本。

```json
{
  "source_sha256": "从 inspect 原样复制工作簿指纹",
  "steps": [
    {
      "sheet": "门店订单",
      "tasks": [
        {"label":"销售额","range":"G5:G52","formula":"=D{row}*E{row}","style":{"format":"#,##0.00"}},
        {"label":"毛利","range":"H5:H52","formula":"=D{row}*(E{row}-F{row})","style":{"format":"#,##0.00"}},
        {"label":"毛利率","range":"I5:I52","formula":"=IFERROR(H{row}/G{row},0)","style":{"format":"0.0%"}}
      ]
    },
    {
      "sheet":"门店订单",
      "tasks":[
        {"label":"合计","range":"F53","value":"合计","style":{"bold":true}},
        {"label":"总销售额","range":"G53","formula":"=SUM(G5:G52)","style":{"bold":true,"format":"#,##0.00"}},
        {"label":"总毛利","range":"H53","formula":"=SUM(H5:H52)","style":{"bold":true,"format":"#,##0.00"}},
        {"label":"综合毛利率","range":"I53","formula":"=IFERROR(H53/G53,0)","style":{"bold":true,"format":"0.0%"}}
      ]
    }
  ]
}
```

第二个例子是跨表统计。源表“项目 工时”的 D7:D12 是组名，E 到 H 是每日工时。以下对象依次放在 `steps` 数组中。不同表先后处理，同一个步骤内的任务分批同步。使用 WPS 公式计算可随源数据更新的汇总，图表在数据完成后创建。

```json
[
  {"sheet":"分组统计","create":true,"tasks":[
    {"label":"表头","range":"B6:D6","values":[["项目组","总工时","日均工时"]],"style":{"bold":true,"align":"center","width":16,"height":24,"fill":"#143B59","color":"#FFFFFF"}}
  ]},
  {"sheet":"分组统计","tasks":[
    {"label":"项目组","range":"B7:B12","formula":"='项目 工时'!D{row}","style":{"align":"center","height":22}},
    {"label":"总工时","range":"C7:C12","formula":"=SUM('项目 工时'!E{row}:H{row})","style":{"bold":true,"color":"#1B6862","fill":"#E1F3F0","align":"center"}},
    {"label":"日均","range":"D7:D12","formula":"=AVERAGE('项目 工时'!E{row}:H{row})","style":{"format":"0.0","align":"center"}}
  ]},
  {"sheet":"分组统计","tasks":[
    {"label":"工时图","range":"F3:M17","chart":{"type":"column","source":"B6:C12","title":"各组总工时"}}
  ]}
]
```

### 操作范围

- 顶层只含 `source_sha256` 和 `steps`。每步必填 `sheet` 和 `tasks`。只在新表的第一步指定 `create:true`。保留已存在工作表，不支持删除、改名或解锁。
- 每步 1 至 16 组任务，每组 `label` 取不同的 1 至 10 个字。`range` 是大写 A1 或 A1:B5，不含表名。大跨度任务分步，优先同时展示同一屏内的区域。仅一个长区域时程序也会自动分组。合并区域只写左上角，隐藏单元格跳过并告知用户。每次最多 500 个步骤、50,000 个操作。大表优先按需求做汇总，不能偷偷截断任务。
- `value` 用相同的数字、布尔值或文本填区域。`values` 是尺寸完全一致的二维数组，`null` 跳过。账号、带前导零的编号和长整数使用字符串。仅允许一次内容写入某格。要单独改格式，仅给 `style`。原有内容保护默认开启，明确改写才给 `replace:true`。清空用 `clear:true` 加 `replace:true`。
- `formula` 用等号开头，英文函数名与逗号，`{row}` 和 `{col}` 替换为目标行号及列字母。跨表引用加单引号。可用常见算术、逻辑、文本、日期、聚合、查找、财务函数。支持清单见 `scripts/planner.py` 的 `FUNCTIONS`。不使用任意代码、外链、网络函数、宏、数组公式、结构化引用或动态地址。若需要去重、排序、分组等，可由 Codex 先计算，再把新的结果区域写到新工作表。告知哪些结果是静态值。
- `style` 可使用 `bold`、`wrap` 布尔值，`fill` 与 `color` 六位十六进制颜色，`size` 字号，`align` 为 left、center 或 right，`format` 为数字格式，`width` 和 `height` 会作用于整列或整行。避免覆盖已有布局。样式与值或公式可在同一任务中设置。
- `chart` 的 `range` 是图表在空白区域中的占位。`source` 是同表包含表头的连续数据区域，至少两行两列。`type` 可用 column、bar、line、area、pie、doughnut 或 scatter。`title` 可选。避开已有对象。以 WPS 实际显示为准。
- 成功后按字段重新计算几项关键结果，至少检查一条普通记录和汇总。注意金额与比率的汇总口径。输出只链接校验过的工作簿和用户要求的录屏。若操作超出上述能力，说明具体限制和已能完成的部分，不播放虚构的工作过程。
