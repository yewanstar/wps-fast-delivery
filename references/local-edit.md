# 常用本地读写

读取复用已有工具：Word／PDF 使用 docread 索引和有界章节／页面；Excel 使用 `xlsx_get_cell_range`；PPT 使用 `pptx_extract_text` 的 slide_index（0 起算）。先定位实际文件、工作表、页面及待替换文字。

局部修改使用本 skill 的 `scripts/office_edit.py`。只支持 DOCX、XLSX、PPTX，输出是同格式的新文件；一次 JSON 计划可包含多个操作。使用 `load_workspace_dependencies` 返回的 Python，无需新装依赖。

```bash
<bundled-python> <skill-dir>/scripts/office_edit.py 输入.docx 新输出.docx 计划.json
```

## Word／PPT 文字替换

Word 默认替换正文及正文表格内的全部匹配。需要页眉／页脚时，以已读取的实际 part 路径指定 `part`。PPT 指定 slide（1 起算，按实际页面顺序），可进一步指定实际 shape_id。

```json
{"operations":[{"op":"replace_text","find":"旧文字","replace":"新文字"}]}
```

```json
{"operations":[{"op":"replace_text","slide":1,"shape_id":5,"find":"旧标题","replace":"新标题"}]}
```

支持同一段落内跨 run 的普通文字。新文字继承匹配起点的格式，其他 run、模板、图片和母版保留。段落换行、自动域、图表文字及复杂版式修改使用对应格式技能。没有匹配时直接报错，不生成看似成功的输出。

## Word 同级段落／编号续写

```json
{"operations":[{"op":"insert_paragraph","after":"现有分项的完整原文","text":"新增分项内容"}]}
```

`after` 精确定位唯一段落；新段落继承该段落的样式、首个文字样式与自动编号，插在它后面。不复制节分隔，不手打编号。适合同级分项续写；需要新层级／重新起号时用 `wps-docx-multilevel-headings`。返回 `needsNativeFields:true` 时，检查页码等字段是否需要更新并写回。确需桌面 WPS 更新时，先征得同意，再使用 `refresh:"fields"`。

## Word 表格定点填值

先读取实际表格结构。table 按所选 part 内表格出现顺序从 1 起算，row／col 是从 1 开始的行与网格列；有横向或纵向合并时写合并区域左上角。默认 part 为 `word/document.xml`。

```json
{"operations":[{"op":"write_table_cells","table":1,"cells":[{"row":3,"col":2,"text":"12"},{"row":4,"col":3,"text":"完成部署\n交付说明已更新"}]}]}
```

替换指定单元格全部文字，保留宽度、边框、底色与首段／首个文字 run 的样式；换行生成段落，制表符保留为制表符。其他单元格不变。含图片、域、内容控件或嵌套表格的单元格使用文档编辑工具。

## PPT 指定图片替换

先从实际目标页读出图片的 shape_id，输入本地 PNG／JPEG：

```json
{"operations":[{"op":"replace_image","slide":1,"shape_id":4,"image_path":"/绝对路径/新图片.png"}]}
```

只替换这个图片形状，保留位置、尺寸、旋转、裁剪与样式，其他共用旧图片的页面／形状不受影响。优先使用与原图相同比例的新图片；需改变裁剪或布局时再做对应页面编辑。仅支持页面上的普通图片形状，母版、背景、图表和组合图形的修改按实际结构处理。

## Excel 批量写入

cells 是实际坐标到值的映射；同一操作批量写同一工作表，多表使用多条操作。

```json
{"operations":[{"op":"write_cells","sheet":"报价","cells":{"B3":100,"C3":35000,"D3":{"formula":"=B3*C3"},"B8":"00128","B9":true,"B10":null}}]}
```

普通字符串总是文字（包括以 `=` 开头的字符串），公式使用 formula 对象，null 清空值并保留格式。合并区域写左上角；数组公式／数据表的修改交给 WPS 完整区域操作。修改后清除旧公式缓存并要求重新计算，业务金额以 WPS 读取结果为准。

## 返回与交付

脚本返回输出路径、操作计数、变动部件与耗时，并在无窗口下保存新文件。做一次静态检查，再按 [一次性后台验收](integrations.md#一次性后台验收) 用 WPS 本地 CLI 导出 QA 副本 PDF，查看代表输出。字段／公式缓存写回和动画放映按主流程处理。读取任务只检查所需内容。
