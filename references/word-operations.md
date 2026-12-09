# WPS 文字


常见文字替换／纯文本表格填值可直接使用 `wps-fast-delivery` 的 `scripts/office_edit.py`（参数见其 `references/local-edit.md`）。

通用交付流程使用 `wps-fast-delivery`，此处只补 Word 差异。

- 本地读取使用 `read-local-documents`；创建或修改使用 `documents`。只有真实多级标题编号才加载 `wps-docx-multilevel-headings`。
- 已有模板局部替换时保留段落内不同 run 的强调、链接与域；避免整段赋值破坏格式。
- 编辑已打开文档时，用可用的文档／段落工具定位完整路径及目标范围；静态文件处理能完成的批量修改优先在后台完成。
- 原生范围、修订、书签、批注或原生表格操作可按 [工具索引](word-tool-catalog.md) 查询 Advanced 当前 Schema，显式传 `document:full_name`。原生字符偏移按 UTF-16 及工具边界解释，不把 Python 字符串位置直接当成 WPS 范围。
- 固定 Word 报表反复使用同一 Excel 数据时，复用 Assistant 的 Transform 和 Render；规则执行后回读目标内容，域／目录和分页仍使用原有原生验收。业务模板、真实多级编号以及段落内格式保留规则继续有效，不能用整段替换取代。
- DOCX 默认使用 [WPS 无窗口 PDF 验收](integrations.md#一次性后台验收)。实际更新目录和域并写回文件需要桌面 WPS，先征得用户同意，再用 `refresh:"fields"` 验收关键结果。正文 Fields.Count 不包含全部页眉页脚域，页码和目录以实际文件与 PDF 为准。

只查本次操作的工具参数和 Mac 实现状态；旧上游清单不能当作本机可用性证明。服务选择、重复报表和当前聊天缺工具时的连接方式见 [已安装集成](integrations.md)。
