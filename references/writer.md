# Word 排版细节

仅在分页或标题问题需要处理时读取；常规路径见 `wps-fast-delivery` 及 [文字操作](word-operations.md)。

标题需要与下段同页时使用 keepWithNext；短说明块按需使用 keepLines 和孤行控制。原生样页关注断裂编号、孤立标题、图片裁切与意外空白页。仅扩大检查到出现异常的相邻范围。
