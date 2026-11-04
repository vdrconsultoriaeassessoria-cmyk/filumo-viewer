# 数字格式回归夹具

这里的文件全部是**合成数据**，用于验证 Excel 数字格式（货币、百分比、日期、内置格式）：

- `currency-formats.xlsx` / `.xls`：10 个货币/百分比/日期格式，和 `moeda-formatos.referencia-libreoffice-ptbr.csv` 对应。
- `builtin-formats.xlsx` / `.xls`：内置 `numFmtId` 5–8、9、10、14、37–44。
- `date1904.xlsx` / `.xls`：1904 日期系统。
- `misc-formats.xlsx` / `.xls`：文本、布尔、General、普通格式和错误值。

生成方式：`openpyxl` 写 `.xlsx`，LibreOffice 26.8（pt-BR）转成 `.xls`。文件中没有真实用户数据。
