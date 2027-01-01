# SheetAudit 电子表格数据核验工具

本地运行的 CSV、Excel 数据质量检查器，不修改源文件，不联网传输。
支持必填列空值、数字格式、重复关联键、数量×单价与金额的偏差检查。
不把空白当成 0，不计算 Excel 公式，也不宣称代替财务审核。

安装 Python 3.10 或更高版本后，在项目目录执行：

    python -m pip install .
    sheetaudit examples/invoices.csv --rules examples/rules.json
    sheetaudit 表格.xlsx --sheet 工作表名 --rules examples/rules.json

样例全部虚构，故意包含异常。结果为 JSON，仅显示问题类型、行号与列名。
退出码 0=未发现问题；1=有问题；2=输入无效。测试运行命令：

    python -m unittest discover -s tests -v

请勿提交公司或个人隐私数据。多工作表时必须指定工作表名。
