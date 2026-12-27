# EnglishWordFreqStat
A word frequency statistic for English words.

## 从纯文本生成词频表

准备一个独立的输入目录，放入 UTF-8 编码的 `.txt` 文件。另建空的输出目录，避免覆盖同名结果。本仓库的 `case/` 是已有材料，演练请另外建目录。

```bash
mkdir -p example-input example-output
printf 'Cloud cloud rain.\n' > example-input/weather.txt
python3 -B code_py/txt2excel.py example-input example-output
```

示例会生成 `weather_word_counts.xlsx` 和 `total_word_counts.xlsx`。两张表均应包含 `cloud = 2`、`rain = 1`，列名为 `Word` 与 `Count`。程序只扫描输入目录的第一层，忽略大小写和单字母，不合并词形。没有有效词的文件不生成表格。

词频计算只用 Python 标准库。写入工作簿优先沿用已安装的 pandas 及其 Excel 写入引擎。未装 pandas 时可直接用 openpyxl，按频次降序排列，同频词沿用首次出现顺序。两种写法的工作簿样式与同频顺序可能不同。

总表专用名为 `total_word_counts.xlsx`。若输入中有 `total.txt`，它的明细保存为 `total_word_counts-detail.xlsx`。同名文件已存在时，工作簿会在文件名末尾加 `-1`、`-2` 等序号，保留原件。以本轮命令打印的路径为准。

其他格式转换脚本有各自的依赖，直接运行前应检查示例目录。`rename.py` 含批量改名和删除配置文件的历史逻辑，避免对原件执行。

## 离线测试

准备好 openpyxl 后运行 `python3 -B -m unittest discover -s tests`。测试仅使用临时样本，覆盖分词、总表回读和脚本导入行为。
