import argparse
from collections import Counter
from itertools import count
import os
from pathlib import Path
import re
from shutil import copyfileobj
from tempfile import TemporaryFile

WORD = re.compile(r'\b[a-z]{2,}\b')
TOTAL_NAME = "total_word_counts.xlsx"


def count_words_in_file(file_path):
    """读取TXT文件并统计每个英文单词的出现频率，排除只有一个字母的单词。"""
    try:
        with open(file_path, 'r', encoding='utf-8') as file:
            return Counter(
                match.group() for line in file for match in WORD.finditer(line.lower())
            )
    except FileNotFoundError:
        print(f"文件 {file_path} 未找到。")
        return None
    except Exception as e:
        print(f"处理文件时发生错误：{e}")
        return None


def _write_workbook(word_counts, output_file):
    try:
        import pandas as pd
    except ModuleNotFoundError as exc:
        if exc.name != "pandas":
            raise
        from openpyxl import Workbook

        workbook = Workbook(write_only=True)
        sheet = workbook.create_sheet("Sheet1")
        sheet.append(["Word", "Count"])
        for word, count in sorted(word_counts.items(), key=lambda item: item[1], reverse=True):
            sheet.append([word, count])
        workbook.save(output_file)
    else:
        df = pd.DataFrame(word_counts.items(), columns=['Word', 'Count'])
        df.sort_values(by='Count', ascending=False, inplace=True)
        df.to_excel(output_file, index=False)


def save_word_counts_to_excel(word_counts, output_file):
    """Write a completed workbook to a new name, preserving prior runs and edits."""
    requested = Path(output_file)
    with TemporaryFile() as workbook:
        _write_workbook(word_counts, workbook)
        workbook.seek(0)
        for index in count():
            path = requested if not index else requested.with_name(f"{requested.stem}-{index}.xlsx")
            try:
                handle = path.open("xb")
            except FileExistsError:
                continue
            with handle:
                copyfileobj(workbook, handle)
            print(f"数据已保存到 {path}")
            return


def process_folder(folder_path, output_folder):
    """处理指定文件夹内的所有TXT文件，每个文件生成一个Excel表格，并生成一个总的Excel表格。"""
    total_word_counts = Counter()
    try:
        for filename in os.listdir(folder_path):
            if filename.lower().endswith('.txt'):
                file_path = os.path.join(folder_path, filename)
                word_counts = count_words_in_file(file_path)
                if word_counts:
                    total_word_counts.update(word_counts)
                    name = f"{filename[:-4]}_word_counts.xlsx"
                    if name.casefold() == TOTAL_NAME:
                        name = f"{filename[:-4]}_word_counts-detail.xlsx"
                    output_excel_file = os.path.join(output_folder, name)
                    save_word_counts_to_excel(word_counts, output_excel_file)
    except FileNotFoundError:
        print(f"文件夹 {folder_path} 未找到。")
    except Exception as e:
        print(f"处理文件夹时发生错误：{e}")
    # 最后，保存总的Excel表格
    if total_word_counts:
        total_output_file = os.path.join(output_folder, TOTAL_NAME)
        save_word_counts_to_excel(total_word_counts, total_output_file)

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Count English words from UTF-8 text files.")
    parser.add_argument("source", nargs="?", default="txt_path")
    parser.add_argument("destination", nargs="?", default="excel_path")
    args = parser.parse_args()
    process_folder(args.source, args.destination)
