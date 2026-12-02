# -*- coding: utf-8 -*-
"""
单词表转换工具 —— 把 Excel 词表整理成网页可直接读取的 vocabulary.csv

用法：
  方式一（推荐）：双击同文件夹里的「一键转换.bat」
  方式二：命令行执行 python 单词表转换工具.py
  方式三：指定文件 python 单词表转换工具.py 词表.xlsx

词表格式（从 A 列开始）：
  A 列 = 单元（如 Unit 1 Happiness），可以用合并单元格，也可以每行重复填
  B 列 = 英文（如 take stock of）
  C 列 = 中文（如 观察；评估）

说明：
  · 输出的 vocabulary.csv 固定生成在本脚本所在文件夹，与从哪里运行无关
  · 输出为 UTF-8 带 BOM，用 Excel 双击打开也不会乱码
  · 读取 xlsx 只需要 openpyxl；若已装 pandas 也可自动使用
  · 缺少库时：Win+R → cmd → pip install openpyxl
"""

import csv
import glob
import os
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
OUTPUT = os.path.join(BASE, 'vocabulary.csv')
HEADER = ['unit', 'en', 'cn']
MAX_UNIT_PRINT = 12

HEADER_A = {'单元', '单元名', '单元名称', 'unit', 'units', 'unit name'}
HEADER_B = {'英文', '单词', '英语', 'en', 'english', 'word', 'words'}


def say(emoji, text):
    """打印一行；控制台不支持 emoji 时自动退化为纯文本。"""
    try:
        print('%s %s' % (emoji, text))
    except UnicodeEncodeError:
        print(text)


def fail(text):
    say('❌', text)
    sys.exit(1)


def norm(v):
    """单元格值归一化：空值统一为 None，其余转成去空白的字符串。"""
    if v is None:
        return None
    s = str(v).strip()
    return s or None


def pick_sheet(names):
    if not names:
        fail('这个工作簿里没有任何工作表')
    for want in ('工作表1', 'Sheet1'):
        if want in names:
            return want
    return names[0]


def pick_xlsx():
    """在脚本所在文件夹里找 xlsx，跳过 Excel 打开时产生的 ~$ 临时文件。"""
    files = sorted(
        os.path.basename(f) for f in glob.glob(os.path.join(BASE, '*.xlsx'))
        if not os.path.basename(f).startswith('~$')
    )
    if not files:
        fail('脚本所在文件夹里没有 .xlsx 文件：\n'
             '    %s\n'
             '   请把词表和本程序放在同一个文件夹下。' % BASE)
    if len(files) > 1:
        say('💡', '文件夹里有 %d 个 xlsx，本次使用：%s' % (len(files), files[0]))
    return os.path.join(BASE, files[0])


def load_rows(path):
    """读取工作表，返回 (rows, sheet_name, engine)。rows 为二维列表。"""
    # ---- 首选 openpyxl：轻量、纯 Python ----
    try:
        import openpyxl
    except ImportError:
        openpyxl = None

    if openpyxl is not None:
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                sheet = pick_sheet(list(wb.sheetnames))
                ws = wb[sheet]
                rows = [[norm(v) for v in r] for r in ws.iter_rows(values_only=True)]
            finally:
                wb.close()
            return rows, sheet, 'openpyxl'
        except SystemExit:
            raise
        except Exception as e:
            fail('打开 %s 失败：%s' % (os.path.basename(path), e))

    # ---- 退路：pandas ----
    try:
        import pandas as pd
    except ImportError:
        fail('缺少读取 Excel 的库。请按 Win+R 输入 cmd，执行：\n'
             '    pip install openpyxl')

    try:
        book = pd.ExcelFile(path)
        sheet = pick_sheet(list(book.sheet_names))
        df = pd.read_excel(path, sheet_name=sheet, header=None)
    except SystemExit:
        raise
    except Exception as e:
        fail('读取 %s 失败：%s' % (os.path.basename(path), e))

    rows = []
    for _, r in df.iterrows():
        vals = []
        for v in list(r):
            if v is None:
                vals.append(None)
            else:
                try:
                    vals.append(None if pd.isna(v) else norm(v))
                except (TypeError, ValueError):
                    vals.append(norm(v))
        rows.append(vals)
    return rows, sheet, 'pandas'


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('-')]
    if args:
        path = args[0]
        if not os.path.isabs(path):
            cand = os.path.join(BASE, path)
            path = cand if os.path.exists(cand) else os.path.abspath(path)
        if not os.path.exists(path):
            fail('文件不存在：%s' % args[0])
    else:
        path = pick_xlsx()

    rows, sheet, engine = load_rows(path)

    width = max([len(r) for r in rows] or [0])
    if width == 0:
        fail('工作表「%s」里没有读取到数据，请确认词条填在 A/B/C 列' % sheet)
    if width < 3:
        fail('%s 只有 %d 列，需要三列：A=单元 / B=英文 / C=中文'
             % (os.path.basename(path), width))

    data = []
    unit = None
    no_cn = []
    dup = {}
    header_checked = False

    for i, r in enumerate(rows):
        a = r[0] if len(r) > 0 else None
        b = r[1] if len(r) > 1 else None
        c = r[2] if len(r) > 2 else None

        if not header_checked:
            header_checked = True
            if i == 0 and a and b and a.lower() in HEADER_A and b.lower() in HEADER_B:
                continue

        if a:                       # A 列有值 → 更新当前单元（合并单元格只在首行有值）
            unit = a
        if not b:                   # B 列为空 → 不是词条行
            continue
        if not c:                   # 有英文没中文 → 跳过并记录
            no_cn.append(b)
            continue

        key = unit + '\u0001' + b
        if key in dup:
            dup[key] += 1
            continue
        dup[key] = 1
        data.append([unit or '未分组', b, c])

    if not data:
        fail('没有解析到任何词条，请检查：\n'
             '   · A 列是否填了单元名（如 Unit 1 Happiness）\n'
             '   · B 列是否是英文、C 列是否是中文释义\n'
             '   · 数据是否从 A 列开始（前面不要空列）')

    try:
        with open(OUTPUT, 'w', newline='', encoding='utf-8-sig') as f:
            writer = csv.writer(f)
            writer.writerow(HEADER)
            writer.writerows(data)
    except PermissionError:
        fail('写不进 %s\n   如果这个 csv 正在 Excel 里打开着，请先关掉再重试。' % OUTPUT)
    except Exception as e:
        fail('写入失败：%s' % e)

    # ---------- 汇总 ----------
    order, count = [], {}
    for r in data:
        if r[0] not in count:
            count[r[0]] = 0
            order.append(r[0])
        count[r[0]] += 1

    say('✅', '转换完成')
    print('   来源：%s（工作表：%s，读取方式：%s）'
          % (os.path.basename(path), sheet, engine))
    print('   词条：%d 条，单元 %d 个' % (len(data), len(order)))
    print('   输出：%s' % OUTPUT)
    for i, u in enumerate(order):
        if i >= MAX_UNIT_PRINT:
            print('        … 其余 %d 个单元略' % (len(order) - MAX_UNIT_PRINT))
            break
        print('        %s  %d 词' % (u, count[u]))

    if no_cn:
        say('⚠️', '%d 条缺中文释义已跳过：%s' % (len(no_cn), '、'.join(no_cn[:8])))
    dups = [k.split('\u0001')[1] for k, v in dup.items() if v > 1]
    if dups:
        say('⚠️', '%d 条重复词条已合并（同单元同单词）：%s'
            % (len(dups), '、'.join(dups[:8])))

    say('📄', '下一步：把 vocabulary.csv 和 index.html 放在同一个文件夹里（或一起上传到仓库）')


def pause_if_needed():
    """双击运行时留住窗口，否则出错信息一闪就没了。"""
    if len([a for a in sys.argv[1:] if not a.startswith('-')]) > 0:
        return
    try:
        if sys.stdout is not None and sys.stdout.isatty():
            input('\n按回车键关闭…')
    except (EOFError, KeyboardInterrupt, OSError):
        pass


def run():
    try:
        main()
        return 0
    except SystemExit as e:
        return e.code if isinstance(e.code, int) else 1
    except KeyboardInterrupt:
        print('\n已取消')
        return 130
    except Exception as e:
        say('❌', '运行出错：%s: %s' % (type(e).__name__, e))
        return 1
    finally:
        pause_if_needed()


if __name__ == '__main__':
    sys.exit(run())
