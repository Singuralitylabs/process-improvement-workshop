# ワーク2：売上明細と店舗マスターを店舗コードで照合し、地域ごとの売上合計を求める。
# 引数なしでは内蔵サンプルを集計して画面に表示する。
# 売上CSV・店舗マスターCSV・出力先を指定すると、結果を入力とは別のCSVに保存する。

import csv
import io
import sys
from collections import defaultdict
from pathlib import Path


DEMO_SALES = """date,store_code,amount
2026-12-01,S001,1200
2026-12-01,S002,800
2026-12-02,S001,1500
2026-12-02,S002,1000
"""
DEMO_MASTER = """store_code,store_name,region
S001,東京店,東京
S002,大宮店,埼玉
"""


# 入力: name はファイル名、contents はCSV本文、header は期待する列名の一覧。
# 出力: （ファイル名と行番号を示す文字列, 前後の空白を除いた値の一覧）を行ごとに返す。
# 見出しや値に不備がある場合は ValueError。
def data_rows(name, contents, header):
    reader = csv.reader(io.StringIO(contents, newline=""), strict=True)
    try:
        if next(reader, None) != header:
            raise ValueError("見出しは {} の順にしてください".format(",".join(header)))
        for row in reader:
            fields = [field.strip() for field in row]
            if len(fields) != len(header) or not all(fields):
                raise ValueError("{}列すべてに値を入れてください".format(len(header)))
            yield "{}（{}行目）".format(name, reader.line_num), fields
    except (ValueError, csv.Error) as error:
        raise ValueError("{}（{}行目）: {}".format(name, reader.line_num or 1, error)) from error


# 入力: name は店舗マスターのファイル名、contents はCSV本文。
# 出力: 店舗コードをキー、地域を値とする辞書。コードの重複やデータなしは ValueError。
def load_store_master(name, contents):
    regions = {}
    for location, (store_code, store_name, region) in data_rows(
        name, contents, ["store_code", "store_name", "region"]
    ):
        if store_code in regions:
            raise ValueError("{}: 店舗コード {} が重複しています".format(location, store_code))
        regions[store_code] = region
    if not regions:
        raise ValueError("{}: 店舗マスターにデータがありません".format(name))
    return regions


# 入力: name は売上CSVのファイル名、contents はCSV本文、regions は店舗コードから地域を引く辞書。
# 出力: （明細件数, 地域ごとの売上合計の辞書）。未登録の店舗コードや不正な金額は ValueError。
def summarize_by_region(name, contents, regions):
    totals = defaultdict(int)
    count = 0
    for location, (date, store_code, amount) in data_rows(
        name, contents, ["date", "store_code", "amount"]
    ):
        if store_code not in regions:
            raise ValueError("{}: 店舗コード {} がマスターにありません".format(location, store_code))
        if not amount.isascii() or not amount.isdecimal():
            raise ValueError("{}: 金額は0以上の整数にしてください".format(location))
        totals[regions[store_code]] += int(amount)
        count += 1
    if not count:
        raise ValueError("{}: 売上明細がありません".format(name))
    return count, totals


# 入力: totals は地域をキー、売上合計を値とする辞書。
# 出力: 見出し region,amount を持ち、地域名順に並べたCSV文字列。
def to_csv(totals):
    result = io.StringIO(newline="")
    writer = csv.writer(result, lineterminator="\n")
    writer.writerow(["region", "amount"])
    writer.writerows(sorted(totals.items()))
    return result.getvalue()


# 入力: args はスクリプト名を除いた引数の一覧。空、または［売上CSV, 店舗マスターCSV, 出力CSV］。
# 出力: 戻り値はなし。集計概要を表示し、CSVは画面に表示するか指定先に保存する。
def main(args):
    # 出力先を指定しない限り、ファイルは作らない。
    output = None
    # 引数がなければ、内蔵サンプルを使う。
    if not args:
        # エラー表示用のファイル名と、内蔵の売上CSV本文を用意する。
        sales_name, sales = "sales.csv", DEMO_SALES
        # エラー表示用のファイル名と、内蔵の店舗マスター本文を用意する。
        master_name, master = "store_master.csv", DEMO_MASTER
    # 引数が3つなら、PCにあるCSVを使う。
    elif len(args) == 3:
        # 売上CSV、店舗マスターCSV、出力先を Path に変換する。
        sales_path, master_path, output = map(Path, args)
        # 出力先は .csv に限定し、パスを解決してから入力2ファイルと比較する。
        if output.suffix.lower() != ".csv" or output.resolve() in {
            sales_path.resolve(), master_path.resolve()
        }:
            # 入力と同じファイルなどには、書き込まずに停止する。
            raise ValueError("出力先には入力ファイルとは別のCSVを指定してください")
        # 売上CSVのファイル名と本文を取得する。UTF-8のBOMがあれば取り除く。
        sales_name, sales = sales_path.name, sales_path.read_text(encoding="utf-8-sig")
        # 同じ方法で店舗マスターのファイル名と本文も取得する。
        master_name, master = master_path.name, master_path.read_text(encoding="utf-8-sig")
    # 引数が0個でも3個でもない場合は実行しない。
    else:
        # 正しい引数の渡し方を示して停止する。
        raise ValueError("引数なし、または work2.py <売上CSV> <店舗マスターCSV> <出力CSV> で実行してください")

    # 店舗マスターを検証し、店舗コードから地域を引ける辞書を作る。
    regions = load_store_master(master_name, master)
    # 売上の店舗コードを地域に置き換えて、明細件数と地域別の合計を求める。
    count, totals = summarize_by_region(sales_name, sales, regions)
    # 検証・集計が終わった結果を、保存・表示に使うCSV文字列にする。
    report = to_csv(totals)
    # 出力先が指定されたときだけファイルを保存する。
    if output is not None:
        # 出力先の親フォルダがなければ、中間フォルダも含めて作る。
        output.parent.mkdir(parents=True, exist_ok=True)
        # Excelで開きやすいUTF-8 BOM付きで書き出す。
        output.write_text(report, encoding="utf-8-sig")
    # 明細の件数と売上総額を画面に表示する。
    print("明細 {}件 / 売上合計 {:,}円".format(count, sum(totals.values())))
    # 出力先がない場合は、その場でCSVの内容を確認できるようにする。
    if output is None:
        # CSV自身に末尾の改行があるので、表示時に改行を足さない。
        print(report, end="")
    # ファイルに保存した場合は、CSV本文の代わりに保存先を表示する。
    else:
        # 開くべき出力ファイルのパスを伝える。
        print("出力先: {}".format(output))


if __name__ == "__main__":
    try:
        main(sys.argv[1:])
    except (OSError, ValueError) as error:
        sys.exit("エラー: {}".format(error))