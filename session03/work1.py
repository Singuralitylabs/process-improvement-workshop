# ワーク1：日別の売上CSVをまとめ、店舗ごとの売上合計を求める。
# 引数なしでは内蔵サンプルを集計して画面に表示する。
# 入力フォルダと出力先を指定すると、フォルダ直下のCSVを読み、入力とは別のCSVに保存する。

import csv
import io
import sys
from collections import defaultdict
from datetime import date
from pathlib import Path


HEADER = ["date", "store", "amount"]
DEMO_FILES = {
    "2026-12-01.csv": "date,store,amount\n2026-12-01,東京店,1200\n2026-12-01,大宮店,800\n",
    "2026-12-02.csv": "date,store,amount\n2026-12-02,東京店,1500\n2026-12-02,大宮店,1000\n",
}


# 入力: sources は（ファイル名, CSV本文）の組の一覧。見出しは date,store,amount。
# 出力: （明細件数, 店舗名ごとの売上合計の辞書）。入力に不備があれば ValueError。
def summarize(sources):
    totals = defaultdict(int)
    count = 0
    for name, text in sources:
        rows = csv.reader(io.StringIO(text, newline=""), strict=True)
        try:
            if next(rows, None) != HEADER:
                raise ValueError("見出しは date,store,amount の順にしてください")
            for row in rows:
                if len(row) != 3 or not row[0].strip() or not row[1].strip():
                    raise ValueError("日付・店舗・金額の3列が必要です")
                amount = row[2].strip()
                if not amount.isascii() or not amount.isdecimal():
                    raise ValueError("金額には0以上の整数を指定してください")
                totals[row[1].strip()] += int(amount)
                count += 1
        except (ValueError, csv.Error) as error:
            raise ValueError("{}（{}行目）: {}".format(name, rows.line_num or 1, error)) from error
    if not count:
        raise ValueError("集計対象の明細がありません")
    return count, totals


# 入力: totals は店舗名をキー、売上合計を値とする辞書。
# 出力: 見出し store,amount を持ち、店舗名順に並べたCSV文字列。
def to_csv(totals):
    result = io.StringIO(newline="")
    writer = csv.writer(result, lineterminator="\n")
    writer.writerow(["store", "amount"])
    writer.writerows(sorted(totals.items()))
    return result.getvalue()


def load_sources(folder):
    sources = []
    for path in sorted(folder.iterdir()):
        if not path.is_file() or path.suffix.lower() != ".csv":
            continue
        try:
            valid_name = date.fromisoformat(path.stem).isoformat() + ".csv"
        except ValueError:
            valid_name = None
        if path.name != valid_name:
            raise ValueError("{}: ファイル名は実在する日付の YYYY-MM-DD.csv にしてください".format(path.name))
        try:
            sources.append((path.name, path.read_text(encoding="utf-8-sig")))
        except UnicodeError as error:
            raise ValueError("{}: UTF-8のCSVにしてください".format(path.name)) from error
    if not sources:
        raise ValueError("入力フォルダ直下にCSVがありません")
    return sources


# 入力: args はスクリプト名を除いた引数の一覧。空、または［入力フォルダ, 出力CSV］。
# 出力: 戻り値はなし。集計概要を表示し、CSVは画面に表示するか指定先に保存する。
def main(args):
    # 出力先を指定しない限り、ファイルは作らない。
    output = None
    # 引数がなければ、内蔵サンプルを使う。
    if not args:
        # サンプルの辞書を（ファイル名, CSV本文）の組の一覧にする。
        sources = list(DEMO_FILES.items())
    # 引数が2つなら、PCにあるCSVを使う。
    elif len(args) == 2:
        # 入力フォルダと出力先を、パスを扱う Path に変換する。
        folder, output = map(Path, args)
        # 入力先が実在するフォルダか確かめる。
        if not folder.is_dir():
            # フォルダがなければ、不正な入力先を示して停止する。
            raise ValueError("入力フォルダがありません: {}".format(folder))
        # 出力先は .csv に限定し、入力フォルダ内への書き込みを防ぐ。
        if output.suffix.lower() != ".csv" or folder.resolve() in output.resolve().parents:
            # 条件に合わない出力先なら、書き込まずに停止する。
            raise ValueError("出力先には入力フォルダ外のCSVを指定してください")
        # フォルダ直下のCSVを名前順に検証・読み込みする。
        sources = load_sources(folder)
    # 引数が0個でも2個でもない場合は実行しない。
    else:
        # 正しい引数の渡し方を示して停止する。
        raise ValueError("引数なし、または work1.py <入力フォルダ> <出力CSV> で実行してください")

    # 読み込んだ明細を検証し、件数と店舗別の合計を求める。
    count, totals = summarize(sources)
    # 集計結果を保存・表示に共通で使えるCSV文字列にする。
    report = to_csv(totals)
    # 出力先が指定されたときだけファイルを保存する。
    if output is not None:
        # 出力先の親フォルダがなければ、中間フォルダも含めて作る。
        output.parent.mkdir(parents=True, exist_ok=True)
        # Excelで開きやすいUTF-8 BOM付きで書き出す。
        output.write_text(report, encoding="utf-8-sig")
    # 入力CSVの件数・明細の件数・売上総額を画面に表示する。
    print("CSV {}件 / 明細 {}件 / 売上合計 {:,}円".format(len(sources), count, sum(totals.values())))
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