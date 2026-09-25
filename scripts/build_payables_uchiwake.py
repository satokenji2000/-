#!/usr/bin/env python3
"""未払金(科目2114)の「買掛金（未払金・未払費用）の内訳書」データを作る。

前期の内訳書CSV（TKC 形式・Shift-JIS）を相手先マスタとして引き継ぎ、当期の
未払金元帳から期末残高の内訳を組み立てて、同じ形式のCSVを書き出す。

考え方:
  期末に残っている未払金 = 前期末の内訳のうち当期に精算されなかったもの
                         + 当期に計上して期末時点で未精算のもの

  元帳の借方＝精算、貸方＝計上。前期末の各明細と借方行を「相手先＋金額」で
  突き合わせて消し込み、消えなかった明細を繰越として残す。金額が一致しない
  借方（給与から差し引く預り金など）は、同じ相手先の当期計上分から控除する。

使い方:
  python3 scripts/build_payables_uchiwake.py \
      --ledger input/ledger_2114_r8.7.txt \
      --prev   input/uchiwake_r7.7.csv \
      --out    output/uchiwake_r8.7.csv
"""

import argparse
import csv
import io
import sys
from pathlib import Path

ENCODING = "cp932"
ACCOUNT = "2114"  # 未払金

# 元帳の取引先CD -> 内訳書に載せる相手先名。
# 元帳は略称（㈱マイルストーン、ヤフー決済…）なので、内訳書の表記に寄せる。
VENDOR_NAME = {
    "000068": "郵便局",
    "000075": "佐川急便株式会社",
    "000081": "ヤマト運輸株式会社",
    "000086": "株式会社マイルストーン",
    "000097": "広木　賢治",
    "000100": "東京電力株式会社",
    "000260": "ヤフー株式会社",
    "000303": "株式会社モノタロウ",
    "000312": "Amazon",
    "000328": "ＰＡＹＰＡＬ",
    "000344": "ｿﾌﾄﾊﾞﾝｸﾓﾊﾞｲﾙ株式会社",
    "000357": "ヤフー株式会社",
    "000385": "広木　優子",
    "000405": "ＥＢＡＹ",
    "000439": "T-MOBILE",
}

# (取引先CD, 元帳摘要) -> 内訳書の摘要。前期の内訳書に同じ相手先の行があるものは
# その表記に合わせ、内容が変わったものだけ書き換える。
SUMMARY = {
    ("000068", "クリックポスト"): "クリックポスト",
    ("000068", "レターパック"): "レターパック",
    ("000075", "宅配便"): "宅配料",
    ("000081", "宅配"): "宅配料",
    ("000086", "発送用袋、エアークッション"): "発送用袋・エアークッション",
    ("000097", "役員報酬"): "未払役員報酬",
    ("000100", "倉庫電気代"): "倉庫電気料",
    ("000260", "オークション参加費"): "オークション利用",
    ("000328", "仕入れ"): "輸入仕入",
    ("000344", "携帯電話"): "携帯電話",
    ("000357", "仕入"): "ヤフー決済",
    ("000385", "給与"): "未払給与",
    ("000385", "1月分給与"): "1月分給与（社会保険料控除後）",
    ("000405", "海外仕入れ"): "海外仕入",
    ("000439", "未払計上　　海外電話代"): "海外電話代",
}

# 取引先CDが入っていない行（税金の未払計上）。元帳摘要 -> (相手先名, 所在地, 摘要)。
# 相手先は元帳に無いため、前期の未払法人税等・未払消費税等の内訳書から引いている。
TAX_ROWS = {
    "法人都民税均等割": ("豊島都税事務所", "東京都豊島区西池袋１-１７-１", "法人都民税均等割"),
    "消費税および地方消費税": ("豊島税務署", "東京都豊島区西池袋３－３３－２２", "消費税および地方消費税"),
    # 自動車税(種別割)の納付先。元帳に相手先が無いので都税事務所を仮置きしている。
    "未払計上　　自動車諸税": ("豊島都税事務所", "東京都豊島区西池袋１-１７-１", "自動車諸税"),
}

# 内訳書CSVの列位置
C_ACCOUNT, C_TITLE, C_NAME, C_ADDR, C_AMOUNT, C_SUMMARY, C_TOTAL = 0, 5, 6, 7, 8, 9, 10


def to_int(text: str) -> int:
    text = (text or "").strip().replace(",", "")
    return int(text) if text else 0


def fmt_amount(value: int) -> str:
    return f"{value:,}" if value else "0"


def is_detail(row) -> bool:
    """明細行か。合計区分が入っている行は「計」「合計」なので明細ではない。"""
    return not row[C_TOTAL].strip()


class Item:
    """内訳書に載る1明細。"""

    def __init__(self, name, summary, amount, *, code="", addr=None, origin=""):
        self.name = name
        self.summary = summary
        self.amount = amount
        self.code = code        # 元帳の取引先CD（前期繰越分は空）
        self.addr = addr        # None なら相手先マスタから引く
        self.origin = origin    # "繰越" / "当期"


def read_ledger(path: Path):
    """元帳(タブ区切り・Shift-JIS)から科目2114の明細を読む。"""
    text = path.read_text(encoding=ENCODING)
    rows = list(csv.reader(io.StringIO(text), delimiter="\t"))
    header = rows[0]
    col = {name: i for i, name in enumerate(header)}
    need = ["元帳科目コード", "月日", "伝番", "借方", "貸方", "残高", "取引先CD",
            "取引先名（仕入先の氏名又は名称）", "元帳摘要（仕入れ資産等の総称）"]
    missing = [n for n in need if n not in col]
    if missing:
        sys.exit(f"元帳の列が見つからない: {missing}")

    entries = []
    for row in rows[1:]:
        if len(row) <= col["残高"] or not row[col["元帳科目コード"]].strip():
            continue
        entries.append({
            "date": row[col["月日"]].strip().lstrip("*").strip(),
            "slip": row[col["伝番"]].strip(),
            "debit": to_int(row[col["借方"]]),
            "credit": to_int(row[col["貸方"]]),
            "balance": to_int(row[col["残高"]]),
            "code": row[col["取引先CD"]].strip(),
            "vendor": row[col["取引先名（仕入先の氏名又は名称）"]].strip(),
            "summary": row[col["元帳摘要（仕入れ資産等の総称）"]].strip(),
        })
    if not entries:
        sys.exit("元帳に明細がない")
    return entries


def read_prev(path: Path):
    """前期の内訳書CSVを読み、全行と科目2114の非ゼロ明細（＝期首内訳）を返す。"""
    text = path.read_text(encoding=ENCODING)
    rows = list(csv.reader(io.StringIO(text)))
    opening = []
    for row in rows[1:]:
        if row[C_ACCOUNT].strip() == ACCOUNT and to_int(row[C_AMOUNT]):
            opening.append(Item(row[C_NAME], row[C_SUMMARY], to_int(row[C_AMOUNT]),
                                addr=row[C_ADDR], origin="繰越"))
    return rows, opening


def build_items(ledger, opening):
    """期末に残っている明細を組み立てる。"""
    # 当期計上（貸方）
    current = []
    for e in ledger:
        if not e["credit"]:
            continue
        if e["code"]:
            name = VENDOR_NAME.get(e["code"])
            if name is None:
                sys.exit(f"取引先CD {e['code']} ({e['vendor']}) の相手先名が未登録")
            summary = SUMMARY.get((e["code"], e["summary"]), e["summary"])
            item = Item(name, summary, e["credit"], code=e["code"], origin="当期")
        else:
            tax = TAX_ROWS.get(e["summary"])
            if tax is None:
                sys.exit(f"取引先CDが無く、税金の対応表にも無い行: {e['date']} {e['summary']}")
            item = Item(tax[0], tax[2], e["credit"], addr=tax[1], origin="当期")
        item.slip = e["slip"]
        current.append(item)

    # 精算（借方）の消し込み
    for e in ledger:
        if not e["debit"]:
            continue
        name = VENDOR_NAME.get(e["code"], e["vendor"])
        hit = next((o for o in opening
                    if o.amount == e["debit"] and o.name == name and o.origin == "繰越"), None)
        if hit is not None:
            hit.amount = 0          # 前期末の未払いをそのまま支払った
            continue
        # 金額が一致しない借方は、同じ相手先の当期計上分から控除する
        # （給与の未払計上から社会保険料の預り金を差し引くケース）
        target = max((c for c in current if c.code == e["code"] and c.amount > 0
                      and c.slip <= e["slip"]), key=lambda c: c.slip, default=None)
        if target is None:
            sys.exit(f"消し込み先が特定できない借方: {e['date']} {e['vendor']} {e['debit']:,}")
        target.amount -= e["debit"]

    return [i for i in opening + current if i.amount]


def apply_amounts(rows, specs):
    """--amount で渡された「科目コード:摘要=金額」を、その科目の行に入れる。

    未払法人税等(2125)・未払消費税等(2136) のように元帳を持っていない科目を、
    勘定科目残高一覧表の金額から手で埋めるための入口。
    """
    for spec in specs:
        try:
            target, amount = spec.rsplit("=", 1)
            code, summary = target.split(":", 1)
            amount = int(amount.replace(",", ""))
        except ValueError:
            sys.exit(f"--amount の書き方が違う: {spec}  例) 2125:均等割確定分=70000")
        row = next((r for r in rows[1:] if is_detail(r) and r[C_ACCOUNT].strip() == code
                    and r[C_SUMMARY] == summary), None)
        if row is None:
            sys.exit(f"科目{code}に摘要「{summary}」の行が無い")
        row[C_AMOUNT] = fmt_amount(amount)


def apply_to_master(rows, items):
    """相手先マスタの金額を当期の値に置き換え、無い相手先は行を足す。"""
    # 当期の値を入れ直すので、いったん全科目の金額を落とす。元帳を渡していない
    # 科目（未払法人税等・未払消費税等など）は --amount で個別に入れる。
    for row in rows[1:]:
        if is_detail(row):
            row[C_AMOUNT] = "0"

    # 足す行は科目2114の最終行の後ろに並べる。行を挿入すると位置がずれるので、
    # 挿入先も使用済みの記録も、添字ではなく行そのもので覚える。
    anchor = rows[max(i for i, row in enumerate(rows)
                      if is_detail(row) and row[C_ACCOUNT].strip() == ACCOUNT)]
    width = len(anchor)
    used, added = [], []

    def find(match):
        return next((row for row in rows[1:]
                     if is_detail(row) and row[C_ACCOUNT].strip() == ACCOUNT
                     and not any(row is u for u in used) and match(row)), None)

    for item in items:
        # (名称,摘要) が一致する行を優先し、次に名称だけ一致する行を使い回す
        row = find(lambda r: r[C_NAME] == item.name and r[C_SUMMARY] == item.summary)
        if row is None:
            row = find(lambda r: r[C_NAME] == item.name)
        if row is None:
            row = [""] * width
            row[C_ACCOUNT], row[C_TITLE] = ACCOUNT, "未払金"
            row[C_NAME] = item.name
            # 同じ相手先が既にマスタにあれば、その所在地を引き継ぐ
            same = next((r for r in rows[1:] if is_detail(r) and r[C_NAME] == item.name
                         and r[C_ADDR]), None)
            row[C_ADDR] = item.addr or (same[C_ADDR] if same else "")
            pos = next(i for i, r in enumerate(rows) if r is anchor)
            rows.insert(pos + 1, row)
            anchor = row
            added.append((item, row))
        used.append(row)
        row[C_AMOUNT] = fmt_amount(item.amount)
        row[C_SUMMARY] = item.summary
        if item.addr and not row[C_ADDR]:
            row[C_ADDR] = item.addr
    return added


def update_totals(rows):
    """計・合計の行を組み直す。合計区分 1=買掛金+未払金 2=科目別 0=総合計。"""
    subtotal = {}
    for row in rows[1:]:
        code = row[C_ACCOUNT].strip()
        if is_detail(row) and code:
            subtotal[code] = subtotal.get(code, 0) + to_int(row[C_AMOUNT])

    grand = 0
    for row in rows[1:]:
        kind = row[C_TOTAL].strip()
        if kind == "1":
            value = subtotal.get("2112", 0) + subtotal.get(ACCOUNT, 0)
        elif kind == "2":
            value = subtotal.get(row[C_ACCOUNT].strip(), 0)
        else:
            continue
        row[C_AMOUNT] = fmt_amount(value)
        grand += value

    for row in rows[1:]:
        if row[C_TOTAL].strip() == "0":
            row[C_AMOUNT] = fmt_amount(grand)
    return subtotal, grand


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--ledger", required=True, type=Path, help="当期の未払金元帳(Shift-JIS,タブ区切り)")
    parser.add_argument("--prev", required=True, type=Path, help="前期の内訳書CSV(Shift-JIS)")
    parser.add_argument("--out", required=True, type=Path, help="出力する内訳書CSV(Shift-JIS)")
    parser.add_argument("--amount", action="append", default=[], metavar="科目:摘要=金額",
                        help="元帳を渡していない科目の金額を直接入れる（複数可）。"
                             "例) --amount 2125:均等割確定分=70000")
    args = parser.parse_args()

    ledger = read_ledger(args.ledger)
    rows, opening = read_prev(args.prev)

    opening_total = sum(o.amount for o in opening)
    closing_ledger = ledger[-1]["balance"]
    computed = opening_total - sum(e["debit"] for e in ledger) + sum(e["credit"] for e in ledger)
    if computed != closing_ledger:
        sys.exit(f"前期末残高と元帳が繋がらない: 期首{opening_total:,} から計算すると"
                 f"{computed:,}、元帳の期末残高は{closing_ledger:,}")

    items = build_items(ledger, opening)
    total = sum(i.amount for i in items)
    if total != closing_ledger:
        sys.exit(f"内訳の合計{total:,}が元帳の期末残高{closing_ledger:,}と合わない")

    added = apply_to_master(rows, items)
    apply_amounts(rows, args.amount)
    subtotal, grand = update_totals(rows)

    args.out.parent.mkdir(parents=True, exist_ok=True)
    with args.out.open("w", encoding=ENCODING, newline="") as fh:
        csv.writer(fh, lineterminator="\r\n", quoting=csv.QUOTE_MINIMAL).writerows(rows)

    carried = [i for i in items if i.origin == "繰越"]
    print(f"前期末 未払金 {opening_total:>11,}")
    print(f"  精算(借方)  -{sum(e['debit'] for e in ledger):>10,}")
    print(f"  計上(貸方)  +{sum(e['credit'] for e in ledger):>10,}")
    print(f"当期末 未払金 {total:>11,}  （元帳の期末残高と一致）\n")
    print(f"{'相手先':<22}{'摘要':<24}{'金額':>12}  区分")
    print("-" * 68)
    for item in items:
        print(f"{item.name:<22}{item.summary:<24}{item.amount:>12,}  {item.origin}")
    print("-" * 68)
    print(f"{'明細 ' + str(len(items)) + '件':<46}{total:>12,}"
          f"  （うち繰越 {len(carried)}件 {sum(i.amount for i in carried):,}）\n")
    if added:
        print("相手先マスタに無く、新しく行を足したもの:")
        for item, row in added:
            print(f"  {item.name} / {item.summary} {item.amount:,}"
                  + ("" if row[C_ADDR] else "  ※所在地が空。要記入"))
        print()
    print("科目別 期末現在高:")
    for code in sorted(subtotal):
        print(f"  {code}: {subtotal[code]:>11,}")
    print(f"  合計 : {grand:>11,}")
    blank = [c for c, v in subtotal.items() if not v and c != "2112"]
    if blank:
        print(f"\n※ 科目 {'・'.join(sorted(blank))} は 0 のまま。"
              "元帳か残高一覧表の額を --amount で入れること。")
    print(f"\n書き出し: {args.out}")


if __name__ == "__main__":
    main()
