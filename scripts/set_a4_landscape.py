#!/usr/bin/env python3
"""売掛金集計表ブックの印刷設定を A4 横に整える。

xlsx を zip として開き、印刷に関わる XML だけを差し替えて書き戻す。
openpyxl で読み書きすると、コメント・VML・テーブル・calcChain などが
再生成されて崩れる恐れがあるため、他のパートはバイト列のまま引き継ぐ。

やっていること:
  1. 各シートの <pageSetup> を A4(paperSize=9) 横(landscape) 等倍(scale=100) に統一。
     「次のページ数に合わせて印刷」(fitToPage) は解除し、既存の列改ページを活かす。
  2. 用紙に対して余白を狭く・左右中央揃えに統一。
  3. 29期シートに欠けていた印刷範囲を A1:BQ121（合計行まで）として追加。
  4. 月ごとの列改ページ (colBreaks) を全行に効くよう正規化。
  5. 特定プリンタに紐づく printerSettings*.bin と、それを指す r:id を削除。
     これが残っていると環境によって用紙・向きの指定が上書きされる。
"""

import re
import shutil
import sys
import zipfile
from pathlib import Path

# シート XML 番号 -> (シート名, 印刷範囲。None は既存の設定を変更しない)
SHEETS = {
    1: ("26期売掛", None),                 # 既存の印刷範囲 BG1:BQ84 は利用者の選択として尊重する
    2: ("27期売掛", None),                 # 既存の A1:BQ102 をそのまま使う
    3: ("28期売掛", None),                 # 既存の A1:BQ118 をそのまま使う
    4: ("29期売掛 ", "$A$1:$BQ$121"),      # 印刷範囲が未設定。合計行(121行)までを追加する
    5: ("DB", None),                       # 元データ。用紙だけ揃え、印刷範囲は設けない
}

PAGE_SETUP = (
    '<pageSetup paperSize="9" scale="100" fitToWidth="0" fitToHeight="0"'
    ' orientation="landscape" cellComments="asDisplayed"/>'
)
PAGE_MARGINS = (
    '<pageMargins left="0.31496062992125984" right="0.31496062992125984"'
    ' top="0.23622047244094491" bottom="0.39370078740157483"'
    ' header="0.11811023622047245" footer="0.19685039370078741"/>'
)
PRINT_OPTIONS = '<printOptions horizontalCentered="1"/>'

MAX_ROW_INDEX = "1048575"


def patch_sheet(xml: str) -> str:
    # fitToPage を解除する（有効だと列改ページが無視され、全体が1ページに圧縮される）
    xml = xml.replace('<pageSetUpPr fitToPage="1"/>', "")
    xml = re.sub(r'\s*fitToPage="1"', "", xml)
    xml = re.sub(r"<sheetPr>\s*</sheetPr>", "<sheetPr/>", xml)

    if re.search(r"<pageSetup\b", xml):
        xml = re.sub(r"<pageSetup\b[^>]*/>", PAGE_SETUP, xml, count=1)
        xml = re.sub(r"<pageMargins\b[^>]*/>", PRINT_OPTIONS + PAGE_MARGINS, xml, count=1)
    else:
        # pageSetup が無いシートは pageMargins の直後に足す（スキーマ上の並び順）
        xml = re.sub(
            r"<pageMargins\b[^>]*/>",
            PRINT_OPTIONS + PAGE_MARGINS + PAGE_SETUP,
            xml,
            count=1,
        )

    # 列改ページは全行に効かせる（min/max が特定行に絞られていると改ページ位置が安定しない）
    def widen(m: re.Match) -> str:
        brk = m.group(0)
        brk = re.sub(r'min="\d+"', 'min="0"', brk)
        brk = re.sub(r'max="\d+"', f'max="{MAX_ROW_INDEX}"', brk)
        return brk

    col_breaks = re.search(r"<colBreaks\b.*?</colBreaks>", xml, re.S)
    if col_breaks:
        patched = re.sub(r"<brk\b[^>]*/>", widen, col_breaks.group(0))
        xml = xml.replace(col_breaks.group(0), patched)
    return xml


def patch_workbook(xml: str) -> str:
    for idx, (name, area) in SHEETS.items():
        if area is None:
            continue
        local_id = idx - 1  # definedName の localSheetId はシート順の 0 始まり
        quoted = f"'{name}'" if re.search(r"[\s]", name) else name
        entry = (
            f'<definedName name="_xlnm.Print_Area" localSheetId="{local_id}">'
            f"{quoted}!{area}</definedName>"
        )
        existing = re.search(
            r'<definedName name="_xlnm\.Print_Area" localSheetId="%d">.*?</definedName>'
            % local_id,
            xml,
            re.S,
        )
        if existing:
            xml = xml.replace(existing.group(0), entry)
        else:
            # Print_Area は Print_Titles より前に置く（Excel が書き出す並びに合わせる）
            anchor = '<definedName name="_xlnm.Print_Area"'
            pos = xml.find(anchor)
            if pos == -1:
                pos = xml.find('<definedName name="_xlnm.Print_Titles"')
            if pos == -1:
                raise SystemExit("workbook.xml に definedNames が見つからない")
            xml = xml[:pos] + entry + xml[pos:]
    return xml


def patch_rels(xml: str) -> str:
    return re.sub(
        r"<Relationship\b[^>]*printerSettings[^>]*/>", "", xml
    )


def patch_content_types(xml: str) -> str:
    return re.sub(r"<Override\b[^>]*printerSettings[^>]*/>", "", xml)


def main(src: Path, dst: Path) -> None:
    with zipfile.ZipFile(src) as zin:
        items = [(i, zin.read(i.filename)) for i in zin.infolist()]

    out = []
    for info, data in items:
        name = info.filename
        if name.startswith("xl/printerSettings/"):
            continue  # 特定プリンタ設定は丸ごと落とす
        if name == "[Content_Types].xml":
            data = patch_content_types(data.decode("utf-8")).encode("utf-8")
        elif name == "xl/workbook.xml":
            data = patch_workbook(data.decode("utf-8")).encode("utf-8")
        elif re.fullmatch(r"xl/worksheets/_rels/sheet\d+\.xml\.rels", name):
            data = patch_rels(data.decode("utf-8")).encode("utf-8")
        else:
            m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", name)
            if m and int(m.group(1)) in SHEETS:
                data = patch_sheet(data.decode("utf-8")).encode("utf-8")
        out.append((info, data))

    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in out:
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, data)


if __name__ == "__main__":
    src, dst = Path(sys.argv[1]), Path(sys.argv[2])
    if src.resolve() != dst.resolve():
        shutil.copy(src, dst)
    main(src, dst)
    print(f"wrote {dst}")
