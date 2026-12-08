"""試算表と内訳書の金額突合ロジック(GUIアプリ app.py から使用)

考え方:
  ・内訳書には合計行が無いため、内訳書側を主導にして pandas で
    「同じ項目名」ごとに金額を合計する。
  ・勘定科目コードは会社(会計ソフトの科目設定)ごとに割り振りが違い、
    かつ内訳書側で空欄のことも多いため、突合の結合キーにはしない。
    結合キーはあくまで金額そのもの: 内訳側の合計額と同じ金額の残高が
    試算表側にあるかどうかで判定する。
  ・内訳書の「設定_補助科目コード」は会計ソフト本来の補助コードでは
    ない(連番)ため、補助コード同士の突合は行わず、金額でのみ判定する。
  ・項目名(「設定_勘定科目名」など)が空欄の行は、同一内訳書内で同じ
    グループ(種類/科目など)を持つ他行の名前から補完する。
  ・個々の明細金額が試算表のどこかの金額と一致するかも参考情報として
    出すが、一致しない行が多いのは想定内なので重視しない(判定はしない)。
"""
import re
from pathlib import Path

import openpyxl
import pandas as pd

# 内訳書ファイル名の先頭には顧客番号(会社ごとに異なる)が付く(例: 10732_◯◯の内訳)。
# ファイル名から顧客番号を除いた部分で内訳書の種類を判定するため、この接頭辞を除去する。
CLIENT_PREFIX_RE = re.compile(r"^\d+_")


def _strip_client_prefix(stem: str) -> str:
    return CLIENT_PREFIX_RE.sub("", stem, count=1)


# 内訳書ごとに列名が違うので、金額列として使う候補を順番に探す
# 有価証券の内訳は「期末現在高_金額_上段」「期末現在高_金額_下段」に分かれており、
# 実際の金額は下段列に入る。上段は通常空欄のため下段を優先して探す。
AMOUNT_COL_CANDIDATES = ["期末現在高", "金額", "支払金額", "支払賃借料", "売上高",
                         "期末現在高_金額_下段", "期末現在高_金額_上段"]

# 役員給与等の内訳は単一の金額列がなく、報酬区分ごとに列が分かれているため
# これらの列の合計を金額として扱う(単一候補列が見つからない場合のみ使用)
COMPENSATION_SUM_COLS = [
    "使用人職務分", "定期同額給与", "事前確定届出給与", "業績連動給与", "その他", "退職給与",
]

# 借入金及び支払利子の内訳は「期末現在高(借入金元本)」と「期中の支払利子額」の
# 2種類の金額を1ファイルに持つ。前者は試算表の借入金科目、後者は支払利息割引料
# のような科目と別々に突合する必要があるため、ファイル全体で合計して
# 別項目として追加する
SECONDARY_AMOUNT_COL = "期中の支払利子額"
SECONDARY_ITEM_NAME = "支払利子"

# 源泉所得税預り金の内訳は、設定_勘定科目名/補助科目名が信用できない(空欄・
# 不整合)一方、「所得の種類」列(給与/報酬の別)で集計した金額が試算表ではなく
# 補助一覧側の科目(給与源泉税/報酬源泉税)と一致するため、この列で集計し直す
SOURCE_TAX_FILE_SUFFIX = "源泉所得税預り金の内訳"
SOURCE_TAX_GROUP_COL = "所得の種類"
SOURCE_TAX_LABELS = {"給": "給与源泉税", "報": "報酬源泉税"}

# 雑益等の内訳で「税金の還付金_該当区分」に「該当」が含まれる場合に出す注意事項
MISC_INCOME_FILE_SUFFIX = "雑益等の内訳"
TAX_REFUND_COL = "税金の還付金_該当区分"
TAX_REFUND_KEYWORD = "該当"
TAX_REFUND_EXCLUDED_KEYWORDS = ("非該当", "該当なし")
TAX_REFUND_NOTICE = "還付所得税の益金不算入の入力を行う事"

# 項目名(勘定科目名)が空欄の行を補完する/直接項目名として使うための列候補。
# 「地代家賃の区分」(地代/家賃)は入れない: 試算表側は地代家賃を1科目にしか
# 持っていないため、分けて集計するとどちらも試算表と一致しなくなる。この
# ファイルは常にファイル全体で1項目として集計する(ファイル名フォールバック)。
GROUP_KEY_CANDIDATES = ["種類", "科目", "区分"]

ITEM_NAME_COL = "_項目名"
CODE_COL = "設定_勘定科目コード"
CODE_NAME_COL = "設定_勘定科目名"
SKIP_ROW_FLAG_COL = "設定_集計対象外"
ROW_TYPE_COL = "明細区分"
DATA_ROW_VALUE = "通常明細行"

TOLERANCE = 1  # 円単位の丸め誤差許容


def _round_yen(series: pd.Series) -> pd.Series:
    """金額列を1円単位の整数にする(1円未満の端数はありえないため)"""
    return pd.to_numeric(series, errors="coerce").round().astype("Int64")

TB_CODE_COL = "コード"
TB_NAME_COL = "科目名"
TB_BALANCE_COL = "当月残高"
TB_CARRYOVER_COL = "繰越残高"
TB_REQUIRED_COLS = (TB_CODE_COL, TB_NAME_COL, TB_BALANCE_COL)


def load_trial_balance_xlsm(path: Path) -> pd.DataFrame:
    """試算表.xlsm から読み込む(CLI用)"""
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb["Sheet1"]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    header = rows[1]  # 2行目がヘッダー(1行目は空行)
    df = pd.DataFrame(rows[2:], columns=header)
    return _finalize_trial_balance(df)


def parse_trial_balance_text(text: str) -> pd.DataFrame:
    """Excelなどからタブ区切りでコピーした試算表データをパースする(GUI貼り付け用)

    ヘッダー行(「コード」列を含む行)と、それ以降のデータ行を想定している。
    最低限「コード」「科目名」「当月残高」列が必要。
    """
    lines = [line for line in text.splitlines() if line.strip() != ""]
    if not lines:
        raise ValueError("貼り付けデータが空です。")

    rows = [line.split("\t") for line in lines]

    header_idx = next((i for i, r in enumerate(rows) if TB_CODE_COL in r), None)
    if header_idx is None:
        raise ValueError(
            f"ヘッダー行に「{TB_CODE_COL}」列が見つかりません。"
            "見出し行(科目名・コード・当月残高など)を含めて貼り付けてください。"
        )

    header = rows[header_idx]
    width = len(header)
    data_rows = [r[:width] + [None] * (width - len(r)) for r in rows[header_idx + 1 :]]
    if not data_rows:
        raise ValueError("見出し行の下にデータ行がありません。")

    df = pd.DataFrame(data_rows, columns=header)
    missing = [c for c in TB_REQUIRED_COLS if c not in df.columns]
    if missing:
        raise ValueError(f"必須列が見つかりません: {', '.join(missing)}")

    return _finalize_trial_balance(df)


def _finalize_trial_balance(df: pd.DataFrame) -> pd.DataFrame:
    df = df.dropna(subset=[TB_CODE_COL])
    df = df[df[TB_CODE_COL].astype(str).str.strip() != ""]
    if df.empty:
        raise ValueError(f"「{TB_CODE_COL}」が入力された行がありません(小計・合計行のみになっていませんか)。")

    df[TB_CODE_COL] = df[TB_CODE_COL].map(_clean_code)
    df = df.dropna(subset=[TB_CODE_COL])

    for col in (TB_BALANCE_COL, TB_CARRYOVER_COL):
        if col in df.columns:
            df[col] = _clean_numeric_series(df[col])

    return df.set_index(TB_CODE_COL)


def _clean_code(value) -> str | None:
    s = str(value).strip().replace(",", "")
    if s == "" or s.lower() == "none":
        return None
    try:
        return str(int(float(s)))
    except ValueError:
        return None


def _clean_numeric_series(series: pd.Series) -> pd.Series:
    cleaned = series.astype(str).str.replace(",", "", regex=False).str.strip()
    return pd.to_numeric(cleaned, errors="coerce")


def _clean_numeric_value(value):
    if value is None:
        return None
    s = str(value).replace(",", "").strip()
    if s == "" or s.lower() == "none":
        return None
    try:
        return float(s)
    except ValueError:
        return None


# 補助一覧(会計ソフト由来。科目行の下に、その科目の補助行が続く縦持ち形式)
SUB_CODE_THRESHOLD = 1000  # これ以上のコードは科目、未満は補助
SUB_ACCOUNT_CODE_COL = "科目コード"
SUB_ACCOUNT_NAME_COL = "科目名"
SUB_ITEM_CODE_COL = "補助コード"
SUB_ITEM_NAME_COL = "補助名"


def parse_sub_ledger_text(text: str) -> pd.DataFrame:
    """補助一覧(科目+補助の内訳)を貼り付けテキストからパースする(参考表示用)

    コードが1000以上の行を科目行、1000未満の行をその直前の科目に属する補助行とみなす。
    補助行の科目名(補助名)は情報保全のため空欄になっている場合があるが、
    参考表示が目的なのでそのまま許容する。
    """
    lines = [line for line in text.splitlines() if line.strip() != ""]
    if not lines:
        raise ValueError("貼り付けデータが空です。")

    rows = [line.split("\t") for line in lines]
    header_idx = next((i for i, r in enumerate(rows) if TB_CODE_COL in r), None)
    if header_idx is None:
        raise ValueError(
            f"ヘッダー行に「{TB_CODE_COL}」列が見つかりません。"
            "見出し行(科目名・コードなど)を含めて貼り付けてください。"
        )

    header = rows[header_idx]
    width = len(header)
    code_idx = header.index(TB_CODE_COL)
    name_idx = header.index(TB_NAME_COL) if TB_NAME_COL in header else None
    balance_idx = header.index(TB_BALANCE_COL) if TB_BALANCE_COL in header else None
    carryover_idx = header.index(TB_CARRYOVER_COL) if TB_CARRYOVER_COL in header else None

    records = []
    current_code = None
    current_name = None
    for raw_row in rows[header_idx + 1 :]:
        r = raw_row[:width] + [None] * (width - len(raw_row))
        code = _clean_code(r[code_idx])
        if code is None:
            continue
        name = r[name_idx].strip() if name_idx is not None and r[name_idx] else None
        balance = _clean_numeric_value(r[balance_idx]) if balance_idx is not None else None
        carryover = _clean_numeric_value(r[carryover_idx]) if carryover_idx is not None else None

        if int(code) >= SUB_CODE_THRESHOLD:
            current_code = code
            current_name = name
            continue  # 科目行自体(=試算表と同じ合計値)は参考表示では不要

        if current_code is None:
            continue  # 先頭の科目行より前に補助行が来ることはない想定

        records.append(
            {
                SUB_ACCOUNT_CODE_COL: current_code,
                SUB_ACCOUNT_NAME_COL: current_name,
                SUB_ITEM_CODE_COL: code,
                SUB_ITEM_NAME_COL: name,
                TB_CARRYOVER_COL: carryover,
                TB_BALANCE_COL: balance,
            }
        )

    if not records:
        raise ValueError("補助行(コードが1000未満の行)が見つかりませんでした。")

    return pd.DataFrame(records)


def find_header_row(ws) -> int:
    for r in range(1, ws.max_row + 1):
        if ws.cell(row=r, column=1).value == ROW_TYPE_COL:
            return r
    raise ValueError(f"ヘッダー行({ROW_TYPE_COL})が見つかりません")


def load_breakdown(path: Path) -> pd.DataFrame | None:
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        header_row = find_header_row(ws)
        header = [c.value for c in ws[header_row]]

        rows = []
        for r in range(header_row + 1, ws.max_row + 1):
            values = [c.value for c in ws[r]]
            if not values or values[0] != DATA_ROW_VALUE:
                continue
            rows.append(values)
    finally:
        wb.close()
    if not rows:
        return None

    df = pd.DataFrame(rows, columns=header)

    if SKIP_ROW_FLAG_COL in df.columns:
        df = df[df[SKIP_ROW_FLAG_COL].isna()]

    amount_col = next((c for c in AMOUNT_COL_CANDIDATES if c in df.columns), None)
    if amount_col is not None:
        df = df.rename(columns={amount_col: "_金額"})
        df["_金額"] = pd.to_numeric(df["_金額"], errors="coerce").fillna(0)
    elif all(c in df.columns for c in COMPENSATION_SUM_COLS):
        # 役員給与等の内訳: 報酬区分ごとに列が分かれているため合計する
        df["_金額"] = df[COMPENSATION_SUM_COLS].apply(
            pd.to_numeric, errors="coerce"
        ).fillna(0).sum(axis=1)
    else:
        return None

    if _strip_client_prefix(path.stem) == SOURCE_TAX_FILE_SUFFIX and SOURCE_TAX_GROUP_COL in df.columns:
        grouped = df.groupby(SOURCE_TAX_GROUP_COL, as_index=False)["_金額"].sum()
        grouped[ITEM_NAME_COL] = grouped[SOURCE_TAX_GROUP_COL].map(SOURCE_TAX_LABELS).fillna(
            grouped[SOURCE_TAX_GROUP_COL]
        )
        grouped["_ファイル"] = path.stem
        return grouped[["_ファイル", ITEM_NAME_COL, "_金額"]]

    if CODE_COL not in df.columns:
        df[CODE_COL] = None
    if CODE_NAME_COL not in df.columns:
        df[CODE_NAME_COL] = None

    group_key = next((c for c in GROUP_KEY_CANDIDATES if c in df.columns), None)

    # 項目名(設定_勘定科目名)が空欄の行を、同一グループ内の代表名で補完する
    if group_key:
        has_name = df.dropna(subset=[CODE_NAME_COL])
        if not has_name.empty:
            name_map = has_name.groupby(group_key)[CODE_NAME_COL].agg(lambda s: s.mode().iat[0])
            missing = df[CODE_NAME_COL].isna()
            df.loc[missing, CODE_NAME_COL] = df.loc[missing, group_key].map(name_map)

    # 項目名(=突合の集計単位)を決める: 設定_勘定科目名 → グルーピング列の生値
    # (例:「雑益等の内訳」の「科目」列=雑収入) → それも無ければファイル全体を
    # 1項目として扱う(ファイル名から顧客番号と「の内訳」を除いたもの)
    df[ITEM_NAME_COL] = df[CODE_NAME_COL]
    if group_key:
        missing = df[ITEM_NAME_COL].isna()
        df.loc[missing, ITEM_NAME_COL] = df.loc[missing, group_key]

    file_label = _strip_client_prefix(path.stem).removesuffix("の内訳")
    df[ITEM_NAME_COL] = df[ITEM_NAME_COL].fillna(file_label)

    df.insert(0, "_ファイル", path.stem)

    if SECONDARY_AMOUNT_COL in df.columns:
        interest_total = pd.to_numeric(df[SECONDARY_AMOUNT_COL], errors="coerce").fillna(0).sum()
        if interest_total != 0:
            extra = pd.DataFrame(
                [{"_ファイル": path.stem, ITEM_NAME_COL: SECONDARY_ITEM_NAME, "_金額": interest_total}]
            )
            df = pd.concat([df, extra], ignore_index=True)

    return df


# 「項目名」「値」の縦持ち一覧形式(固定項目)のうち、実際に突合対象とするファイル。
# 他の固定項目ファイル(買掛金の内訳固定項目など)は値が全て空欄で突合材料が
# 無いため、従来通り無視する。
FIXED_ITEM_HEADER = ("項目名", "値")
FIXED_ITEM_FAMILY_SUFFIX = "家族分"
FIXED_ITEM_FILE_SUFFIXES = {"役員給与等の内訳固定項目"}


def load_fixed_item_breakdown(path: Path) -> pd.DataFrame | None:
    """「項目名」「値」の縦持ち一覧形式のファイルを読み込む

    A列を項目名、B列を金額として扱う。項目名の末尾が「家族分」の行は
    (総額の内数を示す参考情報で、別勘定として突合すべきではないため)除外する。
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]

        header_row = next(
            (
                r
                for r in range(1, ws.max_row + 1)
                if (ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value) == FIXED_ITEM_HEADER
            ),
            None,
        )
        if header_row is None:
            return None

        records = []
        for r in range(header_row + 1, ws.max_row + 1):
            name = ws.cell(row=r, column=1).value
            value = ws.cell(row=r, column=2).value
            if name is None or value is None:
                continue
            if str(name).endswith(FIXED_ITEM_FAMILY_SUFFIX):
                continue
            records.append({"_ファイル": path.stem, ITEM_NAME_COL: name, "_金額": pd.to_numeric(value, errors="coerce")})
    finally:
        wb.close()

    if not records:
        return None
    return pd.DataFrame(records)


# 2026/08/26 に追加された帳票のうち、勘定科目内訳明細書(内訳書)とは別種で
# 突合対象に含めないもの。ファイル名(顧客番号を除いた部分)にこれらの
# 文字列を含むファイルは突合対象外とする。
#   ・「概況」: 「会社事業概況書」「法人事業概況説明書」は事業概況の説明用
#     帳票であり、内訳書が持つ「明細区分」列自体を持たないため、そのまま
#     読み込むと find_header_row がヘッダー行を見つけられずエラーになる。
#   ・「その他の科目」: 形式は内訳書と同じだが、既存の名称付き科目
#     (地代家賃・売掛金 等)とは別枠の"その他"項目用の帳票のため、
#     既存の項目名突合ロジックの対象には含めない。
# 追加日時(ファイルの更新日時)そのものはファイルコピー等で変わり得るため
# 判定には使わず、ファイル名のみで判定する。
EXCLUDED_NAME_SUBSTRINGS = ("概況", "その他の科目")


def _is_excluded_breakdown_file(stem: str) -> bool:
    name = _strip_client_prefix(stem)
    return any(s in name for s in EXCLUDED_NAME_SUBSTRINGS)


def load_breakdown_dir(breakdown_dir: Path) -> pd.DataFrame:
    """フォルダ内の内訳書(*.xlsx)をすべて読み込んで縦に連結する"""
    frames = []
    for path in sorted(breakdown_dir.glob("*.xlsx")):
        if path.name.startswith("~$"):
            continue  # Excelで開いている間の一時ロックファイル
        if _is_excluded_breakdown_file(path.stem):
            continue  # 突合対象外の帳票(会社事業概況書/法人事業概況説明書/その他の科目の内訳)
        if _strip_client_prefix(path.stem) in FIXED_ITEM_FILE_SUFFIXES:
            df = load_fixed_item_breakdown(path)
        elif "固定項目" in path.stem:
            continue  # 明細行形式ではない(項目名/値の一覧で値も空欄)ため対象外
        else:
            df = load_breakdown(path)
        if df is not None:
            frames.append(df)
    if not frames:
        raise ValueError(f"{breakdown_dir} に読み込める内訳書(*.xlsx)がありません。")
    return pd.concat(frames, ignore_index=True)


def reconcile_totals(df: pd.DataFrame, tb: pd.DataFrame) -> pd.DataFrame:
    """内訳書を項目名で合計し、同じ金額の残高が試算表にあるかで突合する(主判定)

    結合キーは勘定科目コードではなく金額そのもの: 内訳側の合計額と
    ±TOLERANCE円以内で一致する当月残高が試算表側にあるかどうかを見る。
    """
    grouped = (
        df.groupby([ITEM_NAME_COL, "_ファイル"])["_金額"]
        .sum()
        .reset_index()
        .rename(columns={ITEM_NAME_COL: "内訳項目名", "_ファイル": "内訳ファイル", "_金額": "内訳合計額"})
    )

    # 金額0は試算表のゼロ残高科目すべてに機械的に一致してしまい情報量が無い
    # うえ、確認すべき差異でもないため、結果一覧には出さない
    grouped = grouped[grouped["内訳合計額"].abs() > TOLERANCE].reset_index(drop=True)

    names, codes, balances, judges = [], [], [], []
    for total in grouped["内訳合計額"]:
        close = tb[(tb[TB_BALANCE_COL] - total).abs() <= TOLERANCE]
        if close.empty:
            names.append(None)
            codes.append(None)
            balances.append(None)
            judges.append("試算表に一致金額なし")
        elif len(close) == 1:
            row = close.iloc[0]
            names.append(row[TB_NAME_COL])
            codes.append(close.index[0])
            balances.append(row[TB_BALANCE_COL])
            judges.append("一致")
        else:
            # 同一金額の科目が試算表に複数あるのは珍しくないため、候補が
            # 複数見つかった場合もエラー扱いにはせず一致とする
            names.append("/".join(close[TB_NAME_COL].astype(str)))
            codes.append("/".join(close.index.astype(str)))
            balances.append(total)
            judges.append("一致")

    grouped["試算表科目名"] = names
    grouped["試算表コード"] = codes
    grouped["試算表残高"] = balances
    grouped["判定"] = judges

    # 金額は1円未満の端数がありえないため、小数点以下は表示・出力しない
    grouped["内訳合計額"] = _round_yen(grouped["内訳合計額"])
    grouped["試算表残高"] = _round_yen(grouped["試算表残高"])

    return sort_by_tb_code(grouped[RECONCILE_TOTALS_COLUMNS])


CAPITAL_ACCOUNT_NAME = "資本金"

RECONCILE_TOTALS_COLUMNS = [
    "内訳ファイル", "内訳項目名", "内訳合計額", "試算表科目名", "試算表コード", "試算表残高", "判定",
]


def _tb_code_sort_key(value) -> tuple[int, int | float, str]:
    """試算表コードのソートキーを返す(数値昇順、空欄は末尾)"""
    if pd.isna(value):
        return (1, 0, "")
    s = str(value).strip()
    if not s:
        return (1, 0, "")
    first = s.split("/")[0].strip()
    try:
        return (0, int(first), s)
    except ValueError:
        return (0, float("inf"), s)


def sort_by_tb_code(df: pd.DataFrame, code_col: str = "試算表コード") -> pd.DataFrame:
    """試算表コードの昇順(数値順、未一致は末尾)に並び替える"""
    if df.empty or code_col not in df.columns:
        return df
    keys = df[code_col].map(_tb_code_sort_key)
    order = sorted(range(len(df)), key=keys.iloc.__getitem__)
    return df.iloc[order].reset_index(drop=True)


def _capital_account_code(tb: pd.DataFrame) -> int | None:
    """試算表から「資本金」科目のコードを探す(資本金より上/下の境界)

    資産・負債科目(資本金より上)と純資産・損益科目(資本金以降)の境界は
    コード体系上「資本金」科目のコードで決まる。特定の数値を決め打ちにせず
    試算表側から毎回動的に求める。
    """
    matches = tb[tb[TB_NAME_COL].astype(str).str.strip() == CAPITAL_ACCOUNT_NAME]
    if matches.empty:
        return None
    return min(int(code) for code in matches.index)


# 有形固定資産(建物・車両運搬具・土地等、コード1400番台)・無形固定資産
# (電話加入権等、コード1500番台)は勘定科目内訳明細書の提出対象外のため、
# 未使用科目チェックの対象からも除外する
UNCOVERED_CHECK_EXCLUDED_CODE_RANGES = [(1400, 1600)]


def _is_excluded_from_uncovered_check(code: int) -> bool:
    return any(lo <= code < hi for lo, hi in UNCOVERED_CHECK_EXCLUDED_CODE_RANGES)


def tb_uncovered_accounts(totals_df: pd.DataFrame, tb: pd.DataFrame) -> pd.DataFrame:
    """資本金より上(資産・負債科目)のうち、内訳書側の合計額と一度も一致しなかった科目を洗い出す

    reconcile_totals() が「一致」と判定した際に採用した試算表コードの集合を突合済みと
    みなし、資本金より上のコードで残高が非ゼロなのにその集合に含まれない科目を
    「内訳書に一致金額なし」として一覧化する(内訳書→試算表とは逆方向のチェック)。
    ただし1400番台(有形固定資産)は対象外(UNCOVERED_CHECK_EXCLUDED_CODE_RANGES)。
    """
    capital_code = _capital_account_code(tb)
    if capital_code is None:
        return pd.DataFrame(columns=RECONCILE_TOTALS_COLUMNS)

    matched_codes: set[str] = set()
    if not totals_df.empty:
        for codes in totals_df["試算表コード"].dropna():
            matched_codes.update(str(codes).split("/"))

    records = []
    for code, row in tb.iterrows():
        if int(code) >= capital_code:
            continue
        if _is_excluded_from_uncovered_check(int(code)):
            continue
        balance = row[TB_BALANCE_COL]
        if pd.isna(balance) or abs(balance) <= TOLERANCE:
            continue
        if code in matched_codes:
            continue
        records.append(
            {
                "内訳ファイル": None,
                "内訳項目名": None,
                "内訳合計額": None,
                "試算表科目名": row[TB_NAME_COL],
                "試算表コード": code,
                "試算表残高": balance,
                "判定": "内訳書に一致金額なし",
            }
        )

    result = pd.DataFrame(records, columns=RECONCILE_TOTALS_COLUMNS)
    # 空または全件NoneでもInt64型を維持し、concat時のobject化(カンマ区切り無効化)を防ぐ
    result["内訳合計額"] = _round_yen(result["内訳合計額"])
    result["試算表残高"] = _round_yen(result["試算表残高"])
    return sort_by_tb_code(result)


def item_level_check(df: pd.DataFrame, tb: pd.DataFrame) -> pd.DataFrame:
    """個々の明細金額が試算表のどこかの金額と一致するか(参考情報。判定はしない)"""
    tb_amounts = set(tb[TB_BALANCE_COL].dropna().astype(float))
    if TB_CARRYOVER_COL in tb.columns:
        tb_amounts |= set(tb[TB_CARRYOVER_COL].dropna().astype(float))
    out = df.copy()
    out["試算表内に一致額あり(参考)"] = out["_金額"].astype(float).isin(tb_amounts)
    return out


def reconcile_sub_items(breakdown_df: pd.DataFrame, sub_ledger: pd.DataFrame) -> pd.DataFrame:
    """補助一覧の各補助明細を、同じ金額の内訳書側の行と突合する(簡易突合・参考)

    勘定科目コードでは絞り込まず、金額(±TOLERANCE円)のみで内訳書全体から
    候補を探す。一致した場合はその内訳行(ファイル名・項目名・金額)を
    1件選んで併記する。
    """
    if sub_ledger is None or sub_ledger.empty:
        return pd.DataFrame()

    records = []
    for _, row in sub_ledger.iterrows():
        amt = row[TB_BALANCE_COL]
        if pd.notna(amt) and abs(amt) <= TOLERANCE:
            continue  # 金額0の補助残高は一覧に表示する意味がないため除外

        match = None
        if pd.notna(amt):
            close = breakdown_df[(breakdown_df["_金額"] - amt).abs() <= TOLERANCE]
            if not close.empty:
                match = close.iloc[0]

        if match is not None:
            uchiwake_file = match["_ファイル"]
            uchiwake_name = match[ITEM_NAME_COL]
            uchiwake_amt = match["_金額"]
            hantei = "一致"
        else:
            uchiwake_file = None
            uchiwake_name = None
            uchiwake_amt = None
            hantei = "内訳に該当金額なし"

        records.append(
            {
                "_科目コード": row[SUB_ACCOUNT_CODE_COL],
                "内訳ファイル": uchiwake_file,
                "内訳項目名": uchiwake_name,
                "内訳額": uchiwake_amt,
                "試算表科目名": row[SUB_ACCOUNT_NAME_COL],
                "試算表補助名": row[SUB_ITEM_NAME_COL],
                "試算表補助残高": amt,
                "判定": hantei,
            }
        )

    result = pd.DataFrame(records)
    if not result.empty:
        # 金額は1円未満の端数がありえないため、小数点以下は表示・出力しない
        result["内訳額"] = _round_yen(result["内訳額"])
        result["試算表補助残高"] = _round_yen(result["試算表補助残高"])
        result = sort_by_tb_code(result, code_col="_科目コード").drop(columns=["_科目コード"])
    return result


def collect_notices(breakdown_df: pd.DataFrame) -> list[str]:
    """内訳書データの内容に応じた確認・注意事項メッセージ一覧を返す"""
    notices: list[str] = []
    if breakdown_df is None or breakdown_df.empty:
        return notices

    if "_ファイル" in breakdown_df.columns and TAX_REFUND_COL in breakdown_df.columns:
        is_misc = (
            breakdown_df["_ファイル"].astype(str).map(_strip_client_prefix) == MISC_INCOME_FILE_SUFFIX
        )
        misc_rows = breakdown_df[is_misc]
        if not misc_rows.empty:
            col_vals = misc_rows[TAX_REFUND_COL].dropna().astype(str).str.strip()
            has_match = col_vals.apply(
                lambda v: TAX_REFUND_KEYWORD in v
                and not any(ex in v for ex in TAX_REFUND_EXCLUDED_KEYWORDS)
            ).any()
            if has_match:
                notices.append(TAX_REFUND_NOTICE)

    return notices


def run_reconciliation(
    breakdown_df: pd.DataFrame, tb: pd.DataFrame, sub_ledger: pd.DataFrame | None = None
) -> dict[str, pd.DataFrame]:
    """突合を実行し、CLI/GUI 共通の結果セットを返す"""
    totals_df = reconcile_totals(breakdown_df, tb)
    uncovered_df = tb_uncovered_accounts(totals_df, tb)
    items_df = item_level_check(breakdown_df, tb)
    results = {
        "科目合計突合": totals_df,
        "試算表未使用科目": uncovered_df,
        "明細行チェック(参考)": items_df,
    }
    if sub_ledger is not None:
        results["補助明細突合"] = reconcile_sub_items(breakdown_df, sub_ledger)
    return results
