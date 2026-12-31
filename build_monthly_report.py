"""input/ のバラバラな CSV・Excel を統合し、月次レポートを自動出力する。

やっていること:
1. input/ 内の .csv / .xlsx を自動検知（Excelの一時ロックファイル ~$ は除外）
2. CSV の文字コードを utf-8-sig → utf-8 → cp932 → chardet判定 の順で読む
3. config.json の辞書で列名・店舗名・商品名の表記ゆれを統一
4. 日付・全角数字・¥記号・カンマ・空白のゆれを正規化
5. 不正行と完全重複行は処理を止めず、error_log シートへ退避
6. output/monthly_sales_report.xlsx に
   「サマリー」「商品別ランキング」「cleaned_data」「error_log」の
   4シートを、書式・数式・グラフ付きで出力
7. 対応外・壊れたファイルは読み飛ばして error_log に記録し、
   処理ログを logs/ に日時付きで保存（終了コードで結果を通知）
"""

from __future__ import annotations

import json
import logging
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"
LOG_DIR = BASE_DIR / "logs"
CONFIG_PATH = BASE_DIR / "config.json"

# 終了コード: 0=成功 / 1=出力・設定などのエラー / 2=入力ファイルの問題 /
# 3=有効な明細が0件。run_report.bat がこの値で案内文を出し分ける。
EXIT_OK = 0
EXIT_ERROR = 1
EXIT_INPUT_ERROR = 2
EXIT_NO_VALID_ROWS = 3

logger = logging.getLogger("sales_report_tool")


class InputError(RuntimeError):
    """入力フォルダ・入力ファイルの問題（利用者が直せるエラー）。"""


def setup_logging(log_dir: Path | None = None) -> Path:
    """logs/ に日時付きログファイルを作り、画面にも同じ内容を出す。"""
    log_dir = log_dir or LOG_DIR
    log_dir.mkdir(parents=True, exist_ok=True)
    log_path = log_dir / f"report_{datetime.now():%Y%m%d_%H%M%S}.log"
    formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setFormatter(logging.Formatter("%(message)s"))
    logger.handlers.clear()
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    logger.setLevel(logging.INFO)
    logger.propagate = False
    return log_path

CANONICAL_COLUMNS = ["date", "store", "product", "quantity", "unit_price", "amount"]
DATE_FORMATS = ["%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日", "%Y%m%d"]

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(bold=True, size=16, color="1F4E79")
SUBTITLE_FONT = Font(bold=True, size=12, color="1F4E79")
THIN_BORDER = Border(
    left=Side(style="thin", color="B4C6E7"),
    right=Side(style="thin", color="B4C6E7"),
    top=Side(style="thin", color="B4C6E7"),
    bottom=Side(style="thin", color="B4C6E7"),
)
YEN_FORMAT = '#,##0"円"'
NUMBER_FORMAT = "#,##0"


def load_config(path: Path | None = None) -> dict:
    path = path or CONFIG_PATH
    if not path.exists():
        raise InputError(
            f"設定ファイル {path.name} が見つかりません。"
            "ツール一式がそろっているか確認してください。"
        )
    try:
        with path.open(encoding="utf-8") as f:
            return json.load(f)
    except json.JSONDecodeError as exc:
        raise InputError(
            f"設定ファイル {path.name} の書き方が壊れています（{exc}）。"
            "カンマや引用符の付け忘れがないか確認してください。"
        ) from exc


def normalize_text(value: object) -> str:
    """全角→半角、空白の整理。NaN や None は空文字にする。"""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    return re.sub(r"\s+", " ", text).strip()


def parse_number(value: object) -> float | None:
    text = normalize_text(value)
    text = text.replace("¥", "").replace("円", "").replace(",", "").replace(" ", "")
    if text in ("", "-", "―"):
        return None
    try:
        return float(text)
    except ValueError:
        return None


def parse_date(value: object) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = normalize_text(value)
    # 時刻部分が付いていたら落とす
    text = text.split(" ")[0]
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def read_csv_with_fallback(path: Path) -> pd.DataFrame:
    """文字コードを順に試して CSV を読む。全部ダメなら chardet で判定。"""
    for encoding in ("utf-8-sig", "utf-8", "cp932"):
        try:
            return pd.read_csv(
                path, encoding=encoding, dtype=str, keep_default_na=False
            )
        except (UnicodeDecodeError, UnicodeError):
            continue
    try:
        import chardet

        detected = chardet.detect(path.read_bytes()).get("encoding") or "utf-8"
        return pd.read_csv(path, encoding=detected, dtype=str, keep_default_na=False)
    except Exception as exc:  # noqa: BLE001 - 読めないファイルは理由を出して止める
        raise RuntimeError(f"{path.name} を読み込めませんでした: {exc}") from exc


def read_input_file(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        return read_csv_with_fallback(path)
    return pd.read_excel(path, dtype=str, keep_default_na=False)


def map_columns(df: pd.DataFrame, column_aliases: dict) -> dict[str, str]:
    """実際の列名 -> 共通列名 の対応表を作る。"""
    alias_to_canonical: dict[str, str] = {}
    for canonical, aliases in column_aliases.items():
        alias_to_canonical[normalize_text(canonical).lower()] = canonical
        for alias in aliases:
            alias_to_canonical[normalize_text(alias).lower()] = canonical

    mapping: dict[str, str] = {}
    for column in df.columns:
        canonical = alias_to_canonical.get(normalize_text(column).lower())
        if canonical and canonical not in mapping.values():
            mapping[column] = canonical
    return mapping


def collect_rows(
    config: dict, input_dir: Path | None = None
) -> tuple[list[dict], list[dict]]:
    """全ファイルを読み、正規化済みの有効行とエラー行に分ける。

    対応外ファイルや壊れたファイルが混ざっていても全体は止めず、
    error_log 行として記録して残りのファイルで処理を続ける。
    入力フォルダ自体がない・対象ファイルが1つもない場合だけ InputError。
    """
    input_dir = input_dir or INPUT_DIR
    if not input_dir.exists():
        input_dir.mkdir(parents=True, exist_ok=True)
        raise InputError(
            f"入力フォルダ {input_dir.name}/ がなかったので作成しました。"
            "売上ファイル（CSV / Excel）を入れてから、もう一度実行してください。"
        )
    if not input_dir.is_dir():
        raise InputError(f"{input_dir} はフォルダではありません。")

    all_files = sorted(
        p for p in input_dir.iterdir() if p.is_file() and not p.name.startswith("~$")
    )
    files = [p for p in all_files if p.suffix.lower() in (".csv", ".xlsx")]
    unsupported = [p for p in all_files if p.suffix.lower() not in (".csv", ".xlsx")]

    error_rows: list[dict] = []
    for path in unsupported:
        logger.warning(
            "対応外ファイルのため読み飛ばしました: %s（対応形式は .csv / .xlsx）",
            path.name,
        )
        error_rows.append(
            {
                "source_file": path.name,
                "source_row": "-",
                "reason": "対応外ファイルのため読み飛ばし（対応形式は .csv / .xlsx）",
                "raw": path.suffix or "(拡張子なし)",
            }
        )

    if not files:
        if unsupported:
            raise InputError(
                f"{input_dir.name}/ に対応形式（.csv / .xlsx）のファイルがありません。"
                f"入っていたのは対応外の {len(unsupported)} 件だけでした。"
                "売上ファイルを入れてから、もう一度実行してください。"
            )
        raise InputError(
            f"{input_dir.name}/ に CSV / Excel ファイルがありません。"
            "売上ファイルを入れてから、もう一度実行してください"
            "（デモでは make_dummy_data.py で練習データを作れます）。"
        )

    store_aliases = config.get("store_aliases", {})
    product_aliases = config.get("product_aliases", {})
    valid_rows: list[dict] = []
    seen: set[tuple] = set()

    for path in files:
        try:
            df = read_input_file(path)
        except Exception as exc:  # noqa: BLE001 - 壊れた1ファイルで全体を止めない
            logger.warning("ファイルを読み込めませんでした: %s（%s）", path.name, exc)
            error_rows.append(
                {
                    "source_file": path.name,
                    "source_row": "-",
                    "reason": "ファイルを読み込めませんでした（壊れている可能性があります）",
                    "raw": str(exc),
                }
            )
            continue
        mapping = map_columns(df, config["column_aliases"])
        missing = [c for c in CANONICAL_COLUMNS if c not in mapping.values()]
        if missing:
            error_rows.append(
                {
                    "source_file": path.name,
                    "source_row": "-",
                    "reason": f"必要な列が見つかりません: {', '.join(missing)}",
                    "raw": ", ".join(str(c) for c in df.columns),
                }
            )
            continue

        for index, raw_row in df.iterrows():
            source_row = int(index) + 2  # ヘッダー行の分を足す
            raw = {mapping[col]: raw_row[col] for col in mapping}
            raw_text = " | ".join(
                f"{key}={normalize_text(value)}" for key, value in raw.items()
            )

            # 空欄行は静かにスキップ
            if all(normalize_text(v) == "" for v in raw.values()):
                continue

            parsed_date = parse_date(raw.get("date"))
            store_raw = normalize_text(raw.get("store"))
            product_raw = normalize_text(raw.get("product"))
            quantity = parse_number(raw.get("quantity"))
            unit_price = parse_number(raw.get("unit_price"))
            amount = parse_number(raw.get("amount"))

            reason = None
            if parsed_date is None:
                reason = "日付を読み取れません"
            elif not store_raw:
                reason = "店舗名が空です"
            elif not product_raw:
                reason = "商品名が空です"
            elif quantity is None or quantity <= 0:
                reason = "数量が不正です"
            elif unit_price is None or unit_price < 0:
                reason = "単価が不正です"
            elif amount is not None and abs(amount - quantity * unit_price) > 1:
                reason = (
                    f"金額が数量×単価と合いません"
                    f"（{amount:,.0f}円 ≠ {quantity * unit_price:,.0f}円）"
                )

            if reason:
                error_rows.append(
                    {
                        "source_file": path.name,
                        "source_row": source_row,
                        "reason": reason,
                        "raw": raw_text,
                    }
                )
                continue

            row = {
                "date": parsed_date,
                "store": store_aliases.get(store_raw, store_raw),
                "product": product_aliases.get(product_raw, product_raw),
                "quantity": int(quantity),
                "unit_price": int(unit_price),
                "amount": int(quantity * unit_price),
                "source_file": path.name,
            }

            dedupe_key = (
                row["date"],
                row["store"],
                row["product"],
                row["quantity"],
                row["unit_price"],
                row["amount"],
            )
            if dedupe_key in seen:
                error_rows.append(
                    {
                        "source_file": path.name,
                        "source_row": source_row,
                        "reason": "完全重複行のため除外",
                        "raw": raw_text,
                    }
                )
                continue
            seen.add(dedupe_key)
            valid_rows.append(row)

    valid_rows.sort(key=lambda r: (r["date"], r["store"], r["product"]))
    return valid_rows, error_rows


def style_header_row(ws, row: int, columns: int) -> None:
    for col in range(1, columns + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER


def set_widths(ws, widths: list[int]) -> None:
    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width


def build_workbook(rows: list[dict], errors: list[dict], output_path: Path) -> None:
    df = pd.DataFrame(rows)
    total_amount = int(df["amount"].sum())
    total_quantity = int(df["quantity"].sum())
    period = f"{df['date'].min():%Y年%m月%d日} 〜 {df['date'].max():%Y年%m月%d日}"

    by_store = (
        df.groupby("store")
        .agg(amount=("amount", "sum"), quantity=("quantity", "sum"), count=("amount", "size"))
        .sort_values("amount", ascending=False)
        .reset_index()
    )
    by_day = df.groupby("date")["amount"].sum().reset_index()
    by_product = (
        df.groupby("product")
        .agg(amount=("amount", "sum"), quantity=("quantity", "sum"), count=("amount", "size"))
        .sort_values("amount", ascending=False)
        .reset_index()
    )

    wb = Workbook()

    # ---------- サマリー ----------
    ws = wb.active
    ws.title = "サマリー"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws["A1"] = "月次売上レポート"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = f"対象期間: {period}　/　有効明細: {len(df)}件　/　除外行: {len(errors)}件（error_log参照）"
    ws["A2"].font = Font(color="595959")

    ws["A4"] = "全体サマリー"
    ws["A4"].font = SUBTITLE_FONT
    summary_items = [
        ("売上合計", total_amount, YEN_FORMAT),
        ("販売数量合計", total_quantity, NUMBER_FORMAT),
        ("明細件数", len(df), NUMBER_FORMAT),
        ("1明細あたり平均売上", round(total_amount / len(df)), YEN_FORMAT),
    ]
    for i, (label, value, fmt) in enumerate(summary_items):
        row = 5 + i
        ws.cell(row=row, column=1, value=label).font = Font(bold=True)
        cell = ws.cell(row=row, column=2, value=value)
        cell.number_format = fmt
        ws.cell(row=row, column=1).border = THIN_BORDER
        cell.border = THIN_BORDER
    # cleaned_data と一致しているかを確認する検算セル（数式）
    check_row = 5 + len(summary_items)
    ws.cell(row=check_row, column=1, value="検算（cleaned_dataの売上合計）").font = Font(
        bold=True
    )
    check_cell = ws.cell(
        row=check_row, column=2, value=f"=SUM(cleaned_data!F2:F{len(df) + 1})"
    )
    check_cell.number_format = YEN_FORMAT
    ws.cell(row=check_row, column=1).border = THIN_BORDER
    check_cell.border = THIN_BORDER

    # 検算結果を一目で分かるように表示（売上合計と検算セルの一致を数式で判定）
    result_row = check_row + 1
    ws.cell(row=result_row, column=1, value="検算結果").font = Font(bold=True)
    result_cell = ws.cell(
        row=result_row,
        column=2,
        value=f'=IF(B5=B{check_row},"✓ OK（一致）","✗ NG（不一致）")',
    )
    result_cell.font = Font(bold=True, size=12)
    result_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=result_row, column=1).border = THIN_BORDER
    result_cell.border = THIN_BORDER
    result_ref = f"B{result_row}"
    ws.conditional_formatting.add(
        result_ref,
        FormulaRule(
            formula=[f'$B$5=$B${check_row}'],
            fill=PatternFill("solid", fgColor="C6EFCE"),
            font=Font(bold=True, size=12, color="006100"),
        ),
    )
    ws.conditional_formatting.add(
        result_ref,
        FormulaRule(
            formula=[f'$B$5<>$B${check_row}'],
            fill=PatternFill("solid", fgColor="FFC7CE"),
            font=Font(bold=True, size=12, color="9C0006"),
        ),
    )

    store_title_row = result_row + 2
    ws.cell(row=store_title_row, column=1, value="店舗別売上").font = SUBTITLE_FONT
    header_row = store_title_row + 1
    for col, title in enumerate(["店舗", "売上", "数量", "明細件数"], start=1):
        ws.cell(row=header_row, column=col, value=title)
    style_header_row(ws, header_row, 4)
    for i, record in enumerate(by_store.itertuples(index=False)):
        row = header_row + 1 + i
        ws.cell(row=row, column=1, value=record.store)
        amount_cell = ws.cell(row=row, column=2, value=int(record.amount))
        amount_cell.number_format = YEN_FORMAT
        ws.cell(row=row, column=3, value=int(record.quantity)).number_format = (
            NUMBER_FORMAT
        )
        ws.cell(row=row, column=4, value=int(record.count)).number_format = (
            NUMBER_FORMAT
        )
        for col in range(1, 5):
            ws.cell(row=row, column=col).border = THIN_BORDER
    store_last_row = header_row + len(by_store)

    daily_title_row = store_last_row + 2
    ws.cell(row=daily_title_row, column=1, value="日別売上").font = SUBTITLE_FONT
    daily_header_row = daily_title_row + 1
    for col, title in enumerate(["日付", "売上"], start=1):
        ws.cell(row=daily_header_row, column=col, value=title)
    style_header_row(ws, daily_header_row, 2)
    for i, record in enumerate(by_day.itertuples(index=False)):
        row = daily_header_row + 1 + i
        date_cell = ws.cell(row=row, column=1, value=record.date)
        date_cell.number_format = "yyyy/mm/dd"
        amount_cell = ws.cell(row=row, column=2, value=int(record.amount))
        amount_cell.number_format = YEN_FORMAT
        ws.cell(row=row, column=1).border = THIN_BORDER
        amount_cell.border = THIN_BORDER
    daily_last_row = daily_header_row + len(by_day)

    # 店舗別・縦棒グラフ
    bar = BarChart()
    bar.title = "店舗別売上"
    bar.y_axis.title = "売上（円）"
    bar.x_axis.title = "店舗"
    bar.legend = None
    bar_data = Reference(ws, min_col=2, min_row=header_row, max_row=store_last_row)
    bar_cats = Reference(
        ws, min_col=1, min_row=header_row + 1, max_row=store_last_row
    )
    bar.add_data(bar_data, titles_from_data=True)
    bar.set_categories(bar_cats)
    bar.height = 7.5
    bar.width = 13
    ws.add_chart(bar, "F4")

    # 日別・折れ線グラフ
    line = LineChart()
    line.title = "日別売上推移"
    line.y_axis.title = "売上（円）"
    line.x_axis.title = "日付"
    line.legend = None
    line_data = Reference(
        ws, min_col=2, min_row=daily_header_row, max_row=daily_last_row
    )
    line_cats = Reference(
        ws, min_col=1, min_row=daily_header_row + 1, max_row=daily_last_row
    )
    line.add_data(line_data, titles_from_data=True)
    line.set_categories(line_cats)
    line.height = 7.5
    line.width = 15
    ws.add_chart(line, "F20")

    set_widths(ws, [34, 18, 12, 12, 4, 16, 16, 16])
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.print_title_rows = "1:2"

    # ---------- 商品別ランキング ----------
    ws_rank = wb.create_sheet("商品別ランキング")
    ws_rank["A1"] = "商品別ランキング"
    ws_rank["A1"].font = TITLE_FONT
    headers = ["順位", "商品", "売上", "売上構成比", "数量", "明細件数"]
    for col, title in enumerate(headers, start=1):
        ws_rank.cell(row=3, column=col, value=title)
    style_header_row(ws_rank, 3, len(headers))
    for i, record in enumerate(by_product.itertuples(index=False), start=1):
        row = 3 + i
        ws_rank.cell(row=row, column=1, value=i)
        ws_rank.cell(row=row, column=2, value=record.product)
        amount_cell = ws_rank.cell(row=row, column=3, value=int(record.amount))
        amount_cell.number_format = YEN_FORMAT
        ratio_cell = ws_rank.cell(
            row=row, column=4, value=int(record.amount) / total_amount
        )
        ratio_cell.number_format = "0.0%"
        ws_rank.cell(row=row, column=5, value=int(record.quantity)).number_format = (
            NUMBER_FORMAT
        )
        ws_rank.cell(row=row, column=6, value=int(record.count)).number_format = (
            NUMBER_FORMAT
        )
        for col in range(1, len(headers) + 1):
            ws_rank.cell(row=row, column=col).border = THIN_BORDER
    set_widths(ws_rank, [8, 26, 18, 14, 12, 12])
    ws_rank.freeze_panes = "A4"
    ws_rank.auto_filter.ref = f"A3:F{3 + len(by_product)}"

    # ---------- cleaned_data ----------
    ws_data = wb.create_sheet("cleaned_data")
    data_headers = ["日付", "店舗", "商品", "数量", "単価", "売上金額", "元ファイル"]
    for col, title in enumerate(data_headers, start=1):
        ws_data.cell(row=1, column=col, value=title)
    style_header_row(ws_data, 1, len(data_headers))
    for i, record in enumerate(rows, start=2):
        date_cell = ws_data.cell(row=i, column=1, value=record["date"])
        date_cell.number_format = "yyyy/mm/dd"
        ws_data.cell(row=i, column=2, value=record["store"])
        ws_data.cell(row=i, column=3, value=record["product"])
        ws_data.cell(row=i, column=4, value=record["quantity"]).number_format = (
            NUMBER_FORMAT
        )
        ws_data.cell(row=i, column=5, value=record["unit_price"]).number_format = (
            YEN_FORMAT
        )
        ws_data.cell(row=i, column=6, value=record["amount"]).number_format = (
            YEN_FORMAT
        )
        ws_data.cell(row=i, column=7, value=record["source_file"])
    set_widths(ws_data, [14, 16, 26, 10, 14, 16, 24])
    ws_data.freeze_panes = "A2"
    ws_data.auto_filter.ref = f"A1:G{len(rows) + 1}"

    # ---------- error_log ----------
    ws_err = wb.create_sheet("error_log")
    err_headers = ["元ファイル", "元行番号", "除外理由", "元の内容"]
    for col, title in enumerate(err_headers, start=1):
        ws_err.cell(row=1, column=col, value=title)
    style_header_row(ws_err, 1, len(err_headers))
    if errors:
        for i, record in enumerate(errors, start=2):
            ws_err.cell(row=i, column=1, value=record["source_file"])
            ws_err.cell(row=i, column=2, value=record["source_row"])
            ws_err.cell(row=i, column=3, value=record["reason"])
            ws_err.cell(row=i, column=4, value=record["raw"])
    else:
        ws_err.cell(row=2, column=1, value="除外された行はありません。")
    set_widths(ws_err, [24, 12, 44, 80])
    ws_err.freeze_panes = "A2"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main() -> int:
    try:
        log_path = setup_logging()
    except OSError as exc:
        print(f"エラー: ログフォルダを作成できませんでした（{exc}）", file=sys.stderr)
        return EXIT_ERROR
    logger.info("月次売上レポートの作成を開始します。")

    try:
        config = load_config()
        rows, errors = collect_rows(config)
    except InputError as exc:
        logger.error("エラー: %s", exc)
        logger.info("ログ: %s", log_path)
        return EXIT_INPUT_ERROR
    except Exception as exc:  # noqa: BLE001 - 想定外でも日本語で案内して終了
        logger.exception("想定外のエラーが発生しました: %s", exc)
        logger.info("ログ: %s", log_path)
        return EXIT_ERROR

    if not rows:
        logger.error(
            "エラー: 有効な明細が1件もありませんでした。"
            "入力ファイルの中身（列名・日付・数量など）を確認してください。"
        )
        for error in errors[:10]:
            logger.error(
                "  除外: %s（%s行目）%s",
                error["source_file"],
                error["source_row"],
                error["reason"],
            )
        logger.info("ログ: %s", log_path)
        return EXIT_NO_VALID_ROWS

    output_path = OUTPUT_DIR / config.get("output_file", "monthly_sales_report.xlsx")
    try:
        build_workbook(rows, errors, output_path)
    except PermissionError:
        logger.error(
            "エラー: %s を書き込めませんでした。"
            "Excelで開いたままになっていたら、閉じてから再実行してください。",
            output_path.name,
        )
        logger.info("ログ: %s", log_path)
        return EXIT_ERROR
    except Exception as exc:  # noqa: BLE001
        logger.exception("レポート作成中に想定外のエラーが発生しました: %s", exc)
        logger.info("ログ: %s", log_path)
        return EXIT_ERROR

    total = sum(r["amount"] for r in rows)
    quantity = sum(r["quantity"] for r in rows)
    logger.info("有効明細: %d件", len(rows))
    logger.info("除外行: %d件（error_logシートを確認してください）", len(errors))
    logger.info("売上合計: %s円", f"{total:,}")
    logger.info("販売数量合計: %s", f"{quantity:,}")
    logger.info("出力: %s", output_path)
    logger.info("ログ: %s", log_path)
    logger.info("完了しました。")
    return EXIT_OK


if __name__ == "__main__":
    raise SystemExit(main())
