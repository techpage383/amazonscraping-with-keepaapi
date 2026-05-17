"""
Keepa API で、日本 Amazon（amazon.co.jp）の商品価格だけを CSV に出します。

出力: ASIN と 価格_円（円建て）のみ（.env の CSV_COLUMNS で変更可）。

定義:
  価格 = amazon.co.jp のカートボックス価格（Keepa の stats.buyBoxPrice）。
  取れないときは BUY_BOX_SHIPPING → AMAZON → 新品最安 の順でフォールバック。

注意:
  stats.buyBoxPrice はすでに「円」の整数です。履歴 CSV は keepa ライブラリが /100 した
  値なので ×100 して円に戻します。ページ表示と数円〜数千円ずれることはあります。

事前準備:
  pip install keepa python-dotenv
  同じフォルダの .env に KEEPA_API_KEY を記入

手順:
  1) python extract_asins.py
  2) python keepa_prices.py

配布用 EXE（Windows・クライアントは Python 不要）:
  開発マシンで build_windows.bat を実行すると dist/RunKeepaTool.exe（抽出→価格を連続・ダブルクリック用）、
  および dist/ExtractAsins.exe / dist/KeepaPrices.exe ができます。
  クライアントには主に RunKeepaTool.exe を渡し、.env・入力 TSV と同じフォルダに置いてダブルクリック。
  GUI で PyInstaller を使う場合は New folder の AUTO_PY_TO_EXE.txt を参照。

ライブオファーは API トークンを多めに使います（Keepa の課金にご注意ください）。

再開（既定 ON）:
  prices.csv.progress に「Keepa 取得済み」ASIN を記録。再起動時は未取得分だけ API を呼びます。
  未処理の空行だけが CSV にある状態では再取得します（旧版の不具合を回避）。
  バッチごとに CSV を保存するため、停止後も続きから再開できます。

.env（任意）:
  KEEPA_TIMEOUT=120     API 応答待ち秒数（既定 120。Keepa ライブラリ既定は 10 秒で足りないことが多い）
  KEEPA_BATCH_SIZE=25   1 回の API で送る ASIN 数（既定 25、最大 100。オファー取得時は小さめ推奨）
  KEEPA_OFFERS=20       各 ASIN のライブオファー数（20〜100、KEEPA_LIVE_OFFERS=1 のとき）
  KEEPA_LIVE_OFFERS=1   0=価格履歴のみ（トークン節約） / 1=ライブ新品最安（既定）
  CSV_COLUMNS=minimal   ASIN と 価格_円 のみ（既定）
"""

from __future__ import annotations

import argparse
import csv
import math
import os
import re
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

import keepa
from keepa import convert_offer_history

try:
    import requests
except ImportError:
    requests = None  # type: ignore[assignment]


def app_base_dir() -> Path:
    """PyInstaller で固めた EXE でも、.env は EXE と同じフォルダを参照する。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


APP_BASE_DIR = app_base_dir()

# 日本 Amazon のみ（Keepa domain JP = amazon.co.jp）
KEEPA_DOMAIN_JP = "JP"

# Keepa offer condition（新品）
CONDITION_NEW = 1


def load_dotenv_file() -> None:
    env_path = APP_BASE_DIR / ".env"
    try:
        from dotenv import load_dotenv
    except ImportError:
        if env_path.is_file():
            print(
                "警告: python-dotenv 未インストールのため .env を読めません。"
                " pip install python-dotenv を実行してください。",
                file=sys.stderr,
            )
        return
    load_dotenv(env_path)


def limit_from_env() -> int | None:
    raw = os.environ.get("ASIN_LIMIT", "").strip()
    if not raw:
        return None
    try:
        n = int(raw)
    except ValueError:
        print("警告: ASIN_LIMIT は整数にしてください。全件処理します。", file=sys.stderr)
        return None
    if n <= 0:
        return None
    return n


def live_offers_enabled() -> bool:
    v = os.environ.get("KEEPA_LIVE_OFFERS", "1").strip().lower()
    return v not in ("0", "false", "off", "no")


def offers_count_from_env() -> int:
    """Keepa は 20〜100 の整数が必要（ライブオファー取得時のみ）。"""
    raw = os.environ.get("KEEPA_OFFERS", "20").strip()
    try:
        n = int(raw)
    except ValueError:
        n = 20
    return max(20, min(100, n))


def timeout_from_env() -> float:
    raw = os.environ.get("KEEPA_TIMEOUT", "120").strip()
    try:
        t = float(raw)
    except ValueError:
        t = 120.0
    return max(30.0, t)


def batch_size_from_env() -> int:
    raw = os.environ.get("KEEPA_BATCH_SIZE", "25").strip()
    try:
        n = int(raw)
    except ValueError:
        n = 25
    return max(1, min(100, n))


def is_transient_keepa_error(exc: BaseException) -> bool:
    if isinstance(exc, (TimeoutError, urllib.error.URLError)):
        return True
    if requests is not None and isinstance(
        exc,
        (
            requests.exceptions.Timeout,
            requests.exceptions.ConnectionError,
            requests.exceptions.ChunkedEncodingError,
        ),
    ):
        return True
    return False


ASIN_RE = re.compile(r"^[A-Z0-9]{10}$")

# 既定の CSV（日本 Amazon・価格のみ）
CSV_PRICE_COLUMNS = ["ASIN", "価格_円"]

# 旧版・詳細列（CSV_COLUMNS で明示したときのみ）
CSV_FIELD_ORDER_LEGACY = [
    "ASIN",
    "価格_円",
    "新品最安_円",
    "新品最安_時刻",
    "Amazon直販_円",
    "Amazon直販_時刻",
    "中古最安_円",
    "中古最安_時刻",
    "商品名_Keepa",
    "備考",
]
CSV_FIELD_SET = frozenset(CSV_FIELD_ORDER_LEGACY)

def resume_from_csv_enabled() -> bool:
    v = os.environ.get("RESUME_FROM_CSV", "1").strip().lower()
    return v not in ("0", "false", "off", "no")


def progress_path_for(out: Path) -> Path:
    """取得済み ASIN 一覧（1 行 1 ASIN）。CSV の空行プレースホルダーと区別する。"""
    return out.with_name(out.stem + ".progress")


# 再開: いずれかの価格列に値があれば「取得済み」（旧 CSV の空プレースホルダーは除外）
RESUME_PRICE_COLUMNS = ("価格_円", "新品最安_円", "Amazon直販_円", "中古最安_円")


def csv_row_has_price(row: dict) -> bool:
    for k in RESUME_PRICE_COLUMNS:
        if k not in row and k not in (row.keys() if row else ()):
            continue
        if str(row.get(k, "")).strip():
            return True
    return False


def internal_row_from_csv(row: dict, asin: str) -> dict:
    """既存 CSV の1行を fetch_batch 出力と同じキー形にする。"""
    return {
        "asin": asin,
        "title": (row.get("商品名_Keepa") or "").replace("\t", " "),
        "error": (row.get("備考") or "").strip(),
        "new_jpy": (row.get("価格_円") or row.get("新品最安_円") or "").strip(),
        "new_time": (row.get("新品最安_時刻") or "").strip(),
        "amazon_jpy": (row.get("Amazon直販_円") or "").strip(),
        "amazon_time": (row.get("Amazon直販_時刻") or "").strip(),
        "used_jpy": (row.get("中古最安_円") or "").strip(),
        "used_time": (row.get("中古最安_時刻") or "").strip(),
    }


def load_progress_asins(progress_path: Path, wanted: frozenset[str]) -> set[str]:
    done: set[str] = set()
    if not progress_path.is_file():
        return done
    try:
        with progress_path.open(encoding="utf-8", errors="replace") as f:
            for line in f:
                a = normalize_asin(line)
                if a and a in wanted:
                    done.add(a)
    except OSError as e:
        print(f"警告: 進捗ファイルを読めません: {progress_path} ({e})", file=sys.stderr)
    return done


def append_progress_asins(progress_path: Path, asins: list[str]) -> None:
    progress_path.parent.mkdir(parents=True, exist_ok=True)
    with progress_path.open("a", encoding="utf-8", newline="\n") as f:
        for a in asins:
            f.write(a + "\n")


def load_resume_state(
    out_path: Path,
    progress_path: Path,
    wanted: frozenset[str],
) -> tuple[dict[str, dict], set[str]]:
    """
    取得済み ASIN 集合と、CSV から復元した行データを返す。
    取得済み = 価格が入っている CSV 行のみ（空欄は再取得する）。
    """
    del progress_path  # 互換のため引数は残すが、空欄スキップ防止のため未使用
    fetched: set[str] = set()
    cache: dict[str, dict] = {}

    if not out_path.is_file():
        return cache, fetched

    try:
        with out_path.open(encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            if not reader.fieldnames:
                return cache, fetched
            for row in reader:
                a = normalize_asin(row.get("ASIN", ""))
                if not a or a not in wanted:
                    continue
                if csv_row_has_price(row):
                    fetched.add(a)
                    cache[a] = internal_row_from_csv(row, a)
    except OSError as e:
        print(f"警告: 再開用に CSV を読めませんでした: {e}", file=sys.stderr)

    return cache, fetched


def row_has_price(row: dict) -> bool:
    return bool(str(row.get("new_jpy", "")).strip())


def blank_price_row(asin: str, title: str = "", note: str = "") -> dict:
    return {
        "asin": asin,
        "title": title.replace("\t", " ") if title else "",
        "error": note,
        "new_jpy": "",
        "new_time": "",
        "amazon_jpy": "",
        "amazon_time": "",
        "used_jpy": "",
        "used_time": "",
    }


def row_dict_for_csv(a: str, r: dict, fields: list[str]) -> dict[str, str]:
    full = {
        "ASIN": a,
        "価格_円": r.get("new_jpy", ""),
        "新品最安_円": r.get("new_jpy", ""),
        "新品最安_時刻": r.get("new_time", ""),
        "Amazon直販_円": r.get("amazon_jpy", ""),
        "Amazon直販_時刻": r.get("amazon_time", ""),
        "中古最安_円": r.get("used_jpy", ""),
        "中古最安_時刻": r.get("used_time", ""),
        "商品名_Keepa": r.get("title", ""),
        "備考": r.get("error", ""),
    }
    return {k: full[k] for k in fields}


def write_prices_csv_partial(
    out: Path,
    asins: list[str],
    all_rows: dict[str, dict],
    fields: list[str],
    fetched: set[str],
) -> None:
    """取得済み ASIN だけを asins の順で書く（未処理は書かない＝再開時に未取得と判別できる）。"""
    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        for a in asins:
            if a not in fetched:
                continue
            r = all_rows.get(a, blank_price_row(a))
            w.writerow(row_dict_for_csv(a, r, fields))


def write_prices_csv_final(
    out: Path,
    asins: list[str],
    all_rows: dict[str, dict],
    fields: list[str],
) -> None:
    """全 ASIN を出力（未取得は価格空欄）。"""
    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        for a in asins:
            r = all_rows.get(a, blank_price_row(a))
            w.writerow(row_dict_for_csv(a, r, fields))


def extract_jp_price_yen(product: dict) -> tuple[int | None, object | None]:
    """
    日本 Amazon の表示に近い価格（円）を取得。
    優先: stats.buyBoxPrice（カートボックス）→ 履歴 → ライブオファー。
    """
    stats = product.get("stats") or {}
    buy_box = stats.get("buyBoxPrice")
    if isinstance(buy_box, (int, float)) and buy_box > 0:
        return int(buy_box), None

    data = product.get("data") or {}
    for key in ("BUY_BOX_SHIPPING", "AMAZON", "NEW_FBM_SHIPPING", "NEW"):
        p, t = last_pair(data, key)
        if p is not None:
            yen = keepa_lib_price_to_yen(p)
            if yen is not None:
                return int(round(yen)), t

    np, nt = min_live_offer_price_time(product, CONDITION_NEW)
    if np is not None:
        yen = keepa_lib_price_to_yen(np)
        if yen is not None:
            return int(round(yen)), nt
    return None, None


def product_to_row(product: dict) -> dict:
    """日本 Amazon のカートボックス価格（円）。"""
    asin = str(product.get("asin", "")).strip().upper()
    base = blank_price_row(asin)

    yen, ts = extract_jp_price_yen(product)
    if yen is not None:
        base["new_jpy"] = str(yen)
        base["new_time"] = fmt_ts(ts)
    return base


def resolve_csv_columns() -> list[str]:
    raw = os.environ.get("CSV_COLUMNS", "").strip()
    if not raw or raw.lower() in ("minimal", "price", "jp"):
        return list(CSV_PRICE_COLUMNS)
    names = [x.strip() for x in raw.split(",") if x.strip()]
    if not names:
        return list(CSV_PRICE_COLUMNS)
    for n in names:
        if n not in CSV_FIELD_SET:
            raise SystemExit(
                f"CSV_COLUMNS に未知の列「{n}」があります。"
                f"使える列: {', '.join(sorted(CSV_FIELD_SET))}"
            )
    return names


def normalize_asin(s: str) -> str | None:
    s = str(s).strip().upper().replace("-", "")
    if len(s) != 10:
        return None
    return s if ASIN_RE.match(s) else None


def read_asin_file(path: Path, limit: int | None) -> list[str]:
    out: list[str] = []
    seen: set[str] = set()
    with path.open(encoding="utf-8", errors="replace", newline="") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            a = normalize_asin(line)
            if not a or a in seen:
                continue
            seen.add(a)
            out.append(a)
            if limit is not None and len(out) >= limit:
                break
    if not out:
        raise SystemExit(f"ASIN が読めません: {path}")
    return out


def last_pair(data: dict, key: str) -> tuple[float | None, object | None]:
    prices = data.get(key)
    times = data.get(f"{key}_time")
    if prices is None:
        return None, None
    n = len(prices)
    for i in range(n - 1, -1, -1):
        v = prices[i]
        try:
            fv = float(v)
        except (TypeError, ValueError):
            continue
        if math.isnan(fv) or fv <= 0:
            continue
        ts = times[i] if times is not None and i < len(times) else None
        return fv, ts
    return None, None


def keepa_lib_price_to_yen(value: float | None) -> float | None:
    """
    keepa パッケージが返す価格（JP でも /100 済み）を、日本 Amazon の円に直す。
    例: 558.39 → 55839 円
    """
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None
    return value * 100.0


def fmt_yen(v: float | None) -> str:
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return ""
    return str(int(round(v)))


def fmt_ts(ts) -> str:
    if ts is None:
        return ""
    if hasattr(ts, "isoformat"):
        try:
            return ts.isoformat(sep=" ", timespec="minutes")
        except (TypeError, ValueError):
            return str(ts)
    return str(ts)


def min_live_offer_price_time(product: dict, condition: int) -> tuple[float | None, object | None]:
    """
    同一 ASIN のライブオファーから、指定コンディションの「最新 価格+送料」の最小値とその時刻。
    """
    offers = product.get("offers")
    if not offers:
        return None, None
    best_p: float | None = None
    best_t = None
    for o in offers:
        if o.get("condition") != condition:
            continue
        csv = o.get("offerCSV")
        if not csv or len(csv) < 3:
            continue
        try:
            times, prices = convert_offer_history(csv, to_datetime=True)
        except (TypeError, ValueError, IndexError):
            continue
        if prices is None or len(prices) == 0:
            continue
        try:
            lp = float(prices[-1])
        except (TypeError, ValueError):
            continue
        if math.isnan(lp) or lp <= 0:
            continue
        lt = times[-1] if times is not None and len(times) else None
        if best_p is None or lp < best_p:
            best_p = lp
            best_t = lt
    return best_p, best_t


def fetch_batch(
    api: keepa.Keepa,
    asins: list[str],
    n_offers: int,
    use_live_offers: bool,
    *,
    _retry_split: bool = True,
) -> dict[str, dict]:
    """ASIN 一覧を Keepa（日本）に問い合わせ。タイムアウト時は分割再試行、失敗 ASIN は空欄で続行。"""
    if not asins:
        return {}

    show_bar = len(asins) >= 5
    query_kw: dict = {
        "domain": KEEPA_DOMAIN_JP,
        "history": True,
        "stats": 90,
        "buybox": True,
        "progress_bar": show_bar,
        "wait": True,
    }
    if use_live_offers:
        query_kw["offers"] = n_offers
        query_kw["only_live_offers"] = True
    try:
        products = api.query(asins, **query_kw)
    except Exception as e:
        if _retry_split and is_transient_keepa_error(e) and len(asins) > 1:
            mid = len(asins) // 2
            print(
                f"警告: 通信タイムアウト - {len(asins)} 件を {mid} + {len(asins) - mid} 件に分けて再試行...",
                file=sys.stderr,
            )
            time.sleep(2)
            left = fetch_batch(
                api, asins[:mid], n_offers, use_live_offers, _retry_split=True
            )
            right = fetch_batch(
                api, asins[mid:], n_offers, use_live_offers, _retry_split=True
            )
            left.update(right)
            return left
        print(
            f"警告: バッチ取得失敗（{len(asins)} 件）- 価格は空欄のまま続行: {e}",
            file=sys.stderr,
        )
        return {a: blank_price_row(a) for a in asins}

    rows: dict[str, dict] = {}
    for product in products:
        asin = str(product.get("asin", "")).strip().upper()
        if not asin:
            continue
        try:
            rows[asin] = product_to_row(product)
        except Exception as e:
            print(f"警告: ASIN {asin} 解析失敗（空欄）: {e}", file=sys.stderr)
            rows[asin] = blank_price_row(asin)

    for a in asins:
        if a not in rows:
            rows[a] = blank_price_row(a)
    return rows


def main() -> int:
    load_dotenv_file()

    p = argparse.ArgumentParser(description="Keepa: 日本 Amazon の商品価格（円）を一括取得")
    p.add_argument(
        "-i",
        "--input",
        default=os.environ.get("INPUT_FILE", "asins.txt"),
        help="1 行 1 ASIN",
    )
    p.add_argument(
        "-o",
        "--output",
        default=os.environ.get("OUTPUT_FILE", "prices.csv"),
        help="出力 CSV",
    )
    p.add_argument(
        "--limit",
        type=int,
        default=None,
        metavar="N",
        help="先頭 N 件のみ（指定時は .env の ASIN_LIMIT より優先）",
    )
    p.add_argument(
        "--no-resume",
        action="store_true",
        help="既存の出力 CSV を使わず、全 ASIN を Keepa に問い合わせる",
    )
    args = p.parse_args()

    key = os.environ.get("KEEPA_API_KEY", "").strip()
    if not key:
        print(
            ".env に KEEPA_API_KEY を設定してください。"
            f"（{APP_BASE_DIR / '.env'}）",
            file=sys.stderr,
        )
        return 1

    lim = args.limit if args.limit is not None else limit_from_env()
    if lim is not None and lim <= 0:
        lim = None

    n_offers = offers_count_from_env()
    use_live_offers = live_offers_enabled()

    in_path = Path(args.input)
    if not in_path.is_absolute():
        in_path = APP_BASE_DIR / in_path
    if not in_path.is_file():
        print(f"入力が見つかりません: {in_path.resolve()}", file=sys.stderr)
        return 1

    asins = read_asin_file(in_path, lim)

    out = Path(args.output)
    if not out.is_absolute():
        out = APP_BASE_DIR / out
    fields = resolve_csv_columns()

    wanted = frozenset(asins)
    progress_file = progress_path_for(out)
    cache: dict[str, dict] = {}
    fetched: set[str] = set()
    if resume_from_csv_enabled() and not args.no_resume:
        cache, fetched = load_resume_state(out, progress_file, wanted)
    pending = [a for a in asins if a not in fetched]
    if fetched:
        print(
            f"再開: 取得済み {len(fetched)} 件（進捗: {progress_file.name}）"
            f" / 残り Keepa 取得 {len(pending)} 件"
        )
    elif not args.no_resume and out.is_file():
        print("再開: 未取得 ASIN があります（CSV に空行だけの行は再取得します）")

    batch_sz = batch_size_from_env()
    api_timeout = timeout_from_env()
    print("マーケット: amazon.co.jp（日本）- 出力は価格（円）のみ")
    offers_note = (
        f"ライブオファー={n_offers}/ASIN"
        if use_live_offers
        else "カートボックス価格（buybox）+ 履歴フォールバック"
    )
    print(
        f"ASIN {len(asins)} 件 / バッチ={batch_sz} ASIN/回 / "
        f"タイムアウト={api_timeout:.0f}s / {offers_note}"
    )

    all_rows: dict[str, dict] = dict(cache)
    api: keepa.Keepa | None = None
    if pending:
        api = keepa.Keepa(
            key,
            check_key=True,
            logging_level="WARNING",
            timeout=api_timeout,
        )
        print(f"トークン残: {api.tokens_left}")
        if api.tokens_left is not None and api.tokens_left < len(pending):
            print(
                f"警告: トークン {api.tokens_left} は未処理 {len(pending)} 件に対して不足の可能性があります。"
                " Keepa はトークン補充まで待機します（wait=True）。",
                file=sys.stderr,
            )
        n_batches = (len(pending) + batch_sz - 1) // batch_sz
        for bi, i in enumerate(range(0, len(pending), batch_sz), start=1):
            batch = pending[i : i + batch_sz]
            print(f"バッチ {bi}/{n_batches}（{len(batch)} ASIN）...")
            part = fetch_batch(api, batch, n_offers, use_live_offers)
            all_rows.update(part)
            priced_batch: list[str] = []
            for a in batch:
                if a not in all_rows:
                    all_rows[a] = blank_price_row(a)
                if row_has_price(all_rows[a]):
                    fetched.add(a)
                    priced_batch.append(a)
            append_progress_asins(progress_file, priced_batch)
            write_prices_csv_partial(out, asins, all_rows, fields, fetched)
            if api.tokens_left is not None:
                print(
                    f"  保存済み {len(fetched)} / {len(asins)} 件"
                    f" / トークン残: {api.tokens_left}"
                )
    else:
        if not pending and fetched:
            print("Keepa API は呼びません（全 ASIN 取得済み）。")
        elif not pending:
            print("Keepa API は呼びません（取得対象がありません）。")

    for a in asins:
        if a not in all_rows:
            all_rows[a] = blank_price_row(a)

    write_prices_csv_final(out, asins, all_rows, fields)

    if api is not None:
        print(f"完了 → {out.resolve()}  トークン残: {api.tokens_left}")
    else:
        print(f"完了 → {out.resolve()}（API 未使用）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
