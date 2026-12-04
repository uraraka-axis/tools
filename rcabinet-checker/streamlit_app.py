"""
R-Cabinet 管理ツール
- フォルダ画像一覧：R-Cabinetのフォルダ毎に画像を一覧表示
- 画像存在チェック：コミックNoを入力して存在確認
"""

# バージョン（デプロイ確認用）
APP_VERSION = "5.0.0"

import streamlit as st
import requests
import base64
import os
import xml.etree.ElementTree as ET
import pandas as pd
import time
import json
import re
import unicodedata
import difflib
from io import BytesIO
from datetime import datetime, timezone, timedelta

JST = timezone(timedelta(hours=9))

# 重いライブラリは遅延読み込み（起動高速化）
_bs4_module = None
_openpyxl_styles = None
_openpyxl_utils = None
_supabase_module = None
_zipfile_module = None
_random_module = None
_pil_module = None

# Gemini AI（遅延読み込み - 起動高速化のため）
GEMINI_AVAILABLE = None
_genai_module = None


def get_bs4():
    """BeautifulSoupを遅延読み込み"""
    global _bs4_module
    if _bs4_module is None:
        from bs4 import BeautifulSoup
        _bs4_module = BeautifulSoup
    return _bs4_module


def get_openpyxl_styles():
    """openpyxlスタイルを遅延読み込み"""
    global _openpyxl_styles, _openpyxl_utils
    if _openpyxl_styles is None:
        from openpyxl.styles import Font, Border, Side, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
        _openpyxl_styles = {'Font': Font, 'Border': Border, 'Side': Side, 'PatternFill': PatternFill, 'Alignment': Alignment}
        _openpyxl_utils = {'get_column_letter': get_column_letter}
    return _openpyxl_styles, _openpyxl_utils


def get_supabase_module():
    """Supabaseを遅延読み込み"""
    global _supabase_module
    if _supabase_module is None:
        from supabase import create_client
        _supabase_module = create_client
    return _supabase_module


def get_zipfile():
    """zipfileを遅延読み込み"""
    global _zipfile_module
    if _zipfile_module is None:
        import zipfile
        _zipfile_module = zipfile
    return _zipfile_module


def get_random():
    """randomを遅延読み込み"""
    global _random_module
    if _random_module is None:
        import random
        _random_module = random
    return _random_module


def get_pil():
    """PILを遅延読み込み"""
    global _pil_module
    if _pil_module is None:
        from PIL import Image
        _pil_module = Image
    return _pil_module

# ページ設定
st.set_page_config(
    page_title="R-Cabinet 管理ツール",
    page_icon="🖼️",
    layout="wide"
)

# 認証情報（Streamlit Secretsから取得）
APP_PASSWORD = st.secrets.get("password", "")
SERVICE_SECRET = st.secrets.get("RMS_SERVICE_SECRET", "")
LICENSE_KEY = st.secrets.get("RMS_LICENSE_KEY", "")
BASE_URL = "https://api.rms.rakuten.co.jp/es/1.0"

# Supabase接続情報
SUPABASE_URL = st.secrets.get("SUPABASE_URL", "")
SUPABASE_KEY = st.secrets.get("SUPABASE_KEY", "")

# Yahoo!ショッピング接続情報（secrets.toml の [yahoo] セクション）
# access_tokenは1時間で失効するため、refresh_tokenを保存し実行時に都度取得する
_yahoo_secrets = st.secrets.get("yahoo", {})
YAHOO_CLIENT_ID = _yahoo_secrets.get("client_id", "")
YAHOO_CLIENT_SECRET = _yahoo_secrets.get("client_secret", "")
YAHOO_REFRESH_TOKEN = _yahoo_secrets.get("refresh_token", "")
YAHOO_SELLER_ID = _yahoo_secrets.get("seller_id", "hachimitsu-syoten")
YAHOO_TOKEN_URL = "https://auth.login.yahoo.co.jp/yconnect/v2/token"
# 商品画像一括アップロード（メイン=商品コード.jpg / 追加=商品コード_1〜20.jpg）
YAHOO_UPLOAD_URL = "https://circus.shopping.yahooapis.jp/ShoppingWebService/V1/uploadItemImagePack"
YAHOO_PUBLISH_URL = "https://circus.shopping.yahooapis.jp/ShoppingWebService/V1/reservePublish"  # 全反映予約API
YAHOO_IMAGES_PER_HOUR = 10000   # uploadItemImagePack 仕様: 画像アップロード上限 10,000枚/1時間（超過で429/503）
YAHOO_IMAGES_PER_HOUR_SAFE = 9500

# au PAY マーケット Wow! manager 接続情報（secrets.toml の [wowma] セクション）
# 画像のアップロードAPIは存在しない。FTPが投入口で、モール側バッチが取り込むと
# FTP上から消え https://image.wowma.jp/{shopId}/{ファイル名} で公開される。
# API（画像検索/容量/削除）はAPIキーBearer認証＋接続元グローバルIPの事前登録が必要。
# APIキー・FTPパスワードとも有効期限90日（期限10日前に基本メールアドレスへ通知）。
_wowma_secrets = st.secrets.get("wowma", {})
WOWMA_SHOP_ID = _wowma_secrets.get("shop_id", "95395131")
WOWMA_API_KEY = _wowma_secrets.get("api_key", "")
WOWMA_FTP_HOST = _wowma_secrets.get("ftp_host", "img.manager.wowma.jp")
WOWMA_FTP_USER = _wowma_secrets.get("ftp_user", "")
WOWMA_FTP_PASSWORD = _wowma_secrets.get("ftp_password", "")
WOWMA_API_BASE = "https://api.manager.wowma.jp/wmshopapi"
WOWMA_IMAGE_BASE_URL = f"https://image.wowma.jp/{WOWMA_SHOP_ID}"

# Google Sheets（楽天RMS画像フォルダ管理シートへの追記用）。secrets.toml の [google] セクション
# access_token相当は保持せず、refresh_tokenから都度生成（ローカル/Cloud両対応・ブラウザ不要）
_google_secrets = st.secrets.get("google", {})
GOOGLE_CLIENT_ID = _google_secrets.get("client_id", "")
GOOGLE_CLIENT_SECRET = _google_secrets.get("client_secret", "")
GOOGLE_REFRESH_TOKEN = _google_secrets.get("refresh_token", "")
FOLDER_MGMT_SPREADSHEET_ID = _google_secrets.get("spreadsheet_id", "1NJiJA-5e9QSKDXuBopIqH4eQqYCGT_PUl9M8BeXd0gs")
GOOGLE_TOKEN_URI = "https://oauth2.googleapis.com/token"
# 種別 → 管理シートのタブ(gid) と カテゴリ２表記
FOLDER_MGMT_GID = {"set": 1054713835, "tanpin": 1272877390, "yoyaku": 52499463}
FOLDER_MGMT_CAT2 = {"set": "セット", "tanpin": "単品", "yoyaku": "予約"}

# GitHub接続情報
GITHUB_TOKEN = st.secrets.get("GITHUB_TOKEN", "")
GITHUB_REPO = "uraraka-axis/tools"
GITHUB_MISSING_CSV_PATH = "comic-lister/data/missing_comics.csv"
GITHUB_MISSING_TANPIN_PATH = "comic-lister/data/missing_tanpin.csv"  # 単品用
GITHUB_MISSING_YOYAKU_PATH = "comic-lister/data/missing_yoyaku.csv"  # 予約用
GITHUB_IS_LIST_PATH = "comic-lister/data/is_list.csv"

# 画像存在チェック対象フォルダ（種別 → R-Cabinetのフォルダパス prefix）
# folder_path が指定prefixで始まるフォルダをすべて対象とする（サブフォルダ含む）
CHECK_TARGET_FOLDERS = {
    "セット品": "/comic/comic-set",      # セット配下（セット1, セット2 等含む）
    "単品": "/comic/comic-tanpin",        # 単品配下
    "予約": "/comic/comic-yoyaku",        # 予約配下
}

# 楽天アップロード時の振り分け先（種別 → 親パス・サブフォルダ命名 prefix）
# サブフォルダは「<prefix><N>」形式（例: セット1, セット2）。Nが最大かつ FileCount<2000 のフォルダに格納し、
# 2000件に達したら自動で N+1 のフォルダを新規作成する運用。
TYPE_FOLDER_CONFIG = {
    "set":    {"parent_path": "/comic/comic-set",    "subfolder_prefix": "セット"},
    "tanpin": {"parent_path": "/comic/comic-tanpin", "subfolder_prefix": "単品"},
    "yoyaku": {"parent_path": "/comic/comic-yoyaku", "subfolder_prefix": "予約"},
}
RAKUTEN_FOLDER_LIMIT = 2000
# R-Cabinet画像の公開URLベース（{FolderPath(ディレクトリパス)}/{filePath} を連結すると実URLになる）
RCABINET_IMAGE_BASE = "https://image.rakuten.co.jp/haru-uraraka/cabinet"
GITHUB_COMIC_LIST_PATH = "comic-lister/data/comic_list.csv"
GITHUB_FOLDER_HIERARCHY_PATH = "comic-lister/data/folder_hierarchy.xlsx"

# 楽天RMS画像フォルダ管理シート: path prefix → シート名
FOLDER_MANAGEMENT_SHEETS = [
    ("/comic/comic-set",     "コミック・セット"),
    ("/comic/comic-tanpin",  "コミック・単品"),
    ("/comic/comic-yoyaku",  "コミック・予約"),
    ("/dvdblu",              "DVD・ブルーレイ"),
    ("/toy",                 "おもちゃ"),
    ("/calenda",             "カレンダー"),
    ("/st",                  "文房具"),
    ("/bk",                  "本、雑誌"),
    ("/kagu",                "家具"),
]

# Gemini API設定（セルフヒーリング用）
GEMINI_API_KEY = st.secrets.get("GEMINI_API_KEY", "")


def get_gemini_model():
    """Gemini AIモデルを遅延読み込みで取得"""
    global GEMINI_AVAILABLE, _genai_module

    if GEMINI_AVAILABLE is None:
        try:
            import google.generativeai as genai
            _genai_module = genai
            GEMINI_AVAILABLE = True
        except ImportError:
            GEMINI_AVAILABLE = False
            return None

    if not GEMINI_AVAILABLE or not GEMINI_API_KEY:
        return None

    if _genai_module:
        _genai_module.configure(api_key=GEMINI_API_KEY)
        return _genai_module.GenerativeModel('gemini-2.0-flash')

    return None


def upload_to_github(content: str, path: str, message: str) -> dict:
    """GitHubにファイルをアップロード（上書き更新）"""
    if not GITHUB_TOKEN:
        return {"success": False, "error": "GITHUB_TOKEN未設定"}

    headers = {
        "Authorization": f"token {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.v3+json"
    }

    # 既存ファイルのSHAを取得（更新時に必要）
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{path}"
    sha = None

    try:
        response = requests.get(url, headers=headers)
        if response.status_code == 200:
            sha = response.json().get("sha")
    except:
        pass

    # ファイルをアップロード
    data = {
        "message": message,
        "content": base64.b64encode(content.encode('utf-8')).decode('utf-8'),
        "branch": "master"
    }
    if sha:
        data["sha"] = sha

    try:
        response = requests.put(url, headers=headers, json=data)
        if response.status_code in [200, 201]:
            return {"success": True, "url": response.json().get("content", {}).get("html_url", "")}
        else:
            return {"success": False, "error": f"HTTP {response.status_code}: {response.text[:200]}"}
    except Exception as e:
        return {"success": False, "error": str(e)}


def upload_binary_to_github(content: bytes, path: str, message: str) -> dict:
    """バイナリファイルをGitHubにアップロード（上書き更新）"""
    if not GITHUB_TOKEN:
        return {"success": False, "error": "GITHUB_TOKEN未設定"}

    headers = {
        "Authorization": f"token {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.v3+json"
    }

    # 既存ファイルのSHAを取得（更新時に必要）
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{path}"
    sha = None

    try:
        response = requests.get(url, headers=headers)
        if response.status_code == 200:
            sha = response.json().get("sha")
    except:
        pass

    # ファイルをアップロード
    data = {
        "message": message,
        "content": base64.b64encode(content).decode('utf-8'),
        "branch": "master"
    }
    if sha:
        data["sha"] = sha

    try:
        response = requests.put(url, headers=headers, json=data)
        if response.status_code in [200, 201]:
            return {"success": True, "url": response.json().get("content", {}).get("html_url", "")}
        else:
            return {"success": False, "error": f"HTTP {response.status_code}: {response.text[:200]}"}
    except Exception as e:
        return {"success": False, "error": str(e)}


def download_from_github(path: str) -> dict:
    """GitHubからファイルをダウンロード"""
    if not GITHUB_TOKEN:
        return {"success": False, "error": "GITHUB_TOKEN未設定"}

    headers = {
        "Authorization": f"token {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.v3.raw"
    }

    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{path}"

    try:
        response = requests.get(url, headers=headers)
        if response.status_code == 200:
            return {"success": True, "content": response.content, "path": path}
        elif response.status_code == 404:
            return {"success": False, "error": f"ファイルが見つかりません: {path}"}
        else:
            return {"success": False, "error": f"HTTP {response.status_code}"}
    except Exception as e:
        return {"success": False, "error": str(e)}


@st.cache_data(ttl=60, show_spinner=False)
def fetch_github_csv_bytes(path: str, cache_bust: int = 0) -> bytes:
    """GitHubからCSVを取得してbytesで返す（download_buttonで使う安定データ用）。cache_bustで強制再取得可能"""
    result = download_from_github(path)
    if result.get("success"):
        content = result["content"]
        if isinstance(content, bytes):
            return content
        return content.encode('utf-8')
    return b""


def get_github_file_info(path: str) -> dict:
    """GitHubファイルの情報（更新日時など）を取得"""
    if not GITHUB_TOKEN:
        return {}

    headers = {
        "Authorization": f"token {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.v3+json"
    }

    url = f"https://api.github.com/repos/{GITHUB_REPO}/commits?path={path}&per_page=1"

    try:
        response = requests.get(url, headers=headers)
        if response.status_code == 200 and response.json():
            commit = response.json()[0]
            date_str = commit.get("commit", {}).get("committer", {}).get("date", "")
            if date_str:
                # ISO形式をパースして日本時間に変換
                dt_utc = datetime.fromisoformat(date_str.replace("Z", "+00:00"))
                dt_jst = dt_utc.astimezone(JST)
                return {"last_updated": dt_jst.strftime("%Y-%m-%d %H:%M"), "exists": True}
        return {"exists": False}
    except:
        return {"exists": False}


def trigger_github_actions(workflow_file: str) -> dict:
    """GitHub Actionsワークフローを手動実行"""
    if not GITHUB_TOKEN:
        return {"success": False, "error": "GITHUB_TOKEN未設定"}

    headers = {
        "Authorization": f"token {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.v3+json"
    }

    url = f"https://api.github.com/repos/{GITHUB_REPO}/actions/workflows/{workflow_file}/dispatches"

    try:
        response = requests.post(url, headers=headers, json={"ref": "master"})
        if response.status_code == 204:
            return {"success": True, "message": "ワークフローを開始しました"}
        elif response.status_code == 404:
            return {"success": False, "error": "ワークフローが見つかりません"}
        else:
            return {"success": False, "error": f"HTTP {response.status_code}: {response.text[:200]}"}
    except Exception as e:
        return {"success": False, "error": str(e)}


def get_workflow_runs(workflow_file: str, limit: int = 3) -> list:
    """GitHub Actionsワークフローの実行履歴を取得"""
    if not GITHUB_TOKEN:
        return []

    headers = {
        "Authorization": f"token {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.v3+json"
    }

    url = f"https://api.github.com/repos/{GITHUB_REPO}/actions/workflows/{workflow_file}/runs?per_page={limit}"

    try:
        response = requests.get(url, headers=headers)
        if response.status_code == 200:
            runs = response.json().get("workflow_runs", [])
            result = []
            for run in runs:
                created = run.get("created_at", "")
                if created:
                    dt = datetime.fromisoformat(created.replace("Z", "+00:00"))
                    created = dt.astimezone(JST).strftime("%Y-%m-%d %H:%M")
                result.append({
                    "status": run.get("status"),
                    "conclusion": run.get("conclusion"),
                    "created_at": created,
                    "html_url": run.get("html_url")
                })
            return result
        return []
    except:
        return []


@st.cache_resource
def get_supabase_client():
    """Supabaseクライアントを取得（遅延読み込み）"""
    if SUPABASE_URL and SUPABASE_KEY:
        create_client = get_supabase_module()
        return create_client(SUPABASE_URL, SUPABASE_KEY)
    return None


def fetch_all_from_supabase(supabase, table: str, columns: str = "*", filter_col: str = None, filter_val: str = None) -> list:
    """Supabaseから全件取得（ページネーション対応）"""
    all_data = []
    page_size = 1000
    offset = 0

    while True:
        query = supabase.table(table).select(columns).range(offset, offset + page_size - 1)
        if filter_col and filter_val:
            query = query.ilike(filter_col, f"%{filter_val}%")
        response = query.execute()

        if not response.data:
            break

        all_data.extend(response.data)

        if len(response.data) < page_size:
            break

        offset += page_size

    return all_data


def _safe_int(v, default: int = 0) -> int:
    if v is None or v == "":
        return default
    try:
        return int(float(v))
    except (ValueError, TypeError):
        return default


def sync_images_to_db(images: list) -> dict:
    """画像一覧をDBに同期（upsert）。
    複合主キー (folder_name, file_name) の1行 = 1ファイル。
    同名ファイルが別フォルダにあっても別行として保持される。
    """
    supabase = get_supabase_client()
    if not supabase:
        return {"success": False, "error": "Supabase未設定"}

    try:
        # (folder_name, file_name) をキーにレコード化
        records_dict = {}
        for img in images:
            file_name = img.get("FileName", "")
            folder_name = img.get("FolderName", "")
            if not file_name or not folder_name:
                continue
            key = (folder_name, file_name)
            records_dict[key] = {
                "folder_name": folder_name,
                "file_name": file_name,
                "folder_path": img.get("FolderPath", ""),
                "file_url": img.get("FileUrl", ""),
                "file_size": _safe_int(img.get("FileSize")),
                "file_timestamp": img.get("TimeStamp", ""),
            }

        # 既存データ取得（複合キー単位）
        existing_data = fetch_all_from_supabase(
            supabase, "rcabinet_images", "folder_name, file_name, file_timestamp"
        )
        existing_dict = {
            (row["folder_name"], row["file_name"]): row.get("file_timestamp")
            for row in existing_data
        }

        # 差分計算
        new_count = 0
        updated_count = 0
        unchanged_count = 0

        records_to_upsert = []
        for key, record in records_dict.items():
            if key not in existing_dict:
                new_count += 1
                records_to_upsert.append(record)
            elif existing_dict[key] != record["file_timestamp"]:
                updated_count += 1
                records_to_upsert.append(record)
            else:
                unchanged_count += 1

        # 削除検出（DBにあるがAPIにない）
        deleted_keys = set(existing_dict.keys()) - set(records_dict.keys())
        deleted_count = len(deleted_keys)

        # ファイル名重複（複数フォルダに同名ファイル存在）件数
        from collections import Counter
        name_counter = Counter(file_name for _folder, file_name in records_dict.keys())
        duplicate_count = sum(1 for c in name_counter.values() if c > 1)

        # upsert（100件ずつ、複合キー指定）
        for i in range(0, len(records_to_upsert), 100):
            batch = records_to_upsert[i:i + 100]
            supabase.table("rcabinet_images").upsert(
                batch, on_conflict="folder_name,file_name"
            ).execute()

        # 削除実行
        for folder_name, file_name in deleted_keys:
            supabase.table("rcabinet_images").delete()\
                .eq("folder_name", folder_name).eq("file_name", file_name).execute()

        # DB更新したのでキャッシュを無効化（次回の存在チェックで最新を読む）
        try:
            load_images_from_db.clear()
        except Exception:
            pass

        return {
            "success": True,
            "new": new_count,
            "updated": updated_count,
            "duplicate": duplicate_count,
            "unchanged": unchanged_count,
            "deleted": deleted_count,
            "total": len(records_dict),
        }
    except Exception as e:
        return {"success": False, "error": str(e)}


@st.cache_data(ttl=300, show_spinner=False)
def load_images_from_db() -> tuple[list, str]:
    """DBから画像一覧を読み込み（ページネーション対応・5分キャッシュ）。
    1行 = 1(folder, file) なので JSON展開は不要。
    存在チェックは件数に関わらず全件ロードする固定コストが大きいため、
    キャッシュで2回目以降を高速化する（sync_images_to_db成功時にclearで無効化）。
    """
    supabase = get_supabase_client()
    if not supabase:
        return [], "Supabase未設定"

    try:
        # 存在チェックで使うカラムだけ取得してペイロードを削減
        all_data = fetch_all_from_supabase(
            supabase,
            "rcabinet_images",
            "folder_name,folder_path,file_name,file_url,file_size,file_timestamp",
        )
        images = [
            {
                "FolderName": row.get("folder_name", ""),
                "FolderPath": row.get("folder_path", "") or "",
                "FileName": row.get("file_name", ""),
                "FileUrl": row.get("file_url", "") or "",
                "FileSize": row.get("file_size", 0) or 0,
                "TimeStamp": row.get("file_timestamp", "") or "",
            }
            for row in all_data
        ]
        return images, f"{len(images)}件を読み込みました"
    except Exception as e:
        return [], str(e)


def get_db_stats() -> dict:
    """DBの統計情報を取得。
    duplicates は「同名 file_name が複数フォルダに存在するファイル数」。
    """
    supabase = get_supabase_client()
    if not supabase:
        return {}

    try:
        # 全件数（行数 = (folder, file) ペア数）
        total_resp = supabase.table("rcabinet_images").select("*", count="exact").limit(1).execute()
        total = total_resp.count or 0

        # 重複ファイル名カウント: file_name のみ取得して Python で集計
        # （Supabase REST には GROUP BY HAVING が無いため）
        rows = fetch_all_from_supabase(supabase, "rcabinet_images", "file_name")
        from collections import Counter
        counter = Counter(r.get("file_name", "") for r in rows if r.get("file_name"))
        duplicates = sum(1 for c in counter.values() if c > 1)

        return {"total": total, "duplicates": duplicates, "last_updated": None}
    except Exception:
        return {}


def upsert_uploaded_images_to_mirror(uploaded: list) -> dict:
    """アップロード直後にミラーDB（rcabinet_images）へ即時反映する（さきがけ登録）。

    出品コックピットの「画像あり」判定は本ミラーを参照しており、従来は翌日の
    Daily R-Cabinet Syncまで新規アップ分が「なし」と出る時差があった。その解消用。
    file_size / file_timestamp は仮値で入れ、次回の日次同期
    （sync_images_to_db。timestamp差分で必ず上書き対象になる）が正しい値に直す。
    file_url は呼び出し元が構築できる場合は実URLを渡すこと（空のままだと
    ヤフーZIP生成の既存画像取得で対象外＝「画像未取得」になり、次の日次同期
    （月水金 朝8時）まで取得できない）。

    uploaded: [{"folder_name":..., "file_name":..., "folder_path":..., "file_url":...(任意)}, ...]
    失敗しても呼び出し元の処理は止めないこと（戻り値dictで結果を返すのみ）。
    """
    supabase = get_supabase_client()
    if not supabase:
        return {"success": False, "error": "Supabase未設定", "upserted": 0}
    try:
        ts = datetime.now(JST).strftime("%Y-%m-%dT%H:%M:%S+09:00")
        records = []
        seen = set()
        for u in uploaded:
            folder_name = (u.get("folder_name") or "").strip()
            file_name = (u.get("file_name") or "").strip()
            if not folder_name or not file_name or (folder_name, file_name) in seen:
                continue
            seen.add((folder_name, file_name))
            records.append({
                "folder_name": folder_name,
                "file_name": file_name,
                "folder_path": u.get("folder_path", ""),
                "file_url": u.get("file_url", "") or "",
                "file_size": 0,
                "file_timestamp": ts,
            })
        for i in range(0, len(records), 100):
            supabase.table("rcabinet_images").upsert(
                records[i:i + 100], on_conflict="folder_name,file_name"
            ).execute()
        try:
            load_images_from_db.clear()
        except Exception:
            pass
        return {"success": True, "upserted": len(records)}
    except Exception as e:
        return {"success": False, "error": str(e), "upserted": 0}


def load_images_from_db_by_folder(folder_name: str) -> list:
    """DBから特定フォルダの画像を読み込み（ページネーション対応）"""
    supabase = get_supabase_client()
    if not supabase:
        return []

    try:
        all_data = []
        page_size = 1000
        offset = 0
        while True:
            resp = (
                supabase.table("rcabinet_images")
                .select("*")
                .eq("folder_name", folder_name)
                .range(offset, offset + page_size - 1)
                .execute()
            )
            if not resp.data:
                break
            all_data.extend(resp.data)
            if len(resp.data) < page_size:
                break
            offset += page_size

        return [
            {
                "FolderName": row.get("folder_name", ""),
                "FolderPath": row.get("folder_path", "") or "",
                "FileName": row.get("file_name", ""),
                "FileUrl": row.get("file_url", "") or "",
                "FileSize": row.get("file_size", 0) or 0,
                "TimeStamp": row.get("file_timestamp", "") or "",
            }
            for row in all_data
        ]
    except Exception:
        return []


def _compute_folder_filter():
    """FOLDER_MANAGEMENT_SHEETS ベースのフィルタ用セットを返す (prefixes, ancestors)"""
    target_prefixes = [prefix for prefix, _ in FOLDER_MANAGEMENT_SHEETS]
    needed_ancestors = set()
    for prefix in target_prefixes:
        parts = [p for p in prefix.strip('/').split('/') if p]
        for i in range(1, len(parts)):
            needed_ancestors.add('/' + '/'.join(parts[:i]))
    return target_prefixes, needed_ancestors


def is_target_folder_path(folder_path: str) -> bool:
    """対象フォルダ（FOLDER_MANAGEMENT_SHEETS プレフィックス配下 + 親）かを判定"""
    if not folder_path:
        return False
    target_prefixes, needed_ancestors = _compute_folder_filter()
    if folder_path in needed_ancestors:
        return True
    return any(folder_path == p or folder_path.startswith(p + '/') for p in target_prefixes)


def filter_target_folders(folders: list) -> list:
    """フォルダ一覧を対象プレフィックス配下のみにフィルタ"""
    return [f for f in folders if is_target_folder_path(f.get('FolderPath', ''))]


def get_last_sync_at() -> tuple:
    """rcabinet_sync_meta から最終同期日時を取得。(JST文字列, source) or (None, None)"""
    supabase = get_supabase_client()
    if not supabase:
        return None, None
    try:
        result = supabase.table("rcabinet_sync_meta").select("last_sync_at, source").eq("id", 1).execute()
        if result.data:
            row = result.data[0]
            ts_str = row.get("last_sync_at")
            if ts_str:
                dt_utc = datetime.fromisoformat(ts_str.replace("Z", "+00:00"))
                dt_jst = dt_utc.astimezone(JST)
                return dt_jst.strftime("%Y-%m-%d %H:%M"), row.get("source")
    except Exception:
        pass
    return None, None


def update_sync_meta(source: str, total_files: int = 0, is_full_sync: bool = False) -> bool:
    """rcabinet_sync_meta に最終同期日時を書き込む（is_full_sync=True で last_full_sync_at も更新）"""
    supabase = get_supabase_client()
    if not supabase:
        return False
    try:
        now_iso = datetime.now(timezone.utc).isoformat()
        payload = {
            "id": 1,
            "last_sync_at": now_iso,
            "source": source,
            "total_files": total_files,
        }
        if is_full_sync:
            payload["last_full_sync_at"] = now_iso
        supabase.table("rcabinet_sync_meta").upsert(payload, on_conflict="id").execute()
        return True
    except Exception as e:
        st.warning(f"⚠️ update_sync_meta 失敗: {type(e).__name__}: {e}")
        return False


def should_do_full_sync(days: int = 7) -> tuple:
    """前回フル取得から days 日以上経過しているか判定。(force_full: bool, last_full_dt_jst_str: Optional[str])"""
    supabase = get_supabase_client()
    if not supabase:
        return True, None
    try:
        result = supabase.table("rcabinet_sync_meta").select("last_full_sync_at").eq("id", 1).execute()
        if not result.data:
            return True, None
        ts_str = result.data[0].get("last_full_sync_at")
        if not ts_str:
            return True, None
        dt_last_utc = datetime.fromisoformat(ts_str.replace("Z", "+00:00"))
        dt_last_jst_str = dt_last_utc.astimezone(JST).strftime("%Y-%m-%d %H:%M")
        elapsed = datetime.now(timezone.utc) - dt_last_utc
        return (elapsed.days >= days), dt_last_jst_str
    except Exception:
        return True, None


def get_db_files_by_folder_name() -> dict:
    """DBから {folder_name: [file_record_dict]} を構築。
    file_record_dict は API取得物と同じキー(FileName/FileUrl/FileSize/TimeStamp/FolderName)を持つ。
    FolderPath は呼び出し側でフォルダメタから注入する。
    """
    supabase = get_supabase_client()
    if not supabase:
        return {}
    try:
        rows = fetch_all_from_supabase(
            supabase,
            "rcabinet_images",
            "folder_name, file_name, file_url, file_size, file_timestamp",
        )
    except Exception:
        return {}

    result: dict = {}
    for row in rows:
        folder_name = row.get("folder_name") or ""
        if not folder_name:
            continue
        result.setdefault(folder_name, []).append({
            "FileName": row.get("file_name", ""),
            "FileUrl": row.get("file_url", "") or "",
            "FileSize": row.get("file_size", 0) or 0,
            "TimeStamp": row.get("file_timestamp", "") or "",
            "FolderName": folder_name,
        })
    return result


def build_folder_management_xlsx(folders: list, files: list) -> bytes:
    """楽天RMS画像フォルダ管理シート形式のExcelを生成"""
    import openpyxl
    styles, utils = get_openpyxl_styles()
    Font = styles['Font']
    Alignment = styles['Alignment']
    PatternFill = styles['PatternFill']
    get_column_letter = utils['get_column_letter']

    path_to_name = {
        (f.get('FolderPath') or ''): (f.get('FolderName') or '')
        for f in folders if f.get('FolderPath')
    }

    def classify_sheet(folder_path: str):
        if not folder_path:
            return None
        for prefix, sheet in FOLDER_MANAGEMENT_SHEETS:
            if folder_path == prefix or folder_path.startswith(prefix + '/'):
                return sheet
        return None

    def split_path(folder_path: str):
        parts = [p for p in folder_path.strip('/').split('/') if p]
        d1 = '/' + parts[0] if len(parts) >= 1 else None
        d2 = '/' + '/'.join(parts[:2]) if len(parts) >= 2 else None
        d3 = '/' + '/'.join(parts[:3]) if len(parts) >= 3 else None
        return d1, d2, d3

    wb = openpyxl.Workbook()

    # シート1: フォルダ一覧
    ws = wb.active
    ws.title = "フォルダ一覧"
    ws.append(["No.", "フォルダ名", "ディレクトリパス", "フォルダID"])
    for i, f in enumerate(folders, start=1):
        ws.append([i, f.get('FolderName', ''), f.get('FolderPath', ''), f.get('FolderId', '')])

    # カテゴリ別シート（空でも作成）
    sheet_rows = {sheet: [] for _, sheet in FOLDER_MANAGEMENT_SHEETS}
    for f in files:
        sheet_name = classify_sheet(f.get('FolderPath', ''))
        if not sheet_name:
            continue
        d1, d2, d3 = split_path(f.get('FolderPath', ''))
        c1 = path_to_name.get(d1) if d1 else None
        c2 = path_to_name.get(d2) if d2 else None
        c3 = path_to_name.get(d3) if d3 else None
        sheet_rows[sheet_name].append([
            f.get('FileName', ''), c1, c2, c3, d1, d2, d3
        ])

    def natural_key(value):
        """'セット10' > 'セット2' になるよう、数字部分を抽出した自然ソートキー"""
        s = value or ""
        m = re.search(r'(\d+)', s)
        num = int(m.group(1)) if m else 0
        prefix = re.sub(r'\d+', '', s)
        return (prefix, num)

    def sort_key(row):
        # row = [file_name, c1, c2, c3, d1, d2, d3]
        return (natural_key(row[1]), natural_key(row[2]), natural_key(row[3]), row[0] or "")

    for _, sheet_name in FOLDER_MANAGEMENT_SHEETS:
        ws = wb.create_sheet(sheet_name)
        ws.append(["No.", "ファイル名", "カテゴリ１", "カテゴリ２", "カテゴリ３",
                   "ディレクトリ１", "ディレクトリ２", "ディレクトリ３"])
        sorted_rows = sorted(sheet_rows[sheet_name], key=sort_key)
        for i, row in enumerate(sorted_rows, start=1):
            ws.append([i] + row)

    # スタイル（Meiryo UI、ヘッダ太字・塗り、列幅オート）
    header_fill = PatternFill(start_color="FFE7E6E6", end_color="FFE7E6E6", fill_type="solid")
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(name="Meiryo UI", size=10, bold=True)
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = Font(name="Meiryo UI", size=10)
        # 列幅オート
        for col_idx in range(1, ws.max_column + 1):
            max_len = 0
            for cell in ws[get_column_letter(col_idx)]:
                v = cell.value
                if v is None:
                    continue
                length = sum(2 if ord(ch) > 255 else 1 for ch in str(v))
                if length > max_len:
                    max_len = length
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 2, 10), 60)

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def check_password():
    """パスワード認証"""
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False

    if st.session_state.authenticated:
        return True

    password_input = st.text_input("パスワードを入力してください", type="password")

    if password_input:
        if password_input == APP_PASSWORD:
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("パスワードが正しくありません")

    return False


# パスワード認証
if not check_password():
    st.stop()


def get_auth_header():
    """ESA認証ヘッダーを生成"""
    credentials = f"{SERVICE_SECRET}:{LICENSE_KEY}"
    encoded = base64.b64encode(credentials.encode()).decode()
    return {"Authorization": f"ESA {encoded}"}


def safe_int(value, default=0):
    """安全にintに変換"""
    try:
        return int(value) if value else default
    except (ValueError, TypeError):
        return default


def style_excel(ws, num_columns=4, url_column=None):
    """Excelワークシートにスタイルを適用"""
    styles, utils = get_openpyxl_styles()
    Font = styles['Font']
    Border = styles['Border']
    Side = styles['Side']
    PatternFill = styles['PatternFill']
    Alignment = styles['Alignment']
    get_column_letter = utils['get_column_letter']

    # フォント設定
    meiryo_font = Font(name='Meiryo UI')
    header_font = Font(name='Meiryo UI', bold=True, color='FFFFFF')
    # 罫線設定
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    # ヘッダー背景色（濃い青）
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')

    # 全セルにフォントと罫線を適用
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=num_columns):
        for cell in row:
            cell.font = meiryo_font
            cell.border = thin_border

    # ヘッダー行のスタイル（1行目）
    for cell in ws[1]:
        if cell.column <= num_columns:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')

    # 列幅を自動調整
    for col_idx in range(1, num_columns + 1):
        max_length = 0
        column_letter = get_column_letter(col_idx)
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=col_idx, max_col=col_idx):
            for cell in row:
                if cell.value:
                    cell_length = len(str(cell.value))
                    if cell_length > max_length:
                        max_length = cell_length
        # URL列は固定幅、それ以外は自動調整
        if url_column and col_idx == url_column:
            ws.column_dimensions[column_letter].width = 70
        else:
            ws.column_dimensions[column_letter].width = min(max_length * 1.5 + 2, 40)


def merge_csv_data(is_df, cl_df):
    """IS検索とCL検索の結果をマージ"""
    # comic_list.csvから辞書を作成（N列=CNO, S列=出版社, Y列=シリーズ）
    cl_dict = {}
    for i in range(1, len(cl_df)):
        try:
            cno = str(cl_df.iloc[i, 13]).strip() if len(cl_df.columns) > 13 else ''  # N列
            publisher = str(cl_df.iloc[i, 18]).strip() if len(cl_df.columns) > 18 else ''  # S列
            series = str(cl_df.iloc[i, 24]).strip() if len(cl_df.columns) > 24 else ''  # Y列

            if cno and cno != 'nan':
                cl_dict[cno] = {
                    'publisher': publisher if publisher != 'nan' else '',
                    'series': series if series != 'nan' else ''
                }
        except Exception:
            continue

    # is_list.csvの出版社とシリーズを置換
    for i in range(1, len(is_df)):
        try:
            cno = str(is_df.iloc[i, 6]).strip() if len(is_df.columns) > 6 else ''  # G列（コミックNo）
            if cno in cl_dict:
                if cl_dict[cno]['publisher'] and len(is_df.columns) > 11:
                    is_df.iloc[i, 11] = cl_dict[cno]['publisher']  # L列
                if cl_dict[cno]['series'] and len(is_df.columns) > 13:
                    is_df.iloc[i, 13] = cl_dict[cno]['series']  # N列
        except Exception:
            continue

    return is_df


def normalize_jan_code(value):
    """JANコードを正規化（数値の.0除去、nan除去）"""
    if pd.isna(value):
        return ''
    jan_str = str(value).strip()
    # '.0' を除去（pandasで数値として読み込まれた場合）
    if jan_str.endswith('.0'):
        jan_str = jan_str[:-2]
    # 'nan' は空文字に
    if jan_str.lower() == 'nan':
        return ''
    return jan_str


def normalize_input_jan(value) -> str:
    """予約のJAN指定（出品シートC列／テキスト入力）を13桁JANに正規化。不正なら ''。

    - 数値読み込みの '.0'、ハイフン・空白を除去
    - ISBN-10（末尾X可）は978付きの13桁に変換
    - 13桁は 978/979 始まりのみ受け付ける（コミックNo等の取り違え防止）
    """
    s = normalize_jan_code(value)
    s = re.sub(r'[\s\-ー－]', '', s).upper()
    if re.fullmatch(r'\d{9}[\dX]', s):
        core = '978' + s[:9]
        total = sum(int(c) * (1 if i % 2 == 0 else 3) for i, c in enumerate(core))
        return core + str((10 - total % 10) % 10)
    if re.fullmatch(r'97[89]\d{10}', s):
        return s
    return ''


def parse_yoyaku_text_lines(raw: str):
    """テキスト入力の予約欄を解析。1行 = 「コミックNo,JAN」（区切りはカンマ/タブ/空白）。

    戻り値: (comic_nos[順序保持・重複除去], {comic_no: jan}, [JANが読めなかった行の説明])
    JAN省略の行はコミックNoだけ採用し、JAN未指定として扱う。
    """
    comic_nos, jan_map, problems = [], {}, []
    for line in (raw or '').split('\n'):
        line = line.strip()
        if not line:
            continue
        parts = [p for p in re.split(r'[,\t\s、，]+', line) if p]
        cno = parts[0].replace('.0', '')
        if cno not in comic_nos:
            comic_nos.append(cno)
        if len(parts) >= 2:
            jan = normalize_input_jan(parts[1])
            if jan:
                jan_map[cno] = jan
            else:
                problems.append(f"{cno}（JAN「{parts[1]}」が読めません）")
    return comic_nos, jan_map, problems


def _render_yoyaku_jan_status(yoyaku_comics: list, jan_map: dict, problems: list):
    """Step①: 予約のJAN指定状況を表示（指定あり件数・未指定・読めない値）"""
    if not yoyaku_comics:
        return
    no_jan = [c for c in yoyaku_comics if c not in jan_map]
    st.caption(f"予約のJAN指定: {len(yoyaku_comics) - len(no_jan)}件 指定あり ／ {len(no_jan)}件 未指定")
    if problems:
        st.warning("予約のJANが読めない行があります（未指定扱い）: " + ", ".join(problems))
    if no_jan:
        st.warning(
            "JAN未指定の予約は、従来どおり最新巻の表紙を取得します: "
            + ", ".join(no_jan[:30]) + (f" ほか{len(no_jan) - 30}件" if len(no_jan) > 30 else "")
        )
    if jan_map:
        with st.expander("予約のJAN指定を確認"):
            st.dataframe(
                pd.DataFrame([{'コミックNo': c, 'JAN': jan_map[c]} for c in yoyaku_comics if c in jan_map]),
                use_container_width=True, hide_index=True,
            )


def extract_first_volumes(merged_df):
    """1巻のみを抽出して整形"""
    first_vol_dict = {}
    latest_vol_dict = {}
    comic_info_dict = {}  # comic_noごとの情報を保持

    # パス1: 全行を処理して first_vol_dict と latest_vol_dict を構築
    for i in range(1, len(merged_df)):
        try:
            comic_no = normalize_jan_code(merged_df.iloc[i, 6]) if len(merged_df.columns) > 6 else ''  # G列
            if not comic_no:
                continue

            # JAN情報（正規化）
            jan_code = normalize_jan_code(merged_df.iloc[i, 5]) if len(merged_df.columns) > 5 else ''  # F列
            if jan_code:
                latest_vol_dict[comic_no] = jan_code

            # 1巻チェック（J列）
            volume = str(merged_df.iloc[i, 9]).strip() if len(merged_df.columns) > 9 else ''
            if volume == '1' or volume == '1.0':
                if comic_no not in first_vol_dict and jan_code:
                    first_vol_dict[comic_no] = jan_code

            # comic_noの最初の出現行の情報を保持
            if comic_no not in comic_info_dict:
                comic_info_dict[comic_no] = {
                    'kaikatsu_narabi': str(merged_df.iloc[i, 3]).strip() if len(merged_df.columns) > 3 else '',
                    'first_isbn': str(merged_df.iloc[i, 4]).strip() if len(merged_df.columns) > 4 else '',
                    'comic_no': comic_no,
                    'genre': str(merged_df.iloc[i, 7]).strip() if len(merged_df.columns) > 7 else '',
                    'title': str(merged_df.iloc[i, 8]).strip() if len(merged_df.columns) > 8 else '',
                    'publisher': str(merged_df.iloc[i, 11]).strip() if len(merged_df.columns) > 11 else '',
                    'author': str(merged_df.iloc[i, 12]).strip() if len(merged_df.columns) > 12 else '',
                    'series': str(merged_df.iloc[i, 13]).strip() if len(merged_df.columns) > 13 else '',
                }
        except Exception:
            continue

    # パス2: result_dataを構築（全行処理後にfirst_janを設定）
    result_data = []
    for comic_no, info in comic_info_dict.items():
        # 1巻のJAN > 最新巻のJAN > 空 の優先順位
        first_jan = first_vol_dict.get(comic_no, latest_vol_dict.get(comic_no, ''))
        info['first_jan'] = first_jan
        result_data.append(info)

    # 快活並びでソート
    result_data.sort(key=lambda x: int(float(x['kaikatsu_narabi'])) if x['kaikatsu_narabi'] and x['kaikatsu_narabi'] != 'nan' else 999999)
    return result_data


def add_folder_hierarchy_info(result_data, hierarchy_df):
    """フォルダ階層情報を付与"""
    hierarchy_list = []
    for i in range(1, len(hierarchy_df)):
        try:
            row = hierarchy_df.iloc[i]
            hierarchy_list.append({
                'genre': str(row[0]).strip() if pd.notna(row[0]) else '',
                'publisher': str(row[1]).strip() if pd.notna(row[1]) else '',
                'series': str(row[2]).strip() if len(row) > 2 and pd.notna(row[2]) else '',
                'main_folder': str(row[3]).strip() if len(row) > 3 and pd.notna(row[3]) else '',
                'sub_folder': str(row[4]).strip() if len(row) > 4 and pd.notna(row[4]) else ''
            })
        except Exception:
            continue

    for data in result_data:
        matched = False
        for h in hierarchy_list:
            if data['genre'] == h['genre'] and data['publisher'] == h['publisher']:
                if data['series'] and h['series']:
                    if data['series'] == h['series']:
                        data['main_folder'] = h['main_folder']
                        data['sub_folder'] = h['sub_folder']
                        matched = True
                        break
                elif not h['series']:
                    data['main_folder'] = h['main_folder']
                    data['sub_folder'] = h['sub_folder']
                    matched = True
                    break
        if not matched:
            data['main_folder'] = ''
            data['sub_folder'] = ''

    return result_data


# 装飾記号・空白（正規化で除去する文字。全角スペース含む）
_TITLE_NORMALIZE_STRIP_CHARS = '　 \t\n。、・：:！!？?~〜ー－-()（）[]【】「」『』"\'　巻'


def normalize_title_for_match(s):
    """タイトル照合用の正規化文字列を作る

    NFKC正規化→小文字化→空白・記号（。、・：:！!？?~〜-ー()（）[]【】巻など装飾）を除去する。
    「センセ。」のような短いタイトルでも記号除去後に空文字にならない限りは機能する。
    """
    if not s:
        return ''
    normalized = unicodedata.normalize('NFKC', str(s)).lower()
    for ch in _TITLE_NORMALIZE_STRIP_CHARS:
        normalized = normalized.replace(ch, '')
    return normalized.strip()


def title_matches(expected_titles: list, candidate_title: str) -> bool:
    """expected_titlesのいずれかがcandidate_titleと同一作品とみなせるか判定する

    正規化後に部分一致（どちらかがどちらかを含む）、または
    difflib.SequenceMatcher の ratio が 0.65 以上ならTrue。
    expected_titles・candidate_titleが正規化後に空文字になる場合はFalse
    （＝照合不能。呼び出し側で「未検証」扱いにするかは別途判断すること）。
    """
    candidate_norm = normalize_title_for_match(candidate_title)
    if not candidate_norm:
        return False

    for expected in (expected_titles or []):
        expected_norm = normalize_title_for_match(expected)
        if not expected_norm:
            continue
        if expected_norm in candidate_norm or candidate_norm in expected_norm:
            return True
        ratio = difflib.SequenceMatcher(None, expected_norm, candidate_norm).ratio()
        if ratio >= 0.65:
            return True
    return False


def extract_volume_from_title(title: str):
    """商品タイトルから巻数を抽出する（単品の巻数照合用）。読み取れなければNone

    対応パターン: 「(5)」「（００５）」「第5巻」「5巻」「Vol.5」「タイトル 5」など。
    「ワイルド7」のようにシリーズ名自体に数字が付く場合は誤抽出しないよう、
    数字の前後が区切り（括弧・空白・巻）である場合のみ抽出する。
    """
    if not title:
        return None
    t = unicodedata.normalize('NFKC', str(title))
    # 括弧内の数字は巻数表記の可能性が最も高い（末尾側を優先: 「ワイルド7(ヒットC)(5)」対策）
    m = re.findall(r'[(（]\s*(\d{1,3})\s*[)）]', t)
    if m:
        return int(m[-1])
    m = re.search(r'第\s*(\d{1,3})\s*巻', t)
    if m:
        return int(m.group(1))
    m = re.search(r'(\d{1,3})\s*巻', t)
    if m:
        return int(m.group(1))
    m = re.search(r'[Vv]ol\.?\s*(\d{1,3})', t)
    if m:
        return int(m.group(1))
    # 空白で区切られた独立数字（「ふしぎ遊戯 11」「ワイルド7 5 (ヒットコミックス)」の後者）
    m = re.findall(r'(?:^|[\s　])(\d{1,3})(?:[\s　]|$)', t)
    if m:
        return int(m[-1])
    return None


def candidate_volume_ok(expected_volume, candidate_title: str) -> bool:
    """単品の巻数照合: 候補タイトルの巻数が期待巻と矛盾しないか判定する

    - expected_volume が None（セット・予約など巻指定なし）→ 常にTrue
    - 候補タイトルから巻数が読み取れない → True（緩め設計: 取得成功率を維持）
    - 読み取れた巻数が期待巻と不一致 → False（別巻の誤採用を防止）
    """
    if expected_volume is None:
        return True
    vol = extract_volume_from_title(candidate_title)
    if vol is None:
        return True
    return vol == int(expected_volume)


def get_bookoff_image(jan_code, session, expected_titles: list = None, expected_volume=None):
    """ブックオフから画像URL取得（商品タイトルとの照合付き・429リトライ付き）

    戻り値: (image_url, matched_title) のタプル、見つからなければ None。
    expected_titlesが空/Noneの場合は照合をスキップして最初の候補をそのまま採用する
    （呼び出し側でexpected_titlesの有無によりスキップ判断すること）。
    expected_volume指定時（単品）は候補タイトルの巻数も照合する。

    レート制限対策: リクエスト前に短いsleep、429応答時は数秒待って1回だけリトライ。
    （429で即Noneを返すと信頼性の低いAmazonフォールバックに流れて誤画像リスクが上がるため）
    """
    url = f"https://shopping.bookoff.co.jp/search/keyword/{jan_code}"
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}

    NO_IMAGE_PATTERNS = ['item_ll', 'no_image', 'noimage', 'no-image', 'dummy', 'blank', 'spacer', 'placeholder']
    BeautifulSoup = get_bs4()
    random = get_random()

    for attempt in range(2):  # 初回 + 429時リトライ1回
        try:
            time.sleep(random.uniform(0.4, 0.8))  # 連続アクセスによる429予防
            response = session.get(url, headers=headers, timeout=10)
            if response.status_code == 429:
                if attempt == 0:
                    time.sleep(random.uniform(3.0, 6.0))
                    continue
                return None
            response.raise_for_status()

            soup = BeautifulSoup(response.content, 'html.parser')
            items = soup.select('.productItem')

            candidates = []
            for item in items:
                img_tag = item.select_one('.productItem__image img, .js-gridImg')
                if not img_tag or not img_tag.get('src'):
                    continue
                image_url = img_tag['src']
                if any(no_img in image_url.lower() for no_img in NO_IMAGE_PATTERNS):
                    continue
                title_tag = item.select_one('.productItem__title')
                title_text = title_tag.get_text(strip=True) if title_tag else ''
                candidates.append((image_url, title_text))

            if not candidates:
                return None

            if not expected_titles:
                # expected_titlesが無い＝照合不能。無検証採用は事故の元なのでNoneを返す
                # （呼び出し側は expected_titles が空の場合そもそもこの関数を呼ばない設計）
                return None

            for image_url, title_text in candidates:
                if not title_text:
                    continue  # タイトル取得できない構造 → このアイテムは未検証扱いでスキップ
                if not title_matches(expected_titles, title_text):
                    continue
                if not candidate_volume_ok(expected_volume, title_text):
                    continue  # 単品: 別巻の候補は不採用
                return (image_url, title_text)

            return None
        except Exception:
            return None

    return None


# Amazon用 User-Agent プール（ローテーションでBot判定回避）
AMAZON_USER_AGENTS = [
    'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36 Edg/122.0.0.0',
    'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36',
    'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.2 Safari/605.1.15',
    'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:121.0) Gecko/20100101 Firefox/121.0',
]

AMAZON_BOT_MARKERS = [
    'api-services-support@amazon.com',
    'to discuss automated access to amazon',
    "sorry, we just need to make sure you're not a robot",
    'type the characters you see in this image',
    'enter the characters you see below',
    '/errors/validatecaptcha',
    'captcha',
]


def _amazon_headers(referer='https://www.amazon.co.jp/'):
    """Amazon用のブラウザ風ヘッダを生成（User-Agentはランダム選択）"""
    random = get_random()
    headers = {
        'User-Agent': random.choice(AMAZON_USER_AGENTS),
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8',
        'Accept-Language': 'ja,en-US;q=0.9,en;q=0.8',
        'Accept-Encoding': 'gzip, deflate, br',
        'Upgrade-Insecure-Requests': '1',
        'Sec-Fetch-Dest': 'document',
        'Sec-Fetch-Mode': 'navigate',
        'Sec-Fetch-User': '?1',
    }
    if referer:
        headers['Referer'] = referer
        headers['Sec-Fetch-Site'] = 'same-origin'
    else:
        headers['Sec-Fetch-Site'] = 'none'
    return headers


def _is_amazon_bot_page(response):
    """AmazonのBot検出ページ（CAPTCHA等）かどうか判定"""
    if response is None:
        return False
    if response.status_code in (503, 429):
        return True
    try:
        text_lower = (response.text or '')[:8000].lower()
    except Exception:
        return False
    return any(marker in text_lower for marker in AMAZON_BOT_MARKERS)


def _warmup_amazon_session(session):
    """初回アクセス時にAmazonトップページを訪問してCookieを獲得"""
    if getattr(session, '_amazon_warmed_up', False):
        return
    try:
        session.get(
            'https://www.amazon.co.jp/',
            headers=_amazon_headers(referer=None),
            timeout=15,
        )
    except Exception:
        pass
    session._amazon_warmed_up = True


# Amazon「0件」検出用マーカー（スポンサー枠のみのフォールバックページを誤採用しないため）
# 注意: Amazonは文言を変える（2026年に「一致する結果は〜」→「一致する結果が〜」に変更され
# 検出が無効化されていた実績あり）。は/が両対応＋結果/商品の揺れも網羅する。
AMAZON_NO_RESULTS_MARKERS = [
    '一致する結果はありません',
    '一致する結果がありません',
    '一致する商品はありません',
    '一致する商品がありません',
    '該当する商品が見つかりませんでした',
    'did not match any products',
    'no results for',
]

# Amazonのスポンサー枠（広告）を検出するためのセレクタ・キーワード
AMAZON_SPONSORED_SELECTORS = [
    '.puis-sponsored-label-text',
    '[data-component-type="sp-sponsored-result"]',
    '.s-sponsored-label-info-icon',
]


def _amazon_result_is_sponsored(result_div) -> bool:
    """検索結果1件がスポンサー（広告）枠かどうか判定"""
    for selector in AMAZON_SPONSORED_SELECTORS:
        if result_div.select_one(selector):
            return True
    if 'スポンサー' in result_div.get_text():
        return True
    return False


def get_amazon_image(jan_code, session, expected_titles: list = None, expected_volume=None):
    """Amazonから画像URL取得（UAローテーション・Cookieウォームアップ・CAPTCHA検出・1回リトライ）

    - 検索結果を data-component-type="s-search-result" 単位でパースし、
      スポンサー（広告）枠は除外、商品タイトルで expected_titles と照合する
    - 「一致する結果はありません」等の0件ページは即Noneを返す
      （＝0件ページのスポンサー広告を誤採用しない。過去の誤画像事故の原因）
    - 無検証で任意のAmazon画像URLを拾う正規表現フォールバックは廃止
    - expected_volume指定時（単品）は候補タイトルの巻数も照合する

    戻り値: (image_url, matched_title) のタプル、見つからなければ None。
    """
    search_url = f"https://www.amazon.co.jp/s?k={jan_code}&i=stripbooks"
    random = get_random()

    _warmup_amazon_session(session)

    BeautifulSoup = get_bs4()

    for attempt in range(2):  # 初回 + リトライ1回
        try:
            response = session.get(search_url, headers=_amazon_headers(), timeout=15)

            # Bot判定ページ検出 → リトライ or 諦め
            if _is_amazon_bot_page(response):
                if attempt == 0:
                    time.sleep(random.uniform(4.0, 7.0))
                    continue
                return None

            if response.status_code != 200:
                return None

            soup = BeautifulSoup(response.content, 'html.parser')

            # 0件ページ検出（スポンサー枠しか無いページを誤採用しないため最優先でチェック）
            page_text = soup.get_text()
            if any(marker in page_text for marker in AMAZON_NO_RESULTS_MARKERS):
                return None

            results = soup.select('div[data-component-type="s-search-result"]')
            if not results:
                return None

            candidates = []
            for result_div in results:
                if not result_div.get('data-asin'):
                    continue
                if _amazon_result_is_sponsored(result_div):
                    continue  # スポンサー（広告）枠は候補にしない

                title_el = result_div.select_one('h2 a span') or result_div.select_one('h2 span')
                title_text = title_el.get_text(strip=True) if title_el else ''

                img_tag = result_div.select_one('img.s-image')
                src = img_tag.get('src') if img_tag else None
                if not src:
                    continue
                if 'no-img' in src.lower() or 'no_image' in src.lower():
                    continue

                if '_AC_' in src:
                    src = src.split('._AC_')[0] + '._SY466_.jpg'
                elif '_SX' in src or '_SY' in src:
                    src = re.sub(r'\._S[XY]\d+_', '._SY466_', src)

                candidates.append((src, title_text))

            if not candidates:
                return None

            if not expected_titles:
                # expected_titlesが無い＝照合不能。無検証採用は事故の元なのでNoneを返す
                return None

            for image_url, title_text in candidates:
                if not title_text:
                    continue
                if not title_matches(expected_titles, title_text):
                    continue
                if not candidate_volume_ok(expected_volume, title_text):
                    continue  # 単品: 別巻の候補は不採用
                return (image_url, title_text)

            return None
        except Exception:
            if attempt == 0:
                time.sleep(random.uniform(2.0, 4.0))
                continue
            return None

    return None


def get_rakuten_image(jan_code, session, expected_titles: list = None, expected_volume=None):
    """楽天ブックスから画像URL取得（商品タイトルとの照合付き）

    isbn= パラメータ検索だが、実際にヒットしない場合はISBN無視の一般書籍一覧が
    返ってくることを確認済み（＝無検証採用だと全く関係ない本の画像を拾う事故になりうる）。
    そのため「結果が1件であること」＋タイトル照合を必須とする。
    （複数件＝フォールバック一覧。シリーズ名照合だけだと同シリーズ別巻を誤採用するため件数で弾く）

    戻り値: (image_url, matched_title) のタプル、見つからなければ None。
    """
    search_url = f"https://books.rakuten.co.jp/search?g=001&isbn={jan_code}"
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
    }
    BeautifulSoup = get_bs4()

    try:
        response = session.get(search_url, headers=headers, timeout=10)
        response.raise_for_status()

        soup = BeautifulSoup(response.content, 'html.parser')

        items = soup.select('.rbcomp__item-list__item')
        candidates = []
        for item in items:
            img_tag = item.select_one('.rbcomp__item-list__item__image img, .item-image img, img[src*="thumbnail.image.rakuten"], img[src*="r10s.jp"]')
            if not img_tag:
                continue
            src = img_tag.get('src') or img_tag.get('data-src')
            if not src or 'noimage' in src.lower():
                continue

            # 大きいサイズに変換（新形式: tshop.r10s.jp/...?downsize=130:* / 旧形式: _ex=64x64）
            if 'downsize=' in src:
                src = re.sub(r'downsize=\d+:\*', 'downsize=600:*', src)
            else:
                src = src.replace('_ex=64x64', '_ex=200x200').replace('_ex=100x100', '_ex=200x200')

            title_tag = item.select_one('.rbcomp__item-list__item__title')
            title_text = title_tag.get_text(strip=True) if title_tag else ''
            candidates.append((src, title_text))

        if not candidates:
            return None

        # ISBN完全一致でヒットした場合、検索結果は1件のはず。
        # 複数件＝ISBN無視のフォールバック一覧（同シリーズ別巻の画像を誤採用する事故になる）
        if len(candidates) != 1:
            return None

        if not expected_titles:
            # expected_titlesが無い＝照合不能。無検証採用は事故の元なのでNoneを返す
            return None

        image_url, title_text = candidates[0]
        if title_text and title_matches(expected_titles, title_text) \
                and candidate_volume_ok(expected_volume, title_text):
            return (image_url, title_text)

        return None
    except Exception:
        return None


def get_openbd_info(jan_code, session) -> dict:
    """openBD APIから書誌情報（タイトル・表紙URL）を取得（ISBN完全一致）

    https://api.openbd.jp/v1/get?isbn={jan} をGETし、
    summary.title / summary.cover を返す。ISBN未登録・エラー時は空dict。
    """
    try:
        url = f"https://api.openbd.jp/v1/get?isbn={jan_code}"
        response = session.get(url, timeout=10)
        response.raise_for_status()
        data = response.json()

        if not data or not data[0]:
            return {}

        summary = data[0].get('summary') or {}
        return {
            'title': summary.get('title') or '',
            'cover': summary.get('cover') or '',
        }
    except Exception:
        return {}


def get_ndl_thumbnail(jan_code, session):
    """国立国会図書館サーチのサムネイルAPIから表紙画像URLを取得（ISBN完全一致）

    https://ndlsearch.ndl.go.jp/thumbnail/{jan}.jpg にGETし、
    status 200 かつ Content-Type が image かつ サイズ>5KB ならそのURLを返す。
    （Refererヘッダが無いと403を返すため付与すること）
    """
    url = f"https://ndlsearch.ndl.go.jp/thumbnail/{jan_code}.jpg"
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Referer': 'https://ndlsearch.ndl.go.jp/',
    }
    try:
        response = session.get(url, headers=headers, timeout=10)
        if response.status_code != 200:
            return None
        content_type = response.headers.get('Content-Type', '')
        if 'image' not in content_type.lower():
            return None
        if len(response.content) <= 5000:
            return None
        return url
    except Exception:
        return None


def get_image_with_gemini_ai(jan_code, session, source_name="amazon", expected_titles: list = None, expected_volume=None):
    """Gemini AIを使って画像URLと商品タイトルを抽出（セルフヒーリング機能）

    プロンプトで表紙画像URLと商品タイトルの両方をJSONで返させ、
    expected_titlesとtitle_matchesで照合してから採用する（スポンサー・別商品の誤採用防止）。

    戻り値: (image_url, matched_title) のタプル、見つからなければ None。
    """
    # Geminiモデルを遅延読み込み
    model = get_gemini_model()
    if not model:
        return None

    # ソース別のURL設定
    if source_name == "amazon":
        search_url = f"https://www.amazon.co.jp/s?k={jan_code}&i=stripbooks"
    elif source_name == "rakuten":
        search_url = f"https://books.rakuten.co.jp/search?g=001&isbn={jan_code}"
    elif source_name == "bookoff":
        search_url = f"https://shopping.bookoff.co.jp/search/keyword/{jan_code}"
    else:
        return None

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    }
    BeautifulSoup = get_bs4()

    try:
        response = session.get(search_url, headers=headers, timeout=15)
        if response.status_code != 200:
            return None

        # HTMLの重要部分だけを抽出（トークン節約）
        soup = BeautifulSoup(response.content, 'html.parser')

        # スクリプトとスタイルを削除
        for tag in soup(['script', 'style', 'noscript', 'header', 'footer', 'nav']):
            tag.decompose()

        # 商品画像が含まれそうな部分を抽出
        main_content = soup.find('main') or soup.find('div', {'id': 'search'}) or soup.find('body')
        if main_content:
            html_snippet = str(main_content)[:8000]  # 最大8000文字に制限
        else:
            html_snippet = str(soup)[:8000]

        expected_title_str = '／'.join([t for t in (expected_titles or []) if t]) or '不明'

        prompt = f"""以下のHTMLから、JANコード「{jan_code}」・想定タイトル「{expected_title_str}」の本の
表紙画像URLと、その商品のタイトルを抽出してください。

条件:
- 必ずJSON形式 {{"url": "...", "title": "..."}} で返してください（説明不要、JSON以外の文字列は出力しない）
- スポンサー・広告枠や、想定タイトルと明らかに異なる別商品の画像は除外してください
- NO IMAGE、noimage、placeholder等のダミー画像は除外
- urlは https://で始まる完全なURLにしてください
- 確信が持てない・見つからない場合は {{"url": "NOT_FOUND", "title": ""}} と返してください

HTML:
{html_snippet}"""

        response = model.generate_content(prompt)
        result_text = response.text.strip()

        # コードブロック記法（```json ... ```）が付く場合を除去
        result_text = re.sub(r'^```(?:json)?\s*|\s*```$', '', result_text.strip())

        try:
            parsed = json.loads(result_text)
        except Exception:
            return None

        result_url = (parsed.get('url') or '').strip()
        result_title = (parsed.get('title') or '').strip()

        if not result_url or result_url == "NOT_FOUND" or not result_url.startswith("http"):
            return None

        # NO IMAGE系を最終チェック
        no_image_patterns = ['no_image', 'noimage', 'no-image', 'dummy', 'blank', 'spacer', 'placeholder']
        if any(p in result_url.lower() for p in no_image_patterns):
            return None

        # タイトル照合（expected_titlesが無ければ照合不能＝不採用）
        if not expected_titles:
            return None
        if not title_matches(expected_titles, result_title):
            return None
        if not candidate_volume_ok(expected_volume, result_title):
            return None  # 単品: 別巻の候補は不採用

        return (result_url, result_title)

    except Exception as e:
        # エラーログ（デバッグ用）
        print(f"Gemini AI error: {e}")
        return None


def is_placeholder_cover_image(image_data: bytes) -> bool:
    """Amazonの「COVER COMING SOON」プレースホルダー画像かどうかを内容から判定する

    Amazonのカバー未登録出品は、紺色（RGB≒40,56,104）一色＋下部白帯の
    標準テンプレート画像を返す。URLは通常の画像URLなのでURLパターンでは
    検出できない（2026年4月にワイルド7 5・6巻で実際に誤アップロードされた事故の原因）。

    判定条件（実画像34枚との比較で校正済み）:
      1. 50x50縮小＋16階調量子化での最頻色が「暗い紺色」（R<80, G<90, 70<=B<=150,
         B-R>=40, B-G>=30）かつ占有率35%以上
      2. 上部70%が暗く（平均輝度<100）、下部が明るい（下部-上部>=40）＝白帯構造
    両方を満たす場合のみプレースホルダーと判定（誤検出防止のためAND条件）。
    """
    try:
        Image = get_pil()
        img = Image.open(BytesIO(image_data)).convert('RGB')
        small = img.resize((50, 50))
        pixels = list(small.getdata())

        # 条件1: 最頻色が暗い紺色で占有率35%以上
        from collections import Counter
        quantized = [(r // 16, g // 16, b // 16) for r, g, b in pixels]
        (qr, qg, qb), count = Counter(quantized).most_common(1)[0]
        share = count / len(quantized)
        r, g, b = qr * 16 + 8, qg * 16 + 8, qb * 16 + 8
        is_navy_dominant = (
            share >= 0.35
            and r < 80 and g < 90 and 70 <= b <= 150
            and (b - r) >= 40 and (b - g) >= 30
        )
        if not is_navy_dominant:
            return False

        # 条件2: 上部暗＋下部白帯の構造
        gray = small.convert('L')
        gp = list(gray.getdata())
        top_mean = sum(gp[:50 * 35]) / (50 * 35)          # 上部70%
        bottom_mean = sum(gp[50 * 40:]) / (50 * 10)       # 下部20%
        return top_mean < 100 and (bottom_mean - top_mean) >= 40
    except Exception:
        return False  # 判定不能時は弾かない（取得成功率を優先）


def download_image(image_url, session):
    """画像をダウンロードしてバイトデータを返す（NO IMAGE検出付き）"""
    headers = None
    if 'ndlsearch.ndl.go.jp' in image_url:
        # NDLサムネイルはRefererヘッダが無いと403になるため付与
        # （get_ndl_thumbnailで一度取得したURLをここで再取得する際に必要）
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Referer': 'https://ndlsearch.ndl.go.jp/',
        }
    try:
        response = session.get(image_url, headers=headers, timeout=10)
        response.raise_for_status()
        content = response.content

        # 画像サイズが小さすぎる場合はNO IMAGEの可能性が高い（5KB未満）
        if len(content) < 5000:
            return None

        # 特定のパターンをURLで再チェック
        no_image_patterns = ['no_image', 'noimage', 'no-image', 'dummy', 'blank', 'spacer', 'placeholder']
        if any(pattern in image_url.lower() for pattern in no_image_patterns):
            return None

        return content
    except Exception:
        return None


def resize_to_square(image_data: bytes, size: int = 600, center: bool = False):
    """画像を正方形にリサイズ（アスペクト比維持、白背景パディング、表紙を大きく表示）

    - center=False: バッジ領域を想定して左寄せ（セット・予約用）
    - center=True: バッジなしで中央配置（単品用）
    """
    Image = get_pil()
    img = Image.open(BytesIO(image_data)).convert("RGB")

    if center:
        # バッジなし：中央配置、表示領域をキャンバスの93%に（画像の粗さ対策で少し余白を取る）
        display_w = int(size * 0.93)
        display_h = int(size * 0.93)
    else:
        # バッジ領域を考慮した表示領域（右側にバッジがあるため左寄せ）
        display_w = int(size * 0.75)  # 横は75%まで使用
        display_h = int(size * 0.90)  # 縦は90%まで使用

    # アスペクト比を維持して表示領域にフィット（拡大も許可）
    ratio = min(display_w / img.width, display_h / img.height)
    new_w = int(img.width * ratio)
    new_h = int(img.height * ratio)
    img = img.resize((new_w, new_h), Image.LANCZOS)

    # 白背景の正方形キャンバス
    canvas = Image.new("RGB", (size, size), (255, 255, 255))
    if center:
        # 中央配置
        x = (size - new_w) // 2
        y = (size - new_h) // 2
    else:
        # 左寄せ（少し余白）・上下中央
        x = (display_w - new_w) // 2 + int(size * 0.02)
        y = (size - new_h) // 2
    canvas.paste(img, (x, y))

    return canvas


def compose_with_obi_frame(image_data: bytes, obi_path: str, size: int = 700):
    """帯フレーム画像に表紙を中央配置して合成（単品用・実験）

    - 帯画像を size×size にリサイズしてベースに使用
    - 右側のタイトル帯を避けた領域（左から約85%）の中央に表紙を配置
    - 表紙はその領域の縦約56%・横約56%にフィット（アスペクト比維持）
    """
    Image = get_pil()
    # 帯画像をベースに（正方形リサイズ）
    base = Image.open(obi_path).convert("RGB").resize((size, size), Image.LANCZOS)

    # 表紙配置エリア（キャンバス中央・やや下寄り、縦はキャンバスの約82%）
    area_left = int(size * 0.10)
    area_right = int(size * 0.90)
    area_top = int(size * 0.14)
    area_bottom = int(size * 0.96)
    area_w = area_right - area_left
    area_h = area_bottom - area_top

    # 表紙をエリアにフィット（アスペクト比維持）
    cover = Image.open(BytesIO(image_data)).convert("RGB")
    ratio = min(area_w / cover.width, area_h / cover.height)
    new_w = int(cover.width * ratio)
    new_h = int(cover.height * ratio)
    cover = cover.resize((new_w, new_h), Image.LANCZOS)

    # エリア中央に配置
    x = area_left + (area_w - new_w) // 2
    y = area_top + (area_h - new_h) // 2
    base.paste(cover, (x, y))

    return base


def add_shipping_badge(base_image, badge_path: str):
    """送料無料バッジを合成（白背景を透明化してオーバーレイ）"""
    Image = get_pil()
    import numpy as np

    base = base_image.convert("RGBA")
    badge = Image.open(badge_path).convert("RGBA")

    # バッジを元画像サイズにリサイズ
    badge = badge.resize(base.size, Image.LANCZOS)

    # 白背景を透明化（RGB各チャンネルが240以上を透明に）
    badge_data = np.array(badge)
    white_mask = (badge_data[:, :, 0] > 240) & (badge_data[:, :, 1] > 240) & (badge_data[:, :, 2] > 240)
    badge_data[white_mask, 3] = 0
    badge = Image.fromarray(badge_data, "RGBA")

    # 合成
    result = Image.alpha_composite(base, badge)
    return result.convert("RGB")


def image_to_bytes(image, quality: int = 95) -> bytes:
    """PIL ImageをJPEGバイトデータに変換"""
    buf = BytesIO()
    image.save(buf, format="JPEG", quality=quality)
    return buf.getvalue()


def normalize_and_badge_main(image_data: bytes, band_path: str = None, badge_overlay_path: str = None) -> bytes:
    """加工済みメイン画像（セット/予約）の表紙を抽出→右寄せ再配置→バッジを付け直す。

    元画像は表紙の縦横比の違い＋左75%領域への中央寄せ配置により、表紙とバッジの
    間隔が商品ごとにバラつく。表紙を高さ90%に統一し、バッジ領域から一定間隔(2%)で
    右寄せすることで統一感を出す。新規取得分・既存R-Cabinet取得分のどちらにも使える。
    - band_path:          右端25%に縦帯を貼る（はちみつ書店 free_shipping.png）
    - badge_overlay_path: 白透過オーバーレイ方式のバッジを重ね直す（春うららか badge_free_shipping.jpg）
    旧バッジ（右側約27%・x>=73.3%）は表紙抽出後に白紙キャンバスへ再配置するため自然に消える。
    表紙が検出できない場合は元画像の左側をそのまま使うフォールバック。
    """
    Image = get_pil()
    import numpy as np

    base = Image.open(BytesIO(image_data)).convert("RGB")
    w, h = base.size
    old_badge_left = int(w * 0.733)   # 旧バッジ領域の左端（実測 x=73.4%〜）
    gap = int(w * 0.02)
    badge_left = (w - int(w * 0.25)) if band_path else old_badge_left

    # 表紙のbboxを検出（旧バッジ領域より左の非白ピクセル。JPEG劣化を考慮し閾値245）
    left_arr = np.array(base.crop((0, 0, old_badge_left, h)))
    mask = ~((left_arr[:, :, 0] > 245) & (left_arr[:, :, 1] > 245) & (left_arr[:, :, 2] > 245))
    ys, xs = np.where(mask)

    canvas = Image.new("RGB", (w, h), (255, 255, 255))
    if len(xs) > 0:
        cover = base.crop((int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1))
        _paste_cover_right(canvas, cover, badge_left, gap)
    else:
        canvas.paste(base.crop((0, 0, old_badge_left, h)), (0, 0))

    if band_path:
        _paste_band(canvas, band_path, badge_left)
        return image_to_bytes(canvas)
    if badge_overlay_path and os.path.exists(badge_overlay_path):
        return image_to_bytes(add_shipping_badge(canvas, badge_overlay_path))
    return image_to_bytes(canvas)


def _paste_cover_right(canvas, cover, badge_left: int, gap: int):
    """表紙を高さ90%に統一（幅が入り切らない場合のみ幅基準で縮小）し、バッジ左端から一定間隔で右寄せ・上下中央に貼る"""
    Image = get_pil()
    w, h = canvas.size
    ratio = (h * 0.90) / cover.height
    max_w = badge_left - 2 * gap
    if cover.width * ratio > max_w:
        ratio = max_w / cover.width
    nw = max(1, int(cover.width * ratio))
    nh = max(1, int(cover.height * ratio))
    cover = cover.resize((nw, nh), Image.LANCZOS)
    canvas.paste(cover, (badge_left - gap - nw, (h - nh) // 2))


def _paste_band(canvas, band_path: str, badge_left: int):
    """右端（badge_left〜）に縦帯画像を貼る（はちみつ書店 free_shipping.png）"""
    Image = get_pil()
    w, h = canvas.size
    band = Image.open(band_path).convert("RGB").resize((w - badge_left, h), Image.LANCZOS)
    canvas.paste(band, (badge_left, 0))


def compose_hachimitsu_main(image_data: bytes, band_path: str, size: int = 600) -> bytes:
    """用意された表紙画像から、はちみつ書店用メイン画像（右端25%に黄色の送料無料帯）を作る。
    ヤフーZIP（normalize_and_badge_main の band_path 指定時）と同じ配置: 表紙の余白を除いて高さ90%・帯の左2%で右寄せ。"""
    Image = get_pil()
    import numpy as np

    src = Image.open(BytesIO(image_data)).convert("RGB")
    arr = np.array(src)
    mask = ~((arr[:, :, 0] > 245) & (arr[:, :, 1] > 245) & (arr[:, :, 2] > 245))
    ys, xs = np.where(mask)
    cover = src.crop((int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1)) if len(xs) else src

    canvas = Image.new("RGB", (size, size), (255, 255, 255))
    badge_left = size - int(size * 0.25)
    _paste_cover_right(canvas, cover, badge_left, int(size * 0.02))
    _paste_band(canvas, band_path, badge_left)
    return image_to_bytes(canvas)


def _workflow_prepare_target_data(missing_comics: list, is_list_content: str, comic_list_content: str, missing_yoyaku: list = None, yoyaku_jan: dict = None):
    """画像取得対象(target_data)を構築する（CSV読み込み・マージ・単品/予約JAN引き当て）

    - セット: comic_no（'_'なし）→ is_list.csvの1巻JAN（extract_first_volumes）
    - 単品: comic_no（'_'あり：base_no_vol）→ is_list.csvの該当巻JAN
    - 予約: Step①で指定されたJAN（yoyaku_jan: 出品シートC列／テキスト「コミックNo,JAN」）
            JAN未指定のものだけ従来どおり is_list.csvの最新巻（最大vol）JAN
            （2026-12-01 要件確定: 予約は取りたい巻が1か月前だったり以降だったりするためJAN指定）
    """
    if missing_yoyaku is None:
        missing_yoyaku = []
    yoyaku_jan = {normalize_jan_code(k): v for k, v in (yoyaku_jan or {}).items() if v}

    try:
        is_df = pd.read_csv(BytesIO(is_list_content.encode('utf-8')), header=None)
    except:
        is_df = pd.read_csv(BytesIO(is_list_content.encode('cp932')), header=None)

    try:
        cl_df = pd.read_csv(BytesIO(comic_list_content.encode('utf-8')), header=None)
    except:
        cl_df = pd.read_csv(BytesIO(comic_list_content.encode('cp932')), header=None)

    merged_df = merge_csv_data(is_df, cl_df)
    result_data = extract_first_volumes(merged_df)

    # is_list からのJAN引き当て辞書を構築
    is_jan_lookup = {}                 # (comic_no, vol_str) → jan
    latest_vol_lookup = {}             # comic_no → (max_vol_int, jan)
    for i in range(1, len(is_df)):
        try:
            cno = str(is_df.iloc[i, 6]).strip() if pd.notna(is_df.iloc[i, 6]) else ''
            cno = cno.replace('.0', '')
            vol_s = str(is_df.iloc[i, 9]).strip() if pd.notna(is_df.iloc[i, 9]) else ''
            vol_s = vol_s.replace('.0', '')
            jan = normalize_jan_code(is_df.iloc[i, 5])
            if not cno or not jan:
                continue
            is_jan_lookup[(cno, vol_s)] = jan
            try:
                vol_n = int(vol_s)
                prev = latest_vol_lookup.get(cno)
                if prev is None or vol_n > prev[0]:
                    latest_vol_lookup[cno] = (vol_n, jan)
            except:
                pass
        except:
            continue

    result_data_dict = {str(d.get('comic_no', '')).strip(): d for d in result_data}

    # 予約 comic_no のセット（'_'なしのセット品と区別するため除外判定に使う）
    yoyaku_set = set(normalize_jan_code(c) for c in missing_yoyaku if normalize_jan_code(c))

    # セット（'_'なし かつ 予約セットに含まれない）
    missing_norm = set(normalize_jan_code(c) for c in missing_comics if normalize_jan_code(c))
    missing_set_only = set(c for c in missing_norm if '_' not in c and c not in yoyaku_set)
    target_data = []
    for d in result_data:
        cno = str(d.get('comic_no', '')).strip()
        if cno in missing_set_only:
            entry = dict(d)
            entry['type'] = 'set'
            entry['is_tanpin'] = False
            target_data.append(entry)

    # 単品（'_'あり）
    tanpin_comics = [c for c in missing_comics if '_' in str(c)]
    tanpin_unresolved = []  # is_list.csvに該当巻がなくJAN引き当てに失敗した単品コミックNo
    for tc in tanpin_comics:
        parts = str(tc).split('_')
        base_no = parts[0]
        vol_num = int(parts[1]) if len(parts) > 1 else 1
        jan_code = is_jan_lookup.get((base_no, str(vol_num)), '')
        base_info = result_data_dict.get(base_no, {})
        if jan_code:
            target_data.append({
                'comic_no': tc,
                'first_jan': jan_code,
                'type': 'tanpin',
                'is_tanpin': True,
                'genre': base_info.get('genre', ''),
                'publisher': base_info.get('publisher', ''),
                'series': base_info.get('series', ''),
                'title': base_info.get('title', ''),
            })
        else:
            tanpin_unresolved.append(str(tc))

    if tanpin_unresolved:
        # 従来はここで黙ってスキップされ「特定の巻だけ画像が来ない」原因が分からなかった
        try:
            st.warning(
                "単品コミックNoがis_list.csvに該当巻なしでJANを引き当てできませんでした: "
                + ", ".join(tanpin_unresolved)
                + "\n（is_list.csvにその巻の行が無い＝Step ② のJAN取得結果に含まれていません。"
                "上流DBに該当巻の登録が無い可能性があります）"
            )
        except Exception:
            pass

    # 予約（'_'なし）: 指定JAN優先、未指定のみ最新巻のJANを引き当て
    yoyaku_unresolved = []  # JAN未指定かつis_list.csvにも該当なしの予約コミックNo
    yoyaku_latest_used = []  # JAN未指定のため最新巻で代用した予約コミックNo
    for yc in missing_yoyaku:
        cno = normalize_jan_code(yc)
        if not cno:
            continue
        jan_code = yoyaku_jan.get(cno, '')
        if not jan_code:
            latest = latest_vol_lookup.get(cno)
            jan_code = latest[1] if latest else ''
            if jan_code:
                yoyaku_latest_used.append(f"{cno}（{latest[0]}巻）")
        base_info = result_data_dict.get(cno, {})
        if jan_code:
            target_data.append({
                'comic_no': cno,
                'first_jan': jan_code,
                'type': 'yoyaku',
                'is_tanpin': False,
                'genre': base_info.get('genre', ''),
                'publisher': base_info.get('publisher', ''),
                'series': base_info.get('series', ''),
                'title': base_info.get('title', ''),
            })
        else:
            yoyaku_unresolved.append(cno)

    if yoyaku_unresolved:
        try:
            st.warning(
                "予約コミックNoのJANが指定されておらず、is_list.csvにも無いため取得できません: "
                + ", ".join(yoyaku_unresolved)
                + "\n（Step ① でJANを指定してください）"
            )
        except Exception:
            pass

    if yoyaku_latest_used:
        try:
            st.info(
                "JAN未指定のため、最新巻の表紙で取得する予約: " + ", ".join(yoyaku_latest_used)
            )
        except Exception:
            pass

    # 型未設定の保険
    for d in target_data:
        if 'type' not in d:
            d['type'] = 'tanpin' if d.get('is_tanpin') or '_' in str(d.get('comic_no', '')) else 'set'
        if 'is_tanpin' not in d:
            d['is_tanpin'] = (d.get('type') == 'tanpin')

    return target_data


def _workflow_process_one_image(data: dict, session, badge_path: str, obi_path: str = '', use_obi_frame: bool = False):
    """1件分の画像取得＋加工。結果dict(success/comic_no/jan_code/log/source/image)を返す

    取得フロー（誤画像事故対策）:
      1. expected_titles = CSVの title/series（空でないもの）
      2. openBDでISBN引き当て → タイトルが取れれば expected_titles に追加（正解データとして最有力）
      3. bookoff → amazon → rakuten の順にスクレイピング。各ソースで商品タイトルを
         expected_titles と照合し、一致した候補のみ採用（スポンサー広告・別作品の誤採用防止）
      4. openBD cover / NDLサムネイル はISBN直引きのため照合不要
      5. Gemini AI はタイトル照合つきで最終フォールバック
      6. expected_titlesが1つも無い場合（CSVタイトル空＋openBD未登録）は検索系ソースを
         スキップし、ISBN直引き系（openBD cover / NDL）のみ試す
    """
    import os
    random = get_random()
    comic_no = str(data.get('comic_no', '')).strip()
    jan_code = normalize_jan_code(data.get('first_jan', ''))

    if not jan_code:
        return {'success': False, 'comic_no': comic_no, 'jan_code': '',
                'log': f"⚠️ {comic_no}: JANコードなし - スキップ", 'source': None, 'image': None}

    expected_titles = [t for t in (data.get('title', ''), data.get('series', '')) if t]

    # 単品（comic_no が「12345_3」形式）は期待巻数を抽出して候補タイトルと照合する
    # （同シリーズ別巻の誤採用防止。セット・予約は None のまま＝照合なし）
    expected_volume = None
    if '_' in comic_no:
        try:
            expected_volume = int(comic_no.split('_')[1])
        except (ValueError, IndexError):
            pass

    # openBDでISBN引き当て（正解データとしてexpected_titlesに追加）
    openbd_info = get_openbd_info(jan_code, session)
    if openbd_info.get('title'):
        expected_titles.append(openbd_info['title'])

    # 単品: JAN自体が別巻を指していないかopenBD書誌で検証する
    # （is_list.csvのJANが誤っている場合、全ソースが「正しくJANどおりの別巻表紙」を
    #   返してしまい巻数照合でも防げないため、ここで止めてログに残す）
    if expected_volume is not None and openbd_info.get('title'):
        openbd_vol = extract_volume_from_title(openbd_info['title'])
        if openbd_vol is not None and openbd_vol != expected_volume:
            return {'success': False, 'comic_no': comic_no, 'jan_code': jan_code,
                    'log': (f"⚠️ {comic_no} (JAN: {jan_code}): JANが別巻を指している疑いのためスキップ"
                            f"（期待: {expected_volume}巻 / openBD書誌: 『{openbd_info['title']}』）"
                            "→ is_list.csvのJANを確認してください"),
                    'source': None, 'image': None}

    image_url = None
    matched_title = None
    source = None

    if not expected_titles:
        # タイトル照合不能 → スクレイパー系（bookoff/amazon/rakuten）は誤採用リスクが高いためスキップ
        pass
    else:
        bookoff_result = get_bookoff_image(jan_code, session, expected_titles, expected_volume)
        if bookoff_result:
            image_url, matched_title = bookoff_result
            source = 'bookoff'

        if not image_url:
            time.sleep(random.uniform(1.5, 3.0))
            amazon_result = get_amazon_image(jan_code, session, expected_titles, expected_volume)
            if amazon_result:
                image_url, matched_title = amazon_result
                source = 'amazon'

        if not image_url:
            time.sleep(random.uniform(0.3, 0.6))
            rakuten_result = get_rakuten_image(jan_code, session, expected_titles, expected_volume)
            if rakuten_result:
                image_url, matched_title = rakuten_result
                source = 'rakuten'

    # openBD cover（ISBN直引き・照合不要）
    if not image_url and openbd_info.get('cover'):
        image_url = openbd_info['cover']
        matched_title = openbd_info.get('title', '')
        source = 'openbd'

    # NDLサムネイル（ISBN直引き・照合不要）
    if not image_url:
        ndl_url = get_ndl_thumbnail(jan_code, session)
        if ndl_url:
            image_url = ndl_url
            matched_title = ''
            source = 'ndl'

    if not image_url and GEMINI_API_KEY and expected_titles:
        time.sleep(random.uniform(0.5, 1.0))
        ai_result = get_image_with_gemini_ai(jan_code, session, "amazon", expected_titles, expected_volume)
        if ai_result:
            image_url, matched_title = ai_result
            source = 'gemini_ai'

    if not image_url:
        if not expected_titles:
            note = "⚠️ タイトル照合不能のため検索系ソースをスキップ - "
        else:
            note = ""
        return {'success': False, 'comic_no': comic_no, 'jan_code': jan_code,
                'log': f"❌ {comic_no} (JAN: {jan_code}): {note}画像が見つかりません", 'source': None, 'image': None}

    image_data = download_image(image_url, session)
    if not image_data:
        return {'success': False, 'comic_no': comic_no, 'jan_code': jan_code,
                'log': f"❌ {comic_no}: ダウンロード失敗 ({source})", 'source': source, 'image': None}

    # プレースホルダー画像（AmazonのCOVER COMING SOON等）は誤アップ防止のため不採用にする
    # （誤った表紙が公開されるより取得失敗のほうが安全。ログで判別できるようにする）
    if is_placeholder_cover_image(image_data):
        return {'success': False, 'comic_no': comic_no, 'jan_code': jan_code,
                'log': f"⚠️ {comic_no} (JAN: {jan_code}): プレースホルダー画像（表紙未登録ダミー）のため不採用 ({source})",
                'source': source, 'image': None}

    ctype = data.get('type') or ('tanpin' if data.get('is_tanpin') else 'set')
    is_tanpin = (ctype == 'tanpin')
    need_badge = ctype in ('set', 'yoyaku')

    if is_tanpin:
        if use_obi_frame and obi_path and os.path.exists(obi_path):
            # 単品: 帯フレームに表紙を合成（実験モード）
            final_image = compose_with_obi_frame(image_data, obi_path, 700)
            badge_status = "帯フレーム合成"
        else:
            # 単品: 600×600px・中央配置（バッジなし）
            resized = resize_to_square(image_data, 600, center=True)
            final_image = resized
            badge_status = "リサイズのみ（中央）"
    else:
        # セット・予約: 600×600px・左寄せ＋送料無料バッジ
        resized = resize_to_square(image_data, 600)
        if os.path.exists(badge_path):
            final_image = add_shipping_badge(resized, badge_path)
            badge_status = "バッジ付き"
        else:
            final_image = resized
            badge_status = "バッジ画像なし"
    final_bytes = image_to_bytes(final_image)

    image_dict = {
        'comic_no': comic_no,
        'jan_code': jan_code,
        'image_data': final_bytes,
        'source': source,
        'type': ctype,
        'is_tanpin': is_tanpin,
        'badge': need_badge,
        'genre': data.get('genre', ''),
        'publisher': data.get('publisher', ''),
        'series': data.get('series', ''),
        'title': data.get('title', ''),
    }
    if source in ('openbd', 'ndl'):
        match_note = "ISBN直引き"
    elif matched_title:
        match_note = f"照合OK『{matched_title}』"
    else:
        match_note = "照合OK"

    return {'success': True, 'comic_no': comic_no, 'jan_code': jan_code,
            'log': f"✅ {comic_no} (JAN: {jan_code}): {source} - {match_note} - {badge_status}",
            'source': source, 'image': image_dict}


def process_workflow_images(missing_comics: list, is_list_content: str, comic_list_content: str, badge_path: str, progress_bar=None, status_text=None, log_container=None):
    """ワークフロー用：不足画像を取得してバッジ合成まで行う（一括実行版）"""
    target_data = _workflow_prepare_target_data(missing_comics, is_list_content, comic_list_content)
    if not target_data:
        return {'success': False, 'error': '処理対象がありません', 'images': [], 'stats': {}}

    session = requests.Session()
    random = get_random()
    downloaded_images = []
    stats = {'total': len(target_data), 'success': 0, 'failed': 0, 'bookoff': 0, 'amazon': 0, 'rakuten': 0, 'openbd': 0, 'ndl': 0, 'gemini_ai': 0}
    logs = []

    for i, data in enumerate(target_data):
        if progress_bar:
            progress_bar.progress((i + 1) / len(target_data))
        if status_text:
            status_text.text(f"処理中: {data.get('comic_no', '')} ({i + 1}/{len(target_data)})")

        result = _workflow_process_one_image(data, session, badge_path)
        logs.append(result['log'])
        if result['success']:
            downloaded_images.append(result['image'])
            stats['success'] += 1
            if result['source']:
                stats[result['source']] = stats.get(result['source'], 0) + 1
        else:
            stats['failed'] += 1

        time.sleep(random.uniform(0.3, 0.8))

    return {'success': True, 'images': downloaded_images, 'stats': stats, 'logs': logs}


def prepare_yahoo_zips(get_image, excel_set_df, excel_tanpin_df, excel_yoyaku_df, additional_dir: str, out_dir: str, progress_cb=None, profiles=None) -> dict:
    """ヤフー用にリネーム＋追加画像＋ZIP分割生成（検索対象の全量ベース）。

    追加画像（_1=透明カバー / _2=セット表記）の付与は商品単位で出品シートの「不要欄」で制御:
      - セット品:      「透明カバー」「セット表記」ヘッダー列がある場合のみ不要欄で制御（無ければ両方付ける）
      - 予約:          AG列(32)=不要:透明カバー(_1) / AH列(33)=不要:セット表記(_2)（ヘッダー列があればそちら優先）
      - 単品:          セット表記は付けない。透明カバーは「透明カバー」ヘッダー列がある場合のみ不要欄で制御
      不要欄に値（〇等）が入っていれば付けない／空なら付ける。

    Args:
        get_image:       comic_no(str) を受け取り画像bytes（無ければNone）を返す関数。
                         呼ばれた時に遅延取得し、メモリにため込まない（OOM対策）。
        excel_set_df:    セット品シート（A列=商品コード / D列=コミックNo）
        excel_tanpin_df: 単品シート（A列=商品コード / E列=コミックNo）
        excel_yoyaku_df: 予約シート（A列=商品コード / D列=コミックNo）
        additional_dir:  追加画像（additional_1.jpg / additional_2.jpg）の格納ディレクトリ
        out_dir:         生成ZIPの出力先ディレクトリ（ディスク）。バイト列を保持せずファイルで返す。
        progress_cb:     progress_cb(done, total, comic_no) で進捗通知（任意）。
        profiles:        店舗プロファイルのリスト。1回の走査で店舗ごとのZIPセットを同時生成する
                         （ヤフー=はちみつ書店素材 / au PAY=春うららか素材、のように出し分ける）。
                         [{'key','prefix','band_path','additional_1','additional_2'}, ...]
                         band_path があればセット/予約のメイン画像右端に帯を合成（add_right_band）。
                         省略時は従来動作（additional_dir の additional_1/2.jpg・帯合成なし）。

    Returns:
        従来キー（zip_paths等。zip_pathsは先頭プロファイルのもの）に加え、
        2つ目以降のプロファイルは '<key>_zip_paths' で返す。
    """
    import os
    zipfile = get_zipfile()

    MAX_ZIP_SIZE = 25 * 1024 * 1024  # 25MB

    # コミックNo → {code, type, add_1, add_2} のマッピングを出品シート（＝検索対象の全量）から構築
    comic_to_product = {}

    def _detect_skip_cols(df, default1, default2):
        """不要欄の列をヘッダー名で自動検出（店舗ごとに列位置が違うため）。
        「透明カバー」を含む列→_1制御、「セット表記」を含む列→_2制御。見つからなければデフォルト列。
        """
        skip1, skip2 = default1, default2
        f1 = f2 = False
        for i in range(min(3, len(df))):  # 先頭数行（ヘッダー行）を走査
            for c in range(df.shape[1]):
                try:
                    v = str(df.iloc[i, c])
                except Exception:
                    continue
                if not f1 and '透明カバー' in v:
                    skip1, f1 = c, True
                if not f2 and 'セット表記' in v:
                    skip2, f2 = c, True
            if f1 and f2:
                break
        return skip1, skip2

    def _build_mapping(df, col_idx, type_label, default_skip1, default_skip2):
        if df is None:
            return
        ncols = df.shape[1]
        skip1_col, skip2_col = _detect_skip_cols(df, default_skip1, default_skip2)

        def _has_mark(i, col):
            """不要欄に値が入っているか（値あり=不要）。列が無ければ False（=付ける）。"""
            if col is None or col >= ncols:
                return False
            try:
                v = df.iloc[i, col]
                if pd.isna(v):
                    return False
                return str(v).strip() not in ('', 'nan', 'None')
            except Exception:
                return False

        for i in range(len(df)):
            try:
                product_code = str(df.iloc[i, 0]).strip()
                comic_no = str(df.iloc[i, col_idx]).strip().replace('.0', '')
                # コミックNoが数値（単品は _ 区切り可）の行だけ対象。ヘッダー行や空行・見出し文字は除外
                if (product_code and comic_no and product_code != 'nan' and comic_no != 'nan'
                        and comic_no.replace('_', '').isdigit()):
                    # 同一コミックNoを持つ商品コードは複数ある（同タイトルの別在庫・別巻数セットなど）。
                    # 以前は dict[comic_no] = 1商品 で上書きしていたため、コミックNoごとに最後の1商品しか
                    # ZIPに入らず（例: セット46,335商品→11,352商品）、残りがYahooで非表示のままになる事故が
                    # 起きた（2026-08-29）。画像はコミックNo単位で1回取得し、紐づく全商品コード分を書き出す。
                    comic_to_product.setdefault(comic_no, []).append({
                        'code': product_code,
                        'type': type_label,
                        'add_1': not _has_mark(i, skip1_col),  # 不要欄に値→付けない
                        # 単品はセット表記を付けない（コミック画像＋透明カバーの2枚）
                        'add_2': type_label != 'tanpin' and not _has_mark(i, skip2_col),
                    })
            except:
                continue

    # 不要欄はヘッダー名で自動検出。検出できない場合のデフォルト列:
    #   セット品=なし ／ 予約=AG(32)/AH(33) ／ 単品=なし（常に追加画像を付ける）。コミックNoはセット/予約=D(3)・単品=E(4)
    #   単品のデフォルトAB/ACは、TP出品データ等でAB=楽天画像ディレクトリ3（全行値あり）になり
    #   透明カバーが全件「不要」扱いされる事故が起きたため廃止（2026-11-02）
    #   セット品のデフォルトAG/AHも、2026-11のフォーマット変更でAD〜AJに価格係数等の列が入り
    #   AG=スッキリGO係数 / AH=amazon係数 になったため廃止（2026-11-25）
    _build_mapping(excel_set_df, 3, 'set', None, None)
    _build_mapping(excel_tanpin_df, 4, 'tanpin', None, None)
    _build_mapping(excel_yoyaku_df, 3, 'yoyaku', 32, 33)

    # 店舗プロファイル（省略時は従来動作＝1プロファイル）
    if profiles is None:
        profiles = [{
            'key': 'yahoo',
            'prefix': 'yahoo_upload',
            'band_path': None,
            'additional_1': os.path.join(additional_dir, "additional_1.jpg"),
            'additional_2': os.path.join(additional_dir, "additional_2.jpg"),
        }]

    def _load_additional(path):
        """追加画像を読み込む。ZIP内は必ず .jpg 名になるため、PNG等はJPEGへ変換して返す。"""
        if not path or not os.path.exists(path):
            return None
        with open(path, 'rb') as f:
            data = f.read()
        if not path.lower().endswith(('.jpg', '.jpeg')):
            Image = get_pil()
            data = image_to_bytes(Image.open(BytesIO(data)).convert("RGB"))
        return data

    for p in profiles:
        p['add1_data'] = _load_additional(p.get('additional_1'))
        p['add2_data'] = _load_additional(p.get('additional_2'))
        p['zip_paths'] = []
        p['zf'] = None
        p['path'] = None
        p['size'] = 0
        p['count'] = 0
        p['index'] = 0

    # ── ストリーミングZIP生成（メモリにため込まず、1枚ずつディスク上のZIPへ逐次書き出し） ──
    # 画像は get_image() で都度取得し、書き込み後すぐ解放。メモリ使用は常時「プロファイル数分のZIP＋画像1枚」程度。
    os.makedirs(out_dir, exist_ok=True)

    mapped_count = 0
    no_image = []        # 画像が取得できなかった（不足取得漏れ／既存DL失敗など）
    total_files = 0
    logs = []

    def _open_new_zip(p):
        p['index'] += 1
        p['path'] = os.path.join(out_dir, f"{p['prefix']}_{p['index']:03d}.zip")
        p['zf'] = zipfile.ZipFile(p['path'], 'w', zipfile.ZIP_DEFLATED)
        p['size'] = 0
        p['count'] = 0

    def _close_current_zip(p):
        if p['zf'] is None:
            return
        p['zf'].close()
        if p['count'] > 0:
            p['zip_paths'].append(p['path'])
        else:
            # 中身ゼロのZIPは破棄
            try:
                os.remove(p['path'])
            except Exception:
                pass
        p['zf'] = None

    TYPE_JP = {'set': 'セット品', 'tanpin': '単品', 'yoyaku': '予約'}
    total = len(comic_to_product)
    for done, (comic_no, products) in enumerate(comic_to_product.items(), start=1):
        if progress_cb:
            progress_cb(done, total, comic_no)

        image_data = get_image(comic_no)
        if not image_data:
            for mapping in products:
                no_image.append({'商品コード': mapping['code'], 'コミックNo': comic_no,
                                 '種別': TYPE_JP.get(mapping['type'], mapping['type']), '理由': '画像未取得'})
            logs.append(f"⚠️ {comic_no} → {', '.join(m['code'] for m in products)}: 画像が未取得のためスキップ")
            continue

        # メイン画像の加工（帯/バッジ）はプロファイル×種別ごとに1回だけ行い、同コミックNoの全商品で共有する
        main_cache = {}

        def _main_for(p, ctype):
            key = (p['key'], ctype)
            if key not in main_cache:
                data = image_data
                # メイン画像: セット/予約のみ表紙右寄せ＋バッジ付け直し（単品は中央配置のため対象外）
                if ctype in ('set', 'yoyaku') and (p.get('band_path') or p.get('badge_overlay_path')):
                    try:
                        data = normalize_and_badge_main(image_data, p.get('band_path'), p.get('badge_overlay_path'))
                    except Exception as e:
                        logs.append(f"⚠️ {comic_no}: バッジ合成失敗・元画像のまま格納 ({p['key']}/{ctype}): {e}")
                main_cache[key] = data
            return main_cache[key]

        # 同一コミックNoに紐づく全商品コードへ、商品単位で（メイン＋追加画像）を書き出す
        for mapping in products:
            product_code = mapping['code']
            ctype = mapping['type']
            type_jp = TYPE_JP.get(ctype, ctype)

            # 追加画像は出品シートの不要欄で制御。連番は付与するものだけで繰り上げ。
            added = []
            for p in profiles:
                main_data = _main_for(p, ctype)
                entries = [(f"{product_code}.jpg", main_data)]
                candidates = []
                if mapping.get('add_1', True) and p['add1_data']:
                    candidates.append(('透明カバー', p['add1_data']))
                if mapping.get('add_2', True) and p['add2_data']:
                    candidates.append(('セット表記', p['add2_data']))
                added = []
                for seq, (label, data) in enumerate(candidates, start=1):
                    entries.append((f"{product_code}_{seq}.jpg", data))
                    added.append(f"_{seq}({label})")

                product_size = sum(len(d) for _, d in entries)

                # 25MB超でローテーション（商品単位は分割しない）
                if p['zf'] is None:
                    _open_new_zip(p)
                elif p['size'] + product_size > MAX_ZIP_SIZE and p['count'] > 0:
                    _close_current_zip(p)
                    _open_new_zip(p)

                for fn, data in entries:
                    p['zf'].writestr(fn, data)
                p['size'] += product_size
                p['count'] += len(entries)
                total_files += len(entries)

            mapped_count += 1
            suffix = ('+' + '/'.join(added)) if added else 'メインのみ'
            logs.append(f"✅ {comic_no} → {product_code} ({type_jp}・{suffix})")

        # メイン画像の生データを解放（追加画像は共有なので解放しない）
        main_cache.clear()
        del image_data

    for p in profiles:
        _close_current_zip(p)

    result = {
        'zip_paths': profiles[0]['zip_paths'],
        'out_dir': out_dir,
        'mapped': mapped_count,
        'no_image': no_image,
        'total_files': total_files,
        'logs': logs,
    }
    # 2つ目以降のプロファイルは '<key>_zip_paths' で返す（例: aupay_zip_paths）
    for p in profiles[1:]:
        result[f"{p['key']}_zip_paths"] = p['zip_paths']
    return result


def prepare_rakuten_upload_plan(images: list, folders: list, existing_folder_by_comic: dict = None) -> dict:
    """種別ベースで楽天R-Cabinetへの振り分け計画を立てる。

    画像ごとに `type`（'set'/'tanpin'/'yoyaku'）から TYPE_FOLDER_CONFIG で親パス＋サブフォルダ名 prefix を引き、
    R-Cabinet上の最大Nのサブフォルダ（FileCount < RAKUTEN_FOLDER_LIMIT）から順に詰める。
    上限に達したら N+1 を新規作成（folders_to_create に積む）。

    Returns:
        {
          'plan': [{'type','comic_no','file_name','image_data',
                    'target_folder_name','parent_path'}, ...],
          'folders_to_create': [{'type','folder_name','directory_name',
                                 'parent_folder_id','parent_path'}, ...],
          'mapped': int, 'unmapped': [str, ...], 'logs': [str, ...]
        }
    """
    import re
    plan = []
    folders_to_create = []
    creation_seen = set()
    unmapped = []
    logs = []

    for ctype, cfg in TYPE_FOLDER_CONFIG.items():
        parent_path = cfg["parent_path"]
        prefix = cfg["subfolder_prefix"]
        type_images = [img for img in images if img.get("type") == ctype]
        if not type_images:
            continue

        # 親フォルダ（/comic/comic-set 等）を探す
        parent = next((f for f in folders if f.get("FolderPath") == parent_path), None)
        if not parent:
            for img in type_images:
                cno = str(img.get("comic_no", ""))
                unmapped.append(cno)
                logs.append(f"❌ {cno}: 親フォルダ {parent_path} がR-Cabinetに見つかりません")
            continue
        parent_id = parent.get("FolderId")

        # 配下のサブフォルダ（<prefix><N>形式のみ拾う）を列挙
        subfolders = []
        name_pattern = re.compile(rf"^{re.escape(prefix)}(\d+)$")
        path_prefix = parent_path + "/"
        for f in folders:
            fpath = f.get("FolderPath", "") or ""
            fname = f.get("FolderName", "") or ""
            if not fpath.startswith(path_prefix):
                continue
            m = name_pattern.match(fname)
            if not m:
                continue
            subfolders.append({
                "n": int(m.group(1)),
                "folder_id": f.get("FolderId"),
                "folder_name": fname,
                "directory_name": fpath.rsplit("/", 1)[-1],
                "file_count": f.get("FileCount", 0) or 0,
            })
        subfolders.sort(key=lambda x: x["n"])

        # ディレクトリ命名規則の推定（既存の最大Nのフォルダのdirectory_nameから数字部分を分離）
        if subfolders:
            sample_dir = subfolders[-1]["directory_name"]
            dm = re.search(r"(\d+)$", sample_dir)
            directory_template = sample_dir[: dm.start()] if dm else ""
        else:
            directory_template = ""

        # 振り分け開始位置を決定
        if subfolders:
            current_n = subfolders[-1]["n"]
            current_folder_name = subfolders[-1]["folder_name"]
            current_file_count = subfolders[-1]["file_count"]
        else:
            current_n = 0
            current_folder_name = None
            current_file_count = RAKUTEN_FOLDER_LIMIT  # 強制で N=1 を新規作成

        for img in type_images:
            cno = str(img.get("comic_no", ""))

            # 予約・最新刊取得など: 既存フォルダに同名上書きする対象は、packingせず既存フォルダへ
            if existing_folder_by_comic:
                _existing_folder = existing_folder_by_comic.get(normalize_jan_code(cno))
                if _existing_folder:
                    plan.append({
                        "type": ctype,
                        "comic_no": cno,
                        "file_name": cno,
                        "file_path_name": f"{cno}.jpg",
                        "image_data": img.get("image_data"),
                        "target_folder_name": _existing_folder,
                        "parent_path": parent_path,
                    })
                    logs.append(f"♻️ {cno} → {parent_path}/{_existing_folder}（最新刊上書き）")
                    continue

            # R-Cabinet: fileName=画像名（拡張子なし）, filePath=URLスラッグ（拡張子付き）
            api_file_name = cno
            api_file_path = f"{cno}.jpg"

            # 上限に達していたら次のN+1を新規作成対象として登録
            if current_file_count >= RAKUTEN_FOLDER_LIMIT:
                current_n += 1
                current_folder_name = f"{prefix}{current_n}"
                current_file_count = 0
                key = (ctype, current_folder_name)
                if key not in creation_seen:
                    creation_seen.add(key)
                    folders_to_create.append({
                        "type": ctype,
                        "folder_name": current_folder_name,
                        "directory_name": (f"{directory_template}{current_n}" if directory_template else None),
                        "parent_folder_id": parent_id,
                        "parent_path": parent_path,
                    })
                    logs.append(f"➕ 新規フォルダ作成予定: {parent_path}/{current_folder_name}")

            plan.append({
                "type": ctype,
                "comic_no": cno,
                "file_name": api_file_name,        # R-Cabinet fileName（画像名・拡張子なし）
                "file_path_name": api_file_path,   # R-Cabinet filePath（URLスラッグ・拡張子付き）
                "image_data": img.get("image_data"),
                "target_folder_name": current_folder_name,
                "parent_path": parent_path,
            })
            current_file_count += 1
            logs.append(f"✅ {cno} → {parent_path}/{current_folder_name}")

    return {
        "plan": plan,
        "folders_to_create": folders_to_create,
        "mapped": len(plan),
        "unmapped": unmapped,
        "logs": logs,
    }


def prepare_rakuten_queue(images: list, hierarchy_df, folders: list) -> dict:
    """楽天用にフォルダマッピング＋アップロードキュー生成"""
    # フォルダパス → FolderId の辞書
    folder_map = {}
    for f in folders:
        folder_map[f['FolderName']] = f['FolderId']

    # 階層情報パース
    hierarchy_list = []
    if hierarchy_df is not None:
        for i in range(1, len(hierarchy_df)):
            try:
                row = hierarchy_df.iloc[i]
                hierarchy_list.append({
                    'genre': str(row[0]).strip() if pd.notna(row[0]) else '',
                    'publisher': str(row[1]).strip() if pd.notna(row[1]) else '',
                    'series': str(row[2]).strip() if len(row) > 2 and pd.notna(row[2]) else '',
                    'main_folder': str(row[3]).strip() if len(row) > 3 and pd.notna(row[3]) else '',
                    'sub_folder': str(row[4]).strip() if len(row) > 4 and pd.notna(row[4]) else ''
                })
            except:
                continue

    # 画像ごとにフォルダを決定
    queue = []
    unmapped = []
    logs = []

    # is_listのresult_dataが必要だが、workflow_dataから取得する形
    # ここではcomic_noベースでシンプルにマッチング
    for img in images:
        comic_no = str(img['comic_no']).strip()
        file_name = f"{comic_no}.jpg"

        # sub_folderをフォルダ名として使用
        matched_folder = None
        matched_main_folder = None
        matched_folder_id = None

        # result_dataにgenre/publisher情報がある場合はマッチング
        genre = img.get('genre', '')
        publisher = img.get('publisher', '')
        series = img.get('series', '')

        # 画像データに既にmain_folder/sub_folderが付与済みの場合はそちらを優先
        if img.get('main_folder') and img.get('sub_folder'):
            matched_main_folder = img['main_folder']
            matched_folder = img['sub_folder'] or img['main_folder']
        else:
            for h in hierarchy_list:
                if genre == h['genre'] and publisher == h['publisher']:
                    if series and h['series'] and series == h['series']:
                        matched_folder = h['sub_folder'] or h['main_folder']
                        matched_main_folder = h['main_folder']
                        break
                    elif not h['series']:
                        matched_folder = h['sub_folder'] or h['main_folder']
                        matched_main_folder = h['main_folder']
                        break

        if matched_folder and matched_folder in folder_map:
            matched_folder_id = folder_map[matched_folder]
            queue.append({
                'file_bytes': img['image_data'],
                'folder_id': matched_folder_id,
                'folder_name': matched_folder,
                'main_folder': matched_main_folder,
                'file_name': file_name,
                'comic_no': comic_no
            })
            logs.append(f"✅ {comic_no} → {matched_main_folder}/{matched_folder} (ID: {matched_folder_id})")
        else:
            unmapped.append(comic_no)
            if matched_folder:
                logs.append(f"⚠️ {comic_no}: フォルダ '{matched_folder}' がR-Cabinetに見つかりません")
            else:
                logs.append(f"⚠️ {comic_no}: フォルダ階層にマッチしません")

    return {
        'queue': queue,
        'mapped': len(queue),
        'unmapped': unmapped,
        'logs': logs
    }


@st.cache_data(ttl=600, show_spinner=False)
def get_all_folders():
    """R-Cabinetの全フォルダ一覧を取得"""
    url = f"{BASE_URL}/cabinet/folders/get"
    headers = get_auth_header()

    all_folders = []
    offset = 1  # 1始まり（ページ番号）
    limit = 100  # APIの上限は100件

    while True:
        params = {"offset": offset, "limit": limit}

        try:
            response = requests.get(url, headers=headers, params=params, timeout=30)
        except requests.exceptions.RequestException as e:
            return None, f"接続エラー: {str(e)}"

        if response.status_code != 200:
            return None, f"エラー: {response.status_code} - {response.text[:200]}"

        try:
            root = ET.fromstring(response.text)
        except ET.ParseError as e:
            return None, f"XMLパースエラー: {str(e)}"

        # エラーチェック
        system_status = root.findtext('.//systemStatus', '')
        if system_status != 'OK':
            message = root.findtext('.//message', 'Unknown error')
            return None, f"APIエラー: {message}"

        folders = root.findall('.//folder')

        for folder in folders:
            all_folders.append({
                'FolderId': folder.findtext('FolderId', ''),
                'FolderName': folder.findtext('FolderName', ''),
                'FolderPath': folder.findtext('FolderPath', ''),
                'FileCount': safe_int(folder.findtext('FileCount', '0')),
            })

        # 取得件数がlimit未満なら終了（最終ページ）
        if len(folders) < limit:
            break
        offset += 1  # 次のページへ
        time.sleep(0.3)

    return all_folders, None


def create_folder(folder_name, directory_name=None, upper_folder_id=None):
    """R-Cabinetにフォルダを1件作成（cabinet.folder.insert）"""
    url = f"{BASE_URL}/cabinet/folder/insert"
    headers = get_auth_header()
    headers["Content-Type"] = "text/xml;charset=UTF-8"

    # XMLリクエストボディを構築
    folder_elements = f"<folderName>{folder_name}</folderName>"
    if directory_name:
        folder_elements += f"<directoryName>{directory_name}</directoryName>"
    if upper_folder_id:
        folder_elements += f"<upperFolderId>{upper_folder_id}</upperFolderId>"

    xml_body = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        "<request><folderInsertRequest><folder>"
        f"{folder_elements}"
        "</folder></folderInsertRequest></request>"
    )

    try:
        response = requests.post(url, headers=headers, data=xml_body.encode('utf-8'), timeout=30)
    except requests.exceptions.RequestException as e:
        return {"success": False, "error": f"接続エラー: {str(e)}"}

    if response.status_code != 200:
        return {"success": False, "error": f"HTTP {response.status_code}: {response.text[:500]}"}

    try:
        root = ET.fromstring(response.text)
    except ET.ParseError as e:
        return {"success": False, "error": f"XMLパースエラー: {str(e)}"}

    system_status = root.findtext('.//systemStatus', '')
    if system_status != 'OK':
        message = root.findtext('.//message', 'Unknown error')
        return {"success": False, "error": f"APIエラー: {message}"}

    folder_id = root.findtext('.//FolderId', '')
    return {"success": True, "folder_id": folder_id}


def upload_image(file_data, file_name, folder_id, file_path_name=None, overwrite=False):
    """R-Cabinetに画像を1枚アップロード（cabinet.file.insert）"""
    url = f"{BASE_URL}/cabinet/file/insert"
    headers = get_auth_header()
    # Content-Typeはrequestsが自動設定（multipart/form-data + boundary）

    # XMLパラメータ部分を構築
    file_elements = f"<fileName>{file_name}</fileName>"
    file_elements += f"<folderId>{folder_id}</folderId>"
    if file_path_name:
        file_elements += f"<filePath>{file_path_name}</filePath>"
    if overwrite:
        file_elements += "<overWrite>true</overWrite>"

    xml_body = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        "<request><fileInsertRequest><file>"
        f"{file_elements}"
        "</file></fileInsertRequest></request>"
    )

    try:
        response = requests.post(
            url,
            headers=headers,
            files=[
                ("xml", (None, xml_body.encode("utf-8"), "text/xml;charset=UTF-8")),
                ("file", (file_name, file_data, "application/octet-stream")),
            ],
            timeout=60,
        )
    except requests.exceptions.RequestException as e:
        return {"success": False, "error": f"接続エラー: {str(e)}"}

    if response.status_code != 200:
        return {"success": False, "error": f"HTTP {response.status_code}: {response.text[:500]}"}

    try:
        root = ET.fromstring(response.text)
    except ET.ParseError as e:
        return {"success": False, "error": f"XMLパースエラー: {str(e)}"}

    system_status = root.findtext('.//systemStatus', '')
    if system_status != 'OK':
        message = root.findtext('.//message', 'Unknown error')
        return {"success": False, "error": f"APIエラー: {message}"}

    file_url = root.findtext('.//FileUrl', '')
    file_id = root.findtext('.//FileId', '')
    return {"success": True, "file_url": file_url, "file_id": file_id}


def get_yahoo_access_token():
    """Yahoo!ショッピングAPI: refresh_token から access_token を取得（約1時間有効）。"""
    if not (YAHOO_CLIENT_ID and YAHOO_CLIENT_SECRET and YAHOO_REFRESH_TOKEN):
        return {"success": False, "error": "Yahoo認証情報（secrets.toml の [yahoo]）が未設定です"}

    credentials = f"{YAHOO_CLIENT_ID}:{YAHOO_CLIENT_SECRET}"
    encoded = base64.b64encode(credentials.encode()).decode()
    try:
        response = requests.post(
            YAHOO_TOKEN_URL,
            headers={
                "Authorization": f"Basic {encoded}",
                "Content-Type": "application/x-www-form-urlencoded",
            },
            data={"grant_type": "refresh_token", "refresh_token": YAHOO_REFRESH_TOKEN},
            timeout=30,
        )
    except requests.exceptions.RequestException as e:
        return {"success": False, "error": f"接続エラー: {str(e)}"}

    if response.status_code != 200:
        return {"success": False, "error": f"トークン取得失敗 HTTP {response.status_code}: {response.text[:300]}"}

    try:
        return {"success": True, "access_token": response.json()["access_token"]}
    except Exception as e:
        return {"success": False, "error": f"トークンレスポンス解析エラー: {str(e)}"}


def upload_to_yahoo_api(zip_data, access_token, zip_filename="images.zip"):
    """Yahoo!ショッピング 商品画像一括アップロード（uploadItemImagePack）にZIPを送信。

    ZIP内: メイン画像=商品コード.jpg / 追加画像=商品コード_1〜20.jpg。
    1回25MB以下・個別2MB以下・GIF/PNG/JPEG。レスポンスはXML（Status=OK/NG）。
    """
    try:
        response = requests.post(
            YAHOO_UPLOAD_URL,
            params={"seller_id": YAHOO_SELLER_ID},
            headers={"Authorization": f"Bearer {access_token}"},
            files={"file": (zip_filename, zip_data, "application/zip")},
            timeout=180,
        )
    except requests.exceptions.RequestException as e:
        return {"success": False, "error": f"接続エラー: {str(e)}"}

    if response.status_code != 200:
        return {"success": False, "error": f"HTTP {response.status_code}: {response.text[:500]}"}

    try:
        root = ET.fromstring(response.text)
    except ET.ParseError as e:
        return {"success": False, "error": f"XMLパースエラー: {str(e)} / {response.text[:300]}"}

    status = root.findtext('.//Status', '')
    if status != 'OK':
        # 失敗時はエラーコード/メッセージが返る（im-xxxxx 等）。原文も添えて診断可能にする
        code = root.findtext('.//Code', '') or root.findtext('.//ErrorCode', '')
        msg = root.findtext('.//Message', '') or root.findtext('.//Description', '')
        detail = " ".join(x for x in [f"Status={status or 'NG'}", code, msg] if x).strip()
        return {"success": False, "error": f"APIエラー: {detail} / {response.text[:300]}"}

    return {"success": True}


def upload_to_yahoo_api_with_retry(zip_data, access_token, zip_filename="images.zip"):
    """upload_to_yahoo_api() に自動リトライを付与したラッパー。

    2026-08-24の140件アップロードで判明した2つの一過性障害に対応:
    - ed-00006「反映またはアップロード中のため更新ができません」: 直前ZIPの反映待ち。
      待てば通ることが多いので待機して再試行。
    - 接続エラー(SSLEOFError等): #90以降が連続で全滅した実績あり。無間隔の連射で
      Yahoo APIゲートウェイ側のレート制限/接続遮断を誘発したとみられるため、
      短い再試行では復帰しない前提で長めに待つ。

    2026-08-29追記: ed-00006 は直前ZIPの反映（＋ストア全体の「反映」処理中）が終わるまで続くため、
    1回10秒では足りなかった（#19が取りこぼし）。15秒×最大8回（約2分）粘る。接続エラーは30秒×最大3回。
    """
    RETRY_PLAN = [
        (15, 8, lambda err: 'ed-00006' in err),               # 反映中ロック: 15秒待って最大8回
        (30, 3, lambda err: '接続エラー' in err or 'SSLError' in err or 'SSLEOFError' in err),  # 遮断疑い: 30秒待って最大3回
    ]
    result = upload_to_yahoo_api(zip_data, access_token, zip_filename)
    if result['success']:
        return result
    for wait_sec, max_tries, matches in RETRY_PLAN:
        if matches(result.get('error', '')):
            for _ in range(max_tries):
                time.sleep(wait_sec)
                result = upload_to_yahoo_api(zip_data, access_token, zip_filename)
                if result['success'] or not matches(result.get('error', '')):
                    break
            break
    return result


def reserve_publish_yahoo(access_token):
    """Yahoo!ショッピング 全反映予約API（reservePublish）で「今すぐ反映」を予約する。

    uploadItemImagePack は画像を登録するだけで商品ページはフロントに出ない（仕様書「フロント反映はしません。
    別途反映処理が必要です」）。ストアクリエイターPro > 反映管理 で「はい」を押すのと同じことをAPIで行う。
    mode=1・reserve_time省略=現在時刻で予約（システムが空いていれば即反映、混雑時は遅延）。
    未反映項目が無い場合は pm-05001 が返るが、反映不要なので成功扱いにする。
    直前ZIPの反映中は ed-00006 で弾かれる（2026-08-29に発生）ため、15秒×最大8回待って再試行する。
    """
    for attempt in range(8):
        try:
            response = requests.post(
                YAHOO_PUBLISH_URL,
                headers={"Authorization": f"Bearer {access_token}"},
                data={"seller_id": YAHOO_SELLER_ID, "mode": "1"},
                timeout=60,
            )
        except requests.exceptions.RequestException as e:
            return {"success": False, "error": f"接続エラー: {str(e)}"}
        if 'ed-00006' in response.text and attempt < 7:
            time.sleep(15)
            continue
        break
    if 'pm-05001' in response.text:
        return {"success": True, "reserve_time": "", "note": "未反映項目なし"}
    if response.status_code != 200:
        return {"success": False, "error": f"HTTP {response.status_code}: {response.text[:300]}"}
    try:
        root = ET.fromstring(response.text)
    except ET.ParseError as e:
        return {"success": False, "error": f"XMLパースエラー: {str(e)} / {response.text[:300]}"}
    if root.findtext('.//Status', '') != 'OK':
        return {"success": False, "error": f"反映予約NG: {response.text[:300]}"}
    return {"success": True, "reserve_time": root.findtext('.//ReserveTime', '') or root.findtext('.//reserveTime', '')}


# ── au PAY マーケット（Wow! manager）画像連携 ──

def wowma_api_get(path: str, params: dict) -> dict:
    """Wow! manager API（GET系）を呼び、パース済みXMLルートを返す。

    Content-Type: application/x-www-form-urlencoded を付けないと CME8039 で弾かれる。
    401（0002 認証失敗）は接続元グローバルIPの未登録／変更が主因（APIキー誤りより先に疑う）。
    """
    if not WOWMA_API_KEY:
        return {"success": False, "error": "secrets.toml の [wowma] api_key が未設定です"}
    try:
        response = requests.get(
            f"{WOWMA_API_BASE}/{path}",
            params=params,
            headers={
                "Authorization": f"Bearer {WOWMA_API_KEY}",
                "Content-Type": "application/x-www-form-urlencoded",
            },
            timeout=30,
        )
    except requests.exceptions.RequestException as e:
        return {"success": False, "error": f"接続エラー: {e}"}
    if response.status_code != 200:
        return {"success": False, "error": f"HTTP {response.status_code}: {response.text[:300]}"}
    try:
        root = ET.fromstring(response.content)
    except ET.ParseError as e:
        return {"success": False, "error": f"XMLパースエラー: {e} / {response.text[:300]}"}
    if root.findtext('.//status', '') != '0':
        code = root.findtext('.//error/code', '')
        msg = root.findtext('.//error/message', '')
        return {"success": False, "error": f"APIエラー: {code} {msg}".strip()}
    return {"success": True, "root": root}


def wowma_search_images(file_name: str) -> dict:
    """画像検索API（fileName部分一致）。取込済み画像の imgUrl リストを返す。"""
    res = wowma_api_get("searchImgInfos", {"shopId": WOWMA_SHOP_ID, "fileName": file_name})
    if not res["success"]:
        return res
    urls = [e.text for e in res["root"].findall('.//imgInfo/imgUrl') if e.text]
    return {"success": True, "urls": urls}


def wowma_get_capacity() -> dict:
    """画像容量取得API。使用中/契約の容量（GB文字列）を返す。"""
    res = wowma_api_get("searchImgCapacity", {"shopId": WOWMA_SHOP_ID})
    if not res["success"]:
        return res
    info = res["root"].find('.//imgCapacityInfo')
    return {
        "success": True,
        "use": info.findtext('useCapacity', '-') if info is not None else '-',
        "contract": info.findtext('contractCapacity', '-') if info is not None else '-',
    }


def upload_zips_to_wowma_ftp(zip_paths: list, progress_cb=None) -> dict:
    """ヤフー用ZIP内の画像を1枚ずつ au PAY 画像FTPサーバへ送信する（ZIPは解凍して中身だけ送る）。

    ファイル名はヤフーと共通（商品コード.jpg / 商品コード_1.jpg / _2.jpg）なので、
    取込後のURLは WOWMA_IMAGE_BASE_URL/ファイル名 に確定する。
    切断時は1回だけ再接続して同ファイルをリトライする。
    """
    import ftplib
    zipfile = get_zipfile()

    uploaded = []   # 送信成功したファイル名
    failed = []     # {'name': ..., 'error': ...}
    logs = []

    def _connect():
        ftp = ftplib.FTP(WOWMA_FTP_HOST, timeout=60)
        ftp.login(WOWMA_FTP_USER, WOWMA_FTP_PASSWORD)
        return ftp

    try:
        ftp = _connect()
    except Exception as e:
        return {"success": False, "error": f"FTP接続失敗: {e}", "uploaded": [], "failed": [], "logs": []}

    total = 0
    for zpath in zip_paths:
        try:
            with zipfile.ZipFile(zpath) as zf:
                total += sum(1 for n in zf.namelist() if not n.endswith('/'))
        except Exception:
            pass

    done = 0
    for zpath in zip_paths:
        try:
            zf = zipfile.ZipFile(zpath)
        except Exception as e:
            logs.append(f"❌ {os.path.basename(zpath)}: ZIPが開けません: {e}")
            continue
        with zf:
            for name in zf.namelist():
                if name.endswith('/'):
                    continue
                data = zf.read(name)
                try:
                    ftp.storbinary(f"STOR {name}", BytesIO(data))
                    uploaded.append(name)
                except Exception:
                    # 切断・タイムアウト等は再接続して1回だけリトライ
                    try:
                        try:
                            ftp.quit()
                        except Exception:
                            pass
                        ftp = _connect()
                        ftp.storbinary(f"STOR {name}", BytesIO(data))
                        uploaded.append(name)
                    except Exception as e2:
                        failed.append({'name': name, 'error': str(e2)})
                del data
                done += 1
                if progress_cb:
                    progress_cb(done, total, name)
    try:
        ftp.quit()
    except Exception:
        pass

    return {"success": True, "uploaded": uploaded, "failed": failed, "logs": logs}


def _get_sheets_service():
    """refresh_token から Google Sheets APIサービスを生成。(service, error) を返す。"""
    if not (GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET and GOOGLE_REFRESH_TOKEN):
        return None, "Google認証情報（secrets.toml の [google]）が未設定です"
    try:
        from google.oauth2.credentials import Credentials
        from googleapiclient.discovery import build
        creds = Credentials(
            None,
            refresh_token=GOOGLE_REFRESH_TOKEN,
            token_uri=GOOGLE_TOKEN_URI,
            client_id=GOOGLE_CLIENT_ID,
            client_secret=GOOGLE_CLIENT_SECRET,
            scopes=["https://www.googleapis.com/auth/spreadsheets"],
        )
        service = build("sheets", "v4", credentials=creds, cache_discovery=False)
        return service, None
    except Exception as e:
        return None, f"Google API初期化エラー: {e}"


def append_to_folder_mgmt_sheet(uploaded_rows):
    """楽天RMS画像フォルダ管理シートの種別タブ末尾へ追記する。

    uploaded_rows: [{'type': 'set'|'tanpin'|'yoyaku', 'comic_no': str, 'subfolder': str}]
    追記列: A=No.(連番) / B=ファイル名(comic_no) / C=カテゴリ1「コミック」/ D=カテゴリ2 / E=カテゴリ3(サブフォルダ)
    F〜H(ディレクトリ列)は直前データ行の数式をcopyPasteで複製（VLOOKUP参照を自動調整）。
    ファイル名(B列)が既存のものはスキップ。
    """
    service, err = _get_sheets_service()
    if err:
        return {"success": False, "error": err, "added": 0, "logs": []}

    try:
        sheets = service.spreadsheets()
        meta = sheets.get(spreadsheetId=FOLDER_MGMT_SPREADSHEET_ID).execute()
        gid_to_title = {s['properties']['sheetId']: s['properties']['title'] for s in meta.get('sheets', [])}
    except Exception as e:
        return {"success": False, "error": f"スプレッドシート取得エラー: {e}", "added": 0, "logs": []}

    logs = []
    total_added = 0

    by_type = {}
    for r in uploaded_rows:
        by_type.setdefault(r.get('type'), []).append(r)

    for ctype, rows in by_type.items():
        gid = FOLDER_MGMT_GID.get(ctype)
        title = gid_to_title.get(gid)
        if not title:
            logs.append(f"⚠️ 種別 {ctype}: タブ(gid={gid})が見つからずスキップ")
            continue
        try:
            # 既存ファイル名（B列）で重複排除
            # 【重要】書込位置はB列（ファイル名）の実データ末尾を基準にする。
            # このシートはA列のNo.だけ実データより下まで先埋めされているタブがあり
            # （例: 単品タブはB列5.4万行に対しA列7万行）、A列基準やappend APIだと
            # 転記が実データから大きく離れた行に飛んでしまうため。
            b_col = sheets.values().get(
                spreadsheetId=FOLDER_MGMT_SPREADSHEET_ID, range=f"'{title}'!B:B"
            ).execute().get('values', [])
            existing_names = set(str(x[0]).strip() for x in b_col if x and str(x[0]).strip())
            b_end = len(b_col)               # B列実データの最終行（1始まり。行1=ヘッダー）

            new_values = []
            next_no = b_end                  # No.は「行番号-1」の連番（行2=No.1）
            for r in rows:
                cno = str(r.get('comic_no', '')).strip()
                if not cno or cno in existing_names:
                    if cno:
                        logs.append(f"⏭️ {title}: {cno} は既存のためスキップ")
                    continue
                existing_names.add(cno)
                new_values.append([
                    next_no,                              # A: No.
                    cno,                                  # B: ファイル名
                    "コミック",                            # C: カテゴリ1
                    FOLDER_MGMT_CAT2.get(ctype, ctype),   # D: カテゴリ2
                    str(r.get('subfolder', '')).strip(),  # E: カテゴリ3（サブフォルダ）
                ])
                next_no += 1

            if not new_values:
                continue

            # B列実データ末尾の直下へ書き込む（A列先埋め領域は同じ連番で上書きされるだけなので無害）
            dst_start_row = b_end + 1                         # 1始まり
            dst_end_row = dst_start_row + len(new_values) - 1
            sheets.values().update(
                spreadsheetId=FOLDER_MGMT_SPREADSHEET_ID,
                range=f"'{title}'!A{dst_start_row}:E{dst_end_row}",
                valueInputOption="USER_ENTERED",
                body={"values": new_values},
            ).execute()

            # F:H の数式を直前の実データ行から複製（VLOOKUP参照を自動調整）
            if b_end >= 2:
                sheets.batchUpdate(
                    spreadsheetId=FOLDER_MGMT_SPREADSHEET_ID,
                    body={"requests": [{
                        "copyPaste": {
                            "source": {"sheetId": gid, "startRowIndex": b_end - 1, "endRowIndex": b_end,
                                       "startColumnIndex": 5, "endColumnIndex": 8},
                            "destination": {"sheetId": gid, "startRowIndex": dst_start_row - 1, "endRowIndex": dst_end_row,
                                            "startColumnIndex": 5, "endColumnIndex": 8},
                            "pasteType": "PASTE_FORMULA",
                        }
                    }]},
                ).execute()
            else:
                logs.append(f"⚠️ {title}: ディレクトリ列(F:H)の数式複製をスキップ（複製元データ行なし）")

            total_added += len(new_values)
            logs.append(f"✅ {title}: {len(new_values)}件追記")
        except Exception as e:
            logs.append(f"❌ {title}: 追記エラー: {e}")

    return {"success": True, "added": total_added, "logs": logs}


@st.cache_data(ttl=300, show_spinner=False)
def get_folder_files(folder_id: int, max_retries: int = 3):
    """指定フォルダ内の画像一覧を取得（リトライ機能付き）"""
    url = f"{BASE_URL}/cabinet/folder/files/get"
    headers = get_auth_header()

    all_files = []
    offset = 1  # 1始まり（ページ番号）
    limit = 100  # APIの上限は100件

    while True:
        params = {"folderId": folder_id, "offset": offset, "limit": limit}

        # リトライ処理
        for retry in range(max_retries):
            try:
                response = requests.get(url, headers=headers, params=params, timeout=30)
            except requests.exceptions.RequestException as e:
                if retry < max_retries - 1:
                    time.sleep(2)  # 2秒待ってリトライ
                    continue
                return None, f"接続エラー: {str(e)}"

            if response.status_code == 200:
                break  # 成功
            elif response.status_code == 403 and retry < max_retries - 1:
                time.sleep(3)  # 403の場合は3秒待ってリトライ
                continue
            else:
                if retry == max_retries - 1:
                    return None, f"エラー: {response.status_code}"

        try:
            root = ET.fromstring(response.text)
        except ET.ParseError as e:
            return None, f"XMLパースエラー: {str(e)}"

        system_status = root.findtext('.//systemStatus', '')
        if system_status != 'OK':
            message = root.findtext('.//message', 'Unknown error')
            return None, f"APIエラー: {message}"

        files = root.findall('.//file')

        for f in files:
            all_files.append({
                'FileId': f.findtext('FileId', ''),
                'FileName': f.findtext('FileName', ''),
                'FileUrl': f.findtext('FileUrl', ''),
                'FilePath': f.findtext('FilePath', ''),
                'FileSize': f.findtext('FileSize', ''),
                'TimeStamp': f.findtext('TimeStamp', ''),
            })

        # 取得件数がlimit未満なら終了（最終ページ）
        if len(files) < limit:
            break
        offset += 1  # 次のページへ
        time.sleep(0.3)

    return all_files, None


def search_image_by_name(file_name: str):
    """画像名で検索"""
    url = f"{BASE_URL}/cabinet/files/search"
    headers = get_auth_header()
    params = {"fileName": file_name}

    response = requests.get(url, headers=headers, params=params)

    if response.status_code == 200:
        root = ET.fromstring(response.text)
        files = root.findall('.//file')

        results = []
        for f in files:
            results.append({
                'FileId': f.findtext('FileId', ''),
                'FileName': f.findtext('FileName', ''),
                'FileUrl': f.findtext('FileUrl', ''),
                'FolderName': f.findtext('FolderName', ''),
                'FolderPath': f.findtext('FolderPath', ''),
            })
        return results
    return []


def is_exact_match(file_name: str, comic_no: str) -> bool:
    """ファイル名がコミックNoと完全一致するかチェック（拡張子除く）"""
    # 拡張子を除去
    name_without_ext = file_name.rsplit('.', 1)[0] if '.' in file_name else file_name
    # 完全一致のみ
    return name_without_ext == comic_no


def check_comic_images(comic_numbers: list, progress_bar=None, status_text=None, typed_comics: dict = None):
    """コミックNoリストの画像存在チェック（DB参照版 - 高速）

    検索対象は CHECK_TARGET_FOLDERS の各パスprefix配下のみ
    （例: /comic/comic-set 配下なら、セット本体・セット1・セット2などすべて含む）。
    全く別のフォルダ（例: /other）は対象外。

    Args:
        comic_numbers: フラットなコミックNoリスト（typed_comics 未指定時に使用）。
        typed_comics: {種別ラベル: [コミックNo, ...]} - 指定時は種別ごとに対応パスで検索。
                      種別ラベルは CHECK_TARGET_FOLDERS のキー（"セット品" / "単品" / "予約"）。
    """
    results = []

    # DBから全画像データを取得（1回だけ）
    if status_text:
        status_text.text("DBからデータを読み込み中...")
    if progress_bar:
        progress_bar.progress(0.1)

    all_images, _ = load_images_from_db()

    if not all_images:
        return None

    if progress_bar:
        progress_bar.progress(0.3)

    if status_text:
        status_text.text("検索インデックスを作成中...")

    # 種別別インデックス: {type_label: {comic_no(ext除く): [img, ...]}}
    # folder_path のprefixで種別を判定し、対象外画像は一切インデックス化しない
    def classify(folder_path: str) -> str | None:
        """folder_pathから種別ラベルを判定。対象外なら None。"""
        if not folder_path:
            return None
        for label, prefix in CHECK_TARGET_FOLDERS.items():
            # 完全一致 or prefix配下（サブフォルダ: /comic/comic-set/sub1）
            if folder_path == prefix or folder_path.startswith(prefix + '/'):
                return label
        return None

    index_by_type: dict = {label: {} for label in CHECK_TARGET_FOLDERS.keys()}
    for img in all_images:
        folder_path = (img.get('FolderPath') or '').strip()
        type_label = classify(folder_path)
        if not type_label:
            continue
        file_name = img.get('FileName', '')
        name_without_ext = file_name.rsplit('.', 1)[0] if '.' in file_name else file_name
        index_by_type[type_label].setdefault(name_without_ext, []).append(img)

    if progress_bar:
        progress_bar.progress(0.5)

    if status_text:
        status_text.text("チェック中...")

    # 検索タスクを「(種別, コミックNo)」の形に正規化
    tasks = []
    if typed_comics:
        for type_label, comics in typed_comics.items():
            if type_label not in index_by_type:
                continue
            for cno in comics:
                tasks.append((type_label, cno))
    else:
        # 種別指定なし: 全対象種別を横断検索
        for cno in comic_numbers:
            tasks.append((None, cno))

    total = len(tasks) or 1

    for i, (type_label, comic_no) in enumerate(tasks):
        comic_no_str = str(comic_no).strip()
        matched_imgs = []

        if type_label:
            # 指定種別のみを検索
            type_index = index_by_type.get(type_label, {})
            if comic_no_str in type_index:
                matched_imgs = type_index[comic_no_str]
        else:
            # 全対象種別を横断検索
            for label in index_by_type:
                if comic_no_str in index_by_type[label]:
                    matched_imgs.extend(index_by_type[label][comic_no_str])

        if matched_imgs:
            for img in matched_imgs:
                results.append({
                    'コミックNo': comic_no,
                    '種別': type_label or '-',
                    '存在': '✅ あり',
                    'ファイル名': img.get('FileName', ''),
                    'フォルダ': img.get('FolderName', ''),
                    'URL': img.get('FileUrl', ''),
                })
        else:
            results.append({
                'コミックNo': comic_no,
                '種別': type_label or '-',
                '存在': '❌ なし',
                'ファイル名': '-',
                'フォルダ': '-',
                'URL': '-',
            })

        if progress_bar and (i + 1) % 100 == 0:
            progress_bar.progress(0.5 + 0.5 * (i + 1) / total)

    if progress_bar:
        progress_bar.progress(1.0)

    return results


# 認証情報チェック
if not SERVICE_SECRET or not LICENSE_KEY:
    st.error("⚠️ RMS API認証情報が設定されていません。Streamlit Secretsに設定してください。")
    st.stop()


# サイドバー：モード切替
with st.sidebar:
    st.title("🖼️ R-Cabinet")
    st.caption(f"v{APP_VERSION}")

    st.markdown("<br>", unsafe_allow_html=True)

    mode = st.radio(
        "機能を選択",
        ["🎨 クリエイティブスタジオ", "🛰️ R-Cabi構成把握", "🏗️ R-Cabiフォルダ制作", "🖌️ 商品画像加工", "☁️ コピー：Local⇒R-Cabi", "💾 コピー：R-Cabi⇒Local", "🔁 コピー：R-Cabi⇒R-Cabi"],
        label_visibility="collapsed"
    )

    st.markdown("<br>", unsafe_allow_html=True)
    st.divider()
    st.markdown("<br>", unsafe_allow_html=True)

# モード切替直後に即rerunして前ページのDOM残像をクリア
# （切替後の最初のrunでは重い処理をせず、2回目のrunで本体を描画する）
if st.session_state.get("_last_mode") != mode:
    st.session_state["_last_mode"] = mode
    st.rerun()


# ============================================================
# 画像ワークフロー（統合モード）のカスタムCSS
# ============================================================
WORKFLOW_CSS = """
<style>
/* ステップナビゲーション */
.workflow-nav {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 1.5rem 2rem;
    background: linear-gradient(135deg, #f8fafc 0%, #f1f5f9 100%);
    border: 1px solid #e2e8f0;
    border-radius: 16px;
    margin-bottom: 2rem;
    box-shadow: 0 4px 16px rgba(15, 23, 42, 0.06);
    position: relative;
    overflow: hidden;
}

.workflow-nav::before {
    content: '';
    position: absolute;
    top: 0;
    left: 0;
    right: 0;
    height: 3px;
    background: linear-gradient(90deg, #a5b4fc, #c4b5fd, #f5d0fe);
}

.step-item {
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 0.5rem;
    flex: 1;
    position: relative;
    z-index: 1;
}

.step-circle {
    width: 48px;
    height: 48px;
    border-radius: 50%;
    display: flex;
    align-items: center;
    justify-content: center;
    font-weight: 700;
    font-size: 1.1rem;
    transition: all 0.3s ease;
}

.step-circle.completed {
    background: linear-gradient(135deg, #00d9a5 0%, #00b894 100%);
    color: white;
    box-shadow: 0 4px 15px rgba(0, 217, 165, 0.4);
}

.step-circle.active {
    color: white;
    transform: scale(1.1);
    animation: pulse 2s infinite;
    --pulse-color: rgba(129, 140, 248, 0.45);
}

.step-circle.pending {
    background: #ffffff;
    color: #94a3b8;
    border: 2px solid #e2e8f0;
}

/* パレット風：各ステップ固有のパステルカラー */
/* ① 不足特定 — Rose */
.step-1 .step-circle.active {
    background: linear-gradient(135deg, #fda4af 0%, #f472b6 100%);
    --pulse-color: rgba(244, 114, 182, 0.45);
}
.step-1 .step-circle.pending {
    background: #fff1f5;
    color: #db2777;
    border-color: #fbcfe8;
}

/* ② JAN取得 — Amber */
.step-2 .step-circle.active {
    background: linear-gradient(135deg, #fcd34d 0%, #fbbf24 100%);
    --pulse-color: rgba(251, 191, 36, 0.45);
}
.step-2 .step-circle.pending {
    background: #fffbeb;
    color: #d97706;
    border-color: #fde68a;
}

/* ③ 画像取得 — Mint */
.step-3 .step-circle.active {
    background: linear-gradient(135deg, #86efac 0%, #4ade80 100%);
    --pulse-color: rgba(74, 222, 128, 0.45);
}
.step-3 .step-circle.pending {
    background: #f0fdf4;
    color: #059669;
    border-color: #bbf7d0;
}

/* ④ 準備 — Sky */
.step-4 .step-circle.active {
    background: linear-gradient(135deg, #7dd3fc 0%, #38bdf8 100%);
    --pulse-color: rgba(56, 189, 248, 0.45);
}
.step-4 .step-circle.pending {
    background: #f0f9ff;
    color: #0284c7;
    border-color: #bae6fd;
}

/* ⑤ アップロード — Lavender */
.step-5 .step-circle.active {
    background: linear-gradient(135deg, #c4b5fd 0%, #a78bfa 100%);
    --pulse-color: rgba(167, 139, 250, 0.45);
}
.step-5 .step-circle.pending {
    background: #faf5ff;
    color: #7c3aed;
    border-color: #ddd6fe;
}

@keyframes pulse {
    0%, 100% { box-shadow: 0 4px 16px var(--pulse-color); }
    50% { box-shadow: 0 4px 28px var(--pulse-color); }
}

.step-label {
    font-size: 0.75rem;
    color: #64748b;
    text-align: center;
    max-width: 80px;
}

.step-label.active {
    color: #1e293b;
    font-weight: 600;
}

.step-connector {
    flex: 0.5;
    height: 3px;
    background: #e2e8f0;
    position: relative;
    margin-top: -24px;
}

.step-connector.completed {
    background: linear-gradient(90deg, #00d9a5, #00b894);
}

/* ステップコンテンツカード */
.step-card {
    background: linear-gradient(145deg, #ffffff 0%, #f8f9fa 100%);
    border-radius: 16px;
    padding: 2rem;
    margin-bottom: 1.5rem;
    box-shadow: 0 4px 20px rgba(0, 0, 0, 0.08);
    border: 1px solid rgba(0, 0, 0, 0.05);
}

.step-card-header {
    display: flex;
    align-items: center;
    gap: 1rem;
    margin-bottom: 1.5rem;
    padding-bottom: 1rem;
    border-bottom: 2px solid #f0f0f0;
}

.step-card-icon {
    width: 56px;
    height: 56px;
    border-radius: 14px;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 1.5rem;
    background: #eef2ff;
    color: #6366f1;
    box-shadow: 0 2px 8px rgba(99, 102, 241, 0.15);
}

.step-card-title {
    font-size: 1.4rem;
    font-weight: 700;
    color: #1a1a2e;
    margin: 0;
}

.step-card-desc {
    font-size: 0.9rem;
    color: #666;
    margin: 0;
}

/* アクションボタン */
.action-btn-primary {
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    color: white;
    border: none;
    padding: 0.8rem 2rem;
    border-radius: 12px;
    font-weight: 600;
    cursor: pointer;
    transition: all 0.3s ease;
    box-shadow: 0 4px 15px rgba(102, 126, 234, 0.3);
}

.action-btn-primary:hover {
    transform: translateY(-2px);
    box-shadow: 0 6px 20px rgba(102, 126, 234, 0.4);
}

/* 結果サマリーカード */
.result-card {
    background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%);
    border-radius: 12px;
    padding: 1.2rem;
    text-align: center;
    border: 1px solid rgba(0, 0, 0, 0.05);
}

.result-card.success {
    background: linear-gradient(135deg, #d4edda 0%, #c3e6cb 100%);
    border-color: rgba(40, 167, 69, 0.2);
}

.result-card.warning {
    background: linear-gradient(135deg, #fff3cd 0%, #ffeeba 100%);
    border-color: rgba(255, 193, 7, 0.2);
}

.result-card.error {
    background: linear-gradient(135deg, #f8d7da 0%, #f5c6cb 100%);
    border-color: rgba(220, 53, 69, 0.2);
}

.result-value {
    font-size: 2rem;
    font-weight: 700;
    color: #1a1a2e;
}

.result-label {
    font-size: 0.8rem;
    color: #666;
    text-transform: uppercase;
    letter-spacing: 0.5px;
}

/* プログレスバー */
.progress-container {
    background: rgba(0, 0, 0, 0.05);
    border-radius: 10px;
    height: 12px;
    overflow: hidden;
    margin: 1rem 0;
}

.progress-bar {
    height: 100%;
    border-radius: 10px;
    background: linear-gradient(90deg, #667eea, #764ba2);
    transition: width 0.3s ease;
}

/* ログエリア */
.log-area {
    background: #1a1a2e;
    border-radius: 12px;
    padding: 1rem;
    max-height: 300px;
    overflow-y: auto;
    font-family: 'JetBrains Mono', 'Fira Code', monospace;
    font-size: 0.85rem;
}

.log-entry {
    padding: 0.3rem 0;
    border-bottom: 1px solid rgba(255, 255, 255, 0.05);
}

.log-entry.success { color: #00d9a5; }
.log-entry.error { color: #ff6b6b; }
.log-entry.info { color: #74b9ff; }

</style>
"""


def render_workflow_step_nav(current_step: int, completed_steps: list):
    """ワークフローのステップナビゲーションを描画"""
    steps = [
        ("①", "不足特定"),
        ("②", "JAN取得"),
        ("③", "画像取得"),
        ("④", "アップロード")
    ]

    html = '<div class="workflow-nav">'

    for i, (num, label) in enumerate(steps):
        step_num = i + 1
        if step_num in completed_steps:
            status = "completed"
            icon = "✓"
        elif step_num == current_step:
            status = "active"
            icon = num
        else:
            status = "pending"
            icon = num

        label_class = "active" if step_num == current_step else ""

        html += f'''
        <div class="step-item step-{step_num}">
            <div class="step-circle {status}">{icon}</div>
            <div class="step-label {label_class}">{label}</div>
        </div>
        '''

        # コネクター（最後以外）
        if i < len(steps) - 1:
            conn_status = "completed" if step_num in completed_steps else ""
            html += f'<div class="step-connector {conn_status}"></div>'

    html += '</div>'
    return html


# メインコンテンツ
if mode == "🎨 クリエイティブスタジオ":
    st.markdown(WORKFLOW_CSS, unsafe_allow_html=True)

    st.title("🎨 クリエイティブスタジオ")
    st.markdown("不足画像の特定から楽天・ヤフーへのアップロードまで、一気通貫で処理します。")

    # セッション状態の初期化
    if "workflow_step" not in st.session_state:
        st.session_state.workflow_step = 1
    if "workflow_completed" not in st.session_state:
        st.session_state.workflow_completed = []
    if "workflow_data" not in st.session_state:
        st.session_state.workflow_data = {}

    current_step = st.session_state.workflow_step
    completed_steps = st.session_state.workflow_completed

    # ステップナビゲーション
    st.markdown(render_workflow_step_nav(current_step, completed_steps), unsafe_allow_html=True)

    # ステップ選択（手動でジャンプ可能）
    with st.expander("ステップを直接選択", expanded=False):
        step_options = {
            "① 不足特定": 1,
            "② JAN取得": 2,
            "③ 画像取得": 3,
            "④ アップロード": 4
        }
        selected = st.selectbox(
            "移動先",
            list(step_options.keys()),
            index=current_step - 1,
            label_visibility="collapsed"
        )
        if st.button("移動"):
            st.session_state.workflow_step = step_options[selected]
            st.rerun()

    st.divider()

    # ============================================================
    # Step 1: 不足特定
    # ============================================================
    if current_step == 1:
        st.markdown("""
        <div class="step-card">
            <div class="step-card-header">
                <div class="step-card-icon">🔍</div>
                <div>
                    <p class="step-card-title">Step ① 不足特定</p>
                    <p class="step-card-desc">R-Cabinetに存在しない画像を特定します</p>
                </div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        # 入力方法の選択
        input_method = st.radio(
            "入力方法",
            ["出品シートExcel", "テキスト入力"],
            horizontal=True
        )

        # 既存も再取得モード（全種別・両入力モード共通）
        # はちみつ書店移行で帯・追加画像を差し替えるため、存在チェックが「存在あり」でも
        # 入力した全コミックNoを画像取得＋加工の対象にする。ON時は不足0件でもStep③のボタンが押せる。
        force_regen_mode = st.checkbox(
            "🔄 既存も再取得（存在ありも全種別を対象にする）",
            key="step1_force_regen",
            help=(
                "ON: 入力した全コミックNo（セット・単品・予約）を、存在チェックの結果に関わらず"
                "画像取得＋加工の対象にします。全部『存在あり』でもStep③『画像取得開始』が押せます。"
                "はちみつ書店向けに帯・追加画像を差し替えてYahoo ZIPを作り直す用途。\n"
                "OFF: 今まで通り『存在なし（不足）』のみ対象。\n"
                "※ トグルを変えたら『チェック実行』を押し直してください（実行時点の設定が反映されます）。"
            ),
        )

        comic_numbers = []
        # 予約「最新刊取得」モード（テキスト入力時のみ有効。Excelは常にOFF=不足特定）
        yoyaku_force_latest_mode = False

        # 種別ごとのコミックNoリスト（ファイル間で集約、重複は後で除去）
        typed_comics_raw = {"セット品": [], "単品": [], "予約": []}
        # 予約のJAN指定 {comic_no: jan}（Excel=C列 / テキスト=「コミックNo,JAN」）
        yoyaku_jan_map = {}
        yoyaku_jan_problems = []

        if input_method == "出品シートExcel":
            st.info(
                "**出品シートExcelをアップロード（複数可）**\n\n"
                "- セット品 → A列: 商品コード ／ D列: コミックNo\n"
                "- 単品 → A列: 商品コード ／ E列: コミックNo\n"
                "- 予約 → A列: 商品コード ／ C列: JAN（この巻の表紙を取得） ／ D列: コミックNo\n\n"
                "各ファイルの **Sheet1** が読み込まれます。Step④のヤフーマッピングにも自動連携されます。\n\n"
                "🔍 存在チェック対象フォルダ: **セット** / **単品** / **予約** のみ（他フォルダ・サブフォルダは対象外）"
            )
            excel_files = st.file_uploader("出品シートExcel", type=['xlsx', 'xls'], key="step1_excel", accept_multiple_files=True)

            if excel_files:
                yahoo_files_data = []  # ヤフー連携用
                # ラベル → yahoo type の変換
                yahoo_type_map = {"セット品": "set", "単品": "tanpin", "予約": "yoyaku"}

                for idx, excel_file in enumerate(excel_files):
                    file_type = st.radio(
                        f"📄 {excel_file.name}",
                        ["セット品", "単品", "予約"],
                        horizontal=True,
                        key=f"step1_ftype_{idx}"
                    )

                    try:
                        df = pd.read_excel(excel_file, sheet_name=0, header=None)
                        excel_file.seek(0)
                        file_bytes = excel_file.read()

                        # 単品のみE列、それ以外（セット品・予約）はD列
                        col_idx = 4 if file_type == "単品" else 3
                        for i in range(len(df)):
                            try:
                                cno = str(df.iloc[i, col_idx]).strip().replace('.0', '')
                                if cno and cno != 'nan' and cno.replace('_', '').isdigit():
                                    typed_comics_raw[file_type].append(cno)
                                    if file_type == "予約":
                                        # C列のJAN（取得したい巻の表紙）。読めない値は未指定扱い
                                        raw_jan = df.iloc[i, 2] if len(df.columns) > 2 else None
                                        jan = normalize_input_jan(raw_jan)
                                        if jan:
                                            prev_jan = yoyaku_jan_map.get(cno)
                                            if prev_jan and prev_jan != jan:
                                                yoyaku_jan_problems.append(
                                                    f"{cno}（JANが複数: {prev_jan} / {jan} → 先の行を採用）")
                                            else:
                                                yoyaku_jan_map[cno] = jan
                                        elif normalize_jan_code(raw_jan):
                                            yoyaku_jan_problems.append(
                                                f"{cno}（C列「{normalize_jan_code(raw_jan)}」がJANとして読めません）")
                            except:
                                continue
                        yahoo_files_data.append({'bytes': file_bytes, 'type': yahoo_type_map[file_type]})

                        st.caption(f"→ {len(df)}行 / コミックNo抽出済み")

                    except Exception as e:
                        st.error(f"{excel_file.name} 読み込みエラー: {e}")

                # 種別ごとにユニーク化（順序保持）
                typed_comics_unique = {
                    t: list(dict.fromkeys(v)) for t, v in typed_comics_raw.items()
                }
                total_unique = sum(len(v) for v in typed_comics_unique.values())

                if total_unique:
                    st.info(
                        f"合計: {total_unique}件 "
                        f"（セット: {len(typed_comics_unique['セット品'])}件, "
                        f"単品: {len(typed_comics_unique['単品'])}件, "
                        f"予約: {len(typed_comics_unique['予約'])}件）"
                    )
                    # 元行数と差があれば注意表示
                    raw_total = sum(len(v) for v in typed_comics_raw.values())
                    if raw_total != total_unique:
                        st.caption(f"※ 元の抽出行数 {raw_total}件 から重複 {raw_total - total_unique}件 を除去")

                # 後続処理に渡す
                comic_numbers = [c for v in typed_comics_unique.values() for c in v]
                st.session_state.workflow_data['typed_comics'] = typed_comics_unique
                st.session_state.workflow_data['yahoo_excel_files'] = yahoo_files_data
                st.session_state.workflow_data['yoyaku_jan'] = yoyaku_jan_map
                _render_yoyaku_jan_status(typed_comics_unique.get('予約', []), yoyaku_jan_map, yoyaku_jan_problems)
        else:
            # テキスト入力（種別ごとに独立したテキストエリア。空欄の種別はスキップ）
            st.caption(
                "🔍 存在チェック対象フォルダ: **セット** / **単品** / **予約** のみ（他フォルダ・サブフォルダは対象外）／ "
                "各エリアに改行区切りでコミックNoを入力。使わない種別は空欄のままでOK。"
            )
            text_cols = st.columns(3)
            text_inputs = {}
            placeholders = {
                "セット品": "123456\n234567",
                "単品": "19763_003\n19763_004",
                "予約": "345678,9784088845678\n456789,9784065412345",
            }
            labels = {
                "セット品": "セット品（改行区切り）",
                "単品": "単品（改行区切り）",
                "予約": "予約（1行に「コミックNo,JAN」）",
            }
            for col, type_label in zip(text_cols, ["セット品", "単品", "予約"]):
                with col:
                    text_inputs[type_label] = st.text_area(
                        labels[type_label],
                        height=180,
                        placeholder=placeholders[type_label],
                        key=f"step1_text_{type_label}",
                    )
                    if type_label == "予約":
                        yoyaku_force_latest_mode = st.checkbox(
                            "🔄 最新刊取得（存在しても上書き）",
                            key="step1_yoyaku_latest",
                            help=(
                                "ON: 入力した予約を存在チェックに関わらず全て対象にし、"
                                "指定したJANの表紙（JAN未指定は最新巻）を取得して同名で上書きします（楽天は既存フォルダに上書き）。\n"
                                "OFF: 今まで通り不足分のみ。"
                            ),
                        )

            # 種別ごとにユニーク化（順序保持）
            typed_comics_text = {"セット品": [], "単品": [], "予約": []}
            for type_label, raw in text_inputs.items():
                if not raw:
                    continue
                if type_label == "予約":
                    nums, yoyaku_jan_map, yoyaku_jan_problems = parse_yoyaku_text_lines(raw)
                    typed_comics_text[type_label] = nums
                    continue
                nums = [line.strip() for line in raw.split('\n') if line.strip()]
                typed_comics_text[type_label] = list(dict.fromkeys(nums))
            st.session_state.workflow_data['yoyaku_jan'] = yoyaku_jan_map
            _render_yoyaku_jan_status(typed_comics_text.get('予約', []), yoyaku_jan_map, yoyaku_jan_problems)

            total_unique = sum(len(v) for v in typed_comics_text.values())
            if total_unique:
                st.info(
                    f"合計: {total_unique}件 "
                    f"（セット: {len(typed_comics_text['セット品'])}件, "
                    f"単品: {len(typed_comics_text['単品'])}件, "
                    f"予約: {len(typed_comics_text['予約'])}件）"
                )
                comic_numbers = [c for v in typed_comics_text.values() for c in v]
                st.session_state.workflow_data['typed_comics'] = typed_comics_text

        col1, col2 = st.columns([1, 1])
        with col1:
            if st.button("🔍 チェック実行", type="primary", disabled=not comic_numbers):
                progress = st.progress(0)
                status = st.empty()

                typed_comics_for_check = st.session_state.workflow_data.get('typed_comics')
                results = check_comic_images(
                    comic_numbers,
                    progress,
                    status,
                    typed_comics=typed_comics_for_check,
                )

                progress.empty()
                status.empty()

                if results:
                    st.session_state.workflow_data['check_results'] = results
                    # 予約・最新刊取得モード: 対象の予約コミックNoを記録
                    # （存在しても③で最新巻を取得し、④で同名上書きする対象）
                    if yoyaku_force_latest_mode:
                        _tc = st.session_state.workflow_data.get('typed_comics', {})
                        st.session_state.workflow_data['yoyaku_force_latest'] = list(_tc.get('予約', []))
                    else:
                        st.session_state.workflow_data['yoyaku_force_latest'] = []
                    # 既存も再取得モード: ONなら入力した全種別のコミックNoを force_regen に記録
                    # （存在ありでもStep②のアップロード／Step③の画像取得対象に含める）
                    if force_regen_mode:
                        _tc = st.session_state.workflow_data.get('typed_comics', {}) or {}
                        st.session_state.workflow_data['force_regen'] = {
                            'set': list(_tc.get('セット品', [])),
                            'tanpin': list(_tc.get('単品', [])),
                            'yoyaku': list(_tc.get('予約', [])),
                        }
                    else:
                        st.session_state.workflow_data['force_regen'] = {'set': [], 'tanpin': [], 'yoyaku': []}
                    # 不足リストが更新されたので、下流のキャッシュ/アップロード済フラグを無効化
                    st.session_state.workflow_data['missing_uploaded'] = False
                    st.session_state.workflow_data.pop('missing_from_github', None)
                    # CSV取得キャッシュも無効化（次回取得時に最新を取りに行く）
                    try:
                        fetch_github_csv_bytes.clear()
                    except Exception:
                        pass
                    st.session_state['csv_cache_bust'] = st.session_state.get('csv_cache_bust', 0) + 1
                    exists_count = len([r for r in results if r['存在'] == '✅ あり'])
                    missing_count = len([r for r in results if r['存在'] == '❌ なし'])

                    cols = st.columns(3)
                    cols[0].metric("総数", len(results))
                    cols[1].metric("存在あり", exists_count)
                    cols[2].metric("存在なし", missing_count)

                    if missing_count > 0:
                        st.success(f"不足画像 {missing_count}件 を特定しました")
                else:
                    st.error("DBにデータがありません")

        # 結果がある場合
        if 'check_results' in st.session_state.workflow_data:
            results = st.session_state.workflow_data['check_results']
            exists_items = [r for r in results if r['存在'] == '✅ あり']
            # RECフォルダを除外した画像
            exists_items_no_rec = [r for r in exists_items if 'REC' not in (r.get('フォルダ', '') or '').upper()]
            missing = [r for r in results if r['存在'] == '❌ なし']

            # 存在あり画像のダウンロード
            if exists_items:
                rec_count = len(exists_items) - len(exists_items_no_rec)
                if exists_items_no_rec:
                    if rec_count > 0:
                        expander_label = f"📦 存在あり画像をダウンロード（{len(exists_items_no_rec)}件、REC {rec_count}件除外）"
                    else:
                        expander_label = f"📦 存在あり画像をダウンロード（{len(exists_items_no_rec)}件）"
                else:
                    expander_label = f"📦 存在あり画像（{len(exists_items)}件すべてRECフォルダ）"
                with st.expander(expander_label):
                    if 'wf_rcab_dl_result' not in st.session_state:
                        st.session_state.wf_rcab_dl_result = None

                    if not exists_items_no_rec:
                        st.info("REC除外後の対象が0件のためダウンロードできません")

                    if st.button("🖼️ R-Cabinetから画像を取得", type="primary", key="wf_rcab_dl_btn", disabled=not exists_items_no_rec):
                        _zipfile = get_zipfile()
                        progress = st.progress(0)
                        status = st.empty()
                        session = requests.Session()

                        downloaded = []
                        failed = []
                        for i, item in enumerate(exists_items_no_rec):
                            comic_no = str(item['コミックNo'])
                            url = item.get('URL', '')
                            folder = item.get('フォルダ', '')
                            file_name = item.get('ファイル名', '') or f"{comic_no}.jpg"
                            if '.' not in file_name:
                                file_name = f"{file_name}.jpg"

                            status.text(f"ダウンロード中: {comic_no} ({i+1}/{len(exists_items_no_rec)})")
                            progress.progress((i + 1) / len(exists_items_no_rec))

                            if not url or url == '-':
                                failed.append(comic_no)
                                continue
                            try:
                                resp = session.get(url, timeout=15)
                                if resp.status_code == 200 and len(resp.content) > 100:
                                    downloaded.append({
                                        'comic_no': comic_no,
                                        'file_name': file_name,
                                        'folder': folder,
                                        'data': resp.content,
                                    })
                                else:
                                    failed.append(comic_no)
                            except Exception:
                                failed.append(comic_no)

                        progress.empty()
                        status.empty()
                        st.session_state.wf_rcab_dl_result = {'downloaded': downloaded, 'failed': failed}
                        st.rerun()

                    if st.session_state.wf_rcab_dl_result:
                        dl_result = st.session_state.wf_rcab_dl_result
                        downloaded = dl_result['downloaded']
                        failed = dl_result['failed']

                        st.success(f"取得完了: {len(downloaded)}件成功" + (f", {len(failed)}件失敗" if failed else ""))

                        if downloaded:
                            _zipfile = get_zipfile()
                            dl_cols = st.columns(2)

                            with dl_cols[0]:
                                buf_flat = BytesIO()
                                with _zipfile.ZipFile(buf_flat, 'w', _zipfile.ZIP_DEFLATED) as zf:
                                    for img in downloaded:
                                        zf.writestr(img['file_name'], img['data'])
                                buf_flat.seek(0)
                                st.download_button(
                                    label=f"📦 フラットZIP（{len(downloaded)}件）",
                                    data=buf_flat,
                                    file_name="rcabinet_images_flat.zip",
                                    mime="application/zip",
                                    key="wf_rcab_dl_flat"
                                )
                                st.caption("全画像を直下に配置")

                            with dl_cols[1]:
                                buf_folder = BytesIO()
                                with _zipfile.ZipFile(buf_folder, 'w', _zipfile.ZIP_DEFLATED) as zf:
                                    for img in downloaded:
                                        folder = img['folder'] if img['folder'] and img['folder'] != '-' else 'その他'
                                        zf.writestr(f"{folder}/{img['file_name']}", img['data'])
                                buf_folder.seek(0)
                                st.download_button(
                                    label=f"📂 フォルダ付きZIP（{len(downloaded)}件）",
                                    data=buf_folder,
                                    file_name="rcabinet_images_by_folder.zip",
                                    mime="application/zip",
                                    key="wf_rcab_dl_folder"
                                )
                                st.caption("R-Cabinetのフォルダ構成を保持")

            if missing:
                st.divider()
                st.markdown("### 不足画像一覧")

                df_missing = pd.DataFrame(missing)
                st.dataframe(df_missing, use_container_width=True, height=200)

                col1, col2 = st.columns([1, 1])
                with col1:
                    if st.button("📤 GitHubにアップロード", type="secondary"):
                        # 種別（セット品/単品/予約）ごとに分離
                        set_comics = [r['コミックNo'] for r in missing if r.get('種別') == 'セット品']
                        tanpin_comics = [r['コミックNo'] for r in missing if r.get('種別') == '単品']
                        yoyaku_comics = [r['コミックNo'] for r in missing if r.get('種別') == '予約']

                        today = datetime.now(JST).strftime('%Y-%m-%d %H:%M')
                        upload_results = []

                        if set_comics:
                            content = '\n'.join([str(c) for c in set_comics])
                            result = upload_to_github(content, GITHUB_MISSING_CSV_PATH, f"Update missing_comics.csv ({len(set_comics)}件) - {today}")
                            if result.get("success"):
                                upload_results.append(f"セット品: {len(set_comics)}件 ✅")

                        if tanpin_comics:
                            content = '\n'.join([str(c) for c in tanpin_comics])
                            result = upload_to_github(content, GITHUB_MISSING_TANPIN_PATH, f"Update missing_tanpin.csv ({len(tanpin_comics)}件) - {today}")
                            if result.get("success"):
                                upload_results.append(f"単品: {len(tanpin_comics)}件 ✅")

                        if yoyaku_comics:
                            content = '\n'.join([str(c) for c in yoyaku_comics])
                            result = upload_to_github(content, GITHUB_MISSING_YOYAKU_PATH, f"Update missing_yoyaku.csv ({len(yoyaku_comics)}件) - {today}")
                            if result.get("success"):
                                upload_results.append(f"予約: {len(yoyaku_comics)}件 ✅")

                        if upload_results:
                            st.success(", ".join(upload_results))
                            st.session_state.workflow_data['missing_uploaded'] = True

            # 次へ進む（不足ゼロでも進める：ヤフー全量出力・予約最新刊取得のため）
            st.divider()
            if st.button("次へ進む →", type="primary", key="step1_next_btn"):
                if 1 not in st.session_state.workflow_completed:
                    st.session_state.workflow_completed.append(1)
                st.session_state.workflow_step = 2
                st.rerun()

    # ============================================================
    # Step 2: JAN取得
    # ============================================================
    elif current_step == 2:
        st.markdown("""
        <div class="step-card">
            <div class="step-card-header">
                <div class="step-card-icon">📊</div>
                <div>
                    <p class="step-card-title">Step ② JAN取得</p>
                    <p class="step-card-desc">コミックリスターでJAN情報を取得します（GitHub Actions）</p>
                </div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        # 最新の実行履歴を表示
        runs = get_workflow_runs("weekly-comic-lister.yml", limit=3)
        if runs:
            st.markdown("### 実行履歴")
            for run in runs:
                status_icon = "🟢" if run["conclusion"] == "success" else "🔴" if run["conclusion"] == "failure" else "🟡"
                st.write(f"{status_icon} {run['created_at']} - {run['conclusion'] or '実行中'}")

        btn_cols = st.columns([1, 1])
        with btn_cols[0]:
            run_clicked = st.button("📊 CSV生成・取得", type="primary", use_container_width=True)
        with btn_cols[1]:
            reuse_clicked = st.button(
                "♻️ 前回の情報を取得",
                help="GitHub Actionsを起動せず、前回生成済みの is_list.csv / comic_list.csv をそのまま取得します（テスト・再実行用）",
                use_container_width=True,
            )

        if reuse_clicked:
            status_area = st.empty()
            status_area.info("📥 前回のCSVを取得中...")
            is_result = download_from_github(GITHUB_IS_LIST_PATH)
            cl_result = download_from_github(GITHUB_COMIC_LIST_PATH)
            if is_result.get("success") and cl_result.get("success"):
                is_content = is_result["content"]
                if isinstance(is_content, bytes):
                    is_content = is_content.decode('utf-8', errors='replace')
                cl_content = cl_result["content"]
                if isinstance(cl_content, bytes):
                    cl_content = cl_content.decode('utf-8', errors='replace')
                st.session_state.workflow_data['is_list'] = is_content
                st.session_state.workflow_data['comic_list'] = cl_content
                status_area.success("✅ 前回のCSVを取得しました。Step ③に進めます")
            else:
                err_msgs = []
                if not is_result.get("success"):
                    err_msgs.append(f"is_list.csv: {is_result.get('error')}")
                if not cl_result.get("success"):
                    err_msgs.append(f"comic_list.csv: {cl_result.get('error')}")
                status_area.error("CSVのダウンロードに失敗しました / " + " / ".join(err_msgs))

        if run_clicked:
            status_area = st.empty()
            progress_area = st.empty()

            # 1. 不足リストを常にGitHubへアップロード（現在のStep①結果で上書き）
            #    - ステールな前回データがGitHub側に残らないよう、各種別とも空でも上書きする
            check_results = st.session_state.workflow_data.get('check_results', [])
            missing = [r for r in check_results if r.get('存在') == '❌ なし']
            set_comics = [r['コミックNo'] for r in missing if r.get('種別') == 'セット品']
            tanpin_comics = [r['コミックNo'] for r in missing if r.get('種別') == '単品']
            yoyaku_comics = [r['コミックNo'] for r in missing if r.get('種別') == '予約']
            # 予約・最新刊取得: 存在していてもJAN取得対象に含める（is_list.csvに最新巻を反映させる）
            _existing_yoyaku = set(str(c) for c in yoyaku_comics)
            for _yc in st.session_state.workflow_data.get('yoyaku_force_latest', []):
                if str(_yc) not in _existing_yoyaku:
                    yoyaku_comics.append(_yc)
                    _existing_yoyaku.add(str(_yc))
            # 既存も再取得: 存在ありも全種別JAN取得対象に含める（is_list/comic_list生成に反映）
            _fr = st.session_state.workflow_data.get('force_regen', {}) or {}
            _existing_set = set(str(c) for c in set_comics)
            for _c in _fr.get('set', []):
                if str(_c) not in _existing_set:
                    set_comics.append(_c)
                    _existing_set.add(str(_c))
            _existing_tanpin = set(str(c) for c in tanpin_comics)
            for _c in _fr.get('tanpin', []):
                if str(_c) not in _existing_tanpin:
                    tanpin_comics.append(_c)
                    _existing_tanpin.add(str(_c))
            for _c in _fr.get('yoyaku', []):
                if str(_c) not in _existing_yoyaku:
                    yoyaku_comics.append(_c)
                    _existing_yoyaku.add(str(_c))
            today = datetime.now(JST).strftime('%Y-%m-%d %H:%M')
            status_area.info(
                f"📤 不足リストをGitHubにアップロード中... "
                f"(セット品:{len(set_comics)}件 / 単品:{len(tanpin_comics)}件 / 予約:{len(yoyaku_comics)}件)"
            )
            # 完全な空はGitHub APIで失敗する可能性があるため、空時は改行1文字（下流の split('\n') + strip でスキップされる）
            set_content = '\n'.join([str(c) for c in set_comics]) if set_comics else '\n'
            tanpin_content = '\n'.join([str(c) for c in tanpin_comics]) if tanpin_comics else '\n'
            yoyaku_content = '\n'.join([str(c) for c in yoyaku_comics]) if yoyaku_comics else '\n'
            upload_to_github(set_content, GITHUB_MISSING_CSV_PATH, f"Update missing_comics.csv ({len(set_comics)}件) - {today}")
            upload_to_github(tanpin_content, GITHUB_MISSING_TANPIN_PATH, f"Update missing_tanpin.csv ({len(tanpin_comics)}件) - {today}")
            upload_to_github(yoyaku_content, GITHUB_MISSING_YOYAKU_PATH, f"Update missing_yoyaku.csv ({len(yoyaku_comics)}件) - {today}")
            st.session_state.workflow_data['missing_uploaded'] = True

            # 2. GitHub Actionsを起動
            status_area.info("🚀 GitHub Actionsを起動中...")
            result = trigger_github_actions("weekly-comic-lister.yml")
            if not result.get("success"):
                status_area.error(f"エラー: {result.get('error')}")
            else:
                # 3. ワークフロー完了をポーリング（最大5分）
                import time as _time
                max_wait = 300
                poll_interval = 15
                elapsed = 0
                completed = False

                status_area.info("⏳ ワークフロー実行中... 完了まで2〜3分かかります")

                # トリガー直後は少し待つ（新しいrunが作られるまで）
                _time.sleep(5)
                elapsed += 5

                while elapsed < max_wait:
                    _time.sleep(poll_interval)
                    elapsed += poll_interval
                    minutes = elapsed // 60
                    seconds = elapsed % 60
                    time_str = f"{minutes}分{seconds}秒" if minutes > 0 else f"{seconds}秒"
                    progress_area.progress(min(elapsed / max_wait, 0.95), text=f"⏳ ワークフロー実行中... ({time_str}経過)")

                    runs = get_workflow_runs("weekly-comic-lister.yml", limit=1)
                    if not runs:
                        continue
                    run = runs[0]
                    # まだ実行中なら待機を続ける
                    if run.get("status") in ("queued", "in_progress"):
                        continue
                    # 完了した場合
                    if run.get("conclusion") == "success":
                        completed = True
                    break

                progress_area.empty()

                if completed:
                    # 4. 完了後にCSVを自動ダウンロード
                    status_area.info("📥 ワークフロー完了。CSVをダウンロード中...")
                    is_result = download_from_github(GITHUB_IS_LIST_PATH)
                    cl_result = download_from_github(GITHUB_COMIC_LIST_PATH)

                    if is_result.get("success") and cl_result.get("success"):
                        is_content = is_result["content"]
                        if isinstance(is_content, bytes):
                            is_content = is_content.decode('utf-8', errors='replace')
                        cl_content = cl_result["content"]
                        if isinstance(cl_content, bytes):
                            cl_content = cl_content.decode('utf-8', errors='replace')
                        st.session_state.workflow_data['is_list'] = is_content
                        st.session_state.workflow_data['comic_list'] = cl_content
                        status_area.success("✅ CSV生成・取得が完了しました。Step ③に進めます")
                        st.balloons()
                    else:
                        status_area.error("CSVのダウンロードに失敗しました")
                elif elapsed >= max_wait:
                    status_area.warning("⏱️ タイムアウト（5分）しました。完了後に再度ボタンを押してください")
                else:
                    status_area.error("❌ ワークフローが失敗しました")

        # ファイル状態表示
        st.divider()
        st.markdown("### ファイル状態")
        col1, col2 = st.columns(2)
        with col1:
            if st.session_state.workflow_data.get('is_list'):
                st.success("✅ is_list.csv 取得済み")
            else:
                st.warning("⬜ is_list.csv 未取得")
        with col2:
            if st.session_state.workflow_data.get('comic_list'):
                st.success("✅ comic_list.csv 取得済み")
            else:
                st.warning("⬜ comic_list.csv 未取得")

        # 次へ進むボタン
        st.divider()
        col1, col2 = st.columns([1, 1])
        with col1:
            if st.button("← 戻る"):
                st.session_state.workflow_step = 1
                st.rerun()
        with col2:
            files_ready = st.session_state.workflow_data.get('is_list') and st.session_state.workflow_data.get('comic_list')
            if st.button("次へ進む →", type="primary", disabled=not files_ready):
                if 2 not in st.session_state.workflow_completed:
                    st.session_state.workflow_completed.append(2)
                st.session_state.workflow_step = 3
                st.rerun()

    # ============================================================
    # Step 3: 画像取得
    # ============================================================
    elif current_step == 3:
        import os
        st.markdown("""
        <div class="step-card">
            <div class="step-card-header">
                <div class="step-card-icon">🖼️</div>
                <div>
                    <p class="step-card-title">Step ③ 画像取得＋加工</p>
                    <p class="step-card-desc">セット: JANコードで1巻目の画像を取得し、送料無料バッジを合成します（600×600px）</p>
                    <p class="step-card-desc">単品: JANコードで対象巻の画像を取得します。中央配置（600×600px）</p>
                    <p class="step-card-desc">予約: JANコードで最新巻の画像を取得し、送料無料バッジを合成します（600×600px）</p>
                </div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        # --- 入力データの確認 ---
        st.markdown("### 入力データ")

        # 不足リスト（Step ①の結果 or GitHubから取得済み）
        # missing_comics: セット+単品の従来リスト（下流互換用）
        # missing_yoyaku: 予約のcomic_noリスト（新規）
        missing_comics = []
        missing_yoyaku = []
        if 'check_results' in st.session_state.workflow_data:
            missing = [r for r in st.session_state.workflow_data['check_results'] if r['存在'] == '❌ なし']
            for r in missing:
                cno = normalize_jan_code(r['コミックNo'])
                if not cno:
                    continue
                t = r.get('種別', '')
                if t == '予約':
                    missing_yoyaku.append(cno)
                else:
                    missing_comics.append(cno)
        elif st.session_state.workflow_data.get('missing_from_github'):
            gh = st.session_state.workflow_data['missing_from_github']
            if isinstance(gh, dict):
                missing_comics = list(gh.get('set', [])) + list(gh.get('tanpin', []))
                missing_yoyaku = list(gh.get('yoyaku', []))
            else:
                missing_comics = list(gh)

        # 予約・最新刊取得モード: 存在していても対象に含める（最新巻表紙を取得して上書き）
        for _yc in st.session_state.workflow_data.get('yoyaku_force_latest', []):
            _cno = normalize_jan_code(_yc)
            if _cno and _cno not in missing_yoyaku:
                missing_yoyaku.append(_cno)

        # 既存も再取得モード: 存在ありも含めて全種別を対象に加える（はちみつ書店向け再作成）
        _fr = st.session_state.workflow_data.get('force_regen', {}) or {}
        _seen_st = set(str(c) for c in missing_comics)
        for _c in list(_fr.get('set', [])) + list(_fr.get('tanpin', [])):
            _cno = normalize_jan_code(_c)
            if _cno and _cno not in _seen_st:
                missing_comics.append(_cno)
                _seen_st.add(_cno)
        _seen_yy = set(str(c) for c in missing_yoyaku)
        for _c in _fr.get('yoyaku', []):
            _cno = normalize_jan_code(_c)
            if _cno and _cno not in _seen_yy:
                missing_yoyaku.append(_cno)
                _seen_yy.add(_cno)

        total_missing = len(missing_comics) + len(missing_yoyaku)
        col_s1, col_s2, col_s3 = st.columns(3)
        with col_s1:
            if total_missing:
                st.success(f"✅ 不足リスト: {total_missing}件")
            else:
                st.warning("⬜ 不足リスト: なし")
                st.caption("Step ①を実行するか、GitHubから取得してください")
        with col_s2:
            if st.session_state.workflow_data.get('is_list'):
                st.success("✅ is_list.csv 取得済み")
            else:
                st.warning("⬜ is_list.csv 未取得")
        with col_s3:
            if st.session_state.workflow_data.get('comic_list'):
                st.success("✅ comic_list.csv 取得済み")
            else:
                st.warning("⬜ comic_list.csv 未取得")

        # GitHubから取得ボタン群
        need_fetch = (not missing_comics and not missing_yoyaku) or not st.session_state.workflow_data.get('is_list') or not st.session_state.workflow_data.get('comic_list')
        if need_fetch:
            st.divider()
            fetch_cols = st.columns(3)
            with fetch_cols[0]:
                if (not missing_comics and not missing_yoyaku) and st.button("📥 不足リスト取得"):
                    with st.spinner("GitHubから取得中..."):
                        parsed_set = []
                        parsed_tanpin = []
                        parsed_yoyaku = []

                        def _parse_csv_lines(content_bytes, is_set_csv=False):
                            """CSVの各行から comic_no を抽出"""
                            out = []
                            if isinstance(content_bytes, bytes):
                                content_str = content_bytes.decode('utf-8', errors='replace')
                            else:
                                content_str = str(content_bytes)
                            for l in content_str.strip().split('\n'):
                                l = l.strip()
                                if not l:
                                    continue
                                if is_set_csv and ',' in l:
                                    # セット: カンマ区切りの複数フィールドから数字っぽいものを拾う
                                    for f in (x.strip() for x in l.split(',') if x.strip()):
                                        if f.replace('_', '').replace('.0', '').isdigit() and len(f.replace('.0', '')) > 1:
                                            out.append(f.replace('.0', ''))
                                            break
                                else:
                                    out.append(l)
                            return out

                        # セット品（missing_comics.csv → 表示上は missing_set.csv）
                        r_set = download_from_github(GITHUB_MISSING_CSV_PATH)
                        if r_set.get("success"):
                            parsed_set = _parse_csv_lines(r_set.get("content", b""), is_set_csv=True)

                        # 単品（missing_tanpin.csv）
                        r_tanpin = download_from_github(GITHUB_MISSING_TANPIN_PATH)
                        if r_tanpin.get("success"):
                            parsed_tanpin = _parse_csv_lines(r_tanpin.get("content", b""))

                        # 予約（missing_yoyaku.csv）
                        r_yoyaku = download_from_github(GITHUB_MISSING_YOYAKU_PATH)
                        if r_yoyaku.get("success"):
                            parsed_yoyaku = _parse_csv_lines(r_yoyaku.get("content", b""))

                    total = len(parsed_set) + len(parsed_tanpin) + len(parsed_yoyaku)
                    if total:
                        missing_comics = parsed_set + parsed_tanpin
                        missing_yoyaku = parsed_yoyaku
                        st.session_state.workflow_data['missing_from_github'] = {
                            'set': parsed_set,
                            'tanpin': parsed_tanpin,
                            'yoyaku': parsed_yoyaku,
                        }
                        st.success(f"{total}件取得（セット: {len(parsed_set)}件 / 単品: {len(parsed_tanpin)}件 / 予約: {len(parsed_yoyaku)}件）")
                        st.rerun()
                    else:
                        st.error("取得失敗またはデータなし")
            with fetch_cols[1]:
                if not st.session_state.workflow_data.get('is_list') and st.button("📥 is_list.csv取得"):
                    with st.spinner("取得中..."):
                        result = download_from_github(GITHUB_IS_LIST_PATH)
                    if result.get("success"):
                        content = result["content"]
                        if isinstance(content, bytes):
                            content = content.decode('utf-8', errors='replace')
                        st.session_state.workflow_data['is_list'] = content
                        st.success("取得完了")
                        st.rerun()
                    else:
                        st.error("取得失敗")
            with fetch_cols[2]:
                if not st.session_state.workflow_data.get('comic_list') and st.button("📥 comic_list.csv取得"):
                    with st.spinner("取得中..."):
                        result = download_from_github(GITHUB_COMIC_LIST_PATH)
                    if result.get("success"):
                        content = result["content"]
                        if isinstance(content, bytes):
                            content = content.decode('utf-8', errors='replace')
                        st.session_state.workflow_data['comic_list'] = content
                        st.success("取得完了")
                        st.rerun()
                    else:
                        st.error("取得失敗")

        # GitHubから取得した不足リストも反映
        if not missing_comics and not missing_yoyaku and st.session_state.workflow_data.get('missing_from_github'):
            gh = st.session_state.workflow_data['missing_from_github']
            if isinstance(gh, dict):
                missing_comics = list(gh.get('set', [])) + list(gh.get('tanpin', []))
                missing_yoyaku = list(gh.get('yoyaku', []))
            else:
                missing_comics = list(gh)

        # --- CSVダウンロード ---
        # (表示ファイル名, GitHubパス) — 表示名はユーザー希望に合わせて missing_set.csv を使用
        csv_files = [
            ("missing_tanpin.csv", GITHUB_MISSING_TANPIN_PATH),
            ("missing_set.csv", GITHUB_MISSING_CSV_PATH),
            ("missing_yoyaku.csv", GITHUB_MISSING_YOYAKU_PATH),
            ("is_list.csv", GITHUB_IS_LIST_PATH),
            ("comic_list.csv", GITHUB_COMIC_LIST_PATH),
        ]
        if 'csv_cache_bust' not in st.session_state:
            st.session_state.csv_cache_bust = 0

        dl_header_cols = st.columns([6, 1])
        with dl_header_cols[0]:
            st.markdown("**📄 CSVファイルをダウンロード**")
        with dl_header_cols[1]:
            if st.button("🔄 再取得", key="csv_refresh_btn", help="GitHubからCSVを再取得", use_container_width=True):
                st.session_state.csv_cache_bust += 1
                fetch_github_csv_bytes.clear()
                st.rerun()

        cache_bust = st.session_state.csv_cache_bust
        dl_cols = st.columns(len(csv_files))
        for idx, (fname, gpath) in enumerate(csv_files):
            with dl_cols[idx]:
                data = fetch_github_csv_bytes(gpath, cache_bust=cache_bust)
                if data:
                    st.download_button(
                        label=f"💾 {fname}",
                        data=data,
                        file_name=fname,
                        mime="text/csv",
                        key=f"dl_{fname}_{cache_bust}",
                        use_container_width=True,
                    )
                else:
                    st.button(
                        f"❌ {fname}",
                        key=f"dl_err_{fname}_{cache_bust}",
                        disabled=True,
                        help="取得失敗（右上の再取得ボタンでリトライ）",
                        use_container_width=True,
                    )

        # --- 実行セクション ---
        st.divider()
        has_any = bool(missing_comics) or bool(missing_yoyaku)
        all_ready = has_any and st.session_state.workflow_data.get('is_list') and st.session_state.workflow_data.get('comic_list')

        # セット品・単品・予約の内訳
        if has_any:
            set_count = len([c for c in missing_comics if '_' not in str(c)])
            tanpin_count = len([c for c in missing_comics if '_' in str(c)])
            yoyaku_count = len(missing_yoyaku)
            total_count = set_count + tanpin_count + yoyaku_count
            st.markdown(f"**対象: {total_count}件**（セット品: {set_count}件 / 単品: {tanpin_count}件 / 予約: {yoyaku_count}件）")

        # --- 画像取得：1件ずつrerunで進めるインクリメンタル方式 ---
        if 'wf_img_processing' not in st.session_state:
            st.session_state.wf_img_processing = False
        if 'wf_img_paused' not in st.session_state:
            st.session_state.wf_img_paused = False
        if 'wf_img_target_data' not in st.session_state:
            st.session_state.wf_img_target_data = []
        if 'wf_img_index' not in st.session_state:
            st.session_state.wf_img_index = 0
        if 'wf_img_downloaded' not in st.session_state:
            st.session_state.wf_img_downloaded = []
        if 'wf_img_stats' not in st.session_state:
            st.session_state.wf_img_stats = {}
        if 'wf_img_logs' not in st.session_state:
            st.session_state.wf_img_logs = []
        if 'wf_img_badge_path' not in st.session_state:
            st.session_state.wf_img_badge_path = ''

        is_processing = st.session_state.wf_img_processing
        is_paused = st.session_state.wf_img_paused

        # 実験: 単品に帯フレームを合成するON/OFF
        use_obi_frame_ui = st.checkbox(
            "🎨 単品画像に帯フレームを合成する（実験）",
            value=st.session_state.get('wf_img_use_obi_frame', False),
            disabled=is_processing,
            key="wf_img_use_obi_frame_ui",
            help="ONにすると単品画像を haruurarakanashobo-obi.jpg の中心に配置した合成画像を生成します。",
        )

        ctrl_cols = st.columns([3, 2, 5])
        with ctrl_cols[0]:
            start_clicked = st.button(
                "🖼️ 画像取得開始",
                type="primary",
                disabled=not all_ready or is_processing,
                key="wf_img_start_btn",
                use_container_width=True,
            )
        with ctrl_cols[1]:
            pause_clicked = False
            resume_clicked = False
            if is_processing and is_paused:
                resume_clicked = st.button("▶️ 再開", key="wf_img_resume_btn", use_container_width=True)
            elif is_processing:
                pause_clicked = st.button("⏸️ 一時停止", key="wf_img_pause_btn", use_container_width=True)

        if start_clicked:
            badge_path = os.path.join(os.path.dirname(__file__), "images", "badge_free_shipping.jpg")
            obi_path = os.path.join(os.path.dirname(__file__), "images", "haruurarakanashobo-obi.jpg")
            target_data = _workflow_prepare_target_data(
                missing_comics,
                st.session_state.workflow_data['is_list'],
                st.session_state.workflow_data['comic_list'],
                missing_yoyaku=missing_yoyaku,
                yoyaku_jan=st.session_state.workflow_data.get('yoyaku_jan', {}),
            )
            if not target_data:
                st.error("処理対象がありません")
            else:
                st.session_state.wf_img_target_data = target_data
                st.session_state.wf_img_index = 0
                st.session_state.wf_img_downloaded = []
                st.session_state.wf_img_stats = {
                    'total': len(target_data), 'success': 0, 'failed': 0,
                    'bookoff': 0, 'amazon': 0, 'rakuten': 0, 'openbd': 0, 'ndl': 0, 'gemini_ai': 0,
                }
                st.session_state.wf_img_logs = []
                st.session_state.wf_img_badge_path = badge_path
                st.session_state.wf_img_obi_path = obi_path
                st.session_state.wf_img_use_obi_frame = use_obi_frame_ui
                st.session_state.wf_img_processing = True
                st.session_state.wf_img_paused = False
                st.session_state.wf_img_session = requests.Session()
                # 既存結果をクリア
                for k in ('downloaded_images', 'image_stats', 'image_logs'):
                    st.session_state.workflow_data.pop(k, None)
                st.rerun()

        if pause_clicked:
            st.session_state.wf_img_paused = True
            # そこまでの結果を保存（ダウンロード可能にする）
            st.session_state.workflow_data['downloaded_images'] = list(st.session_state.wf_img_downloaded)
            st.session_state.workflow_data['image_stats'] = dict(st.session_state.wf_img_stats)
            st.session_state.workflow_data['image_logs'] = list(st.session_state.wf_img_logs)
            st.rerun()

        if resume_clicked:
            st.session_state.wf_img_paused = False
            st.rerun()

        # 進捗表示
        if is_processing:
            total = len(st.session_state.wf_img_target_data)
            idx = st.session_state.wf_img_index
            if total:
                st.progress(min(idx / total, 1.0))
            if is_paused:
                st.warning(f"⏸️ 一時停止中（{idx}/{total}件処理済み）。下部の「取得結果」から現時点の画像をダウンロードできます。")
            else:
                cur_no = st.session_state.wf_img_target_data[idx].get('comic_no', '') if idx < total else ''
                st.info(f"🔄 処理中: {idx + 1}/{total} {cur_no}")

        # 1件処理 → rerun
        if is_processing and not is_paused:
            total = len(st.session_state.wf_img_target_data)
            idx = st.session_state.wf_img_index
            if idx < total:
                data = st.session_state.wf_img_target_data[idx]
                session = st.session_state.get('wf_img_session') or requests.Session()
                result = _workflow_process_one_image(
                    data,
                    session,
                    st.session_state.wf_img_badge_path,
                    obi_path=st.session_state.get('wf_img_obi_path', ''),
                    use_obi_frame=st.session_state.get('wf_img_use_obi_frame', False),
                )
                st.session_state.wf_img_logs.append(result['log'])
                if result['success']:
                    st.session_state.wf_img_downloaded.append(result['image'])
                    st.session_state.wf_img_stats['success'] = st.session_state.wf_img_stats.get('success', 0) + 1
                    if result['source']:
                        st.session_state.wf_img_stats[result['source']] = st.session_state.wf_img_stats.get(result['source'], 0) + 1
                else:
                    st.session_state.wf_img_stats['failed'] = st.session_state.wf_img_stats.get('failed', 0) + 1
                st.session_state.wf_img_index += 1
                # 毎回ワークフロー側にも反映（途中停止でも最新状態を保持）
                st.session_state.workflow_data['downloaded_images'] = list(st.session_state.wf_img_downloaded)
                st.session_state.workflow_data['image_stats'] = dict(st.session_state.wf_img_stats)
                st.session_state.workflow_data['image_logs'] = list(st.session_state.wf_img_logs)
                # レート制限
                time.sleep(get_random().uniform(0.3, 0.8))
                st.rerun()
            else:
                # 完了
                st.session_state.wf_img_processing = False
                st.session_state.workflow_data['downloaded_images'] = list(st.session_state.wf_img_downloaded)
                st.session_state.workflow_data['image_stats'] = dict(st.session_state.wf_img_stats)
                st.session_state.workflow_data['image_logs'] = list(st.session_state.wf_img_logs)
                st.rerun()

        # --- 結果表示セクション ---
        if 'downloaded_images' in st.session_state.workflow_data:
            images = st.session_state.workflow_data['downloaded_images']
            stats = st.session_state.workflow_data.get('image_stats', {})
            logs = st.session_state.workflow_data.get('image_logs', [])

            st.divider()
            st.markdown("### 取得結果")

            # 統計
            stat_cols = st.columns(8)
            stat_cols[0].metric("対象", stats.get('total', 0))
            stat_cols[1].metric("成功", stats.get('success', 0))
            stat_cols[2].metric("失敗", stats.get('failed', 0))
            stat_cols[3].metric("ブックオフ", stats.get('bookoff', 0))
            stat_cols[4].metric("Amazon", stats.get('amazon', 0))
            stat_cols[5].metric("楽天", stats.get('rakuten', 0))
            stat_cols[6].metric("openBD/NDL", f"{stats.get('openbd', 0)}/{stats.get('ndl', 0)}")
            stat_cols[7].metric("AI", stats.get('gemini_ai', 0))

            # 画像プレビュー（3列グリッド、最大6件）
            if images:
                preview_count = min(len(images), 6)
                st.markdown(f"### プレビュー（{preview_count}/{len(images)}件）")
                for row_start in range(0, preview_count, 3):
                    cols = st.columns(3)
                    for j, col in enumerate(cols):
                        idx = row_start + j
                        if idx < len(images):
                            img = images[idx]
                            with col:
                                st.image(img['image_data'], width=200)
                                badge_label = "🏷️ バッジ付き" if img['badge'] else "📷 バッジなし"
                                st.caption(f"{img['comic_no']} ({img['source']}) {badge_label}")

                # ZIPダウンロード
                st.divider()
                zipfile = get_zipfile()
                zip_buffer = BytesIO()
                with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
                    for img in images:
                        filename = f"{img['comic_no']}.jpg"
                        zf.writestr(filename, img['image_data'])

                st.download_button(
                    label=f"📦 ZIPダウンロード（{len(images)}件）",
                    data=zip_buffer.getvalue(),
                    file_name="workflow_images.zip",
                    mime="application/zip"
                )

            # ログ
            with st.expander("ログ", expanded=False):
                for log in logs:
                    st.text(log)

        # ナビゲーション
        st.divider()
        col1, col2 = st.columns([1, 1])
        with col1:
            if st.button("← 戻る"):
                st.session_state.workflow_step = 2
                st.rerun()
        with col2:
            has_images = 'downloaded_images' in st.session_state.workflow_data and st.session_state.workflow_data['downloaded_images']
            if st.button("次へ進む →", type="primary", disabled=not has_images):
                if 3 not in st.session_state.workflow_completed:
                    st.session_state.workflow_completed.append(3)
                st.session_state.workflow_step = 4
                st.rerun()

    # ============================================================
    # Step 4: アップロード（楽天=API / ヤフー=ZIP）
    # ============================================================
    elif current_step == 4:
        import os as _os
        st.markdown("""
        <div class="step-card">
            <div class="step-card-header">
                <div class="step-card-icon">🚀</div>
                <div>
                    <p class="step-card-title">Step ④ アップロード</p>
                    <p class="step-card-desc">楽天はAPIで直接アップロード、ヤフーはZIP生成します</p>
                </div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        # Step ③の画像（不足分）と Step① のチェック結果（検索対象の全量）
        images = st.session_state.workflow_data.get('downloaded_images', [])
        check_results_all = st.session_state.workflow_data.get('check_results', [])
        # ヤフーZIPは全量（不足＋既存）を対象とするため、どちらかがあれば表示
        if not images and not check_results_all:
            st.warning("Step ①でチェック実行、Step ③で画像を取得してください。")
            if st.button("← Step ③に戻る"):
                st.session_state.workflow_step = 3
                st.rerun()
        else:
            n_set = len([i for i in images if i.get('type') == 'set'])
            n_tanpin = len([i for i in images if i.get('type') == 'tanpin'])
            n_yoyaku = len([i for i in images if i.get('type') == 'yoyaku'])
            n_exist = len([r for r in check_results_all if r.get('存在') == '✅ あり'])
            st.info(
                f"不足画像（取得済）: {len(images)}件（セット品: {n_set}件 / 単品: {n_tanpin}件 / 予約: {n_yoyaku}件） ／ "
                f"既存画像（R-Cabinetにあり）: {n_exist}件"
            )
            if not images:
                st.caption("※ 不足画像は0件です。楽天タブはアップロード対象なし、ヤフータブは既存画像のみで全量ZIPを生成します。")

            tab_rakuten, tab_yahoo, tab_aupay = st.tabs(["🏪 楽天アップロード", "🛒 ヤフー準備", "📮 au PAY送信"])

            # ============================================
            # 楽天タブ（API直接アップロード）
            # ============================================
            with tab_rakuten:
                st.markdown("### R-Cabinet APIアップロード")
                st.caption("種別ごとに /comic/comic-{set|tanpin|yoyaku} 配下の最新サブフォルダへアップロードします。2000件埋まっている場合は連番＋1のフォルダを自動作成します。")
                if not images:
                    st.info("不足画像が0件のため、楽天へのアップロード対象はありません（既にR-Cabinetに存在）。ヤフータブで全量ZIPを生成できます。")

                # フォルダ最新化
                col_r1, col_r2 = st.columns([1, 1])
                with col_r1:
                    if st.button("📂 R-Cabinetフォルダ最新化", key="rakuten_refetch_folders"):
                        with st.spinner("R-Cabinet APIから取得中..."):
                            try:
                                get_all_folders.clear()
                            except Exception:
                                pass
                            folders, error = get_all_folders()
                        if error:
                            st.error(error)
                        elif folders:
                            st.session_state.workflow_data['rakuten_folders'] = folders
                            # 計画は最新化のたびに再生成させるためクリア
                            st.session_state.workflow_data.pop('rakuten_plan', None)
                            st.session_state.workflow_data.pop('rakuten_upload_result', None)
                            st.success(f"{len(folders)}フォルダ取得")
                            st.rerun()

                with col_r2:
                    folders = st.session_state.workflow_data.get('rakuten_folders')
                    if folders:
                        st.success(f"✅ 取得済み: {len(folders)}件")
                    else:
                        st.warning("⬜ 未取得（先に最新化してください）")

                # 計画作成
                st.divider()
                folders_ready = bool(st.session_state.workflow_data.get('rakuten_folders'))

                if st.button("📋 振り分け計画を作成", type="primary", disabled=not folders_ready, key="rakuten_plan_btn"):
                    folders = st.session_state.workflow_data['rakuten_folders']
                    # 予約・最新刊取得対象で既にR-Cabinetに存在するものは、既存フォルダへ同名上書き
                    _force_set = set(
                        normalize_jan_code(c)
                        for c in st.session_state.workflow_data.get('yoyaku_force_latest', [])
                        if normalize_jan_code(c)
                    )
                    existing_folder_by_comic = {}
                    if _force_set:
                        for r in check_results_all:
                            if r.get('種別') == '予約' and r.get('存在') == '✅ あり':
                                _cno = normalize_jan_code(r.get('コミックNo'))
                                if _cno in _force_set and r.get('フォルダ'):
                                    existing_folder_by_comic[_cno] = r.get('フォルダ')
                    plan_result = prepare_rakuten_upload_plan(images, folders, existing_folder_by_comic)
                    st.session_state.workflow_data['rakuten_plan'] = plan_result
                    # 既存のアップロード結果はクリア
                    st.session_state.workflow_data.pop('rakuten_upload_result', None)
                    st.rerun()

                # 計画表示
                plan_result = st.session_state.workflow_data.get('rakuten_plan')
                if plan_result:
                    col_m1, col_m2, col_m3 = st.columns(3)
                    col_m1.metric("マッピング成功", plan_result['mapped'])
                    col_m2.metric("未マッチ", len(plan_result['unmapped']))
                    col_m3.metric("新規フォルダ作成予定", len(plan_result['folders_to_create']))

                    if plan_result['folders_to_create']:
                        st.markdown("**🆕 新規作成予定フォルダ**")
                        create_df = pd.DataFrame([
                            {
                                '種別': c['type'],
                                'パス': f"{c['parent_path']}/{c['folder_name']}",
                                'ディレクトリ名': c.get('directory_name') or '(R-Cabinet自動採番)',
                            }
                            for c in plan_result['folders_to_create']
                        ])
                        st.dataframe(create_df, use_container_width=True, height=120)

                    if plan_result['plan']:
                        st.markdown("**📤 アップロード計画**")
                        plan_df = pd.DataFrame([
                            {
                                '種別': p['type'],
                                'コミックNo': p['comic_no'],
                                'ファイル名': p['file_name'],
                                'アップロード先': f"{p['parent_path']}/{p['target_folder_name']}",
                            }
                            for p in plan_result['plan']
                        ])
                        st.dataframe(plan_df, use_container_width=True, height=240)

                    if plan_result['unmapped']:
                        st.warning(f"未マッチ: {', '.join(plan_result['unmapped'])}")

                    with st.expander("詳細ログ", expanded=False):
                        for log in plan_result['logs']:
                            st.text(log)

                    # 2段階目: 実行確認
                    st.divider()
                    upload_result = st.session_state.workflow_data.get('rakuten_upload_result')
                    if not upload_result:
                        st.warning("⚠️ 下記内容でR-Cabinetへ実際にアップロードします。実行前に計画内容を確認してください。")
                        confirm = st.checkbox("上記内容で実行することを確認しました", key="rakuten_confirm_upload")
                        if st.button(
                            "✅ アップロード実行",
                            type="primary",
                            disabled=not (confirm and plan_result['plan']),
                            key="rakuten_execute_btn"
                        ):
                            log_lines = []
                            created_folders = {}
                            create_errors = []
                            upload_success = 0
                            upload_failed = []

                            # 既存フォルダ名 → folder_id のマップ
                            folder_id_by_name = {
                                f.get('FolderName'): f.get('FolderId')
                                for f in st.session_state.workflow_data['rakuten_folders']
                            }
                            # 既存フォルダ名 → ディレクトリパス（画像実URLの構築用）
                            folder_dir_by_name = {
                                f.get('FolderName'): f.get('FolderPath')
                                for f in st.session_state.workflow_data['rakuten_folders']
                                if f.get('FolderPath')
                            }

                            progress = st.progress(0.0)
                            status = st.empty()

                            # 1) 新規フォルダ作成
                            total_creates = len(plan_result['folders_to_create'])
                            for idx, c in enumerate(plan_result['folders_to_create']):
                                status.text(f"📁 フォルダ作成中: {c['parent_path']}/{c['folder_name']} ({idx+1}/{total_creates})")
                                res = create_folder(
                                    folder_name=c['folder_name'],
                                    directory_name=c.get('directory_name'),
                                    upper_folder_id=c['parent_folder_id'],
                                )
                                if res.get('success'):
                                    new_id = res.get('folder_id')
                                    created_folders[c['folder_name']] = new_id
                                    folder_id_by_name[c['folder_name']] = new_id
                                    if c.get('directory_name'):
                                        folder_dir_by_name[c['folder_name']] = f"{c['parent_path']}/{c['directory_name']}"
                                    log_lines.append(f"✅ フォルダ作成: {c['parent_path']}/{c['folder_name']} (id={new_id})")
                                else:
                                    err_msg = res.get('error', '不明なエラー')
                                    create_errors.append({'folder': c['folder_name'], 'error': err_msg})
                                    log_lines.append(f"❌ フォルダ作成失敗: {c['parent_path']}/{c['folder_name']}: {err_msg}")

                            # 2) 画像アップロード
                            total = len(plan_result['plan'])
                            for idx, p in enumerate(plan_result['plan']):
                                progress.progress((idx + 1) / max(total, 1))
                                status.text(f"📤 アップロード中: {p['comic_no']} → {p['parent_path']}/{p['target_folder_name']} ({idx+1}/{total})")

                                target_folder_id = folder_id_by_name.get(p['target_folder_name'])
                                if not target_folder_id:
                                    upload_failed.append({'comic_no': p['comic_no'], 'error': f"フォルダID未解決: {p['target_folder_name']}"})
                                    log_lines.append(f"❌ {p['comic_no']}: フォルダID未解決 ({p['target_folder_name']})")
                                    continue

                                res = upload_image(
                                    file_data=p['image_data'],
                                    file_name=p['file_name'],
                                    folder_id=target_folder_id,
                                    file_path_name=p.get('file_path_name'),
                                    overwrite=True,
                                )
                                if res.get('success'):
                                    upload_success += 1
                                    log_lines.append(f"✅ {p['comic_no']} → {p['parent_path']}/{p['target_folder_name']}/{p['file_path_name']}")
                                else:
                                    err_msg = res.get('error', '不明なエラー')
                                    upload_failed.append({'comic_no': p['comic_no'], 'error': err_msg})
                                    log_lines.append(f"❌ {p['comic_no']}: {err_msg}")

                            # ミラーDB（rcabinet_images）へ即時反映（アップロード成功分のみ）。
                            # 出品コックピットの「画像あり」判定が翌日の日次同期を待たずに緑になる
                            _mirror_failed = set(f['comic_no'] for f in upload_failed)
                            _mirror_rows = []
                            for p in plan_result['plan']:
                                if p['comic_no'] in _mirror_failed:
                                    continue
                                # ディレクトリパスが分かる場合は実URLも登録する。
                                # 空のままだと次の日次同期までヤフーZIPの既存画像取得で「画像未取得」になるため
                                _dir_path = folder_dir_by_name.get(p['target_folder_name'])
                                _file_url = ""
                                if _dir_path and p.get('file_path_name'):
                                    _file_url = f"{RCABINET_IMAGE_BASE}{_dir_path}/{p['file_path_name']}"
                                _mirror_rows.append({
                                    "folder_name": p['target_folder_name'],
                                    "file_name": p['file_name'],
                                    "folder_path": _dir_path or f"{p['parent_path']}/{p['target_folder_name']}",
                                    "file_url": _file_url,
                                })
                            if _mirror_rows:
                                _mirror_result = upsert_uploaded_images_to_mirror(_mirror_rows)
                                if _mirror_result.get("success"):
                                    log_lines.append(f"🪞 ミラーDB即時反映: {_mirror_result['upserted']}件（出品コックピットの画像判定に即時反映）")
                                else:
                                    log_lines.append(f"⚠️ ミラーDB即時反映に失敗（翌日の日次同期で反映されます）: {_mirror_result.get('error', '')}")

                            # 楽天RMS画像フォルダ管理シートへ追記（アップロード成功分のみ）
                            sheet_result = None
                            if GOOGLE_REFRESH_TOKEN:
                                failed_cnos = set(f['comic_no'] for f in upload_failed)
                                uploaded_rows = [
                                    {'type': p['type'], 'comic_no': p['comic_no'], 'subfolder': p['target_folder_name']}
                                    for p in plan_result['plan'] if p['comic_no'] not in failed_cnos
                                ]
                                if uploaded_rows:
                                    status.text("📝 フォルダ管理シートに追記中...")
                                    try:
                                        sheet_result = append_to_folder_mgmt_sheet(uploaded_rows)
                                    except Exception as e:
                                        sheet_result = {"success": False, "error": str(e), "added": 0, "logs": []}

                            status.empty()
                            progress.empty()

                            st.session_state.workflow_data['rakuten_upload_result'] = {
                                'created_folders': created_folders,
                                'create_errors': create_errors,
                                'upload_success': upload_success,
                                'upload_failed': upload_failed,
                                'logs': log_lines,
                                'total': total,
                                'sheet_result': sheet_result,
                            }
                            # フォルダ状態が変わったのでキャッシュをクリア
                            try:
                                get_all_folders.clear()
                            except Exception:
                                pass
                            st.rerun()
                    else:
                        st.markdown("### 📊 実行結果")
                        col_u1, col_u2, col_u3 = st.columns(3)
                        col_u1.metric("✅ アップロード成功", upload_result['upload_success'])
                        col_u2.metric("❌ アップロード失敗", len(upload_result['upload_failed']))
                        col_u3.metric("📁 新規作成フォルダ", len(upload_result['created_folders']))

                        if upload_result['upload_failed']:
                            st.error("失敗したアップロード:")
                            st.dataframe(pd.DataFrame(upload_result['upload_failed']), use_container_width=True, height=150)

                        if upload_result['create_errors']:
                            st.error("失敗したフォルダ作成:")
                            st.dataframe(pd.DataFrame(upload_result['create_errors']), use_container_width=True, height=120)

                        # フォルダ管理シート追記結果
                        sheet_result = upload_result.get('sheet_result')
                        if sheet_result is None:
                            if not GOOGLE_REFRESH_TOKEN:
                                st.caption("📝 フォルダ管理シート追記: secrets.toml の [google] 未設定のためスキップ")
                        elif sheet_result.get('success'):
                            st.success(f"📝 フォルダ管理シートに {sheet_result.get('added', 0)}件 追記しました")
                            with st.expander("シート追記ログ", expanded=False):
                                for log in sheet_result.get('logs', []):
                                    st.text(log)
                        else:
                            st.error(f"📝 フォルダ管理シート追記エラー: {sheet_result.get('error', '不明')}")
                            for log in sheet_result.get('logs', []):
                                st.text(log)

                        with st.expander("実行ログ", expanded=False):
                            for log in upload_result['logs']:
                                st.text(log)

                        if st.button("🔁 計画を再生成して再実行", key="rakuten_reset_upload"):
                            st.session_state.workflow_data.pop('rakuten_upload_result', None)
                            st.session_state.workflow_data.pop('rakuten_plan', None)
                            st.rerun()

            # ============================================
            # ヤフータブ（ZIP生成）
            # ============================================
            with tab_yahoo:
                st.markdown("### データフォーマットExcel")
                st.caption(
                    "ヤフーZIPは **検索対象の全量**（不足画像＋既存R-Cabinet画像）を対象にします。"
                    "既存画像はR-CabinetのURLから取得し、取得できないもの（RECフォルダのみ／URL無し）はスキップします。"
                    "ZIP生成時に **ヤフー用（はちみつ書店素材）** と **au PAY用（春うららか素材）** を同時に作り分けます。"
                )

                excel_set_df = None
                excel_tanpin_df = None
                excel_yoyaku_df = None

                # Step ①で出品シートExcelが読み込み済みか確認
                yahoo_from_step1 = st.session_state.workflow_data.get('yahoo_excel_files')

                if yahoo_from_step1:
                    st.success(f"Step ①で出品シートExcel {len(yahoo_from_step1)}件 を読み込み済み")
                    try:
                        set_dfs = []
                        tanpin_dfs = []
                        yoyaku_dfs = []
                        for fd in yahoo_from_step1:
                            df = pd.read_excel(BytesIO(fd['bytes']), sheet_name=0, header=None)
                            if fd['type'] == 'set':
                                set_dfs.append(df)
                            elif fd['type'] == 'yoyaku':
                                yoyaku_dfs.append(df)
                            else:
                                tanpin_dfs.append(df)
                        if set_dfs:
                            excel_set_df = pd.concat(set_dfs, ignore_index=True)
                        if tanpin_dfs:
                            excel_tanpin_df = pd.concat(tanpin_dfs, ignore_index=True)
                        if yoyaku_dfs:
                            excel_yoyaku_df = pd.concat(yoyaku_dfs, ignore_index=True)
                        st.caption(f"セット品: {len(set_dfs)}ファイル / 単品: {len(tanpin_dfs)}ファイル / 予約: {len(yoyaku_dfs)}ファイル")
                    except Exception as e:
                        st.error(f"Excel読み込みエラー: {e}")
                        yahoo_from_step1 = None

                if not yahoo_from_step1:
                    st.info(
                        "**出品シートExcelをアップロード（複数可）**\n\n"
                        "- セット品 → A列: 商品コード ／ D列: コミックNo\n"
                        "- 単品 → A列: 商品コード ／ E列: コミックNo\n"
                        "- 予約 → A列: 商品コード ／ D列: コミックNo\n\n"
                        "各ファイルの **Sheet1** が読み込まれます。"
                    )
                    yahoo_excels = st.file_uploader("Excelファイル", type=['xlsx', 'xls'], key="yahoo_excel", accept_multiple_files=True)

                    if yahoo_excels:
                        set_dfs = []
                        tanpin_dfs = []
                        yoyaku_dfs = []
                        for idx, yf in enumerate(yahoo_excels):
                            file_type = st.radio(
                                f"📄 {yf.name}",
                                ["セット品", "単品", "予約"],
                                horizontal=True,
                                key=f"yahoo_ftype_{idx}"
                            )
                            try:
                                df = pd.read_excel(yf, sheet_name=0, header=None)
                                if file_type == "セット品":
                                    set_dfs.append(df)
                                elif file_type == "予約":
                                    yoyaku_dfs.append(df)
                                else:
                                    tanpin_dfs.append(df)
                            except Exception as e:
                                st.error(f"{yf.name} 読み込みエラー: {e}")

                        if set_dfs:
                            excel_set_df = pd.concat(set_dfs, ignore_index=True)
                        if tanpin_dfs:
                            excel_tanpin_df = pd.concat(tanpin_dfs, ignore_index=True)
                        if yoyaku_dfs:
                            excel_yoyaku_df = pd.concat(yoyaku_dfs, ignore_index=True)

                # 検索対象（全量）= 不足画像（取得済）＋ 既存画像（R-Cabinetにあり）
                check_results = st.session_state.workflow_data.get('check_results', [])
                missing_comic_nos = set(str(img['comic_no']).strip() for img in images)
                # 既存（存在あり）かつ取得可能（URLあり・RECフォルダ以外）なコミックNo
                existing_available = {}  # comic_no -> item
                for r in check_results:
                    if r.get('存在') != '✅ あり':
                        continue
                    folder = (r.get('フォルダ', '') or '')
                    url = r.get('URL', '')
                    cno = str(r.get('コミックNo', '')).strip()
                    if not cno:
                        continue
                    if 'REC' in folder.upper() or not url or url == '-':
                        continue
                    existing_available[cno] = r
                available_comic_nos = missing_comic_nos | set(existing_available.keys())

                # 「存在あり」なのに取得対象外となるコミックNoの内訳（事前に警告表示する）
                # ・URL未確定: 直近アップロード分のさきがけ登録（次の日次同期=月水金 朝8時でURLが入る）
                # ・RECのみ: RECフォルダにしか存在しない
                _exist_rows_by_cno = {}
                for r in check_results:
                    if r.get('存在') != '✅ あり':
                        continue
                    _c = str(r.get('コミックNo', '')).strip()
                    if _c:
                        _exist_rows_by_cno.setdefault(_c, []).append(r)
                unavailable_nourl = []
                unavailable_rec = []
                for _c, _rows in _exist_rows_by_cno.items():
                    if _c in available_comic_nos:
                        continue
                    _has_nourl = any(
                        'REC' not in ((r.get('フォルダ', '') or '').upper())
                        and (not r.get('URL') or r.get('URL') == '-')
                        for r in _rows
                    )
                    _row0 = _rows[0]
                    _info = {'コミックNo': _c, 'フォルダ': _row0.get('フォルダ', ''), '種別': _row0.get('種別', '')}
                    (unavailable_nourl if _has_nourl else unavailable_rec).append(_info)

                # プレビュー（どちらの読み込み方法でも共通）
                def _preview_rows(df, col_idx):
                    rows = []
                    if df is None:
                        return rows
                    for i in range(len(df)):
                        try:
                            code = str(df.iloc[i, 0]).strip()
                            cno = str(df.iloc[i, col_idx]).strip().replace('.0', '')
                            if code != 'nan' and cno != 'nan' and code and cno and cno.replace('_', '').isdigit():
                                rows.append({'商品コード': code, 'コミックNo': cno, '対象画像': '✅' if cno in available_comic_nos else '❌'})
                        except:
                            continue
                    return rows

                if excel_set_df is not None or excel_tanpin_df is not None or excel_yoyaku_df is not None:
                    with st.expander("マッピングプレビュー", expanded=True):
                        set_mappings = _preview_rows(excel_set_df, 3)
                        tanpin_mappings = _preview_rows(excel_tanpin_df, 4)
                        yoyaku_mappings = _preview_rows(excel_yoyaku_df, 3)

                        if set_mappings:
                            st.markdown(f"**セット品: {len(set_mappings)}件**")
                            st.dataframe(pd.DataFrame(set_mappings), use_container_width=True, height=150)
                        if tanpin_mappings:
                            st.markdown(f"**単品: {len(tanpin_mappings)}件**")
                            st.dataframe(pd.DataFrame(tanpin_mappings), use_container_width=True, height=150)
                        if yoyaku_mappings:
                            st.markdown(f"**予約: {len(yoyaku_mappings)}件**")
                            st.dataframe(pd.DataFrame(yoyaku_mappings), use_container_width=True, height=150)
                        st.caption(
                            f"検索対象の画像: 不足取得済 {len(missing_comic_nos)}件 / 既存取得可 {len(existing_available)}件"
                        )

                if unavailable_nourl or unavailable_rec:
                    st.warning(
                        f"⚠️ R-Cabinetに存在するが取得対象外: {len(unavailable_nourl) + len(unavailable_rec)}件"
                        f"（URL未確定=アップロード直後・日次同期待ち: {len(unavailable_nourl)}件 / "
                        f"RECフォルダのみ: {len(unavailable_rec)}件）。"
                        "このままZIP生成すると該当商品は「画像未取得」になります。"
                        "URL未確定分は日次同期（月・水・金 朝8時）の後にStep①からやり直すと取得できます。"
                    )
                    with st.expander("取得対象外の一覧", expanded=False):
                        if unavailable_nourl:
                            st.markdown(f"**URL未確定（日次同期待ち）: {len(unavailable_nourl)}件**")
                            st.dataframe(pd.DataFrame(unavailable_nourl), use_container_width=True, height=150)
                        if unavailable_rec:
                            st.markdown(f"**RECフォルダのみ: {len(unavailable_rec)}件**")
                            st.dataframe(pd.DataFrame(unavailable_rec), use_container_width=True, height=150)

                # 追加画像（_1=透明カバー / _2=セット表記）は商品単位で出品シートの不要欄により制御
                # （セット品=「透明カバー」「セット表記」ヘッダー列のみ / 予約=AG/AH列。単品はセット表記なし・透明カバーのみ）
                st.divider()
                st.caption(
                    "追加画像は商品単位で出品シートの不要欄で制御します"
                    "（セット品=「透明カバー」「セット表記」見出しの列、予約=AG・AH列。〇等の値があれば付けない／空なら付ける）。"
                    "セット品で見出しの列が無い場合は、透明カバー・セット表記の両方を付けます。"
                    "単品はコミック画像＋透明カバーの2枚です（セット表記は付けません）。"
                )

                # ZIP生成ボタン
                st.divider()
                can_generate = (excel_set_df is not None or excel_tanpin_df is not None or excel_yoyaku_df is not None)
                if st.button("📦 ZIP生成", type="primary", disabled=not can_generate, key="yahoo_zip_btn"):
                    import tempfile as _tempfile
                    import shutil as _shutil

                    # Step③取得済み（不足分）の加工画像のみマップ化（件数が少なく軽量）。
                    # 既存分は get_image() で都度DLし、メモリにため込まない（OOM対策）。
                    step3_map = {}
                    for img in images:
                        cno = str(img['comic_no']).strip()
                        if img.get('image_data'):
                            step3_map[cno] = img['image_data']

                    skipped_existing = []
                    _dl_session = requests.Session()

                    def _get_image(cno):
                        """comic_no の画像bytesを遅延取得（不足分→既存R-Cabinet）。失敗はNone。"""
                        if cno in step3_map:
                            return step3_map[cno]
                        item = existing_available.get(cno)
                        if not item:
                            return None
                        url = item.get('URL', '')
                        if not url:
                            return None
                        try:
                            resp = _dl_session.get(url, timeout=15)
                            if resp.status_code == 200 and len(resp.content) > 100:
                                return resp.content
                        except Exception:
                            pass
                        skipped_existing.append(cno)
                        return None

                    # 出力先（ディスク）。前回の生成分は掃除しておく。
                    _prev = st.session_state.workflow_data.get('yahoo_zips', {})
                    if _prev.get('out_dir'):
                        _shutil.rmtree(_prev['out_dir'], ignore_errors=True)
                    out_dir = _tempfile.mkdtemp(prefix="yahoo_zips_")

                    gen_progress = st.progress(0, text="ZIP生成準備中...")

                    def _progress(done, total, cno):
                        try:
                            gen_progress.progress(done / total, text=f"画像取得＆ZIP生成中... ({done}/{total}) {cno}")
                        except Exception:
                            pass

                    additional_dir = _os.path.join(_os.path.dirname(__file__), "images")
                    # ヤフー=はちみつ書店素材 / au PAY=春うららか素材 を1回の走査で同時生成
                    hachimitsu_dir = _os.path.join(additional_dir, "hachimitsu")
                    store_profiles = [
                        {'key': 'yahoo', 'prefix': 'yahoo_upload',
                         'band_path': _os.path.join(hachimitsu_dir, "free_shipping.png"),
                         'additional_1': _os.path.join(hachimitsu_dir, "crea_cover.png"),
                         'additional_2': _os.path.join(hachimitsu_dir, "zenkanset_bnr_02.jpg")},
                        {'key': 'aupay', 'prefix': 'aupay_upload',
                         'band_path': None,
                         'badge_overlay_path': _os.path.join(additional_dir, "badge_free_shipping.jpg"),
                         'additional_1': _os.path.join(additional_dir, "additional_1.jpg"),
                         'additional_2': _os.path.join(additional_dir, "additional_2.jpg")},
                    ]
                    result = prepare_yahoo_zips(
                        _get_image, excel_set_df, excel_tanpin_df, excel_yoyaku_df,
                        additional_dir, out_dir, progress_cb=_progress, profiles=store_profiles,
                    )
                    gen_progress.empty()

                    # 既存DL失敗分のログを追記
                    if skipped_existing:
                        result.setdefault('logs', []).append(
                            f"⚠️ 既存画像の取得に失敗（スキップ）: {len(skipped_existing)}件 - " + ", ".join(skipped_existing[:20])
                        )
                    result['skipped_existing'] = skipped_existing

                    st.session_state.workflow_data['yahoo_zips'] = result
                    st.rerun()

                # ZIP結果表示
                if 'yahoo_zips' in st.session_state.workflow_data:
                    result = st.session_state.workflow_data['yahoo_zips']
                    zip_paths = result.get('zip_paths', [])

                    col_m1, col_m2, col_m3, col_m4 = st.columns(4)
                    col_m1.metric("マッピング成功", result['mapped'])
                    col_m2.metric("画像未取得", len(result.get('no_image', [])))
                    col_m3.metric("既存DL失敗", len(result.get('skipped_existing', [])))
                    col_m4.metric("ZIP数", len(zip_paths))

                    # 画像未取得ログのダウンロード（未取得＝画像辞書になし／既存DL失敗）
                    no_image_rows = list(result.get('no_image', []))
                    for cno in result.get('skipped_existing', []):
                        no_image_rows.append({'商品コード': '-', 'コミックNo': cno, '種別': '-', '理由': '既存DL失敗'})
                    if no_image_rows:
                        ni_df = pd.DataFrame(no_image_rows, columns=['商品コード', 'コミックNo', '種別', '理由'])
                        st.download_button(
                            label=f"📄 画像未取得ログをダウンロード（{len(no_image_rows)}件）",
                            data=ni_df.to_csv(index=False).encode('utf-8-sig'),
                            file_name="yahoo_no_image.csv",
                            mime="text/csv",
                            key="yahoo_no_image_dl",
                        )

                    # ダウンロードは1個ずつ選択（選んだZIPだけメモリに載せる＝OOM回避）
                    if zip_paths:
                        st.markdown("##### 📥 ZIPダウンロード（1個ずつ）")
                        _names = [_os.path.basename(p) for p in zip_paths]
                        _sel = st.selectbox(
                            f"ダウンロードするZIPを選択（全{len(zip_paths)}件）",
                            _names, key="yahoo_zip_select",
                        )
                        _sel_path = zip_paths[_names.index(_sel)]
                        try:
                            with open(_sel_path, 'rb') as _f:
                                _sel_bytes = _f.read()
                            _size_mb = len(_sel_bytes) / (1024 * 1024)
                            st.download_button(
                                label=f"📥 {_sel} をダウンロード（{_size_mb:.1f}MB）",
                                data=_sel_bytes,
                                file_name=_sel,
                                mime="application/zip",
                                type="primary",
                                key="yahoo_zip_dl_one",
                            )
                        except FileNotFoundError:
                            st.error("ZIPファイルが見つかりません（サーバー再起動等で消えた可能性）。再度「ZIP生成」してください。")
                        st.caption("メモリ節約のため、選んだ1ファイルだけ読み込みます。大量件数は下の API直アップロードが安全・確実です。")

                    # ── Yahoo!ショッピングへAPIで直接アップロード ──
                    st.divider()
                    st.markdown("#### 📤 Yahoo!ショッピングへAPIアップロード")
                    yahoo_creds_ok = bool(YAHOO_CLIENT_ID and YAHOO_CLIENT_SECRET and YAHOO_REFRESH_TOKEN)
                    if not yahoo_creds_ok:
                        st.warning(
                            "⚠️ secrets.toml の [yahoo]（client_id / client_secret / refresh_token）が未設定のため、"
                            "APIアップロードは使えません。上のダウンロードボタンから手動アップロードしてください。"
                        )
                    elif not zip_paths:
                        st.info("アップロード対象のZIPがありません。")
                    else:
                        st.warning(
                            f"⚠️ 本番ストア **{YAHOO_SELLER_ID}** の商品画像を実際に更新します。"
                            "ZIP内の商品コードに一致する商品のメイン画像／追加画像が置き換わります（反映後、商品ページに反映）。"
                        )
                        confirm_yahoo = st.checkbox("内容を確認した（本番へのアップロードを許可）", key="yahoo_api_confirm")

                        # 失敗分だけの再送信（前回失敗があれば表示）。成功済み分は再送しない。
                        _failed_paths = st.session_state.get('yahoo_upload_failed_paths', [])
                        retry_failed_only = False
                        if _failed_paths:
                            st.warning(f"前回の失敗分が {len(_failed_paths)}件 残っています。")
                            retry_failed_only = st.checkbox(
                                f"❌ 失敗した{len(_failed_paths)}件だけ再送信する（成功済み分は送らない）",
                                key="yahoo_retry_failed_only",
                            )

                        upload_clicked = st.button(
                            "📤 Yahoo APIへアップロード", type="primary",
                            disabled=not confirm_yahoo, key="yahoo_api_upload_btn",
                        )
                        if upload_clicked:
                            tok = get_yahoo_access_token()
                            if not tok['success']:
                                st.error(f"❌ アクセストークン取得失敗: {tok['error']}")
                            else:
                                access_token = tok['access_token']
                                target_paths = _failed_paths if retry_failed_only else zip_paths
                                progress = st.progress(0.0)
                                status = st.empty()
                                upload_logs = []
                                success_cnt = 0
                                newly_failed_paths = []
                                _total_zip = len(target_paths)
                                _zipmod = get_zipfile()
                                # レート制限: 画像 10,000枚/1時間（仕様）。直近1時間の送信枚数を持ち、超えそうなら
                                # 古い送信が窓から外れるまで待つ（1ZIP≒80商品×3枚=240枚 → 実効 約40ZIP/時）。
                                # 加えてZIP間は最低1秒空ける（無間隔連射がAPI側の接続遮断を誘発した実績）。
                                _sent_window = []  # (送信時刻, 画像枚数)
                                PUBLISH_EVERY = 30  # 成功30ZIPごとに全反映予約（反映しないと商品ページが出ない）
                                for i, zpath in enumerate(target_paths):
                                    if i > 0:
                                        time.sleep(1.0)
                                    fname = _os.path.basename(zpath)
                                    try:
                                        with open(zpath, 'rb') as _zf_in:
                                            zip_data = _zf_in.read()
                                        with _zipmod.ZipFile(zpath) as _zchk:
                                            n_images = len(_zchk.namelist())
                                    except FileNotFoundError:
                                        upload_logs.append(f"❌ {fname}: ファイルが見つかりません（再生成してください）")
                                        newly_failed_paths.append(zpath)
                                        continue
                                    while True:
                                        _now = time.monotonic()
                                        _sent_window = [(t, n) for t, n in _sent_window if _now - t < 3600]
                                        _in_window = sum(n for _, n in _sent_window)
                                        if _in_window + n_images <= YAHOO_IMAGES_PER_HOUR_SAFE or not _sent_window:
                                            break
                                        _wait = int(3600 - (_now - _sent_window[0][0])) + 1
                                        status.text(f"上限(画像{YAHOO_IMAGES_PER_HOUR:,}枚/時)待ち... 直近1時間 {_in_window:,}枚 → {_wait}秒待機 ({fname})")
                                        time.sleep(min(_wait, 60))
                                    status.text(f"Yahoo APIアップロード中... {fname} ({i+1}/{_total_zip})")
                                    progress.progress((i + 1) / _total_zip)
                                    res = upload_to_yahoo_api_with_retry(zip_data, access_token, fname)
                                    del zip_data
                                    if res['success']:
                                        success_cnt += 1
                                        _sent_window.append((time.monotonic(), n_images))
                                        upload_logs.append(f"✅ {fname}: 成功")
                                        if success_cnt % PUBLISH_EVERY == 0:
                                            _pub = reserve_publish_yahoo(access_token)
                                            upload_logs.append(
                                                f"🔄 全反映予約({success_cnt}件時点): "
                                                + (f"OK {_pub.get('reserve_time') or _pub.get('note', '')}" if _pub['success'] else f"NG {_pub['error']}")
                                            )
                                    else:
                                        upload_logs.append(f"❌ {fname}: {res['error']}")
                                        newly_failed_paths.append(zpath)
                                progress.empty()
                                status.empty()
                                st.session_state['yahoo_upload_failed_paths'] = newly_failed_paths
                                # 画像アップロードだけでは商品ページがフロントに出ないため、最後に全反映予約を掛ける
                                _pub_final = None
                                if success_cnt:
                                    _pub_final = reserve_publish_yahoo(access_token)
                                    upload_logs.append(
                                        "🔄 全反映予約(終了時): "
                                        + (f"OK {_pub_final.get('reserve_time') or _pub_final.get('note', '')}" if _pub_final['success'] else f"NG {_pub_final['error']}")
                                    )
                                if success_cnt == _total_zip:
                                    st.success(
                                        f"✅ 全{_total_zip}件のZIPアップロード成功！ "
                                        + ("全反映予約済み（反映完了後に商品ページへ表示）。" if _pub_final and _pub_final['success']
                                           else "⚠️ 全反映予約に失敗したため、ストアクリエイターPro > 反映管理 で手動反映してください。")
                                    )
                                else:
                                    st.error(f"⚠️ {success_cnt}/{_total_zip}件成功。失敗があります（下記ログ参照）。")
                                with st.expander("アップロード結果ログ", expanded=True):
                                    for log in upload_logs:
                                        st.text(log)

                    with st.expander("ログ", expanded=False):
                        for log in result['logs']:
                            st.text(log)

            with tab_aupay:
                st.markdown("### au PAY マーケットへFTP送信")
                st.caption(
                    "「🛒 ヤフー準備」のZIP生成時に同時に作られる **au PAY用ZIP（春うららか素材）** の中身"
                    "（商品コード.jpg / _1=透明カバー / _2=セット表記）を au PAY の画像FTPサーバへ1枚ずつ送信します。"
                    "ヤフーZIP（はちみつ書店素材）とはバッジ・追加画像が異なります。"
                )

                wowma_creds_ok = bool(WOWMA_FTP_USER and WOWMA_FTP_PASSWORD)
                aupay_zip_result = st.session_state.workflow_data.get('yahoo_zips', {})
                aupay_zip_paths = aupay_zip_result.get('aupay_zip_paths', [])

                if not wowma_creds_ok:
                    st.warning(
                        "⚠️ secrets.toml の [wowma]（ftp_user / ftp_password）が未設定のため、FTP送信は使えません。"
                    )
                elif not aupay_zip_paths:
                    st.info(
                        "送信対象のau PAY用ZIPがありません。先に「🛒 ヤフー準備」タブで「📦 ZIP生成」してください"
                        "（改修前に生成した結果にはau PAY用ZIPが含まれないため、再生成が必要です）。"
                    )
                else:
                    # 送信前の中身確認用ダウンロード（1個ずつ）
                    with st.expander(f"📥 au PAY用ZIPの確認ダウンロード（全{len(aupay_zip_paths)}件）", expanded=False):
                        st.caption("春うららか素材（送料無料バッジ・additional_1/2）で生成されたau PAY用の画像です。")
                        _anames = [os.path.basename(pth) for pth in aupay_zip_paths]
                        _asel = st.selectbox("ダウンロードするZIPを選択", _anames, key="aupay_zip_select")
                        _asel_path = aupay_zip_paths[_anames.index(_asel)]
                        try:
                            with open(_asel_path, 'rb') as _f:
                                _abytes = _f.read()
                            st.download_button(
                                label=f"📥 {_asel} をダウンロード（{len(_abytes) / (1024 * 1024):.1f}MB）",
                                data=_abytes,
                                file_name=_asel,
                                mime="application/zip",
                                key="aupay_zip_dl_one",
                            )
                        except FileNotFoundError:
                            st.error("ZIPファイルが見つかりません（再起動等で消えた可能性）。再度「ZIP生成」してください。")

                    st.warning(
                        f"⚠️ 本番ストア **{WOWMA_SHOP_ID}** の画像サーバへアップロードします。"
                        "同名ファイルは上書きされます。モール側のバッチ取込後、"
                        f"`{WOWMA_IMAGE_BASE_URL}/商品コード.jpg` のURLで公開されます。"
                    )
                    confirm_aupay = st.checkbox("内容を確認した（本番へのアップロードを許可）", key="aupay_ftp_confirm")
                    if st.button("📮 au PAYへFTP送信", type="primary", disabled=not confirm_aupay, key="aupay_ftp_upload_btn"):
                        progress = st.progress(0.0)
                        status = st.empty()

                        def _ftp_progress(done, total, name):
                            try:
                                status.text(f"FTP送信中... ({done}/{total}) {name}")
                                progress.progress(done / max(total, 1))
                            except Exception:
                                pass

                        res = upload_zips_to_wowma_ftp(aupay_zip_paths, progress_cb=_ftp_progress)
                        progress.empty()
                        status.empty()

                        if not res['success']:
                            st.error(f"❌ {res['error']}")
                        else:
                            st.session_state.workflow_data['wowma_uploaded'] = res['uploaded']
                            st.session_state.workflow_data['wowma_failed'] = res['failed']
                            st.session_state.workflow_data['wowma_ftp_logs'] = res['logs']
                            st.rerun()

                # 送信結果（rerun後も表示）
                if 'wowma_uploaded' in st.session_state.workflow_data:
                    uploaded_names = st.session_state.workflow_data.get('wowma_uploaded', [])
                    failed_items = st.session_state.workflow_data.get('wowma_failed', [])
                    ftp_logs = st.session_state.workflow_data.get('wowma_ftp_logs', [])

                    col_a1, col_a2 = st.columns(2)
                    col_a1.metric("送信成功", len(uploaded_names))
                    col_a2.metric("送信失敗", len(failed_items))

                    if failed_items:
                        st.error("送信失敗があります。再度「FTP送信」を実行すると全件送り直します（上書きされるだけで害はありません）。")
                        with st.expander("失敗ログ", expanded=True):
                            for f in failed_items:
                                st.text(f"❌ {f['name']}: {f['error']}")
                    if ftp_logs:
                        with st.expander("ZIP読み込みログ", expanded=False):
                            for log in ftp_logs:
                                st.text(log)

                    # タテンポ設定用：商品コード→画像URLの一覧CSV
                    if uploaded_names:
                        url_rows = []
                        for name in uploaded_names:
                            code = os.path.splitext(name)[0]
                            url_rows.append({
                                'ファイル名': name,
                                '商品コード': re.sub(r'_\d+$', '', code),
                                '画像URL': f"{WOWMA_IMAGE_BASE_URL}/{name}",
                            })
                        url_df = pd.DataFrame(url_rows, columns=['ファイル名', '商品コード', '画像URL'])
                        st.download_button(
                            label=f"📄 画像URL一覧CSVをダウンロード（{len(url_rows)}件・タテンポ設定用）",
                            data=url_df.to_csv(index=False).encode('utf-8-sig'),
                            file_name="aupay_image_urls.csv",
                            mime="text/csv",
                            key="aupay_url_csv_dl",
                        )

                    # 取込確認（バッチ取込までタイムラグあり）
                    st.divider()
                    st.markdown("#### 🔎 取込確認（Wow! manager API）")
                    st.caption(
                        "FTPは投入口のため、送信直後はまだ商品ページで使えません。"
                        "モール側のバッチが取り込むとFTP上から消え、image.wowma.jp のURLで公開されます。"
                        "時間をおいて下のボタンで確認してください。"
                    )
                    if st.button("🔎 取込状況を確認", key="aupay_ingest_check_btn"):
                        cap = wowma_get_capacity()
                        if cap['success']:
                            st.caption(f"画像容量: {cap['use']} GB / {cap['contract']} GB")
                        sample = uploaded_names[:10]
                        ingested = 0
                        check_rows = []
                        for name in sample:
                            base = os.path.splitext(name)[0]
                            sr = wowma_search_images(base)
                            hit = sr['success'] and any(u.endswith('/' + name) for u in sr['urls'])
                            if hit:
                                ingested += 1
                            check_rows.append({'ファイル名': name, '取込': '✅ 済' if hit else '⏳ 未'})
                        st.dataframe(pd.DataFrame(check_rows), use_container_width=True, height=250)
                        if ingested == len(sample):
                            st.success(f"✅ 確認した{len(sample)}件すべて取込済みです。タテンポ側で画像URLを設定できます。")
                        else:
                            st.info(f"⏳ {ingested}/{len(sample)}件取込済み。未取込分は時間をおいて再確認してください。")

            # ナビゲーション
            st.divider()
            col1, col2 = st.columns([1, 1])
            with col1:
                if st.button("← 戻る"):
                    st.session_state.workflow_step = 3
                    st.rerun()
            with col2:
                if st.button("ワークフローをリセット", type="secondary"):
                    st.session_state.workflow_step = 1
                    st.session_state.workflow_completed = []
                    st.session_state.workflow_data = {}
                    st.rerun()


elif mode == "🛰️ R-Cabi構成把握":
    st.title("🛰️ R-Cabi構成把握")
    st.markdown("R-Cabinetの構成を一覧化します。")

    # セッション状態の初期化
    if "folders_loaded" not in st.session_state:
        st.session_state.folders_loaded = False
        st.session_state.folders_data = None
        st.session_state.folders_error = None
    if "images_loaded" not in st.session_state:
        st.session_state.images_loaded = False
        st.session_state.images_data = None

    # フォルダ一覧はボタン押下時のみ取得（タブ切替時の自動取得は廃止）
    folders = st.session_state.folders_data
    error = st.session_state.folders_error

    def _ensure_folders_loaded():
        if not st.session_state.folders_loaded:
            with st.spinner("フォルダ一覧を取得中..."):
                f, e = get_all_folders()
            st.session_state.folders_data = f
            st.session_state.folders_error = e
            st.session_state.folders_loaded = True
        return st.session_state.folders_data, st.session_state.folders_error

    xlsx_col1, xlsx_col2, xlsx_col3 = st.columns([3, 3, 4])
    with xlsx_col1:
        xlsx_latest_btn = st.button(
            "🔄 最新をAPIから取得してダウンロード",
            help="R-Cabinet APIから最新のフォルダ構成・画像一覧を取得してExcel生成（時間がかかります）",
            key="xlsx_latest_btn",
        )
    with xlsx_col2:
        xlsx_db_btn = st.button(
            "📋 前回実行時の状態をダウンロード",
            help="DBに保存済みのデータ（前回同期時点のスナップショット）からExcel生成",
            key="xlsx_db_btn",
        )

    # 最終同期日時の表示
    last_sync_str, last_sync_source = get_last_sync_at()
    if last_sync_str:
        source_label = {
            "streamlit": "Streamlit最新取得",
            "streamlit_full": "Streamlit最新取得（フル）",
            "streamlit_diff": "Streamlit最新取得（差分）",
            "daily_batch": "日次バッチ（フル）",
        }.get(last_sync_source or "", last_sync_source or "unknown")
        st.caption(f"🕒 最終DB同期: {last_sync_str}（{source_label}）")
    else:
        st.caption("🕒 最終DB同期: 未記録（rcabinet_sync_meta テーブル未作成か、初回同期前）")

    if xlsx_latest_btn:
        # 「最新を取得」は常にAPIから取り直す（新規作成フォルダを反映するためキャッシュを破棄）
        try:
            get_all_folders.clear()
        except Exception:
            pass
        st.session_state.folders_loaded = False
        latest_folders, latest_error = _ensure_folders_loaded()
        folders = latest_folders
        if latest_error:
            st.error(latest_error)
        elif not latest_folders:
            st.error("フォルダ取得エラー: データなし")
        else:
            target_folders = filter_target_folders(latest_folders)
            skipped_count = len(latest_folders) - len(target_folders)

            if not target_folders:
                st.error("対象フォルダが見つかりません（FOLDER_MANAGEMENT_SHEETSのプレフィックス配下が0件）")
            else:
                st.info(f"対象フォルダに絞り込み: {len(target_folders)}件（対象外{skipped_count}件はスキップ）")

                # 週1フル取得判定
                force_full, last_full_str = should_do_full_sync(days=7)
                if force_full:
                    st.warning(
                        f"📢 フル取得モード（前回フル取得: {last_full_str or '未記録'} → 7日以上経過または未実施）"
                    )
                    db_files_by_folder = {}
                else:
                    st.info(f"⚡ 差分スキップモード（前回フル取得: {last_full_str}）")
                    with st.spinner("DBから既存データを読込中..."):
                        db_files_by_folder = get_db_files_by_folder_name()

                all_files_for_xlsx = []
                fetched_folder_count = 0
                skipped_folder_count = 0
                progress_bar = st.progress(0)
                status_text = st.empty()

                for i, folder in enumerate(target_folders):
                    folder_name = folder['FolderName']
                    folder_path = folder.get('FolderPath', '')
                    api_count = int(folder.get('FileCount', 0) or 0)
                    db_files = db_files_by_folder.get(folder_name, [])
                    db_count = len(db_files)

                    progress_bar.progress((i + 1) / len(target_folders))

                    if (not force_full) and api_count == db_count:
                        # 件数一致 → DB流用でAPI呼ばない
                        status_text.text(f"スキップ: {folder_name}（件数一致 {api_count}件・DB流用） ({i + 1}/{len(target_folders)})")
                        for fl in db_files:
                            fl['FolderPath'] = folder_path
                        all_files_for_xlsx.extend(db_files)
                        skipped_folder_count += 1
                    else:
                        reason = "フル取得" if force_full else f"件数不一致 API:{api_count} DB:{db_count}"
                        status_text.text(f"取得中: {folder_name}（{reason}） ({i + 1}/{len(target_folders)})")
                        files, _ = get_folder_files(int(folder['FolderId']))
                        if files:
                            for fl in files:
                                fl['FolderName'] = folder_name
                                fl['FolderPath'] = folder_path
                            all_files_for_xlsx.extend(files)
                        fetched_folder_count += 1
                        time.sleep(0.3)

                progress_bar.empty()
                status_text.empty()

                with st.spinner("Excel生成中..."):
                    xlsx_bytes = build_folder_management_xlsx(target_folders, all_files_for_xlsx)
                st.session_state.xlsx_latest_bytes = xlsx_bytes
                st.session_state.xlsx_latest_count = len(all_files_for_xlsx)

                # DBへ同期（Streamlit側実行）
                with st.spinner("DBへ同期中..."):
                    sync_result = sync_images_to_db(all_files_for_xlsx)
                if sync_result.get("success"):
                    # フル取得モードで実行した場合のみ last_full_sync_at を更新
                    update_sync_meta(
                        source="streamlit_full" if force_full else "streamlit_diff",
                        total_files=len(all_files_for_xlsx),
                        is_full_sync=force_full,
                    )
                    st.success(
                        f"✅ 完了（API取得 {fetched_folder_count}フォルダ / DB流用 {skipped_folder_count}フォルダ / 計 {len(all_files_for_xlsx)}ファイル） "
                        f"／ 新規{sync_result.get('new',0)} 更新{sync_result.get('updated',0)} 削除{sync_result.get('deleted',0)} 変更なし{sync_result.get('unchanged',0)}"
                    )
                else:
                    st.warning(
                        f"✅ Excel生成完了（API取得 {fetched_folder_count}フォルダ / DB流用 {skipped_folder_count}フォルダ / 計 {len(all_files_for_xlsx)}ファイル） "
                        f"／ ⚠️ DB同期失敗: {sync_result.get('error')}"
                    )

    if xlsx_db_btn:
        # DB読込時もフォルダ構造は必要なので取得
        db_folders, db_folder_error = _ensure_folders_loaded()
        folders = db_folders
        with st.spinner("DBから読込中..."):
            db_images, _msg = load_images_from_db()
        if db_folder_error:
            st.error(db_folder_error)
        elif not db_folders:
            st.error("フォルダ取得エラー: データなし")
        elif not db_images:
            st.warning("DBにデータがありません。日次同期が完了してから再実行してください。")
        else:
            with st.spinner("Excel生成中..."):
                xlsx_bytes = build_folder_management_xlsx(folders, db_images)
            st.session_state.xlsx_db_bytes = xlsx_bytes
            st.session_state.xlsx_db_count = len(db_images)
            st.success(f"✅ 前回データExcel生成完了（{len(folders)}フォルダ / {len(db_images)}ファイル）")

    if st.session_state.get("xlsx_latest_bytes"):
        st.download_button(
            label=f"⬇️ 最新版をダウンロード（{st.session_state.xlsx_latest_count}件）",
            data=st.session_state.xlsx_latest_bytes,
            file_name=f"楽天RMS画像フォルダ管理シート_最新_{datetime.now(JST).strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="xlsx_latest_dl",
        )
    if st.session_state.get("xlsx_db_bytes"):
        st.download_button(
            label=f"⬇️ 前回データをダウンロード（{st.session_state.xlsx_db_count}件）",
            data=st.session_state.xlsx_db_bytes,
            file_name=f"楽天RMS画像フォルダ管理シート_前回_{datetime.now(JST).strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="xlsx_db_dl",
        )


# ============================================================
# フォルダ一括作成
# ============================================================
elif mode == "🏗️ R-Cabiフォルダ制作":
    st.header("🏗️ R-Cabiフォルダ制作")
    st.markdown("R-Cabinetに複数のフォルダをまとめて作成します。パス形式で階層構造を指定でき、上位フォルダのIDは自動で解決されます。")

    st.divider()

    # CSV入力説明
    st.subheader("CSV入力")
    st.caption("カンマ区切りで「フォルダパス, ディレクトリ名」を入力")
    st.markdown("""
| 列 | 項目 | 必須 | 説明 |
|---|---|---|---|
| 1列目 | **フォルダパス** | ○ | `/`区切りで階層を表現。最下層がフォルダ名（最大50バイト） |
| 2列目 | ディレクトリ名 | | a-z, 0-9, -, _ のみ。最大20文字。省略時は自動採番 |

- 上位フォルダは**パスから自動判定**されます（IDの手動指定は不要）
- 上位フォルダが同じCSV内にあれば、作成後のIDを自動で引き継ぎます
- 上位フォルダがR-Cabinetに既存の場合も自動で検出します
""")

    # テンプレートCSVダウンロード
    template_csv = "フォルダパス,ディレクトリ名\nコミック,comic\nコミック/セット,set\nコミック/セット/セット1,set1\nコミック/セット/セット2,set2\nコミック/セット/セット3,set3\nコミック/単品,tanpin\nコミック/単品/単品1,tanpin1\nコミック/単品/単品2,tanpin2\nコミック/単品/単品3,tanpin3\nコミック/予約,yoyaku\nコミック/予約/予約1,yoyaku1\nコミック/予約/予約2,yoyaku2\nコミック/予約/予約3,yoyaku3"
    st.download_button(
        label="📥 テンプレートCSVをダウンロード",
        data=template_csv.encode('utf-8-sig'),
        file_name="folder_template.csv",
        mime="text/csv"
    )

    st.markdown("")

    csv_input = st.text_area(
        "CSV入力",
        height=250,
        placeholder="例:\nコミック,comic\nコミック/セット,set\nコミック/セット/セット1,set1\nコミック/セット/セット2,set2\nコミック/単品,tanpin\nコミック/単品/単品1,tanpin1",
        label_visibility="collapsed"
    )

    # CSVファイルアップロード
    uploaded_csv = st.file_uploader("またはCSVファイルをアップロード", type=['csv'])

    # 入力ソースの決定
    raw_lines = []
    if uploaded_csv:
        try:
            content = uploaded_csv.read().decode('utf-8')
        except UnicodeDecodeError:
            uploaded_csv.seek(0)
            content = uploaded_csv.read().decode('cp932')
        raw_lines = content.strip().splitlines()
    elif csv_input:
        raw_lines = csv_input.strip().splitlines()

    # ヘッダー行をスキップ
    if raw_lines and ("フォルダパス" in raw_lines[0] or "フォルダ名" in raw_lines[0]):
        raw_lines = raw_lines[1:]

    # パース
    import re as _re
    folder_entries = []
    for line in raw_lines:
        if not line.strip():
            continue
        parts = [p.strip() for p in line.split(",")]
        path = parts[0] if len(parts) > 0 else ""
        directory = parts[1] if len(parts) > 1 and parts[1] else None
        if path:
            # パスから階層を分解
            path_parts = [p.strip() for p in path.split("/") if p.strip()]
            folder_name = path_parts[-1]  # 最下層がフォルダ名
            parent_path = "/".join(path_parts[:-1]) if len(path_parts) > 1 else None
            folder_entries.append({
                "path": "/".join(path_parts),
                "name": folder_name,
                "directory": directory,
                "parent_path": parent_path
            })

    # プレビュー表示
    if folder_entries:
        st.divider()
        st.subheader(f"作成予定: {len(folder_entries)} フォルダ")

        preview_data = []
        for i, entry in enumerate(folder_entries, 1):
            # 階層の深さに応じてインデント
            depth = entry["path"].count("/")
            indent = "　" * depth
            preview_data.append({
                "No": i,
                "フォルダ構造": f"{indent}{entry['name']}",
                "パス": entry["path"],
                "ディレクトリ名": entry["directory"] or "（自動採番）",
                "上位フォルダ": entry["parent_path"] or "（ルート）"
            })

        st.dataframe(
            pd.DataFrame(preview_data),
            use_container_width=True,
            hide_index=True
        )

        # 既存フォルダ一覧を取得（バリデーション用）
        with st.spinner("既存フォルダを確認中..."):
            existing_folders, folder_list_error = get_all_folders()
        existing_name_set = set()
        if existing_folders:
            for f in existing_folders:
                existing_name_set.add(f['FolderName'])

        # バリデーション
        errors = []
        path_set = {e["path"] for e in folder_entries}
        for i, entry in enumerate(folder_entries, 1):
            if len(entry["name"].encode('utf-8')) > 50:
                errors.append(f"No.{i}「{entry['name']}」: フォルダ名が50バイトを超えています")
            if entry["directory"]:
                if len(entry["directory"]) > 20:
                    errors.append(f"No.{i}「{entry['directory']}」: ディレクトリ名が20文字を超えています")
                elif not _re.fullmatch(r'[a-z0-9_-]+', entry["directory"]):
                    errors.append(f"No.{i}「{entry['directory']}」: ディレクトリ名に使用不可の文字（a-z, 0-9, -, _ のみ）")
            if entry["parent_path"] and entry["parent_path"] not in path_set:
                # 既存フォルダからも検索（フォルダ名で一致）
                parent_name = entry["parent_path"].split("/")[-1]
                if parent_name not in existing_name_set:
                    errors.append(f"No.{i}「{entry['path']}」: 上位フォルダ「{entry['parent_path']}」が見つかりません")

        if errors:
            for err in errors:
                st.error(err)
        else:
            st.divider()
            if st.button("🚀 一括作成を実行", type="primary"):
                # 既存フォルダ一覧を取得（既存フォルダのID解決用）
                existing_folders, folder_list_error = get_all_folders()
                existing_name_to_id = {}
                if existing_folders:
                    for f in existing_folders:
                        existing_name_to_id[f['FolderName']] = f['FolderId']

                # パス→フォルダIDのマッピング（作成済みフォルダのID記録用）
                path_to_id = {}

                results = []
                progress = st.progress(0, text="フォルダ作成中...")
                total = len(folder_entries)

                for i, entry in enumerate(folder_entries):
                    progress.progress((i + 1) / total, text=f"作成中... ({i + 1}/{total}) {entry['name']}")

                    # 上位フォルダIDを解決
                    upper_folder_id = None
                    if entry["parent_path"]:
                        if entry["parent_path"] in path_to_id:
                            # 同じCSV内で先に作成済み
                            upper_folder_id = path_to_id[entry["parent_path"]]
                        else:
                            # 既存フォルダから検索（フォルダ名で一致）
                            parent_name = entry["parent_path"].split("/")[-1]
                            if parent_name in existing_name_to_id:
                                upper_folder_id = existing_name_to_id[parent_name]

                        if not upper_folder_id:
                            results.append({
                                "フォルダ構造": entry["path"],
                                "フォルダ名": entry["name"],
                                "ディレクトリ名": entry["directory"] or "（自動）",
                                "結果": "❌ スキップ",
                                "フォルダID": "",
                                "エラー": f"上位フォルダ「{entry['parent_path']}」のIDが見つかりません"
                            })
                            continue

                    result = create_folder(
                        folder_name=entry["name"],
                        directory_name=entry["directory"],
                        upper_folder_id=upper_folder_id
                    )

                    if result["success"]:
                        path_to_id[entry["path"]] = result["folder_id"]

                    results.append({
                        "フォルダ構造": entry["path"],
                        "フォルダ名": entry["name"],
                        "ディレクトリ名": entry["directory"] or "（自動）",
                        "結果": "✅ 成功" if result["success"] else "❌ 失敗",
                        "フォルダID": result.get("folder_id", ""),
                        "エラー": result.get("error", "")
                    })
                    if i < total - 1:
                        time.sleep(0.5)  # API負荷軽減

                progress.empty()

                # 結果表示
                success_count = sum(1 for r in results if r["結果"] == "✅ 成功")
                fail_count = total - success_count

                if fail_count == 0:
                    st.success(f"全 {total} フォルダの作成が完了しました！")
                elif success_count == 0:
                    st.error(f"全 {total} フォルダの作成に失敗しました")
                else:
                    st.warning(f"成功: {success_count} / 失敗: {fail_count}")

                st.dataframe(
                    pd.DataFrame(results),
                    use_container_width=True,
                    hide_index=True
                )

# ============================
# 🖌️ 商品画像加工（アップロード画像を加工するだけ）
# ============================
elif mode == "🖌️ 商品画像加工":
    import os as _imgproc_os

    st.header("🖌️ 商品画像加工")
    st.caption(
        "画像ファイルをアップロードして、選んだ加工（600×600）を一括適用します。"
        "JANコードからの取得は行いません（既にある画像を加工するだけ）。複数同時可・全画像に同じ処理。"
        "コミックサーチに無い商品も、表紙画像を用意すれば作れます。セット・予約は楽天用（赤いバッジ）／はちみつ用（黄色の帯）を選べます。"
    )

    proc_type = st.radio(
        "加工タイプ（アップロードした全画像に同じ処理を適用）",
        [
            "セット（送料無料バッジ＋左寄せ 600×600）",
            "単品（中央配置 600×600・バッジなし）",
            "予約（送料無料バッジ＋左寄せ 600×600）",
        ],
    )
    if proc_type.startswith("単品"):
        _center, _badge = True, False
    else:  # セット / 予約（同じ処理）
        _center, _badge = False, True

    # 送料無料の付け方（セット・予約のみ）: 楽天=春うららか赤バッジ / はちみつ=黄色の縦帯（ヤフーZIPと同じ見た目）
    _want_rakuten, _want_hachimitsu = True, False
    if _badge:
        st.markdown("**送料無料のパターン（いずれか・両方可）**")
        _pc1, _pc2 = st.columns(2)
        with _pc1:
            _want_rakuten = st.checkbox("楽天用（赤い送料無料バッジ）", value=True, key="imgproc_rakuten")
        with _pc2:
            _want_hachimitsu = st.checkbox("はちみつ用（黄色の送料無料帯）", value=False, key="imgproc_hachimitsu")
        if _want_rakuten and _want_hachimitsu:
            st.caption("両方選ぶと、ZIPの中が「楽天」「はちみつ」の2フォルダに分かれます（ファイル名は同じ）。")
        if not (_want_rakuten or _want_hachimitsu):
            st.warning("パターンを1つ以上選んでください。")
    else:
        st.caption("単品は送料無料を付けないため、楽天・はちみつ共通の1パターンです。")

    uploaded = st.file_uploader(
        "画像ファイル（複数可・JPG / PNG / GIF）",
        type=["jpg", "jpeg", "png", "gif"],
        accept_multiple_files=True,
        key="imgproc_files",
    )

    _can_process = (not _badge) or _want_rakuten or _want_hachimitsu
    if uploaded and st.button("🎨 加工する", type="primary", disabled=not _can_process):
        _img_dir = _imgproc_os.path.join(_imgproc_os.path.dirname(__file__), "images")
        badge_path = _imgproc_os.path.join(_img_dir, "badge_free_shipping.jpg")
        band_path = _imgproc_os.path.join(_img_dir, "hachimitsu", "free_shipping.png")
        missing_assets = []
        if _badge and _want_rakuten and not _imgproc_os.path.exists(badge_path):
            missing_assets.append(badge_path)
        if _badge and _want_hachimitsu and not _imgproc_os.path.exists(band_path):
            missing_assets.append(band_path)
        if missing_assets:
            st.error("送料無料の素材画像が見つかりません: " + " / ".join(missing_assets))
        else:
            # 作るパターン: [(ラベル, ZIP内フォルダ)]。1パターンのみならフォルダなし（従来どおり直下）
            if not _badge:
                patterns = [("単品", "")]
            else:
                patterns = [p for p, on in (("楽天", _want_rakuten), ("はちみつ", _want_hachimitsu)) if on]
                patterns = [(p, f"{p}/" if len(patterns) > 1 else "") for p in patterns]
            proc_results = []  # [(ZIP内パス, bytes, パターン)]
            proc_errors = []
            progress = st.progress(0.0)
            for i, uf in enumerate(uploaded):
                progress.progress((i + 1) / len(uploaded))
                out_name = _imgproc_os.path.splitext(uf.name)[0] + ".jpg"
                try:
                    data = uf.read()
                except Exception as e:
                    proc_errors.append(f"{uf.name}: {e}")
                    continue
                for label, folder in patterns:
                    try:
                        if label == "はちみつ":
                            out_bytes = compose_hachimitsu_main(data, band_path)
                        else:
                            img = resize_to_square(data, size=600, center=_center)
                            if label == "楽天":
                                img = add_shipping_badge(img, badge_path)
                            out_bytes = image_to_bytes(img)
                        proc_results.append((folder + out_name, out_bytes, label))
                    except Exception as e:
                        proc_errors.append(f"{uf.name}（{label}）: {e}")
            progress.empty()
            st.session_state['imgproc_results'] = proc_results
            st.session_state['imgproc_errors'] = proc_errors

    proc_results = st.session_state.get('imgproc_results', [])
    proc_errors = st.session_state.get('imgproc_errors', [])

    if proc_results:
        st.success(f"✅ {len(proc_results)}件 加工完了" + (f" / {len(proc_errors)}件 失敗" if proc_errors else ""))

        _zipfile = get_zipfile()
        zbuf = BytesIO()
        with _zipfile.ZipFile(zbuf, 'w', _zipfile.ZIP_DEFLATED) as zf:
            for fn, fd, _label in proc_results:
                zf.writestr(fn, fd)
        st.download_button(
            label=f"📦 加工済み画像ZIP（{len(proc_results)}件）",
            data=zbuf.getvalue(),
            file_name="processed_images.zip",
            mime="application/zip",
            key="imgproc_zip_dl",
        )

        # パターンごとにプレビュー（各最大6件）
        for label in dict.fromkeys(r[2] for r in proc_results):
            rows = [r for r in proc_results if r[2] == label]
            preview = rows[:6]
            st.markdown(f"### プレビュー：{label}（{len(preview)}/{len(rows)}件）")
            for row_start in range(0, len(preview), 3):
                cols = st.columns(3)
                for j, col in enumerate(cols):
                    idx = row_start + j
                    if idx < len(preview):
                        fn, fd, _label = preview[idx]
                        with col:
                            st.image(fd, width=200)
                            st.caption(fn)

    if proc_errors:
        with st.expander(f"⚠️ 失敗 {len(proc_errors)}件", expanded=False):
            for e in proc_errors:
                st.text(e)

# ============================
# 🔁 コピー：R-Cabi⇒R-Cabi
# ============================
elif mode == "🔁 コピー：R-Cabi⇒R-Cabi":
    st.markdown("## 🔁 コピー：R-Cabi⇒R-Cabi")
    st.markdown("CSVで指定した既存画像を、指定フォルダにコピーします。")

    # Excelテンプレートダウンロード（フォルダ一覧シート付き）
    if st.button("📥 テンプレートをダウンロード（フォルダ一覧付き）"):
        with st.spinner("フォルダ一覧を取得中..."):
            tmpl_folders, tmpl_error = get_all_folders()

        if tmpl_error:
            st.error(f"フォルダ一覧の取得に失敗しました: {tmpl_error}")
        else:
            styles, _ = get_openpyxl_styles()
            Font = styles['Font']
            PatternFill = styles['PatternFill']
            Alignment = styles['Alignment']
            from openpyxl import Workbook

            wb = Workbook()

            # シート1: テンプレート
            ws1 = wb.active
            ws1.title = "コピー指示"
            headers1 = ["フォルダ", "カテゴリ1", "カテゴリ2", "カテゴリ3", "ファイル名", "URL", "フォルダID"]
            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            header_font = Font(name="Meiryo UI", bold=True, color="FFFFFF", size=10)
            cell_font = Font(name="Meiryo UI", size=10)

            for col_idx, header in enumerate(headers1, 1):
                cell = ws1.cell(row=1, column=col_idx, value=header)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")

            # サンプル行
            sample = ["商品画像文庫", "コミック", "セット", "セット1", "10000",
                       "https://image.rakuten.co.jp/haru-uraraka/cabinet/shohinbunko/10000.jpg", "13054250"]
            for col_idx, val in enumerate(sample, 1):
                cell = ws1.cell(row=2, column=col_idx, value=val)
                cell.font = cell_font

            # 列幅調整
            ws1.column_dimensions['A'].width = 18
            ws1.column_dimensions['B'].width = 14
            ws1.column_dimensions['C'].width = 14
            ws1.column_dimensions['D'].width = 14
            ws1.column_dimensions['E'].width = 16
            ws1.column_dimensions['F'].width = 60
            ws1.column_dimensions['G'].width = 14

            # シート2: フォルダ一覧
            ws2 = wb.create_sheet(title="フォルダ一覧")
            headers2 = ["フォルダID", "フォルダ名", "ディレクトリパス", "ファイル数"]
            for col_idx, header in enumerate(headers2, 1):
                cell = ws2.cell(row=1, column=col_idx, value=header)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")

            for row_idx, f in enumerate(tmpl_folders, 2):
                ws2.cell(row=row_idx, column=1, value=f["FolderId"]).font = cell_font
                ws2.cell(row=row_idx, column=2, value=f["FolderName"]).font = cell_font
                ws2.cell(row=row_idx, column=3, value=f["FolderPath"]).font = cell_font
                ws2.cell(row=row_idx, column=4, value=f["FileCount"]).font = cell_font

            ws2.column_dimensions['A'].width = 14
            ws2.column_dimensions['B'].width = 30
            ws2.column_dimensions['C'].width = 40
            ws2.column_dimensions['D'].width = 12

            excel_buffer = BytesIO()
            wb.save(excel_buffer)
            excel_buffer.seek(0)

            st.download_button(
                label="📥 ダウンロード",
                data=excel_buffer.getvalue(),
                file_name="image_copy_template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_template_xlsx",
            )

    st.divider()

    # フォルダ一覧は10分キャッシュされるため、新規作成直後のフォルダが
    # 「フォルダID不正」になる場合はここで再取得する
    if st.button("🔄 フォルダ一覧を再取得（作成直後のフォルダがID不正になる場合）", key="csv_copy_refresh_folders"):
        get_all_folders.clear()
        st.success("フォルダ一覧のキャッシュをクリアしました。ファイルを選択（再選択）してください。")

    # ファイルアップロード（CSV/Excel対応）
    upload_file = st.file_uploader("CSV / Excelファイルを選択", type=["csv", "xlsx"], key="csv_image_copy")

    if upload_file:
        # ファイル読み込み
        if upload_file.name.endswith(".xlsx"):
            upload_file.seek(0)
            df = pd.read_excel(upload_file, sheet_name=0, dtype=str).fillna("")
        else:
            try:
                upload_file.seek(0)
                df = pd.read_csv(upload_file, encoding="utf-8-sig", dtype=str).fillna("")
            except Exception:
                upload_file.seek(0)
                df = pd.read_csv(upload_file, encoding="cp932", dtype=str).fillna("")

        required_cols = ["ファイル名", "URL"]
        missing_cols = [c for c in required_cols if c not in df.columns]
        has_folder_id = "フォルダID" in df.columns
        has_categories = all(c in df.columns for c in ["カテゴリ1", "カテゴリ2", "カテゴリ3"])

        if missing_cols:
            st.error(f"必須列が不足しています: {', '.join(missing_cols)}")
        elif not has_folder_id and not has_categories:
            st.error("「フォルダID」列 または 「カテゴリ1〜3」列が必要です")
        elif len(df) == 0:
            st.warning("データがありません。")
        else:
            st.info(f"📎 {len(df)} 件のデータを読み込みました")

            # フォルダ一覧を取得（名前マッチング用）
            with st.spinner("フォルダ一覧を取得中..."):
                folders, folder_error = get_all_folders()

            if folder_error:
                st.error(f"フォルダ一覧の取得に失敗しました: {folder_error}")
            else:
                folder_name_to_id = {}
                folder_id_set = set()
                for f in folders:
                    folder_name_to_id[f["FolderName"]] = f["FolderId"]
                    folder_id_set.add(str(f["FolderId"]))

                # フォルダIDを解決
                preview_data = []
                for idx, row in df.iterrows():
                    cat_path = ""
                    if has_categories:
                        cat_path = "/".join([
                            row.get("カテゴリ1", ""),
                            row.get("カテゴリ2", ""),
                            row.get("カテゴリ3", ""),
                        ]).strip("/")

                    # フォルダID解決: フォルダID列を優先、なければ名前マッチング
                    folder_id = ""
                    target_folder_name = ""
                    if has_folder_id and row.get("フォルダID", "").strip():
                        fid = row["フォルダID"].strip()
                        if fid in folder_id_set:
                            folder_id = fid
                            status = "✅ OK"
                            # フォルダ名を逆引き
                            for f in folders:
                                if str(f["FolderId"]) == fid:
                                    target_folder_name = f["FolderName"]
                                    break
                        else:
                            status = "❌ フォルダID不正"
                    elif has_categories:
                        target_folder_name = row.get("カテゴリ3", "").strip()
                        if not target_folder_name:
                            target_folder_name = row.get("カテゴリ2", "").strip()
                        if not target_folder_name:
                            target_folder_name = row.get("カテゴリ1", "").strip()
                        folder_id = folder_name_to_id.get(target_folder_name, "")
                        status = "✅ OK" if folder_id else "❌ フォルダ未検出"
                    else:
                        status = "❌ フォルダ指定なし"

                    # URL検証
                    url = row["URL"].strip()
                    if not url:
                        status = "❌ URL未入力"
                    elif not url.startswith("http"):
                        status = "❌ URL不正"

                    file_name = row["ファイル名"].strip()
                    if not file_name:
                        status = "❌ ファイル名未入力"

                    preview_data.append({
                        "No": idx + 1,
                        "コピー先": f"{target_folder_name}（ID: {folder_id}）" if folder_id else target_folder_name,
                        "カテゴリパス": cat_path,
                        "ファイル名": file_name,
                        "URL": url,
                        "チェック": status,
                        "_folder_id": folder_id,
                        "_url": url,
                        "_file_name": file_name,
                    })

                # プレビュー表示
                preview_df = pd.DataFrame(preview_data)
                display_df = preview_df[["No", "コピー先", "カテゴリパス", "ファイル名", "URL", "チェック"]]

                ok_count = sum(1 for d in preview_data if d["チェック"] == "✅ OK")
                ng_count = len(preview_data) - ok_count

                if ng_count > 0:
                    st.warning(f"実行可能: {ok_count} 件 / エラー: {ng_count} 件（エラー行はスキップされます）")
                else:
                    st.success(f"全 {ok_count} 件 実行可能です")

                st.dataframe(display_df, use_container_width=True, hide_index=True)

                # 実行範囲（バッチ処理）
                st.divider()
                st.markdown("### 実行設定")
                if ok_count > 500:
                    st.info("⏱ Streamlit Cloudのタイムアウト対策のため、500件ずつの実行を推奨します")
                col_start, col_end = st.columns(2)
                with col_start:
                    batch_start = st.number_input("開始（No）", min_value=1, max_value=ok_count, value=1, step=1, key="batch_start")
                with col_end:
                    batch_end_default = min(500, ok_count)
                    batch_end = st.number_input("終了（No）", min_value=1, max_value=ok_count, value=batch_end_default, step=1, key="batch_end")

                batch_size = batch_end - batch_start + 1
                st.markdown(f"**実行対象: {batch_start}〜{batch_end} 件目（{batch_size} 件）**")

                # 上書きオプション
                overwrite = st.checkbox("同名ファイルが存在する場合は上書きする", value=False, key="csv_copy_overwrite")

                # 実行ボタン
                if ok_count > 0 and st.button(f"📋 コピー実行（{batch_start}〜{batch_end}件目）", type="primary"):
                    progress = st.progress(0, text="コピー中...")
                    results = []
                    all_ok_rows = [d for d in preview_data if d["チェック"] == "✅ OK"]
                    target_rows = all_ok_rows[batch_start - 1:batch_end]
                    total = len(target_rows)

                    for i, row_data in enumerate(target_rows):
                        progress.progress((i + 1) / total, text=f"コピー中... ({i + 1}/{total}) {row_data['_file_name']}")

                        # 画像をダウンロード
                        try:
                            img_response = requests.get(row_data["_url"], timeout=30)
                            if img_response.status_code != 200:
                                results.append({
                                    "No": row_data["No"],
                                    "ファイル名": row_data["_file_name"],
                                    "コピー先": row_data["コピー先"],
                                    "結果": "❌ 失敗",
                                    "エラー": f"画像ダウンロード失敗: HTTP {img_response.status_code}",
                                })
                                continue
                            file_data = img_response.content
                        except requests.exceptions.RequestException as e:
                            results.append({
                                "No": row_data["No"],
                                "ファイル名": row_data["_file_name"],
                                "コピー先": row_data["コピー先"],
                                "結果": "❌ 失敗",
                                "エラー": f"画像ダウンロード失敗: {str(e)}",
                            })
                            continue

                        # ファイル名の拡張子を元URLから取得
                        url_path = row_data["_url"].rsplit("/", 1)[-1]
                        ext = url_path.rsplit(".", 1)[-1] if "." in url_path else "jpg"

                        # fileName（画像名）: 拡張子なし
                        api_file_name = row_data["_file_name"]

                        # filePath（URLスラッグ）: 原則「画像名 + 拡張子」。
                        # ただし R-Cabinet の filePath は 20バイト制限があり、画像名が長いと "画像名.jpg" が
                        # 超過する。旧実装は末尾から1文字ずつ削っていたため巻数サフィックス(_1〜_12 等)の数字が
                        # 落ち、別巻どうしが kg-...001_.jpg のように衝突→上書きしていた。
                        # 修正方針: 巻数サフィックスは絶対に壊さない。20バイト超の場合は
                        #   1) まず拡張子(.jpg)を外して画像名そのものを filePath にする
                        #      （R-Cabinet は拡張子なしの filePath を許容。例: 92317 等の運用実績あり）
                        #   2) 画像名自体が20バイトを超える場合のみ、_N サフィックスを維持したまま
                        #      ベース部（_ の前）を末尾から短縮する
                        file_path_name = f"{api_file_name}.{ext}"
                        if len(file_path_name.encode("utf-8")) > 20:
                            if len(api_file_name.encode("utf-8")) <= 20:
                                file_path_name = api_file_name          # 拡張子を外して全文維持
                            else:
                                base, sep, suffix = api_file_name.rpartition("_")
                                if sep:
                                    while base and len(f"{base}_{suffix}".encode("utf-8")) > 20:
                                        base = base[:-1]
                                    file_path_name = f"{base}_{suffix}" if base else suffix
                                else:
                                    trimmed = api_file_name
                                    while trimmed and len(trimmed.encode("utf-8")) > 20:
                                        trimmed = trimmed[:-1]
                                    file_path_name = trimmed

                        # アップロード
                        result = upload_image(
                            file_data=file_data,
                            file_name=api_file_name,
                            folder_id=row_data["_folder_id"],
                            file_path_name=file_path_name,
                            overwrite=overwrite,
                        )

                        results.append({
                            "No": row_data["No"],
                            "ファイル名": row_data["_file_name"],
                            "コピー先": row_data["コピー先"],
                            "結果": "✅ 成功" if result["success"] else "❌ 失敗",
                            "エラー": result.get("error", ""),
                        })

                        # API負荷軽減（3 req/sec制限）
                        if i < total - 1:
                            time.sleep(0.35)

                    progress.empty()

                    # 結果表示
                    success_count = sum(1 for r in results if r["結果"] == "✅ 成功")
                    fail_count = total - success_count

                    if fail_count == 0:
                        st.success(f"全 {total} 件のコピーが完了しました！")
                    elif success_count == 0:
                        st.error(f"全 {total} 件のコピーに失敗しました")
                    else:
                        st.warning(f"成功: {success_count} / 失敗: {fail_count}")

                    st.dataframe(
                        pd.DataFrame(results),
                        use_container_width=True,
                        hide_index=True
                    )
# ============================
# ☁️ コピー：Local⇒R-Cabi
# ============================
elif mode == "☁️ コピー：Local⇒R-Cabi":
    st.markdown("## ☁️ コピー：Local⇒R-Cabi")
    st.markdown("CSVで指定したローカル画像ファイルを、指定フォルダにアップロードします。")

    # Excelテンプレートダウンロード（フォルダ一覧シート付き）
    if st.button("📥 テンプレートをダウンロード（フォルダ一覧付き）", key="local_tmpl_btn"):
        with st.spinner("フォルダ一覧を取得中..."):
            tmpl_folders, tmpl_error = get_all_folders()

        if tmpl_error:
            st.error(f"フォルダ一覧の取得に失敗しました: {tmpl_error}")
        else:
            styles, _ = get_openpyxl_styles()
            Font = styles['Font']
            PatternFill = styles['PatternFill']
            Alignment = styles['Alignment']
            from openpyxl import Workbook

            wb = Workbook()

            # シート1: テンプレート
            ws1 = wb.active
            ws1.title = "アップロード指示"
            headers1 = ["フォルダID", "カテゴリ1", "カテゴリ2", "カテゴリ3", "ファイル名", "ファイルパス"]
            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            header_font = Font(name="Meiryo UI", bold=True, color="FFFFFF", size=10)
            cell_font = Font(name="Meiryo UI", size=10)

            for col_idx, header in enumerate(headers1, 1):
                cell = ws1.cell(row=1, column=col_idx, value=header)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")

            # サンプル行
            sample = ["13054250", "コミック", "セット", "セット1", "10000",
                       r"C:\Users\ssasa\Pictures\10000.jpg"]
            for col_idx, val in enumerate(sample, 1):
                cell = ws1.cell(row=2, column=col_idx, value=val)
                cell.font = cell_font

            ws1.column_dimensions['A'].width = 14
            ws1.column_dimensions['B'].width = 14
            ws1.column_dimensions['C'].width = 14
            ws1.column_dimensions['D'].width = 14
            ws1.column_dimensions['E'].width = 16
            ws1.column_dimensions['F'].width = 60

            # シート2: フォルダ一覧
            ws2 = wb.create_sheet(title="フォルダ一覧")
            headers2 = ["フォルダID", "フォルダ名", "ディレクトリパス", "ファイル数"]
            for col_idx, header in enumerate(headers2, 1):
                cell = ws2.cell(row=1, column=col_idx, value=header)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")

            for row_idx, f in enumerate(tmpl_folders, 2):
                ws2.cell(row=row_idx, column=1, value=f["FolderId"]).font = cell_font
                ws2.cell(row=row_idx, column=2, value=f["FolderName"]).font = cell_font
                ws2.cell(row=row_idx, column=3, value=f["FolderPath"]).font = cell_font
                ws2.cell(row=row_idx, column=4, value=f["FileCount"]).font = cell_font

            ws2.column_dimensions['A'].width = 14
            ws2.column_dimensions['B'].width = 30
            ws2.column_dimensions['C'].width = 40
            ws2.column_dimensions['D'].width = 12

            excel_buffer = BytesIO()
            wb.save(excel_buffer)
            excel_buffer.seek(0)

            st.download_button(
                label="📥 ダウンロード",
                data=excel_buffer.getvalue(),
                file_name="local_upload_template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_local_template_xlsx",
            )

    st.divider()

    st.warning("⚠ この機能はローカル実行時のみ使用できます（Streamlit Cloudではファイルパスにアクセスできません）")

    # フォルダ一覧は10分キャッシュされるため、新規作成直後のフォルダが
    # 「フォルダID不正」になる場合はここで再取得する
    if st.button("🔄 フォルダ一覧を再取得（作成直後のフォルダがID不正になる場合）", key="local_up2_refresh_folders"):
        get_all_folders.clear()
        st.success("フォルダ一覧のキャッシュをクリアしました。ファイルを選択（再選択）してください。")

    # ファイルアップロード（CSV/Excel対応）
    upload_file = st.file_uploader("CSV / Excelファイルを選択", type=["csv", "xlsx"], key="local_image_upload")

    if upload_file:
        # ファイル読み込み
        if upload_file.name.endswith(".xlsx"):
            upload_file.seek(0)
            df = pd.read_excel(upload_file, sheet_name=0, dtype=str).fillna("")
        else:
            try:
                upload_file.seek(0)
                df = pd.read_csv(upload_file, encoding="utf-8-sig", dtype=str).fillna("")
            except Exception:
                upload_file.seek(0)
                df = pd.read_csv(upload_file, encoding="cp932", dtype=str).fillna("")

        required_cols = ["ファイル名", "ファイルパス"]
        missing_cols = [c for c in required_cols if c not in df.columns]
        has_folder_id = "フォルダID" in df.columns
        has_categories = all(c in df.columns for c in ["カテゴリ1", "カテゴリ2", "カテゴリ3"])

        if missing_cols:
            st.error(f"必須列が不足しています: {', '.join(missing_cols)}")
        elif not has_folder_id and not has_categories:
            st.error("「フォルダID」列 または 「カテゴリ1〜3」列が必要です")
        elif len(df) == 0:
            st.warning("データがありません。")
        else:
            st.info(f"📎 {len(df)} 件のデータを読み込みました")

            # フォルダ一覧を取得
            with st.spinner("フォルダ一覧を取得中..."):
                folders, folder_error = get_all_folders()

            if folder_error:
                st.error(f"フォルダ一覧の取得に失敗しました: {folder_error}")
            else:
                folder_name_to_id = {}
                folder_id_set = set()
                for f in folders:
                    folder_name_to_id[f["FolderName"]] = f["FolderId"]
                    folder_id_set.add(str(f["FolderId"]))

                # フォルダID解決 & ファイル存在チェック
                preview_data = []
                for idx, row in df.iterrows():
                    cat_path = ""
                    if has_categories:
                        cat_path = "/".join([
                            row.get("カテゴリ1", ""),
                            row.get("カテゴリ2", ""),
                            row.get("カテゴリ3", ""),
                        ]).strip("/")

                    folder_id = ""
                    target_folder_name = ""
                    if has_folder_id and row.get("フォルダID", "").strip():
                        fid = row["フォルダID"].strip()
                        if fid in folder_id_set:
                            folder_id = fid
                            status = "✅ OK"
                            for f in folders:
                                if str(f["FolderId"]) == fid:
                                    target_folder_name = f["FolderName"]
                                    break
                        else:
                            status = "❌ フォルダID不正"
                    elif has_categories:
                        target_folder_name = row.get("カテゴリ3", "").strip()
                        if not target_folder_name:
                            target_folder_name = row.get("カテゴリ2", "").strip()
                        if not target_folder_name:
                            target_folder_name = row.get("カテゴリ1", "").strip()
                        folder_id = folder_name_to_id.get(target_folder_name, "")
                        status = "✅ OK" if folder_id else "❌ フォルダ未検出"
                    else:
                        status = "❌ フォルダ指定なし"

                    # ファイルパス検証
                    file_path_local = row["ファイルパス"].strip()
                    if not file_path_local:
                        status = "❌ ファイルパス未入力"
                    elif not os.path.isfile(file_path_local):
                        status = "❌ ファイルが見つかりません"

                    file_name = row["ファイル名"].strip()
                    if not file_name:
                        status = "❌ ファイル名未入力"

                    preview_data.append({
                        "No": idx + 1,
                        "コピー先": f"{target_folder_name}（ID: {folder_id}）" if folder_id else target_folder_name,
                        "カテゴリパス": cat_path,
                        "ファイル名": file_name,
                        "ファイルパス": file_path_local,
                        "チェック": status,
                        "_folder_id": folder_id,
                        "_file_path": file_path_local,
                        "_file_name": file_name,
                    })

                # プレビュー表示
                preview_df = pd.DataFrame(preview_data)
                display_df = preview_df[["No", "コピー先", "カテゴリパス", "ファイル名", "ファイルパス", "チェック"]]

                ok_count = sum(1 for d in preview_data if d["チェック"] == "✅ OK")
                ng_count = len(preview_data) - ok_count

                if ng_count > 0:
                    st.warning(f"実行可能: {ok_count} 件 / エラー: {ng_count} 件（エラー行はスキップされます）")
                else:
                    st.success(f"全 {ok_count} 件 実行可能です")

                st.dataframe(display_df, use_container_width=True, hide_index=True)

                # 実行範囲（バッチ処理）
                st.divider()
                st.markdown("### 実行設定")
                if ok_count > 500:
                    st.info("⏱ Streamlit Cloudのタイムアウト対策のため、500件ずつの実行を推奨します")
                col_start, col_end = st.columns(2)
                with col_start:
                    batch_start = st.number_input("開始（No）", min_value=1, max_value=max(ok_count, 1), value=1, step=1, key="local_batch_start")
                with col_end:
                    batch_end_default = min(500, ok_count)
                    batch_end = st.number_input("終了（No）", min_value=1, max_value=max(ok_count, 1), value=max(batch_end_default, 1), step=1, key="local_batch_end")

                batch_size = batch_end - batch_start + 1
                st.markdown(f"**実行対象: {batch_start}〜{batch_end} 件目（{batch_size} 件）**")

                # 上書きオプション
                overwrite = st.checkbox("同名ファイルが存在する場合は上書きする", value=False, key="local_overwrite")

                # 実行ボタン
                if ok_count > 0 and st.button(f"📤 アップロード実行（{batch_start}〜{batch_end}件目）", type="primary", key="local_exec"):
                    progress = st.progress(0, text="アップロード中...")
                    stop_placeholder = st.empty()
                    results = []
                    stopped = False
                    all_ok_rows = [d for d in preview_data if d["チェック"] == "✅ OK"]
                    target_rows = all_ok_rows[batch_start - 1:batch_end]
                    total = len(target_rows)

                    for i, row_data in enumerate(target_rows):
                        if stop_placeholder.button("⏹ 停止", key=f"local_stop_{i}"):
                            stopped = True
                            break
                        progress.progress((i + 1) / total, text=f"アップロード中... ({i + 1}/{total}) {row_data['_file_name']}")

                        # ローカルファイルを読み込み
                        try:
                            with open(row_data["_file_path"], "rb") as local_f:
                                file_data = local_f.read()
                        except Exception as e:
                            results.append({
                                "No": row_data["No"],
                                "ファイル名": row_data["_file_name"],
                                "コピー先": row_data["コピー先"],
                                "結果": "❌ 失敗",
                                "エラー": f"ファイル読み込み失敗: {str(e)}",
                            })
                            continue

                        # 2MB制限チェック
                        if len(file_data) > 2 * 1024 * 1024:
                            results.append({
                                "No": row_data["No"],
                                "ファイル名": row_data["_file_name"],
                                "コピー先": row_data["コピー先"],
                                "結果": "❌ 失敗",
                                "エラー": f"ファイルサイズ超過: {len(file_data) / 1024 / 1024:.1f}MB（上限2MB）",
                            })
                            continue

                        # 拡張子を取得
                        ext = os.path.splitext(row_data["_file_path"])[1].lstrip(".").lower()
                        if not ext:
                            ext = "jpg"

                        # fileName（画像名）: 拡張子なし
                        api_file_name = row_data["_file_name"]

                        # filePath（URLスラッグ）: 原則「画像名 + 拡張子」。
                        # ただし R-Cabinet の filePath は 20バイト制限があり、画像名が長いと "画像名.jpg" が
                        # 超過する。旧実装は末尾から1文字ずつ削っていたため巻数サフィックス(_1〜_12 等)の数字が
                        # 落ち、別巻どうしが kg-...001_.jpg のように衝突→上書きしていた。
                        # 修正方針: 巻数サフィックスは絶対に壊さない。20バイト超の場合は
                        #   1) まず拡張子(.jpg)を外して画像名そのものを filePath にする
                        #      （R-Cabinet は拡張子なしの filePath を許容。例: 92317 等の運用実績あり）
                        #   2) 画像名自体が20バイトを超える場合のみ、_N サフィックスを維持したまま
                        #      ベース部（_ の前）を末尾から短縮する
                        file_path_name = f"{api_file_name}.{ext}"
                        if len(file_path_name.encode("utf-8")) > 20:
                            if len(api_file_name.encode("utf-8")) <= 20:
                                file_path_name = api_file_name          # 拡張子を外して全文維持
                            else:
                                base, sep, suffix = api_file_name.rpartition("_")
                                if sep:
                                    while base and len(f"{base}_{suffix}".encode("utf-8")) > 20:
                                        base = base[:-1]
                                    file_path_name = f"{base}_{suffix}" if base else suffix
                                else:
                                    trimmed = api_file_name
                                    while trimmed and len(trimmed.encode("utf-8")) > 20:
                                        trimmed = trimmed[:-1]
                                    file_path_name = trimmed

                        # アップロード
                        result = upload_image(
                            file_data=file_data,
                            file_name=api_file_name,
                            folder_id=row_data["_folder_id"],
                            file_path_name=file_path_name,
                            overwrite=overwrite,
                        )

                        results.append({
                            "No": row_data["No"],
                            "ファイル名": row_data["_file_name"],
                            "コピー先": row_data["コピー先"],
                            "結果": "✅ 成功" if result["success"] else "❌ 失敗",
                            "エラー": result.get("error", ""),
                        })

                        # API負荷軽減（3 req/sec制限）
                        if i < total - 1:
                            time.sleep(0.35)

                    progress.empty()
                    stop_placeholder.empty()

                    # 結果表示
                    success_count = sum(1 for r in results if r["結果"] == "✅ 成功")
                    fail_count = sum(1 for r in results if r["結果"] == "❌ 失敗")
                    processed = len(results)

                    if stopped:
                        st.warning(f"⏹ {processed} 件目で停止しました（成功: {success_count} / 失敗: {fail_count}）")
                    elif fail_count == 0:
                        st.success(f"全 {total} 件のアップロードが完了しました！")
                    elif success_count == 0:
                        st.error(f"全 {total} 件のアップロードに失敗しました")
                    else:
                        st.warning(f"成功: {success_count} / 失敗: {fail_count}")

                    st.dataframe(
                        pd.DataFrame(results),
                        use_container_width=True,
                        hide_index=True,
                    )

# ============================
# 💾 コピー：R-Cabi⇒Local
# ============================
elif mode == "💾 コピー：R-Cabi⇒Local":
    st.markdown("## 💾 コピー：R-Cabi⇒Local")
    st.markdown("指定フォルダの画像をフォルダ構成ごとローカルにダウンロードします。")

    st.warning("⚠ この機能はローカル実行時のみ使用できます（Streamlit Cloudではローカルにファイル保存できません）")

    # Excelテンプレートダウンロード
    if st.button("📥 テンプレートをダウンロード（フォルダ一覧付き）", key="dl_folder_tmpl_btn"):
        with st.spinner("フォルダ一覧を取得中..."):
            tmpl_folders, tmpl_error = get_all_folders()

        if tmpl_error:
            st.error(f"フォルダ一覧の取得に失敗しました: {tmpl_error}")
        else:
            styles, _ = get_openpyxl_styles()
            Font = styles['Font']
            PatternFill = styles['PatternFill']
            Alignment = styles['Alignment']
            from openpyxl import Workbook

            wb = Workbook()

            # シート1: ダウンロード指示
            ws1 = wb.active
            ws1.title = "ダウンロード指示"
            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            header_font = Font(name="Meiryo UI", bold=True, color="FFFFFF", size=10)
            cell_font = Font(name="Meiryo UI", size=10)

            cell = ws1.cell(row=1, column=1, value="フォルダID")
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

            ws1.cell(row=2, column=1, value="13054250").font = cell_font
            ws1.column_dimensions['A'].width = 16

            # シート2: フォルダ一覧
            ws2 = wb.create_sheet(title="フォルダ一覧")
            headers2 = ["フォルダID", "フォルダ名", "ディレクトリパス", "ファイル数"]
            for col_idx, header in enumerate(headers2, 1):
                cell = ws2.cell(row=1, column=col_idx, value=header)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")

            for row_idx, f in enumerate(tmpl_folders, 2):
                ws2.cell(row=row_idx, column=1, value=f["FolderId"]).font = cell_font
                ws2.cell(row=row_idx, column=2, value=f["FolderName"]).font = cell_font
                ws2.cell(row=row_idx, column=3, value=f["FolderPath"]).font = cell_font
                ws2.cell(row=row_idx, column=4, value=f["FileCount"]).font = cell_font

            ws2.column_dimensions['A'].width = 14
            ws2.column_dimensions['B'].width = 30
            ws2.column_dimensions['C'].width = 40
            ws2.column_dimensions['D'].width = 12

            excel_buffer = BytesIO()
            wb.save(excel_buffer)
            excel_buffer.seek(0)

            st.download_button(
                label="📥 ダウンロード",
                data=excel_buffer.getvalue(),
                file_name="folder_download_template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_folder_dl_template",
            )

    st.divider()

    # 保存先フォルダ
    save_root = st.text_input("保存先フォルダ", value=r"C:\Users\ssasa\Downloads\rcabinet_backup", key="dl_save_root")

    # CSV/Excelアップロード
    upload_file = st.file_uploader("CSV / Excelファイルを選択（フォルダID列が必要）", type=["csv", "xlsx"], key="folder_dl_file")

    if upload_file:
        # ファイル読み込み
        if upload_file.name.endswith(".xlsx"):
            upload_file.seek(0)
            df = pd.read_excel(upload_file, sheet_name=0, dtype=str).fillna("")
        else:
            try:
                upload_file.seek(0)
                df = pd.read_csv(upload_file, encoding="utf-8-sig", dtype=str).fillna("")
            except Exception:
                upload_file.seek(0)
                df = pd.read_csv(upload_file, encoding="cp932", dtype=str).fillna("")

        if "フォルダID" not in df.columns:
            st.error("「フォルダID」列が必要です")
        elif len(df) == 0:
            st.warning("データがありません。")
        else:
            folder_ids_input = [r.strip() for r in df["フォルダID"] if r.strip()]
            st.info(f"📎 {len(folder_ids_input)} 件のフォルダIDを読み込みました")

            # フォルダ一覧を取得して検証
            with st.spinner("フォルダ一覧を取得中..."):
                folders, folder_error = get_all_folders()

            if folder_error:
                st.error(f"フォルダ一覧の取得に失敗しました: {folder_error}")
            else:
                # フォルダID → 情報のマップ
                folder_map = {}
                for f in folders:
                    folder_map[str(f["FolderId"])] = f

                # 指定フォルダIDの検証 & サブフォルダ収集
                target_folders = []
                preview_rows = []

                for fid in folder_ids_input:
                    if fid not in folder_map:
                        preview_rows.append({
                            "フォルダID": fid,
                            "フォルダ名": "",
                            "パス": "",
                            "ファイル数": 0,
                            "チェック": "❌ フォルダID不正",
                        })
                        continue

                    f_info = folder_map[fid]
                    f_path = f_info["FolderPath"]

                    # このフォルダ自体を追加
                    if f_info not in target_folders:
                        target_folders.append(f_info)
                        preview_rows.append({
                            "フォルダID": fid,
                            "フォルダ名": f_info["FolderName"],
                            "パス": f_path,
                            "ファイル数": f_info["FileCount"],
                            "チェック": "✅ OK",
                        })

                    # サブフォルダを再帰的に収集（パスの前方一致）
                    for sf in folders:
                        sf_path = sf["FolderPath"]
                        sf_id = str(sf["FolderId"])
                        if sf_id != fid and sf_path.startswith(f_path + "/"):
                            if sf not in target_folders:
                                target_folders.append(sf)
                                preview_rows.append({
                                    "フォルダID": sf_id,
                                    "フォルダ名": sf["FolderName"],
                                    "パス": sf_path,
                                    "ファイル数": sf["FileCount"],
                                    "チェック": "✅ OK（サブフォルダ）",
                                })

                ok_count = sum(1 for r in preview_rows if "OK" in r["チェック"])
                ng_count = len(preview_rows) - ok_count
                total_files = sum(int(r.get("ファイル数", 0)) for r in preview_rows if "OK" in r["チェック"])

                if ng_count > 0:
                    st.warning(f"対象フォルダ: {ok_count} 件 / エラー: {ng_count} 件")
                else:
                    st.success(f"対象フォルダ: {ok_count} 件（推定ファイル数: {total_files} 件）")

                st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)

                if ok_count > 0:
                    st.divider()

                    # 実行ボタン
                    if st.button(f"📥 ダウンロード実行（{ok_count} フォルダ / 推定 {total_files} ファイル）", type="primary", key="folder_dl_exec"):
                        os.makedirs(save_root, exist_ok=True)

                        progress = st.progress(0, text="ダウンロード準備中...")
                        stop_placeholder = st.empty()
                        results = []
                        stopped = False
                        total_folder_count = len(target_folders)

                        # FolderPath → FolderName マップを構築（パス→表示名変換用）
                        path_to_name = {}
                        for f in folders:
                            path_to_name[f["FolderPath"]] = f["FolderName"]

                        def build_display_path(folder_path):
                            """FolderPathの各階層をFolderNameに変換"""
                            parts = folder_path.strip("/").split("/")
                            display_parts = []
                            for i in range(len(parts)):
                                partial = "/" + "/".join(parts[:i + 1])
                                display_parts.append(path_to_name.get(partial, parts[i]))
                            return os.sep.join(display_parts)

                        for fi, folder_info in enumerate(target_folders):
                            if stop_placeholder.button("⏹ 停止", key=f"dl_stop_{fi}"):
                                stopped = True
                                break

                            fid = str(folder_info["FolderId"])
                            f_path = folder_info["FolderPath"]
                            f_name = folder_info["FolderName"]

                            progress.progress(
                                (fi + 1) / total_folder_count,
                                text=f"フォルダ取得中... ({fi + 1}/{total_folder_count}) {f_name}"
                            )

                            # ローカルのフォルダパスを構築（フォルダ名で作成）
                            display_path = build_display_path(f_path)
                            local_folder = os.path.join(save_root, display_path)
                            os.makedirs(local_folder, exist_ok=True)

                            # フォルダ内ファイル一覧を取得
                            files, files_error = get_folder_files(int(fid))

                            # パス分解
                            path_parts = f_path.split("/")
                            cat1 = path_parts[0] if len(path_parts) > 0 else ""
                            cat2 = path_parts[1] if len(path_parts) > 1 else ""
                            cat3 = path_parts[2] if len(path_parts) > 2 else ""

                            if files_error:
                                results.append({
                                    "カテゴリ1": cat1,
                                    "カテゴリ2": cat2,
                                    "カテゴリ3": cat3,
                                    "ファイル名": "",
                                    "結果": "❌ 失敗",
                                    "エラー": f"ファイル一覧取得失敗: {files_error}",
                                })
                                continue

                            if not files:
                                continue

                            for file_info in files:
                                if stopped:
                                    break

                                file_url = file_info["FileUrl"]
                                # FilePath（拡張子付き）を優先、なければURLから拡張子を補完
                                file_name_raw = file_info["FileName"]
                                file_path_name = file_info.get("FilePath", "")
                                if file_path_name:
                                    file_name = file_path_name
                                elif file_url and "." in file_url.rsplit("/", 1)[-1]:
                                    ext = file_url.rsplit(".", 1)[-1]
                                    file_name = f"{file_name_raw}.{ext}"
                                else:
                                    file_name = file_name_raw

                                progress.progress(
                                    (fi + 1) / total_folder_count,
                                    text=f"ダウンロード中... フォルダ({fi + 1}/{total_folder_count}) {file_name}"
                                )

                                try:
                                    img_response = requests.get(file_url, timeout=30)
                                    if img_response.status_code != 200:
                                        results.append({
                                            "カテゴリ1": cat1,
                                            "カテゴリ2": cat2,
                                            "カテゴリ3": cat3,
                                            "ファイル名": file_name,
                                            "結果": "❌ 失敗",
                                            "エラー": f"HTTP {img_response.status_code}",
                                        })
                                        continue

                                    local_file_path = os.path.join(local_folder, file_name)
                                    with open(local_file_path, "wb") as lf:
                                        lf.write(img_response.content)

                                    results.append({
                                        "カテゴリ1": cat1,
                                        "カテゴリ2": cat2,
                                        "カテゴリ3": cat3,
                                        "ファイル名": file_name,
                                        "結果": "✅ 成功",
                                        "エラー": "",
                                    })

                                except requests.exceptions.RequestException as e:
                                    results.append({
                                        "カテゴリ1": cat1,
                                        "カテゴリ2": cat2,
                                        "カテゴリ3": cat3,
                                        "ファイル名": file_name,
                                        "結果": "❌ 失敗",
                                        "エラー": str(e),
                                    })
                                except OSError as e:
                                    results.append({
                                        "カテゴリ1": cat1,
                                        "カテゴリ2": cat2,
                                        "カテゴリ3": cat3,
                                        "ファイル名": file_name,
                                        "結果": "❌ 失敗",
                                        "エラー": f"保存失敗: {str(e)}",
                                    })

                                time.sleep(0.2)

                            if stopped:
                                break
                            time.sleep(0.3)

                        progress.empty()
                        stop_placeholder.empty()

                        # 結果表示
                        success_count = sum(1 for r in results if r["結果"] == "✅ 成功")
                        fail_count = sum(1 for r in results if r["結果"] == "❌ 失敗")

                        if stopped:
                            st.warning(f"⏹ 停止しました（成功: {success_count} / 失敗: {fail_count}）")
                        elif fail_count == 0:
                            st.success(f"全 {success_count} 件のダウンロードが完了しました！")
                        elif success_count == 0:
                            st.error(f"全 {fail_count} 件のダウンロードに失敗しました")
                        else:
                            st.warning(f"成功: {success_count} / 失敗: {fail_count}")

                        st.markdown(f"**保存先:** `{save_root}`")

                        result_df = pd.DataFrame(results)
                        st.dataframe(result_df, use_container_width=True, hide_index=True)

                        # 結果Excelダウンロード
                        if results:
                            styles, _ = get_openpyxl_styles()
                            Font = styles['Font']
                            PatternFill = styles['PatternFill']
                            Alignment = styles['Alignment']
                            from openpyxl import Workbook

                            wb = Workbook()
                            ws = wb.active
                            ws.title = "ダウンロード結果"

                            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                            header_font = Font(name="Meiryo UI", bold=True, color="FFFFFF", size=10)
                            cell_font = Font(name="Meiryo UI", size=10)

                            headers = ["No", "カテゴリ1", "カテゴリ2", "カテゴリ3", "ファイル名", "結果", "エラー"]
                            for col_idx, header in enumerate(headers, 1):
                                cell = ws.cell(row=1, column=col_idx, value=header)
                                cell.fill = header_fill
                                cell.font = header_font
                                cell.alignment = Alignment(horizontal="center")

                            for row_idx, r in enumerate(results, 2):
                                ws.cell(row=row_idx, column=1, value=row_idx - 1).font = cell_font
                                ws.cell(row=row_idx, column=2, value=r["カテゴリ1"]).font = cell_font
                                ws.cell(row=row_idx, column=3, value=r["カテゴリ2"]).font = cell_font
                                ws.cell(row=row_idx, column=4, value=r["カテゴリ3"]).font = cell_font
                                ws.cell(row=row_idx, column=5, value=r["ファイル名"]).font = cell_font
                                ws.cell(row=row_idx, column=6, value=r["結果"]).font = cell_font
                                ws.cell(row=row_idx, column=7, value=r.get("エラー", "")).font = cell_font

                            ws.column_dimensions['A'].width = 8
                            ws.column_dimensions['B'].width = 18
                            ws.column_dimensions['C'].width = 18
                            ws.column_dimensions['D'].width = 18
                            ws.column_dimensions['E'].width = 24
                            ws.column_dimensions['F'].width = 10
                            ws.column_dimensions['G'].width = 40

                            result_buffer = BytesIO()
                            wb.save(result_buffer)
                            result_buffer.seek(0)

                            st.download_button(
                                label="📥 結果をExcelでダウンロード",
                                data=result_buffer.getvalue(),
                                file_name=f"download_result_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="dl_result_xlsx",
                            )
