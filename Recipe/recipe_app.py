import re
import unicodedata
import os
from io import BytesIO
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit

import pandas as pd
import streamlit as st
from openpyxl import load_workbook


# =========================
# パス（OneDrive配下）
# =========================
BASE = Path(os.environ.get("OneDrive", "")) / "タブレット用"
DB_PATH = BASE / "recipe_db.xlsx"
SHOTS_ROOT = BASE / "RecipeShots"
SHEET_NAME = "Recipes"


# =========================
# ユーティリティ
# =========================
def norm(x) -> str:
    if x is None:
        return ""
    s = str(x).strip().lower()
    s = re.sub(r"\s+", " ", s)
    return s

def is_blank(x) -> bool:
    if x is None:
        return True
    try:
        if pd.isna(x):
            return True
    except Exception:
        pass
    return str(x).strip() == ""

def safe_str(x) -> str:
    if is_blank(x):
        return ""
    return str(x).strip()

def norm_rating(x) -> str:
    if x is None:
        return ""
    try:
        if pd.isna(x):
            return ""
    except Exception:
        pass
    return str(x).strip().upper()

def clean_url_for_mobile(u: str) -> str:
    u = (u or "").strip()
    if not u:
        return ""
    sp = urlsplit(u)
    # query（?以降）と fragment（#以降）を落とす
    return urlunsplit((sp.scheme, sp.netloc, sp.path, "", ""))

def list_images(folder: Path):
    exts = ["*.png", "*.jpg", "*.jpeg", "*.webp"]
    files = []
    for pat in exts:
        files.extend(folder.glob(pat))
    return sorted(files)

# =========================
# Excel 書き戻し（ジャンル/評価）
# =========================
def save_genre_rating_to_excel(recipe_id: str, genre1: str, genre2: str, rating: str) -> None:
    """
    Recipesシートの該当RecipeID行の
      ジャンル1・ジャンル2列（上書き）
      評価列（上書き：空もOK）
    を保存する
    """
    wb = load_workbook(DB_PATH)
    ws = wb[SHEET_NAME]

    header = [c.value for c in ws[1]]
    for col in ["RecipeID", "ジャンル1", "ジャンル2", "評価"]:
        if col not in header:
            wb.close()
            raise ValueError(f"Excelに '{col}' 列が見つかりません（ヘッダー名を確認）")

    col_id = header.index("RecipeID") + 1
    col_genre1 = header.index("ジャンル1") + 1
    col_genre2 = header.index("ジャンル2") + 1
    col_rate = header.index("評価") + 1

    target_row = None
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, col_id).value
        if v is not None and str(v).strip() == str(recipe_id).strip():
            target_row = r
            break

    if target_row is None:
        wb.close()
        raise ValueError(f"RecipeID {recipe_id} が見つかりません")

    ws.cell(target_row, col_genre1).value = genre1 or None
    ws.cell(target_row, col_genre2).value = genre2 or None
    ws.cell(target_row, col_rate).value = (rating or "").strip().upper()

    wb.save(DB_PATH)
    wb.close()


# =========================
# データ読み込み
# =========================
@st.cache_data
def load_recipes(mtime_ns):
    if not DB_PATH.exists():
        raise FileNotFoundError(f"DBが見つかりません: {DB_PATH}")

    df = pd.read_excel(DB_PATH, sheet_name=SHEET_NAME)

    # 必須列
    need = ["RecipeID", "レシピ名", "主材料1", "主材料2", "主材料3", "ジャンル1", "ジャンル2"]
    miss = [c for c in need if c not in df.columns]
    if miss:
        raise ValueError(f"{SHEET_NAME}に必要列がありません: {miss}")

    # 任意列（無くても動く）
    for c in ["評価", "URL"]:
        if c not in df.columns:
            df[c] = ""

    # RecipeID を文字列化
    df["RecipeID"] = df["RecipeID"].astype(str).str.strip()

    return df


@st.cache_data
def load_choices(mtime_ns):
    choices = pd.read_excel(DB_PATH, sheet_name="選択リスト")
    return {c: list(dict.fromkeys(v for x in choices[c] if (v := safe_str(x))))
            for c in ["評価", "ジャンル1", "ジャンル2"]}


# =========================
# フィルター
# =========================
def filter_recipes(
    df: pd.DataFrame,
    kw: str,
    genre1_sel: list[str],
    genre2_sel: list[str],
    rating_opt: str,
    mat1: str,
    mat2: str,
    mat_mode: str,
) -> pd.DataFrame:

    # ここが必要（フィルタの土台）
    f = pd.Series(True, index=df.index)

    # 評価（現行仕様を維持）
    rr = df["評価"].map(norm_rating)
    if rating_opt == "選択しない":
        pass
    elif rating_opt == "全て":
        f &= rr.isin(["A", "B", "C"])
    else:
        f &= rr.eq(rating_opt)

    # ジャンル（複数選択）
    for col, selected in [("ジャンル1", genre1_sel), ("ジャンル2", genre2_sel)]:
        if selected:
            f &= df[col].map(safe_str).isin(selected)

    # レシピ名（部分一致）
    if kw:
        f &= df["レシピ名"].astype(str).map(norm).str.contains(re.escape(norm(kw)), na=False)

    # 主材料（2入力＋AND/OR）
    mat1 = safe_str(mat1)
    mat2 = safe_str(mat2)
    # 「なし」は材料指定なしとして扱う
    mat1 = "" if mat1 == "なし" else mat1
    mat2 = "" if mat2 == "なし" else mat2
    mat_mode = (mat_mode or "AND").strip().upper()

    def has_material(term: str) -> pd.Series:
        v = re.escape(norm(term))
        return (
            df["主材料1"].astype(str).map(norm).str.contains(v, na=False)
            | df["主材料2"].astype(str).map(norm).str.contains(v, na=False)
            | df["主材料3"].astype(str).map(norm).str.contains(v, na=False)
        )

    if mat1 or mat2:
        if mat1 and mat2:
            if mat_mode == "AND":
                f &= has_material(mat1) & has_material(mat2)
            else:  # OR
                f &= has_material(mat1) | has_material(mat2)
        else:
            f &= has_material(mat1 or mat2)

    return df[f].copy()




# =========================
# ページ状態
# =========================
if "page" not in st.session_state:
    st.session_state.page = "search"   # search / select / view / tag

# 検索条件の保持
st.session_state.setdefault("kw", "")
st.session_state.setdefault("m", "")
st.session_state.setdefault("genre1_sel", [])
st.session_state.setdefault("genre2_sel", [])
st.session_state.setdefault("rating_opt", "選択しない")
st.session_state.setdefault("selected_ids", [])
st.session_state.setdefault("tag_rid", "")


# =========================
# UI
# =========================
st.set_page_config(page_title="レシピ検索", layout="wide")
st.title("レシピ検索（材料表＋調理法）")

try:
    mtime = DB_PATH.stat().st_mtime_ns
    df = load_recipes(mtime).copy()
    choices = load_choices(mtime)
except Exception as e:
    st.error(f"Excelの読み込みに失敗しました: {e}")
    st.stop()

ALL_GENRES1 = choices["ジャンル1"]
ALL_GENRES2 = choices["ジャンル2"]
RATING_OPTIONS = ["選択しない", "全て"] + choices["評価"]

# 共通：検索結果
def get_res():
    return filter_recipes(
        df,
        st.session_state.kw,
        st.session_state.genre1_sel,
        st.session_state.genre2_sel,
        st.session_state.rating_opt,
        st.session_state.get("mat1", ""),
        st.session_state.get("mat2", ""),
        st.session_state.get("mat_mode", "AND"),
    )



# =========================
# ページ：search
# =========================
if st.session_state.page == "search":
    st.subheader("① 検索条件")

    kw = st.text_input("レシピ名（部分一致）", value=st.session_state.kw)
    st.subheader("主材料検索")

    col1, col2, col3 = st.columns([3, 3, 2])

    with col1:
        mat1 = st.text_input(
            "主材料①",
            value=st.session_state.get("mat1", "")
        )

    with col2:
        mat2 = st.text_input(
            "主材料②（任意）",
            value=st.session_state.get("mat2", "")
        )

    with col3:
        mat_mode = st.radio(
            "条件",
            ["AND", "OR"],
            horizontal=True,
            index=0 if st.session_state.get("mat_mode", "AND") == "AND" else 1,
        )

    st.caption("※ 主材料は空欄または「なし」で指定なしになります。AND／ORは2つ指定した場合のみ有効です。")

    # セッション保存（ページ切替や再描画対策）
    st.session_state.mat1 = mat1
    st.session_state.mat2 = mat2
    st.session_state.mat_mode = mat_mode


    g1, g2 = st.columns(2)
    with g1:
        genre1_sel = st.multiselect("ジャンル1（複数選択可）", ALL_GENRES1,
            default=[g for g in st.session_state.genre1_sel if g in ALL_GENRES1])
    with g2:
        genre2_sel = st.multiselect("ジャンル2（複数選択可）", ALL_GENRES2,
            default=[g for g in st.session_state.genre2_sel if g in ALL_GENRES2])

    rating_opt = st.selectbox("評価", RATING_OPTIONS,
        index=RATING_OPTIONS.index(st.session_state.rating_opt)
        if st.session_state.rating_opt in RATING_OPTIONS else 0)

    c1, c2, c3 = st.columns(3)

    with c1:
        if st.button("検索する", use_container_width=True):
            st.session_state.kw = kw
            st.session_state.genre1_sel = genre1_sel
            st.session_state.genre2_sel = genre2_sel
            st.session_state.rating_opt = rating_opt

            # ---- 主材料（新方式） ----
            st.session_state.mat1 = mat1
            st.session_state.mat2 = mat2
            st.session_state.mat_mode = mat_mode

            st.session_state.page = "select"
            st.session_state.selected_ids = []

            st.rerun()


    with c2:
        if st.button("条件クリア", use_container_width=True):
            st.session_state.kw = ""

            # ---- 主材料（新方式） ----
            st.session_state.mat1 = ""
            st.session_state.mat2 = ""
            st.session_state.mat_mode = "AND"

            st.session_state.genre1_sel = []
            st.session_state.genre2_sel = []
            st.session_state.rating_opt = "選択しない"
            st.session_state.selected_ids = []

            st.rerun()


    with c3:
        if st.button("ジャンル登録（R番号）", use_container_width=True):
            st.session_state.page = "tag"
            st.rerun()

    st.caption("※ まず「ジャンル」で絞ってから、名前/材料で探すと500件でも速いです。")
    st.stop()

# =========================
# ページ：select
# =========================
if st.session_state.page == "select":
    st.subheader("② 候補から選択")

    res = get_res()
    st.caption(f"該当: {len(res)}件")

    if len(res) == 0:
        st.info("条件に一致するレシピがありません。")
        if st.button("← 検索へ戻る"):
            st.session_state.page = "search"
            st.rerun()
        st.stop()

    # 検索結果の全項目をExcelに出力（元DBは変更しない）
    excel_buffer = BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        res.to_excel(writer, sheet_name=SHEET_NAME, index=False)
        ws = writer.sheets[SHEET_NAME]
        # 日本語の全角文字も考慮し、検索結果に合わせて列幅を調整
        for cells in ws.iter_cols():
            if cells[0].value not in ("ShotsFolder", "レシピ名"):
                continue
            width = max(
                (sum(2 if unicodedata.east_asian_width(ch) in ("F", "W", "A") else 1
                     for ch in line)
                 for cell in cells if cell.value is not None
                 for line in str(cell.value).splitlines()),
                default=0,
            )
            ws.column_dimensions[cells[0].column_letter].width = min(255, max(20, width + 6))

    st.download_button(
        "検索結果をExcelに出力",
        data=excel_buffer.getvalue(),
        file_name=f"レシピ検索結果_{datetime.now():%Y-%m-%d_%H%M%S}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    show_cols = ["RecipeID", "レシピ名", "主材料1", "主材料2", "主材料3", "評価", "ジャンル1", "ジャンル2"]
    st.dataframe(res[show_cols], hide_index=True, use_container_width=True)

    # 複数選択（タブレット安定）
    def make_label(r):
        rid = safe_str(r.get("RecipeID", ""))
        rate = norm_rating(r.get("評価", ""))
        name = safe_str(r.get("レシピ名", ""))
        rate_disp = rate if rate else "-"
        return f"{rid} | {rate_disp} | {name}"

    options = res["RecipeID"].astype(str).tolist()
    label_map = {rid: make_label(res[res["RecipeID"] == rid].iloc[0]) for rid in options}

    selected = st.multiselect(
        "表示するレシピ（複数選択可）",
        options=options,
        default=[r for r in st.session_state.selected_ids if r in options],
        format_func=lambda x: label_map.get(x, x),
    )
    st.session_state.selected_ids = selected

    c1, c2, c3 = st.columns(3)
    with c1:
        if st.button("← 検索へ戻る", use_container_width=True):
            st.session_state.page = "search"
            st.rerun()
    with c2:
        if st.button("ジャンル登録（R番号）", use_container_width=True):
            st.session_state.page = "tag"
            st.rerun()
    with c3:
        if st.button("表示する", use_container_width=True):
            if not selected:
                st.warning("表示するレシピを選んでください。")
            else:
                st.session_state.page = "view"
                st.rerun()

    st.stop()

# =========================
# ページ：view
# =========================
if st.session_state.page == "view":
    st.subheader("③ レシピ表示")

    res = df
    selected = st.session_state.selected_ids

    if not selected:
        st.info("表示するレシピが未選択です。")
        if st.button("← 候補へ戻る"):
            st.session_state.page = "select"
            st.rerun()
        st.stop()

    c1, c2 = st.columns(2)
    with c1:
        if st.button("← 候補へ戻る", use_container_width=True):
            st.session_state.page = "select"
            st.rerun()
    with c2:
        if st.button("ジャンル登録（R番号）", use_container_width=True):
            st.session_state.page = "tag"
            st.rerun()

    for rid in selected:
        hit = res[res["RecipeID"].astype(str) == str(rid)]
        if hit.empty:
            continue
        row = hit.iloc[0]

        st.divider()
        st.subheader(f"{safe_str(row['レシピ名'])}（{rid}）")
        st.write(
            f"主材料: {safe_str(row.get('主材料1',''))} / "
            f"{safe_str(row.get('主材料2',''))} / "
            f"{safe_str(row.get('主材料3',''))}"
        )
        st.write(f"評価: {norm_rating(row.get('評価','')) or '（未入力）'}")
        st.write(f"ジャンル1: {safe_str(row.get('ジャンル1')) or '（未入力）'}")
        st.write(f"ジャンル2: {safe_str(row.get('ジャンル2')) or '（未入力）'}")

        # URL（参考）
        url_raw = safe_str(row.get("URL", ""))
        url = clean_url_for_mobile(url_raw)
        if url:
            if "kurashiru.com" in url:
                st.caption("※ クラシルはタブレットでは会員/誘導表示になる場合があります（画像が正本です）。")
            st.link_button("参考URLを開く", url)
        else:
            st.write("URL: URLはない")

        # 画像
        rdir = SHOTS_ROOT / str(rid)
        if not rdir.exists():
            st.error(f"画像フォルダが見つかりません: {rdir}")
            continue

        imgs = list_images(rdir)
        if not imgs:
            st.warning(f"{rdir} に画像がありません。")
            continue

        st.info("上から順に表示します。最初を材料、続きが調理法になるように並び（ファイル名）を揃えると便利です。")
        for p in imgs:
            st.image(str(p), caption=p.name, use_container_width=True)

    st.stop()


# =========================
# ページ：tag（R番号でジャンル/評価を編集）
# =========================
if st.session_state.page == "tag":
    st.subheader("ジャンル登録（R番号で編集）")

    rid = st.text_input("RecipeID（例：R123）", value=st.session_state.get("tag_rid", "")).strip()
    st.session_state.tag_rid = rid

    c1, c2, c3 = st.columns(3)
    with c1:
        if st.button("← 検索へ戻る", use_container_width=True):
            st.session_state.page = "search"
            st.rerun()
    with c2:
        if st.button("← 候補へ戻る", use_container_width=True):
            st.session_state.page = "select"
            st.rerun()
    with c3:
        if st.button("← 表示へ戻る", use_container_width=True):
            st.session_state.page = "view"
            st.rerun()

    if not rid:
        st.info("RecipeIDを入力してください。")
        st.stop()

    hit = df[df["RecipeID"].astype(str) == rid]
    if hit.empty:
        st.error(f"{rid} が見つかりません。")
        st.stop()

    row = hit.iloc[0]
    st.subheader(safe_str(row["レシピ名"]))

    # 選択リストを使用。既存のリスト外の値は誤消去を防ぐため保持。
    def edit_choice(col, values):
        current = safe_str(row.get(col))
        opts = [""] + values
        if current not in opts:
            opts.append(current)
            st.warning(f"{col} の現在値「{current}」は選択リストにありません。")
        return st.selectbox(col, opts, index=opts.index(current), key=f"edit_{rid}_{col}")

    genre1 = edit_choice("ジャンル1", ALL_GENRES1)
    genre2 = edit_choice("ジャンル2", ALL_GENRES2)
    rating = edit_choice("評価", choices["評価"])

    st.caption("※ Excel( recipe_db.xlsx )を開いていると保存に失敗することがあります。保存時は閉じてください。")

    if st.button("保存（Excelへ反映）", use_container_width=True):
        try:
            save_genre_rating_to_excel(rid, genre1, genre2, rating)
            st.success("保存しました。")

            # ---- 追加：入力R番号をクリア ----
            st.session_state.tag_rid = ""

            # DB再読み込み
            st.cache_data.clear()

            # 画面をリフレッシュ
            st.rerun()

        except Exception as e:
            st.error(f"保存に失敗しました: {e}")


    st.stop()
