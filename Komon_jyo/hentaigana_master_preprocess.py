import streamlit as st
import cv2
import numpy as np
from PIL import Image
from io import BytesIO

# 既存プログラムの画像抽出機能を利用
from hentaigana_search import FILE, load_data

TARGET_SIZE = 128
MARGIN = 8
DISPLAY_SIZE = 140


# 画像前処理
def preprocess(image_bytes, min_area=5):

    # 透明な背景がある場合は白にする
    original = Image.open(
        BytesIO(image_bytes)
    ).convert("RGBA")

    background = Image.new(
        "RGBA", original.size, "white"
    )

    original = Image.alpha_composite(
        background, original
    ).convert("RGB")

    rgb = np.array(original)

    # グレースケール化
    gray = cv2.cvtColor(
        rgb, cv2.COLOR_RGB2GRAY
    )

    # 自動白黒二値化
    threshold, binary = cv2.threshold(
        gray, 0, 255,
        cv2.THRESH_BINARY + cv2.THRESH_OTSU
    )

    # 微小ノイズ除去
    foreground = (binary == 0).astype(np.uint8)

    num_labels, labels, stats, _ = (
        cv2.connectedComponentsWithStats(
            foreground,
            connectivity=8
        )
    )

    cleaned = np.full_like(binary, 255)

    for i in range(1, num_labels):

        area = stats[i, cv2.CC_STAT_AREA]

        if area >= min_area:
            cleaned[labels == i] = 0

    # 余白除去
    ys, xs = np.where(cleaned == 0)

    if len(xs) == 0:
        raise ValueError("文字を抽出できません")

    cropped = cleaned[
        ys.min():ys.max() + 1,
        xs.min():xs.max() + 1
    ]

    # サイズ統一
    h, w = cropped.shape

    available = TARGET_SIZE - MARGIN * 2

    scale = min(
        available / w,
        available / h
    )

    new_w = max(1, round(w * scale))
    new_h = max(1, round(h * scale))

    resized = cv2.resize(
        cropped,
        (new_w, new_h),
        interpolation=cv2.INTER_NEAREST
    )

    normalized = np.full(
        (TARGET_SIZE, TARGET_SIZE),
        255,
        dtype=np.uint8
    )

    x = (TARGET_SIZE - new_w) // 2
    y = (TARGET_SIZE - new_h) // 2

    normalized[
        y:y + new_h,
        x:x + new_w
    ] = resized

    return rgb, normalized, int(threshold)


# 表示用画像
def display_image(img):

    pil_img = Image.fromarray(img).convert("RGB")

    w, h = pil_img.size

    scale = min(
        DISPLAY_SIZE / w,
        DISPLAY_SIZE / h
    )

    new_w = max(1, round(w * scale))
    new_h = max(1, round(h * scale))

    pil_img = pil_img.resize(
        (new_w, new_h),
        Image.Resampling.NEAREST
    )

    canvas = Image.new(
        "RGB",
        (DISPLAY_SIZE, DISPLAY_SIZE),
        "white"
    )

    canvas.paste(
        pil_img,
        (
            (DISPLAY_SIZE - new_w) // 2,
            (DISPLAY_SIZE - new_h) // 2
        )
    )

    return canvas


# Excel読み込み
@st.cache_data
def cached_load(path, stamp):

    return load_data(path)


# 全画像の前処理
@st.cache_data
def process_master(rows, min_area):

    results = []
    errors = []

    for row in rows:

        try:

            if not row.get("image"):
                raise ValueError("画像なし")

            original, normalized, threshold = (
                preprocess(
                    row["image"],
                    min_area
                )
            )

            results.append({
                "ID": row.get("A", ""),
                "reading": row.get("B", ""),
                "mother": row.get("C", ""),
                "source": row.get("E", ""),
                "original": original,
                "normalized": normalized,
                "threshold": threshold
            })

        except Exception as e:

            errors.append({
                "ID": row.get("A", ""),
                "読み": row.get("B", ""),
                "字母": row.get("C", ""),
                "エラー": str(e)
            })

    return results, errors


# Streamlit画面
st.set_page_config(
    page_title="変体仮名マスター画像前処理",
    layout="wide"
)

st.title("変体仮名画像類似検索")

st.subheader(
    "第2段階：マスター画像の抽出と前処理"
)

try:

    rows = cached_load(
        str(FILE),
        FILE.stat().st_mtime_ns
    )

except Exception as e:

    st.error(f"Excel読み込みエラー：{e}")
    st.stop()


min_area = st.slider(
    "残す黒領域の最小面積",
    min_value=1,
    max_value=50,
    value=5
)

with st.spinner("マスター画像を処理しています..."):

    results, errors = process_master(
        rows,
        min_area
    )


# 処理結果集計
c1, c2, c3 = st.columns(3)

c1.metric("マスター登録文字数", len(rows))
c2.metric("前処理成功数", len(results))
c3.metric("前処理失敗数", len(errors))

if errors:

    st.warning("処理できなかった文字があります")
    st.dataframe(errors)

if not results:

    st.stop()


# 読みによる絞り込み
readings = ["すべて"] + list(
    dict.fromkeys(
        r["reading"] for r in results
    )
)

reading = st.selectbox(
    "読み",
    readings
)

found = [
    r for r in results
    if reading == "すべて"
    or r["reading"] == reading
]

st.write(f"表示対象：{len(found)}文字")


# ページ分割
PAGE_SIZE = 20

page_count = (
    len(found) + PAGE_SIZE - 1
) // PAGE_SIZE

page = st.number_input(
    "表示ページ",
    min_value=1,
    max_value=page_count,
    value=1,
    step=1,
    key=f"page_{reading}"
)

start = (page - 1) * PAGE_SIZE

visible = found[
    start:start + PAGE_SIZE
]


# 原画像と処理済み画像の比較
for i in range(0, len(visible), 5):

    cols = st.columns(5)

    for col, r in zip(
        cols, visible[i:i + 5]
    ):

        with col:

            st.markdown(
                f"**{r['reading']} ／ {r['mother']}**"
            )

            left, right = st.columns(2)

            with left:

                st.caption("原画像")

                st.image(
                    display_image(r["original"]),
                    use_container_width=True
                )

            with right:

                st.caption("処理済み")

                st.image(
                    display_image(r["normalized"]),
                    use_container_width=True
                )

            st.caption(f"ID：{r['ID']}")

            st.caption(
                f"しきい値：{r['threshold']}"
            )

    st.divider()