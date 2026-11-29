import streamlit as st
import cv2
import numpy as np
from PIL import Image
from pathlib import Path
from io import BytesIO

# 試験用画像の保存フォルダ
IMAGE_DIR = (
    Path.home()
    / "OneDrive"
    / "ドキュメント"
    / "PythonWork"
    / "Komon_jyo"
    / "01_Test_Image"
)

# 基本設定
TARGET_SIZE = 128
MARGIN = 8
DISPLAY_SIZE = 180


# 微小ノイズ除去
def remove_noise(binary, min_area):

    foreground = (binary == 0).astype(np.uint8)

    num_labels, labels, stats, centroids = (
        cv2.connectedComponentsWithStats(
            foreground,
            connectivity=8
        )
    )

    cleaned = np.full_like(binary, 255)
    removed_count = 0

    for i in range(1, num_labels):

        area = stats[i, cv2.CC_STAT_AREA]

        if area >= min_area:
            cleaned[labels == i] = 0
        else:
            removed_count += 1

    return cleaned, removed_count


# 余白除去
def crop_image(binary):

    ys, xs = np.where(binary == 0)

    if len(xs) == 0:
        return None

    return binary[
        ys.min():ys.max() + 1,
        xs.min():xs.max() + 1
    ]


# 画像サイズ統一
def normalize_image(cropped):

    h, w = cropped.shape

    available_size = TARGET_SIZE - MARGIN * 2

    scale = min(
        available_size / w,
        available_size / h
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

    return normalized


# 画面表示用画像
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

    x = (DISPLAY_SIZE - new_w) // 2
    y = (DISPLAY_SIZE - new_h) // 2

    canvas.paste(pil_img, (x, y))

    return canvas


# Streamlit画面設定
st.set_page_config(
    page_title="変体仮名画像類似検索",
    layout="wide"
)

st.title("変体仮名画像類似検索")

st.subheader(
    "第1段階：画像の読み込みと前処理（改良版）"
)


# 画像ファイルの選択
if not IMAGE_DIR.exists():
    st.error(
        f"フォルダが見つかりません：{IMAGE_DIR}"
    )
    st.stop()

files = sorted(
    p for p in IMAGE_DIR.iterdir()
    if p.suffix.lower() in [".png", ".jpg", ".jpeg"]
    and not p.stem.endswith("_normalized")
)

if not files:
    st.warning("試験用画像がありません。")
    st.stop()

selected = st.selectbox(
    "試験用画像を選択",
    files,
    format_func=lambda p: p.name
)


# ① 原画像
original = Image.open(selected).convert("RGB")
rgb = np.array(original)


# ② グレースケール化
gray = cv2.cvtColor(
    rgb,
    cv2.COLOR_RGB2GRAY
)


# 自動しきい値
auto_threshold, _ = cv2.threshold(
    gray,
    0,
    255,
    cv2.THRESH_BINARY + cv2.THRESH_OTSU
)

st.write(
    f"自動しきい値：{int(auto_threshold)}"
)


# 調整スライダー
col1, col2 = st.columns(2)

with col1:

    threshold = st.slider(
        "白黒二値化のしきい値",
        min_value=0,
        max_value=255,
        value=int(auto_threshold),
        key=f"threshold_{selected.name}"
    )

with col2:

    min_area = st.slider(
        "残す黒領域の最小面積（ピクセル数）",
        min_value=1,
        max_value=50,
        value=5,
        key=f"noise_{selected.name}"
    )


# ③ 白黒二値化
_, binary = cv2.threshold(
    gray,
    threshold,
    255,
    cv2.THRESH_BINARY
)


# ④ 微小ノイズ除去
cleaned, removed_count = remove_noise(
    binary,
    min_area
)

st.write(
    f"除去した微小領域数：{removed_count}"
)


# ⑤ 余白除去
cropped = crop_image(cleaned)

if cropped is None:
    st.warning(
        "文字を抽出できません。"
        "しきい値やノイズ除去設定を調整してください。"
    )
    st.stop()


# ⑥ サイズ統一
normalized = normalize_image(cropped)


# 処理結果の表示
results = [
    ("① 原画像", rgb),
    ("② グレースケール", gray),
    ("③ 白黒二値化", binary),
    ("④ ノイズ除去", cleaned),
    ("⑤ 余白除去", cropped),
    ("⑥ サイズ統一", normalized)
]

cols = st.columns(6)

for col, (title, img) in zip(cols, results):

    with col:

        st.markdown(f"**{title}**")

        st.image(
            display_image(img),
            width=DISPLAY_SIZE
        )

        st.caption(
            f"{img.shape[1]} × {img.shape[0]} px"
        )


# 処理済み画像の保存（任意）
buffer = BytesIO()

Image.fromarray(normalized).save(
    buffer,
    format="PNG"
)

st.download_button(
    "処理済み画像を保存",
    data=buffer.getvalue(),
    file_name=f"{selected.stem}_normalized.png",
    mime="image/png"
)