from pathlib import Path
from io import BytesIO

import cv2
import numpy as np
import streamlit as st
from PIL import Image

from hentaigana_search import FILE, load_data


# ==========================================
# 基本設定
# ==========================================

BASE_DIR = (
    Path.home()
    / "OneDrive"
    / "ドキュメント"
    / "PythonWork"
    / "Komon_jyo"
)

TEST_DIR = BASE_DIR / "01_Test_Image"

IMAGE_SIZE = 128
MARGIN = 8

st.set_page_config(
    page_title="変体仮名画像類似検索",
    layout="wide"
)


# ==========================================
# 画像読み込み
# ==========================================

def read_image(image_bytes):

    img = Image.open(BytesIO(image_bytes)).convert("RGBA")

    background = Image.new(
        "RGBA", img.size, (255, 255, 255, 255)
    )

    background.alpha_composite(img)

    return np.array(background.convert("RGB"))


# ==========================================
# 画像前処理
# ==========================================

def preprocess(rgb, min_area=5, threshold=None):

    gray = cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY)

    if threshold is None:

        threshold, binary = cv2.threshold(
            gray,
            0,
            255,
            cv2.THRESH_BINARY + cv2.THRESH_OTSU
        )

    else:

        _, binary = cv2.threshold(
            gray,
            threshold,
            255,
            cv2.THRESH_BINARY
        )

    # ノイズ除去

    foreground = (binary == 0).astype(np.uint8)

    count, labels, stats, _ = (
        cv2.connectedComponentsWithStats(
            foreground,
            connectivity=8
        )
    )

    cleaned = np.full_like(binary, 255)

    for i in range(1, count):

        area = stats[i, cv2.CC_STAT_AREA]

        if area >= min_area:
            cleaned[labels == i] = 0

    # 余白除去

    ys, xs = np.where(cleaned == 0)

    if len(xs) == 0:
        raise ValueError("文字部分を検出できません")

    cropped = cleaned[
        ys.min():ys.max() + 1,
        xs.min():xs.max() + 1
    ]

    # サイズ正規化

    h, w = cropped.shape

    available = IMAGE_SIZE - MARGIN * 2

    scale = min(
        available / w,
        available / h
    )

    new_w = max(1, int(round(w * scale)))
    new_h = max(1, int(round(h * scale)))

    resized = cv2.resize(
        cropped,
        (new_w, new_h),
        interpolation=cv2.INTER_NEAREST
    )

    normalized = np.full(
        (IMAGE_SIZE, IMAGE_SIZE),
        255,
        dtype=np.uint8
    )

    x = (IMAGE_SIZE - new_w) // 2
    y = (IMAGE_SIZE - new_h) // 2

    normalized[
        y:y + new_h,
        x:x + new_w
    ] = resized

    return normalized, int(threshold)


# ==========================================
# HOG特徴量
# ==========================================

def get_hog(image):

    hog = cv2.HOGDescriptor(
        (128, 128),
        (16, 16),
        (8, 8),
        (8, 8),
        9
    )

    features = hog.compute(255 - image).flatten()

    norm = np.linalg.norm(features)

    if norm > 0:
        features = features / norm

    return features


# ==========================================
# ピクセル類似度
# ==========================================

def pixel_similarity(img1, img2):

    a = img1 == 0
    b = img2 == 0

    overlap = np.count_nonzero(a & b)

    total = (
        np.count_nonzero(a)
        + np.count_nonzero(b)
    )

    if total == 0:
        return 0.0

    return 2.0 * overlap / total


# ==========================================
# HOG類似度
# ==========================================

def hog_similarity(hog1, hog2):

    score = np.dot(hog1, hog2)

    return float(np.clip(score, 0, 1))


# ==========================================
# マスターデータ読み込み・前処理
# ==========================================

@st.cache_data(show_spinner=False)
def prepare_master(file_path, modified_time, min_area):

    rows = load_data(Path(file_path))

    results = []
    errors = []

    for row in rows:

        try:

            rgb = read_image(row["image"])

            normalized, threshold = preprocess(
                rgb,
                min_area=min_area
            )

            results.append({
                "id": row.get("A", ""),
                "reading": row.get("B", ""),
                "mother": row.get("C", ""),
                "source": row.get("E", ""),
                "original": rgb,
                "normalized": normalized,
                "hog": get_hog(normalized)
            })

        except Exception as e:

            errors.append(
                f'{row.get("A", "")}: {e}'
            )

    return results, errors


# ==========================================
# 検索処理
# ==========================================

def search_similar(
    query,
    master,
    method,
    hog_weight
):

    query_hog = get_hog(query)

    results = []

    for item in master:

        pixel_score = pixel_similarity(
            query,
            item["normalized"]
        )

        hog_score = hog_similarity(
            query_hog,
            item["hog"]
        )

        combined_score = (
            pixel_score * (1 - hog_weight)
            + hog_score * hog_weight
        )

        if method == "ピクセル比較":

            score = pixel_score

        elif method == "HOG特徴量比較":

            score = hog_score

        else:

            score = combined_score

        results.append({
            **item,
            "pixel_score": pixel_score,
            "hog_score": hog_score,
            "combined_score": combined_score,
            "score": score
        })

    results.sort(
        key=lambda x: x["score"],
        reverse=True
    )

    return results


# ==========================================
# メイン画面
# ==========================================

def main():

    st.title("変体仮名画像類似検索")

    st.caption(
        "第3段階・第4段階：類似度計算と検索結果表示"
    )

    # ファイル確認

    master_path = Path(FILE)

    if not master_path.exists():

        st.error(
            f"マスターファイルが見つかりません：{master_path}"
        )

        st.stop()

    if not TEST_DIR.exists():

        st.error(
            f"試験用画像フォルダが見つかりません：{TEST_DIR}"
        )

        st.stop()

    image_files = sorted([
        p for p in TEST_DIR.iterdir()
        if p.suffix.lower() in (
            ".png", ".jpg", ".jpeg", ".bmp"
        )
    ])

    if not image_files:

        st.error("試験用画像がありません")

        st.stop()

    # --------------------------------------
    # サイドバー
    # --------------------------------------

    st.sidebar.header("検索条件")

    selected_file = st.sidebar.selectbox(
        "検索対象画像",
        image_files,
        format_func=lambda p: p.name
    )

    query_rgb = read_image(
        selected_file.read_bytes()
    )

    query_gray = cv2.cvtColor(
        query_rgb,
        cv2.COLOR_RGB2GRAY
    )

    auto_threshold, _ = cv2.threshold(
        query_gray,
        0,
        255,
        cv2.THRESH_BINARY + cv2.THRESH_OTSU
    )

    threshold_mode = st.sidebar.radio(
        "二値化方法",
        ["自動（Otsu）", "手動"]
    )

    if threshold_mode == "手動":

        threshold = st.sidebar.slider(
            "二値化しきい値",
            0,
            255,
            int(auto_threshold),
            key=f"threshold_{selected_file.name}"
        )

    else:

        threshold = None

    query_min_area = st.sidebar.slider(
        "検索画像のノイズ除去",
        1,
        50,
        5,
        key=f"noise_{selected_file.name}"
    )

    master_min_area = st.sidebar.slider(
        "マスター画像のノイズ除去",
        1,
        50,
        5
    )

    method = st.sidebar.radio(
        "類似度比較方法",
        [
            "組み合わせ",
            "ピクセル比較",
            "HOG特徴量比較"
        ]
    )

    hog_percent = st.sidebar.slider(
        "HOGの重み（％）",
        0,
        100,
        50,
        10,
        disabled=(method != "組み合わせ")
    )

    hog_weight = hog_percent / 100

    top_n = st.sidebar.slider(
        "表示件数",
        5,
        20,
        10
    )

    # --------------------------------------
    # 検索画像の前処理
    # --------------------------------------

    try:

        query, used_threshold = preprocess(
            query_rgb,
            min_area=query_min_area,
            threshold=threshold
        )

    except ValueError as e:

        st.error(str(e))

        st.stop()

    st.header("1．検索対象画像")

    col1, col2, col3 = st.columns(3)

    with col1:

        st.subheader("原画像")

        st.image(query_rgb, width=180)

    with col2:

        st.subheader("前処理済み画像")

        st.image(query, width=180)

    with col3:

        st.subheader("処理条件")

        st.write(f"ファイル：{selected_file.name}")

        st.write(f"しきい値：{used_threshold}")

        st.write(f"ノイズ除去：{query_min_area}")

        st.write(f"正規化サイズ：128 × 128")

    # --------------------------------------
    # マスターの前処理
    # --------------------------------------

    with st.spinner("マスター画像を前処理しています..."):

        master, errors = prepare_master(
            str(master_path),
            master_path.stat().st_mtime_ns,
            master_min_area
        )

    st.header("2．マスターデータ")

    m1, m2, m3 = st.columns(3)

    m1.metric(
        "登録文字数",
        len(master) + len(errors)
    )

    m2.metric(
        "前処理成功",
        len(master)
    )

    m3.metric(
        "前処理失敗",
        len(errors)
    )

    if errors:

        with st.expander("エラーの詳細"):

            for error in errors:
                st.write(error)

    if not master:

        st.error("比較可能なマスター画像がありません")

        st.stop()

    # --------------------------------------
    # 類似度計算
    # --------------------------------------

    with st.spinner("類似度を計算しています..."):

        results = search_similar(
            query,
            master,
            method,
            hog_weight
        )

    # --------------------------------------
    # 検索結果表示
    # --------------------------------------

    st.header("3．類似文字検索結果")

    st.write(f"比較方法：{method}")

    if method == "組み合わせ":

        st.write(
            f"ピクセル：{100 - hog_percent}％　"
            f"HOG：{hog_percent}％"
        )

    st.caption(
        "類似度は画像の形の近さを示す指標であり、"
        "正解の確率ではありません。"
    )

    for start in range(0, min(top_n, len(results)), 5):

        columns = st.columns(5)

        for offset, col in enumerate(columns):

            index = start + offset

            if index >= min(top_n, len(results)):
                break

            item = results[index]

            with col:

                st.markdown(
                    f"### 第{index + 1}位"
                )

                st.metric(
                    "類似度",
                    f'{item["score"] * 100:.1f}%'
                )

                st.image(
                    item["original"],
                    width=120,
                    caption="マスター原画像"
                )

                st.image(
                    item["normalized"],
                    width=120,
                    caption="前処理済み"
                )

                st.write(
                    f'**読み：{item["reading"]}**'
                )

                st.write(
                    f'字母：{item["mother"]}'
                )

                st.write(
                    f'ID：{item["id"]}'
                )

                st.write(
                    f'ピクセル：'
                    f'{item["pixel_score"] * 100:.1f}%'
                )

                st.write(
                    f'HOG：'
                    f'{item["hog_score"] * 100:.1f}%'
                )

        st.divider()

    # --------------------------------------
    # 一覧表
    # --------------------------------------

    st.header("4．検索結果一覧表")

    table = []

    for i, item in enumerate(results[:top_n], 1):

        table.append({
            "順位": i,
            "ID": item["id"],
            "読み": item["reading"],
            "字母": item["mother"],
            "類似度": round(item["score"] * 100, 1),
            "ピクセル": round(
                item["pixel_score"] * 100, 1
            ),
            "HOG": round(
                item["hog_score"] * 100, 1
            ),
            "出典": item["source"]
        })

    st.dataframe(
        table,
        hide_index=True,
        use_container_width=True
    )


if __name__ == "__main__":
    main()