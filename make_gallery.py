import pandas as pd
from pathlib import Path

# ==========================
# 1) 상단 설정
# ==========================

BASE_DIR       = Path(r"W:\py\25.11_QeQ2\web")
EXCEL_PATH     = BASE_DIR / "블랙라벨_대수1.xlsx"

IMG_A_DIR      = BASE_DIR / "black_label_1"   # A열 이미지 폴더
IMG_BCD_DIR    = BASE_DIR / "black_label_11"  # B,C,D열 이미지 폴더

OUTPUT_HTML    = BASE_DIR / "black_label_gallery.html"

# A열은 여러 포맷 허용
IMG_EXTS_A   = {".png", ".jpg", ".jpeg", ".gif", ".webp"}
# B,C,D열은 gif만
IMG_EXTS_BCD = {".gif"}


# ==========================
# 2) 헬퍼 함수
# ==========================

def build_index(root: Path, exts: set[str]) -> dict[str, str]:
    """
    root 폴더 아래의 이미지 파일들을
    stem(확장자 뺀 이름) → 파일명 으로 맵핑.
    (중복 stem이 있으면 첫 번째만 사용)
    """
    if not root.exists():
        raise FileNotFoundError(f"[ERROR] 폴더 없음: {root}")

    index: dict[str, str] = {}
    for p in root.iterdir():
        if p.is_file() and p.suffix.lower() in exts:
            stem = p.stem  # 확장자 제외한 파일명
            if stem not in index:
                index[stem] = p.name
    print(f"[INFO] 인덱스 생성 완료: {root} (파일 수: {len(index)})")
    return index


def safe_str(x) -> str | None:
    """엑셀 셀 값을 문자열로. NaN/빈 문자열이면 None."""
    if pd.isna(x):
        return None
    s = str(x).strip()
    return s if s else None


def find_img(stem: str | None, index: dict[str, str], rel_dir: str) -> tuple[str | None, str | None]:
    """
    stem(확장자 없는 이름)으로 이미지 찾기.
    찾으면 (이미지 경로, 캡션용 파일이름) 리턴.
    못 찾으면 (None, None).
    """
    if not stem:
        return None, None
    fname = index.get(stem)
    if not fname:
        return None, None
    # HTML에서는 BASE_DIR 기준 상대경로 사용
    rel_path = f"{rel_dir}/{fname}"
    caption = stem
    return rel_path, caption


# ==========================
# 3) 메인 로직 (HTML 생성)
# ==========================

def make_gallery():
    # 엑셀 읽기 (첫 시트 기준)
    df = pd.read_excel(EXCEL_PATH, sheet_name=0, engine="openpyxl")
    print(f"[INFO] 엑셀 로드 완료: {EXCEL_PATH} (행 수: {len(df)})")

    # A,B,C,D 열 인덱스 (0,1,2,3) 기준으로 사용
    if df.shape[1] < 4:
        raise ValueError("엑셀에 최소 4개 컬럼(A,B,C,D)이 필요합니다.")

    # 이미지 인덱스 만들기
    index_A   = build_index(IMG_A_DIR, IMG_EXTS_A)
    index_BCD = build_index(IMG_BCD_DIR, IMG_EXTS_BCD)

    # HTML 문자열 조립
    html_lines: list[str] = []

    html_lines.append("<!DOCTYPE html>")
    html_lines.append("<html lang='ko'>")
    html_lines.append("<head>")
    html_lines.append("  <meta charset='utf-8' />")
    html_lines.append("  <title>블랙라벨 대수1 이미지 갤러리</title>")
    html_lines.append("  <style>")
    html_lines.append("    body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif; padding: 20px; }")
    html_lines.append("    .row { display: flex; align-items: flex-end; margin-bottom: 24px; }")
    html_lines.append("    .img-cell { margin-right: 16px; text-align: center; }")
    html_lines.append("    .img-cell:last-child { margin-right: 0; }")
    html_lines.append("    .img-cell img { display: block; width: 450px; height: auto; margin-bottom: 6px; }")
    # 캡션: 빨간색, 폰트 사이즈 2배(대략 24px)
    html_lines.append("    .caption { font-size: 24px; color: #cc0000; word-break: break-all; }")
    html_lines.append("    .header { font-weight: bold; margin-bottom: 12px; }")
    html_lines.append("    .header .img-cell { font-size: 13px; }")
    html_lines.append("    .missing { font-size: 11px; color: #c00; }")
    # A열(첫 이미지) 빨간 테두리, B/C/D는 파란 테두리
    html_lines.append("    .img-a img { border: 1px solid #cc0000; }")
    html_lines.append("    .img-b img, .img-c img, .img-d img { border: 1px solid #0066cc; }")
    html_lines.append("  </style>")
    html_lines.append("</head>")
    html_lines.append("<body>")
    html_lines.append("  <h1>블랙라벨 대수1 이미지 갤러리</h1>")
    html_lines.append("  <p>각 행: A열 / B열 / C열 / D열 이미지 (가로 450px, A=빨간 테두리, B/C/D=파란 테두리)</p>")

    # 헤더 행 (A,B,C,D 라벨) – 행 번호는 제거
    html_lines.append("  <div class='row header'>")
    for col_name in ["A열", "B열", "C열", "D열"]:
        html_lines.append("    <div class='img-cell'>")
        html_lines.append(f"      <div class='caption'>{col_name}</div>")
        html_lines.append("    </div>")
    html_lines.append("  </div>")

    # 데이터 행 반복
    for i, row in df.iterrows():
        val_A = safe_str(row.iloc[0])
        val_B = safe_str(row.iloc[1])
        val_C = safe_str(row.iloc[2])
        val_D = safe_str(row.iloc[3])

        # B,C,D는 "<셀값>_p.gif" 형태이므로 stem에 "_p"를 붙여서 찾는다.
        stem_A = val_A
        stem_B = f"{val_B}_p" if val_B else None
        stem_C = f"{val_C}_p" if val_C else None
        stem_D = f"{val_D}_p" if val_D else None

        # 이미지 찾기
        src_A, cap_A = find_img(stem_A, index_A, "black_label_1")
        src_B, cap_B = find_img(stem_B, index_BCD, "black_label_11")
        src_C, cap_C = find_img(stem_C, index_BCD, "black_label_11")
        src_D, cap_D = find_img(stem_D, index_BCD, "black_label_11")

        html_lines.append("  <div class='row'>")

        # A,B,C,D 순서대로 셀 + 열별 클래스로 테두리 색 구분
        col_classes = ["img-a", "img-b", "img-c", "img-d"]
        for idx, (src, cap) in enumerate([(src_A, cap_A), (src_B, cap_B), (src_C, cap_C), (src_D, cap_D)]):
            col_class = col_classes[idx]
            html_lines.append(f"    <div class='img-cell {col_class}'>")
            if src:
                html_lines.append(f"      <img src='{src}' alt='{cap}' />")
                html_lines.append(f"      <div class='caption'>{cap}</div>")
            else:
                html_lines.append("      <div class='missing'>(이미지 없음)</div>")
            html_lines.append("    </div>")

        html_lines.append("  </div>")

    html_lines.append("</body>")
    html_lines.append("</html>")

    # HTML 파일로 저장
    OUTPUT_HTML.write_text("\n".join(html_lines), encoding="utf-8-sig")
    print(f"[DONE] HTML 생성 완료: {OUTPUT_HTML}")


# ==========================
# 4) 실행
# ==========================

if __name__ == "__main__":
    make_gallery()
