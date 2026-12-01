"""한전 보고서 상단(표지) 이미지 교체 도구.

양식(template.hwp) 맨 위의 "주요 언론 보도" 배너 그림을 사용자가 올린 이미지로 바꿉니다.

[양식에서 알아낸 값]
- 배너가 한글 문서에 표시되는 크기: 62078 x 14173 (한글 단위, 1/7200 인치)
  = 가로 219.0mm x 세로 50.0mm  (본문 폭과 같음, 비율 4.38 : 1)
- 양식 안에 저장된 그림 파일: BinData/BIN0003.png (1294 x 304 픽셀, 압축 없이 저장)

한글 양식 안의 그림 정보(자르기 범위 등)는 1294 x 304 픽셀 기준으로 적혀 있으므로,
어떤 이미지를 올려도 최종 그림 파일은 같은 1294 x 304 픽셀로 만들어 넣습니다.
(표시 비율 4.38 : 1 에 맞춰 미리 조정하므로 한글에서는 찌그러지지 않고 보입니다.)
"""
import base64
import io
import struct

from PIL import Image, ImageColor, ImageOps

from kepco_cfb import CFB
from kepco_hwp import expand, parse_records

TOP_STREAM = "BinData/BIN0003.png"
STORED_PX = (1294, 304)           # 양식에 들어 있는 그림의 픽셀 수 (바꾸지 않음)
DEFAULT_FRAME = (62078, 14173)    # 한글 단위 (가로, 세로)
MM_PER_UNIT = 25.4 / 7200
WORK_WIDTH = 2190                 # 작업용 가로 픽셀 (1mm = 10px)

MODE_LABELS = {
    "cover": "꽉 채우기 (넘치는 부분은 잘라냄)",
    "contain": "전체 보이게 (남는 곳은 배경색)",
    "stretch": "늘려서 맞추기 (비율 무시)",
}


def top_frame_size(template_bytes):
    """한글 양식에서 상단 그림이 표시되는 크기(가로, 세로, 한글 단위)를 읽는다.

    못 읽으면 미리 알아 둔 값(DEFAULT_FRAME)을 돌려준다.
    """
    try:
        store = CFB.from_bytes(template_bytes)
        body = parse_records(expand(store.read("BodyText/Section0")))
        for i in range(len(body) - 1):
            r, nxt = body[i], body[i + 1]
            # 최상위(레벨 1) 그림 개체: CTRL_HEADER('gso ') 바로 뒤에 SHAPE_COMPONENT('$pic')
            if (r.tag == 71 and r.level == 1 and bytes(r.data[:4]) == b" osg"
                    and nxt.tag == 76 and bytes(nxt.data[:4]) == b"cip$"):
                w, h = struct.unpack_from("<II", bytes(r.data), 16)
                if w > 0 and h > 0:
                    return w, h
    except Exception:
        pass
    return DEFAULT_FRAME


def frame_info(frame):
    """(가로mm, 세로mm, 가로/세로 비율, 권장 픽셀 가로, 권장 픽셀 세로)"""
    fw, fh = frame
    mm_w, mm_h = fw * MM_PER_UNIT, fh * MM_PER_UNIT
    return mm_w, mm_h, fw / fh, round(mm_w * 10), round(mm_h * 10)


def fit_image(img, frame=DEFAULT_FRAME, mode="cover", focus=(0.5, 0.5), zoom=1.0, bg="#FFFFFF"):
    """배너 비율(frame)에 맞춘 이미지를 만들어 돌려준다 (가로 2190px 기준).

    mode  : cover(꽉 채우기) / contain(전체 보이게) / stretch(늘리기)
    focus : (가로, 세로) 0~1. 잘라낼 때 보여 줄 위치, 또는 여백이 있을 때 놓을 위치
    zoom  : 1.0 이상이면 확대
    bg    : 여백·투명 부분 색
    """
    fw, fh = frame
    dw = WORK_WIDTH
    dh = max(1, round(dw * fh / fw))
    img = ImageOps.exif_transpose(img)
    src = img.convert("RGBA")
    base = Image.new("RGB", (dw, dh), ImageColor.getrgb(bg))

    if mode == "stretch":
        out = src.resize((dw, dh), Image.LANCZOS)
        base.paste(out, (0, 0), out)
        return base

    pick = max if mode == "cover" else min
    scale = pick(dw / src.width, dh / src.height) * max(zoom, 0.1)
    sw, sh = max(1, round(src.width * scale)), max(1, round(src.height * scale))
    resized = src.resize((sw, sh), Image.LANCZOS)
    x = round((dw - sw) * focus[0])
    y = round((dh - sh) * focus[1])
    base.paste(resized, (x, y), resized)
    return base


def build_top_png(file, template_bytes=None, mode="cover", focus_x=0.5, focus_y=0.5,
                  zoom=1.0, bg="#FFFFFF"):
    """올린 이미지로 한글에 넣을 PNG 바이트를 만든다.

    돌려주는 값: (PNG 바이트, 미리보기용 이미지)
    """
    frame = top_frame_size(template_bytes) if template_bytes else DEFAULT_FRAME
    if hasattr(file, "seek"):
        file.seek(0)
    img = Image.open(file)
    wide = fit_image(img, frame, mode, (focus_x, focus_y), zoom, bg)
    stored = wide.resize(STORED_PX, Image.LANCZOS)
    buf = io.BytesIO()
    stored.save(buf, format="PNG", optimize=True, dpi=(150, 150))
    return buf.getvalue(), wide


def from_state(ss, template_bytes):
    """화면(session_state)에 올려 둔 이미지와 옵션으로 PNG 바이트를 만든다. 없으면 None."""
    up = ss.get("kp_top_file")
    if up is None:
        return None
    png, _ = build_top_png(
        up, template_bytes,
        mode=ss.get("kp_top_mode", "cover"),
        focus_x=ss.get("kp_top_fx", 50) / 100,
        focus_y=ss.get("kp_top_fy", 50) / 100,
        zoom=ss.get("kp_top_zoom", 100) / 100,
        bg=ss.get("kp_top_bg", "#FFFFFF"),
    )
    return png


def _preview_html(wide):
    small = wide.resize((1100, max(1, round(1100 * wide.height / wide.width))), Image.LANCZOS)
    buf = io.BytesIO()
    small.save(buf, format="JPEG", quality=88)
    b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    return (
        '<div style="background:#ffffff;padding:6px;border-radius:8px;margin:6px 0 14px;">'
        f'<img src="data:image/jpeg;base64,{b64}" style="width:100%;display:block;" '
        'alt="상단 이미지 미리보기"></div>'
    )


_CSS = """
<style>
.st-key-kepco_form [data-testid="stFileUploaderDropzone"] { background: #ffffff !important; }
.st-key-kepco_form [data-testid="stFileUploaderDropzone"] * { color: #0d1c59 !important; }
</style>
"""


def render_options(st, template_bytes):
    """한전 보고서 화면에 '상단 이미지' 설정 칸을 그린다."""
    frame = top_frame_size(template_bytes)
    mm_w, mm_h, ratio, px_w, px_h = frame_info(frame)

    st.markdown(_CSS, unsafe_allow_html=True)
    st.markdown("### 상단 이미지 (표지 배너)")
    st.caption(
        f"양식의 상단 이미지 크기: 가로 {mm_w:.1f}mm × 세로 {mm_h:.1f}mm (비율 {ratio:.2f} : 1). "
        f"이 비율로 올리면 잘리거나 남는 부분이 없습니다. 권장 크기 예: {px_w} × {px_h} 픽셀 이상. "
        "다른 크기·비율도 아래 옵션으로 맞출 수 있고, 비워 두면 양식의 기본 이미지가 그대로 쓰입니다."
    )
    up = st.file_uploader(
        "상단 이미지 첨부 (PNG, JPG, WEBP)",
        type=["png", "jpg", "jpeg", "webp", "bmp"],
        key="kp_top_file",
    )
    if up is None:
        return

    st.radio(
        "맞추는 방법",
        list(MODE_LABELS.keys()),
        format_func=lambda k: MODE_LABELS[k],
        key="kp_top_mode",
        horizontal=True,
    )
    c1, c2, c3 = st.columns(3)
    c1.slider("가로 위치 (%)", 0, 100, 50, key="kp_top_fx")
    c2.slider("세로 위치 (%)", 0, 100, 50, key="kp_top_fy")
    c3.slider("확대 (%)", 100, 300, 100, 10, key="kp_top_zoom")
    st.color_picker("남는 곳·투명 부분 배경색", "#FFFFFF", key="kp_top_bg")

    try:
        _, wide = build_top_png(
            up, template_bytes,
            mode=st.session_state.get("kp_top_mode", "cover"),
            focus_x=st.session_state.get("kp_top_fx", 50) / 100,
            focus_y=st.session_state.get("kp_top_fy", 50) / 100,
            zoom=st.session_state.get("kp_top_zoom", 100) / 100,
            bg=st.session_state.get("kp_top_bg", "#FFFFFF"),
        )
        st.markdown(_preview_html(wide), unsafe_allow_html=True)
        st.caption("위 그림이 한글 보고서 맨 위에 들어갈 모습입니다.")
    except Exception as exc:
        st.error(f"이미지를 처리할 수 없습니다: {exc}")
