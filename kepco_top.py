"""한전 보고서 상단(표지) 이미지 교체 도구.

양식(template.hwp) 맨 위의 "주요 언론 보도" 배너 그림을 사용자가 올린 이미지로 바꿉니다.

[양식에서 알아낸 값]
- 배너가 한글 문서에 표시되는 크기: 62078 x 14173 (한글 단위, 1/7200 인치)
  = 가로 219.0mm x 세로 50.0mm  (본문 폭과 같음, 비율 4.38 : 1)
- 양식 안에 저장된 그림 파일: BinData/BIN0003.png (1294 x 304 픽셀, 압축 없이 저장)

한글 양식 안의 그림 정보(자르기 범위 등)는 1294 x 304 픽셀 기준으로 적혀 있으므로,
어떤 이미지를 올려도 최종 그림 파일은 같은 1294 x 304 픽셀로 만들어 넣습니다.
(표시 비율 4.38 : 1 에 맞춰 미리 조정하므로 한글에서는 찌그러지지 않고 보입니다.)

[이미지 목록]
top_images 폴더(app.py 와 같은 위치)에 상단 이미지를 여러 개 저장해 두고, 화면에서 골라 씁니다.
- 고른 이미지는 _active.txt 에 기억되어 다음 보고서에도 계속 쓰입니다(고정).
- 화면에서 이미지를 올려 두기만 하고 저장하지 않으면 이번 보고서에만 쓰입니다.
- 아무것도 고르지 않으면 양식의 기본 이미지가 그대로 들어갑니다.
이 폴더를 GitHub 저장소에 올려 두면 앱이 다시 시작돼도 유지됩니다.
"""
import base64
import io
import re
import struct
import zipfile
from pathlib import Path

from PIL import Image, ImageColor, ImageOps

from kepco_cfb import CFB
from kepco_hwp import expand, parse_records

TOP_STREAM = "BinData/BIN0003.png"
LIB_DIR = Path(__file__).resolve().parent / "top_images"   # 저장된 이미지 목록 폴더
ACTIVE_FILE = "_active.txt"                                 # 고른 이미지 이름
DEFAULT_LABEL = "(양식 기본 이미지)"
DEFAULT_TOKEN = "__default__"
MAX_IMAGES = 30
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


def clean_name(text):
    """파일 이름으로 쓸 수 있게 다듬는다 (한글·영문·숫자·공백·-_() 만, 30자까지)."""
    t = re.sub(r"[^0-9A-Za-z가-힣 _\-()]", "", str(text or ""))
    t = re.sub(r"\s+", " ", t).strip().lstrip("_")[:30].strip()
    return t or "새 이미지"


def _img_path(name):
    return LIB_DIR / f"{name}.png"


def list_images():
    """저장된 이미지 이름 목록 (이름순)."""
    try:
        return sorted(p.stem for p in LIB_DIR.glob("*.png") if not p.stem.startswith("_"))
    except Exception:
        return []


def load_image(name):
    """저장된 이미지(PNG 바이트). 없거나 크기가 맞지 않으면 None."""
    try:
        data = _img_path(name).read_bytes()
        with Image.open(io.BytesIO(data)) as im:
            if im.size != STORED_PX:
                return None
        return data
    except Exception:
        return None


def save_image(name, png):
    """목록에 저장한다. 같은 이름이 있으면 덮어쓴다. 돌려주는 값: 'saved' 또는 'same'."""
    names = list_images()
    if name not in names and len(names) >= MAX_IMAGES:
        raise ValueError(f"이미지는 최대 {MAX_IMAGES}개까지 저장할 수 있습니다. 안 쓰는 이미지를 삭제해 주세요.")
    LIB_DIR.mkdir(parents=True, exist_ok=True)
    same = load_image(name) == png
    tmp = _img_path(name).with_name(name + ".png.tmp")
    tmp.write_bytes(png)
    tmp.replace(_img_path(name))
    return "same" if same else "saved"


def delete_image(name):
    try:
        _img_path(name).unlink()
    except FileNotFoundError:
        pass


def get_active():
    """고정(선택)된 이미지 이름. 없으면 None(양식 기본 이미지)."""
    try:
        name = (LIB_DIR / ACTIVE_FILE).read_text(encoding="utf-8").strip()
    except Exception:
        return None
    return name if name and name != DEFAULT_TOKEN and name in list_images() else None


def set_active(name):
    LIB_DIR.mkdir(parents=True, exist_ok=True)
    (LIB_DIR / ACTIVE_FILE).write_text(name or DEFAULT_TOKEN, encoding="utf-8")


def library_zip():
    """목록 전체(+선택 정보)를 ZIP 바이트로 만든다. 압축을 풀어 top_images 폴더째 GitHub에 올리면 됩니다."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_STORED) as zf:
        for n in list_images():
            zf.write(_img_path(n), f"top_images/{n}.png")
        active = get_active()
        zf.writestr(f"top_images/{ACTIVE_FILE}", active or DEFAULT_TOKEN)
    return buf.getvalue()


def _up_key(ss):
    """업로드 칸 이름: 저장하면 번호를 올려 칸을 비운다."""
    return f"kp_top_file_{ss.get('kp_top_up_n', 0)}"


def _build_from_ss(ss, up, template_bytes):
    return build_top_png(
        up, template_bytes,
        mode=ss.get("kp_top_mode", "cover"),
        focus_x=ss.get("kp_top_fx", 50) / 100,
        focus_y=ss.get("kp_top_fy", 50) / 100,
        zoom=ss.get("kp_top_zoom", 100) / 100,
        bg=ss.get("kp_top_bg", "#FFFFFF"),
    )[0]


def from_state(ss, template_bytes):
    """한글 보고서에 넣을 PNG 바이트를 정한다. 없으면 None(양식 기본 이미지).

    1순위: 화면에 올려 둔 이미지(저장 전이라도 이번 보고서에 사용)
    2순위: 목록에서 고른(고정된) 이미지
    """
    up = ss.get(_up_key(ss))
    if up is not None:
        png = _build_from_ss(ss, up, template_bytes)
        ss["kp_top_status"] = "올려 둔 이미지를 이번 보고서에 사용했습니다. (목록에는 저장되지 않았습니다)"
        return png
    choice = ss.get("kp_top_choice")
    name = get_active() if choice is None else (None if choice == DEFAULT_LABEL else choice)
    png = load_image(name) if name else None
    ss["kp_top_status"] = f"'{name}' 이미지를 사용했습니다." if png else ""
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


def _fixed_preview_html(png):
    with Image.open(io.BytesIO(png)) as im:
        wide = im.convert("RGB").resize((WORK_WIDTH, round(WORK_WIDTH * DEFAULT_FRAME[1] / DEFAULT_FRAME[0])), Image.LANCZOS)
    return _preview_html(wide)


def render_options(st, template_bytes):
    """한전 보고서 화면에 '상단 이미지' 목록·추가 칸을 그린다."""
    ss = st.session_state
    frame = top_frame_size(template_bytes)
    mm_w, mm_h, ratio, px_w, px_h = frame_info(frame)

    # ---- 버튼을 눌렀을 때 먼저 실행되는 동작 ----
    def _choice_cb():
        try:
            c = ss.get("kp_top_choice")
            set_active(None if c == DEFAULT_LABEL else c)
            ss["kp_top_status"] = ""
        except Exception as exc:
            ss["kp_top_status"] = f"선택을 저장하지 못했습니다: {exc}"

    def _del_cb():
        name = ss.get("kp_top_choice")
        try:
            if name and name != DEFAULT_LABEL:
                delete_image(name)
                set_active(None)
                ss["kp_top_choice"] = DEFAULT_LABEL
                ss["kp_top_status"] = (
                    f"'{name}' 이미지를 삭제했습니다. 저장소(GitHub)의 top_images 폴더에 같은 이미지가 있으면 "
                    "앱이 다시 시작될 때 다시 나타나니, 완전히 지우려면 GitHub에서도 지워 주세요."
                )
        except Exception as exc:
            ss["kp_top_status"] = f"삭제하지 못했습니다: {exc}"

    def _save_cb():
        up = ss.get(_up_key(ss))
        if up is None:
            ss["kp_top_status"] = "저장할 이미지를 먼저 올려 주세요."
            return
        try:
            png = _build_from_ss(ss, up, template_bytes)
            name = clean_name(ss.get("kp_top_name"))
            r = save_image(name, png)
            set_active(name)
            ss["kp_top_choice"] = name
            ss["kp_top_up_n"] = ss.get("kp_top_up_n", 0) + 1   # 업로드 칸 비우기
            ss["kp_top_status"] = (
                f"'{name}' 이미지를 저장하고 선택했습니다. 다음 보고서에도 계속 사용됩니다."
                if r == "saved" else f"'{name}' 이미지가 이미 같은 내용으로 저장돼 있어 그대로 선택했습니다."
            )
        except Exception as exc:
            ss["kp_top_status"] = f"저장하지 못했습니다: {exc}"

    st.markdown(_CSS, unsafe_allow_html=True)
    st.markdown("### 상단 이미지 (표지 배너)")
    st.caption(
        f"양식의 상단 이미지 크기: 가로 {mm_w:.1f}mm × 세로 {mm_h:.1f}mm (비율 {ratio:.2f} : 1). "
        f"이 비율로 올리면 잘리거나 남는 부분이 없습니다. 권장 크기 예: {px_w} × {px_h} 픽셀 이상. "
        "다른 크기·비율도 아래 옵션으로 맞출 수 있습니다."
    )

    # ---- 저장된 이미지 목록 ----
    names = list_images()
    options = [DEFAULT_LABEL] + names
    if ss.get("kp_top_choice") not in options:
        ss["kp_top_choice"] = get_active() or DEFAULT_LABEL
    st.selectbox(
        "보고서에 넣을 이미지 (고른 이미지가 다음 보고서에도 계속 사용됩니다)",
        options, key="kp_top_choice", on_change=_choice_cb,
    )
    choice = ss.get("kp_top_choice")
    data = load_image(choice) if choice != DEFAULT_LABEL else None
    if data:
        st.markdown(_fixed_preview_html(data), unsafe_allow_html=True)
        c1, c2, c3 = st.columns(3)
        c1.download_button("선택한 이미지 내려받기", data=data, file_name=f"{choice}.png",
                           mime="image/png", key="kp_top_dl")
        c2.button("선택한 이미지 삭제", key="kp_top_del", on_click=_del_cb)
        c3.download_button("목록 전체 내려받기 (ZIP)", data=library_zip(), file_name="top_images.zip",
                           mime="application/zip", key="kp_top_zip")
    elif choice == DEFAULT_LABEL:
        st.caption("양식에 들어 있는 기본 이미지가 쓰입니다." + ("" if names else " 아직 저장된 이미지가 없습니다."))
        if names:
            st.download_button("목록 전체 내려받기 (ZIP)", data=library_zip(), file_name="top_images.zip",
                               mime="application/zip", key="kp_top_zip")
    else:
        st.caption("선택한 이미지 파일을 읽을 수 없어 양식의 기본 이미지가 쓰입니다.")
    st.caption(
        "※ 앱 안에서 저장한 이미지는 앱이 다시 시작되면 사라질 수 있습니다. 영구 보관하려면 "
        "'목록 전체 내려받기 (ZIP)'로 받은 파일의 압축을 풀어 top_images 폴더를 GitHub 저장소"
        "(app.py 와 같은 위치)에 올려 두세요."
    )
    status = ss.get("kp_top_status")
    if status:
        st.caption(status)

    # ---- 새 이미지 추가 ----
    st.markdown("**새 이미지 추가**")
    up = st.file_uploader(
        "새 상단 이미지 첨부 (PNG, JPG, WEBP)",
        type=["png", "jpg", "jpeg", "webp", "bmp"],
        key=_up_key(ss),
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
        wide = build_top_png(
            up, template_bytes,
            mode=ss.get("kp_top_mode", "cover"),
            focus_x=ss.get("kp_top_fx", 50) / 100,
            focus_y=ss.get("kp_top_fy", 50) / 100,
            zoom=ss.get("kp_top_zoom", 100) / 100,
            bg=ss.get("kp_top_bg", "#FFFFFF"),
        )[1]
        st.markdown(_preview_html(wide), unsafe_allow_html=True)
    except Exception as exc:
        st.error(f"이미지를 처리할 수 없습니다: {exc}")
        return
    st.caption("위 그림이 한글 보고서 맨 위에 들어갈 모습입니다. 올려 둔 이미지가 있는 동안에는 이번 보고서에 이 이미지가 사용됩니다.")
    st.text_input("저장할 이름 (같은 이름이 있으면 덮어씁니다)", value=clean_name(Path(getattr(up, "name", "새 이미지")).stem),
                  key="kp_top_name", max_chars=30)
    st.button("목록에 저장하고 사용", key="kp_top_save", on_click=_save_cb)
