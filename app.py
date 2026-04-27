import streamlit as st
from pptx import Presentation

st.title("PPT → 영상 프롬프트 자동 생성")

default_common_prompt = """파스텔톤, 따뜻한 감성, 초등 저학년 대상,
우드톤 교실 배경, 부드러운 자연광,
안정적인 카메라,
텍스트 없음, 왜곡 없음"""

common_prompt = st.text_area(
    "공통 프롬프트 (필요 시 수정)",
    value=default_common_prompt,
    height=120
)

st.subheader("컷별 프롬프트 예시")
st.code("""[컷 1 / 8초]
장면: 우드톤 책상 위에 도안과 색연필이 놓여 있다.
행동: 어린이 손이 색연필로 도안에 글씨를 쓰기 시작한다.
카메라: 하이 앵글에서 손과 도안이 잘 보이도록 천천히 줌인한다.
디테일: 도안, 색연필, 손동작이 또렷하게 보이고 부드러운 자연광이 비친다.""")

uploaded_file = st.file_uploader("PPT 파일 업로드", type=["pptx"])


def analyze_action(slide_text):
    text = slide_text.lower()

    if "자르" in slide_text or "가위" in slide_text:
        return "어린이 손이 가위로 도안의 선을 따라 천천히 자른다."
    elif "붙" in slide_text or "풀" in slide_text or "스티커" in slide_text:
        return "어린이 손이 풀이나 스티커를 사용해 재료를 알맞은 위치에 붙인다."
    elif "색칠" in slide_text or "색연필" in slide_text or "칠하" in slide_text:
        return "어린이 손이 색연필로 도안의 빈 곳을 차근차근 색칠한다."
    elif "글씨" in slide_text or "쓰" in slide_text or "적" in slide_text:
        return "어린이 손이 색연필이나 사인펜으로 도안 위에 짧은 문장을 또렷하게 적는다."
    elif "접" in slide_text:
        return "어린이 손이 종이를 선에 맞춰 천천히 접는다."
    elif "완성" in slide_text or "착용" in slide_text or "보여" in slide_text:
        return "어린이가 완성한 작품을 손에 들거나 팔에 착용해 보여준다."
    elif "꾸미" in slide_text:
        return "어린이 손이 여러 재료를 골라 도안을 자유롭게 꾸민다."
    else:
        return "어린이 손이 슬라이드 내용에 맞는 만들기 활동을 천천히 수행한다."


def analyze_camera(slide_text):
    if "자르" in slide_text or "가위" in slide_text:
        return "하이 앵글 클로즈업, 가위 끝과 자르는 선이 화면 중앙에 보이게 촬영한다."
    elif "글씨" in slide_text or "쓰" in slide_text or "적" in slide_text:
        return "하이 앵글 클로즈업, 손과 글씨가 쓰이는 부분을 중심으로 천천히 줌인한다."
    elif "색칠" in slide_text or "색연필" in slide_text:
        return "하이 앵글, 도안 전체와 색칠하는 손동작이 함께 보이도록 촬영한다."
    elif "완성" in slide_text or "착용" in slide_text or "보여" in slide_text:
        return "아이 레벨 또는 살짝 줌아웃된 정면 앵글, 완성작 전체가 잘 보이게 촬영한다."
    elif "붙" in slide_text or "풀" in slide_text or "스티커" in slide_text:
        return "하이 앵글 클로즈업, 붙이는 위치와 손의 움직임이 잘 보이게 촬영한다."
    else:
        return "하이 앵글 중심, 활동 과정이 잘 보이도록 안정적으로 촬영한다."


def analyze_detail(slide_text):
    details = []

    if "도안" in slide_text:
        details.append("도안")
    if "색연필" in slide_text:
        details.append("색연필")
    if "가위" in slide_text:
        details.append("가위")
    if "풀" in slide_text:
        details.append("풀")
    if "스티커" in slide_text:
        details.append("스티커")
    if "팔찌" in slide_text:
        details.append("팔찌 도안")
    if "종이" in slide_text:
        details.append("종이 재료")

    if details:
        material_text = ", ".join(details)
    else:
        material_text = "도안, 만들기 재료, 어린이 손"

    return f"{material_text}가 화면에 자연스럽게 보이고, 손동작과 재료의 위치가 또렷하게 드러난다."


def make_cut_prompt(slide_text, cut_number):
    slide_text = slide_text.strip()

    if not slide_text:
        slide_text = "초등 미술 만들기 활동"

    action = analyze_action(slide_text)
    camera = analyze_camera(slide_text)
    detail = analyze_detail(slide_text)

    prompt = f"""[컷 {cut_number} / 8초]
장면: {slide_text} 내용을 바탕으로 한 초등 저학년 미술 활동 장면.
행동: {action}
카메라: {camera}
디테일: {detail}"""

    return prompt


if uploaded_file:
    st.success("파일 업로드 완료!")

    prs = Presentation(uploaded_file)
    slides_text = []

    for slide in prs.slides:
        text_list = []
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                text = shape.text.strip()
                if text:
                    text_list.append(text)

        slide_text = " ".join(text_list)
        slides_text.append(slide_text)

    if st.button("프롬프트 생성"):
        result = ""

        result += "[공통 프롬프트]\n"
        result += common_prompt
        result += "\n\n----------------------\n\n"

        for i, slide_text in enumerate(slides_text):
            result += make_cut_prompt(slide_text, i + 1)
            result += "\n\n"

        st.text_area("생성된 영상 프롬프트", result, height=500)