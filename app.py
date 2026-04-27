import streamlit as st
from pptx import Presentation

st.title("PPT → 영상 프롬프트 자동 생성")

default_common_prompt = """파스텔톤, 따뜻한 감성, 초등 저학년 대상,
우드톤 교실 배경, 부드러운 자연광,
하이 앵글 중심, 안정적인 카메라,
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
카메라: 하이 앵글에서 천천히 줌인한다.
디테일: 부드러운 자연광, 따뜻한 분위기.""")

uploaded_file = st.file_uploader("PPT 파일 업로드", type=["pptx"])

def make_cut_prompt(slide_text, cut_number):
    slide_text = slide_text.strip()

    if not slide_text:
        slide_text = "미술 활동 장면"

    prompt = f"""[컷 {cut_number} / 8초]
장면: {slide_text} 내용을 바탕으로 한 초등 미술 활동 장면.
행동: 어린이 손이 재료를 만지거나 만들기 과정을 자연스럽게 수행한다.
카메라: 하이 앵글 또는 클로즈업으로 주요 활동이 잘 보이게 촬영한다.
디테일: 재료의 색감과 손동작이 또렷하게 보이며, 따뜻하고 안정적인 분위기."""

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