import streamlit as st
import os
from generator import generate_presentation, create_pptx

st.set_page_config(page_title="AI Legal Presenter", layout="wide")

st.title("⚖️ AI Legal Presenter")
st.markdown("*Генератор презентаций с ИИ для юридического института*")

with st.sidebar:
    st.header("👤 Информация о студенте")
    fio = st.text_input("ФИО", "Петров Иван Сергеевич")
    group = st.text_input("Номер группы", "Ю-304")
    teacher = st.text_input("Преподаватель", "Иванова А.В.")
    university = st.text_input("Название вуза", "Московский юридический институт")
    
    st.markdown("---")
    st.markdown("### ℹ️ Как пользоваться")
    st.markdown("""
    1. Заполните данные о себе
    2. Введите тему презентации
    3. Выберите стиль
    4. Нажмите «Сгенерировать»
    5. Скачайте готовый .pptx
    """)

st.header("📄 Параметры презентации")
topic = st.text_area("Тема презентации", "Правовое регулирование искусственного интеллекта в РФ", height=80)

col1, col2 = st.columns(2)
with col1:
    min_slides = st.slider("Минимум слайдов", 5, 25, 5)
with col2:
    style = st.selectbox("Стиль презентации", [
        "Уникальный (ИИ подберёт сам)",
        "Юридический",
        "Разговорный",
        "По образцу"
    ])

example_path = None
if style == "По образцу":
    uploaded_example = st.file_uploader("📂 Загрузите пример презентации (.pptx)", type=["pptx"])
    if uploaded_example:
        example_path = "example.pptx"
        with open(example_path, "wb") as f:
            f.write(uploaded_example.getbuffer())
        st.success("✅ Пример загружен!")

uploaded_image = st.file_uploader("🖼️ Картинка для слайдов (необязательно)", type=["png", "jpg", "jpeg"])

if st.button("⚖️ Сгенерировать презентацию", type="primary"):
    if not topic:
        st.error("Введите тему презентации!")
    else:
        with st.spinner("Генерирую... ИИ думает... ⏳"):
            try:
                image_path = None
                if uploaded_image:
                    image_path = "uploaded_image.png"
                    with open(image_path, "wb") as f:
                        f.write(uploaded_image.getbuffer())
                
                style_map = {
                    "Уникальный (ИИ подберёт сам)": "Unique",
                    "Юридический": "Legal",
                    "Разговорный": "Simple",
                    "По образцу": "By"
                }
                
                slides = generate_presentation(
                    topic=topic, fio=fio, group=group, teacher=teacher,
                    university=university, min_slides=min_slides,
                    style=style_map[style], example_file=example_path
                )
                
                filepath = create_pptx(
                    topic=topic, fio=fio, group=group, teacher=teacher,
                    university=university, slides_data=slides,
                    style=style_map[style], image_path=image_path,
                    example_file=example_path
                )
                
                st.success(f"✅ Презентация готова! Слайдов: {len(slides) + 2}")
                
                st.subheader("📋 Содержание:")
                st.markdown(f"**Слайд 1:** Титульный — {topic}")
                for i, slide in enumerate(slides, 2):
                    st.markdown(f"**Слайд {i}:** {slide['title']}")
                    with st.expander("Показать текст"):
                        st.write(slide['content'])
                st.markdown(f"**Слайд {len(slides) + 2}:** Спасибо за внимание!")
                
                with open(filepath, "rb") as f:
                    st.download_button("⬇️ Скачать (.pptx)", f, filepath)
                
                if image_path and os.path.exists(image_path):
                    os.remove(image_path)
                if example_path and os.path.exists(example_path):
                    os.remove(example_path)
                    
            except Exception as e:
                st.error(f"Ошибка: {e}")
                st.info("Попробуйте ещё раз.")

st.markdown("---")
st.warning("⚠️ ИИ может ошибаться. Проверяйте юридические ссылки перед сдачей работы.")
