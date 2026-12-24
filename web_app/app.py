
from urllib.parse import urlencode
import requests
from io import BytesIO
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
def ask_ai(question):
    response = requests.post(
        "http://localhost:11434/api/generate",
        json={
            "model": "llama3.2:1b",
            "prompt": question,
            "stream": False
        },
        timeout=120
    )

    response.raise_for_status()
    return response.json()["response"]

def create_presentation(topic, slide_count):
    prs = Presentation()

    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    NAVY = RGBColor(15, 23, 42)
    BLUE = RGBColor(37, 99, 235)
    PURPLE = RGBColor(124, 58, 237)
    WHITE = RGBColor(255, 255, 255)
    LIGHT = RGBColor(219, 234, 254)
    MUTED = RGBColor(148, 163, 184)

    sections = [
        ("Introduction", [
            f"What is {topic}?",
            f"Why {topic} matters",
            "A simple overview of the subject"
        ]),
        ("Key Concepts", [
            f"Core ideas behind {topic}",
            "Important terms and definitions",
            "Fundamental principles"
        ]),
        ("How It Works", [
            "Understand the basic process",
            "Explore the main components",
            "See how different elements connect"
        ]),
        ("Applications", [
            "Use in education and learning",
            "Use in business and industry",
            "Examples from everyday life"
        ]),
        ("Benefits", [
            "Improves productivity",
            "Supports better decision-making",
            "Creates new opportunities"
        ]),
        ("Challenges", [
            "Common limitations",
            "Practical implementation issues",
            "Responsible use and improvement"
        ]),
        ("Future Scope", [
            "New developments and possibilities",
            "Potential future applications",
            "Opportunities for innovation"
        ]),
        ("Conclusion", [
            f"Key takeaway about {topic}",
            "Remember its importance",
            "Continue exploring and learning"
        ])
    ]

    def add_background(slide):
        bg = slide.background
        bg.fill.solid()
        bg.fill.fore_color.rgb = NAVY

    def add_text(slide, text, x, y, w, h, size,
                 color, bold=False):
        box = slide.shapes.add_textbox(
            Inches(x), Inches(y), Inches(w), Inches(h)
        )
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.05)
        tf.margin_right = Inches(0.05)

        p = tf.paragraphs[0]
        p.text = text
        p.font.name = "Aptos"
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = color
        return box

    def add_footer(slide, number):
        add_text(
            slide, "MINI AI AGENT",
            0.6, 7.05, 3, 0.25, 10, MUTED, True
        )
        add_text(
            slide, f"{number:02}",
            12.1, 7.05, 0.6, 0.25, 10, LIGHT, True
        )

    # TITLE SLIDE
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide)

    add_text(
        slide, "MINI AI AGENT",
        0.8, 0.7, 5, 0.4, 15, LIGHT, True
    )

    add_text(
        slide, topic,
        0.8, 2.0, 11.5, 1.7, 38, WHITE, True
    )

    add_text(
        slide, "A PRESENTATION",
        0.85, 4.0, 5, 0.5, 18, LIGHT, True
    )

    add_text(
        slide, "Created with Mini AI Agent",
        0.85, 6.6, 6, 0.4, 12, MUTED
    )

    # CONTENT SLIDES
    for index in range(slide_count - 1):
        title, points = sections[index % len(sections)]

        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_background(slide)

        add_text(
            slide, f"SECTION {index + 1:02}",
            0.7, 0.45, 4, 0.35, 11, LIGHT, True
        )

        add_text(
            slide, title,
            0.7, 1.0, 11.8, 0.8, 30, WHITE, True
        )

        for j, point in enumerate(points):
            x = 0.8 + j * 4.15

            shape = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(x), Inches(2.5),
                Inches(3.7), Inches(2.7)
            )

            shape.fill.solid()
            shape.fill.fore_color.rgb = (
                BLUE if j == 0 else PURPLE if j == 1 else
                RGBColor(30, 41, 59)
            )
            shape.line.fill.background()

            add_text(
                slide, f"0{j + 1}",
                x + 0.25, 2.8, 1, 0.4, 16, WHITE, True
            )

            add_text(
                slide, point,
                x + 0.25, 3.5, 3.2, 1.3, 19, WHITE, True
            )

        add_footer(slide, index + 2)

    # FINAL THANK YOU SLIDE
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide)

    add_text(
        slide, "THANK YOU!",
        1.0, 2.2, 11, 1.2, 42, WHITE, True
    )

    add_text(
        slide, "Created with Mini AI Agent",
        1.0, 3.8, 10, 0.6, 18, LIGHT
    )

    output = BytesIO()
    prs.save(output)
    output.seek(0)

    return output


import streamlit as st

st.set_page_config(
    page_title="Mini AI Agent",
    page_icon="🤖",
    layout="wide"
)

st.title("🤖 Mini AI Agent")
st.write("Your personal AI-powered productivity assistant.")

st.sidebar.title("Navigation")

page = st.sidebar.radio(
    "Choose a feature",
    [
        "AI Chat",
        "PowerPoint Generator",
        "Email Assistant"
    ]
)

st.divider()

if page == "AI Chat":
    st.header("💬 AI Chat")

    question = st.text_area("Ask anything")

    if st.button("Generate Answer"):
        if question.strip():
            try:
                with st.spinner("AI is thinking..."):
                    answer = ask_ai(question)

                st.success("Answer generated!")
                st.write(answer)

            except Exception as e:
                st.error(f"AI connection error: {e}")
        else:
            st.warning("Please enter a question.")

elif page == "PowerPoint Generator":
    st.header("📊 PowerPoint Generator")
    st.write("Create presentations on your chosen topics.")

    topic = st.text_input(
        "Presentation Topic",
        placeholder="Artificial Intelligence"
    )

    slides = st.slider(
        "Number of Slides",
        min_value=3,
        max_value=10,
        value=5
    )

    if st.button("Create Presentation"):
        if topic.strip():
            with st.spinner("Creating your presentation..."):
                ppt_file = create_presentation(topic, slides)

            st.success("Presentation created successfully!")

            st.download_button(
                label="📥 Download PowerPoint",
                data=ppt_file,
                file_name=f"{topic.replace(' ', '_')}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
            )
        else:
            st.warning("Please enter a topic.")

elif page == "Email Assistant":
    st.header("📧 Email Assistant")
    st.write("Prepare and open your presentation email.")

    recipient = st.text_input("Recipient Email")
    subject = st.text_input("Email Subject")
    message = st.text_area("Email Message")

    if st.button("Open Gmail"):
        if recipient.strip() and subject.strip() and message.strip():
            params = urlencode({
                "view": "cm",
                "fs": "1",
                "to": recipient,
                "su": subject,
                "body": message
            })

            gmail_url = "https://mail.google.com/mail/?" + params
            st.code(gmail_url)

            st.success("Your email is ready!")
            st.link_button("📧 Open Gmail Compose", gmail_url)
        else:
            st.warning("Please complete all fields.")


st.divider()
st.caption("Mini AI Agent | Created by Talha")

