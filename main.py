
import requests
import re
import webbrowser
from pathlib import Path
from urllib.parse import urlencode
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

OLLAMA_URL = "http://localhost:11434/api/generate"
MODEL = "llama3.2:1b"

last_presentation = None


def ask_ai(question):
    response = requests.post(
        OLLAMA_URL,
        json={
            "model": MODEL,
            "prompt": question,
            "stream": False
        },
        timeout=180
    )
    response.raise_for_status()
    return response.json()["response"]


def clean_lines(answer):
    lines = []

    for line in answer.splitlines():
        line = re.sub(
            r"^\s*(?:[-*•]|\d+[.)])\s*",
            "",
            line.strip()
        )

        if len(line) > 5:
            lines.append(line)

    return lines


def create_presentation(topic, total_slides):
    print("\nCreating your professional presentation...")

    content_slide_count = total_slides - 1

    # Generate slide headings according to topic
    prompt = f"""
    Create exactly {content_slide_count} educational presentation
    slide headings for this topic: {topic}

    Requirements:
    - Every heading must be relevant to the topic.
    - Use simple English.
    - Arrange headings in a logical learning order.
    - Do not include a cover slide heading.
    - Do not include a conclusion heading.
    - Write only the headings, one per line.
    - Do not add explanations.
    """

    try:
        answer = ask_ai(prompt)
        headings = clean_lines(answer)

        # Remove duplicate headings
        unique_headings = []
        for heading in headings:
            if heading.lower() not in [
                h.lower() for h in unique_headings
            ]:
                unique_headings.append(heading)

        headings = unique_headings[:content_slide_count]

    except Exception as error:
        print("Heading generation error:", error)
        headings = []

    fallback_headings = [
        f"Introduction to {topic}",
        f"Key Concepts of {topic}",
        f"Types and Main Features of {topic}",
        f"Applications of {topic}",
        f"Benefits of {topic}",
        f"Challenges of {topic}",
        f"Importance of {topic}",
        f"Future of {topic}"
    ]

    while len(headings) < content_slide_count:
        index = len(headings)
        if index < len(fallback_headings):
            headings.append(fallback_headings[index])
        else:
            headings.append(
                f"Important Aspects of {topic} - Part {index + 1}"
            )

    # Generate content for each slide
    all_content = []

    for heading in headings:
        print("Preparing:", heading)

        prompt = f"""
        Presentation topic: {topic}
        Slide heading: {heading}

        Write exactly FOUR useful educational points.

        Requirements:
        - Each point must be one clear English sentence.
        - Keep sentences short and informative.
        - Make every point relevant to the topic.
        - Do not repeat the same information.
        - Write one point per line.
        - Do not add introductions or explanations.
        """

        try:
            answer = ask_ai(prompt)
            points = clean_lines(answer)[:4]

        except Exception as error:
            print("Content generation error:", error)
            points = []

        fallback = [
            f"{topic} is an important subject in the modern world.",
            "It has several uses in different fields.",
            "It helps people understand and solve problems.",
            "Learning about it is useful for the future."
        ]

        while len(points) < 4:
            points.append(fallback[len(points)])

        all_content.append(points)

    # Create PowerPoint
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    NAVY = RGBColor(12, 18, 40)
    PANEL = RGBColor(29, 40, 75)
    BLUE = RGBColor(65, 105, 225)
    PURPLE = RGBColor(130, 85, 220)
    CYAN = RGBColor(30, 210, 220)
    WHITE = RGBColor(255, 255, 255)
    LIGHT = RGBColor(205, 215, 235)

    def set_background(slide):
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = NAVY

    def add_text(slide, text, x, y, w, h,
                 size=20, color=WHITE, bold=False):
        box = slide.shapes.add_textbox(
            Inches(x), Inches(y), Inches(w), Inches(h)
        )

        frame = box.text_frame
        frame.word_wrap = True
        frame.text = str(text)

        paragraph = frame.paragraphs[0]
        paragraph.font.size = Pt(size)
        paragraph.font.bold = bold
        paragraph.font.color.rgb = color

        return box

    def add_card(slide, x, y, w, h, number, heading, body):
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x), Inches(y), Inches(w), Inches(h)
        )

        shape.fill.solid()
        shape.fill.fore_color.rgb = PANEL
        shape.line.color.rgb = BLUE
        shape.line.width = Pt(2)

        add_text(
            slide, number, x + 0.2, y + 0.12,
            0.7, 0.45, 20, CYAN, True
        )

        add_text(
            slide, heading, x + 0.2, y + 0.65,
            w - 0.4, 0.55, 17, WHITE, True
        )

        add_text(
            slide, body, x + 0.2, y + 1.25,
            w - 0.4, h - 1.35, 14, LIGHT
        )

    def add_header(slide, heading, page):
        add_text(
            slide, "MINI AI AGENT", 0.6, 0.25,
            5, 0.35, 12, CYAN, True
        )

        add_text(
            slide, heading, 0.6, 0.8,
            12, 0.8, 27, WHITE, True
        )

        add_text(
            slide, f"{page} / {total_slides}",
            11.8, 7.0, 1, 0.25, 11, CYAN
        )

    # Cover slide
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)

    add_text(
        slide, "WELCOME TO THE WORLD OF AI",
        0.8, 0.8, 10, 0.5, 17, CYAN, True
    )

    add_text(
        slide, topic, 0.8, 2.0,
        11, 1.4, 40, WHITE, True
    )

    add_text(
        slide, "Explore • Discover • Understand",
        0.85, 3.8, 10, 0.7, 23, LIGHT
    )

    circle = slide.shapes.add_shape(
        MSO_SHAPE.OVAL,
        Inches(9.7), Inches(4.5),
        Inches(2.0), Inches(2.0)
    )

    circle.fill.solid()
    circle.fill.fore_color.rgb = PURPLE
    circle.line.color.rgb = CYAN
    circle.line.width = Pt(3)

    add_text(
        slide, "AI", 10.15, 5.0,
        1.1, 0.7, 34, WHITE, True
    )

    # Content slides
    card_headings = [
        "Key Idea",
        "Important Fact",
        "Real World Use",
        "Remember"
    ]

    for index, heading in enumerate(headings):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        set_background(slide)

        add_header(slide, heading, index + 2)

        for j in range(4):
            x = 0.65 + (j % 2) * 6.1
            y = 2.0 + (j // 2) * 2.25

            add_card(
                slide,
                x, y, 5.7, 1.9,
                f"0{j + 1}",
                card_headings[j],
                all_content[index][j]
            )

        accent = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0.65), Inches(1.72),
            Inches(1.7), Inches(0.07)
        )

        accent.fill.solid()
        accent.fill.fore_color.rgb = CYAN
        accent.line.fill.background()

    # Save without overwriting old presentations
    folder = Path("Generated_Presentations")
    folder.mkdir(exist_ok=True)

    safe_topic = re.sub(
        r"[^a-zA-Z0-9_-]", "_", topic
    ).strip("_")[:40]

    if not safe_topic:
        safe_topic = "Presentation"

    file_path = folder / f"{safe_topic}.pptx"

    counter = 2

    while file_path.exists():
        file_path = folder / f"{safe_topic}_{counter}.pptx"
        counter += 1

    prs.save(str(file_path))

    # Verify saved presentation
    check = Presentation(str(file_path))

    print("\nPresentation created successfully!")
    print("TOTAL SLIDES CREATED:", len(check.slides))
    print("Saved at:", file_path)

    return file_path


def email_presentation():
    global last_presentation

    if last_presentation is None or not last_presentation.exists():
        print("Please create a presentation first.")
        return

    recipient = input("Enter recipient Gmail address: ").strip()

    if not recipient or "@" not in recipient:
        print("Please enter a valid email address.")
        return

    params = urlencode({
        "view": "cm",
        "fs": "1",
        "to": recipient,
        "su": "My AI Generated Presentation",
        "body": "Hello,\n\nPlease find my presentation attached.\n\nThank you."
    })

    webbrowser.open("https://mail.google.com/mail/?" + params)

    print("\nGmail compose window opened!")
    print("Attach this presentation:", last_presentation)
    print("Review and send the email yourself.")


def main():
    global last_presentation

    print("\n================================")
    print("          MINI AI AGENT")
    print("================================")

    while True:
        print("\n1. AI Chat")
        print("2. Create PowerPoint")
        print("3. Email Presentation")
        print("4. Exit")

        choice = input("\nChoose an option: ").strip()

        if choice == "1":
            question = input("\nYou: ")

            try:
                print("\nAI Agent:", ask_ai(question))
            except Exception as error:
                print("Error:", error)

        elif choice == "2":
            topic = input("\nEnter presentation topic: ").strip()

            if not topic:
                print("Please enter a topic.")
                continue

            try:
                total_slides = int(
                    input("How many slides do you want? (5-20): ")
                )

                if total_slides < 5 or total_slides > 20:
                    print("Please choose between 5 and 20 slides.")
                    continue

                last_presentation = create_presentation(
                    topic, total_slides
                )

            except ValueError:
                print("Please enter a valid whole number.")

            except Exception as error:
                print("Presentation Error:", error)

        elif choice == "3":
            try:
                email_presentation()
            except Exception as error:
                print("Email Error:", error)

        elif choice == "4":
            print("Goodbye!")
            break

        else:
            print("Invalid choice. Try again.")


if __name__ == "__main__":
    main()
