import ollama
import json
from pptx import Presentation


def safe_json_loads(text):
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        cleaned = text.strip()

        if "{" in cleaned:
            cleaned = cleaned[cleaned.find("{"):]
        if "}" in cleaned:
            cleaned = cleaned[:cleaned.rfind("}") + 1]

        cleaned = cleaned.replace("'", '"')
        return json.loads(cleaned)


def audience_profile(audience):
    profiles = {
        "beginner": "Explain concepts simply with examples.",
        "student": "Use learning-focused explanations.",
        "engineer": "Use technical depth and precise terms.",
        "manager": "Focus on impact, benefits, and decisions."
    }
    return profiles.get(audience.lower(), "General audience.")

def safe_text(value):
    if isinstance(value, str):
        return value
    if isinstance(value, dict):
        return str(next(iter(value.values())))
    if isinstance(value, list):
        return ", ".join(map(str, value))
    return str(value)


def normalize_points(points):
    return [safe_text(p) for p in points if p]


def generate_presentation(topic, audience, slide_count):
    system_prompt = f"""
You generate PowerPoint presentations.

Audience:
{audience_profile(audience)}

Rules:
- Respond ONLY in valid JSON
- Create EXACTLY {slide_count} slides
- Each slide must have:
  - title (string)
  - points (3 to 5 bullet points)

JSON format:
{{
  "title": "",
  "slides": [
    {{
      "title": "",
      "points": []
    }}
  ]
}}
"""

    response = ollama.chat(
        model="llama3.1",
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": f"Create a {slide_count}-slide presentation on '{topic}'"}
        ]
    )

    raw = response["message"]["content"]

    try:
        return safe_json_loads(raw)
    except Exception:
        print("\n⚠ Invalid JSON from model. Retrying...\n")

        retry = ollama.chat(
            model="llama3.1",
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": "Return ONLY valid JSON. Fix formatting errors."}
            ]
        )

        return safe_json_loads(retry["message"]["content"])

# building PPT #

def build_ppt(data, audience):
    prs = Presentation()

    
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = safe_text(data.get("title", "Presentation"))
    slide.placeholders[1].text = f"Audience: {audience.capitalize()}"

    
    for i, slide_data in enumerate(data.get("slides", []), start=1):
        slide = prs.slides.add_slide(prs.slide_layouts[1])

        slide.shapes.title.text = safe_text(slide_data.get("title", f"Slide {i}"))

        points = normalize_points(slide_data.get("points", []))
        if not points:
            points = ["(No content generated)"]

        tf = slide.placeholders[1].text_frame
        tf.clear()
        tf.text = points[0]

        for p in points[1:]:
            tf.add_paragraph().text = p

    file_name = safe_text(data.get("title", "Presentation")).replace(" ", "_") + ".pptx"
    prs.save(file_name)
    print(f"\n✅ PPT created successfully: {file_name}")



# Main #
if __name__ == "__main__":
    topic = input("Enter PPT topic: ")
    audience = input("Audience (beginner/student/engineer/manager): ")
    slide_count = int(input("Number of slides: "))

    data = generate_presentation(topic, audience, slide_count)
    build_ppt(data, audience)
