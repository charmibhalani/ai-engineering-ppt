"""
AI in Engineering PPT Generator
===============================

This script does 3 things:
1. Provides a short prompt (under 500 chars) for AI PPT makers.
2. Defines a full outline of slides with content.
3. Uses python-pptx to generate a professional 10-slide PPT.

Run:
    pip install python-pptx
    python ai_engineering_ppt.py
Output:
    AI_in_Engineering.pptx
"""

from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor

# ---------------------------
# 1) Prompt (for Gamma / AI PPT maker)
# ---------------------------
prompt = (
    "Create a 10-slide presentation on 'Impact of Artificial Intelligence on Engineering'. "
    "Slides: intro; history; applications across mechanical, civil, electrical, computer; "
    "design & simulation; automation & robotics; predictive maintenance/IoT; quality & safety; "
    "risks/ethics; case studies; future scope & conclusion. Use modern visuals and concise bullets."
)

# ---------------------------
# 2) Slide outline (title + bullets)
# ---------------------------
slides_content = [
    ("What is AI?",
     ["AI = systems performing tasks needing human intelligence",
      "Why now: big data, GPUs, cloud, algorithms",
      "Value: faster, cheaper, safer decisions"]),
    ("History & Milestones",
     ["Expert systems (1980s)", "Machine learning boom (2000s)",
      "Deep learning breakthrough (2012→)", "Edge AI, digital twins emerging"]),
    ("Applications Across Engineering",
     ["Mechanical: optimization, predictive maintenance",
      "Civil: smart traffic, structural monitoring",
      "Electrical: grid control, demand forecasting",
      "Software: coding, testing, cybersecurity"]),
    ("Design & Simulation",
     ["Generative design explores design space",
      "AI speeds up CFD/FEA with surrogate models",
      "Results: faster cycles, lower costs"]),
    ("Automation & Robotics",
     ["Vision-based inspection & assembly",
      "Collaborative robots (cobots)",
      "Autonomous mobile robots in logistics"]),
    ("Predictive Maintenance & IoT",
     ["Sensor data → anomaly detection",
      "Remaining useful life (RUL) models",
      "Reduced downtime & maintenance costs"]),
    ("Quality, Safety, Sustainability",
     ["AI detects defects in real time",
      "Risk prediction & safety analytics",
      "Energy optimization & smart buildings"]),
    ("Challenges & Risks",
     ["Bias & fairness in models",
      "Explainability & validation",
      "Cybersecurity & privacy",
      "Skill gaps & adoption costs"]),
    ("Case Studies",
     ["Aerospace: jet engine health monitoring",
      "Auto: generative design lightweight parts",
      "Civil: AI detects bridge cracks"]),
    ("Future & Conclusion",
     ["Digital twins powered by AI",
      "Edge AI & real-time control",
      "Human + AI collaboration in engineering",
      "AI augments, not replaces, engineers"])
]

# ---------------------------
# 3) Generate PowerPoint
# ---------------------------
def create_ppt(filename="AI_in_Engineering.pptx"):
    prs = Presentation()
    # Title slide
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    title.text = "Impact of Artificial Intelligence on Engineering"
    subtitle.text = "Applications, Risks, and Future Scope"
    title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    subtitle.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)

    # Content slides
    for heading, bullets in slides_content:
        layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(layout)
        title = slide.shapes.title
        body = slide.placeholders[1]
        title.text = heading
        tf = body.text_frame
        tf.clear()
        for i, b in enumerate(bullets):
            p = tf.add_paragraph() if i else tf.paragraphs[0]
            p.text = b
            p.font.size = Pt(20)
        # Style heading
        title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)

    prs.save(filename)
    print(f"PPT generated: {filename}")


if __name__ == "__main__":
    print("\n--- AI PPT Maker Helper ---")
    print("Prompt for AI PPT maker (<=500 chars):\n")
    print(prompt)
    print("\nGenerating PPT file...")
    create_ppt()
