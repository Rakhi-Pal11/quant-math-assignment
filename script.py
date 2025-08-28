from docx import Document
from docx.shared import Inches
import matplotlib.pyplot as plt
import os

# Make sure images folder exists
os.makedirs("images", exist_ok=True)

# Define questions
questions = [
    {
        "title": "Identifying Points on a Line Graph",
        "question": "Which point on the graph has a $y$-coordinate of 4?",
        "options": ["A", "B", "C", "D"],
        "answer": "C",
        "explanation": "The point (2,4) lies on the graph, hence answer is C.",
        "image": "images/graph_points.png"
    },
    {
        "title": "Leftover Length After Cutting Rope",
        "question": "A ribbon 150 cm long is divided into 7 equal pieces of 20 cm. What is the leftover length?",
        "options": ["2", "4", "10", "14", "20"],
        "answer": "10",
        "explanation": "7 × 20 = 140. Leftover = 150 – 140 = 10 cm.",
        "image": "images/ribbon_segments.png"
    }
]

# --- Generate graph image ---
plt.plot([0, 2, 4], [0, 4, 8], marker='o')
plt.text(2, 4, "C", fontsize=12, color="red")
plt.xlabel("x-axis")
plt.ylabel("y-axis")
plt.title("Graph with Points")
plt.savefig("images/graph_points.png")
plt.close()

# --- Generate ribbon image ---
plt.hlines(1, 0, 150, colors="black")
for i in range(0, 150, 20):
    plt.vlines(i, 0.9, 1.1, colors="red")
plt.text(150, 1.02, "150 cm", fontsize=10)
plt.title("Ribbon Segments")
plt.savefig("images/ribbon_segments.png")
plt.close()

# --- Create Word document ---
doc = Document()
doc.add_heading("Quantitative Math Assessment", 0)

for q in questions:
    doc.add_heading(q["title"], level=1)
    doc.add_paragraph(q["question"])
    for idx, opt in enumerate(q["options"], start=1):
        doc.add_paragraph(f"{idx}. {opt}")
    doc.add_paragraph(f"Answer: {q['answer']}")
    doc.add_paragraph(f"Explanation: {q['explanation']}")
    if q["image"]:
        doc.add_picture(q["image"], width=Inches(3))

doc.save("Quant_Math_Assessment.docx")
print("✅ Assessment generated: Quant_Math_Assessment.docx")