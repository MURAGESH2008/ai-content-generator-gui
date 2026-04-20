import tkinter as tk
from tkinter import messagebox, filedialog, simpledialog
from groq import Groq
from docx import Document
from pptx import Presentation
from reportlab.pdfgen import canvas
import os
import re

# ---------------- API KEY STORAGE ----------------
API_FILE = "api_key.txt"
FREE_LIMIT = 2
free_count = 0

def get_api_key():
    if os.path.exists(API_FILE):
        with open(API_FILE, "r") as f:
            return f.read().strip()
    else:
        key = simpledialog.askstring("API Key", "Enter your Groq API Key:")
        if key:
            with open(API_FILE, "w") as f:
                f.write(key)
            return key
        return None

api_key = get_api_key()
client = Groq(api_key=api_key) if api_key else None

# ---------------- BASIC FREE AI ----------------
def basic_ai(prompt):
    return f"""Basic AI Response (No API Used)

Topic: {prompt}

- This is a simple generated response
- Limited to 2 uses without API
- Add API key for full AI power
"""

# ---------------- FORMAT CLEANER ----------------
def clean_text(text):
    # remove **bold**
    text = re.sub(r"\*\*(.*?)\*\*", r"\1", text)
    # remove *
    text = re.sub(r"\*(.*?)\*", r"\1", text)
    return text

# ---------------- AI FUNCTION ----------------
def generate_content(prompt):
    global free_count

    if not client:
        if free_count < FREE_LIMIT:
            free_count += 1
            return basic_ai(prompt)
        else:
            messagebox.showerror("Limit Reached", "Add API key for more usage!")
            return ""

    try:
        response = client.chat.completions.create(
            model="llama-3.1-8b-instant",
            messages=[{"role": "user", "content": prompt}]
        )
        return clean_text(response.choices[0].message.content.strip())
    except Exception as e:
        return f"Error: {str(e)}"

# ---------------- EXPORT FUNCTIONS ----------------
def create_word(content):
    doc = Document()
    doc.add_heading("Generated Content", 0)

    content = clean_text(content)

    for line in content.split("\n"):
        doc.add_paragraph(line)

    file = filedialog.asksaveasfilename(defaultextension=".docx")
    if file:
        doc.save(file)
        messagebox.showinfo("Success", "Word file saved!")

def create_ppt(content):
    prs = Presentation()
    content = clean_text(content)

    lines = content.split("\n")

    for i in range(0, len(lines), 5):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        title = slide.shapes.title
        body = slide.placeholders[1]

        title.text = "Generated Content"
        body.text = "\n".join(lines[i:i+5])

    file = filedialog.asksaveasfilename(defaultextension=".pptx")
    if file:
        prs.save(file)
        messagebox.showinfo("Success", "PPT saved!")

def create_pdf(content):
    file = filedialog.asksaveasfilename(defaultextension=".pdf")
    if file:
        c = canvas.Canvas(file)
        text = c.beginText(40, 800)
        text.setFont("Helvetica", 12)

        content = clean_text(content)

        for line in content.split("\n"):
            text.textLine(line)

        c.drawText(text)
        c.save()
        messagebox.showinfo("Success", "PDF saved!")

# ---------------- GUI FUNCTIONS ----------------
def generate():
    prompt = prompt_entry.get()

    if not prompt.strip():
        messagebox.showerror("Error", "Please enter a prompt!")
        return

    result_text.delete("1.0", tk.END)
    result_text.insert(tk.END, "Generating...\n")
    root.update()

    output = generate_content(prompt)

    result_text.delete("1.0", tk.END)
    result_text.insert(tk.END, output)

def export():
    content = result_text.get("1.0", tk.END)

    if not content.strip():
        messagebox.showerror("Error", "No content to export!")
        return

    format_type = format_var.get()

    if format_type == "Word":
        create_word(content)
    elif format_type == "PPT":
        create_ppt(content)
    elif format_type == "PDF":
        create_pdf(content)

# ---------------- GUI SETUP ----------------
root = tk.Tk()
root.title("AI Content Generator")
root.geometry("650x520")

tk.Label(root, text="Enter Prompt:", font=("Arial", 12)).pack(pady=5)

prompt_entry = tk.Entry(root, width=80)
prompt_entry.pack(pady=5)

tk.Button(root, text="Generate Content", command=generate,
          bg="green", fg="white").pack(pady=10)

result_text = tk.Text(root, height=18, width=80)
result_text.pack(pady=5)

format_var = tk.StringVar(value="Word")

frame = tk.Frame(root)
frame.pack(pady=5)

tk.Radiobutton(frame, text="Word", variable=format_var, value="Word").pack(side=tk.LEFT, padx=10)
tk.Radiobutton(frame, text="PPT", variable=format_var, value="PPT").pack(side=tk.LEFT, padx=10)
tk.Radiobutton(frame, text="PDF", variable=format_var, value="PDF").pack(side=tk.LEFT, padx=10)

tk.Button(root, text="Export File", command=export,
          bg="blue", fg="white").pack(pady=10)

root.mainloop()