from pynput import mouse, keyboard
from PIL import ImageGrab, ImageDraw, ImageTk
from docx import Document
from docx.shared import Inches
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image as RLImage
import tkinter as tk
# from tkinter import ttk
import threading
import os
import json
import zipfile
import uuid

step = 1
events = []
is_popup_open = False

def draw_cursor(draw, x, y):
    cursor = [
        (x, y),
        (x, y + 16),
        (x + 4, y + 12),
        (x + 8, y + 18),
        (x + 10, y + 17),
        (x + 6, y + 11),
        (x + 11, y + 11),
    ]
    draw.polygon(cursor, fill="white", outline="black")

def show_description_popup(filename, x, y):
    result = {"description": None}

    popup = tk.Tk()
    popup.title("New Step")
    popup.resizable(False, False)
    popup.attributes("-topmost", True)
    popup.configure(bg="#f5f5f5")
    popup.geometry("540x460")
    popup.eval('tk::PlaceWindow . center')

    # --- Screenshot preview ---
    img = __import__('PIL').Image.open(filename).resize((500, 280))
    img_tk = ImageTk.PhotoImage(img)
    img_label = tk.Label(popup, image=img_tk, bg="#f5f5f5", relief="flat")
    img_label.image = img_tk
    img_label.pack(padx=15, pady=(15, 5))

    # --- Step label ---
    tk.Label(popup, text=f"Click at ({x}, {y})",
             font=("Segoe UI", 9, "bold"), bg="#f5f5f5", fg="#444").pack(pady=(0, 6))

    # --- Description box ---
    tk.Label(popup, text="Describe this step:",
             font=("Segoe UI", 9), bg="#f5f5f5", fg="#333").pack(anchor="w", padx=15)

    text_box = tk.Text(popup, height=3, width=62, font=("Segoe UI", 10),
                       relief="solid", bd=1, padx=8, pady=6)
    text_box.pack(padx=15, pady=(4, 12))
    text_box.focus()

    # --- Buttons ---
    btn_frame = tk.Frame(popup, bg="#f5f5f5")
    btn_frame.pack(pady=(0, 15))

    def on_ok():
        desc = text_box.get("1.0", tk.END).strip()
        result["description"] = desc if desc else f"Clicked at ({x}, {y})"
        popup.destroy()

    def on_skip():
        result["description"] = None
        popup.destroy()

    tk.Button(btn_frame, text="✓  Save Step", width=14, bg="#0078D4", fg="white",
              font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2",
              padx=10, pady=8, command=on_ok).pack(side="left", padx=6)

    tk.Button(btn_frame, text="✕  Skip", width=14, bg="#e0e0e0", fg="#333",
              font=("Segoe UI", 10), relief="flat", cursor="hand2",
              padx=10, pady=8, command=on_skip).pack(side="left", padx=6)

    popup.bind("<Return>", lambda e: on_ok())
    popup.mainloop()
    return result["description"]

def on_click(x, y, button, pressed):
    global step, is_popup_open

    if pressed and not is_popup_open:
        is_popup_open = True  # Block any clicks while popup is open
        print(f"Step: Click at ({x}, {y})")

        screenshot = ImageGrab.grab()
        draw = ImageDraw.Draw(screenshot)

        radius = 20
        draw.ellipse(
            [x - radius, y - radius, x + radius, y + radius],
            outline="red", width=4
        )
        draw_cursor(draw, x, y)

        filename = f"screenshots/{uuid.uuid4().hex}.png"
        screenshot.save(filename)

        description = show_description_popup(filename, x, y)

        if description is not None:
            events.append({"x": x, "y": y, "filename": filename, "description": description})
            print(f"  Saved: {filename} — {description}")
        else:
            print(f"  Skipped step at ({x}, {y})")
            os.remove(filename)  # Clean up the screenshot too

        is_popup_open = False

def on_key_press(key):
    if key == keyboard.Key.esc:
        print("Stopping...")
        return False

def export_to_zip(title):
    print("Exporting to zip...")
    data = {
        "title": title,
        "steps": [
            {
                "description": e["description"],
                "x": e["x"],
                "y": e["y"],
                "screenshot": os.path.basename(e["filename"])
            }
            for e in events
        ]
    }

    zip_filename = f"{title.replace(' ', '_')}.scribe.zip"
    with zipfile.ZipFile(zip_filename, "w") as zf:
        zf.writestr("recording.json", json.dumps(data, indent=2))
        for e in events:
            zf.write(e["filename"], os.path.basename(e["filename"]))

    print(f"Saved: {zip_filename}")
    return zip_filename

def export_to_word(title):
    print("Exporting to Word document...")
    doc = Document()
    doc.add_heading(title, 0)
    for event in events:
        # doc.add_heading(f"Step {event['step']}", level=2)
        doc.add_paragraph(event["description"])
        doc.add_picture(event["filename"], width=Inches(6))
        doc.add_paragraph("")
    doc.save("scribe_output.docx")
    print("Saved: scribe_output.docx")

def export_to_pdf(title):
    print("Exporting to PDF...")
    output = "scribe_output.pdf"
    doc = SimpleDocTemplate(output, pagesize=A4)
    styles = getSampleStyleSheet()
    story = []
    story.append(Paragraph(title, styles["Title"]))
    story.append(Spacer(1, 20))
    page_width = A4[0] - 80
    for event in events:
        # story.append(Paragraph(f"Step {event['step']}", styles["Heading2"]))
        story.append(Paragraph(event["description"], styles["Normal"]))
        story.append(Spacer(1, 8))
        story.append(RLImage(event["filename"], width=page_width, height=page_width * 0.6))
        story.append(Spacer(1, 20))
    doc.build(story)
    print(f"Saved: {output}")

def show_export_dialog():
    choice = {"value": None, "title": "Scribe Recording"}

    win = tk.Tk()
    win.title("Export Recording")
    win.geometry("340x260")
    win.resizable(False, False)
    win.attributes("-topmost", True)
    win.configure(bg="#f5f5f5")
    win.eval('tk::PlaceWindow . center')

    tk.Label(win, text="Export Recording",
             font=("Segoe UI", 13, "bold"), bg="#f5f5f5", fg="#222").pack(pady=(24, 4))

    tk.Label(win, text=f"{len(events)} step(s) recorded",
             font=("Segoe UI", 9), bg="#f5f5f5", fg="#888").pack(pady=(0, 16))

    # --- Title input ---
    tk.Label(win, text="Document title:", font=("Segoe UI", 9),
             bg="#f5f5f5", fg="#333").pack(anchor="w", padx=24)

    title_entry = tk.Entry(win, width=36, font=("Segoe UI", 10),
                           relief="solid", bd=1)
    title_entry.insert(0, "Scribe Recording")
    title_entry.pack(padx=24, pady=(4, 20), ipady=6)
    title_entry.focus()

    # --- Export buttons ---
    btn_frame = tk.Frame(win, bg="#f5f5f5")
    btn_frame.pack()

    def pick(val):
        choice["value"] = val
        choice["title"] = title_entry.get().strip() or "Scribe Recording"
        win.destroy()

    btn_style = {"font": ("Segoe UI", 9), "relief": "flat",
                 "cursor": "hand2", "padx": 10, "pady": 8}

    tk.Button(btn_frame, text="Word (.docx)", width=10, bg="#0078D4",
              fg="white", **btn_style,
              command=lambda: pick("word")).pack(side="left", padx=5)

    tk.Button(btn_frame, text="PDF", width=10, bg="#0078D4",
              fg="white", **btn_style,
              command=lambda: pick("pdf")).pack(side="left", padx=5)

    tk.Button(btn_frame, text="Both", width=10, bg="#107C10",
              fg="white", **btn_style,
              command=lambda: pick("both")).pack(side="left", padx=5)

    win.bind("<Return>", lambda e: pick("word"))
    win.mainloop()
    return choice["value"], choice["title"]

# --- Main ---
print("Recording... Click anything. Press ESC to stop.")

mouse_listener = mouse.Listener(on_click=on_click)
mouse_listener.start()

with keyboard.Listener(on_press=on_key_press) as k_listener:
    k_listener.join()

mouse_listener.stop()

# Show export GUI
fmt, doc_title = show_export_dialog()
if fmt == "word":
    export_to_word(doc_title)
elif fmt == "pdf":
    export_to_pdf(doc_title)
elif fmt == "both":
    export_to_word(doc_title)
    export_to_pdf(doc_title)

export_to_zip(doc_title)  # Always export a zip for the web app

print("All done!")