import os
import json
import zipfile
import uuid
import subprocess
import tkinter as tk
from tkinter import messagebox, filedialog
from PIL import Image, ImageGrab, ImageDraw, ImageTk
from pynput import mouse, keyboard
from docx import Document
from docx.shared import Inches
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image as RLImage

# --- State ---
events = []
is_popup_open = False
is_recording = False
mouse_listener = None
keyboard_listener = None
current_filename = None
current_x = 0
current_y = 0

# --- Helpers ---
def draw_cursor(draw, x, y):
    cursor = [
        (x, y), (x, y + 16), (x + 4, y + 12),
        (x + 8, y + 18), (x + 10, y + 17),
        (x + 6, y + 11), (x + 11, y + 11),
    ]
    draw.polygon(cursor, fill="white", outline="black")

def show_view(frame):
    for f in [main_frame, capture_frame, export_frame]:
        f.pack_forget()
    frame.pack(fill="both", expand=True)

def add_step_to_list(description):
    frame = tk.Frame(steps_frame, bg="#ffffff", pady=6, padx=8)
    frame.pack(fill="x", pady=2)
    tk.Label(frame, text=f"Step {len(events)}", font=("Segoe UI", 9, "bold"),
             bg="#ffffff", fg="#0078D4").pack(anchor="w")
    tk.Label(frame, text=description, font=("Segoe UI", 9), bg="#ffffff",
             fg="#333", wraplength=380, justify="left").pack(anchor="w")
    tk.Frame(steps_frame, bg="#e0e0e0", height=1).pack(fill="x")

# --- Capture actions ---
def save_step():
    global is_popup_open
    desc = desc_box.get("1.0", tk.END).strip()
    description = desc if desc else f"Clicked at ({current_x}, {current_y})"
    events.append({"x": current_x, "y": current_y,
                   "filename": current_filename, "description": description})
    add_step_to_list(description)
    status_label.config(text=f"{len(events)} step(s) recorded")
    is_popup_open = False
    show_view(main_frame)
    root.iconify()

def skip_step():
    global is_popup_open
    if current_filename and os.path.exists(current_filename):
        os.remove(current_filename)
    is_popup_open = False
    show_view(main_frame)
    root.iconify()

# --- Recording ---
def on_click(x, y, button, pressed):
    global is_popup_open, current_filename, current_x, current_y
    if not (pressed and not is_popup_open and is_recording):
        return

    is_popup_open = True
    current_x, current_y = x, y

    screenshot = ImageGrab.grab()
    draw = ImageDraw.Draw(screenshot)
    draw.ellipse([x - 20, y - 20, x + 20, y + 20], outline="red", width=4)
    draw_cursor(draw, x, y)

    os.makedirs("screenshots", exist_ok=True)
    filename = f"screenshots/{uuid.uuid4().hex}.png"
    screenshot.save(filename)
    current_filename = filename

    def show():
        img = ImageTk.PhotoImage(Image.open(filename).resize((420, 236)))
        screenshot_label.config(image=img)
        screenshot_label.image = img
        coords_label.config(text=f"Click captured at ({x}, {y})")
        desc_box.delete("1.0", tk.END)
        root.deiconify()
        show_view(capture_frame)
        desc_box.focus()

    root.after(0, show)

def on_key_press(key):
    if key == keyboard.Key.esc:
        root.after(0, stop_recording)

def start_recording():
    global is_recording, mouse_listener, keyboard_listener, events
    events = []
    for widget in steps_frame.winfo_children():
        widget.destroy()

    is_recording = True
    record_btn.config(text="⏹ Stop Recording", bg="#C50F1F", command=stop_recording)
    status_label.config(text="Recording... click anything")
    export_btn.config(state="disabled")

    mouse_listener = mouse.Listener(on_click=on_click)
    keyboard_listener = keyboard.Listener(on_press=on_key_press)
    mouse_listener.start()
    keyboard_listener.start()
    root.iconify()

def stop_recording():
    global is_recording, is_popup_open
    is_recording = False
    is_popup_open = False

    if mouse_listener: mouse_listener.stop()
    if keyboard_listener: keyboard_listener.stop()

    root.deiconify()
    show_view(main_frame)
    record_btn.config(text="⏺ Start Recording", bg="#0078D4", command=start_recording)
    status_label.config(text=f"Done — {len(events)} step(s) recorded")
    export_btn.config(state="normal" if events else "disabled")

# --- Export ---
def do_export():
    title = export_title_entry.get().strip() or "Scribe Recording"
    fmt = export_format.get()
    save_dir = filedialog.askdirectory(title="Choose where to save your recording")
    if not save_dir:
        return

    safe_title = title.replace(' ', '_')

    if fmt in ("word", "both"):
        doc = Document()
        doc.add_heading(title, 0)
        for e in events:
            doc.add_paragraph(e["description"])
            doc.add_picture(e["filename"], width=Inches(6))
            doc.add_paragraph("")
        doc.save(os.path.join(save_dir, f"{safe_title}.docx"))

    if fmt in ("pdf", "both"):
        out = os.path.join(save_dir, f"{safe_title}.pdf")
        doc = SimpleDocTemplate(out, pagesize=A4)
        styles = getSampleStyleSheet()
        story = [Paragraph(title, styles["Title"]), Spacer(1, 20)]
        page_width = A4[0] - 80
        for e in events:
            story.append(Paragraph(e["description"], styles["Normal"]))
            story.append(Spacer(1, 8))
            story.append(RLImage(e["filename"], width=page_width, height=page_width * 0.6))
            story.append(Spacer(1, 20))
        doc.build(story)

    # Always export zip for web app
    data = {"title": title, "steps": [
        {"description": e["description"], "x": e["x"], "y": e["y"],
         "screenshot": os.path.basename(e["filename"])}
        for e in events
    ]}
    zip_path = os.path.join(save_dir, f"{safe_title}.scribe.zip")
    with zipfile.ZipFile(zip_path, "w") as zf:
        zf.writestr("recording.json", json.dumps(data, indent=2))
        for e in events:
            zf.write(e["filename"], os.path.basename(e["filename"]))

    show_view(main_frame)
    subprocess.Popen(f'explorer "{save_dir}"')
    messagebox.showinfo("Export Complete", f"Files saved to:\n{save_dir}")

def open_export_view():
    if not events:
        messagebox.showwarning("No Steps", "No steps recorded yet.")
        return
    export_count_label.config(text=f"{len(events)} step(s) recorded")
    export_title_entry.delete(0, tk.END)
    export_title_entry.insert(0, "Scribe Recording")
    show_view(export_frame)

# ============================================================
# MAIN WINDOW
# ============================================================
root = tk.Tk()
root.title("Scribe")
root.geometry("460x620")
root.resizable(False, False)
root.configure(bg="#f5f5f5")

header = tk.Frame(root, bg="#0078D4", pady=16)
header.pack(fill="x")
tk.Label(header, text="📋 Scribe", font=("Segoe UI", 16, "bold"),
         bg="#0078D4", fg="white").pack()
tk.Label(header, text="Click recorder & step documenter",
         font=("Segoe UI", 9), bg="#0078D4", fg="#cce4f7").pack()

# ============================================================
# MAIN VIEW
# ============================================================
main_frame = tk.Frame(root, bg="#f5f5f5")

controls = tk.Frame(main_frame, bg="#f5f5f5", pady=16)
controls.pack(fill="x", padx=20)

record_btn = tk.Button(controls, text="⏺ Start Recording", bg="#0078D4", fg="white",
                       font=("Segoe UI", 11, "bold"), relief="flat", cursor="hand2",
                       padx=16, pady=10, command=start_recording)
record_btn.pack(fill="x", pady=(0, 8))

export_btn = tk.Button(controls, text="💾 Export", bg="#107C10", fg="white",
                       font=("Segoe UI", 11), relief="flat", cursor="hand2",
                       padx=16, pady=10, state="disabled", command=open_export_view)
export_btn.pack(fill="x")

status_label = tk.Label(main_frame, text="Ready — press Start Recording to begin",
                        font=("Segoe UI", 9), bg="#f5f5f5", fg="#888")
status_label.pack(pady=(4, 12))

tk.Frame(main_frame, bg="#e0e0e0", height=1).pack(fill="x", padx=20)
tk.Label(main_frame, text="Recorded Steps", font=("Segoe UI", 10, "bold"),
         bg="#f5f5f5", fg="#333").pack(anchor="w", padx=20, pady=(12, 4))

canvas = tk.Canvas(main_frame, bg="#f5f5f5", highlightthickness=0)
scrollbar = tk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
canvas.configure(yscrollcommand=scrollbar.set)
scrollbar.pack(side="right", fill="y", padx=(0, 4))
canvas.pack(fill="both", expand=True, padx=(20, 0))

steps_frame = tk.Frame(canvas, bg="#f5f5f5")
canvas.create_window((0, 0), window=steps_frame, anchor="nw")
steps_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

# ============================================================
# CAPTURE VIEW
# ============================================================
capture_frame = tk.Frame(root, bg="#f5f5f5")

tk.Label(capture_frame, text="New Step Captured",
         font=("Segoe UI", 11, "bold"), bg="#f5f5f5", fg="#333").pack(pady=(16, 6))
screenshot_label = tk.Label(capture_frame, bg="#f5f5f5")
screenshot_label.pack(padx=15)
coords_label = tk.Label(capture_frame, text="", font=("Segoe UI", 9),
                        bg="#f5f5f5", fg="#888")
coords_label.pack(pady=(4, 8))
tk.Label(capture_frame, text="Describe this step:",
         font=("Segoe UI", 9), bg="#f5f5f5", fg="#333").pack(anchor="w", padx=15)
desc_box = tk.Text(capture_frame, height=3, width=52, font=("Segoe UI", 10),
                   relief="solid", bd=1, padx=8, pady=6)
desc_box.pack(padx=15, pady=(4, 12))

cap_btn_frame = tk.Frame(capture_frame, bg="#f5f5f5")
cap_btn_frame.pack(pady=(0, 15))
tk.Button(cap_btn_frame, text="✓  Save Step", width=14, bg="#0078D4", fg="white",
          font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2",
          padx=10, pady=8, command=save_step).pack(side="left", padx=6)
tk.Button(cap_btn_frame, text="✕  Skip", width=14, bg="#e0e0e0", fg="#333",
          font=("Segoe UI", 10), relief="flat", cursor="hand2",
          padx=10, pady=8, command=skip_step).pack(side="left", padx=6)

# ============================================================
# EXPORT VIEW
# ============================================================
export_frame = tk.Frame(root, bg="#f5f5f5")

tk.Label(export_frame, text="Export Recording",
         font=("Segoe UI", 13, "bold"), bg="#f5f5f5", fg="#222").pack(pady=(24, 4))
export_count_label = tk.Label(export_frame, text="",
                               font=("Segoe UI", 9), bg="#f5f5f5", fg="#888")
export_count_label.pack(pady=(0, 16))
tk.Label(export_frame, text="Document title:", font=("Segoe UI", 9),
         bg="#f5f5f5", fg="#333").pack(anchor="w", padx=24)
export_title_entry = tk.Entry(export_frame, width=36, font=("Segoe UI", 10),
                               relief="solid", bd=1)
export_title_entry.insert(0, "Scribe Recording")
export_title_entry.pack(padx=24, pady=(4, 20), ipady=6)

tk.Label(export_frame, text="Format:", font=("Segoe UI", 9),
         bg="#f5f5f5", fg="#333").pack(anchor="w", padx=24)
export_format = tk.StringVar(value="word")
fmt_frame = tk.Frame(export_frame, bg="#f5f5f5")
fmt_frame.pack(anchor="w", padx=24, pady=(4, 20))
for label, val in [("Word (.docx)", "word"), ("PDF", "pdf"), ("Both", "both")]:
    tk.Radiobutton(fmt_frame, text=label, variable=export_format, value=val,
                   bg="#f5f5f5", font=("Segoe UI", 10),
                   cursor="hand2").pack(side="left", padx=(0, 16))

exp_btn_frame = tk.Frame(export_frame, bg="#f5f5f5")
exp_btn_frame.pack()
tk.Button(exp_btn_frame, text="💾 Export", width=14, bg="#107C10", fg="white",
          font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2",
          padx=10, pady=8, command=do_export).pack(side="left", padx=6)
tk.Button(exp_btn_frame, text="← Cancel", width=14, bg="#e0e0e0", fg="#333",
          font=("Segoe UI", 10), relief="flat", cursor="hand2",
          padx=10, pady=8, command=lambda: show_view(main_frame)).pack(side="left", padx=6)

show_view(main_frame)
root.mainloop()