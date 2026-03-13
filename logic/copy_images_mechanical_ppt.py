import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, ttk, scrolledtext, messagebox
from pptx import Presentation
from pptx.util import Inches, Pt
from PIL import Image
from logic import mechanical_properties
from gui.tab_mechanical import create_mechanical_tab

# -------------------------------
# Helper: Normalize grade string.


def normalize_grade(grade: str) -> str:
    grade = grade.strip()
    m = re.match(r'^([A-Za-z]+\d+[A-Za-z])', grade)
    if m:
        return m.group(1)
    return grade

# -------------------------------
# Helper: Extract possible grade names from a folder name.


def extract_grade_names(folder_name: str) -> set:
    folder_name = folder_name.strip()
    if ',' in folder_name or '&' in folder_name:
        names = re.split(r'[,&]+', folder_name)
        names = [s.strip() for s in names if s.strip()]
        return set(names)
    elif '+' in folder_name:
        m = re.match(r'^(.+?)([A-Za-z])\+([A-Za-z])$', folder_name)
        if m:
            common = m.group(1)
            letter1 = m.group(2)
            letter2 = m.group(3)
            return {common + letter1, common + letter2}
        else:
            names = [s.strip() for s in folder_name.split('+')]
            return set(names)
    else:
        return {folder_name}

# -------------------------------
# Main processing function.


def process_presentation(input_file, base_folder, output_file, progress_callback, log_callback):
    try:
        prs = Presentation(input_file)
    except Exception as e:
        log_callback(f"Error opening presentation: {e}\n")
        return

    total_slides = len(prs.slides)
    log_callback(f"Total slides: {total_slides}\n")
    RIGHT_SIDE_THRESHOLD = 5_000_000  # EMU threshold for right-side placeholders

    for i, slide in enumerate(prs.slides):
        # Find the first table on the slide.
        table_shape = None
        for shape in slide.shapes:
            if shape.has_table:
                table_shape = shape
                break
        if not table_shape:
            progress_callback((i+1)/total_slides * 100)
            continue

        table = table_shape.table
        if len(table.rows) < 3:
            log_callback(
                f"Slide {i+1}: Table does not have at least 3 rows.\n")
            progress_callback((i+1)/total_slides * 100)
            continue

        # Identify columns for thickness and grade from header row (row 0)
        thickness_col_idx = None
        grade_col_idx = None
        for col_idx, cell in enumerate(table.rows[0].cells):
            header_text = cell.text.strip()
            if re.search(r'(part\s*thickness|thickness)', header_text, re.IGNORECASE):
                thickness_col_idx = col_idx
            if re.search(r'grade', header_text, re.IGNORECASE):
                grade_col_idx = col_idx

        if thickness_col_idx is None or grade_col_idx is None:
            log_callback(f"Slide {i+1}: Required columns not found.\n")
            progress_callback((i+1)/total_slides * 100)
            continue

        thickness_value = table.rows[2].cells[thickness_col_idx].text.strip()
        grade_value = table.rows[2].cells[grade_col_idx].text.strip()
        log_callback(
            f"Slide {i+1}: Found thickness '{thickness_value}', grade '{grade_value}'\n")
        if not thickness_value:
            log_callback(
                f"Slide {i+1}: Thickness value is empty. Skipping slide.\n")
            progress_callback((i+1)/total_slides * 100)
            continue

        normalized_grade = normalize_grade(grade_value)
        log_callback(f"Slide {i+1}: Normalized grade: '{normalized_grade}'\n")

        # --- Grade Folder Selection ---
        candidate_grade_folder = os.path.join(base_folder, normalized_grade)
        if os.path.isdir(candidate_grade_folder):
            grade_folder = candidate_grade_folder
        else:
            found = False
            for folder in os.listdir(base_folder):
                full_path = os.path.join(base_folder, folder)
                if os.path.isdir(full_path):
                    possible_names = extract_grade_names(folder)
                    if normalized_grade in possible_names:
                        grade_folder = full_path
                        found = True
                        break
            if not found:
                log_callback(
                    f"Slide {i+1}: Grade folder not found for grade '{normalized_grade}'.\n")
                progress_callback((i+1)/total_slides * 100)
                continue

        try:
            target_thickness = float(thickness_value)
        except ValueError:
            log_callback(
                f"Slide {i+1}: Thickness value '{thickness_value}' is not a number.\n")
            progress_callback((i+1)/total_slides * 100)
            continue

        # --- Thickness Folder Selection ---
        available_folders = []
        for item in os.listdir(grade_folder):
            full_path = os.path.join(grade_folder, item)
            if os.path.isdir(full_path):
                numbers = re.findall(r'\d+\.?\d*', item)
                try:
                    thickness_values = [float(num) for num in numbers]
                except ValueError:
                    continue
                if not thickness_values:
                    continue
                low_val = min(thickness_values)
                high_val = max(thickness_values)
                available_folders.append((low_val, high_val, item))
        if not available_folders:
            log_callback(
                f"Slide {i+1}: No valid thickness folders found in {grade_folder}.\n")
            progress_callback((i+1)/total_slides * 100)
            continue

        candidates_in_range = [(low, high, name) for (
            low, high, name) in available_folders if low <= target_thickness <= high]
        fallback_candidates = [(low, high, name) for (
            low, high, name) in available_folders if high < target_thickness]
        if candidates_in_range:
            selected_tuple = min(candidates_in_range,
                                 key=lambda x: (x[1]-x[0]))
            selected_folder = selected_tuple[2]
        elif fallback_candidates:
            selected_tuple = max(fallback_candidates, key=lambda x: x[1])
            selected_folder = selected_tuple[2]
        else:
            log_callback(
                f"Slide {i+1}: No folder found for thickness {target_thickness} in {grade_folder}.\n")
            progress_callback((i+1)/total_slides * 100)
            continue

        image_folder = os.path.join(grade_folder, selected_folder)
        log_callback(f"Slide {i+1}: Using image folder: {image_folder}\n")

        # Define expected image files.
        boxplot_YP = os.path.join(image_folder, "boxplot_YP_(MPa).png")
        boxplot_TS = os.path.join(image_folder, "boxplot_TS_(MPa).png")
        boxplot_El = os.path.join(image_folder, "boxplot_El_%.png")
        summary_table_default = os.path.join(image_folder, "summary_table.png")
        summary_table_cropped = os.path.join(
            image_folder, "summary_table_cropped.png")
        summary_table = summary_table_cropped if os.path.exists(
            summary_table_cropped) else summary_table_default
        image_files_ordered = [boxplot_YP,
                               boxplot_TS, boxplot_El, summary_table]

        # --- Detect Only Right-Side Placeholders ---
        candidate_placeholders = []
        for shape in slide.shapes:
            try:
                _ = shape.placeholder_format
                if shape.left > RIGHT_SIDE_THRESHOLD:
                    candidate_placeholders.append(shape)
            except Exception:
                continue
        candidate_placeholders.sort(key=lambda sh: sh.top)
        if len(candidate_placeholders) < 4:
            log_callback(
                f"Slide {i+1}: Not enough right-side candidate placeholders. Found {len(candidate_placeholders)}.\n")
            progress_callback((i+1)/total_slides * 100)
            continue

        # Insert each image into its corresponding placeholder (preserving aspect ratio).
        for idx in range(4):
            ph = candidate_placeholders[idx]
            img_path = image_files_ordered[idx]
            if not os.path.exists(img_path):
                log_callback(f"Slide {i+1}: Image not found: {img_path}\n")
                continue

            ph_left, ph_top, ph_width, ph_height = ph.left, ph.top, ph.width, ph.height
            with Image.open(img_path) as img:
                img_width_px, img_height_px = img.size

            emu_per_inch = 914400
            dpi = 96
            img_width_emu = img_width_px * emu_per_inch / dpi
            img_height_emu = img_height_px * emu_per_inch / dpi

            scale_factor = min(ph_width / img_width_emu,
                               ph_height / img_height_emu)
            new_width = int(img_width_emu * scale_factor)
            new_height = int(img_height_emu * scale_factor)

            new_left = ph_left + int((ph_width - new_width) / 2)
            new_top = ph_top + int((ph_height - new_height) / 2)

            slide.shapes.add_picture(
                img_path, new_left, new_top, width=new_width, height=new_height)
            log_callback(f"Slide {i+1}: Inserted image {img_path}\n")
            ph._element.getparent().remove(ph._element)

        # --- Add Watermark at the Bottom of the Slide ---
        watermark_height = Inches(0.3)
        margin_bottom = Inches(0.1)
        watermark_top = prs.slide_height - watermark_height - margin_bottom
        watermark_left = 0
        watermark_width = prs.slide_width
        watermark_shape = slide.shapes.add_textbox(
            watermark_left, watermark_top, watermark_width, watermark_height)
        text_frame = watermark_shape.text_frame
        p = text_frame.paragraphs[0]
        p.font.size = Pt(12)
        p.alignment = 1  # Center alignment

        progress_callback((i+1)/total_slides * 100)
    try:
        prs.save(output_file)
        log_callback(f"Presentation saved as {output_file}\n")
    except Exception as e:
        log_callback(f"Error saving presentation: {e}\n")

# -------------------------------
# GUI Application using tkinter


class CombinedGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Add Mechanical Properties images to PowerPoint")
        self.geometry("500x400")
        self.input_file = tk.StringVar()
        self.base_folder = tk.StringVar()
        self.output_file = ""  # Will store the output file path.
        self.create_widgets()
        self.mechanical_tab = create_mechanical_tab(self.notebook, self.log, self.set_progress)

    def create_widgets(self):
        frame = tk.Frame(self)
        frame.pack(padx=10, pady=10, fill="x")
        frame.columnconfigure(1, weight=1)

        tk.Label(frame, text="Input PPTX File:").grid(
            row=0, column=0, sticky="w")
        tk.Entry(frame, textvariable=self.input_file, width=50).grid(
            row=0, column=1, padx=5, sticky="we")
        tk.Button(frame, text="Browse", command=self.browse_input).grid(
            row=0, column=2)

        tk.Label(frame, text="Grades Folder Location:").grid(
            row=1, column=0, sticky="w")
        tk.Entry(frame, textvariable=self.base_folder, width=50).grid(
            row=1, column=1, padx=5, sticky="we")
        tk.Button(frame, text="Browse", command=self.browse_base).grid(
            row=1, column=2)

        self.run_button = tk.Button(frame, text="Run", command=self.run_process,
                                    bg="green", fg="white", width=20, font=("Arial", 12))
        self.run_button.grid(row=2, column=1, pady=10)

        self.progress = ttk.Progressbar(
            self, orient="horizontal", length=400, mode="determinate")
        self.progress.pack(pady=10)

        # Reduced log window height.
        self.log_text = scrolledtext.ScrolledText(self, wrap=tk.WORD, height=5)
        self.log_text.pack(padx=10, pady=10, fill="both", expand=True)

        watermark_label = tk.Label(
            self, text="Created by Vinay Bhaskarla", fg="gray")
        watermark_label.pack(side="bottom", pady=5)

    def browse_input(self):
        file_path = filedialog.askopenfilename(title="Select Input PPTX", filetypes=[
                                               ("PowerPoint Files", "*.pptx")])
        if file_path:
            self.input_file.set(file_path)

    def browse_base(self):
        folder_path = filedialog.askdirectory(title="Select Base Folder")
        if folder_path:
            self.base_folder.set(folder_path)

    def log(self, message):
        self.log_text.insert(tk.END, message)
        self.log_text.see(tk.END)

    def update_progress(self, value):
        self.progress["value"] = value
        self.update_idletasks()

    def run_process(self):
        input_file = self.input_file.get()
        base_folder = self.base_folder.get()
        if not input_file or not base_folder:
            self.log("Please provide the input PPTX file and base folder.\n")
            return
        # Save output in the same folder as input with "Updated_" prefix.
        dir_name = os.path.dirname(input_file)
        base_name = os.path.basename(input_file)
        output_file = os.path.join(dir_name, "Updated_" + base_name)
        self.output_file = output_file
        self.run_button.config(state=tk.DISABLED)
        self.log("Starting process...\n")
        thread = threading.Thread(target=process_presentation, args=(
            input_file, base_folder, output_file, self.update_progress, self.log))
        thread.start()
        self.check_thread(thread)

    def check_thread(self, thread):
        if thread.is_alive():
            self.after(100, lambda: self.check_thread(thread))
        else:
            self.run_button.config(state=tk.NORMAL)
            self.log("Process completed.\n")
            # Display an OK message box with the output file location.
            messagebox.showinfo(
                "Process Completed", f"Output presentation created at:\n{self.output_file}")


if __name__ == "__main__":
    app = CombinedGUI()
    app.mainloop()
