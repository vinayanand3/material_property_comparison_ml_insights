
import os
import warnings
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from pptx import Presentation
from copy import deepcopy
from pptx.util import Pt

# Optional: silence only the specific FutureWarning you observed.
warnings.filterwarnings(
    "ignore",
    category=FutureWarning,
    message="Series.__getitem__ treating keys as positions is deprecated"
)

def update_cell_text(cell, new_text):
    """Set a cell's text while retaining a run you can style."""
    tf = cell.text_frame
    if not tf.paragraphs:
        p = tf.add_paragraph()
    else:
        p = tf.paragraphs[0]
    if not p.runs:
        run = p.add_run()
    else:
        run = p.runs[0]
    run.text = new_text
    return run

def find_empty_row(table, start=1):
    """Return the first empty row index in a table starting at 'start' (default: 1)."""
    for i in range(start, len(table.rows)):
        if all(not cell.text.strip() for cell in table.rows[i].cells):
            return i
    return None

def process_files(excel_file, template_file):
    """
    Read 'excel_file', copy its rows into 'template_file' table,
    and save '<excel_stem>_updated.pptx' in the Excel's folder.
    Returns True on success, False on any handled error.
    """
    # Use the provided file paths
    excel_file_name = os.path.splitext(os.path.basename(excel_file))[0]

    # Validate Excel and Template paths.
    if not (os.path.exists(excel_file) and os.path.exists(template_file)):
        messagebox.showerror("Error", "Please select valid Excel and Template files.")
        return False

    # Determine output file path.
    input_folder = os.path.dirname(excel_file)
    out_file = os.path.join(input_folder, excel_file_name + "_updated.pptx")

    try:
        # Explicit engine avoids version-dependent defaults (openpyxl for .xlsx)
        df = pd.read_excel(excel_file, engine="openpyxl")

        template_prs = Presentation(template_file)
        template_slide = template_prs.slides[0]

        # Find the table shape on the template slide
        table_template_shape = None
        for shape in template_slide.shapes:
            if shape.has_table:
                table_template_shape = shape
                break
        if table_template_shape is None:
            messagebox.showerror("Error", "No table shape found in the template slide.")
            return False

        # --- Check column count before creating slides ---
        num_template_cols = len(table_template_shape.table.columns)
        num_excel_cols = len(df.columns)
        if num_excel_cols != num_template_cols:
            messagebox.showerror(
                "Error",
                (
                    f"Number of columns in Excel ({num_excel_cols}) does not match the "
                    f"number of columns in the template table ({num_template_cols}).\n"
                    "Please adjust your Excel or template to match."
                ),
            )
            return False

        # Create an output presentation with same dimensions as the template
        output_prs = Presentation()
        output_prs.slide_width = template_prs.slide_width
        output_prs.slide_height = template_prs.slide_height
        blank_slide_layout = output_prs.slide_layouts[6]  # blank

        # Build a slide per Excel row
        for _, row in df.iterrows():
            slide = output_prs.slides.add_slide(blank_slide_layout)

            # Copy all shapes except the table, then copy the table itself
            for shape in template_slide.shapes:
                if shape == table_template_shape:
                    continue
                new_shape_element = deepcopy(shape._element)
                slide.shapes._spTree.insert_element_before(new_shape_element, 'p:extLst')

            new_table_element = deepcopy(table_template_shape._element)
            slide.shapes._spTree.insert_element_before(new_table_element, 'p:extLst')
            new_table_shape = slide.shapes[-1]
            table = new_table_shape.table

            # Write headers from DataFrame columns
            for col_idx in range(min(num_template_cols, num_excel_cols)):
                update_cell_text(table.cell(0, col_idx), str(df.columns[col_idx]))

            # Find target data row position in the template table
            data_row_index = find_empty_row(table, start=1)
            if data_row_index is None:
                messagebox.showerror(
                    "Error",
                    "No empty row found in the template table to insert data."
                )
                return False

            # --- FIX: Use explicit positional indexing on Series to avoid FutureWarning ---
            for col_idx in range(min(num_template_cols, num_excel_cols)):
                # Positional access (safe & future-proof)
                val = row.iloc[col_idx]   # old: row[col_idx] -> ambiguous integer getitem
                cell_text = "" if pd.isna(val) else str(val)
                run = update_cell_text(table.cell(data_row_index, col_idx), cell_text)
                run.font.name = "Calibri"
                run.font.size = Pt(11)

        # Save once after all slides are created (faster than saving per row)
        output_prs.save(out_file)
        messagebox.showinfo("Success", f"Output presentation saved to:\n{out_file}")
        return True

    except Exception as e:
        messagebox.showerror("Error", f"An error occurred:\n{e}")
        return False

# Legacy local GUI (not used when imported by your main app). Kept for completeness.
def main():
    root = tk.Tk()
    root.title("Excel to PowerPoint Converter")

    # Main vertical container
    main_frame = tk.Frame(root)
    main_frame.pack(fill="both", expand=True)

    # Create the Notebook (tabs)
    notebook = tk.Notebook(main_frame)
    notebook.pack(fill="both", expand=True)

    # Placeholder tabs (no-op; your main app uses its own GUI)
    tk.Frame(notebook); notebook.add(tk.Frame(notebook), text="Excel to Slides")
    tk.Frame(notebook); notebook.add(tk.Frame(notebook), text="Mechanical Properties")
    tk.Frame(notebook); notebook.add(tk.Frame(notebook), text="Chemistry Properties")
    tk.Frame(notebook); notebook.add(tk.Frame(notebook), text="Copy Images")

    # Progress (simple scale) + log window
    bottom_frame = tk.Frame(main_frame)
    bottom_frame.pack(fill="x", padx=10, pady=5)

    progressbar = tk.Scale(bottom_frame, orient="horizontal", from_=0, to=100)
    progressbar.pack(fill="x", pady=(0, 5))

    log_text = tk.Text(bottom_frame, wrap=tk.WORD, height=8)
    log_text.pack(fill="both", expand=True)

    # Watermark
    watermark = tk.Label(root, text="Created by Vinay Bhaskarla",
                         font=("Helvetica", 8), fg="gray")
    watermark.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 5))

    root.mainloop()

if __name__ == "__main__":
    main()
