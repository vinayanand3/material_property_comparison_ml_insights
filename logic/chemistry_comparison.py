import numpy as np
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk  # For progress bar
from tkinter.scrolledtext import ScrolledText  # For log output area
import pandas as pd
import matplotlib.pyplot as plt
# import plotly.express as px
# import plotly.graph_objects as go
# import plotly.io as pio
import seaborn as sns
from tkinter import simpledialog
from matplotlib.lines import Line2D


# -------------------------
# Stdout Redirector Class
# -------------------------


class StdoutRedirector(object):
    def __init__(self, text_widget):
        self.text_widget = text_widget

    def write(self, s):
        self.text_widget.insert(tk.END, s)
        self.text_widget.see(tk.END)

    def flush(self):
        pass

# -------------------------
# Data Processing and Visualization Functions
# -------------------------


def clean_columns(df):
    """
    Strip whitespace from column names and convert them to lower-case.
    """
    df.columns = df.columns.str.strip().str.lower()
    return df


def process_excel_files(folder_path):
    """
    Reads all Excel files from the given folder, selects the chemical property columns,
    and computes a new column 'ceq' using the formula:
      Ceq = C + Si/30 + Mn/20 + 2*P + 4*S
    Only files that contain all required columns (c, si, mn, p, s) are processed.
    """
    excel_files = [f for f in os.listdir(folder_path) if f.endswith(".xlsx")]
    if not excel_files:
        raise Exception("No Excel files found in the selected folder.")

    dataframes = {}
    required_cols = ['c', 'si', 'mn', 'p', 's']  # expected in lower-case

    for file in excel_files:
        try:
            df = pd.read_excel(os.path.join(folder_path, file))
        except Exception as e:
            print(f"Error reading {file}: {e}")
            continue

        df = clean_columns(df)

        # Check if all required chemical columns exist
        if not set(required_cols).issubset(df.columns):
            print(
                f"Skipping {file}: missing one or more required columns {required_cols}")
            continue

        # Select only the required columns
        df = df[required_cols].copy()

        # Compute the Ceq value using the given formula
        df['ceq'] = df['c'] + df['si'] / 30 + \
            df['mn'] / 20 + 2 * df['p'] + 4 * df['s']

        dataframes[file] = df

    if not dataframes:
        raise Exception("No valid chemical data found in the Excel files.")

    return dataframes


def generate_boxplots_for_elements(dataframes, elements, output_folder):
    """
    Generates individual boxplots for each chemical element in the 'elements' list.
    The X-axis represents process paths (derived from file names) and the Y-axis represents
    the data for the corresponding element.
    """
    for element in elements:
        plt.figure(figsize=(10, 6))
        data_to_plot = []
        labels = []

        for filename, df in dataframes.items():
            if element in df.columns:
                data_to_plot.append(df[element].dropna())
                labels.append(filename.replace('.xlsx', ''))
            else:
                print(
                    f"Column '{element.capitalize()}' not found in {filename}.")

        if not data_to_plot:
            print(
                f"No data available for element '{element.capitalize()}'. Skipping plot.")
            continue

        plt.boxplot(data_to_plot, patch_artist=True, labels=labels, flierprops=dict(
            marker='D', color='red', markersize=6, markerfacecolor='red'))
        plt.xlabel("Process Path", fontweight='bold')
        ylabel = f"{element.capitalize()} (%)" if element != 'ceq' else "Ceq Value"
        plt.ylabel(ylabel, fontweight='bold')
        plt.title(
            f"Comparison of {element.capitalize()} across Process Paths", fontweight='bold')
        plt.grid(True)
        plt.tight_layout()
        output_filename = os.path.join(
            output_folder, f"chemical_boxplot_{element.capitalize()}.png")
        plt.savefig(output_filename, bbox_inches="tight", dpi=300)
        print(f"Saved boxplot as {output_filename}")
        plt.show()
        plt.close()


def generate_seaborn_boxplots_for_elements(dataframes, elements, output_folder, boxplot_size=(10, 6)):
    """
    Generates boxplots for each chemical element using Seaborn in a style similar to 
    the mechanical properties analysis. Data is aggregated by process path (file name)
    and outliers are overlayed with a stripplot.
    """
    for element in elements:
        agg_data = []      # To hold normal data points
        outliers_data = []  # To hold outlier data points

        # Iterate over each file's DataFrame
        for filename, df in dataframes.items():
            if element in df.columns:
                process_label = filename.replace('.xlsx', '')
                values_series = df[element].dropna()

                # Append each value with its corresponding process label
                for val in values_series:
                    agg_data.append({'Process': process_label, 'Value': val})

                # Determine outliers using the 1.5*IQR rule
                Q1 = values_series.quantile(0.25)
                Q3 = values_series.quantile(0.75)
                IQR = Q3 - Q1
                lower_bound = Q1 - 1.5 * IQR
                upper_bound = Q3 + 1.5 * IQR
                outliers = values_series[(values_series < lower_bound) | (
                    values_series > upper_bound)]
                for outlier in outliers:
                    outliers_data.append(
                        {'Process': process_label, 'Value': outlier})
            else:
                print(
                    f"Column '{element.capitalize()}' not found in {filename}.")

        if not agg_data:
            print(
                f"No data available for element '{element.capitalize()}'. Skipping plot.")
            continue

        # Convert lists to DataFrames
        agg_df = pd.DataFrame(agg_data)
        outliers_df = pd.DataFrame(outliers_data)

        # Sort by process name in descending order
        agg_df = agg_df.sort_values(by='Process', ascending=False)

        # Create the plot using Seaborn
        plt.figure(figsize=boxplot_size)
        ax = sns.boxplot(x='Value', y='Process', data=agg_df,
                         showfliers=False, color='lightblue', orient='h', linewidth=1.5)
        if not outliers_df.empty:
            sns.stripplot(x='Value', y='Process', data=outliers_df,
                          color='black', alpha=0.5, jitter=True, size=4, marker='D')

        # Customize labels and title
        if element != 'ceq':
            xlabel = f"{element.capitalize()} (%)"
        else:
            xlabel = "Ceq Value"
        plt.xlabel(xlabel, fontweight='bold', fontsize=14)
        plt.ylabel("Process Path", fontweight='bold', fontsize=14)
        plt.title(f"Comparison of {element.capitalize()} Across Process Paths",
                  pad=30, fontweight='bold', fontsize=16)
        plt.tick_params(axis='x', labelsize=12)
        plt.tick_params(axis='y', labelsize=12)
        plt.grid(True)
        plt.tight_layout()

        # Save and display the plot
        output_filename = os.path.join(
            output_folder, f"chemical_boxplot_{element.capitalize()}.png")
        plt.savefig(output_filename, bbox_inches="tight", dpi=300)
        print(f"Saved boxplot as {output_filename}")
        # plt.show()
        plt.close()


def generate_stat_lines_for_element(dataframes, element, ref_value, output_folder, plot_size=(5, 5)):
    """
    For each DataFrame (process), compute min, median, max of 'element',
    then plot one vertical segment per process from min→max and a marker at median.
    Also draw a horizontal reference line at ref_value (aligned exactly with ticks).
    """
    import numpy as np
    import matplotlib.pyplot as plt
    import os
    import pandas as pd

    processes = []
    mins, meds, maxs = [], [], []

    for filename, df in dataframes.items():
        if element not in df.columns:
            continue
        vals = df[element].dropna()
        if vals.empty:
            continue
        processes.append(filename.replace('.xlsx', ''))
        mins.append(vals.min())
        meds.append(vals.median())
        maxs.append(vals.max())

    if not processes:
        print(f"No data for element '{element}'.")
        return

    stats_df = pd.DataFrame({
        'Process': processes,
        'Min': mins,
        'Median': meds,
        'Max': maxs
    })

    stats_df = stats_df.sort_values(by='Process', ascending=True)

    processes = stats_df['Process'].tolist()
    mins = stats_df['Min'].tolist()
    meds = stats_df['Median'].tolist()
    maxs = stats_df['Max'].tolist()

    x = np.arange(len(processes))  # X-axis for process positions

    plt.figure(figsize=plot_size)
    ax = plt.gca()

    # Vertical lines from min→max
    ax.vlines(x, ymin=mins, ymax=maxs, color='steelblue', linewidth=2)

    # Median marker (diamond)
    ax.scatter(x, meds, color='blue', marker='D', s=10, label='Median')

    # Min and Max markers (circles)
    ax.scatter(x, mins, color='steelblue', marker='o', s=10)
    ax.scatter(x, maxs, color='steelblue', marker='o', s=10)

    custom_font=16
    ax.set_xlim(-1, len(processes))
    ax.set_xticks(x)
    ax.set_xticklabels(processes, rotation=45, ha='right', fontsize=custom_font)
    ax.set_ylabel(f"{element.capitalize()} (%)" if element != 'ceq' else "Ceq Value", fontweight='bold', fontsize=custom_font)
    ax.tick_params(axis='y', labelsize=custom_font)  # Change 6 to your desired font size
    ax.set_xlabel("Process Path", fontweight='bold', fontsize=custom_font)
    ax.set_title(f"{element.capitalize()} Value Ranges by Process Path", fontsize=custom_font+2, fontweight='bold', pad=10)
    ax.grid(True, axis='y', linestyle=':', alpha=0.7)

    # Move legend outside to prevent overlap
    ax.legend(loc='upper left', bbox_to_anchor=(1.01, 1), fontsize=custom_font, frameon=False)


    # Custom legend items
    legend_elements = [
       Line2D([0], [0], marker='D', color='blue', lw=0, label='Median', markersize=6)
    ]

    # Add reference label as a dummy line (no marker/line shown)
    if ref_value is not None:
        legend_elements.append(Line2D([0], [0], color='grey', lw=0, label=f"*Reference = {ref_value}"))

    ax.legend(handles=legend_elements, loc='upper left', bbox_to_anchor=(1, 1),
            fontsize=custom_font, frameon=False)


    # Add a caption below
    # plt.figtext(0.95, 0.01, "The reference value is not the max limit, but a target value.",
    #             wrap=True, horizontalalignment='right', fontsize=custom_font, color='gray')

    plt.tight_layout()
    outname = f"statlines_{element}.png"
    filepath = os.path.join(output_folder, outname)
    plt.savefig(filepath, bbox_inches='tight', dpi=300)
    plt.close()
    print(f"Saved stat-line plot as {filepath}")


def generate_interactive_boxplot_for_element(dataframes, element):
    """
    Creates an interactive boxplot for the specified element across all process paths.
    It gathers data from each DataFrame (file) and returns a Plotly figure.
    """
    all_data = []
    for filename, df in dataframes.items():
        if element in df.columns:
            process = filename.replace('.xlsx', '')
            for value in df[element].dropna().tolist():
                all_data.append({'Process Path': process, 'Value': value})
        else:
            print(f"Column '{element.capitalize()}' not found in {filename}.")

    if not all_data:
        print(
            f"No data available for element '{element.capitalize()}'. Skipping interactive plot.")
        return None

    df_all = pd.DataFrame(all_data)
    ylabel = f"{element.capitalize()} (%)" if element != 'ceq' else "Ceq Value"
    title = f"Comparison of {element.capitalize()} across Process Paths"
    fig = px.box(df_all, x='Process Path', y='Value', title=title,
                 labels={'Value': ylabel})
    return fig


def generate_interactive_summary_table(summary_df):
    """
    Generates an interactive summary table using Plotly's Table functionality.
    """
    header_values = list(summary_df.columns)
    cell_values = [summary_df[col].tolist() for col in summary_df.columns]
    fig = go.Figure(data=[go.Table(
        header=dict(values=header_values,
                    fill_color='paleturquoise', align='left'),
        cells=dict(values=cell_values, fill_color='lavender', align='left'))
    ])
    fig.update_layout(title="Chemical Summary Table")
    return fig


def compute_summary(df, process_name):
    """
    Computes summary statistics for the chemical properties (C, Si, Mn, P, S) and Ceq.
    Returns a dictionary with Process Path, N (count), and for each property the average,
    minimum and maximum values.
    """
    summary = {"Process Path": process_name, "N (count)": len(df)}
    properties = ['c', 'si', 'mn', 'p', 's', 'ceq']
    for prop in properties:
        if prop in df.columns:
            summary[f"{prop.capitalize()} Avg"] = round(df[prop].mean(), 6)
            summary[f"{prop.capitalize()} Min"] = round(df[prop].min(), 6)
            summary[f"{prop.capitalize()} Max"] = round(df[prop].max(), 6)
        else:
            summary[f"{prop.capitalize()} Avg"] = None
            summary[f"{prop.capitalize()} Min"] = None
            summary[f"{prop.capitalize()} Max"] = None
    return summary


def create_summary_table(dataframes):
    """
    Creates a summary table (DataFrame) for all chemical data.
    """
    summary_data = []
    for filename, df in dataframes.items():
        process_name = filename.replace('.xlsx', '')
        summary_data.append(compute_summary(df, process_name))
    summary_df = pd.DataFrame(summary_data)
    return summary_df

def format_summary_table_uniform_decimals(df):
    """
    Format numeric columns in the summary table to have consistent decimal places
    based on the max decimal precision needed in each column.
    """
    formatted_df = df.copy()

    for col in formatted_df.columns:
        if pd.api.types.is_numeric_dtype(formatted_df[col]) and col not in ['N (count)']:
            decimals = formatted_df[col].dropna().apply(
                lambda x: str(x).split(".")[1] if '.' in str(x) else '0')
            max_decimals = decimals.map(len).max()
            format_str = f"{{:.{max_decimals}f}}"
            formatted_df[col] = formatted_df[col].apply(
                lambda x: format_str.format(x) if pd.notnull(x) else "")
    return formatted_df

def save_summary_as_image(df, filename="chemical_summary_table.png", output_folder=None,
                          base_line_height=0.03):
    """
    Render the summary DataFrame as a PNG.
    * Column widths are determined automatically (tight).
    * Header row height expands to fit wrapped headers
      (one word per line).
    """
    import os
    import matplotlib.pyplot as plt
    from PIL import Image, ImageChops

    filepath = os.path.join(
        output_folder, filename) if output_folder else filename

    # ── Wrap headers & data ────────────────────────────────────────────────
    wrapped_df = df.copy()
    wrapped_hdr = ["\n".join(str(col).split())
                   for col in df.columns]  # one‑word/line

    first_col = df.columns[0]

    def wrap_first(val):
        w = str(val).split()
        return " ".join(w[:3]) + ("\n" + "\n".join(w[3:]) if len(w) > 3 else "")
    wrapped_df[first_col] = wrapped_df[first_col].apply(wrap_first)
    for col in wrapped_df.columns[1:]:
        wrapped_df[col] = wrapped_df[col].apply(
            lambda x: "\n".join(str(x).split()))

    # ── Build figure & table ───────────────────────────────────────────────
    fig, ax = plt.subplots(figsize=(len(df.columns)*1.2, len(df)*1 + 3))
    ax.axis("off")

    table = ax.table(cellText=wrapped_df.values,
                     colLabels=wrapped_hdr,
                     cellLoc="center",
                     loc="center")       # no colWidths: autosize!

    table.auto_set_font_size(False)
    table.set_fontsize(10)
    table.auto_set_column_width(list(range(len(df.columns))))   # tighten cols

    # styling
    for (row, col), cell in table.get_celld().items():
        if row == 0:
            cell.set_text_props(weight='bold', color='black')
            cell.set_facecolor('#d9d9d9')
        elif col == 0:
            cell.set_text_props(weight='bold')

    # ── Resize header row only ─────────────────────────────────────────────
    # ── Resize header row only (measure, then scale) ───────────────────────
    #  How many lines does the longest header have?
    header_lines = max(len(h.split("\n")) for h in wrapped_hdr)

    # What is the row‑0 height Matplotlib chose by default?
    default_h = table.get_celld()[(0, 0)].get_height()

    # Scale that height by the line count (add 10% pad)
    new_h = default_h * header_lines * 1.10        # 10 % breathing room

    for c in range(len(df.columns)):
        table.get_celld()[(0, c)].set_height(new_h)

    # ── Save & crop ────────────────────────────────────────────────────────
    plt.savefig(filepath, bbox_inches="tight", dpi=300)
    plt.close()

    try:
        img = Image.open(filepath).convert("RGB")
        gray = ImageChops.invert(img.convert("L"))
        bbox = gray.getbbox()
        if bbox:
            img.crop(bbox).save(filepath)
    except Exception as e:
        print(f"Cropping error: {e}")


def export_interactive_plots_to_html(figures, output_html="Chemistry_comparison.html", output_folder=None):
    """
    Exports a list of Plotly figures to a single HTML file.
    A copyright note is added in the footer.
    """
    if output_folder:
        output_html = os.path.join(output_folder, output_html)
    html_parts = []
    for fig in figures:
        html_parts.append(pio.to_html(
            fig, include_plotlyjs='cdn', full_html=False))
    footer = (
        "<footer style='text-align: center; font-size: small; margin-top: 20px;'>"
        "-----Developed by Nissan Materials Engineering Team (VB)-----"
        "</footer>"
    )
    html_content = (
        "<html><head><meta charset='utf-8'><title>Chemistry Comparison</title></head>"
        "<body>\n" + "\n".join(html_parts) + "\n" + footer + "\n</body></html>"
    )
    with open(output_html, "w") as f:
        f.write(html_content)
    print(f"All interactive graphs have been exported to {output_html}")

# -------------------------
# Tkinter GUI Application for Chemistry Analysis
# -------------------------


class ChemistryAnalysisGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Chemistry Analysis Tool")
        self.geometry("600x700")  # Increased height to accommodate new fields

        # Folder selection
        folder_frame = tk.LabelFrame(
            self, text="Select Folder with Excel Files")
        folder_frame.pack(fill="x", padx=10, pady=5)
        self.folder_entry = tk.Entry(folder_frame, width=50)
        self.folder_entry.pack(side="left", padx=5,
                               pady=5, expand=True, fill="x")
        browse_button = tk.Button(
            folder_frame, text="Browse", command=self.browse_folder)
        browse_button.pack(side="left", padx=5, pady=5)

        # New Boxplot Size Input Frame
        boxplot_frame = tk.LabelFrame(
            self, text="Boxplot Size (Width x Height)")
        boxplot_frame.pack(fill="x", padx=10, pady=5)
        tk.Label(boxplot_frame, text="Width:").pack(
            side="left", padx=5, pady=5)
        self.boxplot_width_entry = tk.Entry(boxplot_frame, width=10)
        self.boxplot_width_entry.insert(0, "5")  # default width
        self.boxplot_width_entry.pack(side="left", padx=5, pady=5)
        tk.Label(boxplot_frame, text="Height:").pack(
            side="left", padx=5, pady=5)
        self.boxplot_height_entry = tk.Entry(boxplot_frame, width=10)
        self.boxplot_height_entry.insert(0, "5")  # default height
        self.boxplot_height_entry.pack(side="left", padx=5, pady=5)

        # Reference Values Input Frame
        ref_frame = tk.LabelFrame(self, text="Reference Values for Elements")
        ref_frame.pack(fill="x", padx=10, pady=5)

        self.ref_entries = {}
        elements = ['C', 'Si', 'Mn', 'P', 'S', 'Ceq']
        for elem in elements:
            frame = tk.Frame(ref_frame)
            frame.pack(fill="x", padx=5, pady=2)
            tk.Label(frame, text=f"{elem} Reference:").pack(side="left", padx=5)
            entry = tk.Entry(frame, width=10)
            entry.pack(side="left", padx=5)
            self.ref_entries[elem.lower()] = entry

        # Run Analysis Button
        # Separate Buttons for Boxplot and Stat-Line
        button_frame = tk.Frame(self)
        button_frame.pack(pady=10)

        boxplot_button = tk.Button(button_frame, text="Generate Boxplots", command=self.run_boxplot_analysis)
        boxplot_button.pack(side="left", padx=10)

        statline_button = tk.Button(button_frame, text="Generate Stat Lines", command=self.run_statline_analysis)
        statline_button.pack(side="left", padx=10)

        summary_button = tk.Button(button_frame, text="Generate Summary Table", command=self.run_summary_only_analysis)
        summary_button.pack(side="left", padx=10)

        # Status Label
        self.status_label = tk.Label(self, text="", fg="blue")
        self.status_label.pack(pady=5)

        # Progress Bar
        self.progress_var = tk.IntVar()
        self.progressbar = ttk.Progressbar(
            self, orient="horizontal", length=400, mode="determinate", variable=self.progress_var)
        self.progressbar.pack(pady=10)

        # Log Output (Scrolled Text)
        self.log_text = ScrolledText(self, wrap=tk.WORD, width=70, height=10)
        self.log_text.pack(pady=10, padx=10)
        sys.stdout = StdoutRedirector(self.log_text)
        sys.stderr = StdoutRedirector(self.log_text)

        # --- Watermark at the bottom ---
        bottom_frame = tk.Frame(self)
        bottom_frame.pack(side=tk.BOTTOM, fill=tk.X)
        watermark = tk.Label(bottom_frame, text="Created by Vinay Bhaskarla", font=(
            "Helvetica", 8), fg="gray")
        watermark.pack(pady=(0, 5))

    def browse_folder(self):
        folder_selected = filedialog.askdirectory()
        if folder_selected:
            self.folder_entry.delete(0, tk.END)
            self.folder_entry.insert(0, folder_selected)

    
    def run_boxplot_analysis(self):
        try:
            folder_path = self.folder_entry.get().strip()
            if not folder_path or not os.path.isdir(folder_path):
                messagebox.showerror("Input Error", "Please select a valid folder.")
                return

            width = float(self.boxplot_width_entry.get().strip())
            height = float(self.boxplot_height_entry.get().strip())
            boxplot_size = (width, height)

            self.status_label.config(text="Generating boxplots...", fg="green")
            self.progress_var.set(50)
            self.update_idletasks()

            dataframes = process_excel_files(folder_path)
            elements = ['c', 'si', 'mn', 'p', 's', 'ceq']

            generate_seaborn_boxplots_for_elements(
                dataframes, elements, folder_path, boxplot_size
            )

            self.progress_var.set(100)
            self.status_label.config(text="Boxplot generation complete!", fg="blue")
            messagebox.showinfo("Success", "Boxplots generated successfully!")

        except Exception as e:
            messagebox.showerror("Error", str(e))
            self.status_label.config(text="Error during boxplot generation.", fg="red")


    def run_statline_analysis(self):
        try:
            folder_path = self.folder_entry.get().strip()
            if not folder_path or not os.path.isdir(folder_path):
                messagebox.showerror("Input Error", "Please select a valid folder.")
                return

            width = float(self.boxplot_width_entry.get().strip())
            height = float(self.boxplot_height_entry.get().strip())
            boxplot_size = (width, height)

            ref_values = {}
            for elem, entry in self.ref_entries.items():
                value = entry.get().strip()
                ref_values[elem] = float(value) if value else None

            self.status_label.config(text="Generating stat-line plots...", fg="green")
            self.progress_var.set(30)
            self.update_idletasks()

            dataframes = process_excel_files(folder_path)
            elements = ['c', 'si', 'mn', 'p', 's', 'ceq']

            for elem in elements:
                generate_stat_lines_for_element(
                    dataframes=dataframes,
                    element=elem,
                    ref_value=ref_values.get(elem),
                    output_folder=folder_path,
                    plot_size=boxplot_size
                )

            self.progress_var.set(100)
            self.status_label.config(text="Stat-line plots complete!", fg="blue")
            messagebox.showinfo("Success", "Stat-line plots generated successfully!")

        except Exception as e:
            messagebox.showerror("Error", str(e))
            self.status_label.config(text="Error during stat-line generation.", fg="red")

    def run_summary_only_analysis(self):
        try:
            folder_path = self.folder_entry.get().strip()
            if not folder_path or not os.path.isdir(folder_path):
                messagebox.showerror("Input Error", "Please select a valid folder.")
                return

            self.status_label.config(text="Generating summary table...", fg="green")
            self.progress_var.set(70)
            self.update_idletasks()

            dataframes = process_excel_files(folder_path)
            summary_df = create_summary_table(dataframes)
            formatted_summary_df = format_summary_table_uniform_decimals(summary_df)
            save_summary_as_image(formatted_summary_df, "chemical_summary_table.png", output_folder=folder_path)

            self.progress_var.set(100)
            self.status_label.config(text="Summary table complete!", fg="blue")
            messagebox.showinfo("Success", "Summary table generated successfully!")

        except Exception as e:
            messagebox.showerror("Error", str(e))
            self.status_label.config(text="Error during summary table generation.", fg="red")




if __name__ == "__main__":
    app = ChemistryAnalysisGUI()
    app.mainloop()
