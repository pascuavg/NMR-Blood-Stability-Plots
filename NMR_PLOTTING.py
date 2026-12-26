import os

import matplotlib.pyplot as plt
import pandas as pd
from pptx import Presentation
from pptx.util import Inches

script_dir = os.path.dirname(os.path.abspath(__file__))
df = pd.ExcelFile(os.path.join(script_dir, "Data.xlsx")).parse('Data')
output_pptx = os.path.join(script_dir, "Metabolite_Plots.pptx")

# A 20 x 6 in slide holds the full-range and first-8-hours plots side by side.
ppt = Presentation()
ppt.slide_width = Inches(20)
ppt.slide_height = Inches(6)

# The sheet stacks an "Average" row and a "Standard Deviation" row for each time point.
df_avg = df[df['Unnamed: 0'] == 'Average'].copy()
df_std = df[df['Unnamed: 0'] == 'Standard Deviation'].copy()
df_avg['Time'] = pd.to_numeric(df_avg['Time'], errors='coerce')
df_std['Time'] = pd.to_numeric(df_std['Time'], errors='coerce')


def plot(avg, std, metabolite, label, title, path):
    plt.figure(figsize=(10, 6))
    plt.errorbar(avg['Time'], avg[metabolite], yerr=std[metabolite], fmt='-o', capsize=5, label=label)
    plt.title(title)
    plt.xlabel("Time (hours)")
    plt.ylabel("Concentration")
    plt.legend()
    plt.grid(True)
    plt.savefig(path, format="png")
    plt.close()


for temperature in ("Ice", "RT"):
    avg = df_avg[df_avg['Temp'] == temperature]
    std = df_std[df_std['Temp'] == temperature]
    time_min, time_max = avg['Time'].min(), avg['Time'].max()
    avg_8h, std_8h = avg[avg['Time'] <= 8], std[std['Time'] <= 8]

    # The first three columns are the row label, time and temperature.
    for metabolite in avg.columns[3:]:
        full = os.path.join(script_dir, f"{metabolite}_full_range.png")
        first = os.path.join(script_dir, f"{metabolite}_limited_range.png")
        plot(avg, std, metabolite, f"{metabolite} (Full Range)",
             f"[{metabolite}] over time for {temperature}\nTime Range: {time_min} to {time_max} hours", full)
        plot(avg_8h, std_8h, metabolite, f"{metabolite} (0-8 Hours)",
             f"[{metabolite}] Concentration over time for {temperature}\nTime Range: 0 to 8 hours", first)

        slide = ppt.slides.add_slide(ppt.slide_layouts[5])
        slide.shapes.add_picture(full, Inches(0), Inches(0), width=Inches(10))
        slide.shapes.add_picture(first, Inches(10), Inches(0), width=Inches(10))

ppt.save(output_pptx)
print(f"PowerPoint file saved as {output_pptx}")
