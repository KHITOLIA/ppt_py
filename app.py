import pandas as pd
import numpy as np
import seaborn as sns
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.util import Inches, Pt
import kagglehub
import os
from pptx.enum.text import PP_ALIGN
import shutil

prs = Presentation(r"BMW_1.pptx")


# import dataset
path = kagglehub.dataset_download("ahmadrazakashif/bmw-worldwide-sales-records-20102024")

csv_path = path + "/BMW sales data (2010-2024) (1).csv"
df = pd.read_csv(csv_path)

print(df.head())

# Step 2 : 
df.columns = df.columns.str.strip() # remove spaces
df.dropna(how = "all", inplace = True)

# Step 3 : Generate and save visualizations
os.makedirs("charts", exist_ok=True)

numerical_features = [col for col in df.columns if df[col].dtypes != object]

# # Slide 1 : Title
# slide_title = prs.slides.add_slide(prs.slide_layouts[0])
# slide_title.shapes.title.text = "BMW WorldWide Sales Analysis (2010–2024)"
# slide_title.placeholders[1].text = "Automated Data Analysis Report - Generated via Python"

def graph_analysis():
    # Sales Trend Analysis with several features
    plt.figure(figsize=(10, 5))
    sns.lineplot(x = 'Year', y = 'Sales_Volume', data = df, ci = None, estimator= sum, palette='magma') 
    plt.title("Total Sales per Year")
    plt.savefig(f"charts/Total Sales per Year")
    plt.close()

    plt.figure(figsize=(10, 5))
    sns.lineplot(x = 'Year', y = 'Sales_Volume',hue = 'Region', data = df, estimator = sum,palette='magma', ci = None) 
    plt.title("Region wise analysis of Sales")
    plt.savefig(f"charts/Region wise analysis of Sales")
    plt.close()

    plt.figure(figsize=(10, 5))
    sns.lineplot(x = 'Year', y = 'Sales_Volume',hue = 'Model', data = df, estimator= sum,palette='magma', ci = None) 
    plt.title("Model wise analysis of Sales")
    plt.savefig(f"charts/Model wise analysis of Sales")
    plt.close()

    plt.figure(figsize=(10, 5))
    sns.lineplot(x = 'Year', y = 'Sales_Volume',hue = 'Fuel_Type', data = df, estimator=sum,palette='magma', ci = None) 
    plt.title("Sales Trend Analysis for different Fuel_types")
    plt.savefig(f"charts/Sales Trend Analysis for different Fuel_types")
    plt.close()

    plt.figure(figsize=(10, 5))
    sns.lineplot(x = 'Year', y = 'Sales_Volume',hue = 'Transmission', data = df, estimator=sum,palette='magma', ci = None) 
    plt.title("Sales Trend Analysis for different Transmission")
    plt.savefig(f"charts/Sales Trend Analysis for different Transmission")
    plt.close()

    
graph_analysis()
charts = []
for files in os.listdir("charts/"):
    charts.insert(0, files.replace(".png", ""))
insights  = {'0' : '''1. Company is being almost consistent making profit from 2010 to 2017.
                    \n2. After 2018 it leads to showing some alternate fluctuations per year till 2024 by increasing lately.
                    \n3. Peak Sales goes in 2022 but slightly decrease in next two years.''',
            '1' : '''1. North America & Europe have highest average prices. \n2.Asia has highest unit sales → suggests luxury vs volume strategy.''',
            '2' : '''X-Series (SUVs) showing strong global demand → allocate marketing and production resources accordingly.''',
            '3' : '''Sales of hybrid/electric BMWs increasing post-2020, suggesting EV transition is key for growth.''',
            '4' : '''Automatic transmissions dominate across all regions — reduce manual inventory.'''}

for i in range(len(charts)):
    # Slides: Trend Analysis   slide0 means 1 first slide of ppt
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = f"{charts[i]}"
    slide.shapes.add_picture(f"charts/{charts[i]}.png", Inches(1), Inches(1.5), width=Inches(7.5))
    text_box = slide.shapes.add_textbox(Inches(1), Inches(6.0), Inches(8), Inches(1))
    text_frame = text_box.text_frame
    text_frame.word_wrap = True

    p = text_frame.add_paragraph()
    p.text = "Insight : \n" + insights[str(i)]
    p.font.size = Pt(15)
    p.font.bold = True
    p.alignment = PP_ALIGN.LEFT


slide = prs.slides.add_slide(prs.slide_layouts[5])
slide.shapes.title.text = f"{"Model Metrics"}"

text_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(3.5), Inches(1))
text_frame = text_box.text_frame
text_frame.word_wrap = True
p = text_frame.add_paragraph()
p.text = "R2 : 0.6357 \nMAE : "
p.font.size = Pt(15)
p.font.bold = True
p.alignment = PP_ALIGN.LEFT



prs.save("BMW_2.pptx")

shutil.rmtree("charts/")
print(f"Directory and its content removed successfully.")