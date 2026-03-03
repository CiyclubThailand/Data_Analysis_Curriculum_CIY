#!/usr/bin/env python3
"""Build Data Analysis curriculum DOCX in CIY.CLUB format (Coach Teaching Guide)."""

from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE

def add_heading_custom(doc, text, level=1):
    style = 'Heading 1' if level == 1 else ('Heading 2' if level == 2 else 'Heading 3')
    p = doc.add_paragraph(text, style=style)
    p.space_after = Pt(6)
    return p

def add_para(doc, text, bold=False):
    p = doc.add_paragraph(text)
    if bold:
        for run in p.runs:
            run.bold = True
    p.space_after = Pt(6)
    return p

def add_bullet(doc, text):
    p = doc.add_paragraph(text, style='List Bullet')
    p.space_after = Pt(3)
    return p

def add_numbered(doc, text):
    p = doc.add_paragraph(text, style='List Number')
    p.space_after = Pt(3)
    return p

def build_doc():
    doc = Document()
    doc.add_paragraph()  # top spacing

    # ========== TITLE ==========
    title = doc.add_paragraph("Data Analysis Curriculum for CIY.CLUB Coder", style='Title')
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph()
    sub = doc.add_paragraph("(Coach Teaching Guide)")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in sub.runs:
        run.italic = True
    doc.add_paragraph()

    # ========== COURSE OVERVIEW ==========
    add_heading_custom(doc, "Course Overview", 1)
    add_para(doc, "This curriculum introduces students to data analysis with Python, combining "
             "data loading, cleaning, and visualization with storytelling. Pandas, NumPy, Matplotlib, "
             "and Seaborn provide an accessible yet powerful toolkit for students who already have "
             "basic Python and optionally HTML/CSS experience.")
    add_para(doc, "The course is designed to build a solid foundation in:")
    add_bullet(doc, "Reading and exploring data (CSV, Excel)")
    add_bullet(doc, "Data cleaning and transformation with Pandas")
    add_bullet(doc, "Visualization with Matplotlib and Seaborn")
    add_bullet(doc, "Descriptive statistics and grouping")
    add_bullet(doc, "Data storytelling and presentation")
    add_para(doc, "Students will progress from simple CSV exploration to a complete project: "
             "choose a topic, clean data, create charts, and present findings.")
    doc.add_paragraph()

    # ========== LEARNING OBJECTIVES ==========
    add_heading_custom(doc, "Learning Objectives", 1)
    add_para(doc, "By the end of this course, students will be able to:")
    add_heading_custom(doc, "Data Foundations", 2)
    add_bullet(doc, "Load and inspect CSV/Excel data using Pandas.")
    add_bullet(doc, "Use NumPy for array operations and basic statistics.")
    add_bullet(doc, "Clean data: handle missing values, types, and duplicates.")
    add_bullet(doc, "Filter, sort, and group data with groupby() and agg().")
    add_heading_custom(doc, "Visualization", 2)
    add_bullet(doc, "Create line, bar, and pie charts with Matplotlib and Pandas.")
    add_bullet(doc, "Use Seaborn for clear, styled visualizations.")
    add_bullet(doc, "Build simple multi-chart layouts (subplots) and choose appropriate chart types.")
    add_heading_custom(doc, "Analysis & Storytelling", 2)
    add_bullet(doc, "Merge datasets and work with time series basics.")
    add_bullet(doc, "Use pivot tables and crosstabs for summaries.")
    add_bullet(doc, "Plan and deliver a short data project with clear narrative and visuals.")
    doc.add_paragraph()

    # ========== FINAL OUTCOME ==========
    add_heading_custom(doc, "Final Outcome", 1)
    add_para(doc, "Complete and present one data analysis project: from question → data → cleaning → "
             "analysis → charts → short written summary and oral presentation, following CIY project-based style.")
    doc.add_paragraph()

    # ========== COACH NOTES ==========
    add_heading_custom(doc, "Coach Notes", 1)
    add_para(doc, "This guide is designed for CIY.CLUB coaches teaching Data Analysis classes.")
    add_para(doc, "Each session includes:")
    add_bullet(doc, "A clear topic and learning objective")
    add_bullet(doc, "Suggested tools (Jupyter/Colab, Pandas, Matplotlib, Seaborn)")
    add_bullet(doc, "Lesson description with coaching strategies")
    add_bullet(doc, "Estimated session duration")
    add_bullet(doc, "Practical activities and mini-projects")
    add_para(doc, "Coaches are encouraged to:")
    add_bullet(doc, "Adjust pace based on student level and engagement")
    add_bullet(doc, "Use small, relatable datasets (e.g. grades, sales, sports)")
    add_bullet(doc, "Reinforce concepts through repeated practice and one clear deliverable per session")
    add_bullet(doc, "Link to student interests and prior Python/HTML experience where relevant")
    doc.add_paragraph()

    # ========== ADDITIONAL CONTEXT ==========
    add_heading_custom(doc, "Additional Context", 1)
    add_para(doc, "This curriculum aligns with CIY.CLUB’s learning progression and can follow "
             "Python Rookie/Special or HTML/CSS tracks. It prepares students for:")
    add_bullet(doc, "Data storytelling and report-writing")
    add_bullet(doc, "Future topics such as Machine Learning or Dashboard (e.g. Streamlit)")
    add_bullet(doc, "Using data in real-world contexts (school projects, hobbies, curiosity-driven analysis)")
    doc.add_paragraph()

    # ========== LEARNING LEVELS (6 Levels) ==========
    add_heading_custom(doc, "Learning Levels (6 Levels)", 1)
    add_para(doc, "This curriculum is aligned with CIY.CLUB’s 6-level progression. Sessions are grouped as follows:")
    add_bullet(doc, "Level 1 – Apprentice: Sessions 1–4 (Data foundations: load CSV, NumPy, Pandas read & clean)")
    add_bullet(doc, "Level 2 – Enthusiast: Sessions 5–8 (Filter/group, Matplotlib, Pandas plot, Seaborn)")
    add_bullet(doc, "Level 3 – Professional: Sessions 9–12 (Subplots, chart choice, descriptive stats, Merge)")
    add_bullet(doc, "Level 4 – Master: Sessions 13–16 (Time series, Pivot, mini project, define project topic)")
    add_bullet(doc, "Level 5 – Boss: Sessions 17–21 (Project: load/clean → analyze → chart → storytelling → present)")
    add_bullet(doc, "Level 6 – The GOAT: Sessions 22–25 (Web data, Excel, automated report, recap & next steps)")
    doc.add_paragraph()

    # ========== DETAILED SESSION OUTLINES (25 sessions) ==========
    add_heading_custom(doc, "25-Session Detailed Outline", 1)

    # --- Level 1: Apprentice ---
    add_heading_custom(doc, "Level 1 – Apprentice: Data Foundations (Sessions 1–4)", 2)

    add_heading_custom(doc, "SESSION 1 [Apprentice] – Python for Data & Reading CSV", 3)
    add_para(doc, "Learning Description: Students review Python concepts used with data (list, dict, loop, function), "
             "meet Jupyter or Google Colab, and learn to open a CSV with open() and read it as a list of dicts to "
             "compute basic statistics (e.g. mean, row count) without Pandas yet.")
    add_para(doc, "Tools Used:")
    add_bullet(doc, "Python 3, Jupyter Notebook or Google Colab")
    add_bullet(doc, "Sample CSV (e.g. student scores, product list)")
    add_bullet(doc, "open(), csv.reader or csv.DictReader")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Warm-up (5–7 min): Coach asks: How do list and dict differ? What are loops for? Review writing a function that takes a list and returns a value (e.g. sum, len).")
    add_numbered(doc, "Introduce Jupyter/Colab (5 min): Show creating cells, running code cell-by-cell, viewing output. Explain it is used for data analysis because you run step-by-step and see results immediately.")
    add_numbered(doc, "Read CSV with open() and csv.DictReader (10–15 min): Show a sample CSV with headers. Example: import csv; with open('scores.csv','r',encoding='utf-8') as f: reader = csv.DictReader(f); rows = list(reader). Explain each row is a dict with keys = column names.")
    add_numbered(doc, "Compute simple stats from list of dict (10–15 min): Row count = len(rows). Mean of a numeric column (e.g. 'score'): sum(int(r['score']) for r in rows) / len(rows). Remind about type conversion (int/float).")
    add_numbered(doc, "In-class project: Give one CSV; student writes code to print row count and mean of one numeric column.")
    add_para(doc, "Deliverables: Notebook or script that loads CSV and prints row count and mean (or one other simple stat). Show or submit to coach.")
    add_para(doc, "Coach Notes: If students are new to Jupyter/Colab, explain file upload (Colab: left panel Upload). Use CSV with clear headers and small size (under 100–200 rows). If encoding is wrong, try encoding='utf-8' or 'utf-8-sig'.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 2 [Apprentice] – NumPy Basics", 3)
    add_para(doc, "Learning Description: Students create arrays with NumPy, use indexing and slicing, perform vectorized operations (no loop), and use basic statistics: mean, median, min, max, std.")
    add_para(doc, "Tools Used: Python 3, Jupyter/Colab, NumPy (import numpy as np)")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Introduce NumPy (3–5 min): Arrays are collections of numbers that can be computed in bulk, quickly.")
    add_numbered(doc, "Create array: np.array([1,2,3,4,5]), from a list.")
    add_numbered(doc, "Index and slice: arr[0], arr[-1], arr[1:4].")
    add_numbered(doc, "Vectorized operations: arr * 2, arr + 10, arr[arr > 3].")
    add_numbered(doc, "Statistics: np.mean(arr), np.median(arr), np.min(arr), np.max(arr), np.std(arr).")
    add_numbered(doc, "Project: Given a numeric series (e.g. temperatures for 7 days), create array and compute and print mean, median, min, max.")
    add_para(doc, "Deliverables: Code that creates an array from data and displays at least 3 statistics.")
    add_para(doc, "Coach Notes: Emphasize that no for loop is needed for adding/subtracting whole arrays. If time: show np.arange(0, 10, 2).")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 3 [Apprentice] – Pandas: Read and Explore Data", 3)
    add_para(doc, "Learning Description: Students create a DataFrame from list/dict and from CSV; use head(), tail(), info(), describe(), shape; and select columns/rows with [] and .loc.")
    add_para(doc, "Tools Used: Python 3, Jupyter/Colab, Pandas (import pandas as pd)")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Introduce DataFrame: A table with rows and columns and an index.")
    add_numbered(doc, "Create from dict: pd.DataFrame({'name': ['A','B'], 'score': [80, 90]}).")
    add_numbered(doc, "Read CSV: df = pd.read_csv('file.csv').")
    add_numbered(doc, "Explore: df.head(), df.tail(3), df.info(), df.describe(), df.shape.")
    add_numbered(doc, "Select columns: df['name'], df[['name','score']].")
    add_numbered(doc, "Select rows: df.loc[0], df.loc[0:2].")
    add_numbered(doc, "Project: Open a small dataset (e.g. fruits/sales); use the above to answer: how many rows? What is the mean of column X?")
    add_para(doc, "Deliverables: Notebook that loads data and shows head, describe, and 2–3 answers to questions about the data.")
    add_para(doc, "Coach Notes: Compare DataFrame to an Excel table. Remind about file path: in Colab, upload file or mount drive.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 4 [Apprentice] – Pandas: Data Cleaning", 3)
    add_para(doc, "Learning Description: Students find missing values (isna(), sum()), handle with dropna() or fillna(), change types with astype and to_datetime, remove duplicates, and create new columns from existing ones.")
    add_para(doc, "Tools Used: isna(), dropna(), fillna(), astype(), to_datetime(), duplicated(), drop_duplicates()")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Detect missing: df.isna().sum(), df.isna().any().")
    add_numbered(doc, "Drop rows with missing: df.dropna() or dropna(subset=['col']).")
    add_numbered(doc, "Fill: df.fillna(0), df.fillna(df['col'].mean()).")
    add_numbered(doc, "Change type: df['col'] = df['col'].astype(int); pd.to_datetime(df['date_col']).")
    add_numbered(doc, "Remove duplicates: df.drop_duplicates().")
    add_numbered(doc, "New column: df['new'] = df['a'] + df['b'] or df['col'].str.upper().")
    add_numbered(doc, "Project: Clean one dataset (handle missing, types, duplicates) and save with df.to_csv('cleaned.csv', index=False).")
    add_para(doc, "Deliverables: Cleaned CSV file and the code used to clean it.")
    add_para(doc, "Coach Notes: Use a dataset with some missing values and mixed types. Explain index=False so the index is not written as a column.")
    doc.add_paragraph()

    # --- Level 2: Enthusiast ---
    add_heading_custom(doc, "Level 2 – Enthusiast: Visualization (Sessions 5–8)", 2)

    add_heading_custom(doc, "SESSION 5 [Enthusiast] – Pandas: Filter and Group", 3)
    add_para(doc, "Learning Description: Students filter rows with boolean indexing (df[df['score'] > 80]), sort with sort_values, and use groupby() and agg() to summarize by group (e.g. sales per month, count per category).")
    add_para(doc, "Tools Used: Boolean indexing, sort_values(), groupby(), agg()")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Filter: df[df['score'] >= 50], df[(df['a'] > 0) & (df['b'] < 100)].")
    add_numbered(doc, "Sort: df.sort_values('score'), df.sort_values('score', ascending=False).")
    add_numbered(doc, "Group: df.groupby('category')['amount'].sum(); df.groupby('month').agg({'amount': 'sum', 'count': 'count'}).")
    add_numbered(doc, "Project: Summarize by group (e.g. sales per month, students per class); show as table or print.")
    add_para(doc, "Deliverables: Code that filters and uses groupby, and at least one group summary result.")
    add_para(doc, "Coach Notes: Start with groupby on one column and one aggregate before multiple. Tie to student interests (games, sports, grades).")
    doc.add_paragraph()

    # --- Block 2 ---
    add_heading_custom(doc, "Block 2 – Visualization (Sessions 6–10)", 2)

    add_heading_custom(doc, "SESSION 6 [Enthusiast] – Matplotlib Basics", 3)
    add_para(doc, "Learning Description: Students create line and bar charts with Matplotlib; set x/y labels, title, legend, and colors.")
    add_para(doc, "Tools Used: matplotlib.pyplot (plt.plot, plt.bar, plt.xlabel, plt.ylabel, plt.title, plt.legend, plt.show())")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "import matplotlib.pyplot as plt.")
    add_numbered(doc, "Line: plt.plot(x_list, y_list); plt.plot(x, y, label='Name', color='blue').")
    add_numbered(doc, "Bar: plt.bar(categories, values).")
    add_numbered(doc, "Labels: plt.xlabel('Day'), plt.ylabel('Temperature'), plt.title('Weekly Temperature').")
    add_numbered(doc, "Legend: plt.legend(); display: plt.show().")
    add_numbered(doc, "Project: From time-based data (e.g. 7-day temperatures), create a line chart with clear title and axis labels.")
    add_para(doc, "Deliverables: One line chart with title and x/y labels.")
    add_para(doc, "Coach Notes: In Jupyter use %matplotlib inline if needed. Emphasize readability (font size, labels).")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 7 [Enthusiast] – Charts from Pandas", 3)
    add_para(doc, "Learning Description: Students use DataFrame .plot() to create line, bar, and pie charts without writing every plt step.")
    add_para(doc, "Tools Used: DataFrame.plot(kind='line'|'bar'|'pie')")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "df.plot() or df.plot(kind='line') for multiple columns.")
    add_numbered(doc, "df['col'].plot(kind='bar').")
    add_numbered(doc, "df['col'].value_counts().plot(kind='pie', autopct='%1.0f%%').")
    add_numbered(doc, "Project: From same dataset, create 2–3 chart types (e.g. line + bar, or bar + pie).")
    add_para(doc, "Deliverables: At least 2 Pandas charts with titles.")
    add_para(doc, "Coach Notes: .plot() uses matplotlib underneath but with shorter code. Pie works well for proportion by category.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 8 [Enthusiast] – Seaborn: Clear, Styled Charts", 3)
    add_para(doc, "Learning Description: Students meet Seaborn, set style (set_style), and use barplot, lineplot, countplot to compare groups.")
    add_para(doc, "Tools Used: seaborn (sns.barplot, sns.lineplot, sns.countplot), sns.set_style()")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "import seaborn as sns; sns.set_style('whitegrid').")
    add_numbered(doc, "sns.barplot(data=df, x='category', y='value').")
    add_numbered(doc, "sns.lineplot(data=df, x='date', y='value', hue='group').")
    add_numbered(doc, "sns.countplot(data=df, x='category').")
    add_numbered(doc, "Project: Compare groups with a bar or line chart (e.g. average score by class, sales by product).")
    add_para(doc, "Deliverables: At least one Seaborn chart that clearly compares groups.")
    add_para(doc, "Coach Notes: Explain hue for grouping by color. Use data with a clear category column.")
    doc.add_paragraph()

    # --- Level 3: Professional ---
    add_heading_custom(doc, "Level 3 – Professional: Analysis & Summaries (Sessions 9–12)", 2)

    add_heading_custom(doc, "SESSION 9 [Professional] – Multiple Charts on One Page (Subplots)", 3)
    add_para(doc, "Learning Description: Students use subplots to place several charts on one page (e.g. 2x2).")
    add_para(doc, "Tools Used: plt.subplots(nrows, ncols); fig, axes = plt.subplots(2, 2)")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "fig, axes = plt.subplots(2, 2, figsize=(10, 8)).")
    add_numbered(doc, "Draw in each cell: axes[0,0].bar(...), axes[0,1].plot(...).")
    add_numbered(doc, "Set title per subplot: axes[i,j].set_title('...').")
    add_numbered(doc, "plt.tight_layout(); plt.show().")
    add_numbered(doc, "Project: Build a 2x2 dashboard from one dataset (e.g. one summary number, one line, one bar, one pie).")
    add_para(doc, "Deliverables: One page with 4 charts and a title for each.")
    add_para(doc, "Coach Notes: Start with 2x1 then 2x2 if time. Keep each chart readable.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 10 [Professional] – Choosing the Right Chart", 3)
    add_para(doc, "Learning Description: Students learn when to use bar / line / pie / scatter / histogram and design appropriate charts for data type.")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Rules: compare categories → bar; trend over time → line; proportion of whole (100%) → pie; relationship between two variables → scatter; distribution → histogram.")
    add_numbered(doc, "Give 3 sample data types; students choose chart type and give a one-sentence reason.")
    add_numbered(doc, "Project: Pick 3 data types (from dataset or hypothetical), design and build the right chart for each, and write one line explaining the choice.")
    add_para(doc, "Deliverables: 3 charts matched to data type plus short explanation.")
    add_para(doc, "Coach Notes: Avoid pie with too many slices (e.g. > 5–6). Link to Block 4: project charts must answer the question.")
    doc.add_paragraph()

    # --- Block 3 ---
    add_heading_custom(doc, "Block 3 – Analysis & Summaries (Sessions 11–15)", 2)

    add_heading_custom(doc, "SESSION 11 [Professional] – Descriptive Statistics in Pandas", 3)
    add_para(doc, "Learning Description: Students use mean(), median(), mode(), std(), quantile() and describe() to produce a one-page descriptive report from one dataset.")
    add_para(doc, "Tools Used: df['col'].mean(), .median(), .mode(), .std(), .quantile([0.25,0.5,0.75]), df.describe()")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Review: mean (average), median (middle), mode (most frequent), std (spread).")
    add_numbered(doc, "Compute each and combine into a table or text.")
    add_numbered(doc, "Use describe() for overview.")
    add_numbered(doc, "Project: Produce a one-page descriptive report (text or table) from one dataset.")
    add_para(doc, "Deliverables: Descriptive report covering at least 3 statistics.")
    add_para(doc, "Coach Notes: Median is more robust than mean when there are outliers. Use only numeric columns.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 12 [Professional] – Merging and Joining Data", 3)
    add_para(doc, "Learning Description: Students use concat to stack DataFrames by rows or columns, and merge with inner/left to join two tables on a key (like database join).")
    add_para(doc, "Tools Used: pd.concat([df1, df2], axis=0 or 1), pd.merge(df1, df2, on='key', how='inner'|'left')")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Concat rows: same structure, different time periods.")
    add_numbered(doc, "Concat columns: watch index alignment.")
    add_numbered(doc, "Merge: inner (only matching rows), left (keep all from left, fill from right). Example: names table + scores table on student_id.")
    add_numbered(doc, "Project: Merge two files (e.g. names + scores), then analyze (e.g. average score by group).")
    add_para(doc, "Deliverables: Code that performs merge and a short analysis on the merged data.")
    add_para(doc, "Coach Notes: Use familiar data (names + scores). Ensure key column has no unwanted duplicates where one-to-many.")
    doc.add_paragraph()

    # --- Level 4: Master ---
    add_heading_custom(doc, "Level 4 – Master: Advanced Analysis & Project Start (Sessions 13–16)", 2)

    add_heading_custom(doc, "SESSION 13 [Master] – Time Series Basics", 3)
    add_para(doc, "Learning Description: Students set the index to a date column (DatetimeIndex), use resample to aggregate daily to weekly or monthly, and plot a trend.")
    add_para(doc, "Tools Used: pd.to_datetime(), set_index('date'), df.resample('W').mean(), df.resample('M').sum()")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Convert date: df['date'] = pd.to_datetime(df['date']).")
    add_numbered(doc, "Set index: df = df.set_index('date').")
    add_numbered(doc, "Resample: df.resample('W').mean(), df.resample('M').sum().")
    add_numbered(doc, "Plot trend: line plot of index vs value.")
    add_numbered(doc, "Project: From daily data (or sample), produce a weekly or monthly trend chart.")
    add_para(doc, "Deliverables: At least one trend chart from resampled data.")
    add_para(doc, "Coach Notes: Use data with a real date column (or create sample). Resample requires datetime index.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 14 [Master] – Pivot and Crosstab", 3)
    add_para(doc, "Learning Description: Students use pivot_table and crosstab to build summary tables (rows = one group, columns = another, values = aggregate).")
    add_para(doc, "Tools Used: df.pivot_table(values='val', index='row_group', columns='col_group', aggfunc='sum'), pd.crosstab()")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "pivot_table: index, columns, values, aggfunc.")
    add_numbered(doc, "Example: rows = month, columns = region, values = total sales.")
    add_numbered(doc, "crosstab: frequency count between two columns (e.g. product category × channel).")
    add_numbered(doc, "Project: Create at least one pivot table that answers a clear question.")
    add_para(doc, "Deliverables: One pivot or crosstab table plus the question it answers.")
    add_para(doc, "Coach Notes: Start with one aggfunc (sum or mean). Use familiar data (sales, category, branch).")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 15 [Master] – Block 3 Recap & Mini Project", 3)
    add_para(doc, "Learning Description: Students review merge, groupby, pivot and complete one small pipeline: load → clean → summarize → at least one chart.")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Short review: when to merge? groupby vs pivot?")
    add_numbered(doc, "Define mini project: one dataset, 3–5 steps (load → clean → summarize → chart).")
    add_numbered(doc, "Work in class; coach circulates and helps.")
    add_numbered(doc, "Wrap-up: each student shows result or submits code.")
    add_para(doc, "Deliverables: Notebook or script that runs the full pipeline with at least one chart.")
    add_para(doc, "Coach Notes: Use data with both numeric and category columns. Emphasize that Block 4 is the same idea but longer and with a clear question.")
    doc.add_paragraph()

    # --- Block 4 ---
    add_heading_custom(doc, "Block 4 – Project & Data Storytelling (Sessions 16–21)", 2)

    add_heading_custom(doc, "SESSION 16 [Master] – Define Project Topic", 3)
    add_para(doc, "Learning Description: Students choose a topic (sports, grades, sales, society, etc.), find a dataset (Kaggle, data.go.th, or coach-provided), and define 3–5 questions to answer with the data.")
    add_para(doc, "Tools Used: Kaggle Datasets, data.go.th, or other open data sources")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Introduce sources: Kaggle, data.go.th, other open data.")
    add_numbered(doc, "Choosing data: not too large, clear columns, matches interest.")
    add_numbered(doc, "Define questions: must be answerable from the data (e.g. 'Which month had highest sales?' 'How does average score differ by group?').")
    add_numbered(doc, "Record: topic, dataset link/name, 3–5 questions. Coach reviews and gives feedback.")
    add_para(doc, "Deliverables: Short document or slide: project title, data source, 3–5 questions.")
    add_para(doc, "Coach Notes: Help filter datasets that are not overly complex (e.g. under 10k rows at first). Good questions are specific and answerable with stats and charts.")
    doc.add_paragraph()

    # --- Level 5: Boss ---
    add_heading_custom(doc, "Level 5 – Boss: Project & Data Storytelling (Sessions 17–21)", 2)

    add_heading_custom(doc, "SESSIONS 17–18 [Boss] – Project: Load and Clean", 3)
    add_para(doc, "Learning Description: Students load data into Pandas, check dtypes and missing values, clean (fill/drop missing, fix types, remove duplicates, create needed columns), and save a cleaned dataset.")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Load: df = pd.read_csv(...) or read_excel.")
    add_numbered(doc, "Inspect: df.info(), df.isna().sum(), df.head(10).")
    add_numbered(doc, "Decide: which columns to keep, which rows to drop or fill.")
    add_numbered(doc, "Apply cleaning steps.")
    add_numbered(doc, "Save: df.to_csv('project_cleaned.csv', index=False). Optionally document steps in comments or markdown.")
    add_para(doc, "Deliverables: Cleaned data file and code/notebook showing the steps.")
    add_para(doc, "Coach Notes: Split Sessions 17–18: Session 17 load + inspect + plan; Session 18 clean + save. Emphasize reasoned decisions (not arbitrary drop/fill).")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 19 [Boss] – Project: Analyze and Chart", 3)
    add_para(doc, "Learning Description: Students compute statistics that address the questions, create 3–5 main charts that answer them, and choose chart types appropriately.")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Go through each question: what table or chart is needed?")
    add_numbered(doc, "Compute statistics (mean, sum, count, etc.) as needed.")
    add_numbered(doc, "Create 3–5 charts; each should answer at least one question.")
    add_numbered(doc, "Add clear titles and labels. Coach reviews and suggests improvements.")
    add_para(doc, "Deliverables: Notebook or script with 3–5 charts and supporting tables/numbers.")
    add_para(doc, "Coach Notes: Quality over quantity: charts that clearly answer the question. Check that axes and titles are not misleading.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 20 [Boss] – Data Storytelling", 3)
    add_para(doc, "Learning Description: Students learn story structure: setup (context/questions) → key findings (numbers and charts) → conclusion; and write a short summary paragraph plus a list of which chart answers which question.")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Explain structure: setup → key findings → conclusion.")
    add_numbered(doc, "Show example one-paragraph summary from a sample project.")
    add_numbered(doc, "Students write their own paragraph and list charts with the question each answers. Coach gives feedback.")
    add_para(doc, "Deliverables: One summary paragraph + list of charts and the question each answers.")
    add_para(doc, "Coach Notes: Keep language clear and concise. This will be used in Session 21 presentation.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 21 [Boss] – Present Project & Block 4 Recap", 3)
    add_para(doc, "Learning Description: Students present analysis and charts (about half the session), explaining questions, approach, and results. Coach recaps Block 4 and gives feedback.")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Set presentation order.")
    add_numbered(doc, "Each student presents ~3–5 min: questions → data → results (numbers + charts) → conclusion. Coach and peers may ask or compliment.")
    add_numbered(doc, "Recap Block 4: emphasis on asking questions, cleaning, choosing charts, and storytelling.")
    add_numbered(doc, "Preview Block 5 (Sessions 22–25).")
    add_para(doc, "Deliverables: Verbal presentation (and optional submission of full project file).")
    add_para(doc, "Coach Notes: Keep atmosphere supportive. Note strengths and one improvement per student if time allows.")
    doc.add_paragraph()

    # --- Block 5 ---
    add_heading_custom(doc, "Block 5 – Extended Skills (Sessions 22–25)", 2)

    # --- Level 6: The GOAT ---
    add_heading_custom(doc, "Level 6 – The GOAT: Extended Skills (Sessions 22–25)", 2)

    add_heading_custom(doc, "SESSION 22 [The GOAT] – Reading Data from the Web (Intro)", 3)
    add_para(doc, "Learning Description: Students see how to read data from the web (e.g. CSV from URL with pandas, or brief intro to requests) and run a quick analysis.")
    add_para(doc, "Tools Used: pd.read_csv(url), or requests for simple cases; optional CSV export from web.")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Explain that many sites offer CSV download links.")
    add_numbered(doc, "Load from URL: df = pd.read_csv('https://...').")
    add_numbered(doc, "Optional: introduce requests.get() for HTML if coach has an example.")
    add_numbered(doc, "Project: Load one dataset from a URL and do describe or one chart.")
    add_para(doc, "Deliverables: Code that loads from URL and a quick analysis result.")
    add_para(doc, "Coach Notes: Focus on exposure; keep light. Choose stable URLs that do not require login.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 23 [The GOAT] – Excel and Python", 3)
    add_para(doc, "Learning Description: Students read and write Excel files with pandas (read_excel, to_excel), and either export CSV to Excel or read Excel and create a chart.")
    add_para(doc, "Tools Used: pd.read_excel(), df.to_excel(); may need openpyxl or xlsxwriter")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Read: df = pd.read_excel('file.xlsx', sheet_name=0).")
    add_numbered(doc, "Write: df.to_excel('output.xlsx', index=False). Multiple sheets: use ExcelWriter.")
    add_numbered(doc, "Project: Export CSV to Excel, or read Excel and make one chart.")
    add_para(doc, "Deliverables: An Excel file created or modified from Python, and/or a chart from Excel data.")
    add_para(doc, "Coach Notes: Install openpyxl for .xlsx. Use small files to avoid slow runs.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 24 [The GOAT] – Automated Report (Intro)", 3)
    add_para(doc, "Learning Description: Students write a script that loads data → computes → creates charts → saves as images (or PDF if tools available) so one run produces a report.")
    add_para(doc, "Tools Used: A single Python script; plt.savefig('chart.png'); optional PDF export")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Structure: load → clean/summarize → create several charts → savefig each.")
    add_numbered(doc, "plt.savefig('fig1.png', dpi=150, bbox_inches='tight').")
    add_numbered(doc, "Run script once and check output folder.")
    add_numbered(doc, "Optional: combine images into PDF.")
    add_numbered(doc, "Project: One script run produces at least 2 chart images (or PDF).")
    add_para(doc, "Deliverables: Script that produces at least 2 image files (or PDF).")
    add_para(doc, "Coach Notes: Emphasize that 'run once, get result' is useful when data updates. PDF optional if no library available.")
    doc.add_paragraph()

    add_heading_custom(doc, "SESSION 25 [The GOAT] – Course Wrap: Complete Project · Present to Coach · Case Analysis · Guidance", 3)
    add_para(doc, "Learning Description: The final session focuses on closing the loop and conversation with the coach. If the project is not yet complete, use the session to help the student finish it. Then the student presents their work to the coach, and together they analyze the case (discuss the data, approach, and results). The coach provides study or career guidance and suggests next steps (e.g. ML, Dashboard, personal projects, other CIY courses).")
    add_para(doc, "Tools Used: The student’s project/notebook; one-on-one conversation with the coach.")
    add_para(doc, "Teaching Method (Step-by-Step):")
    add_numbered(doc, "Check project status: If not finished, use the session to complete it (add charts, summary text, or fix code).")
    add_numbered(doc, "Present to coach: Student presents their analysis and charts to the coach (like a rehearsal or formal hand-in).")
    add_numbered(doc, "Case analysis: Coach and student discuss the case — Were the questions appropriate? Was the data sufficient? Do the analysis and charts match the questions? What could be improved?")
    add_numbered(doc, "Guidance: Coach gives study or career guidance based on interest and level (e.g. Machine Learning, Streamlit dashboard, personal projects, other CIY courses or resources).")
    add_numbered(doc, "Closing: Brief recap of what the course covered; end on a positive note.")
    add_para(doc, "Deliverables: Completed project (or clear status of what was done); presentation to coach and case discussion; optional short reflection or coach summary of guidance.")
    add_para(doc, "Coach Notes: If project is incomplete, focus on helping the student 'close the loop' without blame. Presentation to coach can be 5–10 min. Case analysis is a conversation, not a test — help the student see strengths and areas to grow. Tie guidance to the student’s interests and current level; provide links or next course names if available.")
    doc.add_paragraph()

    # ========== EVALUATION CRITERIA (summary table style) ==========
    add_heading_custom(doc, "Evaluation Criteria (Project & Sessions)", 1)
    add_para(doc, "Coaches can use these categories when assessing deliverables and project presentation:")
    table = doc.add_table(rows=6, cols=2)
    table.style = 'Table Grid'
    hdr = table.rows[0].cells
    hdr[0].text = "Category"
    hdr[1].text = "Description"
    for c in hdr:
        c.paragraphs[0].runs[0].bold = True
    table.rows[1].cells[0].text = "Data handling"
    table.rows[1].cells[1].text = "Correct load, clean, and merge; appropriate use of types and missing values"
    table.rows[2].cells[0].text = "Analysis"
    table.rows[2].cells[1].text = "Relevant statistics and groupings; correct use of groupby, pivot, merge"
    table.rows[3].cells[0].text = "Visualization"
    table.rows[3].cells[1].text = "Charts match data type; clear labels, title; readable and honest representation"
    table.rows[4].cells[0].text = "Storytelling"
    table.rows[4].cells[1].text = "Clear question, logical flow, and short written/oral summary"
    table.rows[5].cells[0].text = "Completeness & effort"
    table.rows[5].cells[1].text = "Deliverables submitted on time; code and steps documented where required"
    doc.add_paragraph()

    # ========== NOTES FOR COACHES ==========
    add_heading_custom(doc, "Notes for Coaches", 1)
    add_bullet(doc, "Use small datasets (e.g. under a few thousand rows) in early sessions.")
    add_bullet(doc, "Connect topics to student interests: sports, games, grades, or reports they have seen.")
    add_bullet(doc, "Report #2 (Special) mentioned 'applied Python for data visualisation', numpy, pandas – use this as a bridge from Special to this curriculum.")
    add_bullet(doc, "If time allows, add short exercises (one chart or one summary table) within a session.")
    doc.add_paragraph()

    return doc

if __name__ == "__main__":
    doc = build_doc()
    out_path = "/Users/ciy_th/Desktop/cur/Data_Analysis_Curriculum_CIY.docx"
    doc.save(out_path)
    print("Saved:", out_path)
