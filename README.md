import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from sklearn.cluster import KMeans
from pptx import Presentation
from pptx.util import Inches, Pt
from datetime import datetime
import os


INPUT_FILE = "/content/Amazon Sale Report.csv"
OUTPUT_DIR = "amazon_analysis_output"
os.makedirs(OUTPUT_DIR, exist_ok=True)


def load_and_clean_data(file_path):
    df = pd.read_csv(file_path)
    print("✅ Dataset loaded. Rows:", len(df))
    print("📋 Columns:", df.columns.tolist())


    df.columns = [c.strip().lower().replace(" ", "_") for c in df.columns]

    if 'order_id' in df.columns:
        df = df.drop_duplicates(subset=['order_id'])
    df = df.dropna(subset=['order_date']) if 'order_date' in df.columns else df


    if 'order_date' in df.columns:
        df['order_date'] = pd.to_datetime(df['order_date'], errors='coerce')
    if 'ship_date' in df.columns:
        df['ship_date'] = pd.to_datetime(df['ship_date'], errors='coerce')

    return df

df = load_and_clean_data(INPUT_FILE)


def basic_summary(df):
    print("\n📈 Basic Statistics:\n")
    print(df.describe(include='all'))

    if 'category' in df.columns:
        print("\n🛒 Top Categories:")
        print(df['category'].value_counts().head(5))

    if 'state' in df.columns:
        print("\n🌎 Top States:")
        print(df['state'].value_counts().head(5))

basic_summary(df)


def plot_sales_by_month(df):
    if 'order_date' not in df.columns or 'amount' not in df.columns:
        return
    df['month'] = df['order_date'].dt.to_period('M')
    monthly = df.groupby('month')['amount'].sum()
    plt.figure(figsize=(10,5))
    monthly.plot(kind='bar', color='skyblue')
    plt.title("Monthly Sales Trend")
    plt.xlabel("Month")
    plt.ylabel("Total Sales Amount")
    plt.tight_layout()
    plt.savefig(f"{OUTPUT_DIR}/monthly_sales.png")
    plt.show()

plot_sales_by_month(df)

def plot_category_sales(df):
    if 'category' in df.columns and 'amount' in df.columns:
        cat = df.groupby('category')['amount'].sum().sort_values(ascending=False)
        plt.figure(figsize=(8,5))
        cat.plot(kind='bar')
        plt.title("Sales by Category")
        plt.xlabel("Category")
        plt.ylabel("Total Amount")
        plt.tight_layout()
        plt.savefig(f"{OUTPUT_DIR}/category_sales.png")
        plt.show()

plot_category_sales(df)


def rfm_segmentation(df):
    if 'order_date' not in df.columns or 'amount' not in df.columns or 'customer_name' not in df.columns:
        print("⚠️ Missing columns for RFM.")
        return pd.DataFrame()

    latest_date = df['order_date'].max() + pd.Timedelta(days=1)
    rfm = df.groupby('customer_name').agg({
        'order_date': lambda x: (latest_date - x.max()).days,
        'order_id': 'count',
        'amount': 'sum'
    }).rename(columns={'order_date': 'Recency',
                       'order_id': 'Frequency',
                       'amount': 'Monetary'})


    X = rfm[['Recency','Frequency','Monetary']]
    kmeans = KMeans(n_clusters=4, random_state=42)
    rfm['Cluster'] = kmeans.fit_predict(X)
    rfm.to_csv(f"{OUTPUT_DIR}/RFM_Clusters.csv")
    print("\n✅ RFM Segmentation Completed. Saved to RFM_Clusters.csv\n")
    print(rfm.head())
    return rfm

rfm = rfm_segmentation(df)


def create_ppt_summary():
    prs = Presentation()
    slide1 = prs.slides.add_slide(prs.slide_layouts[0])
    slide1.shapes.title.text = "Amazon Sales Analysis Summary"
    slide1.placeholders[1].text = f"Generated on {datetime.now().strftime('%Y-%m-%d %H:%M')}"

    for img in ["monthly_sales.png", "category_sales.png"]:
        path = f"{OUTPUT_DIR}/{img}"
        if os.path.exists(path):
            slide = prs.slides.add_slide(prs.slide_layouts[5])
            slide.shapes.title.text = img.replace("_", " ").replace(".png", "")
            slide.shapes.add_picture(path, Inches(1), Inches(1.5), width=Inches(8))
    prs.save(f"{OUTPUT_DIR}/Amazon_Sales_Summary.pptx")
    print("📊 Saved PowerPoint summary to:", f"{OUTPUT_DIR}/Amazon_Sales_Summary.pptx")

create_ppt_summary()

print("\n🎉 Analysis Complete! Check the folder:", OUTPUT_DIR)
