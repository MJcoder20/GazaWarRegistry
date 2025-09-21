import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from tkinter import messagebox # Import messagebox for user feedback

# --- Visualization Functions ---
# These functions now accept 'df' as an argument,
# assuming it's already loaded and passed from the main application.

def line_chart(df):
    """Generates a line chart showing Martyr Count by Date."""
    if df.empty:
        # Display a message box if DataFrame is empty
        messagebox.showinfo("No Data", "No data available for line chart visualization. Please ensure data/Book1.xlsx exists and contains data.")
        print("No data available for line chart visualization.") # Keep print for console debugging
        return

    plt.figure(figsize=(10, 6))
    sns.lineplot(x="Date", y="Martyr Count", data=df, marker="o", color="#3498DB")
    plt.title("Martyrs by Date", color="#ECF0F1", fontsize=14)
    plt.xlabel("Date", color="#ECF0F1", fontsize=12)
    plt.ylabel("Martyr Count", color="#ECF0F1", fontsize=12)
    plt.xticks(rotation=45, color="#ECF0F1")
    plt.yticks(color="#ECF0F1")
    plt.grid(True, linestyle='--', alpha=0.7, color="#7F8C8D")
    plt.gca().set_facecolor("#2C3E50") # Plot area background
    plt.gcf().set_facecolor("#2C3E50") # Figure background
    plt.tight_layout()
    plt.show()


def damaged_regions_bar_chart(df):
    """Generates a bar chart showing the most damaged regions."""
    if df.empty:
        # Display a message box if DataFrame is empty
        messagebox.showinfo("No Data", "No data available for damaged regions bar chart visualization. Please ensure data/Book1.xlsx exists and contains data.")
        print("No data available for damaged regions bar chart visualization.")
        return

    region_damage = df.groupby("Region")["Damaged Homes Count"].sum().sort_values(ascending=False)

    plt.figure(figsize=(10, 6))
    sns.barplot(x=region_damage.values, y=region_damage.index, palette="viridis")
    plt.title("Most Damaged Regions", color="#ECF0F1", fontsize=14)
    plt.xlabel("Number of Damaged Homes", color="#ECF0F1", fontsize=12)
    plt.ylabel("Region", color="#ECF0F1", fontsize=12)
    plt.xticks(color="#ECF0F1")
    plt.yticks(color="#ECF0F1")
    plt.gca().set_facecolor("#2C3E50")
    plt.gcf().set_facecolor("#2C3E50")
    plt.tight_layout()
    plt.show()


def pie_chart(df):
    """Generates a pie chart showing the distribution of attack types."""
    if df.empty:
        # Display a message box if DataFrame is empty
        messagebox.showinfo("No Data", "No data available for pie chart visualization. Please ensure data/Book1.xlsx exists and contains data.")
        print("No data available for pie chart visualization.")
        return

    attack_distribution = df["Attack Type"].value_counts()

    plt.figure(figsize=(8, 8)) # Increased size for better readability
    plt.pie(attack_distribution, labels=attack_distribution.index, autopct='%1.1f%%', startangle=140,
            colors=sns.color_palette("pastel")) # Use a pastel color palette
    plt.title("Attack Type Distribution", color="#ECF0F1", fontsize=14)
    plt.gca().set_facecolor("#2C3E50")
    plt.gcf().set_facecolor("#2C3E50")
    plt.tight_layout()
    plt.show()


def martyr_counts_bar_chart(df):
    """Generates a bar chart of the top 5 days with the highest martyr counts."""
    if df.empty:
        # Display a message box if DataFrame is empty
        messagebox.showinfo("No Data", "No data available for martyr counts bar chart visualization. Please ensure data/Book1.xlsx exists and contains data.")
        print("No data available for martyr counts bar chart visualization.")
        return

    top_days = df.sort_values("Martyr Count", ascending=False).head(5)
    plt.figure(figsize=(8, 6))
    sns.barplot(x=top_days["Date"].dt.strftime('%Y/%m/%d'), y=top_days["Martyr Count"], palette="magma")
    plt.title("Top 5 Deadliest Days", color="#ECF0F1", fontsize=14)
    plt.xlabel("Date", color="#ECF0F1", fontsize=12)
    plt.ylabel("Martyr Count", color="#ECF0F1", fontsize=12)
    plt.xticks(rotation=45, color="#ECF0F1")
    plt.yticks(color="#ECF0F1")
    plt.gca().set_facecolor("#2C3E50")
    plt.gcf().set_facecolor("#2C3E50")
    plt.tight_layout()
    plt.show()


def heatmap(df):
    """Generates a heatmap of Damaged Homes by Region and Attack Type."""
    if df.empty:
        # Display a message box if DataFrame is empty
        messagebox.showinfo("No Data", "No data available for heatmap visualization. Please ensure data/Book1.xlsx exists and contains data.")
        print("No data available for heatmap visualization.")
        return

    pivot_table = df.pivot_table(
        index="Region", columns="Attack Type", values="Damaged Homes Count", aggfunc="sum", fill_value=0
    )

    plt.figure(figsize=(12, 8)) # Increased size for better visibility
    sns.heatmap(pivot_table, annot=True, fmt="d", cmap="Reds", linewidths=.5, linecolor="#ECF0F1")
    plt.title("Damaged Homes by Region and Attack Type", color="#ECF0F1", fontsize=14)
    plt.xlabel("Attack Type", color="#ECF0F1", fontsize=12)
    plt.ylabel("Region", color="#ECF0F1", fontsize=12)
    plt.xticks(color="#ECF0F1")
    plt.yticks(color="#ECF0F1", rotation=0) # Keep region labels horizontal
    plt.gca().set_facecolor("#2C3E50")
    plt.gcf().set_facecolor("#2C3E50")
    plt.tight_layout()
    plt.show()
