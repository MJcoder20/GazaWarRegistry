import tkinter as tk
from tkinter import messagebox, Menu
from datetime import datetime
import openpyxl
from openpyxl import Workbook
import pandas as pd  # Import pandas here for DataFrame loading
import os  # Import os for path manipulation

# Assuming these modules exist and contain the necessary functions
# Make sure the 'processing' and 'visualization' directories are correctly structured
# The calc functions will be called from here, but they need to be implemented
# to read from the 'df' that is loaded globally in this file.
from processing.calc import (
    total_martyr_count, total_injured_count, total_martyr_injured_count,
    most_damaged_region, least_damaged_region, highest_victims_date,
    lowest_victims_date, attack_type_count, martyr_percentage_by_region
)
from visualization.visualize import (
    line_chart, damaged_regions_bar_chart, pie_chart,
    martyr_counts_bar_chart, heatmap
)

# --- UI Configuration Constants ---
BG_COLOR = "#2C3E50"  # Dark blue-gray for background
FG_COLOR = "#ECF0F1"  # Light gray for text
ACCENT_COLOR = "#3498DB"  # Bright blue for accents (buttons, highlights)
ENTRY_BG = "#34495E"  # Slightly lighter dark blue for entry fields
ENTRY_FG = "#ECF0F1"  # Light gray for entry text
BUTTON_ACTIVE_BG = "#2980B9" # Darker blue on button press
FONT_FAMILY = "Segoe UI" # Modern sans-serif font
FONT_SIZE_NORMAL = 10
FONT_SIZE_LARGE = 12
FONT_SIZE_TITLE = 14

# --- Global DataFrame Loading ---
# This DataFrame will be passed to visualization functions and used by calc functions.
# It's loaded here once at the start of the application.
# Define the path to the Excel file relative to the script's location
EXCEL_FILE_PATH = os.path.join(os.path.dirname(__file__), 'data', 'Book1.xlsx')

try:
    df = pd.read_excel(EXCEL_FILE_PATH)
    # Convert 'Date' column to datetime objects, assuming DD/MM/YYYY format
    df["Date"] = pd.to_datetime(df["Date"], dayfirst=True)
except FileNotFoundError:
    messagebox.showerror("Error", f"Excel file not found at {EXCEL_FILE_PATH}. Please ensure the file exists in the 'data' directory.")
    df = pd.DataFrame() # Create an empty DataFrame to prevent further errors
except Exception as e:
    messagebox.showerror("Error", f"Error loading Excel file: {e}")
    df = pd.DataFrame()


def validate_date():
    """Validates the date format entered by the user."""
    date = date_entry.get()
    try:
        # Attempt to parse the date in the desired format (DD/MM/YYYY)
        valid_date = datetime.strptime(date, "%d/%m/%Y")
        return valid_date
    except ValueError:
        date_entry.delete(0, tk.END)
        messagebox.showerror("Error", "Invalid date format! Please use DD/MM/YYYY.")
        return None


def submit_data():
    """Collects and saves user input data to an Excel file."""
    date = date_entry.get()
    region = region_entry.get()
    martyr_count = martyr_count_entry.get()
    injured_count = injured_count_entry.get()
    damaged_homes_count = damaged_homes_count_entry.get()
    attack_type = attack_type_entry.get()

    # Input validation
    if not all([date, region, martyr_count, injured_count, damaged_homes_count, attack_type]):
        messagebox.showwarning("Input Error", "All fields are required!")
        return

    try:
        # Load or create an Excel workbook
        # Always use the defined EXCEL_FILE_PATH for consistency
        try:
            workbook = openpyxl.load_workbook(EXCEL_FILE_PATH)
            sheet = workbook.active
        except FileNotFoundError:
            workbook = Workbook()
            sheet = workbook.active
            # Add headers if creating a new file
            sheet.append(['Date', 'Region', "Martyr Count", 'Injured Count', 'Damaged Homes Count', 'Attack Type'])

        # Pre-defined valid regions and attack types for validation
        regions = ['Shigaeya', 'Baithanoun', 'Baitlahya', 'Nusairat', 'Deir-El-Balah', 'Zawaida', 'Khanyunis',
                   'Rafah', 'Gaza-Jalaa', 'Gaza-El_Saha', 'Gaza-Tuffah', 'Gaza-Rimal', 'Gaza-El_Menaa',
                   'Gaza-Tal_El_Hawaa', 'Gaza-El_Sheikh_Redawan', 'Gaza-El_Nasser']
        valid_attack_types = ['Ground', 'Arial', 'Naval'] # Ensure 'Arial' is a string literal

        # Validate all inputs before appending
        validated_date = validate_date()
        if not validated_date: # If date validation failed, stop
            return

        if (region in regions and
            martyr_count.isdigit() and
            injured_count.isdigit() and
            damaged_homes_count.isdigit() and
            attack_type in valid_attack_types):

            sheet.append([validated_date, region, int(martyr_count), int(injured_count), int(damaged_homes_count), attack_type])
            workbook.save(EXCEL_FILE_PATH)
            messagebox.showinfo("Success", "Data saved successfully!")

            # Clear entry fields after successful submission
            date_entry.delete(0, tk.END)
            region_entry.delete(0, tk.END)
            martyr_count_entry.delete(0, tk.END)
            injured_count_entry.delete(0, tk.END)
            damaged_homes_count_entry.delete(0, tk.END)
            attack_type_entry.delete(0, tk.END)

            # IMPORTANT: Re-load the DataFrame after saving new data
            # This ensures that subsequent calls to statistics/visuals use the latest data.
            # However, for a production app, you might want a more sophisticated
            # data refresh mechanism or a "Refresh Data" button.
            global df
            try:
                df = pd.read_excel(EXCEL_FILE_PATH)
                df["Date"] = pd.to_datetime(df["Date"], dayfirst=True)
            except Exception as e:
                messagebox.showerror("Data Refresh Error", f"Failed to refresh data after submission: {e}")
                df = pd.DataFrame() # Reset df if refresh fails
        else:
            messagebox.showerror("Error", "Please check your data! Ensure region and attack type are valid, and counts are numbers.")
    except Exception as e:
        messagebox.showerror("Error", f"An error occurred during data submission: {e}")


def attacks_window():
    """Creates a new window to display attack statistics."""
    root2 = tk.Toplevel(root) # Use Toplevel for secondary windows
    root2.title("Attacks' Statistics")
    root2.geometry("500x700") # Adjusted size for better display
    root2.config(bg=BG_COLOR)

    # Title for the statistics window
    tk.Label(root2, text="Attack Statistics Summary",
             font=(FONT_FAMILY, FONT_SIZE_TITLE, "bold"),
             bg=BG_COLOR, fg=ACCENT_COLOR).grid(row=0, column=0, columnspan=2, pady=20)

    # Check if df is empty before calling calc functions that rely on it
    if df.empty:
        tk.Label(root2, text="No data available for statistics. Please add data first.",
                 font=(FONT_FAMILY, FONT_SIZE_NORMAL),
                 bg=BG_COLOR, fg=FG_COLOR, anchor="w").grid(row=1, column=0, columnspan=2, padx=15, pady=5, sticky="w")
        return # Exit if no data

    # Displaying statistics - pass df to calc functions if they need it
    # (assuming calc functions are modified to accept df, or they access a global df)
    # For now, assuming calc functions can access the global df.
    stats_data = [
        ('Total Martyr Count:', total_martyr_count()),
        ('Total Injured Count:', total_injured_count()),
        ('Total Victim Count:', total_martyr_injured_count()),
        ('Most Damaged Region:', most_damaged_region()),
        ('Least Damaged Region:', least_damaged_region()),
        ('Highest Victims Date:', highest_victims_date()),
        ('Lowest Victims Date:', lowest_victims_date()),
        ('Attack Type Count:', attack_type_count()),
    ]

    row_num = 1
    for label_text, value in stats_data:
        tk.Label(root2, text=label_text,
                 font=(FONT_FAMILY, FONT_SIZE_NORMAL, "bold"),
                 bg=BG_COLOR, fg=FG_COLOR, anchor="w").grid(row=row_num, column=0, padx=15, pady=5, sticky="w")
        tk.Label(root2, text=value,
                 font=(FONT_FAMILY, FONT_SIZE_NORMAL),
                 bg=BG_COLOR, fg=FG_COLOR, anchor="e").grid(row=row_num, column=1, padx=15, pady=5, sticky="e")
        row_num += 1

    # Martyr Percentage By Region (dynamic display)
    tk.Label(root2, text='Martyr Percentage By Region:',
             font=(FONT_FAMILY, FONT_SIZE_NORMAL, "bold"),
             bg=BG_COLOR, fg=ACCENT_COLOR).grid(row=row_num, column=0, columnspan=2, padx=5, pady=10, sticky="w")
    row_num += 1

    if not df.empty:
        regions = df['Region'].unique()
        for region in regions:
            tk.Label(root2, text=region,
                     font=(FONT_FAMILY, FONT_SIZE_NORMAL),
                     bg=BG_COLOR, fg=FG_COLOR, anchor="w").grid(row=row_num, column=0, padx=25, pady=2, sticky="w")
            # Ensure martyr_percentage_by_region handles potential division by zero or non-existent region data
            percentage = martyr_percentage_by_region(region)
            tk.Label(root2, text=f"{percentage:.2f}%", # Format as percentage
                     font=(FONT_FAMILY, FONT_SIZE_NORMAL),
                     bg=BG_COLOR, fg=FG_COLOR, anchor="e").grid(row=row_num, column=1, padx=15, pady=2, sticky="e")
            row_num += 1
    else:
        tk.Label(root2, text="No data available for region percentages.",
                 font=(FONT_FAMILY, FONT_SIZE_NORMAL),
                 bg=BG_COLOR, fg=FG_COLOR, anchor="w").grid(row=row_num, column=0, columnspan=2, padx=25, pady=5, sticky="w")


def about_usage():
    """Displays usage instructions for the application."""
    root3 = tk.Toplevel(root) # Use Toplevel for secondary windows
    root3.title("Usage Instructions")
    root3.geometry("600x400") # Adjusted size
    root3.config(bg=BG_COLOR)

    tk.Label(root3, text='Basic Usage Guidelines',
             font=(FONT_FAMILY, FONT_SIZE_TITLE, "bold"),
             bg=BG_COLOR, fg=ACCENT_COLOR, pady=15).pack() # Using pack for a simple centered title

    usage_text = (
        "1. Enter data into all the fields. All fields are mandatory for data storage.\n\n"
        "2. Make sure to enter region names in camel case (e.g., Gaza-Rimal, Zawaida, Gaza-Tal_El_Hawaa, etc.).\n\n"
        "3. Attack Type must be 'Ground', 'Arial', or 'Naval'.\n\n"
        "4. Date format must be DD/MM/YYYY (e.g., 23/07/2025).\n\n"
        "5. Recently submitted data won't appear in the statistics or visuals immediately. "
        "Please restart the application to refresh the data after adding new information."
    )
    tk.Label(root3, text=usage_text,
             font=(FONT_FAMILY, FONT_SIZE_NORMAL),
             bg=BG_COLOR, fg=FG_COLOR, justify=tk.LEFT, wraplength=550) \
        .pack(padx=20, pady=10)


# --- Main Application Window Setup ---
root = tk.Tk()
root.title("War Data Registry - Futuristic Edition")
root.geometry("600x450") # Increased default size
root.config(bg=BG_COLOR)

# --- Menu Bar ---
menubar = Menu(root, bg=BG_COLOR, fg=FG_COLOR,
               activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)
root.config(menu=menubar)

# Statistics Menu
statsMenu = Menu(menubar, tearoff=0, bg=BG_COLOR, fg=FG_COLOR,
                 activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)
menubar.add_cascade(label="Statistics", menu=statsMenu)
statsMenu.add_command(label="Attacks Data", command=attacks_window,
                      activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)

# Visualization Menu
visualizeMenu = Menu(menubar, tearoff=0, bg=BG_COLOR, fg=FG_COLOR,
                     activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)
menubar.add_cascade(label="Visualization", menu=visualizeMenu)

# Pass the 'df' DataFrame to each visualization function using a lambda
visualizeMenu.add_command(label="Martyr Count By Date", command=lambda: line_chart(df),
                          activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)
visualizeMenu.add_command(label="Most Damaged Regions", command=lambda: damaged_regions_bar_chart(df),
                          activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)
visualizeMenu.add_command(label="Attack Type Distribution", command=lambda: pie_chart(df),
                          activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)
visualizeMenu.add_command(label="Days with the highest martyr counts", command=lambda: martyr_counts_bar_chart(df),
                          activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)
visualizeMenu.add_command(label="Heatmap of Damaged Homes by Region and Attack Type", command=lambda: heatmap(df),
                          activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)

# About Menu
aboutMenu = Menu(menubar, tearoff=0, bg=BG_COLOR, fg=FG_COLOR,
                 activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)
menubar.add_cascade(label="About", menu=aboutMenu)
aboutMenu.add_command(label="Usage", command=about_usage,
                      activebackground=ACCENT_COLOR, activeforeground=BG_COLOR)

# --- Labels and Entry fields ---
# Using a frame to group input fields for better layout control
input_frame = tk.Frame(root, bg=BG_COLOR, padx=20, pady=20)
input_frame.pack(pady=20) # Pack the frame into the root window

labels_text = [
    "Date (DD/MM/YYYY):",
    "Region:",
    "Martyr Count:",
    "Injured Count:",
    "Damaged Homes Count:",
    "Attack Type:"
]

entry_widgets = []

for i, text in enumerate(labels_text):
    tk.Label(input_frame, text=text,
             font=(FONT_FAMILY, FONT_SIZE_NORMAL, "bold"),
             bg=BG_COLOR, fg=FG_COLOR, anchor="w") \
        .grid(row=i, column=0, padx=10, pady=8, sticky="w")

    entry = tk.Entry(input_frame,
                     font=(FONT_FAMILY, FONT_SIZE_NORMAL),
                     bg=ENTRY_BG, fg=ENTRY_FG, insertbackground=ACCENT_COLOR, # Cursor color
                     relief="flat", borderwidth=0, highlightbackground=ACCENT_COLOR, highlightthickness=1)
    entry.grid(row=i, column=1, padx=10, pady=8, sticky="ew")
    entry_widgets.append(entry)

# Assign entry widgets to global variables for access in submit_data
date_entry, region_entry, martyr_count_entry, injured_count_entry, damaged_homes_count_entry, attack_type_entry = entry_widgets

# --- Submit Button ---
submit_button = tk.Button(root, text="Submit Data",
                          command=submit_data,
                          font=(FONT_FAMILY, FONT_SIZE_LARGE, "bold"),
                          bg=ACCENT_COLOR, fg=BG_COLOR,
                          activebackground=BUTTON_ACTIVE_BG, activeforeground=FG_COLOR,
                          relief="flat", borderwidth=0, padx=20, pady=10, cursor="hand2")
submit_button.pack(pady=10)

# Allow the window to resize automatically
root.update_idletasks()
root.minsize(root.winfo_reqwidth(), root.winfo_reqheight())

# Run the application
root.mainloop()
