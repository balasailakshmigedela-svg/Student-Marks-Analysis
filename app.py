
import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# ==================================================
# COLORS

# ==================================================

BG = "#F4F2FA"
WHITE = "#FFFFFF"
NAVY = "#172554"
NAVY2 = "#263B70"
PURPLE = "#6545A4"
LIGHT_PURPLE = "#E9DFFF"
TEAL = "#176B68"
GREEN = "#32966C"
RED = "#D66B78"
TEXT = "#45546A"
GREY = "#7A8499"
BORDER = "#E5E0EF"

SUBJECTS = [
    "Telugu", "English", "Mathematics",
    "Science", "Social"
]

SUBJECT_COLORS = [
    "#A7D8F0",
    "#B7E4C7",
    "#FFD6BA",
    "#D7C5F5",
    "#F7C8D0"
]

GRADE_ORDER = ["A+", "A", "B", "C", "D", "E", "F"]

GRADE_COLORS = [
    "#A8DDB5",
    "#B7E4C7",
    "#A7D8F0",
    "#D7C5F5",
    "#FFD6BA",
    "#F7C8D0",
    "#E5D5C5"
]

# ==================================================
# LOAD EXCEL DATA
# ==================================================

FILE_PATH = (
    Path(__file__).parent
    / "data"
    / "40_student_marks_list.xlsx"
)

try:
    df = pd.read_excel(FILE_PATH)

    required = ["Roll No", "Student Name"] + SUBJECTS

    for col in required:
        if col not in df.columns:
            raise ValueError(f"Missing Excel column: {col}")

    for subject in SUBJECTS:
        df[subject] = pd.to_numeric(
            df[subject], errors="coerce"
        ).fillna(0)

    df["Total"] = df[SUBJECTS].sum(axis=1)
    df["Percentage"] = df["Total"] / len(SUBJECTS)

    def calculate_grade(value):
        if value >= 90:
            return "A+"
        elif value >= 80:
            return "A"
        elif value >= 70:
            return "B"
        elif value >= 60:
            return "C"
        elif value >= 50:
            return "D"
        elif value >= 35:
            return "E"
        return "F"

    df["Grade"] = df["Percentage"].apply(calculate_grade)

    df["Result"] = df[SUBJECTS].apply(
        lambda row: (
            "Pass" if all(row >= 35) else "Fail"
        ),
        axis=1
    )

except Exception as e:
    temp = tk.Tk()
    temp.withdraw()
    messagebox.showerror(
        "Excel Error",
        f"Unable to load Excel file:\n\n{e}"
    )
    temp.destroy()
    raise SystemExit


# ==================================================
# MAIN WINDOW
# ==================================================

root = tk.Tk()
root.title("Student Performance Analytics")
root.geometry("1300x850")
root.minsize(1050, 700)
root.configure(bg=BG)

style = ttk.Style()
style.theme_use("clam")

style.configure(
    "Treeview",
    background=WHITE,
    foreground=TEXT,
    fieldbackground=WHITE,
    rowheight=32,
    font=("Arial", 10)
)

style.configure(
    "Treeview.Heading",
    background=LIGHT_PURPLE,
    foreground=NAVY,
    font=("Arial", 10, "bold"),
    padding=8
)

style.map(
    "Treeview",
    background=[("selected", LIGHT_PURPLE)],
    foreground=[("selected", PURPLE)]
)

current_page = None


# ==================================================
# COMMON FUNCTIONS
# ==================================================

def clear_page():
    global current_page

    if current_page:
        current_page.destroy()

    current_page = tk.Frame(root, bg=BG)
    current_page.pack(fill="both", expand=True)

    return current_page


def page_title(parent, title, subtitle=None):
    header = tk.Frame(parent, bg=BG)
    header.pack(fill="x", padx=25, pady=(20, 12))

    tk.Label(
        header,
        text=title,
        font=("Arial", 23, "bold"),
        bg=BG,
        fg=NAVY
    ).pack(anchor="w")

    if subtitle:
        tk.Label(
            header,
            text=subtitle,
            font=("Arial", 10),
            bg=BG,
            fg=GREY
        ).pack(anchor="w", pady=3)


def make_button(parent, text, command, color=TEAL):
    return tk.Button(
        parent,
        text=text,
        command=command,
        bg=color,
        fg=WHITE,
        activebackground=NAVY2,
        activeforeground=WHITE,
        font=("Arial", 10, "bold"),
        relief="flat",
        bd=0,
        padx=18,
        pady=10,
        cursor="hand2"
    )


def make_card(parent, title, value, color, icon):
    card = tk.Frame(
        parent,
        bg=WHITE,
        highlightbackground=BORDER,
        highlightthickness=1
    )

    card.pack(
        side="left",
        fill="both",
        expand=True,
        padx=7,
        pady=7
    )

    tk.Label(
        card,
        text=icon,
        bg=WHITE,
        fg=color,
        font=("Arial", 20, "bold")
    ).pack(anchor="w", padx=15, pady=(12, 2))

    tk.Label(
        card,
        text=value,
        bg=WHITE,
        fg=NAVY,
        font=("Arial", 23, "bold")
    ).pack(anchor="w", padx=15)

    tk.Label(
        card,
        text=title,
        bg=WHITE,
        fg=GREY,
        font=("Arial", 10, "bold")
    ).pack(anchor="w", padx=15, pady=(2, 14))


def chart_style(ax):
    ax.set_facecolor(WHITE)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(BORDER)
    ax.spines["bottom"].set_color(BORDER)
    ax.grid(axis="y", alpha=0.18)
    ax.set_axisbelow(True)
    ax.tick_params(colors=TEXT)


def add_chart(parent, fig):
    canvas = FigureCanvasTkAgg(fig, master=parent)
    canvas.draw()
    canvas.get_tk_widget().pack(
        fill="both",
        expand=True,
        padx=5,
        pady=5
    )
    return canvas


def chart_panel(parent, title):
    panel = tk.Frame(
        parent,
        bg=WHITE,
        highlightbackground=BORDER,
        highlightthickness=1
    )

    tk.Label(
        panel,
        text=title,
        font=("Arial", 12, "bold"),
        bg=WHITE,
        fg=NAVY
    ).pack(anchor="w", padx=12, pady=(10, 0))

    return panel


# ==================================================
# DASHBOARD
# ==================================================

def show_dashboard():

    page = clear_page()

    # Dashboard header

    header = tk.Frame(
        page,
        bg=NAVY,
        height=115
    )
    header.pack(fill="x", padx=18, pady=(18, 12))
    header.pack_propagate(False)

    header_left = tk.Frame(header, bg=NAVY)
    header_left.pack(side="left", padx=25, pady=20)

    tk.Label(
        header_left,
        text="STUDENT ANALYTICS",
        font=("Arial", 23, "bold"),
        bg=NAVY,
        fg=WHITE
    ).pack(anchor="w")

    tk.Label(
        header_left,
        text="Academic Performance Overview",
        font=("Arial", 11),
        bg=NAVY,
        fg="#C7D2FE"
    ).pack(anchor="w", pady=4)

    tk.Label(
        header,
        text="2026",
        font=("Arial", 20, "bold"),
        bg=NAVY,
        fg="#C4B5FD"
    ).pack(side="right", padx=30)

    # Summary calculations

    total_students = len(df)
    average = df["Percentage"].mean()
    passed = (df["Result"] == "Pass").sum()
    failed = (df["Result"] == "Fail").sum()

    # Summary cards

    cards = tk.Frame(page, bg=BG)
    cards.pack(fill="x", padx=15)

    make_card(
        cards, "TOTAL STUDENTS",
        str(total_students), PURPLE, "♟"
    )

    make_card(
        cards, "CLASS AVERAGE",
        f"{average:.1f}%", TEAL, "↗"
    )

    make_card(
        cards, "PASSED STUDENTS",
        str(passed), GREEN, "✓"
    )

    make_card(
        cards, "FAILED STUDENTS",
        str(failed), RED, "!"
    )

    # Chart area

    charts = tk.Frame(page, bg=BG)
    charts.pack(
        fill="both",
        expand=True,
        padx=18,
        pady=8
    )

    charts.grid_columnconfigure(0, weight=1)
    charts.grid_columnconfigure(1, weight=1)
    charts.grid_rowconfigure(0, weight=1)

    # Subject chart

    subject_panel = chart_panel(
        charts, "Subject-wise Performance"
    )
    subject_panel.grid(
        row=0, column=0,
        sticky="nsew",
        padx=7, pady=7
    )

    fig1, ax1 = plt.subplots(figsize=(5.4, 3.1))

    subject_average = df[SUBJECTS].mean()

    bars = ax1.bar(
        SUBJECTS,
        subject_average.values,
        color=SUBJECT_COLORS,
        edgecolor="white",
        width=0.65
    )

    ax1.set_ylim(0, 110)
    ax1.set_ylabel("Average Marks")
    chart_style(ax1)

    ax1.set_title(
        "Average Marks by Subject",
        fontsize=10,
        color=TEXT
    )

    for bar, val in zip(bars, subject_average.values):
        ax1.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + 2,
            f"{val:.1f}",
            ha="center",
            fontsize=8,
            color=NAVY
        )

    fig1.tight_layout()
    add_chart(subject_panel, fig1)
    plt.close(fig1)

    # Grade chart

    grade_panel = chart_panel(
        charts, "Grade Distribution"
    )
    grade_panel.grid(
        row=0, column=1,
        sticky="nsew",
        padx=7, pady=7
    )

    fig2, ax2 = plt.subplots(figsize=(5.4, 3.1))

    grade_counts = (
        df["Grade"]
        .value_counts()
        .reindex(GRADE_ORDER, fill_value=0)
    )

    nonzero = grade_counts > 0

    ax2.pie(
        grade_counts[nonzero].values,
        labels=grade_counts[nonzero].index,
        autopct="%1.0f%%",
        startangle=90,
        colors=[
            GRADE_COLORS[GRADE_ORDER.index(g)]
            for g in grade_counts[nonzero].index
        ],
        wedgeprops={
            "width": 0.42,
            "edgecolor": WHITE,
            "linewidth": 3
        },
        textprops={"color": NAVY, "fontsize": 9}
    )

    ax2.set_title(
        "Student Grade Breakdown",
        fontsize=10,
        color=TEXT
    )

    fig2.tight_layout()
    add_chart(grade_panel, fig2)
    plt.close(fig2)

    # Bottom section

    bottom = tk.Frame(page, bg=BG)
    bottom.pack(fill="both", padx=18, pady=(0, 15))

    bottom.grid_columnconfigure(0, weight=1)
    bottom.grid_columnconfigure(1, weight=1)

    # Pass Fail chart

    result_panel = chart_panel(
        bottom, "Pass / Fail Analysis"
    )
    result_panel.grid(
        row=0, column=0,
        sticky="nsew",
        padx=7, pady=5
    )

    fig3, ax3 = plt.subplots(figsize=(4.8, 2.1))

    result_counts = (
        df["Result"]
        .value_counts()
        .reindex(["Pass", "Fail"], fill_value=0)
    )

    ax3.pie(
        result_counts.values,
        labels=result_counts.index,
        autopct="%1.1f%%",
        colors=["#A9DFC0", "#F4BFC9"],
        startangle=90,
        wedgeprops={
            "width": 0.4,
            "edgecolor": WHITE,
            "linewidth": 3
        },
        textprops={"color": NAVY, "fontsize": 9}
    )

    fig3.tight_layout()
    add_chart(result_panel, fig3)
    plt.close(fig3)

    # Top performers

    top_panel = chart_panel(
        bottom, "Top 5 Performers"
    )
    top_panel.grid(
        row=0, column=1,
        sticky="nsew",
        padx=7, pady=5
    )

    top_students = df.nlargest(5, "Percentage")

    top_table = ttk.Treeview(
        top_panel,
        columns=("Name", "Percentage", "Grade"),
        show="headings",
        height=5
    )

    top_table.heading("Name", text="Student Name")
    top_table.heading("Percentage", text="Percentage")
    top_table.heading("Grade", text="Grade")

    top_table.column("Name", width=180)
    top_table.column("Percentage", width=100, anchor="center")
    top_table.column("Grade", width=70, anchor="center")

    top_table.pack(
        fill="both",
        expand=True,
        padx=10,
        pady=8
    )

    for _, student in top_students.iterrows():
        top_table.insert(
            "",
            "end",
            values=(
                student["Student Name"],
                f"{student['Percentage']:.2f}%",
                student["Grade"]
            )
        )


# ==================================================
# STUDENT PERFORMANCE
# ==================================================

def show_students():

    page = clear_page()

    page_title(
        page,
        "Student Performance",
        "Search, select and analyze individual student records"
    )

    search_frame = tk.Frame(page, bg=BG)
    search_frame.pack(fill="x", padx=25, pady=5)

    tk.Label(
        search_frame,
        text="Search Student",
        bg=BG,
        fg=NAVY,
        font=("Arial", 11, "bold")
    ).pack(side="left")

    search_var = tk.StringVar()

    search_entry = tk.Entry(
        search_frame,
        textvariable=search_var,
        font=("Arial", 12),
        width=30,
        relief="flat",
        bd=5
    )
    search_entry.pack(side="left", padx=12, ipady=5)

    table_frame = tk.Frame(page, bg=WHITE)
    table_frame.pack(
        fill="both",
        expand=True,
        padx=25,
        pady=10
    )

    columns = [
        "Roll No", "Student Name",
        "Telugu", "English", "Mathematics",
        "Science", "Social", "Total",
        "Percentage", "Grade", "Result"
    ]

    tree = ttk.Treeview(
        table_frame,
        columns=columns,
        show="headings",
        selectmode="browse"
    )

    for col in columns:
        tree.heading(col, text=col)
        tree.column(col, width=100, anchor="center")

    tree.column("Student Name", width=160)
    tree.column("Roll No", width=80)

    yscroll = ttk.Scrollbar(
        table_frame,
        orient="vertical",
        command=tree.yview
    )

    xscroll = ttk.Scrollbar(
        table_frame,
        orient="horizontal",
        command=tree.xview
    )

    tree.configure(
        yscrollcommand=yscroll.set,
        xscrollcommand=xscroll.set
    )

    tree.grid(row=0, column=0, sticky="nsew")
    yscroll.grid(row=0, column=1, sticky="ns")
    xscroll.grid(row=1, column=0, sticky="ew")

    table_frame.grid_rowconfigure(0, weight=1)
    table_frame.grid_columnconfigure(0, weight=1)

    selected_name_var = tk.StringVar(
        value="No student selected"
    )

    selected_label = tk.Label(
        page,
        textvariable=selected_name_var,
        bg=BG,
        fg=GREY,
        font=("Arial", 13, "bold"),
        padx=12,
        pady=8
    )
    selected_label.pack(pady=5)

    def display_data(data):

        for item in tree.get_children():
            tree.delete(item)

        for _, row in data.iterrows():

            values = [
                row["Roll No"],
                row["Student Name"],
                *[row[s] for s in SUBJECTS],
                row["Total"],
                f"{row['Percentage']:.2f}%",
                row["Grade"],
                row["Result"]
            ]

            tree.insert(
                "",
                "end",
                iid=str(row.name),
                values=values
            )

    display_data(df)

    def search_student(*args):

        query = search_var.get().strip().lower()

        if query == "":
            display_data(df)
        else:
            filtered = df[
                df["Student Name"].astype(str).str.lower().str.contains(
                    query, na=False
                )
                |
                df["Roll No"].astype(str).str.lower().str.contains(
                    query, na=False
                )
            ]

            display_data(filtered)

        selected_name_var.set("No student selected")
        selected_label.config(bg=BG, fg=GREY)

    search_var.trace_add("write", search_student)

    def on_select(event=None):

        selected = tree.selection()

        if selected:
            student = df.loc[int(selected[0])]

            selected_name_var.set(
                f"Selected: {student['Student Name']} "
                f"| Roll No: {student['Roll No']}"
            )

            selected_label.config(
                bg=LIGHT_PURPLE,
                fg=PURPLE
            )
        else:
            selected_name_var.set("No student selected")
            selected_label.config(bg=BG, fg=GREY)

    tree.bind("<<TreeviewSelect>>", on_select)

    def analyze_selected():

        selected = tree.selection()

        if not selected:
            messagebox.showwarning(
                "Select Student",
                "Please select a student first."
            )
            return

        show_student_analysis(int(selected[0]))

    buttons = tk.Frame(page, bg=BG)
    buttons.pack(pady=12)

    make_button(
        buttons,
        "ANALYZE SELECTED STUDENT",
        analyze_selected,
        TEAL
    ).pack(side="left", padx=8)

    make_button(
        buttons,
        "BACK TO DASHBOARD",
        show_dashboard,
        PURPLE
    ).pack(side="left", padx=8)


# ==================================================
# INDIVIDUAL STUDENT ANALYSIS
# ==================================================

def show_student_analysis(student_index):

    page = clear_page()
    student = df.loc[student_index]

    page_title(
        page,
        "Individual Student Analysis",
        f"Performance report for {student['Student Name']}"
    )

    details = tk.Frame(page, bg=BG)
    details.pack(fill="x", padx=20, pady=8)

    info = [
        ("STUDENT NAME", student["Student Name"], PURPLE),
        ("ROLL NUMBER", student["Roll No"], TEAL),
        ("TOTAL MARKS", student["Total"], NAVY),
        ("AVERAGE", f"{student['Percentage']:.2f}%", PURPLE),
        ("GRADE", student["Grade"], TEAL),
        ("RESULT", student["Result"], GREEN if student["Result"] == "Pass" else RED)
    ]

    for i, (label, value, color) in enumerate(info):

        card = tk.Frame(
            details,
            bg=WHITE,
            highlightbackground=BORDER,
            highlightthickness=1
        )

        card.grid(
            row=i // 3,
            column=i % 3,
            padx=8,
            pady=8,
            sticky="nsew"
        )

        tk.Label(
            card,
            text=label,
            bg=WHITE,
            fg=GREY,
            font=("Arial", 9, "bold")
        ).pack(pady=(12, 4))

        tk.Label(
            card,
            text=str(value),
            bg=WHITE,
            fg=color,
            font=("Arial", 15, "bold")
        ).pack(pady=(3, 12))

    for col in range(3):
        details.grid_columnconfigure(col, weight=1)

    charts = tk.Frame(page, bg=BG)
    charts.pack(fill="both", expand=True, padx=15, pady=8)

    charts.grid_columnconfigure(0, weight=1)
    charts.grid_columnconfigure(1, weight=1)

    # Subject marks

    panel1 = chart_panel(charts, "Subject-wise Marks")
    panel1.grid(row=0, column=0, sticky="nsew", padx=7, pady=7)

    fig1, ax1 = plt.subplots(figsize=(5.3, 3.5))

    marks = [student[s] for s in SUBJECTS]

    bars = ax1.bar(
        SUBJECTS,
        marks,
        color=SUBJECT_COLORS,
        edgecolor=WHITE
    )

    ax1.set_ylim(0, 110)
    chart_style(ax1)

    for bar, mark in zip(bars, marks):
        ax1.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + 2,
            str(int(mark)),
            ha="center",
            fontsize=9,
            color=NAVY
        )

    fig1.tight_layout()
    add_chart(panel1, fig1)
    plt.close(fig1)

    # Student vs class

    panel2 = chart_panel(
        charts, "Student Average vs Class Average"
    )
    panel2.grid(row=0, column=1, sticky="nsew", padx=7, pady=7)

    fig2, ax2 = plt.subplots(figsize=(5.3, 3.5))

    class_avg = df["Percentage"].mean()

    ax2.bar(
        ["Student", "Class"],
        [student["Percentage"], class_avg],
        color=["#D7C5F5", "#A7D8F0"],
        edgecolor=WHITE,
        width=0.55
    )

    ax2.set_ylim(0, 110)
    chart_style(ax2)

    ax2.set_ylabel("Average Marks")
    fig2.tight_layout()
    add_chart(panel2, fig2)
    plt.close(fig2)

    make_button(
        page,
        "BACK TO STUDENT PERFORMANCE",
        show_students,
        PURPLE
    ).pack(pady=12)


# ==================================================
# OVERALL MARKS ANALYSIS
# ==================================================

def show_marks_analysis():

    page = clear_page()

    page_title(
        page,
        "Overall Marks Analysis",
        "Detailed subject and grade performance"
    )

    charts = tk.Frame(page, bg=BG)
    charts.pack(fill="both", expand=True, padx=20, pady=10)

    charts.grid_columnconfigure(0, weight=1)
    charts.grid_columnconfigure(1, weight=1)

    # Subject average

    panel1 = chart_panel(charts, "Subject Average")
    panel1.grid(row=0, column=0, sticky="nsew", padx=7, pady=7)

    fig1, ax1 = plt.subplots(figsize=(5.5, 3.7))

    averages = df[SUBJECTS].mean()

    ax1.bar(
        SUBJECTS,
        averages.values,
        color=SUBJECT_COLORS
    )

    ax1.set_ylim(0, 110)
    chart_style(ax1)
    fig1.tight_layout()

    add_chart(panel1, fig1)
    plt.close(fig1)

    # Grade distribution

    panel2 = chart_panel(charts, "Grade Distribution")
    panel2.grid(row=0, column=1, sticky="nsew", padx=7, pady=7)

    fig2, ax2 = plt.subplots(figsize=(5.5, 3.7))

    counts = df["Grade"].value_counts().reindex(
        GRADE_ORDER, fill_value=0
    )

    ax2.bar(
        GRADE_ORDER,
        counts.values,
        color=GRADE_COLORS
    )

    chart_style(ax2)
    ax2.set_ylabel("Number of Students")
    fig2.tight_layout()

    add_chart(panel2, fig2)
    plt.close(fig2)

    # Pass fail

    panel3 = chart_panel(charts, "Pass / Fail Distribution")
    panel3.grid(
        row=1, column=0,
        columnspan=2,
        sticky="nsew",
        padx=7, pady=7
    )

    fig3, ax3 = plt.subplots(figsize=(5.5, 2.8))

    results = df["Result"].value_counts().reindex(
        ["Pass", "Fail"], fill_value=0
    )

    ax3.pie(
        results.values,
        labels=results.index,
        autopct="%1.1f%%",
        colors=["#B7E4C7", "#F7C8D0"],
        startangle=90
    )

    fig3.tight_layout()
    add_chart(panel3, fig3)
    plt.close(fig3)

    make_button(
        page,
        "BACK TO DASHBOARD",
        show_dashboard,
        PURPLE
    ).pack(pady=10)


# ==================================================
# ABOUT PROJECT
# ==================================================

def show_about():

    page = clear_page()

    page_title(
        page,
        "About Project",
        "Student Performance Analysis System"
    )

    box = tk.Frame(
        page,
        bg=WHITE,
        highlightbackground=BORDER,
        highlightthickness=1
    )

    box.pack(fill="both", expand=True, padx=35, pady=20)

    sections = [
        ("PROJECT OVERVIEW",
         "This application analyzes student marks and academic performance."),

        ("PROJECT FEATURES",
         "1. Interactive Student Dashboard\n"
         "2. Student Details and Search\n"
         "3. Individual Student Analysis\n"
         "4. Subject-wise Average Analysis\n"
         "5. Grade Distribution\n"
         "6. Pass and Fail Analysis\n"
         "7. Top 5 Student Performance"),

        ("TECHNOLOGIES USED",
         "Python\nTkinter\nPandas\nMatplotlib\nExcel"),

        ("PROJECT OBJECTIVE",
         "To understand student performance through data analysis "
         "and graphical visualization.")
    ]

    for heading, description in sections:

        tk.Label(
            box,
            text=heading,
            font=("Arial", 13, "bold"),
            bg=WHITE,
            fg=PURPLE
        ).pack(anchor="w", padx=30, pady=(18, 5))

        tk.Label(
            box,
            text=description,
            font=("Arial", 11),
            bg=WHITE,
            fg=TEXT,
            justify="left",
            wraplength=850
        ).pack(anchor="w", padx=30)

    make_button(
        page,
        "BACK TO DASHBOARD",
        show_dashboard,
        PURPLE
    ).pack(pady=12)


# ==================================================
# NAVIGATION BAR
# ==================================================

navbar = tk.Frame(
    root,
    bg=NAVY,
    height=65
)

navbar.pack(fill="x")
navbar.pack_propagate(False)

tk.Label(
    navbar,
    text="✦ STUDENT ANALYTICS",
    bg=NAVY,
    fg=WHITE,
    font=("Arial", 16, "bold")
).pack(side="left", padx=22)

navigation = [
    ("Dashboard", show_dashboard),
    ("Students", show_students),
    ("Marks Analysis", show_marks_analysis),
    ("About", show_about)
]

for name, command in navigation:

    tk.Button(
        navbar,
        text=name,
        command=command,
        bg=NAVY,
        fg=WHITE,
        activebackground=TEAL,
        activeforeground=WHITE,
        font=("Arial", 10, "bold"),
        relief="flat",
        bd=0,
        padx=13,
        cursor="hand2"
    ).pack(side="left", padx=4, pady=15)


# ==================================================
# RUN APPLICATION
# ==================================================

show_dashboard()

root.mainloop()
