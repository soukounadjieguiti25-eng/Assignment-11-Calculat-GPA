import pandas as pd

# Read Excel sheets
subjects = pd.read_excel(
    "academic_data.xlsx",
    sheet_name="Subjects",
    engine="openpyxl"
)

students = pd.read_excel(
    "academic_data.xlsx",
    sheet_name="Students",
    engine="openpyxl"
)

scores = pd.read_excel(
    "academic_data.xlsx",
    sheet_name="RawScores",
    engine="openpyxl"
)

# Display data
print("\n===== SUBJECTS =====")
print(subjects)

print("\n===== STUDENTS =====")
print(students)

print("\n===== RAW SCORES =====")
print(scores)

# Merge data
data = pd.merge(scores, students, on="StudentID")
data = pd.merge(data, subjects, left_on="SubjectCode", right_on="Code")

print("\n===== MERGED DATA =====")
print(data)

# Convert score to grade
def get_grade(score):
    if score >= 85:
        return "A"
    elif score >= 70:
        return "B"
    elif score >= 60:
        return "C"
    elif score >= 50:
        return "D"
    else:
        return "E"

data["Grade"] = data["Score"].apply(get_grade)

# Grade points
grade_points = {
    "A": 4,
    "B": 3,
    "C": 2,
    "D": 1,
    "E": 0
}

data["Point"] = data["Grade"].map(grade_points)

# Calculate weighted points
data["WeightedPoint"] = data["Point"] * data["SKS"]

# GPA calculation
gpa_report = data.groupby(
    ["StudentID", "Student Name"]
).agg({
    "SKS": "sum",
    "WeightedPoint": "sum"
}).reset_index()

gpa_report["GPA"] = (
    gpa_report["WeightedPoint"] /
    gpa_report["SKS"]
)

# Display GPA
print("\n===== GPA REPORT =====")

for index, row in gpa_report.iterrows():
    print(
        f"{row['Student Name']} ({row['StudentID']}) "
        f"GPA = {row['GPA']:.2f}"
    )

# Calculate class average GPA
average_gpa = gpa_report["GPA"].mean()

print("\n===== CLASS AVERAGE GPA =====")
print(f"Average GPA = {average_gpa:.2f}")

# Save report to Excel
with pd.ExcelWriter(
    "academic_data.xlsx",
    mode="a",
    engine="openpyxl",
    if_sheet_exists="replace"
) as writer:

    gpa_report.to_excel(
        writer,
        sheet_name="GPA_Report",
        index=False
    )

print("\nGPA_Report sheet created successfully!")