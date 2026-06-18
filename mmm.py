import pandas as pd
import pandas as pd

students = {
    'StudentID': [1, 2],
    'StudentName': ['Alice', 'Bob']
}
subjects = {
    'SubjectCode': ['bb101', 'aa201'],
    'SubjectName': ['Programming', 'Calculus'],
    'SKS': [3, 4]
}
scores = {
    'StudentID': [1, 1, 2, 2],
    'SubjectCode': ['bb101', 'aa201', 'bb101', 'aa201'],
    'Score': [88, 72, 60, 95]
}

# Write dummy data to Excel sheets
with pd.ExcelWriter('academic_data.xlsx', engine='openpyxl') as writer:
    pd.DataFrame(students).to_excel(writer, sheet_name='Students', index=False)
    pd.DataFrame(subjects).to_excel(writer, sheet_name='Subjects', index=False)
    pd.DataFrame(scores).to_excel(writer, sheet_name='RawScores', index=False)

print(" academic data")

# 1. Read data from all sheets
file_path = 'academic_data.xlsx'
subjects_df = pd.read_excel(file_path, sheet_name='Subjects')
students_df = pd.read_excel(file_path, sheet_name='Students')
scores_df = pd.read_excel(file_path, sheet_name='RawScores')

# 2. Display information
print("--- Students Data ---")
print(students_df.head(), "\n")

# 4. Function to convert numeric scores to letter grades and points
def get_grade_points(score):
    if score >= 85: return 'A', 4.0
    elif score >= 75: return 'B', 3.0
    elif score >= 65: return 'C', 2.0
    elif score >= 50: return 'D', 1.0
    else: return 'E', 0.0

# 3. Join data from different sheets
merged_df = scores_df.merge(students_df, on='StudentID')
merged_df = merged_df.merge(subjects_df, on='SubjectCode')

# Apply grade conversion
merged_df[['Grade', 'Points']] = merged_df['Score'].apply(lambda x: pd.Series(get_grade_points(x)))

# 5. Calculate GPA (IPK) for each student
# GPA = Sum(Points * SKS) / Sum(SKS)
merged_df['WeightedPoints'] = merged_df['Points'] * merged_df['SKS']

gpa_report = merged_df.groupby(['StudentID', 'StudentName']).apply(
    lambda x: x['WeightedPoints'].sum() / x['SKS'].sum()
).reset_index(name='GPA')

# 6. Display the GPA of every student
print("--- Student GPA Report ---")
print(gpa_report)

# 7. Calculate and display the average GPA of the class
average_class_gpa = gpa_report['GPA'].mean()
print(f"\nAverage Class GPA: {average_class_gpa:.2f}")

# 8. Save the final GPA report into a new Excel sheet
with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
    gpa_report.to_excel(writer, sheet_name='GPA_Report', index=False)

print("\nGPA_Report has been saved.")
