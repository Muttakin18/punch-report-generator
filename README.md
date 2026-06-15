# Attendance Punch Analyzer

A Python utility that reads multiple Excel attendance files, detects their format automatically, and generates a comprehensive ranked report of employee attendance.

## Features

- **Automatic Format Detection**: Identifies both detailed (daily Entry/Exit) and summary (monthly totals) formats
- **Multi-File Processing**: Combines data from multiple Excel files into a single report
- **Smart Aggregation**: Matches employees across files by name and sums their punch counts
- **Professional Reports**: Generates beautifully formatted Excel output with:
  - Full ranking of all employees
  - Top 10 summary with awards
  - Summary statistics sheet
  - Color-coded styling and frozen headers

## Requirements

- Python 3.7+
- pandas
- openpyxl

## Installation

1. **Clone the repository** (or download the files)
   ```bash
   git clone https://github.com/yourusername/attendance-punch-analyzer.git
   cd attendance-punch-analyzer
   ```

2. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

## Usage

1. **Prepare your Excel files**
   - Place all monthly attendance Excel files in the same folder as `analyze_attendance.py`
   - Files can be in either format (detailed or summary)

2. **Run the script**
   ```bash
   python analyze_attendance.py
   ```

3. **View the report**
   - Open `attendance_report.xlsx` in the same folder
   - Three sheets will be generated:
     - **Full Ranking**: Complete ranked list of all employees
     - **Top 10**: Top 10 employees with awards
     - **Summary Stats**: Overall statistics and metrics

## Supported Excel Formats

### Detailed Format
A wide-format file where:
- Each row represents one employee
- Columns include employee name, ID, and daily Entry/Exit pairs
- Entry and Exit times are in adjacent columns (every 3 columns)

Example structure:
```
Name | ID | Employee Name | ... | Day1-Entry | Day1-Exit | Day1-Total | Day2-Entry | ...
```

### Summary Format
A monthly summary file where:
- Each row represents one employee
- Includes columns: "Employee Name" (or "Name"), "ID", "Present", "Absent", "Late", etc.
- The "Present" column indicates days attended

Example structure:
```
Employee Name | ID | Present | Absent | Late | ...
John Doe      | 123| 20      | 2      | 1    | ...
```

## Output

The generated `attendance_report.xlsx` contains:

### Full Ranking Sheet
- Rank number
- Employee name
- Employee ID
- Total punches (Entry + Exit)
- Entry punches count
- Exit punches count
- Days present
- Notes (🏆 Top Attendance, 2nd/3rd Place)

### Top 10 Sheet
- Top 10 employees only
- Award indicators (🏆 Champion, 🥈 Runner-up, 🥉 Third Place)
- Color-coded highlighting

### Summary Stats Sheet
- Files processed
- Total employees tracked
- Total and average punches
- Highest punch count employee
- Employees with zero punches

## Example Output

```
Found 12 Excel file(s) — processing...

  [OK]   January.xlsx (detailed) — 45 employees
  [OK]   February.xlsx (summary) — 43 employees
  ...

Total records collected: 516
Aggregating by employee name...

🏆 TOP 5 EMPLOYEES BY PUNCH COUNT:
-------------------------------------------------------
  # 1  Ahmed Hassan                      480 punches  |  240 days
  # 2  Fatima Khan                       475 punches  |  237 days
  # 3  Mohammed Ali                      468 punches  |  234 days
  # 4  Ayesha Rahman                     450 punches  |  225 days
  # 5  Hassan Ibrahim                    445 punches  |  222 days

✅ Report saved: attendance_report.xlsx
```

## How It Works

1. **File Discovery**: Scans the directory for all `.xlsx` files
2. **Format Detection**: Analyzes the first 10 rows to identify the file format
3. **Data Parsing**:
   - Detailed format: Counts Entry/Exit occurrences in daily columns
   - Summary format: Uses the "Present" column as punch count proxy
4. **Aggregation**: Combines results from all files, matching employees by name (case-insensitive)
5. **Ranking**: Sorts employees by total punch count (descending)
6. **Report Generation**: Creates a professionally formatted Excel file with styling

## Troubleshooting

**No Excel files found**
- Ensure all `.xlsx` files are in the same folder as the script
- Files should not be named `attendance_report.xlsx`

**Format not detected**
- Files will be skipped if they don't match either format
- Check that your headers match exactly: "Name" or "Employee Name" for names, "Entry"/"Exit" for detailed, "Present" for summary

**Missing employee ID**
- IDs are optional; the script will work without them
- If present, they're displayed in the report

## Contributing

Contributions are welcome! Feel free to submit issues or pull requests.

## License

This project is open source and available under the MIT License.

## Support

If you encounter issues or have questions, please open an issue on GitHub.

---

**Created**: 2026  
**Author**: [Your Name]  
**Version**: 1.0
