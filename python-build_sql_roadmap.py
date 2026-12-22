import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.chart import BarChart, Reference

wb = openpyxl.Workbook()

# Palette (Navy & White modern theme)
NAVY_DARK = "1B365D"
NAVY_MED = "2C5282"
SLATE_LIGHT = "EDF2F7"
ZEBRA_FILL = "F7FAFC"
WHITE = "FFFFFF"
BORDER_COLOR = "CBD5E0"

GREEN_FILL = "DCFCE7"
GREEN_TEXT = "166534"
YELLOW_FILL = "FEF9C3"
YELLOW_TEXT = "854D0E"
RED_FILL = "FEE2E2"
RED_TEXT = "991B1B"

thin_side = Side(style="thin", color=BORDER_COLOR)
cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

header_font = Font(name="Calibri", size=11, bold=True, color=WHITE)
header_fill = PatternFill("solid", fgColor=NAVY_DARK)
title_font = Font(name="Calibri", size=16, bold=True, color=NAVY_DARK)
subtitle_font = Font(name="Calibri", size=10, italic=True, color="4A5568")
body_font = Font(name="Calibri", size=10, color="1A202C")
link_font = Font(name="Calibri", size=10, color="0563C1", underline="single")

def style_banner(ws, title, subtitle, max_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = title_font
    c2.font = subtitle_font
    c1.alignment = Alignment(vertical="center", indent=1)
    c2.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 20

# Verified LeetCode SQL problems:
# (Level, Topic, ID, Title, Slug, Difficulty, Concept Required)
PROBLEMS = [
    # Level 1 - Absolute Beginner
    ("Beginner", "SELECT", 595, "Big Countries", "big-countries", "Easy", "Column projection and basic filtering"),
    ("Beginner", "WHERE", 1757, "Recyclable and Low Fat Products", "recyclable-and-low-fat-products", "Easy", "Boolean WHERE predicates"),
    ("Beginner", "AND / OR / NOT", 584, "Find Customer Referee", "find-customer-referee", "Easy", "Negation and NULL-safe filtering"),
    ("Beginner", "DISTINCT", 1148, "Article Views I", "article-views-i", "Easy", "Deduplicating projected rows"),
    ("Beginner", "ORDER BY", 1683, "Invalid Tweets", "invalid-tweets", "Easy", "Filtering and sorting output"),
    ("Beginner", "LIMIT", 183, "Customers Who Never Order", "customers-who-never-order", "Easy", "Anti-join / filtering basics"),
    ("Beginner", "NULL handling", 1378, "Replace Employee ID With The Unique Identifier", "replace-employee-id-with-the-unique-identifier", "Easy", "Handling missing matches with LEFT JOIN"),
    ("Beginner", "Basic string functions", 1667, "Fix Names in a Table", "fix-names-in-a-table", "Easy", "UPPER, LOWER, SUBSTR, CONCAT"),
    ("Beginner", "Basic string functions", 1527, "Patients With a Condition", "patients-with-a-condition", "Easy", "LIKE / regex pattern matching"),
    ("Beginner", "Basic string functions", 1517, "Find Users With Valid E-Mails", "find-users-with-valid-e-mails", "Easy", "String validation patterns"),
    ("Beginner", "Basic string functions", 1484, "Group Sold Products By The Date", "group-sold-products-by-the-date", "Easy", "GROUP_CONCAT / STRING_AGG basics"),
    ("Beginner", "SELECT", 1068, "Product Sales Analysis I", "product-sales-analysis-i", "Easy", "Simple projection with lookup join"),

    # Level 2 - Basic SQL
    ("Basic", "COUNT, SUM, AVG, MIN, MAX", 511, "Game Play Analysis I", "game-play-analysis-i", "Easy", "MIN aggregation per entity"),
    ("Basic", "COUNT, SUM, AVG, MIN, MAX", 1251, "Average Selling Price", "average-selling-price", "Easy", "Weighted averages with SUM/SUM"),
    ("Basic", "GROUP BY", 1693, "Daily Leads and Partners", "daily-leads-and-partners", "Easy", "Multi-column GROUP BY and COUNT(DISTINCT)"),
    ("Basic", "GROUP BY", 1729, "Find Followers Count", "find-followers-count", "Easy", "Grouped counts and ordering"),
    ("Basic", "HAVING", 596, "Classes With at Least 5 Students", "classes-with-at-least-5-students", "Easy", "Post-aggregation filtering with HAVING"),
    ("Basic", "HAVING", 1050, "Actors and Directors Who Cooperated At Least Three Times", "actors-and-directors-who-cooperated-at-least-three-times", "Easy", "Pairwise grouping and HAVING"),
    ("Basic", "Conditional aggregation", 1211, "Queries Quality and Percentage", "queries-quality-and-percentage", "Easy", "AVG of expressions and conditional ratios"),
    ("Basic", "Conditional aggregation", 1193, "Monthly Transactions I", "monthly-transactions-i", "Medium", "SUM(CASE WHEN ...) by month & country"),
    ("Basic", "CASE WHEN", 1873, "Calculate Special Bonus", "calculate-special-bonus", "Easy", "Conditional column calculation"),
    ("Basic", "CASE WHEN", 627, "Swap Sex of Employees", "swap-sex-of-employees", "Easy", "In-place conditional swap"),
    ("Basic", "CASE WHEN", 1907, "Count Salary Categories", "count-salary-categories", "Medium", "Bucketing with CASE and UNION"),
    ("Basic", "Basic date functions", 1141, "User Activity for the Past 30 Days I", "user-activity-for-the-past-30-days-i", "Easy", "Date window filtering with DATEDIFF/DATE_SUB"),
    ("Basic", "Basic date functions", 1661, "Average Time of Process per Machine", "average-time-of-process-per-machine", "Easy", "Duration calculation across events"),

    # Level 3 - Intermediate SQL
    ("Intermediate", "INNER JOIN", 1280, "Students and Examinations", "students-and-examinations", "Easy", "CROSS JOIN + LEFT JOIN + COUNT"),
    ("Intermediate", "LEFT JOIN", 175, "Combine Two Tables", "combine-two-tables", "Easy", "Preserving left table rows"),
    ("Intermediate", "LEFT JOIN", 1581, "Customer Who Visited but Did Not Make Any Transactions", "customer-who-visited-but-did-not-make-any-transactions", "Easy", "LEFT JOIN + IS NULL"),
    ("Intermediate", "LEFT JOIN", 1934, "Confirmation Rate", "confirmation-rate", "Medium", "LEFT JOIN + conditional average"),
    ("Intermediate", "LEFT JOIN", 1633, "Percentage of Users Attended a Contest", "percentage-of-users-attended-a-contest", "Easy", "Ratio against total reference count"),
    ("Intermediate", "RIGHT JOIN", 1069, "Product Sales Analysis II", "product-sales-analysis-ii", "Easy", "Join & aggregate product totals"),
    ("Intermediate", "SELF JOIN", 181, "Employees Earning More Than Their Managers", "employees-earning-more-than-their-managers", "Easy", "Self-referencing employee hierarchy"),
    ("Intermediate", "SELF JOIN", 577, "Employee Bonus", "employee-bonus", "Easy", "Optional bonus join with NULL filter"),
    ("Intermediate", "SELF JOIN", 197, "Rising Temperature", "rising-temperature", "Easy", "Day-over-day self join with DATEDIFF"),
    ("Intermediate", "Multiple table joins", 1204, "Last Person to Fit in the Bus", "last-person-to-fit-in-the-bus", "Medium", "Cumulative weight with self/window join"),
    ("Intermediate", "Multiple table joins", 1327, "List the Products Ordered in a Period", "list-the-products-ordered-in-a-period", "Easy", "Filtered join & HAVING sum"),
    ("Intermediate", "Subqueries", 1978, "Employees Whose Manager Left the Company", "employees-whose-manager-left-the-company", "Easy", "NOT IN / subquery employee check"),
    ("Intermediate", "EXISTS / NOT EXISTS", 607, "Sales Person", "sales-person", "Easy", "Excluding entities via related records"),
    ("Intermediate", "UNION / UNION ALL", 1341, "Movie Rating", "movie-rating", "Medium", "Combining two ranked result sets"),
    ("Intermediate", "UNION / UNION ALL", 602, "Friend Requests II: Who Has the Most Friends", "friend-requests-ii-who-has-the-most-friends", "Medium", "Symmetrical edge union & count"),

    # Level 4 - Advanced SQL
    ("Advanced", "Correlated subqueries", 585, "Investments in 2016", "investments-in-2016", "Medium", "Multi-condition correlated checks"),
    ("Advanced", "CTE", 184, "Department Highest Salary", "department-highest-salary", "Medium", "CTE + max/rank filtering"),
    ("Advanced", "CTE", 1789, "Primary Department for Each Employee", "primary-department-for-each-employee", "Easy", "CTE fallback logic for single-dept rows"),
    ("Advanced", "Recursive CTE", 1767, "Find the Subtasks That Did Not Execute", "find-the-subtasks-that-did-not-execute", "Hard", "Generating missing ranges/pairs"),
    ("Advanced", "Window functions", 1070, "Product Sales Analysis III", "product-sales-analysis-iii", "Medium", "Partitioned first-year filtering"),
    ("Advanced", "ROW_NUMBER", 177, "Nth Highest Salary", "nth-highest-salary", "Medium", "DENSE_RANK / LIMIT OFFSET parameterization"),
    ("Advanced", "RANK and DENSE_RANK", 178, "Rank Scores", "rank-scores", "Medium", "Tie-handling with DENSE_RANK"),
    ("Advanced", "LAG and LEAD", 180, "Consecutive Numbers", "consecutive-numbers", "Medium", "Comparing adjacent rows with LEAD/LAG"),
    ("Advanced", "Running totals", 1204, "Last Person to Fit in the Bus", "last-person-to-fit-in-the-bus", "Medium", "SUM() OVER (ORDER BY ...) running total"),
    ("Advanced", "Rolling averages", 1321, "Restaurant Growth", "restaurant-growth", "Medium", "7-day ROWS BETWEEN 6 PRECEDING AND CURRENT ROW"),
    ("Advanced", "Top N per group", 185, "Department Top Three Salaries", "department-top-three-salaries", "Hard", "DENSE_RANK() OVER (PARTITION BY ...) <= 3"),

    # Level 5 - Interview Mastery
    ("Interview", "Consecutive records", 601, "Human Traffic of Stadium", "human-traffic-of-stadium", "Hard", "Gaps-and-islands consecutive streak detection"),
    ("Interview", "Second and Nth highest salary", 176, "Second Highest Salary", "second-highest-salary", "Medium", "Scalar NULL return on missing 2nd rank"),
    ("Interview", "Employee-manager problems", 570, "Managers with at Least 5 Direct Reports", "managers-with-at-least-5-direct-reports", "Medium", "Manager fan-out aggregation"),
    ("Interview", "Employee-manager problems", 1731, "The Number of Employees Which Report to Each Employee", "the-number-of-employees-which-report-to-each-employee", "Easy", "Reporting counts and average age"),
    ("Interview", "Customer retention", 550, "Game Play Analysis IV", "game-play-analysis-iv", "Medium", "Next-day retention fraction"),
    ("Interview", "Cohort analysis", 1173, "Immediate Food Delivery I", "immediate-food-delivery-i", "Easy", "First-order cohort behavior"),
    ("Interview", "Monthly sales analysis", 1174, "Immediate Food Delivery II", "immediate-food-delivery-ii", "Medium", "Cohort-level immediate vs scheduled orders"),
    ("Interview", "User activity analysis", 1084, "Sales Analysis III", "sales-analysis-iii", "Easy", "Exclusive date-range membership"),
    ("Interview", "Duplicate detection", 182, "Duplicate Emails", "duplicate-emails", "Easy", "Grouping to surface duplicates"),
    ("Interview", "Duplicate detection", 196, "Delete Duplicate Emails", "delete-duplicate-emails", "Easy", "Self-join / CTE row deletion"),
    ("Interview", "Complex analytical queries", 262, "Trips and Users", "trips-and-users", "Hard", "Multi-table filtering & cancellation rate"),
    ("Interview", "Complex analytical queries", 185, "Department Top Three Salaries", "department-top-three-salaries", "Hard", "Executive-level partitioned ranking"),
    ("Interview", "Business case SQL questions", 1164, "Product Price at a Given Date", "product-price-at-a-given-date", "Medium", "Point-in-time SCD/price lookup"),
    ("Interview", "Business case SQL questions", 1934, "Confirmation Rate", "confirmation-rate", "Medium", "Funnel conversion rate calculation"),
    ("Interview", "Business case SQL questions", 1045, "Customers Who Bought All Products", "customers-who-bought-all-products", "Medium", "Relational division / completeness check"),
]

# Deduplicate strictly by LeetCode ID while keeping first occurrence in sequence
seen_ids = set()
deduped_problems = []
for item in PROBLEMS:
    lc_id = item[2]
    if lc_id not in seen_ids:
        seen_ids.add(lc_id)
        deduped_problems.append(item)

# Sheet 1: SQL Problem Tracker
ws_tracker = wb.active
ws_tracker.title = "SQL Problem Tracker"
style_banner(
    ws_tracker,
    "Complete SQL Interview Preparation Roadmap – Beginner to Advanced",
    "Target Roles: Data Analyst, Data Scientist, Data Engineer, SQL Developer | India Fresher & Entry-Level Prep",
    12,
)

headers = [
    "Practice Order", "Level", "Topic", "LeetCode ID", "Problem Name",
    "Difficulty", "Concept Required", "LeetCode Link", "Status",
    "Attempts", "Solved Without Help", "My Notes"
]
header_row = 4
for col_idx, h in enumerate(headers, start=1):
    cell = ws_tracker.cell(header_row, col_idx, h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = cell_border
ws_tracker.row_dimensions[header_row].height = 28

start_row = 5
for idx, (lvl, topic, lc_id, title, slug, diff, concept) in enumerate(deduped_problems, start=1):
    r = start_row + idx - 1
    url = f"https://leetcode.com/problems/{slug}/"
    row_vals = [
        idx, lvl, topic, lc_id, title, diff, concept,
        f'=HYPERLINK("{url}", "Open Problem")', "Not Started", 0, "No", ""
    ]
    fill = PatternFill("solid", fgColor=ZEBRA_FILL if idx % 2 == 0 else WHITE)
    for c_idx, val in enumerate(row_vals, start=1):
        cell = ws_tracker.cell(r, c_idx, val)
        cell.border = cell_border
        cell.fill = fill
        cell.font = link_font if c_idx == 8 else body_font
        cell.alignment = Alignment(
            horizontal="center" if c_idx in (1, 4, 6, 8, 9, 10, 11) else "left",
            vertical="center",
            wrap_text=(c_idx in (5, 7, 12))
        )
    ws_tracker.row_dimensions[r].height = 22

end_row = start_row + len(deduped_problems) - 1
ws_tracker.freeze_panes = "A5"
ws_tracker.auto_filter.ref = f"A4:L{end_row}"

# Dropdowns
dv_status = DataValidation(type="list", formula1='"Not Started,In Progress,Completed"', allow_blank=False)
dv_diff = DataValidation(type="list", formula1='"Easy,Medium,Hard"', allow_blank=False)
dv_help = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
ws_tracker.add_data_validation(dv_status)
ws_tracker.add_data_validation(dv_diff)
ws_tracker.add_data_validation(dv_help)
dv_status.add(f"I{start_row}:I{end_row}")
dv_diff.add(f"F{start_row}:F{end_row}")
dv_help.add(f"K{start_row}:K{end_row}")

# Conditional formatting for Status
for text, bg, fg in [
    ("Completed", GREEN_FILL, GREEN_TEXT),
    ("In Progress", YELLOW_FILL, YELLOW_TEXT),
    ("Not Started", RED_FILL, RED_TEXT),
]:
    rule = CellIsRule(
        operator="equal", formula=[f'"{text}"'],
        fill=PatternFill("solid", fgColor=bg),
        font=Font(name="Calibri", size=10, bold=True, color=fg)
    )
    ws_tracker.conditional_formatting.add(f"I{start_row}:I{end_row}", rule)

col_widths = [14, 14, 24, 13, 38, 12, 36, 16, 15, 11, 18, 32]
for i, w in enumerate(col_widths, start=1):
    ws_tracker.column_dimensions[get_column_letter(i)].width = w

# Sheet 2: Learning Roadmap
ws_road = wb.create_sheet("Learning Roadmap")
style_banner(ws_road, "SQL Learning Roadmap", "Prerequisites, sequencing, and advancement rules", 5)
road_headers = ["Level", "Topic", "Prerequisites", "What to Learn First", "When to Move to Next Topic"]
for c_idx, h in enumerate(road_headers, start=1):
    c = ws_road.cell(4, c_idx, h)
    c.font, c.fill, c.border = header_font, header_fill, cell_border
    c.alignment = Alignment(horizontal="center", vertical="center")
ws_road.row_dimensions[4].height = 26

roadmap_rows = [
    ("Beginner", "SELECT / WHERE / DISTINCT / NULL / Strings", "None", "Projection, filtering, NULL-safe checks", "80%+ accuracy on Easy filtering queries"),
    ("Basic", "Aggregations, GROUP BY, HAVING, CASE, Dates", "Level 1", "GROUP BY + HAVING + conditional SUM", "No confusion between WHERE and HAVING"),
    ("Intermediate", "JOINs, Subqueries, EXISTS, UNION", "Level 2", "INNER/LEFT joins and anti-join patterns", "Can trace row multiplication & NULLs"),
    ("Advanced", "CTEs, Recursive CTE, Window Functions", "Level 3", "ROW_NUMBER, RANK, DENSE_RANK, LAG/LEAD", "Comfortable with OVER (PARTITION BY ...)"),
    ("Interview", "Streaks, Nth Salary, Retention, Cohorts, Cases", "Level 4", "Gaps-and-islands & funnel queries", "Solve Mediums in <=20 mins without hints"),
]
for idx, rdata in enumerate(roadmap_rows, start=5):
    for c_idx, val in enumerate(rdata, start=1):
        c = ws_road.cell(idx, c_idx, val)
        c.font, c.border = body_font, cell_border
        c.alignment = Alignment(vertical="center", wrap_text=True)
    ws_road.row_dimensions[idx].height = 28
for i, w in enumerate([16, 32, 18, 34, 36], start=1):
    ws_road.column_dimensions[get_column_letter(i)].width = w
ws_road.freeze_panes = "A5"

# Sheet 3: Weekly Study Plan
ws_plan = wb.create_sheet("Weekly Study Plan")
style_banner(ws_plan, "8-Week SQL Interview Study Plan", "Structured pacing with daily targets, revision, and mock interviews", 5)
plan_headers = ["Week", "Focus Area", "Daily Question Target", "Revision Day", "Mock Interview Milestone"]
for c_idx, h in enumerate(plan_headers, start=1):
    c = ws_plan.cell(4, c_idx, h)
    c.font, c.fill, c.border = header_font, header_fill, cell_border
ws_plan.row_dimensions[4].height = 26

plan_rows = [
    ("Week 1", "Level 1: SELECT, WHERE, NULL, Strings", "2–3 Easy", "Sunday", "Explain NULL 3-valued logic"),
    ("Week 2", "Level 2: Aggregations, GROUP BY, HAVING, CASE", "2–3 Easy/Med", "Sunday", "Write conditional pivot query"),
    ("Week 3", "Level 3: JOINs & Set Operations", "2–3 Med", "Sunday", "Diagnose fan-out / duplicate joins"),
    ("Week 4", "Level 3–4: Subqueries, EXISTS, CTEs", "2 Med", "Sunday", "Refactor nested query to CTE"),
    ("Week 5", "Level 4: Window Functions & Ranking", "2 Med", "Sunday", "RANK vs DENSE_RANK vs ROW_NUMBER"),
    ("Week 6", "Level 4: Running Totals & Rolling Windows", "1–2 Med/Hard", "Sunday", "Frame specification walkthrough"),
    ("Week 7", "Level 5: Retention, Cohorts & Case Queries", "1–2 Med/Hard", "Sunday", "45-min timed mock (2 SQL cases)"),
    ("Week 8", "Mixed Revision, Speed Drills & Weak Topics", "2–3 Mixed", "Saturday", "Full SQL + schema design mock"),
]
for idx, rdata in enumerate(plan_rows, start=5):
    for c_idx, val in enumerate(rdata, start=1):
        c = ws_plan.cell(idx, c_idx, val)
        c.font, c.border = body_font, cell_border
        c.alignment = Alignment(horizontal="center" if c_idx in (1, 3, 4) else "left", vertical="center")
    ws_plan.row_dimensions[idx].height = 24
for i, w in enumerate([12, 34, 20, 16, 36], start=1):
    ws_plan.column_dimensions[get_column_letter(i)].width = w
ws_plan.freeze_panes = "A5"

# Sheet 4: SQL Cheat Sheet
ws_cheat = wb.create_sheet("SQL Cheat Sheet")
style_banner(ws_cheat, "SQL Interview Cheat Sheet", "Quick reference for syntax, comparisons, and functions", 3)
cheat_headers = ["Topic", "Key Rule / Syntax", "Interview Gotcha"]
for c_idx, h in enumerate(cheat_headers, start=1):
    c = ws_cheat.cell(4, c_idx, h)
    c.font, c.fill, c.border = header_font, header_fill, cell_border
ws_cheat.row_dimensions[4].height = 26

cheat_rows = [
    ("Query Execution Order", "FROM -> JOIN -> WHERE -> GROUP BY -> HAVING -> SELECT -> DISTINCT -> ORDER BY -> LIMIT", "Aliases from SELECT aren't usable in WHERE"),
    ("WHERE vs HAVING", "WHERE filters rows before grouping; HAVING filters groups after aggregation", "Never put aggregate conditions in WHERE"),
    ("UNION vs UNION ALL", "UNION deduplicates (slower); UNION ALL keeps all rows (faster)", "Column counts and compatible types must match"),
    ("JOIN Comparison", "INNER (matches), LEFT (all left), RIGHT (all right), FULL (both), CROSS (Cartesian)", "Filtering LEFT JOIN right-table in WHERE turns it into INNER"),
    ("Ranking Functions", "ROW_NUMBER (unique), RANK (gaps on ties), DENSE_RANK (no gaps on ties)", "Always specify ORDER BY inside OVER()"),
    ("Subquery vs CTE", "CTE (WITH) improves readability & reuse; correlated subqueries run per outer row", "Prefer EXISTS over NOT IN when NULLs exist"),
    ("Date Functions", "DATE_TRUNC / FORMAT / DATEDIFF / DATE_SUB / INTERVAL", "Watch out for timezone & inclusive end-of-day timestamps"),
]
for idx, rdata in enumerate(cheat_rows, start=5):
    for c_idx, val in enumerate(rdata, start=1):
        c = ws_cheat.cell(idx, c_idx, val)
        c.font, c.border = body_font, cell_border
        c.alignment = Alignment(vertical="center", wrap_text=True)
    ws_cheat.row_dimensions[idx].height = 30
for i, w in enumerate([26, 52, 42], start=1):
    ws_cheat.column_dimensions[get_column_letter(i)].width = w
ws_cheat.freeze_panes = "A5"

# Sheet 5: Progress Dashboard
ws_dash = wb.create_sheet("Progress Dashboard")
style_banner(ws_dash, "SQL Progress Dashboard", "Auto-updating KPIs via COUNTIF / COUNTIFS formulas", 4)

kpis = [
    ("Total Questions", f"=COUNTA('SQL Problem Tracker'!D{start_row}:D{end_row})"),
    ("Completed Questions", f"=COUNTIF('SQL Problem Tracker'!I{start_row}:I{end_row},\"Completed\")"),
    ("In Progress Questions", f"=COUNTIF('SQL Problem Tracker'!I{start_row}:I{end_row},\"In Progress\")"),
    ("Not Started Questions", f"=COUNTIF('SQL Problem Tracker'!I{start_row}:I{end_row},\"Not Started\")"),
    ("Completion %", "=IF(B5=0,0,B6/B5)"),
]
for idx, (label, formula) in enumerate(kpis, start=5):
    ws_dash.cell(idx, 1, label).font = Font(name="Calibri", size=11, bold=True)
    c = ws_dash.cell(idx, 2, formula)
    c.font = Font(name="Calibri", size=11, bold=True, color=NAVY_DARK)
    if label == "Completion %":
        c.number_format = "0.0%"

# Difficulty breakdown
diff_headers = ["Difficulty", "Total", "Completed", "Completion %"]
for c_idx, h in enumerate(diff_headers, start=1):
    cell = ws_dash.cell(12, c_idx, h)
    cell.font, cell.fill, cell.border = header_font, header_fill, cell_border

for i, diff in enumerate(["Easy", "Medium", "Hard"], start=13):
    ws_dash.cell(i, 1, diff).border = cell_border
    t_cell = ws_dash.cell(i, 2, f"=COUNTIF('SQL Problem Tracker'!$F${start_row}:$F${end_row},A{i})")
    c_cell = ws_dash.cell(i, 3, f"=COUNTIFS('SQL Problem Tracker'!$F${start_row}:$F${end_row},A{i},'SQL Problem Tracker'!$I${start_row}:$I${end_row},\"Completed\")")
    p_cell = ws_dash.cell(i, 4, f"=IF(B{i}=0,0,C{i}/B{i})")
    p_cell.number_format = "0.0%"
    for cell in (t_cell, c_cell, p_cell):
        cell.border = cell_border

# Level-wise completion
lvl_headers = ["Level", "Total", "Completed", "Completion %"]
for c_idx, h in enumerate(lvl_headers, start=1):
    cell = ws_dash.cell(17, c_idx, h)
    cell.font, cell.fill, cell.border = header_font, header_fill, cell_border

levels = ["Beginner", "Basic", "Intermediate", "Advanced", "Interview"]
for i, lvl in enumerate(levels, start=18):
    ws_dash.cell(i, 1, lvl).border = cell_border
    t_cell = ws_dash.cell(i, 2, f"=COUNTIF('SQL Problem Tracker'!$B${start_row}:$B${end_row},A{i})")
    c_cell = ws_dash.cell(i, 3, f"=COUNTIFS('SQL Problem Tracker'!$B${start_row}:$B${end_row},A{i},'SQL Problem Tracker'!$I${start_row}:$I${end_row},\"Completed\")")
    p_cell = ws_dash.cell(i, 4, f"=IF(B{i}=0,0,C{i}/B{i})")
    p_cell.number_format = "0.0%"
    for cell in (t_cell, c_cell, p_cell):
        cell.border = cell_border

# Data bars on completion %
ws_dash.conditional_formatting.add(
    "D13:D15",
    DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="2C5282")
)
ws_dash.conditional_formatting.add(
    "D18:D22",
    DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="166534")
)

chart = BarChart()
chart.title = "Completed Problems by Level"
chart.y_axis.title = "Questions"
chart.x_axis.title = "Level"
data_ref = Reference(ws_dash, min_col=3, min_row=17, max_row=22)
cats_ref = Reference(ws_dash, min_col=1, min_row=18, max_row=22)
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats_ref)
chart.legend = None
ws_dash.add_chart(chart, "F5")

for i, w in enumerate([26, 14, 14, 16], start=1):
    ws_dash.column_dimensions[get_column_letter(i)].width = w

wb.save("SQL_Complete_Interview_Roadmap.xlsx")
print("Saved SQL_Complete_Interview_Roadmap.xlsx")
