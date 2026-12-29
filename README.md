# 📘Excel

## 📑Table of Contents
- [📘Row, Column and Cell.](#row-column-and-cell)
- [📘Number of rows and columns:](#number-of-rows-and-columns)
- [📘Range of Cells:](#range-of-cells)
- [📘Formula Bar:](#formula-bar)
- [📘Worksheet (Sheet):](#worksheet-sheet)
- [📘Fill Handle:](#fill-handle)
- [📘Essential Formula:](#essential-formula)
- [📘IF function:](#if-function)
  - [📘IF with AND &amp; OR :](#if-with-and--or-)
  - [📘IF AND:](#if-and)
  - [📘IF OR:](#if-or)
- [📘Nested IF And IFS Function:](#nested-if-and-ifs-function)
  - [📘IF:](#if)
  - [📘IFS Function:](#ifs-function)
- [📘Conditional Formatting:](#conditional-formatting)
  - [📘Types of Conditional Formatting:](#types-of-conditional-formatting)
  - [📘1. Highlight Cells Rules](#1-highlight-cells-rules)
  - [📘2. Top/Bottom Rules](#2-topbottom-rules)
  - [📘3. Data Bars](#3-data-bars)
  - [📘4. Color Scales](#4-color-scales)
  - [📘5. Icon Sets](#5-icon-sets)
  - [📘6. Formula-Based Conditional Formatting:](#6-formula-based-conditional-formatting)
- [📘Sorting in Excel:](#sorting-in-excel)
  - [📘Use of Sorting](#use-of-sorting)
  - [📘Types of Sorting:](#types-of-sorting)
  - [📘A. Ascending Order](#a-ascending-order)
  - [📘B. Descending Order](#b-descending-order)
  - [📘C. Custom Sort](#c-custom-sort)
  - [📘D. Sort by Cell Color](#d-sort-by-cell-color)
  - [📘E. Sort by Font Color](#e-sort-by-font-color)
  - [📘F. Sort by Icons](#f-sort-by-icons)
- [📘Filtering in Excel:](#filtering-in-excel)
  - [📘Use Of Filters:](#use-of-filters)
  - [📘Types of Filter:](#types-of-filter)
  - [📘1. Number Filters:](#1-number-filters)
  - [📘2. Text Filters:](#2-text-filters)
  - [📘3. Date Filters:](#3-date-filters)
  - [📘4.Filter by Color](#4filter-by-color)
  - [📘Multiple Filters](#multiple-filters)
- [📘Data Validation:](#data-validation)
  - [📘Advantages of Data Validation](#advantages-of-data-validation)
  - [📘1. Settings Tab:](#1-settings-tab)
  - [📘2. Input Message Tab:](#2-input-message-tab)
  - [📘3. Error Alert Tab:](#3-error-alert-tab)
  - [📘A. Stop (Red Icon)](#a-stop-red-icon)
  - [📘B. Warning (Yellow Icon)](#b-warning-yellow-icon)
  - [📘C. Information (Blue Icon)](#c-information-blue-icon)
- [📘Remove Duplicates :](#remove-duplicates-)
- [📘Flash Fill:](#flash-fill)
- [📘Text to Columns:](#text-to-columns)
  - [📘Types of Text to Columns:](#types-of-text-to-columns)
  - [📘1. Delimited (Most Common)](#1-delimited-most-common)
  - [📘2. Fixed Width](#2-fixed-width)
- [📘SUMIF():](#sumif)
  - [📘wildcards character:](#wildcards-character)
- [📘SUMIFS():](#sumifs)
- [📘COUNT()](#count)
- [📘COUNTA():](#counta)
- [📘COUNTBLANK()](#countblank)
  - [📘Summary:](#summary)
- [📘COUNTIF()](#countif)
- [📘COUNTIFS():](#countifs)
- [📘AVERAGEIF()](#averageif)
- [📘AVERAGEIFS()](#averageifs)
- [📘LEFT()](#left)
- [📘RIGHT()](#right)
- [📘MID()](#mid)
- [📘FIND()](#find)
- [📘REPT():](#rept)
- [📘SUBSTITUTE():](#substitute)
- [📘Cell Reference:](#cell-reference)
  - [📘1. Relative Reference](#1-relative-reference)
  - [📘2. Absolute Reference:](#2-absolute-reference)
  - [📘3. Mixed Reference:](#3-mixed-reference)
- [📘INDEX:](#index)
- [📘MATCH:](#match)
- [📘FREQUENCY](#frequency)
- [📘LOOKUP](#lookup)
- [📘VLOOKUP](#vlookup)
  - [📘Limitations of VLOOKUP:-](#limitations-of-vlookup-)
- [📘IFERROR()](#iferror)
- [📘Nested VLOOKUP:](#nested-vlookup)
- [📘CHOOSE()](#choose)
- [📘XLOOKUP](#xlookup)
- [📘HLOOKUP](#hlookup)
  - [📘Limitations of HLOOKUP:-](#limitations-of-hlookup-)
- [📘Essential Formulas](#essential-formulas)
- [📘IF Function](#if-function-1)
- [📘IF with AND &amp; OR](#if-with-and--or)
- [📘Nested IF](#nested-if)
- [📘IFS Function](#ifs-function-1)
- [📘Conditional Formatting](#conditional-formatting-1)
- [📘Sorting](#sorting)
- [📘Filtering](#filtering)
- [📘Data Validation](#data-validation-1)
- [📘Remove Duplicates](#remove-duplicates)
- [📘Flash Fill](#flash-fill-1)
- [📘Text to Columns](#text-to-columns-1)
- [📘SUMIF](#sumif-1)
- [📘SUMIFS](#sumifs-1)
- [📘COUNTIF](#countif-1)
- [📘COUNTIFS](#countifs-1)
- [📘AVERAGEIF](#averageif-1)
- [📘AVERAGEIFS](#averageifs-1)
- [📘FREQUENCY](#frequency-1)
- [📘LOOKUP](#lookup-1)
- [📘VLOOKUP](#vlookup-1)
- [📘IFERROR](#iferror-1)
- [📘Nested VLOOKUP](#nested-vlookup-1)
- [📘XLOOKUP](#xlookup-1)
- [📘HLOOKUP](#hlookup-1)
- [📘dashboard showing:](#dashboard-showing)

Microsoft Excel is a spreadsheet program used to organize data, calculate numbers, create reports, charts, budgets, attendance sheets, invoices, and much more.

Excel is like a smart digital notebook made of rows and columns.

## 📘Row, Column and Cell.

- Row:  
  A row is a horizontal arrangement of cells in a worksheet. Rows are identified by numbers such as 1, 2, 3, etc.

- Column:  
  A column is a vertical arrangement of cells in a worksheet.  Columns are identified by letters such as A, B, C, etc.

- Cell:  
  A cell is the intersection point of a row and a column where data can be entered, stored, or edited. Each cell has a unique address, such as A1 or B5.

## 📘Number of rows and columns:

- Excel 2007 and later (including Excel 2010, 2013, 2016, 2019, 2021, and Microsoft 365):

    - Rows: 1,048,576    Ctrl + ↓

    - Columns: 16,384    Ctrl + →

    - Columns are labeled from A to XFD

- Excel 2003 and earlier:

    - Rows: 65,536

    - Columns: 256

    - Columns are labeled from A to IV

## 📘Range of Cells:

A range is a group of two or more selected cells in a worksheet. A range is identified by the addresses of the first and last cells separated by a colon (:).

Example:

A1:C3 → all cells from column A to C and row 1 to 3

## 📘Formula Bar:

The formula bar is a bar located above the worksheet area that displays the contents or formula of the active cell. It is used to enter, edit, and view data or formulas in a cell.

f2 → Edit Active Cell

## 📘Worksheet (Sheet):

A worksheet, commonly called a sheet, is a single  spreadsheet page in an Excel workbook where data is entered, organized, and analyzed using rows and columns.

Each workbook can contain multiple worksheets, and every worksheet works independently.

Shift + F11 →  Insert a new worksheet

## 📘Fill Handle:

- Fill Handle is a small square box at the bottom-right corner of a selected cell.

- Select any cell → look at the bottom-right corner

You will see a small + (plus sign) → that is the fill handle

- Basically a Fill Handle is a tool to quickly copy data, formulas, or patterns by dragging.

Examples:

- Numbers: 1, 2 → becomes 3, 4, 5…

- Days: Monday → Tuesday, Wednesday…

- Months: January → February, March…

## 📘Essential Formula:

- SUM → Total

- AVERAGE → Mean value

- MAX → Highest value

- MIN → Lowest value

- IF → Decision (Pass/Fail)

- COUNT → Count numbers

## 📘IF function:

IF formula is used to check a condition and return one value if true and another value if false.

Syntax:

```excel
=IF(logical_test, value_if_true, value_if_false)
```

### 📘IF with AND &amp; OR :

### 📘IF AND:

Syntax:

```excel
=IF(AND(condition1, condition2), value_if_true, value_if_false)
```

Example:

```excel
=IF(AND(C2>=35,D2>=35,E2>=35),"Pass","Fail")
```

### 📘IF OR:

Syntax:

```excel
=IF(OR(condition1, condition2), value_if_true, value_if_false)
```

Example:

```excel
=IF(OR(C2<35,D2<35,E2<35),"Fail","Pass")
```

AND in IF → All conditions must be true to get TRUE result

OR in IF → Any one condition true gives TRUE result

## 📘Nested IF And IFS Function:

### 📘IF:

A Nested IF means putting one IF function inside another IF.

Syntax:

```excel
=IF(condition1, value_if_true, IF(condition2, value_if_true, value_if_false))
```

### 📘IFS Function:

IFS is a simpler and cleaner alternative for multiple conditions.

Syntax

```excel
=IFS(condition1, result1, condition2, result2,condition3, result3)
```

## 📘Conditional Formatting:

Conditional Formatting is a feature that automatically changes the appearance of cells based on conditions or rules.

- Highlight high or low values

- Find duplicates

- Color overdue dates

- Create dynamic reports

Home → Conditional Formatting

### 📘Types of Conditional Formatting:

### 📘1. Highlight Cells Rules

Used to highlight cells based on value conditions.

Options Include

- Greater Than

- Less Than

- Between

- Equal To

- Text that Contains

- Date Occurring

- Duplicate Values

### 📘2. Top/Bottom Rules

Used to identify highest or lowest values.

Options

- Top 10 Items

- Top 10%

- Bottom 10 Items

- Above Average

- Below Average

### 📘3. Data Bars

Shows colored bars inside cells.

Useful for comparing values visually.

Example

Sales:

100

500

900

Larger numbers show longer bars.

### 📘4. Color Scales

Applies colors based on value intensity.

Example:

- Green = High

- Yellow = Medium

- Red = Low

Useful for dashboards and reports.

### 📘5. Icon Sets

Displays icons based on values.

Examples:

- Arrows

- Traffic lights

- Stars

- Ratings

Example

- Green arrow ↑ = High sales

- Yellow → = Average

- Red ↓ = Low sales

### 📘6. Formula-Based Conditional Formatting:

The most powerful method.

You can use formulas to format cells dynamically.

## 📘Sorting in Excel:

Sorting means arranging your data in a specific order so it becomes easier to read, analyze, and find information.

Sorting is like organizing books on a shelf:

- By title (A to Z)

- By author name

- By publication year

- By price

We will find Sorting option in Data Tab

### 📘Use of Sorting

- Find information quickly

- Arrange records neatly

- Identify highest and lowest values

- Analyze large datasets

- Prepare reports

Examples:

1. Sort employees by salary

2. Sort students by marks

3. Sort products by price

4. Sort dates from oldest to newest

Main types:

- Ascending → A to Z, Smallest to Largest, Oldest to Newest

- Descending → Z to A, Largest to Smallest, Newest to Oldest

Always select the entire dataset and ensure your table has headers before sorting.

Important:

In Custom Sorting Always Keep Headers tick on.

If the header is mixed with data, sorting becomes confusing.

### 📘Types of Sorting:

### 📘A. Ascending Order

Arranges data from smallest to largest.

For Text

- A → Z

For Numbers

- Smallest → Largest

For Dates

- Oldest → Newest

### 📘B. Descending Order

Arranges data from largest to smallest.

For Text

- Z → A

For Numbers

- Largest → Smallest

For Dates

- Newest → Oldest

### 📘C. Custom Sort

Custom Sort allows sorting based on multiple columns.

### 📘D. Sort by Cell Color

Excel can sort based on cell colors.

### 📘E. Sort by Font Color

You can sort based on text color.

### 📘F. Sort by Icons

Excel can sort based on these icons.

## 📘Filtering in Excel:

Filtering is a feature in Excel that displays only the records that meet a specific condition and temporarily hides all other records.

Filtering does not delete any data. It only hides unwanted records.

Example:

Imagine you have a class of 100 students, but you only want to see students from Grade 10. Instead of reading all 100 names, you use a filter to display only the Grade 10 students.

Steps to Apply Filter;

Step 1

Select any cell or Whole Data in the data table.

Step 2

Click the Data tab.

Step 3

Click Filter.

Small drop-down arrows will appear in each column heading.

Shortcut: Ctrl+Shift+L  (On/Off)

### 📘Use Of Filters:

Filters help you:

- Find information quickly

- Analyze large datasets

- Save time

- Reduce scrolling

- Focus on specific records

### 📘Types of Filter:

### 📘1. Number Filters:

Options include:

- Equals

- Greater Than

- Less Than

- Between

- Top 10

- Above Average

- Below Average

### 📘2. Text Filters:

Options include:

- Equals

- Does Not Equal

- Begins With

- Ends With

- Contains

- Does Not Contain

### 📘3. Date Filters:

Options include:

- Today

- Yesterday

- This Week

- This Month

- Next Month

- Between

- Before

- After

### 📘4.Filter by Color

Suppose some cells are highlighted.

You can filter:

- Cell Color

- Font Color

- Icon Color (if using conditional formatting)

### 📘Multiple Filters

You can filter several columns at once.

| Sort | Filter |
| --- | --- |
| Rearranges data | Hides unwanted rows |
| Changes row order | Keeps row order |
| Example: A to Z | Example: Show only Mumbai |

## 📘Data Validation:

Data Validation in Excel is a feature that helps you control what users can enter into a cell. It prevents incorrect data, reduces errors, and makes worksheets more reliable.

- If the entered data is correct → Excel accepts it.

- If the entered data is incorrect → Excel shows an error message.

Select the cell(s) → Go to the Data tab →Click Data Validation.

### 📘Advantages of Data Validation

- Reduces typing mistakes.

- Saves time with drop-down lists.

- Improves data accuracy.

### 📘1. Settings Tab:

This is where you decide what type of data is allowed.

The Allow dropdown contains several options.

| Validation Type | Purpose | Example |
| --- | --- | --- |
| Any Value | No restriction | Any text or number |
| Whole Number | Only integers | Age: 18–60 |
| Decimal | Numbers with decimals | Price: 99.99 |
| List | Drop-down choices | HR, Sales, IT |
| Date | Restrict dates | Only dates in 2026 |
| Time | Restrict times | 9:00 AM–6:00 PM |
| Text Length | Limit characters | 10-digit phone number |
| Custom | Formula-based rules | Only unique values |

### 📘2. Input Message Tab:

This message appears when the user selects the cell.

It provides instructions before data is entered.

This helps prevent mistakes.

### 📘3. Error Alert Tab:

This message appears if the user enters invalid data.

There are three alert styles.

### 📘A. Stop (Red Icon)

Strictest option.

Excel does not allow invalid data.

The user must correct it.

### 📘B. Warning (Yellow Icon)

Excel warns the user but allows them to continue if they choose.

### 📘C. Information (Blue Icon)

Excel only informs the user.

It does not prevent entry.

## 📘Remove Duplicates :

Remove Duplicates is an Excel feature that finds and deletes repeated (duplicate) data, keeping only the first occurrence.

Data Tab → Data Tools Group → Remove Duplicates

## 📘Flash Fill:

Flash Fill is an Excel feature that automatically fills data by recognizing a pattern.

You only need to give Excel one or two examples, and it figures out the pattern and fills the remaining cells.

Go to:

Data Tab → Data Tools Group → Flash Fill

Keyboard Shortcut:   Ctrl + E

## 📘Text to Columns:

Text to Columns is an Excel feature that splits the data in one column into two or more columns.

It separates data based on a delimiter (such as a comma, space, or hyphen) or by a fixed width.

Go to:

Data Tab → Data Tools Group → Text to Columns

### 📘Types of Text to Columns:

Excel provides two options:

### 📘1. Delimited (Most Common)

Splits data using a character such as:

- Space

- Comma (,)

- Tab

- Semicolon (;)

- Hyphen (-)

- Any custom character

### 📘2. Fixed Width

Splits data at specific character positions instead of using a delimiter.

## 📘SUMIF():

The SUMIF function in Microsoft Excel is used to add (sum) numbers only when a specific condition is met.

Syntax:

```excel
=SUMIF(range, criteria, [sum_range])
```

range → The cells where Excel checks the condition.

criteria → The condition that must be true.

sum\_range  → The cells whose values will be added if the condition is true. (Optional)

### 📘wildcards character:

In Excel, wildcards are special characters used in functions like SUMIF(), COUNTIF(), AVERAGEIF(), SUMIFS(), etc., to match text patterns instead of exact text.

3 wildcard characters.

| Wildcard | Meaning | Example |
| --- | --- | --- |
| \* | Any number of characters (including none) | "A\*" |
| ? | Exactly one character | "E00?" |
| \~ | Escapes a wildcard (\* or ?) so Excel treats it as a normal character | "\*\~\*\*" |

| Condition | Example Formula | Purpose |
| --- | --- | --- |
| Equal to Text | =SUMIF(C2:C21,"Sales",H2:H21) | Sum Bonus of Sales department |
| Equal to Number | =SUMIF(I2:I21,2,G2:G21) | Sum Salary where Leave Days = 2 |
| Greater Than | =SUMIF(F2:F21,"&gt;60000") | Sum Actual Sales &gt; 60000 |
| Less Than | =SUMIF(H2:H21,"&lt;5000") | Sum Bonus &lt; 5000 |
| Greater Than or Equal To | =SUMIF(G2:G21,"&gt;=80000") | Sum Salary ≥ 80000 |
| Less Than or Equal To | =SUMIF(I2:I21,"&lt;=2") | Sum Leave Days ≤ 2 |
| Not Equal To | =SUMIF(C2:C21,"&lt;&gt;Finance",H2:H21) | Sum Bonus except Finance |
| Cell Reference | =SUMIF(C2:C21,O16,G2:G21) | Sum Salary based on value in O16 |
| Comparison with Cell | =SUMIF(G2:G21,"&gt;"&amp;O18) | Sum Salary greater than O18 |
| Starts With | =SUMIF(B2:B21,"A\*",G2:G21) | Sum Salary whose Names starting with A |
| Ends With | =SUMIF(C2:C21,"\*es",H2:H21) | Sum Bonus whose Departments ending with "es" |
| Contains | =SUMIF(B2:B21,"\*ra\*",G2:G21) | Sum Salary Whose Names containing "ra" |
| One Character | =SUMIF(A2:A21,"E00?",G2:G21) | Sum Salary whose Employee IDs E001–E009 |
| Escape Wildcard | =SUMIF(J2:J21,"Yes\~\*",I2:I21) | Sum Leave Days Whose Match literal match with  ”Yes\*” |

## 📘SUMIFS():

The SUMIFS function in Microsoft Excel is used to add (sum) numbers only when one or more conditions are met. SUMIFS() can check multiple criteria.

Syntax:

```excel
=SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2], [criteria2], ...)
```

- sum\_range → The cells whose values will be added.

- criteria\_range1 → The cells where Excel checks the first condition.

- criteria1 → The first condition that must be true.

- criteria\_range2 → The cells where Excel checks the second condition. (Optional)

- criteria2 → The second condition. (Optional)

Note: In SUMIFS(), sum\_range comes first, unlike SUMIF().

| Condition | Example Formula | Purpose |
| --- | --- | --- |
| Two Text Conditions | =SUMIFS(H2:H21,C2:C21,"Sales",D2:D21,"West") | Sum Bonus of Sales department in West region |
| Text + Number | =SUMIFS(G2:G21,C2:C21,"IT",I2:I21,2) | Sum Salary of IT employees with 2 leave days |
| Greater Than | =SUMIFS(F2:F21,F2:F21,"&gt;60000",C2:C21,"Sales") | Sum Actual Sales greater than 60000 for Sales department |
| Less Than | =SUMIFS(H2:H21,H2:H21,"&lt;5000",D2:D21,"North") | Sum Bonus less than 5000 in North region |
| Greater Than or Equal To | =SUMIFS(G2:G21,G2:G21,"&gt;=80000",C2:C21,"IT") | Sum Salary ≥ 80000 for IT department |
| Less Than or Equal To | =SUMIFS(I2:I21,I2:I21,"&lt;=2",J2:J21,"Yes\*") | Sum Leave Days for verified employees with leave ≤ 2 |
| Not Equal To | =SUMIFS(H2:H21,C2:C21,"&lt;&gt;Finance",D2:D21,"East") | Sum Bonus in East region except Finance department |
| Cell Reference | =SUMIFS(G2:G21,C2:C21,O20,D2:D21,P20) | Sum Salary based on Department (O2) and Region (P2) |
| Comparison with Cell | =SUMIFS(G2:G21,G2:G21,"&gt;"&amp;O22,C2:C21,"Sales") | Sum Salary greater than value in O22 for Sales department |
| Starts With | =SUMIFS(G2:G21,B2:B21,"A\*",C2:C21,"Sales") | Sum Salary of Sales employees whose names start with A |
| Ends With | =SUMIFS(H2:H21,C2:C21,"\*es",D2:D21,"West") | Sum Bonus of West region departments ending with "es" |
| Contains | =SUMIFS(G2:G21,B2:B21,"\*ra\*",D2:D21,"West") | Sum Salary of West region employees whose names contain "ra" |
| One Character | =SUMIFS(G2:G21,A2:A21,"E00?",C2:C21,"HR") | Sum Salary of HR employees with IDs E001–E009 |
| Escape Wildcard | =SUMIFS(B2:B10,A2:A10,"Yes\~\*",C2:C10,"Sales") | Match the literal text "Yes\*" and sum corresponding values |
| Blank Cells | =SUMIFS(H2:H21,J2:J21,"") | Sum Bonus where Email Verified is blank |
| Non-Blank Cells | =SUMIFS(H2:H21,J2:J21,"&lt;&gt;") | Sum Bonus where Email Verified is not blank |
| Between Two Numbers | =SUMIFS(F2:F21,F2:F21,"&gt;=50000",F2:F21,"&lt;=80000") | Sum Actual Sales between 50000 and 80000 |
| Multiple Departments (using separate formulas) | =SUMIFS(H2:H21,C2:C21,"Sales")+SUMIFS(H2:H21,C2:C21,"IT") | Sum Bonus of Sales and IT departments |

## 📘COUNT()

The COUNT function counts only numeric values in a range. It ignores text, blank cells, logical values (TRUE/FALSE), and errors.

Syntax

```excel
=COUNT(value1, [value2], ...)
```

- value1 → First cell, range, or value to count.

- value2 → (Optional) Additional cells, ranges, or values.

## 📘COUNTA():

The COUNTA function counts all non-empty cells.

It counts:

- Numbers

- Text

- Dates

- TRUE/FALSE

- Errors

- Formulas returning values

It ignores only blank cells.

Syntax

```excel
=COUNTA(value1,[value2],...)
```

## 📘COUNTBLANK()

The COUNTBLANK function counts the number of blank cells in a range.

Syntax

```excel
=COUNTBLANK(range)
```

### 📘Summary:

|  |  |
| --- | --- |
| COUNTIF | Cells matching one condition |
| COUNTIFS | Cells matching multiple conditions |
| COUNT | Numbers only |
| COUNTA | All non-empty cells |
| COUNTBLANK | Blank cells |
|  |  |

## 📘COUNTIF()

The COUNTIF function counts cells that meet one condition.

Syntax:

```excel
=COUNTIF(range,criteria)
```

- range → Cells where Excel checks the condition.

- criteria → Condition to count.

| Condition | Example Formula | Purpose |
| --- | --- | --- |
| Equal to Text | =COUNTIF(C2:C21,"Sales") | Count Sales department employees |
| Equal to Number | =COUNTIF(I2:I21,2) | Count employees with 2 leave days |
| Greater Than | =COUNTIF(F2:F21,"&gt;60000") | Count Actual Sales greater than 60000 |
| Less Than | =COUNTIF(H2:H21,"&lt;5000") | Count Bonus less than 5000 |
| Greater Than or Equal To | =COUNTIF(G2:G21,"&gt;=80000") | Count Salary &gt;=80000 |
| Less Than or Equal To | =COUNTIF(I2:I21,"&lt;=2") | Count Leave Days &lt;= 2 |
| Not Equal To | =COUNTIF(C2:C21,"&lt;&gt;Finance") | Count all except Finance |
| Cell Reference | =COUNTIF(C2:C21,O16) | Count based on value in O16 |
| Comparison with Cell | =COUNTIF(G2:G21,"&gt;"&amp;O18) | Count Salary greater than O18 |
| Starts With | =COUNTIF(B2:B21,"A\*") | Count names starting with A |
| Ends With | =COUNTIF(C2:C21,"\*es") | Count departments ending with "es" |
| Contains | =COUNTIF(B2:B21,"\*ra\*") | Count names containing "ra" |
| One Character | =COUNTIF(A2:A21,"E00?") | Count Employee IDs E001–E009 |
| Escape Wildcard | =COUNTIF(J2:J21,"Yes\~\*") | Count cells containing the literal text "Yes\*" |

## 📘COUNTIFS():

The COUNTIFS function counts cells that satisfy multiple conditions.

All conditions must be TRUE.

Syntax:

```excel
=COUNTIFS(criteria_range1,criteria1,
          criteria_range2,criteria2,...)
```

- criteria\_range1 → First range.

- criteria1 → First condition.

- Additional ranges and conditions can be added.

| Condition | Example Formula | Purpose |
| --- | --- | --- |
| Two Text Conditions | =COUNTIFS(C2:C21,"Sales",D2:D21,"West") | Count employees in Sales department and West region |
| Text + Number | =COUNTIFS(C2:C21,"IT",I2:I21,2) | Count IT employees with 2 leave days |
| Greater Than | =COUNTIFS(F2:F21,"&gt;60000",C2:C21,"Sales") | Count Sales employees whose Actual Sales are greater than 60000 |
| Less Than | =COUNTIFS(H2:H21,"&lt;5000",D2:D21,"North") | Count North region employees whose Bonus is less than 5000 |
| Greater Than or Equal To | =COUNTIFS(G2:G21,"&gt;=80000",C2:C21,"IT") | Count IT employees whose Salary is ≥ 80000 |
| Less Than or Equal To | =COUNTIFS(I2:I21,"&lt;=2",J2:J21,"Yes\*") | Count verified employees with Leave Days ≤ 2 |
| Not Equal To | =COUNTIFS(C2:C21,"&lt;&gt;Finance",D2:D21,"East") | Count East region employees except Finance department |
| Cell Reference | =COUNTIFS(C2:C21,O16,D2:D21,P16) | Count employees based on Department (O16) and Region (P16) |
| Starts With | =COUNTIFS(B2:B21,"A\*",C2:C21,"Sales") | Count Sales employees whose names start with A |
| Ends With | =COUNTIFS(C2:C21,"\*es",D2:D21,"West") | Count West region employees whose Department ends with "es" |
| Contains | =COUNTIFS(B2:B21,"\*ra\*",D2:D21,"West") | Count West region employees whose names contain "ra" |
| One Character | =COUNTIFS(A2:A21,"E00?",C2:C21,"HR") | Count HR employees with Employee IDs E001–E009 |
| Escape Wildcard | =COUNTIFS(J2:J21,"Yes\~\*",C2:C21,"Sales") | Count Sales employees whose Email Verified value is the literal text "Yes\*” |

## 📘AVERAGEIF()

The AVERAGEIF function calculates the average of cells that meet one condition.

Syntax:

```excel
=AVERAGEIF(range,criteria,[average_range])
```

- range → Cells where Excel checks the condition.

- criteria → Condition to evaluate.

- average\_range → Cells whose values will be averaged. (If omitted, Excel averages the range itself.)

| Condition | Example Formula | Purpose |
| --- | --- | --- |
| Equal to Text | =AVERAGEIF(C2:C21,"Sales",F2:F21) | Average Actual Sales of Sales department employees |
| Equal to Number | =AVERAGEIF(I2:I21,2,G2:G21) | Average Salary of employees with 2 leave days |
| Greater Than | =AVERAGEIF(F2:F21,"&gt;60000",H2:H21) | Average Bonus where Actual Sales are greater than 60000 |
| Less Than | =AVERAGEIF(H2:H21,"&lt;5000",G2:G21) | Average Salary where Bonus is less than 5000 |
| Greater Than or Equal To | =AVERAGEIF(G2:G21,"&gt;=80000",F2:F21) | Average Actual Sales of employees whose Salary is ≥ 80000 |
| Less Than or Equal To | =AVERAGEIF(I2:I21,"&lt;=2",H2:H21) | Average Bonus of employees with Leave Days ≤ 2 |
| Not Equal To | =AVERAGEIF(C2:C21,"&lt;&gt;Finance",G2:G21) | Average Salary of all departments except Finance |
| Cell Reference | =AVERAGEIF(C2:C21,O16,F2:F21) | Average Actual Sales based on department in O16 |
| Comparison with Cell | =AVERAGEIF(G2:G21,"&gt;"&amp;O18,F2:F21) | Average Actual Sales where Salary is greater than O18 |
| Starts With | =AVERAGEIF(B2:B21,"A\*",F2:F21) | Average Actual Sales of employees whose names start with A |
| Ends With | =AVERAGEIF(C2:C21,"\*es",G2:G21) | Average Salary of departments ending with "es" |
| Contains | =AVERAGEIF(B2:B21,"\*ra\*",F2:F21) | Average Actual Sales of employees whose names contain "ra" |
| One Character | =AVERAGEIF(A2:A21,"E00?",G2:G21) | Average Salary of Employee IDs E001–E009 |
| Escape Wildcard | =AVERAGEIF(J2:J21,"Yes\~\*",F2:F21) | Average Actual Sales where Email Verified contains the literal text "Yes\*" |

## 📘AVERAGEIFS()

The AVERAGEIFS function calculates the average of cells that satisfy multiple conditions.

All conditions must be TRUE.

Syntax:

```excel
=AVERAGEIFS(average_range,
            criteria_range1,criteria1,
            criteria_range2,criteria2,...)
```

- average\_range → Cells to average.

- criteria\_range1 → First range to evaluate.

- criteria1 → First condition.

- Additional ranges and conditions can be added.

| Condition | Example Formula | Purpose |
| --- | --- | --- |
| Two Text Conditions | =AVERAGEIFS(F2:F21,C2:C21,"Sales",D2:D21,"West") | Average Actual Sales of Sales department employees in West region |
| Text + Number | =AVERAGEIFS(G2:G21,C2:C21,"IT",I2:I21,2) | Average Salary of IT employees with 2 leave days |
| Greater Than | =AVERAGEIFS(H2:H21,F2:F21,"&gt;60000",C2:C21,"Sales") | Average Bonus of Sales employees whose Actual Sales are greater than 60000 |
| Less Than | =AVERAGEIFS(G2:G21,H2:H21,"&lt;5000",D2:D21,"North") | Average Salary of North region employees whose Bonus is less than 5000 |
| Greater Than or Equal To | =AVERAGEIFS(F2:F21,G2:G21,"&gt;=80000",C2:C21,"IT") | Average Actual Sales of IT employees whose Salary is ≥ 80000 |
| Less Than or Equal To | =AVERAGEIFS(H2:H21,I2:I21,"&lt;=2",J2:J21,"Yes\*") | Average Bonus of verified employees with Leave Days ≤ 2 |
| Not Equal To | =AVERAGEIFS(G2:G21,C2:C21,"&lt;&gt;Finance",D2:D21,"East") | Average Salary of East region employees except Finance department |
| Cell Reference | =AVERAGEIFS(F2:F21,C2:C21,O16,D2:D21,P16) | Average Actual Sales based on Department (O16) and Region (P16) |
| Starts With | =AVERAGEIFS(F2:F21,B2:B21,"A\*",C2:C21,"Sales") | Average Actual Sales of Sales employees whose names start with A |
| Ends With | =AVERAGEIFS(G2:G21,C2:C21,"\*es",D2:D21,"West") | Average Salary of West region employees whose Department ends with "es" |
| Contains | =AVERAGEIFS(F2:F21,B2:B21,"\*ra\*",D2:D21,"West") | Average Actual Sales of West region employees whose names contain "ra" |
| One Character | =AVERAGEIFS(G2:G21,A2:A21,"E00?",C2:C21,"HR") | Average Salary of HR employees with Employee IDs E001–E009 |
| Escape Wildcard | =AVERAGEIFS(F2:F21,J2:J21,"Yes\~\*",C2:C21,"Sales") | Average Actual Sales of Sales employees whose Email Verified value is the literal text "Yes\*" |

## 📘LEFT()

The LEFT function extracts a specified number of characters from the beginning (left side) of a text string.

Syntax:

```excel
=LEFT(text,[num_chars])
```

- text → The text string to extract from.

- num\_chars → Number of characters to return from the left. (Optional; default is 1.)

## 📘RIGHT()

The RIGHT function extracts a specified number of characters from the end (right side) of a text string.

Syntax:

```excel
=RIGHT(text,[num_chars])
```

- text → The text string to extract from.

- num\_chars → Number of characters to return from the right. (Optional; default is 1.)

## 📘MID()

The MID function extracts a specified number of characters from the middle of a text string.

Syntax:

```excel
=MID(text,start_num,num_chars)
```

- text → The text string.

- start\_num → Position of the first character to extract.

- num\_chars → Number of characters to return.

## 📘FIND()

The FIND function returns the position of the text string.

- It is case-sensitive.

- It does not support wildcards (\* or ?).

Syntax:

```excel
=FIND(find_text,within_text,[start_num])
```

- find\_text → Text to search for.

- within\_text → Text in which to search.

- start\_num → (Optional) Position from which to start searching. Default is 1.

## 📘REPT():

The REPT function in Microsoft Excel is a text function that repeats a specific text or character a given number of times.

Syntax:

```excel
=REPT(text, number_times)
```

## 📘SUBSTITUTE():

The SUBSTITUTE function in Excel is used to replace specific text inside a cell with new text.

Syntax:

```excel
=SUBSTITUTE(text, old_text, new_text, [instance_num])
```

|  |  |
| --- | --- |
| text | The cell or text where you want to make a change |
| old\_text | The text you want to remove/replace |
| new\_text | The replacement text |
| instance\_num (optional) | Which occurrence you want to replace |

## 📘Cell Reference:

A cell reference is the address of a cell in Excel.

There are three types:

1. Relative Reference (A1)

2. Absolute Reference ($A$1)

3. Mixed Reference ($A1 or A$1)

### 📘1. Relative Reference

A relative reference changes automatically when you copy a formula to another cell.

Excel assumes:The formula should always use the cells in the same relative position.

### 📘2. Absolute Reference:

An absolute reference never changes, even when you copy the formula.

It uses dollar signs ($).

Example:=$A$1

The $ tells Excel:

Always use this exact cell.

Shortcut:- Press F4

### 📘3. Mixed Reference:

A mixed reference is a combination of relative and absolute references.

It means:

- One part of the cell reference is locked

- The other part can change

A mixed reference uses only one dollar sign ($).

There are two types:

1. Column Locked → $A1

2. Row Locked → A$1

In $A1:

- $A → Column A is fixed (locked)

- 1 → Row number can change

## 📘INDEX:

The INDEX function returns a value from a table based on its row and column number.

Syntax:

```excel
=INDEX(array, row_num, [column_num])
```

- array = the range containing data

- row\_num = row number inside the range

- column\_num = column number inside the range (optional if only one column)

## 📘MATCH:

MATCH finds the position of something in a row or column.

It does not return the value.

It returns the location (position).

Syntax

```excel
=MATCH(lookup_value, lookup_array, [match_type])
```

- lookup\_value = what you're searching for

- lookup\_array = where to search

- match\_type

    - 0 = Exact match (most common)

    - 1 = Less than (sorted ascending)

    - -1 = Greater than (sorted descending)

Usually use 0.

## 📘FREQUENCY

FREQUENCY function in Excel is used to count how many numbers fall within specific ranges (called bins). It is commonly used in statistics, exam result analysis, sales analysis, and age grouping.

Syntax

```excel
=FREQUENCY(data_array, bins_array)
```

- data\_array – The list of numbers you want to analyze.

- bins\_array – The upper limits of the groups (bins).

Excel 365 or Excel 2021:- Enter. The results will spill automatically.

Older versions of Excel :- Ctrl + Shift + Enter.

Example :

- How many students scored 0–40?

- How many scored 41–60?

- How many scored 61–80?

- How many scored 81–100?

Instead of counting manually, the FREQUENCY function does it automatically.

We will create the bins(Upper Limit)

40

60

80

100

Excel counts them like this:

| Result Position | Numbers Counted |
| --- | --- |
| First | ≤40 |
| Second | &gt;40 and ≤60 |
| Third | &gt;60 and ≤80 |
| Fourth | &gt;80 and ≤100 |
| Fifth | &gt;100 |

Note:- There is one extra result. Excel always returns an extra count for values greater than the largest bin.

- If there are 4 bins, Excel returns 5 counts.

- Only the numeric values (10, 20, and 40) are counted.

- Always list bins in ascending order (e.g., 20, 40, 60, 80). Unsorted bins can produce unexpected results.

- FREQUENCY returns an array of counts, not a single value.

## 📘LOOKUP

Excel's LOOKUP functions are used to find a value in one place and return a related value from another place.

Syntax

```excel
=LOOKUP(lookup_value, lookup_vector, result_vector)
```

- lookup\_value → What you want to find.

- lookup\_vector → Where Excel searches.

- result\_vector → What Excel returns.

## 📘VLOOKUP

VLOOKUP stands for Vertical Lookup.

It searches for a value in the first column of a table and returns a value from another column in the same row.

Syntax:

```excel
=VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])
```

- lookup\_value:-The value you want to find.

- table\_array:-The range that contains your data.

- col\_index\_num:-The column number (within the selected table)   from which you want to return a value.

- range\_lookup:-This tells Excel whether you want an exact or approximate match.

FALSE (0) (Recommended):-Finds the exact match.

TRUE (1):-Finds the closest match.

The first column must be sorted in ascending order.

### 📘Limitations of VLOOKUP:-

1. Searches only from left to right.

    - The lookup value must be in the first column of the selected table.

2. Column numbers are fixed.

    - If you insert a new column into the table, the col\_index\_num may need to be updated.

3. Returns only the first matching value.

    - If there are duplicate lookup values, VLOOKUP returns the first one it finds.

## 📘IFERROR()

IFERROR is an Excel function that lets you display a custom value or message instead of an error.

Syntax:

```excel
=IFERROR(value, value_if_error)
```

- value: The formula or expression you want Excel to evaluate.

- value\_if\_error: What Excel should display if the formula returns an error.

## 📘Nested VLOOKUP:

A Nested VLOOKUP means using one VLOOKUP inside another VLOOKUP. The result of the first VLOOKUP becomes the input for the second VLOOKUP.

1. Find some information using the first VLOOKUP.

2. Use that information to find another piece of information with the second VLOOKUP.

Syntax:

```excel
=VLOOKUP( VLOOKUP(FirstLookupValue, FirstTable, ColumnNumber, FALSE), SecondTable, ColumnNumber, FALSE )
```

The inner VLOOKUP retrieves an intermediate value (such as a department ID or product code), and the outer VLOOKUP uses that value to retrieve the final result. This is useful whenever your data is connected through multiple lookup tables.

## 📘CHOOSE()

The CHOOSE() function in Excel lets you pick one value from a list based on a number.

Syntax:

```excel
=CHOOSE(index_num, value1, [value2], [value3], ...)
```

- index\_num → The position of the item you want (1, 2, 3, ...)

- value1 → First option

- value2 → Second option

- value3 → Third option

- You can provide up to 254 values.

## 📘XLOOKUP

XLOOKUP is a modern lookup function in Excel that is more powerful and flexible than VLOOKUP.  
 It searches for a value in one column (or row) and returns the corresponding value from another column (or row).

Syntax:

```excel
=XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])
```

- lookup\_value:- The value you want to find.

- lookup\_array:-The column or row where Excel will search for the lookup value.

- return\_array:-The column or row from which you want the result.

- \[if\_not\_found\] (Optional):-The message or value to display if the lookup value is not found.

- \[match\_mode\] (Optional):-Specifies how Excel matches the lookup value.

| Value | Meaning |
| --- | --- |
| 0 | Exact match (Default) |
| -1 | Exact match or next smaller value |
| 1 | Exact match or next larger value |
| 2 | Wildcard match (\*, ?, \~) |

- \[search\_mode\] (Optional):-Specifies the search direction.

| Value | Meaning |
| --- | --- |
| 1 | Search from first to last (Default) |
| -1 | Search from last to first |
| 2 | Binary search (Ascending sorted data) |
| -2 | Binary search (Descending sorted data) |

| VLOOKUP | XLOOKUP |
| --- | --- |
| Searches only left to right | Searches left, right, up, or down |
| Lookup value must be in the first column | Lookup value can be in any column or row |
| Uses column index number | Uses return array (no column counting) |
| Exact match requires FALSE | Exact match is the default |
| Returns \#N/A if not found | Can display a custom message using if\_not\_found |
| Column insertion may break formulas | Column insertion does not affect formulas |
| Returns only one column | Can return one or multiple columns |

## 📘HLOOKUP

HLOOKUP stands for Horizontal Lookup.

It searches for a value in the first row of a table and returns a value from another row in the same column.

Syntax:

```excel
=HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])
```

lookup\_value:- The value you want to find.

table\_array:- The range that contains your data.

row\_index\_num:- The row number (within the selected table) from which you want to return a value.

range\_lookup:- This tells Excel whether you want an exact or approximate match.

FALSE (0) (Recommended):- Finds the exact match.

TRUE (1):- Finds the closest match.  
 The first row must be sorted in ascending order.

### 📘Limitations of HLOOKUP:-

- Searches only from top to bottom.

- The lookup value must be in the first row of the selected table.

- Row numbers are fixed.

- If you insert a new row into the table, the row\_index\_num may need to be updated.

- Returns only the first matching value.

- If there are duplicate lookup values, HLOOKUP returns the first one it finds.

Raw Data → Data Cleaning → Excel Table → Formulas → PivotTables → PivotCharts → Slicers → Dashboard → Insights

## 📘Essential Formulas

1. Find the total Sales.   – 39262877.5

2. Find the total Profit.   – 6872139.81

3. Find the average Discount.  – 0.250

4. Find the highest Sales.  – 4999.87

5. Find the lowest Profit. – 5.76

## 📘IF Function

1. If Profit &gt; 500, display "High Profit", otherwise "Low Profit".

2. If Discount is greater than 0.30 (30%), display "Heavy Discount", otherwise "Normal Discount".

## 📘IF with AND &amp; OR

1. If Sales &gt; 4000 AND Profit &gt; 800, display "Excellent Order".

2. If Payment Mode is Card OR UPI, display "Digital Payment", otherwise "Cash Payment".

## 📘Nested IF

Classify Profit:

- Above 1000 → Excellent

- 500–1000 → Good

- Below 500 → Average

Classify Discount:

- Above 0.40 → High

- 0.20–0.40 → Medium

- Below 0.20 → Low

## 📘IFS Function

Use IFS to categorize Quantity:

- 1–3 → Small

- 4–6 → Medium

- 7–9 → Large

## 📘Conditional Formatting

1. Highlight Sales greater than ₹4500.

2. Highlight Profit less than ₹200.

3. Highlight duplicate Customer Types.

4. Apply color scales to the Profit column.

## 📘Sorting

1. Sort Sales from highest to lowest.

2. Sort Order Date from oldest to newest.

3. Sort by Region and then by Sales (largest to smallest).

## 📘Filtering

1. Display only Electronics orders.

2. Show only Member customers.

3. Display orders from Bangalore having Profit greater than 700.

## 📘Data Validation

1. Create a dropdown list for Payment Mode.

2. Restrict Discount values between 0 and 0.5.

3. Restrict Quantity between 1 and 10.

## 📘Remove Duplicates

1. Remove duplicate Order IDs.

2. Remove duplicate City names.

## 📘Flash Fill

1. Extract only the numeric part from Order ID (e.g., ORD100001 → 100001).

## 📘Text to Columns

1. Separate Order ID into:

    - ORD

    - 100001

2. Split Order Date into Day, Month and Year.

## 📘SUMIF

1. Calculate total Sales for Electronics.   – 8017582.88

2. Calculate total Profit for Bangalore.  –1149752.99

3. Find total Quantity sold in Grocery. – 15132

## 📘SUMIFS

1. Total Sales where:

    - Region = West

    - Category = Electronics   – 1990544.12

2. Total Profit where:

    - Customer Type = Member

    - Payment Mode = UPI   – 745642.83

3. Total Sales where:

    - City = Pune

    - Category = Clothing  –1274783.22

## 📘COUNTIF

1. Count Electronics orders.

2. Count Member customers.

3. Count orders from Mumbai.

## 📘COUNTIFS

1. Count Clothing orders from Pune.

2. Count Electronics orders with Profit above 500.

3. Count Member customers paying through UPI.

## 📘AVERAGEIF

1. Average Sales for Electronics.

2. Average Profit for Bangalore.

## 📘AVERAGEIFS

1. Average Sales where:

    - Region = East

    - Customer Type = Member

2. Average Profit where:

    - Category = Grocery

    - Payment Mode = Cash

## 📘FREQUENCY

Create frequency bins for Sales:

- 0–1000

- 1001–2000

- 2001–3000

- 3001–4000

- Above 4000

## 📘LOOKUP

1. Find the corresponding Profit for Sales value 3000 using LOOKUP.

## 📘VLOOKUP

1. Retrieve Customer Type using Order ID.

2. Retrieve City using Order ID.

3. Retrieve Sales using Order ID.

## 📘IFERROR

1. Display "Order Not Found" if a VLOOKUP cannot find an Order ID.

## 📘Nested VLOOKUP

1. Based on Order ID, first find Category and then find its GST percentage from another lookup table.

## 📘XLOOKUP

1. Retrieve Sales using Order ID with XLOOKUP.

2. Retrieve Profit using Order ID.

3. Return "Not Found" if Order ID does not exist.

## 📘HLOOKUP

1. Create a small horizontal table containing:

    - Sales

    - Profit

    - Quantity

Retrieve the Profit value using HLOOKUP.

1. Retrieve Quantity using HLOOKUP.

2. Retrieve Sales using HLOOKUP.

## 📘dashboard showing:

- Total Sales

- Total Profit

- Total Orders

- Average Discount

- Best Selling Category (by Sales)

- Highest Profit City

- Sales by Region (Chart)

- Monthly Sales Trend

- Payment Mode Distribution

- Top 5 Profitable Orders
