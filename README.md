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

<strong>Excel is like a smart digital notebook made of rows and columns.</strong>

## 📘Row, Column and Cell.

- <strong>Row:</strong>  
  A row is a <strong>horizontal arrangement of cells </strong>in a worksheet. Rows are identified by numbers such as 1, 2, 3, etc.

- <strong>Column:</strong>  
  A column is a <strong>vertical arrangement of cells </strong>in a worksheet.  Columns are identified by letters such as A, B, C, etc.

- <strong>Cell:</strong>  
  A cell is the <strong>intersection point of a row and a column where data can be entered, stored, or edited</strong>.<strong> Each cell has a unique address, such as A1 or B5.</strong>

## 📘Number of rows and columns:

- <strong>Excel 2007 and later (including Excel 2010, 2013, 2016, 2019, 2021, and Microsoft 365):</strong>

    - Rows: <strong>1,048,576    Ctrl + ↓</strong>

    - Columns: <strong>16,384    Ctrl + →</strong>

    - Columns are labeled from A to XFD

- Excel 2003 and earlier:

    - Rows: 65,536

    - Columns: 256

    - Columns are labeled from A to IV

## 📘Range of Cells:

A range <strong>is a group of two or more selected cells</strong> in a worksheet. A<strong> range is identified by the addresses of the first and last cells separated by a colon (:).</strong>

<strong>Example:</strong>

<strong>A1:C3 → all cells from column A to C and row 1 to 3</strong>

## 📘Formula Bar:

The formula bar is a bar located above the worksheet area that <strong>displays the contents or formula of the active cell. It is used to enter, edit, and view data or formulas in a cell.</strong>

<strong>f2 → </strong>Edit Active Cell

## 📘Worksheet (Sheet):

A worksheet, <strong>commonly called a sheet</strong>, is a single  spreadsheet page in an Excel workbook where data is entered, organized, and analyzed using rows and columns.

<strong>Each workbook can contain multiple worksheets, and every worksheet works independently.</strong>

<strong>Shift + F11 → </strong> Insert a new worksheet

## 📘Fill Handle:

- Fill Handle is a small square box at the bottom-right corner of a selected cell.

- Select any cell → look at the bottom-right corner

You will see a small + (plus sign) → that is the fill handle

- Basically a Fill Handle is <strong>a tool to quickly copy data, formulas, or patterns by dragging.</strong>

<strong>Examples:</strong>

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

<strong>Syntax:</strong>

<strong>

```excel
=IF(logical_test, value_if_true, value_if_false)
```

</strong>

### 📘IF with AND &amp; OR :

### 📘IF AND:

<strong>Syntax:</strong>

<strong>

```excel
=IF(AND(condition1, condition2), value_if_true, value_if_false)
```

</strong>

Example:

<strong>

```excel
=IF(AND(C2>=35,D2>=35,E2>=35),"Pass","Fail")
```

</strong>

### 📘IF OR:

<strong>Syntax:</strong>

<strong>

```excel
=IF(OR(condition1, condition2), value_if_true, value_if_false)
```

</strong>

Example:

<strong>

```excel
=IF(OR(C2<35,D2<35,E2<35),"Fail","Pass")
```

</strong>

<strong>AND in IF</strong> → All conditions must be true to get TRUE result

<strong>OR in IF</strong> → Any one condition true gives TRUE result

## 📘Nested IF And IFS Function:

### 📘IF:

A Nested IF means <strong>putting one IF function inside another IF</strong>.

<strong>Syntax:</strong>

<strong>

```excel
=IF(condition1, value_if_true, IF(condition2, value_if_true, value_if_false))
```

</strong>

### 📘IFS Function:

IFS is a simpler and cleaner alternative for multiple conditions.

<strong>Syntax</strong>

<strong>

```excel
=IFS(condition1, result1, condition2, result2,condition3, result3)
```

</strong>

## 📘Conditional Formatting:

Conditional Formatting <strong>is a feature that automatically changes the appearance of cells based on conditions or rules.</strong>

- Highlight high or low values

- Find duplicates

- Color overdue dates

- Create dynamic reports

<strong>Home → Conditional Formatting</strong>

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

<strong>Example</strong>

Sales:

100

500

900

Larger numbers show longer bars.

### 📘4. Color Scales

<strong>Applies colors based on value intensity.</strong>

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

<strong>Example</strong>

- Green arrow ↑ = High sales

- Yellow → = Average

- Red ↓ = Low sales

### 📘6. Formula-Based Conditional Formatting:

The most powerful method.

You can use formulas to format cells dynamically.

## 📘Sorting in Excel:

Sorting means<strong> arranging your data in a specific order</strong> so it becomes easier to read, analyze, and find information.

Sorting is like organizing books on a shelf:

- By title (A to Z)

- By author name

- By publication year

- By price

<strong>We will find Sorting option in Data Tab</strong>

### 📘Use of Sorting

- Find information quickly

- Arrange records neatly

- Identify highest and lowest values

- Analyze large datasets

- Prepare reports

<strong>Examples:</strong>

1. Sort employees by salary

2. Sort students by marks

3. Sort products by price

4. Sort dates from oldest to newest

<strong>Main types:</strong>

- <strong>Ascending →</strong> A to Z, Smallest to Largest, Oldest to Newest

- <strong>Descending → </strong>Z to A, Largest to Smallest, Newest to Oldest

<strong>Always select the entire dataset and ensure your table has headers before sorting.</strong>

<strong>Important:</strong>

In Custom Sorting Always Keep Headers tick on.

If the header is mixed with data, sorting becomes confusing.

### 📘Types of Sorting:

### 📘A. Ascending Order

Arranges data from smallest to largest.

<strong>For Text</strong>

- A → Z

<strong>For Numbers</strong>

- Smallest → Largest

<strong>For Dates</strong>

- Oldest → Newest

### 📘B. Descending Order

Arranges data from largest to smallest.

<strong>For Text</strong>

- Z → A

<strong>For Numbers</strong>

- Largest → Smallest

<strong>For Dates</strong>

- Newest → Oldest

### 📘C. Custom Sort

Custom Sort <strong>allows sorting based on multiple columns.</strong>

### 📘D. Sort by Cell Color

Excel can sort based on cell colors.

### 📘E. Sort by Font Color

You can sort based on text color.

### 📘F. Sort by Icons

Excel can sort based on these icons.

## 📘Filtering in Excel:

<strong>Filtering is a feature in Excel that displays only the records that meet a specific condition and temporarily hides all other records.</strong>

Filtering does not delete any data. It only hides unwanted records.

<strong>Example:</strong>

Imagine you have a <strong>class of 100 students</strong>, but you <strong>only want to see students from Grade 10</strong>. Instead of reading all 100 names, you use a filter to display only the Grade 10 students.

<strong>Steps to Apply Filter;</strong>

<strong>Step 1</strong>

Select any cell or Whole Data in the data table.

<strong>Step 2</strong>

Click the Data tab.

<strong>Step 3</strong>

Click Filter.

<strong>Small drop-down arrows will appear in each column heading.</strong>

<strong>Shortcut: Ctrl+Shift+L  (On/Off)</strong>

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

| <strong>Sort</strong> | <strong>Filter</strong> |
| --- | --- |
| Rearranges data | Hides unwanted rows |
| Changes row order | Keeps row order |
| Example: A to Z | Example: Show only Mumbai |

## 📘Data Validation:

Data Validation in Excel is a feature that helps you <strong>control what users can enter into a cell</strong>. It prevents incorrect data, reduces errors, and makes worksheets more reliable.

- If the entered data is correct → Excel accepts it.

- If the entered data is incorrect → Excel shows an error message.

<strong>Select the cell(s) → Go to the Data tab →Click Data Validation.</strong>

### 📘Advantages of Data Validation

- Reduces typing mistakes.

- Saves time with drop-down lists.

- Improves data accuracy.

### 📘1. Settings Tab:

This is where you decide what type of data is allowed.

The Allow dropdown contains several options.

| <strong>Validation Type</strong> | <strong>Purpose</strong> | <strong>Example</strong> |
| --- | --- | --- |
| <strong>Any Value</strong> | No restriction | Any text or number |
| <strong>Whole Number</strong> | Only integers | Age: 18–60 |
| <strong>Decimal</strong> | Numbers with decimals | Price: 99.99 |
| <strong>List</strong> | Drop-down choices | HR, Sales, IT |
| <strong>Date</strong> | Restrict dates | Only dates in 2026 |
| <strong>Time</strong> | Restrict times | 9:00 AM–6:00 PM |
| <strong>Text Length</strong> | Limit characters | 10-digit phone number |
| <strong>Custom</strong> | Formula-based rules | Only unique values |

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

<strong>Remove Duplicates</strong> is an Excel feature that <strong>finds and deletes repeated (duplicate) data, keeping only the first occurrence.</strong>

<strong>Data Tab → Data Tools Group → Remove Duplicates</strong>

## 📘Flash Fill:

<strong>Flash Fill</strong> is an Excel feature that <strong>automatically fills data by recognizing a pattern</strong>.

You only need to give Excel <strong>one or two examples</strong>, and it figures out the pattern and fills the remaining cells.

<strong>Go to:</strong>

<strong>Data Tab → Data Tools Group → Flash Fill</strong>

<strong>Keyboard Shortcut:  </strong> <strong>Ctrl + E</strong>

## 📘Text to Columns:

<strong>Text to Columns</strong> is an Excel feature that <strong>splits the data in one column into two or more columns</strong>.

It separates data based on a <strong>delimiter</strong> (such as a comma, space, or hyphen) or by a <strong>fixed width</strong>.

<strong>Go to:</strong>

<strong>Data Tab → Data Tools Group → Text to Columns</strong>

### 📘Types of Text to Columns:

Excel provides <strong>two options</strong>:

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

The <strong>SUMIF</strong> function in <strong>Microsoft Excel</strong> is used to <strong>add (sum) numbers only when a specific condition is met</strong>.

<strong>Syntax:</strong>

<strong>

```excel
=SUMIF(range, criteria, [sum_range])
```

</strong>

<strong>range</strong> → The cells where Excel checks the condition.

<strong>criteria</strong> → The condition that must be true.

<strong>sum\_range</strong>  → The cells whose values will be added if the condition is true. (Optional)

### 📘wildcards character:

In Excel, <strong>wildcards</strong> are special characters used in functions like SUMIF(), COUNTIF(), AVERAGEIF(), SUMIFS(), etc., to match text patterns instead of exact text.

<strong>3 wildcard characters</strong>.

| <strong>Wildcard</strong> | <strong>Meaning</strong> | <strong>Example</strong> |
| --- | --- | --- |
| \* | Any number of characters (including none) | "A\*" |
| ? | Exactly one character | "E00?" |
| \~ | Escapes a wildcard (\* or ?) so Excel treats it as a normal character | "\*\~\*\*" |

| <strong>Condition</strong> | <strong>Example Formula</strong> | <strong>Purpose</strong> |
| --- | --- | --- |
| <strong>Equal to Text</strong> | =SUMIF(C2:C21,"Sales",H2:H21) | Sum Bonus of Sales department |
| <strong>Equal to Number</strong> | =SUMIF(I2:I21,2,G2:G21) | Sum Salary where Leave Days = 2 |
| <strong>Greater Than</strong> | =SUMIF(F2:F21,"&gt;60000") | Sum Actual Sales &gt; 60000 |
| <strong>Less Than</strong> | =SUMIF(H2:H21,"&lt;5000") | Sum Bonus &lt; 5000 |
| <strong>Greater Than or Equal To</strong> | =SUMIF(G2:G21,"&gt;=80000") | Sum Salary ≥ 80000 |
| <strong>Less Than or Equal To</strong> | =SUMIF(I2:I21,"&lt;=2") | Sum Leave Days ≤ 2 |
| <strong>Not Equal To</strong> | =SUMIF(C2:C21,"&lt;&gt;Finance",H2:H21) | Sum Bonus except Finance |
| <strong>Cell Reference</strong> | =SUMIF(C2:C21,O16,G2:G21) | Sum Salary based on value in O16 |
| <strong>Comparison with Cell</strong> | =SUMIF(G2:G21,"&gt;"&amp;O18) | Sum Salary greater than O18 |
| <strong>Starts With</strong> | =SUMIF(B2:B21,"A\*",G2:G21) | Sum Salary whose Names starting with A |
| <strong>Ends With</strong> | =SUMIF(C2:C21,"\*es",H2:H21) | Sum Bonus whose Departments ending with "es" |
| <strong>Contains</strong> | =SUMIF(B2:B21,"\*ra\*",G2:G21) | Sum Salary Whose Names containing "ra" |
| <strong>One Character</strong> | =SUMIF(A2:A21,"E00?",G2:G21) | Sum Salary whose Employee IDs E001–E009 |
| <strong>Escape Wildcard</strong> | =SUMIF(J2:J21,"Yes\~\*",I2:I21) | Sum Leave Days Whose Match literal match with  ”Yes\*” |

## 📘SUMIFS():

The <strong>SUMIFS</strong> function in Microsoft Excel is used to add (sum) numbers <strong>only when one or more conditions are met</strong>. SUMIFS() can check <strong>multiple criteria</strong>.

<strong>Syntax:</strong>

<strong>

```excel
=SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2], [criteria2], ...)
```

</strong>

- <strong>sum\_range</strong> → The cells whose values will be added.

- <strong>criteria\_range1</strong> → The cells where Excel checks the first condition.

- <strong>criteria1</strong> → The first condition that must be true.

- <strong>criteria\_range2</strong> → The cells where Excel checks the second condition. (Optional)

- <strong>criteria2</strong> → The second condition. (Optional)

<strong>Note:</strong> In SUMIFS(), <strong>sum\_range comes first</strong>, unlike SUMIF().

| <strong>Condition</strong> | <strong>Example Formula</strong> | <strong>Purpose</strong> |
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

The <strong>COUNT</strong> function counts <strong>only numeric values</strong> in a range. It ignores text, blank cells, logical values (TRUE/FALSE), and errors.

<strong>Syntax</strong>

<strong>

```excel
=COUNT(value1, [value2], ...)
```

</strong>

- <strong>value1</strong> → First cell, range, or value to count.

- <strong>value2</strong> → (Optional) Additional cells, ranges, or values.

## 📘COUNTA():

The COUNTA function <strong>counts</strong> <strong>all non-empty cells</strong>.

It counts:

- Numbers

- Text

- Dates

- TRUE/FALSE

- Errors

- Formulas returning values

<strong>It ignores only blank cells.</strong>

<strong>Syntax</strong>

<strong>

```excel
=COUNTA(value1,[value2],...)
```

</strong>

## 📘COUNTBLANK()

The COUNTBLANK function <strong>counts the number of blank cells in a range.</strong>

<strong>Syntax</strong>

<strong>

```excel
=COUNTBLANK(range)
```

</strong>

### 📘Summary:

|  |  |
| --- | --- |
| <strong>COUNTIF</strong> | <strong>Cells matching one condition</strong> |
| <strong>COUNTIFS</strong> | <strong>Cells matching multiple conditions</strong> |
| <strong>COUNT</strong> | <strong>Numbers only</strong> |
| <strong>COUNTA</strong> | <strong>All non-empty cells</strong> |
| <strong>COUNTBLANK</strong> | <strong>Blank cells</strong> |
|  |  |

## 📘COUNTIF()

The <strong>COUNTIF</strong> function counts cells that meet <strong>one condition</strong>.

<strong>Syntax:</strong>

<strong>

```excel
=COUNTIF(range,criteria)
```

</strong>

- <strong>range</strong> → Cells where Excel checks the condition.

- <strong>criteria</strong> → Condition to count.

| <strong>Condition</strong> | <strong>Example Formula</strong> | <strong>Purpose</strong> |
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

The <strong>COUNTIFS</strong> function <strong>counts cells that satisfy</strong> <strong>multiple conditions</strong>.

All conditions must be TRUE.

<strong>Syntax:</strong>

<strong>

```excel
=COUNTIFS(criteria_range1,criteria1,
          criteria_range2,criteria2,...)
```

</strong>

- <strong>criteria\_range1</strong> → First range.

- <strong>criteria1</strong> → First condition.

- Additional ranges and conditions can be added.

| <strong>Condition</strong> | <strong>Example Formula</strong> | <strong>Purpose</strong> |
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

The <strong>AVERAGEIF</strong> function calculates the average of cells that meet <strong>one condition</strong>.

<strong>Syntax:</strong>

<strong>

```excel
=AVERAGEIF(range,criteria,[average_range])
```

</strong>

- <strong>range</strong> → Cells where Excel checks the condition.

- <strong>criteria</strong> → Condition to evaluate.

- <strong>average\_range</strong> → Cells whose values will be averaged. (If omitted, Excel averages the range itself.)

| <strong>Condition</strong> | <strong>Example Formula</strong> | <strong>Purpose</strong> |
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

The <strong>AVERAGEIFS</strong> function calculates the average of cells that satisfy <strong>multiple conditions</strong>.

All conditions must be <strong>TRUE</strong>.

<strong>Syntax:</strong>

<strong>

```excel
=AVERAGEIFS(average_range,
            criteria_range1,criteria1,
            criteria_range2,criteria2,...)
```

</strong>

- <strong>average\_range</strong> → Cells to average.

- <strong>criteria\_range1</strong> → First range to evaluate.

- <strong>criteria1</strong> → First condition.

- Additional ranges and conditions can be added.

| <strong>Condition</strong> | <strong>Example Formula</strong> | <strong>Purpose</strong> |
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

The LEFT function extracts a specified number of characters from the <strong>beginning (left side)</strong> of a text string.

<strong>Syntax:</strong>

<strong>

```excel
=LEFT(text,[num_chars])
```

</strong>

- <strong>text </strong>→ The text string to extract from.

- <strong>num\_chars</strong> → Number of characters to return from the left. (Optional; default is 1.)

## 📘RIGHT()

The RIGHT function extracts a specified number of characters from the <strong>end (right side)</strong> of a text string.

<strong>Syntax:</strong>

<strong>

```excel
=RIGHT(text,[num_chars])
```

</strong>

- <strong>text</strong> → The text string to extract from.

- <strong>num\_chars</strong> → Number of characters to return from the right. (Optional; default is 1.)

## 📘MID()

The MID function extracts a specified number of characters from the <strong>middle</strong> of a text string.

<strong>Syntax:</strong>

<strong>

```excel
=MID(text,start_num,num_chars)
```

</strong>

- <strong>text</strong> → The text string.

- <strong>start\_num </strong>→ Position of the first character to extract.

- <strong>num\_chars</strong> → Number of characters to return.

## 📘FIND()

The FIND function returns the <strong>position of the text string.</strong>

- It is<strong> case-sensitive.</strong>

- It <strong>does not support wildcards (\* or ?).</strong>

<strong>Syntax:</strong>

<strong>

```excel
=FIND(find_text,within_text,[start_num])
```

</strong>

- <strong>find\_text </strong>→ Text to search for.

- <strong>within\_text</strong> → Text in which to search.

- <strong>start\_num</strong> → (Optional) Position from which to start searching. Default is 1.

## 📘REPT():

The REPT function in Microsoft Excel is a text function that <strong>repeats a specific text or character a given number of times.</strong>

<strong>Syntax:</strong>

<strong>

```excel
=REPT(text, number_times)
```

</strong>

## 📘SUBSTITUTE():

The SUBSTITUTE function in Excel is<strong> used to replace specific text inside a cell with new text.</strong>

<strong>Syntax:</strong>

<strong>

```excel
=SUBSTITUTE(text, old_text, new_text, [instance_num])
```

</strong>

|  |  |
| --- | --- |
| <strong>text</strong> | The cell or text where you want to make a change |
| <strong>old\_text</strong> | The text you want to remove/replace |
| <strong>new\_text</strong> | The replacement text |
| <strong>instance\_num (optional)</strong> | Which occurrence you want to replace |

## 📘Cell Reference:

A <strong>cell reference</strong> is the address of a cell in Excel.

There are <strong>three types</strong>:

1. Relative Reference (A1)

2. Absolute Reference ($A$1)

3. Mixed Reference ($A1 or A$1)

### 📘1. Relative Reference

A <strong>relative reference</strong> changes automatically when you copy a formula to another cell.

<strong>Excel assumes:The formula should always use the cells in the same relative position.</strong>

### 📘2. Absolute Reference:

An <strong>absolute reference never changes</strong>, even when you copy the formula.

It uses <strong>dollar signs ($)</strong>.

<strong>Example:=$A$1</strong>

The $ tells Excel:

<strong>Always use this exact cell.</strong>

<strong>Shortcut:- Press F4</strong>

### 📘3. Mixed Reference:

A <strong>mixed reference</strong> is a combination of <strong>relative</strong> and <strong>absolute references</strong>.

It means:

- <strong>One part of the cell reference is locked</strong>

- <strong>The other part can change</strong>

A mixed reference uses only <strong>one dollar sign ($)</strong>.

There are two types:

1. <strong>Column Locked</strong> → $A1

2. <strong>Row Locked</strong> → A$1

In $A1:

- $A → Column A is fixed (locked)

- 1 → Row number can change

## 📘INDEX:

The <strong>INDEX</strong> <strong>function returns a value</strong> from a table based on its row and column number.

<strong>Syntax:</strong>

<strong>

```excel
=INDEX(array, row_num, [column_num])
```

</strong>

- <strong>array</strong> = the range containing data

- <strong>row\_num</strong> = row number inside the range

- <strong>column\_num</strong> = column number inside the range (optional if only one column)

## 📘MATCH:

MATCH finds the <strong>position</strong> of something in a row or column.

It <strong>does not return the value.</strong>

It returns the location (position).

<strong>Syntax</strong>

<strong>

```excel
=MATCH(lookup_value, lookup_array, [match_type])
```

</strong>

- <strong>lookup\_value</strong> = what you're searching for

- <strong>lookup\_array</strong> = where to search

- <strong>match\_type</strong>

    - 0 = Exact match (most common)

    - 1 = Less than (sorted ascending)

    - -1 = Greater than (sorted descending)

Usually use <strong>0</strong>.

## 📘FREQUENCY

<strong>FREQUENCY</strong> function in Excel is used to <strong>count how many numbers fall within specific ranges (called bins)</strong>. It is commonly <strong>used in statistics, exam result analysis, sales analysis, and age grouping</strong>.

<strong>Syntax</strong>

<strong>

```excel
=FREQUENCY(data_array, bins_array)
```

</strong>

- <strong>data\_array</strong> – The list of numbers you want to analyze.

- <strong>bins\_array</strong> – The upper limits of the groups (bins).

<strong>Excel 365 or Excel 2021</strong>:- <strong>Enter</strong>. The results will spill automatically.

<strong>Older versions of Excel </strong>:- <strong>Ctrl + Shift + Enter</strong>.

<strong>Example :</strong>

- How many students scored <strong>0–40</strong>?

- How many scored <strong>41–60</strong>?

- How many scored <strong>61–80</strong>?

- How many scored <strong>81–100</strong>?

Instead of counting manually, the <strong>FREQUENCY</strong> function does it automatically.

We will create the <strong>bins(Upper Limit)</strong>

<strong>40</strong>

<strong>60</strong>

<strong>80</strong>

<strong>100</strong>

Excel counts them like this:

| <strong>Result Position</strong> | <strong>Numbers Counted</strong> |
| --- | --- |
| <strong>First</strong> | ≤40 |
| <strong>Second</strong> | &gt;40 and ≤60 |
| <strong>Third</strong> | &gt;60 and ≤80 |
| <strong>Fourth</strong> | &gt;80 and ≤100 |
| <strong>Fifth</strong> | &gt;100 |

<strong>Note:- </strong>There is <strong>one extra result</strong>. Excel always returns an extra count for values <strong>greater than the largest bin</strong>.

- If there are <strong>4 bins</strong>, Excel returns <strong>5 counts</strong>.

- <strong>Only the numeric values </strong>(10, 20, and 40) are counted.

- <strong>Always list bins in ascending order </strong>(e.g., 20, 40, 60, 80). Unsorted bins can produce unexpected results.

- FREQUENCY returns an array of counts, not a single value.

## 📘LOOKUP

Excel's <strong>LOOKUP</strong> functions are used to <strong>find a value in one place and return a related value from another place</strong>.

<strong>Syntax</strong>

<strong>

```excel
=LOOKUP(lookup_value, lookup_vector, result_vector)
```

</strong>

- <strong>lookup\_value</strong> → What you want to find.

- <strong>lookup\_vector</strong> → Where Excel searches.

- <strong>result\_vector</strong> → What Excel returns.

## 📘VLOOKUP

<strong>VLOOKUP</strong> stands for <strong>Vertical Lookup</strong>.

It searches for a value in the <strong>first column</strong> of a table and returns a value from another column in the <strong>same row</strong>.

<strong>Syntax:</strong>

<strong>

```excel
=VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])
```

</strong>

- <strong>lookup\_value:-</strong>The value you want to find.

- <strong>table\_array:-</strong>The range that contains your data.

- <strong>col\_index\_num:-</strong>The column number (within the selected table)   from which you want to return a value.

- <strong>range\_lookup:-</strong>This tells Excel whether you want an exact or approximate match.

<strong>FALSE (0) (Recommended):-</strong>Finds the exact match.

<strong>TRUE (1):-</strong>Finds the closest match.

The first column must be sorted in ascending order.

### 📘Limitations of VLOOKUP:-

1. <strong>Searches only from left to right.</strong>

    - The lookup value must be in the first column of the selected table.

2. <strong>Column numbers are fixed.</strong>

    - If you insert a new column into the table, the col\_index\_num may need to be updated.

3. <strong>Returns only the first matching value.</strong>

    - If there are duplicate lookup values, VLOOKUP returns the first one it finds.

## 📘IFERROR()

<strong>IFERROR</strong> is an Excel function that lets you<strong> display a custom value or message instead of an error</strong>.

<strong>Syntax:</strong>

<strong>

```excel
=IFERROR(value, value_if_error)
```

</strong>

- <strong>value</strong>: The formula or expression you want Excel to evaluate.

- <strong>value\_if\_error</strong>: What Excel should display if the formula returns an error.

## 📘Nested VLOOKUP:

A <strong>Nested VLOOKUP</strong> means <strong>using one VLOOKUP inside another VLOOKUP</strong>. The result of the first VLOOKUP becomes the input for the second VLOOKUP.

1. Find some information using the first VLOOKUP.

2. Use that information to find another piece of information with the second VLOOKUP.

<strong>Syntax:</strong>

<strong>

```excel
=VLOOKUP( VLOOKUP(FirstLookupValue, FirstTable, ColumnNumber, FALSE), SecondTable, ColumnNumber, FALSE )
```

</strong>

The <strong>inner VLOOKUP</strong> retrieves an intermediate value (such as a department ID or product code), and the <strong>outer VLOOKUP</strong> uses that value to retrieve the final result. This is useful whenever your data is connected through multiple lookup tables.

## 📘CHOOSE()

The <strong>CHOOSE()</strong> function in Excel lets you <strong>pick one value from a list based on a number</strong>.

<strong>Syntax:</strong>

<strong>

```excel
=CHOOSE(index_num, value1, [value2], [value3], ...)
```

</strong>

- <strong>index\_num</strong> → The position of the item you want (1, 2, 3, ...)

- <strong>value1</strong> → First option

- <strong>value2</strong> → Second option

- <strong>value3</strong> → Third option

- You can provide up to <strong>254 values</strong>.

## 📘XLOOKUP

XLOOKUP is a modern lookup function in Excel that is more powerful and flexible than VLOOKUP.  
 <strong>It searches for a value in one column (or row) and returns the corresponding value from another column (or row).</strong>

<strong>Syntax:</strong>

<strong>

```excel
=XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])
```

</strong>

- <strong>lookup\_value:- </strong>The value you want to find.

- <strong>lookup\_array:-</strong>The column or row where Excel will search for the lookup value.

- <strong>return\_array:-</strong>The column or row from which you want the result.

- <strong>\[if\_not\_found\] (Optional):-</strong>The message or value to display if the lookup value is not found.

- <strong>\[match\_mode\] (Optional):-</strong>Specifies how Excel matches the lookup value.

| <strong>Value</strong> | <strong>Meaning</strong> |
| --- | --- |
| <strong>0</strong> | Exact match (Default) |
| <strong>-1</strong> | Exact match or next smaller value |
| <strong>1</strong> | Exact match or next larger value |
| <strong>2</strong> | Wildcard match (\*, ?, \~) |

- <strong>\[search\_mode\] (Optional):-</strong>Specifies the search direction.

| <strong>Value</strong> | <strong>Meaning</strong> |
| --- | --- |
| <strong>1</strong> | Search from first to last (Default) |
| <strong>-1</strong> | Search from last to first |
| <strong>2</strong> | Binary search (Ascending sorted data) |
| <strong>-2</strong> | Binary search (Descending sorted data) |

| <strong>VLOOKUP</strong> | <strong>XLOOKUP</strong> |
| --- | --- |
| Searches only left to right | Searches left, right, up, or down |
| Lookup value must be in the first column | Lookup value can be in any column or row |
| Uses column index number | Uses return array (no column counting) |
| Exact match requires FALSE | Exact match is the default |
| Returns \#N/A if not found | Can display a custom message using if\_not\_found |
| Column insertion may break formulas | Column insertion does not affect formulas |
| Returns only one column | Can return one or multiple columns |

## 📘HLOOKUP

<strong>HLOOKUP</strong> stands for <strong>Horizontal Lookup</strong>.

It searches for a value in the <strong>first row</strong> of a table and returns a value from another row in the same column.

<strong>Syntax:</strong>

<strong>

```excel
=HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])
```

</strong>

<strong>lookup\_value:</strong>- The value you want to find.

<strong>table\_array:</strong>- The range that contains your data.

<strong>row\_index\_num:</strong>- The row number (within the selected table) from which you want to return a value.

<strong>range\_lookup:</strong>- This tells Excel whether you want an exact or approximate match.

<strong>FALSE (0) (Recommended):</strong>- Finds the exact match.

<strong>TRUE (1):</strong>- Finds the closest match.  
 The first row must be sorted in ascending order.

### 📘Limitations of HLOOKUP:-

- Searches only from <strong>top to bottom</strong>.

- The lookup value must be in the <strong>first row</strong> of the selected table.

- Row numbers are fixed.

- If you insert a new row into the table, the <strong>row\_index\_num</strong> may need to be updated.

- Returns only the <strong>first matching value</strong>.

- If there are duplicate lookup values, <strong>HLOOKUP</strong> returns the first one it finds.

Raw Data → Data Cleaning → Excel Table → Formulas → PivotTables → PivotCharts → Slicers → Dashboard → Insights

## 📘Essential Formulas

1. Find the total Sales.   – <strong>39262877.5</strong>

2. Find the total Profit.   – <strong>6872139.81</strong>

3. Find the average Discount.  – <strong>0.250</strong>

4. Find the highest Sales.  – <strong>4999.87</strong>

5. Find the lowest Profit. –<strong> 5.76</strong>

## 📘IF Function

1. If Profit &gt; 500, display <strong>"High Profit"</strong>, otherwise <strong>"Low Profit"</strong>.

2. If Discount is greater than 0.30 <strong>(30%)</strong>, display <strong>"Heavy Discount"</strong>, otherwise <strong>"Normal Discount"</strong>.

## 📘IF with AND &amp; OR

1. If Sales &gt; 4000 AND Profit &gt; 800, display <strong>"Excellent Order"</strong>.

2. If Payment Mode is Card OR UPI, display <strong>"Digital Payment"</strong>, otherwise <strong>"Cash Payment"</strong>.

## 📘Nested IF

<strong>Classify Profit:</strong>

- Above 1000 → Excellent

- 500–1000 → Good

- Below 500 → Average

<strong>Classify Discount:</strong>

- Above 0.40 → High

- 0.20–0.40 → Medium

- Below 0.20 → Low

## 📘IFS Function

<strong>Use IFS to categorize Quantity:</strong>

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

1. Calculate total Sales for Electronics.   – <strong>8017582.88</strong>

2. Calculate total Profit for Bangalore.  –<strong>1149752.99</strong>

3. Find total Quantity sold in Grocery. –<strong> 15132</strong>

## 📘SUMIFS

1. <strong>Total Sales where:</strong>

    - Region = West

    - Category = Electronics   – <strong>1990544.12</strong>

2. <strong>Total Profit where:</strong>

    - Customer Type = Member

    - Payment Mode = UPI   – <strong>745642.83</strong>

3. <strong>Total Sales where:</strong>

    - City = Pune

    - Category = Clothing  –<strong>1274783.22</strong>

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

<strong>Create frequency bins for Sales:</strong>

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
