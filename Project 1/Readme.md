# Student Performance Analysis

## 📌 Project Description

**Student Performance Analysis** is an MS Excel project designed to
manage student marks and demonstrate commonly used Excel formulas and
functions.

The workbook contains student details, subject-wise marks, total marks,
averages, grades, and pass/fail results. It also includes practical
examples of cell references, conditional calculations, statistical
functions, lookup functions, text functions, date and time functions,
mathematical functions, and dynamic filtering.

The project uses sample data for 10 students and presents the
calculations in an organised, formatted worksheet.

------------------------------------------------------------------------

## 🛠️ Technologies Used

-   Microsoft Excel
-   Excel Tables
-   Formulas and Functions
-   Relative and Absolute Cell References
-   Conditional Formatting and Cell Formatting
-   Dynamic Array Functions

------------------------------------------------------------------------

## ✨ Features

1.  Student marks database
2.  Automatic calculation of total and average marks
3.  Grade calculation using nested IF
4.  Pass/Fail result using IF and AND
5.  Relative and absolute cell reference examples
6.  COUNTIFS, SUMIFS, and AVERAGEIFS
7.  VLOOKUP, XLOOKUP, and INDEX-MATCH
8.  XMATCH function
9.  Text functions: LEFT, FIND, UPPER, and LOWER
10. INDIRECT and OFFSET functions
11. Date and time calculations
12. Mathematical rounding functions
13. FILTER function to display selected student records

------------------------------------------------------------------------

# 📚 Exercises / Features

## 1. Student Data Table

The **Student Analysis** worksheet contains a student database with the
following columns:

-   Student ID
-   Student Name
-   Math
-   Science
-   English
-   Total
-   Average
-   Grade
-   Result

### Formulas Used

**Total Marks**

``` excel
=SUM(C2:E2)
```

**Average Marks**

``` excel
=AVERAGE(C2:E2)
```

**Grade Calculation**

``` excel
=IF(G2>=90,"A+",IF(G2>=80,"A",IF(G2>=70,"B",IF(G2>=60,"C",IF(G2>=50,"D","F")))))
```

**Pass/Fail Result**

``` excel
=IF(AND(C2>=35,D2>=35,E2>=35),"Pass","Fail")
```

The formulas are filled down to calculate the results for all students.

------------------------------------------------------------------------

## 2. Relative and Absolute Cell References

The **Cell References** worksheet demonstrates the difference between
relative and absolute references using student marks and a fixed bonus
percentage.

**Relative Reference**

``` excel
=B2
```

A relative reference changes when a formula is copied to another cell.

**Absolute Reference**

``` excel
=B2*$F$2
```

The `$F$2` reference remains fixed when the formula is copied. In the
exercise, the fixed bonus percentage is stored separately from the
student table.

**Final Marks**

``` excel
=B2+C2
```

------------------------------------------------------------------------

## 3. COUNTIFS Function

COUNTIFS counts the number of students who meet multiple conditions.

**Task:** Count students who scored more than 60 in Math and more than
70 in English.

``` excel
=COUNTIFS(C2:C11,">60",E2:E11,">70")
```

**Result:** 6

------------------------------------------------------------------------

## 4. SUMIFS Function

SUMIFS adds values that meet a specified condition.

**Task:** Calculate the total Math marks of students who scored more
than 60 in Math.

``` excel
=SUMIFS(C2:C11,C2:C11,">60")
```

**Result:** 570

------------------------------------------------------------------------

## 5. AVERAGEIFS Function

AVERAGEIFS calculates the average of values that meet a specified
condition.

**Task:** Calculate the average Math marks of students who scored more
than 60 in Math.

``` excel
=AVERAGEIFS(C2:C11,C2:C11,">60")
```

**Result:** 81.43

------------------------------------------------------------------------

## 6. VLOOKUP Function

VLOOKUP searches for a student ID in the first column of the selected
range and returns the corresponding student name.

``` excel
=VLOOKUP(K8,$A$2:$I$11,2,FALSE)
```

**Search ID:** S104\
**Result:** Anaya Joshi

------------------------------------------------------------------------

## 7. XLOOKUP Function

XLOOKUP searches for a student ID and returns the corresponding Math
marks.

``` excel
=XLOOKUP(K12,$A$2:$A$11,$C$2:$C$11,"Not Found")
```

**Search ID:** S108\
**Result:** 95

------------------------------------------------------------------------

## 8. INDEX and MATCH Functions

INDEX and MATCH are used together to find a student name using the
student's ID.

``` excel
=INDEX($B$2:$B$11,MATCH(K16,$A$2:$A$11,0))
```

**Search ID:** S109\
**Result:** Arjun Joshi

------------------------------------------------------------------------

## 9. TEXT Functions

Text functions are used to extract and change the case of text.

**LEFT and FIND -- Extract First Name**

``` excel
=LEFT(B2,FIND(" ",B2)-1)
```

**Result:** Aarav

**UPPER -- Convert Text to Uppercase**

``` excel
=UPPER(B2)
```

**Result:** AARAV SHAH

**LOWER -- Convert Text to Lowercase**

``` excel
=LOWER(B2)
```

**Result:** aarav shah

------------------------------------------------------------------------

## 10. XMATCH Function

XMATCH returns the relative position of a searched item in a range.

``` excel
=XMATCH(K26,$A$2:$A$11,0)
```

**Search ID:** S108\
**Result:** 8

------------------------------------------------------------------------

## 11. INDIRECT Function

INDIRECT converts a text value containing a cell reference into an
actual cell reference.

``` excel
=INDIRECT(K30)
```

If K30 contains `C2`, the formula returns the value stored in cell C2.

**Result:** 92

------------------------------------------------------------------------

## 12. OFFSET Function

OFFSET returns a reference that is a specified number of rows and
columns away from a starting cell.

``` excel
=OFFSET(A1,MATCH(K34,B2:B11,0),2)
```

This formula finds the row containing Aarav Shah and returns the Math
marks from that row.

**Result:** 92

------------------------------------------------------------------------

## 13. Date and Time Functions

The project demonstrates the following date and time calculations.

**TODAY -- Current Date**

``` excel
=TODAY()
```

**NOW -- Current Date and Time**

``` excel
=NOW()
```

**DATEDIF -- Age in Completed Years**

``` excel
=DATEDIF(DATE(2008,6,15),TODAY(),"Y")
```

**DAYS -- Difference Between Two Dates**

``` excel
=DAYS(TODAY(),DATE(2026,1,1))
```

The TODAY and NOW functions update according to the computer's current
date and time.

------------------------------------------------------------------------

## 14. Mathematical Functions

The following functions demonstrate different ways of rounding numbers.

**ROUND**

``` excel
=ROUND(88.336,2)
```

**Result:** 88.34

**ROUNDUP**

``` excel
=ROUNDUP(88.331,2)
```

**Result:** 88.34

**ROUNDDOWN**

``` excel
=ROUNDDOWN(88.339,2)
```

**Result:** 88.33

**CEILING**

``` excel
=CEILING(92,5)
```

**Result:** 95

**FLOOR**

``` excel
=FLOOR(92,5)
```

**Result:** 90

------------------------------------------------------------------------

## 15. FILTER Function

FILTER returns all student records that meet a specified condition.

**Task:** Display students whose average marks are greater than 80.

``` excel
=FILTER(A1:I11,G1:G11>80,"No students found")
```

The formula returns the matching student records, including their
subject marks, total, average, grade, and result. The results
automatically spill into the cells below and to the right.

**Matching Students:** \* Aarav Shah \* Anaya Joshi \* Krish Patel \*
Siya Mehta

------------------------------------------------------------------------

## 📁 Project Structure

``` text
Student Performance Analysis/
│
├── Student Performance Analysis.xlsx
└── README.md
```

### Worksheets

-   **Student Analysis** → Contains the student database, calculations,
    analysis section, lookup examples, text functions, date and time
    functions, mathematical functions, and FILTER results.
-   **Cell References** → Demonstrates relative and absolute cell
    references using student marks and a fixed bonus percentage.

------------------------------------------------------------------------

## 🎯 Learning Outcomes

Through this project, the following Excel concepts are practised:

-   Creating and formatting Excel tables
-   Entering and organising student data
-   Using basic formulas such as SUM and AVERAGE
-   Applying IF, nested IF, and AND functions
-   Understanding relative and absolute cell references
-   Using COUNTIFS, SUMIFS, and AVERAGEIFS
-   Searching data with VLOOKUP and XLOOKUP
-   Combining INDEX and MATCH
-   Finding positions using XMATCH
-   Working with text using LEFT, FIND, UPPER, and LOWER
-   Using INDIRECT and OFFSET
-   Performing date and time calculations
-   Applying mathematical rounding functions
-   Filtering records based on conditions
-   Presenting results in a clear and organised worksheet

------------------------------------------------------------------------

## 👩‍💻 Conclusion

The **Student Performance Analysis** project demonstrates the practical
use of Microsoft Excel for organising student information, calculating
academic results, and analysing data.

By applying different Excel formulas and functions, the project makes it
easier to calculate marks, find student information, perform conditional
analysis, and display records that meet specific criteria. The workbook
also provides practical examples of important Excel features that are
useful for academic and professional data analysis.
"# yat" 
