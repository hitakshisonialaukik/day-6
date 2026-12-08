# DAY 6 - CONDITIONAL & CRITERIA-BASED ANALYSIS | DATA ANALYST LEARNING JOURNEY

## 1. Introduction

Conditional and criteria-based formulas in Excel help analyze data based on specific conditions. These functions are useful for calculating sales, counting records, analyzing employee performance, and generating business reports.

## 2. SUMIF Function

SUMIF is used to calculate the sum of values that meet a single condition.

**Syntax:**
```excel
=SUMIF(range, criteria, sum_range)
```

**Example:**
```excel
=SUMIF(A2:A10,"Laptop",B2:B10)
```

This formula calculates the total sales of Laptop products.

## 3. SUMIFS Function

SUMIFS calculates the sum of values based on multiple conditions.

**Syntax:**
```excel
=SUMIFS(sum_range, criteria_range1, criteria1, criteria_range2, criteria2)
```

**Example:**
```excel
=SUMIFS(C2:C10,A2:A10,"Laptop",B2:B10,"Indore")
```

This calculates total Laptop sales in Indore.

## 4. COUNTIF Function

COUNTIF counts the number of cells that meet a single condition.

**Syntax:**
```excel
=COUNTIF(range, criteria)
```

**Example:**
```excel
=COUNTIF(A2:A10,"Pass")
```

This counts the number of students who passed.

## 5. COUNTIFS Function

COUNTIFS counts cells or records that satisfy multiple conditions.

**Syntax:**
```excel
=COUNTIFS(A2:A10,"Indore",B2:B10,"IT")
```

This counts employees who belong to the IT department in Indore.

## 6. AVERAGEIF Function

AVERAGEIF calculates the average of values that meet a single condition.

**Syntax:**
```excel
=AVERAGEIF(range, criteria, average_range)
```

**Example:**
```excel
=AVERAGEIF(A2:A10,"IT",B2:B10)
```

This calculates the average salary of IT employees.

## 7. AVERAGEIFS Function

AVERAGEIFS calculates the average based on multiple conditions.

**Syntax:**
```excel
=AVERAGEIFS(average_range, criteria_range1, criteria1, criteria_range2, criteria2)
```

**Example:**
```excel
=AVERAGEIFS(C2:C10,A2:A10,"IT",B2:B10,"Indore")
```

This calculates the average salary of IT employees working in Indore.

## 8. Logical Conditions

Logical conditions are used to apply specific rules while analyzing data.

Common operators:

| Operator | Meaning |
|---|---|
| = | Equal to |
| > | Greater than |
| < | Less than |
| >= | Greater than or equal to |
| <= | Less than or equal to |
| <> | Not equal to |

**Examples:**
```excel
=COUNTIF(B2:B10,">50000")
=SUMIF(B2:B10,">10000",C2:C10)
=COUNTIF(A2:A10,"<>Pass")
```

These formulas help analyze data using numerical and text-based conditions.

## 9. Business-Based Formula Problems

Excel conditional formulas are commonly used in business scenarios.

**Example 1: Sales Analysis**

Calculate total sales of a particular product.

```excel
=SUMIF(A2:A10,"Mobile",B2:B10)
```

**Example 2: Employee Analysis**

Count employees earning more than 30,000.

```excel
=COUNTIF(B2:B10,">30000")
```

**Example 3: Department Analysis**

Calculate the average salary of employees in the HR department.

```excel
=AVERAGEIF(A2:A10,"HR",B2:B10)
```

**Example 4: Multiple Conditions**

Calculate total sales of Mobile products in Indore.

```excel
=SUMIFS(C2:C10,A2:A10,"Mobile",B2:B10,"Indore")
```

## 10. Practical Applications in Data Analytics

- Analyzing sales based on product categories.
- Calculating revenue for specific locations.
- Counting employees based on departments.
- Analyzing average salaries.
- Identifying business performance using multiple conditions.
- Preparing conditional business reports.

## 11. Key Takeaways

- Learned SUMIF and SUMIFS for conditional calculations.
- Understood COUNTIF and COUNTIFS for counting records.
- Practiced AVERAGEIF and AVERAGEIFS for conditional averages.
- Learned logical operators and criteria.
- Applied Excel formulas to real-world business problems.

## 12. Conclusion

Day 6 helped me understand conditional and criteria-based Excel functions. These functions make data analysis easier by allowing calculations based on specific business requirements and multiple conditions.

#Excel #DataAnalytics #SUMIF #COUNTIF #AVERAGEIF #ExcelFunctions #DataAnalyst #LearningJourney #Day6
