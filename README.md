# Excel Practical Project: IF Statements and Conditional Functions

## Project Overview

This project documents my practical learning of IF statements and conditional functions in Microsoft Excel as part of my data analysis training.

I learned how to use logical and conditional functions to evaluate data, apply conditions, calculate results, count records, and classify information automatically.

## 1. IF Function

**Purpose:** Checks a condition and returns one result if TRUE and another if FALSE.

**Example:**
```excel
=IF(B2>=50,"Pass","Fail")
```

**Task:** Determine whether students passed or failed based on their scores.

## 2. IFS Function

**Purpose:** Tests multiple conditions and returns the result corresponding to the first TRUE condition.

**Example:**
```excel
=IFS(B2>=70,"Excellent",B2>=50,"Pass",B2<50,"Fail")
```

**Task:** Categorise students based on their scores.

## 3. IF with AND

**Purpose:** Checks whether all specified conditions are TRUE.

**Example:**
```excel
=IF(AND(B2>=50,C2>=50),"Passed Both","Failed")
```

**Task:** Identify students who scored at least 50 in both subjects.

## 4. IF with OR

**Purpose:** Checks whether at least one of the specified conditions is TRUE.

**Example:**
```excel
=IF(OR(B2>=50,C2>=50),"Qualified","Not Qualified")
```

**Task:** Identify students who scored at least 50 in one or both subjects.

## 5. Nested IF

**Purpose:** Places one IF function inside another to test multiple conditions.

**Example:**
```excel
=IF(B2>=70,"Excellent",IF(B2>=50,"Pass","Fail"))
```

**Task:** Assign performance categories based on students' scores.

## 6. IFERROR Function

**Purpose:** Returns a specified result when a formula produces an error. Otherwise, it returns the normal formula result.

**Example:**
```excel
=IFERROR(A2/B2,"Check Data")
```

**Task:** Handle errors that may occur when dividing values, such as division by zero.

## 7. SUMIF Function

**Purpose:** Adds values that meet one specified condition.

**Example:**
```excel
=SUMIF(A2:A10,"Rice",B2:B10)
```

**Task:** Calculate the total sales value for Rice.

## 8. SUMIFS Function

**Purpose:** Adds values that meet multiple conditions.

**Example:**
```excel
=SUMIFS(C2:C10,A2:A10,"Rice",B2:B10,"Lagos")
```

**Task:** Calculate total Rice sales recorded in Lagos.

## 9. COUNTIF Function

**Purpose:** Counts cells that meet one specified condition.

**Example:**
```excel
=COUNTIF(B2:B10,"Pass")
```

**Task:** Count the number of students who passed.

## 10. COUNTIFS Function

**Purpose:** Counts records that meet multiple conditions.

**Example:**
```excel
=COUNTIFS(B2:B10,"Pass",C2:C10,"Male")
```

**Task:** Count male students who passed.

## 11. AVERAGEIF Function

**Purpose:** Calculates the average of values that meet one specified condition.

**Example:**
```excel
=AVERAGEIF(A2:A10,"Male",B2:B10)
```

**Task:** Calculate the average score of male students.

## 12. AVERAGEIFS Function

**Purpose:** Calculates the average of values that meet multiple conditions.

**Example:**
```excel
=AVERAGEIFS(C2:C10,A2:A10,"Male",B2:B10,"Science")
```

**Task:** Calculate the average score of male students in the Science department.

## 13. IF with AND and OR

**Purpose:** Combines logical functions to evaluate more complex conditions.

**Example:**
```excel
=IF(AND(B2>=50,OR(C2="Science",C2="Commercial")),"Qualified","Not Qualified")
```

**Task:** Identify students who scored at least 50 and belong to either the Science or Commercial department.

---

## Summary of Functions Learned

| Function | Main Purpose |
|---|---|
| IF | Tests one condition. |
| IFS | Tests multiple conditions. |
| IFERROR | Handles formula errors. |
| AND | Checks whether all conditions are TRUE. |
| OR | Checks whether at least one condition is TRUE. |
| SUMIF | Adds values using one condition. |
| SUMIFS | Adds values using multiple conditions. |
| COUNTIF | Counts cells using one condition. |
| COUNTIFS | Counts cells using multiple conditions. |
| AVERAGEIF | Calculates an average using one condition. |
| AVERAGEIFS | Calculates an average using multiple conditions. |

## Practical Assignment

This section contains my actual Excel assignment completed during my data analysis training.

**Topics covered:** IF statements and conditional functions.

**Assignment workbook:** 

![if function task](iffunctiontask.xlsx)

The workbook contains my practical exercises and demonstrates how I applied the functions to spreadsheet data.

## Learning Outcome

Through this exercise, I developed a better understanding of how Excel can evaluate conditions, calculate totals, count records, calculate averages, handle errors, and classify information.

I am continuing to practise these functions to improve my Excel and data analysis skills.

 ## My learning journey
| Tool | purpose | status |
| ----- |  ---- |  ---- |
| Exel | Data Analytics | started |
| SQL | Data base Querying | Not started |
| PowerBI | Create report | Not started |
| Python | Data Analysis | Not started |


## Contact me
[My Gmail](mailto:yusufmaknun885@gmail.com)




