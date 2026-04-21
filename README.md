# Excel VBA – Loops, Arrays & Matrix Operations

A Microsoft Excel VBA project exploring core programming concepts — loops, arrays, and built-in functions — applied to quantitative financial analysis across a 5-stock dataset (2011–2021).

---

## Learning Objectives

- Understand and implement **Loops** in VBA
- Understand and implement **Arrays** in VBA
- Apply **VBA built-in functions** within financial models

---

## Project Overview

This workbook uses VBA macros to solve four financial analysis problems, demonstrating nested loop logic, 2-D array handling, and matrix operations in an applied finance context.

---

## Exercises

### 1. Excess-Price Matrix
- Declared a 2-D array with nested `For` loops to compute mean-adjusted prices across 5 stocks
- Excel's `AVERAGE` function embedded within VBA logic for dynamic mean calculation
- Stock 1 ranged from −3.18 to +3.82 across the period

### 2. Variance-Covariance Matrix
- Built upper triangular covariance matrix using nested `For` loops and Excel's `COVAR` function
- Stock 4 recorded the highest variance (30.25)
- Negative covariance pairs identified, confirming diversification potential

### 3. Custom Transpose Function
- Built a custom VBA `Transpose()` function benchmarked against Excel's native `TRANSPOSE()`
- Produced identical output across a 3×4 stock-date matrix (Stocks A–C)

### 4. Symmetry Detection Algorithm
- Matrix symmetry-detection function validated across three test cases
- Correctly classified all symmetric and non-symmetric matrices

---

## Tools & Technologies

| Tool | Usage |
|------|-------|
| Microsoft Excel | Data structure and output display |
| VBA (Visual Basic for Applications) | Loops, arrays, and macro programming |
| Excel Functions (`AVERAGE`, `COVAR`, `TRANSPOSE`) | Embedded within VBA logic |

---

## Dataset

- **Stocks:** 5 (Stock 1–5 / Stock A–C)
- **Period:** 2011–2021 (annual prices)
- **Source:** Provided dataset (university coursework)

---

## Author

**Dhruthi Suresh**
Master of Finance | Melbourne
[GitHub Profile](https://github.com/dhruthisuresh8-del)
