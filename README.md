# GLAB 330.2.2 - Standard Deviation

## Overview
This project demonstrates the step-by-step calculation of **population standard deviation ($\sigma$)** in Microsoft Excel for a dataset representing the number of books read by eight learners in a month.

## File Included
- `l.chen. GLAB 330.2.2(1).xlsx` — Excel workbook containing the formatted data table, dynamic formulas, summary metrics, and step-by-step calculation notes.

## Dataset & Calculation Table

| Learner | Number of Books ($X$) | Difference from Mean ($X - \mu$) | Squared Difference $(X - \mu)^2$ |
| :--- | :---: | :---: | :---: |
| Learner 1 | 2 | -3 | 9 |
| Learner 2 | 4 | -1 | 1 |
| Learner 3 | 4 | -1 | 1 |
| Learner 4 | 4 | -1 | 1 |
| Learner 5 | 5 | 0 | 0 |
| Learner 6 | 5 | 0 | 0 |
| Learner 7 | 7 | 2 | 4 |
| Learner 8 | 9 | 4 | 16 |
| **Total ($N = 8$)** | **40** | — | **32** |

## Step-by-Step Process & Excel Formulas

1. **Data Entry & Table Formatting (`A1:D19`):**
   - Entered the 8 learners and their monthly book counts (`B2:B9`) and formatted the dataset as a banded Excel Table for readability.
2. **Total Books & Population Mean ($\mu$):**
   - Summed `B2:B9` in cell `B10` using `="Total=("&SUM(B2:B9)&")"` $\rightarrow$ **Total=(40)**.
   - Calculated the population mean in cell `A11`: $\mu = 40 / 8 = 5$.
3. **Difference from the Mean ($X - \mu$):**
   - Applied `=B2-5` in `C2` and dragged down through `C9` to find each learner's deviation from the mean.
4. **Squared Differences $(X - \mu)^2$:**
   - Applied `=C2^2` in `D2` and dragged down through `D9` so negative and positive deviations do not cancel out.
   - Summed `D2:D9` in cell `D10` using `="Total=("&SUM(D2:D9)&")"` $\rightarrow$ **Total=(32)**.
5. **Population Variance ($\sigma^2$):**
   - Divided the sum of squared differences by the number of learners in cell `D11`: $\sigma^2 = 32 / 8 = 4$.
6. **Population Standard Deviation ($\sigma$):**
   - Took the square root of the variance in cell `D12` (highlighted in green): $\sigma = \sqrt{4} = 2$.
7. **In-Sheet Documentation (`A13:A19`):**
   - Added step-by-step explanatory notes directly below the calculation table documenting each formula and result.

## Summary of Results

| Metric | Calculation | Result |
| :--- | :--- | :---: |
| **Count ($N$)** | 8 learners | **8** |
| **Sum of Books ($\sum X$)** | `SUM(B2:B9)` | **40** |
| **Population Mean ($\mu$)** | $40 / 8$ | **5** |
| **Sum of Squared Differences ($\sum (X - \mu)^2$)** | `SUM(D2:D9)` | **32** |
| **Population Variance ($\sigma^2$)** | $32 / 8$ | **4** |
| **Population Standard Deviation ($\sigma$)** | $\sqrt{4}$ | **2** |

## Conclusion
The standard deviation of the number of books read by these eight learners is **2**. On average, each learner's monthly book count deviates from the mean of **5 books** by **2 books**.
