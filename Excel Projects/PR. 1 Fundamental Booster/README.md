<div align="center">

<img src="https://capsule-render.vercel.app/api?type=venom&color=0:0E3B24,50:107C41,100:21A366&height=260&section=header&text=PR-1%20FUNDAMENTAL%20BOOSTER&fontSize=50&fontColor=FFFFFF &animation=fadeIn&desc=Excel%20Project%201&descSize=20&descAlignY=72" width="100%" alt="Fundamental Booster header">

<img src="https://readme-typing-svg.demolab.com?font=Poppins&weight=600&size=22&duration=2500&pause=700&color=21A366&center=true&vCenter=true&width=800&height=50&lines=%3DIF(You+Learn+Excel%2C+%22Level+Up%22);14+Topics+%C2%B7+3+Answer+Sheets+%C2%B7+60+Records;VLOOKUP+%E2%86%92+XLOOKUP+%E2%86%92+FILTER;From+Raw+Data+to+Smart+Answers" alt="Typing animation">


![Excel](https://img.shields.io/badge/Microsoft-Excel-107C41?style=flat-square&logo=microsoftexcel&logoColor=white)
![Topics](https://img.shields.io/badge/Topics-14%2F14-33C481?style=flat-square)
![Records](https://img.shields.io/badge/Records-60-F2C811?style=flat-square)
![Status](https://img.shields.io/badge/Status-Completed-success?style=flat-square)

| [🎯 About](#-about) | [🗂️ Sheets](#️-workbook-map) | [❓ Q&A](#-questions-and-answers) | [📸 Gallery](#-output-gallery) | [🎮 Quiz](#-quick-quiz) | [🚀 Run](#-how-to-use) |
|:-:|:-:|:-:|:-:|:-:|:-:|

</div>

---

## 🎯 About

**PR. 1 Fundamental Booster** is an Excel practice project that answers real questions on **student marks**, **product sales** and **employee records** using formulas. 📗

## 🗂️ Workbook Map

| 📄 Sheet | 📝 What is inside | 📦 Data |
|:--|:--|:-:|
| 📋 **Project Instructions** | All the questions and topics | ❓ |
| 🎓 **Students Grade** | Marks, grades, counts, VLOOKUP, FILTER | 20 students |
| 🛒 **Sales Data** | Discounts, lookups, OFFSET, INDIRECT, rounding | 20 sales |
| 👔 **Employee Data** | XLOOKUP, text and date functions | 20 employees |

```mermaid
flowchart LR
    Q["📋 Questions"] --> S["🎓 Students"]
    Q --> D["🛒 Sales"]
    Q --> E["👔 Employees"]
    S --> R["✅ Answers"]
    D --> R
    E --> R
```

## ❓ Questions and Answers

<img src="https://fonts.gstatic.com/s/e/notoemoji/latest/1f447/512.gif" width="34" alt=""> **Click a topic to open its question, formula and output.**

<details>
<summary>📌 <b>1. Cell References, Formatting and Data Input</b></summary>
<br>

**❓ Question:** Enter and format data (bold, italic, currency, date, custom formats). Use absolute (`$A$1`) and relative (`A1`) references in formulas.

**💡 Answer:** Three data sheets with 20 records each, coloured headers, borders, `₹` currency and date formats.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `G3` | `=AVERAGE($C$3,$D$3,$E$3)` | 61.67 (absolute) |
| `G5` | `=AVERAGE(C5,D5,E5)` | 69.33 (relative) |

</details>

<details>
<summary>🎓 <b>2. IF and Nested IF</b></summary>
<br>

**❓ Question:** Classify students' grades based on their scores. Compute discounts for sales based on price thresholds.

**💡 Answer:** A nested `IF` turns the average into a grade. The discount check is shown in task 3.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `H4` | `=IF(G4>=90,"A",IF(G4>=80,"B",IF(G4>=70,"C",IF(G4>=60,"D","F"))))` | C |

| 🏅 Grade | A | B | C | D | F |
|:--|:-:|:-:|:-:|:-:|:-:|
| Average | 90+ | 80+ | 70+ | 60+ | below 60 |
| 👨‍🎓 Students | 1 | 1 | 8 | 6 | 4 |

</details>

<details>
<summary>🔀 <b>3. IF with AND / OR</b></summary>
<br>

**❓ Question:** Identify students who scored above 80 in both Math and Science. Determine whether a product is eligible for discount.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `I3` | `=IF(AND(C3>80,D3>80),"Yes","No")` | 3 students say Yes |
| `G2` | `=IF(OR(E2>30000,B2="Laptop"),"Eligible","Not Eligible")` | 13 Eligible, 7 Not Eligible |

</details>

<details>
<summary>🧮 <b>4. COUNTIFS, SUMIFS, AVERAGEIFS</b></summary>
<br>

**❓ Question:** Count students above 50 in Math. Sum sales for a region and product. Average the scores above 60.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `J3 · Students` | `=COUNTIFS($G$3:$G$22,">60")` | 16 students average above 60 |
| `J7 · Students` | `=COUNTIFS(C3:C22,">50")` | 19 students |
| `J10 · Students` | `=AVERAGEIFS(G3:G22,G3:G22,">60")` | 73.625 |
| `H2 · Sales` | `=SUMIFS($E$2:$E$21,$C$2:$C$21,"East",$B$2:$B$21,"Keyboard")` | 80349 |

</details>

<details>
<summary>🔍 <b>5. VLOOKUP</b></summary>
<br>

**❓ Question:** Fetch student names based on ID. Retrieve product prices based on product codes.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `J14 · Students` | `=VLOOKUP(J13,$A$3:$B$22,2,FALSE)` | 1008 → Student 8 |
| `J2 · Sales` | `=VLOOKUP($I$2,$B$2:$E$21,4,FALSE)` | Printer → ₹17,428 |
| `H6 · Sales` | `=VLOOKUP($H$5,$B$2:$E$21,4,FALSE)` | Mouse → 23672 |

> 💡 This lookup searches by product name and returns the first match.

</details>

<details>
<summary>🧭 <b>6. INDEX and MATCH</b></summary>
<br>

**❓ Question:** Find sales for a salesperson in a month. Look up employee details without column restrictions.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `H10 · Sales` | `=INDEX($E$2:$E$21,MATCH(1,($D$2:$D$21="Person 12")*(MONTH($F$2:$F$21)=6),0))` | Person 12 in June → 35611 |
| `G7 · Employee` | `=INDEX($C$2:$C$21,MATCH($G$6,$B$2:$B$21,0))` | Employee 8 → IT |

</details>

<details>
<summary>🔤 <b>7. Text Functions</b></summary>
<br>

**❓ Question:** Extract the first name using `LEFT` and `FIND`. Convert names to uppercase and lowercase.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `G10` | `=LEFT(B3,FIND(" ",B3)-1)` | Employee |
| `G13` | `=UPPER(B6)` | EMPLOYEE 5 |
| `G16` | `=LOWER(C17)` | finance |

</details>

<details>
<summary>🚀 <b>8. XLOOKUP</b></summary>
<br>

**❓ Question:** Search salesperson performance with flexible criteria. Find salaries without worrying about sorted data.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `H14 · Sales` | `=XLOOKUP(H13,$D$2:$D$21,$E$2:$E$21,"Not Found")` | Person 12 → 35611 |
| `H3 · Employee` | `=XLOOKUP(G3,$A$2:$A$21,$D$2:$D$21,"Not Found")` | 3003 → 63374 |
| `G20 · Employee` | `=XLOOKUP(G19,$A$2:$A$21,$D$2:$D$21,"Not Found")` | 3008 → ₹91,659 |

</details>

<details>
<summary>🎯 <b>9. XMATCH</b></summary>
<br>

**❓ Question:** Find the position of a product in a sales list.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `H17 · Sales` | `=XMATCH("Laptop",$B$2:$B$21)` | 13 (first Laptop) |

</details>

<details>
<summary>🪄 <b>10. INDIRECT</b></summary>
<br>

**❓ Question:** Dynamically reference a cell range.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `H21 · Sales` | `=SUM(INDIRECT(H20))` | H20 holds "E2:E21" → 507725 |

</details>

<details>
<summary>📐 <b>11. OFFSET</b></summary>
<br>

**❓ Question:** Create dynamic ranges for sales trends.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `J6 · Sales` | `=SUM(OFFSET(E2,1,0,J5,1))` | J5 = 5 rows from E3 → 109509 |

> 🎛️ Change `J5` and the range grows or shrinks.

</details>

<details>
<summary>📅 <b>12. Date and Time Functions</b></summary>
<br>

**❓ Question:** Calculate age from date of birth. Find the days between two dates.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `M3 · Employee` | `=DATEDIF(M2,TODAY(),"Y")` | DOB 15-05-1995 → 31 years |
| `M6 · Employee` | `=E12-E3` | 2250 days |
| `K3 · Employee` | `=IF(E2<=TODAY(),DATEDIF(E2,TODAY(),"Y"),0)` | 11 years worked |

> ⏳ `TODAY()` results change over time. Future joining dates show 0.

</details>

<details>
<summary>💰 <b>13. Math Functions</b></summary>
<br>

**❓ Question:** Use `ROUND`, `CEILING` and `FLOOR` for financial calculations.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `J9 · Sales` | `=ROUND(SUM($E$2:$E$21)*1.18,2)` | 599115.5 (with 18% GST) |
| `J12 · Sales` | `=CEILING(SUM($E$2:$E$21),1000)` | 508000 |
| `J15 · Sales` | `=FLOOR(SUM($E$2:$E$21),1000)` | 507000 |

</details>

<details>
<summary>🌟 <b>14. FILTER (Multiple Values)</b></summary>
<br>

**❓ Question:** Extract a list of top-performing students based on scores.

| 📍 Cell | 🧪 Formula | ✅ Output |
|:-:|:--|:--|
| `L3 · Students` | `=FILTER($A$3:$H$22,$G$3:$G$22>80,"No Students Found")` | Student 12 (84.33, B) and Student 13 (95, A) |

</details>

## 📸 Output Gallery

<img src="https://fonts.gstatic.com/s/e/notoemoji/latest/1f440/512.gif" width="34" alt=""> **Click a card to show or hide the screenshot.**

<details open>
<summary>🖼️ <b>Students Grade: Tasks and Results</b></summary>
<br>

<div align="center">
<img src="1_grades.png" alt="Students Grade: Tasks and Results" width="100%">
<br><sub>Averages, grades, AND check, COUNTIFS, AVERAGEIFS and VLOOKUP</sub>
</div>

</details>

<details>
<summary>🖼️ <b>Students Grade: FILTER Top Performers</b></summary>
<br>

<div align="center">
<img src="2_filter.png" alt="Students Grade: FILTER Top Performers" width="100%">
<br><sub>Students with an average above 80. Enrollment dates appear as Excel serial numbers.</sub>
</div>

</details>

<details>
<summary>🖼️ <b>Sales Data</b></summary>
<br>

<div align="center">
<img src="3_sales_data.png" alt="Sales Data" width="100%">
<br><sub>Discount eligibility, lookups, OFFSET, INDIRECT and rounding</sub>
</div>

</details>

<details>
<summary>🖼️ <b>Employee Data</b></summary>
<br>

<div align="center">
<img src="4_employee_data.png" alt="Employee Data" width="100%">
<br><sub>XLOOKUP, INDEX + MATCH, text and date functions</sub>
</div>

</details>

## 🏆 Highlights

| <img src="https://fonts.gstatic.com/s/e/notoemoji/latest/1f947/512.gif" width="34" alt=""> Top Student | <img src="https://fonts.gstatic.com/s/e/notoemoji/latest/1f4b0/512.gif" width="34" alt=""> Total Sales | ⌨️ East Keyboard Sales | ✅ Discount Eligible |
|:-:|:-:|:-:|:-:|
| **Student 13** (avg 95) | **₹5,07,725** | **₹80,349** | **13 of 20** |

## 🎮 Quick Quiz

Guess first, then click to check! 🤔

<details>
<summary>🟢 How many students scored above 50 in Math?</summary>

**19** 🎯
</details>

<details>
<summary>🟡 At which position is the first Laptop in the sales list?</summary>

**13** 🎯
</details>

<details>
<summary>🔴 Which students appear in the FILTER result?</summary>

**Student 12** and **Student 13** 🌟
</details>

## 🚀 How to Use

1. 📥 Download **`PR__1_Fundamental_Booster_1.xlsx`**.
2. 📂 Open it in **Microsoft 365** or **Excel 2021 or newer** (needed for `XLOOKUP`, `XMATCH` and `FILTER`).
3. 🖱️ Click any answer cell to see its formula.
4. 🔄 Change an input such as `J13` (student ID) or `J5` (OFFSET rows) and watch the result update.

## 📁 Excel Project

```text
├── 📗 PR__1_Fundamental_Booster_1.xlsx
├── 🖼️ 1_grades.png
├── 🖼️ 2_filter.png
├── 🖼️ 3_sales_data.png
├── 🖼️ 4_employee_data.png
└── 📘 README.md
```

## 🎓 What I Learned

`Cell References` `Nested IF` `AND / OR` `COUNTIFS` `SUMIFS` `AVERAGEIFS` `VLOOKUP` `INDEX + MATCH` `XLOOKUP` `XMATCH` `INDIRECT` `OFFSET` `FILTER` `Text` `Date` `Math`

---

<div align="center">

<img src="https://fonts.gstatic.com/s/e/notoemoji/latest/1f64f/512.gif" width="48" alt="">

### 👨‍💻 Hiren Padhiyar

[![GitHub](https://img.shields.io/badge/GitHub-hiren--rw-107C41?style=for-the-badge&logo=github)](https://github.com/hiren-rw)

⭐ **If this helped you, give the repo a star!** ⭐

<img src="https://capsule-render.vercel.app/api?type=rect&color=0:0E3B24,50:107C41,100:33C481&height=4&section=footer" width="100%" alt="">

</div>
