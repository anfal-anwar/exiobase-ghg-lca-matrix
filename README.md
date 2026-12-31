# Comparative Cradle-to-Grave GHG LCA (EXIOBASE 3.10.1 & Hybrid Model)

Python-driven **Input–Output Life Cycle Assessment (EXIOBASE 3.10.1)**, process-based LCA, and dynamic **tiered-hybrid Excel sensitivity model** comparing **digital (tablet) vs. handwritten (paper) note-taking** — developed at **Politecnico di Milano** (*Energy Accounting and Impact Assessment Methods*, Dec 2026).

---

## Methodology & Key Results

| Dimension | Details |
| :--- | :--- |
| **Functional Unit** | 1 student-year of note-taking (**kg CO₂e**, **GWP100**, IPCC AR6) |
| **Primary Data** | **Survey of 80 students**, aggregated answer counts (`data/survey_tallies.csv`); individual responses are not included |
| **Process-Based LCA** | UK DESNZ emission factors: **4.1 kg vs. 18.2 kg CO₂e** |
| **Input–Output LCA (Python)** | Solved the **9,800 × 9,800 EXIOBASE 3.10.1** matrix; detected and removed **109 Gt** of faulty entries to validate the **47.1 Gt** global baseline |
| **Tiered-Hybrid Model (Excel)** | Dynamic 12-input sensitivity & break-even analysis (`data/note_taking_LCA.xlsx`) |

---

## Python Matrix Cleaning, Solve & Excel Results

### 1. Anomaly Detection & Matrix Cleaning (EXIOBASE 3.10.1)
![Python matrix cleaning](figures/python_cleaning.png)

### 2. Python Leontief System Solve
![Python Leontief solve](figures/python_solve.png)

### 3. Final Comparative Results
![Excel hybrid LCA results](figures/excel_results.png)

---

## Repository Structure

```text
exiobase-ghg-lca-matrix/
├── docs/
│   └── GHG_LCA_Presentation_Final.pdf      # Final presentation slides
├── src/
│   ├── exiobase_multipliers.py             # EXIOBASE 3.10.1 cleaning & Leontief multiplier solver
│   └── build_model.py                      # Hybrid model builder
├── data/
│   ├── exiobase_results.json               # Computed IO multiplier outputs
│   ├── sector_mapping.csv                  # Sector-to-activity mapping table
│   ├── note_taking_LCA.xlsx                # Process, IO & tiered-hybrid LCA workbook
│   └── survey_tallies.csv                 # Aggregated answer counts from 80 students
├── figures/                                # Python cleaning/solve & Excel screenshots
├── .gitignore
├── LICENSE                                 # MIT License
└── README.md
```

---

## Attribution & Notes

- Developed as a 3-student course project at **Politecnico di Milano** (*Energy Accounting and Impact Assessment Methods*).
- Uses public emission-factor datasets (**UK DESNZ**) and **EXIOBASE 3.10.1** (raw multi-GB database files are excluded; only derived multipliers and scripts are versioned).
- Course lecture slides and internal working drafts are excluded.

## Author

**Muhammed Anfal Anwarudeen** — MSc Energy Engineering, Politecnico di Milano  
LinkedIn: [linkedin.com/in/a-muhd-anfal](https://www.linkedin.com/in/a-muhd-anfal)
