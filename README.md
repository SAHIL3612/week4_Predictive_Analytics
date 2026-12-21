# Week 4 – HR Metrics & Predictive Analytics (Employee Attrition Prediction)

## Project Overview
This project delivers the **Week 4 (Final Task)** of the HR Data Analytics Internship: an end-to-end, leakage-free machine learning pipeline that predicts employee attrition using the **validated Week 1 cleaned HR dataset** (`HR_Cleaned_Dataset.xlsx`, sheet `HR_Cleaned_Data`, *n* = 120 unique employees, 11 raw columns, 27 attrition cases / 22.5%), maintaining 100% consistency with Weeks 1, 2, and 3.

All evaluation metrics, confusion matrices, ROC curves, feature importances, and sample predictions are **genuinely computed** from the actual dataset with zero fabricated results (`RANDOM_SEED = 42`).

---

## Folder Structure & Deliverables
```text
Week4_Predictive_Analytics/
├── attrition_prediction_pipeline.py                  # Standalone, modular Python ML pipeline
├── Week4_Attrition_Prediction.ipynb                  # Complete, executed Jupyter Notebook
├── build_week4_report.py                             # Automated Word report & PDF builder
├── Week4_Employee_Attrition_Prediction_Report.docx   # Final 17-section Word report
├── Week4_Employee_Attrition_Prediction_Report.pdf    # Print-ready PDF export
├── Week4_Model_Results_Summary.xlsx                  # Multi-sheet Excel evaluation workbook
├── README.md                                         # Project documentation & run guide
├── .gitignore                                        # GitHub hygiene (caches & lock files)
├── models/
│   ├── best_attrition_model.joblib                   # Best tuned multi-feature Pipeline
│   ├── parsimonious_perf_model.joblib                # Parsimonious Performance-only Pipeline
│   ├── all_trained_models.joblib                     # All trained Pipelines + metadata
│   └── model_results_summary.json                    # Exact verified metrics JSON
└── charts/
    ├── 01_eda_attrition_overview.png                 # Target balance, Perf/Dept rates, Age
    ├── 02_confusion_matrix.png                       # Holdout confusion matrices (n = 24)
    ├── 03_roc_curve.png                              # Holdout & 5×5 CV mean ROC curves
    ├── 04_feature_importance.png                     # RF Gini, Permutation, LogReg Coefs
    ├── 05_model_comparison.png                       # Holdout vs. 5×5 CV metric comparison
    ├── 06_decision_tree_and_ablation.png             # Decision Tree rules & EPV ablation
    └── 07_sample_predictions_risk.png                # Sample employee risk estimates
└── ibm_benchmark_extension/                          # External benchmark (IBM HR, n = 1,470)
    ├── data/WA_Fn-UseC_-HR-Employee-Attrition.csv    # Authentic public IBM HR dataset
    ├── ibm_benchmark_pipeline.py                     # Identical pipeline benchmark script
    ├── IBM_Benchmark_Results_Summary.xlsx            # Benchmark evaluation workbook
    ├── models/                                       # ibm_best_model.joblib & JSON summary
    └── charts/                                       # 4 benchmark & head-to-head charts
```

---

## How to Reproduce
1. Install required libraries (Python 3.10+):
   ```bash
   pip install pandas numpy scipy matplotlib seaborn scikit-learn joblib openpyxl python-docx jupyter nbconvert ipykernel
   ```
2. Run the standalone ML pipeline (regenerates models, JSON, Excel workbook, and all 7 charts):
   ```bash
   python Week4_Predictive_Analytics/attrition_prediction_pipeline.py
   ```
3. Run the Jupyter Notebook:
   ```bash
   python -m nbconvert --to notebook --execute --inplace --ExecutePreprocessor.timeout=300 Week4_Predictive_Analytics/Week4_Attrition_Prediction.ipynb
   ```
4. Rebuild the final Word report:
   ```bash
   python Week4_Predictive_Analytics/build_week4_report.py
   ```

---

## Key Methodology Principles
- **No Data Leakage:** `StandardScaler` and `OneHotEncoder` live inside Scikit-learn `Pipeline` / `ColumnTransformer` objects fitted strictly on training folds. (We also transparently note Week 1's pre-existing global imputation caveat.)
- **Reproducible Split:** Stratified 80% Train (*n* = 96: 74 No, 22 Yes) / 20% Test (*n* = 24: 19 No, 5 Yes) with `RANDOM_SEED = 42`.
- **Small-Sample Stability:** Complemented single-split holdout evaluation with 5-Fold Stratified CV (`GridSearchCV`) and **5×5 Repeated Stratified CV (25 folds)**.
- **Responsible HR Analytics:** Model predictions are framed strictly as probabilistic risk estimates to support retention conversations — never guaranteed outcomes, automated penalties, or causal claims.
