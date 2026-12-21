"""
Week 4 Internship Task: HR Metrics & Predictive Analytics
Project: Employee Attrition Prediction Using Machine Learning

End-to-end, reproducible machine learning pipeline that:
  1. Loads the validated Week 1 cleaned HR dataset (HR_Cleaned_Dataset.xlsx, n=120).
  2. Performs data integrity checks, feature engineering (Tenure consistent with Weeks 2-3),
     and leakage-free preprocessing (ColumnTransformer inside Scikit-learn Pipelines).
  3. Splits data into stratified 80% Train (n=96) / 20% Test (n=24) with fixed seed = 42.
  4. Compares Baseline (unweighted), Balanced (class_weight='balanced'), and Tuned
     (GridSearchCV on training folds) models for:
       - Majority-Class Dummy Baseline
       - Logistic Regression
       - Decision Tree Classifier
       - Random Forest Classifier
  5. Evaluates using Accuracy, Precision, Recall, F1-Score, Balanced Accuracy, ROC-AUC,
     and PR-AUC (Average Precision) across BOTH:
       - 80/20 Stratified Holdout Test Set (primary required split)
       - 5-Fold Stratified Cross-Validation (training set)
       - 5x5 Repeated Stratified CV (full n=120 stability diagnostic)
  6. Runs a Feature-Set Ablation / Parsimony Experiment (Core vs. Numeric-Only vs.
     Performance Rating Only) to diagnose small-sample overfitting (EPV rule).
  7. Exports:
       - Trained Scikit-learn Pipelines (.joblib)
       - Exact verified metrics & predictions summary (model_results_summary.json)
       - Multi-sheet Excel summary (Week4_Model_Results_Summary.xlsx)
       - 7 publication-grade visualizations (300 DPI PNG) in charts/

Author: HR Data Analytics Intern (Week 4 Final Task)
Seed: RANDOM_SEED = 42
"""

from __future__ import annotations

import json
import warnings
from datetime import datetime
from pathlib import Path
from typing import Any

import joblib
import matplotlib
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from openpyxl.styles import Alignment, Font, PatternFill
from sklearn.base import clone
from sklearn.compose import ColumnTransformer
from sklearn.dummy import DummyClassifier
from sklearn.ensemble import RandomForestClassifier
from sklearn.inspection import permutation_importance
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import (
    accuracy_score,
    average_precision_score,
    balanced_accuracy_score,
    confusion_matrix,
    f1_score,
    make_scorer,
    precision_score,
    recall_score,
    roc_auc_score,
    roc_curve,
)
from sklearn.model_selection import (
    GridSearchCV,
    RepeatedStratifiedKFold,
    StratifiedKFold,
    cross_val_predict,
    cross_validate,
    train_test_split,
)
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.tree import DecisionTreeClassifier, plot_tree

matplotlib.use("Agg")
# Targeted warning filters only (do NOT blanket-suppress unexpected warnings):
# Keep C= parameter for backward compatibility with scikit-learn 1.4-1.9.
warnings.filterwarnings("ignore", message=".*'C' was deprecated.*", category=FutureWarning)
warnings.filterwarnings("ignore", category=UserWarning, module="seaborn")

# =============================================================================
# 0. CONFIGURATION & VISUAL STYLING (Consistent with Weeks 1-3)
# =============================================================================
RANDOM_SEED = 42
np.random.seed(RANDOM_SEED)

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_PATH = PROJECT_ROOT / "HR_Cleaned_Dataset.xlsx"
DATA_SHEET = "HR_Cleaned_Data"

OUT_DIR = Path(__file__).resolve().parent
CHARTS_DIR = OUT_DIR / "charts"
MODELS_DIR = OUT_DIR / "models"
SUMMARY_JSON = MODELS_DIR / "model_results_summary.json"
EXCEL_OUT = OUT_DIR / "Week4_Model_Results_Summary.xlsx"

CHARTS_DIR.mkdir(parents=True, exist_ok=True)
MODELS_DIR.mkdir(parents=True, exist_ok=True)

PALETTE = {
    "navy": "#1E3A8A",
    "blue": "#2563EB",
    "crimson": "#DC2626",
    "amber": "#D97706",
    "emerald": "#059669",
    "purple": "#7C3AED",
    "slate": "#475569",
    "light_slate": "#94A3B8",
    "bg_soft": "#F8FAFC",
    "grid": "#E2E8F0",
}

MODEL_COLORS = {
    "Dummy Baseline": PALETTE["light_slate"],
    "Logistic Regression": PALETTE["navy"],
    "Decision Tree": PALETTE["amber"],
    "Random Forest": PALETTE["emerald"],
    "Parsimonious LogReg (Perf Only)": PALETTE["crimson"],
}

plt.rcParams.update({
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": PALETTE["grid"],
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "grid.alpha": 0.85,
    "font.family": "DejaVu Sans",
    "axes.titlesize": 11.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "xtick.labelsize": 8.5,
    "ytick.labelsize": 8.5,
    "legend.fontsize": 8.5,
    "figure.dpi": 150,
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
})

# Feature definitions
NUMERIC_FEATURES = [
    "Age",
    "Salary (USD)",
    "Performance Rating",
    "Experience (Years)",
    "Attendance (%)",
    "Tenure (Years)",
]
CATEGORICAL_FEATURES = ["Gender", "Department"]
CORE_FEATURES = NUMERIC_FEATURES + CATEGORICAL_FEATURES
PARSIMONIOUS_FEATURES = ["Performance Rating"]


# =============================================================================
# 1. DATA LOADING, AUDIT & FEATURE ENGINEERING
# =============================================================================
def load_and_audit_data() -> tuple[pd.DataFrame, dict[str, Any]]:
    """Load the Week 1 cleaned dataset and derive Tenure consistently with Weeks 2-3."""
    df = pd.read_excel(DATA_PATH, sheet_name=DATA_SHEET)
    df["Joining Date"] = pd.to_datetime(df["Joining Date"])

    # Snapshot reference date matches Week 2 & Week 3 (max Joining Date = 2025-11-19)
    ref_date = df["Joining Date"].max()
    df["Tenure (Years)"] = (ref_date - df["Joining Date"]).dt.days / 365.25
    df["Attrition_Binary"] = (df["Attrition Status"] == "Yes").astype(int)

    # Integrity audit
    missing_total = int(df.isna().sum().sum())
    dup_rows = int(df.duplicated().sum())
    dup_ids = int(df["Employee ID"].duplicated().sum())

    target_counts = df["Attrition Status"].value_counts().to_dict()
    n_yes = int(target_counts.get("Yes", 0))
    n_no = int(target_counts.get("No", 0))
    imbalance_ratio = round(n_no / n_yes, 2) if n_yes else None

    audit = {
        "source_file": str(DATA_PATH.name),
        "sheet_name": DATA_SHEET,
        "rows": int(len(df)),
        "raw_columns": int(len(df.columns) - 2),  # exclude engineered Tenure & Attrition_Binary
        "column_names": [c for c in df.columns if c not in ("Tenure (Years)", "Attrition_Binary")],
        "dtypes": {c: str(df[c].dtype) for c in df.columns if c not in ("Tenure (Years)", "Attrition_Binary")},
        "missing_values_total": missing_total,
        "duplicate_rows": dup_rows,
        "duplicate_employee_ids": dup_ids,
        "snapshot_reference_date": ref_date.strftime("%Y-%m-%d"),
        "tenure_mean": round(float(df["Tenure (Years)"].mean()), 2),
        "tenure_median": round(float(df["Tenure (Years)"].median()), 2),
        "target_column": "Attrition Status",
        "target_yes": n_yes,
        "target_no": n_no,
        "attrition_rate_pct": round(100.0 * n_yes / len(df), 2),
        "imbalance_ratio_no_to_yes": imbalance_ratio,
        "unique_job_roles": int(df["Job Role"].nunique()),
        "dropped_columns_rationale": {
            "Employee ID": "Unique row identifier (120/120 unique); carries no generalizable predictive signal.",
            "Joining Date": "Raw timestamp converted to numeric Tenure (Years) relative to 2025-11-19 snapshot.",
            "Job Role": "High cardinality (25 roles across n=120; avg 4.8 rows/role). Excluded from core models to prevent severe sparse overfitting.",
        },
        "descriptive_stats": {
            col: {
                "mean": round(float(df[col].mean()), 2),
                "median": round(float(df[col].median()), 2),
                "std": round(float(df[col].std()), 2),
                "min": round(float(df[col].min()), 2),
                "max": round(float(df[col].max()), 2),
            }
            for col in NUMERIC_FEATURES
        },
        "univariate_auc": {
            col: {
                "raw_auc": round(float(roc_auc_score(df["Attrition_Binary"], df[col])), 4),
                "direction_adjusted_auc": round(
                    float(max(
                        roc_auc_score(df["Attrition_Binary"], df[col]),
                        1.0 - roc_auc_score(df["Attrition_Binary"], df[col]),
                    )),
                    4,
                ),
                "relationship": "Lower values -> higher attrition risk"
                if roc_auc_score(df["Attrition_Binary"], df[col]) < 0.5
                else "Higher values -> higher attrition risk",
            }
            for col in NUMERIC_FEATURES
        },
    }
    return df, audit


def make_preprocessor(num_cols: list[str], cat_cols: list[str]) -> ColumnTransformer:
    """Create a leakage-free ColumnTransformer fitted strictly inside training folds."""
    transformers = []
    if num_cols:
        transformers.append(("num", StandardScaler(), num_cols))
    if cat_cols:
        transformers.append((
            "cat",
            OneHotEncoder(handle_unknown="ignore", sparse_output=False),
            cat_cols,
        ))
    return ColumnTransformer(transformers=transformers, remainder="drop")


def get_feature_names(preprocessor: ColumnTransformer, num_cols: list[str], cat_cols: list[str]) -> list[str]:
    """Extract clean readable feature names from a fitted ColumnTransformer."""
    names = list(num_cols)
    if cat_cols:
        ohe = preprocessor.named_transformers_["cat"]
        names.extend(list(ohe.get_feature_names_out(cat_cols)))
    return names


def evaluate_predictions(y_true: np.ndarray, y_pred: np.ndarray, y_prob: np.ndarray) -> dict[str, Any]:
    """Compute all required binary classification metrics and confusion matrix (6-dec precision avoids double-rounding)."""
    cm = confusion_matrix(y_true, y_pred, labels=[0, 1])
    tn, fp, fn, tp = (int(v) for v in cm.ravel())
    return {
        "accuracy": round(float(accuracy_score(y_true, y_pred)), 6),
        "balanced_accuracy": round(float(balanced_accuracy_score(y_true, y_pred)), 6),
        "precision": round(float(precision_score(y_true, y_pred, zero_division=0)), 6),
        "recall": round(float(recall_score(y_true, y_pred, zero_division=0)), 6),
        "f1": round(float(f1_score(y_true, y_pred, zero_division=0)), 6),
        "roc_auc": round(float(roc_auc_score(y_true, y_prob)), 6),
        "pr_auc": round(float(average_precision_score(y_true, y_prob)), 6),
        "confusion_matrix": {"tn": tn, "fp": fp, "fn": fn, "tp": tp},
        "predicted_positives": int(y_pred.sum()),
    }


def cv_summary(pipe: Pipeline, X: pd.DataFrame, y: pd.Series, cv_obj) -> dict[str, dict[str, float]]:
    """Run cross-validation and return mean & std for key classification metrics (zero_division=0 prevents warnings)."""
    scoring = {
        "accuracy": "accuracy",
        "balanced_accuracy": "balanced_accuracy",
        "precision": make_scorer(precision_score, zero_division=0),
        "recall": make_scorer(recall_score, zero_division=0),
        "f1": make_scorer(f1_score, zero_division=0),
        "roc_auc": "roc_auc",
        "pr_auc": "average_precision",
    }
    res = cross_validate(pipe, X, y, cv=cv_obj, scoring=scoring, n_jobs=1)
    out = {}
    for metric in scoring:
        vals = res[f"test_{metric}"]
        out[metric] = {
            "mean": round(float(np.mean(vals)), 6),
            "std": round(float(np.std(vals)), 6),
        }
    return out


# =============================================================================
# 2. MODEL TRAINING, TUNING & ABLATION
# =============================================================================
def train_and_evaluate(df: pd.DataFrame) -> dict[str, Any]:
    """Train baseline, balanced, and tuned models; compute holdout, CV5, and 5x5 RCV metrics."""
    X = df[CORE_FEATURES].copy()
    y = df["Attrition_Binary"].copy()

    # Required 80/20 stratified train-test split with fixed random seed
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.20, stratify=y, random_state=RANDOM_SEED
    )

    cv5_train = StratifiedKFold(n_splits=5, shuffle=True, random_state=RANDOM_SEED)
    rskf_5x5 = RepeatedStratifiedKFold(n_splits=5, n_repeats=5, random_state=RANDOM_SEED)

    pre_core = make_preprocessor(NUMERIC_FEATURES, CATEGORICAL_FEATURES)

    # 2A. Unweighted vs. Balanced Baseline Experiment (documents class-imbalance decision)
    imbalance_comparison = {}
    imbalance_specs = [
        ("Dummy Baseline", DummyClassifier(strategy="most_frequent")),
        ("Logistic Regression (Unweighted)", LogisticRegression(random_state=RANDOM_SEED, max_iter=1000)),
        ("Logistic Regression (Balanced)", LogisticRegression(class_weight="balanced", random_state=RANDOM_SEED, max_iter=1000)),
        ("Decision Tree (Unweighted, d=3)", DecisionTreeClassifier(max_depth=3, min_samples_leaf=5, random_state=RANDOM_SEED)),
        ("Decision Tree (Balanced, d=3)", DecisionTreeClassifier(max_depth=3, min_samples_leaf=5, class_weight="balanced", random_state=RANDOM_SEED)),
        ("Random Forest (Unweighted, d=4)", RandomForestClassifier(n_estimators=100, max_depth=4, min_samples_leaf=4, random_state=RANDOM_SEED)),
        ("Random Forest (Balanced, d=4)", RandomForestClassifier(n_estimators=100, max_depth=4, min_samples_leaf=4, class_weight="balanced", random_state=RANDOM_SEED)),
    ]
    for label, clf in imbalance_specs:
        pipe = Pipeline([("pre", pre_core), ("clf", clf)])
        pipe.fit(X_train, y_train)
        yp = pipe.predict(X_test)
        ypr = pipe.predict_proba(X_test)[:, 1]
        imbalance_comparison[label] = {
            "holdout": evaluate_predictions(y_test.values, yp, ypr),
            "cv5_train": cv_summary(pipe, X_train, y_train, cv5_train),
        }

    # 2B. Hyperparameter Tuning via GridSearchCV (strictly on Training Set!)
    param_grids = {
        "Logistic Regression": (
            LogisticRegression(random_state=RANDOM_SEED, max_iter=1000),
            {
                "clf__C": [0.05, 0.1, 0.5, 1.0, 2.0],
                "clf__class_weight": ["balanced"],
            },
        ),
        "Decision Tree": (
            DecisionTreeClassifier(random_state=RANDOM_SEED),
            {
                "clf__max_depth": [2, 3, 4, 5],
                "clf__min_samples_leaf": [4, 6, 8],
                "clf__criterion": ["gini", "entropy"],
                "clf__class_weight": ["balanced"],
            },
        ),
        "Random Forest": (
            RandomForestClassifier(random_state=RANDOM_SEED),
            {
                "clf__n_estimators": [100],
                "clf__max_depth": [2, 3, 4],
                "clf__min_samples_leaf": [3, 5, 7],
                "clf__class_weight": ["balanced"],
            },
        ),
    }

    trained_pipelines: dict[str, Pipeline] = {}
    model_results: dict[str, Any] = {}
    holdout_probs: dict[str, np.ndarray] = {}

    # Dummy baseline first
    dummy_pipe = Pipeline([("pre", pre_core), ("clf", DummyClassifier(strategy="most_frequent"))])
    dummy_pipe.fit(X_train, y_train)
    dummy_yp = dummy_pipe.predict(X_test)
    dummy_ypr = dummy_pipe.predict_proba(X_test)[:, 1]
    trained_pipelines["Dummy Baseline"] = dummy_pipe
    holdout_probs["Dummy Baseline"] = dummy_ypr
    model_results["Dummy Baseline"] = {
        "best_params": {"strategy": "most_frequent"},
        "cv_tuning_best_roc_auc": 0.5,
        "holdout": evaluate_predictions(y_test.values, dummy_yp, dummy_ypr),
        "cv5_train": cv_summary(dummy_pipe, X_train, y_train, cv5_train),
        "rskf_5x5_full": cv_summary(dummy_pipe, X, y, rskf_5x5),
    }

    # Tune and evaluate the 3 core ML algorithms
    for name, (estimator, grid) in param_grids.items():
        pipe = Pipeline([("pre", pre_core), ("clf", estimator)])
        gs = GridSearchCV(
            pipe,
            param_grid=grid,
            scoring="roc_auc",
            cv=cv5_train,
            n_jobs=1,
            refit=True,
        )
        gs.fit(X_train, y_train)
        best_pipe = gs.best_estimator_
        yp = best_pipe.predict(X_test)
        ypr = best_pipe.predict_proba(X_test)[:, 1]

        trained_pipelines[name] = best_pipe
        holdout_probs[name] = ypr

        clean_params = {k.replace("clf__", ""): v for k, v in gs.best_params_.items()}
        model_results[name] = {
            "best_params": clean_params,
            "cv_tuning_best_roc_auc": round(float(gs.best_score_), 4),
            "holdout": evaluate_predictions(y_test.values, yp, ypr),
            "cv5_train": cv_summary(best_pipe, X_train, y_train, cv5_train),
            "rskf_5x5_full": cv_summary(best_pipe, X, y, rskf_5x5),
        }

    # 2C. Parsimonious Benchmark Model (Performance Rating Only — Week 2 significant driver)
    X_tr_p = X_train[PARSIMONIOUS_FEATURES]
    X_te_p = X_test[PARSIMONIOUS_FEATURES]
    X_full_p = X[PARSIMONIOUS_FEATURES]
    pre_perf = make_preprocessor(PARSIMONIOUS_FEATURES, [])
    perf_pipe = Pipeline([
        ("pre", pre_perf),
        ("clf", LogisticRegression(C=0.5, class_weight="balanced", random_state=RANDOM_SEED, max_iter=1000)),
    ])
    perf_pipe.fit(X_tr_p, y_train)
    perf_yp = perf_pipe.predict(X_te_p)
    perf_ypr = perf_pipe.predict_proba(X_te_p)[:, 1]
    trained_pipelines["Parsimonious LogReg (Perf Only)"] = perf_pipe
    holdout_probs["Parsimonious LogReg (Perf Only)"] = perf_ypr
    model_results["Parsimonious LogReg (Perf Only)"] = {
        "best_params": {"C": 0.5, "class_weight": "balanced", "features": PARSIMONIOUS_FEATURES},
        "cv_tuning_best_roc_auc": round(
            float(cv_summary(perf_pipe, X_tr_p, y_train, cv5_train)["roc_auc"]["mean"]), 4
        ),
        "holdout": evaluate_predictions(y_test.values, perf_yp, perf_ypr),
        "cv5_train": cv_summary(perf_pipe, X_tr_p, y_train, cv5_train),
        "rskf_5x5_full": cv_summary(perf_pipe, X_full_p, y, rskf_5x5),
    }

    # 2D. Identify best multi-feature model by 5x5 Repeated CV ROC-AUC (ties broken by F1)
    core_candidates = ["Logistic Regression", "Decision Tree", "Random Forest"]
    best_multi_name = max(
        core_candidates,
        key=lambda n: (
            model_results[n]["rskf_5x5_full"]["roc_auc"]["mean"],
            model_results[n]["rskf_5x5_full"]["f1"]["mean"],
        ),
    )

    # 2E. Feature-Set Ablation Experiment (5x5 Repeated Stratified CV, fixed representative settings)
    ablation_sets = [
        ("Core (8 raw / 16 encoded)", NUMERIC_FEATURES, CATEGORICAL_FEATURES),
        ("Numeric Only (6 features)", NUMERIC_FEATURES, []),
        ("Performance Rating Only (1)", PARSIMONIOUS_FEATURES, []),
    ]
    ablation_results: list[dict[str, Any]] = []
    for set_label, n_cols, c_cols in ablation_sets:
        pre_s = make_preprocessor(n_cols, c_cols)
        X_s = df[n_cols + c_cols]
        n_enc = len(n_cols) + sum(df[c].nunique() for c in c_cols)
        epv = round(float(y.sum()) / n_enc, 2)
        for alg_label, clf in [
            ("Logistic Regression", LogisticRegression(C=0.5, class_weight="balanced", random_state=RANDOM_SEED, max_iter=1000)),
            ("Decision Tree", DecisionTreeClassifier(max_depth=3, min_samples_leaf=5, class_weight="balanced", random_state=RANDOM_SEED)),
            ("Random Forest", RandomForestClassifier(n_estimators=100, max_depth=3, min_samples_leaf=4, class_weight="balanced", random_state=RANDOM_SEED)),
        ]:
            pipe = Pipeline([("pre", pre_s), ("clf", clf)])
            stats = cv_summary(pipe, X_s, y, rskf_5x5)
            ablation_results.append({
                "feature_set": set_label,
                "encoded_features": n_enc,
                "events_per_variable": epv,
                "algorithm": alg_label,
                "roc_auc_mean": stats["roc_auc"]["mean"],
                "roc_auc_std": stats["roc_auc"]["std"],
                "f1_mean": stats["f1"]["mean"],
                "recall_mean": stats["recall"]["mean"],
                "balanced_acc_mean": stats["balanced_accuracy"]["mean"],
            })

    # 2F. Feature Importance (RF impurity, LogReg standardized coefs, DT importance, Permutation Importance on Train CV / Full)
    lr_pipe = trained_pipelines["Logistic Regression"]
    dt_pipe = trained_pipelines["Decision Tree"]
    rf_pipe = trained_pipelines["Random Forest"]

    feat_names = get_feature_names(lr_pipe.named_steps["pre"], NUMERIC_FEATURES, CATEGORICAL_FEATURES)

    lr_coefs = lr_pipe.named_steps["clf"].coef_[0]
    dt_imps = dt_pipe.named_steps["clf"].feature_importances_
    rf_imps = rf_pipe.named_steps["clf"].feature_importances_

    # Permutation importance (on raw core columns using test set & best multi-feature model — unbiased view)
    # Also compute on training set via 5-fold? Better: compute on test set (n=24) AND note high variance,
    # plus compute standardized coefficient odds ratios from Logistic Regression.
    perm_test = permutation_importance(
        rf_pipe, X_test, y_test, scoring="roc_auc", n_repeats=20, random_state=RANDOM_SEED
    )
    perm_train = permutation_importance(
        rf_pipe, X_train, y_train, scoring="roc_auc", n_repeats=20, random_state=RANDOM_SEED
    )

    feature_importance_table = []
    for i, fname in enumerate(feat_names):
        feature_importance_table.append({
            "feature": fname,
            "lr_coef": round(float(lr_coefs[i]), 4),
            "lr_odds_ratio": round(float(np.exp(lr_coefs[i])), 4),
            "dt_importance": round(float(dt_imps[i]), 4),
            "rf_importance": round(float(rf_imps[i]), 4),
        })

    perm_importance_table = []
    for i, col in enumerate(CORE_FEATURES):
        perm_importance_table.append({
            "feature": col,
            "train_perm_auc_mean": round(float(perm_train.importances_mean[i]), 4),
            "train_perm_auc_std": round(float(perm_train.importances_std[i]), 4),
            "test_perm_auc_mean": round(float(perm_test.importances_mean[i]), 4),
            "test_perm_auc_std": round(float(perm_test.importances_std[i]), 4),
        })
    perm_importance_table.sort(key=lambda r: r["train_perm_auc_mean"], reverse=True)

    # 2G. Sample Test-Set Predictions (all 24 holdout rows saved; showcase 6 diverse records)
    test_df = df.loc[X_test.index].copy()
    test_df["Prob_LogReg"] = np.round(holdout_probs["Logistic Regression"], 4)
    test_df["Prob_DT"] = np.round(holdout_probs["Decision Tree"], 4)
    test_df["Prob_RF"] = np.round(holdout_probs["Random Forest"], 4)
    test_df["Prob_PerfOnly"] = np.round(holdout_probs["Parsimonious LogReg (Perf Only)"], 4)
    best_prob_col = {
        "Logistic Regression": "Prob_LogReg",
        "Decision Tree": "Prob_DT",
        "Random Forest": "Prob_RF",
    }[best_multi_name]
    test_df["Pred_BestMulti"] = np.where(test_df[best_prob_col] >= 0.50, "Yes", "No")
    test_df["Pred_PerfOnly"] = np.where(test_df["Prob_PerfOnly"] >= 0.50, "Yes", "No")

    # Select 6 illustrative sample records spanning low/mid/high perf & Yes/No actuals
    sample_records_df = pd.concat([
        test_df[test_df["Attrition Status"] == "Yes"].sort_values("Performance Rating").head(3),
        test_df[test_df["Attrition Status"] == "No"].sort_values("Performance Rating", ascending=True).head(1),
        test_df[test_df["Attrition Status"] == "No"].sort_values("Performance Rating", ascending=False).head(2),
    ]).drop_duplicates(subset=["Employee ID"]).head(6)

    def risk_band(p: float) -> str:
        if p >= 0.60:
            return "Elevated Risk"
        if p >= 0.40:
            return "Moderate Risk"
        return "Lower Risk"

    sample_records = []
    for _, row in sample_records_df.iterrows():
        p_multi = float(row[best_prob_col])
        p_perf = float(row["Prob_PerfOnly"])
        sample_records.append({
            "Employee ID": str(row["Employee ID"]),
            "Department": str(row["Department"]),
            "Job Role": str(row["Job Role"]),
            "Age": int(row["Age"]),
            "Gender": str(row["Gender"]),
            "Salary (USD)": int(row["Salary (USD)"]),
            "Performance Rating": int(row["Performance Rating"]),
            "Experience (Years)": int(row["Experience (Years)"]),
            "Attendance (%)": float(row["Attendance (%)"]),
            "Tenure (Years)": round(float(row["Tenure (Years)"]), 2),
            "Actual_Attrition": str(row["Attrition Status"]),
            "Prob_LogReg": float(row["Prob_LogReg"]),
            "Prob_DT": float(row["Prob_DT"]),
            "Prob_RF": float(row["Prob_RF"]),
            "Prob_PerfOnly": p_perf,
            "BestMulti_RiskBand": risk_band(p_multi),
            "PerfOnly_RiskBand": risk_band(p_perf),
        })

    # 2H. Threshold sensitivity for best parsimonious model (5-fold out-of-fold check)
    oof_probs_perf = cross_val_predict(
        perf_pipe, X_full_p, y, cv=cv5_train, method="predict_proba"
    )[:, 1]
    threshold_analysis = []
    for thr in [0.30, 0.40, 0.50, 0.60, 0.70]:
        pred_t = (oof_probs_perf >= thr).astype(int)
        threshold_analysis.append({
            "threshold": thr,
            "accuracy": round(float(accuracy_score(y, pred_t)), 4),
            "precision": round(float(precision_score(y, pred_t, zero_division=0)), 4),
            "recall": round(float(recall_score(y, pred_t, zero_division=0)), 4),
            "f1": round(float(f1_score(y, pred_t, zero_division=0)), 4),
            "flagged_count": int(pred_t.sum()),
        })

    # Save trained models
    best_model_path = MODELS_DIR / "best_attrition_model.joblib"
    parsimonious_model_path = MODELS_DIR / "parsimonious_perf_model.joblib"
    all_models_path = MODELS_DIR / "all_trained_models.joblib"

    joblib.dump(trained_pipelines[best_multi_name], best_model_path)
    joblib.dump(trained_pipelines["Parsimonious LogReg (Perf Only)"], parsimonious_model_path)
    joblib.dump(
        {
            "pipelines": trained_pipelines,
            "best_multi_feature_model": best_multi_name,
            "core_features": CORE_FEATURES,
            "parsimonious_features": PARSIMONIOUS_FEATURES,
            "random_seed": RANDOM_SEED,
            "snapshot_date": df["Joining Date"].max().strftime("%Y-%m-%d"),
        },
        all_models_path,
    )

    return {
        "split_info": {
            "test_size": 0.20,
            "random_seed": RANDOM_SEED,
            "stratified": True,
            "train_rows": int(len(X_train)),
            "train_yes": int(y_train.sum()),
            "train_no": int((y_train == 0).sum()),
            "test_rows": int(len(X_test)),
            "test_yes": int(y_test.sum()),
            "test_no": int((y_test == 0).sum()),
        },
        "best_multi_feature_model": best_multi_name,
        "imbalance_comparison": imbalance_comparison,
        "models": model_results,
        "ablation": ablation_results,
        "feature_importance": feature_importance_table,
        "permutation_importance": perm_importance_table,
        "threshold_analysis_perf_model": threshold_analysis,
        "sample_records": sample_records,
        "saved_model_files": [
            str(best_model_path.relative_to(OUT_DIR)),
            str(parsimonious_model_path.relative_to(OUT_DIR)),
            str(all_models_path.relative_to(OUT_DIR)),
        ],
        "_runtime": {
            "X_train": X_train,
            "X_test": X_test,
            "y_train": y_train,
            "y_test": y_test,
            "trained_pipelines": trained_pipelines,
            "holdout_probs": holdout_probs,
            "test_df": test_df,
            "sample_records_df": sample_records_df,
            "cv5_train": cv5_train,
            "rskf_5x5": rskf_5x5,
            "X": X,
            "y": y,
        },
    }


# =============================================================================
# 3. PUBLICATION-GRADE VISUALIZATIONS (300 DPI PNG)
# =============================================================================
def plot_eda_overview(df: pd.DataFrame) -> None:
    """Chart 1: Target distribution and key attrition patterns (EDA)."""
    fig, axes = plt.subplots(2, 2, figsize=(13.5, 9.2))
    fig.suptitle(
        "Exploratory Data Analysis: Employee Attrition Patterns (n = 120)",
        fontsize=14.5, fontweight="bold", y=0.985, color=PALETTE["navy"],
    )

    # Panel A: Target class distribution
    ax = axes[0, 0]
    counts = df["Attrition Status"].value_counts().reindex(["No", "Yes"])
    bars = ax.bar(counts.index, counts.values, color=[PALETTE["navy"], PALETTE["crimson"]], width=0.52, edgecolor="white", linewidth=1.2)
    for bar, val in zip(bars, counts.values):
        pct = 100.0 * val / len(df)
        ax.text(bar.get_x() + bar.get_width() / 2, val + 2.2, f"{val} ({pct:.1f}%)", ha="center", va="bottom", fontweight="bold", fontsize=10)
    ax.set_title("A. Target Class Distribution (3.44 : 1 Imbalance)")
    ax.set_xlabel("Attrition Status")
    ax.set_ylabel("Number of Employees")
    ax.set_ylim(0, 112)
    ax.set_xticks([0, 1])
    ax.set_xticklabels(["No (Retained)", "Yes (Left)"])

    # Panel B: Attrition rate by Performance Rating
    ax = axes[0, 1]
    perf_grp = df.groupby("Performance Rating")["Attrition_Binary"].agg(["count", "sum", "mean"]).reset_index()
    perf_grp["rate_pct"] = perf_grp["mean"] * 100
    bar_cols = [PALETTE["crimson"] if r <= 2 else (PALETTE["amber"] if r == 3 else PALETTE["emerald"]) for r in perf_grp["Performance Rating"]]
    bars = ax.bar(perf_grp["Performance Rating"].astype(str), perf_grp["rate_pct"], color=bar_cols, width=0.6, edgecolor="white", linewidth=1.1)
    for bar, _, row in zip(bars, perf_grp["rate_pct"], perf_grp.itertuples()):
        ax.text(bar.get_x() + bar.get_width() / 2, row.rate_pct + 1.8, f"{row.rate_pct:.1f}%\n({int(row.sum)}/{int(row.count)})", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axhline(22.5, color=PALETTE["slate"], linestyle="--", linewidth=1.2, label="Overall Rate (22.5%)")
    ax.set_title("B. Attrition Rate by Performance Rating (Strongest Signal)")
    ax.set_xlabel("Performance Rating (1 = Low, 5 = High)")
    ax.set_ylabel("Attrition Rate (%)")
    ax.set_ylim(0, 68)
    ax.legend(loc="upper right")

    # Panel C: Attrition rate by Department
    ax = axes[1, 0]
    dept_grp = df.groupby("Department")["Attrition_Binary"].agg(["count", "sum", "mean"]).reset_index()
    dept_grp["rate_pct"] = dept_grp["mean"] * 100
    dept_grp = dept_grp.sort_values("rate_pct", ascending=True)
    d_cols = [PALETTE["crimson"] if v >= 30 else (PALETTE["amber"] if v >= 20 else PALETTE["navy"]) for v in dept_grp["rate_pct"]]
    bars = ax.barh(dept_grp["Department"], dept_grp["rate_pct"], color=d_cols, height=0.6, edgecolor="white", linewidth=1.1)
    for bar, row in zip(bars, dept_grp.itertuples()):
        ax.text(row.rate_pct + 0.8, bar.get_y() + bar.get_height() / 2, f"{row.rate_pct:.0f}% ({int(row.sum)}/{int(row.count)})", va="center", ha="left", fontsize=8.5, fontweight="bold")
    ax.axvline(22.5, color=PALETTE["slate"], linestyle="--", linewidth=1.2, label="Overall (22.5%)")
    ax.set_title("C. Attrition Rate by Department (n = 20/dept — Exploratory)")
    ax.set_xlabel("Attrition Rate (%)")
    ax.set_xlim(0, 48)
    ax.legend(loc="lower right")

    # Panel D: Age distribution by Attrition Status (boxplot + strip)
    ax = axes[1, 1]
    order = ["No", "Yes"]
    sns.boxplot(
        data=df, x="Attrition Status", y="Age", hue="Attrition Status", order=order,
        palette={"No": "#BFDBFE", "Yes": "#FECACA"}, width=0.45, linewidth=1.2, ax=ax, showfliers=False, legend=False,
    )
    sns.stripplot(
        data=df, x="Attrition Status", y="Age", hue="Attrition Status", order=order,
        palette={"No": PALETTE["navy"], "Yes": PALETTE["crimson"]}, size=5.5, alpha=0.65, jitter=0.18, ax=ax, legend=False,
    )
    m_no = df.loc[df["Attrition Status"] == "No", "Age"].mean()
    m_yes = df.loc[df["Attrition Status"] == "Yes", "Age"].mean()
    ax.set_title(f"D. Employee Age by Attrition (Mean: {m_no:.1f} No vs {m_yes:.1f} Yes)")
    ax.set_xlabel("Attrition Status")
    ax.set_ylabel("Age (Years)")
    ax.set_xticks([0, 1])
    ax.set_xticklabels(["No (Retained)", "Yes (Left)"])

    fig.text(
        0.5, 0.008,
        "Source: HR_Cleaned_Dataset.xlsx (Week 1 validated snapshot, n = 120). Note: Performance Rating is the only statistically significant predictor (Week 2: p = 0.029 Welch's t / 0.036 Mann-Whitney).",
        ha="center", fontsize=8.2, color=PALETTE["slate"], style="italic",
    )
    plt.tight_layout(rect=[0, 0.025, 1, 0.96])
    fig.savefig(CHARTS_DIR / "01_eda_attrition_overview.png")
    plt.close(fig)


def plot_confusion_matrices(res: dict[str, Any]) -> None:
    """Chart 2: Side-by-side Confusion Matrices (Holdout Test Set, n = 24)."""
    rt = res["_runtime"]
    y_test = rt["y_test"].values
    models_to_plot = ["Logistic Regression", "Decision Tree", "Random Forest"]

    fig, axes = plt.subplots(1, 3, figsize=(14.5, 4.7))
    fig.suptitle(
        "Confusion Matrices — 80/20 Stratified Holdout Test Set (n = 24: 19 Retained, 5 Left)",
        fontsize=13.5, fontweight="bold", y=1.01, color=PALETTE["navy"],
    )

    quad_labels = [["TN", "FP"], ["FN", "TP"]]
    for ax, name in zip(axes, models_to_plot):
        pipe = rt["trained_pipelines"][name]
        yp = pipe.predict(rt["X_test"])
        cm = confusion_matrix(y_test, yp, labels=[0, 1])
        row_sums = cm.sum(axis=1, keepdims=True)
        cm_pct = np.divide(cm, row_sums, out=np.zeros_like(cm, dtype=float), where=row_sums != 0) * 100

        annots = np.empty_like(cm, dtype=object)
        for r in range(2):
            for c in range(2):
                annots[r, c] = f"{quad_labels[r][c]}\n{cm[r, c]}\n({cm_pct[r, c]:.1f}%)"

        sns.heatmap(
            cm, annot=annots, fmt="", cmap="Blues", cbar=False,
            linewidths=1.5, linecolor="white", ax=ax,
            xticklabels=["Pred: No", "Pred: Yes"],
            yticklabels=["Actual: No", "Actual: Yes"],
            annot_kws={"fontsize": 10.5, "fontweight": "bold"},
            vmin=0, vmax=19,
        )
        ax.grid(False)
        m = res["models"][name]["holdout"]
        ax.set_title(
            f"{name} (Balanced)\nAcc={m['accuracy']:.2f} | Rec={m['recall']:.2f} | F1={m['f1']:.2f} | AUC={m['roc_auc']:.2f}",
            fontsize=10.2, fontweight="bold", pad=10,
        )
        ax.tick_params(axis="both", labelsize=9)

    fig.text(
        0.5, -0.04,
        "Percentages are row-normalized (Recall = TP / [TP+FN]). Caution: Only 5 positive attrition cases appear in the 20% holdout split — see 5-fold CV charts for stable estimates.",
        ha="center", fontsize=8.3, color=PALETTE["slate"], style="italic",
    )
    plt.tight_layout()
    fig.savefig(CHARTS_DIR / "02_confusion_matrix.png")
    plt.close(fig)


def plot_roc_curves(res: dict[str, Any]) -> None:
    """Chart 3: Holdout ROC Curves + 5x5 Repeated Stratified CV Mean ROC Curves."""
    rt = res["_runtime"]
    y_test = rt["y_test"].values
    X, y = rt["X"], rt["y"]
    rskf = rt["rskf_5x5"]

    fig, axes = plt.subplots(1, 2, figsize=(13.8, 5.6))
    fig.suptitle(
        "ROC Curves: Holdout Test Set vs. 5×5 Repeated Stratified Cross-Validation",
        fontsize=14, fontweight="bold", y=1.01, color=PALETTE["navy"],
    )

    plot_list = [
        ("Logistic Regression", CORE_FEATURES, "-"),
        ("Decision Tree", CORE_FEATURES, "-"),
        ("Random Forest", CORE_FEATURES, "-"),
        ("Parsimonious LogReg (Perf Only)", PARSIMONIOUS_FEATURES, "--"),
    ]

    # Panel A: Holdout ROC
    ax = axes[0]
    for name, _, ls in plot_list:
        probs = rt["holdout_probs"][name]
        fpr, tpr, _ = roc_curve(y_test, probs)
        auc_val = roc_auc_score(y_test, probs)
        ax.plot(fpr, tpr, linestyle=ls, linewidth=2.2, color=MODEL_COLORS[name], label=f"{name} (AUC = {auc_val:.3f})")
    ax.plot([0, 1], [0, 1], linestyle=":", linewidth=1.6, color=PALETTE["slate"], label="Random Chance (AUC = 0.500)")
    ax.set_title("A. 80/20 Holdout Test Set ROC (n = 24, 5 Positives)")
    ax.set_xlabel("False Positive Rate (1 − Specificity)")
    ax.set_ylabel("True Positive Rate (Recall)")
    ax.set_xlim(-0.02, 1.02)
    ax.set_ylim(-0.02, 1.02)
    ax.legend(loc="lower right", fontsize=8.1, framealpha=0.95)

    # Panel B: 5x5 Repeated Stratified CV Mean ROC (much lower variance!)
    ax = axes[1]
    mean_fpr = np.linspace(0, 1, 101)
    for name, cols, ls in plot_list:
        # Clone fresh estimator spec matching tuned params
        base_pipe = rt["trained_pipelines"][name]
        tprs = []
        aucs = []
        for tr_idx, va_idx in rskf.split(X[cols], y):
            p = clone(base_pipe)
            p.fit(X[cols].iloc[tr_idx], y.iloc[tr_idx])
            pr = p.predict_proba(X[cols].iloc[va_idx])[:, 1]
            fpr, tpr, _ = roc_curve(y.iloc[va_idx], pr)
            interp_tpr = np.interp(mean_fpr, fpr, tpr)
            interp_tpr[0] = 0.0
            tprs.append(interp_tpr)
            aucs.append(roc_auc_score(y.iloc[va_idx], pr))
        mean_tpr = np.mean(tprs, axis=0)
        mean_tpr[-1] = 1.0
        mean_auc = float(np.mean(aucs))
        std_auc = float(np.std(aucs))
        ax.plot(
            mean_fpr, mean_tpr, linestyle=ls, linewidth=2.2, color=MODEL_COLORS[name],
            label=f"{name} (AUC = {mean_auc:.3f} ± {std_auc:.3f})",
        )
        if name == "Parsimonious LogReg (Perf Only)":
            std_tpr = np.std(tprs, axis=0)
            ax.fill_between(
                mean_fpr,
                np.maximum(mean_tpr - std_tpr, 0),
                np.minimum(mean_tpr + std_tpr, 1),
                color=MODEL_COLORS[name], alpha=0.10,
            )

    ax.plot([0, 1], [0, 1], linestyle=":", linewidth=1.6, color=PALETTE["slate"], label="Random Chance (AUC = 0.500)")
    ax.set_title("B. 5×5 Repeated Stratified CV Mean ROC (25 Folds)")
    ax.set_xlabel("False Positive Rate (1 − Specificity)")
    ax.set_ylabel("Mean True Positive Rate (Recall)")
    ax.set_xlim(-0.02, 1.02)
    ax.set_ylim(-0.02, 1.02)
    ax.legend(loc="lower right", fontsize=8.0, framealpha=0.95)

    fig.text(
        0.5, -0.02,
        "Shaded band in Panel B shows ±1 SD for the parsimonious benchmark. Curves above the diagonal indicate discrimination better than random guessing.",
        ha="center", fontsize=8.3, color=PALETTE["slate"], style="italic",
    )
    plt.tight_layout()
    fig.savefig(CHARTS_DIR / "03_roc_curve.png")
    plt.close(fig)


def plot_feature_importance(res: dict[str, Any]) -> None:
    """Chart 4: Multi-perspective Feature Importance (RF Gini, Permutation AUC, LogReg Coefs)."""
    fi_df = pd.DataFrame(res["feature_importance"])
    perm_df = pd.DataFrame(res["permutation_importance"])

    fig, axes = plt.subplots(1, 3, figsize=(16.0, 5.8))
    fig.suptitle(
        "Feature Importance & Directional Influence on Attrition Predictions",
        fontsize=14, fontweight="bold", y=1.01, color=PALETTE["navy"],
    )

    # Panel A: Random Forest Gini Importance (Top 10)
    ax = axes[0]
    top_rf = fi_df.sort_values("rf_importance", ascending=True).tail(10)
    clean_names_a = [s.replace("Department_", "Dept: ").replace("Gender_", "Gender: ") for s in top_rf["feature"]]
    cols_a = [PALETTE["crimson"] if "Performance Rating" in s else PALETTE["emerald"] for s in top_rf["feature"]]
    bars = ax.barh(clean_names_a, top_rf["rf_importance"], color=cols_a, height=0.65, edgecolor="white")
    for bar, val in zip(bars, top_rf["rf_importance"]):
        ax.text(val + 0.005, bar.get_y() + bar.get_height() / 2, f"{val:.3f}", va="center", fontsize=8)
    ax.set_title("A. Random Forest Importance\n(Mean Decrease in Gini Impurity)")
    ax.set_xlabel("Relative Importance")
    ax.set_xlim(0, top_rf["rf_importance"].max() * 1.24)

    # Panel B: Permutation Importance (Raw Core Features, Train 30 repeats)
    ax = axes[1]
    perm_plot = perm_df.sort_values("train_perm_auc_mean", ascending=True)
    cols_b = [PALETTE["crimson"] if "Performance Rating" in s else (PALETTE["navy"] if v > 0 else PALETTE["light_slate"])
              for s, v in zip(perm_plot["feature"], perm_plot["train_perm_auc_mean"])]
    ax.barh(
        perm_plot["feature"], perm_plot["train_perm_auc_mean"],
        xerr=perm_plot["train_perm_auc_std"], color=cols_b, height=0.6, capsize=3, ecolor=PALETTE["slate"],
    )
    ax.axvline(0, color=PALETTE["slate"], linewidth=1.0)
    ax.set_title("B. RF Permutation Importance (Training)\n(AUC Drop When Feature Shuffled, ±1 SD)")
    ax.set_xlabel("Mean Decrease in ROC-AUC")

    # Panel C: Logistic Regression Standardized Coefficients (Top 10 by |coef|)
    ax = axes[2]
    top_lr = fi_df.assign(abs_coef=fi_df["lr_coef"].abs()).sort_values("abs_coef", ascending=True).tail(10)
    clean_names_c = [s.replace("Department_", "Dept: ").replace("Gender_", "Gender: ") for s in top_lr["feature"]]
    cols_c = [PALETTE["crimson"] if v > 0 else PALETTE["navy"] for v in top_lr["lr_coef"]]
    bars = ax.barh(clean_names_c, top_lr["lr_coef"], color=cols_c, height=0.65, edgecolor="white")
    for bar, val in zip(bars, top_lr["lr_coef"]):
        offset = 0.01 if val >= 0 else -0.01
        ha = "left" if val >= 0 else "right"
        ax.text(val + offset, bar.get_y() + bar.get_height() / 2, f"{val:+.2f}", va="center", ha=ha, fontsize=7.8)
    ax.axvline(0, color=PALETTE["slate"], linewidth=1.0)
    ax.set_title("C. Logistic Regression Coefficients\n(Red = Higher Risk, Navy = Lower Risk)")
    ax.set_xlabel("Standardized Log-Odds Coefficient")
    max_abs = top_lr["abs_coef"].max()
    ax.set_xlim(-max_abs * 1.32, max_abs * 1.32)

    fig.text(
        0.5, -0.03,
        "Key ML Insight: Random Forest (Panels A–B) concentrates importance on high-cardinality continuous features (Salary, Tenure, Age, Attendance) — a classic small-sample overfitting & cardinality bias\n"
        "(76–87 unique values vs. 5 discrete Performance levels). Logistic Regression (Panel C) captures Performance Rating's protective direction (−0.19). Associations are NOT causal proof.",
        ha="center", fontsize=8.0, color=PALETTE["slate"], style="italic",
    )
    plt.tight_layout()
    fig.savefig(CHARTS_DIR / "04_feature_importance.png")
    plt.close(fig)


def plot_model_comparison(res: dict[str, Any]) -> None:
    """Chart 5: Grouped bar comparison — Holdout Test Set vs. 5x5 Repeated Stratified CV."""
    models_order = [
        "Dummy Baseline",
        "Logistic Regression",
        "Decision Tree",
        "Random Forest",
        "Parsimonious LogReg (Perf Only)",
    ]
    short_labels = ["Dummy\nBaseline", "Logistic\nRegression", "Decision\nTree", "Random\nForest", "Parsimonious\nLogReg*"]
    metrics = ["accuracy", "precision", "recall", "f1", "roc_auc"]
    metric_labels = ["Accuracy", "Precision", "Recall", "F1-Score", "ROC-AUC"]
    metric_colors = [PALETTE["light_slate"], PALETTE["blue"], PALETTE["crimson"], PALETTE["amber"], PALETTE["emerald"]]

    fig, axes = plt.subplots(1, 2, figsize=(15.5, 5.8))
    fig.suptitle(
        "Model Performance Comparison: Holdout Split vs. 5×5 Repeated Stratified CV",
        fontsize=14, fontweight="bold", y=1.01, color=PALETTE["navy"],
    )

    x = np.arange(len(models_order))
    width = 0.16

    # Panel A: Holdout Test Set (n = 24)
    ax = axes[0]
    for i, (m, ml, col) in enumerate(zip(metrics, metric_labels, metric_colors)):
        vals = [res["models"][mod]["holdout"][m] for mod in models_order]
        bars = ax.bar(x + (i - 2) * width, vals, width, label=ml, color=col, edgecolor="white", linewidth=0.6)
        for b, v in zip(bars, vals):
            if v > 0:
                ax.text(b.get_x() + b.get_width() / 2, v + 0.012, f"{v:.2f}", ha="center", va="bottom", fontsize=6.4, rotation=90)
    ax.set_xticks(x)
    ax.set_xticklabels(short_labels, fontsize=8.3)
    ax.set_ylim(0, 1.15)
    ax.set_ylabel("Score (0.0 – 1.0)")
    ax.set_title("A. 80/20 Holdout Test Set (n = 24, Single Split)")
    ax.legend(ncol=3, loc="upper left", fontsize=7.8, framealpha=0.95)

    # Panel B: 5x5 Repeated Stratified CV (Mean ± SD)
    ax = axes[1]
    for i, (m, ml, col) in enumerate(zip(metrics, metric_labels, metric_colors)):
        means = [res["models"][mod]["rskf_5x5_full"][m]["mean"] for mod in models_order]
        stds = [res["models"][mod]["rskf_5x5_full"][m]["std"] for mod in models_order]
        bars = ax.bar(
            x + (i - 2) * width, means, width, yerr=stds, capsize=1.5,
            error_kw={"elinewidth": 0.7, "ecolor": "#475569"},
            label=ml, color=col, edgecolor="white", linewidth=0.6,
        )
        for b, v, s in zip(bars, means, stds):
            if v > 0:
                ax.text(b.get_x() + b.get_width() / 2, min(v + s + 0.015, 1.06), f"{v:.2f}", ha="center", va="bottom", fontsize=6.1, rotation=90)
    ax.set_xticks(x)
    ax.set_xticklabels(short_labels, fontsize=8.3)
    ax.set_ylim(0, 1.15)
    ax.set_ylabel("Mean Score (±1 SD across 25 Folds)")
    ax.set_title("B. 5×5 Repeated Stratified CV (25 Folds — Stability Check)")
    ax.legend(ncol=3, loc="upper left", fontsize=7.8, framealpha=0.95)

    fig.text(
        0.5, -0.03,
        "Notice the Accuracy Trap: Dummy Baseline achieves 79.2% Accuracy with 0.00 Recall & 0.50 ROC-AUC! "
        "*Parsimonious LogReg uses only Performance Rating (1 feature) to demonstrate noise reduction on small n = 120.",
        ha="center", fontsize=8.1, color=PALETTE["slate"], style="italic",
    )
    plt.tight_layout()
    fig.savefig(CHARTS_DIR / "05_model_comparison.png")
    plt.close(fig)


def plot_decision_tree_and_ablation(res: dict[str, Any]) -> None:
    """Chart 6: Interpretable Decision Tree Structure + Feature-Set Ablation (EPV analysis)."""
    rt = res["_runtime"]
    dt_pipe = rt["trained_pipelines"]["Decision Tree"]
    dt_clf = dt_pipe.named_steps["clf"]
    feat_names = get_feature_names(dt_pipe.named_steps["pre"], NUMERIC_FEATURES, CATEGORICAL_FEATURES)
    short_fnames = [f.replace("Department_", "Dept: ").replace("Gender_", "Gender: ").replace(" (Years)", "").replace(" (USD)", "") for f in feat_names]

    fig = plt.figure(figsize=(17.2, 6.9))
    gs = fig.add_gridspec(1, 2, width_ratios=[1.60, 0.95], wspace=0.18)
    fig.suptitle(
        "Model Interpretability & Small-Sample Dimensionality Analysis",
        fontsize=14, fontweight="bold", y=0.99, color=PALETTE["navy"],
    )

    # Panel A: Decision Tree rules
    ax_tree = fig.add_subplot(gs[0, 0])
    plot_tree(
        dt_clf,
        feature_names=short_fnames,
        class_names=["No", "Yes"],
        filled=True,
        rounded=True,
        fontsize=6,
        impurity=False,
        proportion=True,
        precision=2,
        ax=ax_tree,
    )
    best_d = res["models"]["Decision Tree"]["best_params"]["max_depth"]
    ax_tree.set_title(f"A. Tuned Balanced Decision Tree Rules (max_depth = {best_d})", fontsize=11, fontweight="bold")
    ax_tree.grid(False)

    # Panel B: Feature-Set Ablation (5x5 CV ROC-AUC)
    ax_abl = fig.add_subplot(gs[0, 1])
    ab_df = pd.DataFrame(res["ablation"])
    set_order = ["Core (8 raw / 16 encoded)", "Numeric Only (6 features)", "Performance Rating Only (1)"]
    short_sets = ["Core\n(16 enc, EPV=1.7)", "Numeric Only\n(6 feat, EPV=4.5)", "Perf. Rating Only\n(1 feat, EPV=27.0)"]
    algs = ["Logistic Regression", "Decision Tree", "Random Forest"]
    x = np.arange(len(set_order))
    w = 0.25
    for i, alg in enumerate(algs):
        sub = ab_df[ab_df["algorithm"] == alg].set_index("feature_set").reindex(set_order)
        bars = ax_abl.bar(
            x + (i - 1) * w, sub["roc_auc_mean"], w,
            color=MODEL_COLORS[alg], label=alg, edgecolor="white",
        )
        for b, v in zip(bars, sub["roc_auc_mean"]):
            ax_abl.text(b.get_x() + b.get_width() / 2, v + 0.008, f"{v:.3f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold")
    ax_abl.axhline(0.50, color=PALETTE["slate"], linestyle=":", linewidth=1.3, label="Random Chance (0.500)")
    ax_abl.set_xticks(x)
    ax_abl.set_xticklabels(short_sets, fontsize=8.5)
    ax_abl.set_ylim(0.42, 0.72)
    ax_abl.set_ylabel("Mean ROC-AUC (5×5 Repeated Stratified CV)")
    ax_abl.set_title("B. Feature-Set Ablation: Curse of Dimensionality\n(EPV = Attrition Events Per Encoded Variable)")
    ax_abl.legend(loc="upper left", fontsize=8.0, framealpha=0.95)

    fig.text(
        0.5, 0.008,
        "Insight: At n = 120 (27 attrition events), removing noisy features raises Logistic Regression CV ROC-AUC as EPV improves from 1.7 to 27.0. "
        "Note: Panel A shows scaled thresholds. Panel B uses fixed ablation specs (LogReg C=0.5, DT gini d=3 leaf=5, RF 100 trees d=3 leaf=4) — distinct from GridSearchCV-tuned Chart 5.",
        ha="center", fontsize=7.9, color=PALETTE["slate"], style="italic",
    )
    fig.subplots_adjust(left=0.03, right=0.98, top=0.86, bottom=0.13, wspace=0.16)
    fig.savefig(CHARTS_DIR / "06_decision_tree_and_ablation.png")
    plt.close(fig)


def plot_sample_predictions(res: dict[str, Any]) -> None:
    """Chart 7: Sample Holdout Employee Attrition Probability Profiles."""
    recs = res["sample_records"]
    best_name = res["best_multi_feature_model"]
    best_key = {"Logistic Regression": "Prob_LogReg", "Decision Tree": "Prob_DT", "Random Forest": "Prob_RF"}[best_name]

    labels = [
        f"{r['Employee ID']} | {r['Department'].replace('Human Resources', 'HR')} | Perf={r['Performance Rating']} | Actual: {r['Actual_Attrition']}"
        for r in recs
    ]
    p_multi = [r[best_key] for r in recs]
    p_perf = [r["Prob_PerfOnly"] for r in recs]

    y = np.arange(len(labels))
    h = 0.34

    fig, ax = plt.subplots(figsize=(12.8, 5.5))
    ax.axvspan(0.0, 0.40, color="#ECFDF5", alpha=0.7, zorder=0, label="Lower Risk Band (<0.40)")
    ax.axvspan(0.40, 0.60, color="#FFFBEB", alpha=0.7, zorder=0, label="Moderate Risk Band (0.40–0.60)")
    ax.axvspan(0.60, 1.00, color="#FEF2F2", alpha=0.7, zorder=0, label="Elevated Risk Band (≥0.60)")

    b1 = ax.barh(y + h / 2, p_multi, h, color=MODEL_COLORS[best_name], label=f"Best Multi-Feature: {best_name}", edgecolor="white", zorder=3)
    b2 = ax.barh(y - h / 2, p_perf, h, color=PALETTE["crimson"], label="Parsimonious LogReg (Perf Rating Only)", edgecolor="white", zorder=3)
    ax.axvline(0.50, color=PALETTE["slate"], linestyle="--", linewidth=1.4, zorder=4, label="Classification Threshold (0.50)")

    for bar, v in zip(b1, p_multi):
        ax.text(v + 0.012, bar.get_y() + bar.get_height() / 2, f"{v:.1%}", va="center", fontsize=8.0, fontweight="bold", color=PALETTE["navy"])
    for bar, v in zip(b2, p_perf):
        ax.text(v + 0.012, bar.get_y() + bar.get_height() / 2, f"{v:.1%}", va="center", fontsize=8.0, fontweight="bold", color=PALETTE["crimson"])

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=8.6, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(0, 1.02)
    ax.set_xlabel("Predicted Attrition Probability (0.0 – 1.0)")
    ax.set_title(
        "Sample Holdout Employee Attrition Risk Estimates (Illustrative Records from Week 1 Dataset)",
        fontsize=13, fontweight="bold", pad=12, color=PALETTE["navy"],
    )
    ax.legend(loc="lower right", fontsize=7.9, ncol=2, framealpha=0.95)

    fig.text(
        0.5, -0.025,
        "IMPORTANT: Predicted probabilities are statistical risk estimates, NOT guaranteed individual outcomes or termination decisions. Use strictly for supportive retention outreach.",
        ha="center", fontsize=8.2, color=PALETTE["slate"], style="italic",
    )
    plt.tight_layout()
    fig.savefig(CHARTS_DIR / "07_sample_predictions_risk.png")
    plt.close(fig)


# =============================================================================
# 4. EXCEL EXPORT (Continuity with Week 2)
# =============================================================================
def export_excel_summary(df: pd.DataFrame, audit: dict[str, Any], res: dict[str, Any]) -> None:
    """Export clean multi-sheet Excel summary workbook of all Week 4 ML results."""
    # Sheet 1: Model Evaluation (Holdout + CV5 + 5x5 RCV)
    eval_rows = []
    for name, info in res["models"].items():
        h = info["holdout"]
        c5 = info["cv5_train"]
        rk = info["rskf_5x5_full"]
        eval_rows.append({
            "Model": name,
            "Best_Params": json.dumps(info["best_params"]),
            "Holdout_Accuracy": h["accuracy"],
            "Holdout_Balanced_Acc": h["balanced_accuracy"],
            "Holdout_Precision": h["precision"],
            "Holdout_Recall": h["recall"],
            "Holdout_F1": h["f1"],
            "Holdout_ROC_AUC": h["roc_auc"],
            "Holdout_PR_AUC": h["pr_auc"],
            "Holdout_TN": h["confusion_matrix"]["tn"],
            "Holdout_FP": h["confusion_matrix"]["fp"],
            "Holdout_FN": h["confusion_matrix"]["fn"],
            "Holdout_TP": h["confusion_matrix"]["tp"],
            "CV5_Train_AUC_Mean": c5["roc_auc"]["mean"],
            "CV5_Train_AUC_SD": c5["roc_auc"]["std"],
            "CV5_Train_F1_Mean": c5["f1"]["mean"],
            "RCV5x5_AUC_Mean": rk["roc_auc"]["mean"],
            "RCV5x5_AUC_SD": rk["roc_auc"]["std"],
            "RCV5x5_F1_Mean": rk["f1"]["mean"],
            "RCV5x5_Recall_Mean": rk["recall"]["mean"],
            "RCV5x5_Precision_Mean": rk["precision"]["mean"],
            "RCV5x5_BalAcc_Mean": rk["balanced_accuracy"]["mean"],
        })
    df_eval = pd.DataFrame(eval_rows)

    # Sheet 2: Imbalance Handling Comparison
    imb_rows = []
    for label, info in res["imbalance_comparison"].items():
        h = info["holdout"]
        c5 = info["cv5_train"]
        imb_rows.append({
            "Variant": label,
            "Holdout_Acc": h["accuracy"],
            "Holdout_Precision": h["precision"],
            "Holdout_Recall": h["recall"],
            "Holdout_F1": h["f1"],
            "Holdout_ROC_AUC": h["roc_auc"],
            "CV5_AUC_Mean": c5["roc_auc"]["mean"],
            "CV5_Recall_Mean": c5["recall"]["mean"],
            "CV5_F1_Mean": c5["f1"]["mean"],
        })
    df_imb = pd.DataFrame(imb_rows)

    # Sheet 3: Ablation
    df_abl = pd.DataFrame(res["ablation"])

    # Sheet 4: Feature Importance & LogReg Coefs
    df_fi = pd.DataFrame(res["feature_importance"]).sort_values("rf_importance", ascending=False)

    # Sheet 5: Permutation Importance
    df_perm = pd.DataFrame(res["permutation_importance"])

    # Sheet 6: Threshold Analysis (Parsimonious Benchmark)
    df_thr = pd.DataFrame(res["threshold_analysis_perf_model"])

    # Sheet 7: Full Holdout Test Predictions (24 records)
    df_test = res["_runtime"]["test_df"].sort_values("Employee ID").copy()
    df_test["Joining Date"] = df_test["Joining Date"].dt.strftime("%Y-%m-%d")

    # Sheet 8: Sample 6 Showcase Predictions
    df_samp = pd.DataFrame(res["sample_records"])

    with pd.ExcelWriter(EXCEL_OUT, engine="openpyxl") as writer:
        df_eval.to_excel(writer, sheet_name="Model_Evaluation", index=False)
        df_imb.to_excel(writer, sheet_name="Imbalance_Comparison", index=False)
        df_abl.to_excel(writer, sheet_name="Feature_Ablation", index=False)
        df_fi.to_excel(writer, sheet_name="Feature_Importance", index=False)
        df_perm.to_excel(writer, sheet_name="Permutation_Importance", index=False)
        df_thr.to_excel(writer, sheet_name="Threshold_Analysis", index=False)
        df_test.to_excel(writer, sheet_name="Holdout_Predictions_24", index=False)
        df_samp.to_excel(writer, sheet_name="Sample_Risk_Profiles", index=False)

        # Auto-fit column widths and style header row
        hdr_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        hdr_font = Font(color="FFFFFF", bold=True, size=10)
        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.fill = hdr_fill
                cell.font = hdr_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for col_cells in ws.columns:
                max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col_cells)
                ws.column_dimensions[col_cells[0].column_letter].width = min(max(max_len + 3, 12), 40)


# =============================================================================
# 5. MAIN EXECUTION
# =============================================================================
def main() -> None:
    print("=" * 72)
    print("WEEK 4: EMPLOYEE ATTRITION PREDICTION PIPELINE")
    print("=" * 72)

    df, audit = load_and_audit_data()
    print(f"[1/5] Loaded {audit['source_file']}: {audit['rows']} rows, {audit['raw_columns']} raw cols")
    print(f"      Missing: {audit['missing_values_total']} | Duplicates: {audit['duplicate_rows']} | Attrition Yes: {audit['target_yes']} ({audit['attrition_rate_pct']}%)")

    print("[2/5] Training & evaluating models (80/20 stratified split + 5-fold CV + 5x5 RCV)...", flush=True)
    res = train_and_evaluate(df)
    print(f"      Best multi-feature model (by 5x5 CV ROC-AUC): {res['best_multi_feature_model']}", flush=True)

    print("[3/5] Generating 7 publication-grade visualizations (300 DPI PNG)...", flush=True)
    plot_eda_overview(df)
    plot_confusion_matrices(res)
    plot_roc_curves(res)
    plot_feature_importance(res)
    plot_model_comparison(res)
    plot_decision_tree_and_ablation(res)
    plot_sample_predictions(res)

    print("[4/5] Exporting Excel summary & verified JSON metrics...")
    export_excel_summary(df, audit, res)

    export_payload = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "random_seed": RANDOM_SEED,
        "dataset_audit": audit,
        "split_info": res["split_info"],
        "best_multi_feature_model": res["best_multi_feature_model"],
        "imbalance_comparison": res["imbalance_comparison"],
        "models": res["models"],
        "ablation": res["ablation"],
        "feature_importance": res["feature_importance"],
        "permutation_importance": res["permutation_importance"],
        "threshold_analysis_perf_model": res["threshold_analysis_perf_model"],
        "sample_records": res["sample_records"],
        "saved_model_files": res["saved_model_files"],
    }
    SUMMARY_JSON.write_text(json.dumps(export_payload, indent=2), encoding="utf-8")

    print("[5/5] Summary Table (Holdout Test Set vs. 5x5 Repeated CV):", flush=True)
    print("-" * 92)
    print(f"{'Model':33s} | {'H-Acc':>5s} {'H-Prec':>6s} {'H-Rec':>5s} {'H-F1':>5s} {'H-AUC':>5s} | {'CV-AUC':>12s} {'CV-F1':>6s}")
    print("-" * 92)
    for name, info in res["models"].items():
        h = info["holdout"]
        rk = info["rskf_5x5_full"]
        print(
            f"{name:33s} | {h['accuracy']:5.3f} {h['precision']:6.3f} {h['recall']:5.3f} {h['f1']:5.3f} {h['roc_auc']:5.3f} | "
            f"{rk['roc_auc']['mean']:.3f}+-{rk['roc_auc']['std']:.3f} {rk['f1']['mean']:6.3f}"
        )
    print("-" * 92)
    print(f"Saved charts -> {CHARTS_DIR}")
    print(f"Saved models -> {MODELS_DIR}")
    print(f"Saved Excel  -> {EXCEL_OUT}")
    print("Pipeline completed successfully!")


if __name__ == "__main__":
    main()
