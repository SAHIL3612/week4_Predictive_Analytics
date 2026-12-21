"""
Week 4 Extension: External Benchmark Validation — IBM HR Analytics Dataset
(WA_Fn-UseC_-HR-Employee-Attrition.csv, n = 1,470, 35 columns)

Completes the Week 4 "Recommended Future Work" item by evaluating the exact same
leakage-free ML pipeline (Dummy Baseline, Logistic Regression, Decision Tree,
Random Forest) on a larger, feature-rich public HR dataset and directly comparing
results against our primary Week 1 internship dataset (n = 120).

NOTE: This is an *extension benchmark* kept cleanly in its own folder so the
primary Week 1-4 internship deliverables remain 100% consistent and untouched.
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
from sklearn.compose import ColumnTransformer
from sklearn.dummy import DummyClassifier
from sklearn.ensemble import RandomForestClassifier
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
    StratifiedKFold,
    cross_validate,
    train_test_split,
)
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.tree import DecisionTreeClassifier

matplotlib.use("Agg")
warnings.filterwarnings("ignore", message=".*'C' was deprecated.*", category=FutureWarning)

RANDOM_SEED = 42
np.random.seed(RANDOM_SEED)

EXT_DIR = Path(__file__).resolve().parent
DATA_CSV = EXT_DIR / "data" / "WA_Fn-UseC_-HR-Employee-Attrition.csv"
CHARTS_DIR = EXT_DIR / "charts"
MODELS_DIR = EXT_DIR / "models"
WEEK1_JSON = EXT_DIR.parent / "models" / "model_results_summary.json"
OUT_JSON = MODELS_DIR / "ibm_results_summary.json"
OUT_EXCEL = EXT_DIR / "IBM_Benchmark_Results_Summary.xlsx"

CHARTS_DIR.mkdir(parents=True, exist_ok=True)
MODELS_DIR.mkdir(parents=True, exist_ok=True)

PALETTE = {
    "navy": "#1E3A8A",
    "blue": "#2563EB",
    "crimson": "#DC2626",
    "amber": "#D97706",
    "emerald": "#059669",
    "slate": "#475569",
    "light_slate": "#94A3B8",
    "grid": "#E2E8F0",
}
MODEL_COLORS = {
    "Dummy Baseline": PALETTE["light_slate"],
    "Logistic Regression": PALETTE["navy"],
    "Decision Tree": PALETTE["amber"],
    "Random Forest": PALETTE["emerald"],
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
    "font.family": "DejaVu Sans",
    "axes.titlesize": 11.2,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.3,
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
})


def evaluate_preds(y_true: np.ndarray, y_pred: np.ndarray, y_prob: np.ndarray) -> dict[str, Any]:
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
    }


def cv5_stats(pipe: Pipeline, X: pd.DataFrame, y: pd.Series, cv_obj) -> dict[str, dict[str, float]]:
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
    return {
        m: {"mean": round(float(np.mean(res[f"test_{m}"])), 6), "std": round(float(np.std(res[f"test_{m}"])), 6)}
        for m in scoring
    }


def main() -> None:
    print("=" * 72, flush=True)
    print("WEEK 4 EXTENSION: IBM HR ANALYTICS BENCHMARK (n = 1,470)", flush=True)
    print("=" * 72, flush=True)

    df = pd.read_csv(DATA_CSV)
    drop_cols = ["EmployeeNumber", "EmployeeCount", "Over18", "StandardHours"]
    y = (df["Attrition"] == "Yes").astype(int)
    X = df.drop(columns=["Attrition"] + drop_cols)

    num_cols = list(X.select_dtypes(include="number").columns)
    cat_cols = list(X.select_dtypes(include=["object", "string"]).columns)

    audit = {
        "dataset_name": "IBM HR Analytics Employee Attrition & Performance",
        "source_file": DATA_CSV.name,
        "source_url": "https://raw.githubusercontent.com/nelson-wu/employee-attrition-ml/master/WA_Fn-UseC_-HR-Employee-Attrition.csv",
        "rows": int(len(df)),
        "raw_columns": int(df.shape[1]),
        "missing_values": int(df.isna().sum().sum()),
        "duplicate_rows": int(df.duplicated().sum()),
        "dropped_columns": drop_cols,
        "numeric_features_count": len(num_cols),
        "categorical_features_count": len(cat_cols),
        "target_yes": int(y.sum()),
        "target_no": int((y == 0).sum()),
        "attrition_rate_pct": round(100.0 * float(y.mean()), 2),
        "imbalance_ratio_no_to_yes": round(float((y == 0).sum() / y.sum()), 2),
    }
    print(f"[1/4] Loaded {audit['rows']} rows x {audit['raw_columns']} cols | Attrition Yes: {audit['target_yes']} ({audit['attrition_rate_pct']}%)", flush=True)

    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.20, stratify=y, random_state=RANDOM_SEED
    )
    cv5 = StratifiedKFold(n_splits=5, shuffle=True, random_state=RANDOM_SEED)

    pre = ColumnTransformer([
        ("num", StandardScaler(), num_cols),
        ("cat", OneHotEncoder(handle_unknown="ignore", sparse_output=False), cat_cols),
    ])

    param_grids = {
        "Logistic Regression": (
            LogisticRegression(random_state=RANDOM_SEED, max_iter=2000),
            {"clf__C": [0.05, 0.1, 0.5, 1.0], "clf__class_weight": ["balanced"]},
        ),
        "Decision Tree": (
            DecisionTreeClassifier(random_state=RANDOM_SEED),
            {"clf__max_depth": [3, 4, 5, 6], "clf__min_samples_leaf": [10, 20, 30], "clf__class_weight": ["balanced"]},
        ),
        "Random Forest": (
            RandomForestClassifier(random_state=RANDOM_SEED),
            {"clf__n_estimators": [200], "clf__max_depth": [4, 6, 8], "clf__min_samples_leaf": [5, 10], "clf__class_weight": ["balanced"]},
        ),
    }

    trained: dict[str, Pipeline] = {}
    results: dict[str, Any] = {}
    probs: dict[str, np.ndarray] = {}

    # Dummy baseline
    d_pipe = Pipeline([("pre", pre), ("clf", DummyClassifier(strategy="most_frequent"))])
    d_pipe.fit(X_train, y_train)
    trained["Dummy Baseline"] = d_pipe
    probs["Dummy Baseline"] = d_pipe.predict_proba(X_test)[:, 1]
    results["Dummy Baseline"] = {
        "best_params": {"strategy": "most_frequent"},
        "holdout": evaluate_preds(y_test.values, d_pipe.predict(X_test), probs["Dummy Baseline"]),
        "cv5_full": cv5_stats(d_pipe, X, y, cv5),
    }

    print("[2/4] Tuning & evaluating Logistic Regression, Decision Tree, Random Forest...", flush=True)
    for name, (est, grid) in param_grids.items():
        gs = GridSearchCV(
            Pipeline([("pre", pre), ("clf", est)]),
            param_grid=grid, scoring="roc_auc", cv=cv5, n_jobs=1, refit=True,
        )
        gs.fit(X_train, y_train)
        best_p = gs.best_estimator_
        trained[name] = best_p
        probs[name] = best_p.predict_proba(X_test)[:, 1]
        clean_params = {k.replace("clf__", ""): v for k, v in gs.best_params_.items()}
        results[name] = {
            "best_params": clean_params,
            "cv_tuning_best_roc_auc": round(float(gs.best_score_), 6),
            "holdout": evaluate_preds(y_test.values, best_p.predict(X_test), probs[name]),
            "cv5_full": cv5_stats(best_p, X, y, cv5),
        }

    best_name = max(
        ["Logistic Regression", "Decision Tree", "Random Forest"],
        key=lambda n: results[n]["cv5_full"]["roc_auc"]["mean"],
    )
    joblib.dump(trained[best_name], MODELS_DIR / "ibm_best_model.joblib")

    # Feature importance
    ohe = trained["Logistic Regression"].named_steps["pre"].named_transformers_["cat"]
    feat_names = num_cols + list(ohe.get_feature_names_out(cat_cols))
    lr_coefs = trained["Logistic Regression"].named_steps["clf"].coef_[0]
    rf_imps = trained["Random Forest"].named_steps["clf"].feature_importances_
    fi_df = pd.DataFrame({
        "feature": feat_names,
        "lr_coef": np.round(lr_coefs, 6),
        "lr_odds_ratio": np.round(np.exp(lr_coefs), 6),
        "rf_importance": np.round(rf_imps, 6),
    })

    print(f"[3/4] Best IBM benchmark model: {best_name} | Generating 4 charts...", flush=True)

    # Chart 1: Confusion Matrices (Holdout n = 294)
    fig, axes = plt.subplots(1, 3, figsize=(14.5, 4.7))
    fig.suptitle(
        f"IBM HR Benchmark — Confusion Matrices (Holdout Test Set, n = {len(y_test)}: {int((y_test==0).sum())} Retained, {int(y_test.sum())} Left)",
        fontsize=13.2, fontweight="bold", y=1.01, color=PALETTE["navy"],
    )
    quad = [["TN", "FP"], ["FN", "TP"]]
    for ax, name in zip(axes, ["Logistic Regression", "Decision Tree", "Random Forest"]):
        yp = trained[name].predict(X_test)
        cm = confusion_matrix(y_test, yp, labels=[0, 1])
        cm_pct = cm / cm.sum(axis=1, keepdims=True) * 100
        ann = np.array([[f"{quad[r][c]}\n{cm[r,c]}\n({cm_pct[r,c]:.1f}%)" for c in range(2)] for r in range(2)])
        sns.heatmap(
            cm, annot=ann, fmt="", cmap="Blues", cbar=False, linewidths=1.5, linecolor="white",
            xticklabels=["Pred: No", "Pred: Yes"], yticklabels=["Actual: No", "Actual: Yes"],
            annot_kws={"fontsize": 10, "fontweight": "bold"}, ax=ax,
        )
        ax.grid(False)
        h = results[name]["holdout"]
        ax.set_title(f"{name}\nAcc={h['accuracy']:.2f} | Rec={h['recall']:.2f} | F1={h['f1']:.2f} | AUC={h['roc_auc']:.3f}", fontsize=10, fontweight="bold")
    plt.tight_layout()
    fig.savefig(CHARTS_DIR / "ibm_01_confusion_matrices.png")
    plt.close(fig)

    # Chart 2: Holdout ROC Curves
    fig, ax = plt.subplots(figsize=(8.2, 5.6))
    for name in ["Logistic Regression", "Decision Tree", "Random Forest"]:
        fpr, tpr, _ = roc_curve(y_test, probs[name])
        auc_v = results[name]["holdout"]["roc_auc"]
        ax.plot(fpr, tpr, linewidth=2.3, color=MODEL_COLORS[name], label=f"{name} (Holdout AUC = {auc_v:.3f})")
    ax.plot([0, 1], [0, 1], ":", linewidth=1.6, color=PALETTE["slate"], label="Random Chance (AUC = 0.500)")
    ax.set_title("IBM HR Benchmark — Holdout ROC Curves (n = 294)", fontsize=12.8, fontweight="bold", color=PALETTE["navy"])
    ax.set_xlabel("False Positive Rate (1 − Specificity)")
    ax.set_ylabel("True Positive Rate (Recall)")
    ax.legend(loc="lower right", framealpha=0.95)
    plt.tight_layout()
    fig.savefig(CHARTS_DIR / "ibm_02_roc_curves.png")
    plt.close(fig)

    # Chart 3: Top 12 Drivers (RF Importance & LogReg Coefs)
    fig, axes = plt.subplots(1, 2, figsize=(14.5, 5.8))
    fig.suptitle(
        "IBM HR Benchmark (n = 1,470) — Top Predictors of Employee Attrition",
        fontsize=13.5, fontweight="bold", y=1.01, color=PALETTE["navy"],
    )
    top_rf = fi_df.sort_values("rf_importance", ascending=True).tail(12)
    bars = axes[0].barh(top_rf["feature"], top_rf["rf_importance"], color=PALETTE["emerald"], height=0.68, edgecolor="white")
    for b, v in zip(bars, top_rf["rf_importance"]):
        axes[0].text(v + 0.002, b.get_y() + b.get_height() / 2, f"{v:.3f}", va="center", fontsize=8)
    axes[0].set_title("A. Random Forest Feature Importance (Top 12)")
    axes[0].set_xlabel("Mean Decrease in Gini Impurity")
    axes[0].set_xlim(0, top_rf["rf_importance"].max() * 1.22)

    top_lr = fi_df.assign(abs_c=fi_df["lr_coef"].abs()).sort_values("abs_c", ascending=True).tail(12)
    cols_c = [PALETTE["crimson"] if v > 0 else PALETTE["navy"] for v in top_lr["lr_coef"]]
    bars = axes[1].barh(top_lr["feature"], top_lr["lr_coef"], color=cols_c, height=0.68, edgecolor="white")
    for b, v in zip(bars, top_lr["lr_coef"]):
        off = 0.02 if v >= 0 else -0.02
        ha = "left" if v >= 0 else "right"
        axes[1].text(v + off, b.get_y() + b.get_height() / 2, f"{v:+.2f}", va="center", ha=ha, fontsize=7.8)
    axes[1].axvline(0, color=PALETTE["slate"], linewidth=1.0)
    axes[1].set_title("B. Logistic Regression Standardized Coefs\n(Red = Higher Risk, Navy = Lower Risk)")
    axes[1].set_xlabel("Standardized Log-Odds Coefficient")
    m_abs = top_lr["abs_c"].max()
    axes[1].set_xlim(-m_abs * 1.32, m_abs * 1.32)
    plt.tight_layout()
    fig.savefig(CHARTS_DIR / "ibm_03_feature_importance.png")
    plt.close(fig)

    # Chart 4: Head-to-Head Comparison — Week 1 (n=120) vs. IBM HR (n=1,470)
    w1_data = json.loads(WEEK1_JSON.read_text(encoding="utf-8"))
    algs = ["Dummy Baseline", "Logistic Regression", "Decision Tree", "Random Forest"]
    w1_aucs = [w1_data["models"][a]["rskf_5x5_full"]["roc_auc"]["mean"] for a in algs]
    ibm_aucs = [results[a]["cv5_full"]["roc_auc"]["mean"] for a in algs]
    w1_recs = [w1_data["models"][a]["rskf_5x5_full"]["recall"]["mean"] for a in algs]
    ibm_recs = [results[a]["cv5_full"]["recall"]["mean"] for a in algs]

    fig, axes = plt.subplots(1, 2, figsize=(13.8, 5.3))
    fig.suptitle(
        "Impact of Sample Size & Feature Richness: Week 1 Dataset (n = 120) vs. IBM HR Benchmark (n = 1,470)",
        fontsize=13.0, fontweight="bold", y=1.01, color=PALETTE["navy"],
    )
    x = np.arange(len(algs))
    w = 0.34
    short_l = ["Dummy\nBaseline", "Logistic\nRegression", "Decision\nTree", "Random\nForest"]

    for ax, v1, v2, ylabel, title in [
        (axes[0], w1_aucs, ibm_aucs, "Cross-Validated ROC-AUC", "A. Discrimination Power (CV ROC-AUC)"),
        (axes[1], w1_recs, ibm_recs, "Cross-Validated Recall", "B. Attrition Detection Rate (CV Recall)"),
    ]:
        b1 = ax.bar(x - w / 2, v1, w, color=PALETTE["light_slate"], label="Week 1 Simulated (n = 120, 11 cols)", edgecolor="white")
        b2 = ax.bar(x + w / 2, v2, w, color=PALETTE["navy"], label="IBM HR Benchmark (n = 1,470, 35 cols)", edgecolor="white")
        for b, val in zip(b1, v1):
            ax.text(b.get_x() + b.get_width() / 2, val + 0.015, f"{val:.3f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=PALETTE["slate"])
        for b, val in zip(b2, v2):
            ax.text(b.get_x() + b.get_width() / 2, val + 0.015, f"{val:.3f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=PALETTE["navy"])
        ax.set_xticks(x)
        ax.set_xticklabels(short_l, fontsize=8.8)
        ax.set_ylim(0, 1.02)
        ax.set_ylabel(ylabel)
        ax.set_title(title)
        if "ROC-AUC" in ylabel:
            ax.axhline(0.5, color=PALETTE["crimson"], linestyle=":", linewidth=1.2, label="Random Chance (0.500)")
        ax.legend(loc="upper left", fontsize=7.9, framealpha=0.95)

    fig.text(
        0.5, -0.025,
        "Takeaway: Same Scikit-learn pipeline — adding richer HR features (OverTime, Satisfaction, Promotion Lag, Stock Options) and 12.25× more employees lifts Logistic Regression CV ROC-AUC substantially!",
        ha="center", fontsize=8.1, color=PALETTE["slate"], style="italic",
    )
    plt.tight_layout()
    fig.savefig(CHARTS_DIR / "ibm_04_week1_vs_ibm_comparison.png")
    plt.close(fig)

    # Save Excel + JSON
    eval_rows = []
    for name in algs:
        h = results[name]["holdout"]
        c5 = results[name]["cv5_full"]
        eval_rows.append({
            "Model": name,
            "Best_Params": json.dumps(results[name]["best_params"]),
            "Holdout_Acc": h["accuracy"],
            "Holdout_Prec": h["precision"],
            "Holdout_Rec": h["recall"],
            "Holdout_F1": h["f1"],
            "Holdout_AUC": h["roc_auc"],
            "Holdout_PR_AUC": h["pr_auc"],
            "CV5_AUC_Mean": c5["roc_auc"]["mean"],
            "CV5_AUC_SD": c5["roc_auc"]["std"],
            "CV5_Rec_Mean": c5["recall"]["mean"],
            "CV5_F1_Mean": c5["f1"]["mean"],
        })
    with pd.ExcelWriter(OUT_EXCEL, engine="openpyxl") as writer:
        pd.DataFrame(eval_rows).to_excel(writer, sheet_name="IBM_Model_Evaluation", index=False)
        fi_df.sort_values("rf_importance", ascending=False).to_excel(writer, sheet_name="IBM_Feature_Importance", index=False)
        hdr_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        hdr_font = Font(color="FFFFFF", bold=True, size=10)
        for sn in writer.sheets:
            ws = writer.sheets[sn]
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.fill = hdr_fill
                cell.font = hdr_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for col in ws.columns:
                mx = max((len(str(c.value)) if c.value is not None else 0) for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(mx + 3, 12), 42)

    payload = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "random_seed": RANDOM_SEED,
        "dataset_audit": audit,
        "split_info": {
            "train_rows": int(len(X_train)), "train_yes": int(y_train.sum()),
            "test_rows": int(len(X_test)), "test_yes": int(y_test.sum()),
        },
        "best_model": best_name,
        "models": results,
        "top_lr_features": fi_df.assign(abs_c=fi_df["lr_coef"].abs()).sort_values("abs_c", ascending=False).drop(columns=["abs_c"]).head(10).to_dict(orient="records"),
        "top_rf_features": fi_df.sort_values("rf_importance", ascending=False).head(10).to_dict(orient="records"),
    }
    OUT_JSON.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    print("[4/4] Summary Table (IBM HR Holdout n=294 vs. 5-Fold CV n=1,470):", flush=True)
    print("-" * 88)
    print(f"{'Model':24s} | {'H-Acc':>5s} {'H-Prec':>6s} {'H-Rec':>5s} {'H-F1':>5s} {'H-AUC':>5s} | {'CV5-AUC':>13s} {'CV5-F1':>6s}")
    print("-" * 88)
    for name in algs:
        h = results[name]["holdout"]
        c5 = results[name]["cv5_full"]
        print(f"{name:24s} | {h['accuracy']:5.3f} {h['precision']:6.3f} {h['recall']:5.3f} {h['f1']:5.3f} {h['roc_auc']:5.3f} | {c5['roc_auc']['mean']:.3f}+-{c5['roc_auc']['std']:.3f} {c5['f1']['mean']:6.3f}")
    print("-" * 88)
    print("IBM benchmark extension completed successfully!")


if __name__ == "__main__":
    main()
