Group 2 - Electricity Theft Detection (ML CEP)
================================================
Gap-aware, cost-optimised XGBoost for non-technical-loss detection on the SGCC smart-meter dataset.

ENVIRONMENT
  Python 3.13, CPU only (tested on 2 cores / 7 GB RAM). Install:  pip install -r requirements.txt
  Total runtime on 2 CPU cores: ~35-45 min (tuning ~5 min, 5-seed experiment ~25 min, analysis ~2 min).

FOLDER STRUCTURE
  report.pdf            final report
  README.txt            this file
  requirements.txt      package versions
  data/                 sample_sgcc_1000.csv (1,000-customer sample, 8.5% theft, for a quick look; NOT used for the reported results),
                        raw/data.csv (SGCC, downloaded by src/download_data.py), sgcc_sorted.npz (cache)
  src/                  all code
      download_data.py  fetch + rebuild SGCC csv (needs internet + git)
      data.py           loading, per-customer imputation, feature engineering, gap features, splits
      core.py           models (LR, RBF-SVM, XGBoost, LSTM), cost model, threshold selection, metrics, perturbations
      eda.py            Section 2 figures/statistics        -> results/eda_stats.json, fig_eda_*.png
      tune.py           hyper-parameter search on a disjoint 20% tuning partition -> results/best_params.json
      run_experiments.py baseline + 3 methods + proposed + ablations + robustness, 5 seeds -> results/runs.csv, robustness.csv, scores/
      analysis.py       tables, significance tests, SHAP, error analysis, figures -> results/tables/*.csv, results/fig_*.png
  models/               saved seed-0 models (baseline_lr, svm_rbf, xgb, lstm, proposed_gapxgb)
  results/              figures, tables, logs

REPRODUCE EVERYTHING (run from the project root; all paths are relative, seeds are fixed)
  python src/download_data.py          # 1. data (skip if data/raw/data.csv exists)
  python src/eda.py                    # 2. Fig. 1-2, dataset statistics
  python src/tune.py                   # 3. best hyper-parameters (results/best_params.json)
  python src/run_experiments.py        # 4. all models, ablation, robustness (seeds 0-4)  [options: --seeds, --skip-lstm, --no-ablation]
  python src/analysis.py               # 5. every table and figure of the report

  Table <-> file map:  main results -> results/tables/main_results.csv | resource profile -> resource_profile.csv |
  significance -> significance_paired.csv, mcnemar_seed0.csv | cost sensitivity -> cost_sensitivity.csv |
  ablation -> ablation.csv | robustness -> robustness_prauc_pivot.csv, robustness_cost_pivot.csv |
  SHAP -> shap_top15.csv, shap_by_group.csv | error analysis -> error_analysis_profiles.csv, by_missing_band.csv

PROTOCOL SUMMARY (details in report Sec. 3/5)
  * 20% of customers (stratified, seed 12345) form a TUNING partition used only by tune.py.
  * The remaining 80% are split 60/20/20 train/val/test (stratified by customer) with seeds 0-4.
  * All preprocessing is per-customer (own row only); scalers/SMOTE are fit on training data only.
  * Decision thresholds (cost-optimal and F1-optimal) are chosen on the validation split only.
  * Costs: false inspection = 1 unit, undetected thief = 10 units (sensitivity: 5 and 20).

DATASET AND LICENSE
  State Grid Corporation of China (SGCC) smart-meter data: 42,372 customers, 1,034 daily readings (2014-01-01..2016-10-31).
  Source: https://github.com/henryRDlab/ElectricityTheftDetection (mirror: https://www.kaggle.com/datasets/bensalem14/sgcc-dataset).
  The repository carries no explicit licence file; the authors ask that their paper be cited when the data are used:
  Z. Zheng, Y. Yang, X. Niu, H.-N. Dai, Y. Zhou, "Wide and Deep Convolutional Neural Networks for Electricity-Theft
  Detection to Secure Smart Grids," IEEE Trans. Ind. Informat., vol. 14, no. 4, pp. 1606-1615, Apr. 2018, doi:10.1109/TII.2017.2785963.
  The full dataset (~175 MB CSV, 52 MB zipped) may exceed the email limit: download it with src/download_data.py.
