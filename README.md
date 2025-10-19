# Power Load Forecasting (33/11 kV Substation)

This repository contains code, models, and documents for an ensemble learning framework (BiGRU + XGBoost + LightGBM + Random Forest) for hourly load forecasting at a 33/11 kV substation in Huzurabad, India.

## Highlights
- R² = 0.9058, MAE = 196.85 kW on test set
- Weighted ensemble of BiGRU + tree models
- 2021–2025 literature comparison and research gap analysis
- Publication-ready paper included

## Structure
- `Power_Load_Forecasting.ipynb` — end-to-end notebook
- `generate_final_paper.py` — builds the final DOCX paper
- `paper_graphs/` — exported figures (HTML/PNG)
- `saved_models/` — trained models and scalers
- `Research_Position_Summary.txt`, `Recent_References_Analysis_2021_2025.txt` — literature analysis

## Quick start
1. Create a Python 3.12 environment and install dependencies:
   - pandas, numpy, scikit-learn, tensorflow, xgboost, lightgbm, matplotlib, plotly, html2image, python-docx
2. Run the notebook or generate the paper:
   - `python generate_final_paper.py`

## Notes
- Large binaries are tracked via Git LFS (`.gitattributes`).
- Consider pruning `paper_graphs/*.html` if repo size is a concern — PNGs are also included.
