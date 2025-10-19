"""
Export high-quality graphs from the Jupyter Notebook for insertion into the Word document
This script saves all visualizations as PNG images
"""

import plotly.graph_objects as go
from plotly.subplots import make_subplots
import numpy as np
import pandas as pd
import os

print("="*70)
print("📊 EXPORTING VISUALIZATIONS FOR RESEARCH PAPER")
print("="*70)

# Create output directory for graphs
output_dir = r"C:\Users\ahmed\Pictures\research\paper_graphs"
os.makedirs(output_dir, exist_ok=True)
print(f"\n📁 Output directory: {output_dir}")

# You need to run this in a Jupyter notebook cell or ensure these variables are available
# This is a template - run these visualization exports in your notebook after all cells complete

export_code = """
# ========================================
# RUN THIS CODE IN YOUR JUPYTER NOTEBOOK
# ========================================

import plotly.graph_objects as go
from plotly.subplots import make_subplots
import plotly.io as pio

# Set output directory
output_dir = r"C:\\Users\\ahmed\\Pictures\\research\\paper_graphs"

print("Exporting Figure 1: R² Score Comparison...")
# Figure 1: R² Score Comparison
fig1 = go.Figure()
models = results_df['Model'].tolist()
r2_train = results_df['Train R²'].tolist()
r2_val = results_df['Val R²'].tolist()
r2_test = results_df['Test R²'].tolist()

fig1.add_trace(go.Bar(name='Train R²', x=models, y=r2_train, marker_color='lightblue'))
fig1.add_trace(go.Bar(name='Validation R²', x=models, y=r2_val, marker_color='orange'))
fig1.add_trace(go.Bar(name='Test R²', x=models, y=r2_test, marker_color='green'))
fig1.add_hline(y=0.95, line_dash="dash", line_color="red", annotation_text="Excellent (0.95)", annotation_position="right")
fig1.add_hline(y=0.90, line_dash="dash", line_color="orange", annotation_text="Very Good (0.90)", annotation_position="right")
fig1.update_layout(
    title='R² Score Comparison Across All Datasets',
    xaxis_title='Model',
    yaxis_title='R² Score',
    yaxis_range=[0, 1.05],
    barmode='group',
    height=500,
    width=1000,
    font=dict(size=14),
    hovermode='x unified'
)
fig1.write_image(f"{output_dir}/Figure_1_R2_Comparison.png", width=1200, height=600, scale=2)
print("✅ Figure 1 saved")

print("Exporting Figure 2: Error Metrics Comparison...")
# Figure 2: Error Metrics
fig2 = make_subplots(
    rows=1, cols=3,
    subplot_titles=('MAE (Lower is Better)', 'RMSE (Lower is Better)', 'MAPE (Lower is Better)'),
    horizontal_spacing=0.1
)
fig2.add_trace(go.Bar(x=models, y=results_df['Test MAE'], marker_color='lightcoral', showlegend=False), row=1, col=1)
fig2.add_trace(go.Bar(x=models, y=results_df['Test RMSE'], marker_color='lightsalmon', showlegend=False), row=1, col=2)
fig2.add_trace(go.Bar(x=models, y=results_df['Test MAPE'], marker_color='lightpink', showlegend=False), row=1, col=3)
fig2.update_yaxes(title_text="MAE (kW)", row=1, col=1)
fig2.update_yaxes(title_text="RMSE (kW)", row=1, col=2)
fig2.update_yaxes(title_text="MAPE (%)", row=1, col=3)
fig2.update_layout(
    title_text='Test Set Error Metrics Comparison',
    height=400,
    width=1400,
    font=dict(size=14)
)
fig2.write_image(f"{output_dir}/Figure_2_Error_Metrics.png", width=1400, height=500, scale=2)
print("✅ Figure 2 saved")

print("Exporting Figure 3: Individual Model Predictions...")
# Figure 3: Individual Models
fig3 = make_subplots(
    rows=2, cols=2,
    subplot_titles=('GRU', 'XGBoost', 'LightGBM', 'Random Forest'),
    vertical_spacing=0.12,
    horizontal_spacing=0.1
)
test_indices = np.arange(len(y_test_actual_flat))
# GRU
fig3.add_trace(go.Scatter(x=test_indices, y=y_test_actual_flat, name='Actual', 
                         line=dict(color='black', width=2), showlegend=True), row=1, col=1)
fig3.add_trace(go.Scatter(x=test_indices, y=y_test_pred_gru_actual, name='GRU', 
                         line=dict(color='#3498db', width=1.5, dash='dash'), showlegend=False), row=1, col=1)
# XGBoost
fig3.add_trace(go.Scatter(x=test_indices, y=y_test_actual_flat, name='Actual', 
                         line=dict(color='black', width=2), showlegend=False), row=1, col=2)
fig3.add_trace(go.Scatter(x=test_indices, y=y_test_pred_xgb_actual, name='XGBoost', 
                         line=dict(color='#e74c3c', width=1.5, dash='dash'), showlegend=False), row=1, col=2)
# LightGBM
fig3.add_trace(go.Scatter(x=test_indices, y=y_test_actual_flat, name='Actual', 
                         line=dict(color='black', width=2), showlegend=False), row=2, col=1)
fig3.add_trace(go.Scatter(x=test_indices, y=y_test_pred_lgb_actual, name='LightGBM', 
                         line=dict(color='#f39c12', width=1.5, dash='dash'), showlegend=False), row=2, col=1)
# Random Forest
fig3.add_trace(go.Scatter(x=test_indices, y=y_test_actual_flat, name='Actual', 
                         line=dict(color='black', width=2), showlegend=False), row=2, col=2)
fig3.add_trace(go.Scatter(x=test_indices, y=y_test_pred_rf_actual, name='RF', 
                         line=dict(color='#9b59b6', width=1.5, dash='dash'), showlegend=False), row=2, col=2)
fig3.update_xaxes(title_text="Time Step", row=2, col=1)
fig3.update_xaxes(title_text="Time Step", row=2, col=2)
fig3.update_yaxes(title_text="Power (kW)", row=1, col=1)
fig3.update_yaxes(title_text="Power (kW)", row=2, col=1)
fig3.update_layout(
    title_text='Test Set: Predicted vs Actual - Individual Models',
    height=800,
    width=1200,
    font=dict(size=12)
)
fig3.write_image(f"{output_dir}/Figure_3_Individual_Models.png", width=1200, height=800, scale=2)
print("✅ Figure 3 saved")

print("Exporting Figure 4: Ensemble Performance...")
# Figure 4: Ensemble Model
fig4 = go.Figure()
fig4.add_trace(go.Scatter(x=test_indices, y=y_test_actual_flat, name='Actual Power',
                         line=dict(color='black', width=2.5), mode='lines'))
fig4.add_trace(go.Scatter(x=test_indices, y=y_test_pred_ensemble, name='Ensemble Predicted',
                         line=dict(color='#2ecc71', width=2, dash='dash'), mode='lines'))
fig4.update_layout(
    title=f'Ensemble Model: Test Set Performance (R² = {r2_test_ens:.4f})',
    xaxis_title='Time Step',
    yaxis_title='Power (kW)',
    height=500,
    width=1200,
    font=dict(size=14),
    hovermode='x unified'
)
fig4.write_image(f"{output_dir}/Figure_4_Ensemble_Performance.png", width=1200, height=600, scale=2)
print("✅ Figure 4 saved")

print("Exporting Figure 5: Scatter Plot...")
# Figure 5: Scatter Plot
if best_model == 'Ensemble':
    y_pred_best = y_test_pred_ensemble
elif best_model == 'GRU':
    y_pred_best = y_test_pred_gru_actual
elif best_model == 'XGBoost':
    y_pred_best = y_test_pred_xgb_actual
elif best_model == 'LightGBM':
    y_pred_best = y_test_pred_lgb_actual
else:
    y_pred_best = y_test_pred_rf_actual

fig5 = go.Figure()
fig5.add_trace(go.Scatter(
    x=y_test_actual_flat, y=y_pred_best, mode='markers',
    marker=dict(size=6, color=test_indices, colorscale='Viridis', showscale=True,
                colorbar=dict(title="Time Step"), opacity=0.7),
    name='Predictions'
))
min_val = min(y_test_actual_flat.min(), y_pred_best.min())
max_val = max(y_test_actual_flat.max(), y_pred_best.max())
fig5.add_trace(go.Scatter(x=[min_val, max_val], y=[min_val, max_val], mode='lines',
                         line=dict(color='red', dash='dash', width=2), name='Perfect Prediction'))
fig5.update_layout(
    title=f'{best_model}: Predicted vs Actual (R² = {best_test_r2:.4f})',
    xaxis_title='Actual Power (kW)',
    yaxis_title='Predicted Power (kW)',
    height=600,
    width=800,
    font=dict(size=14),
    hovermode='closest'
)
fig5.write_image(f"{output_dir}/Figure_5_Scatter_Plot.png", width=800, height=600, scale=2)
print("✅ Figure 5 saved")

print("Exporting Figure 6: Residual Analysis...")
# Figure 6: Residual Analysis
residuals = y_test_actual_flat - y_pred_best
fig6 = make_subplots(
    rows=1, cols=2,
    subplot_titles=('Residuals Over Time', 'Residuals Distribution'),
    horizontal_spacing=0.12
)
fig6.add_trace(go.Scatter(x=test_indices, y=residuals, mode='markers',
                         marker=dict(size=4, color='blue', opacity=0.5), name='Residuals'), row=1, col=1)
fig6.add_hline(y=0, line_dash="dash", line_color="red", row=1, col=1)
fig6.add_trace(go.Histogram(x=residuals, nbinsx=50, marker_color='skyblue', name='Distribution'), row=1, col=2)
fig6.update_xaxes(title_text="Time Step", row=1, col=1)
fig6.update_yaxes(title_text="Residual (kW)", row=1, col=1)
fig6.update_xaxes(title_text="Residual (kW)", row=1, col=2)
fig6.update_yaxes(title_text="Frequency", row=1, col=2)
fig6.update_layout(
    title_text=f'Residual Analysis for {best_model}',
    height=400,
    width=1200,
    font=dict(size=14),
    showlegend=False
)
fig6.write_image(f"{output_dir}/Figure_6_Residual_Analysis.png", width=1200, height=500, scale=2)
print("✅ Figure 6 saved")

print("\\n" + "="*70)
print("✅ ALL FIGURES EXPORTED SUCCESSFULLY!")
print("="*70)
print(f"\\n📂 Location: {output_dir}")
print("\\n📋 Exported files:")
print("  1. Figure_1_R2_Comparison.png")
print("  2. Figure_2_Error_Metrics.png")
print("  3. Figure_3_Individual_Models.png")
print("  4. Figure_4_Ensemble_Performance.png")
print("  5. Figure_5_Scatter_Plot.png")
print("  6. Figure_6_Residual_Analysis.png")
print("\\n💡 Insert these images into the Word document's Appendix A section")
"""

print("\n" + "="*70)
print("📋 INSTRUCTIONS TO EXPORT GRAPHS")
print("="*70)
print("\n⚠️  To export the graphs, you need to:")
print("   1. Install kaleido package first:")
print("      pip install kaleido")
print("\n   2. Copy and run the code below in a NEW cell in your Jupyter notebook")
print("      (after all other cells have been executed)")
print("\n" + "="*70)
print(export_code)
print("="*70)

# Save the export code to a file
with open(r"C:\Users\ahmed\Pictures\research\export_graphs_code.txt", "w", encoding="utf-8") as f:
    f.write(export_code)

print("\n✅ Export code saved to: export_graphs_code.txt")
print("   You can copy from this file and paste into your notebook")
