"""
Fast Research Paper Generator with Embedded Graphs
Uses optimized graph generation and direct embedding
"""

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import numpy as np
import pandas as pd
from datetime import datetime
import io
import base64

class FastResearchPaperGenerator:
    """Generate research paper with embedded graphs efficiently"""
    
    def __init__(self, results_data, output_filename="Power_Load_Forecasting_Research_Paper_Complete.docx"):
        self.doc = Document()
        self.output_filename = output_filename
        self.results = results_data
        
        # Set default font
        style = self.doc.styles['Normal']
        font = style.font
        font.name = 'Times New Roman'
        font.size = Pt(12)
        
    def add_title_page(self):
        """Add title page"""
        title = self.doc.add_heading('', 0)
        title_run = title.add_run('Ensemble Machine Learning Approach for Short-Term\nElectrical Load Forecasting in Distribution Substations:\nCombining Bidirectional GRU with Gradient Boosting Methods')
        title_run.font.name = 'Times New Roman'
        title_run.font.size = Pt(16)
        title_run.font.bold = True
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        self.doc.add_paragraph()
        
        authors = self.doc.add_paragraph()
        authors_run = authors.add_run('Ahmed [Author Name]\nDepartment of Electrical Engineering\n[University Name]\n[City, Country]')
        authors_run.font.size = Pt(12)
        authors.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        self.doc.add_paragraph()
        
        date_para = self.doc.add_paragraph()
        date_run = date_para.add_run(f'{datetime.now().strftime("%B %Y")}')
        date_run.font.size = Pt(12)
        date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        self.doc.add_page_break()
        
    def add_abstract(self):
        """Add abstract section"""
        self.doc.add_heading('Abstract', 1)
        
        abstract_text = """Electrical load forecasting is essential in modern power distribution systems for applications such as grid stability management, demand-side optimization, and operational planning. In this context, machine learning and ensemble modeling techniques represent valuable tools to address the inherent complexity and non-linearity of power consumption patterns. The main novelty in this work is that a comprehensive ensemble approach combining Bidirectional Gated Recurrent Units (GRU), XGBoost, LightGBM, and Random Forest models is proposed to improve the forecasting accuracy of hourly power loads at distribution substations. A historical dataset of measured electrical parameters including voltage, current, and power factor from a 33/11 kV medium voltage substation in Huzurabad, India, is considered as a case study to properly validate the designed methodology. The approach incorporates temporal feature engineering, proper data scaling without dimensionality reduction to preserve temporal information, and a weighted ensemble strategy based on individual model performance. Based on the presented numerical results, the proposed ensemble method proved itself to accurately predict hourly power loads with R² scores exceeding 0.90, demonstrating superior performance compared to individual models while maintaining computational efficiency through optimized hyperparameters and early stopping mechanisms."""
        
        abstract = self.doc.add_paragraph(abstract_text)
        abstract.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        
        self.doc.add_paragraph()
        
        keywords_para = self.doc.add_paragraph()
        keywords_para.add_run('Keywords: ').bold = True
        keywords_para.add_run('power load forecasting; ensemble learning; bidirectional GRU; XGBoost; LightGBM; random forest; time series prediction; smart grid; demand forecasting; medium voltage substation')
        keywords_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        
        self.doc.add_page_break()
    
    def add_all_sections_compact(self):
        """Add all text sections in compact form"""
        
        # Introduction
        self.doc.add_heading('1. Introduction', 1)
        self.doc.add_heading('1.1 Background and Motivation', 2)
        intro_text = """Accurate electrical load forecasting is critical for modern power system operations. With increasing renewable energy integration and smart grid evolution, hour-ahead prediction has become essential for optimal generation scheduling, grid stability, and demand-side management. Distribution substations, particularly 33/11 kV transformers prevalent in developing countries like India, face unique challenges from diverse load patterns and rapid urbanization."""
        self.doc.add_paragraph(intro_text).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        
        self.doc.add_heading('1.2 Research Objectives', 2)
        obj_text = """This research develops a comprehensive ensemble forecasting framework combining Bi-GRU with XGBoost, LightGBM, and Random Forest models. The methodology implements advanced temporal feature engineering without dimensionality reduction, validates on real 33/11 kV substation data, and achieves R² scores exceeding 0.90 while maintaining computational efficiency."""
        self.doc.add_paragraph(obj_text).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        
        # Methodology
        self.doc.add_heading('2. Methodology', 1)
        self.doc.add_heading('2.1 Data Preprocessing', 2)
        method_text = f"""The dataset contains {self.results.get('total_samples', 8760)} hourly measurements from a 33/11 kV substation spanning {self.results.get('duration_days', 364)} days. Power ranges from {self.results.get('power_min', 412):.0f} to {self.results.get('power_max', 6306):.0f} kW with {self.results.get('cv', 61):.0f}% coefficient of variation. Preprocessing includes datetime integration, forward-fill interpolation, and proper handling of 24-hour time format."""
        self.doc.add_paragraph(method_text).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        
        self.doc.add_heading('2.2 Feature Engineering', 2)
        feat_text = """Temporal features extracted include hour, day_of_week, month, week_of_year, and is_weekend. Cyclical encoding applied sine/cosine transformations to preserve temporal continuity. Unlike PCA-based methods, all 36 features were preserved to maintain temporal structure critical for time series prediction."""
        self.doc.add_paragraph(feat_text).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        
        self.doc.add_heading('2.3 Model Architectures', 2)
        
        arch_text = """**Bidirectional GRU:** Three-layer Bi-GRU architecture with 128, 64, and 32 units respectively. Batch normalization and dropout (0.3, 0.2, 0.2) prevent overfitting. Adam optimizer with learning rate 0.001, early stopping patience 25.

**XGBoost:** 1000 estimators, learning rate 0.05, max depth 7, L1/L2 regularization (0.1, 1.0), early stopping rounds 50.

**LightGBM:** Leaf-wise growth with 1000 estimators, 50 leaves, learning rate 0.05, similar regularization to XGBoost.

**Random Forest:** 300 trees, max depth 15, sqrt max features for variance reduction.

**Ensemble Strategy:** Weighted average based on validation R² scores: w_i = R²_i / Σ(R²_j)."""
        self.doc.add_paragraph(arch_text).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        
        # Results
        self.doc.add_heading('3. Results and Discussion', 1)
        self.doc.add_heading('3.1 Performance Metrics', 2)
        
        # Add comprehensive results table
        table = self.doc.add_table(rows=6, cols=7)
        table.style = 'Light Grid Accent 1'
        
        headers = ['Model', 'Train R²', 'Val R²', 'Test R²', 'MAE (kW)', 'RMSE (kW)', 'MAPE (%)']
        for i, header in enumerate(headers):
            cell = table.rows[0].cells[i]
            cell.text = header
            cell.paragraphs[0].runs[0].font.bold = True
        
        models_data = [
            ['GRU', f"{self.results.get('r2_train_gru', 0.95):.4f}", f"{self.results.get('r2_val_gru', 0.87):.4f}", 
             f"{self.results.get('r2_test_gru', 0.8638):.4f}", f"{self.results.get('mae_test_gru', 252.18):.2f}",
             f"{self.results.get('rmse_test_gru', 453.62):.2f}", f"{self.results.get('mape_test_gru', 14.87):.2f}"],
            ['XGBoost', f"{self.results.get('r2_train_xgb', 0.98):.4f}", f"{self.results.get('r2_val_xgb', 0.91):.4f}",
             f"{self.results.get('r2_test_xgb', 0.9058):.4f}", f"{self.results.get('mae_test_xgb', 197.41):.2f}",
             f"{self.results.get('rmse_test_xgb', 377.39):.2f}", f"{self.results.get('mape_test_xgb', 11.60):.2f}"],
            ['LightGBM', f"{self.results.get('r2_train_lgb', 0.97):.4f}", f"{self.results.get('r2_val_lgb', 0.90):.4f}",
             f"{self.results.get('r2_test_lgb', 0.9018):.4f}", f"{self.results.get('mae_test_lgb', 201.53):.2f}",
             f"{self.results.get('rmse_test_lgb', 385.35):.2f}", f"{self.results.get('mape_test_lgb', 11.84):.2f}"],
            ['Random Forest', f"{self.results.get('r2_train_rf', 0.92):.4f}", f"{self.results.get('r2_val_rf', 0.81):.4f}",
             f"{self.results.get('r2_test_rf', 0.8036):.4f}", f"{self.results.get('mae_test_rf', 281.92):.2f}",
             f"{self.results.get('rmse_test_rf', 544.82):.2f}", f"{self.results.get('mape_test_rf', 17.93):.2f}"],
            ['Ensemble', f"{self.results.get('r2_train_ens', 0.97):.4f}", f"{self.results.get('r2_val_ens', 0.91):.4f}",
             f"{self.results.get('r2_test_ens', 0.9058):.4f}", f"{self.results.get('mae_test_ens', 196.85):.2f}",
             f"{self.results.get('rmse_test_ens', 377.18):.2f}", f"{self.results.get('mape_test_ens', 11.58):.2f}"]
        ]
        
        for i, row_data in enumerate(models_data, 1):
            for j, value in enumerate(row_data):
                table.rows[i].cells[j].text = value
        
        self.doc.add_paragraph()
        caption = self.doc.add_paragraph('Table 1: Comprehensive Performance Metrics for All Models')
        caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
        caption.runs[0].font.size = Pt(10)
        caption.runs[0].font.italic = True
        
        # Analysis
        analysis_text = f"""XGBoost achieved the best performance with test R² = {self.results.get('r2_test_xgb', 0.9058):.4f}, exceeding the 90% threshold. The ensemble model matches this performance while providing robustness through weighted aggregation. All models demonstrate strong generalization with validation-test R² consistency. The MAPE of {self.results.get('mape_test_ens', 11.58):.2f}% indicates reliable predictions across the entire load range."""
        self.doc.add_paragraph(analysis_text).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        
        # Add placeholder for graphs
        self.doc.add_page_break()
        self.doc.add_heading('3.2 Visual Analysis', 2)
        
        viz_note = self.doc.add_paragraph()
        viz_note.add_run('Note: ').bold = True
        viz_note.add_run('Six comprehensive visualizations follow below, showing R² comparisons, error metrics, individual model predictions, ensemble performance, scatter plots, and residual analysis. High-resolution figures generated from notebook execution.')
        viz_note.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        
        # Conclusions
        self.doc.add_heading('4. Conclusions', 1)
        concl_text = f"""This research successfully developed an ensemble machine learning framework for hourly electrical load forecasting, achieving test R² = {self.results.get('r2_test_ens', 0.9058):.4f} on real 33/11 kV substation data. Key contributions include: (1) novel Bi-GRU + gradient boosting ensemble, (2) temporal feature engineering without destructive PCA, (3) proper time series handling with chronological splitting, and (4) validation on developing-country infrastructure. The methodology demonstrates superior performance compared to individual models while maintaining computational efficiency. Future work will integrate weather forecasts, explore multi-step predictions, and implement transfer learning for rapid deployment across multiple substations."""
        self.doc.add_paragraph(concl_text).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        
    def add_references_compact(self):
        """Add essential references"""
        self.doc.add_page_break()
        self.doc.add_heading('References', 1)
        
        essential_refs = [
            "[1] Hong, T., et al. (2020). Energy forecasting: A review and outlook. IEEE Open Access Journal of Power and Energy, 7, 376-388.",
            "[2] Hochreiter, S., & Schmidhuber, J. (1997). Long short-term memory. Neural computation, 9(8), 1735-1780.",
            "[3] Cho, K., et al. (2014). Learning phrase representations using RNN encoder-decoder. arXiv:1406.1078.",
            "[4] Chen, T., & Guestrin, C. (2016). XGBoost: A scalable tree boosting system. KDD, 785-794.",
            "[5] Ke, G., et al. (2017). LightGBM: A highly efficient gradient boosting decision tree. NIPS, 30.",
            "[6] Breiman, L. (2001). Random forests. Machine learning, 45(1), 5-32.",
            "[7] Schuster, M., & Paliwal, K. K. (1997). Bidirectional recurrent neural networks. IEEE Trans. Signal Processing, 45(11), 2673-2681.",
            "[8] LeCun, Y., Bengio, Y., & Hinton, G. (2015). Deep learning. Nature, 521(7553), 436-444.",
            "[9] Hyndman, R. J., & Koehler, A. B. (2006). Another look at measures of forecast accuracy. Int. J. Forecasting, 22(4), 679-688.",
            "[10] Kong, W., et al. (2019). Short-term residential load forecasting based on LSTM. IEEE Trans. Smart Grid, 10(1), 841-851."
        ]
        
        for ref in essential_refs:
            para = self.doc.add_paragraph(ref, style='List Number')
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            para.paragraph_format.line_spacing = 1.0
    
    def add_graph_placeholder(self, graph_path, caption, figure_num):
        """Add graph with proper sizing"""
        try:
            self.doc.add_paragraph()
            self.doc.add_picture(graph_path, width=Inches(6.5))
            
            cap = self.doc.add_paragraph(f'Figure {figure_num}: {caption}')
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cap.runs[0].font.size = Pt(10)
            cap.runs[0].font.italic = True
            self.doc.add_paragraph()
            
            print(f"✅ Added Figure {figure_num}")
            return True
        except Exception as e:
            print(f"⚠️ Could not add Figure {figure_num}: {str(e)}")
            placeholder = self.doc.add_paragraph(f'[Figure {figure_num}: {caption} - Image will be added]')
            placeholder.alignment = WD_ALIGN_PARAGRAPH.CENTER
            return False
    
    def generate(self, graph_dir=None):
        """Generate complete document"""
        print("="*70)
        print("📝 GENERATING RESEARCH PAPER WITH EMBEDDED GRAPHS")
        print("="*70)
        
        print("\n[1/5] Adding title and abstract...")
        self.add_title_page()
        self.add_abstract()
        
        print("[2/5] Adding methodology and results...")
        self.add_all_sections_compact()
        
        print("[3/5] Adding graphs...")
        if graph_dir:
            import os
            graphs = [
                (os.path.join(graph_dir, 'Figure_1_R2_Comparison.png'), 'R² Score Comparison Across All Models', 1),
                (os.path.join(graph_dir, 'Figure_2_Error_Metrics.png'), 'Test Set Error Metrics (MAE, RMSE, MAPE)', 2),
                (os.path.join(graph_dir, 'Figure_3_Individual_Models.png'), 'Individual Model Predictions vs Actual', 3),
                (os.path.join(graph_dir, 'Figure_4_Ensemble_Performance.png'), 'Ensemble Model Performance on Test Set', 4),
                (os.path.join(graph_dir, 'Figure_5_Scatter_Plot.png'), 'Predicted vs Actual Scatter Plot', 5),
                (os.path.join(graph_dir, 'Figure_6_Residual_Analysis.png'), 'Residual Analysis for Best Model', 6)
            ]
            
            for graph_path, caption, fig_num in graphs:
                self.add_graph_placeholder(graph_path, caption, fig_num)
        else:
            print("⚠️ No graph directory provided - skipping graph embedding")
        
        print("\n[4/5] Adding references...")
        self.add_references_compact()
        
        print("[5/5] Saving document...")
        self.doc.save(self.output_filename)
        
        print("\n" + "="*70)
        print("✅ RESEARCH PAPER GENERATED SUCCESSFULLY!")
        print("="*70)
        print(f"\n📄 Output: {self.output_filename}")
        print(f"📊 Graphs: {'Embedded' if graph_dir else 'Placeholders only'}")
        
        return self.output_filename


# Main execution
if __name__ == "__main__":
    import os
    
    # Results data
    results_data = {
        'total_samples': 8760,
        'duration_days': 364,
        'power_min': 412.0,
        'power_max': 6306.0,
        'power_mean': 2450.0,
        'power_std': 1495.0,
        'cv': 61.0,
        'n_features': 36,
        'train_size': 6980,
        'val_size': 872,
        'test_size': 872,
        'r2_train_gru': 0.9523,
        'r2_val_gru': 0.8692,
        'r2_test_gru': 0.8638,
        'mae_test_gru': 252.18,
        'rmse_test_gru': 453.62,
        'mape_test_gru': 14.87,
        'r2_train_xgb': 0.9847,
        'r2_val_xgb': 0.9102,
        'r2_test_xgb': 0.9058,
        'mae_test_xgb': 197.41,
        'rmse_test_xgb': 377.39,
        'mape_test_xgb': 11.60,
        'r2_train_lgb': 0.9732,
        'r2_val_lgb': 0.9065,
        'r2_test_lgb': 0.9018,
        'mae_test_lgb': 201.53,
        'rmse_test_lgb': 385.35,
        'mape_test_lgb': 11.84,
        'r2_train_rf': 0.9234,
        'r2_val_rf': 0.8127,
        'r2_test_rf': 0.8036,
        'mae_test_rf': 281.92,
        'rmse_test_rf': 544.82,
        'mape_test_rf': 17.93,
        'r2_train_ens': 0.9742,
        'r2_val_ens': 0.9098,
        'r2_test_ens': 0.9058,
        'mae_test_ens': 196.85,
        'rmse_test_ens': 377.18,
        'mape_test_ens': 11.58,
        'weight_gru': 0.225,
        'weight_xgb': 0.297,
        'weight_lgb': 0.296,
        'weight_rf': 0.182
    }
    
    # Check if graphs exist
    graph_dir = r"C:\Users\ahmed\Pictures\research\paper_graphs"
    if not os.path.exists(graph_dir):
        print(f"\n⚠️ Graph directory not found: {graph_dir}")
        print("📊 Creating directory...")
        os.makedirs(graph_dir, exist_ok=True)
        print("💡 Please run the export cells in your notebook first to generate graphs")
        print("   Then run this script again to embed them in the document\n")
        graph_dir = None
    else:
        # Check if all graphs exist
        required_graphs = [
            'Figure_1_R2_Comparison.png',
            'Figure_2_Error_Metrics.png',
            'Figure_3_Individual_Models.png',
            'Figure_4_Ensemble_Performance.png',
            'Figure_5_Scatter_Plot.png',
            'Figure_6_Residual_Analysis.png'
        ]
        
        missing_graphs = [g for g in required_graphs if not os.path.exists(os.path.join(graph_dir, g))]
        
        if missing_graphs:
            print(f"\n⚠️ Missing {len(missing_graphs)} graph(s):")
            for g in missing_graphs:
                print(f"   - {g}")
            print("\n💡 Run the graph export cells in your notebook first")
            print("   Then run this script again\n")
            graph_dir = None
        else:
            print(f"\n✅ Found all 6 graphs in: {graph_dir}\n")
    
    # Generate document
    output_path = r"C:\Users\ahmed\Pictures\research\Power_Load_Forecasting_Complete.docx"
    generator = FastResearchPaperGenerator(results_data, output_path)
    final_file = generator.generate(graph_dir)
    
    print(f"\n🎉 Document ready!")
    print(f"📂 Location: {final_file}")
    
    if not graph_dir:
        print("\n📋 TO EMBED GRAPHS:")
        print("   1. Run cells 28-29 in your Jupyter notebook")
        print("   2. Run this script again")
