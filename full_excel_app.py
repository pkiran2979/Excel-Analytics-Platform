# full_excel_app.py - Complete Excel Analytics Platform with Modern Colorful UI
from flask import Flask, render_template_string, request, redirect, url_for, flash, jsonify, send_file, make_response
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
import os
import pandas as pd
import numpy as np
import re
import json
from datetime import datetime
import logging
import io
import base64
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import seaborn as sns
import warnings
warnings.filterwarnings('ignore')

# Set matplotlib style
plt.style.use('dark_background')

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Initialize Flask app
app = Flask(__name__)
app.config['SECRET_KEY'] = 'dev-key-change-in-production'
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///excel_app_full.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['UPLOAD_FOLDER'] = 'static/uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
app.config['ALLOWED_EXTENSIONS'] = {'xlsx', 'xls', 'csv'}

# Initialize extensions
db = SQLAlchemy(app)
login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = 'login'

# Analytics Engine
class AnalyticsEngine:
    def __init__(self):
        pass
    
    def generate_insights(self, df):
        total_rows = len(df)
        logger.info(f"Analytics processing {total_rows} rows of data")
        
        insights = {
            'basic_stats': self._basic_statistics(df),
            'data_quality': self._data_quality_analysis(df),
            'correlations': self._correlation_analysis(df),
            'outliers': self._outlier_detection(df),
            'recommendations': self._generate_recommendations(df),
            'processing_info': {
                'total_rows_processed': total_rows,
                'total_columns_processed': len(df.columns),
                'processing_timestamp': datetime.utcnow().strftime('%Y-%m-%d %H:%M:%S UTC')
            }
        }
        return insights
    
    def _basic_statistics(self, df):
        numeric_cols = df.select_dtypes(include=[np.number]).columns
        stats = {}
        for col in numeric_cols:
            stats[col] = {
                'mean': round(df[col].mean(), 2),
                'median': round(df[col].median(), 2),
                'std': round(df[col].std(), 2),
                'min': round(df[col].min(), 2),
                'max': round(df[col].max(), 2),
                'missing': df[col].isnull().sum()
            }
        return stats
    
    def _data_quality_analysis(self, df):
        total_rows = len(df)
        missing_data = df.isnull().sum()
        quality = {
            'total_rows': total_rows,
            'total_columns': len(df.columns),
            'missing_data': {col: {'count': count, 'percentage': round((count/total_rows)*100, 2)} 
                           for col, count in missing_data.items() if count > 0},
            'duplicate_rows': df.duplicated().sum(),
            'data_types': {col: str(dtype) for col, dtype in df.dtypes.items()}
        }
        return quality
    
    def _correlation_analysis(self, df):
        numeric_df = df.select_dtypes(include=[np.number])
        if len(numeric_df.columns) < 2:
            return {'correlation_matrix': {}, 'strong_correlations': []}
        
        corr_matrix = numeric_df.corr()
        strong_corr = []
        for i in range(len(corr_matrix.columns)):
            for j in range(i+1, len(corr_matrix.columns)):
                corr_val = corr_matrix.iloc[i, j]
                if abs(corr_val) > 0.7:
                    strong_corr.append({
                        'var1': corr_matrix.columns[i],
                        'var2': corr_matrix.columns[j],
                        'correlation': round(corr_val, 3)
                    })
        
        return {
            'correlation_matrix': corr_matrix.round(3).to_dict(),
            'strong_correlations': strong_corr
        }
    
    def _outlier_detection(self, df):
        numeric_cols = df.select_dtypes(include=[np.number]).columns
        outliers = {}
        for col in numeric_cols:
            Q1 = df[col].quantile(0.25)
            Q3 = df[col].quantile(0.75)
            IQR = Q3 - Q1
            lower_bound = Q1 - 1.5 * IQR
            upper_bound = Q3 + 1.5 * IQR
            outlier_count = len(df[(df[col] < lower_bound) | (df[col] > upper_bound)])
            if outlier_count > 0:
                outliers[col] = {
                    'count': outlier_count,
                    'percentage': round((outlier_count/len(df))*100, 2),
                    'lower_bound': round(lower_bound, 2),
                    'upper_bound': round(upper_bound, 2)
                }
        return outliers
    
    def _generate_recommendations(self, df):
        recommendations = []
        missing_cols = df.isnull().sum()
        high_missing = missing_cols[missing_cols > len(df) * 0.3]
        if len(high_missing) > 0:
            recommendations.append({
                'type': 'Data Quality',
                'message': f"Columns {list(high_missing.index)} have >30% missing data.",
                'priority': 'High'
            })
        return recommendations
    
    def create_visualizations(self, df):
        charts = {}
        numeric_cols = df.select_dtypes(include=[np.number]).columns
        categorical_cols = df.select_dtypes(include=['object']).columns
        
        if len(numeric_cols) > 0:
            charts['distributions'] = self._create_distribution_plots(df, numeric_cols)
            charts['boxplots'] = self._create_box_plots(df, numeric_cols)
            charts['scatter_plots'] = self._create_scatter_plots(df, numeric_cols)
            charts['line_charts'] = self._create_line_charts(df, numeric_cols)
        
        if len(numeric_cols) > 1:
            charts['correlation'] = self._create_correlation_heatmap(df, numeric_cols)
        
        if len(categorical_cols) > 0:
            charts['categorical'] = self._create_categorical_charts(df, categorical_cols)
            charts['pie_charts'] = self._create_pie_charts(df, categorical_cols)
        
        if len(numeric_cols) > 0 and len(categorical_cols) > 0:
            charts['grouped_analysis'] = self._create_grouped_analysis(df, numeric_cols, categorical_cols)
        
        charts['summary_dashboard'] = self._create_summary_dashboard(df, numeric_cols, categorical_cols)
        
        return charts
    
    def _create_distribution_plots(self, df, numeric_cols):
        n_cols = min(3, len(numeric_cols))
        n_rows = (len(numeric_cols) + n_cols - 1) // n_cols
        
        # Set up the color palette - orange variations
        colors = ['#ff6600', '#ff8800', '#ffaa00', '#ff4400', '#ff9900', '#ffbb00']
        
        fig, axes = plt.subplots(n_rows, n_cols, figsize=(15, 5*n_rows))
        fig.patch.set_facecolor('black')
        
        if n_rows == 1 and n_cols == 1:
            axes = [axes]
        elif n_rows == 1:
            axes = axes
        else:
            axes = axes.flatten()
        
        for i, col in enumerate(numeric_cols):
            if i < len(axes):
                color = colors[i % len(colors)]
                axes[i].hist(df[col].dropna(), bins=30, alpha=0.8, color=color, edgecolor='white', linewidth=0.5)
                axes[i].set_title(f'Distribution of {col}', color='white', fontsize=12, fontweight='bold')
                axes[i].set_xlabel(col, color='white', fontsize=10)
                axes[i].set_ylabel('Frequency', color='white', fontsize=10)
                axes[i].set_facecolor('black')
                axes[i].tick_params(colors='white', labelsize=8)
                axes[i].spines['bottom'].set_color('white')
                axes[i].spines['top'].set_color('white')
                axes[i].spines['right'].set_color('white')
                axes[i].spines['left'].set_color('white')
                axes[i].grid(True, alpha=0.3, color='white')
        
        for i in range(len(numeric_cols), len(axes)):
            axes[i].set_visible(False)
        
        plt.tight_layout()
        img_buffer = io.BytesIO()
        plt.savefig(img_buffer, format='png', facecolor='black', edgecolor='white', bbox_inches='tight', dpi=100)
        img_buffer.seek(0)
        img_data = base64.b64encode(img_buffer.getvalue()).decode()
        plt.close()
        return img_data
    
    def _create_scatter_plots(self, df, numeric_cols):
        if len(numeric_cols) < 2:
            return None
            
        n_pairs = min(6, len(numeric_cols) * (len(numeric_cols) - 1) // 2)
        fig, axes = plt.subplots(2, 3, figsize=(18, 12))
        fig.patch.set_facecolor('black')
        axes = axes.flatten()
        
        colors = ['#ff6600', '#ff8800', '#ffaa00', '#ff4400', '#ff9900', '#ffbb00']
        pair_idx = 0
        
        for i in range(len(numeric_cols)):
            for j in range(i+1, len(numeric_cols)):
                if pair_idx < 6:
                    col1, col2 = numeric_cols[i], numeric_cols[j]
                    color = colors[pair_idx % len(colors)]
                    
                    axes[pair_idx].scatter(df[col1], df[col2], alpha=0.6, color=color, s=50, edgecolors='white', linewidth=0.5)
                    axes[pair_idx].set_title(f'{col1} vs {col2}', color='white', fontsize=10, fontweight='bold')
                    axes[pair_idx].set_xlabel(col1, color='white', fontsize=9)
                    axes[pair_idx].set_ylabel(col2, color='white', fontsize=9)
                    axes[pair_idx].set_facecolor('black')
                    axes[pair_idx].tick_params(colors='white', labelsize=8)
                    axes[pair_idx].grid(True, alpha=0.3, color='white')
                    
                    for spine in axes[pair_idx].spines.values():
                        spine.set_color('white')
                    
                    pair_idx += 1
        
        for i in range(pair_idx, 6):
            axes[i].set_visible(False)
        
        plt.tight_layout()
        img_buffer = io.BytesIO()
        plt.savefig(img_buffer, format='png', facecolor='black', edgecolor='white', bbox_inches='tight', dpi=100)
        img_buffer.seek(0)
        img_data = base64.b64encode(img_buffer.getvalue()).decode()
        plt.close()
        return img_data
    
    def _create_line_charts(self, df, numeric_cols):
        fig, axes = plt.subplots(2, 2, figsize=(16, 12))
        fig.patch.set_facecolor('black')
        axes = axes.flatten()
        
        colors = ['#ff6600', '#ff8800', '#ffaa00', '#ff4400']
        
        for i, col in enumerate(numeric_cols[:4]):
            color = colors[i % len(colors)]
            axes[i].plot(df.index, df[col], color=color, linewidth=2, marker='o', markersize=4, alpha=0.8)
            axes[i].set_title(f'{col} Trend', color='white', fontsize=12, fontweight='bold')
            axes[i].set_xlabel('Index', color='white', fontsize=10)
            axes[i].set_ylabel(col, color='white', fontsize=10)
            axes[i].set_facecolor('black')
            axes[i].tick_params(colors='white', labelsize=8)
            axes[i].grid(True, alpha=0.3, color='white')
            
            for spine in axes[i].spines.values():
                spine.set_color('white')
        
        for i in range(len(numeric_cols), 4):
            axes[i].set_visible(False)
        
        plt.tight_layout()
        img_buffer = io.BytesIO()
        plt.savefig(img_buffer, format='png', facecolor='black', edgecolor='white', bbox_inches='tight', dpi=100)
        img_buffer.seek(0)
        img_data = base64.b64encode(img_buffer.getvalue()).decode()
        plt.close()
        return img_data
    
    def _create_categorical_charts(self, df, categorical_cols):
        n_cols = min(4, len(categorical_cols))
        fig, axes = plt.subplots(2, 2, figsize=(16, 12))
        fig.patch.set_facecolor('black')
        axes = axes.flatten()
        
        colors = ['#ff6600', '#ff8800', '#ffaa00', '#ff4400', '#ff9900', '#ffbb00']
        
        for i, col in enumerate(categorical_cols[:4]):
            value_counts = df[col].value_counts().head(10)
            
            bars = axes[i].bar(range(len(value_counts)), value_counts.values, 
                              color=[colors[j % len(colors)] for j in range(len(value_counts))], 
                              alpha=0.8, edgecolor='white', linewidth=1)
            
            axes[i].set_title(f'{col} Distribution', color='white', fontsize=12, fontweight='bold')
            axes[i].set_xlabel('Categories', color='white', fontsize=10)
            axes[i].set_ylabel('Count', color='white', fontsize=10)
            axes[i].set_xticks(range(len(value_counts)))
            axes[i].set_xticklabels([str(x)[:10] for x in value_counts.index], 
                                   rotation=45, ha='right', color='white', fontsize=8)
            axes[i].set_facecolor('black')
            axes[i].tick_params(colors='white', labelsize=8)
            axes[i].grid(True, alpha=0.3, color='white', axis='y')
            
            for spine in axes[i].spines.values():
                spine.set_color('white')
        
        for i in range(len(categorical_cols), 4):
            axes[i].set_visible(False)
        
        plt.tight_layout()
        img_buffer = io.BytesIO()
        plt.savefig(img_buffer, format='png', facecolor='black', edgecolor='white', bbox_inches='tight', dpi=100)
        img_buffer.seek(0)
        img_data = base64.b64encode(img_buffer.getvalue()).decode()
        plt.close()
        return img_data
    
    def _create_pie_charts(self, df, categorical_cols):
        n_cols = min(4, len(categorical_cols))
        fig, axes = plt.subplots(2, 2, figsize=(16, 12))
        fig.patch.set_facecolor('black')
        axes = axes.flatten()
        
        colors = ['#ff6600', '#ff8800', '#ffaa00', '#ff4400', '#ff9900', '#ffbb00', '#ff3300', '#ffcc00']
        
        for i, col in enumerate(categorical_cols[:4]):
            value_counts = df[col].value_counts().head(8)
            
            wedges, texts, autotexts = axes[i].pie(value_counts.values, 
                                                  labels=[str(x)[:15] for x in value_counts.index],
                                                  colors=colors[:len(value_counts)],
                                                  autopct='%1.1f%%', startangle=90,
                                                  textprops={'color': 'white', 'fontsize': 8})
            
            axes[i].set_title(f'{col} Distribution', color='white', fontsize=12, fontweight='bold', pad=20)
            
            for autotext in autotexts:
                autotext.set_color('white')
                autotext.set_fontweight('bold')
        
        for i in range(len(categorical_cols), 4):
            axes[i].set_visible(False)
        
        plt.tight_layout()
        img_buffer = io.BytesIO()
        plt.savefig(img_buffer, format='png', facecolor='black', edgecolor='white', bbox_inches='tight', dpi=100)
        img_buffer.seek(0)
        img_data = base64.b64encode(img_buffer.getvalue()).decode()
        plt.close()
        return img_data
    
    def _create_grouped_analysis(self, df, numeric_cols, categorical_cols):
        if len(numeric_cols) == 0 or len(categorical_cols) == 0:
            return None
            
        fig, axes = plt.subplots(2, 2, figsize=(16, 12))
        fig.patch.set_facecolor('black')
        axes = axes.flatten()
        
        colors = ['#ff6600', '#ff8800', '#ffaa00', '#ff4400', '#ff9900']
        
        # Grouped bar chart
        cat_col = categorical_cols[0]
        num_col = numeric_cols[0]
        
        grouped_data = df.groupby(cat_col)[num_col].mean().head(10)
        bars = axes[0].bar(range(len(grouped_data)), grouped_data.values, 
                          color=colors[0], alpha=0.8, edgecolor='white', linewidth=1)
        
        axes[0].set_title(f'Average {num_col} by {cat_col}', color='white', fontsize=12, fontweight='bold')
        axes[0].set_xlabel(cat_col, color='white')
        axes[0].set_ylabel(f'Average {num_col}', color='white')
        axes[0].set_xticks(range(len(grouped_data)))
        axes[0].set_xticklabels([str(x)[:10] for x in grouped_data.index], 
                               rotation=45, ha='right', color='white', fontsize=8)
        axes[0].set_facecolor('black')
        axes[0].tick_params(colors='white')
        axes[0].grid(True, alpha=0.3, color='white', axis='y')
        
        # Additional grouped analyses for other combinations
        for i in range(1, min(4, len(numeric_cols))):
            if i < len(categorical_cols):
                cat_col = categorical_cols[i % len(categorical_cols)]
                num_col = numeric_cols[i]
                grouped_data = df.groupby(cat_col)[num_col].sum().head(8)
                
                axes[i].bar(range(len(grouped_data)), grouped_data.values, 
                           color=colors[i % len(colors)], alpha=0.8, edgecolor='white', linewidth=1)
                
                axes[i].set_title(f'Total {num_col} by {cat_col}', color='white', fontsize=12, fontweight='bold')
                axes[i].set_xlabel(cat_col, color='white')
                axes[i].set_ylabel(f'Total {num_col}', color='white')
                axes[i].set_xticks(range(len(grouped_data)))
                axes[i].set_xticklabels([str(x)[:10] for x in grouped_data.index], 
                                       rotation=45, ha='right', color='white', fontsize=8)
                axes[i].set_facecolor('black')
                axes[i].tick_params(colors='white')
                axes[i].grid(True, alpha=0.3, color='white', axis='y')
        
        for spine_set in [ax.spines.values() for ax in axes]:
            for spine in spine_set:
                spine.set_color('white')
        
        plt.tight_layout()
        img_buffer = io.BytesIO()
        plt.savefig(img_buffer, format='png', facecolor='black', edgecolor='white', bbox_inches='tight', dpi=100)
        img_buffer.seek(0)
        img_data = base64.b64encode(img_buffer.getvalue()).decode()
        plt.close()
        return img_data
    
    def _create_summary_dashboard(self, df, numeric_cols, categorical_cols):
        fig = plt.figure(figsize=(20, 14))
        fig.patch.set_facecolor('black')
        
        # Create a grid layout
        gs = fig.add_gridspec(3, 4, hspace=0.3, wspace=0.3)
        
        colors = ['#ff6600', '#ff8800', '#ffaa00', '#ff4400', '#ff9900', '#ffbb00']
        
        # Top row: Key metrics
        if len(numeric_cols) > 0:
            ax1 = fig.add_subplot(gs[0, :2])
            col = numeric_cols[0]
            ax1.hist(df[col].dropna(), bins=20, color=colors[0], alpha=0.8, edgecolor='white')
            ax1.set_title(f'{col} Distribution Overview', color='white', fontsize=14, fontweight='bold')
            ax1.set_facecolor('black')
            ax1.tick_params(colors='white')
            for spine in ax1.spines.values():
                spine.set_color('white')
        
        if len(categorical_cols) > 0:
            ax2 = fig.add_subplot(gs[0, 2:])
            cat_col = categorical_cols[0]
            value_counts = df[cat_col].value_counts().head(8)
            ax2.pie(value_counts.values, labels=value_counts.index, colors=colors, autopct='%1.1f%%',
                   textprops={'color': 'white', 'fontsize': 10})
            ax2.set_title(f'{cat_col} Breakdown', color='white', fontsize=14, fontweight='bold')
        
        # Middle row: Trends and comparisons
        if len(numeric_cols) > 1:
            ax3 = fig.add_subplot(gs[1, :2])
            for i, col in enumerate(numeric_cols[:3]):
                ax3.plot(df.index, df[col], label=col, color=colors[i], linewidth=2, alpha=0.8)
            ax3.set_title('Trends Comparison', color='white', fontsize=14, fontweight='bold')
            ax3.legend(loc='upper right', facecolor='black', edgecolor='white', labelcolor='white')
            ax3.set_facecolor('black')
            ax3.tick_params(colors='white')
            ax3.grid(True, alpha=0.3, color='white')
            for spine in ax3.spines.values():
                spine.set_color('white')
        
        if len(numeric_cols) > 1:
            ax4 = fig.add_subplot(gs[1, 2:])
            col1, col2 = numeric_cols[0], numeric_cols[1]
            ax4.scatter(df[col1], df[col2], color=colors[1], alpha=0.6, s=50, edgecolors='white')
            ax4.set_title(f'{col1} vs {col2}', color='white', fontsize=14, fontweight='bold')
            ax4.set_xlabel(col1, color='white')
            ax4.set_ylabel(col2, color='white')
            ax4.set_facecolor('black')
            ax4.tick_params(colors='white')
            ax4.grid(True, alpha=0.3, color='white')
            for spine in ax4.spines.values():
                spine.set_color('white')
        
        # Bottom row: Summary stats
        if len(numeric_cols) > 0:
            ax5 = fig.add_subplot(gs[2, :])
            stats_data = []
            stats_labels = []
            
            for col in numeric_cols[:6]:
                stats_data.extend([df[col].mean(), df[col].median(), df[col].std()])
                stats_labels.extend([f'{col}\nMean', f'{col}\nMedian', f'{col}\nStd'])
            
            bars = ax5.bar(range(len(stats_data)), stats_data, 
                          color=[colors[i//3 % len(colors)] for i in range(len(stats_data))],
                          alpha=0.8, edgecolor='white', linewidth=1)
            
            ax5.set_title('Statistical Summary', color='white', fontsize=14, fontweight='bold')
            ax5.set_xticks(range(len(stats_labels)))
            ax5.set_xticklabels(stats_labels, rotation=45, ha='right', color='white', fontsize=8)
            ax5.set_facecolor('black')
            ax5.tick_params(colors='white')
            ax5.grid(True, alpha=0.3, color='white', axis='y')
            for spine in ax5.spines.values():
                spine.set_color('white')
        
        img_buffer = io.BytesIO()
        plt.savefig(img_buffer, format='png', facecolor='black', edgecolor='white', bbox_inches='tight', dpi=100)
        img_buffer.seek(0)
        img_data = base64.b64encode(img_buffer.getvalue()).decode()
        plt.close()
        return img_data
    
    def _create_correlation_heatmap(self, df, numeric_cols):
        plt.figure(figsize=(10, 8))
        plt.style.use('dark_background')
        
        corr_matrix = df[numeric_cols].corr()
        
        # Custom colormap from black to orange
        from matplotlib.colors import LinearSegmentedColormap
        colors_list = ['#000000', '#ff3300', '#ff6600', '#ff9900', '#ffcc00']
        custom_cmap = LinearSegmentedColormap.from_list('black_orange', colors_list)
        
        ax = sns.heatmap(corr_matrix, annot=True, cmap=custom_cmap, center=0, square=True,
                        annot_kws={'color': 'white', 'fontsize': 10, 'fontweight': 'bold'},
                        cbar_kws={'label': 'Correlation Coefficient'})
        
        plt.title('Correlation Matrix', color='white', fontsize=16, fontweight='bold', pad=20)
        ax.set_facecolor('black')
        
        # Style the colorbar
        cbar = ax.collections[0].colorbar
        cbar.ax.yaxis.label.set_color('white')
        cbar.ax.yaxis.label.set_fontsize(12)
        cbar.ax.tick_params(colors='white', labelsize=10)
        
        # Style axis labels
        ax.set_xticklabels(ax.get_xticklabels(), color='white', fontsize=10, rotation=45)
        ax.set_yticklabels(ax.get_yticklabels(), color='white', fontsize=10, rotation=0)
        
        plt.tight_layout()
        img_buffer = io.BytesIO()
        plt.savefig(img_buffer, format='png', facecolor='black', edgecolor='white', bbox_inches='tight', dpi=100)
        img_buffer.seek(0)
        img_data = base64.b64encode(img_buffer.getvalue()).decode()
        plt.close()
        return img_data
    
    def _create_box_plots(self, df, numeric_cols):
        n_cols = min(3, len(numeric_cols))
        n_rows = (len(numeric_cols) + n_cols - 1) // n_cols
        
        # Orange color variations for box plots
        colors = ['#ff6600', '#ff8800', '#ffaa00', '#ff4400', '#ff9900', '#ffbb00']
        
        fig, axes = plt.subplots(n_rows, n_cols, figsize=(15, 5*n_rows))
        fig.patch.set_facecolor('black')
        
        if n_rows == 1 and n_cols == 1:
            axes = [axes]
        elif n_rows == 1:
            axes = axes
        else:
            axes = axes.flatten()
        
        for i, col in enumerate(numeric_cols):
            if i < len(axes):
                color = colors[i % len(colors)]
                bp = axes[i].boxplot(df[col].dropna(), patch_artist=True, 
                                   boxprops=dict(facecolor=color, alpha=0.8, color='white'),
                                   medianprops=dict(color='white', linewidth=2),
                                   whiskerprops=dict(color='white', linewidth=1.5),
                                   capprops=dict(color='white', linewidth=1.5),
                                   flierprops=dict(marker='o', markerfacecolor=color, markersize=5, 
                                                 markeredgecolor='white', alpha=0.6))
                
                axes[i].set_title(f'Box Plot - {col}', color='white', fontsize=12, fontweight='bold')
                axes[i].set_ylabel(col, color='white', fontsize=10)
                axes[i].set_facecolor('black')
                axes[i].tick_params(colors='white', labelsize=8)
                axes[i].spines['bottom'].set_color('white')
                axes[i].spines['top'].set_color('white')
                axes[i].spines['right'].set_color('white')
                axes[i].spines['left'].set_color('white')
                axes[i].grid(True, alpha=0.3, color='white')
        
        for i in range(len(numeric_cols), len(axes)):
            axes[i].set_visible(False)
        
        plt.tight_layout()
        img_buffer = io.BytesIO()
        plt.savefig(img_buffer, format='png', facecolor='black', edgecolor='white', bbox_inches='tight', dpi=100)
        img_buffer.seek(0)
        img_data = base64.b64encode(img_buffer.getvalue()).decode()
        plt.close()
        return img_data

# Smart Formula Generator
class SmartFormulaGenerator:
    def __init__(self):
        pass
    
    def analyze_data_and_suggest_formulas(self, df):
        suggestions = []
        columns = df.columns.tolist()
        
        # Analyze data types and content
        numeric_cols = df.select_dtypes(include=[np.number]).columns.tolist()
        text_cols = df.select_dtypes(include=['object']).columns.tolist()
        
        # Generate basic aggregation suggestions
        for col in numeric_cols:
            suggestions.extend([
                {
                    'formula': f'=SUM("{col}")',
                    'result_column': f'Total_{col.replace(" ", "_")}',
                    'description': f'Sum all values in {col}',
                    'category': 'Aggregation'
                },
                {
                    'formula': f'=AVERAGE("{col}")',
                    'result_column': f'Average_{col.replace(" ", "_")}',
                    'description': f'Calculate average of {col}',
                    'category': 'Aggregation'
                },
                {
                    'formula': f'=COUNT("{col}")',
                    'result_column': f'Count_{col.replace(" ", "_")}',
                    'description': f'Count non-null values in {col}',
                    'category': 'Aggregation'
                }
            ])
        
        # Generate lookup suggestions based on data patterns
        lookup_suggestions = self._generate_lookup_suggestions(df, text_cols)
        suggestions.extend(lookup_suggestions)
        
        # Generate data quality suggestions
        quality_suggestions = self._generate_data_quality_suggestions(df)
        suggestions.extend(quality_suggestions)
        
        return suggestions
    
    def _generate_lookup_suggestions(self, df, text_cols):
        suggestions = []
        
        # Find potential lookup scenarios
        for i, col1 in enumerate(text_cols):
            for col2 in text_cols[i+1:]:
                if col1 != col2:
                    # Get actual values from the data for suggestions
                    sample_values = df[col1].dropna().unique()[:5]
                    
                    for sample_val in sample_values:
                        if pd.notna(sample_val) and str(sample_val).strip():
                            suggestions.append({
                                'formula': f'=XLOOKUP("{sample_val}", "{col1}", "{col2}", "Not Found")',
                                'result_column': f'{col1.replace(" ", "_")}_to_{col2.replace(" ", "_")}',
                                'description': f'Find {col2} for {col1} = "{sample_val}"',
                                'category': 'Lookup',
                                'sample_value': str(sample_val)
                            })
        
        return suggestions[:10]  # Limit to 10 suggestions
    
    def _generate_data_quality_suggestions(self, df):
        suggestions = []
        
        for col in df.columns:
            suggestions.append({
                'formula': f'=COUNT("{col}")',
                'result_column': f'{col.replace(" ", "_")}_Coverage',
                'description': f'Count non-empty values in {col}',
                'category': 'Data Quality'
            })
        
        return suggestions
    
    def generate_real_time_formulas(self, df):
        """Generate formulas using actual data values"""
        formulas = []
        
        # Get first few rows of actual data
        sample_data = df.head(10)
        
        # Generate formulas with real values
        for col in df.columns:
            unique_values = df[col].dropna().unique()[:3]
            
            for val in unique_values:
                if pd.notna(val) and str(val).strip():
                    # Find other columns to lookup
                    other_cols = [c for c in df.columns if c != col][:3]
                    
                    for target_col in other_cols:
                        formulas.append({
                            'formula': f'=XLOOKUP("{val}", "{col}", "{target_col}", "Not Found")',
                            'result_column': f'{col.replace(" ", "_")}_lookup_{target_col.replace(" ", "_")}',
                            'description': f'Find {target_col} where {col} equals "{val}"',
                            'real_value': str(val),
                            'source_column': col,
                            'target_column': target_col
                        })
        
        return formulas[:15]  # Return top 15 suggestions
class FormulaEngine:
    def __init__(self):
        self.supported_functions = {
            'SUM': self._sum,
            'AVERAGE': self._average,
            'COUNT': self._count,
            'MAX': self._max,
            'MIN': self._min,
            'ROUND': self._round,
            'IF': self._if_statement,
            'VLOOKUP': self._vlookup,
            'XLOOKUP': self._xlookup,
            'CONCATENATE': self._concatenate
        }
    
    def apply_formula(self, df, formula, target_column):
        try:
            logger.info(f"Applying formula: {formula} to column: {target_column}")
            result = self._parse_formula(df, formula)
            
            if isinstance(result, pd.Series):
                if len(result) == len(df):
                    df[target_column] = result
                else:
                    df[target_column] = result.iloc[0] if len(result) > 0 else "N/A"
            elif isinstance(result, (list, np.ndarray)):
                if len(result) == len(df):
                    df[target_column] = result
                else:
                    df[target_column] = result[0] if len(result) > 0 else "N/A"
            else:
                df[target_column] = result
            
            return df
            
        except Exception as e:
            logger.error(f"Error applying formula: {str(e)}")
            df[target_column] = f"ERROR: {str(e)}"
            return df
    
    def _parse_formula(self, df, formula):
        formula = formula.strip()
        if formula.startswith('='):
            formula = formula[1:]
        
        if '(' in formula and ')' in formula:
            return self._execute_function(df, formula)
        else:
            return formula
    
    def _execute_function(self, df, formula):
        pattern = r'([A-Z]+)\((.*)\)$'
        match = re.match(pattern, formula, re.IGNORECASE)
        if not match:
            raise ValueError(f"Invalid formula format: {formula}")
        
        func_name = match.group(1).upper()
        args_str = match.group(2)
        
        if func_name not in self.supported_functions:
            raise ValueError(f"Unsupported function: {func_name}")
        
        args = self._parse_arguments(df, args_str)
        return self.supported_functions[func_name](df, args)
    
    def _parse_arguments(self, df, args_str):
        if not args_str.strip():
            return []
        
        args = []
        current_arg = ""
        paren_count = 0
        in_quotes = False
        quote_char = None
        
        for char in args_str:
            if char in ['"', "'"] and not in_quotes:
                in_quotes = True
                quote_char = char
                current_arg += char
            elif char == quote_char and in_quotes:
                in_quotes = False
                quote_char = None
                current_arg += char
            elif char == '(' and not in_quotes:
                paren_count += 1
                current_arg += char
            elif char == ')' and not in_quotes:
                paren_count -= 1
                current_arg += char
            elif char == ',' and paren_count == 0 and not in_quotes:
                args.append(self._parse_single_argument(df, current_arg.strip()))
                current_arg = ""
            else:
                current_arg += char
        
        if current_arg.strip():
            args.append(self._parse_single_argument(df, current_arg.strip()))
        
        return args
    
    def _parse_single_argument(self, df, arg):
        arg = arg.strip()
        
        # Handle quoted strings
        if (arg.startswith('"') and arg.endswith('"')) or (arg.startswith("'") and arg.endswith("'")):
            return arg[1:-1]
        
        # Handle numbers
        try:
            return float(arg) if '.' in arg else int(arg)
        except ValueError:
            pass
        
        # Handle boolean values
        if arg.lower() in ['true', 'false']:
            return arg.lower() == 'true'
        
        # Handle column names (including those with spaces)
        if arg in df.columns:
            return df[arg]
        
        # Handle array notation [column1, column2, ...]
        if '[' in arg and ']' in arg:
            list_content = arg.strip('[]')
            columns = []
            # Split by comma but handle quoted column names
            parts = []
            current_part = ""
            in_quotes = False
            quote_char = None
            
            for char in list_content:
                if char in ['"', "'"] and not in_quotes:
                    in_quotes = True
                    quote_char = char
                elif char == quote_char and in_quotes:
                    in_quotes = False
                    quote_char = None
                elif char == ',' and not in_quotes:
                    parts.append(current_part.strip())
                    current_part = ""
                    continue
                current_part += char
            
            if current_part.strip():
                parts.append(current_part.strip())
            
            for part in parts:
                col_name = part.strip().strip('"\'')
                if col_name in df.columns:
                    columns.append(col_name)
                else:
                    # Try to find column with partial match
                    possible_matches = [col for col in df.columns if col.lower() == col_name.lower()]
                    if possible_matches:
                        columns.append(possible_matches[0])
                    else:
                        raise ValueError(f"Column '{col_name}' not found in data. Available columns: {list(df.columns)}")
            return columns
        
        # Try to find column with case-insensitive match
        for col in df.columns:
            if col.lower() == arg.lower():
                return df[col]
        
        # Return as string if nothing else matches
        return arg
    
    def _sum(self, df, args):
        if len(args) == 1 and isinstance(args[0], pd.Series):
            return pd.to_numeric(args[0], errors='coerce').sum()
        total = 0
        for arg in args:
            if isinstance(arg, pd.Series):
                total += pd.to_numeric(arg, errors='coerce').sum()
            elif isinstance(arg, (int, float)):
                total += arg
        return total
    
    def _average(self, df, args):
        if len(args) == 1 and isinstance(args[0], pd.Series):
            return pd.to_numeric(args[0], errors='coerce').mean()
        numeric_args = [arg for arg in args if isinstance(arg, (int, float))]
        return sum(numeric_args) / len(numeric_args) if numeric_args else 0
    
    def _count(self, df, args):
        if len(args) == 1 and isinstance(args[0], pd.Series):
            return args[0].count()
        return len([arg for arg in args if arg is not None])
    
    def _max(self, df, args):
        if len(args) == 1 and isinstance(args[0], pd.Series):
            return pd.to_numeric(args[0], errors='coerce').max()
        numeric_args = [arg for arg in args if isinstance(arg, (int, float))]
        return max(numeric_args) if numeric_args else 0
    
    def _min(self, df, args):
        if len(args) == 1 and isinstance(args[0], pd.Series):
            return pd.to_numeric(args[0], errors='coerce').min()
        numeric_args = [arg for arg in args if isinstance(arg, (int, float))]
        return min(numeric_args) if numeric_args else 0
    
    def _round(self, df, args):
        if len(args) not in [1, 2]:
            raise ValueError("ROUND requires 1 or 2 arguments")
        number = args[0]
        decimals = args[1] if len(args) == 2 else 0
        if isinstance(number, pd.Series):
            return pd.to_numeric(number, errors='coerce').round(decimals)
        return round(float(number), int(decimals))
    
    def _vlookup(self, df, args):
        if len(args) < 3:
            raise ValueError("VLOOKUP requires at least 3 arguments")
        
        lookup_value = args[0]
        table_array = args[1]
        col_index_num = args[2]
        
        # Handle different table array formats
        if isinstance(table_array, list):
            if len(table_array) < col_index_num:
                return "#N/A - Column index too high"
            search_column = table_array[0]
            return_column = table_array[col_index_num - 1]
        else:
            return "#N/A - Invalid table array format"
        
        # Check if columns exist
        if search_column not in df.columns:
            return f"#N/A - Column '{search_column}' not found"
        if return_column not in df.columns:
            return f"#N/A - Column '{return_column}' not found"
        
        # Perform lookup - return all matching values as a Series
        mask = df[search_column].astype(str).str.contains(str(lookup_value), case=False, na=False)
        if mask.any():
            # Return the first match for each row
            first_match_idx = df[mask].index[0]
            result_value = df.loc[first_match_idx, return_column]
            # Create a Series with the result for all rows
            return pd.Series([result_value] * len(df), index=df.index)
        
        return pd.Series(["#N/A"] * len(df), index=df.index)
    
    def _xlookup(self, df, args):
        if len(args) < 3:
            raise ValueError("XLOOKUP requires at least 3 arguments")
        
        lookup_value = args[0]
        lookup_array = args[1]  # Column name to search in
        return_array = args[2]  # Column name to return from
        if_not_found = args[3] if len(args) > 3 else "#N/A"
        
        # Check if columns exist
        if lookup_array not in df.columns:
            return pd.Series([f"#N/A - Column '{lookup_array}' not found"] * len(df), index=df.index)
        if return_array not in df.columns:
            return pd.Series([f"#N/A - Column '{return_array}' not found"] * len(df), index=df.index)
        
        # Perform lookup - return matching values for each row
        results = []
        for idx, row in df.iterrows():
            if pd.isna(row[lookup_array]):
                results.append(if_not_found)
            elif str(row[lookup_array]).lower() == str(lookup_value).lower():
                results.append(row[return_array])
            else:
                # Try partial match
                if str(lookup_value).lower() in str(row[lookup_array]).lower():
                    results.append(row[return_array])
                else:
                    results.append(if_not_found)
        
        return pd.Series(results, index=df.index)
    
    def _if_statement(self, df, args):
        if len(args) != 3:
            raise ValueError("IF requires exactly 3 arguments")
        condition, true_val, false_val = args
        return true_val if condition else false_val
    
    def _concatenate(self, df, args):
        return ''.join(str(arg) for arg in args)

# Models
class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password_hash = db.Column(db.String(120), nullable=False)

    def set_password(self, password):
        self.password_hash = generate_password_hash(password)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)

class Upload(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    filename = db.Column(db.String(255), nullable=False)
    original_filename = db.Column(db.String(255), nullable=False)
    upload_date = db.Column(db.DateTime, default=datetime.utcnow)
    data_json = db.Column(db.Text)
    
    def get_data(self):
        if self.data_json:
            return json.loads(self.data_json)
        return None
    
    def set_data(self, data):
        self.data_json = json.dumps(data, default=str)

@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']

# Routes with Modern Colorful UI
@app.route('/')
def index():
    return render_template_string('''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Excel Analytics Platform</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.0.0/css/all.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #000000 0%, #ff6600 50%, #000000 100%);
            min-height: 100vh;
            font-family: 'Segoe UI', sans-serif;
            color: white;
        }
        .hero-section {
            padding: 80px 0;
        }
        .hero-image-container {
            position: relative;
            border-radius: 20px;
            overflow: hidden;
            box-shadow: 0 20px 50px rgba(255, 102, 0, 0.3);
        }
        .hero-image {
            width: 100%;
            height: 400px;
            object-fit: cover;
            border-radius: 20px;
        }
        .image-overlay {
            position: absolute;
            top: 0;
            left: 0;
            right: 0;
            bottom: 0;
            background: linear-gradient(45deg, rgba(0,0,0,0.7), rgba(255,102,0,0.3));
            display: flex;
            align-items: center;
            justify-content: center;
        }
        .floating-stats {
            display: flex;
            flex-direction: column;
            gap: 20px;
        }
        .stat-item {
            background: rgba(255, 102, 0, 0.9);
            color: white;
            padding: 15px 25px;
            border-radius: 25px;
            display: flex;
            align-items: center;
            gap: 10px;
            font-weight: 600;
            transform: translateX(20px);
            animation: slideIn 1s ease-out forwards;
        }
        .stat-item:nth-child(1) { animation-delay: 0.2s; }
        .stat-item:nth-child(2) { animation-delay: 0.4s; }
        .stat-item:nth-child(3) { animation-delay: 0.6s; }
        
        @keyframes slideIn {
            to { transform: translateX(0); }
        }
        .hero-title {
            font-size: 3.5rem;
            font-weight: 700;
            margin-bottom: 1rem;
            text-shadow: 2px 2px 4px rgba(0,0,0,0.3);
        }
        .hero-subtitle {
            font-size: 1.3rem;
            margin-bottom: 2rem;
            opacity: 0.9;
        }
        .btn-modern {
            background: linear-gradient(45deg, #ff6600, #ff8800);
            border: none;
            color: white;
            font-weight: 600;
            padding: 15px 30px;
            border-radius: 25px;
            margin: 10px;
            text-decoration: none;
            display: inline-block;
            transition: transform 0.3s ease;
        }
        .btn-modern:hover {
            transform: translateY(-2px);
            color: white;
            text-decoration: none;
            background: linear-gradient(45deg, #ff8800, #ff6600);
        }
        .btn-secondary {
            background: linear-gradient(45deg, #333333, #666666);
            border: none;
            color: white;
            font-weight: 600;
            padding: 15px 30px;
            border-radius: 25px;
            margin: 10px;
            text-decoration: none;
            display: inline-block;
            transition: transform 0.3s ease;
        }
        .btn-secondary:hover {
            transform: translateY(-2px);
            color: white;
            text-decoration: none;
            background: linear-gradient(45deg, #666666, #333333);
        }
        .feature-card {
            background: rgba(255, 255, 255, 0.1);
            backdrop-filter: blur(10px);
            border: 1px solid rgba(255, 255, 255, 0.2);
            border-radius: 15px;
            padding: 30px;
            margin: 20px 0;
            transition: transform 0.3s ease;
        }
        .feature-card:hover {
            transform: translateY(-5px);
        }
        .status-badge {
            background: linear-gradient(45deg, #ff6600, #ff8800);
            color: white;
            padding: 15px 30px;
            border-radius: 25px;
            margin: 20px 0;
            display: inline-block;
            font-weight: 600;
        }
    </style>
</head>
<body>
    <div class="hero-section">
        <div class="container">
            <div class="row align-items-center">
                <div class="col-lg-6">
                    <h1 class="hero-title">Excel Analytics Platform</h1>
                    <p class="hero-subtitle">
                        <i class="fas fa-chart-line"></i> 
                        Transform your data with powerful VLOOKUP, XLOOKUP & advanced analytics
                    </p>
                    
                    <div class="status-badge">
                        <i class="fas fa-rocket"></i> FULL VERSION ACTIVE - Formula Engine Ready!
                    </div>

                    {% if current_user.is_authenticated %}
                        <div class="mt-4">
                            <a href="{{ url_for('upload') }}" class="btn-modern">
                                <i class="fas fa-upload"></i> Upload & Process Excel
                            </a>
                            <a href="{{ url_for('dashboard') }}" class="btn-secondary">
                                <i class="fas fa-tachometer-alt"></i> Dashboard
                            </a>
                        </div>
                    {% else %}
                        <div class="mt-4">
                            <a href="{{ url_for('login') }}" class="btn-modern">
                                <i class="fas fa-sign-in-alt"></i> Start Processing
                            </a>
                            <a href="{{ url_for('register') }}" class="btn-secondary">
                                <i class="fas fa-user-plus"></i> Create Account
                            </a>
                        </div>
                    {% endif %}
                </div>
                <div class="col-lg-6">
                    <div class="hero-image-container">
                        <!-- Replace this URL with your local image: static/images/analytics-hero.jpg -->
                        <img src="https://images.unsplash.com/photo-1551288049-bebda4e38f71?ixlib=rb-4.0.3&auto=format&fit=crop&w=800&q=80" 
                             alt="Analytics Dashboard" class="hero-image">
                        <div class="image-overlay">
                            <div class="floating-stats">
                                <div class="stat-item">
                                    <i class="fas fa-chart-bar"></i>
                                    <span>Real-time Analytics</span>
                                </div>
                                <div class="stat-item">
                                    <i class="fas fa-calculator"></i>
                                    <span>Advanced Formulas</span>
                                </div>
                                <div class="stat-item">
                                    <i class="fas fa-download"></i>
                                    <span>Export Reports</span>
                                </div>
                            </div>
                        </div>
                    </div>
                </div>
            </div>
            
            <div class="row mt-5">
                <div class="col-md-4">
                    <div class="feature-card">
                        <i class="fas fa-table fa-3x mb-3" style="color: #ff6600;"></i>
                        <h4>Smart Formulas</h4>
                        <p>Excel-like VLOOKUP, XLOOKUP, SUM, AVERAGE and more with intelligent error handling</p>
                    </div>
                </div>
                <div class="col-md-4">
                    <div class="feature-card">
                        <i class="fas fa-chart-pie fa-3x mb-3" style="color: #ff8800;"></i>
                        <h4>Visual Analytics</h4>
                        <p>Beautiful charts, correlation matrices, and outlier detection with AI insights</p>
                    </div>
                </div>
                <div class="col-md-4">
                    <div class="feature-card">
                        <i class="fas fa-download fa-3x mb-3" style="color: #ffaa00;"></i>
                        <h4>Export Options</h4>
                        <p>Download processed Excel files, comprehensive reports, and analytics dashboards</p>
                    </div>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
    ''')

@app.route('/login', methods=['GET', 'POST'])
def login():
    if current_user.is_authenticated:
        return redirect(url_for('index'))
    
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        
        user = User.query.filter_by(username=username).first()
        if user and user.check_password(password):
            login_user(user)
            flash(f'Welcome back, {username}!', 'success')
            return redirect(url_for('index'))
        flash('Invalid credentials', 'danger')
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Login - Excel Analytics</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #000000 0%, #ff6600 50%, #000000 100%);
            min-height: 100vh;
            display: flex;
            align-items: center;
            font-family: 'Segoe UI', sans-serif;
        }
        .login-card {
            background: rgba(255, 255, 255, 0.95);
            border-radius: 15px;
            box-shadow: 0 15px 35px rgba(255, 102, 0, 0.3);
        }
        .btn-primary {
            background: linear-gradient(45deg, #ff6600, #ff8800);
            border: none;
            border-radius: 25px;
            padding: 12px 30px;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="row justify-content-center">
            <div class="col-md-6 col-lg-4">
                <div class="card login-card">
                    <div class="card-header text-center bg-transparent border-0">
                        <h3 class="text-dark mb-0">Welcome Back</h3>
                    </div>
                    <div class="card-body">
                        {% with messages = get_flashed_messages(with_categories=true) %}
                            {% if messages %}
                                {% for category, message in messages %}
                                    <div class="alert alert-{{ 'danger' if category == 'error' else category }}">{{ message }}</div>
                                {% endfor %}
                            {% endif %}
                        {% endwith %}
                        
                        <form method="POST">
                            <div class="mb-3">
                                <label for="username" class="form-label">Username</label>
                                <input type="text" class="form-control" id="username" name="username" required>
                            </div>
                            <div class="mb-3">
                                <label for="password" class="form-label">Password</label>
                                <input type="password" class="form-control" id="password" name="password" required>
                            </div>
                            <div class="d-grid">
                                <button type="submit" class="btn btn-primary">Sign In</button>
                            </div>
                        </form>
                    </div>
                    <div class="card-footer text-center bg-transparent border-0">
                        <small>New user? <a href="{{ url_for('register') }}">Create account</a></small>
                    </div>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
    ''')

@app.route('/register', methods=['GET', 'POST'])
def register():
    if current_user.is_authenticated:
        return redirect(url_for('index'))
    
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        email = request.form.get('email', '').strip()
        password = request.form.get('password', '')
        
        if User.query.filter_by(username=username).first():
            flash('Username already exists', 'danger')
        elif User.query.filter_by(email=email).first():
            flash('Email already registered', 'danger')
        else:
            user = User(username=username, email=email)
            user.set_password(password)
            db.session.add(user)
            db.session.commit()
            flash('Account created! Please log in.', 'success')
            return redirect(url_for('login'))
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Register - Excel Analytics</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #000000 0%, #ff6600 50%, #000000 100%);
            min-height: 100vh;
            display: flex;
            align-items: center;
            font-family: 'Segoe UI', sans-serif;
        }
        .register-card {
            background: rgba(255, 255, 255, 0.95);
            border-radius: 15px;
            box-shadow: 0 15px 35px rgba(255, 102, 0, 0.3);
        }
        .btn-primary {
            background: linear-gradient(45deg, #ff6600, #ff8800);
            border: none;
            border-radius: 25px;
            padding: 12px 30px;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="row justify-content-center">
            <div class="col-md-6 col-lg-5">
                <div class="card register-card">
                    <div class="card-header text-center bg-transparent border-0">
                        <h3 class="text-dark mb-0">Create Account</h3>
                    </div>
                    <div class="card-body">
                        {% with messages = get_flashed_messages(with_categories=true) %}
                            {% if messages %}
                                {% for category, message in messages %}
                                    <div class="alert alert-{{ 'danger' if category == 'error' else category }}">{{ message }}</div>
                                {% endfor %}
                            {% endif %}
                        {% endwith %}
                        
                        <form method="POST">
                            <div class="mb-3">
                                <label for="username" class="form-label">Username</label>
                                <input type="text" class="form-control" id="username" name="username" required>
                            </div>
                            <div class="mb-3">
                                <label for="email" class="form-label">Email</label>
                                <input type="email" class="form-control" id="email" name="email" required>
                            </div>
                            <div class="mb-3">
                                <label for="password" class="form-label">Password</label>
                                <input type="password" class="form-control" id="password" name="password" required>
                            </div>
                            <div class="d-grid">
                                <button type="submit" class="btn btn-primary">Create Account</button>
                            </div>
                        </form>
                    </div>
                    <div class="card-footer text-center bg-transparent border-0">
                        <small>Already have account? <a href="{{ url_for('login') }}">Sign in here</a></small>
                    </div>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
    ''')

@app.route('/logout')
@login_required
def logout():
    logout_user()
    flash('You have been logged out', 'info')
    return redirect(url_for('index'))

@app.route('/upload', methods=['GET', 'POST'])
@login_required
def upload():
    if request.method == 'POST':
        if 'file' not in request.files:
            flash('No file selected', 'danger')
            return redirect(request.url)
        
        file = request.files['file']
        if file.filename == '' or not allowed_file(file.filename):
            flash('Please select a valid file (.csv, .xlsx, .xls)', 'danger')
            return redirect(request.url)
        
        try:
            filename = secure_filename(file.filename)
            user_folder = os.path.join(app.config['UPLOAD_FOLDER'], str(current_user.id))
            os.makedirs(user_folder, exist_ok=True)
            filepath = os.path.join(user_folder, filename)
            file.save(filepath)
            
            if filepath.lower().endswith('.csv'):
                df = pd.read_csv(filepath)
            else:
                df = pd.read_excel(filepath)
            
            data_dict = {
                'columns': df.columns.tolist(),
                'rows': df.values.tolist(),
                'shape': df.shape
            }
            
            upload = Upload(
                user_id=current_user.id,
                filename=filename,
                original_filename=file.filename
            )
            upload.set_data(data_dict)
            db.session.add(upload)
            db.session.commit()
            
            flash(f'File uploaded successfully! Shape: {df.shape[0]} rows × {df.shape[1]} columns', 'success')
            return redirect(url_for('view_file', file_id=upload.id))
            
        except Exception as e:
            flash(f'Error processing file: {str(e)}', 'danger')
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Upload File</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.0.0/css/all.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #000000 0%, #ff6600 50%, #000000 100%);
            min-height: 100vh;
            font-family: 'Segoe UI', sans-serif;
            padding: 2rem 0;
        }
        .upload-card {
            background: rgba(255, 255, 255, 0.95);
            border-radius: 15px;
            box-shadow: 0 15px 35px rgba(255, 102, 0, 0.3);
        }
        .upload-area {
            border: 2px dashed #ff6600;
            border-radius: 10px;
            padding: 40px;
            text-align: center;
            cursor: pointer;
            transition: all 0.3s ease;
        }
        .upload-area:hover {
            background: rgba(255, 102, 0, 0.1);
        }
        .btn-primary {
            background: linear-gradient(45deg, #ff6600, #ff8800);
            border: none;
            color: white;
            border-radius: 25px;
            padding: 12px 30px;
            font-weight: 600;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="row justify-content-center">
            <div class="col-md-8">
                <div class="card upload-card">
                    <div class="card-header text-center bg-transparent border-0">
                        <h3 class="text-dark">Upload Your Data File</h3>
                    </div>
                    <div class="card-body">
                        {% with messages = get_flashed_messages(with_categories=true) %}
                            {% if messages %}
                                {% for category, message in messages %}
                                    <div class="alert alert-{{ 'danger' if category == 'error' else category }}">{{ message }}</div>
                                {% endfor %}
                            {% endif %}
                        {% endwith %}
                        
                        <form method="POST" enctype="multipart/form-data">
                            <div class="upload-area mb-4" onclick="document.getElementById('file').click()">
                                <i class="fas fa-cloud-upload-alt fa-3x mb-3" style="color: #ff6600;"></i>
                                <h5>Click to upload your file</h5>
                                <p class="text-muted">CSV, Excel (.xlsx, .xls) files supported</p>
                                <input type="file" id="file" name="file" class="d-none" accept=".xlsx,.xls,.csv">
                            </div>
                            <div class="text-center">
                                <button type="submit" class="btn btn-primary">Process File</button>
                                <a href="{{ url_for('dashboard') }}" class="btn btn-outline-secondary">Back to Dashboard</a>
                            </div>
                        </form>
                    </div>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
    ''')

@app.route('/dashboard')
@login_required
def dashboard():
    uploads = Upload.query.filter_by(user_id=current_user.id).order_by(Upload.upload_date.desc()).all()
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Dashboard</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.0.0/css/all.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #000000 0%, #ff6600 50%, #000000 100%);
            min-height: 100vh;
            font-family: 'Segoe UI', sans-serif;
            color: white;
        }
        .dashboard-hero {
            background: linear-gradient(rgba(0,0,0,0.7), rgba(255,102,0,0.3)), url('https://images.unsplash.com/photo-1551288049-bebda4e38f71?ixlib=rb-4.0.3&auto=format&fit=crop&w=1200&q=80');
            background-size: cover;
            background-position: center;
            border-radius: 20px;
            padding: 60px 40px;
            margin-bottom: 40px;
            position: relative;
            overflow: hidden;
        }
        .dashboard-hero::before {
            content: '';
            position: absolute;
            top: 0;
            left: 0;
            right: 0;
            bottom: 0;
            background: linear-gradient(45deg, rgba(0,0,0,0.8), rgba(255,102,0,0.2));
            z-index: 1;
        }
        .dashboard-hero-content {
            position: relative;
            z-index: 2;
            text-align: center;
        }
        .dashboard-stats {
            display: flex;
            justify-content: center;
            gap: 30px;
            margin-top: 30px;
            flex-wrap: wrap;
        }
        .dashboard-stat {
            background: rgba(255,102,0,0.9);
            padding: 20px 30px;
            border-radius: 15px;
            text-align: center;
            min-width: 120px;
            backdrop-filter: blur(10px);
            border: 1px solid rgba(255,255,255,0.1);
        }
        .dashboard-stat h3 {
            margin: 0;
            font-size: 2rem;
            font-weight: bold;
        }
        .dashboard-stat p {
            margin: 5px 0 0 0;
            font-size: 0.9rem;
            opacity: 0.9;
        }
        .file-card {
            background: rgba(255, 102, 0, 0.1);
            backdrop-filter: blur(10px);
            border: 1px solid rgba(255, 102, 0, 0.3);
            border-radius: 15px;
            margin-bottom: 20px;
            transition: transform 0.3s ease;
        }
        .file-card:hover {
            transform: translateY(-5px);
            background: rgba(255, 102, 0, 0.15);
        }
        .btn-sm {
            border-radius: 20px;
            margin: 2px;
        }
        .welcome-title {
            font-size: 2.5rem;
            font-weight: 700;
            margin-bottom: 10px;
            text-shadow: 2px 2px 4px rgba(0,0,0,0.5);
        }
        .welcome-subtitle {
            font-size: 1.1rem;
            opacity: 0.9;
            margin-bottom: 0;
        }
        .floating-elements {
            position: absolute;
            width: 100%;
            height: 100%;
            top: 0;
            left: 0;
            pointer-events: none;
            z-index: 1;
        }
        .floating-icon {
            position: absolute;
            color: rgba(255,102,0,0.3);
            animation: float 6s ease-in-out infinite;
        }
        .floating-icon:nth-child(1) { top: 20%; left: 10%; animation-delay: 0s; }
        .floating-icon:nth-child(2) { top: 60%; right: 15%; animation-delay: 2s; }
        .floating-icon:nth-child(3) { bottom: 30%; left: 20%; animation-delay: 4s; }
        
        @keyframes float {
            0%, 100% { transform: translateY(0px) rotate(0deg); }
            50% { transform: translateY(-20px) rotate(5deg); }
        }
    </style>
</head>
<body>
    <div class="container mt-4">
        <!-- Dashboard Hero Section -->
        <div class="dashboard-hero">
            <div class="floating-elements">
                <i class="fas fa-chart-line fa-2x floating-icon"></i>
                <i class="fas fa-chart-bar fa-2x floating-icon"></i>
                <i class="fas fa-chart-pie fa-2x floating-icon"></i>
            </div>
            <div class="dashboard-hero-content">
                <h1 class="welcome-title">Welcome back, {{ current_user.username }}!</h1>
                <p class="welcome-subtitle">Your data analytics workspace is ready</p>
                
                <div class="dashboard-stats">
                    <div class="dashboard-stat">
                        <h3>{{ uploads|length }}</h3>
                        <p><i class="fas fa-file-excel"></i> Files</p>
                    </div>
                    <div class="dashboard-stat">
                        <h3>{% set total_size = 0 %}{% for upload in uploads %}{% set data = upload.get_data() %}{% if data %}{% set total_size = total_size + data.shape[0] %}{% endif %}{% endfor %}{{ total_size }}</h3>
                        <p><i class="fas fa-database"></i> Total Rows</p>
                    </div>
                    <div class="dashboard-stat">
                        <h3>{{ uploads|selectattr("upload_date")|list|length }}</h3>
                        <p><i class="fas fa-clock"></i> Sessions</p>
                    </div>
                </div>
            </div>
        </div>
        
        <div class="d-flex justify-content-between align-items-center mb-4">
            <h3>Your Data Files</h3>
            <div>
                <a href="{{ url_for('upload') }}" class="btn btn-primary">
                    <i class="fas fa-plus"></i> Upload New File
                </a>
                <a href="{{ url_for('logout') }}" class="btn btn-outline-light">
                    <i class="fas fa-sign-out-alt"></i> Logout
                </a>
            </div>
        </div>
        
        {% if uploads %}
            <div class="row">
                {% for upload in uploads %}
                    <div class="col-md-6 col-lg-4">
                        <div class="card file-card">
                            <div class="card-body">
                                <h6 class="card-title">
                                    <i class="fas fa-file-excel text-success me-2"></i>
                                    {{ upload.original_filename }}
                                </h6>
                                <p class="card-text">
                                    <small class="text-light">
                                        <i class="fas fa-calendar"></i> {{ upload.upload_date.strftime('%Y-%m-%d %H:%M') }}
                                    </small><br>
                                    {% set data = upload.get_data() %}
                                    {% if data %}
                                    <small class="text-light">
                                        <i class="fas fa-table"></i> {{ data.shape[0] }} rows × {{ data.shape[1] }} columns
                                    </small>
                                    {% endif %}
                                </p>
                                <div class="d-flex gap-1 flex-wrap">
                                    <a href="{{ url_for('view_file', file_id=upload.id) }}" class="btn btn-sm btn-info">
                                        <i class="fas fa-eye"></i> View
                                    </a>
                                    <a href="{{ url_for('formula_editor', file_id=upload.id) }}" class="btn btn-sm btn-success">
                                        <i class="fas fa-calculator"></i> Formulas
                                    </a>
                                    <a href="{{ url_for('analytics', file_id=upload.id) }}" class="btn btn-sm btn-warning">
                                        <i class="fas fa-chart-bar"></i> Analytics
                                    </a>
                                    <a href="{{ url_for('download_file', file_id=upload.id) }}" class="btn btn-sm btn-primary">
                                        <i class="fas fa-download"></i> Download
                                    </a>
                                    <a href="{{ url_for('delete_file', file_id=upload.id) }}" class="btn btn-sm btn-danger" 
                                       onclick="return confirm('Delete this file?')">
                                        <i class="fas fa-trash"></i> Delete
                                    </a>
                                </div>
                            </div>
                        </div>
                    </div>
                {% endfor %}
            </div>
        {% else %}
            <div class="text-center mt-5">
                <div class="mb-4">
                    <i class="fas fa-chart-line fa-5x" style="color: rgba(255,102,0,0.5);"></i>
                </div>
                <h4>No files uploaded yet</h4>
                <p class="text-light">Upload your first Excel or CSV file to get started with powerful analytics</p>
                <a href="{{ url_for('upload') }}" class="btn btn-primary btn-lg">
                    <i class="fas fa-upload"></i> Upload Your First File
                </a>
            </div>
        {% endif %}
    </div>
</body>
</html>
    ''', uploads=uploads)

@app.route('/view/<int:file_id>')
@login_required
def view_file(file_id):
    upload = Upload.query.filter_by(id=file_id, user_id=current_user.id).first_or_404()
    data = upload.get_data()
    
    if not data:
        flash('Error loading file data', 'danger')
        return redirect(url_for('dashboard'))
    
    df = pd.DataFrame(data['rows'], columns=data['columns'])
    df_display = df.head(50)
    table_html = df_display.to_html(classes='table table-striped', escape=False)
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>View Data</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #000000 0%, #ff6600 50%, #000000 100%);
            min-height: 100vh;
            font-family: 'Segoe UI', sans-serif;
        }
        .data-card {
            background: rgba(255, 255, 255, 0.95);
            border-radius: 15px;
            box-shadow: 0 15px 35px rgba(255, 102, 0, 0.3);
        }
        .table-container {
            max-height: 500px;
            overflow: auto;
            border-radius: 10px;
        }
    </style>
</head>
<body>
    <div class="container mt-4">
        <div class="d-flex justify-content-between align-items-center mb-4">
            <div>
                <h2 class="text-white">{{ upload.original_filename }}</h2>
                <small class="text-light">{{ data.shape[0] }} rows × {{ data.shape[1] }} columns</small>
            </div>
            <div>
                <a href="{{ url_for('formula_editor', file_id=upload.id) }}" class="btn btn-success">Formulas</a>
                <a href="{{ url_for('analytics', file_id=upload.id) }}" class="btn btn-warning">Analytics</a>
                <a href="{{ url_for('download_file', file_id=upload.id) }}" class="btn btn-primary">Download</a>
                <a href="{{ url_for('dashboard') }}" class="btn btn-outline-light">Back</a>
            </div>
        </div>
        
        <div class="card data-card">
            <div class="card-header">
                <h5 class="mb-0">Data Preview (First 50 rows of {{ data.shape[0] }} total rows)</h5>
                <small class="text-muted">
                    <i class="fas fa-info-circle"></i> 
                    Showing preview only - Analytics processes all {{ data.shape[0] }} rows
                </small>
            </div>
            <div class="card-body">
                <div class="table-container">
                    {{ table_html|safe }}
                </div>
                {% if data.shape[0] > 50 %}
                <div class="mt-3 text-center">
                    <small class="text-muted">
                        <i class="fas fa-eye"></i> Viewing 50 of {{ data.shape[0] }} rows. 
                        <strong>All data is processed</strong> in Analytics and Formula operations.
                    </small>
                </div>
                {% endif %}
            </div>
        </div>
    </div>
</body>
</html>
    ''', upload=upload, data=data, table_html=table_html)

@app.route('/formula/<int:file_id>')
@login_required
def formula_editor(file_id):
    upload = Upload.query.filter_by(id=file_id, user_id=current_user.id).first_or_404()
    data = upload.get_data()
    
    if not data:
        flash('Error loading file data', 'danger')
        return redirect(url_for('dashboard'))
    
    # Generate smart formula suggestions
    df = pd.DataFrame(data['rows'], columns=data['columns'])
    formula_generator = SmartFormulaGenerator()
    suggestions = formula_generator.analyze_data_and_suggest_formulas(df)
    real_time_formulas = formula_generator.generate_real_time_formulas(df)
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Formula Editor</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #000000 0%, #ff6600 50%, #000000 100%);
            min-height: 100vh;
            font-family: 'Segoe UI', sans-serif;
        }
        .formula-card {
            background: rgba(255, 255, 255, 0.95);
            border-radius: 15px;
            box-shadow: 0 15px 35px rgba(255, 102, 0, 0.3);
        }
        .example-card {
            background: rgba(255, 102, 0, 0.1);
            border: 1px solid rgba(255, 102, 0, 0.3);
            border-radius: 10px;
            padding: 15px;
            margin: 10px 0;
            color: white;
        }
        .suggestion-card {
            background: rgba(255, 102, 0, 0.15);
            border: 1px solid rgba(255, 102, 0, 0.4);
            border-radius: 8px;
            padding: 12px;
            margin: 8px 0;
            cursor: pointer;
            transition: all 0.3s ease;
        }
        .suggestion-card:hover {
            background: rgba(255, 102, 0, 0.25);
            transform: translateY(-2px);
        }
        .suggestion-category {
            background: rgba(255, 102, 0, 0.8);
            color: white;
            padding: 4px 12px;
            border-radius: 15px;
            font-size: 0.8rem;
            display: inline-block;
            margin-bottom: 8px;
        }
    </style>
</head>
<body>
    <div class="container mt-4">
        <div class="d-flex justify-content-between align-items-center mb-4">
            <div>
                <h2 class="text-white">Smart Formula Editor</h2>
                <small class="text-light">File: {{ upload.original_filename }} | Auto-Generated Suggestions Available</small>
            </div>
            <a href="{{ url_for('view_file', file_id=upload.id) }}" class="btn btn-outline-light">Back to Data</a>
        </div>
        
        <div class="row">
            <div class="col-md-6">
                <div class="card formula-card">
                    <div class="card-header">
                        <h5>Apply Formula</h5>
                    </div>
                    <div class="card-body">
                        <form method="POST" action="{{ url_for('apply_formula', file_id=upload.id) }}">
                            <div class="mb-3">
                                <label for="formula" class="form-label">Formula</label>
                                <input type="text" class="form-control" id="formula" name="formula" 
                                       placeholder="=SUM(column_name)" required>
                                <small class="text-muted">Click any suggestion below to auto-fill</small>
                            </div>
                            <div class="mb-3">
                                <label for="target_column" class="form-label">Result Column Name</label>
                                <input type="text" class="form-control" id="target_column" name="target_column" 
                                       placeholder="result_column" required>
                            </div>
                            <button type="submit" class="btn btn-success">Apply Formula</button>
                        </form>
                    </div>
                </div>
            </div>
            
            <div class="col-md-6">
                <div class="card formula-card mb-3">
                    <div class="card-header">
                        <h5>Available Columns</h5>
                    </div>
                    <div class="card-body">
                        <div class="row">
                            {% for col in data.columns %}
                                <div class="col-6 mb-2">
                                    <span class="badge bg-info">{{ col }}</span>
                                </div>
                            {% endfor %}
                        </div>
                    </div>
                </div>
            </div>
        </div>
        
        <!-- Smart Suggestions Section -->
        <div class="row mt-4">
            <div class="col-12">
                <h4 class="text-white mb-3">
                    <i class="fas fa-magic"></i> Smart Formula Suggestions (Based on Your Data)
                </h4>
            </div>
            
            <div class="col-md-6">
                <h6 class="text-white">Real-Time Data Formulas</h6>
                {% for formula in real_time_formulas[:8] %}
                <div class="suggestion-card" onclick="fillFormula('{{ formula.formula }}', '{{ formula.result_column }}')">
                    <div class="suggestion-category">REAL DATA</div>
                    <strong style="color: #ff6600;">{{ formula.formula }}</strong><br>
                    <small style="color: white;">{{ formula.description }}</small><br>
                    <small style="color: #ccc;">Result: {{ formula.result_column }}</small>
                </div>
                {% endfor %}
            </div>
            
            <div class="col-md-6">
                <h6 class="text-white">Data Analysis Suggestions</h6>
                {% for suggestion in suggestions[:8] %}
                <div class="suggestion-card" onclick="fillFormula('{{ suggestion.formula }}', '{{ suggestion.result_column }}')">
                    <div class="suggestion-category">{{ suggestion.category }}</div>
                    <strong style="color: #ff6600;">{{ suggestion.formula }}</strong><br>
                    <small style="color: white;">{{ suggestion.description }}</small><br>
                    <small style="color: #ccc;">Result: {{ suggestion.result_column }}</small>
                </div>
                {% endfor %}
            </div>
        </div>
        
        <!-- Manual Examples -->
        <div class="row mt-4">
            <div class="col-12">
                <h6 class="text-white">Manual Formula Examples:</h6>
                <div class="example-card">
                    <strong>Basic Functions:</strong><br>
                    <code style="color: white;">=SUM(sales)</code> - Sum all values<br>
                    <code style="color: white;">=AVERAGE(revenue)</code> - Calculate average<br>
                    <code style="color: white;">=COUNT(orders)</code> - Count non-null values<br>
                    <code style="color: white;">=MAX(price)</code> - Maximum value<br>
                    <code style="color: white;">=MIN(cost)</code> - Minimum value
                </div>
                
                <div class="example-card">
                    <strong>VLOOKUP:</strong><br>
                    <code style="color: white;">=VLOOKUP("ProductA", [product_name, price], 2)</code><br>
                    Find ProductA and return corresponding price
                </div>
                
                <div class="example-card">
                    <strong>XLOOKUP:</strong><br>
                    <code style="color: white;">=XLOOKUP("John", employee_name, salary, "Not Found")</code><br>
                    Modern lookup with error handling
                </div>
            </div>
        </div>
    </div>
    
    <script>
        function fillFormula(formula, resultColumn) {
            document.getElementById('formula').value = formula;
            document.getElementById('target_column').value = resultColumn;
        }
    </script>
</body>
</html>
    ''', upload=upload, data=data, suggestions=suggestions, real_time_formulas=real_time_formulas)

@app.route('/apply_formula/<int:file_id>', methods=['POST'])
@login_required
def apply_formula(file_id):
    upload = Upload.query.filter_by(id=file_id, user_id=current_user.id).first_or_404()
    data = upload.get_data()
    
    if not data:
        flash('Error loading file data', 'danger')
        return redirect(url_for('dashboard'))
    
    formula = request.form.get('formula', '').strip()
    target_column = request.form.get('target_column', '').strip()
    
    if not formula or not target_column:
        flash('Formula and target column are required', 'danger')
        return redirect(url_for('formula_editor', file_id=file_id))
    
    try:
        df = pd.DataFrame(data['rows'], columns=data['columns'])
        engine = FormulaEngine()
        df_result = engine.apply_formula(df, formula, target_column)
        
        updated_data = {
            'columns': df_result.columns.tolist(),
            'rows': df_result.values.tolist(),
            'shape': df_result.shape
        }
        
        upload.set_data(updated_data)
        db.session.commit()
        
        flash(f'Formula applied successfully! Column "{target_column}" created.', 'success')
        return redirect(url_for('view_file', file_id=file_id))
        
    except Exception as e:
        flash(f'Error applying formula: {str(e)}', 'danger')
        return redirect(url_for('formula_editor', file_id=file_id))

@app.route('/analytics/<int:file_id>')
@login_required
def analytics(file_id):
    upload = Upload.query.filter_by(id=file_id, user_id=current_user.id).first_or_404()
    data = upload.get_data()
    
    if not data:
        flash('Error loading file data', 'danger')
        return redirect(url_for('dashboard'))
    
    df = pd.DataFrame(data['rows'], columns=data['columns'])
    analytics_engine = AnalyticsEngine()
    insights = analytics_engine.generate_insights(df)
    charts = analytics_engine.create_visualizations(df)
    
    return render_template_string('''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Analytics Dashboard</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #000000 0%, #ff6600 50%, #000000 100%);
            min-height: 100vh;
            font-family: 'Segoe UI', sans-serif;
            color: white;
        }
        .analytics-card {
            background: rgba(255, 102, 0, 0.1);
            backdrop-filter: blur(10px);
            border: 1px solid rgba(255, 102, 0, 0.3);
            border-radius: 15px;
            margin-bottom: 20px;
        }
        .stat-badge {
            background: rgba(255, 102, 0, 0.2);
            color: white;
            padding: 10px 15px;
            border-radius: 20px;
            margin: 5px;
            display: inline-block;
            border: 1px solid rgba(255, 102, 0, 0.3);
        }
        .chart-container {
            text-align: center;
            margin: 20px 0;
        }
    </style>
</head>
<body>
    <div class="container mt-4">
        <div class="d-flex justify-content-between align-items-center mb-4">
            <div>
                <h2>Analytics Dashboard</h2>
                <small>File: {{ upload.original_filename }}</small>
            </div>
            <div>
                <a href="{{ url_for('download_analytics_report', file_id=upload.id) }}" class="btn btn-success">Download Report</a>
                <a href="{{ url_for('view_file', file_id=upload.id) }}" class="btn btn-outline-light">Back to Data</a>
            </div>
        </div>
        
        <div class="card analytics-card">
            <div class="card-header">
                <h5 style="color: white;">Data Quality Overview</h5>
                <small class="text-light">
                    <i class="fas fa-database"></i> 
                    Processed {{ insights.processing_info.total_rows_processed }} rows × {{ insights.processing_info.total_columns_processed }} columns
                    at {{ insights.processing_info.processing_timestamp }}
                </small>
            </div>
            <div class="card-body">
                <div class="row">
                    <div class="col-md-3">
                        <div class="stat-badge">
                            <strong>{{ insights.data_quality.total_rows }}</strong> Rows
                        </div>
                    </div>
                    <div class="col-md-3">
                        <div class="stat-badge">
                            <strong>{{ insights.data_quality.total_columns }}</strong> Columns
                        </div>
                    </div>
                    <div class="col-md-3">
                        <div class="stat-badge">
                            <strong>{{ insights.data_quality.duplicate_rows }}</strong> Duplicates
                        </div>
                    </div>
                    <div class="col-md-3">
                        <div class="stat-badge">
                            <strong>{{ insights.data_quality.missing_data|length }}</strong> Missing Data Cols
                        </div>
                    </div>
                </div>
            </div>
        </div>
        
        {% if insights.basic_stats %}
        <div class="card analytics-card">
            <div class="card-header">
                <h5 style="color: white;">Basic Statistics</h5>
            </div>
            <div class="card-body">
                <div class="table-responsive">
                    <table class="table table-dark table-striped">
                        <thead>
                            <tr>
                                <th style="color: white;">Column</th>
                                <th style="color: white;">Mean</th>
                                <th style="color: white;">Median</th>
                                <th style="color: white;">Std Dev</th>
                                <th style="color: white;">Min</th>
                                <th style="color: white;">Max</th>
                            </tr>
                        </thead>
                        <tbody>
                            {% for col, stats in insights.basic_stats.items() %}
                            <tr>
                                <td style="color: white;"><strong>{{ col }}</strong></td>
                                <td style="color: white;">{{ stats.mean }}</td>
                                <td style="color: white;">{{ stats.median }}</td>
                                <td style="color: white;">{{ stats.std }}</td>
                                <td style="color: white;">{{ stats.min }}</td>
                                <td style="color: white;">{{ stats.max }}</td>
                            </tr>
                            {% endfor %}
                        </tbody>
                    </table>
                </div>
            </div>
        </div>
        {% endif %}
        
        {% if charts %}
        <div class="card analytics-card">
            <div class="card-header">
                <h5 style="color: white;">Data Visualizations</h5>
            </div>
            <div class="card-body">
                {% if charts.summary_dashboard %}
                <div class="chart-container">
                    <h6 style="color: white; font-weight: bold;">Executive Summary Dashboard</h6>
                    <img src="data:image/png;base64,{{ charts.summary_dashboard }}" class="img-fluid" alt="Summary Dashboard">
                </div>
                <hr style="border-color: rgba(255,102,0,0.3);">
                {% endif %}
                
                {% if charts.distributions %}
                <div class="chart-container">
                    <h6 style="color: white; font-weight: bold;">Distribution Analysis</h6>
                    <img src="data:image/png;base64,{{ charts.distributions }}" class="img-fluid" alt="Distributions">
                </div>
                {% endif %}
                
                {% if charts.categorical %}
                <div class="chart-container">
                    <h6 style="color: white; font-weight: bold;">Categorical Data Analysis</h6>
                    <img src="data:image/png;base64,{{ charts.categorical }}" class="img-fluid" alt="Categorical Analysis">
                </div>
                {% endif %}
                
                {% if charts.pie_charts %}
                <div class="chart-container">
                    <h6 style="color: white; font-weight: bold;">Category Breakdown (Pie Charts)</h6>
                    <img src="data:image/png;base64,{{ charts.pie_charts }}" class="img-fluid" alt="Pie Charts">
                </div>
                {% endif %}
                
                {% if charts.scatter_plots %}
                <div class="chart-container">
                    <h6 style="color: white; font-weight: bold;">Relationship Analysis (Scatter Plots)</h6>
                    <img src="data:image/png;base64,{{ charts.scatter_plots }}" class="img-fluid" alt="Scatter Plots">
                </div>
                {% endif %}
                
                {% if charts.line_charts %}
                <div class="chart-container">
                    <h6 style="color: white; font-weight: bold;">Trend Analysis</h6>
                    <img src="data:image/png;base64,{{ charts.line_charts }}" class="img-fluid" alt="Line Charts">
                </div>
                {% endif %}
                
                {% if charts.correlation %}
                <div class="chart-container">
                    <h6 style="color: white; font-weight: bold;">Correlation Matrix</h6>
                    <img src="data:image/png;base64,{{ charts.correlation }}" class="img-fluid" alt="Correlation">
                </div>
                {% endif %}
                
                {% if charts.grouped_analysis %}
                <div class="chart-container">
                    <h6 style="color: white; font-weight: bold;">Grouped Analysis</h6>
                    <img src="data:image/png;base64,{{ charts.grouped_analysis }}" class="img-fluid" alt="Grouped Analysis">
                </div>
                {% endif %}
                
                {% if charts.boxplots %}
                <div class="chart-container">
                    <h6 style="color: white; font-weight: bold;">Outlier Detection (Box Plots)</h6>
                    <img src="data:image/png;base64,{{ charts.boxplots }}" class="img-fluid" alt="Box Plots">
                </div>
                {% endif %}
            </div>
        </div>
        {% endif %}
        
        {% if insights.recommendations %}
        <div class="card analytics-card">
            <div class="card-header">
                <h5 style="color: white;">Recommendations</h5>
            </div>
            <div class="card-body">
                {% for rec in insights.recommendations %}
                <div class="alert alert-warning">
                    <strong style="color: #000;">{{ rec.type }}</strong> ({{ rec.priority }} Priority)<br>
                    <span style="color: #000;">{{ rec.message }}</span>
                </div>
                {% endfor %}
            </div>
        </div>
        {% endif %}
    </div>
</body>
</html>
    ''', upload=upload, insights=insights, charts=charts)

@app.route('/download/<int:file_id>')
@login_required
def download_file(file_id):
    upload = Upload.query.filter_by(id=file_id, user_id=current_user.id).first_or_404()
    data = upload.get_data()
    
    if not data:
        flash('Error loading file data', 'danger')
        return redirect(url_for('dashboard'))
    
    df = pd.DataFrame(data['rows'], columns=data['columns'])
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Data', index=False)
        
        # Add summary sheet
        summary_data = {
            'Metric': ['Total Rows', 'Total Columns', 'Missing Values', 'Duplicate Rows'],
            'Value': [len(df), len(df.columns), df.isnull().sum().sum(), df.duplicated().sum()]
        }
        summary_df = pd.DataFrame(summary_data)
        summary_df.to_excel(writer, sheet_name='Summary', index=False)
    
    output.seek(0)
    filename = f"processed_{upload.original_filename}"
    
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

@app.route('/download_analytics_report/<int:file_id>')
@login_required
def download_analytics_report(file_id):
    upload = Upload.query.filter_by(id=file_id, user_id=current_user.id).first_or_404()
    data = upload.get_data()
    
    if not data:
        flash('Error loading file data', 'danger')
        return redirect(url_for('dashboard'))
    
    df = pd.DataFrame(data['rows'], columns=data['columns'])
    analytics_engine = AnalyticsEngine()
    insights = analytics_engine.generate_insights(df)
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        # Original data
        df.to_excel(writer, sheet_name='Data', index=False)
        
        # Basic statistics
        if insights['basic_stats']:
            stats_df = pd.DataFrame(insights['basic_stats']).T
            stats_df.to_excel(writer, sheet_name='Statistics')
        
        # Data quality report
        quality_data = []
        for col, info in insights['data_quality']['missing_data'].items():
            quality_data.append({
                'Column': col,
                'Missing_Count': info['count'],
                'Missing_Percentage': info['percentage']
            })
        
        if quality_data:
            quality_df = pd.DataFrame(quality_data)
            quality_df.to_excel(writer, sheet_name='Data_Quality', index=False)
        
        # Outliers
        if insights['outliers']:
            outlier_data = []
            for col, info in insights['outliers'].items():
                outlier_data.append({
                    'Column': col,
                    'Outlier_Count': info['count'],
                    'Outlier_Percentage': info['percentage'],
                    'Lower_Bound': info['lower_bound'],
                    'Upper_Bound': info['upper_bound']
                })
            outlier_df = pd.DataFrame(outlier_data)
            outlier_df.to_excel(writer, sheet_name='Outliers', index=False)
    
    output.seek(0)
    filename = f"analytics_report_{upload.original_filename}"
    
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

@app.route('/delete/<int:file_id>')
@login_required
def delete_file(file_id):
    upload = Upload.query.filter_by(id=file_id, user_id=current_user.id).first_or_404()
    
    # Delete physical file
    try:
        user_folder = os.path.join(app.config['UPLOAD_FOLDER'], str(current_user.id))
        filepath = os.path.join(user_folder, upload.filename)
        if os.path.exists(filepath):
            os.remove(filepath)
    except Exception as e:
        logger.error(f"Error deleting file: {e}")
    
    # Delete database record
    db.session.delete(upload)
    db.session.commit()
    
    flash('File deleted successfully', 'success')
    return redirect(url_for('dashboard'))

# API Routes for AJAX operations
@app.route('/api/formula_help')
@login_required
def formula_help():
    help_data = {
        'functions': [
            {
                'name': 'SUM',
                'syntax': '=SUM(column_name)',
                'description': 'Calculates the sum of all values in a column',
                'example': '=SUM(sales)'
            },
            {
                'name': 'AVERAGE',
                'syntax': '=AVERAGE(column_name)',
                'description': 'Calculates the average of all values in a column',
                'example': '=AVERAGE(revenue)'
            },
            {
                'name': 'COUNT',
                'syntax': '=COUNT(column_name)',
                'description': 'Counts non-null values in a column',
                'example': '=COUNT(orders)'
            },
            {
                'name': 'VLOOKUP',
                'syntax': '=VLOOKUP(lookup_value, [search_col, return_col], column_index)',
                'description': 'Looks up a value and returns corresponding data',
                'example': '=VLOOKUP("ProductA", [product_name, price], 2)'
            },
            {
                'name': 'XLOOKUP',
                'syntax': '=XLOOKUP(lookup_value, lookup_array, return_array, if_not_found)',
                'description': 'Modern lookup function with error handling',
                'example': '=XLOOKUP("John", employee_name, salary, "Not Found")'
            }
        ]
    }
    return jsonify(help_data)

@app.route('/api/validate_formula', methods=['POST'])
@login_required
def validate_formula():
    formula = request.json.get('formula', '')
    file_id = request.json.get('file_id')
    
    upload = Upload.query.filter_by(id=file_id, user_id=current_user.id).first()
    if not upload:
        return jsonify({'valid': False, 'error': 'File not found'})
    
    data = upload.get_data()
    if not data:
        return jsonify({'valid': False, 'error': 'Error loading file data'})
    
    try:
        df = pd.DataFrame(data['rows'], columns=data['columns'])
        engine = FormulaEngine()
        # Just parse without applying to validate syntax
        engine._parse_formula(df, formula)
        return jsonify({'valid': True, 'message': 'Formula syntax is valid'})
    except Exception as e:
        return jsonify({'valid': False, 'error': str(e)})

# Error handlers
@app.errorhandler(404)
def not_found_error(error):
    return render_template_string('''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Page Not Found</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #000000 0%, #ff6600 50%, #000000 100%);
            min-height: 100vh;
            display: flex;
            align-items: center;
            font-family: 'Segoe UI', sans-serif;
            color: white;
        }
        .error-card {
            background: rgba(255, 102, 0, 0.1);
            backdrop-filter: blur(10px);
            border: 1px solid rgba(255, 102, 0, 0.3);
            border-radius: 15px;
            padding: 40px;
            text-align: center;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="row justify-content-center">
            <div class="col-md-6">
                <div class="error-card">
                    <h1 class="display-1">404</h1>
                    <h3>Page Not Found</h3>
                    <p>The page you're looking for doesn't exist.</p>
                    <a href="{{ url_for('index') }}" class="btn btn-primary">Go Home</a>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
    '''), 404

@app.errorhandler(500)
def internal_error(error):
    db.session.rollback()
    return render_template_string('''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Server Error</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #000000 0%, #ff6600 50%, #000000 100%);
            min-height: 100vh;
            display: flex;
            align-items: center;
            font-family: 'Segoe UI', sans-serif;
            color: white;
        }
        .error-card {
            background: rgba(255, 102, 0, 0.1);
            backdrop-filter: blur(10px);
            border: 1px solid rgba(255, 102, 0, 0.3);
            border-radius: 15px;
            padding: 40px;
            text-align: center;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="row justify-content-center">
            <div class="col-md-6">
                <div class="error-card">
                    <h1 class="display-1">500</h1>
                    <h3>Internal Server Error</h3>
                    <p>Something went wrong on our end. Please try again later.</p>
                    <a href="{{ url_for('index') }}" class="btn btn-primary">Go Home</a>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
    '''), 500

# Initialize database and run app
if __name__ == '__main__':
    with app.app_context():
        # Create upload directory
        os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
        
        # Create database tables
        db.create_all()
        
        # Create a default admin user if none exists
        if not User.query.filter_by(username='admin').first():
            admin_user = User(username='admin', email='admin@example.com')
            admin_user.set_password('admin123')
            db.session.add(admin_user)
            db.session.commit()
            print("Default admin user created: username='admin', password='admin123'")
    
    print("Starting Excel Analytics Platform...")
    print("Access the application at: http://127.0.0.1:5000")
    print("Default login: admin / admin123")
    
    app.run(debug=True, host='0.0.0.0', port=5000)