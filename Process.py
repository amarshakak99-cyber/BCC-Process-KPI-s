import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import plotly.graph_objects as go
import plotly.express as px
from dash import Dash, dcc, html, Input, Output, State, callback_context, dash_table
import dash_bootstrap_components as dbc
from dash.exceptions import PreventUpdate
import os
import base64
import io
from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, A4, portrait
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch, mm
from reportlab.lib.enums import TA_CENTER, TA_LEFT
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import seaborn as sns
from io import BytesIO
import warnings
import json
import shutil
import time
warnings.filterwarnings('ignore')
from flask import send_file, make_response
import tempfile
import webbrowser
import plotly.io as pio

# ============================================================================
# CONFIGURATION
# ============================================================================

# Data storage folders
PRODUCTION_FOLDER = r"C:\Users\amar.sirajeldin\Desktop\Process\Production Report"
STOPPAGE_FOLDER = r"C:\Users\amar.sirajeldin\Desktop\Process\Stoppage Report"
MONTHLY_REPORT_FOLDER = r"C:\Users\amar.sirajeldin\Desktop\Process\Monthly Reports"

# Upload path for initial data
UPLOAD_STOPPAGE_PATH = r"C:\Users\amar.sirajeldin\Desktop\Plant_KPI's\Stoppage.xlsx"

# Create folders if they don't exist
os.makedirs(PRODUCTION_FOLDER, exist_ok=True)
os.makedirs(STOPPAGE_FOLDER, exist_ok=True)
os.makedirs(MONTHLY_REPORT_FOLDER, exist_ok=True)

# Logo path
LOGO_PATH = r"C:\Users\amar.sirajeldin\Desktop\Process\Logo.jpg"

# Calendar hours per section
SECTION_CALENDAR_HOURS = {
    'Crusher': 16,
    'Raw Mill': 24,
    'Kiln (Pyro processing)': 24,
    'Cement Mill-1': 24,
    'Cement Mill-2': 24,
    'Packing Plant': 24,
    'Power Plant': 24,
    'Quality Control': 24
}

# Gradient color definitions for charts
GRADIENT_COLORS = {
    'nai': ['#2E86C1', '#3498DB', '#5DADE2'],
    'pri': ['#28B463', '#2ECC71', '#58D68D'],
    'oee': ['#F39C12', '#F1C40F', '#F7DC6F'],
    'gauge_high': ['#27AE60', '#2ECC71', '#58D68D'],
    'gauge_medium': ['#F39C12', '#F1C40F', '#F7DC6F'],
    'gauge_low': ['#C0392B', '#E74C3C', '#F1948A'],
    'trend': ['#0F4C5C', '#1A6B7A', '#2E86C1'],
    'pie_default': ['#2E86C1', '#28B463', '#E67E22', '#8E44AD', '#1ABC9C', '#F1C40F', '#E74C3C', '#3498DB', '#27AE60', '#F39C12']
}

# Department Structure with PRI targets
DEPARTMENT_STRUCTURE = {
    'Crusher': {
        'icon': '🏭',
        'color': '#2E86C1',
        'calendar_hours': 16,
        'pri_target': 650,
        'pri_formula': 'Total T.H × 100 ÷ 650',
        'oee_formula': 'NAI × PRI ÷ 100',
        'sections': {
            'Crusher Operations': {
                'reliability': ['PRI', 'NAI', 'OEE', 'MTBF'],
                'mining': ['Powder Factor', 'Stripping ratio'],
                'energy': ['Diesel consumption', 'Sp. Power']
            }
        }
    },
    'Raw Mill': {
        'icon': '🏭',
        'color': '#28B463',
        'calendar_hours': 24,
        'pri_target': 390,
        'pri_formula': 'Total T.H × 100 ÷ 390',
        'oee_formula': 'NAI × PRI ÷ 100',
        'sections': {
            'Raw Mill Operations': {
                'reliability': ['PRI', 'NAI', 'OEE', 'MTBF'],
                'energy': ['Sp. Power']
            }
        }
    },
    'Kiln (Pyro processing)': {
        'icon': '🔥',
        'color': '#E67E22',
        'calendar_hours': 24,
        'pri_target': 200,
        'pri_formula': 'Total T.H × 100 ÷ 200',
        'oee_formula': 'NAI × PRI ÷ 100',
        'sections': {
            'Kiln Operations': {
                'reliability': ['PRI', 'NAI', 'OEE', 'MTBF'],
                'energy': ['Sp. Power Upto Pyro section', 'Sp. Thermal energy']
            }
        }
    },
    'Cement Mill-1': {
        'icon': '⚙️',
        'color': '#8E44AD',
        'calendar_hours': 24,
        'pri_target': 135,
        'pri_formula': 'Total T.H × 100 ÷ 135',
        'oee_formula': 'NAI × PRI ÷ 100',
        'sections': {
            'Cement Mill 1 Operations': {
                'reliability': ['PRI', 'NAI', 'OEE', 'MTBF'],
                'energy': ['Sp. Power']
            }
        }
    },
    'Cement Mill-2': {
        'icon': '⚙️',
        'color': '#8E44AD',
        'calendar_hours': 24,
        'pri_target': 135,
        'pri_formula': 'Total T.H × 100 ÷ 135',
        'oee_formula': 'NAI × PRI ÷ 100',
        'sections': {
            'Cement Mill 2 Operations': {
                'reliability': ['PRI', 'NAI', 'OEE', 'MTBF'],
                'energy': ['Sp. Power']
            }
        }
    },
    'Packing Plant': {
        'icon': '📦',
        'color': '#1ABC9C',
        'calendar_hours': 24,
        'pri_target': 135,
        'pri_formula': 'Total T.H × 100 ÷ 135',
        'oee_formula': 'NAI × PRI ÷ 100',
        'sections': {
            'Packing Operations': {
                'quality': ['Bag breakage rate', 'Average bag weight']
            }
        }
    },
    'Power Plant': {
        'icon': '⚡',
        'color': '#F1C40F',
        'calendar_hours': 24,
        'pri_target': 100,
        'pri_formula': 'Total T.H × 100 ÷ 100',
        'oee_formula': 'NAI × PRI ÷ 100',
        'sections': {
            'Power Generation': {
                'energy': ['Sp. Power Up to cement']
            }
        }
    },
    'Quality Control': {
        'icon': '🔬',
        'color': '#E74C3C',
        'calendar_hours': 24,
        'pri_target': 100,
        'pri_formula': 'Total T.H × 100 ÷ 100',
        'oee_formula': 'NAI × PRI ÷ 100',
        'sections': {
            'Laboratory': {
                'quality': ['KF LSF SD', 'Free lime FCaO', 'Blaine standard deviation', 'Cement strength 2D', 'Cement strength 28D']
            }
        }
    }
}

# Default Failure Categories
DEFAULT_FAILURE_CATEGORIES = ['ELE', 'PRC', 'MEC', 'Civ', 'Other']

# File to store custom failure categories
CUSTOM_CATEGORIES_FILE = os.path.join(STOPPAGE_FOLDER, 'custom_categories.json')

def load_custom_categories():
    if os.path.exists(CUSTOM_CATEGORIES_FILE):
        try:
            with open(CUSTOM_CATEGORIES_FILE, 'r') as f:
                return json.load(f)
        except:
            return []
    return []

def save_custom_category(category):
    custom_categories = load_custom_categories()
    if category not in custom_categories and category not in DEFAULT_FAILURE_CATEGORIES:
        custom_categories.append(category)
        with open(CUSTOM_CATEGORIES_FILE, 'w') as f:
            json.dump(custom_categories, f)
    return True

def get_all_failure_categories():
    return DEFAULT_FAILURE_CATEGORIES + load_custom_categories()

# Colors
COLORS = {
    'primary': '#0F4C5C',
    'secondary': '#E63946',
    'success': '#27AE60',
    'warning': '#F39C12',
    'danger': '#C0392B',
    'info': '#2980B9',
    'light': '#ECF0F1',
    'white': '#FFFFFF',
    'gray': '#7F8C8D',
    'dark': '#2C3E50'
}

# Global store for current dashboard state (for PDF generation)
dashboard_state = {
    'year_month': None,
    'section_filter': 'all',
    'day_filter': 'all',
    'kpi_cards_html': '',
    'stoppage_fig_json': None,
    'trends_fig_json': None,
    'pie_fig_json': None,
    'filter_status': ''
}

# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def get_section_options():
    options = []
    for dept_name, dept_data in DEPARTMENT_STRUCTURE.items():
        for section_name in dept_data['sections'].keys():
            options.append({
                'label': f"{dept_data['icon']} {dept_name} - {section_name}",
                'value': f"{dept_name}|{section_name}"
            })
    return options

def get_production_file_path(year_month):
    return os.path.join(PRODUCTION_FOLDER, f"Production {year_month}.xlsx")

def get_stoppage_file_path(year_month):
    return os.path.join(STOPPAGE_FOLDER, f"Stoppage {year_month}.xlsx")

def get_monthly_report_path(year, month):
    return os.path.join(MONTHLY_REPORT_FOLDER, f"Plant KPI's - {month:02d} {year}.xlsx")

def safe_save_to_excel(df, file_path):
    max_retries = 3
    retry_delay = 1
    
    for attempt in range(max_retries):
        try:
            if os.path.exists(file_path):
                temp_path = file_path + ".temp"
                df.to_excel(temp_path, index=False)
                shutil.move(temp_path, file_path)
            else:
                df.to_excel(file_path, index=False)
            return True, "File saved successfully"
        except PermissionError:
            if attempt < max_retries - 1:
                time.sleep(retry_delay)
                continue
            return False, f"Permission denied: Please close the file '{os.path.basename(file_path)}' if it's open in Excel and try again."
        except Exception as e:
            return False, f"Error saving file: {str(e)}"
    return False, "Failed to save file after multiple attempts"

def load_production_data(year_month):
    file_path = get_production_file_path(year_month)
    if os.path.exists(file_path):
        try:
            df = pd.read_excel(file_path)
            if 'Date' in df.columns:
                df['Date'] = pd.to_datetime(df['Date'])
            for col in ['R.H.', 'Idele.T', 'Calen.T', 'Prod', 'NOF', 'T.H']:
                if col in df.columns:
                    df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
            if 'Section' in df.columns:
                df['Section'] = df['Section'].astype(str).str.strip()
            df = calculate_kpis(df)
            return df
        except Exception as e:
            print(f"Error loading production data: {e}")
            return pd.DataFrame()
    return pd.DataFrame()

def save_production_data(df, year_month):
    file_path = get_production_file_path(year_month)
    if 'Section' in df.columns:
        df['Section'] = df['Section'].astype(str).str.strip()
    df = calculate_kpis(df)
    success, message = safe_save_to_excel(df, file_path)
    return success

def load_stoppage_data(year_month):
    file_path = get_stoppage_file_path(year_month)
    if os.path.exists(file_path):
        try:
            df = pd.read_excel(file_path)
            if 'Date' in df.columns:
                df['Date'] = pd.to_datetime(df['Date'])
            if 'Start_DateTime' in df.columns:
                df['Start_DateTime'] = pd.to_datetime(df['Start_DateTime'])
            if 'End_DateTime' in df.columns:
                df['End_DateTime'] = pd.to_datetime(df['End_DateTime'])
            if 'Section' in df.columns:
                df['Section'] = df['Section'].astype(str).str.strip()
            if 'Duration_Hours' not in df.columns and 'Start_DateTime' in df.columns and 'End_DateTime' in df.columns:
                df['Duration_Hours'] = (df['End_DateTime'] - df['Start_DateTime']).dt.total_seconds() / 3600
                df['Duration_Days'] = df['Duration_Hours'] // 24
                save_stoppage_data(df, year_month)
            return df
        except Exception as e:
            print(f"Error loading stoppage data: {e}")
            return pd.DataFrame()
    return pd.DataFrame()

def save_stoppage_data(df, year_month):
    file_path = get_stoppage_file_path(year_month)
    if 'Section' in df.columns:
        df['Section'] = df['Section'].astype(str).str.strip()
    if 'Start_DateTime' in df.columns and 'End_DateTime' in df.columns:
        if 'Duration_Hours' not in df.columns:
            df['Duration_Hours'] = (df['End_DateTime'] - df['Start_DateTime']).dt.total_seconds() / 3600
            df['Duration_Days'] = df['Duration_Hours'] // 24
    success, message = safe_save_to_excel(df, file_path)
    return success

def load_initial_stoppage_data(year_month):
    if os.path.exists(UPLOAD_STOPPAGE_PATH):
        try:
            try:
                df = pd.read_excel(UPLOAD_STOPPAGE_PATH)
            except PermissionError:
                return False, f"Cannot read '{os.path.basename(UPLOAD_STOPPAGE_PATH)}'. Please close the file if it's open in Excel."
            
            if 'Start_DateTime' in df.columns and 'End_DateTime' in df.columns:
                df['Start_DateTime'] = pd.to_datetime(df['Start_DateTime'])
                df['End_DateTime'] = pd.to_datetime(df['End_DateTime'])
                df['Date'] = df['Start_DateTime'].dt.date
                df['Duration_Hours'] = (df['End_DateTime'] - df['Start_DateTime']).dt.total_seconds() / 3600
                df['Duration_Days'] = df['Duration_Hours'] // 24
                
                df['YearMonth'] = df['Start_DateTime'].dt.strftime('%Y%m')
                df_filtered = df[df['YearMonth'] == year_month]
                
                if not df_filtered.empty:
                    df_filtered = df_filtered.drop(columns=['YearMonth'])
                    success = save_stoppage_data(df_filtered, year_month)
                    if success:
                        return True, f"Loaded {len(df_filtered)} records from upload path"
                    else:
                        return False, "Failed to save data. Please ensure the monthly file is not open in Excel."
            return False, "File format not recognized"
        except Exception as e:
            return False, f"Error loading file: {str(e)}"
    return False, "Upload file not found"

def calculate_duration_from_strings(start_date, start_time, end_date, end_time):
    try:
        start_datetime = datetime.strptime(f"{start_date} {start_time}", '%Y-%m-%d %H:%M')
        end_datetime = datetime.strptime(f"{end_date} {end_time}", '%Y-%m-%d %H:%M')
        
        if end_datetime < start_datetime:
            return None, None, "End time must be after start time"
        
        duration = end_datetime - start_datetime
        days = duration.days
        hours = duration.total_seconds() / 3600
        
        return days, hours, None
    except Exception as e:
        return None, None, str(e)

def calculate_kpis(df):
    if df.empty:
        return df
    
    df_calc = df.copy()
    
    for kpi_col in ['NAI', 'PRI', 'OEE', 'MTBF']:
        if kpi_col in df_calc.columns:
            df_calc = df_calc.drop(columns=[kpi_col])
    
    for col in ['R.H.', 'Idele.T', 'Calen.T', 'Prod', 'NOF', 'T.H']:
        if col in df_calc.columns:
            df_calc[col] = pd.to_numeric(df_calc[col], errors='coerce').fillna(0)
    
    if 'T.H' in df_calc.columns:
        for idx in df_calc.index:
            rh = df_calc.loc[idx, 'R.H.']
            prod = df_calc.loc[idx, 'Prod']
            
            if rh == 0:
                df_calc.loc[idx, 'T.H'] = prod / 1
            else:
                df_calc.loc[idx, 'T.H'] = prod / rh
    
    if 'Calen.T' in df_calc.columns and (df_calc['Calen.T'] > 0).any():
        df_calc['NAI'] = np.where(
            df_calc['Calen.T'] > 0,
            ((df_calc['R.H.'] + df_calc['Idele.T']) * 100 / df_calc['Calen.T']).clip(lower=0, upper=100),
            0
        )
    else:
        df_calc['NAI'] = 0
    
    df_calc['NAI'] = df_calc['NAI'].round(1)
    
    def calculate_pri(row):
        tph = row.get('T.H', 0)
        if pd.isna(tph) or tph == 0:
            return 0
        
        section_value = str(row.get('Section', '')).strip()
        if section_value == '' or section_value == 'nan' or pd.isna(section_value):
            return 0
        
        if '|' in section_value:
            dept_name = section_value.split('|')[0].strip()
        else:
            dept_name = section_value.strip()
        
        dept_data = DEPARTMENT_STRUCTURE.get(dept_name)
        if dept_data is None:
            for key in DEPARTMENT_STRUCTURE.keys():
                if key in dept_name or dept_name in key:
                    dept_data = DEPARTMENT_STRUCTURE[key]
                    dept_name = key
                    break
        
        pri_target = dept_data.get('pri_target', 100) if dept_data else 100
        
        if pri_target > 0:
            pri_value = (tph / pri_target) * 100
            if pd.isna(pri_value) or np.isinf(pri_value):
                return 0
            return round(pri_value, 1)
        return 0
    
    df_calc['PRI'] = df_calc.apply(calculate_pri, axis=1)
    df_calc['OEE'] = ((df_calc['NAI'] * df_calc['PRI']) / 100).round(1)
    
    def calculate_mtbf(row):
        rh = row.get('R.H.', 0)
        nof = row.get('NOF', 0)
        if rh <= 0:
            return 0
        if nof == 0:
            return round(rh, 1)
        else:
            return round(rh / nof, 1)
    
    df_calc['MTBF'] = df_calc.apply(calculate_mtbf, axis=1)
    
    return df_calc

def calculate_stoppage_summary(stoppage_df):
    if stoppage_df.empty:
        return {}
    
    summary = {}
    all_categories = get_all_failure_categories()
    
    if 'Failure Category' in stoppage_df.columns:
        data_categories = stoppage_df['Failure Category'].dropna().unique()
        all_categories = list(set(all_categories + list(data_categories)))
    
    for category in all_categories:
        category_df = stoppage_df[stoppage_df['Failure Category'] == category]
        if not category_df.empty:
            total_hours = category_df['Duration_Hours'].sum() if 'Duration_Hours' in category_df.columns else 0
            total_events = len(category_df)
            summary[category] = {
                'count': total_events,
                'hours': total_hours
            }
        else:
            summary[category] = {'count': 0, 'hours': 0}
    
    return summary

def apply_filters(production_df, stoppage_df, section_filter, day_filter):
    filtered_production = production_df.copy() if not production_df.empty else pd.DataFrame()
    filtered_stoppage = stoppage_df.copy() if not stoppage_df.empty else pd.DataFrame()
    
    if day_filter and day_filter != 'all':
        filter_date = pd.to_datetime(day_filter).date()
        if not filtered_production.empty and 'Date' in filtered_production.columns:
            filtered_production = filtered_production[filtered_production['Date'].dt.date == filter_date].copy()
        if not filtered_stoppage.empty and 'Date' in filtered_stoppage.columns:
            stop_dates = pd.to_datetime(filtered_stoppage['Date']).dt.date
            filtered_stoppage = filtered_stoppage[stop_dates == filter_date].copy()
    
    if section_filter and section_filter != 'all':
        section_filter_clean = str(section_filter).strip()
        
        if not filtered_production.empty and 'Section' in filtered_production.columns:
            filtered_production = filtered_production[filtered_production['Section'].astype(str).str.strip() == section_filter_clean].copy()
        
        if not filtered_stoppage.empty and 'Section' in filtered_stoppage.columns:
            filtered_stoppage = filtered_stoppage[filtered_stoppage['Section'].astype(str).str.strip() == section_filter_clean].copy()
    
    if not filtered_production.empty:
        filtered_production = calculate_kpis(filtered_production)
    
    return filtered_production, filtered_stoppage

def encode_image(image_path):
    try:
        if os.path.exists(image_path):
            with open(image_path, 'rb') as img_file:
                encoded = base64.b64encode(img_file.read()).decode('ascii')
                return f"data:image/jpeg;base64,{encoded}"
        return None
    except Exception as e:
        print(f"Error loading image: {e}")
        return None

def create_stoppage_table(df):
    if df.empty:
        return html.Div("No data available", style={'padding': '20px', 'textAlign': 'center', 'color': COLORS['gray']})
    
    display_df = df.copy()
    if 'Date' in display_df.columns:
        display_df['Date'] = pd.to_datetime(display_df['Date']).dt.strftime('%d-%b-%Y')
    
    if 'Start_DateTime' in display_df.columns:
        display_df['Start'] = display_df['Start_DateTime'].dt.strftime('%d-%b-%Y %H:%M')
    elif 'Start_Time' in display_df.columns:
        display_df['Start'] = display_df['Start_Time']
    else:
        display_df['Start'] = ''
    
    if 'End_DateTime' in display_df.columns:
        display_df['End'] = display_df['End_DateTime'].dt.strftime('%d-%b-%Y %H:%M')
    elif 'End_Time' in display_df.columns:
        display_df['End'] = display_df['End_Time']
    else:
        display_df['End'] = ''
    
    def format_duration(row):
        if 'Duration_Hours' not in row.index or pd.isna(row['Duration_Hours']):
            return '-'
        hours = row['Duration_Hours']
        if 'Duration_Days' in row.index and not pd.isna(row['Duration_Days']) and row['Duration_Days'] > 0:
            days = int(row['Duration_Days'])
            remaining_hours = hours - (days * 24)
            return f"{days}d {remaining_hours:.1f}h"
        return f"{hours:.1f}h"
    
    display_df['Duration'] = display_df.apply(format_duration, axis=1)
    
    display_columns = ['Date', 'Start', 'End', 'Duration', 'Section', 'Failure Category', 'Downtime Reason']
    display_columns = [c for c in display_columns if c in display_df.columns]
    display_df = display_df[display_columns]
    display_df = display_df.rename(columns={'Failure Category': 'Category'})
    
    table = dash_table.DataTable(
        columns=[{"name": c, "id": c} for c in display_df.columns],
        data=display_df.to_dict('records'),
        style_table={'overflowX': 'auto', 'maxHeight': '400px'},
        style_cell={'textAlign': 'center', 'padding': '8px', 'fontSize': '12px'},
        style_header={'backgroundColor': COLORS['secondary'], 'color': 'white', 'fontWeight': 'bold'},
        page_size=15, sort_action='native', filter_action='native'
    )
    return table

def create_gradient_doughnut_chart(values, labels, title, gradient_colors):
    if sum(values) == 0:
        fig = go.Figure()
        fig.update_layout(
            title=dict(text=title, font=dict(size=12), x=0.5),
            height=200,
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)'
        )
        return fig
    
    percentage = values[0] if len(values) > 0 else 0
    
    if 'NAI' in title:
        if percentage >= 90:
            main_color = GRADIENT_COLORS['nai'][0]
        elif percentage >= 80:
            main_color = GRADIENT_COLORS['nai'][1]
        else:
            main_color = GRADIENT_COLORS['nai'][2]
    elif 'PRI' in title:
        if percentage >= 95:
            main_color = GRADIENT_COLORS['pri'][0]
        elif percentage >= 80:
            main_color = GRADIENT_COLORS['pri'][1]
        else:
            main_color = GRADIENT_COLORS['pri'][2]
    else:
        if percentage >= 85:
            main_color = GRADIENT_COLORS['oee'][0]
        elif percentage >= 60:
            main_color = GRADIENT_COLORS['oee'][1]
        else:
            main_color = GRADIENT_COLORS['oee'][2]
    
    fig = go.Figure(data=[go.Pie(
        values=values,
        labels=labels,
        hole=0.65,
        marker=dict(
            colors=[main_color, '#E8E8E8'],
            line=dict(color='white', width=2)
        ),
        textinfo='label',
        textposition='inside',
        textfont=dict(size=9, color='white'),
        showlegend=False,
        direction="clockwise",
        sort=False,
        pull=[0, 0],
        rotation=90
    )])
    
    fig.add_annotation(
        text=f"{percentage:.1f}%",
        x=0.5, y=0.5,
        font=dict(size=16, color=main_color, family="Arial Black"),
        showarrow=False
    )
    
    fig.update_layout(
        title=dict(text=f"<b>{title}</b>", font=dict(size=11, color=COLORS['dark']), x=0.5),
        height=230,
        margin=dict(t=45, b=15, l=15, r=15),
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        font=dict(family="Segoe UI")
    )
    return fig

def create_gradient_production_gauge(production_rate, target, section_name):
    percentage_of_target = (production_rate / target * 100) if target > 0 else 0
    
    if percentage_of_target >= 100:
        gauge_colors = GRADIENT_COLORS['gauge_high']
        status_text = "Excellent"
        status_color = COLORS['success']
    elif percentage_of_target >= 85:
        gauge_colors = GRADIENT_COLORS['gauge_medium']
        status_text = "Good"
        status_color = COLORS['warning']
    else:
        gauge_colors = GRADIENT_COLORS['gauge_low']
        status_text = "Needs Improvement"
        status_color = COLORS['danger']
    
    fig = go.Figure()
    
    fig.add_trace(go.Indicator(
        mode="gauge+number+delta",
        value=production_rate,
        number={
            'suffix': f" T/H", 
            'font': {'size': 24, 'color': gauge_colors[0], 'family': "Arial Black"}
        },
        delta={
            'reference': target, 
            'relative': True, 
            'valueformat': '.1%',
            'font': {'size': 12, 'color': status_color},
            'position': "bottom"
        },
        gauge={
            'axis': {
                'range': [0, target * 1.5], 
                'tickwidth': 2, 
                'tickcolor': COLORS['dark'],
                'tickvals': [0, target * 0.5, target, target * 1.5],
                'ticktext': ['0', f'{target*0.5:.0f}', f'{target}', f'{target*1.5:.0f}'],
                'tickfont': {'size': 10}
            },
            'bar': {'color': gauge_colors[0], 'thickness': 0.3},
            'bgcolor': 'white',
            'borderwidth': 2,
            'bordercolor': COLORS['gray'],
            'steps': [
                {'range': [0, target * 0.7], 'color': '#FFE5E5'},
                {'range': [target * 0.7, target * 0.9], 'color': '#FFF5E5'},
                {'range': [target * 0.9, target * 1.1], 'color': '#E8F8E8'},
                {'range': [target * 1.1, target * 1.5], 'color': '#F0E8FF'}
            ],
            'threshold': {
                'line': {'color': status_color, 'width': 4},
                'thickness': 0.75,
                'value': target
            }
        },
        title={
            'text': f"<b>📊 Production Rate</b><br><span style='font-size:11px;color:{status_color}'>{status_text}</span>", 
            'font': {'size': 12}
        }
    ))
    
    fig.add_annotation(
        x=0.85, y=0.15,
        xref="paper", yref="paper",
        text=f"<b>Target</b><br>{target} T/H",
        showarrow=False,
        font=dict(size=10, color=COLORS['dark']),
        bgcolor="rgba(255,255,255,0.9)",
        bordercolor=gauge_colors[0],
        borderwidth=2,
        borderpad=4,
        align='center'
    )
    
    fig.update_layout(
        height=260,
        margin=dict(t=70, b=30, l=30, r=30),
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        font=dict(family="Segoe UI")
    )
    
    return fig

def create_kpi_card(section_name, dept_name, kpi_values, mtbf_value, production_rate, dept_icon, pri_target):
    card = dbc.Card([
        dbc.CardHeader(
            html.Div([
                html.Span(f"{dept_icon} {dept_name}", style={'fontSize': '16px', 'fontWeight': 'bold', 'color': COLORS['dark']}),
                html.Div(section_name, style={'fontSize': '11px', 'color': COLORS['gray']})
            ], style={'textAlign': 'center', 'borderBottom': f'3px solid {DEPARTMENT_STRUCTURE.get(dept_name, {}).get("color", COLORS["primary"])}'})
        ),
        dbc.CardBody([
            dbc.Row([
                dbc.Col([
                    dcc.Graph(
                        figure=create_gradient_doughnut_chart(
                            [kpi_values['NAI'], max(0, 100 - kpi_values['NAI'])],
                            ['NAI', 'Gap'],
                            f'NAI: {kpi_values["NAI"]:.1f}%',
                            GRADIENT_COLORS['nai']
                        ),
                        config={'displayModeBar': False}
                    )
                ], width=4),
                dbc.Col([
                    dcc.Graph(
                        figure=create_gradient_doughnut_chart(
                            [kpi_values['PRI'], max(0, 100 - kpi_values['PRI'])],
                            ['PRI', 'Gap'],
                            f'PRI: {kpi_values["PRI"]:.1f}%',
                            GRADIENT_COLORS['pri']
                        ),
                        config={'displayModeBar': False}
                    )
                ], width=4),
                dbc.Col([
                    dcc.Graph(
                        figure=create_gradient_doughnut_chart(
                            [kpi_values['OEE'], max(0, 100 - kpi_values['OEE'])],
                            ['OEE', 'Gap'],
                            f'OEE: {kpi_values["OEE"]:.1f}%',
                            GRADIENT_COLORS['oee']
                        ),
                        config={'displayModeBar': False}
                    )
                ], width=4),
            ]),
            
            html.Hr(style={'margin': '6px 0'}),
            
            dbc.Row([
                dbc.Col([
                    dcc.Graph(
                        figure=create_gradient_production_gauge(production_rate, pri_target, dept_name),
                        config={'displayModeBar': False}
                    )
                ], width=12)
            ]),
            
            dbc.Row([
                dbc.Col([
                    html.Div([
                        html.Div("⏱️ MTBF", style={'fontSize': '10px', 'color': COLORS['gray'], 'textAlign': 'center'}),
                        html.Div(f"{mtbf_value:.1f}", style={
                            'fontSize': '20px', 
                            'fontWeight': 'bold', 
                            'color': COLORS['primary'],
                            'textAlign': 'center'
                        }),
                        html.Div("hours", style={'fontSize': '9px', 'color': COLORS['gray'], 'textAlign': 'center'})
                    ], style={'padding': '6px', 'backgroundColor': '#f8f9fa', 'borderRadius': '8px'})
                ], width=6),
                dbc.Col([
                    html.Div([
                        html.Div("🎯 TARGET", style={'fontSize': '10px', 'color': COLORS['gray'], 'textAlign': 'center'}),
                        html.Div(f"{pri_target} T/H", style={
                            'fontSize': '18px', 
                            'fontWeight': 'bold', 
                            'color': COLORS['primary'],
                            'textAlign': 'center'
                        }),
                        html.Div("Production Rate", style={'fontSize': '9px', 'color': COLORS['gray'], 'textAlign': 'center'})
                    ], style={'padding': '6px', 'backgroundColor': '#f8f9fa', 'borderRadius': '8px'})
                ], width=6)
            ])
        ])
    ], style={'marginBottom': '15px', 'height': '100%', 'boxShadow': '0 2px 4px rgba(0,0,0,0.1)', 'borderRadius': '8px'})
    
    return card

def create_kpi_table(filtered_production):
    if filtered_production.empty:
        return html.Div("No data available for selected filters", style={'padding': '20px', 'textAlign': 'center'})
    
    sections = filtered_production['Section'].unique()
    kpi_cards = []
    
    for section in sections:
        section_data = filtered_production[filtered_production['Section'] == section]
        
        if section_data.empty:
            continue
        
        dept_name = section.split('|')[0] if '|' in section else section
        section_name = section.split('|')[1] if '|' in section else "Operations"
        
        dept_data = DEPARTMENT_STRUCTURE.get(dept_name)
        if dept_data is None:
            for key in DEPARTMENT_STRUCTURE.keys():
                if key in dept_name or dept_name in key:
                    dept_data = DEPARTMENT_STRUCTURE[key]
                    dept_name = key
                    break
        
        pri_target = dept_data.get('pri_target', 100) if dept_data else 100
        
        total_rh = section_data['R.H.'].sum() if 'R.H.' in section_data.columns else 0
        total_idle = section_data['Idele.T'].sum() if 'Idele.T' in section_data.columns else 0
        total_calen = section_data['Calen.T'].sum() if 'Calen.T' in section_data.columns else 0
        total_prod = section_data['Prod'].sum() if 'Prod' in section_data.columns else 0
        total_nof = section_data['NOF'].sum() if 'NOF' in section_data.columns else 0
        
        if total_rh == 0:
            total_th = total_prod / 1
        else:
            total_th = total_prod / total_rh
        
        production_rate = round(total_th, 1) if total_th > 0 else 0
        
        if total_calen > 0:
            nai = ((total_rh + total_idle) * 100 / total_calen)
            if nai > 100:
                nai = 100
            nai = round(nai, 1)
        else:
            nai = 0
        
        if pri_target > 0 and total_th > 0:
            pri = (total_th * 100) / pri_target
            pri = round(pri, 1)
        else:
            pri = 0
        
        oee = round((nai * pri) / 100, 1)
        
        if total_rh <= 0:
            mtbf = 0
        elif total_nof == 0:
            mtbf = round(total_rh / 1, 1)
        else:
            mtbf = round(total_rh / total_nof, 1)
        
        dept_icon = DEPARTMENT_STRUCTURE.get(dept_name, {}).get('icon', '📊')
        
        if nai == 0 and pri == 0 and oee == 0 and mtbf == 0 and production_rate == 0:
            continue
        
        kpi_values = {'NAI': nai, 'PRI': pri, 'OEE': oee}
        card = create_kpi_card(section_name, dept_name, kpi_values, mtbf, production_rate, dept_icon, pri_target)
        kpi_cards.append(dbc.Col(card, width=12, lg=6, xl=4, className='mb-3'))
    
    if not kpi_cards:
        return html.Div("No KPI data available for selected filters", style={'padding': '20px', 'textAlign': 'center'})
    
    return dbc.Row(kpi_cards, className='g-3')

def create_section_pie_charts(stoppage_df):
    """Create pie charts for each section showing stoppage categories"""
    if stoppage_df.empty or 'Section' not in stoppage_df.columns:
        fig = go.Figure()
        fig.update_layout(
            title="No Stoppage Data Available",
            height=400,
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)'
        )
        return fig
    
    sections = stoppage_df['Section'].unique()
    
    if len(sections) == 0:
        fig = go.Figure()
        fig.update_layout(title="No Sections with Stoppage Data", height=400)
        return fig
    
    num_sections = len(sections)
    rows = (num_sections + 1) // 2
    
    from plotly.subplots import make_subplots
    fig = make_subplots(
        rows=rows, cols=2,
        subplot_titles=[f"📊 {s.split('|')[0] if '|' in s else s}" for s in sections],
        specs=[[{'type': 'pie'}, {'type': 'pie'}] for _ in range(rows)],
        horizontal_spacing=0.15,
        vertical_spacing=0.12
    )
    
    colors_list = GRADIENT_COLORS['pie_default'] * (num_sections // len(GRADIENT_COLORS['pie_default']) + 1)
    
    for i, section in enumerate(sections):
        row = i // 2 + 1
        col = i % 2 + 1
        
        section_data = stoppage_df[stoppage_df['Section'] == section]
        category_summary = section_data.groupby('Failure Category')['Duration_Hours'].sum().reset_index()
        category_summary = category_summary[category_summary['Duration_Hours'] > 0]
        category_summary = category_summary.sort_values('Duration_Hours', ascending=False).head(8)
        
        if not category_summary.empty:
            fig.add_trace(
                go.Pie(
                    labels=category_summary['Failure Category'],
                    values=category_summary['Duration_Hours'],
                    hole=0.35,
                    marker=dict(colors=colors_list[:len(category_summary)], line=dict(color='white', width=2)),
                    textinfo='label+percent',
                    textposition='outside',
                    textfont=dict(size=9),
                    hovertemplate='<b>%{label}</b><br>Hours: %{value:.1f}<br>Percentage: %{percent}<extra></extra>',
                    showlegend=False
                ),
                row=row, col=col
            )
        else:
            fig.add_annotation(
                text="No data",
                x=0.5, y=0.5,
                xref=f"x{col if col>1 else ''}", yref=f"y{row if row>1 else ''}",
                showarrow=False,
                font=dict(size=12, color=COLORS['gray'])
            )
    
    fig.update_layout(
        title=dict(text="<b>Stoppage Trends by Section</b><br><span style='font-size:12px'>Downtime distribution per section</span>", 
                   font=dict(size=14, color=COLORS['dark']), x=0.5),
        height=350 * rows,
        showlegend=False,
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        font=dict(family="Segoe UI")
    )
    
    return fig

# ============================================================================
# DASH APPLICATION
# ============================================================================

app = Dash(__name__, external_stylesheets=[dbc.themes.BOOTSTRAP], suppress_callback_exceptions=True)
app.title = "Berber Cement - KPI Management System"

logo_encoded = encode_image(LOGO_PATH)

# ============================================================================
# UI COMPONENTS
# ============================================================================

header = html.Div([
    html.Div([
        html.Div([
            html.Img(src=logo_encoded, style={'height': '60px'}) if logo_encoded else html.Div(),
            html.Div([
                html.H1("Berber Cement Company Ltd", 
                       style={'color': COLORS['primary'], 'margin': '0', 'font-size': '28px', 'font-weight': 'bold'}),
                html.P("Production Department - KPI Management System",
                      style={'color': COLORS['secondary'], 'font-size': '14px', 'margin': '5px 0 0 0'})
            ], style={'display': 'inline-block', 'margin': '0 20px'}),
            html.Img(src=logo_encoded, style={'height': '60px'}) if logo_encoded else html.Div(),
        ], style={'display': 'flex', 'align-items': 'center', 'justify-content': 'center', 'flex-wrap': 'wrap'})
    ], style={'background': 'white', 'border-radius': '10px', 'padding': '15px', 'margin-bottom': '20px', 'box-shadow': '0 2px 4px rgba(0,0,0,0.1)'})
], style={'margin-bottom': '20px'})

production_tab = html.Div([
    html.H3("📊 Production Data Entry", style={'color': COLORS['primary'], 'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Month Selection", style={'backgroundColor': COLORS['primary'], 'color': 'white'}),
        dbc.CardBody([
            dbc.Row([
                dbc.Col([
                    html.Label("Year-Month:", style={'fontWeight': 'bold'}),
                    dcc.Dropdown(
                        id='prod_month_select',
                        options=[{'label': f'{y}-{m:02d}', 'value': f'{y}{m:02d}'} 
                                for y in range(2024, 2031) for m in range(1, 13)],
                        placeholder='Select Year-Month',
                        style={'width': '100%'}
                    )
                ], width=4),
                dbc.Col([html.Div(id='prod_month_status')], width=8)
            ])
        ])
    ], style={'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Add/Edit Production Record (Manual Entry)", style={'backgroundColor': COLORS['info'], 'color': 'white'}),
        dbc.CardBody([
            dbc.Row([
                dbc.Col([html.Label("Date"), dcc.DatePickerSingle(id='prod_date', display_format='DD-MMM-YYYY', style={'width': '100%'})], width=2),
                dbc.Col([html.Label("Section"), dcc.Dropdown(id='prod_section', options=get_section_options(), style={'width': '100%'})], width=3),
                dbc.Col([html.Label("R.H. (Hours)"), dcc.Input(id='prod_rh', type='number', className='form-control')], width=1.5),
                dbc.Col([html.Label("Idele.T (Hours)"), dcc.Input(id='prod_idle', type='number', className='form-control')], width=1.5),
                dbc.Col([html.Label("Calen.T (Hours)"), dcc.Input(id='prod_calen', type='number', value=24, className='form-control')], width=1.5),
                dbc.Col([html.Label("Prod (Tons)"), dcc.Input(id='prod_prod', type='number', className='form-control')], width=1.5),
                dbc.Col([html.Label("NOF"), dcc.Input(id='prod_nof', type='number', value=0, className='form-control')], width=1),
                dbc.Col([html.Label("T.H"), dcc.Input(id='prod_th', type='number', className='form-control')], width=1.5)
            ], className='mb-3'),
            dbc.Row([
                dbc.Col([
                    dbc.Button("➕ Add/Update", id='prod_add_btn', color='primary', className='me-2'),
                    dbc.Button("🗑️ Clear", id='prod_clear_btn', color='secondary'),
                    dbc.Button("🔄 Refresh", id='prod_refresh_btn', color='info', className='ms-2')
                ], width=12)
            ])
        ])
    ], style={'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Import from Excel File (Bulk Upload)", style={'backgroundColor': COLORS['success'], 'color': 'white'}),
        dbc.CardBody([
            dcc.Upload(id='prod_upload', children=html.Div(['📁 Drag and Drop or ', html.A('Select Excel File')]),
                      style={'width': '100%', 'height': '60px', 'lineHeight': '60px', 'borderWidth': '1px', 
                            'borderStyle': 'dashed', 'borderRadius': '5px', 'textAlign': 'center', 'marginBottom': '10px'}),
            html.Div([
                html.P("Excel file should have these columns:", style={'fontWeight': 'bold', 'marginBottom': '5px'}),
                html.Code("Date, Section, R.H., Idele.T, Calen.T, Prod, NOF", style={'backgroundColor': '#f0f0f0', 'padding': '5px'}),
                html.Br(),
                html.Small("Note: T.H column is optional - will be automatically calculated if missing")
            ], style={'marginTop': '10px', 'fontSize': '12px', 'color': COLORS['gray']}),
            html.Div(id='prod_upload_status', style={'marginTop': '10px'})
        ])
    ], style={'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Production Records (Auto-calculated KPIs)", style={'backgroundColor': COLORS['warning'], 'color': 'white'}),
        dbc.CardBody([
            html.Div(id='prod_table_container'),
            html.Br(),
            dbc.Button("💾 Save to Excel", id='prod_save_btn', color='success')
        ])
    ])
])

stoppage_tab = html.Div([
    html.H3("🛑 Stoppage Data Entry", style={'color': COLORS['primary'], 'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Month Selection", style={'backgroundColor': COLORS['primary'], 'color': 'white'}),
        dbc.CardBody([
            dbc.Row([
                dbc.Col([
                    html.Label("Year-Month:", style={'fontWeight': 'bold'}),
                    dcc.Dropdown(id='stop_month_select', 
                                options=[{'label': f'{y}-{m:02d}', 'value': f'{y}{m:02d}'} 
                                        for y in range(2024, 2031) for m in range(1, 13)],
                                placeholder='Select Year-Month', style={'width': '100%'})
                ], width=3),
                dbc.Col([html.Div(id='stop_month_status')], width=9)
            ]),
            dbc.Row([
                dbc.Col([
                    dbc.Button("📂 Load from Upload Path", id='stop_load_upload_btn', color='info', className='mt-2 me-2'),
                    dbc.Button("🔄 Refresh Data", id='stop_refresh_upload_btn', color='secondary', className='mt-2')
                ], width=12)
            ])
        ])
    ], style={'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Add/Edit Stoppage Record", style={'backgroundColor': COLORS['info'], 'color': 'white'}),
        dbc.CardBody([
            dbc.Row([
                dbc.Col([html.Label("Start Date"), dcc.DatePickerSingle(id='stop_start_date', display_format='DD-MMM-YYYY', style={'width': '100%'})], width=2),
                dbc.Col([html.Label("Start Time"), dcc.Input(id='stop_start_time', type='text', placeholder='HH:MM', className='form-control')], width=1.5),
                dbc.Col([html.Label("End Date"), dcc.DatePickerSingle(id='stop_end_date', display_format='DD-MMM-YYYY', style={'width': '100%'})], width=2),
                dbc.Col([html.Label("End Time"), dcc.Input(id='stop_end_time', type='text', placeholder='HH:MM', className='form-control')], width=1.5),
                dbc.Col([html.Label("Section"), dcc.Dropdown(id='stop_section', options=get_section_options(), style={'width': '100%'})], width=2),
            ], className='mb-3'),
            dbc.Row([
                dbc.Col([html.Label("Failure Category"), dcc.Dropdown(id='stop_category', options=[{'label': c, 'value': c} for c in get_all_failure_categories()], style={'width': '100%'})], width=3),
                dbc.Col([html.Label("New Category (Optional)"), dcc.Input(id='stop_new_category', type='text', placeholder='Add new category', className='form-control')], width=2),
                dbc.Col([html.Label("Downtime Reason"), dcc.Input(id='stop_reason', type='text', placeholder='Describe the reason', className='form-control')], width=4),
                dbc.Col([html.Label("Duration"), html.Div(id='stop_duration_display', style={'fontWeight': 'bold', 'marginTop': '8px'})], width=2)
            ], className='mb-3'),
            dbc.Row([
                dbc.Col([
                    dbc.Button("➕ Add/Update", id='stop_add_btn', color='primary', className='me-2'),
                    dbc.Button("🗑️ Clear", id='stop_clear_btn', color='secondary'),
                    dbc.Button("🔄 Refresh", id='stop_refresh_btn', color='info', className='ms-2')
                ], width=12)
            ])
        ])
    ], style={'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Import from Excel", style={'backgroundColor': COLORS['success'], 'color': 'white'}),
        dbc.CardBody([
            dcc.Upload(id='stop_upload', children=html.Div(['📁 Drag and Drop or ', html.A('Select Excel File')]),
                      style={'width': '100%', 'height': '60px', 'lineHeight': '60px', 'borderWidth': '1px',
                            'borderStyle': 'dashed', 'borderRadius': '5px', 'textAlign': 'center'}),
            html.Div(id='stop_upload_status', style={'marginTop': '10px'})
        ])
    ], style={'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Stoppage Records", style={'backgroundColor': COLORS['warning'], 'color': 'white'}),
        dbc.CardBody([
            html.Div(id='stop_table_container'),
            html.Br(),
            dbc.Button("💾 Save to Excel", id='stop_save_btn', color='success')
        ])
    ])
])

dashboard_tab = html.Div([
    html.H3("📈 KPI Dashboard", style={'color': COLORS['primary'], 'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Filter Controls", style={'backgroundColor': COLORS['primary'], 'color': 'white'}),
        dbc.CardBody([
            dbc.Row([
                dbc.Col([
                    html.Label("Year-Month:", style={'fontWeight': 'bold'}),
                    dcc.Dropdown(id='dashboard_month', 
                                options=[{'label': f'{y}-{m:02d}', 'value': f'{y}{m:02d}'} 
                                        for y in range(2024, 2031) for m in range(1, 13)],
                                placeholder='Select Month', style={'width': '100%'})
                ], width=3),
                dbc.Col([
                    html.Label("Day Filter:", style={'fontWeight': 'bold'}),
                    dcc.Dropdown(id='dashboard_day', placeholder='Select a specific day (optional)', style={'width': '100%'})
                ], width=3),
                dbc.Col([
                    html.Label("Section:", style={'fontWeight': 'bold'}),
                    dcc.Dropdown(id='dashboard_section', 
                                options=[{'label': 'All Sections', 'value': 'all'}] + get_section_options(),
                                value='all', style={'width': '100%'})
                ], width=3),
                dbc.Col([
                    html.Label("&nbsp;", style={'fontWeight': 'bold'}),
                    dbc.Button("🔍 Apply Filters", id='dashboard_refresh', color='info', className='w-100 mb-2'),
                    dbc.Button("🖨️ Print to PDF", id='dashboard_print_btn', color='success', className='w-100')
                ], width=3)
            ]),
            html.Div(id='dashboard_filter_status', style={'marginTop': '10px', 'fontSize': '14px', 'color': COLORS['info'], 'fontWeight': 'bold'})
        ])
    ], style={'marginBottom': '20px'}),
    
    # Dashboard content
    html.Div(id='dashboard_content', children=[
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader("KPI Summary - By Section", style={'backgroundColor': COLORS['primary'], 'color': 'white', 'textAlign': 'center'}),
                    dbc.CardBody([
                        html.Div(id='dashboard_kpi_cards')
                    ])
                ], style={'marginBottom': '20px'})
            ], width=12)
        ]),
        
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader("Stoppage Analysis", style={'backgroundColor': COLORS['secondary'], 'color': 'white'}),
                    dbc.CardBody([
                        dcc.Graph(id='dashboard_stoppage_chart', config={'displayModeBar': False})
                    ])
                ])
            ], width=12)
        ], className='mb-4'),
        
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader("KPI Trends Over Time", style={'backgroundColor': COLORS['primary'], 'color': 'white'}),
                    dbc.CardBody([
                        dcc.Graph(id='dashboard_trends_chart', config={'displayModeBar': False})
                    ])
                ])
            ], width=12)
        ], className='mb-4'),
        
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader("Stoppage Trends by Section - Pie Charts", style={'backgroundColor': COLORS['secondary'], 'color': 'white'}),
                    dbc.CardBody([
                        dcc.Graph(id='dashboard_stoppage_trends_chart', config={'displayModeBar': False})
                    ])
                ])
            ], width=12)
        ], className='mb-4'),
    ]),
    
    html.Div(id='dashboard_print_status', style={'marginTop': '20px', 'textAlign': 'center'}),
    dcc.Download(id='download-dashboard-pdf'),
    
    # Hidden store for current filter values
    dcc.Store(id='current_year_month'),
    dcc.Store(id='current_section'),
    dcc.Store(id='current_day')
])

monthly_report_tab = html.Div([
    html.H3("📈 Monthly KPI Report", style={'color': COLORS['primary'], 'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Generate Monthly Report", style={'backgroundColor': COLORS['primary'], 'color': 'white'}),
        dbc.CardBody([
            dbc.Row([
                dbc.Col([
                    html.Label("Month:", style={'fontWeight': 'bold'}),
                    dcc.Dropdown(id='report_month', options=[{'label': f'{m:02d}', 'value': m} for m in range(1, 13)], 
                                placeholder='Select Month', style={'width': '100%'})
                ], width=3),
                dbc.Col([
                    html.Label("Year:", style={'fontWeight': 'bold'}),
                    dcc.Dropdown(id='report_year', options=[{'label': str(y), 'value': y} for y in range(2024, 2031)],
                                placeholder='Select Year', style={'width': '100%'})
                ], width=3),
                dbc.Col([
                    html.Label("&nbsp;", style={'fontWeight': 'bold'}),
                    dbc.Button("📄 Generate Report", id='generate_report_btn', color='success', size='lg', className='w-100')
                ], width=6)
            ]),
            html.Div(id='report_status', style={'marginTop': '20px'}),
            html.Div(id='report_download_link', style={'marginTop': '10px', 'textAlign': 'center'})
        ])
    ], style={'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Manual KPI Entry (Mining, Energy & Quality)", style={'backgroundColor': COLORS['info'], 'color': 'white'}),
        dbc.CardBody([
            html.Div(id='manual_kpi_form')
        ])
    ])
])

daily_report_tab = html.Div([
    html.H3("📊 Daily Production Report", style={'color': COLORS['primary'], 'marginBottom': '20px'}),
    
    dbc.Card([
        dbc.CardHeader("Generate Daily Report", style={'backgroundColor': COLORS['primary'], 'color': 'white'}),
        dbc.CardBody([
            dbc.Row([
                dbc.Col([
                    html.Label("Month:", style={'fontWeight': 'bold'}),
                    dcc.DatePickerSingle(id='daily_month', display_format='YYYY-MM', style={'width': '100%'})
                ], width=3),
                dbc.Col([
                    html.Label("Date:", style={'fontWeight': 'bold'}),
                    dcc.DatePickerSingle(id='daily_date', display_format='DD-MMM-YYYY', style={'width': '100%'})
                ], width=3),
                dbc.Col([
                    html.Label("&nbsp;", style={'fontWeight': 'bold'}),
                    dbc.Button("📄 Generate Daily Report", id='generate_daily_btn', color='info', size='lg', className='w-100')
                ], width=6)
            ]),
            html.Div(id='daily_report_status', style={'marginTop': '20px'}),
            html.Div(id='daily_report_download', style={'marginTop': '10px', 'textAlign': 'center'})
        ])
    ])
])

app.layout = dbc.Container([
    header,
    dbc.Tabs([
        dbc.Tab(label="📊 Production Data", tab_id="production", children=production_tab),
        dbc.Tab(label="🛑 Stoppage Data", tab_id="stoppage", children=stoppage_tab),
        dbc.Tab(label="📈 Dashboard", tab_id="dashboard", children=dashboard_tab),
        dbc.Tab(label="📋 Monthly Report", tab_id="monthly", children=monthly_report_tab),
        dbc.Tab(label="📄 Daily Report", tab_id="daily", children=daily_report_tab)
    ], id='main_tabs', active_tab='dashboard'),
    html.Br(),
    html.Hr(),
    html.Footer([
        html.P(f"Last Updated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
               style={'textAlign': 'center', 'color': COLORS['gray'], 'fontSize': '12px'})
    ])
], fluid=True, style={'padding': '20px', 'fontFamily': 'Segoe UI', 'minHeight': '100vh', 'backgroundColor': '#f5f5f5'})

# ============================================================================
# DASHBOARD CALLBACK - UPDATED with store
# ============================================================================

@app.callback(
    [Output('dashboard_kpi_cards', 'children'),
     Output('dashboard_stoppage_chart', 'figure'),
     Output('dashboard_trends_chart', 'figure'),
     Output('dashboard_stoppage_trends_chart', 'figure'),
     Output('dashboard_filter_status', 'children'),
     Output('current_year_month', 'data'),
     Output('current_section', 'data'),
     Output('current_day', 'data')],
    [Input('dashboard_refresh', 'n_clicks'), 
     Input('dashboard_month', 'value'), 
     Input('dashboard_section', 'value'), 
     Input('dashboard_day', 'value')]
)
def update_dashboard(refresh, year_month, section_filter, day_filter):
    from plotly.subplots import make_subplots
    
    def empty_fig(title='No data available'):
        fig = go.Figure()
        fig.update_layout(title=title, height=350, paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)')
        return fig
    
    if not year_month:
        return (html.Div("Please select a month", style={'padding': '20px'}), 
                empty_fig(), empty_fig(), empty_fig(),
                "⚠️ Please select a month to begin",
                None, None, None)
    
    # Format filter display
    month_display = f"{year_month[:4]}-{year_month[4:]}"
    section_display = section_filter.split('|')[0] if section_filter and section_filter != 'all' else "All Sections"
    day_display = pd.to_datetime(day_filter).strftime('%d-%b-%Y') if day_filter and day_filter != 'all' else "All Days"
    
    filter_status = f"📅 Month: {month_display} | 🏭 Section: {section_display} | 📆 Day: {day_display}"
    
    # Load raw data
    raw_production = load_production_data(year_month)
    raw_stoppage = load_stoppage_data(year_month)
    
    if raw_production.empty and raw_stoppage.empty:
        return (html.Div("No data available for selected month", style={'padding': '20px'}), 
                empty_fig(), empty_fig(), empty_fig(), filter_status,
                year_month, section_filter, day_filter)
    
    # Apply filters
    filtered_production, filtered_stoppage = apply_filters(
        raw_production, raw_stoppage, section_filter, day_filter if day_filter != 'all' else None
    )
    
    # KPI Cards
    kpi_cards = create_kpi_table(filtered_production)
    
    # Stoppage Analysis Chart
    stoppage_fig = go.Figure()
    if not filtered_stoppage.empty:
        stoppage_summary = calculate_stoppage_summary(filtered_stoppage)
        categories = [cat for cat in stoppage_summary.keys() if stoppage_summary[cat]['hours'] > 0]
        if categories:
            hours = [stoppage_summary[cat]['hours'] for cat in categories]
            counts = [stoppage_summary[cat]['count'] for cat in categories]
            
            stoppage_fig.add_trace(go.Bar(
                name='Hours', 
                x=categories, 
                y=hours, 
                marker=dict(color=hours, colorscale='Reds', showscale=True, colorbar=dict(title="Hours", x=1.02, len=0.8)),
                text=[f"{h:.1f}h" for h in hours], 
                textposition='auto',
                hovertemplate='<b>%{x}</b><br>Hours: %{y:.1f}<extra></extra>'
            ))
            stoppage_fig.add_trace(go.Bar(
                name='Events', 
                x=categories, 
                y=counts, 
                marker_color=COLORS['warning'], 
                yaxis='y2', 
                text=[str(c) for c in counts], 
                textposition='auto'
            ))
            stoppage_fig.update_layout(
                title=f'Stoppage Analysis ({len(filtered_stoppage)} records)', 
                height=350, 
                yaxis=dict(title='Hours', gridcolor='#E8E8E8'), 
                yaxis2=dict(title='Events', overlaying='y', side='right', gridcolor='#E8E8E8'), 
                paper_bgcolor='rgba(0,0,0,0)', 
                plot_bgcolor='rgba(0,0,0,0)',
                barmode='group'
            )
        else:
            stoppage_fig.update_layout(title='No stoppage categories with data', height=350)
    else:
        stoppage_fig.update_layout(title='No stoppage data for selected filters', height=350)
    
    # KPI Trends Chart
    trends_fig = empty_fig('No production data')
    if not raw_production.empty:
        trends_data = raw_production.copy()
        if section_filter and section_filter != 'all':
            trends_data['Section_clean'] = trends_data['Section'].astype(str).str.strip()
            trends_data = trends_data[trends_data['Section_clean'] == str(section_filter).strip()]
            if 'Section_clean' in trends_data.columns:
                trends_data = trends_data.drop(columns=['Section_clean'])
        if not trends_data.empty:
            trends_data = calculate_kpis(trends_data)
            daily_agg = trends_data.groupby(trends_data['Date'].dt.date).agg({
                'PRI': lambda x: x.mean() if not x.empty else None,
                'NAI': lambda x: x.mean() if not x.empty else None,
                'OEE': lambda x: x.mean() if not x.empty else None
            }).reset_index()
            daily_agg.columns = ['Date', 'PRI', 'NAI', 'OEE']
            daily_agg = daily_agg.dropna(subset=['NAI', 'PRI', 'OEE'], how='all')
            
            if not daily_agg.empty:
                trends_fig = go.Figure()
                for col, color in [('NAI', GRADIENT_COLORS['nai'][0]), ('PRI', GRADIENT_COLORS['pri'][0]), ('OEE', GRADIENT_COLORS['oee'][0])]:
                    data = daily_agg[['Date', col]].dropna()
                    if not data.empty:
                        trends_fig.add_trace(go.Scatter(
                            x=data['Date'], y=data[col],
                            mode='lines+markers', name=col,
                            line=dict(width=2.5, color=color, shape='spline', smoothing=1.3),
                            marker=dict(size=6, color=color, symbol='circle', line=dict(width=1, color='white'))
                        ))
                trends_fig.update_layout(
                    title='KPI Trends - Daily Performance',
                    xaxis_title='Date', yaxis_title='Value (%)', height=350,
                    hovermode='x unified', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                    xaxis=dict(showgrid=True, gridcolor='#E8E8E8', tickangle=-45, tickformat='%d-%b'),
                    yaxis=dict(showgrid=True, gridcolor='#E8E8E8', zeroline=True, zerolinecolor='#CCCCCC'),
                    legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='center', x=0.5)
                )
                if section_filter and section_filter != 'all':
                    trends_fig.update_layout(title=f'KPI Trends - {section_filter.split("|")[0]}')
            else:
                trends_fig = empty_fig('No trend data available')
    
    # Stoppage Pie Charts
    pie_fig = create_section_pie_charts(filtered_stoppage if not filtered_stoppage.empty else raw_stoppage)
    
    # Update the title to reflect filters
    if section_filter and section_filter != 'all':
        pie_fig.update_layout(title=f"Stoppage Trends by Section - {section_filter.split('|')[0]}")
    if day_filter and day_filter != 'all':
        trends_fig.update_layout(title=f"KPI Trends - {pd.to_datetime(day_filter).strftime('%d-%b-%Y')}")
    
    return (kpi_cards, stoppage_fig, trends_fig, pie_fig, filter_status,
            year_month, section_filter, day_filter)

# ============================================================================
# PRODUCTION TABLE DISPLAY CALLBACK
# ============================================================================

@app.callback(
    Output('prod_table_container', 'children'),
    [Input('prod_refresh_btn', 'n_clicks'), 
     Input('prod_month_select', 'value'),
     Input('prod_add_btn', 'n_clicks'),
     Input('prod_clear_btn', 'n_clicks'),
     Input('prod_upload', 'contents')]
)
def display_production_table(refresh, year_month, add, clear, upload):
    if not year_month:
        return html.Div("Please select a month", style={'padding': '20px', 'textAlign': 'center'})
    
    df = load_production_data(year_month)
    if df.empty:
        return html.Div(f"No data for {year_month}", style={'padding': '20px', 'textAlign': 'center', 'color': COLORS['gray']})
    
    display_df = df.copy()
    
    if 'Date' in display_df.columns:
        display_df['Date'] = display_df['Date'].dt.strftime('%d-%b-%Y')
    
    columns = ['Date', 'Section', 'R.H.', 'Idele.T', 'Calen.T', 'Prod', 'NOF', 'T.H', 'NAI', 'PRI', 'OEE', 'MTBF']
    available = [c for c in columns if c in display_df.columns]
    display_df = display_df[available]
    
    for col in display_df.columns:
        if col == 'NAI':
            display_df[col] = display_df[col].apply(lambda x: f"{x:.1f}" if pd.notna(x) and x >= 0 else "-")
        elif col == 'PRI':
            display_df[col] = display_df[col].apply(lambda x: f"{x:.1f}" if pd.notna(x) and x >= 0 else "-")
        elif col == 'OEE':
            display_df[col] = display_df[col].apply(lambda x: f"{x:.1f}" if pd.notna(x) and x >= 0 else "-")
        elif col == 'MTBF':
            display_df[col] = display_df[col].apply(lambda x: f"{x:.1f}" if pd.notna(x) and x > 0 else "-")
        elif col == 'Prod':
            display_df[col] = display_df[col].apply(lambda x: f"{x:,.0f}" if pd.notna(x) else "-")
        elif col in ['R.H.', 'Idele.T', 'Calen.T', 'T.H']:
            display_df[col] = display_df[col].apply(lambda x: f"{x:.1f}" if pd.notna(x) else "-")
    
    table = dash_table.DataTable(
        columns=[{"name": c, "id": c} for c in display_df.columns],
        data=display_df.to_dict('records'),
        style_table={'overflowX': 'auto', 'maxHeight': '500px'},
        style_cell={'textAlign': 'center', 'padding': '8px', 'fontSize': '12px', 'fontFamily': 'Segoe UI'},
        style_header={'backgroundColor': COLORS['primary'], 'color': 'white', 'fontWeight': 'bold', 'textAlign': 'center'},
        page_size=15, sort_action='native', filter_action='native'
    )
    return table

# ============================================================================
# PDF PRINT CALLBACK - Respects all filters
# ============================================================================

@app.callback(
    Output('download-dashboard-pdf', 'data'),
    [Input('dashboard_print_btn', 'n_clicks'),
     Input('current_year_month', 'data'),
     Input('current_section', 'data'),
     Input('current_day', 'data'),
     Input('dashboard_filter_status', 'children')],
    prevent_initial_call=True
)
def print_dashboard_pdf(n_clicks, year_month, section_filter, day_filter, filter_status):
    if not n_clicks:
        return None
    
    try:
        # Get current filter values
        current_year_month = year_month if year_month else "Not selected"
        current_section = section_filter if section_filter else "all"
        current_day = day_filter if day_filter else "all"
        
        # Format for display
        if current_year_month and current_year_month != "Not selected":
            month_display = f"{current_year_month[:4]}-{current_year_month[4:]}"
        else:
            month_display = "Not selected"
        
        section_display = "All Sections"
        if current_section and current_section != "all":
            section_display = current_section.split('|')[0] if '|' in current_section else current_section
        
        day_display = "All Days"
        if current_day and current_day != "all":
            day_display = pd.to_datetime(current_day).strftime('%d-%b-%Y')
        
        # Load data based on filters
        if current_year_month and current_year_month != "Not selected":
            raw_production = load_production_data(current_year_month)
            raw_stoppage = load_stoppage_data(current_year_month)
            
            filtered_production, filtered_stoppage = apply_filters(
                raw_production, raw_stoppage, 
                current_section if current_section != "all" else None,
                current_day if current_day != "all" else None
            )
            
            # Generate KPI summary text for PDF
            kpi_summary_html = ""
            if not filtered_production.empty:
                sections = filtered_production['Section'].unique()
                for section in sections:
                    section_data = filtered_production[filtered_production['Section'] == section]
                    dept_name = section.split('|')[0] if '|' in section else section
                    
                    total_rh = section_data['R.H.'].sum()
                    total_idle = section_data['Idele.T'].sum()
                    total_calen = section_data['Calen.T'].sum()
                    total_prod = section_data['Prod'].sum()
                    total_nof = section_data['NOF'].sum()
                    
                    if total_rh == 0:
                        total_th = total_prod / 1
                    else:
                        total_th = total_prod / total_rh
                    
                    dept_data = DEPARTMENT_STRUCTURE.get(dept_name)
                    pri_target = dept_data.get('pri_target', 100) if dept_data else 100
                    
                    if total_calen > 0:
                        nai = ((total_rh + total_idle) * 100 / total_calen)
                        nai = round(min(nai, 100), 1)
                    else:
                        nai = 0
                    
                    if pri_target > 0 and total_th > 0:
                        pri = round((total_th * 100) / pri_target, 1)
                    else:
                        pri = 0
                    
                    oee = round((nai * pri) / 100, 1)
                    
                    if total_rh <= 0:
                        mtbf = 0
                    elif total_nof == 0:
                        mtbf = round(total_rh / 1, 1)
                    else:
                        mtbf = round(total_rh / total_nof, 1)
                    
                    kpi_summary_html += f"""
                    <div class="kpi-summary-item">
                        <h4>{dept_name}</h4>
                        <table class="kpi-table">
                            <tr><td>NAI:</td><td><strong>{nai}%</strong></td><td>PRI:</td><td><strong>{pri}%</strong></td></tr>
                            <tr><td>OEE:</td><td><strong>{oee}%</strong></td><td>MTBF:</td><td><strong>{mtbf} hours</strong></td></tr>
                            <tr><td>Production Rate:</td><td colspan="3"><strong>{total_th:.1f} T/H</strong> (Target: {pri_target} T/H)</td></tr>
                        </table>
                    </div>
                    """
            
            # Stoppage summary
            stoppage_summary_html = ""
            if not filtered_stoppage.empty:
                stoppage_summary = calculate_stoppage_summary(filtered_stoppage)
                categories = [cat for cat in stoppage_summary.keys() if stoppage_summary[cat]['hours'] > 0]
                if categories:
                    stoppage_summary_html = '<table class="data-table"><thead><tr><th>Category</th><th>Hours</th><th>Events</th></tr></thead><tbody>'
                    for cat in categories:
                        stoppage_summary_html += f'<tr><td>{cat}</td><td>{stoppage_summary[cat]["hours"]:.1f}</td><td>{stoppage_summary[cat]["count"]}</td></tr>'
                    stoppage_summary_html += '</tbody></table>'
                else:
                    stoppage_summary_html = "<p>No stoppage data for selected filters</p>"
            else:
                stoppage_summary_html = "<p>No stoppage data for selected filters</p>"
            
        else:
            kpi_summary_html = "<p>Please select a month to view KPI data</p>"
            stoppage_summary_html = "<p>Please select a month to view stoppage data</p>"
        
        # Generate HTML content for PDF
        html_content = f"""
        <!DOCTYPE html>
        <html>
        <head>
            <title>Berber Cement - KPI Dashboard Report</title>
            <meta charset="UTF-8">
            <style>
                @page {{
                    size: A4 landscape;
                    margin: 15mm;
                }}
                body {{
                    font-family: 'Segoe UI', 'Arial', sans-serif;
                    margin: 0;
                    padding: 20px;
                    background-color: #f5f5f5;
                }}
                .report-container {{
                    max-width: 1200px;
                    margin: 0 auto;
                    background: white;
                    border-radius: 12px;
                    overflow: hidden;
                    box-shadow: 0 4px 20px rgba(0,0,0,0.1);
                }}
                .header {{
                    background: linear-gradient(135deg, #0F4C5C 0%, #1A6B7A 100%);
                    color: white;
                    padding: 25px;
                    text-align: center;
                }}
                .header h1 {{
                    margin: 0;
                    font-size: 26px;
                }}
                .header p {{
                    margin: 8px 0 0;
                    font-size: 12px;
                    opacity: 0.9;
                }}
                .filter-section {{
                    background: #f0f7f9;
                    padding: 15px 20px;
                    margin: 15px;
                    border-radius: 8px;
                    border-left: 4px solid #E63946;
                }}
                .filter-title {{
                    font-weight: bold;
                    color: #0F4C5C;
                    margin-bottom: 8px;
                    font-size: 14px;
                }}
                .filter-values {{
                    color: #555;
                    font-size: 13px;
                }}
                .section-card {{
                    margin: 15px;
                    border-radius: 8px;
                    overflow: hidden;
                    page-break-inside: avoid;
                }}
                .section-header {{
                    background: #0F4C5C;
                    color: white;
                    padding: 12px 20px;
                    font-size: 16px;
                    font-weight: bold;
                }}
                .section-content {{
                    padding: 15px;
                    background: white;
                }}
                .kpi-grid {{
                    display: grid;
                    grid-template-columns: repeat(auto-fit, minmax(350px, 1fr));
                    gap: 15px;
                }}
                .kpi-summary-item {{
                    background: #f8f9fa;
                    border-radius: 8px;
                    padding: 12px;
                    border: 1px solid #e0e0e0;
                }}
                .kpi-summary-item h4 {{
                    margin: 0 0 10px;
                    color: #0F4C5C;
                    border-bottom: 2px solid #E63946;
                    padding-bottom: 5px;
                }}
                .kpi-table {{
                    width: 100%;
                    font-size: 12px;
                }}
                .kpi-table td {{
                    padding: 5px;
                }}
                .data-table {{
                    width: 100%;
                    border-collapse: collapse;
                    font-size: 12px;
                }}
                .data-table th, .data-table td {{
                    border: 1px solid #ddd;
                    padding: 8px;
                    text-align: left;
                }}
                .data-table th {{
                    background: #0F4C5C;
                    color: white;
                }}
                .footer {{
                    background: #2C3E50;
                    color: white;
                    text-align: center;
                    padding: 12px;
                    font-size: 10px;
                }}
                .print-button {{
                    display: block;
                    width: 200px;
                    margin: 20px auto;
                    padding: 10px 20px;
                    background: #27AE60;
                    color: white;
                    text-align: center;
                    border: none;
                    border-radius: 6px;
                    font-weight: bold;
                    cursor: pointer;
                }}
                @media print {{
                    body {{
                        background: white;
                        padding: 0;
                    }}
                    .no-print {{
                        display: none;
                    }}
                    .report-container {{
                        box-shadow: none;
                        margin: 0;
                    }}
                }}
            </style>
        </head>
        <body>
            <div class="report-container">
                <div class="header">
                    <h1>🏭 Berber Cement Company Ltd</h1>
                    <p>Production Department - KPI Dashboard Report</p>
                    <p>Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
                </div>
                
                <div class="filter-section">
                    <div class="filter-title">📊 Applied Filters</div>
                    <div class="filter-values">
                        • Month: {month_display}<br>
                        • Section: {section_display}<br>
                        • Day: {day_display}
                    </div>
                </div>
                
                <div class="section-card">
                    <div class="section-header">📈 KPI Summary - By Section</div>
                    <div class="section-content">
                        <div class="kpi-grid">
                            {kpi_summary_html if kpi_summary_html else '<p>No KPI data available for selected filters</p>'}
                        </div>
                    </div>
                </div>
                
                <div class="section-card">
                    <div class="section-header">🛑 Stoppage Analysis</div>
                    <div class="section-content">
                        {stoppage_summary_html}
                    </div>
                </div>
                
                <div class="footer">
                    <p>Berber Cement Company Ltd - KPI Management System</p>
                    <p>This report reflects data based on the selected filters above</p>
                </div>
            </div>
            
            <div class="no-print" style="text-align: center; margin: 20px;">
                <button onclick="window.print()" class="print-button">
                    🖨️ Print / Save as PDF
                </button>
                <p style="margin-top: 12px; color: #7F8C8D; font-size: 11px;">
                    Click above, then select "Save as PDF" as the destination.<br>
                    For best results, set orientation to Landscape and margins to Minimum.
                </p>
            </div>
        </body>
        </html>
        """
        
        # Save and open HTML
        temp_html = tempfile.NamedTemporaryFile(delete=False, suffix='.html', mode='w', encoding='utf-8')
        temp_html.write(html_content)
        temp_html.close()
        
        webbrowser.open(f'file://{temp_html.name}')
        
        return dcc.send_file(temp_html.name, filename=f"Dashboard_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html")
        
    except Exception as e:
        print(f"PDF generation error: {e}")
        return None

# ============================================================================
# OTHER CALLBACK FUNCTIONS
# ============================================================================

@app.callback(
    Output('prod_calen', 'value'),
    Input('prod_section', 'value')
)
def update_calendar(section):
    if section:
        dept = section.split('|')[0]
        return SECTION_CALENDAR_HOURS.get(dept, 24)
    return 24

@app.callback(
    Output('prod_th', 'value'),
    [Input('prod_prod', 'value'), Input('prod_rh', 'value')]
)
def calculate_th(prod, rh):
    if prod and rh is not None and rh > 0:
        return round(prod / rh, 2)
    elif prod and rh == 0:
        return round(prod, 2)
    return None

@app.callback(
    Output('stop_duration_display', 'children'),
    [Input('stop_start_date', 'date'), Input('stop_start_time', 'value'),
     Input('stop_end_date', 'date'), Input('stop_end_time', 'value')]
)
def update_duration_display(start_date, start_time, end_date, end_time):
    if not all([start_date, start_time, end_date, end_time]):
        return "Duration: -"
    days, hours, error = calculate_duration_from_strings(start_date, start_time, end_date, end_time)
    if error:
        return f"⚠️ {error}"
    if days > 0:
        return f"Duration: {days} day(s), {hours - (days * 24):.1f} hours"
    else:
        return f"Duration: {hours:.1f} hours"

@app.callback(
    Output('stop_category', 'options'),
    [Input('stop_new_category', 'value')]
)
def update_category_options(new_category):
    all_categories = get_all_failure_categories()
    options = [{'label': c, 'value': c} for c in all_categories]
    if new_category and new_category.strip():
        new_cat = new_category.strip()
        if new_cat not in all_categories:
            options.append({'label': f"{new_cat} (NEW)", 'value': new_cat})
    return options

@app.callback(
    [Output('prod_month_status', 'children'), Output('prod_date', 'date'), Output('prod_section', 'value'),
     Output('prod_rh', 'value'), Output('prod_idle', 'value'), Output('prod_prod', 'value'),
     Output('prod_nof', 'value')],
    [Input('prod_add_btn', 'n_clicks'), Input('prod_clear_btn', 'n_clicks')],
    [State('prod_month_select', 'value'), State('prod_date', 'date'), State('prod_section', 'value'),
     State('prod_rh', 'value'), State('prod_idle', 'value'), State('prod_calen', 'value'),
     State('prod_prod', 'value'), State('prod_nof', 'value'), State('prod_th', 'value')],
    prevent_initial_call=True
)
def add_production(add_clicks, clear_clicks, year_month, date, section, rh, idle, calen, prod, nof, th):
    ctx = callback_context
    trigger = ctx.triggered[0]['prop_id'].split('.')[0] if ctx.triggered else None
    
    if trigger == 'prod_clear_btn':
        return html.Div("Form cleared", style={'color': COLORS['info']}), None, None, None, None, None, 0
    
    if trigger == 'prod_add_btn' and add_clicks:
        if not year_month:
            return html.Div("Select month first", style={'color': COLORS['danger']}), None, None, None, None, None, 0
        
        if not date:
            return html.Div("Please select a date", style={'color': COLORS['danger']}), None, None, None, None, None, 0
        if not section:
            return html.Div("Please select a section", style={'color': COLORS['danger']}), None, None, None, None, None, 0
        if rh is None or rh == '':
            return html.Div("Please enter Running Hours (R.H.)", style={'color': COLORS['danger']}), None, None, None, None, None, 0
        if idle is None or idle == '':
            return html.Div("Please enter Idle Time (Idele.T)", style={'color': COLORS['danger']}), None, None, None, None, None, 0
        if calen is None or calen == '':
            return html.Div("Please enter Calendar Time (Calen.T)", style={'color': COLORS['danger']}), None, None, None, None, None, 0
        if prod is None or prod == '':
            return html.Div("Please enter Production (Prod)", style={'color': COLORS['danger']}), None, None, None, None, None, 0
        if nof is None or nof == '':
            return html.Div("Please enter Number of Failures (NOF)", style={'color': COLORS['danger']}), None, None, None, None, None, 0
        
        rh_val = float(rh)
        prod_val = float(prod)
        if th is None or th == 0:
            if rh_val > 0:
                th_calc = prod_val / rh_val
            else:
                th_calc = prod_val / 1
        else:
            th_calc = float(th)
        
        new_record = pd.DataFrame([{
            'Date': datetime.strptime(date, '%Y-%m-%d'), 
            'Section': str(section).strip(),
            'R.H.': float(rh), 
            'Idele.T': float(idle), 
            'Calen.T': float(calen),
            'Prod': float(prod), 
            'NOF': int(nof), 
            'T.H': float(th_calc)
        }])
        
        existing = load_production_data(year_month)
        if not existing.empty:
            existing['Date'] = pd.to_datetime(existing['Date'])
            existing['Section'] = existing['Section'].astype(str).str.strip()
            mask = (existing['Date'] == new_record['Date'].iloc[0]) & (existing['Section'] == str(section).strip())
            if mask.any():
                for col in ['NAI', 'PRI', 'OEE', 'MTBF']:
                    if col in existing.columns:
                        existing = existing.drop(columns=[col])
                existing.loc[mask, new_record.columns] = new_record.values[0]
                msg = "Record updated"
            else:
                existing = pd.concat([existing, new_record], ignore_index=True)
                msg = "Record added"
            save_production_data(existing, year_month)
        else:
            save_production_data(new_record, year_month)
            msg = "Record added"
        
        return html.Div(msg, style={'color': COLORS['success']}), None, None, None, None, None, 0
    
    return "", None, None, None, None, None, 0

@app.callback(
    Output('prod_month_status', 'children', allow_duplicate=True),
    Input('prod_save_btn', 'n_clicks'), State('prod_month_select', 'value'),
    prevent_initial_call=True
)
def save_production(save, year_month):
    if save and year_month:
        df = load_production_data(year_month)
        if not df.empty:
            success = save_production_data(df, year_month)
            if success:
                return html.Div(f"✅ Saved successfully", style={'color': COLORS['success']})
            else:
                return html.Div(f"⚠️ Could not save.", style={'color': COLORS['warning']})
        return html.Div("⚠️ No data to save", style={'color': COLORS['warning']})
    return ""

@app.callback(
    Output('prod_upload_status', 'children'),
    Input('prod_upload', 'contents'), State('prod_upload', 'filename'), State('prod_month_select', 'value')
)
def upload_production(content, filename, year_month):
    if not content or not year_month:
        return ""
    try:
        content_type, cs = content.split(',')
        decoded = base64.b64decode(cs)
        df = pd.read_excel(io.BytesIO(decoded))
        
        required_cols = ['Date', 'Section', 'R.H.', 'Idele.T', 'Calen.T', 'Prod', 'NOF']
        if all(c in df.columns for c in required_cols):
            df['Date'] = pd.to_datetime(df['Date'])
            df['Section'] = df['Section'].astype(str).str.strip()
            
            if 'T.H' not in df.columns:
                df['T.H'] = 0
            
            for idx in df.index:
                rh_val = df.loc[idx, 'R.H.']
                prod_val = df.loc[idx, 'Prod']
                th_val = df.loc[idx, 'T.H']
                if th_val == 0 or pd.isna(th_val):
                    if rh_val > 0:
                        df.loc[idx, 'T.H'] = prod_val / rh_val
                    else:
                        df.loc[idx, 'T.H'] = prod_val / 1
            
            for col in ['R.H.', 'Idele.T', 'Calen.T', 'Prod', 'NOF', 'T.H']:
                if col in df.columns:
                    df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
            
            existing = load_production_data(year_month)
            
            if not existing.empty:
                existing['Section'] = existing['Section'].astype(str).str.strip()
                combined = pd.concat([existing, df], ignore_index=True)
                combined = combined.drop_duplicates(subset=['Date', 'Section'], keep='last')
                save_production_data(combined, year_month)
            else:
                save_production_data(df, year_month)
            
            return html.Div(f"✅ Imported {len(df)} records", style={'color': COLORS['success']})
        
        return html.Div(f"❌ Missing columns. Required: {', '.join(required_cols)}", style={'color': COLORS['danger']})
    except Exception as e:
        return html.Div(f"❌ Error: {str(e)}", style={'color': COLORS['danger']})

@app.callback(
    Output('stop_table_container', 'children', allow_duplicate=True),
    [Input('stop_refresh_btn', 'n_clicks'), Input('stop_month_select', 'value'), Input('stop_refresh_upload_btn', 'n_clicks')],
    prevent_initial_call=True
)
def display_stoppage(refresh, year_month, refresh_upload):
    if not year_month:
        return html.Div("Please select a month", style={'padding': '20px', 'textAlign': 'center'})
    df = load_stoppage_data(year_month)
    return create_stoppage_table(df)

@app.callback(
    Output('stop_month_status', 'children'),
    Input('stop_load_upload_btn', 'n_clicks'), State('stop_month_select', 'value'),
    prevent_initial_call=True
)
def load_upload_stoppage(n_clicks, year_month):
    if not n_clicks or not year_month:
        return html.Div("Please select a month first", style={'color': COLORS['warning']})
    success, message = load_initial_stoppage_data(year_month)
    if success:
        return html.Div(f"✅ {message}", style={'color': COLORS['success']})
    else:
        return html.Div(f"⚠️ {message}", style={'color': COLORS['warning']})

@app.callback(
    [Output('stop_month_status', 'children', allow_duplicate=True),
     Output('stop_start_date', 'date'), Output('stop_start_time', 'value'),
     Output('stop_end_date', 'date'), Output('stop_end_time', 'value'),
     Output('stop_section', 'value'), Output('stop_category', 'value'),
     Output('stop_new_category', 'value'), Output('stop_reason', 'value'),
     Output('stop_table_container', 'children', allow_duplicate=True)],
    [Input('stop_add_btn', 'n_clicks'), Input('stop_clear_btn', 'n_clicks')],
    [State('stop_month_select', 'value'), State('stop_start_date', 'date'), State('stop_start_time', 'value'),
     State('stop_end_date', 'date'), State('stop_end_time', 'value'), State('stop_section', 'value'),
     State('stop_category', 'value'), State('stop_new_category', 'value'), State('stop_reason', 'value')],
    prevent_initial_call=True
)
def add_stoppage(add_clicks, clear_clicks, year_month, start_date, start_time, end_date, end_time, 
                 section, category, new_category, reason):
    ctx = callback_context
    trigger = ctx.triggered[0]['prop_id'].split('.')[0] if ctx.triggered else None
    
    if trigger == 'stop_clear_btn':
        return (html.Div("Form cleared", style={'color': COLORS['info']}), 
                None, None, None, None, None, None, None, None, dash.no_update)
    
    if trigger == 'stop_add_btn' and add_clicks:
        if not year_month:
            return (html.Div("Select month first", style={'color': COLORS['danger']}), 
                    None, None, None, None, None, None, None, None, dash.no_update)
        
        missing_fields = []
        if not start_date: missing_fields.append("Start Date")
        if not start_time: missing_fields.append("Start Time")
        if not end_date: missing_fields.append("End Date")
        if not end_time: missing_fields.append("End Time")
        if not section: missing_fields.append("Section")
        
        if missing_fields:
            return (html.Div(f"Fill required fields: {', '.join(missing_fields)}", 
                           style={'color': COLORS['danger']}), 
                    None, None, None, None, None, None, None, None, dash.no_update)
        
        final_category = category
        if new_category and new_category.strip():
            final_category = new_category.strip()
            save_custom_category(final_category)
        
        if not final_category:
            return (html.Div("Please select or enter a failure category", style={'color': COLORS['danger']}), 
                    None, None, None, None, None, None, None, None, dash.no_update)
        
        if not reason:
            return (html.Div("Please enter downtime reason", style={'color': COLORS['danger']}), 
                    None, None, None, None, None, None, None, None, dash.no_update)
        
        days, hours, error = calculate_duration_from_strings(start_date, start_time, end_date, end_time)
        
        if error:
            return (html.Div(f"❌ {error}", style={'color': COLORS['danger']}), 
                    None, None, None, None, None, None, None, None, dash.no_update)
        
        try:
            start_datetime = datetime.strptime(f"{start_date} {start_time}", '%Y-%m-%d %H:%M')
            end_datetime = datetime.strptime(f"{end_date} {end_time}", '%Y-%m-%d %H:%M')
            record_date = start_datetime.date()
            
            new_record = pd.DataFrame([{
                'Date': record_date,
                'Start_DateTime': start_datetime, 'End_DateTime': end_datetime,
                'Start_Time': start_time, 'End_Time': end_time,
                'Duration_Days': days, 'Duration_Hours': hours,
                'Section': str(section).strip(),
                'Failure Category': final_category, 'Downtime Reason': reason
            }])
            
            existing = load_stoppage_data(year_month)
            if not existing.empty:
                existing['Section'] = existing['Section'].astype(str).str.strip()
                existing = pd.concat([existing, new_record], ignore_index=True)
            else:
                existing = new_record
            
            save_stoppage_data(existing, year_month)
            df = load_stoppage_data(year_month)
            table = create_stoppage_table(df)
            
            duration_msg = f"{hours:.1f} hours"
            if days > 0:
                duration_msg = f"{days} day(s), {hours - (days * 24):.1f} hours"
            
            return (html.Div(f"✅ Record added - Duration: {duration_msg}", style={'color': COLORS['success']}), 
                    None, None, None, None, None, None, None, None, table)
            
        except Exception as e:
            return (html.Div(f"❌ Error: {str(e)}", style={'color': COLORS['danger']}), 
                    None, None, None, None, None, None, None, None, dash.no_update)
    
    return ("", None, None, None, None, None, None, None, None, dash.no_update)

@app.callback(
    Output('stop_month_status', 'children', allow_duplicate=True),
    Input('stop_save_btn', 'n_clicks'), State('stop_month_select', 'value'),
    prevent_initial_call=True
)
def save_stoppage_data_callback(save, year_month):
    if save and year_month:
        df = load_stoppage_data(year_month)
        if not df.empty:
            if 'Start_DateTime' in df.columns and 'End_DateTime' in df.columns:
                df['Duration_Hours'] = (df['End_DateTime'] - df['Start_DateTime']).dt.total_seconds() / 3600
                df['Duration_Days'] = df['Duration_Hours'] // 24
                success = save_stoppage_data(df, year_month)
                if success:
                    return html.Div(f"✅ Saved successfully", style={'color': COLORS['success']})
                else:
                    return html.Div(f"⚠️ Could not save.", style={'color': COLORS['warning']})
        return html.Div("⚠️ No data to save", style={'color': COLORS['warning']})
    return ""

@app.callback(
    Output('stop_upload_status', 'children'),
    Input('stop_upload', 'contents'), State('stop_upload', 'filename'), State('stop_month_select', 'value')
)
def upload_stoppage(content, filename, year_month):
    if not content or not year_month:
        return ""
    try:
        content_type, cs = content.split(',')
        decoded = base64.b64decode(cs)
        df = pd.read_excel(io.BytesIO(decoded))
        
        if 'Start_DateTime' in df.columns and 'End_DateTime' in df.columns:
            df['Date'] = pd.to_datetime(df['Start_DateTime']).dt.date
            df['Start_DateTime'] = pd.to_datetime(df['Start_DateTime'])
            df['End_DateTime'] = pd.to_datetime(df['End_DateTime'])
            df['Duration_Hours'] = (df['End_DateTime'] - df['Start_DateTime']).dt.total_seconds() / 3600
            df['Duration_Days'] = df['Duration_Hours'] // 24
        elif 'Date' in df.columns and 'Time From' in df.columns and 'Time To' in df.columns:
            df['Start_DateTime'] = pd.to_datetime(df['Date'].astype(str) + ' ' + df['Time From'].astype(str))
            df['End_DateTime'] = pd.to_datetime(df['Date'].astype(str) + ' ' + df['Time To'].astype(str))
            mask = df['End_DateTime'] < df['Start_DateTime']
            if mask.any():
                df.loc[mask, 'End_DateTime'] += timedelta(days=1)
            df['Duration_Hours'] = (df['End_DateTime'] - df['Start_DateTime']).dt.total_seconds() / 3600
            df['Duration_Days'] = df['Duration_Hours'] // 24
            df['Date'] = df['Start_DateTime'].dt.date
            df['Start_Time'] = df['Time From']
            df['End_Time'] = df['Time To']
        elif 'Start Date' in df.columns and 'Start Time' in df.columns and 'End Date' in df.columns and 'End Time' in df.columns:
            df['Start_DateTime'] = pd.to_datetime(df['Start Date'].astype(str) + ' ' + df['Start Time'].astype(str))
            df['End_DateTime'] = pd.to_datetime(df['End Date'].astype(str) + ' ' + df['End Time'].astype(str))
            mask = df['End_DateTime'] < df['Start_DateTime']
            if mask.any():
                df.loc[mask, 'End_DateTime'] += timedelta(days=1)
            df['Duration_Hours'] = (df['End_DateTime'] - df['Start_DateTime']).dt.total_seconds() / 3600
            df['Duration_Days'] = df['Duration_Hours'] // 24
            df['Date'] = df['Start_DateTime'].dt.date
        else:
            return html.Div("❌ File format not recognized.", style={'color': COLORS['danger']})
        
        if 'Section' in df.columns:
            df['Section'] = df['Section'].astype(str).str.strip()
        
        if 'Failure Category' in df.columns:
            for cat in df['Failure Category'].unique():
                if cat and cat not in DEFAULT_FAILURE_CATEGORIES:
                    save_custom_category(cat)
        
        existing = load_stoppage_data(year_month)
        if not existing.empty:
            existing['Section'] = existing['Section'].astype(str).str.strip()
            combined = pd.concat([existing, df], ignore_index=True)
            combined = combined.drop_duplicates(subset=['Start_DateTime', 'End_DateTime', 'Section'])
            save_stoppage_data(combined, year_month)
        else:
            save_stoppage_data(df, year_month)
        
        return html.Div(f"✅ Imported {len(df)} records", style={'color': COLORS['success']})
    except Exception as e:
        return html.Div(f"❌ Error: {str(e)}", style={'color': COLORS['danger']})

@app.callback(
    [Output('dashboard_day', 'options'), Output('dashboard_day', 'value')],
    [Input('dashboard_month', 'value'), Input('dashboard_section', 'value')]
)
def update_day_options(year_month, section_filter):
    if not year_month:
        return [], 'all'
    
    production_df = load_production_data(year_month)
    stoppage_df = load_stoppage_data(year_month)
    
    all_dates = set()
    
    if not production_df.empty and 'Date' in production_df.columns:
        prod_filtered = production_df.copy()
        if section_filter and section_filter != 'all' and 'Section' in prod_filtered.columns:
            prod_filtered = prod_filtered[prod_filtered['Section'].astype(str).str.strip() == str(section_filter).strip()]
        all_dates.update(prod_filtered['Date'].dt.date.dropna().unique())
    
    if not stoppage_df.empty and 'Date' in stoppage_df.columns:
        stop_filtered = stoppage_df.copy()
        if section_filter and section_filter != 'all' and 'Section' in stop_filtered.columns:
            stop_filtered = stop_filtered[stop_filtered['Section'].astype(str).str.strip() == str(section_filter).strip()]
        all_dates.update(pd.to_datetime(stop_filtered['Date']).dt.date.dropna().unique())
    
    unique_dates = sorted(all_dates)
    
    options = [{'label': 'All Days', 'value': 'all'}]
    for date in unique_dates:
        options.append({'label': date.strftime('%d-%b-%Y'), 'value': date.strftime('%Y-%m-%d')})
    
    return options, 'all'

@app.callback(
    [Output('report_status', 'children'), Output('report_download_link', 'children')],
    Input('generate_report_btn', 'n_clicks'), State('report_month', 'value'), State('report_year', 'value')
)
def generate_monthly_report(n_clicks, month, year):
    if not n_clicks or not month or not year:
        return "", ""
    try:
        year_month = f"{year}{month:02d}"
        production_df = load_production_data(year_month)
        stoppage_df = load_stoppage_data(year_month)
        if production_df.empty and stoppage_df.empty:
            return html.Div("No data available", style={'color': COLORS['warning']}), ""
        report_path = get_monthly_report_path(year, month)
        with pd.ExcelWriter(report_path, engine='openpyxl') as writer:
            if not production_df.empty:
                production_df.to_excel(writer, sheet_name='Production Data', index=False)
            if not stoppage_df.empty:
                stoppage_summary = calculate_stoppage_summary(stoppage_df)
                summary_df = pd.DataFrame([{
                    'Category': cat, 'Events': stoppage_summary[cat]['count'],
                    'Total Hours': round(stoppage_summary[cat]['hours'], 2)
                } for cat in stoppage_summary.keys() if stoppage_summary[cat]['hours'] > 0])
                summary_df.to_excel(writer, sheet_name='Stoppage Summary', index=False)
                stoppage_df.to_excel(writer, sheet_name='Stoppage Details', index=False)
        return html.Div(f"✅ Report saved to {report_path}", style={'color': COLORS['success']}), ""
    except Exception as e:
        return html.Div(f"❌ Error: {str(e)}", style={'color': COLORS['danger']}), ""

@app.callback(
    [Output('daily_report_status', 'children'), Output('daily_report_download', 'children')],
    Input('generate_daily_btn', 'n_clicks'), State('daily_month', 'date'), State('daily_date', 'date')
)
def generate_daily_report(n_clicks, month_date, report_date):
    if not n_clicks or not month_date or not report_date:
        return "", ""
    try:
        month_dt = pd.to_datetime(month_date)
        year = month_dt.year
        month = month_dt.month
        year_month = f"{year}{month:02d}"
        production_df = load_production_data(year_month)
        stoppage_df = load_stoppage_data(year_month)
        report_dt = pd.to_datetime(report_date)
        daily_production = production_df[production_df['Date'].dt.date == report_dt.date()] if not production_df.empty else pd.DataFrame()
        stop_dates = pd.to_datetime(stoppage_df['Date']).dt.date if not stoppage_df.empty else pd.Series()
        daily_stoppage = stoppage_df[stop_dates == report_dt.date()] if not stoppage_df.empty else pd.DataFrame()
        if daily_production.empty and daily_stoppage.empty:
            return html.Div("No data available", style={'color': COLORS['warning']}), ""
        report_folder = os.path.join(MONTHLY_REPORT_FOLDER, "Daily Reports")
        os.makedirs(report_folder, exist_ok=True)
        report_path = os.path.join(report_folder, f"Daily_Report_{report_dt.strftime('%Y%m%d')}.xlsx")
        with pd.ExcelWriter(report_path, engine='openpyxl') as writer:
            if not daily_production.empty:
                daily_production.to_excel(writer, sheet_name='Daily Production', index=False)
            if not daily_stoppage.empty:
                daily_stoppage.to_excel(writer, sheet_name='Daily Stoppage', index=False)
        return html.Div(f"✅ Daily report saved to {report_path}", style={'color': COLORS['success']}), ""
    except Exception as e:
        return html.Div(f"❌ Error: {str(e)}", style={'color': COLORS['danger']}), ""

@app.callback(
    Output('manual_kpi_form', 'children'),
    Input('report_month', 'value'), Input('report_year', 'value')
)
def load_manual_kpi_form(month, year):
    if not month or not year:
        return html.Div("Please select month and year", style={'padding': '20px', 'textAlign': 'center'})
    
    return html.Div([
        html.P(f"Manual KPI Entry Form for {month:02d}/{year}", 
               style={'fontSize': '16px', 'fontWeight': 'bold', 'marginBottom': '20px'}),
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader("Mining KPIs", style={'backgroundColor': COLORS['info'], 'color': 'white'}),
                    dbc.CardBody([
                        html.Label("Powder Factor:"),
                        dcc.Input(id='kpi_powder_factor', type='number', placeholder='Enter value', className='form-control mb-2'),
                        html.Label("Stripping Ratio:"),
                        dcc.Input(id='kpi_stripping_ratio', type='number', placeholder='Enter value', className='form-control mb-2')
                    ])
                ])
            ], width=6),
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader("Energy KPIs", style={'backgroundColor': COLORS['success'], 'color': 'white'}),
                    dbc.CardBody([
                        html.Label("Diesel Consumption (L/ton):"),
                        dcc.Input(id='kpi_diesel', type='number', placeholder='Enter value', className='form-control mb-2'),
                        html.Label("Specific Power (kWh/ton):"),
                        dcc.Input(id='kpi_sp_power', type='number', placeholder='Enter value', className='form-control mb-2')
                    ])
                ])
            ], width=6)
        ], className='mb-3'),
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader("Quality KPIs", style={'backgroundColor': COLORS['warning'], 'color': 'white'}),
                    dbc.CardBody([
                        html.Label("Bag Breakage Rate (%):"),
                        dcc.Input(id='kpi_bag_breakage', type='number', placeholder='Enter value', className='form-control mb-2'),
                        html.Label("Average Bag Weight (kg):"),
                        dcc.Input(id='kpi_avg_bag_weight', type='number', placeholder='Enter value', className='form-control mb-2'),
                        html.Label("Free Lime (FCaO) (%):"),
                        dcc.Input(id='kpi_free_lime', type='number', placeholder='Enter value', className='form-control mb-2')
                    ])
                ])
            ], width=12)
        ]),
        dbc.Button("💾 Save Manual KPIs", id='save_manual_kpis_btn', color='primary', className='mt-3'),
        html.Div(id='manual_kpi_status', className='mt-2')
    ])

@app.callback(
    Output('manual_kpi_status', 'children'),
    Input('save_manual_kpis_btn', 'n_clicks'),
    [State('report_month', 'value'), State('report_year', 'value'),
     State('kpi_powder_factor', 'value'), State('kpi_stripping_ratio', 'value'),
     State('kpi_diesel', 'value'), State('kpi_sp_power', 'value'),
     State('kpi_bag_breakage', 'value'), State('kpi_avg_bag_weight', 'value'),
     State('kpi_free_lime', 'value')],
    prevent_initial_call=True
)
def save_manual_kpis(n_clicks, month, year, powder_factor, stripping_ratio, 
                     diesel, sp_power, bag_breakage, avg_bag_weight, free_lime):
    if not n_clicks or not month or not year:
        return ""
    
    try:
        year_month = f"{year}{month:02d}"
        
        manual_kpis = {
            'Date': datetime.now().strftime('%Y-%m-%d'),
            'Month': month,
            'Year': year,
            'Powder_Factor': powder_factor if powder_factor else 0,
            'Stripping_Ratio': stripping_ratio if stripping_ratio else 0,
            'Diesel_Consumption': diesel if diesel else 0,
            'Specific_Power': sp_power if sp_power else 0,
            'Bag_Breakage_Rate': bag_breakage if bag_breakage else 0,
            'Avg_Bag_Weight': avg_bag_weight if avg_bag_weight else 0,
            'Free_Lime_FCaO': free_lime if free_lime else 0
        }
        
        manual_kpi_file = os.path.join(MONTHLY_REPORT_FOLDER, f"Manual_KPIs_{year_month}.xlsx")
        
        if os.path.exists(manual_kpi_file):
            existing_df = pd.read_excel(manual_kpi_file)
            mask = (existing_df['Month'] == month) & (existing_df['Year'] == year)
            if mask.any():
                existing_df.loc[mask, list(manual_kpis.keys())] = list(manual_kpis.values())
            else:
                existing_df = pd.concat([existing_df, pd.DataFrame([manual_kpis])], ignore_index=True)
            existing_df.to_excel(manual_kpi_file, index=False)
        else:
            pd.DataFrame([manual_kpis]).to_excel(manual_kpi_file, index=False)
        
        return html.Div("✅ Manual KPIs saved successfully!", style={'color': COLORS['success']})
    except Exception as e:
        return html.Div(f"❌ Error saving manual KPIs: {str(e)}", style={'color': COLORS['danger']})

# ============================================================================
# RUN APPLICATION
# ============================================================================

if __name__ == '__main__':
    from plotly.subplots import make_subplots
    
    print("=" * 70)
    print(" BERBER CEMENT COMPANY LTD - KPI MANAGEMENT SYSTEM")
    print("=" * 70)
    print("\n✅ Data Storage Folders:")
    print(f"   📁 Production: {PRODUCTION_FOLDER}")
    print(f"   📁 Stoppage:   {STOPPAGE_FOLDER}")
    print(f"   📁 Reports:    {MONTHLY_REPORT_FOLDER}")
    print(f"\n📂 Upload Path for Stoppage Data:")
    print(f"   📁 {UPLOAD_STOPPAGE_PATH}")
    print("\n🌐 Starting server at: http://127.0.0.1:8050")
    print("\n✅ CORRECT FORMULAS IMPLEMENTED:")
    print("   • T.H = IF(R.H.=0, Prod/(R.H.+1), Prod/R.H.)")
    print("   • Total T.H = IF(Total R.H.=0, Total Prod/(Total R.H.+1), Total Prod/Total R.H.)")
    print("   • NAI = (Total R.H. + Total Idele.T) × 100 ÷ Total Calen.T")
    print("   • PRI = Total T.H × 100 ÷ Target")
    print("   • OEE = NAI × PRI ÷ 100")
    print("   • MTBF = IF(Total NOF=0, Total R.H. ÷ 1, Total R.H. ÷ Total NOF)")
    print("\n✅ SECTION-SPECIFIC TARGETS:")
    print("   • Crusher → Target: 650 T/H")
    print("   • Raw Mill → Target: 390 T/H")
    print("   • Kiln (Pyro processing) → Target: 200 T/H")
    print("   • Cement Mill-1 → Target: 135 T/H")
    print("   • Cement Mill-2 → Target: 135 T/H")
    print("   • Packing Plant → Target: 135 T/H")
    print("   • Power Plant → Target: 100 T/H")
    print("   • Quality Control → Target: 100 T/H")
    print("\n📊 DASHBOARD FEATURES:")
    print("   • Each section has its own KPI card with CORRECT TARGET")
    print("   • Three GRADIENT doughnut charts: NAI, PRI, OEE")
    print("   • Production rate gauge with GRADIENT colors")
    print("   • MTBF value displayed as a scorecard")
    print("   • PIE CHARTS for Stoppage Trends by Section")
    print("\n🖨️ PRINT TO PDF:")
    print("   1. Select Month, Section, and Day filters on the Dashboard tab")
    print("   2. Click 'Apply Filters' to update the dashboard")
    print("   3. Click 'Print to PDF' button")
    print("   4. A new browser tab will open with the report")
    print("   5. Press Ctrl+P (or Cmd+P on Mac)")
    print("   6. Select 'Save as PDF', set orientation to Landscape")
    print("   7. Click Save to download the PDF")
    print("\n✅ PDF respects ALL applied filters (Month, Section, Day)")
    print("\n⚠️ Press Ctrl+C to stop the server")
    print("=" * 70)
    
    app.run(debug=True, port=8050)