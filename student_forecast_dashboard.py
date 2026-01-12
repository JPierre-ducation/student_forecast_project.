import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
import os
from pathlib import Path
from datetime import datetime

# ============================================================
# PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Rwanda Student Forecast Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Enhanced Custom CSS for better styling
st.markdown("""
    <style>
    .main {
        padding: 0rem 1rem;
    }
    .stMetric {
        background-color: #f0f2f6;
        padding: 15px;
        border-radius: 8px;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
    h1 {
        color: #1f77b4;
        padding-bottom: 15px;
        border-bottom: 3px solid #1f77b4;
        margin-bottom: 20px;
    }
    h2 {
        color: #2c3e50;
        margin-top: 25px;
        padding-bottom: 10px;
        border-bottom: 2px solid #e0e0e0;
    }
    h3 {
        color: #34495e;
        margin-top: 15px;
    }
    .info-box {
        background: linear-gradient(135deg, #e3f2fd 0%, #bbdefb 100%);
        padding: 20px;
        border-radius: 10px;
        border-left: 5px solid #1f77b4;
        margin-bottom: 20px;
        box-shadow: 0 2px 8px rgba(0,0,0,0.1);
    }
    .warning-box {
        background: linear-gradient(135deg, #fff3cd 0%, #ffe69c 100%);
        padding: 20px;
        border-radius: 10px;
        border-left: 5px solid #ffc107;
        margin-bottom: 20px;
        box-shadow: 0 2px 8px rgba(0,0,0,0.1);
    }
    .success-box {
        background: linear-gradient(135deg, #d4edda 0%, #c3e6cb 100%);
        padding: 20px;
        border-radius: 10px;
        border-left: 5px solid #28a745;
        margin-bottom: 20px;
        box-shadow: 0 2px 8px rgba(0,0,0,0.1);
    }
    .gender-box-male {
        background: linear-gradient(135deg, #e3f2fd 0%, #bbdefb 100%);
        padding: 15px;
        border-radius: 8px;
        border-left: 4px solid #2196F3;
        margin-bottom: 15px;
    }
    .gender-box-female {
        background: linear-gradient(135deg, #fce4ec 0%, #f8bbd0 100%);
        padding: 15px;
        border-radius: 8px;
        border-left: 4px solid #E91E63;
        margin-bottom: 15px;
    }
    .metric-card {
        background: white;
        padding: 20px;
        border-radius: 10px;
        box-shadow: 0 4px 6px rgba(0,0,0,0.1);
        text-align: center;
        margin: 10px 0;
    }
    .reportview-container .markdown-text-container {
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    }
    div[data-testid="stExpander"] {
        background-color: #f8f9fa;
        border-radius: 8px;
        border: 1px solid #dee2e6;
    }
    </style>
    """, unsafe_allow_html=True)

# ============================================================
# UTILITY FUNCTIONS
# ============================================================

def clean_text(text):
    """Remove underscores and clean text for display"""
    if isinstance(text, str):
        text = text.replace('_single_age', '').replace('single_age', '').replace('single age', '').replace(' single age', '')
        text = text.replace('_', ' ')
        return text.strip()
    return text

def get_dynamic_years():
    """Get dynamic year range: from 2023 to current year + 7 years ahead"""
    current_year = datetime.now().year
    start_year = 2023
    end_year = current_year + 7
    return list(range(start_year, end_year + 1)), start_year, end_year

def get_complete_forecast_df(data_sheets):
    """Get the complete forecast dataframe regardless of exact sheet name"""
    for sheet_name in data_sheets.keys():
        if 'complete' in sheet_name.lower() and 'forecast' in sheet_name.lower():
            return data_sheets[sheet_name]
    if data_sheets:
        return list(data_sheets.values())[0]
    return None

def format_number(num):
    """Format large numbers with commas"""
    return f"{num:,.0f}"

def get_gender_color(sex):
    """Get consistent color for gender"""
    colors = {
        'Male': '#2196F3',
        'Female': '#E91E63',
        'Both sexes': '#9C27B0'
    }
    return colors.get(sex, '#757575')

# Get dynamic years
YEARS, START_YEAR, END_YEAR = get_dynamic_years()
FORECAST_SPAN = END_YEAR - START_YEAR + 1

# Classroom capacity standards
CLASSROOM_CAPACITY = {
    "Pre-primary": 30,
    "Primary": 46,
    "Lower secondary": 46,
    "Upper secondary": 46,
    "University": 0
}

STUDENTS_PER_DESK = 2

# ============================================================
# DATA LOADING FUNCTIONS
# ============================================================

@st.cache_data
def load_forecast_data(file_path):
    """Load the comprehensive forecast Excel file"""
    try:
        excel_file = pd.ExcelFile(file_path)
        sheets = {}
        for sheet_name in excel_file.sheet_names:
            df = pd.read_excel(excel_file, sheet_name=sheet_name)
            df.columns = [clean_text(col) for col in df.columns]
            if 'District' in df.columns:
                df['District'] = df['District'].apply(clean_text)
            sheets[sheet_name] = df
        return sheets
    except Exception as e:
        st.error(f"Error loading data: {e}")
        return None

@st.cache_data
def get_latest_forecast_file(data_folder):
    """Get the most recent forecast file"""
    files = list(Path(data_folder).glob("Comprehensive_Student_Forecast_*.xlsx"))
    if not files:
        return None
    latest_file = max(files, key=lambda x: x.stat().st_mtime)
    return str(latest_file)

# ============================================================
# CONFIGURATION
# ============================================================

DATA_FOLDER = r"C:\Users\user\OneDrive - Ministry of Education - Rwanda\Documents\GitHub\student_forecast_project\data"

EDUCATION_LEVELS = ["Pre-primary", "Primary", "Lower secondary", "Upper secondary", "University"]
SEX_CATEGORIES = ["Both sexes", "Male", "Female"]

# ============================================================
# MAIN APP
# ============================================================

def main():
    current_year = datetime.now().year
    
    # Header
    st.title("🎓 Rwanda Student Population Forecast Dashboard")
    st.markdown("### Comprehensive Education Planning & Analysis Tool")
    
    # Summary Information Box
    st.markdown(f"""
    <div class="info-box">
        <h3 style="margin-top:0; color:#1f77b4;">📋 Dashboard Overview</h3>
        <div style="display: grid; grid-template-columns: repeat(2, 1fr); gap: 15px;">
            <div>
                <p><strong>🗓️ Current Year:</strong> {current_year}</p>
                <p><strong>📅 Forecast Period:</strong> {START_YEAR} - {END_YEAR} ({FORECAST_SPAN} years)</p>
                <p><strong>📊 Analysis Scope:</strong> Comprehensive student population forecasts with gender disaggregation</p>
            </div>
            <div>
                <p><strong>🎯 Key Features:</strong> Gender analysis, trend forecasting, infrastructure planning</p>
                <p><strong>📈 Data Factors:</strong> Poverty rates, enrollment rates, population dynamics</p>
                <p><strong>🔄 Updates:</strong> Automatic adaptation to historical and projected data</p>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    st.markdown("---")
    
    # Load data
    latest_file = get_latest_forecast_file(DATA_FOLDER)
    
    if latest_file is None:
        st.error("❌ No forecast data file found. Please run the forecast script first.")
        st.stop()
    
    file_date = datetime.fromtimestamp(Path(latest_file).stat().st_mtime)
    st.success(f"✅ Data loaded: **{Path(latest_file).name}** | Last updated: {file_date.strftime('%Y-%m-%d %H:%M')}")
    
    data_sheets = load_forecast_data(latest_file)
    
    if data_sheets is None:
        st.stop()
    
    df = get_complete_forecast_df(data_sheets)
    
    if df is None:
        st.error("❌ Cannot find forecast data sheet")
        st.stop()
    
    # Quick stats
    col1, col2, col3, col4, col5 = st.columns(5)
    
    with col1:
        st.metric("📍 Districts", df['District'].nunique())
    with col2:
        st.metric("🎓 Education Levels", len(EDUCATION_LEVELS))
    with col3:
        st.metric("👥 Gender Categories", len(SEX_CATEGORIES))
    with col4:
        st.metric("📊 Total Records", format_number(len(df)))
    with col5:
        st.metric("📅 Years Covered", FORECAST_SPAN)
    
    st.markdown("---")
    
    # Sidebar
    st.sidebar.title("📋 Navigation")
    st.sidebar.markdown(f"**Current Year:** {current_year}")
    st.sidebar.markdown(f"**Forecast Range:** {START_YEAR}-{END_YEAR}")
    st.sidebar.markdown("---")
    
    page = st.sidebar.radio(
        "Select Analysis View",
        [
            "🏠 Overview",
            "📊 District Analysis",
            "👥 Gender Analysis",
            "📈 Trend Analysis",
            "🎯 Education Level Comparison",
            "📅 Yearly Breakdown",
            "🏫 Infrastructure Planning",
            "📉 Growth Rates",
            "🔍 Data Explorer"
        ]
    )
    
    st.sidebar.markdown("---")
    st.sidebar.info(
        "**💡 About this Dashboard**\n\n"
        "Comprehensive insights into student population forecasts across Rwanda:\n\n"
        "• Gender-disaggregated analysis\n"
        "• Population demographics\n"
        "• Poverty & enrollment rates\n"
        "• Infrastructure planning\n"
        "• Historical trends & projections"
    )
    
    # Page routing
    if page == "🏠 Overview":
        show_overview(data_sheets)
    elif page == "📊 District Analysis":
        show_district_analysis(data_sheets)
    elif page == "👥 Gender Analysis":
        show_gender_analysis(data_sheets)
    elif page == "📈 Trend Analysis":
        show_trend_analysis(data_sheets)
    elif page == "🎯 Education Level Comparison":
        show_education_comparison(data_sheets)
    elif page == "📅 Yearly Breakdown":
        show_yearly_breakdown(data_sheets)
    elif page == "🏫 Infrastructure Planning":
        show_infrastructure_planning(data_sheets)
    elif page == "📉 Growth Rates":
        show_growth_rates(data_sheets)
    elif page == "🔍 Data Explorer":
        show_data_explorer(data_sheets)

# ============================================================
# ENHANCED PAGE FUNCTIONS
# ============================================================

def show_overview(data_sheets):
    """Enhanced overview with gender insights"""
    st.header("📊 National Overview Dashboard")
    st.markdown(f"**Comprehensive trends and indicators ({START_YEAR}-{END_YEAR})**")
    st.markdown("---")
    
    df = get_complete_forecast_df(data_sheets)
    df_both = df[df['Sex'] == 'Both sexes']

    
    # Key Metrics
    st.subheader("🎯 Key Performance Indicators")
    col1, col2, col3, col4, col5 = st.columns(5)
    
    with col1:
        if f'{START_YEAR} Adjusted' in df_both.columns:
            total_start = df_both[f'{START_YEAR} Adjusted'].sum()
            st.metric(f"Students {START_YEAR}", format_number(total_start))
    
    with col2:
        current_year = datetime.now().year
        if f'{current_year} Adjusted' in df_both.columns:
            total_current = df_both[f'{current_year} Adjusted'].sum()
            st.metric(f"Students {current_year}", format_number(total_current))
    
    with col3:
        if f'{END_YEAR} Adjusted' in df_both.columns:
            total_end = df_both[f'{END_YEAR} Adjusted'].sum()
            st.metric(f"Forecast {END_YEAR}", format_number(total_end))
    
    with col4:
        if f'{START_YEAR} Adjusted' in df_both.columns and f'{END_YEAR} Adjusted' in df_both.columns:
            growth = ((total_end - total_start) / total_start) * 100
            st.metric(f"{FORECAST_SPAN}-Year Growth", f"{growth:.1f}%", delta=f"{growth:.1f}%")
    
    with col5:
        districts = df['District'].nunique()
        st.metric("Total Districts", districts)
    
    st.markdown("---")
    
    # Gender Overview
    st.subheader("👥 Gender Distribution Overview")
    
    col1, col2, col3 = st.columns(3)
    
    for idx, (col, sex) in enumerate(zip([col1, col2, col3], ['Both sexes', 'Male', 'Female'])):
        with col:
            sex_data = df[df['Sex'] == sex]
            if f'{END_YEAR} Adjusted' in sex_data.columns:
                total = sex_data[f'{END_YEAR} Adjusted'].sum()
                if f'{START_YEAR} Adjusted' in sex_data.columns:
                    start_total = sex_data[f'{START_YEAR} Adjusted'].sum()
                    change = total - start_total
                    st.metric(
                        f"{'👨‍👩‍👧‍👦' if sex == 'Both sexes' else '👨‍🎓' if sex == 'Male' else '👩‍🎓'} {sex} ({END_YEAR})",
                        format_number(total),
                        delta=format_number(change)
                    )
    
    st.markdown("---")
    
    # Charts
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("📈 National Enrollment Trend")
        
        # Create data for all gender categories
        yearly_data = []
        for year in YEARS:
            col_name = f'{year} Adjusted'
            if col_name in df.columns:
                for sex in SEX_CATEGORIES:
                    sex_df = df[df['Sex'] == sex]
                    total = sex_df[col_name].sum()
                    yearly_data.append({
                        'Year': year,
                        'Students': total,
                        'Category': sex
                    })
        
        if yearly_data:
            yearly_df = pd.DataFrame(yearly_data)
            
            fig = px.line(yearly_df, x='Year', y='Students', color='Category',
                         markers=True,
                         title=f"Student Population Trend by Gender ({START_YEAR}-{END_YEAR})",
                         color_discrete_map={
                             'Male': '#2196F3',
                             'Female': '#E91E63',
                             'Both sexes': '#9C27B0'
                         })
            
            current_year = datetime.now().year
            fig.add_vline(x=current_year, line_dash="dash", line_color="red",
                         annotation_text=f"Today", annotation_position="top")
            
            fig.update_layout(height=400, hovermode='x unified')
            st.plotly_chart(fig, use_container_width=True)
    
    with col2:
        st.subheader(f"🎯 Gender Distribution ({END_YEAR})")
        
        if f'{END_YEAR} Adjusted' in df.columns:
            gender_dist = []
            for sex in ['Male', 'Female']:
                sex_data = df[df['Sex'] == sex]
                total = sex_data[f'{END_YEAR} Adjusted'].sum()
                gender_dist.append({'Gender': sex, 'Students': total})
            
            gender_df = pd.DataFrame(gender_dist)
            
            fig = px.pie(gender_df, values='Students', names='Gender',
                        title=f"Male vs Female Distribution in {END_YEAR}",
                        color='Gender',
                        color_discrete_map={'Male': '#2196F3', 'Female': '#E91E63'},
                        hole=0.4)
            fig.update_traces(textposition='inside', textinfo='percent+label')
            fig.update_layout(height=400)
            st.plotly_chart(fig, use_container_width=True)
            
            # Gender parity index
            if len(gender_df) == 2:
                female_total = gender_df[gender_df['Gender'] == 'Female']['Students'].values[0]
                male_total = gender_df[gender_df['Gender'] == 'Male']['Students'].values[0]
                gpi = female_total / male_total if male_total > 0 else 0
                
                st.markdown(f"""
                <div class="{'success-box' if 0.97 <= gpi <= 1.03 else 'warning-box'}">
                    <strong>Gender Parity Index (GPI): {gpi:.3f}</strong><br>
                    {'✅ Good gender balance (0.97-1.03 is optimal)' if 0.97 <= gpi <= 1.03 else 
                     '⚠️ Gender imbalance detected' if gpi < 0.97 else 
                     '⚠️ Female enrollment exceeds male'}
                </div>
                """, unsafe_allow_html=True)
    
    st.markdown("---")
    
    # Education Level Distribution
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader(f"📚 Distribution by Education Level ({END_YEAR})")
        
        if f'{END_YEAR} Adjusted' in df_both.columns:
            level_totals = df_both.groupby('Education Level')[f'{END_YEAR} Adjusted'].sum().reset_index()
            level_totals.columns = ['Education Level', 'Students']
            
            fig = px.bar(level_totals, x='Education Level', y='Students',
                        title=f"Student Distribution by Level",
                        color='Students',
                        color_continuous_scale='Viridis')
            fig.update_layout(height=400, showlegend=False)
            st.plotly_chart(fig, use_container_width=True)
    
    with col2:
        st.subheader(f"🔝 Top 10 Districts ({END_YEAR})")
        
        if f'{END_YEAR} Adjusted' in df_both.columns:
            district_totals = df_both.groupby('District')[f'{END_YEAR} Adjusted'].sum().sort_values(ascending=False).head(10)
            
            fig = px.bar(district_totals, orientation='h',
                        labels={'value': 'Students', 'District': 'District'},
                        color=district_totals.values,
                        color_continuous_scale='Blues')
            fig.update_layout(height=400, showlegend=False)
            st.plotly_chart(fig, use_container_width=True)
    
    st.markdown("---")
    
    # Additional insights
    st.subheader("📈 Growth Insights by Education Level")
    
    growth_by_level = []
    for level in EDUCATION_LEVELS:
        level_both = df_both[df_both['Education Level'] == level]
        if not level_both.empty:
            if f'{START_YEAR} Adjusted' in level_both.columns and f'{END_YEAR} Adjusted' in level_both.columns:
                start_val = level_both[f'{START_YEAR} Adjusted'].sum()
                end_val = level_both[f'{END_YEAR} Adjusted'].sum()
                if start_val > 0:
                    growth_rate = ((end_val - start_val) / start_val) * 100
                    growth_by_level.append({
                        'Education Level': level,
                        'Growth Rate (%)': growth_rate,
                        f'{START_YEAR}': start_val,
                        f'{END_YEAR}': end_val,
                        'Change': end_val - start_val
                    })
    
    if growth_by_level:
        growth_df = pd.DataFrame(growth_by_level)
        
        col1, col2 = st.columns([2, 1])
        
        with col1:
            fig = px.bar(growth_df, x='Education Level', y='Growth Rate (%)',
                        title=f"Growth Rate by Education Level ({START_YEAR}-{END_YEAR})",
                        color='Growth Rate (%)',
                        color_continuous_scale='RdYlGn',
                        text='Growth Rate (%)')
            fig.update_traces(texttemplate='%{text:.1f}%', textposition='outside')
            fig.update_layout(height=400)
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            st.markdown("**📊 Summary Table**")
            display_df = growth_df.copy()
            display_df[f'{START_YEAR}'] = display_df[f'{START_YEAR}'].apply(format_number)
            display_df[f'{END_YEAR}'] = display_df[f'{END_YEAR}'].apply(format_number)
            display_df['Change'] = display_df['Change'].apply(format_number)
            display_df['Growth Rate (%)'] = display_df['Growth Rate (%)'].apply(lambda x: f"{x:.1f}%")
            st.dataframe(display_df[['Education Level', 'Growth Rate (%)']], use_container_width=True, height=250)

def show_gender_analysis(data_sheets):
    """Comprehensive gender analysis page"""
    st.header("👥 Gender Analysis Dashboard")
    st.markdown("**Detailed gender-disaggregated analysis across education levels and districts**")
    st.markdown("---")
    
    df = get_complete_forecast_df(data_sheets)
    
    # Year selector
    available_years = [y for y in YEARS if f'{y} Adjusted' in df.columns]
    if not available_years:
        st.error("No year data available")
        return
    
    selected_year = st.selectbox("📅 Select Year for Analysis", available_years,
                                 index=len(available_years)-1)
    
    # National Gender Statistics
    st.subheader(f"🌍 National Gender Statistics ({selected_year})")
    
    col1, col2, col3, col4 = st.columns(4)
    
    male_data = df[df['Sex'] == 'Male']
    female_data = df[df['Sex'] == 'Female']
    
    if f'{selected_year} Adjusted' in df.columns:
        male_total = male_data[f'{selected_year} Adjusted'].sum()
        female_total = female_data[f'{selected_year} Adjusted'].sum()
        total = male_total + female_total
        
        with col1:
            st.metric("👨‍🎓 Male Students", format_number(male_total))
        
        with col2:
            st.metric("👩‍🎓 Female Students", format_number(female_total))
        
        with col3:
            male_pct = (male_total / total * 100) if total > 0 else 0
            st.metric("% Male", f"{male_pct:.1f}%")
        
        with col4:
            gpi = female_total / male_total if male_total > 0 else 0
            st.metric("Gender Parity Index", f"{gpi:.3f}",
                     delta="Balanced" if 0.97 <= gpi <= 1.03 else "Imbalanced",
                     delta_color="off" if 0.97 <= gpi <= 1.03 else "inverse")
    
    st.markdown("---")
    
    # Gender Parity by Education Level
    st.subheader("📚 Gender Parity by Education Level")
    
    gpi_data = []
    for level in EDUCATION_LEVELS:
        level_male = male_data[male_data['Education Level'] == level]
        level_female = female_data[female_data['Education Level'] == level]
        
        if f'{selected_year} Adjusted' in level_male.columns:
            male_count = level_male[f'{selected_year} Adjusted'].sum()
            female_count = level_female[f'{selected_year} Adjusted'].sum()
            
            if male_count > 0:
                gpi = female_count / male_count
                gpi_data.append({
                    'Education Level': level,
                    'Male': male_count,
                    'Female': female_count,
                    'GPI': gpi,
                    'Status': 'Balanced' if 0.97 <= gpi <= 1.03 else ('Female advantage' if gpi > 1.03 else 'Male advantage')
                })
    
    if gpi_data:
        gpi_df = pd.DataFrame(gpi_data)
        
        col1, col2 = st.columns([2, 1])
        
        with col1:
            fig = go.Figure()
            
            fig.add_trace(go.Bar(
                name='Male',
                x=gpi_df['Education Level'],
                y=gpi_df['Male'],
                marker_color='#2196F3',
                text=gpi_df['Male'].apply(format_number),
                textposition='outside'
            ))
            
            fig.add_trace(go.Bar(
                name='Female',
                x=gpi_df['Education Level'],
                y=gpi_df['Female'],
                marker_color='#E91E63',
                text=gpi_df['Female'].apply(format_number),
                textposition='outside'
            ))
            
            fig.update_layout(
                barmode='group',
                title=f"Male vs Female Students by Education Level ({selected_year})",
                xaxis_title="Education Level",
                yaxis_title="Number of Students",
                height=400,
                hovermode='x unified'
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            fig = go.Figure()
            
            colors = ['green' if 0.97 <= x <= 1.03 else 'orange' for x in gpi_df['GPI']]
            
            fig.add_trace(go.Bar(
                x=gpi_df['GPI'],
                y=gpi_df['Education Level'],
                orientation='h',
                marker_color=colors,
                text=gpi_df['GPI'].apply(lambda x: f"{x:.3f}"),
                textposition='outside'
            ))
            
            fig.add_vline(x=1.0, line_dash="dash", line_color="black",
                         annotation_text="Perfect Parity")
            fig.add_vrect(x0=0.97, x1=1.03, fillcolor="green", opacity=0.1,
                         annotation_text="Balanced", annotation_position="top left")
            
            fig.update_layout(
                title="Gender Parity Index by Level",
                xaxis_title="GPI (Female/Male Ratio)",
                yaxis_title="",
                height=400,
                showlegend=False
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        # GPI Table
        st.markdown("**📊 Detailed Gender Parity Analysis**")
        display_gpi = gpi_df.copy()
        display_gpi['Male'] = display_gpi['Male'].apply(format_number)
        display_gpi['Female'] = display_gpi['Female'].apply(format_number)
        display_gpi['GPI'] = display_gpi['GPI'].apply(lambda x: f"{x:.3f}")
        st.dataframe(display_gpi, use_container_width=True)
    
    st.markdown("---")
    
    # Gender Trends Over Time
    st.subheader("📈 Gender Enrollment Trends")
    
    trend_data = []
    for year in YEARS:
        col_name = f'{year} Adjusted'
        if col_name in df.columns:
            for sex in ['Male', 'Female']:
                sex_df = df[df['Sex'] == sex]
                total = sex_df[col_name].sum()
                trend_data.append({
                    'Year': year,
                    'Gender': sex,
                    'Students': total
                })
    
    if trend_data:
        trend_df = pd.DataFrame(trend_data)
        
        fig = px.line(trend_df, x='Year', y='Students', color='Gender',
                     markers=True,
                     title=f"Male vs Female Enrollment Trends ({START_YEAR}-{END_YEAR})",
                     color_discrete_map={'Male': '#2196F3', 'Female': '#E91E63'})
        
        current_year = datetime.now().year
        fig.add_vline(x=current_year, line_dash="dot", line_color="red",
                     annotation_text=f"Current Year", annotation_position="top")
        
        fig.update_layout(height=400, hovermode='x unified')
        st.plotly_chart(fig, use_container_width=True)
    
    st.markdown("---")
    
    # District Gender Analysis
    st.subheader("🏘️ Gender Distribution by District")
    
    num_districts = st.slider("Number of districts to display", 5, 30, 15)
    
    # Get top districts by total students
    both_data = df[df['Sex'] == 'Both sexes']
    if f'{selected_year} Adjusted' in both_data.columns:
        top_districts = both_data.groupby('District')[f'{selected_year} Adjusted'].sum().sort_values(ascending=False).head(num_districts).index
        
        district_gender_data = []
        for district in top_districts:
            male_dist = male_data[male_data['District'] == district]
            female_dist = female_data[female_data['District'] == district]
            
            if f'{selected_year} Adjusted' in male_dist.columns:
                male_count = male_dist[f'{selected_year} Adjusted'].sum()
                female_count = female_dist[f'{selected_year} Adjusted'].sum()
                gpi = female_count / male_count if male_count > 0 else 0
                
                district_gender_data.append({
                    'District': district,
                    'Male': male_count,
                    'Female': female_count,
                    'Total': male_count + female_count,
                    'GPI': gpi
                })
        
        if district_gender_data:
            dist_gender_df = pd.DataFrame(district_gender_data)
            
            col1, col2 = st.columns(2)
            
            with col1:
                fig = go.Figure()
                
                fig.add_trace(go.Bar(
                    name='Male',
                    x=dist_gender_df['District'],
                    y=dist_gender_df['Male'],
                    marker_color='#2196F3'
                ))
                
                fig.add_trace(go.Bar(
                    name='Female',
                    x=dist_gender_df['District'],
                    y=dist_gender_df['Female'],
                    marker_color='#E91E63'
                ))
                
                fig.update_layout(
                    barmode='stack',
                    title=f"Gender Distribution - Top {num_districts} Districts",
                    xaxis_title="District",
                    yaxis_title="Number of Students",
                    height=500,
                    xaxis_tickangle=-45
                )
                
                st.plotly_chart(fig, use_container_width=True)
            
            with col2:
                fig = px.scatter(dist_gender_df, x='Total', y='GPI',
                               size='Total', hover_data=['District'],
                               title="District Size vs Gender Parity",
                               labels={'Total': 'Total Students', 'GPI': 'Gender Parity Index'})
                
                fig.add_hline(y=1.0, line_dash="dash", line_color="black",
                            annotation_text="Perfect Parity")
                fig.add_hrect(y0=0.97, y1=1.03, fillcolor="green", opacity=0.1)
                
                fig.update_layout(height=500)
                st.plotly_chart(fig, use_container_width=True)
    
    st.markdown("---")
    
    # Gender Gap Analysis
    st.subheader("📊 Gender Gap Analysis")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("**🔴 Districts with Largest Male Advantage**")
        if district_gender_data:
            gap_df = dist_gender_df.copy()
            gap_df['Gap'] = gap_df['Male'] - gap_df['Female']
            gap_df['Gap %'] = (gap_df['Gap'] / gap_df['Total'] * 100).round(1)
            male_advantage = gap_df.nlargest(5, 'Gap')[['District', 'Gap', 'Gap %', 'GPI']]
            st.dataframe(male_advantage, use_container_width=True)
    
    with col2:
        st.markdown("**🔵 Districts with Largest Female Advantage**")
        if district_gender_data:
            female_advantage = gap_df.nsmallest(5, 'Gap')[['District', 'Gap', 'Gap %', 'GPI']]
            female_advantage['Gap'] = female_advantage['Gap'].abs()
            st.dataframe(female_advantage, use_container_width=True)

def show_infrastructure_planning(data_sheets):
    """Enhanced infrastructure planning with gender considerations"""
    st.header("🏫 Infrastructure Planning & Analysis")
    st.markdown("**Comprehensive classroom and resource planning with gender-sensitive facilities**")
    st.markdown("---")
    
    df = get_complete_forecast_df(data_sheets)
    
    if df is None:
        st.error("Cannot find forecast data")
        return
    
    # District and Year Selection
    col1, col2 = st.columns(2)
    
    with col1:
        districts = sorted(df['District'].unique())
        selected_district = st.selectbox("🏘️ Select District", districts)
    
    with col2:
        available_years = [y for y in YEARS if f'{y} Adjusted' in df.columns]
        if not available_years:
            st.error("No year data available")
            return
        selected_year = st.selectbox("📅 Select Year", available_years,
                                     index=len(available_years)-1)
    
    # Filter data for all gender categories
    district_data_all = df[df['District'] == selected_district]
    district_data_both = district_data_all[district_data_all['Sex'] == 'Both sexes']
    district_data_male = district_data_all[district_data_all['Sex'] == 'Male']
    district_data_female = district_data_all[district_data_all['Sex'] == 'Female']
    
    if district_data_both.empty:
        st.warning("⚠️ No data available for selected district")
        return
    
    st.markdown("---")
    
    # Gender-disaggregated summary
    st.subheader(f"👥 Student Population Summary ({selected_year})")
    
    col1, col2, col3, col4 = st.columns(4)
    
    if f'{selected_year} Adjusted' in district_data_both.columns:
        total_both = district_data_both[f'{selected_year} Adjusted'].sum()
        total_male = district_data_male[f'{selected_year} Adjusted'].sum()
        total_female = district_data_female[f'{selected_year} Adjusted'].sum()
        
        with col1:
            st.metric("👨‍👩‍👧‍👦 Total Students", format_number(total_both))
        with col2:
            st.metric("👨‍🎓 Male Students", format_number(total_male))
        with col3:
            st.metric("👩‍🎓 Female Students", format_number(total_female))
        with col4:
            gpi = total_female / total_male if total_male > 0 else 0
            st.metric("GPI", f"{gpi:.3f}",
                     delta="Balanced" if 0.97 <= gpi <= 1.03 else "Check",
                     delta_color="off" if 0.97 <= gpi <= 1.03 else "inverse")
    
    st.markdown("---")
    
    # Current Infrastructure Input
    st.subheader("📝 Current Infrastructure Data")
    
    with st.expander("ℹ️ Classroom Capacity Standards", expanded=False):
        st.markdown("""
        **Standard Classroom Capacities:**
        - **Pre-primary:** 30 students per classroom
        - **Primary:** 46 students per classroom
        - **Lower Secondary:** 46 students per classroom
        - **Upper Secondary:** 46 students per classroom
        - **Students per Desk:** 2 students
        """)
    
    current_classrooms = {}
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        current_classrooms['Pre-primary'] = st.number_input(
            "🎨 Pre-primary", min_value=0, value=0, step=1)
    with col2:
        current_classrooms['Primary'] = st.number_input(
            "📚 Primary", min_value=0, value=0, step=1)
    with col3:
        current_classrooms['Lower secondary'] = st.number_input(
            "🏫 Lower Secondary", min_value=0, value=0, step=1)
    with col4:
        current_classrooms['Upper secondary'] = st.number_input(
            "🎓 Upper Secondary", min_value=0, value=0, step=1)
    
    st.markdown("---")
    
    # Calculate Requirements
    st.subheader(f"🏗️ Infrastructure Requirements ({selected_year})")
    
    requirements = []
    
    for _, row in district_data_both.iterrows():
        level = row['Education Level']
        
        if level == 'University':
            continue
        
        if f'{selected_year} Adjusted' in row.index:
            students = int(row[f'{selected_year} Adjusted'])
            capacity = CLASSROOM_CAPACITY[level]
            
            # Get male and female counts
            male_row = district_data_male[district_data_male['Education Level'] == level]
            female_row = district_data_female[district_data_female['Education Level'] == level]
            
            male_students = int(male_row[f'{selected_year} Adjusted'].values[0]) if not male_row.empty else 0
            female_students = int(female_row[f'{selected_year} Adjusted'].values[0]) if not female_row.empty else 0
            
            required_classrooms = int(np.ceil(students / capacity)) if capacity > 0 else 0
            current = current_classrooms.get(level, 0)
            additional_classrooms = max(0, required_classrooms - current)
            desks_needed = int(np.ceil(students / STUDENTS_PER_DESK))
            
            # Calculate utilization
            utilization = (students / (current * capacity) * 100) if current > 0 and capacity > 0 else 0
            
            requirements.append({
                'Education Level': level,
                'Total Students': students,
                'Male': male_students,
                'Female': female_students,
                'Capacity': capacity,
                'Required Classrooms': required_classrooms,
                'Current': current,
                'Additional Needed': additional_classrooms,
                'Desks Needed': desks_needed,
                'Utilization (%)': utilization,
                'Status': '✅' if additional_classrooms == 0 else '⚠️'
            })
    
    if requirements:
        req_df = pd.DataFrame(requirements)
        
        # Summary Metrics
        col1, col2, col3, col4, col5 = st.columns(5)
        
        with col1:
            st.metric("👨‍🎓 Total Students", format_number(req_df['Total Students'].sum()))
        with col2:
            st.metric("🏫 Classrooms Needed", format_number(req_df['Required Classrooms'].sum()))
        with col3:
            total_additional = req_df['Additional Needed'].sum()
            st.metric("➕ Additional Needed", format_number(total_additional),
                     delta="Build" if total_additional > 0 else "Sufficient",
                     delta_color="inverse" if total_additional > 0 else "off")
        with col4:
            st.metric("🪑 Desks Needed", format_number(req_df['Desks Needed'].sum()))
        with col5:
            avg_util = req_df[req_df['Current'] > 0]['Utilization (%)'].mean()
            st.metric("📊 Avg Utilization", f"{avg_util:.0f}%" if not pd.isna(avg_util) else "N/A")
        
        st.markdown("---")
        
        # Detailed Table
        st.subheader("📋 Detailed Requirements by Level")
        
        display_req = req_df.copy()
        display_req['Total Students'] = display_req['Total Students'].apply(format_number)
        display_req['Male'] = display_req['Male'].apply(format_number)
        display_req['Female'] = display_req['Female'].apply(format_number)
        display_req['Utilization (%)'] = display_req['Utilization (%)'].apply(lambda x: f"{x:.0f}%")
        
        st.dataframe(display_req, use_container_width=True)
        
        st.markdown("---")
        
        # Visualizations
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("📊 Classroom Gap Analysis")
            
            fig = go.Figure()
            fig.add_trace(go.Bar(
                name='Current',
                x=req_df['Education Level'],
                y=req_df['Current'],
                marker_color='lightblue',
                text=req_df['Current'],
                textposition='auto'
            ))
            fig.add_trace(go.Bar(
                name='Required',
                x=req_df['Education Level'],
                y=req_df['Required Classrooms'],
                marker_color='darkblue',
                text=req_df['Required Classrooms'],
                textposition='auto'
            ))
            
            fig.update_layout(
                barmode='group',
                height=400,
                xaxis_title="Education Level",
                yaxis_title="Number of Classrooms",
                hovermode='x unified'
            )
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            st.subheader("👥 Gender Distribution by Level")
            
            fig = go.Figure()
            fig.add_trace(go.Bar(
                name='Male',
                x=req_df['Education Level'],
                y=req_df['Male'],
                marker_color='#2196F3'
            ))
            fig.add_trace(go.Bar(
                name='Female',
                x=req_df['Education Level'],
                y=req_df['Female'],
                marker_color='#E91E63'
            ))
            
            fig.update_layout(
                barmode='stack',
                height=400,
                xaxis_title="Education Level",
                yaxis_title="Number of Students",
                hovermode='x unified'
            )
            st.plotly_chart(fig, use_container_width=True)
        
        st.markdown("---")
        
        # Recommendations
        st.subheader("💡 Infrastructure Recommendations")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.markdown("#### 🏗️ Construction Priorities")
            priority_levels = req_df[req_df['Additional Needed'] > 0].sort_values('Additional Needed', ascending=False)
            
            if not priority_levels.empty:
                for idx, row in priority_levels.iterrows():
                    st.markdown(f"""
                    **{row['Education Level']}**
                    - Additional classrooms needed: **{row['Additional Needed']}**
                    - Estimated students affected: **{row['Total Students']}**
                    - Additional desks: **{row['Desks Needed']}**
                    """)
            else:
                st.success("✅ All infrastructure needs are currently met!")
        
        with col2:
            st.markdown("#### 🎯 Gender-Sensitive Facilities")
            
            # Check if any level has significant female population
            high_female_levels = req_df[req_df['Female'] > req_df['Male'] * 0.9]
            
            if not high_female_levels.empty:
                st.markdown("""
                **Recommended Gender-Sensitive Facilities:**
                - 🚺 Separate, well-maintained sanitation facilities
                - 🔒 Safe and private changing areas
                - 💡 Well-lit pathways and common areas
                - 🪑 Ergonomic furniture for all students
                - 📚 Gender-inclusive learning materials
                """)
                
                # Calculate approximate facility needs
                total_female = req_df['Female'].sum()
                estimated_toilets = int(np.ceil(total_female / 50))  # 1 toilet per 50 females (example ratio)
                
                st.info(f"📊 Estimated female-specific toilets needed: **{estimated_toilets}** (based on 1 per 50 students)")
            else:
                st.info("Consider gender-sensitive infrastructure in all construction plans")
        
        st.markdown("---")
        
        # Download Report
        st.subheader("📥 Export Infrastructure Report")
        
        report_data = {
            'District': selected_district,
            'Analysis Year': selected_year,
            'Generated': datetime.now().strftime('%Y-%m-%d %H:%M'),
            'Total Students': int(req_df['Total Students'].sum()),
            'Male Students': int(req_df['Male'].sum()),
            'Female Students': int(req_df['Female'].sum()),
            'Total Classrooms Needed': int(req_df['Required Classrooms'].sum()),
            'Additional Classrooms Required': int(req_df['Additional Needed'].sum()),
            'Total Desks Needed': int(req_df['Desks Needed'].sum()),
            'Gender Parity Index': f"{(req_df['Female'].sum() / req_df['Male'].sum()):.3f}" if req_df['Male'].sum() > 0 else "N/A"
        }
        
        report_df = pd.DataFrame([report_data])
        csv = report_df.to_csv(index=False).encode('utf-8')
        
        col1, col2, col3 = st.columns([1, 1, 1])
        with col2:
            st.download_button(
                label="📥 Download Infrastructure Report",
                data=csv,
                file_name=f"{selected_district}_Infrastructure_{selected_year}.csv",
                mime="text/csv",
                use_container_width=True
            )

def show_district_analysis(data_sheets):
    """Enhanced district analysis with gender breakdown"""
    st.header("📊 District Analysis")
    st.markdown("**Detailed district-level analysis with gender disaggregation**")
    st.markdown("---")
    
    df = get_complete_forecast_df(data_sheets)
    
    # Selectors
    col1, col2 = st.columns(2)
    
    with col1:
        districts = sorted(df['District'].unique())
        selected_district = st.selectbox("🏘️ Select District", districts)
    
    with col2:
        selected_sex = st.selectbox("👥 Select Category", SEX_CATEGORIES)
    
    district_data = df[(df['District'] == selected_district) & (df['Sex'] == selected_sex)]
    
    if district_data.empty:
        st.warning("⚠️ No data available")
        return
    
    # Key Metrics
    st.subheader(f"🎯 Key Metrics: {selected_district} ({selected_sex})")
    
    col1, col2, col3, col4, col5 = st.columns(5)
    
    with col1:
        if f'{START_YEAR} Adjusted' in district_data.columns:
            total_start = district_data[f'{START_YEAR} Adjusted'].sum()
            st.metric(f"{START_YEAR}", format_number(total_start))
    
    with col2:
        current_year = datetime.now().year
        if f'{current_year} Adjusted' in district_data.columns:
            total_current = district_data[f'{current_year} Adjusted'].sum()
            st.metric(f"{current_year}", format_number(total_current))
    
    with col3:
        if f'{END_YEAR} Adjusted' in district_data.columns:
            total_end = district_data[f'{END_YEAR} Adjusted'].sum()
            st.metric(f"{END_YEAR}", format_number(total_end))
    
    with col4:
        if f'{START_YEAR} Adjusted' in district_data.columns and f'{END_YEAR} Adjusted' in district_data.columns:
            growth = ((total_end - total_start) / total_start) * 100 if total_start > 0 else 0
            st.metric("Growth Rate", f"{growth:.1f}%", delta=f"{growth:.1f}%")
    
    with col5:
        if 'Poverty Rate (%)' in district_data.columns:
            poverty_rate = district_data['Poverty Rate (%)'].iloc[0]
            if pd.notna(poverty_rate):
                st.metric("Poverty Rate", f"{poverty_rate:.1f}%")
    
    st.markdown("---")
    
    # If "Both sexes" is selected, show gender comparison
    if selected_sex == "Both sexes":
        st.subheader("👥 Gender Breakdown")
        
        male_data = df[(df['District'] == selected_district) & (df['Sex'] == 'Male')]
        female_data = df[(df['District'] == selected_district) & (df['Sex'] == 'Female')]
        
        col1, col2, col3 = st.columns(3)
        
        with col1:
            if f'{END_YEAR} Adjusted' in male_data.columns:
                male_total = male_data[f'{END_YEAR} Adjusted'].sum()
                st.metric("👨‍🎓 Male", format_number(male_total))
        
        with col2:
            if f'{END_YEAR} Adjusted' in female_data.columns:
                female_total = female_data[f'{END_YEAR} Adjusted'].sum()
                st.metric("👩‍🎓 Female", format_number(female_total))
        
        with col3:
            if male_total > 0:
                gpi = female_total / male_total
                st.metric("GPI", f"{gpi:.3f}",
                         delta="Balanced" if 0.97 <= gpi <= 1.03 else "Check",
                         delta_color="off" if 0.97 <= gpi <= 1.03 else "inverse")
        
        st.markdown("---")
    
    # Trend Chart
    st.subheader("📈 Enrollment Trends by Education Level")
    
    fig = go.Figure()
    
    for _, row in district_data.iterrows():
        level = row['Education Level']
        
        base_vals = []
        adj_vals = []
        years_with_data = []
        
        for year in YEARS:
            base_col = f'{year} Base'
            adj_col = f'{year} Adjusted'
            
            if base_col in row.index and adj_col in row.index:
                base_vals.append(row[base_col])
                adj_vals.append(row[adj_col])
                years_with_data.append(year)
        
        if years_with_data:
            fig.add_trace(go.Scatter(
                x=years_with_data, y=base_vals,
                mode='lines',
                name=f'{level} (Base)',
                line=dict(dash='dash'),
                opacity=0.5
            ))
            
            fig.add_trace(go.Scatter(
                x=years_with_data, y=adj_vals,
                mode='lines+markers',
                name=f'{level} (Adjusted)',
                line=dict(width=3)
            ))
    
    current_year = datetime.now().year
    fig.add_vline(x=current_year, line_dash="dot", line_color="red",
                 annotation_text=f"Current: {current_year}",
                 annotation_position="top right")
    
    fig.update_layout(
        height=500,
        xaxis_title="Year",
        yaxis_title="Number of Students",
        hovermode='x unified',
        legend=dict(orientation="v", yanchor="top", y=1, xanchor="left", x=1.02)
    )
    
    st.plotly_chart(fig, use_container_width=True)
    
    st.markdown("---")
    
    # Base vs Adjusted Comparison
    st.subheader(f"🔄 Base vs Adjusted Forecast ({END_YEAR})")
    
    comparison_data = []
    for _, row in district_data.iterrows():
        if f'{END_YEAR} Base' in row.index and f'{END_YEAR} Adjusted' in row.index:
            comparison_data.append({
                'Education Level': row['Education Level'],
                'Base': row[f'{END_YEAR} Base'],
                'Adjusted': row[f'{END_YEAR} Adjusted'],
                'Difference': row[f'{END_YEAR} Adjusted'] - row[f'{END_YEAR} Base'],
                'Impact (%)': ((row[f'{END_YEAR} Adjusted'] - row[f'{END_YEAR} Base']) / row[f'{END_YEAR} Base'] * 100) if row[f'{END_YEAR} Base'] > 0 else 0
            })
    
    if comparison_data:
        comp_df = pd.DataFrame(comparison_data)
        
        col1, col2 = st.columns([2, 1])
        
        with col1:
            fig = go.Figure()
            fig.add_trace(go.Bar(
                name='Base Forecast',
                x=comp_df['Education Level'],
                y=comp_df['Base'],
                marker_color='lightblue'
            ))
            fig.add_trace(go.Bar(
                name='Adjusted Forecast',
                x=comp_df['Education Level'],
                y=comp_df['Adjusted'],
                marker_color='darkblue'
            ))
            
            fig.update_layout(
                barmode='group',
                height=400,
                xaxis_title="Education Level",
                yaxis_title="Number of Students",
                hovermode='x unified'
            )
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            st.markdown("**📊 Impact Summary**")
            display_comp = comp_df[['Education Level', 'Difference', 'Impact (%)']].copy()
            display_comp['Difference'] = display_comp['Difference'].apply(lambda x: format_number(abs(x)))
            display_comp['Impact (%)'] = display_comp['Impact (%)'].apply(lambda x: f"{x:.1f}%")
            st.dataframe(display_comp, use_container_width=True)
    
    st.markdown("---")
    
    # Enrollment Rates
    st.subheader("📊 Enrollment Rates Analysis")
    
    col1, col2 = st.columns(2)
    
    with col1:
        if 'NER (%)' in district_data.columns:
            ner_data = district_data[['Education Level', 'NER (%)']].dropna()
            if not ner_data.empty:
                fig = px.bar(ner_data, x='Education Level', y='NER (%)',
                            title="Net Enrollment Rates (NER)",
                            color='NER (%)',
                            color_continuous_scale='Greens')
                fig.update_layout(height=350, showlegend=False)
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("💡 No NER data available")
    
    with col2:
        if 'GER (%)' in district_data.columns:
            ger_data = district_data[['Education Level', 'GER (%)']].dropna()
            if not ger_data.empty:
                fig = px.bar(ger_data, x='Education Level', y='GER (%)',
                            title="Gross Enrollment Rates (GER)",
                            color='GER (%)',
                            color_continuous_scale='Oranges')
                fig.update_layout(height=350, showlegend=False)
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("💡 No GER data available")

def show_trend_analysis(data_sheets):
    """Enhanced trend analysis with gender breakdown"""
    st.header("📈 Trend Analysis")
    st.markdown("**Compare trends across districts, education levels, and gender categories**")
    st.markdown("---")
    
    df = get_complete_forecast_df(data_sheets)
    
    # Selectors
    col1, col2, col3 = st.columns(3)
    
    with col1:
        selected_level = st.selectbox("🎓 Education Level", EDUCATION_LEVELS)
    
    with col2:
        selected_sex = st.selectbox("👥 Gender Category", SEX_CATEGORIES)
    
    with col3:
        num_districts = st.slider("📊 Number of Districts", 5, 20, 10)
    
    level_data = df[(df['Education Level'] == selected_level) & (df['Sex'] == selected_sex)]
    
    # Get top districts
    if f'{END_YEAR} Adjusted' in level_data.columns:
        top_districts = level_data.groupby('District')[f'{END_YEAR} Adjusted'].sum().sort_values(ascending=False).head(num_districts).index
        
        st.subheader(f"📊 {selected_level} - Top {num_districts} Districts ({selected_sex})")
        
        fig = go.Figure()
        
        for district in top_districts:
            dist_data = level_data[level_data['District'] == district].iloc[0]
            
            values = []
            years_with_data = []
            
            for year in YEARS:
                col_name = f'{year} Adjusted'
                if col_name in dist_data.index:
                    values.append(dist_data[col_name])
                    years_with_data.append(year)
            
            if years_with_data:
                fig.add_trace(go.Scatter(
                    x=years_with_data,
                    y=values,
                    mode='lines+markers',
                    name=district,
                    hovertemplate='<b>%{fullData.name}</b><br>Year: %{x}<br>Students: %{y:,.0f}<extra></extra>'
                ))
        
        current_year = datetime.now().year
        fig.add_vline(x=current_year, line_dash="dot", line_color="red",
                     annotation_text=f"Current: {current_year}",
                     annotation_position="top")
        
        fig.update_layout(
            height=600,
            xaxis_title="Year",
            yaxis_title="Number of Students",
            hovermode='x unified',
            legend=dict(orientation="v", yanchor="top", y=1, xanchor="left", x=1.02)
        )
        
        st.plotly_chart(fig, use_container_width=True)
        
        st.markdown("---")
        
        # Growth Rate Analysis
        st.subheader("📊 Year-over-Year Growth Analysis")
        
        growth_data = []
        for district in top_districts:
            dist_data = level_data[level_data['District'] == district].iloc[0]
            for i in range(len(YEARS) - 1):
                current_year_val = YEARS[i]
                next_year_val = YEARS[i + 1]
                
                current_col = f'{current_year_val} Adjusted'
                next_col = f'{next_year_val} Adjusted'
                
                if current_col in dist_data.index and next_col in dist_data.index:
                    current_val = dist_data[current_col]
                    next_val = dist_data[next_col]
                    
                    if current_val > 0:
                        growth_rate = ((next_val - current_val) / current_val) * 100
                        growth_data.append({
                            'District': district,
                            'Period': f'{current_year_val}-{next_year_val}',
                            'Growth Rate (%)': growth_rate
                        })
        
        if growth_data:
            growth_df = pd.DataFrame(growth_data)
            
            col1, col2 = st.columns(2)
            
            with col1:
                fig = px.box(growth_df, x='Period', y='Growth Rate (%)',
                            title="Growth Rate Distribution Over Time",
                            color_discrete_sequence=['teal'])
                fig.update_layout(height=400)
                st.plotly_chart(fig, use_container_width=True)
            
            with col2:
                avg_growth_by_district = growth_df.groupby('District')['Growth Rate (%)'].mean().reset_index()
                avg_growth_by_district = avg_growth_by_district.sort_values('Growth Rate (%)', ascending=True)
                
                fig = px.bar(avg_growth_by_district, x='Growth Rate (%)', y='District',
                            orientation='h',
                            title="Average Growth Rate by District",
                            color='Growth Rate (%)',
                            color_continuous_scale='RdYlGn')
                fig.update_layout(height=400, showlegend=False)
                st.plotly_chart(fig, use_container_width=True)

def show_education_comparison(data_sheets):
    """Enhanced education level comparison with gender analysis"""
    st.header("🎯 Education Level Comparison")
    st.markdown("**Comprehensive analysis across education levels with gender breakdown**")
    st.markdown("---")
    
    df = get_complete_forecast_df(data_sheets)
    
    # Year selector
    available_years = [y for y in YEARS if f'{y} Adjusted' in df.columns]
    if not available_years:
        st.error("No year data available")
        return
    
    selected_year = st.selectbox("📅 Select Year", available_years, index=len(available_years)-1)
    
    # Overview by education level
    st.subheader(f"📊 Student Distribution ({selected_year})")
    
    col1, col2 = st.columns(2)
    
    with col1:
        # Total students by level
        df_both = df[df['Sex'] == 'Both sexes']
        level_totals = df_both.groupby('Education Level')[f'{selected_year} Adjusted'].sum().reset_index()
        level_totals.columns = ['Education Level', 'Total Students']
        level_totals = level_totals.sort_values('Total Students', ascending=False)
        
        fig = px.bar(level_totals, x='Education Level', y='Total Students',
                    title="Total Students by Education Level",
                    color='Total Students',
                    color_continuous_scale='Viridis',
                    text='Total Students')
        fig.update_traces(texttemplate='%{text:,.0f}', textposition='outside')
        fig.update_layout(height=400, showlegend=False)
        st.plotly_chart(fig, use_container_width=True)
    
    with col2:
        # Gender breakdown by level
        gender_by_level = []
        for level in EDUCATION_LEVELS:
            male_total = df[(df['Sex'] == 'Male') & (df['Education Level'] == level)][f'{selected_year} Adjusted'].sum()
            female_total = df[(df['Sex'] == 'Female') & (df['Education Level'] == level)][f'{selected_year} Adjusted'].sum()
            
            gender_by_level.append({
                'Education Level': level,
                'Male': male_total,
                'Female': female_total
            })
        
        gender_df = pd.DataFrame(gender_by_level)
        
        fig = go.Figure()
        fig.add_trace(go.Bar(
            name='Male',
            x=gender_df['Education Level'],
            y=gender_df['Male'],
            marker_color='#2196F3'
        ))
        fig.add_trace(go.Bar(
            name='Female',
            x=gender_df['Education Level'],
            y=gender_df['Female'],
            marker_color='#E91E63'
        ))
        
        fig.update_layout(
            barmode='group',
            title="Male vs Female Distribution by Level",
            xaxis_title="Education Level",
            yaxis_title="Number of Students",
            height=400,
            hovermode='x unified'
        )
        st.plotly_chart(fig, use_container_width=True)
    
    st.markdown("---")
    
    # Detailed comparison table
    st.subheader("📋 Detailed Level Comparison")
    
    comparison_data = []
    for level in EDUCATION_LEVELS:
        level_both = df_both[df_both['Education Level'] == level]
        level_male = df[(df['Sex'] == 'Male') & (df['Education Level'] == level)]
        level_female = df[(df['Sex'] == 'Female') & (df['Education Level'] == level)]
        
        if f'{selected_year} Adjusted' in level_both.columns:
            total = level_both[f'{selected_year} Adjusted'].sum()
            male_count = level_male[f'{selected_year} Adjusted'].sum()
            female_count = level_female[f'{selected_year} Adjusted'].sum()
            
            gpi = female_count / male_count if male_count > 0 else 0
            
            comparison_data.append({
                'Education Level': level,
                'Total': total,
                'Male': male_count,
                'Female': female_count,
                'GPI': gpi,
                'Districts': level_both['District'].nunique()
            })
    
    if comparison_data:
        comp_df = pd.DataFrame(comparison_data)
        
        display_comp = comp_df.copy()
        display_comp['Total'] = display_comp['Total'].apply(format_number)
        display_comp['Male'] = display_comp['Male'].apply(format_number)
        display_comp['Female'] = display_comp['Female'].apply(format_number)
        display_comp['GPI'] = display_comp['GPI'].apply(lambda x: f"{x:.3f}")
        
        st.dataframe(display_comp, use_container_width=True)
    
    st.markdown("---")
    
    # Heatmap
    st.subheader("🗺️ District-Level Heatmap")
    
    # Create pivot table
    pivot_data = df_both.pivot_table(
        values=f'{selected_year} Adjusted',
        index='District',
        columns='Education Level',
        aggfunc='sum'
    )
    
    fig = px.imshow(pivot_data,
                   labels=dict(x="Education Level", y="District", color="Students"),
                   aspect="auto",
                   color_continuous_scale='YlOrRd')
    fig.update_layout(height=800)
    st.plotly_chart(fig, use_container_width=True)
    
    st.markdown("---")
    
    # Top districts per level
    st.subheader("🏆 Top Districts by Education Level")
    
    for level in EDUCATION_LEVELS:
        with st.expander(f"📚 {level}"):
            level_data = df_both[df_both['Education Level'] == level]
            if f'{selected_year} Adjusted' in level_data.columns:
                top_5 = level_data.nlargest(5, f'{selected_year} Adjusted')[['District', f'{selected_year} Adjusted']]
                top_5.columns = ['District', 'Students']
                
                fig = px.bar(top_5, x='District', y='Students',
                            title=f"Top 5 Districts - {level}",
                            color='Students',
                            color_continuous_scale='Viridis',
                            text='Students')
                fig.update_traces(texttemplate='%{text:,.0f}', textposition='outside')
                fig.update_layout(height=300, showlegend=False)
                st.plotly_chart(fig, use_container_width=True)

def show_yearly_breakdown(data_sheets):
    """Enhanced yearly breakdown with gender analysis"""
    st.header("📅 Yearly Breakdown Analysis")
    st.markdown("**Comprehensive yearly analysis with gender disaggregation**")
    st.markdown("---")
    
    df = get_complete_forecast_df(data_sheets)
    
    # Selectors
    available_years = [y for y in YEARS if f'{y} Adjusted' in df.columns]
    if not available_years:
        st.error("No year data available")
        return
    
    col1, col2 = st.columns(2)
    
    with col1:
        selected_year = st.selectbox("📅 Select Year", available_years,
                                     index=len(available_years)-1)
    
    with col2:
        selected_sex = st.selectbox("👥 Select Category", SEX_CATEGORIES)
    
    year_data = df[df['Sex'] == selected_sex]
    
    # Year status
    current_year = datetime.now().year
    year_status = "Historical" if selected_year < current_year else ("Current" if selected_year == current_year else "Projected")
    
    # Summary
    st.subheader(f"📊 Summary for {selected_year} ({selected_sex}) - {year_status} Data")
    
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        if f'{selected_year} Adjusted' in year_data.columns:
            total = year_data[f'{selected_year} Adjusted'].sum()
            st.metric("Total Students", format_number(total))
    
    with col2:
        if f'{selected_year} Adjusted' in year_data.columns:
            by_level = year_data.groupby('Education Level')[f'{selected_year} Adjusted'].sum()
            if not by_level.empty:
                largest_level = by_level.idxmax()
                st.metric("Largest Level", largest_level)
    
    with col3:
        districts_count = year_data['District'].nunique()
        st.metric("Districts", districts_count)
    
    with col4:
        if f'{selected_year} Adjusted' in year_data.columns:
            avg_per_district = total / districts_count if districts_count > 0 else 0
            st.metric("Avg per District", format_number(avg_per_district))
    
    st.markdown("---")
    
    # Gender comparison if "Both sexes" selected
    if selected_sex == "Both sexes":
        st.subheader("👥 Gender Breakdown")
        
        col1, col2, col3 = st.columns(3)
        
        male_total = df[(df['Sex'] == 'Male')][f'{selected_year} Adjusted'].sum()
        female_total = df[(df['Sex'] == 'Female')][f'{selected_year} Adjusted'].sum()
        
        with col1:
            st.metric("👨‍🎓 Male Students", format_number(male_total))
        
        with col2:
            st.metric("👩‍🎓 Female Students", format_number(female_total))
        
        with col3:
            gpi = female_total / male_total if male_total > 0 else 0
            st.metric("Gender Parity Index", f"{gpi:.3f}",
                     delta="Balanced" if 0.97 <= gpi <= 1.03 else "Check",
                     delta_color="off" if 0.97 <= gpi <= 1.03 else "inverse")
        
        st.markdown("---")
    
    # District comparison
    st.subheader(f"🏘️ All Districts Comparison ({selected_year})")
    
    if f'{selected_year} Adjusted' in year_data.columns:
        district_totals = year_data.groupby('District')[f'{selected_year} Adjusted'].sum().sort_values(ascending=True)
        
        fig = px.bar(district_totals, orientation='h',
                    labels={'value': 'Students', 'District': 'District'},
                    title=f"Student Population by District - {selected_year}",
                    color=district_totals.values,
                    color_continuous_scale='Teal')
        fig.update_layout(height=max(400, len(district_totals) * 20), showlegend=False)
        st.plotly_chart(fig, use_container_width=True)
    
    st.markdown("---")
    
    # Education level breakdown
    st.subheader(f"📚 Education Level Breakdown ({selected_year})")
    
    if f'{selected_year} Adjusted' in year_data.columns:
        level_breakdown = year_data.groupby('Education Level')[f'{selected_year} Adjusted'].sum().reset_index()
        level_breakdown.columns = ['Education Level', 'Students']
        
        col1, col2 = st.columns(2)
        
        with col1:
            fig = px.bar(level_breakdown, x='Education Level', y='Students',
                        title="Students by Education Level",
                        color='Students',
                        color_continuous_scale='Teal',
                        text='Students')
            fig.update_traces(texttemplate='%{text:,.0f}', textposition='outside')
            fig.update_layout(height=400, showlegend=False)
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            fig = px.pie(level_breakdown, values='Students', names='Education Level',
                        title="Distribution by Level",
                        hole=0.3)
            fig.update_traces(textposition='inside', textinfo='percent+label')
            fig.update_layout(height=400)
            st.plotly_chart(fig, use_container_width=True)

def show_growth_rates(data_sheets):
    """Enhanced growth rate analysis"""
    st.header("📉 Growth Rate Analysis")
    st.markdown("**Comprehensive growth rate analysis across districts and demographics**")
    st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
    
    if 'Growth_Rates' not in data_sheets:
        st.warning("⚠️ Growth rate data not available")
        return
    
    growth_df = data_sheets['Growth_Rates']
    growth_df.columns = [clean_text(col) for col in growth_df.columns]
    
    avg_growth_df = data_sheets.get('Avg_Growth_Rates', None)
    if avg_growth_df is not None:
        avg_growth_df.columns = [clean_text(col) for col in avg_growth_df.columns]
    
    # Gender selector if available
    if 'Sex' in growth_df.columns:
        selected_sex = st.selectbox("👥 Gender Category", SEX_CATEGORIES)
        growth_filtered = growth_df[growth_df['Sex'] == selected_sex]
    else:
        growth_filtered = growth_df
        selected_sex = "All"
    
    # Statistics
    st.subheader(f"📊 Growth Rate Statistics ({selected_sex})")
    
    growth_col = 'Growth Rate (%)' if 'Growth Rate (%)' in growth_filtered.columns else growth_filtered.columns[-1]
    
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        avg_growth = growth_filtered[growth_col].mean()
        st.metric("Average Growth", f"{avg_growth:.2f}%")
    
    with col2:
        max_growth = growth_filtered[growth_col].max()
        st.metric("Maximum Growth", f"{max_growth:.2f}%")
    
    with col3:
        min_growth = growth_filtered[growth_col].min()
        st.metric("Minimum Growth", f"{min_growth:.2f}%")
    
    with col4:
        std_growth = growth_filtered[growth_col].std()
        st.metric("Std Deviation", f"{std_growth:.2f}%")
    
    st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
    
    # Distribution
    st.subheader("📈 Growth Rate Distribution")
    
    fig = px.histogram(growth_filtered, x=growth_col, nbins=40,
                      color_discrete_sequence=['teal'])
    fig.add_vline(x=0, line_dash="dash", line_color="red",
                 annotation_text="No Growth")
    fig.update_layout(height=400, xaxis_title="Growth Rate (%)", yaxis_title="Frequency")
    st.plotly_chart(fig, use_container_width=True)
    
    add_chart_explanation(
        "Growth Distribution",
        "This histogram shows how growth rates are distributed. "
        "A normal bell curve indicates balanced growth. Skewed distributions suggest uneven growth patterns across districts. "
        "The red line at 0% marks no growth - bars to the right show growth, bars to the left show decline."
    )
    
    # Growth by sex category
    if 'Sex' in growth_df.columns and selected_sex == "Both sexes":
        st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
        st.subheader("👥 Growth Rates by Gender")
        
        fig = px.box(growth_df, x='Sex', y=growth_col,
                    color='Sex',
                    title="Growth Rate Distribution by Gender Category",
                    color_discrete_map={
                        'Male': '#4facfe',
                        'Female': '#fa709a',
                        'Both sexes': '#764ba2'
                    })
        fig.update_layout(height=400)
        st.plotly_chart(fig, use_container_width=True)
        
        add_chart_explanation(
            "Gender Growth Comparison",
            "Box plots show the distribution of growth rates for each gender category. "
            "The box shows the interquartile range (middle 50% of data), the line inside is the median. "
            "Whiskers extend to show the full range. Compare boxes to identify if one gender has different growth patterns."
        )
    
    # Average growth by district
    if avg_growth_df is not None and 'Avg Growth Rate (%)' in avg_growth_df.columns:
        st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
        st.subheader("🏘️ Average Growth Rate by District")
        
        # Filter for selected sex if available
        if 'Sex' in avg_growth_df.columns:
            avg_both = avg_growth_df[avg_growth_df['Sex'] == selected_sex].sort_values('Avg Growth Rate (%)', ascending=True)
        else:
            avg_both = avg_growth_df.sort_values('Avg Growth Rate (%)', ascending=True)
        
        if not avg_both.empty:
            fig = px.bar(avg_both, x='Avg Growth Rate (%)', y='District',
                        orientation='h',
                        title=f"Average Population Growth Rate by District ({selected_sex})",
                        labels={'Avg Growth Rate (%)': 'Average Growth Rate (%)'},
                        color='Avg Growth Rate (%)',
                        color_continuous_scale='RdYlGn')
            fig.add_vline(x=0, line_dash="dash", line_color="gray",
                         annotation_text="No Growth")
            fig.update_layout(height=max(400, len(avg_both) * 20), showlegend=False)
            st.plotly_chart(fig, use_container_width=True)
            
            add_chart_explanation(
                "District Growth Rates",
                "This horizontal bar chart ranks districts by their average growth rate. "
                "Green bars indicate positive growth (population increasing), yellow is moderate, red indicates decline. "
                "Districts on the right are growing fastest and may need infrastructure expansion. "
                "Districts on the left are declining and may need retention or migration analysis."
            )
    
    # Time series of growth rates
    if 'District' in growth_filtered.columns and 'Period' in growth_filtered.columns:
        st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
        st.subheader("📅 Growth Rates Over Time")
        
        # Select districts
        districts = sorted(growth_filtered['District'].unique())
        default_districts = districts[:5] if len(districts) >= 5 else districts
        selected_districts = st.multiselect("🏘️ Select Districts to Compare (max 10)", 
                                           districts, 
                                           default=default_districts,
                                           max_selections=10)
        
        if selected_districts:
            filtered_growth = growth_filtered[growth_filtered['District'].isin(selected_districts)]
            
            fig = px.line(filtered_growth, x='Period', y=growth_col,
                         color='District',
                         markers=True,
                         title=f"Year-over-Year Growth Rates ({selected_sex})",
                         labels={growth_col: 'Growth Rate (%)'})
            fig.add_hline(y=0, line_dash="dash", line_color="red",
                         annotation_text="No Growth")
            fig.update_layout(height=500, hovermode='x unified')
            st.plotly_chart(fig, use_container_width=True)
            
            add_chart_explanation(
                "Growth Trend Analysis",
                "This line chart shows how growth rates change over time for selected districts. "
                "Upward trends indicate accelerating growth. Downward trends suggest slowing growth or increasing decline. "
                "Lines crossing the 0% line indicate a shift from growth to decline or vice versa. "
                "Use this to identify districts with volatile or stable growth patterns."
            )
    
    # Summary statistics table
    if 'District' in growth_filtered.columns and 'Education Level' in growth_filtered.columns:
        st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
        st.subheader("📊 Growth Statistics by Education Level")
        
        level_stats = growth_filtered.groupby('Education Level')[growth_col].agg(['mean', 'min', 'max', 'std']).reset_index()
        level_stats.columns = ['Education Level', 'Average (%)', 'Minimum (%)', 'Maximum (%)', 'Std Dev (%)']
        
        # Format the numbers
        for col in ['Average (%)', 'Minimum (%)', 'Maximum (%)', 'Std Dev (%)']:
            level_stats[col] = level_stats[col].apply(lambda x: f"{x:.2f}")
        
        st.dataframe(level_stats, use_container_width=True)
        
        add_chart_explanation(
            "Level Statistics",
            "This table summarizes growth rate statistics for each education level. "
            "Average shows typical growth, Min/Max show the range, and Std Dev indicates variability. "
            "High standard deviation suggests inconsistent growth across districts at that level."
        )

def show_data_explorer(data_sheets):
    """Enhanced data explorer with better filtering"""
    st.header("🔍 Data Explorer")
    st.markdown("**Interactive data exploration and export tool**")
    st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
    
    sheet_names = list(data_sheets.keys())
    selected_sheet = st.selectbox("📄 Select Data Sheet", sheet_names)
    
    df = data_sheets[selected_sheet].copy()
    
    st.subheader(f"📊 {clean_text(selected_sheet)}")
    
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Total Rows", f"{len(df):,}")
    with col2:
        st.metric("Total Columns", len(df.columns))
    with col3:
        memory_kb = df.memory_usage(deep=True).sum() / 1024
        st.metric("Memory Usage", f"{memory_kb:.1f} KB")
    
    st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
    
    # Enhanced filters
    with st.expander("🔧 Filters & Options", expanded=True):
        col1, col2, col3 = st.columns(3)
        
        with col1:
            if 'District' in df.columns:
                districts = ['All'] + sorted(df['District'].unique().tolist())
                selected_dist = st.selectbox("🏘️ Filter by District", districts)
                if selected_dist != 'All':
                    df = df[df['District'] == selected_dist]
        
        with col2:
            if 'Education Level' in df.columns:
                levels = ['All'] + sorted(df['Education Level'].unique().tolist())
                selected_level = st.selectbox("🎓 Filter by Education Level", levels)
                if selected_level != 'All':
                    df = df[df['Education Level'] == selected_level]
        
        with col3:
            if 'Sex' in df.columns:
                sex = ['All'] + SEX_CATEGORIES
                selected_sex = st.selectbox("👥 Filter by Sex", sex)
                if selected_sex != 'All':
                    df = df[df['Sex'] == selected_sex]
    
    # Display data
    st.subheader("📋 Data Table")
    st.dataframe(df, use_container_width=True, height=600)
    
    add_chart_explanation(
        "Data Table",
        "Use the filters above to narrow down the data. You can sort by clicking column headers. "
        "Download buttons below allow exporting filtered data in CSV or Excel format. "
        "The table shows all records matching your filter criteria."
    )
    
    # Download section
    st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
    st.subheader("📥 Export Data")
    
    col1, col2 = st.columns(2)
    
    with col1:
        csv = df.to_csv(index=False).encode('utf-8')
        st.download_button(
            label="📥 Download as CSV",
            data=csv,
            file_name=f"{selected_sheet}_filtered_{datetime.now().strftime('%Y%m%d')}.csv",
            mime="text/csv",
            use_container_width=True,
            help="Download the filtered data as CSV for use in Excel, Python, R, or other tools"
        )
    
    with col2:
        from io import BytesIO
        buffer = BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name=selected_sheet[:31])
        
        st.download_button(
            label="📥 Download as Excel",
            data=buffer.getvalue(),
            file_name=f"{selected_sheet}_filtered_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            help="Download the filtered data as Excel workbook with formatting"
        )
    
    # Statistics section
    st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
    st.subheader("📊 Column Statistics")
    
    numeric_cols = df.select_dtypes(include=[np.number]).columns.tolist()
    if numeric_cols:
        selected_col = st.selectbox("📈 Select Column for Statistical Analysis", numeric_cols)
        
        col1, col2, col3, col4, col5 = st.columns(5)
        
        with col1:
            st.metric("Mean", f"{df[selected_col].mean():,.2f}")
        with col2:
            st.metric("Median", f"{df[selected_col].median():,.2f}")
        with col3:
            st.metric("Std Dev", f"{df[selected_col].std():,.2f}")
        with col4:
            st.metric("Min", f"{df[selected_col].min():,.2f}")
        with col5:
            st.metric("Max", f"{df[selected_col].max():,.2f}")
        
        # Distribution plots
        col1, col2 = st.columns(2)
        
        with col1:
            fig = px.histogram(df, x=selected_col, nbins=30,
                              color_discrete_sequence=['#764ba2'],
                              title=f"Distribution of {clean_text(selected_col)}")
            fig.update_layout(height=400, xaxis_title=clean_text(selected_col), 
                            yaxis_title="Frequency")
            st.plotly_chart(fig, use_container_width=True)
            
            add_chart_explanation(
                "Distribution Histogram",
                "This histogram shows how values are distributed across ranges. "
                "A bell-shaped curve indicates normal distribution. "
                "Skewed distributions suggest concentration in certain ranges. "
                "Multiple peaks may indicate distinct groups or categories in the data."
            )
        
        with col2:
            fig = px.box(df, y=selected_col,
                        color_discrete_sequence=['#667eea'],
                        title=f"Box Plot of {clean_text(selected_col)}")
            fig.update_layout(height=400, yaxis_title=clean_text(selected_col))
            st.plotly_chart(fig, use_container_width=True)
            
            add_chart_explanation(
                "Box Plot Analysis",
                "The box plot shows statistical distribution: "
                "• Box: Middle 50% of data (interquartile range) "
                "• Line in box: Median value "
                "• Whiskers: Extent of most data points "
                "• Dots: Potential outliers beyond typical range. "
                "Use this to identify unusual values and data spread."
            )
    else:
        st.info("💡 No numeric columns available for statistical analysis")
    
    # Data preview section
    st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
    st.subheader("👀 Quick Data Preview")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("**First 5 Rows**")
        st.dataframe(df.head(), use_container_width=True)
    
    with col2:
        st.markdown("**Last 5 Rows**")
        st.dataframe(df.tail(), use_container_width=True)
    
    # Data info
    st.markdown('<div class="section-divider"></div>', unsafe_allow_html=True)
    st.subheader("ℹ️ Dataset Information")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("**Column Types:**")
        dtype_counts = df.dtypes.value_counts()
        for dtype, count in dtype_counts.items():
            st.write(f"• {dtype}: {count} columns")
    
    with col2:
        st.markdown("**Missing Values:**")
        missing = df.isnull().sum()
        missing_pct = (missing / len(df) * 100).round(2)
        cols_with_missing = missing[missing > 0]
        
        if len(cols_with_missing) > 0:
            for col in cols_with_missing.index[:5]:  # Show top 5
                st.write(f"• {clean_text(col)}: {missing[col]} ({missing_pct[col]}%)")
            if len(cols_with_missing) > 5:
                st.write(f"• ... and {len(cols_with_missing) - 5} more columns")
        else:
            st.success("✅ No missing values detected!")

# Run the app
if __name__ == "__main__":
    main()