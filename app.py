import streamlit as st
import pandas as pd
from datetime import datetime
import os
import ast
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
import json
import warnings
from io import BytesIO
warnings.filterwarnings('ignore')

# Optional imports for advanced export
try:
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

try:
    import openpyxl
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False


def detect_column(df, keywords):
    cols = [c for c in df.columns if any(k.lower() in c.lower() for k in keywords)]
    return cols[0] if cols else None


def parse_salary(df):
    # Find salary-like columns
    salary_col = detect_column(df, ["salary", "pay", "compensation"]) 
    if not salary_col:
        return None, df

    # Try to coerce to numeric, handle ranges like "3000-5000"
    s = df[salary_col].astype(str).str.replace(',','')
    def to_num(x):
        x = x.strip()
        if x == '' or x.lower() in ['nan','none']:
            return None
        if '-' in x:
            parts = [p for p in x.split('-') if p.strip().replace('.','',1).isdigit()]
            try:
                nums = [float(p) for p in parts]
                return sum(nums)/len(nums) if nums else None
            except:
                return None
        try:
            return float(x)
        except:
            # extract digits
            import re
            m = re.search(r"\d+[\d,.]*", x)
            if m:
                return float(m.group(0).replace(',',''))
            return None

    df['_parsed_salary'] = s.apply(to_num)
    return '_parsed_salary', df


def parse_date_column(df):
    date_col = detect_column(df, ["expiryDate", "closing", "deadline", "end_date", "close_date", "apply_by"])
    return date_col


def parse_categories(val):
    if pd.isna(val):
        return []
    if isinstance(val, (list, tuple)):
        return [str(v).strip() for v in val if str(v).strip()]
    if isinstance(val, str):
        s = val.strip()
        if s == '':
            return []
        # Try to parse Python/JSON-like lists
        try:
            parsed = ast.literal_eval(s)
            if isinstance(parsed, (list, tuple)):
                return [str(v).strip() for v in parsed if str(v).strip()]
        except Exception:
            pass
        for sep in ['|', ';', '/', ',']:
            if sep in s:
                parts = [p.strip() for p in s.split(sep) if p.strip()]
                if parts:
                    return parts
        return [s]
    return [str(val)]


# ============================================================================
# HELPER FUNCTIONS FOR ADVANCED VIEWS (GOV & RECRUITER)
# ============================================================================
def extract_primary_category(val):
    """Extract primary category from various formats"""
    
    def get_category_from_item(item):
        """Helper to extract category name from a dict or stringified dict"""
        if isinstance(item, dict):
            return item.get('category', 'Other')
        if isinstance(item, str):
            item = item.strip()
            # If it looks like a dict string
            if item.startswith("{") and "category" in item:
                try:
                    import ast
                    d = ast.literal_eval(item)
                    if isinstance(d, dict):
                        return d.get('category', 'Other')
                except:
                    pass
        return str(item)

    # Handle lists (e.g. from parsed JSON)
    if isinstance(val, list):
        if len(val) > 0:
            return get_category_from_item(val[0])
        return 'Other'

    if pd.isna(val) or val == '':
        return 'Other'
    
    # Handle strings
    if isinstance(val, str):
        val = val.strip()
        try:
            # Try to parse as JSON or Python structure
            if (val.startswith('[') and val.endswith(']')) or (val.startswith('{') and val.endswith('}')):
                import ast
                parsed = ast.literal_eval(val)
                
                if isinstance(parsed, list) and len(parsed) > 0:
                    return get_category_from_item(parsed[0])
                if isinstance(parsed, dict):
                    return get_category_from_item(parsed)
            
            # Try splitting by common separators for plain strings
            for sep in ['|', ';', ',']:
                if sep in val:
                    # Check if the split part looks like a dict
                    part = val.split(sep)[0].strip()
                    if part.startswith('{'): 
                        continue # Don't split if it breaks a dict
                    return part
        except:
            pass
            
    return str(val)

def calculate_employment_heatmap_data(_df):
    """Generate employment heatmap data by sector and time period."""
    if 'year_month' not in _df.columns:
        return pd.DataFrame()
        
    heatmap_data = _df.groupby(['year_month', 'primary_category']).agg({
        'job_id': 'count',
        'salary': 'mean'
    }).reset_index()
    
    heatmap_data.columns = ['Period', 'Sector', 'Posting_Count', 'Avg_Salary']
    heatmap_data['Period'] = heatmap_data['Period'].astype(str)
    
    return heatmap_data

def calculate_skill_gaps(_df):
    """Analyze current market skills vs. emerging needs."""
    if len(_df) == 0 or _df.empty:
        return {}, {}
    
    # Use title and categories for skill extraction
    text_col = 'title' if 'title' in _df.columns else _df.columns[0]
    cat_col = 'categories' if 'categories' in _df.columns else None
    
    searchable_text = _df[text_col].fillna('').str.lower()
    if cat_col:
        searchable_text += ' ' + _df[cat_col].astype(str).str.lower()
    
    # Extract skills (simplified list)
    common_skills = {
        'Python': searchable_text.str.contains('python', case=False).sum(),
        'Java': searchable_text.str.contains('java', case=False).sum(),
        'JavaScript': searchable_text.str.contains('javascript|node', case=False).sum(),
        'SQL': searchable_text.str.contains('sql|database', case=False).sum(),
        'Cloud': searchable_text.str.contains('aws|azure|gcp|cloud', case=False).sum(),
        'Data': searchable_text.str.contains('data|analytics', case=False).sum(),
        'AI/ML': searchable_text.str.contains('ai|machine learning', case=False).sum(),
    }
    
    emerging_skills = {
        'Cloud': common_skills['Cloud'],
        'AI/ML': common_skills['AI/ML'],
        'Data': common_skills['Data'],
        'DevOps': searchable_text.str.contains('devops|docker', case=False).sum(),
        'Cybersecurity': searchable_text.str.contains('security|cyber', case=False).sum(),
    }
    
    return common_skills, emerging_skills

def calculate_labor_shortage_index(_df):
    """Calculate Labor Shortage Index for government users."""
    shortage_index = {}
    
    if 'primary_category' not in _df.columns:
        return {}
        
    for sector in _df['primary_category'].unique():
        sector_data = _df[_df['primary_category'] == sector]
        
        # Simplified metrics based on available data
        posting_count = len(sector_data)
        posting_score = min((posting_count / len(_df)) * 200, 100)
        
        # Salary impact (higher salary -> higher demand/shortage)
        avg_salary = sector_data['salary'].mean() if 'salary' in sector_data.columns else 0
        salary_score = min((avg_salary / 5000) * 50, 50)
        
        # Views/Apps if available
        views_score = 50 # Default
        if 'views' in sector_data.columns:
            avg_views = sector_data['views'].mean()
            views_score = max(100 - min((avg_views / 100) * 50, 100), 0)
            
        index = (posting_score * 0.4 + salary_score * 0.3 + views_score * 0.3)
        shortage_index[sector] = round(index, 2)
    
    return dict(sorted(shortage_index.items(), key=lambda x: x[1], reverse=True))

def create_employment_heatmap(heatmap_data):
    """Create interactive employment heatmap."""
    if len(heatmap_data) == 0:
        return go.Figure()
    
    pivot_data = heatmap_data.pivot_table(
        values='Posting_Count',
        index='Sector',
        columns='Period',
        fill_value=0
    )
    
    fig = go.Figure(data=go.Heatmap(
        z=pivot_data.values,
        x=pivot_data.columns,
        y=pivot_data.index,
        colorscale='YlOrRd'
    ))
    
    fig.update_layout(
        title='Employment Heatmap',
        height=500,
        template='plotly_white'
    )
    return fig

def create_labor_shortage_gauge(shortage_index, sector):
    """Create gauge chart for Labor Shortage Index."""
    value = shortage_index.get(sector, 50)
    
    fig = go.Figure(go.Indicator(
        mode="gauge+number",
        value=value,
        title={'text': f"Shortage Index - {sector}"},
        gauge={'axis': {'range': [None, 100]},
               'bar': {'color': "#f57c00"}}
    ))
    fig.update_layout(height=300)
    return fig

def create_trend_with_ma(df, window=3):
    """Create trend analysis."""
    if 'year_month' not in df.columns:
        return go.Figure()
        
    trend_data = df.groupby('year_month').size().reset_index(name='count')
    trend_data['year_month'] = trend_data['year_month'].astype(str)
    trend_data['ma'] = trend_data['count'].rolling(window=window, center=True).mean()
    
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=trend_data['year_month'], y=trend_data['count'], mode='lines+markers', name='Actual'))
    fig.add_trace(go.Scatter(x=trend_data['year_month'], y=trend_data['ma'], mode='lines', name='Moving Avg', line=dict(dash='dash')))
    
    fig.update_layout(title='Job Postings Trend', height=400)
    return fig

def prepare_dataframe_for_advanced_views(df):
    """Ensure standard columns exist for advanced views"""
    # 1. Salary
    if 'average_salary' in df.columns:
        df['salary'] = df['average_salary']
    elif '_parsed_salary' in df.columns:
        df['salary'] = df['_parsed_salary']
    else:
        df['salary'] = 0
        
    # 2. Categories / Sector
    if 'primary_category' not in df.columns:
        if '_parsed_categories' in df.columns:
            # Force re-extraction to ensure clean strings
            df['primary_category'] = df['_parsed_categories'].apply(extract_primary_category)
        elif 'categories' in df.columns:
            df['primary_category'] = df['categories'].apply(extract_primary_category)
        elif 'industry' in df.columns:
            df['primary_category'] = df['industry']
        else:
            df['primary_category'] = 'Unspecified'
    else:
        # If primary_category exists but looks messy (contains dict syntax), re-clean it
        sample = df['primary_category'].dropna().iloc[0] if not df['primary_category'].dropna().empty else ""
        if isinstance(sample, str) and ('{' in sample or '[' in sample):
             df['primary_category'] = df['primary_category'].apply(extract_primary_category)
            
    # 3. Dates
    date_col = detect_column(df, ["expiryDate", "closing", "deadline", "end_date", "close_date", "apply_by"])
    if date_col:
        df['date_obj'] = pd.to_datetime(df[date_col], errors='coerce')
        df['year'] = df['date_obj'].dt.year
        df['year_month'] = df['date_obj'].dt.to_period('M')
    else:
        # Create dummy dates if missing
        df['year_month'] = '2023-01'
        
    # 4. Views and Apps (if available)
    if 'metadata_totalNumberOfView' in df.columns:
        df['views'] = pd.to_numeric(df['metadata_totalNumberOfView'], errors='coerce').fillna(0)
    else:
        df['views'] = 0
        
    if 'metadata_totalNumberJobApplication' in df.columns:
        df['apps'] = pd.to_numeric(df['metadata_totalNumberJobApplication'], errors='coerce').fillna(0)
    else:
        df['apps'] = 0
        
    # 5. ID
    df['job_id'] = range(len(df))
    
    # Apply data quality rules
    df = apply_data_quality_rules(df)
    
    return df

def render_sidebar_filters(df, prefix=""):
    """
    Render common filters for advanced views.
    Returns filtered dataframe.
    """
    st.sidebar.markdown("### 🔍 Advanced Filters")
    
    filtered_df = df.copy()
    
    # 1. Sector Filter
    if 'primary_category' in df.columns:
        # Sort sectors and remove empty/invalid ones
        sectors = sorted([str(s) for s in df['primary_category'].dropna().unique().tolist() if str(s).strip() != ''])
        selected_sectors = st.sidebar.multiselect(f"Filter by Sector", sectors, key=f"{prefix}_sector")
        if selected_sectors:
            filtered_df = filtered_df[filtered_df['primary_category'].isin(selected_sectors)]
            
    # 2. Job Title Search
    title_search = st.sidebar.text_input(f"Filter by Job Title", key=f"{prefix}_title", placeholder="e.g. Data Scientist, Manager")
    if title_search:
        # Find title column
        title_col = None
        for c in df.columns:
            if 'title' in c.lower():
                title_col = c
                break
        if title_col:
            filtered_df = filtered_df[filtered_df[title_col].astype(str).str.contains(title_search, case=False, na=False)]

    # 3. Salary Range
    if 'salary' in df.columns and not df['salary'].empty:
        min_sal = int(df['salary'].min())
        max_sal = int(df['salary'].max())
        if min_sal < max_sal:
            sal_range = st.sidebar.slider(f"Salary Range (SGD)", min_sal, max_sal, (min_sal, max_sal), key=f"{prefix}_salary")
            filtered_df = filtered_df[(filtered_df['salary'] >= sal_range[0]) & (filtered_df['salary'] <= sal_range[1])]
            
    return filtered_df

def render_data_quality_metrics():
    """Render data quality metrics in an expander."""
    if 'cleaning_log' in st.session_state:
        log = st.session_state.cleaning_log
        with st.expander("ℹ️ Data Quality & Cleaning Report", expanded=False):
            st.markdown("### 🧹 Data Cleaning Summary")
            
            # Use metrics for counts
            c1, c2, c3 = st.columns(3)
            c1.metric("Initial Records", f"{log.get('initial', 0):,}")
            c2.metric("Records Removed", f"{log.get('removed', 0):,}", delta_color="inverse")
            c3.metric("Cleaned Records", f"{log.get('final', 0):,}")
            
            # Show detailed breakdown if available
            if 'breakdown' in log:
                st.markdown("#### Detailed Breakdown of Removed Records:")
                breakdown_data = pd.DataFrame(list(log['breakdown'].items()), columns=['Rule', 'Removed Count'])
                breakdown_data = breakdown_data.sort_values('Removed Count', ascending=False)
                st.dataframe(breakdown_data, hide_index=True)
            else:
                st.markdown("#### Cleaning Rules Applied:")
                st.markdown("- **Salary:** Removed outliers and non-positive values.")
                st.markdown("- **Dates:** Removed invalid posting dates.")
                st.markdown("- **Text:** Standardized job titles and categories.")
                st.markdown("- **Duplicates:** Removed duplicate job postings.")


def render_government_view(df):
    st.title("🏛️ Government Agency Dashboard")
    st.info("Macro-economic view: Labor shortages, wage trends, and sector health.")
    
    # 🔍 Apply Filters
    df = render_sidebar_filters(df, prefix="gov")
    
    # KPIs
    col1, col2, col3 = st.columns(3)
    col1.metric("Total Postings", f"{len(df):,}")
    
    avg_salary = df['salary'].mean() if 'salary' in df.columns else 0
    col2.metric("Avg Salary", f"SGD {avg_salary:,.0f}")
    
    active_sectors = df['primary_category'].nunique() if 'primary_category' in df.columns else 0
    col3.metric("Active Sectors", active_sectors)
    
    # Show Data Quality Metrics
    render_data_quality_metrics()
    
    st.markdown("---")
    
    # 1. Labor Shortage
    st.subheader("🚨 Labor Shortage Index")
    shortage_index = calculate_labor_shortage_index(df)
    
    c1, c2 = st.columns([1, 2])
    with c1:
        if shortage_index:
            sector = st.selectbox("Select Sector", list(shortage_index.keys()))
            st.write("Top Shortages:")
            
            # Show top 5 in a cleaner table format
            top_shortage = pd.DataFrame(list(shortage_index.items()), columns=['Sector', 'Index']).sort_values('Index', ascending=False).head(5)
            st.dataframe(top_shortage, hide_index=True)
        else:
            sector = "N/A"
            st.write("No sector data available")
            
    with c2:
        fig = create_labor_shortage_gauge(shortage_index, sector)
        st.plotly_chart(fig, use_container_width=True)
        
    st.markdown("---")
    
    # 2. Heatmap
    st.subheader("🔥 Employment Heatmap")
    heatmap_data = calculate_employment_heatmap_data(df)
    fig_heat = create_employment_heatmap(heatmap_data)
    st.plotly_chart(fig_heat, use_container_width=True)
    
    st.markdown("---")
    
    # 3. Trends (Enhanced with Sector breakdown)
    st.subheader("📈 Market Trends")
    
    trend_type = st.radio("Trend Breakdown", ["Overall Market", "By Top Sectors"], horizontal=True)
    
    if trend_type == "Overall Market":
        fig_trend = create_trend_with_ma(df)
        st.plotly_chart(fig_trend, use_container_width=True)
    else:
        if 'year_month' in df.columns and 'primary_category' in df.columns:
            # Get top 5 sectors
            top_sectors = df['primary_category'].value_counts().nlargest(5).index.tolist()
            sector_trends = df[df['primary_category'].isin(top_sectors)].groupby(['year_month', 'primary_category']).size().reset_index(name='count')
            sector_trends['year_month'] = sector_trends['year_month'].astype(str)
            
            fig_sector = px.line(sector_trends, x='year_month', y='count', color='primary_category', 
                                title="Trends by Top 5 Sectors", markers=True)
            st.plotly_chart(fig_sector, use_container_width=True)
        else:
            st.warning("Insufficient data for sector breakdown")


def render_recruiter_view(df):
    st.title("🎯 Recruiter Dashboard")
    st.info("Talent acquisition view: Hiring velocity, salary benchmarking, and skills.")
    
    # 🔍 Apply Filters
    df = render_sidebar_filters(df, prefix="rec")
    
    # KPIs
    col1, col2, col3 = st.columns(3)
    col1.metric("Open Positions", f"{len(df):,}")
    
    avg_apps = df['apps'].mean() if 'apps' in df.columns else 0
    col2.metric("Avg Applications", f"{avg_apps:.1f}")
    
    # Try to find top company safely
    top_company = "N/A"
    if 'postedCompany_name' in df.columns and not df['postedCompany_name'].dropna().empty:
        try:
            top_company = df['postedCompany_name'].mode()[0]
        except:
            pass
    elif 'company' in df.columns and not df['company'].dropna().empty:
         try:
            top_company = df['company'].mode()[0]
         except:
            pass
            
    col3.metric("Top Hiring Company", str(top_company)[:20])
    
    # Show Data Quality Metrics
    render_data_quality_metrics()
    
    st.markdown("---")
    
    # 1. Salary Benchmarking (Enhanced with Box Plot)
    st.subheader("💰 Salary Benchmarking")
    
    # Check for position levels column
    pos_col = None
    if 'positionLevels' in df.columns:
        pos_col = 'positionLevels'
    elif 'position' in df.columns:
        pos_col = 'position'
        
    if 'salary' in df.columns and pos_col:
        try:
            bench_df = df.copy()
            
            # Helper to ensure list
            def ensure_list(x):
                if isinstance(x, list): return x
                if isinstance(x, str): return [x]
                return []
                
            # If positionLevels contains lists, explode them for accurate grouping
            if bench_df[pos_col].apply(lambda x: isinstance(x, list)).any():
                 bench_df = bench_df.explode(pos_col)
            
            # Filter out tiny groups (<5 samples)
            counts = bench_df[pos_col].value_counts()
            valid_pos = counts[counts > 5].index
            bench_df = bench_df[bench_df[pos_col].isin(valid_pos)]
            
            # Create Box Plot for distribution
            fig_salary = px.box(bench_df, x='salary', y=pos_col, orientation='h', 
                               title="Salary Distribution by Level", 
                               color=pos_col)
            fig_salary.update_layout(showlegend=False)
            st.plotly_chart(fig_salary, use_container_width=True)
            
        except Exception as e:
            st.error(f"Could not generate salary benchmark: {str(e)}")
    else:
        st.write("Salary or Position Level data not available for benchmarking")
        
    st.markdown("---")
    
    # 2. Skills Demand (Enhanced with Treemap)
    st.subheader("🔧 Skills Demand")
    common, emerging = calculate_skill_gaps(df)
    
    if common:
        c1, c2 = st.columns(2)
        
        with c1:
            skills_df = pd.DataFrame(list(common.items()), columns=['Skill', 'Count']).sort_values('Count', ascending=False)
            fig_skills = px.bar(skills_df.head(10), x='Count', y='Skill', orientation='h', title="Top Skills in Demand")
            st.plotly_chart(fig_skills, use_container_width=True)
            
        with c2:
            # Treemap for skills
            fig_tree = px.treemap(skills_df, path=['Skill'], values='Count', 
                                 title="Skill Demand Overview", color='Count')
            st.plotly_chart(fig_tree, use_container_width=True)
    else:
        st.write("Skills data extraction failed or empty")
        
    st.markdown("---")
    
    # 3. Hiring Velocity (Sectors)
    st.subheader("🚀 Hiring Velocity by Sector")
    if 'primary_category' in df.columns:
        velocity = df['primary_category'].value_counts().head(10).reset_index()
        velocity.columns = ['Sector', 'Postings']
        
        # Calculate growth rate if possible (simplified: compare last month to previous month)
        # For now, just show volume and avg salary per sector
        if 'salary' in df.columns:
            sector_salary = df.groupby('primary_category')['salary'].mean().reset_index()
            velocity = velocity.merge(sector_salary, left_on='Sector', right_on='primary_category')
            
            fig_vel = px.scatter(velocity, x='Postings', y='salary', size='Postings', color='Sector',
                                hover_name='Sector', title="Sector Volume vs Avg Salary",
                                labels={'salary': 'Avg Salary', 'Postings': 'Hiring Volume'})
            st.plotly_chart(fig_vel, use_container_width=True)
        else:
            fig_vel = px.bar(velocity, x='Sector', y='Postings', title="Top Sectors by Volume")
            st.plotly_chart(fig_vel, use_container_width=True)

def apply_data_quality_rules(df):
    """
    Apply data quality cleaning based on SGJOB_Dashboard.py logic,
    adapted for the standardized columns in app.py.
    """
    initial_count = len(df)
    breakdown = {}
    
    # 1. Salary Cleaning
    current_count = len(df)
    if 'salary' in df.columns:
        # Ensure numeric
        df['salary'] = pd.to_numeric(df['salary'], errors='coerce')
        # Remove zeros and negatives
        df = df[df['salary'] > 0]
        
        # Cap outliers (0.1% to 99.9%)
        SALARY_MAX_THRESHOLD = 50000
        
        if len(df) > 100: # Only apply quantile filtering if we have enough data
            q_low = df['salary'].quantile(0.001)
            q_high = df['salary'].quantile(0.999)
            q_high = min(q_high, SALARY_MAX_THRESHOLD)
            df = df[(df['salary'] >= q_low) & (df['salary'] <= q_high)]
        else:
             df = df[df['salary'] <= SALARY_MAX_THRESHOLD]
    
    breakdown['Salary Outliers/Invalid'] = current_count - len(df)

    # 2. Date Cleaning
    current_count = len(df)
    if 'date_obj' in df.columns:
        df = df[df['date_obj'].notna()]
    breakdown['Invalid Dates'] = current_count - len(df)
        
    # 3. Engagement Metrics
    current_count = len(df)
    for col in ['views', 'apps']:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
            df = df[df[col] >= 0]
    breakdown['Invalid Metrics'] = current_count - len(df)
            
    # 4. Text Cleaning
    # (Title is used for skills, so let's clean it)
    current_count = len(df)
    text_cols = [c for c in df.columns if 'title' in c.lower()]
    if text_cols:
        col = text_cols[0]
        df[col] = df[col].astype(str).str.strip().str.title()
        df = df[df[col] != '']
        df = df[df[col].str.lower() != 'nan']
    breakdown['Invalid Titles'] = current_count - len(df)
        
    # 5. Category Cleaning
    if 'primary_category' in df.columns:
         df['primary_category'] = df['primary_category'].fillna('Other')

    # 6. Remove Duplicates
    current_count = len(df)
    # Use subset to avoid unhashable list error and ignore unique ID
    try:
        # Exclude job_id from duplicate check if it exists
        cols_to_check = [c for c in df.columns if c != 'job_id']
        df = df.drop_duplicates(subset=cols_to_check)
    except TypeError:
        # Fallback: drop duplicates using only primitive type columns
        # We can hardcode common primitive columns to check
        safe_cols = [c for c in df.columns if c in [
            'title', 'Job Title', 'company', 'postedCompany_name', 
            'salary', 'average_salary', 'date_obj', 'primary_category', 
            'metadata_newPostingDate', 'metadata_totalNumberOfView'
        ]]
        if safe_cols:
            df = df.drop_duplicates(subset=safe_cols)
            
    breakdown['Duplicates'] = current_count - len(df)
    
    # Log cleaning stats to session state
    st.session_state.cleaning_log = {
        'initial': initial_count,
        'final': len(df),
        'removed': initial_count - len(df),
        'breakdown': breakdown
    }
    
    return df

def main():
    st.set_page_config(page_title="Job Market Dashboard", layout="wide")
    
    # --- LANDING PAGE: DATASET SELECTION ---
    if 'df' not in st.session_state:
        st.session_state.df = None

    if st.session_state.df is None:
        st.title("📊 Job Market Dashboard")
        st.markdown("### 👋 Welcome! Please select a dataset to get started.")
        st.markdown("You can either upload a CSV file or point to a local dataset in the workspace.")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.info("📂 **Option 1: Upload File**")
            uploaded_file = st.file_uploader("Upload CSV", type=["csv"], key="landing_uploader")
            if uploaded_file is not None:
                try:
                    df = pd.read_csv(uploaded_file)
                    st.session_state.df = df
                    st.success("Dataset loaded successfully!")
                    st.rerun()
                except Exception as e:
                    st.error(f"Error loading file: {e}")
        
        with col2:
            st.info("💻 **Option 2: Local File**")
            default_path = os.path.join(os.getcwd(), "SGJobData.csv")
            local_path = st.text_input("Enter CSV File Path", value=default_path)
            if st.button("Load Local Dataset"):
                if os.path.exists(local_path):
                    try:
                        df = pd.read_csv(local_path)
                        st.session_state.df = df
                        st.success("Dataset loaded successfully!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error loading file: {e}")
                else:
                    st.error("File not found. Please check the path.")
        
        st.stop()

    # Load dataframe from session state
    df = st.session_state.df
    
    # Option to reset dataset
    if st.sidebar.button("🔙 Change Dataset", key="reset_dataset"):
        st.session_state.df = None
        st.rerun()
    # --- END LANDING PAGE ---

    # --- MERGED DASHBOARD NAVIGATION ---
    st.sidebar.title("Navigation")
    dashboard_view = st.sidebar.radio("Select Persona", ["Individual (Job Search)", "Government Agency", "Recruiter"])
    
    if dashboard_view == "Government Agency":
        df = prepare_dataframe_for_advanced_views(df)
        render_government_view(df)
        return
        
    if dashboard_view == "Recruiter":
        df = prepare_dataframe_for_advanced_views(df)
        render_recruiter_view(df)
        return
    # --- END NAVIGATION ---

    st.sidebar.header("Your profile / search filters")
    
    # Extract job title from title column (skip leading numbers/special chars, end before numbers or special chars like "(" or "-")
    if 'title' in df.columns:
        import re
        def extract_job_title(x):
            x = str(x)
            # Skip leading reference numbers (like R0262547, R2R, etc.) and dashes
            x = re.sub(r'^[A-Z]?\d+[A-Z]?\s*-\s*', '', x)
            # Skip any remaining leading non-alphabetic characters
            x = re.sub(r'^[^a-zA-Z]+', '', x)
            # Remove everything from first "("
            x = re.sub(r'\(.*', '', x)
            # For driver positions, keep "Class X" pattern, otherwise remove digits
            if not re.match(r'^Class\s+\d', x):
                x = re.sub(r'\s+\d+.*', '', x)
            # Remove trailing dashes and spaces
            x = x.strip(' -')
            # Remove job reference numbers like #67122 at the end
            x = re.sub(r'\s*#\d+\s*$', '', x)
            # If result is too short (likely just a letter), return empty string
            if len(x) <= 2:
                return "Unspecified"
            return x.strip()
        df['Job Title'] = df['title'].apply(extract_job_title)
    
    # Detect useful columns
    # Prefer explicit `industry` column, then `category`, then fallback detection
    if 'industry' in df.columns:
        industry_col = 'industry'
    elif 'category' in df.columns:
        industry_col = 'category'
    else:
        industry_col = detect_column(df, ["industry", "sector"]) 
    title_col = detect_column(df, ["Job Title"]) or detect_column(df, ["title", "job_title", "position"]) or df.columns[0]
    company_col = detect_column(df, ["company", "employer", "organization"]) or df.columns[1] if len(df.columns)>1 else df.columns[0]
    employment_col = detect_column(df, ["employment", "work_type", "job_type", "type"])
    date_col = parse_date_column(df)
    # Detect categories column (job categories/tags)
    if 'categories' in df.columns:
        categories_col = 'categories'
    else:
        categories_col = detect_column(df, ["categories", "tags"])
    
    # Detect position levels column
    if 'positionLevels' in df.columns:
        position_levels_col = 'positionLevels'
    else:
        position_levels_col = None 
    
    # Parse categories before the form to prepare options
    if categories_col:
        df['_parsed_categories'] = df[categories_col].astype(str).map(parse_categories)
        flat_cats = {c for lst in df['_parsed_categories'].dropna() for c in lst}
        # Remove the redundant string pattern from each item
        # Pattern: "{'id': N, 'category': 'ACTUAL_CATEGORY'}" where N is any number
        import re
        flat_cats = [re.sub(r"^\{'id': \d+, 'category': '(.+?)'\}$", r"\1", c) for c in flat_cats]
        # Remove "..." from each item
        flat_cats = [c.replace("...", "") for c in flat_cats]
        # Replace "nan" with "Unspecified"
        flat_cats = ["Unspecified" if c.lower() == "nan" else c for c in flat_cats]
        # Sort alphabetically, but put "Others" and "Unspecified" at the end
        flat_cats = sorted(set(flat_cats))
        special_items = [item for item in flat_cats if item in ["Others", "Unspecified"]]
        regular_items = [item for item in flat_cats if item not in ["Others", "Unspecified"]]
        flat_cats = regular_items + sorted(special_items)
    
    # Parse position levels before the form to prepare options
    if position_levels_col:
        df['_parsed_position_levels'] = df[position_levels_col].astype(str).map(parse_categories)
        flat_levels = {lvl for lst in df['_parsed_position_levels'].dropna() for lvl in lst}
        flat_levels = ["Unspecified" if str(lvl).lower() == "nan" else str(lvl) for lvl in flat_levels]
        flat_levels = sorted(set(flat_levels))
        special_levels = [item for item in flat_levels if item in ["Others", "Unspecified"]]
        regular_levels = [item for item in flat_levels if item not in ["Others", "Unspecified"]]
        all_levels = regular_levels + sorted(special_levels)
    else:
        all_levels = None
    
    if title_col:
        all_titles = sorted(df[title_col].dropna().astype(str).unique())
    
    if employment_col:
        all_types = sorted(df[employment_col].dropna().astype(str).unique())
    
    if date_col:
        closing_default = None
        try:
            sample = pd.to_datetime(df[date_col], errors='coerce').dropna().min()
            if pd.notna(sample):
                closing_default = sample.date()
        except:
            closing_default = None
    
    # Detect salary column
    if 'average_salary' in df.columns:
        salary_col = 'average_salary'
    else:
        salary_col, df = parse_salary(df)
    
    # Add custom CSS for black background and white text
    st.markdown("""
        <style>
        .header-container {
            background-color: black;
            padding: 30px;
            border-radius: 10px;
            margin-bottom: 20px;
        }
        .header-container h1 {
            color: white !important;
            margin: 0 0 20px 0;
        }
        /* Style metrics inside the black container */
        div[data-testid="stVerticalBlock"] > div:has(div.header-container) div[data-testid="stMetricValue"] {
            font-size: 20px;
            color: white !important;
        }
        div[data-testid="stVerticalBlock"] > div:has(div.header-container) div[data-testid="stMetricLabel"] {
            font-size: 12px;
            color: white !important;
        }
        </style>
    """, unsafe_allow_html=True)
    
    # Create a form to batch all inputs together
    with st.sidebar.form(key="filter_form"):
        # Job categories (if available)
        selected_categories = None
        if categories_col:
            selected_categories = st.multiselect("Which sectors are you interested in?", flat_cats, default=None)
        
        if all_levels:
            job_levels = st.multiselect("What job levels are you looking for?", all_levels, default=None)
        else:
            job_levels = st.text_input("What kinds of jobs are you looking for? (keywords, comma-separated)")
        
        # Salary slider
        salary_range = st.slider("What monthly salaries do you expect?", min_value=0, max_value=100000, value=(0, 100000), step=10)
        
        if employment_col:
            emp_types = st.multiselect("What kind of employment do you want?", all_types, default=None)
        else:
            emp_types = st.text_input("What kind of employment do you want? (comma-separated)")
        
        if date_col:
            closing_date = st.date_input("Show jobs closing after this date:", value=closing_default, help="Only jobs with expiry dates AFTER this date will be shown")
        else:
            closing_date = st.date_input("What is the closing date for the search?")
        
        # Submit button for the form
        submitted = st.form_submit_button("Apply filters")
    
    # File uploader after the form
    st.sidebar.markdown("---")
    st.sidebar.markdown("Upload or use the local `SGJobData.csv` file in this folder.")
    uploaded = st.sidebar.file_uploader("Update Dataset (optional)", type=["csv"], key="sidebar_uploader")
    if uploaded is not None:
        try:
            df = pd.read_csv(uploaded)
            st.session_state.df = df # Update session state
        except Exception as e:
            st.error(f"Error loading file: {e}")
            
        # Re-extract job titles for uploaded data
        if 'title' in df.columns:
            import re
            def extract_job_title(x):
                x = str(x)
                x = re.sub(r'^[A-Z]?\d+[A-Z]?\s*-\s*', '', x)
                x = re.sub(r'^[^a-zA-Z]+', '', x)
                x = re.sub(r'\(.*', '', x)
                if not re.match(r'^Class\s+\d', x):
                    x = re.sub(r'\s+\d+.*', '', x)
                x = x.strip(' -')
                x = re.sub(r'\s*#\d+\s*$', '', x)
                if len(x) <= 2:
                    return "Unspecified"
                return x.strip()
            df['Job Title'] = df['title'].apply(extract_job_title)

    # Filtering
    filtered = df.copy()

    # (industry-based selection removed per UI changes)

    # Filter by job levels (from positionLevels)
    if all_levels and job_levels:
        filtered = filtered[filtered['_parsed_position_levels'].apply(
            lambda x: any(lvl in x for lvl in job_levels) if isinstance(x, list) else False
        )]
    elif isinstance(job_levels, str) and job_levels.strip():
        kws = [k.strip().lower() for k in job_levels.split(',')]
        mask = False
        if position_levels_col:
            for k in kws:
                mask = mask | filtered[position_levels_col].astype(str).str.lower().str.contains(k, na=False)
            filtered = filtered[mask]

    if emp_types and employment_col:
        filtered = filtered[filtered[employment_col].astype(str).isin(emp_types)]
    elif isinstance(emp_types, str) and emp_types.strip() and employment_col:
        wants = [i.strip().lower() for i in emp_types.split(',')]
        filtered = filtered[filtered[employment_col].astype(str).str.lower().isin(wants)]

    if salary_col and salary_range:
        lo, hi = salary_range
        filtered = filtered[filtered[salary_col].between(lo, hi, inclusive='both')]
    
    # Filter by categories if selected
    if categories_col and selected_categories:
        if '_parsed_categories' not in filtered.columns:
            filtered['_parsed_categories'] = filtered[categories_col].astype(str).map(parse_categories)
        def has_any(lst):
            try:
                # Keyword matching: check if any selected category is a substring of any category in the list
                return any(any(sel.lower() in cat.lower() for cat in lst) for sel in selected_categories)
            except Exception:
                return False
        filtered = filtered[filtered['_parsed_categories'].apply(has_any)]

    if date_col and closing_date:
        try:
            cd = pd.to_datetime(closing_date)
            filtered_dates = pd.to_datetime(filtered[date_col], errors='coerce')
            # Select rows where expiry date is greater than the selected closing date
            filtered = filtered[filtered_dates > cd]
        except:
            pass

    # Ranking by company name alphabetically
    if company_col:
        displayed = filtered.sort_values(by=company_col, ascending=True)
    else:
        displayed = filtered
    
    # Calculate all metrics from sidebar-filtered data (before company/title search)
    avg_salary = displayed[salary_col].mean() if salary_col and not displayed.empty else 0
    total_jobs = len(displayed)
    
    # Get specific job posting with highest application-to-vacancy ratio (most competitive)
    if title_col and not displayed.empty and 'metadata_totalNumberJobApplication' in displayed.columns and 'numberOfVacancies' in displayed.columns:
        # Work with individual rows, not grouped data
        ratio_data = displayed[[company_col, title_col, 'metadata_totalNumberJobApplication', 'numberOfVacancies']].copy()
        ratio_data = ratio_data.dropna()
        
        if len(ratio_data) > 0:
            # Filter only rows with vacancies > 0 to avoid division by zero
            ratio_data = ratio_data[ratio_data['numberOfVacancies'] > 0]
            
            if len(ratio_data) > 0:
                # Calculate ratio for each individual row
                ratio_data['ratio'] = ratio_data['metadata_totalNumberJobApplication'] / ratio_data['numberOfVacancies']
                # Find the row with the highest ratio
                max_idx = ratio_data['ratio'].idxmax()
                most_competitive = ratio_data.loc[max_idx, title_col]
                most_competitive_company = ratio_data.loc[max_idx, company_col]
                most_competitive_ratio = ratio_data.loc[max_idx, 'ratio']
                most_competitive_apps = ratio_data.loc[max_idx, 'metadata_totalNumberJobApplication']
                most_competitive_vacancies = ratio_data.loc[max_idx, 'numberOfVacancies']
            else:
                most_competitive = "N/A"
                most_competitive_company = "N/A"
                most_competitive_ratio = 0
                most_competitive_apps = 0
                most_competitive_vacancies = 0
        else:
            most_competitive = "N/A"
            most_competitive_company = "N/A"
            most_competitive_ratio = 0
            most_competitive_apps = 0
            most_competitive_vacancies = 0
    else:
        most_competitive = "N/A"
        most_competitive_company = "N/A"
        most_competitive_ratio = 0
        most_competitive_apps = 0
        most_competitive_vacancies = 0
    
    num_companies = displayed[company_col].nunique() if not displayed.empty else 0
    
    # Create and render the header HTML with filtered stats
    header_html = f"""
    <div class="header-container">
        <h1 style="color: white; margin: 0 0 20px 0;">Job Market Dashboard</h1>
        <div style="display: flex; justify-content: space-between; gap: 20px;">
            <div style="flex: 1;">
                <p style="color: white; font-size: 18px; margin: 0;">Avg Salary</p>
                <p style="color: white; font-size: 25px; font-weight: bold; margin: 0;">${avg_salary:,.0f}</p>
            </div>
            <div style="flex: 1;">
                <p style="color: white; font-size: 18px; margin: 0;">Total Positions</p>
                <p style="color: white; font-size: 25px; font-weight: bold; margin: 0;">{total_jobs:,}</p>
            </div>
            <div style="flex: 1;">
                <p style="color: white; font-size: 18px; margin: 0;">Companies Hiring</p>
                <p style="color: white; font-size: 25px; font-weight: bold; margin: 0;">{num_companies}</p>
            </div>
            <div style="flex: 1;">
                <p style="color: white; font-size: 18px; margin: 0;">Most Competitive</p>
                <p style="color: white; font-size: 25px; font-weight: bold; margin: 0 0 5px 0;">{str(most_competitive)}</p>
                <p style="color: white; font-size: 13px; margin: 0 0 3px 0;">{str(most_competitive_company)}</p>
                <p style="color: white; font-size: 13px; margin: 0;">{most_competitive_ratio:.1f} apps / vacancy</p>
            </div>
        </div>
    </div>
    """
    
    st.markdown(header_html, unsafe_allow_html=True)

    # Show selected categories in main view
    if selected_categories:
        st.markdown("**Selected categories:** " + ", ".join([f"`{c}`" for c in selected_categories]))

    # Display top 50 job titles by number of posts as a circular chart
    if not displayed.empty and title_col:
        import plotly.express as px
        
        # Count occurrences of each job title
        top_titles = displayed[title_col].value_counts().nlargest(50).reset_index()
        top_titles.columns = ['Job Title', 'Number of Posts']
        
        # Calculate percentage
        total_posts = top_titles['Number of Posts'].sum()
        top_titles['Percentage'] = (top_titles['Number of Posts'] / total_posts * 100).round(2)
        
        # Create custom text that only shows percentage when >= 2%
        top_titles['Display Text'] = top_titles.apply(
            lambda row: f"{row['Percentage']:.1f}%" if row['Percentage'] >= 2 else '', axis=1
        )
        
        if not top_titles.empty:
            st.subheader("Top 50 Job Titles")
            
            # Create interactive pie chart with custom hover information
            fig = px.pie(top_titles, values='Number of Posts', names='Job Title', hole=0.3)
            
            fig.update_traces(
                text=top_titles['Display Text'],
                textposition='inside',
                textinfo='text',
                hovertemplate='<b>%{label}</b><br>Posts: %{value}<br>Percentage: %{customdata:.2f}%<extra></extra>',
                customdata=top_titles['Percentage']
            )
            
            fig.update_layout(
                height=600,
                font=dict(size=11),
                showlegend=True
            )
            
            st.plotly_chart(fig, use_container_width=True)
            
            # Display detailed table below the chart
            with st.expander("View Detailed Table - Top 50 Job Titles"):
                st.dataframe(
                    top_titles[['Job Title', 'Number of Posts', 'Percentage']].reset_index(drop=True),
                    use_container_width=True,
                    hide_index=True
                )
    
    # Display highest-paying job titles and highest-paying companies
    if not displayed.empty and title_col and salary_col:
        import plotly.express as px
        
        salary_data = displayed[[title_col, salary_col]].dropna()
        company_salary_data = displayed[[company_col, salary_col]].dropna()
        
        if len(salary_data) > 0:
            # Calculate avg salary and count by job title
            title_stats = salary_data.groupby(title_col).agg({
                salary_col: ['mean', 'count']
            }).reset_index()
            title_stats.columns = [title_col, 'Avg Salary', 'Position Count']
            
            # Calculate avg salary by company
            company_stats = company_salary_data.groupby(company_col).agg({
                salary_col: ['mean', 'count']
            }).reset_index()
            company_stats.columns = [company_col, 'Avg Salary', 'Position Count']
            
            # Highest-paying job titles
            st.subheader("Highest-Paying Job Titles (Top 10)")
            top_paying = title_stats.nlargest(10, 'Avg Salary')
            
            fig1 = px.bar(top_paying, x='Avg Salary', y=title_col,
                         labels={'Avg Salary': 'Average Salary ($)'},
                         color='Avg Salary',
                         color_continuous_scale='Greens',
                         orientation='h')
            fig1.update_layout(height=400, showlegend=False, yaxis={'categoryorder': 'total ascending'})
            fig1.update_xaxes(title_text='Average Salary ($)')
            
            st.plotly_chart(fig1, use_container_width=True)
    
    # Display top 50 hiring companies by number of job postings
    if not displayed.empty and company_col:
        import plotly.express as px
        
        # Count occurrences of each company
        top_companies = displayed[company_col].value_counts().nlargest(50).reset_index()
        top_companies.columns = ['Company', 'Number of Posts']
        
        # Calculate percentage
        total_company_posts = top_companies['Number of Posts'].sum()
        top_companies['Percentage'] = (top_companies['Number of Posts'] / total_company_posts * 100).round(2)
        
        # Create custom text that only shows percentage when >= 2%
        top_companies['Display Text'] = top_companies.apply(
            lambda row: f"{row['Percentage']:.1f}%" if row['Percentage'] >= 2 else '', axis=1
        )
        
        if not top_companies.empty:
            st.subheader("Top 50 Hiring Companies")
            
            # Create interactive pie chart with custom hover information
            fig_companies = px.pie(top_companies, values='Number of Posts', names='Company', hole=0.3)
            
            fig_companies.update_traces(
                text=top_companies['Display Text'],
                textposition='inside',
                textinfo='text',
                hovertemplate='<b>%{label}</b><br>Posts: %{value}<br>Percentage: %{customdata:.2f}%<extra></extra>',
                customdata=top_companies['Percentage']
            )
            
            fig_companies.update_layout(
                height=600,
                font=dict(size=11),
                showlegend=True
            )
            
            st.plotly_chart(fig_companies, use_container_width=True)
            
            # Display detailed table below the chart
            with st.expander("View Detailed Table - Top 50 Hiring Companies"):
                st.dataframe(
                    top_companies[['Company', 'Number of Posts', 'Percentage']].reset_index(drop=True),
                    use_container_width=True,
                    hide_index=True
                )
    
    # Display highest-paying companies
    if not displayed.empty and title_col and salary_col:
        import plotly.express as px
        
        company_salary_data = displayed[[company_col, salary_col]].dropna()
        
        if len(company_salary_data) > 0:
            # Calculate avg salary by company
            company_stats = company_salary_data.groupby(company_col).agg({
                salary_col: ['mean', 'count']
            }).reset_index()
            company_stats.columns = [company_col, 'Avg Salary', 'Position Count']
            
            # Highest-paying companies
            st.subheader("Highest-Paying Companies (Top 10)")
            top_paying_companies = company_stats.nlargest(10, 'Avg Salary')
            
            fig2 = px.bar(top_paying_companies, x='Avg Salary', y=company_col,
                         labels={'Avg Salary': 'Average Salary ($)', company_col: 'Company Name'},
                         color='Avg Salary',
                         color_continuous_scale='Blues',
                         orientation='h')
            fig2.update_layout(height=400, showlegend=False, yaxis={'categoryorder': 'total ascending'})
            fig2.update_xaxes(title_text='Average Salary ($)')
            
            st.plotly_chart(fig2, use_container_width=True)
    
    # Display competitive job openings by views and applications
    col_view, col_app = st.columns(2)
    
    # (1) Competitive job openings by views
    with col_view:
        if not displayed.empty and title_col and 'metadata_totalNumberOfView' in displayed.columns:
            import plotly.express as px
            
            # Aggregate views by job title
            view_data = displayed[[title_col, 'metadata_totalNumberOfView']].dropna()
            if len(view_data) > 0:
                title_views = view_data.groupby(title_col).agg({
                    'metadata_totalNumberOfView': 'sum'
                }).reset_index()
                title_views.columns = [title_col, 'Total Views']
                
                # Get top 20 most viewed job titles
                top_viewed = title_views.nlargest(20, 'Total Views')
                
                if not top_viewed.empty:
                    st.subheader("Most Viewed Job Openings")
                    
                    # Create treemap visualization
                    fig_views = px.treemap(top_viewed, 
                                          path=[title_col], 
                                          values='Total Views',
                                          color='Total Views',
                                          color_continuous_scale='YlOrRd')
                    
                    fig_views.update_traces(
                        textposition='middle center',
                        textfont_size=11,
                        hovertemplate='<b>%{label}</b><br>Total Views: %{value:,}<extra></extra>'
                    )
                    
                    fig_views.update_layout(
                        height=500,
                        margin=dict(l=0, r=0, t=30, b=0)
                    )
                    
                    st.plotly_chart(fig_views, use_container_width=True)
    
    # (2) Competitive job openings by applications per vacancy ratio
    with col_app:
        if not displayed.empty and title_col and 'metadata_totalNumberJobApplication' in displayed.columns and 'numberOfVacancies' in displayed.columns:
            import plotly.express as px
            
            # Calculate average applications per vacancy for each job title
            app_data = displayed[[title_col, 'metadata_totalNumberJobApplication', 'numberOfVacancies']].dropna()
            if len(app_data) > 0:
                # Filter only rows with vacancies > 0
                app_data = app_data[app_data['numberOfVacancies'] > 0]
                
                if len(app_data) > 0:
                    # Group by title and calculate totals
                    title_stats = app_data.groupby(title_col).agg({
                        'metadata_totalNumberJobApplication': 'sum',
                        'numberOfVacancies': 'sum'
                    }).reset_index()
                    
                    # Calculate ratio (average applications per vacancy)
                    title_stats['Apps per Vacancy'] = title_stats['metadata_totalNumberJobApplication'] / title_stats['numberOfVacancies']
                    
                    # Get top 20 by ratio
                    top_competitive = title_stats.nlargest(20, 'Apps per Vacancy')
                    
                    if not top_competitive.empty:
                        st.subheader("Competitive Job Openings by Applications")
                        
                        # Create treemap visualization
                        fig_apps = px.treemap(top_competitive, 
                                             path=[title_col], 
                                             values='Apps per Vacancy',
                                             color='Apps per Vacancy',
                                             color_continuous_scale='RdPu')
                        
                        fig_apps.update_traces(
                            textposition='middle center',
                            textfont_size=11,
                            hovertemplate='<b>%{label}</b><br>Apps per Vacancy: %{value:.1f}<extra></extra>'
                        )
                        
                        fig_apps.update_layout(
                            height=500,
                            margin=dict(l=0, r=0, t=30, b=0)
                        )
                        
                        st.plotly_chart(fig_apps, use_container_width=True)
    
    st.header("Matching jobs")
    
    # Define columns to show with their original names and display names
    cols_mapping = {
        company_col: 'Company Name',
        title_col: 'Job Title',
        'average_salary': 'Average Salary ($)',
        'salary_minimum': 'Min Salary',
        'salary_maximum': 'Max Salary',
        'minimumYearsExperience': 'Min Experience (Yr)',
        'numberOfVacancies': 'No. of Vacancy',
        date_col: 'Closing Date'
    }
    
    # Select only columns that exist in the dataframe
    cols_to_show = [col for col in cols_mapping.keys() if col in displayed.columns]
    
    if not cols_to_show:
        cols_to_show = list(displayed.columns[:6])

    # Company search filter under Matching Jobs
    company_search = st.text_input("Search by company name:", key="company_search_matching")
    if company_search and company_search.strip():
        # Split search term into words and check if all words appear in company name
        search_words = company_search.strip().lower().split()
        mask = displayed[company_col].astype(str).str.lower().apply(
            lambda x: all(word in x for word in search_words)
        )
        displayed = displayed[mask]
    
    # Job title search filter under Matching Jobs
    title_search = st.text_input("Search by job title:", key="title_search_matching")
    if title_search and title_search.strip():
        # Split search term into words and check if all words appear in job title
        search_words = title_search.strip().lower().split()
        mask = displayed[title_col].astype(str).str.lower().apply(
            lambda x: all(word in x for word in search_words)
        )
        displayed = displayed[mask]

    st.write(f"Showing {len(displayed)} jobs")
    
    # Create display dataframe with renamed columns
    display_df = displayed[cols_to_show].copy()
    display_df.rename(columns=cols_mapping, inplace=True)
    
    # Reset index to start from 1
    display_df = display_df.reset_index(drop=True)
    display_df.index = display_df.index + 1
    
    st.dataframe(
        display_df,
        use_container_width=True,
        hide_index=False,
        height=600
    )
    
    # Simple export
    if not displayed.empty:
        csv = display_df.to_csv(index=False).encode('utf-8')
        st.download_button(label="Download filtered results as CSV", data=csv, file_name='filtered_jobs.csv', mime='text/csv')


if __name__ == "__main__":
    main()
