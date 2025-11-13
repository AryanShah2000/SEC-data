#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Streamlit UI for SEC Metrics Data Explorer

Allows users to:
- Select companies (default: all)
- Select metrics (default: all)
- Filter by date range
- Download filtered data as CSV
"""

import streamlit as st
import pandas as pd
from pathlib import Path
from datetime import datetime
import os

# ============================
# CONFIGURATION
# ============================
# Use relative path from the script location
SCRIPT_DIR = Path(__file__).parent
DATA_FILE = SCRIPT_DIR / "sec_metrics_output.xlsx"

# ============================
# HELPER FUNCTIONS
# ============================

@st.cache_data
def load_data():
    """Load the Excel file created by sec_metrics_pipeline.py"""
    try:
        # Debug information
        abs_path = DATA_FILE.resolve()
        
        if not DATA_FILE.exists():
            st.error(f"Data file not found at: {abs_path}")
            st.info(f"Current working directory: {os.getcwd()}")
            st.info(f"Script directory: {SCRIPT_DIR}")
            st.info(f"Looking for file: {DATA_FILE.name}")
            
            # List files in directory
            if SCRIPT_DIR.exists():
                xlsx_files = list(SCRIPT_DIR.glob("*.xlsx"))
                if xlsx_files:
                    st.info(f"Excel files found in directory: {[f.name for f in xlsx_files]}")
                else:
                    st.warning("No .xlsx files found in the script directory")
            
            st.info("Please run sec_metrics_pipeline.py first to generate the data file.")
            return None
        
        # Try to read the file
        df = pd.read_excel(str(abs_path), sheet_name="metrics", engine="openpyxl")
        
        # Convert period to datetime for easier filtering
        if 'period' in df.columns:
            df['period_date'] = pd.to_datetime(df['period'].astype(str), format='%Y%m%d', errors='coerce')
        
        return df
    except PermissionError as e:
        st.error(f"Permission denied accessing file: {DATA_FILE.resolve()}")
        st.warning("⚠️ Please close the Excel file if it's open and refresh this page.")
        return None
    except Exception as e:
        st.error(f"Error loading data: {e}")
        st.info(f"File path: {DATA_FILE.resolve()}")
        return None


def get_unique_values(df, column):
    """Get sorted unique values from a column"""
    if df is None or column not in df.columns:
        return []
    return sorted(df[column].dropna().unique().tolist())


def filter_dataframe(df, companies, metrics, start_date, end_date):
    """Filter dataframe based on user selections"""
    filtered = df.copy()
    
    # Filter by companies
    if companies:
        filtered = filtered[filtered['name'].isin(companies)]
    
    # Filter by metrics
    if metrics:
        filtered = filtered[filtered['metric'].isin(metrics)]
    
    # Filter by date range
    if 'period_date' in filtered.columns:
        filtered = filtered[
            (filtered['period_date'] >= pd.Timestamp(start_date)) &
            (filtered['period_date'] <= pd.Timestamp(end_date))
        ]
    
    return filtered


def format_display_dataframe(df):
    """Format dataframe for display (remove helper columns)"""
    display_df = df.copy()
    
    # Remove helper columns
    cols_to_drop = ['period_date']
    display_df = display_df.drop(columns=[c for c in cols_to_drop if c in display_df.columns])
    
    return display_df


# ============================
# STREAMLIT UI
# ============================

def main():
    st.set_page_config(
        page_title="SEC Metrics Data Explorer",
        page_icon="📊",
        layout="wide"
    )
    
    st.title("📊 SEC Metrics Data Explorer")
    st.markdown("Filter and download SEC financial metrics data")
    
    # Load data
    with st.spinner("Loading data..."):
        df = load_data()
    
    if df is None or df.empty:
        st.error("No data available. Please run sec_metrics_pipeline.py first.")
        st.stop()
    
    # Success message that fades after 3 seconds
    success_placeholder = st.empty()
    success_placeholder.success(f"Loaded {len(df):,} records")
    
    # Add JavaScript to fade out the success message after 3 seconds
    st.markdown("""
        <script>
        setTimeout(function() {
            const successElements = window.parent.document.querySelectorAll('[data-testid="stSuccess"]');
            successElements.forEach(element => {
                element.style.transition = 'opacity 1s';
                element.style.opacity = '0';
                setTimeout(() => element.remove(), 1000);
            });
        }, 3000);
        </script>
    """, unsafe_allow_html=True)
    
    # Sidebar filters
    st.sidebar.header("🔍 Filters")
    
    # Company selection
    st.sidebar.subheader("Companies")
    all_companies = get_unique_values(df, 'name')
    
    select_all_companies = st.sidebar.checkbox("Select All Companies", value=True, key="select_all_companies")
    
    if select_all_companies:
        selected_companies = all_companies
    else:
        selected_companies = st.sidebar.multiselect(
            "Choose companies:",
            options=all_companies,
            default=[]
        )
    
    # Metric selection
    st.sidebar.subheader("Metrics")
    all_metrics = get_unique_values(df, 'metric')
    
    select_all_metrics = st.sidebar.checkbox("Select All Metrics", value=True, key="select_all_metrics")
    
    if select_all_metrics:
        selected_metrics = all_metrics
    else:
        selected_metrics = st.sidebar.multiselect(
            "Choose metrics:",
            options=all_metrics,
            default=[]
        )
    
    # Date range selection
    st.sidebar.subheader("Date Range")
    
    if 'period_date' in df.columns:
        min_date = df['period_date'].min()
        max_date = df['period_date'].max()
        
        if pd.notna(min_date) and pd.notna(max_date):
            start_date = st.sidebar.date_input(
                "Start Date",
                value=min_date,
                min_value=min_date,
                max_value=max_date
            )
            
            end_date = st.sidebar.date_input(
                "End Date",
                value=max_date,
                min_value=min_date,
                max_value=max_date
            )
        else:
            st.sidebar.warning("Date information not available")
            start_date = None
            end_date = None
    else:
        st.sidebar.warning("Date column not found")
        start_date = None
        end_date = None
    
    # Filter data
    if selected_companies and selected_metrics and start_date and end_date:
        filtered_df = filter_dataframe(df, selected_companies, selected_metrics, start_date, end_date)
        
        # Display summary statistics
        st.header("📈 Summary")
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.metric("Total Records", f"{len(filtered_df):,}")
        with col2:
            st.metric("Companies", len(filtered_df['name'].unique()) if 'name' in filtered_df.columns else 0)
        with col3:
            st.metric("Metrics", len(filtered_df['metric'].unique()) if 'metric' in filtered_df.columns else 0)
        with col4:
            st.metric("Date Range", f"{filtered_df['period_date'].min().strftime('%Y-%m-%d')} to {filtered_df['period_date'].max().strftime('%Y-%m-%d')}" if 'period_date' in filtered_df.columns else "N/A")
        
        # Display data preview with download button inline
        display_df = format_display_dataframe(filtered_df)
        
        # Header and download button in same row
        col1, col2 = st.columns([3, 1])
        
        with col1:
            st.header("📋 Data Preview")
        
        with col2:
            # Convert to CSV
            csv = display_df.to_csv(index=False)
            
            # Create filename with timestamp
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"sec_metrics_{timestamp}.csv"
            
            # Italic text above button
            st.markdown(f"*Ready to download {len(filtered_df):,} filtered records*")
            
            st.download_button(
                label="📥 Download CSV",
                data=csv,
                file_name=filename,
                mime="text/csv",
                use_container_width=True
            )
        
        # Show data with pagination
        st.dataframe(
            display_df,
            use_container_width=True,
            height=400
        )
    
    else:
        st.warning("⚠️ Please select at least one company, one metric, and a valid date range to view data.")
    
    # Footer
    st.markdown("---")
    st.markdown("**Note:** Data is generated by `sec_metrics_pipeline.py` from SEC filings.")


if __name__ == "__main__":
    main()
