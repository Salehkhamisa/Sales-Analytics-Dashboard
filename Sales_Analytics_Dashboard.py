import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st
from io import BytesIO
from datetime import datetime
import numpy as np
import base64
import xlsxwriter
import calendar
from statsmodels.tsa.seasonal import seasonal_decompose
from sklearn.cluster import KMeans
from sklearn.preprocessing import StandardScaler
import warnings
from pandas.api.types import is_numeric_dtype, is_datetime64_any_dtype
import re
warnings.filterwarnings('ignore')

# --- Streamlit Configuration ---
st.set_page_config(
    page_title="OmniSales Analytics Hub",
    layout="wide",
    initial_sidebar_state="expanded",
    page_icon="🌐"
)

# --- Custom CSS for Professional Styling ---
st.markdown("""
<style>
    :root {
        --primary-color: #2563eb;
        --secondary-color: #10b981;
        --accent-color: #f59e0b;
        --dark-color: #1e3a8a;
        --light-color: #f0f9ff;
        --danger-color: #ef4444;
        --warning-color: #f97316;
        --success-color: #22c55e;
    }
    
    .main-title {
        font-size: 3em;
        color: var(--primary-color);
        text-align: center;
        margin-bottom: 20px;
        font-weight: 800;
        background: linear-gradient(90deg, var(--primary-color), var(--secondary-color));
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        padding: 10px;
    }
    .subheader {
        font-size: 1.7em;
        color: var(--dark-color);
        margin-top: 25px;
        border-bottom: 3px solid var(--light-color);
        padding-bottom: 10px;
        font-weight: 600;
    }
    .sidebar .sidebar-content {
        background-color: white;
        padding: 20px;
        border-radius: 12px;
        box-shadow: 0 4px 12px rgba(0,0,0,0.08);
        border: 1px solid #e5e7eb;
    }
    .metric-card {
        background: white;
        padding: 20px;
        border-radius: 16px;
        box-shadow: 0 4px 16px rgba(0, 0, 0, 0.08);
        text-align: center;
        margin-bottom: 20px;
        border-left: 5px solid var(--primary-color);
        transition: all 0.3s ease;
        height: 100%;
    }
    .metric-card:hover {
        transform: translateY(-5px);
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.12);
    }
    .metric-card h3 {
        color: #4b5563;
        font-size: 1.1em;
        margin-bottom: 10px;
    }
    .metric-card h2 {
        color: var(--dark-color);
        font-size: 1.8em;
        margin: 5px 0;
        font-weight: 700;
    }
    .metric-card p {
        color: #6b7280;
        font-size: 0.9em;
        margin: 0;
    }
    .stButton>button {
        background: linear-gradient(135deg, var(--primary-color), var(--secondary-color));
        color: white;
        border-radius: 12px;
        padding: 12px 24px;
        font-size: 16px;
        font-weight: 600;
        border: none;
        transition: all 0.3s ease;
        box-shadow: 0 4px 8px rgba(37, 99, 235, 0.2);
    }
    .stButton>button:hover {
        transform: scale(1.02);
        box-shadow: 0 6px 12px rgba(37, 99, 235, 0.3);
    }
    .info-box {
        background: var(--light-color);
        padding: 20px;
        border-left: 5px solid var(--primary-color);
        border-radius: 12px;
        margin-bottom: 25px;
        box-shadow: 0 2px 10px rgba(0,0,0,0.05);
    }
    .footer {
        text-align: center;
        color: #6b7280;
        margin-top: 40px;
        font-size: 0.9em;
        padding: 20px;
        background: white;
        border-radius: 12px;
        box-shadow: 0 2px 10px rgba(0,0,0,0.05);
        border: 1px solid #e5e7eb;
    }
    .tab-container {
        background-color: white;
        border-radius: 16px;
        padding: 25px;
        box-shadow: 0 4px 16px rgba(0,0,0,0.08);
        margin-bottom: 25px;
        border: 1px solid #e5e7eb;
    }
    .stSelectbox, .stMultiselect, .stSlider, .stDateInput {
        margin-bottom: 20px;
    }
    .highlight {
        background: linear-gradient(90deg, rgba(37,99,235,0.1), rgba(16,185,129,0.1));
        padding: 3px 8px;
        border-radius: 6px;
        font-weight: 600;
        color: var(--primary-color);
    }
    .dataframe {
        border-radius: 12px;
        box-shadow: 0 2px 10px rgba(0,0,0,0.05);
        border: 1px solid #e5e7eb !important;
    }
    @keyframes fadeIn {
        from { opacity: 0; transform: translateY(10px); }
        to { opacity: 1; transform: translateY(0); }
    }
    .animated {
        animation: fadeIn 0.6s ease-out;
    }
    .positive {
        color: var(--success-color);
        font-weight: 600;
    }
    .negative {
        color: var(--danger-color);
        font-weight: 600;
    }
    .stDataFrame {
        border-radius: 12px !important;
    }
    .stProgress > div > div > div > div {
        background: linear-gradient(90deg, var(--primary-color), var(--secondary-color));
    }
</style>
""", unsafe_allow_html=True)

# --- Helper Functions ---
def detect_column_types(df):
    """Automatically detect date, numeric, and categorical columns."""
    date_cols = []
    numeric_cols = []
    categorical_cols = []
    money_cols = []
    
    for col in df.columns:
        # Detect date columns
        if is_datetime64_any_dtype(df[col]):
            date_cols.append(col)
        # Detect numeric columns
        elif is_numeric_dtype(df[col]):
            numeric_cols.append(col)
            # Check for money columns (currency symbols or dollar amounts)
            sample = str(df[col].head(1).values[0])
            if '$' in sample or any(word in col.lower() for word in ['price', 'amount', 'revenue', 'cost', 'profit']):
                money_cols.append(col)
        # Treat everything else as categorical
        else:
            categorical_cols.append(col)
    
    return {
        'date_cols': date_cols,
        'numeric_cols': numeric_cols,
        'categorical_cols': categorical_cols,
        'money_cols': money_cols
    }

def clean_column_names(df):
    """Clean column names by removing special characters and making them lowercase."""
    df.columns = [re.sub(r'[^a-zA-Z0-9]', '_', col).lower() for col in df.columns]
    return df

def format_large_number(num, is_money=False):
    """Format large numbers with K/M/B suffixes."""
    if pd.isna(num):
        return "-"
    
    if is_money:
        if abs(num) >= 1e9:
            return f"${num/1e9:.2f}B"
        elif abs(num) >= 1e6:
            return f"${num/1e6:.2f}M"
        elif abs(num) >= 1e3:
            return f"${num/1e3:.1f}K"
        return f"${num:,.2f}"
    else:
        if abs(num) >= 1e9:
            return f"{num/1e9:.2f}B"
        elif abs(num) >= 1e6:
            return f"{num/1e6:.2f}M"
        elif abs(num) >= 1e3:
            return f"{num/1e3:.1f}K"
        return f"{num:,.0f}"

def generate_sample_data():
    """Generate comprehensive sample data with realistic patterns."""
    np.random.seed(42)
    n_records = 5000
    dates = pd.date_range(start="2021-01-01", end="2023-12-31", freq="D")
    
    # Products and categories
    products = {
        "Electronics": ["Quantum Laptop", "4K Monitor", "Smartphone Pro", "Tablet Plus", "Gaming Console"],
        "Furniture": ["Ergonomic Chair", "Standing Desk", "Office Sofa", "Conference Table"],
        "Software": ["Productivity Suite", "Security Package", "Design Software", "Database System"],
        "Services": ["Consulting", "Maintenance", "Training", "Implementation"]
    }
    
    # Regions and sales reps
    regions = ["North America", "Europe", "Asia Pacific", "Latin America", "Middle East"]
    sales_reps = {
        "North America": ["Smith", "Johnson", "Williams"],
        "Europe": ["Brown", "Jones", "Miller"],
        "Asia Pacific": ["Davis", "Garcia", "Rodriguez"],
        "Latin America": ["Martinez", "Hernandez", "Lopez"],
        "Middle East": ["Gonzalez", "Wilson", "Anderson"]
    }
    
    # Generate data
    data = {
        "date": np.random.choice(dates, n_records),
        "region": np.random.choice(regions, n_records, p=[0.4, 0.3, 0.2, 0.05, 0.05]),
        "customer_type": np.random.choice(["Retail", "Wholesale", "Corporate", "Government"], n_records, p=[0.4, 0.3, 0.2, 0.1]),
        "sales_channel": np.random.choice(["Online", "In-Store", "Reseller", "Direct"], n_records, p=[0.5, 0.3, 0.15, 0.05]),
        "discount": np.random.choice([0, 0.05, 0.1, 0.15, 0.2], n_records, p=[0.6, 0.2, 0.1, 0.05, 0.05])
    }
    
    # Add product information based on category probabilities
    categories = list(products.keys())
    category_probs = [0.4, 0.3, 0.2, 0.1]  # Electronics, Furniture, Software, Services
    data["category"] = np.random.choice(categories, n_records, p=category_probs)
    data["product"] = [np.random.choice(products[cat]) for cat in data["category"]]
    
    # Add sales rep based on region
    data["sales_rep"] = [np.random.choice(sales_reps[region]) for region in data["region"]]
    
    # Generate quantities and prices based on category
    data["quantity"] = np.random.poisson(lam=3, size=n_records) + 1
    price_ranges = {
        "Electronics": (500, 2000),
        "Furniture": (200, 1000),
        "Software": (50, 500),
        "Services": (100, 300)
    }
    data["unit_price"] = [np.random.uniform(*price_ranges[cat]) for cat in data["category"]]
    
    # Create DataFrame
    df = pd.DataFrame(data)
    
    # Calculate financial metrics
    df["revenue"] = df["quantity"] * df["unit_price"] * (1 - df["discount"])
    df["cost"] = df["revenue"] * np.random.uniform(0.5, 0.8, n_records)
    df["profit"] = df["revenue"] - df["cost"]
    df["profit_margin"] = df["profit"] / df["revenue"]
    
    # Add seasonality
    df["month"] = df["date"].dt.month
    df["quarter"] = df["date"].dt.quarter
    df["year"] = df["date"].dt.year
    
    # Add promotions
    promotion_dates = [
        datetime(2021, 11, 25), datetime(2021, 12, 15),
        datetime(2022, 6, 15), datetime(2022, 11, 25),
        datetime(2023, 6, 15), datetime(2023, 11, 25)
    ]
    df.loc[df['date'].isin(promotion_dates), 'discount'] = np.random.choice([0.25, 0.3, 0.35], size=len(df[df['date'].isin(promotion_dates)]))
    
    return df.sort_values("date")

def detect_time_column(df, date_cols):
    """Automatically select the most likely time column."""
    if not date_cols:
        return None
    
    # Prefer columns with 'date' in name
    for col in date_cols:
        if 'date' in col.lower():
            return col
    
    # Otherwise return the first datetime column
    return date_cols[0]

def detect_value_column(df, numeric_cols):
    """Automatically select the most likely value column."""
    if not numeric_cols:
        return None
    
    # Look for common financial terms
    financial_terms = ['revenue', 'sales', 'amount', 'value', 'price', 'profit']
    for term in financial_terms:
        for col in numeric_cols:
            if term in col.lower():
                return col
    
    # Otherwise return the first numeric column
    return numeric_cols[0]

def detect_category_columns(df, categorical_cols):
    """Automatically select likely category columns."""
    if not categorical_cols:
        return []
    
    # Look for common category terms
    category_terms = ['category', 'type', 'segment', 'region', 'product', 'department']
    detected = []
    
    for term in category_terms:
        for col in categorical_cols:
            if term in col.lower() and col not in detected:
                detected.append(col)
    
    # If none found, return up to 3 categorical columns with lowest cardinality
    if not detected:
        cardinality = {col: df[col].nunique() for col in categorical_cols}
        detected = sorted(cardinality.keys(), key=lambda x: cardinality[x])[:3]
    
    return detected

# --- Main App ---
def main():
    # --- Title and Header ---
    st.markdown('<div class="main-title">🌐 OmniSales Analytics Hub</div>', unsafe_allow_html=True)
    st.markdown("""
    <div style="text-align: center; margin-bottom: 30px; color: #4b5563; font-size: 1.1em;">
        The <span class="highlight">universal sales intelligence platform</span> that works with any dataset.<br>
        Upload your data and get instant insights, no matter the format or structure.
    </div>
    """, unsafe_allow_html=True)
    
    # --- Data Upload Section ---
    with st.expander("📤 Data Upload & Configuration", expanded=True):
        col1, col2 = st.columns([3, 1])
        with col1:
            uploaded_file = st.file_uploader("Upload your sales data (CSV, Excel, JSON)", 
                                           type=["csv", "xlsx", "json"], 
                                           help="Upload any sales-related dataset. We'll automatically detect the structure.")
        with col2:
            demo_btn = st.button("Use Demo Dataset", help="Load our comprehensive demo dataset with realistic patterns")
        
        if uploaded_file:
            try:
                file_ext = uploaded_file.name.split('.')[-1].lower()
                
                if file_ext == 'csv':
                    df = pd.read_csv(uploaded_file)
                elif file_ext == 'xlsx':
                    df = pd.read_excel(uploaded_file)
                elif file_ext == 'json':
                    df = pd.read_json(uploaded_file)
                else:
                    st.error("Unsupported file format. Please upload CSV, Excel, or JSON.")
                    st.stop()
                
                # Clean column names
                df = clean_column_names(df)
                
                # Detect column types
                col_types = detect_column_types(df)
                
                st.success("✅ File uploaded successfully! Detected columns:")
                
                # Show column type detection
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.markdown("**Date Columns**")
                    st.write(col_types['date_cols'] or "None detected")
                with col2:
                    st.markdown("**Numeric Columns**")
                    st.write(col_types['numeric_cols'] or "None detected")
                with col3:
                    st.markdown("**Categorical Columns**")
                    st.write(col_types['categorical_cols'] or "None detected")
                
                # Allow user to override auto-detection
                with st.expander("🔧 Manual Column Configuration", expanded=False):
                    st.markdown("Override automatic column detection if needed.")
                    
                    # Time column selection
                    time_col = st.selectbox(
                        "Select Time Column",
                        options=col_types['date_cols'] + ['None'],
                        index=0 if col_types['date_cols'] else len(col_types['date_cols']),
                        help="Select the column that represents dates/times"
                    )
                    
                    # Value column selection
                    value_col = st.selectbox(
                        "Select Primary Value Column",
                        options=col_types['numeric_cols'] + ['None'],
                        index=0 if col_types['numeric_cols'] else len(col_types['numeric_cols']),
                        help="Select the column that represents monetary values or quantities"
                    )
                    
                    # Category columns selection
                    category_cols = st.multiselect(
                        "Select Category Columns",
                        options=col_types['categorical_cols'],
                        default=col_types['categorical_cols'][:3] if col_types['categorical_cols'] else [],
                        help="Select columns that represent categories or dimensions"
                    )
                
                # If user selected 'None', reset to auto-detection
                if time_col == 'None':
                    time_col = detect_time_column(df, col_types['date_cols'])
                if value_col == 'None':
                    value_col = detect_value_column(df, col_types['numeric_cols'])
                if not category_cols:
                    category_cols = detect_category_columns(df, col_types['categorical_cols'])
                
                # Store detected columns
                detected_cols = {
                    'time': time_col,
                    'value': value_col,
                    'categories': category_cols,
                    'all_numeric': col_types['numeric_cols'],
                    'all_date': col_types['date_cols'],
                    'all_categorical': col_types['categorical_cols']
                }
                
            except Exception as e:
                st.error(f"❌ Error processing file: {str(e)}")
                st.stop()
        else:
            df = generate_sample_data()
            col_types = detect_column_types(df)
            detected_cols = {
                'time': 'date',
                'value': 'revenue',
                'categories': ['region', 'category', 'product'],
                'all_numeric': col_types['numeric_cols'],
                'all_date': col_types['date_cols'],
                'all_categorical': col_types['categorical_cols']
            }
            st.info("ℹ️ Using comprehensive demo dataset with 5,000+ records featuring realistic patterns.")
    
    # --- Data Processing ---
    if 'detected_cols' not in locals():
        st.warning("Please upload a file or use the demo dataset.")
        st.stop()
    
    # Ensure we have required columns
    if not detected_cols['time'] or not detected_cols['value']:
        st.error("Could not detect both time and value columns. Please specify manually.")
        st.stop()
    
    # Convert time column to datetime
    try:
        df[detected_cols['time']] = pd.to_datetime(df[detected_cols['time']])
    except:
        st.error(f"Could not convert '{detected_cols['time']}' column to datetime. Please select a valid time column.")
        st.stop()
    
    # --- Sidebar Filters ---
    st.sidebar.header("🔍 Data Filters")
    st.sidebar.markdown("Customize your analysis with precision controls.")
    
    with st.sidebar.expander("⏳ Time Period", expanded=True):
        min_date = df[detected_cols['time']].min()
        max_date = df[detected_cols['time']].max()
        
        date_range = st.date_input(
            "Select Date Range",
            [min_date, max_date],
            min_value=min_date,
            max_value=max_date
        )
        
        time_granularity = st.radio(
            "Analysis Granularity", 
            ["Daily", "Weekly", "Monthly", "Quarterly", "Yearly"], 
            index=2
        )
    
    with st.sidebar.expander("📊 Value Filters", expanded=True):
        if detected_cols['value'] and detected_cols['value'] in df.columns:
            value_min = float(df[detected_cols['value']].min())
            value_max = float(df[detected_cols['value']].max())
            
            value_range = st.slider(
                f"Range for {detected_cols['value']}",
                min_value=value_min,
                max_value=value_max,
                value=(value_min, value_max)
            )
    
    with st.sidebar.expander("🗂 Category Filters", expanded=True):
        category_filters = {}
        for cat_col in detected_cols['categories'][:3]:  # Limit to 3 categories for UI
            if cat_col in df.columns:
                options = df[cat_col].unique()
                selected = st.multiselect(
                    f"Filter by {cat_col}",
                    options=options,
                    default=options
                )
                category_filters[cat_col] = selected
    
    # Apply filters
    filtered_df = df[
        (df[detected_cols['time']].between(pd.to_datetime(date_range[0]), pd.to_datetime(date_range[1]))) &
        (df[detected_cols['value']].between(value_range[0], value_range[1]))
    ]
    
    for cat_col, selected in category_filters.items():
        filtered_df = filtered_df[filtered_df[cat_col].isin(selected)]
    
    if filtered_df.empty:
        st.warning("⚠️ No data matches the selected filters. Please adjust your criteria.")
        st.stop()
    
    # --- Enhanced Data Overview ---
    st.markdown('<div class="subheader">📋 Data Overview</div>', unsafe_allow_html=True)
    
    # Calculate metrics
    total_value = filtered_df[detected_cols['value']].sum()
    avg_value = filtered_df[detected_cols['value']].mean()
    min_date_str = filtered_df[detected_cols['time']].min().strftime('%b %d, %Y')
    max_date_str = filtered_df[detected_cols['time']].max().strftime('%b %d, %Y')
    time_period = f"{min_date_str} to {max_date_str}"
    
    # Determine if value is likely monetary
    is_money = any(term in detected_cols['value'].lower() for term in ['revenue', 'sales', 'amount', 'price', 'profit', 'cost'])
    
    # Create metric cards
    col1, col2, col3, col4 = st.columns(4)
    
    col1.markdown(f"""
    <div class="metric-card animated">
        <h3>Total {detected_cols['value'].title()}</h3>
        <h2>{format_large_number(total_value, is_money)}</h2>
        <p>{time_period}</p>
    </div>
    """, unsafe_allow_html=True)
    
    col2.markdown(f"""
    <div class="metric-card animated">
        <h3>Average {detected_cols['value'].title()}</h3>
        <h2>{format_large_number(avg_value, is_money)}</h2>
        <p>Per record</p>
    </div>
    """, unsafe_allow_html=True)
    
    col3.markdown(f"""
    <div class="metric-card animated">
        <h3>Time Period</h3>
        <h2>{filtered_df[detected_cols['time']].nunique()} days</h2>
        <p>{min_date_str} to {max_date_str}</p>
    </div>
    """, unsafe_allow_html=True)
    
    top_category = filtered_df.groupby(detected_cols['categories'][0] if detected_cols['categories'] else 'None')[detected_cols['value']].sum().idxmax()
    col4.markdown(f"""
    <div class="metric-card animated">
        <h3>Top {detected_cols['categories'][0].title() if detected_cols['categories'] else 'Category'}</h3>
        <h2>{str(top_category)[:15] + ('...' if len(str(top_category)) > 15 else '')}</h2>
        <p>By {detected_cols['value'].title()}</p>
    </div>
    """, unsafe_allow_html=True)
    
    # --- Advanced Analytics Tabs ---
    tab1, tab2, tab3, tab4, tab5 = st.tabs(["📈 Trends Analysis", "🧩 Dimension Insights", "📊 Performance Matrix", "🌍 Geographic View", "🔍 Raw Data"])
    
    with tab1:
        st.markdown('<div class="subheader">📈 Time Series Analysis</div>', unsafe_allow_html=True)
        
        # Determine aggregation frequency
        if time_granularity == "Daily":
            freq = "D"
            date_format = "%b %d, %Y"
        elif time_granularity == "Weekly":
            freq = "W-MON"
            date_format = "Week of %b %d"
        elif time_granularity == "Monthly":
            freq = "M"
            date_format = "%b %Y"
        elif time_granularity == "Quarterly":
            freq = "Q"
            date_format = "Q%q %Y"
        else:  # Yearly
            freq = "Y"
            date_format = "%Y"
        
        # Create time series data
        ts_data = filtered_df.set_index(detected_cols['time']).resample(freq).agg({
            detected_cols['value']: "sum"
        }).reset_index()
        
        # Add additional numeric columns if available
        additional_values = [col for col in detected_cols['all_numeric'] 
                           if col != detected_cols['value'] and col in df.columns]
        
        for val_col in additional_values[:2]:  # Limit to 2 additional values
            ts_data[val_col] = filtered_df.set_index(detected_cols['time']).resample(freq)[val_col].sum()
        
        ts_data["date_str"] = ts_data[detected_cols['time']].dt.strftime(date_format)
        
        # Create time series chart
        fig1 = go.Figure()
        
        # Primary value
        fig1.add_trace(
            go.Scatter(
                x=ts_data["date_str"],
                y=ts_data[detected_cols['value']],
                name=detected_cols['value'].title(),
                line=dict(color="#2563eb", width=3),
                mode="lines+markers",
                marker=dict(size=8, color="#2563eb")
            )
        )
        
        # Additional values (up to 2)
        colors = ["#10b981", "#f59e0b"]
        for i, val_col in enumerate(additional_values[:2]):
            fig1.add_trace(
                go.Bar(
                    x=ts_data["date_str"],
                    y=ts_data[val_col],
                    name=val_col.title(),
                    marker_color=colors[i],
                    opacity=0.6,
                    yaxis="y2" if i == 1 else None
                )
            )
        
        # Layout configuration
        fig1.update_layout(
            title=f"{time_granularity} {detected_cols['value'].title()} Trend",
            xaxis_title="Time Period",
            yaxis_title=detected_cols['value'].title(),
            hovermode="x unified",
            template="plotly_white",
            height=500,
            showlegend=True
        )
        
        # Add secondary axis if needed
        if additional_values:
            fig1.update_layout(
                yaxis2=dict(
                    title=additional_values[0].title(),
                    overlaying="y",
                    side="right",
                    showgrid=False
                )
            )
        
        st.plotly_chart(fig1, use_container_width=True)
        
        # Seasonality decomposition
        if len(ts_data) >= 24:  # Need at least 2 years for meaningful seasonality
            with st.expander("🔍 Seasonality Analysis", expanded=False):
                try:
                    # Prepare data for decomposition
                    ts_decomp = filtered_df.set_index(detected_cols['time'])[detected_cols['value']].resample("D").sum().fillna(0)
                    
                    if len(ts_decomp) > 0:
                        decomposition = seasonal_decompose(ts_decomp, model='additive', period=30)
                        
                        fig2 = make_subplots(rows=4, cols=1, shared_xaxes=True)
                        
                        fig2.add_trace(
                            go.Scatter(
                                x=decomposition.observed.index, 
                                y=decomposition.observed, 
                                name="Observed",
                                line=dict(color="#2563eb")
                            ),
                            row=1, col=1
                        )
                        
                        fig2.add_trace(
                            go.Scatter(
                                x=decomposition.trend.index, 
                                y=decomposition.trend, 
                                name="Trend",
                                line=dict(color="#10b981")
                            ),
                            row=2, col=1
                        )
                        
                        fig2.add_trace(
                            go.Scatter(
                                x=decomposition.seasonal.index, 
                                y=decomposition.seasonal, 
                                name="Seasonal",
                                line=dict(color="#f59e0b")
                            ),
                            row=3, col=1
                        )
                        
                        fig2.add_trace(
                            go.Scatter(
                                x=decomposition.resid.index, 
                                y=decomposition.resid, 
                                name="Residual",
                                line=dict(color="#ef4444")
                            ),
                            row=4, col=1
                        )
                        
                        fig2.update_layout(
                            title=f"{detected_cols['value'].title()} Decomposition (Trend, Seasonality, Residuals)",
                            height=600,
                            showlegend=False,
                            template="plotly_white"
                        )
                        
                        st.plotly_chart(fig2, use_container_width=True)
                except Exception as e:
                    st.warning(f"Could not perform seasonality analysis: {str(e)}")
    
    with tab2:
        st.markdown('<div class="subheader">🧩 Dimension Analysis</div>', unsafe_allow_html=True)
        
        if not detected_cols['categories']:
            st.info("No category columns detected for dimensional analysis.")
        else:
            # Let user select which category to analyze
            selected_category = st.selectbox(
                "Select Category to Analyze",
                options=detected_cols['categories'],
                index=0
            )
            
            # Calculate metrics by category
            category_metrics = filtered_df.groupby(selected_category).agg({
                detected_cols['value']: ["sum", "mean", "count"]
            }).reset_index()
            
            # Flatten multi-index columns
            category_metrics.columns = [f"{col[0]}_{col[1]}" if col[1] else col[0] for col in category_metrics.columns]
            
            # Rename columns for display
            category_metrics = category_metrics.rename(columns={
                f"{detected_cols['value']}_sum": "Total",
                f"{detected_cols['value']}_mean": "Average",
                f"{detected_cols['value']}_count": "Count"
            })
            
            # Sort by total value
            category_metrics = category_metrics.sort_values("Total", ascending=False)
            
            # Create charts
            col1, col2 = st.columns(2)
            
            with col1:
                # Bar chart of total by category
                fig3 = px.bar(
                    category_metrics,
                    x=selected_category,
                    y="Total",
                    title=f"Total {detected_cols['value'].title()} by {selected_category.title()}",
                    color="Total",
                    color_continuous_scale="Blues",
                    text="Total"
                )
                
                fig3.update_layout(
                    yaxis_title=f"Total {detected_cols['value'].title()}",
                    xaxis_title=selected_category.title(),
                    template="plotly_white"
                )
                
                st.plotly_chart(fig3, use_container_width=True)
            
            with col2:
                # Pie chart of distribution
                fig4 = px.pie(
                    category_metrics,
                    names=selected_category,
                    values="Total",
                    title=f"Distribution of {detected_cols['value'].title()}",
                    hole=0.4
                )
                
                fig4.update_traces(
                    textinfo="percent+label",
                    marker=dict(line=dict(color='#ffffff', width=2))
                )
                
                st.plotly_chart(fig4, use_container_width=True)
            
            # Show detailed table
            st.markdown(f"#### Detailed {selected_category.title()} Metrics")
            st.dataframe(
                category_metrics.style
                .format({
                    "Total": lambda x: format_large_number(x, is_money),
                    "Average": lambda x: format_large_number(x, is_money),
                    "Count": "{:,}"
                })
                .background_gradient(subset=["Total"], cmap="Blues")
                .background_gradient(subset=["Average"], cmap="Greens"),
                use_container_width=True
            )
    
    with tab3:
        st.markdown('<div class="subheader">📊 Performance Matrix</div>', unsafe_allow_html=True)
        
        if len(detected_cols['categories']) >= 2:
            # Let user select which categories to compare
            col1, col2 = st.columns(2)
            
            with col1:
                x_category = st.selectbox(
                    "X-Axis Category",
                    options=detected_cols['categories'],
                    index=0
                )
            
            with col2:
                y_category = st.selectbox(
                    "Y-Axis Category",
                    options=[c for c in detected_cols['categories'] if c != x_category],
                    index=0
                )
            
            # Calculate metrics
            matrix_data = filtered_df.groupby([x_category, y_category]).agg({
                detected_cols['value']: "sum"
            }).reset_index()
            
            # Create heatmap
            fig5 = px.density_heatmap(
                matrix_data,
                x=x_category,
                y=y_category,
                z=detected_cols['value'],
                title=f"{detected_cols['value'].title()} by {x_category.title()} and {y_category.title()}",
                color_continuous_scale="Viridis",
                text_auto=True
            )
            
            st.plotly_chart(fig5, use_container_width=True)
            
            # Create bubble chart
            fig6 = px.scatter(
                matrix_data,
                x=x_category,
                y=y_category,
                size=detected_cols['value'],
                color=detected_cols['value'],
                title=f"Bubble Chart: {x_category.title()} vs {y_category.title()}",
                hover_name=x_category,
                size_max=60
            )
            
            st.plotly_chart(fig6, use_container_width=True)
        else:
            st.info("Need at least 2 category columns for performance matrix analysis.")
    
    with tab4:
        st.markdown('<div class="subheader">🌍 Geographic Analysis</div>', unsafe_allow_html=True)
        
        # Try to find geographic columns
        geo_columns = [col for col in detected_cols['categories'] 
                      if any(term in col.lower() for term in ['region', 'country', 'state', 'city', 'location'])]
        
        if not geo_columns:
            st.info("No geographic columns detected for mapping.")
        else:
            selected_geo = st.selectbox(
                "Select Geographic Column",
                options=geo_columns,
                index=0
            )
            
            # Calculate metrics by geographic area
            geo_metrics = filtered_df.groupby(selected_geo).agg({
                detected_cols['value']: "sum"
            }).reset_index()
            
            # Try to plot on map (simple version - would need actual coordinates in real implementation)
            try:
                fig7 = px.choropleth(
                    geo_metrics,
                    locations=selected_geo,
                    locationmode="country names",
                    color=detected_cols['value'],
                    title=f"{detected_cols['value'].title()} by {selected_geo.title()}",
                    color_continuous_scale="Blues"
                )
                
                st.plotly_chart(fig7, use_container_width=True)
            except:
                # Fallback to bar chart if mapping fails
                fig8 = px.bar(
                    geo_metrics,
                    x=selected_geo,
                    y=detected_cols['value'],
                    title=f"{detected_cols['value'].title()} by {selected_geo.title()}",
                    color=detected_cols['value'],
                    color_continuous_scale="Blues"
                )
                
                st.plotly_chart(fig8, use_container_width=True)
    
    with tab5:
        st.markdown('<div class="subheader">🔍 Raw Data Explorer</div>', unsafe_allow_html=True)
        
        # Show raw data with formatting
        st.dataframe(
            filtered_df.style
            .format({
                detected_cols['time']: lambda x: x.strftime('%Y-%m-%d'),
                detected_cols['value']: lambda x: format_large_number(x, is_money)
            })
            .background_gradient(subset=[detected_cols['value']], cmap="Blues"),
            height=600,
            use_container_width=True
        )
        
        # Data export options
        st.markdown("#### Export Data")
        
        export_col1, export_col2, export_col3 = st.columns(3)
        
        with export_col1:
            export_format = st.selectbox("Export Format", ["CSV", "Excel", "JSON"])
        
        with export_col2:
            export_scope = st.selectbox("Export Scope", ["Filtered Data", "Full Dataset"])
        
        with export_col3:
            st.markdown("<br>", unsafe_allow_html=True)
            export_btn = st.button("Generate Export")
        
        if export_btn:
            export_data = filtered_df if export_scope == "Filtered Data" else df
            
            if export_format == "CSV":
                csv = export_data.to_csv(index=False)
                st.download_button(
                    label="Download CSV",
                    data=csv,
                    file_name="sales_data.csv",
                    mime="text/csv"
                )
            elif export_format == "Excel":
                excel_buffer = BytesIO()
                with pd.ExcelWriter(excel_buffer, engine='xlsxwriter') as writer:
                    export_data.to_excel(writer, index=False, sheet_name='Sales Data')
                    workbook = writer.book
                    worksheet = writer.sheets['Sales Data']
                    
                    # Add formatting
                    if is_money:
                        money_format = workbook.add_format({'num_format': '$#,##0.00'})
                        worksheet.set_column(
                            export_data.columns.get_loc(detected_cols['value']),
                            export_data.columns.get_loc(detected_cols['value']),
                            None,
                            money_format
                        )
                
                st.download_button(
                    label="Download Excel",
                    data=excel_buffer.getvalue(),
                    file_name="sales_data.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:  # JSON
                json_data = export_data.to_json(orient="records", date_format="iso")
                st.download_button(
                    label="Download JSON",
                    data=json_data,
                    file_name="sales_data.json",
                    mime="application/json"
                )
    
    # --- Advanced Features Section ---
    st.markdown('<div class="subheader">🚀 Advanced Features</div>', unsafe_allow_html=True)
    
    with st.expander("🔮 Predictive Analytics (Beta)", expanded=False):
        st.markdown("""
        **Coming Soon:** AI-powered predictive analytics features.
        - 30-day sales forecasting
        - Anomaly detection
        - Predictive customer segmentation
        """)
        
        if st.button("Join Beta Waitlist"):
            st.success("You've been added to the beta waitlist. We'll notify you when these features are available!")
    
    with st.expander("🤖 AI Insights (Experimental)", expanded=False):
        st.markdown("""
        **Future Integration:** AI-generated business insights.
        - Automated trend explanations
        - Anomaly detection alerts
        - Prescriptive recommendations
        """)
    
    # --- Footer ---
    st.markdown("""
    <div class="footer">
        <p><strong>OmniSales Analytics Hub</strong> v4.0 | © 2023 Data Intelligence Inc.</p>
        <p style="font-size: 0.8em;">Analyzed {:,} records | Last updated: {}</p>
    </div>
    """.format(len(filtered_df), datetime.now().strftime("%Y-%m-%d %H:%M")), unsafe_allow_html=True)

if __name__ == "__main__":
    main()