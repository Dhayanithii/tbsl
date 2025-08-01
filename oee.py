import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime, timedelta
import io
import time

# Configure page
st.set_page_config(page_title="Trim Deck Machine OEE Dashboard", layout="wide", page_icon="⚙")

# Default predefined times (in minutes)
DEFAULT_PREDEFINED_TIMES = {
    'UD01 - Packaging': 5,
    'UD21 - Stop for Quality': 5,
    'TL02 - Coil thickness change': 25,
    'TL03 - Roll cleaning': 20,
    'TL04 - Branding preparation': 5,
    'TL07 - Tool change': 120,
    'TL08 - GF setup changeover': 10,
    'TL09 - Coil Preparation/loading & feeding': 10
}

@st.cache_data
def process_excel_file(file_content):
    """Cache Excel file processing for better performance"""
    df = pd.read_excel(io.BytesIO(file_content))
    return df

@st.cache_data
def process_csv_file(file_content):
    """Cache CSV file processing for better performance"""
    df = pd.read_csv(io.StringIO(file_content.decode('utf-8')))
    return df

def robust_datetime_parser(datetime_str):
    """Parse datetime strings with various formats"""
    try:
        if pd.isna(datetime_str):
            return None
        
        datetime_str = str(datetime_str).strip()
        
        # List of possible datetime formats
        datetime_formats = [
            '%Y-%m-%dT%H:%M:%S.%f',    # 2025-06-30T23:57:25.66
            '%Y-%m-%dT%H:%M:%S',       # 2025-06-30T23:57:25
            '%Y-%m-%d %H:%M:%S.%f',    # 2025-06-30 23:57:25.66
            '%Y-%m-%d %H:%M:%S',       # 2025-06-30 23:57:25
            '%m/%d/%Y %H:%M:%S',       # 06/30/2025 23:57:25
            '%m/%d/%Y %H:%M:%S.%f',    # 06/30/2025 23:57:25.66
            '%d/%m/%Y %H:%M:%S',       # 30/06/2025 23:57:25
            '%d/%m/%Y %H:%M:%S.%f',    # 30/06/2025 23:57:25.66
        ]
        
        for fmt in datetime_formats:
            try:
                return pd.to_datetime(datetime_str, format=fmt)
            except:
                continue
        
        # If none of the formats work, try pandas default parser
        return pd.to_datetime(datetime_str, errors='coerce')
    
    except Exception as e:
        st.warning(f"Could not parse datetime: {datetime_str} - Error: {str(e)}")
        return None
def parse_duration(duration_str):
    """Parse duration string with better error handling and multiple formats"""
    try:
        if pd.isna(duration_str):
            return 0
        
        # Handle datetime objects directly
        if isinstance(duration_str, datetime):
            # Extract time components from datetime object
            hours = duration_str.hour
            minutes = duration_str.minute
            seconds = duration_str.second
            return hours * 60 + minutes + seconds / 60
        
        duration_str = str(duration_str).strip()
        
        # Check if it looks like a datetime string representation
        if duration_str.startswith('datetime.datetime('):
            # Extract the time part from string representation
            # This is a fallback for string representations of datetime objects
            import re
            match = re.search(r'datetime\.datetime\(\d+, \d+, \d+, (\d+), (\d+), (\d+)\)', duration_str)
            if match:
                hours, minutes, seconds = map(int, match.groups())
                return hours * 60 + minutes + seconds / 60
        
        # Handle standard datetime string format (1900-01-01 HH:MM:SS)
        if duration_str.startswith('1900-01-01'):
            time_part = duration_str.split(' ')[1] if ' ' in duration_str else duration_str.split('T')[1]
            parts = time_part.split(':')
            if len(parts) >= 2:
                hours = int(parts[0])
                minutes = int(parts[1])
                seconds = int(parts[2]) if len(parts) > 2 else 0
                return hours * 60 + minutes + seconds / 60
        
        # Handle H:MM:SS format
        if ':' in duration_str:
            parts = duration_str.split(':')
            if len(parts) == 3:
                try:
                    hours = int(float(parts[0]))
                    minutes = int(float(parts[1]))
                    seconds = int(float(parts[2]))
                    return hours * 60 + minutes + seconds / 60
                except:
                    hours = float(parts[0])
                    minutes = float(parts[1])
                    seconds = float(parts[2])
                    return hours * 60 + minutes + seconds / 60
            elif len(parts) == 2:
                try:
                    minutes = int(float(parts[0]))
                    seconds = int(float(parts[1]))
                    return minutes + seconds / 60
                except:
                    minutes = float(parts[0])
                    seconds = float(parts[1])
                    return minutes + seconds / 60
        
        # Try to parse as decimal minutes
        return float(duration_str)
    
    except (ValueError, TypeError, AttributeError) as e:
        st.warning(f"Could not parse duration: {duration_str} - Error: {str(e)}")
        return 0
def validate_data(df):
    """Validate the uploaded data with improved error handling"""
    issues = []
    
    # Check for missing columns
    required_columns = ['Start Time', 'Stop Time', 'Duration', 'Category', 'Reason']
    for col in required_columns:
        if col not in df.columns:
            issues.append(f"Column '{col}' is missing from the data")
    
    if len(issues) > 0:
        return issues
    
    # Check for missing values
    for col in required_columns:
        missing_count = df[col].isna().sum()
        if missing_count > 0:
            issues.append(f"Column '{col}' has {missing_count} missing values")
    
    # Test datetime parsing
    start_time_valid = 0
    stop_time_valid = 0
    
    for i, row in df.head(5).iterrows():  # Test first 5 rows
        start_parsed = robust_datetime_parser(row['Start Time'])
        stop_parsed = robust_datetime_parser(row['Stop Time'])
        
        if start_parsed is not None:
            start_time_valid += 1
        if stop_parsed is not None:
            stop_time_valid += 1
    
    if start_time_valid == 0:
        issues.append("Could not parse any Start Time values")
    if stop_time_valid == 0:
        issues.append("Could not parse any Stop Time values")
    
    # Test duration parsing
    valid_durations = 0
    for i, row in df.head(5).iterrows():  # Test first 5 rows
        duration_parsed = parse_duration(row['Duration'])
        if duration_parsed > 0:
            valid_durations += 1
    
    if valid_durations == 0:
        issues.append("Could not parse any Duration values")
    
    return issues

def split_cross_day_logs(df):
    """Split logs that span across multiple days with improved datetime handling"""
    split_logs = []
    
    # Parse datetime columns
    df['Start Time Parsed'] = df['Start Time'].apply(robust_datetime_parser)
    df['Stop Time Parsed'] = df['Stop Time'].apply(robust_datetime_parser)
    
    # Filter out rows with invalid datetime
    valid_rows = df.dropna(subset=['Start Time Parsed', 'Stop Time Parsed'])
    
    for idx, row in valid_rows.iterrows():
        start_time = row['Start Time Parsed']
        end_time = row['Stop Time Parsed']
        
        # Skip if datetime parsing failed
        if pd.isna(start_time) or pd.isna(end_time):
            continue
        
        # If log spans across days
        if start_time.date() != end_time.date():
            current_start = start_time
            
            while current_start.date() <= end_time.date():
                # End of current day
                if current_start.date() == end_time.date():
                    current_end = end_time
                else:
                    current_end = current_start.replace(hour=23, minute=59, second=59, microsecond=999999)
                
                # Calculate duration for this day
                duration_minutes = (current_end - current_start).total_seconds() / 60
                duration_str = f"{int(duration_minutes // 60)}:{int(duration_minutes % 60):02d}:{int((duration_minutes % 1) * 60):02d}"
                
                # Create new row for this day
                new_row = row.copy()
                new_row['Start Time'] = current_start
                new_row['Stop Time'] = current_end
                new_row['Duration'] = duration_str
                new_row['Date'] = current_start.date()
                
                split_logs.append(new_row)
                
                # Move to next day
                current_start = (current_start + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
        else:
            # Same day log
            new_row = row.copy()
            new_row['Date'] = start_time.date()
            split_logs.append(new_row)
    
    result_df = pd.DataFrame(split_logs)
    
    # Drop the temporary parsed columns
    if 'Start Time Parsed' in result_df.columns:
        result_df = result_df.drop(['Start Time Parsed', 'Stop Time Parsed'], axis=1)
    
    return result_df

def calculate_oee_metrics(df, selected_date, predefined_times):
    """Calculate OEE metrics for a specific date with progress indicator"""
    
    # Add progress indicators
    progress_bar = st.progress(0)
    status_text = st.empty()
    
    status_text.text('Filtering data...')
    progress_bar.progress(20)
    
    # Filter data for selected date
    date_data = df[df['Date'] == selected_date].copy()
    
    if date_data.empty:
        progress_bar.empty()
        status_text.empty()
        return None
    
    status_text.text('Parsing durations...')
    progress_bar.progress(40)
    
    # Parse durations
    date_data['Duration_Minutes'] = date_data['Duration'].apply(parse_duration)
    
    status_text.text('Calculating metrics...')
    progress_bar.progress(60)
    
    # Initialize metrics
    calendar_time = 24 * 60  # 24 hours in minutes
    scheduled_downtime = 0
    idle_downtime = 0
    unscheduled_downtime = 0
    transition_loss = 0
    minor_loss = 0
    
    # Category breakdown for visualization
    category_breakdown = {
        'Scheduled': 0,
        'Idle': 0,
        'Unscheduled': 0,
        'Transition Loss': 0,
        'Minor Loss': 0
    }
    
    reason_breakdown = {}
    
    status_text.text('Processing categories...')
    progress_bar.progress(80)
    
    for _, row in date_data.iterrows():
        duration_min = row['Duration_Minutes']
        category = row['Category']
        reason = row['Reason']
        
        # Skip if duration is 0 or invalid
        if duration_min <= 0:
            continue
        
        # Track reason breakdown
        if reason not in reason_breakdown:
            reason_breakdown[reason] = 0
        reason_breakdown[reason] += duration_min
        
        # Check if it's minor loss (< 3 minutes)
        if duration_min < 3:
            minor_loss += duration_min
            category_breakdown['Minor Loss'] += duration_min
            continue
        
        if category == 'Scheduled':
            scheduled_downtime += duration_min
            category_breakdown['Scheduled'] += duration_min
            
        elif category == 'Idle':
            idle_downtime += duration_min
            category_breakdown['Idle'] += duration_min
            
        elif category in ['Unscheduled', 'Transition Loss']:
            # Check if reason has predefined time
            if reason in predefined_times:
                predefined_min = predefined_times[reason]
                if duration_min <= predefined_min:
                    # Within predefined time, treat as scheduled
                    scheduled_downtime += duration_min
                    category_breakdown['Scheduled'] += duration_min
                else:
                    # Excess time is unscheduled/transition loss
                    scheduled_downtime += predefined_min
                    excess_time = duration_min - predefined_min
                    
                    if category == 'Unscheduled':
                        unscheduled_downtime += excess_time
                        category_breakdown['Unscheduled'] += excess_time
                    else:  # Transition Loss
                        transition_loss += excess_time
                        category_breakdown['Transition Loss'] += excess_time
                    
                    category_breakdown['Scheduled'] += predefined_min
            else:
                # No predefined time, all is excess
                if category == 'Unscheduled':
                    unscheduled_downtime += duration_min
                    category_breakdown['Unscheduled'] += duration_min
                else:  # Transition Loss
                    transition_loss += duration_min
                    category_breakdown['Transition Loss'] += duration_min
    
    # Calculate metrics
    operation_time = calendar_time - scheduled_downtime - idle_downtime
    availability_time = operation_time - unscheduled_downtime - transition_loss - minor_loss
    
    # Ensure no negative values
    availability_time = max(0, availability_time)
    operation_time = max(0, operation_time)
    
    # Calculate availability percentage
    availability_percentage = (availability_time / operation_time * 100) if operation_time > 0 else 0
    
    # Fixed performance and quality percentages
    performance_percentage = 98.0
    quality_percentage = 98.0
    
    # OEE calculation
    oee_percentage = availability_percentage * performance_percentage * quality_percentage / 10000
    
    progress_bar.progress(100)
    status_text.text('Complete!')
    
    # Clean up progress indicators
    time.sleep(0.5)
    progress_bar.empty()
    status_text.empty()
    
    metrics = {
        'Calendar Time (hrs)': calendar_time / 60,
        'Scheduled Downtime (hrs)': scheduled_downtime / 60,
        'Idle Downtime (hrs)': idle_downtime / 60,
        'Operation Time (hrs)': operation_time / 60,
        'Unscheduled Downtime (hrs)': unscheduled_downtime / 60,
        'Transition Loss (hrs)': transition_loss / 60,
        'Minor Loss (hrs)': minor_loss / 60,
        'Availability Time (hrs)': availability_time / 60,
        'Availability (%)': availability_percentage,
        'Performance (%)': performance_percentage,
        'Quality (%)': quality_percentage,
        'OEE (%)': oee_percentage,
        'Category Breakdown': category_breakdown,
        'Reason Breakdown': reason_breakdown
    }
    
    return metrics

def create_visualizations(metrics):
    """Create visualizations for the metrics"""
    
    # 1. OEE Components Gauge Chart
    fig_oee = go.Figure()
    
    fig_oee.add_trace(go.Indicator(
        mode = "gauge+number",
        value = metrics['OEE (%)'],
        domain = {'x': [0, 1], 'y': [0, 1]},
        title = {'text': "Overall Equipment Effectiveness (OEE)"},
        gauge = {
            'axis': {'range': [None, 100]},
            'bar': {'color': "darkblue"},
            'steps': [
                {'range': [0, 50], 'color': "lightgray"},
                {'range': [50, 80], 'color': "gray"},
                {'range': [80, 100], 'color': "lightgreen"}
            ],
            'threshold': {
                'line': {'color': "red", 'width': 4},
                'thickness': 0.75,
                'value': 85
            }
        }
    ))
    
    # 2. Category Breakdown Pie Chart
    category_data = metrics['Category Breakdown']
    non_zero_categories = {k: v for k, v in category_data.items() if v > 0}
    
    fig_category = px.pie(
        values=list(non_zero_categories.values()),
        names=list(non_zero_categories.keys()),
        title="Downtime Category Breakdown (Minutes)",
        color_discrete_sequence=px.colors.qualitative.Set3
    )
    
    # 3. Top Reasons Bar Chart
    reason_data = metrics['Reason Breakdown']
    top_reasons = dict(sorted(reason_data.items(), key=lambda x: x[1], reverse=True)[:10])
    
    fig_reasons = px.bar(
        x=list(top_reasons.values()),
        y=list(top_reasons.keys()),
        orientation='h',
        title="Top 10 Downtime Reasons (Minutes)",
        labels={'x': 'Duration (Minutes)', 'y': 'Reason'},
        color=list(top_reasons.values()),
        color_continuous_scale='Reds'
    )
    fig_reasons.update_layout(height=500)
    
    # 4. Availability Components Bar Chart
    components = ['Calendar Time', 'Operation Time', 'Availability Time']
    values = [
        metrics['Calendar Time (hrs)'],
        metrics['Operation Time (hrs)'],
        metrics['Availability Time (hrs)']
    ]
    
    fig_availability = px.bar(
        x=components,
        y=values,
        title="Time Components Comparison (Hours)",
        labels={'x': 'Component', 'y': 'Hours'},
        color=values,
        color_continuous_scale='Blues'
    )
    
    return fig_oee, fig_category, fig_reasons, fig_availability

# Main Streamlit App
def main():
    st.title("⚙ Trim Deck Machine OEE Dashboard")
    st.markdown("*Tata BlueScope Steel Company*")
    st.markdown("---")
    
    # Initialize session state for predefined times
    if 'predefined_times' not in st.session_state:
        st.session_state.predefined_times = DEFAULT_PREDEFINED_TIMES.copy()
    
    # Sidebar for file upload and settings
    with st.sidebar:
        st.header("📊 Dashboard Settings")
        
        # File upload
        uploaded_file = st.file_uploader(
            "Upload File",
            type=['xlsx', 'xls', 'csv'],
            help="Upload the downtime logs Excel or CSV file"
        )
        
        if uploaded_file is not None:
            try:
                # Read file based on type
                if uploaded_file.name.endswith('.csv'):
                    df = process_csv_file(uploaded_file.getvalue())
                else:
                    df = process_excel_file(uploaded_file.getvalue())
                
                # Show raw data info
                st.subheader("📋 Raw Data Info")
                st.write(f"Total rows: {len(df)}")
                st.write(f"Columns: {list(df.columns)}")
                
                # Show sample data
                with st.expander("View Sample Data"):
                    st.dataframe(df.head())
                
                # Validate data
                issues = validate_data(df)
                if issues:
                    st.error("⚠ Data validation issues found:")
                    for issue in issues:
                        st.write(f"• {issue}")
                    
                    # Show problematic data for debugging
                    st.subheader("Sample Problematic Data")
                    st.write("*First 5 Start Time values:*")
                    st.write(df['Start Time'].head().tolist())
                    st.write("*First 5 Stop Time values:*")
                    st.write(df['Stop Time'].head().tolist())
                    st.write("*First 5 Duration values:*")
                    st.write(df['Duration'].head().tolist())
                    
                    # Try to show what the parsing results look like
                    st.subheader("Parsing Test Results")
                    test_start = robust_datetime_parser(df['Start Time'].iloc[0])
                    test_stop = robust_datetime_parser(df['Stop Time'].iloc[0])
                    test_duration = parse_duration(df['Duration'].iloc[0])
                    
                    st.write(f"Start Time parse result: {test_start}")
                    st.write(f"Stop Time parse result: {test_stop}")
                    st.write(f"Duration parse result: {test_duration}")
                    
                    # Allow user to continue despite issues
                    if st.button("Continue with data processing despite issues"):
                        st.session_state.force_continue = True
                    
                    if not st.session_state.get('force_continue', False):
                        st.stop()
                
                # Process data
                with st.spinner("Processing data..."):
                    try:
                        df = split_cross_day_logs(df)
                        
                        if df.empty:
                            st.error("No valid data after processing. Please check your file format.")
                            st.stop()
                        
                    except Exception as e:
                        st.error(f"Error processing data: {str(e)}")
                        st.stop()
                
                # Date selection
                st.subheader("📅 Date Selection")
                available_dates = sorted(df['Date'].unique())
                
                if len(available_dates) == 0:
                    st.error("No valid dates found in the data.")
                    st.stop()
                
                selected_date = st.selectbox(
                    "Select Date",
                    available_dates,
                    index=len(available_dates)-1 if available_dates else 0
                )
                
                # Show data summary
                st.subheader("📊 Data Summary")
                st.write(f"Total records: {len(df)}")
                st.write(f"Date range: {min(available_dates)} to {max(available_dates)}")
                st.write(f"Records for selected date: {len(df[df['Date'] == selected_date])}")
                
                # Predefined times adjustment
                st.subheader("⏱ Predefined Times (Minutes)")
                st.markdown("Adjust predefined times for specific reasons")
                
                for reason, default_time in DEFAULT_PREDEFINED_TIMES.items():
                    st.session_state.predefined_times[reason] = st.slider(
                        reason.replace(' - ', ' - '),
                        min_value=0,
                        max_value=180,
                        value=st.session_state.predefined_times.get(reason, default_time),
                        step=5,
                        key=f"slider_{reason}"
                    )
                
                # Reset button
                if st.button("Reset to Default Times"):
                    st.session_state.predefined_times = DEFAULT_PREDEFINED_TIMES.copy()
                    st.rerun()
                
            except Exception as e:
                st.error(f"Error reading file: {str(e)}")
                st.write("*Debug information:*")
                st.write(f"File name: {uploaded_file.name}")
                st.write(f"File size: {uploaded_file.size} bytes")
                st.write(f"File type: {uploaded_file.type}")
                
                # Show first few bytes for debugging
                file_content = uploaded_file.getvalue()
                st.write(f"First 200 characters: {str(file_content[:200])}")
                st.stop()
        else:
            st.info("Please upload an Excel or CSV file to begin analysis")
            st.stop()
    
    # Main dashboard
    if uploaded_file is not None:
        # Calculate metrics
        metrics = calculate_oee_metrics(df, selected_date, st.session_state.predefined_times)
        
        if metrics is None:
            st.warning(f"No data available for {selected_date}")
            st.stop()
        
        # Display key metrics
        st.subheader(f"📈 OEE Metrics for {selected_date}")
        
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.metric(
                "Availability",
                f"{metrics['Availability (%)']:.1f}%",
                help="Availability = (Availability Time / Operation Time) × 100"
            )
        
        with col2:
            st.metric(
                "Performance",
                f"{metrics['Performance (%)']:.1f}%",
                help="Fixed performance percentage"
            )
        
        with col3:
            st.metric(
                "Quality",
                f"{metrics['Quality (%)']:.1f}%",
                help="Fixed quality percentage"
            )
        
        with col4:
            st.metric(
                "OEE",
                f"{metrics['OEE (%)']:.1f}%",
                help="OEE = Availability × Performance × Quality"
            )
        
        # Detailed metrics table
        st.subheader("📋 Detailed Metrics")
        
        metrics_df = pd.DataFrame([
            {"Metric": "Calendar Time", "Value": f"{metrics['Calendar Time (hrs)']:.2f} hrs"},
            {"Metric": "Scheduled Downtime", "Value": f"{metrics['Scheduled Downtime (hrs)']:.2f} hrs"},
            {"Metric": "Idle Downtime", "Value": f"{metrics['Idle Downtime (hrs)']:.2f} hrs"},
            {"Metric": "Operation Time", "Value": f"{metrics['Operation Time (hrs)']:.2f} hrs"},
            {"Metric": "Unscheduled Downtime", "Value": f"{metrics['Unscheduled Downtime (hrs)']:.2f} hrs"},
            {"Metric": "Transition Loss", "Value": f"{metrics['Transition Loss (hrs)']:.2f} hrs"},
            {"Metric": "Minor Loss", "Value": f"{metrics['Minor Loss (hrs)']:.2f} hrs"},
            {"Metric": "Availability Time", "Value": f"{metrics['Availability Time (hrs)']:.2f} hrs"},
        ])
        
        st.dataframe(metrics_df, use_container_width=True, hide_index=True)
        
        # Visualizations
        st.subheader("📊 Visualizations")
        
        fig_oee, fig_category, fig_reasons, fig_availability = create_visualizations(metrics)
        
        # Layout for charts
        col1, col2 = st.columns(2)
        
        with col1:
            st.plotly_chart(fig_oee, use_container_width=True)
            st.plotly_chart(fig_category, use_container_width=True)
        
        with col2:
            st.plotly_chart(fig_availability, use_container_width=True)
            st.plotly_chart(fig_reasons, use_container_width=True)
        
        # Export functionality
        st.subheader("📤 Export Data")
        
        # Create export data
        export_data = {
            'Date': [selected_date],
            'Availability_Percent': [metrics['Availability (%)']],
            'Performance_Percent': [metrics['Performance (%)']],
            'Quality_Percent': [metrics['Quality (%)']],
            'OEE_Percent': [metrics['OEE (%)']],
            'Calendar_Time_Hrs': [metrics['Calendar Time (hrs)']],
            'Scheduled_Downtime_Hrs': [metrics['Scheduled Downtime (hrs)']],
            'Idle_Downtime_Hrs': [metrics['Idle Downtime (hrs)']],
            'Operation_Time_Hrs': [metrics['Operation Time (hrs)']],
            'Unscheduled_Downtime_Hrs': [metrics['Unscheduled Downtime (hrs)']],
            'Transition_Loss_Hrs': [metrics['Transition Loss (hrs)']],
            'Minor_Loss_Hrs': [metrics['Minor Loss (hrs)']],
            'Availability_Time_Hrs': [metrics['Availability Time (hrs)']]
        }
        
        export_df = pd.DataFrame(export_data)
        
        # Convert to Excel
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            export_df.to_excel(writer, sheet_name='OEE_Metrics', index=False)
            
            # Add reason breakdown sheet
            reason_df = pd.DataFrame(list(metrics['Reason Breakdown'].items()), 
                                   columns=['Reason', 'Duration_Minutes'])
            reason_df.to_excel(writer, sheet_name='Reason_Breakdown', index=False)
        
        output.seek(0)
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.download_button(
                label="📥 Download OEE Report (Excel)",
                data=output.getvalue(),
                file_name=f"OEE_Report_{selected_date}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        
        with col2:
            # CSV export option
            csv_data = export_df.to_csv(index=False)
            st.download_button(
                label="📥 Download OEE Report (CSV)",
                data=csv_data,
                file_name=f"OEE_Report_{selected_date}.csv",
                mime="text/csv"
            )

if __name__ == "__main__":
    main()