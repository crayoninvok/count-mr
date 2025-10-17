import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
from count import process_data
from exporter_utils import export_to_excel, export_to_pdf, get_filename
from datetime import datetime

# Page configuration
st.set_page_config(
    page_title="MR Cost Categorization",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for better styling
st.markdown("""
    <style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        text-align: center;
        margin-bottom: 2rem;
    }
    .metric-card {
        background-color: #f0f2f6;
        padding: 1rem;
        border-radius: 0.5rem;
        border-left: 4px solid #1f77b4;
    }
    </style>
""", unsafe_allow_html=True)

def format_currency(value):
    """Format number as Indonesian Rupiah"""
    return f"Rp {value:,.0f}".replace(",", ".")

def main():
    # Header
    st.markdown('<p class="main-header">💰 MR Cost Categorization App</p>', unsafe_allow_html=True)
    
    # Sidebar
    with st.sidebar:
        st.header("📋 Instructions")
        st.markdown("""
        1. Upload your Excel or CSV file
        2. Ensure it contains these columns:
           - `mr_number`
           - `mr_tot_est_cost`
        3. View the categorized results
        4. Download the processed data
        """)
        
        st.divider()
        
        st.header("ℹ️ About")
        st.info("""
        This app categorizes MR (Material Request) costs into predefined ranges 
        and provides visual analysis through charts and statistics.
        """)
        
        # Chart customization
        st.divider()
        st.header("🎨 Chart Options")
        chart_color = st.color_picker("Pick a chart color", "#1f77b4")
        show_percentages = st.checkbox("Show percentages on charts", value=True)

    # Main content
    uploaded_file = st.file_uploader(
        "📁 Upload your Excel or CSV file", 
        type=["csv", "xlsx"],
        help="File must contain 'mr_number' and 'mr_tot_est_cost' columns"
    )

    if uploaded_file is not None:
        with st.spinner("🔄 Processing file... Please wait."):
            try:
                # Read the uploaded file
                if uploaded_file.name.endswith('.csv'):
                    df = pd.read_csv(uploaded_file)
                else:
                    df = pd.read_excel(uploaded_file)

                # Validate columns
                required_cols = ['mr_number', 'mr_tot_est_cost']
                missing_cols = [col for col in required_cols if col not in df.columns]
                
                if missing_cols:
                    st.error(f"❌ Missing required columns: {', '.join(missing_cols)}")
                    st.info("Available columns: " + ", ".join(df.columns.tolist()))
                    return

                # Data validation
                df['mr_tot_est_cost'] = pd.to_numeric(df['mr_tot_est_cost'], errors='coerce')
                
                # Check for invalid data
                invalid_count = df['mr_tot_est_cost'].isna().sum()
                if invalid_count > 0:
                    st.warning(f"⚠️ Found {invalid_count} rows with invalid cost values. These will be excluded.")
                    df = df.dropna(subset=['mr_tot_est_cost'])
                
                # Remove negative values
                negative_count = (df['mr_tot_est_cost'] < 0).sum()
                if negative_count > 0:
                    st.warning(f"⚠️ Found {negative_count} rows with negative costs. These will be excluded.")
                    df = df[df['mr_tot_est_cost'] >= 0]

                if len(df) == 0:
                    st.error("❌ No valid data to process after cleaning.")
                    return

                # Success message
                st.success(f"✅ File uploaded successfully! Processing {len(df)} rows...")

                # Display summary statistics
                col1, col2, col3 = st.columns(3)
                
                with col1:
                    unique_mr = df['mr_number'].nunique()
                    st.metric("Unique MR Numbers", f"{unique_mr:,}")
                
                with col2:
                    total_cost = df['mr_tot_est_cost'].sum()
                    st.metric("Total Cost", format_currency(total_cost))
                
                with col3:
                    avg_cost = df['mr_tot_est_cost'].mean()
                    st.metric("Average Cost", format_currency(avg_cost))

                # Expandable data preview
                with st.expander("👀 View Raw Data Preview"):
                    st.dataframe(df.head(20), use_container_width=True)
                    
                    # Additional statistics
                    st.subheader("📊 Data Statistics")
                    stats_col1, stats_col2 = st.columns(2)
                    
                    with stats_col1:
                        st.write("**Cost Statistics:**")
                        st.write(df['mr_tot_est_cost'].describe())
                    
                    with stats_col2:
                        st.write("**Top 5 Highest Costs:**")
                        top_costs = df.nlargest(5, 'mr_tot_est_cost')[['mr_number', 'mr_tot_est_cost']]
                        top_costs['mr_tot_est_cost'] = top_costs['mr_tot_est_cost'].apply(format_currency)
                        st.dataframe(top_costs, hide_index=True)

                # Process the data
                category_counts = process_data(df)

                # Display categorized results
                st.divider()
                st.subheader("📋 Categorized MR Costs")
                
                # Add percentage column
                category_counts['Percentage'] = (category_counts['Count'] / category_counts['Count'].sum() * 100).round(2)
                category_counts['Percentage'] = category_counts['Percentage'].astype(str) + '%'
                
                st.dataframe(category_counts, use_container_width=True, hide_index=True)

                # MR Breakdown by Range
                st.divider()
                st.subheader("🔍 MR Breakdown by Cost Range")
                
                # Create detailed breakdown with MR numbers per category
                df_with_categories = df.groupby('mr_number', as_index=False)['mr_tot_est_cost'].sum()
                df_with_categories['category'] = df_with_categories.apply(
                    lambda row: categorize_cost(row['mr_tot_est_cost']), axis=1
                )
                
                # Create tabs for each category
                categories = [
                    '0 - 1',
                    '2 - 100.000',
                    '100.001 - 500.000',
                    '500.001 - 1.000.000',
                    '1.000.001 - 5.000.000',
                    '5.000.001 - 10.000.000',
                    '10.000.001 - 50.000.000',
                    'Diatas 50.000.001'
                ]
                
                # Filter categories that have data
                available_categories = [cat for cat in categories if cat in df_with_categories['category'].values]
                
                tabs = st.tabs(available_categories)
                
                for i, category in enumerate(available_categories):
                    with tabs[i]:
                        # Filter data for this category
                        category_data = df_with_categories[df_with_categories['category'] == category].copy()
                        category_data = category_data.sort_values('mr_tot_est_cost', ascending=False)
                        
                        # Display statistics for this category
                        cat_col1, cat_col2, cat_col3 = st.columns(3)
                        
                        with cat_col1:
                            st.metric("MR Count", f"{len(category_data):,}")
                        
                        with cat_col2:
                            cat_total = category_data['mr_tot_est_cost'].sum()
                            st.metric("Total Cost", format_currency(cat_total))
                        
                        with cat_col3:
                            cat_avg = category_data['mr_tot_est_cost'].mean()
                            st.metric("Average Cost", format_currency(cat_avg))
                        
                        st.write("")  # Spacing
                        
                        # Format the cost column for display
                        display_data = category_data.copy()
                        display_data['mr_tot_est_cost_formatted'] = display_data['mr_tot_est_cost'].apply(format_currency)
                        display_data = display_data[['mr_number', 'mr_tot_est_cost_formatted']]
                        display_data.columns = ['MR Number', 'Estimated Cost']
                        
                        # Display the data table
                        st.dataframe(
                            display_data,
                            use_container_width=True,
                            hide_index=True,
                            height=400
                        )
                        
                        # Download button for this category
                        category_csv = category_data[['mr_number', 'mr_tot_est_cost', 'category']].to_csv(index=False)
                        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                        st.download_button(
                            label=f"📥 Download {category} Data",
                            data=category_csv,
                            file_name=f"mr_breakdown_{category.replace(' ', '_')}_{timestamp}.csv",
                            mime="text/csv",
                            key=f"download_{category}"
                        )

                # Visualizations
                st.divider()
                st.subheader("📊 Visual Analysis")
                
                viz_col1, viz_col2 = st.columns(2)
                
                # Pie chart
                with viz_col1:
                    st.write("**Cost Distribution (Pie Chart)**")
                    fig1, ax1 = plt.subplots(figsize=(8, 8))
                    
                    pie_data = category_counts.set_index('MR Cost')['Count']
                    colors = plt.cm.Blues(range(50, 250, 200 // len(pie_data)))
                    
                    if show_percentages:
                        ax1.pie(pie_data, labels=pie_data.index, autopct='%1.1f%%', 
                               startangle=90, colors=colors)
                    else:
                        ax1.pie(pie_data, labels=pie_data.index, startangle=90, colors=colors)
                    
                    ax1.axis('equal')
                    plt.tight_layout()
                    st.pyplot(fig1)
                    plt.close()

                # Bar chart
                with viz_col2:
                    st.write("**Cost Distribution (Bar Chart)**")
                    fig2, ax2 = plt.subplots(figsize=(10, 6))
                    
                    bars = ax2.bar(category_counts['MR Cost'], category_counts['Count'], 
                                   color=chart_color, alpha=0.8, edgecolor='black')
                    
                    # Add value labels on bars
                    for bar in bars:
                        height = bar.get_height()
                        ax2.text(bar.get_x() + bar.get_width()/2., height,
                                f'{int(height)}',
                                ha='center', va='bottom', fontsize=9, fontweight='bold')
                    
                    ax2.set_xlabel('MR Cost Categories', fontsize=12, fontweight='bold')
                    ax2.set_ylabel('Count', fontsize=12, fontweight='bold')
                    ax2.set_title('MR Cost Distribution by Category', fontsize=14, fontweight='bold')
                    plt.xticks(rotation=45, ha='right')
                    ax2.grid(axis='y', alpha=0.3)
                    plt.tight_layout()
                    st.pyplot(fig2)
                    plt.close()

                # Horizontal bar chart (full width)
                st.write("**Detailed Distribution (Horizontal Bar Chart)**")
                fig3, ax3 = plt.subplots(figsize=(12, 6))
                
                bars = ax3.barh(category_counts['MR Cost'], category_counts['Count'], 
                               color=chart_color, alpha=0.8, edgecolor='black')
                
                # Add value labels
                for i, bar in enumerate(bars):
                    width = bar.get_width()
                    percentage = category_counts.iloc[i]['Percentage']
                    ax3.text(width, bar.get_y() + bar.get_height()/2.,
                            f' {int(width)} ({percentage})',
                            ha='left', va='center', fontsize=10, fontweight='bold')
                
                ax3.set_xlabel('Count', fontsize=12, fontweight='bold')
                ax3.set_ylabel('MR Cost Categories', fontsize=12, fontweight='bold')
                ax3.set_title('Detailed MR Cost Distribution', fontsize=14, fontweight='bold')
                ax3.grid(axis='x', alpha=0.3)
                plt.tight_layout()
                st.pyplot(fig3)
                plt.close()

                # Download section
                st.divider()
                st.subheader("💾 Download Results")
                
                st.write("**Choose your preferred export format:**")
                
                download_col1, download_col2, download_col3 = st.columns(3)
                
                with download_col1:
                    # Download as CSV (categorized summary)
                    result_csv = category_counts.to_csv(index=False)
                    st.download_button(
                        label="📥 Download Summary (CSV)",
                        data=result_csv,
                        file_name=get_filename('csv'),
                        mime="text/csv",
                        use_container_width=True,
                        help="Download summary statistics in CSV format"
                    )
                
                with download_col2:
                    # Download as Excel (comprehensive report)
                    with st.spinner("Generating Excel file..."):
                        excel_file = export_to_excel(category_counts, df_with_categories)
                    
                    st.download_button(
                        label="📊 Download Full Report (Excel)",
                        data=excel_file,
                        file_name=get_filename('xlsx'),
                        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                        use_container_width=True,
                        help="Download complete report with multiple sheets in Excel format"
                    )
                
                with download_col3:
                    # Download as PDF (formatted report)
                    with st.spinner("Generating PDF file..."):
                        pdf_file = export_to_pdf(category_counts, df_with_categories)
                    
                    st.download_button(
                        label="📄 Download Report (PDF)",
                        data=pdf_file,
                        file_name=get_filename('pdf'),
                        mime='application/pdf',
                        use_container_width=True,
                        help="Download professionally formatted PDF report"
                    )
                
                st.info("💡 **Tip:** Excel format includes all data in separate sheets. PDF format is best for sharing and printing.")

            except ValueError as ve:
                st.error(f"❌ Validation Error: {ve}")
            except Exception as e:
                st.error(f"❌ An error occurred: {e}")
                st.exception(e)
    else:
        # Landing page when no file is uploaded
        st.info("👆 Please upload a file to get started")
        
        # Sample data format
        with st.expander("📄 View Sample Data Format"):
            sample_data = pd.DataFrame({
                'mr_number': ['MR001', 'MR002', 'MR003', 'MR001'],
                'mr_tot_est_cost': [50000, 250000, 1500000, 30000]
            })
            st.dataframe(sample_data, hide_index=True)
            st.caption("Note: Duplicate mr_number entries will be summed automatically")

def categorize_cost(cost):
    """Helper function to categorize individual cost"""
    if 0 <= cost <= 1:
        return '0 - 1'
    elif 2 <= cost <= 100000:
        return '2 - 100.000'
    elif 100001 <= cost <= 500000:
        return '100.001 - 500.000'
    elif 500001 <= cost <= 1000000:
        return '500.001 - 1.000.000'
    elif 1000001 <= cost <= 5000000:
        return '1.000.001 - 5.000.000'
    elif 5000001 <= cost <= 10000000:
        return '5.000.001 - 10.000.000'
    elif 10000001 <= cost <= 50000000:
        return '10.000.001 - 50.000.000'
    else:
        return 'Diatas 50.000.001'

if __name__ == "__main__":
    main()