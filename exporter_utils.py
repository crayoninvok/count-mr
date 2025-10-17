import pandas as pd
from datetime import datetime
from io import BytesIO
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.pdfgen import canvas


def format_currency(value):
    """Format number as Indonesian Rupiah"""
    return f"Rp {value:,.0f}".replace(",", ".")


def export_to_excel(category_counts, df_with_categories, include_summary=True, include_breakdown=True):
    """
    Export data to Excel with multiple sheets including dashboard
    
    Args:
        category_counts: DataFrame with categorized counts
        df_with_categories: DataFrame with full data including categories
        include_summary: Whether to include summary sheet
        include_breakdown: Whether to include breakdown by category sheets
    
    Returns:
        BytesIO object containing the Excel file
    """
    from openpyxl.chart import PieChart, BarChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    
    output = BytesIO()
    
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        
        # Sheet 1: Dashboard with Summary and Charts
        if include_summary:
            workbook = writer.book
            dashboard = workbook.create_sheet('Dashboard', 0)
            
            # Title
            dashboard['A1'] = 'MR COST CATEGORIZATION DASHBOARD'
            dashboard['A1'].font = Font(size=18, bold=True, color='1F4E78')
            dashboard['A1'].alignment = Alignment(horizontal='center', vertical='center')
            dashboard.merge_cells('A1:F1')
            dashboard.row_dimensions[1].height = 30
            
            # Date
            dashboard['A2'] = f'Generated on: {datetime.now().strftime("%B %d, %Y at %H:%M:%S")}'
            dashboard['A2'].font = Font(size=10, italic=True)
            dashboard.merge_cells('A2:F2')
            
            # Summary Statistics Section
            dashboard['A4'] = 'SUMMARY STATISTICS'
            dashboard['A4'].font = Font(size=14, bold=True, color='1F4E78')
            dashboard.merge_cells('A4:B4')
            
            # Calculate statistics
            total_mr = len(df_with_categories)
            total_cost = df_with_categories['mr_tot_est_cost'].sum()
            avg_cost = df_with_categories['mr_tot_est_cost'].mean()
            min_cost = df_with_categories['mr_tot_est_cost'].min()
            max_cost = df_with_categories['mr_tot_est_cost'].max()
            
            # Statistics table with styling
            stats_data = [
                ['Metric', 'Value'],
                ['Total Unique MR Numbers', total_mr],
                ['Total Cost (Rp)', total_cost],
                ['Average Cost (Rp)', avg_cost],
                ['Minimum Cost (Rp)', min_cost],
                ['Maximum Cost (Rp)', max_cost]
            ]
            
            start_row = 5
            for row_idx, row_data in enumerate(stats_data, start=start_row):
                for col_idx, value in enumerate(row_data, start=1):
                    cell = dashboard.cell(row=row_idx, column=col_idx, value=value)
                    
                    # Header styling
                    if row_idx == start_row:
                        cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
                        cell.font = Font(bold=True, color='FFFFFF', size=11)
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    else:
                        # Data styling
                        if col_idx == 1:
                            cell.font = Font(bold=True, size=10)
                            cell.fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
                        else:
                            cell.alignment = Alignment(horizontal='right')
                            # Format numbers
                            if isinstance(value, (int, float)):
                                cell.number_format = '#,##0'
                    
                    # Add borders
                    thin_border = Border(
                        left=Side(style='thin'),
                        right=Side(style='thin'),
                        top=Side(style='thin'),
                        bottom=Side(style='thin')
                    )
                    cell.border = thin_border
            
            # Adjust column widths
            dashboard.column_dimensions['A'].width = 25
            dashboard.column_dimensions['B'].width = 20
            
            # Category Distribution Table
            dashboard['A12'] = 'COST CATEGORY DISTRIBUTION'
            dashboard['A12'].font = Font(size=14, bold=True, color='1F4E78')
            dashboard.merge_cells('A12:D12')
            
            # Write category data
            cat_start_row = 13
            cat_headers = ['Cost Range', 'Count', 'Percentage', 'Total Cost (Rp)']
            
            for col_idx, header in enumerate(cat_headers, start=1):
                cell = dashboard.cell(row=cat_start_row, column=col_idx, value=header)
                cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
                cell.font = Font(bold=True, color='FFFFFF', size=11)
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Add category data
            for idx, row in category_counts.iterrows():
                row_num = cat_start_row + idx + 1
                
                # Get total cost for this category
                category_total = df_with_categories[
                    df_with_categories['category'] == row['MR Cost']
                ]['mr_tot_est_cost'].sum()
                
                data = [
                    row['MR Cost'],
                    row['Count'],
                    row['Percentage'],
                    category_total
                ]
                
                for col_idx, value in enumerate(data, start=1):
                    cell = dashboard.cell(row=row_num, column=col_idx, value=value)
                    
                    if col_idx == 1:
                        cell.font = Font(size=10)
                    else:
                        cell.alignment = Alignment(horizontal='right')
                        if col_idx == 4:  # Total cost column
                            cell.number_format = '#,##0'
                    
                    # Alternating row colors
                    if idx % 2 == 0:
                        cell.fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
                    
                    # Add borders
                    thin_border = Border(
                        left=Side(style='thin'),
                        right=Side(style='thin'),
                        top=Side(style='thin'),
                        bottom=Side(style='thin')
                    )
                    cell.border = thin_border
            
            # Adjust column widths
            dashboard.column_dimensions['C'].width = 12
            dashboard.column_dimensions['D'].width = 18
            
            # Add Pie Chart
            pie_chart = PieChart()
            pie_chart.title = "Cost Distribution by Category"
            pie_chart.style = 10
            pie_chart.height = 10
            pie_chart.width = 15
            
            # Data for pie chart
            data = Reference(dashboard, min_col=2, min_row=cat_start_row, 
                           max_row=cat_start_row + len(category_counts))
            labels = Reference(dashboard, min_col=1, min_row=cat_start_row + 1, 
                             max_row=cat_start_row + len(category_counts))
            
            pie_chart.add_data(data, titles_from_data=True)
            pie_chart.set_categories(labels)
            
            # Data labels
            pie_chart.dataLabels = DataLabelList()
            pie_chart.dataLabels.showPercent = True
            pie_chart.dataLabels.showCatName = False
            
            dashboard.add_chart(pie_chart, "F4")
            
            # Add Bar Chart
            bar_chart = BarChart()
            bar_chart.type = "col"
            bar_chart.title = "MR Count by Cost Category"
            bar_chart.style = 11
            bar_chart.height = 10
            bar_chart.width = 15
            bar_chart.y_axis.title = 'Count'
            bar_chart.x_axis.title = 'Cost Category'
            
            data = Reference(dashboard, min_col=2, min_row=cat_start_row, 
                           max_row=cat_start_row + len(category_counts))
            cats = Reference(dashboard, min_col=1, min_row=cat_start_row + 1, 
                           max_row=cat_start_row + len(category_counts))
            
            bar_chart.add_data(data, titles_from_data=True)
            bar_chart.set_categories(cats)
            bar_chart.dataLabels = DataLabelList()
            bar_chart.dataLabels.showVal = True
            
            dashboard.add_chart(bar_chart, "F20")
        
        # Sheet 2: All MR with Categories
        df_export = df_with_categories[['mr_number', 'mr_tot_est_cost', 'category']].copy()
        df_export.columns = ['MR Number', 'Estimated Cost', 'Category']
        df_export = df_export.sort_values('Estimated Cost', ascending=False)
        df_export.to_excel(writer, sheet_name='All MR Data', index=False)
        
        # Style All MR Data sheet
        worksheet = writer.sheets['All MR Data']
        
        # Header styling
        for cell in worksheet[1]:
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.font = Font(bold=True, color='FFFFFF')
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Auto-adjust column widths
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column_letter].width = adjusted_width
        
        # Sheets 3+: Breakdown by Category
        if include_breakdown:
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
            
            for category in categories:
                category_data = df_with_categories[df_with_categories['category'] == category].copy()
                
                if len(category_data) > 0:
                    category_data = category_data.sort_values('mr_tot_est_cost', ascending=False)
                    
                    # Prepare export data
                    export_cat = category_data[['mr_number', 'mr_tot_est_cost']].copy()
                    export_cat.columns = ['MR Number', 'Estimated Cost']
                    
                    # Create safe sheet name (Excel has 31 char limit)
                    sheet_name = category.replace(' - ', '-')[:31]
                    
                    export_cat.to_excel(writer, sheet_name=sheet_name, index=False)
                    
                    # Style category sheets
                    worksheet = writer.sheets[sheet_name]
                    
                    # Header styling
                    for cell in worksheet[1]:
                        cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
                        cell.font = Font(bold=True, color='FFFFFF')
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    
                    # Auto-adjust column widths
                    for column in worksheet.columns:
                        max_length = 0
                        column_letter = column[0].column_letter
                        for cell in column:
                            try:
                                if len(str(cell.value)) > max_length:
                                    max_length = len(cell.value)
                            except:
                                pass
                        adjusted_width = min(max_length + 2, 50)
                        worksheet.column_dimensions[column_letter].width = adjusted_width
    
    output.seek(0)
    return output


def export_to_pdf(category_counts, df_with_categories, include_summary=True, include_breakdown=True):
    """
    Export data to PDF with formatted tables and charts
    
    Args:
        category_counts: DataFrame with categorized counts
        df_with_categories: DataFrame with full data including categories
        include_summary: Whether to include summary page
        include_breakdown: Whether to include breakdown by category
    
    Returns:
        BytesIO object containing the PDF file
    """
    import matplotlib
    matplotlib.use('Agg')  # Use non-interactive backend
    import matplotlib.pyplot as plt
    from reportlab.platypus import Image
    from io import BytesIO as ImageBuffer
    
    output = BytesIO()
    doc = SimpleDocTemplate(output, pagesize=A4, topMargin=0.75*inch, bottomMargin=0.75*inch)
    
    # Container for elements
    elements = []
    
    # Styles
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=24,
        textColor=colors.HexColor('#1f77b4'),
        spaceAfter=30,
        alignment=TA_CENTER,
        fontName='Helvetica-Bold'
    )
    
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=16,
        textColor=colors.HexColor('#1f77b4'),
        spaceAfter=12,
        spaceBefore=12,
        fontName='Helvetica-Bold'
    )
    
    subheading_style = ParagraphStyle(
        'CustomSubHeading',
        parent=styles['Heading3'],
        fontSize=12,
        spaceAfter=8,
        fontName='Helvetica-Bold'
    )
    
    # Title Page
    title = Paragraph("MR Cost Categorization Report", title_style)
    elements.append(title)
    
    # Date
    date_text = f"Generated on: {datetime.now().strftime('%B %d, %Y at %H:%M:%S')}"
    date_para = Paragraph(date_text, styles['Normal'])
    elements.append(date_para)
    elements.append(Spacer(1, 0.3*inch))
    
    # Summary Statistics
    if include_summary:
        summary_heading = Paragraph("Summary Statistics", heading_style)
        elements.append(summary_heading)
        
        # Calculate overall statistics
        total_mr = len(df_with_categories)
        total_cost = df_with_categories['mr_tot_est_cost'].sum()
        avg_cost = df_with_categories['mr_tot_est_cost'].mean()
        
        stats_data = [
            ['Metric', 'Value'],
            ['Total Unique MR Numbers', f"{total_mr:,}"],
            ['Total Cost', format_currency(total_cost)],
            ['Average Cost', format_currency(avg_cost)]
        ]
        
        stats_table = Table(stats_data, colWidths=[3*inch, 3*inch])
        stats_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f77b4')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 12),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 1), (-1, -1), 10),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
        ]))
        
        elements.append(stats_table)
        elements.append(Spacer(1, 0.3*inch))
        
        # Category Distribution Table
        category_heading = Paragraph("Cost Category Distribution", heading_style)
        elements.append(category_heading)
        
        # Prepare category data
        cat_data = [['Cost Range', 'Count', 'Percentage']]
        for _, row in category_counts.iterrows():
            cat_data.append([
                str(row['MR Cost']),
                str(row['Count']),
                str(row['Percentage'])
            ])
        
        cat_table = Table(cat_data, colWidths=[2.5*inch, 1.5*inch, 1.5*inch])
        cat_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f77b4')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 11),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 1), (-1, -1), 9),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
        ]))
        
        elements.append(cat_table)
        elements.append(Spacer(1, 0.3*inch))
        
        # Add Charts
        charts_heading = Paragraph("Visual Distribution", heading_style)
        elements.append(charts_heading)
        elements.append(Spacer(1, 0.2*inch))
        
        # Create Pie Chart
        fig1, ax1 = plt.subplots(figsize=(6, 6))
        pie_data = category_counts.set_index('MR Cost')['Count']
        colors_list = plt.cm.Blues(range(50, 250, 200 // len(pie_data)))
        
        wedges, texts, autotexts = ax1.pie(
            pie_data, 
            labels=pie_data.index, 
            autopct='%1.1f%%',
            startangle=90, 
            colors=colors_list,
            textprops={'fontsize': 8}
        )
        
        # Make percentage text bold
        for autotext in autotexts:
            autotext.set_color('white')
            autotext.set_fontweight('bold')
            autotext.set_fontsize(9)
        
        ax1.set_title('Cost Distribution by Category', fontsize=12, fontweight='bold', pad=20)
        plt.tight_layout()
        
        # Save pie chart to buffer
        img_buffer1 = ImageBuffer()
        plt.savefig(img_buffer1, format='png', dpi=150, bbox_inches='tight')
        img_buffer1.seek(0)
        plt.close()
        
        # Add pie chart to PDF
        img1 = Image(img_buffer1, width=4*inch, height=4*inch)
        elements.append(img1)
        elements.append(Spacer(1, 0.3*inch))
        
        # Create Bar Chart
        fig2, ax2 = plt.subplots(figsize=(8, 5))
        
        bars = ax2.bar(
            category_counts['MR Cost'], 
            category_counts['Count'],
            color='#1f77b4',
            alpha=0.8,
            edgecolor='black'
        )
        
        # Add value labels on bars
        for bar in bars:
            height = bar.get_height()
            ax2.text(
                bar.get_x() + bar.get_width()/2., 
                height,
                f'{int(height)}',
                ha='center', 
                va='bottom', 
                fontsize=9, 
                fontweight='bold'
            )
        
        ax2.set_xlabel('Cost Categories', fontsize=11, fontweight='bold')
        ax2.set_ylabel('Count', fontsize=11, fontweight='bold')
        ax2.set_title('MR Count by Cost Category', fontsize=12, fontweight='bold', pad=15)
        ax2.grid(axis='y', alpha=0.3, linestyle='--')
        plt.xticks(rotation=45, ha='right', fontsize=8)
        plt.tight_layout()
        
        # Save bar chart to buffer
        img_buffer2 = ImageBuffer()
        plt.savefig(img_buffer2, format='png', dpi=150, bbox_inches='tight')
        img_buffer2.seek(0)
        plt.close()
        
        # Add bar chart to PDF
        img2 = Image(img_buffer2, width=5.5*inch, height=3.5*inch)
        elements.append(img2)
        
        elements.append(PageBreak())
    
    # Breakdown by Category
    if include_breakdown:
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
        
        for category in categories:
            category_data = df_with_categories[df_with_categories['category'] == category].copy()
            
            if len(category_data) > 0:
                # Category heading
                cat_title = Paragraph(f"Category: {category}", heading_style)
                elements.append(cat_title)
                
                # Category statistics
                cat_count = len(category_data)
                cat_total = category_data['mr_tot_est_cost'].sum()
                cat_avg = category_data['mr_tot_est_cost'].mean()
                
                cat_stats = Paragraph(
                    f"Count: {cat_count} | Total: {format_currency(cat_total)} | Average: {format_currency(cat_avg)}",
                    styles['Normal']
                )
                elements.append(cat_stats)
                elements.append(Spacer(1, 0.2*inch))
                
                # Sort by cost descending
                category_data = category_data.sort_values('mr_tot_est_cost', ascending=False)
                
                # Create table data (limit to first 50 entries per category for PDF)
                table_data = [['No.', 'MR Number', 'Estimated Cost']]
                
                display_limit = min(50, len(category_data))
                for idx, (_, row) in enumerate(category_data.head(display_limit).iterrows(), 1):
                    table_data.append([
                        str(idx),
                        str(row['mr_number']),
                        format_currency(row['mr_tot_est_cost'])
                    ])
                
                if len(category_data) > display_limit:
                    table_data.append([
                        '...',
                        f'+ {len(category_data) - display_limit} more entries',
                        '...'
                    ])
                
                # Create table
                detail_table = Table(table_data, colWidths=[0.5*inch, 2*inch, 2.5*inch])
                detail_table.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f77b4')),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                    ('ALIGN', (0, 0), (0, -1), 'CENTER'),
                    ('ALIGN', (1, 0), (1, -1), 'LEFT'),
                    ('ALIGN', (2, 0), (2, -1), 'RIGHT'),
                    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                    ('FONTSIZE', (0, 0), (-1, 0), 10),
                    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                    ('GRID', (0, 0), (-1, -1), 1, colors.black),
                    ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
                    ('FONTSIZE', (0, 1), (-1, -1), 8),
                    ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
                ]))
                
                elements.append(detail_table)
                elements.append(PageBreak())
    
    # Build PDF
    doc.build(elements)
    output.seek(0)
    return output


def get_filename(file_type='csv'):
    """
    Generate filename with timestamp
    
    Args:
        file_type: File extension (csv, xlsx, pdf)
    
    Returns:
        String filename with timestamp
    """
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"mr_cost_report_{timestamp}.{file_type}"