# """
# Excel export utilities for Crop Disease Detection System
# """
# from datetime import datetime
# from io import BytesIO
# from openpyxl import Workbook
# from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# def export_users_to_excel(users):
#     """
#     Export users list to Excel workbook.
#     Returns: BytesIO object containing Excel file
#     """
#     wb = Workbook()
#     ws = wb.active
#     ws.title = "Users"
    
#     # Set column widths
#     ws.column_dimensions['A'].width = 8
#     ws.column_dimensions['B'].width = 20
#     ws.column_dimensions['C'].width = 25
#     ws.column_dimensions['D'].width = 12
#     ws.column_dimensions['E'].width = 15
#     ws.column_dimensions['F'].width = 20
#     ws.column_dimensions['G'].width = 12
    
#     # Header styling
#     header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
#     header_font = Font(bold=True, color="FFFFFF", size=12)
#     header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
#     border = Border(
#         left=Side(style='thin'),
#         right=Side(style='thin'),
#         top=Side(style='thin'),
#         bottom=Side(style='thin')
#     )
    
#     # Add headers
#     headers = ["ID", "Full Name", "Email", "Type", "Phone", "Location", "Joined"]
#     for col_num, header in enumerate(headers, 1):
#         cell = ws.cell(row=1, column=col_num)
#         cell.value = header
#         cell.fill = header_fill
#         cell.font = header_font
#         cell.alignment = header_alignment
#         cell.border = border
    
#     # Add data rows
#     data_font = Font(size=10)
#     data_alignment = Alignment(horizontal="left", vertical="center")
    
#     for row_num, user in enumerate(users, 2):
#         ws.cell(row=row_num, column=1).value = user.get('user_id', '')
#         ws.cell(row=row_num, column=2).value = user.get('full_name', '')
#         ws.cell(row=row_num, column=3).value = user.get('email', '')
#         ws.cell(row=row_num, column=4).value = user.get('user_type', '').upper()
#         ws.cell(row=row_num, column=5).value = user.get('phone', '')
#         ws.cell(row=row_num, column=6).value = user.get('location', '')
        
#         created_at = user.get('created_at')
#         if created_at:
#             ws.cell(row=row_num, column=7).value = created_at.strftime('%Y-%m-%d')
#         else:
#             ws.cell(row=row_num, column=7).value = ''
        
#         # Apply styling to data rows
#         for col in range(1, 8):
#             cell = ws.cell(row=row_num, column=col)
#             cell.font = data_font
#             cell.alignment = data_alignment
#             cell.border = border
    
#     # Add timestamp footer
#     footer_row = len(users) + 3
#     ws.cell(row=footer_row, column=1).value = f"Export generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
#     ws.cell(row=footer_row, column=1).font = Font(italic=True, size=9)
    
#     # Convert to BytesIO
#     output = BytesIO()
#     wb.save(output)
#     output.seek(0)
#     return output


# def export_diseases_to_excel(diseases):
#     """
#     Export diseases list to Excel workbook.
#     Returns: BytesIO object containing Excel file
#     """
#     wb = Workbook()
#     ws = wb.active
#     ws.title = "Diseases"
    
#     # Set column widths
#     ws.column_dimensions['A'].width = 8
#     ws.column_dimensions['B'].width = 25
#     ws.column_dimensions['C'].width = 15
#     ws.column_dimensions['D'].width = 30
#     ws.column_dimensions['E'].width = 30
#     ws.column_dimensions['F'].width = 30
#     ws.column_dimensions['G'].width = 30
#     ws.column_dimensions['H'].width = 12
    
#     # Header styling
#     header_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
#     header_font = Font(bold=True, color="FFFFFF", size=12)
#     header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
#     border = Border(
#         left=Side(style='thin'),
#         right=Side(style='thin'),
#         top=Side(style='thin'),
#         bottom=Side(style='thin')
#     )
    
#     # Add headers
#     headers = ["ID", "Disease Name", "Crop Type", "Description", "Symptoms", "Treatment", "Prevention", "Severity"]
#     for col_num, header in enumerate(headers, 1):
#         cell = ws.cell(row=1, column=col_num)
#         cell.value = header
#         cell.fill = header_fill
#         cell.font = header_font
#         cell.alignment = header_alignment
#         cell.border = border
    
#     # Add data rows
#     data_font = Font(size=10)
#     data_alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    
#     for row_num, disease in enumerate(diseases, 2):
#         ws.cell(row=row_num, column=1).value = disease.get('disease_id', '')
#         ws.cell(row=row_num, column=2).value = disease.get('disease_name', '').replace('___', ' - ').replace('_', ' ')
#         ws.cell(row=row_num, column=3).value = disease.get('crop_type', '')
#         ws.cell(row=row_num, column=4).value = disease.get('description', '')
#         ws.cell(row=row_num, column=5).value = disease.get('symptoms', '')
#         ws.cell(row=row_num, column=6).value = disease.get('treatment', '')
#         ws.cell(row=row_num, column=7).value = disease.get('prevention', '')
#         ws.cell(row=row_num, column=8).value = disease.get('severity_level', '').upper()
        
#         # Apply styling to data rows
#         for col in range(1, 9):
#             cell = ws.cell(row=row_num, column=col)
#             cell.font = data_font
#             cell.alignment = data_alignment
#             cell.border = border
    
#     # Set row heights for readability
#     ws.row_dimensions[1].height = 30
#     for row in range(2, len(diseases) + 2):
#         ws.row_dimensions[row].height = 60
    
#     # Add timestamp footer
#     footer_row = len(diseases) + 3
#     ws.cell(row=footer_row, column=1).value = f"Export generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
#     ws.cell(row=footer_row, column=1).font = Font(italic=True, size=9)
    
#     # Convert to BytesIO
#     output = BytesIO()
#     wb.save(output)
#     output.seek(0)
#     return output


# def export_predictions_to_excel(predictions):
#     """
#     Export predictions list to Excel workbook.
#     Returns: BytesIO object containing Excel file
#     """
#     wb = Workbook()
#     ws = wb.active
#     ws.title = "Predictions"
    
#     # Set column widths
#     ws.column_dimensions['A'].width = 10
#     ws.column_dimensions['B'].width = 20
#     ws.column_dimensions['C'].width = 20
#     ws.column_dimensions['D'].width = 20
#     ws.column_dimensions['E'].width = 15
#     ws.column_dimensions['F'].width = 12
#     ws.column_dimensions['G'].width = 12
#     ws.column_dimensions['H'].width = 12
    
#     # Header styling
#     header_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
#     header_font = Font(bold=True, color="000000", size=12)
#     header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
#     border = Border(
#         left=Side(style='thin'),
#         right=Side(style='thin'),
#         top=Side(style='thin'),
#         bottom=Side(style='thin')
#     )
    
#     # Add headers
#     headers = ["ID", "User Email", "Date", "Crop Type", "Prediction", "Confidence", "Status", "Image"]
#     for col_num, header in enumerate(headers, 1):
#         cell = ws.cell(row=1, column=col_num)
#         cell.value = header
#         cell.fill = header_fill
#         cell.font = header_font
#         cell.alignment = header_alignment
#         cell.border = border
    
#     # Add data rows
#     data_font = Font(size=10)
#     data_alignment = Alignment(horizontal="left", vertical="center")
    
#     for row_num, pred in enumerate(predictions, 2):
#         ws.cell(row=row_num, column=1).value = pred.get('prediction_id', '')
#         ws.cell(row=row_num, column=2).value = pred.get('email', '')
        
#         pred_date = pred.get('prediction_date')
#         if pred_date:
#             ws.cell(row=row_num, column=3).value = pred_date.strftime('%Y-%m-%d %H:%M')
#         else:
#             ws.cell(row=row_num, column=3).value = ''
        
#         ws.cell(row=row_num, column=4).value = pred.get('crop_type', '')
#         ws.cell(row=row_num, column=5).value = pred.get('predicted_disease', '').replace('___', ' - ').replace('_', ' ')
#         ws.cell(row=row_num, column=6).value = f"{pred.get('confidence_score', 0)}%"
#         ws.cell(row=row_num, column=7).value = pred.get('status', '').upper()
#         ws.cell(row=row_num, column=8).value = pred.get('image_path', '')
        
#         # Apply styling to data rows
#         for col in range(1, 9):
#             cell = ws.cell(row=row_num, column=col)
#             cell.font = data_font
#             cell.alignment = data_alignment
#             cell.border = border
    
#     # Add timestamp footer
#     footer_row = len(predictions) + 3
#     ws.cell(row=footer_row, column=1).value = f"Export generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
#     ws.cell(row=footer_row, column=1).font = Font(italic=True, size=9)
    
#     # Convert to BytesIO
#     output = BytesIO()
#     wb.save(output)
#     output.seek(0)
#     return output
