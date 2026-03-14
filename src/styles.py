from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

HEADER_FONT = Font(bold=True, color="FFFFFF", size=12)
TITLE_FONT = Font(bold=True, color="FFFFFF", size=16)
TOTAL_FONT = Font(bold=True, size=11)
KPI_FONT = Font(bold=True, size=14)
KPI_LABEL_FONT = Font(bold=True, color="FFFFFF", size=10)

HEADER_FILL = PatternFill(start_color="003366", end_color="003366", fill_type="solid")
SUBHEADER_FILL = PatternFill(start_color="336699", end_color="336699", fill_type="solid")
ACCENT_FILL = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="FFD700", end_color="FFD700", fill_type="solid")
GREEN_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
RED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
KPI_FILL = PatternFill(start_color="17375E", end_color="17375E", fill_type="solid")

_thin = Side(style="thin")
THIN_BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)

CENTER_ALIGN = Alignment(horizontal="center", vertical="center")
LEFT_ALIGN = Alignment(horizontal="left", vertical="center")
WRAP_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

NUMBER_FORMAT = "#,##0.00"
PERCENT_FORMAT = "0.0%"
INT_FORMAT = "#,##0"
