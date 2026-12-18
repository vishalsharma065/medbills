# inventory/bill_generator.py
import io
import os
import re
import zipfile
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, Flowable
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfgen import canvas

from .models import Medicine, StockTransaction
from .ledger_engine import recalculate_single_medicine, get_transaction_sort_key


def format_date_ddmmyyyy(d):
    """
    Standardizes any date object or date string to strict DD/MM/YYYY format.
    Never outputs text month names (e.g. October) or ISO dates (YYYY-MM-DD).
    """
    if not d:
        return ""
    if isinstance(d, (datetime.date, datetime.datetime)):
        return d.strftime("%d/%m/%Y")
    if isinstance(d, str):
        d_str = d.strip()
        m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", d_str)
        if m:
            return f"{int(m.group(1)):02d}/{int(m.group(2)):02d}/{m.group(3)}"
        for fmt in ("%Y-%m-%d", "%d-%b-%Y", "%d-%B-%Y", "%d-%m-%Y", "%d/%m/%y", "%d-%m-%y"):
            try:
                dt = datetime.datetime.strptime(d_str, fmt).date()
                return dt.strftime("%d/%m/%Y")
            except ValueError:
                pass
        return d_str
    return ""


def get_opening_display_date(txs, fallback="01/11/2026"):
    """
    Returns the date of the first distribution (ISSUE) in the chronologically
    sorted transactions formatted as DD/MM/YYYY, falling back if none exist.
    """
    for tx in txs:
        if tx.transaction_type == 'ISSUE' and tx.outward_date:
            return format_date_ddmmyyyy(tx.outward_date)
    return format_date_ddmmyyyy(fallback)


def clean_pdf_filename(name):
    """
    Cleans medicine name for use as a standalone PDF or Excel filename.
    Removes illegal filename characters while preserving drug identification.
    Example: 'Paracetamol.pdf'
    """
    cleaned = re.sub(r'[\/\\:\*\?"<>\|]', '_', str(name))
    cleaned = re.sub(r'\s+', ' ', cleaned).strip(' ._-')
    return cleaned or "Medicine_Register"


class NumberedCanvas(canvas.Canvas):
    """
    Two-pass canvas to dynamically compute and print 'Page X of Y' along with
    the official hospital footer on every page.
    """
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._saved_page_states = []

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        num_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self.draw_page_decorations(num_pages)
            super().showPage()
        super().save()

    def draw_page_decorations(self, page_count):
        self.saveState()
        self.setFont("Helvetica", 7.5)
        self.setFillColor(colors.HexColor("#475569"))
        
        # Footer
        footer_text = f"SDH Sherghatty, Gaya ? Medicine Stock & Distribution Register | Page {self._pageNumber} of {page_count}"
        self.drawRightString(841.89 - 18, 12, footer_text)
        
        timestamp = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
        self.drawString(18, 12, f"Generated: {timestamp}")
        
        self.restoreState()


class MedicinePageTracker(Flowable):
    """
    Zero-height flowable placed immediately before each medicine's register in consolidated PDF.
    During canvas drawing, it stores its canvas page number into page_registry.
    """
    def __init__(self, medicine_id, page_registry):
        super().__init__()
        self.medicine_id = medicine_id
        self.page_registry = page_registry
        self.width = 0
        self.height = 0

    def wrap(self, availWidth, availHeight):
        return 0, 0

    def draw(self):
        if hasattr(self, 'canv') and self.canv:
            self.page_registry[self.medicine_id] = self.canv._pageNumber


def build_medicine_pdf_elements(medicine, opening_date="01/11/2026", styles=None):
    """
    Builds the flowable elements for a single medicine register:
    - Top hospital & medicine header banner
    - 14-column official balance sheet table with repeating headers
    """
    if styles is None:
        styles = getSampleStyleSheet()

    hdr_title_style = ParagraphStyle(
        'HdrTitle',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=10,
        leading=12,
        textColor=colors.HexColor('#0f172a'),
        alignment=1
    )
    hdr_sub_style = ParagraphStyle(
        'HdrSub',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=8,
        leading=10,
        textColor=colors.HexColor('#334155'),
        alignment=1
    )
    med_banner_style = ParagraphStyle(
        'MedBanner',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=8.5,
        leading=11,
        textColor=colors.HexColor('#0f172a')
    )
    cell_style = ParagraphStyle(
        'CellText',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=6.5,
        leading=8,
        textColor=colors.HexColor('#0f172a')
    )
    cell_bold = ParagraphStyle(
        'CellBold',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=6.5,
        leading=8,
        textColor=colors.HexColor('#0f172a')
    )
    cell_hdr = ParagraphStyle(
        'CellHdr',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=6.5,
        leading=8,
        textColor=colors.white,
        alignment=1
    )

    recalculate_single_medicine(medicine)

    elements = []
    elements.append(Paragraph("SUB DIVISIONAL HOSPITAL SHERGHATTY, GAYA", hdr_title_style))
    elements.append(Paragraph("MEDICINE STOCK AND DISTRIBUTION REGISTER", hdr_sub_style))
    elements.append(Spacer(1, 3))

    code_str = f"[{medicine.code}] " if medicine.code else ""
    cat_str = f" &bull; Category: {medicine.category}" if medicine.category else ""
    meta_html = (
        f"<b>Medicine:</b> {code_str}{medicine.clean_name or medicine.name}{cat_str} &nbsp;|&nbsp; "
        f"<b>Opening:</b> {medicine.opening_stock:,} &nbsp;|&nbsp; "
        f"<b>Received:</b> +{medicine.total_received:,} &nbsp;|&nbsp; "
        f"<b>Distributed:</b> -{medicine.total_distributed:,} &nbsp;|&nbsp; "
        f"<b>Live Balance:</b> {medicine.current_stock:,} units"
    )
    elements.append(Paragraph(meta_html, med_banner_style))
    elements.append(Spacer(1, 4))

    # 14 Column widths summing to 806 pt
    col_widths = [24, 56, 48, 48, 125, 48, 52, 66, 42, 48, 115, 42, 46, 46]

    # Row 0: Group Headers
    group_row = [
        Paragraph("<b>INWARD (STOCK RECEIPTS & OPENING)</b>", cell_hdr),
        "", "", "", "", "", "", "", "",
        Paragraph("<b>OUTWARD (DISTRIBUTIONS / ISSUES)</b>", cell_hdr),
        "", "",
        Paragraph("<b>BALANCE</b>", cell_hdr),
        Paragraph("<b>SIGNATURE</b>", cell_hdr),
    ]

    # Row 1: Column Headers
    headers = [
        Paragraph("<b>S. No.</b>", cell_hdr),
        Paragraph("<b>Issue No.</b>", cell_hdr),
        Paragraph("<b>Issue Date</b>", cell_hdr),
        Paragraph("<b>Date</b>", cell_hdr),
        Paragraph("<b>Drug Name</b>", cell_hdr),
        Paragraph("<b>Expiry Date</b>", cell_hdr),
        Paragraph("<b>Batch No.</b>", cell_hdr),
        Paragraph("<b>Coming From</b>", cell_hdr),
        Paragraph("<b>Quantity</b>", cell_hdr),
        Paragraph("<b>Date</b>", cell_hdr),
        Paragraph("<b>Issued To</b>", cell_hdr),
        Paragraph("<b>Quantity</b>", cell_hdr),
        Paragraph("<b>Balance</b>", cell_hdr),
        Paragraph("<b>Signature</b>", cell_hdr),
    ]

    table_data = [group_row, headers]

    txs = list(medicine.transactions.exclude(transaction_type='OPENING'))
    txs.sort(key=get_transaction_sort_key)

    clean_med_name = medicine.clean_name or medicine.name
    effective_opening_date = get_opening_display_date(txs, fallback=opening_date)
    opening_row = [
        "1",
        "",
        "",
        effective_opening_date,
        Paragraph(clean_med_name, cell_bold),
        "",
        "",
        "",
        f"{medicine.opening_stock:,}",
        "",
        "",
        "",
        f"{medicine.opening_stock:,}",
        ""
    ]
    table_data.append(opening_row)

    blank_row = ["", "", "", "", "", "", "", "", "", "", "", "", "", ""]
    table_data.append(blank_row)

    running_balance = medicine.opening_stock
    receipt_row_indices = []
    negative_balance_row_indices = []
    
    s_counter = 2
    for tx in txs:
        current_row_idx = len(table_data)
        if tx.transaction_type == 'RECEIPT':
            running_balance += tx.inward_qty
            receipt_row_indices.append(current_row_idx)
            row = [
                str(s_counter),
                str(tx.issue_no or ""),
                format_date_ddmmyyyy(tx.issue_date),
                format_date_ddmmyyyy(tx.inward_date),
                Paragraph(clean_med_name, cell_bold),
                format_date_ddmmyyyy(tx.expiry_date),
                str(tx.batch_no or ""),
                Paragraph(str(tx.coming_from or ""), cell_style),
                f"+{tx.inward_qty:,}",
                "",
                "",
                "",
                f"{running_balance:,}",
                ""
            ]
        else:
            running_balance -= tx.outward_qty
            if running_balance < 0:
                negative_balance_row_indices.append(current_row_idx)
            row = [
                str(s_counter),
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                format_date_ddmmyyyy(tx.outward_date),
                Paragraph(tx.issued_to or "", cell_style),
                f"{tx.outward_qty:,}",
                f"{running_balance:,}",
                ""
            ]
        table_data.append(row)
        s_counter += 1

    t_style = [
        ('SPAN', (0, 0), (8, 0)),
        ('SPAN', (9, 0), (11, 0)),
        ('SPAN', (12, 0), (12, 1)),
        ('SPAN', (13, 0), (13, 1)),
        ('BACKGROUND', (0, 0), (8, 0), colors.HexColor('#0f172a')),
        ('BACKGROUND', (9, 0), (11, 0), colors.HexColor('#1e293b')),
        ('BACKGROUND', (12, 0), (13, 1), colors.HexColor('#0f172a')),
        ('BACKGROUND', (0, 1), (11, 1), colors.HexColor('#1e293b')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#64748b')),
        ('TOPPADDING', (0, 0), (-1, -1), 1.8),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 1.8),
        ('LEFTPADDING', (0, 0), (-1, -1), 2),
        ('RIGHTPADDING', (0, 0), (-1, -1), 2),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('FONTNAME', (0, 2), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 2), (-1, -1), 6.5),
        ('ALIGN', (0, 0), (3, -1), 'CENTER'),
        ('ALIGN', (4, 2), (4, -1), 'LEFT'),
        ('ALIGN', (5, 2), (6, -1), 'CENTER'),
        ('ALIGN', (7, 2), (7, -1), 'CENTER'),
        ('ALIGN', (8, 2), (8, -1), 'RIGHT'),
        ('ALIGN', (9, 2), (9, -1), 'CENTER'),
        ('ALIGN', (10, 2), (10, -1), 'LEFT'),
        ('ALIGN', (11, 2), (12, -1), 'RIGHT'),
        ('ALIGN', (13, 2), (13, -1), 'CENTER'),
        ('BACKGROUND', (0, 2), (-1, 2), colors.HexColor('#f1f5f9')),
        ('FONTNAME', (0, 2), (-1, 2), 'Helvetica-Bold'),
        ('BACKGROUND', (0, 3), (-1, 3), colors.HexColor('#ffffff')),
    ]

    for r_idx in receipt_row_indices:
        t_style.append(('BACKGROUND', (0, r_idx), (-1, r_idx), colors.HexColor('#f0fdf4')))
        t_style.append(('FONTNAME', (8, r_idx), (8, r_idx), 'Helvetica-Bold'))
        t_style.append(('TEXTCOLOR', (8, r_idx), (8, r_idx), colors.HexColor('#15803d')))

    for r_idx in negative_balance_row_indices:
        t_style.append(('BACKGROUND', (0, r_idx), (-1, r_idx), colors.HexColor('#fef2f2')))
        t_style.append(('TEXTCOLOR', (12, r_idx), (12, r_idx), colors.HexColor('#b91c1c')))
        t_style.append(('FONTNAME', (12, r_idx), (12, r_idx), 'Helvetica-Bold'))

    table = Table(table_data, colWidths=col_widths, repeatRows=2)
    table.setStyle(TableStyle(t_style))
    elements.append(table)

    return elements


def generate_single_medicine_pdf(medicine, output_file_or_buf, opening_date="01/11/2026"):
    """
    Feature A: Generates an independent, standalone A4 Landscape PDF for a single medicine.
    Preserves the full 14-column layout, complete stock & distribution history, and pagination.
    """
    doc = SimpleDocTemplate(
        output_file_or_buf,
        pagesize=landscape(A4),
        leftMargin=18,
        rightMargin=18,
        topMargin=18,
        bottomMargin=24
    )
    styles = getSampleStyleSheet()
    story = build_medicine_pdf_elements(medicine, opening_date=opening_date, styles=styles)
    doc.build(story, canvasmaker=NumberedCanvas)


def build_index_table(medicines_with_pages, styles):
    """
    Constructs a compact multi-column index table for the consolidated PDF.
    Displays medicines in strict A-Z alphabetical order with starting page numbers.
    Uses 3 side-by-side column blocks across the landscape page.
    """
    idx_hdr_style = ParagraphStyle(
        'IdxHdr',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=7,
        leading=9,
        textColor=colors.white,
        alignment=1
    )
    idx_cell_style = ParagraphStyle(
        'IdxCell',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=6.5,
        leading=8,
        textColor=colors.HexColor('#0f172a')
    )

    col_widths = [24, 208, 36, 24, 208, 36, 24, 208, 36]
    headers = [
        Paragraph("<b>S.No.</b>", idx_hdr_style),
        Paragraph("<b>Medicine Name</b>", idx_hdr_style),
        Paragraph("<b>Page</b>", idx_hdr_style),
        Paragraph("<b>S.No.</b>", idx_hdr_style),
        Paragraph("<b>Medicine Name</b>", idx_hdr_style),
        Paragraph("<b>Page</b>", idx_hdr_style),
        Paragraph("<b>S.No.</b>", idx_hdr_style),
        Paragraph("<b>Medicine Name</b>", idx_hdr_style),
        Paragraph("<b>Page</b>", idx_hdr_style),
    ]

    total_meds = len(medicines_with_pages)
    num_rows = (total_meds + 2) // 3

    rows = [headers]
    for r in range(num_rows):
        row = []
        for c in range(3):
            item_idx = r + c * num_rows
            if item_idx < total_meds:
                s_no, med_name, pg = medicines_with_pages[item_idx]
                row.extend([
                    str(s_no),
                    Paragraph(med_name, idx_cell_style),
                    str(pg)
                ])
            else:
                row.extend(["", "", ""])
        rows.append(row)

    t_style = [
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0f172a')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#64748b')),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
        ('LEFTPADDING', (0, 0), (-1, -1), 2),
        ('RIGHTPADDING', (0, 0), (-1, -1), 2),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 1), (-1, -1), 6.5),
        ('ALIGN', (0, 1), (0, -1), 'CENTER'),
        ('ALIGN', (2, 1), (2, -1), 'CENTER'),
        ('ALIGN', (3, 1), (3, -1), 'CENTER'),
        ('ALIGN', (5, 1), (5, -1), 'CENTER'),
        ('ALIGN', (6, 1), (6, -1), 'CENTER'),
        ('ALIGN', (8, 1), (8, -1), 'CENTER'),
    ]

    table = Table(rows, colWidths=col_widths, repeatRows=1)
    table.setStyle(TableStyle(t_style))
    return table


def generate_consolidated_medicine_pdf(output_file_or_buf, opening_date="01/11/2026"):
    """
    Feature B: Combines all medicine registers into a single consolidated PDF document.
    - Arranges every medicine in strict A?Z alphabetical order.
    - Begins with a dedicated Index Page with accurate starting page numbers.
    - Employs a 2-pass build so index starting page numbers are 100% exact.
    - Starts every medicine register on a fresh page.
    - Completely independent from Feature A.
    """
    styles = getSampleStyleSheet()
    medicines = list(Medicine.objects.all())
    medicines.sort(key=lambda m: (m.clean_name or m.name).strip().upper())

    page_registry = {}
    
    def build_story(med_pages_data):
        story = []
        title_style = ParagraphStyle(
            'ConsTitle',
            parent=styles['Normal'],
            fontName='Helvetica-Bold',
            fontSize=12,
            leading=14,
            textColor=colors.HexColor('#0f172a'),
            alignment=1
        )
        sub_style = ParagraphStyle(
            'ConsSub',
            parent=styles['Normal'],
            fontName='Helvetica',
            fontSize=8.5,
            leading=11,
            textColor=colors.HexColor('#334155'),
            alignment=1
        )
        story.append(Paragraph("SUB DIVISIONAL HOSPITAL SHERGHATTY, GAYA", title_style))
        story.append(Paragraph("MASTER MEDICINE STOCK AND DISTRIBUTION REGISTER ? CONSOLIDATED INDEX", sub_style))
        story.append(Spacer(1, 6))

        story.append(build_index_table(med_pages_data, styles))
        story.append(PageBreak())

        for med in medicines:
            story.append(MedicinePageTracker(med.id, page_registry))
            med_elements = build_medicine_pdf_elements(med, opening_date=opening_date, styles=styles)
            story.extend(med_elements)
            story.append(PageBreak())

        return story

    # Pass 1: Build with placeholder index to record true starting page numbers
    placeholder_pages = [(idx + 1, med.clean_name or med.name, idx + 2) for idx, med in enumerate(medicines)]
    pass1_story = build_story(placeholder_pages)
    
    pass1_buf = io.BytesIO()
    doc1 = SimpleDocTemplate(
        pass1_buf,
        pagesize=landscape(A4),
        leftMargin=18,
        rightMargin=18,
        topMargin=18,
        bottomMargin=24
    )
    doc1.build(pass1_story, canvasmaker=NumberedCanvas)

    # Pass 2: Build with verified page numbers
    final_pages = [
        (idx + 1, med.clean_name or med.name, page_registry.get(med.id, 2))
        for idx, med in enumerate(medicines)
    ]
    pass2_story = build_story(final_pages)
    
    doc2 = SimpleDocTemplate(
        output_file_or_buf,
        pagesize=landscape(A4),
        leftMargin=18,
        rightMargin=18,
        topMargin=18,
        bottomMargin=24
    )
    doc2.build(pass2_story, canvasmaker=NumberedCanvas)


def _setup_excel_sheet(ws, medicine, opening_date="01/11/2026"):
    """
    Populates an openpyxl worksheet with the exact 14-column balance sheet template,
    formulas for running balances, and professional styling.
    Formula: =M{r-1} + I{r} - L{r}
    """
    recalculate_single_medicine(medicine)
    clean_med_name = medicine.clean_name or medicine.name

    # Row 1: Group Headers
    ws.merge_cells('A1:I1')
    ws['A1'] = "INWARD (STOCK RECEIPTS & OPENING)"
    ws.merge_cells('J1:L1')
    ws['J1'] = "OUTWARD (DISTRIBUTIONS / ISSUES)"
    ws['M1'] = "BALANCE"
    ws['N1'] = "SIGNATURE"

    # Row 2: 14 Columns
    headers = [
        "S. No.", "Issue No.", "Issue Date", "Date", "Drug Name",
        "Expiry Date", "Batch No.", "Coming From", "Quantity",
        "Date", "Issued To", "Quantity", "Balance", "Signature"
    ]
    for col_idx, h in enumerate(headers, 1):
        ws.cell(row=2, column=col_idx, value=h)

    # Row 5..N: Transactions (loaded first so Row 3 uses first distribution date)
    txs = list(medicine.transactions.exclude(transaction_type='OPENING'))
    txs.sort(key=get_transaction_sort_key)
    effective_opening_date = get_opening_display_date(txs, fallback=opening_date)

    # Row 3: Opening Stock
    ws.cell(row=3, column=1, value=1)
    ws.cell(row=3, column=2, value="")
    ws.cell(row=3, column=3, value="")
    ws.cell(row=3, column=4, value=effective_opening_date)
    ws.cell(row=3, column=5, value=clean_med_name)
    ws.cell(row=3, column=6, value="")
    ws.cell(row=3, column=7, value="")
    ws.cell(row=3, column=8, value="")
    ws.cell(row=3, column=9, value=medicine.opening_stock)
    ws.cell(row=3, column=10, value="")
    ws.cell(row=3, column=11, value="")
    ws.cell(row=3, column=12, value="")
    ws.cell(row=3, column=13, value="=I3")
    ws.cell(row=3, column=14, value="")

    # Row 4: Blank Row
    for col_idx in range(1, 15):
        ws.cell(row=4, column=col_idx, value="")

    s_counter = 2
    current_row = 5
    for tx in txs:
        prev_bal_ref = "M3" if current_row == 5 else f"M{current_row - 1}"
        bal_formula = f"={prev_bal_ref} + I{current_row} - L{current_row}"

        if tx.transaction_type == 'RECEIPT':
            ws.cell(row=current_row, column=1, value=s_counter)
            ws.cell(row=current_row, column=2, value=str(tx.issue_no or ""))
            ws.cell(row=current_row, column=3, value=format_date_ddmmyyyy(tx.issue_date))
            ws.cell(row=current_row, column=4, value=format_date_ddmmyyyy(tx.inward_date))
            ws.cell(row=current_row, column=5, value=clean_med_name)
            ws.cell(row=current_row, column=6, value=format_date_ddmmyyyy(tx.expiry_date))
            ws.cell(row=current_row, column=7, value=str(tx.batch_no or ""))
            ws.cell(row=current_row, column=8, value=str(tx.coming_from or ""))
            ws.cell(row=current_row, column=9, value=tx.inward_qty)
            ws.cell(row=current_row, column=10, value="")
            ws.cell(row=current_row, column=11, value="")
            ws.cell(row=current_row, column=12, value="")
            ws.cell(row=current_row, column=13, value=bal_formula)
            ws.cell(row=current_row, column=14, value="")
        else:
            ws.cell(row=current_row, column=1, value=s_counter)
            ws.cell(row=current_row, column=2, value="")
            ws.cell(row=current_row, column=3, value="")
            ws.cell(row=current_row, column=4, value="")
            ws.cell(row=current_row, column=5, value="")
            ws.cell(row=current_row, column=6, value="")
            ws.cell(row=current_row, column=7, value="")
            ws.cell(row=current_row, column=8, value="")
            ws.cell(row=current_row, column=9, value="")
            ws.cell(row=current_row, column=10, value=format_date_ddmmyyyy(tx.outward_date))
            ws.cell(row=current_row, column=11, value=tx.issued_to or "")
            ws.cell(row=current_row, column=12, value=tx.outward_qty)
            ws.cell(row=current_row, column=13, value=bal_formula)
            ws.cell(row=current_row, column=14, value="")

        current_row += 1
        s_counter += 1

    dark_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    sub_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    opening_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    receipt_fill = PatternFill(start_color="F0FDF4", end_color="F0FDF4", fill_type="solid")
    white_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=9.5, bold=True)
    regular_font = Font(name="Calibri", size=9)

    thin_border = Border(
        left=Side(style='thin', color='64748B'),
        right=Side(style='thin', color='64748B'),
        top=Side(style='thin', color='64748B'),
        bottom=Side(style='thin', color='64748B')
    )

    for col in range(1, 15):
        c = ws.cell(row=1, column=col)
        c.fill = dark_fill
        c.font = white_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    for col in range(1, 15):
        c = ws.cell(row=2, column=col)
        c.fill = sub_fill
        c.font = white_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    for col in range(1, 15):
        c = ws.cell(row=3, column=col)
        c.fill = opening_fill
        c.font = bold_font
        c.border = thin_border
        if col in (9, 13):
            c.number_format = '#,##0'
            c.alignment = Alignment(horizontal="right", vertical="center")
        else:
            c.alignment = Alignment(horizontal="center" if col not in (5, 11) else "left", vertical="center")

    for col in range(1, 15):
        c = ws.cell(row=4, column=col)
        c.border = thin_border

    for r in range(5, current_row):
        is_rcpt = (ws.cell(row=r, column=9).value != "")
        for col in range(1, 15):
            c = ws.cell(row=r, column=col)
            c.font = regular_font
            c.border = thin_border
            if is_rcpt:
                c.fill = receipt_fill
            if col in (9, 12, 13):
                c.number_format = '#,##0'
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col in (5, 11):
                c.alignment = Alignment(horizontal="left", vertical="center")
            else:
                c.alignment = Alignment(horizontal="center", vertical="center")

    col_width_map = {
        'A': 8, 'B': 18, 'C': 13, 'D': 13, 'E': 35,
        'F': 13, 'G': 14, 'H': 24, 'I': 12, 'J': 13,
        'K': 30, 'L': 12, 'M': 13, 'N': 12
    }
    for col_letter, w in col_width_map.items():
        ws.column_dimensions[col_letter].width = w

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.print_title_rows = '1:2'


def generate_single_medicine_excel(medicine, output_file_or_buf, opening_date="01/11/2026"):
    """
    Generates a single medicine Excel workbook with the 14-column layout and formulas.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    clean_name = re.sub(r'[\/\\?\*\[\]:]', '', (medicine.clean_name or medicine.name))[:30].strip()
    ws.title = clean_name or "Stock_Register"
    _setup_excel_sheet(ws, medicine, opening_date=opening_date)
    wb.save(output_file_or_buf)


def generate_master_excel_register(output_file_or_buf, opening_date="01/11/2026"):
    """
    Generates a master Excel workbook containing a dedicated worksheet for every medicine
    arranged in strict A-Z alphabetical order.
    """
    wb = openpyxl.Workbook()
    medicines = list(Medicine.objects.all())
    medicines.sort(key=lambda m: (m.clean_name or m.name).strip().upper())

    used_titles = set()
    for idx, med in enumerate(medicines):
        base_title = re.sub(r'[\/\\?\*\[\]:]', '', (med.clean_name or med.name))[:28].strip()
        sheet_title = base_title or f"Med_{med.id}"
        suffix = 1
        final_title = sheet_title
        while final_title.lower() in used_titles:
            final_title = f"{sheet_title[:25]}_{suffix}"
            suffix += 1
        used_titles.add(final_title.lower())

        if idx == 0:
            ws = wb.active
            ws.title = final_title
        else:
            ws = wb.create_sheet(title=final_title)

        _setup_excel_sheet(ws, med, opening_date=opening_date)

    wb.save(output_file_or_buf)


def generate_all_registers_zip(output_path, file_format="pdf", opening_date="01/11/2026"):
    """
    Generates a ZIP archive containing individual register files for all medicines (Feature A batch).
    File names strictly follow: {Medicine_Name}.pdf or .xlsx
    """
    medicines = list(Medicine.objects.all())
    medicines.sort(key=lambda m: (m.clean_name or m.name).strip().upper())
    ext = "pdf" if file_format.lower() == "pdf" else "xlsx"

    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for med in medicines:
            buf = io.BytesIO()
            clean_name = clean_pdf_filename(med.clean_name or med.name)
            filename = f"{clean_name}.{ext}"
            
            if ext == "pdf":
                generate_single_medicine_pdf(med, buf, opening_date=opening_date)
            else:
                generate_single_medicine_excel(med, buf, opening_date=opening_date)
                
            buf.seek(0)
            zf.writestr(filename, buf.getvalue())
