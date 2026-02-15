"""
Shared HTML Invoice Template Generator
This module provides a single source of truth for invoice rendering.
Used by: UI Preview (via API), PDF generation (WeasyPrint), Excel sync
"""

from datetime import datetime
from typing import List, Dict, Optional

# A4 dimensions in mm
A4_WIDTH_MM = 210
A4_HEIGHT_MM = 297
PAGE_MARGIN_MM = 10
CONTENT_WIDTH_MM = A4_WIDTH_MM - (2 * PAGE_MARGIN_MM)
CONTENT_HEIGHT_MM = A4_HEIGHT_MM - (2 * PAGE_MARGIN_MM)

# Fixed column widths (in mm) - MUST match across UI, PDF, Excel
COLUMN_WIDTHS = {
    'date': 18,
    'description': 68,
    'vehicle': 28,
    'challan': 22,
    'amount': 22,
    'weight': 22
}

# Row height in mm
ROW_HEIGHT_MM = 6
HEADER_ROW_HEIGHT_MM = 7

# Calculate rows that fit per page (excluding header area)
HEADER_AREA_HEIGHT_MM = 45  # Company info + client info
TABLE_HEADER_HEIGHT_MM = HEADER_ROW_HEIGHT_MM
FOOTER_AREA_HEIGHT_MM = 15
AVAILABLE_TABLE_HEIGHT_MM = CONTENT_HEIGHT_MM - HEADER_AREA_HEIGHT_MM - TABLE_HEADER_HEIGHT_MM - FOOTER_AREA_HEIGHT_MM
ROWS_PER_PAGE = int(AVAILABLE_TABLE_HEIGHT_MM / ROW_HEIGHT_MM)


def format_date(date_str: str) -> str:
    """Format date string to DD-MM-YYYY"""
    try:
        if 'T' in date_str:
            date_obj = datetime.fromisoformat(date_str.replace('Z', '+00:00'))
        else:
            date_obj = datetime.strptime(date_str, '%Y-%m-%d')
        return date_obj.strftime('%d-%m-%Y')
    except:
        return date_str


def format_amount(amount: float) -> str:
    """Format amount as integer string"""
    return str(int(round(amount)))


def flatten_trips_with_spacing(trips: List[Dict]) -> List[Dict]:
    """
    Flatten trips with extra charges and add ONE blank row after each trip block.
    Returns list of row objects with type: 'trip', 'extra', or 'blank'
    """
    rows = []
    for trip in trips:
        # Add main trip row
        rows.append({'type': 'trip', 'data': trip})
        
        # Add extra charge rows
        if trip.get('extra_charges'):
            for extra in trip['extra_charges']:
                rows.append({'type': 'extra', 'data': extra})
        
        # Add ONE blank row after each trip block
        rows.append({'type': 'blank'})
    
    return rows


def paginate_rows(rows: List[Dict], rows_per_page: int = ROWS_PER_PAGE) -> List[List[Dict]]:
    """Split rows into pages based on A4 content height"""
    pages = []
    for i in range(0, len(rows), rows_per_page):
        page_rows = rows[i:i + rows_per_page]
        pages.append(page_rows)
    return pages if pages else [[]]


def generate_invoice_html(
    invoice: Dict,
    company: Dict,
    page_number: Optional[int] = None,
    total_pages: Optional[int] = None,
    rows_for_page: Optional[List[Dict]] = None,
    is_total_page: bool = False,
    grand_total: Optional[float] = None
) -> str:
    """
    Generate HTML for a single invoice page.
    
    Args:
        invoice: Invoice data dict
        company: Company settings dict
        page_number: Current page number (1-indexed)
        total_pages: Total number of pages
        rows_for_page: Pre-computed rows for this specific page
        is_total_page: Whether this is the final total page
        grand_total: Grand total amount (for total page)
    """
    bill_number = invoice.get('bill_number', '')
    bill_date = invoice.get('bill_date', datetime.now().strftime('%Y-%m-%d'))
    
    # CSS Styles - shared across all outputs
    styles = f"""
    <style>
        @page {{
            size: A4 portrait;
            margin: 0;
        }}
        
        * {{
            box-sizing: border-box;
            margin: 0;
            padding: 0;
        }}
        
        body {{
            font-family: Arial, sans-serif;
            font-size: 9pt;
            line-height: 1.2;
        }}
        
        .invoice-page {{
            width: {A4_WIDTH_MM}mm;
            min-height: {A4_HEIGHT_MM}mm;
            padding: {PAGE_MARGIN_MM}mm;
            position: relative;
            border: 2px solid #000;
            box-sizing: border-box;
            page-break-after: always;
        }}
        
        .invoice-page:last-child {{
            page-break-after: auto;
        }}
        
        .header-section {{
            border: 1px solid #000;
            padding: 3mm;
            margin-bottom: 2mm;
        }}
        
        .company-name {{
            font-size: 14pt;
            font-weight: bold;
            text-align: center;
            margin-bottom: 1mm;
        }}
        
        .company-address {{
            font-size: 8pt;
            text-align: center;
            color: #333;
        }}
        
        .mobile-info {{
            position: absolute;
            top: {PAGE_MARGIN_MM + 3}mm;
            right: {PAGE_MARGIN_MM + 3}mm;
            font-size: 8pt;
        }}
        
        .client-bill-section {{
            display: flex;
            gap: 2mm;
            margin-top: 2mm;
        }}
        
        .client-box {{
            flex: 1;
            border: 1px solid #000;
            padding: 2mm;
        }}
        
        .bill-box {{
            width: 30mm;
            border: 1px solid #000;
            padding: 2mm;
        }}
        
        .client-label, .bill-label {{
            font-weight: bold;
            font-size: 9pt;
        }}
        
        .client-address, .bill-date {{
            font-size: 8pt;
            color: #333;
        }}
        
        .invoice-table {{
            width: 100%;
            border-collapse: collapse;
            table-layout: fixed;
            border: 2px solid #000;
        }}
        
        .invoice-table th,
        .invoice-table td {{
            border: 1px solid #000;
            padding: 1mm;
            vertical-align: middle;
            overflow: hidden;
            white-space: pre-wrap;
            word-wrap: break-word;
        }}
        
        .invoice-table th {{
            background-color: #e2e8f0;
            font-weight: bold;
            font-size: 8pt;
            height: {HEADER_ROW_HEIGHT_MM}mm;
        }}
        
        .invoice-table td {{
            font-size: 8pt;
            height: {ROW_HEIGHT_MM}mm;
        }}
        
        .col-date {{ width: {COLUMN_WIDTHS['date']}mm; }}
        .col-desc {{ width: {COLUMN_WIDTHS['description']}mm; }}
        .col-vehicle {{ width: {COLUMN_WIDTHS['vehicle']}mm; }}
        .col-challan {{ width: {COLUMN_WIDTHS['challan']}mm; }}
        .col-amount {{ width: {COLUMN_WIDTHS['amount']}mm; text-align: right; }}
        .col-weight {{ width: {COLUMN_WIDTHS['weight']}mm; }}
        
        .text-right {{ text-align: right; }}
        .text-italic {{ font-style: italic; }}
        .font-bold {{ font-weight: bold; }}
        
        .total-row {{
            background-color: #e2e8f0;
        }}
        
        .total-row td {{
            font-weight: bold;
        }}
        
        .footer-section {{
            position: absolute;
            bottom: {PAGE_MARGIN_MM + 3}mm;
            left: {PAGE_MARGIN_MM}mm;
            right: {PAGE_MARGIN_MM}mm;
            display: flex;
            justify-content: space-between;
            font-size: 8pt;
        }}
        
        .page-number {{
            color: #666;
        }}
        
        .signature {{
            text-align: right;
        }}
        
        .signature-name {{
            font-weight: bold;
        }}
    </style>
    """
    
    # Build header HTML
    header_html = f"""
    <div class="header-section">
        <div class="mobile-info">Mobile: {company.get('mobile', '')}</div>
        <div class="company-name">{company.get('company_name', '')}</div>
        <div class="company-address">{company.get('company_address', '')}</div>
        
        <div class="client-bill-section">
            <div class="client-box">
                <div class="client-label">TO, {company.get('client_name', '')}</div>
                <div class="client-address">{company.get('client_address', '')}</div>
            </div>
            <div class="bill-box">
                <div class="bill-label">No. {bill_number}</div>
                <div class="bill-date">Date: {format_date(bill_date)}</div>
            </div>
        </div>
    </div>
    """
    
    # Build table HTML
    if is_total_page:
        # Total page - just show the grand total
        table_html = f"""
        <table class="invoice-table">
            <thead>
                <tr>
                    <th class="col-date">Date</th>
                    <th class="col-desc">Description</th>
                    <th class="col-vehicle">Vehicle No</th>
                    <th class="col-challan">Ch.No</th>
                    <th class="col-amount">Amount</th>
                    <th class="col-weight">Weight</th>
                </tr>
            </thead>
            <tbody>
                <tr class="total-row">
                    <td colspan="4" class="text-right">TOTAL</td>
                    <td class="text-right">{format_amount(grand_total or 0)}</td>
                    <td></td>
                </tr>
            </tbody>
        </table>
        """
    else:
        # Regular page with trip rows
        rows_html = ""
        actual_rows = rows_for_page or []
        
        for row in actual_rows:
            if row['type'] == 'trip':
                trip = row['data']
                desc = f"{trip.get('from_location', '')} TO {trip.get('to_location', '')}"
                rows_html += f"""
                <tr>
                    <td class="col-date">{format_date(trip.get('date', ''))}</td>
                    <td class="col-desc">{desc}</td>
                    <td class="col-vehicle">{trip.get('vehicle', '')}</td>
                    <td class="col-challan">{trip.get('challan_number', '') or ''}</td>
                    <td class="col-amount text-right">{format_amount(trip.get('base_rent', 0))}</td>
                    <td class="col-weight">{trip.get('weight', '')}</td>
                </tr>
                """
            elif row['type'] == 'extra':
                extra = row['data']
                rows_html += f"""
                <tr>
                    <td class="col-date"></td>
                    <td class="col-desc text-italic">{extra.get('description', '')}</td>
                    <td class="col-vehicle"></td>
                    <td class="col-challan"></td>
                    <td class="col-amount text-right">{format_amount(extra.get('amount', 0))}</td>
                    <td class="col-weight"></td>
                </tr>
                """
            else:  # blank row
                rows_html += """
                <tr>
                    <td class="col-date">&nbsp;</td>
                    <td class="col-desc">&nbsp;</td>
                    <td class="col-vehicle">&nbsp;</td>
                    <td class="col-challan">&nbsp;</td>
                    <td class="col-amount">&nbsp;</td>
                    <td class="col-weight">&nbsp;</td>
                </tr>
                """
        
        # Fill remaining rows to make page full height
        remaining_rows = ROWS_PER_PAGE - len(actual_rows)
        for _ in range(max(0, remaining_rows)):
            rows_html += """
            <tr>
                <td class="col-date">&nbsp;</td>
                <td class="col-desc">&nbsp;</td>
                <td class="col-vehicle">&nbsp;</td>
                <td class="col-challan">&nbsp;</td>
                <td class="col-amount">&nbsp;</td>
                <td class="col-weight">&nbsp;</td>
            </tr>
            """
        
        table_html = f"""
        <table class="invoice-table">
            <thead>
                <tr>
                    <th class="col-date">Date</th>
                    <th class="col-desc">Description</th>
                    <th class="col-vehicle">Vehicle No</th>
                    <th class="col-challan">Ch.No</th>
                    <th class="col-amount">Amount</th>
                    <th class="col-weight">Weight</th>
                </tr>
            </thead>
            <tbody>
                {rows_html}
            </tbody>
        </table>
        """
    
    # Build footer HTML
    page_info = f"Page {page_number} of {total_pages}" if page_number and total_pages else ""
    footer_html = f"""
    <div class="footer-section">
        <div class="page-number">{page_info}</div>
        <div class="signature">
            <div>For</div>
            <div class="signature-name">{company.get('company_name', '')}</div>
        </div>
    </div>
    """
    
    # Combine all parts
    page_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <title>Invoice #{bill_number}</title>
        {styles}
    </head>
    <body>
        <div class="invoice-page">
            {header_html}
            {table_html}
            {footer_html}
        </div>
    </body>
    </html>
    """
    
    return page_html


def generate_full_invoice_html(invoice: Dict, company: Dict) -> str:
    """
    Generate complete multi-page invoice HTML.
    
    This creates the full document with:
    - Regular trips pages
    - Dispatch trips pages (starting on new page)
    - Final total page
    """
    regular_trips = invoice.get('regular_trips', [])
    dispatch_trips = invoice.get('dispatch_trips', [])
    
    # Flatten and paginate regular trips
    regular_rows = flatten_trips_with_spacing(regular_trips)
    regular_pages = paginate_rows(regular_rows) if regular_rows else []
    
    # Flatten and paginate dispatch trips (always start on new page)
    dispatch_rows = flatten_trips_with_spacing(dispatch_trips)
    dispatch_pages = paginate_rows(dispatch_rows) if dispatch_rows else []
    
    # Calculate totals
    all_trips = regular_trips + dispatch_trips
    grand_total = sum(t.get('final_rent', 0) for t in all_trips)
    
    # Calculate total pages (+1 for total page)
    total_content_pages = len(regular_pages) + len(dispatch_pages)
    total_pages = total_content_pages + 1
    
    # Build full HTML document
    styles = f"""
    <style>
        @page {{
            size: A4 portrait;
            margin: 0;
        }}
        
        * {{
            box-sizing: border-box;
            margin: 0;
            padding: 0;
        }}
        
        body {{
            font-family: Arial, sans-serif;
            font-size: 9pt;
            line-height: 1.2;
        }}
        
        .invoice-page {{
            width: {A4_WIDTH_MM}mm;
            height: {A4_HEIGHT_MM}mm;
            padding: {PAGE_MARGIN_MM}mm;
            position: relative;
            border: 2px solid #000;
            box-sizing: border-box;
            page-break-after: always;
            page-break-inside: avoid;
        }}
        
        .invoice-page:last-child {{
            page-break-after: auto;
        }}
        
        .header-section {{
            border: 1px solid #000;
            padding: 3mm;
            margin-bottom: 2mm;
        }}
        
        .company-name {{
            font-size: 14pt;
            font-weight: bold;
            text-align: center;
            margin-bottom: 1mm;
        }}
        
        .company-address {{
            font-size: 8pt;
            text-align: center;
            color: #333;
        }}
        
        .mobile-info {{
            position: absolute;
            top: {PAGE_MARGIN_MM + 3}mm;
            right: {PAGE_MARGIN_MM + 3}mm;
            font-size: 8pt;
        }}
        
        .client-bill-section {{
            display: flex;
            gap: 2mm;
            margin-top: 2mm;
        }}
        
        .client-box {{
            flex: 1;
            border: 1px solid #000;
            padding: 2mm;
        }}
        
        .bill-box {{
            width: 30mm;
            border: 1px solid #000;
            padding: 2mm;
        }}
        
        .client-label, .bill-label {{
            font-weight: bold;
            font-size: 9pt;
        }}
        
        .client-address, .bill-date {{
            font-size: 8pt;
            color: #333;
        }}
        
        .invoice-table {{
            width: 100%;
            border-collapse: collapse;
            table-layout: fixed;
            border: 2px solid #000;
        }}
        
        .invoice-table th,
        .invoice-table td {{
            border: 1px solid #000;
            padding: 1mm;
            vertical-align: middle;
            overflow: hidden;
            white-space: pre-wrap;
            word-wrap: break-word;
        }}
        
        .invoice-table th {{
            background-color: #e2e8f0;
            font-weight: bold;
            font-size: 8pt;
            height: {HEADER_ROW_HEIGHT_MM}mm;
        }}
        
        .invoice-table td {{
            font-size: 8pt;
            height: {ROW_HEIGHT_MM}mm;
        }}
        
        .col-date {{ width: {COLUMN_WIDTHS['date']}mm; }}
        .col-desc {{ width: {COLUMN_WIDTHS['description']}mm; }}
        .col-vehicle {{ width: {COLUMN_WIDTHS['vehicle']}mm; }}
        .col-challan {{ width: {COLUMN_WIDTHS['challan']}mm; }}
        .col-amount {{ width: {COLUMN_WIDTHS['amount']}mm; text-align: right; }}
        .col-weight {{ width: {COLUMN_WIDTHS['weight']}mm; }}
        
        .text-right {{ text-align: right; }}
        .text-italic {{ font-style: italic; }}
        .font-bold {{ font-weight: bold; }}
        
        .total-row {{
            background-color: #e2e8f0;
        }}
        
        .total-row td {{
            font-weight: bold;
        }}
        
        .footer-section {{
            position: absolute;
            bottom: {PAGE_MARGIN_MM + 3}mm;
            left: {PAGE_MARGIN_MM}mm;
            right: {PAGE_MARGIN_MM}mm;
            display: flex;
            justify-content: space-between;
            font-size: 8pt;
        }}
        
        .page-number {{
            color: #666;
        }}
        
        .signature {{
            text-align: right;
        }}
        
        .signature-name {{
            font-weight: bold;
        }}
    </style>
    """
    
    bill_number = invoice.get('bill_number', '')
    bill_date = invoice.get('bill_date', datetime.now().strftime('%Y-%m-%d'))
    
    def build_header():
        return f"""
        <div class="header-section">
            <div class="mobile-info">Mobile: {company.get('mobile', '')}</div>
            <div class="company-name">{company.get('company_name', '')}</div>
            <div class="company-address">{company.get('company_address', '')}</div>
            
            <div class="client-bill-section">
                <div class="client-box">
                    <div class="client-label">TO, {company.get('client_name', '')}</div>
                    <div class="client-address">{company.get('client_address', '')}</div>
                </div>
                <div class="bill-box">
                    <div class="bill-label">No. {bill_number}</div>
                    <div class="bill-date">Date: {format_date(bill_date)}</div>
                </div>
            </div>
        </div>
        """
    
    def build_table_rows(rows):
        rows_html = ""
        for row in rows:
            if row['type'] == 'trip':
                trip = row['data']
                desc = f"{trip.get('from_location', '')} TO {trip.get('to_location', '')}"
                rows_html += f"""
                <tr>
                    <td class="col-date">{format_date(trip.get('date', ''))}</td>
                    <td class="col-desc">{desc}</td>
                    <td class="col-vehicle">{trip.get('vehicle', '')}</td>
                    <td class="col-challan">{trip.get('challan_number', '') or ''}</td>
                    <td class="col-amount text-right">{format_amount(trip.get('base_rent', 0))}</td>
                    <td class="col-weight">{trip.get('weight', '')}</td>
                </tr>
                """
            elif row['type'] == 'extra':
                extra = row['data']
                rows_html += f"""
                <tr>
                    <td class="col-date"></td>
                    <td class="col-desc text-italic">{extra.get('description', '')}</td>
                    <td class="col-vehicle"></td>
                    <td class="col-challan"></td>
                    <td class="col-amount text-right">{format_amount(extra.get('amount', 0))}</td>
                    <td class="col-weight"></td>
                </tr>
                """
            else:  # blank
                rows_html += """
                <tr>
                    <td class="col-date">&nbsp;</td>
                    <td class="col-desc">&nbsp;</td>
                    <td class="col-vehicle">&nbsp;</td>
                    <td class="col-challan">&nbsp;</td>
                    <td class="col-amount">&nbsp;</td>
                    <td class="col-weight">&nbsp;</td>
                </tr>
                """
        
        # Fill remaining rows
        remaining = ROWS_PER_PAGE - len(rows)
        for _ in range(max(0, remaining)):
            rows_html += """
            <tr>
                <td class="col-date">&nbsp;</td>
                <td class="col-desc">&nbsp;</td>
                <td class="col-vehicle">&nbsp;</td>
                <td class="col-challan">&nbsp;</td>
                <td class="col-amount">&nbsp;</td>
                <td class="col-weight">&nbsp;</td>
            </tr>
            """
        return rows_html
    
    def build_footer(page_num, total):
        return f"""
        <div class="footer-section">
            <div class="page-number">Page {page_num} of {total}</div>
            <div class="signature">
                <div>For</div>
                <div class="signature-name">{company.get('company_name', '')}</div>
            </div>
        </div>
        """
    
    # Build all pages
    pages_html = ""
    current_page = 1
    
    # Regular trip pages
    for page_rows in regular_pages:
        rows_html = build_table_rows(page_rows)
        pages_html += f"""
        <div class="invoice-page">
            {build_header()}
            <table class="invoice-table">
                <thead>
                    <tr>
                        <th class="col-date">Date</th>
                        <th class="col-desc">Description</th>
                        <th class="col-vehicle">Vehicle No</th>
                        <th class="col-challan">Ch.No</th>
                        <th class="col-amount">Amount</th>
                        <th class="col-weight">Weight</th>
                    </tr>
                </thead>
                <tbody>
                    {rows_html}
                </tbody>
            </table>
            {build_footer(current_page, total_pages)}
        </div>
        """
        current_page += 1
    
    # Dispatch trip pages
    for page_rows in dispatch_pages:
        rows_html = build_table_rows(page_rows)
        pages_html += f"""
        <div class="invoice-page">
            {build_header()}
            <table class="invoice-table">
                <thead>
                    <tr>
                        <th class="col-date">Date</th>
                        <th class="col-desc">Description</th>
                        <th class="col-vehicle">Vehicle No</th>
                        <th class="col-challan">Ch.No</th>
                        <th class="col-amount">Amount</th>
                        <th class="col-weight">Weight</th>
                    </tr>
                </thead>
                <tbody>
                    {rows_html}
                </tbody>
            </table>
            {build_footer(current_page, total_pages)}
        </div>
        """
        current_page += 1
    
    # Total page
    pages_html += f"""
    <div class="invoice-page">
        {build_header()}
        <table class="invoice-table">
            <thead>
                <tr>
                    <th class="col-date">Date</th>
                    <th class="col-desc">Description</th>
                    <th class="col-vehicle">Vehicle No</th>
                    <th class="col-challan">Ch.No</th>
                    <th class="col-amount">Amount</th>
                    <th class="col-weight">Weight</th>
                </tr>
            </thead>
            <tbody>
                <tr class="total-row">
                    <td colspan="4" class="text-right font-bold">TOTAL</td>
                    <td class="text-right font-bold">{format_amount(grand_total)}</td>
                    <td></td>
                </tr>
            </tbody>
        </table>
        {build_footer(total_pages, total_pages)}
    </div>
    """
    
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <title>Invoice #{bill_number}</title>
        {styles}
    </head>
    <body>
        {pages_html}
    </body>
    </html>
    """
    
    return full_html


def get_invoice_data_for_frontend(invoice: Dict, company: Dict) -> Dict:
    """
    Prepare invoice data for frontend rendering.
    Returns structured data that frontend can use to render identical layout.
    """
    regular_trips = invoice.get('regular_trips', [])
    dispatch_trips = invoice.get('dispatch_trips', [])
    
    # Flatten and paginate
    regular_rows = flatten_trips_with_spacing(regular_trips)
    regular_pages = paginate_rows(regular_rows) if regular_rows else []
    
    dispatch_rows = flatten_trips_with_spacing(dispatch_trips)
    dispatch_pages = paginate_rows(dispatch_rows) if dispatch_rows else []
    
    all_trips = regular_trips + dispatch_trips
    grand_total = sum(t.get('final_rent', 0) for t in all_trips)
    
    total_pages = len(regular_pages) + len(dispatch_pages) + 1
    
    return {
        'invoice': invoice,
        'company': company,
        'regular_pages': regular_pages,
        'dispatch_pages': dispatch_pages,
        'grand_total': grand_total,
        'total_pages': total_pages,
        'rows_per_page': ROWS_PER_PAGE,
        'column_widths': COLUMN_WIDTHS
    }
