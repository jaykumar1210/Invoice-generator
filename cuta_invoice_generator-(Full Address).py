"""
CUTA Invoice Generator for 2026 - UPDATED VERSION
Works with Excel file containing address fields
3% increase on Membership Dues only, with province-based tax calculation
"""

import openpyxl
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_RIGHT, TA_LEFT
from datetime import datetime
import os
import sys

# Canadian tax rates by province/territory
CANADIAN_TAX_RATES = {
    'AB': {'gst': 5.0, 'pst': 0.0, 'name': 'GST'},
    'BC': {'gst': 5.0, 'pst': 0.0, 'name': 'GST'},
    'MB': {'gst': 5.0, 'pst': 0.0, 'name': 'GST'},
    'NB': {'gst': 15.0, 'pst': 0.0, 'name': 'HST'},
    'NL': {'gst': 15.0, 'pst': 0.0, 'name': 'HST'},
    'NS': {'gst': 15.0, 'pst': 0.0, 'name': 'HST'},
    'NT': {'gst': 5.0, 'pst': 0.0, 'name': 'GST'},
    'NU': {'gst': 5.0, 'pst': 0.0, 'name': 'GST'},
    'ON': {'gst': 13.0, 'pst': 0.0, 'name': 'HST'},
    'PE': {'gst': 15.0, 'pst': 0.0, 'name': 'HST'},
    'QC': {'gst': 5.0, 'pst': 9.975, 'name': 'GST/QST'},
    'SK': {'gst': 5.0, 'pst': 0.0, 'name': 'GST'},
    'YT': {'gst': 5.0, 'pst': 0.0, 'name': 'GST'},
}

NO_TAX_PROVINCES = ['AL', 'AZ', 'CA', 'CO', 'DC', 'FL', 'GA', 'IL', 'MD', 'MI', 'MN', 
                    'NC', 'NJ', 'NY', 'OH', 'SC', 'TX', 'VA', 'WI', 'BE', 'BM', 
                    'Berlin', 'Rosh Ha\'ayin', 'UNITED KINGDOM', 'West Sussex']


class CUTAInvoiceGenerator:
    def __init__(self, logo_path=None):
        # CUTA Company Information
        self.company_name = "CUTA / ACTU"
        self.company_full_name = "CANADIAN URBAN TRANSIT ASSOCIATION\nASSOCIATION CANADIENNE DU TRANSPORT URBAIN"
        self.main_office = "Suite 1401, 55 York Street, Toronto, ON Canada M5J 1R7"
        self.ottawa_office = "Suite 200, 440 Laurier Avenue West, Ottawa ON Canada K1R 7X7"
        self.phone = "(416) 365-9800"
        self.email = "membership@cutaactu.ca"
        self.website = "www.cutaactu.ca"
        self.logo_path = logo_path
        
        # Fee increase - 3% for DUES ONLY
        self.dues_increase_percent = 3.0
        
    def get_tax_rates(self, province):
        """Get tax rates for a province/state"""
        if not province:
            return {'gst': 0.0, 'pst': 0.0, 'name': 'No Tax'}
        
        province = str(province).strip().upper()
        
        if province in NO_TAX_PROVINCES or province in [p.upper() for p in NO_TAX_PROVINCES]:
            return {'gst': 0.0, 'pst': 0.0, 'name': 'No Tax'}
        
        return CANADIAN_TAX_RATES.get(province, {'gst': 0.0, 'pst': 0.0, 'name': 'No Tax'})
    
    def read_excel_file(self, file_path):
        """Read the payment tracking Excel file - UPDATED FOR NEW STRUCTURE"""
        print(f"Reading Excel file: {file_path}")
        wb = openpyxl.load_workbook(file_path)
        ws = wb[wb.sheetnames[0]]
        
        members = []
        
        # Check if this is the NEW format (with address fields) or OLD format
        headers = [cell.value for cell in ws[1]]
        has_address_fields = 'Street Address' in headers or len(headers) > 20
        
        for i, row in enumerate(ws.iter_rows(values_only=True), 1):
            if i == 1:
                continue  # Skip header
            
            if row[0] is None:
                continue  # Skip empty rows
            
            # NEW FORMAT (with address fields in Excel)
            if has_address_fields:
                member_data = {
                    'iMIS_ID': row[0],
                    'Organization': row[1],
                    'Primary_Contact': row[2],        # Column C
                    'Street_Address': row[3] if len(row) > 3 else '',   # Column D
                    'Suite_Unit': row[4] if len(row) > 4 else '',       # Column E
                    'City': row[5] if len(row) > 5 else '',             # Column F
                    'Province': row[6] if len(row) > 6 else '',         # Column G
                    'Postal_Code': row[7] if len(row) > 7 else '',      # Column H
                    'Country': row[8] if len(row) > 8 else '',          # Column I
                    'Description': row[9] if len(row) > 9 else '',      # Column J
                    'Member_Type': row[10] if len(row) > 10 else '',    # Column K
                    'Join_Date': row[11] if len(row) > 11 else '',      # Column L
                    'Paid_Through': row[12] if len(row) > 12 else '',   # Column M
                    'Dues_2025': float(row[13]) if len(row) > 13 and row[13] else 0,
                    'Supplement_Fee_2025': float(row[16]) if len(row) > 16 and row[16] else 0,
                    'OPTA_2025': float(row[19]) if len(row) > 19 and row[19] else 0,
                    'Prairie_Chapter_2025': float(row[22]) if len(row) > 22 and row[22] else 0,
                    'Taxes_2025': float(row[28]) if len(row) > 28 and row[28] else 0,
                    'QST_2025': float(row[30]) if len(row) > 30 and row[30] else 0,
                    'Total_2025': float(row[32]) if len(row) > 32 and row[32] else 0,
                    'Paid': None,
                    'Comments': row[35] if len(row) > 35 else ''
                }
            else:
                # OLD FORMAT (original file without address fields)
                member_data = {
                    'iMIS_ID': row[0],
                    'Organization': row[1],
                    'Primary_Contact': row[2],
                    'Street_Address': '',
                    'Suite_Unit': '',
                    'City': '',
                    'Province': row[5],
                    'Postal_Code': '',
                    'Country': '',
                    'Description': row[3],
                    'Member_Type': row[4],
                    'Join_Date': row[6],
                    'Paid_Through': row[7],
                    'Dues_2025': float(row[8]) if row[8] else 0,
                    'Supplement_Fee_2025': float(row[9]) if row[9] else 0,
                    'OPTA_2025': float(row[10]) if row[10] else 0,
                    'Prairie_Chapter_2025': float(row[11]) if row[11] else 0,
                    'Taxes_2025': float(row[12]) if row[12] else 0,
                    'QST_2025': float(row[13]) if row[13] else 0,
                    'Total_2025': float(row[14]) if row[14] else 0,
                    'Paid': row[15],
                    'Comments': row[16]
                }
            
            members.append(member_data)
        
        wb.close()
        print(f"Loaded {len(members)} members from file")
        if has_address_fields:
            print("✓ Detected NEW format with address fields")
        else:
            print("✓ Detected OLD format (will work without addresses)")
        return members
    
    def calculate_2026_fees(self, member_data):
        """Calculate 2026 fees - 3% increase on DUES ONLY"""
        increase_factor = 1 + (self.dues_increase_percent / 100)
        
        # Only increase DUES by 3%
        dues_2026 = round(member_data['Dues_2025'] * increase_factor, 2)
        supplement_2026 = member_data['Supplement_Fee_2025']
        opta_2026 = member_data['OPTA_2025']
        prairie_2026 = member_data['Prairie_Chapter_2025']
        
        subtotal = dues_2026 + supplement_2026 + opta_2026 + prairie_2026
        
        # Get tax rates for province
        tax_info = self.get_tax_rates(member_data['Province'])
        
        if subtotal > 0:
            gst_amount = round(subtotal * (tax_info['gst'] / 100), 2)
            qst_amount = round(subtotal * (tax_info['pst'] / 100), 2)
        else:
            gst_amount = 0
            qst_amount = 0
        
        total_2026 = round(subtotal + gst_amount + qst_amount, 2)
        
        return {
            'Dues_2026': dues_2026,
            'Supplement_Fee_2026': supplement_2026,
            'OPTA_2026': opta_2026,
            'Prairie_Chapter_2026': prairie_2026,
            'Subtotal_2026': round(subtotal, 2),
            'GST_HST_2026': gst_amount,
            'QST_2026': qst_amount,
            'Total_2026': total_2026,
            'Tax_Name': tax_info['name'],
            'Province': member_data['Province']
        }
    
    def generate_invoice_pdf(self, member_data, fees_2026, output_path, invoice_number=None, invoice_date=None):
        """Generate CUTA-style PDF invoice with full address support"""
        
        if invoice_number is None:
            invoice_number = f"2026-{member_data['iMIS_ID']}"
        
        if invoice_date is None:
            invoice_date = datetime.now().strftime("%b %d, %Y")
        
        doc = SimpleDocTemplate(output_path, pagesize=letter,
                              rightMargin=0.75*inch, leftMargin=0.75*inch,
                              topMargin=0.5*inch, bottomMargin=0.5*inch)
        
        elements = []
        styles = getSampleStyleSheet()
        
        # Add CUTA logo if available
        if self.logo_path and os.path.exists(self.logo_path):
            try:
                logo = Image(self.logo_path, width=2*inch, height=0.8*inch)
                logo.hAlign = 'CENTER'
                elements.append(logo)
                elements.append(Spacer(1, 0.1*inch))
            except:
                # If logo fails, show text header
                cuta_header = """
                <para align=center>
                <b><font size=14 color='#1e4d8b'>CUTA / ACTU</font></b><br/>
                <font size=8 color='#1e4d8b'>CANADIAN URBAN TRANSIT ASSOCIATION<br/>
                ASSOCIATION CANADIENNE DU TRANSPORT URBAIN</font>
                </para>
                """
                elements.append(Paragraph(cuta_header, styles['Normal']))
        else:
            cuta_header = """
            <para align=center>
            <b><font size=14 color='#1e4d8b'>CUTA / ACTU</font></b><br/>
            <font size=8 color='#1e4d8b'>CANADIAN URBAN TRANSIT ASSOCIATION<br/>
            ASSOCIATION CANADIENNE DU TRANSPORT URBAIN</font>
            </para>
            """
            elements.append(Paragraph(cuta_header, styles['Normal']))
        
        elements.append(Spacer(1, 0.2*inch))
        
        # Build member address section - UPDATED TO SHOW ALL ADDRESS FIELDS
        member_info_lines = []
        
        # Primary Contact (if available)
        primary_contact = member_data.get('Primary_Contact', '')
        if primary_contact:
            member_info_lines.append(primary_contact)
        
        # Organization (always show)
        org_name = member_data.get('Organization', '')
        if org_name:
            member_info_lines.append(org_name)
        
        # Street Address
        street = member_data.get('Street_Address', '')
        suite = member_data.get('Suite_Unit', '')
        if street:
            if suite:
                member_info_lines.append(f"{street}, {suite}")
            else:
                member_info_lines.append(street)
        
        # City, Province, Postal Code
        city = member_data.get('City', '')
        province = member_data.get('Province', '')
        postal = member_data.get('Postal_Code', '')
        
        city_line = ''
        if city and province:
            city_line = f"{city}, {province}"
        elif city:
            city_line = city
        elif province:
            city_line = province
        
        if postal:
            if city_line:
                city_line += f" {postal}"
            else:
                city_line = postal
        
        if city_line:
            member_info_lines.append(city_line)
        
        # Country
        country = member_data.get('Country', '')
        if country:
            member_info_lines.append(country)
        
        # Create info table
        info_data = []
        for i, line in enumerate(member_info_lines):
            if i == 0:
                info_data.append([line, '', 'Date Printed :', invoice_date])
            elif i == 1:
                info_data.append([line, '', 'Invoice # / no de facture :', invoice_number])
            elif i == 2:
                info_data.append([line, '', 'Year :', '2026'])
            elif i == 3:
                info_data.append([line, '', 'Member Type :', member_data.get('Member_Type', '')])
            elif i == 4:
                info_data.append([line, '', 'Member ID :', str(member_data['iMIS_ID'])])
            else:
                info_data.append([line, '', '', ''])
        
        # Ensure minimum rows
        while len(info_data) < 5:
            if len(info_data) == 3:
                info_data.append(['', '', 'Member Type :', member_data.get('Member_Type', '')])
            elif len(info_data) == 4:
                info_data.append(['', '', 'Member ID :', str(member_data['iMIS_ID'])])
            else:
                info_data.append(['', '', '', ''])
        
        info_table = Table(info_data, colWidths=[3*inch, 0.3*inch, 1.5*inch, 1.5*inch])
        info_table.setStyle(TableStyle([
            ('FONT', (0, 0), (0, -1), 'Helvetica', 9),
            ('FONT', (2, 0), (2, -1), 'Helvetica-Bold', 9),
            ('FONT', (3, 0), (3, -1), 'Helvetica', 9),
            ('ALIGN', (2, 0), (3, -1), 'RIGHT'),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ]))
        
        elements.append(info_table)
        elements.append(Spacer(1, 0.2*inch))
        
        # Title
        title_style = ParagraphStyle('Title', parent=styles['Normal'], fontSize=11,
                                     fontName='Helvetica-Bold', alignment=TA_CENTER, spaceAfter=10)
        title_text = "MEMBERSHIP ANNUAL FEES / COTISATION ANNUELLE"
        elements.append(Paragraph(title_text, title_style))
        
        period_text = "January 01, 2026 to/à December 31, 2026"
        elements.append(Paragraph(f'<para align=center>{period_text}</para>', styles['Normal']))
        elements.append(Spacer(1, 0.15*inch))
        
        # Fees table
        fees_data = [
            ['CUTA Membership Annual Fee/Adhésion annuelle ACTU', f'${fees_2026["Dues_2026"]:,.2f}']
        ]
        
        if fees_2026['Supplement_Fee_2026'] > 0:
            fees_data.append(['Supplement Fee/Frais supplémentaires', f'${fees_2026["Supplement_Fee_2026"]:,.2f}'])
        
        if fees_2026['OPTA_2026'] > 0:
            fees_data.append(['OPTA Fee/Frais OPTA', f'${fees_2026["OPTA_2026"]:,.2f}'])
        
        if fees_2026['Prairie_Chapter_2026'] > 0:
            fees_data.append(['Prairie Chapter Fee/Frais section Prairie', f'${fees_2026["Prairie_Chapter_2026"]:,.2f}'])
        
        fees_table = Table(fees_data, colWidths=[5*inch, 1.5*inch])
        fees_table.setStyle(TableStyle([
            ('FONT', (0, 0), (-1, -1), 'Helvetica', 10),
            ('ALIGN', (1, 0), (1, -1), 'RIGHT'),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('TOPPADDING', (0, 0), (-1, -1), 8),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ]))
        
        elements.append(fees_table)
        elements.append(Spacer(1, 0.3*inch))
        
        # Optional contributions
        optional_text = """
        <para align=center>
        <b><i>OPTIONAL CONTRIBUTIONS: Canadian Transit Heritage Foundation(CTHF)/ Youth Leaders 
        Summit (YLS)/ CONTRIBUTIONS OPTIONNELLES : Fondation canadienne du patrimoine des 
        transports (CTHF)/ Sommet des jeunes leaders (SJL)</i></b>
        </para>
        """
        elements.append(Paragraph(optional_text, styles['Normal']))
        elements.append(Spacer(1, 0.15*inch))
        
        # Summary of Charges
        summary_title = Paragraph('<b>Summary of Charges / Résumé des frais</b>', styles['Normal'])
        elements.append(summary_title)
        elements.append(Spacer(1, 0.1*inch))
        
        summary_data = [
            ['CUTA Membership Annual Fee/Adhésion annuelle ACTU', f'${fees_2026["Dues_2026"]:,.2f}']
        ]
        
        if fees_2026['Supplement_Fee_2026'] > 0:
            summary_data.append(['Supplement Fee/Frais supplémentaires', f'${fees_2026["Supplement_Fee_2026"]:,.2f}'])
        
        if fees_2026['OPTA_2026'] > 0:
            summary_data.append(['OPTA Fee/Frais OPTA', f'${fees_2026["OPTA_2026"]:,.2f}'])
        
        if fees_2026['Prairie_Chapter_2026'] > 0:
            summary_data.append(['Prairie Chapter/Section Prairie', f'${fees_2026["Prairie_Chapter_2026"]:,.2f}'])
        
        if fees_2026['GST_HST_2026'] > 0 or fees_2026['QST_2026'] > 0:
            summary_data.append(['', ''])
            summary_data.append(['Subtotal', f'${fees_2026["Subtotal_2026"]:,.2f}'])
        
        if fees_2026['GST_HST_2026'] > 0:
            summary_data.append([f'{fees_2026["Tax_Name"]}', f'${fees_2026["GST_HST_2026"]:,.2f}'])
        
        if fees_2026['QST_2026'] > 0:
            summary_data.append(['QST', f'${fees_2026["QST_2026"]:,.2f}'])
        
        summary_data.append(['', ''])
        summary_data.append(['<b>Total</b>', f'<b>${fees_2026["Total_2026"]:,.2f}</b>'])
        summary_data.append(['', ''])
        summary_data.append(['<b>Grand Total (CAD) / Total général (CAD) :</b>', f'<b>${fees_2026["Total_2026"]:,.2f}</b>'])
        
        summary_table_data = []
        for row in summary_data:
            summary_table_data.append([
                Paragraph(row[0], styles['Normal']),
                Paragraph(f'<para align=right>{row[1]}</para>', styles['Normal'])
            ])
        
        summary_table = Table(summary_table_data, colWidths=[5*inch, 1.5*inch])
        summary_table.setStyle(TableStyle([
            ('FONT', (0, 0), (-1, -1), 'Helvetica', 10),
            ('ALIGN', (1, 0), (1, -1), 'RIGHT'),
            ('LINEABOVE', (0, -3), (-1, -3), 1, colors.black),
            ('LINEABOVE', (0, -1), (-1, -1), 2, colors.black),
            ('TOPPADDING', (0, 0), (-1, -1), 4),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
        ]))
        
        elements.append(summary_table)
        elements.append(Spacer(1, 0.4*inch))
        
        # Footer
        footer_data = [
            ['Main Office / Bureau principal', 'Ottawa Office / Bureau d\'Ottawa'],
            [self.main_office, self.ottawa_office],
            [f'Telephone: {self.phone}', self.email]
        ]
        
        footer_table = Table(footer_data, colWidths=[3.25*inch, 3.25*inch])
        footer_table.setStyle(TableStyle([
            ('FONT', (0, 0), (-1, -1), 'Helvetica', 8),
            ('FONT', (0, 0), (-1, 0), 'Helvetica-Bold', 8),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ]))
        
        elements.append(footer_table)
        
        doc.build(elements)
        print(f"Invoice generated: {output_path}")
    
    def export_2026_fees_to_excel(self, members_with_fees, output_path):
        """Export all calculated 2026 fees to Excel"""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "2026 Fee Calculations"
        
        headers = [
            'iMIS ID', 'Organization', 'Primary Contact', 'Member Type', 'Province',
            'Dues 2025', 'Dues 2026', 'Dues Increase (3%)',
            'Supplement 2025', 'Supplement 2026', 'Change',
            'OPTA 2025', 'OPTA 2026', 'Change',
            'Prairie 2025', 'Prairie 2026', 'Change',
            'Subtotal 2025', 'Subtotal 2026',
            'Tax Name', 'Tax 2025', 'Tax 2026',
            'QST 2025', 'QST 2026',
            'Total 2025', 'Total 2026', 'Total Increase'
        ]
        
        ws.append(headers)
        
        for member, fees in members_with_fees:
            subtotal_2025 = (member['Dues_2025'] + member['Supplement_Fee_2025'] + 
                           member['OPTA_2025'] + member['Prairie_Chapter_2025'])
            
            row = [
                member['iMIS_ID'],
                member['Organization'],
                member.get('Primary_Contact', ''),
                member.get('Member_Type', ''),
                member.get('Province', ''),
                member['Dues_2025'],
                fees['Dues_2026'],
                fees['Dues_2026'] - member['Dues_2025'],
                member['Supplement_Fee_2025'],
                fees['Supplement_Fee_2026'],
                fees['Supplement_Fee_2026'] - member['Supplement_Fee_2025'],
                member['OPTA_2025'],
                fees['OPTA_2026'],
                fees['OPTA_2026'] - member['OPTA_2025'],
                member['Prairie_Chapter_2025'],
                fees['Prairie_Chapter_2026'],
                fees['Prairie_Chapter_2026'] - member['Prairie_Chapter_2025'],
                subtotal_2025,
                fees['Subtotal_2026'],
                fees['Tax_Name'],
                member['Taxes_2025'],
                fees['GST_HST_2026'],
                member['QST_2025'],
                fees['QST_2026'],
                member['Total_2025'],
                fees['Total_2026'],
                fees['Total_2026'] - member['Total_2025']
            ]
            ws.append(row)
        
        # Format currency
        for row in range(2, ws.max_row + 1):
            for col in [6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 21, 22, 23, 24, 25, 26, 27]:
                ws.cell(row=row, column=col).number_format = '$#,##0.00'
        
        # Bold headers
        for cell in ws[1]:
            cell.font = openpyxl.styles.Font(bold=True)
            cell.fill = openpyxl.styles.PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = openpyxl.styles.Font(bold=True, color="FFFFFF")
        
        wb.save(output_path)
        print(f"2026 fee calculations exported to: {output_path}")


def process_all_files(input_files, output_dir="cuta_invoices_2026"):
    """Process multiple Excel files and generate CUTA-style invoices"""
    
    generator = CUTAInvoiceGenerator()
    os.makedirs(output_dir, exist_ok=True)
    
    all_members_with_fees = []
    
    for input_file in input_files:
        if not os.path.exists(input_file):
            print(f"Warning: File not found: {input_file}")
            continue
        
        print(f"\n{'='*70}")
        print(f"Processing: {input_file}")
        print('='*70)
        
        members = generator.read_excel_file(input_file)
        
        for i, member in enumerate(members, 1):
            fees_2026 = generator.calculate_2026_fees(member)
            all_members_with_fees.append((member, fees_2026))
            
            org_name = member['Organization'] or f"Member_{member['iMIS_ID']}"
            safe_name = "".join(c for c in org_name if c.isalnum() or c in (' ', '-', '_')).strip()
            safe_name = safe_name.replace(' ', '_')[:50]
            
            output_filename = f"{safe_name}_Invoice_2026_{member['iMIS_ID']}.pdf"
            output_path = os.path.join(output_dir, output_filename)
            
            generator.generate_invoice_pdf(member, fees_2026, output_path)
            
            if i % 10 == 0:
                print(f"Generated {i}/{len(members)} invoices...")
    
    excel_output = os.path.join(output_dir, "CUTA_2026_Fee_Calculations_Summary.xlsx")
    generator.export_2026_fees_to_excel(all_members_with_fees, excel_output)
    
    print(f"\n{'='*70}")
    print(f"COMPLETE!")
    print(f"{'='*70}")
    print(f"Total invoices generated: {len(all_members_with_fees)}")
    print(f"Output directory: {output_dir}")
    
    return len(all_members_with_fees)


if __name__ == "__main__":
    if len(sys.argv) > 1:
        input_files = sys.argv[1:]
        process_all_files(input_files)
    else:
        print("Usage: python cuta_invoice_generator.py <excel_file1> [excel_file2] ...")