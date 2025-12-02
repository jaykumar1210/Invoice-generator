"""
Invoice Generator for 2026 - Automatic Fee Increase Calculator
Template modeled on the 3Degrees Group annual dues reminder business invoice.
"""

import os
import sys
from datetime import datetime

import openpyxl
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_RIGHT
from reportlab.lib.pagesizes import letter
from reportlab.lib.units import inch
from reportlab.platypus import (
    SimpleDocTemplate,
    Table,
    TableStyle,
    Paragraph,
    Spacer,
    Image,
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

import config


class InvoiceGenerator:
    def __init__(
        self,
        company_name: str,
        company_address: str,
        company_city: str,
        company_phone: str,
        company_email: str,
        logo_path: str | None = None,
        company_website: str | None = None,
        fee_increase_percent: float | None = None,
    ) -> None:
        self.company_name = company_name
        self.company_address = company_address
        self.company_city = company_city
        self.company_phone = company_phone
        self.company_email = company_email
        self.company_website = company_website or getattr(config, "COMPANY_WEBSITE", "")
        self.logo_path = logo_path
        self.fee_increase_percent = (
            fee_increase_percent
            if fee_increase_percent is not None
            else getattr(config, "FEE_INCREASE_PERCENT", 3.0)
        )

        self.invoice_prefix = getattr(config, "INVOICE_PREFIX", "INV-2026-")
        self.payment_due_date = getattr(
            config, "PAYMENT_DUE_DATE", "December 31, 2026"
        )
        self.membership_period = getattr(config, "MEMBERSHIP_PERIOD", "2026")

        self.styles = getSampleStyleSheet()
        self.styles.add(
            ParagraphStyle(
                name="Right",
                parent=self.styles["Normal"],
                alignment=TA_RIGHT,
            )
        )
        self.styles.add(
            ParagraphStyle(
                name="Center",
                parent=self.styles["Normal"],
                alignment=TA_CENTER,
            )
        )
        self.styles.add(
            ParagraphStyle(
                name="Small",
                parent=self.styles["Normal"],
                fontSize=8,
                leading=10,
            )
        )

    # ------------------------------------------------------------------
    # Excel reading
    # ------------------------------------------------------------------
    def read_excel_file(self, file_path: str) -> list[dict]:
        """
        Read the payment tracking Excel file and extract member data,
        including Primary Contact when available.
        """
        wb = openpyxl.load_workbook(file_path, data_only=True)

        target_ws = None
        header_row = None

        # Prefer a sheet that has "Primary Contact" in its header
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows = ws.iter_rows(values_only=True)
            try:
                first_row = next(rows)
            except StopIteration:
                continue

            headers_clean = [
                (str(v).strip() if v is not None else "") for v in first_row
            ]
            if "Primary Contact" in headers_clean:
                target_ws = ws
                header_row = headers_clean
                break

        # Fallback: first sheet if no Primary Contact sheet is found
        if target_ws is None:
            target_ws = wb[wb.sheetnames[0]]
            rows = target_ws.iter_rows(values_only=True)
            try:
                first_row = next(rows)
            except StopIteration:
                wb.close()
                return []

            header_row = [(str(v).strip() if v is not None else "") for v in first_row]
        else:
            rows = target_ws.iter_rows(values_only=True)
            # Skip header row since we already read it
            next(rows)

        header_index = {name: idx for idx, name in enumerate(header_row) if name}

        members: list[dict] = []

        def get_value(row, name, default=None):
            idx = header_index.get(name)
            if idx is None or idx >= len(row):
                return default
            return row[idx]

        def get_float(row, names):
            """
            Safely parse numeric values, handling commas like '10,560'.
            Returns 0.0 if missing or invalid.
            """
            for name in names:
                idx = header_index.get(name)
                if idx is not None and idx < len(row):
                    val = row[idx]
                    if val in (None, ""):
                        return 0.0
                    try:
                        val_str = str(val).replace(",", "").strip()
                        return float(val_str)
                    except Exception:
                        return 0.0
            return 0.0

        for row in rows:
            # skip completely empty rows
            if all((c is None or (isinstance(c, str) and not c.strip())) for c in row):
                continue

            imis_id = get_value(row, "iMIS ID") or get_value(row, "iMIS_ID")
            if imis_id is None:
                continue

            member_data: dict = {
                "iMIS_ID": imis_id,
                "Organization": get_value(row, "Organization"),
                "Full_Name": get_value(row, "Full Name")
                or get_value(row, "Primary Contact"),
                "Primary_Contact": get_value(row, "Primary Contact"),
                "Primary_Email": get_value(row, "Primary Email")
                or get_value(row, "Email"),

                # Address-related fields
                "Address_1": (
                    get_value(row, "Address 1")
                    or get_value(row, "Address1")
                    or get_value(row, "Address Line 1")
                    or get_value(row, "Address")
                ),
                "Address_2": (
                    get_value(row, "Address 2")
                    or get_value(row, "Address2")
                    or get_value(row, "Address Line 2")
                ),
                "City": get_value(row, "City"),
                "Province": get_value(row, "Province/State")
                or get_value(row, "Province"),
                "Postal_Code": (
                    get_value(row, "Postal Code")
                    or get_value(row, "PostalCode")
                    or get_value(row, "ZIP")
                    or get_value(row, "Zip Code")
                ),
                "Country": get_value(row, "Country"),

                "Description": get_value(row, "Description"),
                "Member_Type": get_value(row, "Member type code")
                or get_value(row, "Member Type"),
                "Join_Date": get_value(row, "Join Date"),
                "Paid_Through": get_value(row, "Paid Through"),

                # 2025 monetary columns
                "Dues_2025": get_float(row, [" Dues ", "Dues"]),
                "Supplement_Fee_2025": get_float(
                    row, [" Supplement fee ", "Supplement fee"]
                ),
                "OPTA_2025": get_float(row, [" OPTA ", "OPTA"]),
                "Prairie_Chapter_2025": get_float(
                    row,
                    [
                        "Prairie Chaper billed",
                        "Prairie Chapter billed",
                        "Prairie Chaper",  # matches stripped header " Prairie Chaper "
                    ],
                ),
                "CTHF_2025": get_float(row, [" CTHF ", "CTHF"]),
                "YLS_2025": get_float(row, [" YLS ", "YLS"]),
                "Taxes_2025": get_float(row, [" Taxes ", "Taxes"]),
                "QST_2025": get_float(row, [" QST ", "QST"]),
                "Total_2025": get_float(row, [" Total ", "Total"]),
                "Paid": get_value(row, "Paid") or get_value(row, "Paid "),
                "Comments": get_value(row, "Comments"),
            }

            members.append(member_data)

        wb.close()
        return members

    # ------------------------------------------------------------------
    # Fee calculation
    # ------------------------------------------------------------------
    def calculate_2026_fees(self, member_data: dict) -> dict:
        """
        Calculate 2026 fees:
        - Apply the configured increase ONLY to the base dues.
        - Keep other fees at their 2025 amounts (including Prairie, CTHF, YLS).
        - Calculate tax based on Province/State, only for Canadian provinces.
        - Non-Canadian records get 0 tax.
        """
        increase_factor = 1.0 + (self.fee_increase_percent / 100.0)

        # 2025 base amounts
        dues_2025 = float(member_data.get("Dues_2025", 0.0) or 0.0)
        supplement_2025 = float(member_data.get("Supplement_Fee_2025", 0.0) or 0.0)
        opta_2025 = float(member_data.get("OPTA_2025", 0.0) or 0.0)
        prairie_2025 = float(member_data.get("Prairie_Chapter_2025", 0.0) or 0.0)
        cthf_2025 = float(member_data.get("CTHF_2025", 0.0) or 0.0)
        yls_2025 = float(member_data.get("YLS_2025", 0.0) or 0.0)

        # 2026: increase ONLY the dues
        dues_2026 = round(dues_2025 * increase_factor, 2)
        supplement_2026 = round(supplement_2025, 2)
        opta_2026 = round(opta_2025, 2)
        prairie_2026 = round(prairie_2025, 2)
        cthf_2026 = round(cthf_2025, 2)
        yls_2026 = round(yls_2025, 2)

        subtotal_2026 = (
            dues_2026
            + supplement_2026
            + opta_2026
            + prairie_2026
            + cthf_2026
            + yls_2026
        )

        # ------------------------------------------------------------------
        # Tax calculation based on Province/State
        # ------------------------------------------------------------------
        province_raw = (
            member_data.get("Province")
            or member_data.get("Province/State")
            or ""
        )
        province = str(province_raw).strip().upper()

        # Recognized Canadian province/territory codes
        canadian_codes = {
            "AB", "BC", "MB", "NB", "NL",
            "NS", "NT", "NU", "ON", "PE",
            "QC", "SK", "YT",
        }

        # Default: no tax
        tax_rate = 0.0
        qst_rate = 0.0

        if province in canadian_codes:
            # HST provinces – combined rate in Taxes only
            hst_rates = {
                "ON": 0.13,
                "NB": 0.15,
                "NL": 0.15,
                "NS": 0.15,
                "PE": 0.15,
            }

            if province in hst_rates:
                tax_rate = hst_rates[province]
                qst_rate = 0.0
            elif province == "QC":
                # Quebec: GST + QST
                tax_rate = 0.05      # GST
                qst_rate = 0.09975   # QST
            else:
                # Other Canadian provinces/territories: GST only
                tax_rate = 0.05
                qst_rate = 0.0
        else:
            # Non-Canadian → no tax
            tax_rate = 0.0
            qst_rate = 0.0

        taxes_2026 = round(subtotal_2026 * tax_rate, 2)
        qst_2026 = round(subtotal_2026 * qst_rate, 2)
        total_2026 = subtotal_2026 + taxes_2026 + qst_2026

        return {
            "Dues_2026": dues_2026,
            "Supplement_Fee_2026": supplement_2026,
            "OPTA_2026": opta_2026,
            "Prairie_Chapter_2026": prairie_2026,
            "CTHF_2026": cthf_2026,
            "YLS_2026": yls_2026,
            "Subtotal_2026": round(subtotal_2026, 2),
            "Taxes_2026": taxes_2026,
            "QST_2026": qst_2026,
            "Total_2026": round(total_2026, 2),
        }

    # ------------------------------------------------------------------
    # Helper: horizontal rule
    # ------------------------------------------------------------------
    @staticmethod
    def _horizontal_rule(width=6.5 * inch, thickness=1):
        t = Table([[""]], colWidths=[width])
        t.setStyle(
            TableStyle(
                [
                    ("LINEABOVE", (0, 0), (-1, -1), thickness, colors.black),
                ]
            )
        )
        return t

    # ------------------------------------------------------------------
    # Company header (logo centered only)
    # ------------------------------------------------------------------
    def _build_header(self):
        story = []

        # Centered logo if available
        if self.logo_path and os.path.exists(self.logo_path):
            try:
                img = Image(self.logo_path, width=2.3 * inch, height=1 * inch)
                img.hAlign = "CENTER"
                story.append(img)
                story.append(Spacer(1, 0.20 * inch))
            except Exception:
                story.append(Spacer(1, 0.20 * inch))
        else:
            story.append(Spacer(1, 0.20 * inch))

        return story

    # ------------------------------------------------------------------
    # Invoice PDF generation – layout mirroring sample invoice
    # ------------------------------------------------------------------
    def generate_invoice_pdf(
        self,
        member_data: dict,
        fees_2026: dict,
        output_path: str,
        invoice_number: str | None = None,
        invoice_date: str | None = None,
    ) -> None:
        """
        Generate a single invoice PDF for a member using a template
        similar to the 3Degrees/CUTA sample invoice.
        """
        os.makedirs(os.path.dirname(output_path), exist_ok=True)

        if invoice_date is None:
            invoice_date = datetime.today().strftime("%b %d, %Y")

        # Legacy-style invoice number "YEAR - MemberID"
        member_id = member_data.get("iMIS_ID", "")
        display_invoice_no = f"{self.membership_period} - {member_id}"

        doc = SimpleDocTemplate(
            output_path,
            pagesize=letter,
            rightMargin=36,
            leftMargin=36,
            topMargin=36,
            bottomMargin=36,
        )
        story = []

        # Company header at top (centered logo)
        story.extend(self._build_header())

        # ------------------------------------------------------------------
        # Top: Left = member address-style block, Right = meta table
        # ------------------------------------------------------------------
        primary_contact = (
            member_data.get("Primary_Contact")
            or member_data.get("Full_Name")
            or ""
        )
        org = member_data.get("Organization") or ""

        addr1 = member_data.get("Address_1") or ""
        addr2 = member_data.get("Address_2") or ""
        city = member_data.get("City") or ""
        province = member_data.get("Province") or ""
        postal = member_data.get("Postal_Code") or ""
        country = member_data.get("Country") or ""

        # Left block – typical mailing address style
        left_lines: list[str] = []

        if primary_contact:
            left_lines.append(primary_contact)
        if org:
            left_lines.append(org)
        if addr1:
            left_lines.append(addr1)
        if addr2:
            left_lines.append(addr2)

        city_line_parts = [p for p in (city, province, postal) if p]
        if city_line_parts:
            left_lines.append(", ".join(city_line_parts))

        if country:
            left_lines.append(country)

        left_para = Paragraph("<br/>".join(left_lines), self.styles["Normal"])

        # Right meta table
        member_type = member_data.get("Member_Type") or "N/A"
        meta_rows = [
            ["Date Printed :", invoice_date],
            ["Invoice # / no de facture :", display_invoice_no],
            ["Year :", self.membership_period],
            ["Member Type :", member_type],
            ["Member ID :", str(member_id)],
        ]
        right_table = Table(meta_rows, colWidths=[2.3 * inch, 1.8 * inch])
        right_table.setStyle(
            TableStyle(
                [
                    ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                ]
            )
        )

        top_table = Table(
            [[left_para, right_table]],
            colWidths=[3.5 * inch, 3.0 * inch],
        )
        top_table.setStyle(
            TableStyle(
                [
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]
            )
        )
        story.append(top_table)

        # ------------------------------------------------------------------
        # MEMBERSHIP ANNUAL FEES section
        # ------------------------------------------------------------------
        story.append(self._horizontal_rule())
        story.append(
            Paragraph(
                "<b>MEMBERSHIP ANNUAL FEES / COTISATION ANNUELLE</b>",
                self.styles["Center"],
            )
        )

        period_line = (
            f"January 01, {self.membership_period} to/à "
            f"December 31, {self.membership_period}"
        )
        story.append(Paragraph(period_line, self.styles["Center"]))
        story.append(Spacer(1, 0.06 * inch))
        story.append(self._horizontal_rule())
        story.append(Spacer(1, 0.18 * inch))

        # Use TOTAL 2026 as the membership annual fee amount
        fee_amount = fees_2026.get("Total_2026", 0.0)

        fee_row = [
            Paragraph(
                "CUTA Membership Annual Fee/Adhésion annuelle ACTU",
                self.styles["Normal"],
            ),
            Paragraph(f"${fee_amount:,.2f}", self.styles["Right"]),
        ]
        fee_table = Table([fee_row], colWidths=[4.9 * inch, 1.9 * inch])
        fee_table.setStyle(
            TableStyle(
                [
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ]
            )
        )
        story.append(fee_table)
        story.append(Spacer(1, 0.30 * inch))

        # ------------------------------------------------------------------
        # Optional contributions text block (CTHF and Youth Leaders Summit)
        # ------------------------------------------------------------------
        story.append(
            Paragraph(
                "<b>OPTIONAL CONTRIBUTIONS: Canadian Transit Heritage "
                "Foundation(CTHF) Youth Leaders Summit (YLS)/ "
                "CONTRIBUTIONS OPTIONNELLES : Fondation canadienne du "
                "patrimoine des transports (CTHF)/ Sommet des jeunes "
                "leaders (SJL)</b>",
                self.styles["Center"],
            )
        )
        story.append(Spacer(1, 0.18 * inch))

        story.append(
            Paragraph(
                "☐ I would like to join the Canadian Transit Heritage Foundation/"
                "Je suis intéressé(e) à rejoindre le CTHF",
                self.styles["Normal"],
            )
        )
        story.append(
            Paragraph(
                "<b>Business Member/Membre d’affaire</b> $135.00",
                self.styles["Normal"],
            )
        )
        story.append(Spacer(1, 0.18 * inch))

        story.append(
            Paragraph(
                "I would like to contribute to the Youth Leaders Summit "
                f"Montreal {self.membership_period} / "
                "J'aimerais contribuer au Sommet des Jeunes Leaders Montréal "
                f"{self.membership_period}:",
                self.styles["Normal"],
            )
        )
        story.append(Spacer(1, 0.10 * inch))
        story.append(Paragraph("☐ $3,000.00", self.styles["Normal"]))
        story.append(Paragraph("☐ $5,000.00", self.styles["Normal"]))
        story.append(Paragraph("☐ $10,000.00", self.styles["Normal"]))
        story.append(
            Paragraph(
                "☐ Other/Autre (Refer note below/Voir note ci-dessous)",
                self.styles["Normal"],
            )
        )
        story.append(Spacer(1, 0.14 * inch))

        story.append(
            Paragraph(
                "If you choose any of the above boxes, kindly contact "
                "membership@cutaactu.ca so we can send you an updated invoice / "
                "Si vous cochez l'une des cases ci-dessus, veuillez contacter "
                "membership@cutaactu.ca afin que nous puissions vous envoyer "
                "une facture mise à jour.",
                self.styles["Center"],
            )
        )
        story.append(Spacer(1, 0.25 * inch))

        # ------------------------------------------------------------------
        # Summary of Charges section – detailed price / tax / total
        # ------------------------------------------------------------------
        story.append(
            Paragraph(
                "<b>Summary of Charges / Résumé des frais</b>",
                self.styles["Normal"],
            )
        )
        story.append(Spacer(1, 0.12 * inch))

        # Extract components from fees_2026
        dues_2026 = fees_2026.get("Dues_2026", 0.0)
        supplement_2026 = fees_2026.get("Supplement_Fee_2026", 0.0)
        opta_2026 = fees_2026.get("OPTA_2026", 0.0)
        prairie_2026 = fees_2026.get("Prairie_Chapter_2026", 0.0)
        cthf_2026 = fees_2026.get("CTHF_2026", 0.0)
        yls_2026 = fees_2026.get("YLS_2026", 0.0)
        subtotal_2026 = fees_2026.get("Subtotal_2026", 0.0)
        taxes_2026 = fees_2026.get("Taxes_2026", 0.0)
        qst_2026 = fees_2026.get("QST_2026", 0.0)
        total_2026 = fees_2026.get("Total_2026", 0.0)

        summary_rows = []

        # Membership components
        if dues_2026:
            summary_rows.append(
                [
                    "Membership Dues / Cotisation de membre",
                    f"${dues_2026:,.2f}",
                ]
            )
        if supplement_2026:
            summary_rows.append(
                [
                    "Supplement Fee / Frais supplémentaires",
                    f"${supplement_2026:,.2f}",
                ]
            )
        if opta_2026:
            summary_rows.append(
                [
                    "OPTA Fee / Frais OPTA",
                    f"${opta_2026:,.2f}",
                ]
            )
        if prairie_2026:
            summary_rows.append(
                [
                    "Prairie Chapter Fee / Frais section Prairie",
                    f"${prairie_2026:,.2f}",
                ]
            )
        if cthf_2026:
            summary_rows.append(
                [
                    "CTHF Contribution / Contribution CTHF",
                    f"${cthf_2026:,.2f}",
                ]
            )
        if yls_2026:
            summary_rows.append(
                [
                    "Youth Leaders Summit / Sommet des jeunes leaders",
                    f"${yls_2026:,.2f}",
                ]
            )

        # Blank line before totals
        if summary_rows:
            summary_rows.append(["", ""])

        # Subtotal
        summary_rows.append(
            [
                "Subtotal / Sous-total",
                f"${subtotal_2026:,.2f}",
            ]
        )

        # Taxes
        if taxes_2026:
            summary_rows.append(
                [
                    "HST/GST / TPS-TVH",
                    f"${taxes_2026:,.2f}",
                ]
            )
        if qst_2026:
            summary_rows.append(
                [
                    "QST / TVQ",
                    f"${qst_2026:,.2f}",
                ]
            )

        # Blank line before grand total
        summary_rows.append(["", ""])

        # Grand Total
        summary_rows.append(
            [
                "Grand Total (CAD) / Total général (CAD)",
                f"${total_2026:,.2f}",
            ]
        )

        summary_table = Table(summary_rows, colWidths=[4.3 * inch, 2.1 * inch])
        summary_table.setStyle(
            TableStyle(
                [
                    ("ALIGN", (0, 0), (0, -1), "LEFT"),
                    ("ALIGN", (1, 0), (1, -1), "RIGHT"),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                ]
            )
        )
        story.append(summary_table)

        story.append(self._horizontal_rule())

        # ------------------------------------------------------------------
        # Footer – main office (left) and Ottawa office (right)
        # ------------------------------------------------------------------
        main_lines = [
            "<b>Main Office / Bureau principal</b>",
            "Suite 1401, 55 York Street, Toronto, ON Canada M5J",
            "Telephone: (416) 365-9800  membership@cutaactu.ca",
        ]
        ott_lines = [
            "<b>Ottawa Office / Bureau d’Ottawa</b>",
            "Suite 200, 440 Laurier Avenue West, Ottawa ON Canada K1R",
            "",
        ]

        main_para = Paragraph("<br/>".join(main_lines), self.styles["Small"])
        ott_para = Paragraph("<br/>".join(ott_lines), self.styles["Small"])

        footer_table = Table(
            [[main_para, ott_para]],
            colWidths=[3.25 * inch, 3.25 * inch],
        )
        footer_table.setStyle(
            TableStyle(
                [
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]
            )
        )
        story.append(footer_table)

        # Build PDF
        doc.build(story)

    # ------------------------------------------------------------------
    # Helper for safe filenames
    # ------------------------------------------------------------------
    @staticmethod
    def build_filename(member_data: dict) -> str:
        org = member_data.get("Organization") or ""
        name = member_data.get("Full_Name") or ""
        ident = str(member_data.get("iMIS_ID", "")).strip()

        base = org or name or f"Member_{ident}" or "invoice"
        safe = "".join(c for c in base if c.isalnum() or c in (" ", "-", "_")).strip()
        safe = safe.replace(" ", "_")
        return f"{safe}_Invoice_2026.pdf"


# ----------------------------------------------------------------------
# Batch processing
# ----------------------------------------------------------------------
def process_all_files(
    input_files: list[str],
    output_dir: str,
    fee_increase_percent: float | None = None,
    log_callback=None,
) -> None:
    """
    Process a list of Excel files and generate invoices for all members.
    Also creates a summary Excel file with updated 2026 calculations.
    """
    if not input_files:
        return

    os.makedirs(output_dir, exist_ok=True)

    company_config = {
        "company_name": getattr(config, "COMPANY_NAME", "Your Organization"),
        "company_address": getattr(config, "COMPANY_ADDRESS", ""),
        "company_city": getattr(config, "COMPANY_CITY", ""),
        "company_phone": getattr(config, "COMPANY_PHONE", ""),
        "company_email": getattr(config, "COMPANY_EMAIL", ""),
        "company_website": getattr(config, "COMPANY_WEBSITE", ""),
        "logo_path": getattr(config, "LOGO_PATH", None),
    }

    generator = InvoiceGenerator(
        company_name=company_config["company_name"],
        company_address=company_config["company_address"],
        company_city=company_config["company_city"],
        company_phone=company_config["company_phone"],
        company_email=company_config["company_email"],
        logo_path=company_config["logo_path"],
        company_website=company_config["company_website"],
        fee_increase_percent=fee_increase_percent,
    )

    def log(msg: str):
        if log_callback:
            log_callback(msg)
        else:
            print(msg)

    # Collect data for summary Excel
    summary_rows: list[list] = []

    for file_path in input_files:
        filename = os.path.basename(file_path)
        log(f"Reading Excel file: {filename}")
        try:
            members = generator.read_excel_file(file_path)
        except Exception as e:
            log(f"ERROR reading {filename}: {e}")
            continue

        if not members:
            log(f"No valid members found in {filename}")
            continue

        log(f"Found {len(members)} members in {filename}")

        for idx, member in enumerate(members, start=1):
            try:
                fees_2026 = generator.calculate_2026_fees(member)
                invoice_path = os.path.join(output_dir, generator.build_filename(member))
                generator.generate_invoice_pdf(
                    member,
                    fees_2026,
                    invoice_path,
                )
                log(
                    f"Created invoice {idx} for member {member.get('iMIS_ID')} -> "
                    f"{os.path.basename(invoice_path)}"
                )

                # Build a summary row for Excel
                summary_rows.append(
                    [
                        member.get("iMIS_ID"),
                        member.get("Organization"),
                        member.get("Primary_Contact")
                        or member.get("Full_Name"),
                        member.get("Primary_Email"),
                        member.get("Member_Type"),
                        member.get("Province"),
                        member.get("Country"),
                        member.get("Dues_2025"),
                        member.get("Supplement_Fee_2025"),
                        member.get("OPTA_2025"),
                        member.get("Prairie_Chapter_2025"),
                        member.get("CTHF_2025"),
                        member.get("YLS_2025"),
                        member.get("Taxes_2025"),
                        member.get("QST_2025"),
                        member.get("Total_2025"),
                        fees_2026.get("Dues_2026"),
                        fees_2026.get("Supplement_Fee_2026"),
                        fees_2026.get("OPTA_2026"),
                        fees_2026.get("Prairie_Chapter_2026"),
                        fees_2026.get("CTHF_2026"),
                        fees_2026.get("YLS_2026"),
                        fees_2026.get("Subtotal_2026"),
                        fees_2026.get("Taxes_2026"),
                        fees_2026.get("QST_2026"),
                        fees_2026.get("Total_2026"),
                    ]
                )

            except Exception as e:
                log(
                    f"ERROR creating invoice for member {member.get('iMIS_ID')}: {e}"
                )

    # After processing all members from all files, write summary Excel
    if summary_rows:
        summary_wb = openpyxl.Workbook()
        ws = summary_wb.active
        ws.title = "Invoices_2026"

        headers = [
            "iMIS_ID",
            "Organization",
            "Primary_Contact",
            "Primary_Email",
            "Member_Type",
            "Province",
            "Country",
            "Dues_2025",
            "Supplement_Fee_2025",
            "OPTA_2025",
            "Prairie_Chapter_2025",
            "CTHF_2025",
            "YLS_2025",
            "Taxes_2025",
            "QST_2025",
            "Total_2025",
            "Dues_2026",
            "Supplement_Fee_2026",
            "OPTA_2026",
            "Prairie_Chapter_2026",
            "CTHF_2026",
            "YLS_2026",
            "Subtotal_2026",
            "Taxes_2026",
            "QST_2026",
            "Total_2026",
        ]

        ws.append(headers)
        for row in summary_rows:
            ws.append(row)

        summary_path = os.path.join(output_dir, "invoices_2026_summary.xlsx")
        summary_wb.save(summary_path)
        log(f"Summary Excel generated: {summary_path}")


if __name__ == "__main__":
    print("Invoice Generator - 2026 with automatic fee increase")
    print("=" * 60)

    if len(sys.argv) > 1:
        excel_files = [
            arg for arg in sys.argv[1:] if arg.lower().endswith((".xlsx", ".xlsm"))
        ]
        if not excel_files:
            print("No Excel files provided.")
            sys.exit(1)
        default_output = os.path.join(os.getcwd(), "invoices_2026")
        process_all_files(excel_files, default_output)
        print(f"Invoices generated in: {default_output}")
    else:
        print("Usage: python cuta_invoice_generator.py <excel_file1> [excel_file2] ...")
