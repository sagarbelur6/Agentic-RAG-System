import os
import random
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np
from fpdf import FPDF
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference, PieChart
from datetime import datetime, timedelta
from io import BytesIO

OUTPUT_DIR = "dataset"
os.makedirs(OUTPUT_DIR, exist_ok=True)

ENTITIES = [
    ("ENT-001", "GlobalTech Solutions Inc.", "Technology", "New York"),
    ("ENT-002", "AlphaWave Communications", "Telecommunications", "San Francisco"),
    ("ENT-003", "NovaCrest Financial Services", "Finance", "Chicago"),
    ("ENT-004", "Meridian Healthcare Group", "Healthcare", "Boston"),
    ("ENT-005", "TerraVolt Energy Corp.", "Energy", "Houston"),
    ("ENT-006", "Pinnacle Logistics Ltd.", "Logistics", "Atlanta"),
    ("ENT-007", "CyberNest Security", "Cybersecurity", "Washington D.C."),
    ("ENT-008", "AquaPure Systems", "Environmental", "Denver"),
]

POLICIES = [
    ("POL-101", "Data Privacy & Protection Policy", "All entities must encrypt PII data at rest and in transit. Annual privacy impact assessments required. Breach notification within 72 hours."),
    ("POL-102", "Anti-Money Laundering (AML) Policy", "All financial transactions above $10,000 must be reported. Customer due diligence (CDD) required for new accounts. Suspicious activity reports (SAR) within 30 days."),
    ("POL-103", "Employee Training & Certification Policy", "All employees must complete annual compliance training. Certifications must be renewed before expiration. Minimum 40 hours of training per year."),
    ("POL-104", "Vendor Risk Management Policy", "All vendors must undergo risk assessment before onboarding. Annual reviews required for Tier-1 vendors. Contracts must include data protection clauses."),
    ("POL-105", "Environmental Compliance Policy", "Emissions must not exceed EPA threshold limits. Quarterly environmental impact reports required. Waste disposal must follow federal and state guidelines."),
    ("POL-106", "Financial Reporting Standards Policy", "Quarterly financial reports must be submitted within 45 days of quarter end. All reports must follow GAAP standards. Material discrepancies above 5% must be flagged."),
    ("POL-107", "Workplace Safety Policy", "OSHA compliance mandatory. Incident reporting within 24 hours. Annual safety audits required. PPE standards must be maintained."),
    ("POL-108", "Information Security Policy", "Multi-factor authentication required for all systems. Security audits quarterly. Penetration testing annually. Incident response plan must be documented and tested."),
]


# ============================================================
# PDF 1: Annual Compliance Report 2024
# ============================================================
def create_compliance_report_pdf():
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)

    # Title Page
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 28)
    pdf.ln(60)
    pdf.cell(0, 15, "Annual Compliance Report", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 18)
    pdf.cell(0, 12, "Fiscal Year 2024", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(10)
    pdf.set_font("Helvetica", "", 14)
    pdf.cell(0, 10, "GlobalTech Solutions Inc.", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 10, "Prepared by: Office of Compliance & Risk Management", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 10, "Date: December 15, 2024", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 10, "Classification: CONFIDENTIAL", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(30)
    pdf.set_font("Helvetica", "I", 10)
    pdf.cell(0, 8, "This document contains proprietary and confidential information.", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 8, "Unauthorized distribution is strictly prohibited.", align="C", new_x="LMARGIN", new_y="NEXT")

    # Table of Contents
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 20)
    pdf.cell(0, 12, "Table of Contents", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(5)
    toc = [
        ("1. Executive Summary", 3),
        ("2. Scope and Methodology", 4),
        ("3. Entity-wise Compliance Assessment", 5),
        ("4. Policy Violation Summary", 8),
        ("5. Data Privacy Compliance", 9),
        ("6. Financial Compliance Findings", 10),
        ("7. Environmental Compliance", 11),
        ("8. Risk Assessment Matrix", 12),
        ("9. Corrective Action Plans", 13),
        ("10. Recommendations", 14),
        ("Appendix A: Detailed Violation Log", 15),
        ("Appendix B: Statistical Analysis", 16),
    ]
    pdf.set_font("Helvetica", "", 12)
    for item, page in toc:
        pdf.cell(0, 8, f"{item} {'.' * (60 - len(item))} {page}", new_x="LMARGIN", new_y="NEXT")

    # Section 1: Executive Summary
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, "1. Executive Summary", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 11)
    exec_summary = """This Annual Compliance Report presents a comprehensive assessment of compliance adherence across all eight entities operating under GlobalTech Solutions Inc. for the fiscal year ending December 31, 2024.

During the review period, the compliance team conducted 47 audits, reviewed 1,283 documents, and interviewed 156 key personnel across all entities. The assessment covered eight major policy domains including data privacy, anti-money laundering, employee training, vendor management, environmental compliance, financial reporting, workplace safety, and information security.

Key Findings:
Overall compliance rate stands at 73.8%, a decline from 81.2% in FY 2023. Three entities (NovaCrest Financial Services, TerraVolt Energy Corp., and Pinnacle Logistics Ltd.) are categorized as HIGH RISK due to multiple critical violations. A total of 142 compliance violations were identified, of which 38 are classified as CRITICAL, 57 as MAJOR, and 47 as MINOR.

The most concerning area is Data Privacy compliance, where four out of eight entities failed to meet encryption standards mandated by POL-101. NovaCrest Financial Services had 23 AML-related violations, the highest among all entities. Employee training compliance dropped to 68%, with 312 employees having expired certifications.

Financial Impact:
Estimated potential regulatory fines: $4.7 million. Remediation costs (estimated): $2.1 million. Three entities received formal regulatory warnings from oversight bodies during Q3 2024.

The compliance team recommends immediate executive attention to the critical findings outlined in this report, particularly regarding NovaCrest Financial Services (ENT-003) and TerraVolt Energy Corp. (ENT-005), which face imminent regulatory action if corrective measures are not implemented within 90 days."""
    pdf.multi_cell(0, 6, exec_summary)

    # Section 2: Scope and Methodology
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, "2. Scope and Methodology", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 11)
    scope_text = """Scope:
This report covers compliance assessment for all eight entities under GlobalTech Solutions Inc. from January 1, 2024, to December 31, 2024. The assessment evaluates adherence to eight corporate policies (POL-101 through POL-108) as well as applicable federal and state regulations.

Methodology:
The compliance assessment followed a four-phase approach:

Phase 1 - Document Review (January - March 2024): The team reviewed all policy documents, previous audit reports, training records, financial statements, environmental impact assessments, and vendor contracts. A total of 1,283 documents were examined.

Phase 2 - On-Site Audits (April - July 2024): Compliance officers conducted on-site audits at each entity location. This included physical inspections, system access reviews, process walkthroughs, and sample testing of controls. 47 individual audits were performed.

Phase 3 - Interviews and Surveys (August - September 2024): 156 key personnel were interviewed including C-suite executives, department heads, compliance officers, and randomly selected employees. An anonymous compliance culture survey was distributed to all 4,200 employees with a 72% response rate.

Phase 4 - Analysis and Reporting (October - December 2024): All findings were compiled, analyzed, and cross-referenced. Risk ratings were assigned using the enterprise risk matrix. Root cause analysis was performed for all critical and major violations.

Rating Criteria:
- CRITICAL: Immediate regulatory risk, potential for significant fines or legal action
- MAJOR: Material non-compliance requiring remediation within 90 days
- MINOR: Procedural gaps requiring remediation within 180 days
- OBSERVATION: Best practice recommendations, no immediate action required"""
    pdf.multi_cell(0, 6, scope_text)

    # Section 3: Entity-wise Compliance Assessment
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, "3. Entity-wise Compliance Assessment", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)

    entity_assessments = [
        ("ENT-001", "GlobalTech Solutions Inc.", "88%", "LOW", 
         "GlobalTech Solutions headquarters maintains a strong compliance posture. Two minor violations were identified related to delayed submission of Q2 financial reports (3 days late) and one instance of expired employee certification in the IT department. The data privacy program is well-established with quarterly assessments conducted on schedule. Security audit findings from Q2 were remediated within the prescribed timeline. Overall, the entity demonstrates mature compliance processes with adequate controls."),
        ("ENT-002", "AlphaWave Communications", "79%", "MEDIUM",
         "AlphaWave Communications showed improvement from last year but still has gaps in vendor risk management. Five vendors were operating without current risk assessments, violating POL-104. Two employees in the customer service department lacked required AML training. The data privacy program meets minimum requirements, but the encryption implementation for customer communication records was found to be using deprecated TLS 1.0 protocol, which fails to meet POL-101 standards. Remediation is in progress with expected completion by March 2025."),
        ("ENT-003", "NovaCrest Financial Services", "54%", "HIGH",
         """NovaCrest Financial Services presents the most significant compliance risk among all entities. CRITICAL findings include:

1. AML Violations (23 incidents): Multiple failures in customer due diligence processes. Seven high-value transactions exceeding $50,000 were not flagged for enhanced due diligence. Three Suspicious Activity Reports (SARs) were filed more than 60 days late, exceeding the 30-day requirement under POL-102. Two known high-risk customers were onboarded without proper documentation.

2. Data Privacy Failures: The customer database containing 450,000 records was found to have unencrypted PII fields including Social Security numbers, dates of birth, and financial account numbers. This is a direct violation of POL-101 Section 3.2. The last privacy impact assessment was conducted in April 2023, missing the annual requirement.

3. Financial Reporting: Q1 and Q3 financial reports contained material discrepancies of 8.3% and 11.7% respectively, far exceeding the 5% threshold defined in POL-106. The internal audit team flagged these discrepancies but management failed to investigate and remediate within the required timeframe.

4. Employee Training: Only 47% of employees completed the required annual compliance training. The Chief Compliance Officer position has been vacant since August 2024. This entity requires immediate executive intervention and a dedicated remediation program."""),
        ("ENT-004", "Meridian Healthcare Group", "82%", "LOW",
         "Meridian Healthcare maintains generally strong compliance with notable strength in workplace safety (100% OSHA compliance) and employee training (92% completion rate). Minor findings include three vendor contracts missing updated data protection clauses (POL-104 Section 5.1) and two delayed incident reports filed at 36 hours instead of the required 24 hours. The entity has a proactive compliance culture with regular self-assessments. Environmental compliance is fully maintained with all quarterly reports submitted on time."),
        ("ENT-005", "TerraVolt Energy Corp.", "51%", "HIGH",
         """TerraVolt Energy Corp. presents critical environmental and safety compliance failures:

1. Environmental Violations (CRITICAL): Q2 and Q3 emissions reports showed levels exceeding EPA thresholds by 12% and 18% respectively. The Q2 quarterly environmental impact report was not submitted, violating POL-105. Improper waste disposal was documented at the Houston facility on three separate occasions (March 15, June 22, and September 8, 2024). The EPA issued a formal warning letter on October 3, 2024.

2. Workplace Safety (CRITICAL): Two workplace incidents were not reported within the required 24-hour window. The annual safety audit scheduled for Q3 was not conducted. PPE compliance at the drilling operations was found to be at 67%, well below the required 100%. OSHA conducted an unannounced inspection on November 12, 2024, resulting in three citations.

3. Information Security: Penetration testing scheduled for Q2 was not performed. The incident response plan has not been updated since January 2023. Two security incidents (unauthorized access attempts) were detected but not properly documented.

4. Financial Reporting: Q3 financial report contained a 6.2% discrepancy in reported capital expenditures vs. actual spending. This entity faces potential regulatory fines of up to $2.3 million and possible suspension of operating permits."""),
        ("ENT-006", "Pinnacle Logistics Ltd.", "61%", "HIGH",
         """Pinnacle Logistics Ltd. has multiple compliance gaps across several policy domains:

1. Employee Training (MAJOR): Only 52% of employees completed required training. The logistics operations team (340 employees) had a training completion rate of only 38%. Seventeen warehouse supervisors are operating with expired safety certifications since Q2 2024.

2. Vendor Management (MAJOR): Annual reviews were not completed for 12 out of 18 Tier-1 vendors. Three vendors were found to have no risk assessment on record whatsoever. Two vendor contracts worth $3.2 million did not include required data protection clauses.

3. Data Privacy (MAJOR): The GPS tracking system for fleet management collects employee location data without proper privacy notices. Customer shipping data containing PII is transmitted without encryption between distribution centers. The privacy impact assessment has not been conducted since the system upgrade in July 2024.

4. Financial Reporting: Reports are compliant but consistently submitted at the last day of the 45-day window, indicating resource constraints in the finance department."""),
        ("ENT-007", "CyberNest Security", "91%", "LOW",
         "CyberNest Security demonstrates the highest compliance rate across all entities. As a cybersecurity firm, their information security practices are exemplary (100% compliance with POL-108). One minor finding: two employees joined in Q4 and have not yet completed their compliance training, though they are within the 90-day grace period. Vendor risk assessments are thorough and regularly updated. The entity proactively shares best practices with other entities in the group. Financial reports are accurate and submitted well ahead of deadlines."),
        ("ENT-008", "AquaPure Systems", "76%", "MEDIUM",
         "AquaPure Systems shows mixed compliance results. Environmental compliance is strong (95%) given their core business focus. However, information security practices lag behind expectations. The last penetration test was conducted in Q1 2024 instead of the required annual schedule (should have been repeated by Q1 2025, but the Q4 quarterly security audit was missed). Three employees handling sensitive water treatment data lack proper security clearances. The AML program is adequate but three transactions in Q3 totaling $47,500 were not properly documented per POL-102 requirements. Employee training stands at 78%, below the acceptable threshold.")
    ]

    for eid, ename, rate, risk, assessment in entity_assessments:
        pdf.set_font("Helvetica", "B", 13)
        pdf.cell(0, 10, f"{eid}: {ename}", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(50, 7, f"Compliance Rate: {rate}")
        color_map = {"LOW": (0, 128, 0), "MEDIUM": (255, 165, 0), "HIGH": (255, 0, 0)}
        r, g, b = color_map[risk]
        pdf.set_text_color(r, g, b)
        pdf.cell(0, 7, f"Risk Level: {risk}", new_x="LMARGIN", new_y="NEXT")
        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Helvetica", "", 10)
        pdf.multi_cell(0, 5, assessment)
        pdf.ln(5)

    # Section 4: Policy Violation Summary Table
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, "4. Policy Violation Summary", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 11)
    pdf.multi_cell(0, 6, "The following table summarizes the total number of violations identified per entity across all policy domains during FY 2024. Violations are categorized by severity level.\n")

    pdf.set_font("Helvetica", "B", 9)
    col_widths = [25, 45, 22, 22, 22, 22, 22]
    headers = ["Entity ID", "Entity Name", "Critical", "Major", "Minor", "Total", "Risk"]
    for i, h in enumerate(headers):
        pdf.cell(col_widths[i], 8, h, border=1, align="C")
    pdf.ln()
    
    violations_data = [
        ("ENT-001", "GlobalTech Solutions", 0, 1, 2, 3, "LOW"),
        ("ENT-002", "AlphaWave Comm.", 1, 4, 3, 8, "MEDIUM"),
        ("ENT-003", "NovaCrest Financial", 12, 15, 6, 33, "HIGH"),
        ("ENT-004", "Meridian Healthcare", 0, 2, 3, 5, "LOW"),
        ("ENT-005", "TerraVolt Energy", 14, 11, 4, 29, "HIGH"),
        ("ENT-006", "Pinnacle Logistics", 7, 13, 8, 28, "HIGH"),
        ("ENT-007", "CyberNest Security", 0, 0, 1, 1, "LOW"),
        ("ENT-008", "AquaPure Systems", 4, 11, 10, 25, "MEDIUM"),
    ]
    pdf.set_font("Helvetica", "", 9)
    for row in violations_data:
        for i, val in enumerate(row):
            pdf.cell(col_widths[i], 7, str(val), border=1, align="C")
        pdf.ln()

    pdf.ln(5)
    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(col_widths[0], 8, "", border=1)
    pdf.cell(col_widths[1], 8, "TOTAL", border=1, align="C")
    pdf.cell(col_widths[2], 8, "38", border=1, align="C")
    pdf.cell(col_widths[3], 8, "57", border=1, align="C")
    pdf.cell(col_widths[4], 8, "47", border=1, align="C")  
    pdf.cell(col_widths[5], 8, "142", border=1, align="C")  
    pdf.cell(col_widths[6], 8, "", border=1)
    pdf.ln()

    # Section 5: Data Privacy
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, "5. Data Privacy Compliance", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 11)
    privacy_text = """Data privacy remains a critical compliance domain, particularly given the increasing regulatory scrutiny under GDPR, CCPA, and state-level privacy laws. Policy POL-101 mandates that all entities encrypt personally identifiable information (PII) at rest and in transit, conduct annual privacy impact assessments, and report breaches within 72 hours.

Entity-Specific Findings:

ENT-001 (GlobalTech Solutions): COMPLIANT. Privacy program is mature with dedicated privacy officer. All PII is encrypted using AES-256. Privacy impact assessment completed in March 2024.

ENT-002 (AlphaWave Communications): PARTIALLY COMPLIANT. Customer communication records use deprecated TLS 1.0 for encryption. While data at rest is properly encrypted, the transit encryption must be upgraded to TLS 1.3. Timeline for remediation: Q1 2025.

ENT-003 (NovaCrest Financial): NON-COMPLIANT. CRITICAL finding: 450,000 customer records containing SSN, DOB, and financial account numbers stored in unencrypted format. Privacy impact assessment overdue by 8 months. This poses significant regulatory risk under GLBA and state data breach notification laws. Estimated potential fine: $1.2 million.

ENT-004 (Meridian Healthcare): COMPLIANT. HIPAA compliance is maintained. PHI data is encrypted and access-controlled. One vendor (MedData Analytics) contract is missing updated BAA as of September 2024.

ENT-005 (TerraVolt Energy): PARTIALLY COMPLIANT. Employee PII is properly encrypted but contractor data management lacks adequate privacy controls. No dedicated privacy officer assigned.

ENT-006 (Pinnacle Logistics): NON-COMPLIANT. GPS tracking system collects employee location data without adequate privacy notices. Customer shipping data transmitted unencrypted between distribution centers in Atlanta, Dallas, and Chicago. Privacy impact assessment not conducted since system upgrade in July 2024.

ENT-007 (CyberNest Security): COMPLIANT. Industry-leading privacy practices. Zero privacy incidents reported. Regular privacy training conducted.

ENT-008 (AquaPure Systems): PARTIALLY COMPLIANT. Core systems are encrypted but three legacy systems handling sensitive water treatment data lack modern encryption. Migration planned for Q2 2025."""
    pdf.multi_cell(0, 5.5, privacy_text)

    # Section 6: Financial Compliance
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, "6. Financial Compliance Findings", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 11)
    financial_text = """Financial compliance is governed by POL-106 (Financial Reporting Standards) and POL-102 (Anti-Money Laundering). Key findings:

Quarterly Reporting Compliance:

ENT-001: All four quarterly reports submitted on time. No material discrepancies.
ENT-002: All reports submitted on time. Q3 report had a 2.1% discrepancy in operational expenses (within acceptable range).
ENT-003: Q1 and Q3 reports contained material discrepancies of 8.3% and 11.7% respectively (CRITICAL - exceeds 5% threshold per POL-106). Q2 report was submitted 12 days late. The Chief Financial Officer attributed discrepancies to a system migration, but investigation revealed inadequate reconciliation processes.
ENT-004: All reports compliant. Zero discrepancies.
ENT-005: Q3 report showed 6.2% discrepancy in capital expenditures (MAJOR). All reports submitted on time.
ENT-006: Reports submitted on time but consistently on the last day of the 45-day window.
ENT-007: All reports compliant and submitted ahead of schedule.
ENT-008: All reports submitted on time. Minor formatting inconsistencies in Q2 report.

AML Compliance (POL-102):

The most significant AML findings pertain to ENT-003 (NovaCrest Financial Services):
- 7 high-value transactions ($50,000+) not flagged for enhanced due diligence
- 3 SARs filed over 60 days late (requirement: 30 days)
- 2 high-risk customers onboarded without documentation
- Total unreported transaction volume: $2.3 million
- Estimated AML fine exposure: $1.8 million

ENT-008 (AquaPure Systems) had 3 transactions totaling $47,500 that were not properly documented per POL-102.

All other entities maintain adequate AML controls with no significant findings."""
    pdf.multi_cell(0, 5.5, financial_text)

    # Section 7: Environmental Compliance
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, "7. Environmental Compliance", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 11)
    env_text = """Environmental compliance is governed by POL-105 and applicable EPA regulations. This section is most relevant to entities with significant environmental footprints.

ENT-005 (TerraVolt Energy Corp.) - CRITICAL:
TerraVolt presents the most severe environmental compliance failures. Key findings:

1. Emissions Exceedances:
   - Q2 2024: CO2 emissions at 112% of EPA threshold (12% over limit)
   - Q3 2024: CO2 emissions at 118% of EPA threshold (18% over limit)
   - Q4 2024: Preliminary data suggests emissions at 108% (pending verification)
   - Contributing factors: aging equipment at Houston facility, deferred maintenance

2. Missing Reports:
   - Q2 quarterly environmental impact report was not submitted (deadline: August 15, 2024)
   - EPA formal warning letter received October 3, 2024

3. Improper Waste Disposal:
   - March 15, 2024: Chemical waste stored in non-compliant containers at Houston facility
   - June 22, 2024: Wastewater discharge exceeded permitted levels by 23%
   - September 8, 2024: Hazardous materials transported without proper manifests

   Estimated environmental fine exposure: $1.5 million
   Operating permit at risk if violations not remediated within 90 days

ENT-008 (AquaPure Systems) - COMPLIANT:
Despite being in the environmental sector, AquaPure maintains strong environmental compliance (95%). Minor finding: one quarterly report submitted 2 days late due to lab result delays.

ENT-004 (Meridian Healthcare) - COMPLIANT:
All quarterly environmental reports submitted. Medical waste disposal follows all guidelines.

All other entities have minimal environmental compliance obligations and are in compliance."""
    pdf.multi_cell(0, 5.5, env_text)

    # Section 8: Risk Matrix
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, "8. Risk Assessment Matrix", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 11)
    pdf.multi_cell(0, 6, "The following risk matrix rates each entity across all policy domains. Ratings: 1 (Non-Compliant) to 5 (Fully Compliant).\n")

    pdf.set_font("Helvetica", "B", 7)
    risk_cols = [22, 20, 20, 20, 20, 20, 20, 20, 20]
    risk_headers = ["Entity", "POL-101", "POL-102", "POL-103", "POL-104", "POL-105", "POL-106", "POL-107", "POL-108"]
    for i, h in enumerate(risk_headers):
        pdf.cell(risk_cols[i], 7, h, border=1, align="C")
    pdf.ln()

    risk_data = [
        ("ENT-001", 5, 5, 4, 5, 5, 4, 5, 5),
        ("ENT-002", 3, 4, 4, 2, 5, 5, 5, 4),
        ("ENT-003", 1, 1, 1, 3, 4, 1, 4, 3),
        ("ENT-004", 5, 5, 5, 4, 5, 5, 5, 5),
        ("ENT-005", 3, 4, 3, 3, 1, 2, 1, 2),
        ("ENT-006", 2, 4, 1, 1, 4, 4, 3, 3),
        ("ENT-007", 5, 5, 5, 5, 5, 5, 5, 5),
        ("ENT-008", 3, 3, 3, 4, 5, 5, 4, 3),
    ]
    pdf.set_font("Helvetica", "", 8)
    for row in risk_data:
        for i, val in enumerate(row):
            pdf.cell(risk_cols[i], 7, str(val), border=1, align="C")
        pdf.ln()

    # Section 9 & 10: Corrective Action Plans and Recommendations
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, "9. Corrective Action Plans", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 11)
    cap_text = """Based on the findings of this report, the following corrective action plans (CAPs) are mandated:

CAP-001: NovaCrest Financial Services (ENT-003) - URGENT
Timeline: 90 days (by March 15, 2025)
Actions:
a) Immediately encrypt all customer PII data (SSN, DOB, financial accounts)
b) Appoint interim Chief Compliance Officer within 30 days
c) Conduct comprehensive AML review of all transactions from 2024
d) File all overdue SARs within 15 days
e) Complete employee training program for all staff within 60 days
f) Conduct full privacy impact assessment
g) Remediate financial reporting discrepancies and implement reconciliation controls
Responsible: CEO and Board of Directors, NovaCrest Financial Services
Oversight: GlobalTech Group Compliance Committee

CAP-002: TerraVolt Energy Corp. (ENT-005) - URGENT
Timeline: 90 days (by March 15, 2025)
Actions:
a) Submit overdue Q2 environmental impact report within 15 days
b) Implement emissions reduction plan to bring levels below EPA thresholds
c) Remediate all waste disposal violations at Houston facility
d) Conduct overdue annual safety audit within 30 days
e) Update incident response plan and conduct tabletop exercise
f) Complete outstanding penetration test
g) Hire dedicated Environmental Health & Safety (EHS) Director
Responsible: CEO, TerraVolt Energy Corp.
Oversight: GlobalTech Group Compliance Committee

CAP-003: Pinnacle Logistics Ltd. (ENT-006)
Timeline: 180 days (by June 15, 2025)
Actions:
a) Implement mandatory training program with tracking system
b) Complete all overdue vendor risk assessments
c) Update vendor contracts with data protection clauses
d) Deploy encryption for inter-facility data transmission
e) Implement privacy notice system for GPS tracking
f) Conduct privacy impact assessment for updated systems
Responsible: COO, Pinnacle Logistics Ltd.
Oversight: GlobalTech Group Compliance Committee"""
    pdf.multi_cell(0, 5.5, cap_text)

    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, "10. Recommendations", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 11)
    rec_text = """The Office of Compliance & Risk Management makes the following recommendations to the Board of Directors:

1. Immediate Intervention for High-Risk Entities:
   Deploy dedicated compliance teams to ENT-003 and ENT-005 within 30 days. Consider external compliance consultants for independent oversight.

2. Enterprise-Wide Training Initiative:
   Implement a centralized compliance training platform accessible to all 4,200 employees. Make training completion a prerequisite for annual performance reviews.

3. Technology Investment:
   Allocate budget for enterprise-wide encryption upgrade (estimated: $800,000). Deploy automated compliance monitoring tools to enable real-time violation detection.

4. Governance Enhancements:
   Establish a quarterly compliance review meeting at the Board level. Require each entity to maintain a dedicated Compliance Officer (currently ENT-003 and ENT-005 lack this role).

5. Vendor Management Centralization:
   Create a centralized vendor risk management function to ensure consistent assessment and monitoring across all entities.

6. Environmental Compliance Program:
   Engage third-party environmental consultants for ENT-005. Implement continuous emissions monitoring technology.

7. Whistleblower Program Enhancement:
   Strengthen the anonymous reporting mechanism. Only 23% of employees are aware of the current whistleblower hotline.

8. Budget Allocation:
   Recommended compliance remediation budget for FY 2025: $3.5 million
   - Encryption upgrades: $800,000
   - Training platform: $400,000
   - External consultants: $600,000
   - Technology tools: $500,000
   - Additional compliance staff: $1,200,000"""
    pdf.multi_cell(0, 5.5, rec_text)

    pdf.output(os.path.join(OUTPUT_DIR, "Annual_Compliance_Report_2024.pdf"))
    print("Created: Annual_Compliance_Report_2024.pdf")


# ============================================================
# PDF 2: Company Policy Handbook
# ============================================================
def create_policy_handbook_pdf():
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)

    pdf.add_page()
    pdf.set_font("Helvetica", "B", 26)
    pdf.ln(50)
    pdf.cell(0, 15, "Corporate Policy Handbook", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 16)
    pdf.cell(0, 12, "GlobalTech Solutions Inc.", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 10, "Effective Date: January 1, 2024", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 10, "Version: 4.2", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 10, "Approved by: Board of Directors", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(30)
    pdf.set_font("Helvetica", "I", 10)
    pdf.cell(0, 8, "This handbook supersedes all previous versions.", align="C", new_x="LMARGIN", new_y="NEXT")

    for pol_id, pol_name, pol_summary in POLICIES:
        pdf.add_page()
        pdf.set_font("Helvetica", "B", 18)
        pdf.cell(0, 12, f"{pol_id}: {pol_name}", new_x="LMARGIN", new_y="NEXT")
        pdf.ln(3)

        pdf.set_font("Helvetica", "B", 12)
        pdf.cell(0, 8, "1. Purpose", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(0, 6, f"This policy establishes the requirements and guidelines for {pol_name.lower()} across all entities operating under GlobalTech Solutions Inc. {pol_summary}\n")

        pdf.set_font("Helvetica", "B", 12)
        pdf.cell(0, 8, "2. Scope", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(0, 6, "This policy applies to all employees, contractors, consultants, and third-party service providers of GlobalTech Solutions Inc. and all subsidiary entities (ENT-001 through ENT-008). Compliance is mandatory and non-negotiable.\n")

        pdf.set_font("Helvetica", "B", 12)
        pdf.cell(0, 8, "3. Requirements", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("Helvetica", "", 11)

        if pol_id == "POL-101":
            pdf.multi_cell(0, 6, """3.1 All PII data must be encrypted using AES-256 or equivalent at rest.
3.2 Data in transit must use TLS 1.2 or higher.
3.3 Annual Privacy Impact Assessment (PIA) must be completed by March 31 each year.
3.4 Data breach notification must be issued to affected individuals within 72 hours of discovery.
3.5 Each entity must designate a Privacy Officer responsible for policy adherence.
3.6 Employee access to PII must follow the principle of least privilege.
3.7 PII data retention must not exceed the period defined by applicable regulations.
3.8 All third-party data processors must sign Data Processing Agreements (DPA).\n""")
        elif pol_id == "POL-102":
            pdf.multi_cell(0, 6, """3.1 All financial transactions exceeding $10,000 must be documented and reviewed.
3.2 Customer Due Diligence (CDD) must be performed for all new accounts.
3.3 Enhanced Due Diligence (EDD) required for transactions exceeding $50,000.
3.4 Suspicious Activity Reports (SAR) must be filed within 30 days of detection.
3.5 All employees handling financial transactions must complete AML training annually.
3.6 Know Your Customer (KYC) documentation must be maintained and updated every 2 years.
3.7 Transaction monitoring systems must be operational 24/7 with automated alerts.
3.8 Currency Transaction Reports (CTR) must be filed for cash transactions exceeding $10,000.\n""")
        elif pol_id == "POL-103":
            pdf.multi_cell(0, 6, """3.1 All employees must complete a minimum of 40 hours of compliance training per year.
3.2 New employees must complete onboarding compliance training within 90 days of hire.
3.3 Professional certifications relevant to job function must be maintained current.
3.4 Training completion must be documented and records retained for 5 years.
3.5 Managers are responsible for ensuring their team members meet training requirements.
3.6 Annual training must include: data privacy, workplace safety, anti-harassment, and role-specific modules.
3.7 Training effectiveness must be measured through assessments with a minimum passing score of 80%.
3.8 Entities must submit quarterly training compliance reports to Corporate HR.\n""")
        elif pol_id == "POL-104":
            pdf.multi_cell(0, 6, """3.1 All vendors must undergo a comprehensive risk assessment before onboarding.
3.2 Vendors are classified into Tier-1 (critical), Tier-2 (important), and Tier-3 (standard) categories.
3.3 Tier-1 vendors must be reviewed annually; Tier-2 bi-annually; Tier-3 every three years.
3.4 All vendor contracts must include data protection and confidentiality clauses.
3.5 Vendor performance must be monitored through defined KPIs and SLAs.
3.6 Vendor access to company systems must be logged and reviewed quarterly.
3.7 A vendor exit strategy must be documented for all Tier-1 vendors.
3.8 Vendor compliance certificates must be obtained and verified annually.\n""")
        elif pol_id == "POL-105":
            pdf.multi_cell(0, 6, """3.1 All facility emissions must remain within EPA-defined threshold limits.
3.2 Quarterly Environmental Impact Reports must be submitted within 45 days of quarter end.
3.3 Waste disposal must comply with federal Resource Conservation and Recovery Act (RCRA) guidelines.
3.4 Hazardous materials must be transported with proper manifests and documentation.
3.5 Environmental incidents must be reported to the EPA within 24 hours.
3.6 Annual environmental compliance training is required for all operations staff.
3.7 Each facility must maintain an Environmental Management System (EMS) certified to ISO 14001.
3.8 Water discharge must comply with Clean Water Act permit limits.\n""")
        elif pol_id == "POL-106":
            pdf.multi_cell(0, 6, """3.1 Quarterly financial reports must be submitted within 45 days of quarter end.
3.2 All financial reports must adhere to Generally Accepted Accounting Principles (GAAP).
3.3 Material discrepancies exceeding 5% of reported figures must be flagged and investigated.
3.4 Internal audits must be conducted quarterly by independent audit teams.
3.5 External audits must be completed annually by a certified public accounting firm.
3.6 Revenue recognition must follow ASC 606 standards.
3.7 All intercompany transactions must be documented and reviewed for arm's length compliance.
3.8 Financial records must be retained for a minimum of 7 years.\n""")
        elif pol_id == "POL-107":
            pdf.multi_cell(0, 6, """3.1 All facilities must comply with applicable OSHA standards.
3.2 Workplace incidents must be reported within 24 hours of occurrence.
3.3 Annual safety audits must be conducted at each facility.
3.4 Personal Protective Equipment (PPE) must be provided and maintained per OSHA guidelines.
3.5 Emergency evacuation plans must be posted and drills conducted quarterly.
3.6 Safety Data Sheets (SDS) must be maintained for all hazardous chemicals on-site.
3.7 Ergonomic assessments must be conducted for all workstation setups.
3.8 First aid kits and AED devices must be maintained and inspected monthly.\n""")
        elif pol_id == "POL-108":
            pdf.multi_cell(0, 6, """3.1 Multi-factor authentication (MFA) is required for all system access.
3.2 Security audits must be conducted quarterly by the IT Security team.
3.3 Annual penetration testing must be performed by a certified third-party vendor.
3.4 An Incident Response Plan (IRP) must be documented, reviewed annually, and tested via tabletop exercises.
3.5 All security incidents must be reported to the CISO within 4 hours of detection.
3.6 Access reviews must be conducted quarterly for all critical systems.
3.7 Data backup and disaster recovery tests must be conducted semi-annually.
3.8 Employee security awareness training must be completed annually.\n""")

        pdf.set_font("Helvetica", "B", 12)
        pdf.cell(0, 8, "4. Enforcement", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(0, 6, "Violations of this policy may result in disciplinary action up to and including termination of employment or contract. Repeat violations will be escalated to the Board of Directors. Entities found in material non-compliance may face operational restrictions or enhanced monitoring.\n")

    pdf.output(os.path.join(OUTPUT_DIR, "Company_Policy_Handbook.pdf"))
    print("Created: Company_Policy_Handbook.pdf")


# ============================================================
# Word Doc 1: Internal Audit Notes
# ============================================================
def create_audit_notes_docx():
    doc = Document()

    title = doc.add_heading("Internal Audit Field Notes", level=0)
    doc.add_paragraph("Prepared by: Sarah Mitchell, Lead Internal Auditor")
    doc.add_paragraph("Audit Period: January - November 2024")
    doc.add_paragraph("Classification: INTERNAL USE ONLY")
    doc.add_paragraph("")

    # ENT-003 Audit Notes
    doc.add_heading("Audit Visit: NovaCrest Financial Services (ENT-003)", level=1)
    doc.add_heading("Date: April 14-18, 2024 | Location: Chicago, IL", level=3)
    
    doc.add_heading("Day 1 - April 14: Initial Assessment", level=2)
    p = doc.add_paragraph()
    p.add_run("Overall Impression: ").bold = True
    p.add_run("Concerning. The office atmosphere suggests a culture of minimal compliance engagement. Several compliance posters were outdated (referencing 2022 policies). The reception area had no visible information about the whistleblower hotline.")
    
    doc.add_paragraph("Interviewed the acting compliance manager, James Rodriguez. He informed me that the Chief Compliance Officer, Dr. Patricia Knowles, resigned on August 3, 2024, citing 'irreconcilable differences with management regarding compliance investment.' The position has not been backfilled. Mr. Rodriguez has been handling compliance duties in addition to his role as Senior Accounts Manager. He has no formal compliance training or certification.")
    
    doc.add_paragraph("Requested access to the AML transaction monitoring system. Was told the system had been experiencing 'intermittent issues' since June 2024 and that manual monitoring was being done 'when resources permit.' This is a CRITICAL gap.")

    doc.add_heading("Day 2 - April 15: AML Review", level=2)
    doc.add_paragraph("Conducted a sample review of 200 transactions from Q1 2024. Findings:")
    
    table = doc.add_table(rows=8, cols=4, style='Table Grid')
    headers = ["Transaction ID", "Amount", "Flag Status", "Issue"]
    for i, h in enumerate(headers):
        table.rows[0].cells[i].text = h
        for paragraph in table.rows[0].cells[i].paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
    
    txn_data = [
        ("TXN-2024-0847", "$78,500", "Not Flagged", "Exceeds $50K EDD threshold - VIOLATION"),
        ("TXN-2024-1102", "$125,000", "Not Flagged", "Exceeds $50K EDD threshold - VIOLATION"),
        ("TXN-2024-1356", "$92,300", "Not Flagged", "Exceeds $50K EDD threshold - VIOLATION"),
        ("TXN-2024-1589", "$63,700", "Flagged - Late", "SAR filed 67 days after detection"),
        ("TXN-2024-2011", "$51,200", "Not Flagged", "Exceeds $50K EDD threshold - VIOLATION"),
        ("TXN-2024-2234", "$88,900", "Flagged - Late", "SAR filed 74 days after detection"),
        ("TXN-2024-2567", "$156,000", "Not Flagged", "Exceeds $50K - High risk customer"),
    ]
    for row_idx, data in enumerate(txn_data):
        for col_idx, val in enumerate(data):
            table.rows[row_idx + 1].cells[col_idx].text = val
    
    doc.add_paragraph("")
    doc.add_paragraph("NOTE: Transaction TXN-2024-2567 involved a transfer to a known shell company (Oceanic Holdings Ltd., registered in the Cayman Islands). The customer, Mr. Viktor Petrov, was flagged as high-risk in the 2023 review but no enhanced monitoring was implemented. This is an egregious violation of POL-102 Section 3.3.")

    doc.add_heading("Day 3 - April 16: Data Privacy Review", level=2)
    doc.add_paragraph("Inspected the customer database system (NovaCrest CRM v3.2). Performed a direct database query to check encryption status of PII fields.")
    doc.add_paragraph("CRITICAL FINDING: The following fields are stored in PLAINTEXT:")
    
    bullet_items = [
        "Social Security Numbers (450,000 records)",
        "Dates of Birth (450,000 records)",
        "Bank Account Numbers (312,000 records)",
        "Credit Card Numbers (89,000 records) - NOTE: This also violates PCI-DSS",
        "Home Addresses (450,000 records)"
    ]
    for item in bullet_items:
        doc.add_paragraph(item, style='List Bullet')
    
    doc.add_paragraph("")
    doc.add_paragraph("When I raised this with the IT Director, Michael Chang, he stated: 'We've been planning the encryption migration since Q2 2023, but it keeps getting deprioritized due to budget constraints. The CEO considers it a low-priority item.' I documented this quote verbatim as it demonstrates a systemic management culture issue.")
    
    doc.add_paragraph("The last Privacy Impact Assessment was dated April 2023 - the entity is 8 months overdue on the annual requirement.")

    doc.add_heading("Day 4 - April 17: Employee Training & Financial Review", level=2)
    doc.add_paragraph("Reviewed training records from the HR system:")
    doc.add_paragraph("Total employees: 680")
    doc.add_paragraph("Employees who completed annual compliance training: 320 (47%)")
    doc.add_paragraph("Employees with expired certifications: 156 (23%)")
    doc.add_paragraph("Employees who have NEVER completed compliance training: 89 (13%)")
    doc.add_paragraph("")
    doc.add_paragraph("Financial Report Review:")
    doc.add_paragraph("Q1 2024 report showed revenue of $45.2M vs. system records showing $41.7M - discrepancy of 8.3% ($3.5M).")
    doc.add_paragraph("Q2 2024 report was submitted on June 28, 2024 - 12 days past the May 16 deadline.")
    doc.add_paragraph("Q3 2024 report showed operating expenses of $28.1M vs. actual $31.4M - discrepancy of 11.7% ($3.3M). The finance team could not provide adequate explanation for the variance. Recommended forensic accounting review.")

    # ENT-005 Audit Notes
    doc.add_heading("Audit Visit: TerraVolt Energy Corp. (ENT-005)", level=1)
    doc.add_heading("Date: June 10-14, 2024 | Location: Houston, TX", level=3)
    
    doc.add_heading("Day 1 - June 10: Environmental Assessment", level=2)
    doc.add_paragraph("Arrived at the Houston facility at 8:00 AM. Immediately noted a strong chemical odor near the eastern boundary of the facility. Maintenance supervisor, Tom Bradley, stated this was 'normal for operations' but could not produce the current emissions monitoring data.")
    
    doc.add_paragraph("Reviewed Q1 emissions data: Within acceptable limits (97% of threshold).")
    doc.add_paragraph("Reviewed Q2 emissions data (partial, through May): Already at 105% of threshold with one month remaining in the quarter. When asked about corrective action, the Operations Director, Linda Foster, stated that 'the older equipment runs hot but replacing it isn't in this year's budget.'")
    doc.add_paragraph("")
    doc.add_paragraph("Inspected waste storage area:")
    waste_findings = [
        "Three containers of chemical waste without proper labeling (violation of RCRA)",
        "One container showing signs of leakage - maintenance was called immediately",
        "Hazardous waste manifest log was incomplete - missing entries for March and April 2024",
        "Two expired waste containers that should have been disposed of in January 2024"
    ]
    for item in waste_findings:
        doc.add_paragraph(item, style='List Bullet')

    doc.add_heading("Day 2 - June 11: Safety Assessment", level=2)
    doc.add_paragraph("Conducted facility walkthrough with Safety Manager, Robert Chen.")
    doc.add_paragraph("PPE Compliance Check:")
    
    table2 = doc.add_table(rows=6, cols=3, style='Table Grid')
    safety_headers = ["Area", "PPE Compliance", "Issues"]
    for i, h in enumerate(safety_headers):
        table2.rows[0].cells[i].text = h
        for paragraph in table2.rows[0].cells[i].paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
    
    safety_data = [
        ("Administrative Office", "100%", "None"),
        ("Processing Plant A", "82%", "3 workers without safety glasses"),
        ("Processing Plant B", "71%", "Hard hats missing, gloves worn out"),
        ("Drilling Operations", "56%", "Multiple PPE violations observed"),
        ("Warehouse", "78%", "Steel-toed boots not enforced"),
    ]
    for row_idx, data in enumerate(safety_data):
        for col_idx, val in enumerate(data):
            table2.rows[row_idx + 1].cells[col_idx].text = val

    doc.add_paragraph("")
    doc.add_paragraph("CRITICAL: Drilling operations PPE compliance at 56% represents a significant worker safety risk. The annual safety audit scheduled for Q3 has not been scheduled. When asked, Robert Chen stated the safety audit 'slipped through the cracks' due to staff turnover.")
    doc.add_paragraph("")
    doc.add_paragraph("Incident Report Review:")
    doc.add_paragraph("Two incidents were identified that were not reported within the 24-hour requirement:")
    doc.add_paragraph("- April 7, 2024: Worker sustained chemical burn on forearm. Reported 4 days later when the employee sought medical treatment.")
    doc.add_paragraph("- September 2, 2024: Equipment malfunction caused minor fire in Processing Plant B. Reported 48 hours later. No injuries but property damage estimated at $45,000.")

    doc.add_heading("Day 3 - June 12: Information Security & Financial Review", level=2)
    doc.add_paragraph("Information Security findings:")
    doc.add_paragraph("- Annual penetration test for Q2 was not conducted. Last pentest was Q1 2024.")
    doc.add_paragraph("- Incident Response Plan last updated: January 2023 (over 18 months old)")
    doc.add_paragraph("- Two unauthorized access attempts detected in March and July 2024. Security team detected them but documentation was informal (email threads only, no formal incident reports).")
    doc.add_paragraph("- MFA is implemented but 12 contractor accounts were found without MFA enabled.")
    doc.add_paragraph("")
    doc.add_paragraph("Financial Review:")
    doc.add_paragraph("Q3 financial report (preliminary) shows capital expenditure reported as $18.5M vs. actual purchase orders and invoices totaling $19.6M - a 6.2% discrepancy. The CFO, David Park, attributed this to 'timing differences' but could not provide documentation supporting this claim.")

    # ENT-006 Audit Notes
    doc.add_heading("Audit Visit: Pinnacle Logistics Ltd. (ENT-006)", level=1)
    doc.add_heading("Date: August 5-8, 2024 | Location: Atlanta, GA", level=3)
    
    doc.add_heading("Day 1 - August 5: Training & Vendor Assessment", level=2)
    doc.add_paragraph("Reviewed employee training records. Findings:")
    doc.add_paragraph("Total employees: 1,240")
    doc.add_paragraph("Annual training completion: 645 (52%)")
    doc.add_paragraph("Warehouse operations team (340 employees): Only 129 completed training (38%)")
    doc.add_paragraph("17 warehouse supervisors operating with expired safety certifications (expired Q2 2024)")
    doc.add_paragraph("")
    doc.add_paragraph("Vendor Management Review:")
    doc.add_paragraph("Total Tier-1 vendors: 18")
    doc.add_paragraph("Annual reviews completed: 6 out of 18 (33%)")
    doc.add_paragraph("Vendors with NO risk assessment on file: TransitWay Shipping, CloudRoute Data, FlexPack Materials")
    doc.add_paragraph("Contracts missing data protection clauses: TransitWay Shipping ($1.8M contract), FlexPack Materials ($1.4M contract)")
    
    doc.add_heading("Day 2 - August 6: Data Privacy Assessment", level=2)
    doc.add_paragraph("FINDING: The fleet management GPS tracking system (VehicleTrack Pro v5.1) continuously collects driver location data at 30-second intervals. This data is stored for 24 months. However:")
    privacy_issues = [
        "No privacy notice was provided to drivers about the extent of data collection",
        "The system also records speed, harsh braking, and idle time - this data is used in performance reviews without employee knowledge",
        "GPS data is transmitted between the Atlanta, Dallas, and Chicago distribution centers WITHOUT encryption",
        "A privacy impact assessment has not been conducted since the system was upgraded in July 2024",
        "Three drivers have filed informal complaints about perceived surveillance to their union representative"
    ]
    for item in privacy_issues:
        doc.add_paragraph(item, style='List Bullet')

    doc.add_paragraph("")
    doc.add_paragraph("Customer Shipping Data:")
    doc.add_paragraph("Customer PII (names, addresses, phone numbers, email addresses) is transmitted between distribution centers via unencrypted FTP. When I flagged this to the IT Manager, he stated they 'plan to implement SFTP by end of year.' This has been 'planned' since Q4 2023 according to previous audit notes.")

    doc.add_heading("Observations & General Notes", level=1)
    doc.add_paragraph("Cross-Entity Pattern Analysis:")
    doc.add_paragraph("After completing audits of all eight entities, several patterns emerge that indicate systemic rather than isolated issues:")
    patterns = [
        "Employee training compliance is weakest in operational/warehouse roles across multiple entities - suggests corporate training program is designed for office workers and doesn't adequately serve field operations",
        "Three entities (ENT-003, ENT-005, ENT-006) lack dedicated compliance officers - there is a direct correlation between compliance officer vacancy and violation count",
        "Data encryption gaps exist in 4 of 8 entities - the corporate policy is clear but enforcement mechanisms are weak",
        "Vendor risk management is inconsistently implemented - no centralized vendor assessment framework exists",
        "Financial reporting discrepancies in two entities (ENT-003, ENT-005) warrant investigation for potential governance issues"
    ]
    for p_text in patterns:
        doc.add_paragraph(p_text, style='List Bullet')

    doc.add_paragraph("")
    doc.add_paragraph("Recommendation to the Chief Compliance Officer: Request Board-level review of compliance resource allocation. Current staffing levels are inadequate for the scope of operations. Consider centralizing certain compliance functions (vendor management, training administration) to ensure consistency.")
    doc.add_paragraph("")
    doc.add_paragraph("--- End of Field Notes ---")
    doc.add_paragraph("Submitted by: Sarah Mitchell, CIA, CISA")
    doc.add_paragraph("Date: November 28, 2024")

    doc.save(os.path.join(OUTPUT_DIR, "Internal_Audit_Notes.docx"))
    print("Created: Internal_Audit_Notes.docx")


# ============================================================
# Word Doc 2: Management Communications
# ============================================================
def create_management_comms_docx():
    doc = Document()
    doc.add_heading("Management Communications & Correspondence", level=0)
    doc.add_paragraph("Compilation of Key Internal Communications - FY 2024")
    doc.add_paragraph("Classification: CONFIDENTIAL - EXECUTIVE REVIEW ONLY")
    doc.add_paragraph("")

    # Memo 1
    doc.add_heading("MEMORANDUM", level=1)
    table = doc.add_table(rows=5, cols=2, style='Table Grid')
    memo_headers = [
        ("TO:", "Board of Directors, GlobalTech Solutions Inc."),
        ("FROM:", "Catherine Williams, Chief Compliance Officer"),
        ("DATE:", "February 15, 2024"),
        ("RE:", "Q4 2023 Compliance Review - Escalation of Concerns"),
        ("PRIORITY:", "HIGH"),
    ]
    for i, (label, value) in enumerate(memo_headers):
        table.rows[i].cells[0].text = label
        table.rows[i].cells[1].text = value
        for paragraph in table.rows[i].cells[0].paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
    
    doc.add_paragraph("")
    doc.add_paragraph("Dear Board Members,")
    doc.add_paragraph("")
    doc.add_paragraph("I am writing to formally escalate several compliance concerns that require Board-level attention and intervention. While detailed findings will be presented in the Annual Compliance Report, the urgency of certain matters necessitates immediate action.")
    doc.add_paragraph("")
    doc.add_paragraph("1. NovaCrest Financial Services (ENT-003) - AML Program Deficiencies")
    doc.add_paragraph("Our preliminary review of NovaCrest's Q4 2023 transactions revealed patterns consistent with insufficient AML controls. Specifically, I have identified at least 4 transactions exceeding the $50,000 Enhanced Due Diligence threshold that were processed without proper review. I have requested a full audit for Q1 2024.")
    doc.add_paragraph("")
    doc.add_paragraph("What concerns me most is the response from NovaCrest management. CEO Richard Hayes dismissed my request for additional compliance resources, stating that 'compliance costs are already excessive relative to revenue.' I want to clearly document that I disagree with this position and consider it a risk to the organization.")
    doc.add_paragraph("")
    doc.add_paragraph("2. TerraVolt Energy Corp. (ENT-005) - Environmental Compliance")
    doc.add_paragraph("I have received informal reports from TerraVolt operations staff that emissions levels may be approaching or exceeding EPA thresholds. The Q4 2023 emissions report was submitted but I have concerns about the accuracy of self-reported data. I recommend engaging an independent environmental consultant for verification.")
    doc.add_paragraph("")
    doc.add_paragraph("3. Enterprise-wide Training Compliance")
    doc.add_paragraph("Training completion rates dropped from 78% in 2022 to 71% in 2023. If this trend continues, we will fall below the 70% threshold that triggers enhanced regulatory scrutiny. I recommend a mandatory training completion initiative for Q1 2024.")
    doc.add_paragraph("")
    doc.add_paragraph("I request a special session of the Compliance Committee to discuss these matters before our next scheduled meeting in April.")
    doc.add_paragraph("")
    doc.add_paragraph("Respectfully,")
    doc.add_paragraph("Catherine Williams, JD, CCEP")
    doc.add_paragraph("Chief Compliance Officer")

    doc.add_page_break()

    # Memo 2
    doc.add_heading("MEMORANDUM", level=1)
    table2 = doc.add_table(rows=5, cols=2, style='Table Grid')
    memo2_data = [
        ("TO:", "Catherine Williams, Chief Compliance Officer"),
        ("FROM:", "Richard Hayes, CEO - NovaCrest Financial Services"),
        ("DATE:", "March 3, 2024"),
        ("RE:", "Response to Compliance Concerns"),
        ("PRIORITY:", "NORMAL"),
    ]
    for i, (label, value) in enumerate(memo2_data):
        table2.rows[i].cells[0].text = label
        table2.rows[i].cells[1].text = value
        for paragraph in table2.rows[i].cells[0].paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
    
    doc.add_paragraph("")
    doc.add_paragraph("Catherine,")
    doc.add_paragraph("")
    doc.add_paragraph("Thank you for your memo dated February 15, 2024. I appreciate your diligence in monitoring compliance matters across our entities.")
    doc.add_paragraph("")
    doc.add_paragraph("Regarding the AML concerns, I want to assure you that NovaCrest takes regulatory compliance seriously. The transactions you identified are currently being reviewed by our internal team. However, I must note that the transaction monitoring system experienced technical difficulties in Q4 2023, which may have contributed to delayed flagging. Our IT team is working on system upgrades expected to be completed by Q3 2024.")
    doc.add_paragraph("")
    doc.add_paragraph("Regarding additional compliance staffing, as you know, NovaCrest is currently implementing a significant technology upgrade program that requires substantial capital allocation. We believe this technology investment will ultimately strengthen our compliance capabilities. In the interim, I have asked James Rodriguez, our Senior Accounts Manager, to dedicate additional time to compliance oversight.")
    doc.add_paragraph("")
    doc.add_paragraph("I do not believe a special Compliance Committee session is necessary at this time but am happy to provide a written status update if the Board requests one.")
    doc.add_paragraph("")
    doc.add_paragraph("Best regards,")
    doc.add_paragraph("Richard Hayes")
    doc.add_paragraph("CEO, NovaCrest Financial Services")

    doc.add_page_break()

    # Memo 3
    doc.add_heading("EMAIL CORRESPONDENCE", level=1)
    doc.add_paragraph("From: sarah.mitchell@globaltech.com")
    doc.add_paragraph("To: catherine.williams@globaltech.com")
    doc.add_paragraph("CC: legal@globaltech.com")
    doc.add_paragraph("Date: August 15, 2024")
    doc.add_paragraph("Subject: URGENT - NovaCrest CCO Resignation & Compliance Gaps")
    doc.add_paragraph("")
    doc.add_paragraph("Catherine,")
    doc.add_paragraph("")
    doc.add_paragraph("I wanted to flag an urgent development. I learned today that Dr. Patricia Knowles, NovaCrest's Chief Compliance Officer, resigned on August 3, 2024. According to my sources, her resignation letter cited 'management's persistent unwillingness to invest in compliance infrastructure' and 'concerns about being asked to sign off on inadequate compliance reports.'")
    doc.add_paragraph("")
    doc.add_paragraph("This is extremely concerning given the findings from my April audit visit. As you know, NovaCrest already had the worst compliance metrics among all entities. Without a CCO, the situation will deteriorate further.")
    doc.add_paragraph("")
    doc.add_paragraph("I recommend:")
    doc.add_paragraph("1. Immediate appointment of an interim CCO from GlobalTech corporate")
    doc.add_paragraph("2. Enhanced monitoring of all AML activities")
    doc.add_paragraph("3. Escalation to the Board Audit Committee")
    doc.add_paragraph("4. Preservation of Dr. Knowles' compliance files and communications")
    doc.add_paragraph("")
    doc.add_paragraph("I am also concerned about potential whistleblower implications if Dr. Knowles' departure was effectively a constructive termination.")
    doc.add_paragraph("")
    doc.add_paragraph("Sarah Mitchell, CIA, CISA")
    doc.add_paragraph("Lead Internal Auditor")

    doc.add_page_break()

    # Memo 4 
    doc.add_heading("MEETING MINUTES", level=1)
    doc.add_heading("Emergency Compliance Committee Meeting", level=2)
    doc.add_paragraph("Date: September 5, 2024")
    doc.add_paragraph("Time: 2:00 PM - 4:30 PM EST")
    doc.add_paragraph("Location: GlobalTech HQ, Boardroom 3A")
    doc.add_paragraph("")
    doc.add_paragraph("Attendees:")
    attendees = [
        "Margaret Chen, Chair of the Board",
        "Catherine Williams, Chief Compliance Officer",
        "Sarah Mitchell, Lead Internal Auditor",
        "Thomas Grant, General Counsel",
        "Robert Kim, Chief Financial Officer",
        "Diana Patel, Chief Risk Officer"
    ]
    for a in attendees:
        doc.add_paragraph(a, style='List Bullet')
    doc.add_paragraph("")
    doc.add_paragraph("Absent: Richard Hayes, CEO NovaCrest (declined invitation)")
    doc.add_paragraph("")
    
    doc.add_heading("Agenda Item 1: NovaCrest Financial Services Status", level=3)
    doc.add_paragraph("Catherine Williams presented the current compliance status of NovaCrest Financial Services. Key points discussed:")
    doc.add_paragraph("- AML violations have increased from 4 incidents in Q4 2023 to 23 incidents through Q3 2024")
    doc.add_paragraph("- Customer PII data remains unencrypted despite multiple escalations")
    doc.add_paragraph("- CCO position vacant since August 3, 2024")
    doc.add_paragraph("- CEO Richard Hayes declined to attend this meeting")
    doc.add_paragraph("")
    doc.add_paragraph("DECISION: The Committee unanimously agreed to:")
    doc.add_paragraph("a) Appoint an interim CCO from GlobalTech corporate effective immediately")
    doc.add_paragraph("b) Engage external counsel to review potential regulatory exposure")
    doc.add_paragraph("c) Initiate a forensic review of financial reporting discrepancies")
    doc.add_paragraph("d) Issue a formal directive to NovaCrest management regarding AML remediation")
    doc.add_paragraph("")
    doc.add_paragraph("Thomas Grant (General Counsel) noted that if the unencrypted PII data results in a breach, the estimated liability could exceed $15 million under current state data breach notification laws.")
    
    doc.add_heading("Agenda Item 2: TerraVolt Environmental Compliance", level=3)
    doc.add_paragraph("Sarah Mitchell reported that TerraVolt's Q2 emissions exceeded EPA thresholds by 12%. The Q2 environmental impact report was not submitted by the August 15 deadline.")
    doc.add_paragraph("")
    doc.add_paragraph("Diana Patel (Chief Risk Officer) estimated the combined regulatory fine exposure for TerraVolt at $2.3 million, with potential operating permit suspension if not remediated within 90 days of the EPA warning letter (received October 3, 2024).")
    doc.add_paragraph("")
    doc.add_paragraph("DECISION: The Committee agreed to:")
    doc.add_paragraph("a) Engage an independent environmental consulting firm")
    doc.add_paragraph("b) Require TerraVolt to submit a remediation plan within 30 days")
    doc.add_paragraph("c) Consider management changes if progress is not demonstrated by Q1 2025")

    doc.add_heading("Agenda Item 3: Enterprise Compliance Budget for FY 2025", level=3)
    doc.add_paragraph("Robert Kim presented the proposed compliance budget of $3.5 million for FY 2025, broken down as:")
    
    budget_table = doc.add_table(rows=7, cols=2, style='Table Grid')
    budget_data = [
        ("Item", "Amount"),
        ("Encryption Upgrades (enterprise-wide)", "$800,000"),
        ("Centralized Training Platform", "$400,000"),
        ("External Compliance Consultants", "$600,000"),
        ("Compliance Monitoring Technology", "$500,000"),
        ("Additional Compliance Staff (8 FTEs)", "$1,200,000"),
    ]
    for i, (item, amount) in enumerate(budget_data):
        budget_table.rows[i].cells[0].text = item
        budget_table.rows[i].cells[1].text = amount
        if i == 0:
            for cell in budget_table.rows[i].cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True
    
    doc.add_paragraph("")
    doc.add_paragraph("DECISION: Budget approved unanimously. Margaret Chen emphasized that compliance investment is 'non-negotiable' given the current risk landscape.")
    doc.add_paragraph("")
    doc.add_paragraph("Meeting adjourned at 4:30 PM.")
    doc.add_paragraph("Minutes prepared by: Catherine Williams")

    doc.save(os.path.join(OUTPUT_DIR, "Management_Communications.docx"))
    print("Created: Management_Communications.docx")


# ============================================================
# CSV 1: Employee Records
# ============================================================
def create_employee_records_csv():
    random.seed(42)
    departments = ["Finance", "Operations", "IT", "Legal", "HR", "Sales", "Compliance", "Engineering", "Customer Service", "Warehouse"]
    
    first_names = ["James", "Mary", "Robert", "Patricia", "John", "Jennifer", "Michael", "Linda", "David", "Elizabeth",
                   "William", "Barbara", "Richard", "Susan", "Joseph", "Jessica", "Thomas", "Sarah", "Christopher", "Karen",
                   "Charles", "Lisa", "Daniel", "Nancy", "Matthew", "Betty", "Anthony", "Margaret", "Mark", "Sandra",
                   "Steven", "Ashley", "Andrew", "Dorothy", "Paul", "Kimberly", "Joshua", "Emily", "Kenneth", "Donna",
                   "Kevin", "Michelle", "Brian", "Carol", "George", "Amanda", "Timothy", "Melissa", "Ronald", "Deborah",
                   "Jason", "Stephanie", "Jeffrey", "Rebecca", "Ryan", "Sharon", "Jacob", "Laura", "Gary", "Cynthia"]
    
    last_names = ["Smith", "Johnson", "Williams", "Brown", "Jones", "Garcia", "Miller", "Davis", "Rodriguez", "Martinez",
                  "Hernandez", "Lopez", "Gonzalez", "Wilson", "Anderson", "Thomas", "Taylor", "Moore", "Jackson", "Martin",
                  "Lee", "Perez", "Thompson", "White", "Harris", "Sanchez", "Clark", "Ramirez", "Lewis", "Robinson",
                  "Walker", "Young", "Allen", "King", "Wright", "Scott", "Torres", "Nguyen", "Hill", "Flores"]

    certifications = ["CPA", "CISSP", "CISA", "PMP", "Six Sigma", "OSHA-30", "AWS Solutions Architect",
                      "CCEP", "CFE", "CFA", "SHRM-CP", "Forklift Operator", "Hazmat Handler", "CDL Class A"]

    records = []
    emp_id = 1000
    for ent_id, ent_name, _, _ in ENTITIES:
        num_employees = random.randint(45, 85)
        for _ in range(num_employees):
            emp_id += 1
            fname = random.choice(first_names)
            lname = random.choice(last_names)
            dept = random.choice(departments)
            hire_date = datetime(2024, 1, 1) - timedelta(days=random.randint(30, 3650))
            
            training_completed = random.choice(["Yes", "Yes", "Yes", "No", "No"]) if ent_id not in ("ENT-003", "ENT-006") else random.choice(["Yes", "No", "No", "No"])
            
            training_date = None
            if training_completed == "Yes":
                training_date = datetime(2024, 1, 1) + timedelta(days=random.randint(0, 330))
            
            training_hours = random.randint(40, 65) if training_completed == "Yes" else random.randint(0, 35)
            
            has_cert = random.random() > 0.4
            cert = random.choice(certifications) if has_cert else "None"
            cert_expiry = None
            cert_status = "N/A"
            if has_cert:
                cert_expiry = datetime(2024, 1, 1) + timedelta(days=random.randint(-180, 365))
                cert_status = "Valid" if cert_expiry > datetime(2024, 12, 31) else "Expired"
            
            records.append({
                "Employee_ID": f"EMP-{emp_id}",
                "Entity_ID": ent_id,
                "Entity_Name": ent_name,
                "First_Name": fname,
                "Last_Name": lname,
                "Department": dept,
                "Hire_Date": hire_date.strftime("%Y-%m-%d"),
                "Annual_Training_Completed": training_completed,
                "Training_Completion_Date": training_date.strftime("%Y-%m-%d") if training_date else "",
                "Training_Hours": training_hours,
                "Certification": cert,
                "Certification_Expiry": cert_expiry.strftime("%Y-%m-%d") if cert_expiry else "",
                "Certification_Status": cert_status,
                "Compliance_Score": round(random.uniform(50, 100) if training_completed == "Yes" else random.uniform(20, 65), 1),
            })
    
    df = pd.DataFrame(records)
    df.to_csv(os.path.join(OUTPUT_DIR, "employee_records.csv"), index=False)
    print(f"Created: employee_records.csv ({len(df)} records)")
    return df


# ============================================================
# CSV 2: Compliance Violations Log
# ============================================================
def create_violations_log_csv():
    random.seed(123)
    
    violation_types = {
        "POL-101": ["Unencrypted PII data", "Missing privacy impact assessment", "Breach notification delay",
                     "Unauthorized PII access", "Missing DPA with vendor", "Deprecated encryption protocol"],
        "POL-102": ["Unflagged high-value transaction", "Late SAR filing", "Missing CDD documentation",
                     "High-risk customer onboarded without EDD", "Missing CTR", "KYC documentation expired"],
        "POL-103": ["Annual training not completed", "Expired certification", "Training hours below minimum",
                     "Missing training records", "New hire training overdue"],
        "POL-104": ["Missing vendor risk assessment", "Overdue vendor annual review", "Contract missing data protection clause",
                     "Vendor access not reviewed", "Missing vendor exit strategy"],
        "POL-105": ["Emissions exceeding threshold", "Missing environmental report", "Improper waste disposal",
                     "Missing hazmat manifests", "Water discharge violation"],
        "POL-106": ["Financial report discrepancy >5%", "Late financial report submission", "GAAP non-compliance",
                     "Missing intercompany documentation", "Revenue recognition error"],
        "POL-107": ["Late incident report", "Missing safety audit", "PPE non-compliance",
                     "Missing emergency drill", "SDS not maintained"],
        "POL-108": ["Missing MFA", "Overdue penetration test", "Outdated incident response plan",
                     "Unreported security incident", "Missing access review"],
    }

    entity_violation_counts = {
        "ENT-001": 3, "ENT-002": 8, "ENT-003": 33, "ENT-004": 5,
        "ENT-005": 29, "ENT-006": 28, "ENT-007": 1, "ENT-008": 25
    }

    entity_policy_weights = {
        "ENT-003": {"POL-101": 5, "POL-102": 8, "POL-103": 8, "POL-104": 2, "POL-105": 1, "POL-106": 5, "POL-107": 1, "POL-108": 3},
        "ENT-005": {"POL-101": 2, "POL-102": 1, "POL-103": 3, "POL-104": 2, "POL-105": 8, "POL-106": 3, "POL-107": 7, "POL-108": 3},
        "ENT-006": {"POL-101": 5, "POL-102": 1, "POL-103": 8, "POL-104": 7, "POL-105": 1, "POL-106": 1, "POL-107": 3, "POL-108": 2},
    }

    violations = []
    viol_id = 0
    for ent_id, ent_name, _, location in ENTITIES:
        count = entity_violation_counts.get(ent_id, 5)
        weights = entity_policy_weights.get(ent_id, {p: 1 for p in violation_types.keys()})
        policies = list(violation_types.keys())
        policy_weights = [weights.get(p, 1) for p in policies]
        total_w = sum(policy_weights)
        policy_probs = [w / total_w for w in policy_weights]

        for _ in range(count):
            viol_id += 1
            policy = np.random.choice(policies, p=policy_probs)
            violation = random.choice(violation_types[policy])
            severity = random.choices(["Critical", "Major", "Minor"], 
                                       weights=[0.3, 0.4, 0.3] if ent_id in ("ENT-003", "ENT-005", "ENT-006") else [0.1, 0.3, 0.6])[0]
            
            detection_date = datetime(2024, 1, 1) + timedelta(days=random.randint(0, 340))
            status = random.choice(["Open", "In Progress", "Remediated", "Escalated"])
            if severity == "Critical":
                status = random.choice(["Open", "In Progress", "Escalated"])
            
            remediation_deadline = detection_date + timedelta(days=90 if severity == "Critical" else 180 if severity == "Major" else 365)
            
            fine_amount = 0
            if severity == "Critical":
                fine_amount = random.randint(50000, 500000)
            elif severity == "Major":
                fine_amount = random.randint(10000, 100000)
            elif random.random() > 0.7:
                fine_amount = random.randint(1000, 25000)

            violations.append({
                "Violation_ID": f"VIO-{viol_id:04d}",
                "Entity_ID": ent_id,
                "Entity_Name": ent_name,
                "Location": location,
                "Policy_ID": policy,
                "Policy_Name": [p[1] for p in POLICIES if p[0] == policy][0],
                "Violation_Description": violation,
                "Severity": severity,
                "Detection_Date": detection_date.strftime("%Y-%m-%d"),
                "Status": status,
                "Remediation_Deadline": remediation_deadline.strftime("%Y-%m-%d"),
                "Estimated_Fine_USD": fine_amount,
                "Assigned_To": f"{random.choice(['John', 'Sarah', 'Mike', 'Lisa', 'David', 'Anna'])} {random.choice(['Smith', 'Johnson', 'Williams', 'Brown', 'Davis'])}",
                "Notes": random.choice([
                    "Under investigation",
                    "Remediation plan submitted",
                    "Awaiting management approval",
                    "External consultant engaged",
                    "Regulatory notice received",
                    "Root cause analysis in progress",
                    "Escalated to board level",
                    "Budget approval pending",
                    "Third-party audit recommended",
                    ""
                ])
            })

    df = pd.DataFrame(violations)
    df.to_csv(os.path.join(OUTPUT_DIR, "compliance_violations_log.csv"), index=False)
    print(f"Created: compliance_violations_log.csv ({len(df)} records)")
    return df


# ============================================================
# Excel 1: Financial Transactions
# ============================================================
def create_financial_transactions_xlsx():
    random.seed(789)
    wb = Workbook()

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_alignment = Alignment(horizontal="center", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    # Sheet 1: Transactions
    ws1 = wb.active
    ws1.title = "Transactions"
    
    txn_headers = ["Transaction_ID", "Date", "Entity_ID", "Entity_Name", "Type", "Category",
                   "Amount_USD", "Counterparty", "Country", "Risk_Flag", "AML_Review", "Review_Date", "Notes"]
    for col, header in enumerate(txn_headers, 1):
        cell = ws1.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    counterparties = [
        ("Oceanic Holdings Ltd.", "Cayman Islands", "High"),
        ("Pacific Trade Group", "Hong Kong", "Medium"),
        ("Nordic Solutions AB", "Sweden", "Low"),
        ("Meridian Consulting", "United States", "Low"),
        ("Atlantic Bridge Capital", "United Kingdom", "Low"),
        ("Sahara Development LLC", "UAE", "Medium"),
        ("Eastern Star Trading", "Singapore", "Medium"),
        ("RedRock Ventures", "United States", "Low"),
        ("Pinnacle Partners", "United States", "Low"),
        ("Blue Ocean Investments", "British Virgin Islands", "High"),
        ("GreenField Agriculture", "Brazil", "Low"),
        ("Delta Manufacturing Co.", "China", "Medium"),
        ("SilverLine Finance", "Switzerland", "Medium"),
        ("TechBridge Solutions", "India", "Low"),
        ("Crown Royal Services", "United Kingdom", "Low"),
    ]
    
    categories = ["Wire Transfer", "ACH", "Check", "Cash", "International Wire", "Internal Transfer"]
    txn_types = ["Incoming", "Outgoing"]
    
    row = 2
    txn_counter = 0
    for ent_id, ent_name, _, _ in ENTITIES:
        num_txns = random.randint(25, 50)
        for _ in range(num_txns):
            txn_counter += 1
            cp, country, cp_risk = random.choice(counterparties)
            amount = round(random.uniform(1000, 200000), 2)
            txn_type = random.choice(txn_types)
            category = random.choice(categories)
            date = datetime(2024, 1, 1) + timedelta(days=random.randint(0, 364))
            
            risk_flag = "No"
            aml_review = "N/A"
            review_date = ""
            notes = ""
            
            if amount > 50000:
                if ent_id == "ENT-003" and random.random() > 0.4:
                    risk_flag = "Yes"
                    aml_review = "Pending"
                    notes = "EDD required but not completed"
                elif random.random() > 0.8:
                    risk_flag = "Yes"
                    aml_review = random.choice(["Completed", "Pending"])
                    review_date = (date + timedelta(days=random.randint(1, 45))).strftime("%Y-%m-%d")
                    notes = "Reviewed per POL-102"
                else:
                    risk_flag = "No" if ent_id != "ENT-003" else random.choice(["Yes", "No"])
                    if risk_flag == "No" and amount > 50000:
                        aml_review = "Not Flagged"
                        if ent_id == "ENT-003":
                            notes = "VIOLATION: Exceeded $50K threshold without EDD"
            
            if cp_risk == "High":
                risk_flag = "Yes"
                if ent_id == "ENT-003":
                    aml_review = random.choice(["Not Flagged", "Pending"])
                    notes = "High-risk counterparty - review required" if aml_review == "Pending" else "VIOLATION: High-risk counterparty not flagged"
            
            if amount > 10000:
                if ent_id == "ENT-008" and random.random() > 0.85:
                    notes = "Documentation incomplete per POL-102"

            ws1.cell(row=row, column=1, value=f"TXN-{txn_counter:05d}")
            ws1.cell(row=row, column=2, value=date.strftime("%Y-%m-%d"))
            ws1.cell(row=row, column=3, value=ent_id)
            ws1.cell(row=row, column=4, value=ent_name)
            ws1.cell(row=row, column=5, value=txn_type)
            ws1.cell(row=row, column=6, value=category)
            ws1.cell(row=row, column=7, value=amount)
            ws1.cell(row=row, column=8, value=cp)
            ws1.cell(row=row, column=9, value=country)
            ws1.cell(row=row, column=10, value=risk_flag)
            ws1.cell(row=row, column=11, value=aml_review)
            ws1.cell(row=row, column=12, value=review_date)
            ws1.cell(row=row, column=13, value=notes)
            
            for col in range(1, 14):
                ws1.cell(row=row, column=col).border = thin_border
            
            row += 1

    for col in range(1, 14):
        ws1.column_dimensions[chr(64 + col) if col <= 26 else 'A' + chr(64 + col - 26)].width = 18

    # Sheet 2: Quarterly Revenue Summary
    ws2 = wb.create_sheet("Quarterly_Revenue")
    rev_headers = ["Entity_ID", "Entity_Name", "Q1_Reported", "Q1_Actual", "Q1_Discrepancy_%",
                   "Q2_Reported", "Q2_Actual", "Q2_Discrepancy_%",
                   "Q3_Reported", "Q3_Actual", "Q3_Discrepancy_%",
                   "Q4_Reported", "Q4_Actual", "Q4_Discrepancy_%"]
    for col, header in enumerate(rev_headers, 1):
        cell = ws2.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    revenue_data = [
        ("ENT-001", "GlobalTech Solutions Inc.", 52.1, 52.3, -0.4, 48.7, 48.5, 0.4, 55.2, 55.0, 0.4, 58.3, 58.1, 0.3),
        ("ENT-002", "AlphaWave Communications", 31.5, 31.2, 1.0, 29.8, 29.6, 0.7, 33.1, 32.4, 2.1, 35.2, 34.9, 0.9),
        ("ENT-003", "NovaCrest Financial Services", 45.2, 41.7, 8.3, 38.6, 38.1, 1.3, 42.8, 38.3, 11.7, 44.1, 43.2, 2.1),
        ("ENT-004", "Meridian Healthcare Group", 28.3, 28.3, 0.0, 26.1, 26.1, 0.0, 29.7, 29.7, 0.0, 31.2, 31.2, 0.0),
        ("ENT-005", "TerraVolt Energy Corp.", 67.5, 67.1, 0.6, 71.2, 70.8, 0.6, 69.8, 65.5, 6.2, 72.1, 71.5, 0.8),
        ("ENT-006", "Pinnacle Logistics Ltd.", 41.3, 41.1, 0.5, 39.7, 39.5, 0.5, 43.5, 43.2, 0.7, 45.8, 45.6, 0.4),
        ("ENT-007", "CyberNest Security", 22.1, 22.1, 0.0, 24.3, 24.3, 0.0, 25.7, 25.7, 0.0, 27.9, 27.9, 0.0),
        ("ENT-008", "AquaPure Systems", 18.5, 18.4, 0.5, 17.2, 17.1, 0.6, 19.8, 19.7, 0.5, 20.5, 20.3, 1.0),
    ]
    for row_idx, data in enumerate(revenue_data, 2):
        for col_idx, val in enumerate(data, 1):
            cell = ws2.cell(row=row_idx, column=col_idx, value=val)
            cell.border = thin_border
            if isinstance(val, float):
                cell.number_format = '#,##0.0'

    for col in range(1, 15):
        ws2.column_dimensions[chr(64 + col) if col <= 26 else 'A' + chr(64 + col - 26)].width = 18

    # Highlight discrepancies > 5%
    red_fill = PatternFill(start_color="FF6B6B", end_color="FF6B6B", fill_type="solid")
    for row_idx in range(2, 10):
        for col_idx in [5, 8, 11, 14]:
            cell = ws2.cell(row=row_idx, column=col_idx)
            if cell.value and abs(cell.value) > 5.0:
                cell.fill = red_fill
                cell.font = Font(bold=True, color="800000")

    # Sheet 3: Expense Breakdown
    ws3 = wb.create_sheet("Expense_Breakdown")
    exp_headers = ["Entity_ID", "Entity_Name", "Personnel", "Technology", "Compliance", "Legal",
                   "Operations", "Marketing", "R&D", "Facilities", "Travel", "Total"]
    for col, header in enumerate(exp_headers, 1):
        cell = ws3.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    expense_data = [
        ("ENT-001", "GlobalTech Solutions", 28.5, 12.3, 3.2, 4.1, 15.7, 8.2, 18.5, 6.3, 2.1, 98.9),
        ("ENT-002", "AlphaWave Comm.", 18.2, 15.1, 1.8, 2.3, 9.8, 6.5, 12.1, 4.2, 1.5, 71.5),
        ("ENT-003", "NovaCrest Financial", 22.1, 8.7, 0.9, 5.2, 11.3, 4.8, 3.2, 5.1, 3.1, 64.4),
        ("ENT-004", "Meridian Healthcare", 32.5, 6.8, 2.1, 3.5, 18.2, 2.1, 9.8, 7.2, 1.2, 83.4),
        ("ENT-005", "TerraVolt Energy", 35.2, 5.3, 1.1, 3.8, 42.5, 1.5, 8.7, 12.1, 2.3, 112.5),
        ("ENT-006", "Pinnacle Logistics", 28.7, 4.2, 0.8, 1.9, 35.8, 3.2, 1.5, 15.3, 1.8, 93.2),
        ("ENT-007", "CyberNest Security", 15.8, 18.5, 2.8, 1.2, 3.5, 5.1, 22.3, 2.8, 0.8, 72.8),
        ("ENT-008", "AquaPure Systems", 12.3, 3.8, 1.5, 1.1, 8.5, 2.3, 6.2, 4.5, 0.9, 41.1),
    ]
    for row_idx, data in enumerate(expense_data, 2):
        for col_idx, val in enumerate(data, 1):
            cell = ws3.cell(row=row_idx, column=col_idx, value=val)
            cell.border = thin_border
            if isinstance(val, float):
                cell.number_format = '#,##0.0'

    for col in range(1, 13):
        ws3.column_dimensions[chr(64 + col) if col <= 26 else 'A' + chr(64 + col - 26)].width = 16

    wb.save(os.path.join(OUTPUT_DIR, "financial_transactions.xlsx"))
    print("Created: financial_transactions.xlsx (3 sheets)")


# ============================================================
# Excel 2: Vendor Assessments
# ============================================================
def create_vendor_assessments_xlsx():
    random.seed(456)
    wb = Workbook()
    
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_alignment = Alignment(horizontal="center", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    ws1 = wb.active
    ws1.title = "Vendor_Registry"
    
    vendor_headers = ["Vendor_ID", "Vendor_Name", "Service_Type", "Entity_ID", "Entity_Name",
                      "Tier", "Contract_Value_USD", "Contract_Start", "Contract_End",
                      "Risk_Assessment_Done", "Last_Assessment_Date", "Risk_Rating",
                      "Data_Protection_Clause", "Annual_Review_Done", "Review_Date",
                      "Compliance_Certificate", "Issues"]
    
    for col, header in enumerate(vendor_headers, 1):
        cell = ws1.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    vendors = [
        ("VND-001", "CloudStream Technologies", "Cloud Infrastructure", "ENT-001", "GlobalTech Solutions", "Tier-1", 2500000, "2023-01-15", "2025-01-14", "Yes", "2024-02-10", "Low", "Yes", "Yes", "2024-02-15", "Valid", ""),
        ("VND-002", "SecureVault Data", "Data Backup", "ENT-001", "GlobalTech Solutions", "Tier-1", 1800000, "2022-06-01", "2025-05-31", "Yes", "2024-03-22", "Low", "Yes", "Yes", "2024-03-25", "Valid", ""),
        ("VND-003", "NetPulse Communications", "Network Services", "ENT-002", "AlphaWave Communications", "Tier-1", 3200000, "2023-04-01", "2026-03-31", "Yes", "2024-04-15", "Medium", "Yes", "Yes", "2024-05-01", "Valid", "Minor SLA breaches in Q2"),
        ("VND-004", "DataFlow Analytics", "Business Intelligence", "ENT-002", "AlphaWave Communications", "Tier-2", 450000, "2023-07-15", "2025-07-14", "Yes", "2023-08-01", "Low", "Yes", "No", "", "Valid", "Annual review overdue"),
        ("VND-005", "TransitWay Shipping", "Logistics", "ENT-006", "Pinnacle Logistics", "Tier-1", 1800000, "2022-01-01", "2025-12-31", "No", "", "", "No", "No", "", "Missing", "NO risk assessment. NO data protection clause. CRITICAL"),
        ("VND-006", "CloudRoute Data", "IT Services", "ENT-006", "Pinnacle Logistics", "Tier-1", 950000, "2023-03-15", "2026-03-14", "No", "", "", "Yes", "No", "", "Missing", "NO risk assessment on file"),
        ("VND-007", "FlexPack Materials", "Packaging Supplies", "ENT-006", "Pinnacle Logistics", "Tier-1", 1400000, "2022-09-01", "2025-08-31", "No", "", "", "No", "No", "", "Missing", "NO risk assessment. NO data protection clause. Contract value $1.4M"),
        ("VND-008", "MedData Analytics", "Health Data Analytics", "ENT-004", "Meridian Healthcare", "Tier-1", 780000, "2023-01-01", "2025-12-31", "Yes", "2024-01-20", "Medium", "Yes", "Yes", "2024-01-25", "Valid", "BAA needs update as of Sep 2024"),
        ("VND-009", "PharmaTrack Systems", "Drug Tracking", "ENT-004", "Meridian Healthcare", "Tier-2", 320000, "2023-06-01", "2025-05-31", "Yes", "2023-06-15", "Low", "Yes", "No", "", "Valid", ""),
        ("VND-010", "EcoWaste Solutions", "Waste Management", "ENT-005", "TerraVolt Energy", "Tier-1", 650000, "2022-03-01", "2025-02-28", "Yes", "2023-04-10", "High", "Yes", "No", "", "Expired", "CRITICAL: Waste disposal violations linked to this vendor"),
        ("VND-011", "DrillTech Equipment", "Equipment Supplier", "ENT-005", "TerraVolt Energy", "Tier-1", 4200000, "2021-01-01", "2026-12-31", "Yes", "2024-03-15", "Medium", "Yes", "Yes", "2024-03-20", "Valid", "Equipment maintenance issues contributing to emissions"),
        ("VND-012", "PaySecure Processing", "Payment Processing", "ENT-003", "NovaCrest Financial", "Tier-1", 1200000, "2022-01-01", "2025-12-31", "Yes", "2024-02-28", "Medium", "Yes", "Yes", "2024-03-05", "Valid", "AML interface issues reported"),
        ("VND-013", "InfoShield Compliance", "Compliance Software", "ENT-003", "NovaCrest Financial", "Tier-2", 280000, "2023-09-01", "2025-08-31", "Yes", "2023-09-15", "Low", "Yes", "No", "", "Valid", "System experiencing intermittent issues since June 2024"),
        ("VND-014", "CyberGuard Solutions", "Penetration Testing", "ENT-007", "CyberNest Security", "Tier-2", 180000, "2023-01-01", "2025-12-31", "Yes", "2024-01-10", "Low", "Yes", "Yes", "2024-01-15", "Valid", ""),
        ("VND-015", "WaterTech Instruments", "Water Testing Equipment", "ENT-008", "AquaPure Systems", "Tier-1", 520000, "2022-06-01", "2025-05-31", "Yes", "2024-07-01", "Low", "Yes", "Yes", "2024-07-05", "Valid", ""),
        ("VND-016", "SafeHarbor Insurance", "Insurance", "ENT-001", "GlobalTech Solutions", "Tier-2", 890000, "2023-01-01", "2025-12-31", "Yes", "2024-01-30", "Low", "Yes", "No", "", "Valid", ""),
        ("VND-017", "GreenEnergy Consulting", "Environmental Consulting", "ENT-005", "TerraVolt Energy", "Tier-2", 350000, "2023-06-01", "2025-05-31", "Yes", "2023-07-01", "Low", "Yes", "No", "", "Valid", "Engagement recommended to increase for remediation"),
        ("VND-018", "LogiTrack GPS", "Fleet Management", "ENT-006", "Pinnacle Logistics", "Tier-1", 680000, "2022-01-01", "2025-12-31", "Yes", "2023-02-15", "Medium", "No", "No", "", "Expired", "GPS tracking privacy concerns not addressed in contract"),
        ("VND-019", "Elite Staffing Solutions", "Temporary Staffing", "ENT-006", "Pinnacle Logistics", "Tier-2", 420000, "2023-03-01", "2025-02-28", "Yes", "2023-03-20", "Low", "No", "", "", "Valid", "Contract needs data protection clause"),
        ("VND-020", "QuantumLeap AI", "AI/ML Solutions", "ENT-001", "GlobalTech Solutions", "Tier-2", 750000, "2024-01-01", "2026-12-31", "Yes", "2024-01-05", "Medium", "Yes", "Yes", "2024-07-10", "Valid", "AI model audit recommended"),
        ("VND-021", "MarketScope Research", "Market Research", "ENT-002", "AlphaWave Communications", "Tier-3", 120000, "2023-01-01", "2025-12-31", "Yes", "2023-02-01", "Low", "Yes", "N/A", "", "Valid", ""),
        ("VND-022", "ComplianceEdge Training", "Training Services", "ENT-003", "NovaCrest Financial", "Tier-3", 85000, "2023-06-01", "2025-05-31", "Yes", "2023-07-01", "Low", "Yes", "N/A", "", "Valid", "Training platform underutilized"),
        ("VND-023", "HealthFirst Labs", "Laboratory Services", "ENT-004", "Meridian Healthcare", "Tier-1", 1100000, "2022-01-01", "2025-12-31", "Yes", "2024-02-10", "Low", "Yes", "Yes", "2024-02-15", "Valid", ""),
        ("VND-024", "PowerGrid Maintenance", "Equipment Maintenance", "ENT-005", "TerraVolt Energy", "Tier-1", 2800000, "2021-06-01", "2026-05-31", "Yes", "2024-01-20", "High", "Yes", "Yes", "2024-01-25", "Valid", "Maintenance gaps contributing to equipment failures and emissions"),
        ("VND-025", "FastFreight Carriers", "Freight Services", "ENT-006", "Pinnacle Logistics", "Tier-1", 2100000, "2022-01-01", "2025-12-31", "Yes", "2023-12-01", "Medium", "Yes", "No", "", "Valid", "Annual review overdue by 4 months"),
    ]

    for row_idx, vendor in enumerate(vendors, 2):
        for col_idx, val in enumerate(vendor, 1):
            cell = ws1.cell(row=row_idx, column=col_idx, value=val)
            cell.border = thin_border
            if col_idx == 7 and isinstance(val, (int, float)):
                cell.number_format = '#,##0'

    for col in range(1, 18):
        col_letter = chr(64 + col) if col <= 26 else 'A' + chr(64 + col - 26)
        ws1.column_dimensions[col_letter].width = 20

    # Sheet 2: Vendor Performance Scores
    ws2 = wb.create_sheet("Performance_Scores")
    perf_headers = ["Vendor_ID", "Vendor_Name", "Q1_Score", "Q2_Score", "Q3_Score", "Q4_Score",
                    "Avg_Score", "SLA_Compliance_%", "Incident_Count", "Recommendation"]
    for col, header in enumerate(perf_headers, 1):
        cell = ws2.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    perf_data = [
        ("VND-001", "CloudStream Technologies", 92, 95, 91, 93, 92.8, 99.2, 1, "Retain"),
        ("VND-002", "SecureVault Data", 88, 90, 87, 91, 89.0, 97.5, 2, "Retain"),
        ("VND-003", "NetPulse Communications", 85, 78, 82, 84, 82.3, 94.1, 4, "Monitor"),
        ("VND-005", "TransitWay Shipping", 0, 0, 0, 0, 0, 0, 0, "UNASSESSED - Risk"),
        ("VND-006", "CloudRoute Data", 0, 0, 0, 0, 0, 0, 0, "UNASSESSED - Risk"),
        ("VND-007", "FlexPack Materials", 0, 0, 0, 0, 0, 0, 0, "UNASSESSED - Risk"),
        ("VND-008", "MedData Analytics", 91, 89, 93, 90, 90.8, 98.3, 1, "Retain"),
        ("VND-010", "EcoWaste Solutions", 72, 65, 58, 61, 64.0, 78.5, 8, "REPLACE - Critical Issues"),
        ("VND-011", "DrillTech Equipment", 80, 75, 71, 73, 74.8, 88.2, 6, "Monitor - Improvement needed"),
        ("VND-012", "PaySecure Processing", 86, 84, 79, 81, 82.5, 93.8, 3, "Monitor"),
        ("VND-018", "LogiTrack GPS", 78, 76, 74, 72, 75.0, 89.0, 5, "Monitor - Privacy concerns"),
        ("VND-024", "PowerGrid Maintenance", 70, 68, 62, 65, 66.3, 82.1, 7, "ESCALATE - Performance decline"),
    ]
    for row_idx, data in enumerate(perf_data, 2):
        for col_idx, val in enumerate(data, 1):
            cell = ws2.cell(row=row_idx, column=col_idx, value=val)
            cell.border = thin_border

    for col in range(1, 11):
        ws2.column_dimensions[chr(64 + col)].width = 22

    wb.save(os.path.join(OUTPUT_DIR, "vendor_assessments.xlsx"))
    print("Created: vendor_assessments.xlsx (2 sheets)")


# ============================================================
# Create Charts (saved as images)
# ============================================================
def create_charts():
    entities = ["ENT-001", "ENT-002", "ENT-003", "ENT-004", "ENT-005", "ENT-006", "ENT-007", "ENT-008"]
    compliance_rates = [88, 79, 54, 82, 51, 61, 91, 76]
    colors = ['#2ecc71', '#f39c12', '#e74c3c', '#2ecc71', '#e74c3c', '#e74c3c', '#2ecc71', '#f39c12']

    # Chart 1: Compliance Rates Bar Chart
    fig, ax = plt.subplots(figsize=(12, 6))
    bars = ax.bar(entities, compliance_rates, color=colors, edgecolor='white', linewidth=1.5)
    ax.set_ylabel('Compliance Rate (%)', fontsize=12)
    ax.set_title('Entity-wise Compliance Rates - FY 2024', fontsize=14, fontweight='bold')
    ax.set_ylim(0, 100)
    ax.axhline(y=70, color='red', linestyle='--', alpha=0.7, label='Minimum Threshold (70%)')
    for bar, rate in zip(bars, compliance_rates):
        ax.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 1, f'{rate}%',
                ha='center', va='bottom', fontweight='bold')
    ax.legend()
    plt.tight_layout()
    plt.savefig(os.path.join(OUTPUT_DIR, "compliance_rates_chart.png"), dpi=150)
    plt.close()
    print("Created: compliance_rates_chart.png")

    # Chart 2: Violations by Policy Area
    policies = ["Data Privacy", "AML", "Training", "Vendor Mgmt", "Environmental", "Financial", "Safety", "InfoSec"]
    violation_counts = [18, 12, 28, 15, 14, 11, 16, 14]
    
    fig, ax = plt.subplots(figsize=(10, 10))
    wedges, texts, autotexts = ax.pie(violation_counts, labels=policies, autopct='%1.1f%%',
                                       colors=plt.cm.Set3.colors[:8], startangle=90,
                                       pctdistance=0.85)
    centre_circle = plt.Circle((0, 0), 0.55, fc='white')
    ax.add_artist(centre_circle)
    ax.set_title('Compliance Violations by Policy Area - FY 2024', fontsize=14, fontweight='bold')
    plt.tight_layout()
    plt.savefig(os.path.join(OUTPUT_DIR, "violations_by_policy_chart.png"), dpi=150)
    plt.close()
    print("Created: violations_by_policy_chart.png")

    # Chart 3: Quarterly Trend
    quarters = ['Q1 2024', 'Q2 2024', 'Q3 2024', 'Q4 2024']
    ent003_scores = [62, 58, 51, 47]
    ent005_scores = [68, 55, 48, 45]
    overall_scores = [78, 75, 72, 70]
    
    fig, ax = plt.subplots(figsize=(10, 6))
    ax.plot(quarters, ent003_scores, 'ro-', linewidth=2, markersize=8, label='ENT-003 (NovaCrest)')
    ax.plot(quarters, ent005_scores, 'bs-', linewidth=2, markersize=8, label='ENT-005 (TerraVolt)')
    ax.plot(quarters, overall_scores, 'g^-', linewidth=2, markersize=8, label='Overall Average')
    ax.axhline(y=70, color='orange', linestyle='--', alpha=0.7, label='Minimum Threshold')
    ax.set_ylabel('Compliance Score', fontsize=12)
    ax.set_title('Quarterly Compliance Score Trend - FY 2024', fontsize=14, fontweight='bold')
    ax.set_ylim(30, 100)
    ax.legend(loc='lower left')
    ax.grid(True, alpha=0.3)
    plt.tight_layout()
    plt.savefig(os.path.join(OUTPUT_DIR, "quarterly_trend_chart.png"), dpi=150)
    plt.close()
    print("Created: quarterly_trend_chart.png")

    # Chart 4: Risk Heatmap
    fig, ax = plt.subplots(figsize=(14, 8))
    risk_matrix = np.array([
        [5, 5, 4, 5, 5, 4, 5, 5],
        [3, 4, 4, 2, 5, 5, 5, 4],
        [1, 1, 1, 3, 4, 1, 4, 3],
        [5, 5, 5, 4, 5, 5, 5, 5],
        [3, 4, 3, 3, 1, 2, 1, 2],
        [2, 4, 1, 1, 4, 4, 3, 3],
        [5, 5, 5, 5, 5, 5, 5, 5],
        [3, 3, 3, 4, 5, 5, 4, 3],
    ])
    im = ax.imshow(risk_matrix, cmap='RdYlGn', vmin=1, vmax=5, aspect='auto')
    ax.set_xticks(range(8))
    ax.set_xticklabels(['POL-101', 'POL-102', 'POL-103', 'POL-104', 'POL-105', 'POL-106', 'POL-107', 'POL-108'], rotation=45)
    ax.set_yticks(range(8))
    ax.set_yticklabels(entities)
    for i in range(8):
        for j in range(8):
            ax.text(j, i, str(risk_matrix[i, j]), ha='center', va='center',
                    color='white' if risk_matrix[i, j] <= 2 else 'black', fontweight='bold', fontsize=12)
    ax.set_title('Risk Assessment Heatmap - FY 2024\n(1=Non-Compliant, 5=Fully Compliant)', fontsize=14, fontweight='bold')
    plt.colorbar(im, ax=ax, label='Compliance Rating')
    plt.tight_layout()
    plt.savefig(os.path.join(OUTPUT_DIR, "risk_heatmap.png"), dpi=150)
    plt.close()
    print("Created: risk_heatmap.png")


# ============================================================
# Run all generators
# ============================================================
if __name__ == "__main__":
    print("=" * 60)
    print("Generating Enterprise Compliance Dataset")
    print("=" * 60)
    print()
    
    print("[1/7] Creating Annual Compliance Report (PDF)...")
    create_compliance_report_pdf()
    print()
    
    print("[2/7] Creating Company Policy Handbook (PDF)...")
    create_policy_handbook_pdf()
    print()
    
    print("[3/7] Creating Internal Audit Notes (Word)...")
    create_audit_notes_docx()
    print()
    
    print("[4/7] Creating Management Communications (Word)...")
    create_management_comms_docx()
    print()
    
    print("[5/7] Creating Employee Records (CSV)...")
    create_employee_records_csv()
    print()
    
    print("[6/7] Creating Compliance Violations Log (CSV)...")
    create_violations_log_csv()
    print()
    
    print("[7/7] Creating Financial Transactions (Excel)...")
    create_financial_transactions_xlsx()
    print()
    
    print("[BONUS] Creating Vendor Assessments (Excel)...")
    create_vendor_assessments_xlsx()
    print()
    
    print("[BONUS] Creating Charts (PNG)...")
    create_charts()
    print()
    
    print("=" * 60)
    print("Dataset generation complete!")
    print(f"All files saved to: {os.path.abspath(OUTPUT_DIR)}")
    print("=" * 60)
    
    print("\nFiles created:")
    for f in sorted(os.listdir(OUTPUT_DIR)):
        size = os.path.getsize(os.path.join(OUTPUT_DIR, f))
        print(f"  {f:45s} {size:>10,} bytes")
