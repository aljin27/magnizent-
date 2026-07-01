"""
Magnizent v2 — Audit Follow-up Automation Tool
==========================================================
Automates supplier audit follow-up emails and scheduling comments
across two process types (IAA and AMA) via a Paragon-compatible
case management UI.

Features:
  Tab 1: Pre-check file generator (ETLM → Excel with email bodies)
  Tab 2: Paragon email sender (Selenium, R1–R5)
  Tab 3: Scheduling comment automation (Rosebread)

Usage:
    python magnizent.py

Requirements: see requirements.txt
"""
__author__ = "ALJIN"
__version__ = "2.0.0"

# ============================================================
# CONFIGURABLE CONSTANTS
# Update these to match your environment before running.
# ============================================================

# Paragon case management base URL
PARAGON_BASE_URL = "https://your-paragon-instance.example.com"

# Rosebread scheduling tool URL
ROSEBREAD_BASE_URL = "https://your-rosebread-instance.example.com"

# Default queue email addresses per process type
# These appear as defaults in the GUI — users can also type them in manually
IAA_QUEUE_EMAIL = "your-iaa-queue@example.com"
AMA_QUEUE_EMAIL = "your-ama-queue@example.com"

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import queue
import os
import re
import time
from datetime import datetime, timedelta
from calendar import monthrange
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.action_chains import ActionChains
from selenium.common.exceptions import (
    TimeoutException,
    ElementClickInterceptedException,
    WebDriverException,
    NoSuchWindowException,
)

# ============================================================
# CONFIG
# ============================================================
REGION_LANGUAGE_MAP = {
    'CN': ['EN', 'CN'],
    'VN': ['EN', 'VN'],
    'ES': ['EN', 'ES'],
    'MX': ['EN', 'ES'],
    'HN': ['EN', 'ES'],
}
DEFAULT_LANGUAGES = ['EN']
LANGUAGE_LABELS = {
    'EN': 'English',
    'CN': 'Chinese',
    'ES': 'Spanish',
    'VN': 'Vietnamese',
    'JP': 'Japanese',
}
FOLLOWUP_CONFIG = {
    1: {
        "reason_category": "Audit Report Pending",
        "reason_code": "Email Sent To Supplier",
        "annotation_dropdown": "Email Sent To Supplier",
        "mode": "new_case",
    },
    2: {
        "reason_category": "Audit Report Pending",
        "reason_code": "Email Sent To Supplier - Reminder 1",
        "resolution_reason": "Email Sent To Supplier - Reminder 1",
        "annotation_dropdown": None,
        "mode": "reply",
    },
    3: {
        "reason_category": "Audit Report Pending",
        "reason_code": "Escalated To Category Manager",
        "resolution_reason": "Escalated To Category Manager",
        "annotation_dropdown": None,
        "mode": "reply",
    },
    4: {
        "reason_category": "Audit Report Pending",
        "reason_code": "Escalated To Category Manager - Final Reminder",
        "resolution_reason": "Escalated To Category Manager - Final Reminder",
        "annotation_dropdown": None,
        "mode": "reply",
    },
    5: {
        "reason_category": "Audit Report Pending",
        "reason_code": "BU Not Responsive - Due Diligence Needed",
        "resolution_reason": "BU Not Responsive - Due Diligence Needed",
        "annotation_dropdown": None,
        "mode": "reply",
    },
}
SUBJECT_TEMPLATES = {
    1: "ACTION NEEDED - Upcoming Amazon Social Responsibility Audit Due | {sitename} | {siteid}",
    2: None,
    3: "BU ACTION NEEDED - Upcoming Amazon Social Responsibility Audit Due | {sitename} | {siteid}",
    4: "BU ACTION NEEDED - Upcoming Amazon Social Responsibility Audit Due | {sitename} | {siteid}",
    5: "BU ACTION NEEDED - Upcoming Amazon Social Responsibility Audit Due | {sitename} | {siteid}",
}
ATTACHMENT_MAP = {
    'DEFAULT': ['IAA_Guidance_EN.pdf', 'Transparency_Memory_Aid_EN.pdf'],
    'CN': ['IAA_Guidance_EN.pdf', 'Transparency_Memory_Aid_EN.pdf', 'Transparency_Memory_Aid_CN.pdf'],
    'VN': ['IAA_Guidance_EN.pdf', 'Transparency_Memory_Aid_EN.pdf', 'Transparency_Memory_Aid_VN.pdf'],
    'ES': ['IAA_Guidance_EN.pdf', 'Transparency_Memory_Aid_EN.pdf', 'Transparency_Memory_Aid_ES.pdf'],
    'MX': ['IAA_Guidance_EN.pdf', 'Transparency_Memory_Aid_EN.pdf', 'Transparency_Memory_Aid_ES.pdf'],
    'HN': ['IAA_Guidance_EN.pdf', 'Transparency_Memory_Aid_EN.pdf', 'Transparency_Memory_Aid_ES.pdf'],
}
BLURBS = {
    1: {
        'EN': """Dear Supplier,

As part of your ongoing partnership with Amazon, you are required to complete an updated SR audit by {pam_display} to demonstrate continued compliance with Amazon's Supply Chain Standards.

Failure to provide a compliant audit report by this deadline may impact your facility's eligibility for continued Amazon production.

Next Steps:
1. Immediate Action: If you have not yet scheduled audit, please initiate scheduling at least 1 month prior the report submission deadline, given audit firms typically need 6-8 weeks lead time for scheduling.
2. If Audit has been Scheduled: Please reply to this email with your planned audit date or audit window.
3. If You have a Valid Audit Report: Please submit your audit report following the instructions outlined in the attached Industry Association Audit (IAA) Guidance document.

Important Resources:
1. Amazon Supply Chain Standards (https://sustainability.aboutamazon.com/people/supply-chain?workerCount=true&engagementProgram=true&productCategory=true#section-nav-id-1)
2. Supplier Manual (https://sustainability.aboutamazon.com/people/supply-chain?workerCount=true&engagementProgram=true&productCategory=true#section-nav-id-1)
3. Industry Association Audit (IAA) Guidance (attached)

If you have questions or require clarification, please "Reply ALL" to this email.

Thank you for your continued partnership and commitment to responsible sourcing practices.""",
        'CN': """尊敬的供应商：

作为 Amazon 供应商，您的工厂应在 {pam_display} 之前进行维护审计, 以证明您符合 Amazon 的供应链标准。我们的记录显示，如果无法达到和保持这些要求，那么您的工厂可能会失去继续生产 Amazon 产品的资格，直到您能够证明合规为止。

后续步骤：
1.请立即采取行动：如果您尚未安排审计，请至少在报告提交截止日期前 1 个月开始安排审计，因为审计公司通常需要 6-8 周的时间来安排一次审计。
2.如果您的工厂已安排审计：请回复此电子邮件并提供计划的审计日期或审计窗口。
3.如果您的工厂拥有有效的审计报告，请遵循随附的行业协会审计 (IAA) 指南中的说明，与 Amazon 共享这些报告。

有用的资源：
1.Amazon 供应链标准 (https://sustainability.aboutamazon.com/people/supply-chain?workerCount=true&engagementProgram=true&productCategory=true#section-nav-id-1)
2.供应商手册 (https://sustainability.aboutamazon.com/people/supply-chain?workerCount=true&engagementProgram=true&productCategory=true#section-nav-id-1)
3.行业协会审计 (IAA) 指南（随附）

如果您有任何问题或疑虑，请回复此电子邮件。

感谢您的持续合作以及对采购行为的负责承诺。""",
        'ES': """Estimado proveedor:

Como parte de tu asociación continua con Amazon, debes completar una auditoría de SR actualizada antes del {pam_display} para demostrar que sigues cumpliendo con los estándares de la cadena de suministro de Amazon.

Si no presentas un informe de auditoría conforme antes de esta fecha límite, es posible que tu instalación pueda cumplir los requisitos para continuar con la producción de Amazon.

Próximos pasos:
1. Acción inmediata: Si aún no ha programado una auditoría, inicie la programación al menos 1 mes antes de la fecha límite de presentación del informe, dado que las firmas de auditoría suelen necesitar un plazo de 6 a 8 semanas para programar.
2. Si se ha programado una auditoría: responda a este correo electrónico con la fecha de auditoría planificada o el período de auditoría.
3. Si tiene un informe de auditoría válido: envíe su informe de auditoría siguiendo las instrucciones descritas en el documento de orientación de auditoría de la asociación industrial (IAA) adjunto.

Recursos importantes:
1. Estándares de la cadena de suministro de Amazon (https://sustainability.aboutamazon.com/people/supply-chain?workerCount=true&engagementProgram=true&productCategory=true#section-nav-id-1)
2. Manual del proveedor (https://sustainability.aboutamazon.com/people/supply-chain?workerCount=true&engagementProgram=true&productCategory=true#section-nav-id-1)
3. Guía de auditoría de asociaciones industriales (IAA) (adjunta)

Si tiene preguntas o necesita una aclaración, por favor, «Responda a TODOS» a este correo electrónico.

Gracias por su asociación continua y su compromiso con las prácticas de abastecimiento responsables.

Atentamente,""",
        'VN': """Kính gửi nhà cung cấp,

Là một phần của quan hệ đối tác đang diễn ra với Amazon, bạn được yêu cầu hoàn thành kiểm toán SR cập nhật trước {pam_display} để chứng minh việc tiếp tục tuân thủ Tiêu chuẩn Chuỗi Cung ứng của Amazon.

Việc không cung cấp báo cáo kiểm toán tuân thủ trước thời hạn này có thể ảnh hưởng đến tính đủ điều kiện của cơ sở của bạn để tiếp tục sản xuất Amazon.

Các bước tiếp theo:
Hành động ngay lập tức: Nếu bạn chưa lên lịch kiểm toán, vui lòng bắt đầu lên lịch không muộn hơn ít nhất 1 tháng trước thời hạn nộp báo cáo, vì các công ty kiểm toán thường cần thời gian thực hiện 6-8 tuần để lên lịch.
Nếu Kiểm toán đã được lên lịch: Vui lòng trả lời email này với ngày kiểm toán hoặc cửa sổ kiểm toán theo kế hoạch của bạn.
Nếu bạn có báo cáo kiểm toán hợp lệ: Vui lòng gửi báo cáo kiểm toán của bạn theo hướng dẫn được nêu trong tài liệu Hướng dẫn Kiểm toán Hiệp hội Công nghiệp (IAA) đính kèm.

Tài nguyên quan trọng:
1. Tiêu chuẩn chuỗi cung ứng của Amazon (https://sustainability.aboutamazon.com/people/supply-chain?workerCount=true&engagementProgram=true&productCategory=true#section-nav-id-1)
2. Hướng dẫn sử dụng nhà cung cấp (https://sustainability.aboutamazon.com/people/supply-chain?workerCount=true&engagementProgram=true&productCategory=true#section-nav-id-1)
3. Hướng dẫn Kiểm toán Hiệp hội Công nghiệp (IAA) (đính kèm)

Nếu bạn có thắc mắc hoặc yêu cầu làm rõ, vui lòng "Trả lời TẤT CẢ" cho email này.

Cảm ơn bạn đã liên tục hợp tác và cam kết thực hành tìm nguồn cung ứng có trách nhiệm.""",
    },
    2: {
        'EN': """Dear Supplier,

This is a reminder that your factory is due for a maintenance audit before {pam_display} to demonstrate compliance with Amazon's Supply Chain Standards.

Failure to meet and maintain these requirements may result in your factory losing eligibility for continued Amazon production until you can demonstrate compliance. Please see below for next steps.

Next Steps:
1. Immediate Action: If you have not yet scheduled audit, please initiate scheduling at least 1 month prior the report submission deadline, given audit firms typically need 6-8 weeks lead time for scheduling.
2. If Audit has been Scheduled: Please reply to this email with your planned audit date or audit window.
3. If You have a Valid Audit Report: Please submit your audit report following the instructions outlined in the attached Industry Association Audit (IAA) Guidance document.

If you have questions or require clarification, please "Reply ALL" to this email.

Thank you for your continued partnership and commitment to responsible sourcing practices.""",
        'CN': """尊敬的供应商,

这封电子邮件旨在提醒您，您的工厂应在 {pam_display} 之前进行维护审计，证明符合 Amazon 的供应链标准。

如果无法达到和保持这些要求，那么您的工厂可能会失去继续生产 Amazon 产品的资格，直到您能够证明合规为止。有关后续步骤，请见下文。

后续步骤：
1.请立即采取行动：如果您尚未安排审计，请至少在报告提交截止日期前 1 个月开始安排审计，因为审计公司通常需要 6-8 周的时间来安排一次审计。
2.如果您的工厂已安排审计：请回复此电子邮件并提供计划的审计日期或审计窗口。
3.如果您的工厂拥有有效的审计报告，请遵循随附的行业协会审计 (IAA) 指南中的说明，与 Amazon 共享这些报告。

如果您有任何问题或疑虑，请回复此电子邮件。

感谢您的持续合作以及对采购行为的负责承诺。""",
        'ES': """Estimado proveedor:

Te recordamos que tu fábrica debe realizar una auditoría de mantenimiento antes del {pam_display} para demostrar que cumple con los estándares de cadena de suministro de Amazon.

Si no cumples y mantienes estos requisitos, es posible que tu fábrica pierda los requisitos para continuar con la producción en Amazon hasta que puedas demostrar su cumplimiento. Consulte a continuación los pasos a seguir.

Próximos pasos:
Acción inmediata: Si aún no ha programado una auditoría, inicie la programación al menos 1 mes antes de la fecha límite de presentación del informe, dado que las firmas de auditoría suelen necesitar un plazo de 6 a 8 semanas para programar.
Si se ha programado una auditoría: responda a este correo electrónico con la fecha de auditoría planificada o el período de auditoría.
Si tiene un informe de auditoría válido: envíe su informe de auditoría siguiendo las instrucciones descritas en el documento de orientación de auditoría de la asociación industrial (IAA) adjunto.

Si tiene preguntas o necesita una aclaración, por favor, «Responda a TODOS» a este correo electrónico.

Gracias por su asociación continua y su compromiso con las prácticas de abastecimiento responsables.

Atentamente,""",
        'VN': """Kính gửi nhà cung cấp,

Đây là lời nhắc nhở rằng nhà máy của bạn phải kiểm toán bảo trì trước {pam_display} để chứng minh sự tuân thủ các Tiêu chuẩn Chuỗi Cung ứng của Amazon.

Việc không đáp ứng và duy trì các yêu cầu này có thể dẫn đến việc nhà máy của bạn mất đủ điều kiện để tiếp tục sản xuất trên Amazon cho đến khi bạn có thể chứng minh được sự tuân thủ. Vui lòng xem bên dưới để biết các bước tiếp theo.

Các bước tiếp theo:
Hành động ngay lập tức: Nếu bạn chưa lên lịch kiểm toán, vui lòng bắt đầu lên lịch ít nhất 1 tháng trước thời hạn nộp báo cáo, vì các công ty kiểm toán thường cần thời gian thực hiện 6-8 tuần để lên lịch.
Nếu Kiểm toán đã được lên lịch: Vui lòng trả lời email này với ngày kiểm toán hoặc cửa sổ kiểm toán theo kế hoạch của bạn.
Nếu bạn có báo cáo kiểm toán hợp lệ: Vui lòng gửi báo cáo kiểm toán của bạn theo hướng dẫn được nêu trong tài liệu Hướng dẫn Kiểm toán Hiệp hội Công nghiệp (IAA) đính kèm.

Nếu bạn có thắc mắc hoặc yêu cầu làm rõ, vui lòng "Trả lời TẤT CẢ" cho email này.

Cảm ơn bạn đã liên tục hợp tác và cam kết thực hành tìm nguồn cung ứng có trách nhiệm.""",
    },
    3: {
        'EN': """Hi Sourcing Team,

The Social Responsibility audit report of the Site: {sitename} ({siteid}) expires in {pam_display}. The site has received reminder emails previously and confirmed to provide audit report by {pam_month_year}.The site has received 2 reminder emails previously and we ask you to connect with the site and request them to confirm whether they will conduct a Social Responsibility audit this month in order to remain compliant with Amazon's Supplier Code of Conduct (https://sustainability.aboutamazon.com/people/supply-chain).

Your response will be expected on or before {response_deadline}""",
    },
    4: {
        'EN': """Hi Sourcing Team,

We previously sent a notification regarding Industry Association Audit (IAA) Maintenance Audit Report submission from the site. The site will have to conduct a Social Responsibility audit by {pam_display} in order to remain compliant with Amazon's Supplier Code of Conduct (https://sustainability.aboutamazon.com/people/supply-chain).

Please help us follow on the below request regarding IAA Maintenance Audit Report from the supplier for {sitename} ({siteid}).

Your response will be expected on or before {response_deadline}.""",
    },
    5: {
        'EN': """Hi Sourcing Team,

As we have not heard back so far regarding Industry Association Audit (IAA) Maintenance Audit Report submission, we are resolving this case and will rely on the sourcing team to initiate a new case to process this supplier's SR qualification.

Please note that failure to complete these steps will result in the suppliers not gaining or losing their approval for production.

You can review this supplier's latest approval status in this report for Private Brands:
Private Brands: [INTERNAL_REPORT_LINK]

You can raise TT following the quicklink [INTERNAL_TICKET_LINK] whenever audit report is available for the supplier.""",
    },
}

# ============================================================
# AMA-SPECIFIC CONFIGURATIONS
# ============================================================
AMA_FOLLOWUP_CONFIG = {
    1: {
        "reason_category": "Audit Scheduling - In Progress",
        "reason_code": "Audit Notification Sent To Supplier",
        "annotation_dropdown": "Audit Notification Sent To Supplier",
        "annotation_text": "AMA Pre Audit Notification sent to Supplier",
        "mode": "new_case",
        "select_resolved_on_create": True,
    },
}
AMA_REGION_LANGUAGE_MAP = {'JP': ['EN', 'JP']}
AMA_DEFAULT_LANGUAGES = ['EN']
AMA_SUBJECT_TEMPLATES = {
    1: "RESPONSE NEEDED - Upcoming Amazon Social Responsibility Audit Due | {sitename} | {siteid}",
}
AMA_ATTACHMENT_MAP = {
    'DEFAULT': ['AMA_Guidance_EN.pdf', 'AMA_Transparency_Guide_EN.pdf'],
    'JP': ['AMA_Guidance_EN.pdf', 'AMA_Guidance_JP.pdf', 'AMA_Transparency_Guide_EN.pdf', 'AMA_Transparency_Guide_JP.pdf'],
    'CN': ['AMA_Guidance_EN.pdf', 'AMA_Guidance_CN.pdf', 'AMA_Transparency_Guide_EN.pdf', 'AMA_Transparency_Guide_CN.pdf'],
    'VN': ['AMA_Guidance_EN.pdf', 'AMA_Guidance_VN.pdf', 'AMA_Transparency_Guide_EN.pdf', 'AMA_Transparency_Guide_VN.pdf'],
    'ES': ['AMA_Guidance_EN.pdf', 'AMA_Guidance_ES.pdf', 'AMA_Transparency_Guide_EN.pdf', 'AMA_Transparency_Guide_ES.pdf'],
}
AMA_BLURBS = {
    1: {
        'EN': """Dear Supplier,

As an Amazon supplier, your factory is due for a Social Responsibility (SR) audit by {pam_display}. This audit is required by Amazon to demonstrate ongoing compliance with our Supply Chain Standards (amzn.to/supply-chain-standards).

Amazon suppliers undergo periodic maintenance SR audits. Please review the Supply Chain Standards Manual (amzn.to/supply-chain-standards) for guidance and resources to help meet or exceed our standards.

Additionally, we would like to inform you that Amazon accepts audits from various industry associations as an alternative to Amazon-managed audits. Industry association audits are third-party social compliance audits supported by non-profit and multi-stakeholder programs and are accepted by other brands in specific industries. Benefits of undergoing these audits include: 1) reducing the total number of audits at your facility as multiple brands may accept the audit, 2) scheduling audits at your convenience, and 3) access to robust tools and e-learning materials.

For details on the types of industry association audits Amazon accepts and how to submit audit reports, please see the attached resources.

Action Required:
Please reply to this email within {response_deadline} to confirm whether you will conduct an industry association audit. If we do not hear from you by this date, Amazon will schedule an Amazon-managed audit.

If you have any questions, please contact Amazon.

Best regards,""",
        'JP': """サプライヤー御中、

Amazon のサプライヤーとして、貴社の工場は社会的責任（SR）の監査を {pam_display} までに受ける必要があります。この監査は、サプライヤーが当社のサプライチェーン基準（amzn.to/supply-chain-standards）を継続的に遵守していることを証明するために Amazon が義務付けているものです。

対応：
業界団体監査を実施するかどうかを {response_deadline} 以内に、このメールにご返信ください。この期日までに連絡がない場合、Amazon が管理する監査の日程を定めます。

何卒よろしくお願い申し上げます。""",
    },
}

# ============================================================
# PROCESS_CONFIGS
# ============================================================
PROCESS_CONFIGS = {
    'IAA': {
        'label': 'IAA (Industry Association Audit)',
        'default_queue': IAA_QUEUE_EMAIL,
        'reminder_options': [1, 2, 3, 4, 5],
        'followup_config': FOLLOWUP_CONFIG,
        'subject_templates': SUBJECT_TEMPLATES,
        'attachment_map': ATTACHMENT_MAP,
        'blurbs': BLURBS,
        'scheduling_comment_prefix': 'IAA',
        'language_map': REGION_LANGUAGE_MAP,
        'default_languages': DEFAULT_LANGUAGES,
    },
    'AMA': {
        'label': 'AMA (Amazon Manufacturing Audit)',
        'default_queue': AMA_QUEUE_EMAIL,
        'reminder_options': [1],
        'followup_config': AMA_FOLLOWUP_CONFIG,
        'subject_templates': AMA_SUBJECT_TEMPLATES,
        'attachment_map': AMA_ATTACHMENT_MAP,
        'blurbs': AMA_BLURBS,
        'scheduling_comment_prefix': 'AMA',
        'language_map': AMA_REGION_LANGUAGE_MAP,
        'default_languages': AMA_DEFAULT_LANGUAGES,
    },
}

# ============================================================
# PAM UTILS
# ============================================================
MONTH_MAP = {
    'jan': 1, 'january': 1, 'feb': 2, 'february': 2,
    'mar': 3, 'march': 3, 'apr': 4, 'april': 4,
    'may': 5, 'jun': 6, 'june': 6, 'jul': 7, 'july': 7,
    'aug': 8, 'august': 8, 'sep': 9, 'september': 9,
    'oct': 10, 'october': 10, 'nov': 11, 'november': 11,
    'dec': 12, 'december': 12,
}
MONTH_ABBR = {1:'JAN',2:'FEB',3:'MAR',4:'APR',5:'MAY',6:'JUN',
              7:'JUL',8:'AUG',9:'SEP',10:'OCT',11:'NOV',12:'DEC'}
MONTH_FULL = {1:'January',2:'February',3:'March',4:'April',5:'May',6:'June',
              7:'July',8:'August',9:'September',10:'October',11:'November',12:'December'}

def convert_pam(planned_audit_month):
    if isinstance(planned_audit_month, (pd.Timestamp, datetime)):
        month = planned_audit_month.month
        year = planned_audit_month.year
        last_day = monthrange(year, month)[1]
        return (f"{year} {str(month).zfill(2)} {str(last_day).zfill(2)}",
                f"{str(last_day).zfill(2)}/{MONTH_ABBR[month]}/{year}",
                f"{MONTH_FULL[month]} {year}")
    raw = str(planned_audit_month).strip()
    month = None
    year = None
    parts = raw.replace('-', ' ').replace('/', ' ').split()
    for part in parts:
        part_clean = part.strip().lower()
        if part_clean in MONTH_MAP:
            month = MONTH_MAP[part_clean]
        elif part.isdigit() and len(part) == 4:
            year = int(part)
        elif part.isdigit() and 1 <= int(part) <= 12 and month is None:
            month = int(part)
    if month is None or year is None:
        raise ValueError(
            f"Could not parse planned_audit_month: '{planned_audit_month}'. "
            f"Expected format like 'Mar 2026' or '2026-03'.")
    last_day = monthrange(year, month)[1]
    return (f"{year} {str(month).zfill(2)} {str(last_day).zfill(2)}",
            f"{str(last_day).zfill(2)}/{MONTH_ABBR[month]}/{year}",
            f"{MONTH_FULL[month]} {year}")

def calculate_response_deadline(days=7):
    deadline = datetime.now() + timedelta(days=days)
    return deadline.strftime(f"%d/{MONTH_ABBR[deadline.month]}/%Y")

def calculate_response_deadline_bd(business_days=15):
    current = datetime.now()
    added = 0
    while added < business_days:
        current += timedelta(days=1)
        if current.weekday() < 5:
            added += 1
    return current.strftime(f"%d/{MONTH_ABBR[current.month]}/%Y")

def calculate_response_deadline_cd(calendar_days=15):
    deadline = datetime.now() + timedelta(days=calendar_days)
    return deadline.strftime(f"%d/{MONTH_ABBR[deadline.month]}/%Y")

# ============================================================
# PRE-CHECK CONSTANTS
# ============================================================
REQUIRED_ETLM_COLS = [
    'audit_id', 'auditstatus', 'auditstandard', 'businessunits', 'audittype',
    'siteid', 'sitestatus', 'planned_audit_month', 'scheduletype',
    'schedulingcomment', 'companyname', 'sitename', 'sitelocation',
]
PRECHECK_COLUMNS = [
    'audit_id', 'siteid', 'To', 'CC', 'Subject', 'Body',
    'Attachment', 'AttachmentCount', 'CaseID', 'ReminderType', 'Status', 'SentDate',
]
BLURB_SEPARATOR = "\n\n" + "=" * 50 + "\n\n"

# ============================================================
# COUNTRY CODE MAP
# ============================================================
COUNTRY_CODE_MAP = {
    'china':'CN','vietnam':'VN','spain':'ES','mexico':'MX','honduras':'HN',
    'india':'IN','united states':'US','usa':'US','united kingdom':'GB','uk':'GB',
    'brazil':'BR','japan':'JP','south korea':'KR','korea':'KR','indonesia':'ID',
    'thailand':'TH','malaysia':'MY','philippines':'PH','taiwan':'TW','bangladesh':'BD',
    'cambodia':'KH','myanmar':'MM','pakistan':'PK','sri lanka':'LK','turkey':'TR',
    'egypt':'EG','ethiopia':'ET','kenya':'KE','south africa':'ZA','nigeria':'NG',
    'germany':'DE','france':'FR','italy':'IT','portugal':'PT','poland':'PL',
    'romania':'RO','colombia':'CO','peru':'PE','chile':'CL','argentina':'AR',
    'guatemala':'GT','el salvador':'SV','nicaragua':'NI','costa rica':'CR',
    'dominican republic':'DO','haiti':'HT','jordan':'JO','morocco':'MA',
    'tunisia':'TN','canada':'CA','australia':'AU',
}

def resolve_country_code(sitelocation):
    raw = str(sitelocation).strip()
    if len(raw) == 2 and raw.isalpha():
        return raw.upper()
    lookup = raw.lower()
    code = COUNTRY_CODE_MAP.get(lookup)
    if code:
        return code
    for country_name, country_code in COUNTRY_CODE_MAP.items():
        if country_name in lookup or lookup in country_name:
            return country_code
    return raw.upper()

# ============================================================
# COLUMN ALIAS MAP
# ============================================================
COLUMN_ALIASES = {
    'audit_status':'auditstatus','site_status':'sitestatus','site_location':'sitelocation',
    'name':'sitename','company_name':'companyname','site_name':'sitename','site_id':'siteid',
    'audit_type':'audittype','audit_standard':'auditstandard','business_units':'businessunits',
    'schedule_type':'scheduletype','scheduling_comment':'schedulingcomment',
    'scheduling_comments':'schedulingcomment',
}

def load_etlm(filepath):
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"ETLM file not found: {filepath}")
    xls = pd.ExcelFile(filepath)
    df = None
    selected_sheet = None
    for sheet_name in xls.sheet_names:
        try:
            temp_df = pd.read_excel(filepath, sheet_name=sheet_name)
        except Exception:
            continue
        if temp_df.empty or len(temp_df) < 1:
            continue
        temp_cols = [str(c).strip().lower().replace(' ', '_') for c in temp_df.columns]
        has_audit_id = ('audit_id' in temp_cols or 'auditid' in temp_cols)
        has_siteid = ('siteid' in temp_cols or 'site_id' in temp_cols)
        if has_audit_id and has_siteid:
            df = temp_df
            selected_sheet = sheet_name
            break
        elif has_audit_id:
            if df is None:
                df = temp_df
                selected_sheet = sheet_name
    if df is None:
        df = pd.read_excel(filepath, sheet_name=0)
        selected_sheet = xls.sheet_names[0]
    df.columns = [str(c).strip().lower().replace(' ', '_') for c in df.columns]
    rename_map = {}
    for col in df.columns:
        if col in COLUMN_ALIASES:
            target = COLUMN_ALIASES[col]
            if target not in df.columns and target not in rename_map.values():
                rename_map[col] = target
    if rename_map:
        df.rename(columns=rename_map, inplace=True)
    if 'companyname' not in df.columns:
        df['companyname'] = df['sitename'] if 'sitename' in df.columns else ''
    if 'sitename' not in df.columns:
        df['sitename'] = df['companyname'] if 'companyname' in df.columns else ''
    if 'sitelocation' not in df.columns:
        for fallback_col in ['country', 'location', 'site_country']:
            if fallback_col in df.columns:
                df['sitelocation'] = df[fallback_col]
                break
        else:
            df['sitelocation'] = ''
    missing = [c for c in REQUIRED_ETLM_COLS if c not in df.columns]
    if missing:
        raise ValueError(
            f"Missing columns in ETLM file: {missing}\n\n"
            f"Sheet used: '{selected_sheet}'\n"
            f"Available columns after normalization: {list(df.columns)}\n\n"
            f"Please verify your ETLM file has the required columns."
        )
    df = df.dropna(subset=['audit_id'])
    df = df[df['audit_id'].astype(str).str.strip() != '']
    df = df.reset_index(drop=True)
    return df

def run_prechecks(df, reminder_type):
    errors = []
    critical_cols = ['audit_id', 'companyname', 'sitelocation', 'siteid', 'sitename']
    for idx, row in df.iterrows():
        row_num = idx + 2
        for col in critical_cols:
            if pd.isna(row.get(col)) or str(row.get(col, '')).strip() == '':
                errors.append(f"Row {row_num}: Missing '{col}'")
        if reminder_type <= 4:
            if pd.isna(row.get('planned_audit_month')) or str(row['planned_audit_month']).strip() == '':
                errors.append(f"Row {row_num}: Missing 'planned_audit_month'")
            else:
                try:
                    convert_pam(row['planned_audit_month'])
                except ValueError as e:
                    errors.append(f"Row {row_num}: {e}")
    return errors

def get_languages_for_process(sitelocation, reminder_type, language_map=None, default_languages=None):
    if reminder_type in [3, 4, 5]:
        return ['EN']
    code = resolve_country_code(sitelocation)
    lang_map = language_map or REGION_LANGUAGE_MAP
    default_langs = default_languages or DEFAULT_LANGUAGES
    return lang_map.get(code, default_langs)

def generate_subject_line_for_process(row, reminder_type, pam_display, subject_templates):
    template = subject_templates.get(reminder_type)
    if template is None:
        return ""
    variables = {
        'audit_id': row['audit_id'],
        'companyname': row['companyname'],
        'siteid': row.get('siteid', ''),
        'sitename': row.get('sitename', ''),
        'pam_display': pam_display,
    }
    return template.format(**variables)

def assemble_body_for_process(reminder_type, sitelocation, variables, blurbs,
                               language_map=None, default_languages=None):
    code = resolve_country_code(sitelocation)
    if reminder_type in [3, 4, 5]:
        lang_list = ['EN']
    else:
        lang_map = language_map or REGION_LANGUAGE_MAP
        default_langs = default_languages or DEFAULT_LANGUAGES
        lang_list = lang_map.get(code, default_langs)
    blurb_parts = []
    for lang in lang_list:
        template = blurbs[reminder_type].get(lang, blurbs[reminder_type]['EN'])
        filled = template.format(**variables)
        blurb_parts.append(filled)
    return "\n\n".join(blurb_parts)

def get_attachments_for_process(sitelocation, reminder_type, attachment_map):
    if reminder_type not in [1, 2]:
        return []
    code = resolve_country_code(sitelocation)
    return attachment_map.get(code, attachment_map['DEFAULT'])

def generate_precheck_file(filepath, reminder_type, process_type='IAA',
                            log_callback=None, progress_callback=None):
    log = log_callback or print
    set_progress = progress_callback or (lambda x: None)
    cfg = PROCESS_CONFIGS[process_type]
    process_label = cfg['label']
    blurbs = cfg['blurbs']
    subject_templates = cfg['subject_templates']
    attachment_map_cfg = cfg['attachment_map']
    language_map = cfg.get('language_map', REGION_LANGUAGE_MAP)
    default_languages = cfg.get('default_languages', DEFAULT_LANGUAGES)

    log("=" * 50, 'HEADER')
    log(f" PRE-CHECK FILE GENERATOR ({process_label})", 'HEADER')
    log("=" * 50, 'HEADER')
    log("\n[1/5] Loading ETLM file...", 'INFO')
    df = load_etlm(filepath)
    log(f"  Loaded {len(df)} rows from {os.path.basename(filepath)}", 'INFO')
    log("[2/5] Running pre-checks...", 'INFO')
    errors = run_prechecks(df, reminder_type)
    if errors:
        log("\n PRE-CHECK FAILED:", 'ERROR')
        for e in errors:
            log(f"  - {e}", 'ERROR')
        log(f"\n  Total errors: {len(errors)}", 'ERROR')
        return None
    log("  All pre-checks passed.", 'SUCCESS')
    log(f"[3/5] Generating {process_type} Reminder {reminder_type} for all rows...", 'INFO')

    response_deadline = calculate_response_deadline(7)
    response_deadline_15bd = calculate_response_deadline_bd(15)
    response_deadline_15cd = calculate_response_deadline_cd(15)
    log(f"  Response deadline (today + 7 days): {response_deadline}", 'INFO')
    if process_type == 'AMA':
        log(f"  Response deadline (15 calendar days): {response_deadline_15cd}", 'INFO')

    output_rows = []
    total = len(df)
    for idx, row in df.iterrows():
        set_progress((idx / total) * 100)
        pam_internal = pam_display = pam_month_year = ''
        if reminder_type <= 4:
            pam_internal, pam_display, pam_month_year = convert_pam(row['planned_audit_month'])
        languages = get_languages_for_process(
            row['sitelocation'], reminder_type, language_map, default_languages)
        lang_note = " | ".join([LANGUAGE_LABELS.get(l, l) for l in languages])
        variables = {
            'audit_id': row['audit_id'],
            'companyname': row['companyname'],
            'siteid': row.get('siteid', ''),
            'sitename': row.get('sitename', ''),
            'sitelocation': row['sitelocation'],
            'auditstatus': row.get('auditstatus', ''),
            'scheduletype': row.get('scheduletype', ''),
            'pam': pam_internal,
            'pam_display': pam_display,
            'pam_month_year': pam_month_year,
            'response_deadline': response_deadline_15cd if process_type == 'AMA' else response_deadline,
            'response_deadline_15bd': response_deadline_15bd,
            'response_deadline_15cd': response_deadline_15cd,
            'lang_note': lang_note,
        }
        subject = generate_subject_line_for_process(
            row, reminder_type, pam_display, subject_templates)
        body = assemble_body_for_process(
            reminder_type, row['sitelocation'], variables, blurbs,
            language_map, default_languages)
        attachments = get_attachments_for_process(
            row['sitelocation'], reminder_type, attachment_map_cfg)
        attachment_str = " | ".join(attachments) if attachments else "N/A"
        output_rows.append({
            'audit_id': row['audit_id'], 'siteid': row.get('siteid', ''),
            'To': '', 'CC': '', 'Subject': subject, 'Body': body,
            'Attachment': attachment_str, 'AttachmentCount': len(attachments),
            'CaseID': '', 'ReminderType': reminder_type, 'Status': '', 'SentDate': '',
        })

    log("[4/5] Building output file...", 'INFO')
    output_df = pd.DataFrame(output_rows, columns=PRECHECK_COLUMNS)
    os.makedirs('output', exist_ok=True)
    input_filename = os.path.splitext(os.path.basename(filepath))[0]
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    output_filename = f"{input_filename}_{process_type}_R{reminder_type}_precheck_{timestamp}.xlsx"
    output_path = os.path.join('output', output_filename)

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        output_df.to_excel(writer, sheet_name='Data', index=False)
        ws = writer.sheets['Data']
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="2E86AB", end_color="2E86AB", fill_type="solid")
        for col_idx in range(1, len(PRECHECK_COLUMNS) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
        for col_letter, width in {'A':20,'B':20,'C':35,'D':35,'E':50,
                                   'F':80,'G':60,'H':15,'I':15,'J':15,'K':15,'L':20}.items():
            ws.column_dimensions[col_letter].width = width

    set_progress(100)
    log(f"[5/5] Export complete!\n", 'SUCCESS')
    log(f"  Output file : {output_path}", 'SUCCESS')
    log(f"  Total rows  : {len(output_df)}", 'INFO')
    log(f"  Process     : {process_type}", 'INFO')
    log(f"  Reminder    : {reminder_type}", 'INFO')
    if reminder_type in [1, 2]:
        default_count = len(attachment_map_cfg.get('DEFAULT', []))
        bilingual = len(output_df[output_df['AttachmentCount'] > default_count])
        log(f"  Bilingual   : {bilingual} rows", 'INFO')
        log(f"  English-only: {len(output_df) - bilingual} rows", 'INFO')
    else:
        log(f"  Attachments : None (R{reminder_type})", 'INFO')
    if reminder_type == 2:
        log(f"\n  NOTE: R2 is a reply. Subject column is empty.", 'WARNING')
    elif reminder_type == 3:
        log(f"\n  NOTE: R3 is an escalation with new recipients.", 'WARNING')
    elif reminder_type >= 4:
        log(f"\n  NOTE: R{reminder_type} is a reply.", 'WARNING')
    log("=" * 50, 'HEADER')
    return output_path

# ============================================================
# SELENIUM HELPERS
# ============================================================
def is_browser_alive(driver):
    try:
        driver.current_url
        return True
    except:
        return False

def scroll_element_to_center(driver, element):
    driver.execute_script("""
        var element = arguments[0];
        var elementRect = element.getBoundingClientRect();
        var absoluteElementTop = elementRect.top + window.pageYOffset;
        var middle = absoluteElementTop - (window.innerHeight / 2);
        window.scrollTo(0, middle + 100);
    """, element)
    time.sleep(0.5)

def click_element_safely(driver, element, log=None):
    scroll_element_to_center(driver, element)
    try:
        element.click()
        return True
    except:
        pass
    try:
        driver.execute_script("arguments[0].click();", element)
        return True
    except:
        pass
    try:
        ActionChains(driver).move_to_element(element).pause(0.3).click().perform()
        return True
    except:
        pass
    return False

def send_keys_safely(driver, element, text, log=None):
    scroll_element_to_center(driver, element)
    try:
        driver.execute_script("arguments[0].focus();", element)
        time.sleep(0.3)
        element.clear()
        element.send_keys(text)
        return True
    except:
        pass
    try:
        driver.execute_script("arguments[0].click();", element)
        time.sleep(0.3)
        element.clear()
        element.send_keys(text)
        return True
    except:
        pass
    return False

def click_element_safe(driver, wait, selectors, timeout=15):
    for by, value in selectors:
        try:
            element = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((by, value)))
            click_element_safely(driver, element)
            return True
        except:
            continue
    return False

def find_element_safe(driver, wait, selectors, timeout=10):
    for by, value in selectors:
        try:
            element = WebDriverWait(driver, timeout).until(
                EC.presence_of_element_located((by, value)))
            scroll_element_to_center(driver, element)
            return element
        except:
            continue
    return None

def clear_email_tags(driver, log):
    try:
        for btn in driver.find_elements(By.XPATH, "//button[@aria-label='Remove tag']"):
            try:
                click_element_safely(driver, btn, log)
                time.sleep(0.3)
            except:
                pass
    except:
        pass

# ============================================================
# FAST TOKEN FIELD FILLERS - FIXED
# ============================================================
def _fill_email_token_field(driver, value, field_index, field_name, log):
    for attempt in range(3):
        try:
            # Always re-query fresh - DOM may have been rebuilt after clear
            inputs = driver.find_elements(
                By.XPATH,
                "//input[@placeholder='Enter emails separated by a space, comma, or semicolon.']")
            if len(inputs) <= field_index:
                log(f"  {field_name} input not found (attempt {attempt+1})", 'WARNING')
                time.sleep(1)
                continue
            field = inputs[field_index]
            # Scroll + JS click to ensure focus
            driver.execute_script(
                "arguments[0].scrollIntoView({block:'center'});", field)
            time.sleep(0.3)
            driver.execute_script("arguments[0].click();", field)
            time.sleep(0.4)
            # Clear any residual value
            field.send_keys(Keys.CONTROL + 'a')
            field.send_keys(Keys.DELETE)
            time.sleep(0.2)
            # JS-set value to avoid UI lag
            driver.execute_script(
                "arguments[0].value = arguments[1];"
                "arguments[0].dispatchEvent(new Event('input',{bubbles:true}));"
                "arguments[0].dispatchEvent(new Event('change',{bubbles:true}));",
                field, value)
            time.sleep(0.3)
            # Trigger tokenization with Enter (more reliable than TAB)
            field.send_keys(Keys.RETURN)
            time.sleep(0.5)
            # Verify token was created
            token_count = driver.execute_script("""
                var fieldIndex = arguments[0];
                var inputs = document.querySelectorAll(
                    "input[placeholder*='Enter emails']");
                if (inputs.length > fieldIndex) {
                    var container = inputs[fieldIndex].parentElement;
                    var tags = 0;
                    Array.from(container.children).forEach(function(c) {
                        if (c.tagName !== 'INPUT') {
                            var r = c.getBoundingClientRect();
                            if (r.width > 0 && r.height > 0) tags++;
                        }
                    });
                    return tags;
                }
                return -1;
            """, field_index)
            if token_count and token_count > 0:
                log(f"  {field_name} filled ({token_count} token(s))", 'SUCCESS')
                return True
            # Fallback: try TAB if Enter didn't tokenize
            inputs2 = driver.find_elements(
                By.XPATH,
                "//input[@placeholder='Enter emails separated by a space, comma, or semicolon.']")
            if len(inputs2) > field_index:
                inputs2[field_index].send_keys(Keys.TAB)
                time.sleep(0.5)
                log(f"  {field_name} filled via TAB fallback", 'SUCCESS')
                return True
        except Exception as e:
            log(f"  {field_name} attempt {attempt+1} error: {e}", 'WARNING')
            time.sleep(0.5)
    log(f"  Could not fill {field_name}", 'WARNING')
    return False

def _fill_subject_field(driver, value, log):
    for xpath in [
        "//input[@placeholder='This field is required.']",
        "//input[@name='subject']",
        "//span[text()='Subject']/../../..//input",
    ]:
        try:
            subj = WebDriverWait(driver, 6).until(
                EC.presence_of_element_located((By.XPATH, xpath)))
            driver.execute_script(
                "arguments[0].scrollIntoView({block:'center'});", subj)
            time.sleep(0.3)
            # Clear first
            driver.execute_script(
                "arguments[0].focus();"
                "arguments[0].value = '';"
                "arguments[0].dispatchEvent(new Event('input',{bubbles:true}));",
                subj)
            time.sleep(0.2)
            # Set value via JS dispatch chain
            driver.execute_script(
                "arguments[0].value = arguments[1];"
                "arguments[0].dispatchEvent(new Event('input',{bubbles:true}));"
                "arguments[0].dispatchEvent(new Event('change',{bubbles:true}));"
                "arguments[0].dispatchEvent(new KeyboardEvent('keyup',{bubbles:true}));",
                subj, value)
            time.sleep(0.3)
            entered = subj.get_attribute('value') or ''
            if entered.strip():
                log("  Subject filled", 'SUCCESS')
                return True
        except Exception:
            continue
    log("  Could not find Subject field", 'WARNING')
    return False

# ============================================================
# R3/R4/R5 FIELD CLEARING HELPERS
# ============================================================
def _is_tag_field_empty(driver, field, field_index):
    try:
        input_value = field.get_attribute('value') or ''
        if input_value.strip():
            return False
        tag_count = driver.execute_script("""
            var fieldIndex = arguments[0];
            var inputs = document.querySelectorAll("input[placeholder*='Enter emails']");
            if (inputs.length > fieldIndex) {
                var input = inputs[fieldIndex];
                var container = input.parentElement;
                var children = container.children;
                var tagCount = 0;
                for (var i = 0; i < children.length; i++) {
                    if (children[i].tagName !== 'INPUT') {
                        var rect = children[i].getBoundingClientRect();
                        if (rect.width > 0 && rect.height > 0) { tagCount++; }
                    }
                }
                return tagCount;
            }
            return -1;
        """, field_index)
        if tag_count is not None and tag_count > 0:
            return False
        return True
    except:
        return False

def clear_email_tags_in_field(driver, log, field_index=0):
    field_name = "To" if field_index == 0 else "CC"
    log(f"  > Clearing all tags from {field_name} field", 'INFO')
    try:
        input_fields = driver.find_elements(
            By.XPATH,
            "//input[@placeholder='Enter emails separated by a space, comma, or semicolon.']")
        if len(input_fields) <= field_index:
            log(f"  {field_name} input field not found", 'WARNING')
            return False
        field = input_fields[field_index]
        scroll_element_to_center(driver, field)
        time.sleep(0.3)
        field.click()
        time.sleep(0.3)

        max_attempts = 10
        for attempt in range(max_attempts):
            if _is_tag_field_empty(driver, field, field_index):
                log(f"  {field_name} is now empty (attempt {attempt + 1})", 'SUCCESS')
                return True
            field.click()
            time.sleep(0.2)
            field.send_keys(Keys.CONTROL + "a")
            time.sleep(0.2)
            field.send_keys(Keys.DELETE)
            time.sleep(0.3)
            field.send_keys(Keys.CONTROL + "a")
            time.sleep(0.2)
            field.send_keys(Keys.BACKSPACE)
            time.sleep(0.5)

        if not _is_tag_field_empty(driver, field, field_index):
            log(f"  > Ctrl+A incomplete, trying JS DOM removal for {field_name}", 'INFO')
            driver.execute_script("""
                var fieldIndex = arguments[0];
                var inputs = document.querySelectorAll("input[placeholder*='Enter emails']");
                if (inputs.length > fieldIndex) {
                    var input = inputs[fieldIndex];
                    var container = input.parentElement;
                    Array.from(container.children).forEach(function(child) {
                        if (child.tagName !== 'INPUT') { child.remove(); }
                    });
                    input.value = '';
                    input.dispatchEvent(new Event('input', {bubbles: true}));
                    input.dispatchEvent(new Event('change', {bubbles: true}));
                }
            """, field_index)
            time.sleep(0.5)
            if _is_tag_field_empty(driver, field, field_index):
                log(f"  {field_name} cleared via JS DOM removal", 'SUCCESS')
                return True

        if not _is_tag_field_empty(driver, field, field_index):
            log(f"  > Trying nuclear rebuild for {field_name}", 'INFO')
            driver.execute_script("""
                var fieldIndex = arguments[0];
                var inputs = document.querySelectorAll("input[placeholder*='Enter emails']");
                if (inputs.length > fieldIndex) {
                    var input = inputs[fieldIndex];
                    var container = input.parentElement;
                    var clonedInput = input.cloneNode(true);
                    container.innerHTML = '';
                    container.appendChild(clonedInput);
                    clonedInput.value = '';
                    clonedInput.focus();
                    clonedInput.dispatchEvent(new Event('input', {bubbles: true}));
                    clonedInput.dispatchEvent(new Event('change', {bubbles: true}));
                }
            """, field_index)
            time.sleep(0.5)
            if _is_tag_field_empty(driver, field, field_index):
                log(f"  {field_name} cleared via nuclear rebuild", 'SUCCESS')
                return True

        log(f"  Could not fully clear {field_name} field after all strategies", 'WARNING')
        return False
    except Exception as e:
        log(f"  Error clearing {field_name} field: {e}", 'WARNING')
        return False

def clear_subject_field(driver, log):
    log("  > Clearing existing Subject line", 'INFO')
    subject_selectors = [
        (By.XPATH, "//input[@placeholder='This field is required.']"),
        (By.XPATH, "//input[@name='subject']"),
        (By.XPATH, "//span[text()='Subject']/../../..//input"),
    ]
    for by, selector in subject_selectors:
        try:
            subj_field = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((by, selector)))
            scroll_element_to_center(driver, subj_field)
            time.sleep(0.3)
            for attempt in range(5):
                subj_field.click()
                time.sleep(0.2)
                subj_field.send_keys(Keys.CONTROL + "a")
                time.sleep(0.2)
                subj_field.send_keys(Keys.DELETE)
                time.sleep(0.3)
                remaining = subj_field.get_attribute('value') or ''
                if remaining.strip() == '':
                    log(f"  Subject cleared (attempt {attempt + 1})", 'SUCCESS')
                    return True
            driver.execute_script("""
                var field = arguments[0];
                field.value = '';
                field.dispatchEvent(new Event('input', {bubbles: true}));
                field.dispatchEvent(new Event('change', {bubbles: true}));
                field.dispatchEvent(new Event('keyup', {bubbles: true}));
            """, subj_field)
            time.sleep(0.3)
            if (subj_field.get_attribute('value') or '').strip() == '':
                log("  Subject cleared via JS", 'SUCCESS')
                return True
        except:
            continue
    log("  Could not clear Subject field", 'WARNING')
    return False

# ============================================================
# DROPDOWN HELPERS
# ============================================================
def select_dropdown_option(driver, dropdown_label, option_text, log):
    log(f"  > Select {dropdown_label}: {option_text}", 'INFO')
    try:
        dropdown_selectors = [
            f"//kat-dropdown[@label='{dropdown_label}']//div[@class='select-header']",
            f"//kat-dropdown[@label='{dropdown_label}']",
            f"//kat-dropdown[contains(@label, '{dropdown_label}')]//div[@class='select-header']",
            f"//kat-dropdown[contains(@label, '{dropdown_label}')]",
        ]
        dropdown_opened = False
        for selector in dropdown_selectors:
            try:
                dropdown = WebDriverWait(driver, 10).until(
                    EC.element_to_be_clickable((By.XPATH, selector)))
                scroll_element_to_center(driver, dropdown)
                time.sleep(0.5)
                click_element_safely(driver, dropdown, log)
                time.sleep(2)
                dropdown_opened = True
                log(f"  Opened {dropdown_label} dropdown", 'SUCCESS')
                break
            except:
                continue
        if not dropdown_opened:
            log(f"  Could not open {dropdown_label} dropdown", 'WARNING')
            return False
        option_selectors = [
            f"//div[normalize-space()='{option_text}']",
            f"//kat-option[normalize-space()='{option_text}']",
            f"//kat-option[contains(text(), '{option_text}')]",
            f"//kat-option[contains(., '{option_text}')]",
            f"//li[normalize-space()='{option_text}']",
        ]
        for selector in option_selectors:
            try:
                options = driver.find_elements(By.XPATH, selector)
                for option in options:
                    if option.is_displayed():
                        scroll_element_to_center(driver, option)
                        time.sleep(0.3)
                        click_element_safely(driver, option, log)
                        log(f"  Selected: {option_text}", 'SUCCESS')
                        time.sleep(1)
                        return True
            except:
                continue
        result = driver.execute_script(f"""
            var options = document.querySelectorAll('kat-option, div.option, li');
            for (var i = 0; i < options.length; i++) {{
                var text = options[i].textContent.trim();
                if (text.includes('{option_text}') || '{option_text}'.includes(text)) {{
                    options[i].scrollIntoView({{block: 'center'}});
                    options[i].click();
                    return 'clicked';
                }}
            }}
            return 'not_found';
        """)
        if result == 'clicked':
            log(f"  Selected via JS: {option_text}", 'SUCCESS')
            time.sleep(1)
            return True
        log(f"  Could not select {option_text}", 'WARNING')
        return False
    except Exception as e:
        log(f"  Dropdown error: {e}", 'WARNING')
        return False

def select_queue_dropdown(driver, wait, queue_email, log):
    log(f"  > Select queue: {queue_email}", 'INFO')
    try:
        queue_header_selectors = [
            # NOTE: update 'sr-acc-audit-request' to match your Paragon queue identifier
        (By.XPATH, "//kat-dropdown[contains(@value, 'sr-acc-audit-request')]//div[@class='select-header']"),
            (By.XPATH, "//kat-dropdown[@label='Queue']//div[@class='select-header']"),
            (By.XPATH, "//kat-dropdown[@label='Queue']"),
        ]
        dropdown_opened = False
        for by, selector in queue_header_selectors:
            try:
                header = WebDriverWait(driver, 10).until(
                    EC.element_to_be_clickable((by, selector)))
                scroll_element_to_center(driver, header)
                time.sleep(0.5)
                click_element_safely(driver, header, log)
                time.sleep(2)
                dropdown_opened = True
                log("  Opened Queue dropdown", 'SUCCESS')
                break
            except:
                continue
        if not dropdown_opened:
            log("  Could not open Queue dropdown", 'ERROR')
            return False
        option_selectors = [
            (By.XPATH, f"//div[normalize-space()='{queue_email}']"),
            (By.XPATH, f"//kat-option[normalize-space()='{queue_email}']"),
            (By.XPATH, f"//kat-option[contains(text(), '{queue_email}')]"),
        ]
        for by, selector in option_selectors:
            try:
                options = driver.find_elements(by, selector)
                for option in options:
                    if option.is_displayed():
                        scroll_element_to_center(driver, option)
                        time.sleep(0.3)
                        click_element_safely(driver, option, log)
                        log(f"  Selected queue: {queue_email}", 'SUCCESS')
                        time.sleep(1)
                        return True
            except:
                continue
        result = driver.execute_script(f"""
            var options = document.querySelectorAll('kat-option, div.option, li');
            for (var i = 0; i < options.length; i++) {{
                if (options[i].textContent.trim().includes('{queue_email}')) {{
                    options[i].scrollIntoView({{block: 'center'}});
                    options[i].click();
                    return 'clicked';
                }}
            }}
            return 'not_found';
        """)
        if result == 'clicked':
            log(f"  Selected queue via JS: {queue_email}", 'SUCCESS')
            return True
        log(f"  Could not select queue: {queue_email}", 'WARNING')
        return False
    except Exception as e:
        log(f"  Queue error: {e}", 'WARNING')
        return False

# ============================================================
# R1 SPECIFIC: REASON CATEGORY + CODE
# ============================================================
def select_reason_category(driver, wait, reason_category, log):
    log(f"  > Opening Reason Category dropdown...", 'INFO')
    cat_selectors = [
        (By.XPATH, "/html/body/div[1]/div[2]/div[5]/div/div[2]/div[1]/div[1]/div/div/div[13]/div/div/kat-dropdown[1]/div/div[1]"),
        (By.XPATH, "//*[@id='case-composer-area']/div[13]/div/div/kat-dropdown[1]/div/div[1]"),
        (By.CSS_SELECTOR, "kat-dropdown.dropdown_d4T2a:nth-child(1) > div:nth-child(2) > div:nth-child(1)"),
        (By.XPATH, "(//kat-dropdown[contains(.,'Please select an option')]//div[@class='select-header'])[1]"),
    ]
    opened = False
    for by, selector in cat_selectors:
        try:
            dropdown = WebDriverWait(driver, 10).until(EC.element_to_be_clickable((by, selector)))
            scroll_element_to_center(driver, dropdown)
            time.sleep(0.5)
            click_element_safely(driver, dropdown, log)
            time.sleep(2)
            opened = True
            log("  Opened Reason Category dropdown", 'SUCCESS')
            break
        except:
            continue
    if not opened:
        log("  Could not open Reason Category dropdown", 'ERROR')
        return False
    selected = False
    for by, selector in [
        (By.XPATH, f"//div[normalize-space()='{reason_category}']"),
        (By.XPATH, f"//div[@class='option'][normalize-space()='{reason_category}']"),
        (By.XPATH, f"//kat-option[normalize-space()='{reason_category}']"),
    ]:
        try:
            options = driver.find_elements(by, selector)
            for opt in options:
                if opt.is_displayed():
                    scroll_element_to_center(driver, opt)
                    time.sleep(0.3)
                    click_element_safely(driver, opt, log)
                    selected = True
                    log(f"  Selected: {reason_category}", 'SUCCESS')
                    break
            if selected:
                break
        except:
            continue
    if not selected:
        try:
            js = driver.execute_script(f"""
                var opts = document.querySelectorAll('div.option, kat-option');
                for (var i = 0; i < opts.length; i++) {{
                    if (opts[i].textContent.trim() === '{reason_category}') {{
                        opts[i].scrollIntoView({{block: 'center'}});
                        opts[i].click();
                        return 'clicked';
                    }}
                }}
                return 'not_found';
            """)
            if js == 'clicked':
                selected = True
                log(f"  Selected via JS: {reason_category}", 'SUCCESS')
        except:
            pass
    if not selected:
        log(f"  Could not select: {reason_category}", 'ERROR')
        return False
    time.sleep(2)
    return True

def select_reason_code(driver, wait, reason_code, log):
    log(f"  > Opening Reason Code dropdown...", 'INFO')
    driver.execute_script("window.scrollBy(0, 300);")
    time.sleep(1)
    code_selectors = [
        (By.XPATH, "/html/body/div[1]/div[2]/div[5]/div/div[2]/div[1]/div[1]/div/div/div[13]/div/div/kat-dropdown[2]/div/div[1]"),
        (By.XPATH, "//*[@id='case-composer-area']/div[13]/div/div/kat-dropdown[2]/div/div[1]"),
        (By.CSS_SELECTOR, "kat-dropdown.dropdown_d4T2a:nth-child(2) > div:nth-child(2) > div:nth-child(1)"),
        (By.XPATH, "(//div[@id='case-composer-area']//div[13]//kat-dropdown)[2]//div[@class='select-header']"),
        (By.XPATH, "//kat-dropdown[@label='Reason code']//div[@class='select-header']"),
        (By.XPATH, "//kat-dropdown[contains(@label,'eason code')]//div[@class='select-header']"),
        (By.XPATH, "(//kat-dropdown[contains(.,'Please select an option')]//div[@class='select-header'])[last()]"),
    ]
    opened = False
    for by, selector in code_selectors:
        try:
            dropdown = WebDriverWait(driver, 10).until(EC.element_to_be_clickable((by, selector)))
            scroll_element_to_center(driver, dropdown)
            time.sleep(0.5)
            click_element_safely(driver, dropdown, log)
            time.sleep(2)
            opened = True
            log(f"  Opened Reason Code dropdown", 'SUCCESS')
            break
        except:
            continue
    if not opened:
        try:
            js_result = driver.execute_script("""
                var area = document.getElementById('case-composer-area');
                if (!area) return 'no case-composer-area';
                var allDropdowns = area.querySelectorAll('kat-dropdown');
                for (var i = 0; i < allDropdowns.length; i++) {
                    var dd = allDropdowns[i];
                    var label = dd.getAttribute('label') || '';
                    if (label.toLowerCase().includes('reason code')) {
                        var header = dd.querySelector('.select-header, div > div:first-child');
                        if (header) {
                            header.scrollIntoView({block: 'center'});
                            header.click();
                            return 'clicked_index_' + i;
                        }
                    }
                }
                return 'not_found';
            """)
            if js_result and js_result.startswith('clicked'):
                opened = True
                log("  Opened Reason Code dropdown via JS", 'SUCCESS')
                time.sleep(2)
        except Exception as e:
            log(f"  JS failed: {e}", 'WARNING')
    if not opened:
        log("  Could not open Reason Code dropdown", 'ERROR')
        return False
    selected = False
    for by, selector in [
        (By.XPATH, f"//div[normalize-space()='{reason_code}']"),
        (By.XPATH, f"//div[@class='option'][normalize-space()='{reason_code}']"),
        (By.XPATH, f"//kat-option[normalize-space()='{reason_code}']"),
        (By.XPATH, f"//div[contains(text(),'{reason_code}')]"),
    ]:
        try:
            options = driver.find_elements(by, selector)
            for opt in options:
                if opt.is_displayed():
                    scroll_element_to_center(driver, opt)
                    time.sleep(0.3)
                    click_element_safely(driver, opt, log)
                    selected = True
                    log(f"  Selected: {reason_code}", 'SUCCESS')
                    break
            if selected:
                break
        except:
            continue
    if not selected:
        try:
            js = driver.execute_script(f"""
                var opts = document.querySelectorAll('div.option, kat-option');
                for (var i = 0; i < opts.length; i++) {{
                    if (opts[i].textContent.trim() === '{reason_code}') {{
                        opts[i].scrollIntoView({{block: 'center'}});
                        opts[i].click();
                        return 'clicked';
                    }}
                }}
                return 'not_found';
            """)
            if js == 'clicked':
                selected = True
                log(f"  Selected via JS: {reason_code}", 'SUCCESS')
        except:
            pass
    if not selected:
        log(f"  Could not select: {reason_code}", 'ERROR')
        return False
    time.sleep(2)
    return True

# ============================================================
# CASE CREATION
# ============================================================
def create_case_with_customer_id(driver, wait, log):
    log("  > Waiting for create-case page to load...", 'INFO')
    time.sleep(1.5)
    search_selectors = [
        (By.XPATH, "(//input[@name='search-for-customers-text'])[1]"),
        (By.XPATH, "//input[@name='search-for-customers-text']"),
        (By.XPATH, "//input[contains(@placeholder, 'Search')]"),
        (By.XPATH, "//input[contains(@placeholder, 'search')]"),
        (By.XPATH, "//kat-input//input"),
    ]
    customer_search = None
    for by, selector in search_selectors:
        try:
            customer_search = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((by, selector)))
            break
        except:
            continue
    if not customer_search:
        log("  Could not find customer search input", 'ERROR')
        return False
    try:
        customer_search.click()
        time.sleep(1)
        customer_search.clear()
        customer_search.send_keys("99")
        log("  Typed '99' in search field", 'SUCCESS')
        time.sleep(2)
    except Exception as e:
        log(f"  Could not type in search field: {e}", 'ERROR')
        return False
    result_selectors = [
        (By.XPATH, "//div[@class='list-group']//kat-box[1]"),
        (By.XPATH, "//div[@class='list-group']//kat-box"),
        (By.XPATH, "//div[contains(@class, 'list-group')]//div[1]"),
    ]
    result_clicked = False
    for by, selector in result_selectors:
        try:
            first_option = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((by, selector)))
            scroll_element_to_center(driver, first_option)
            time.sleep(0.5)
            click_element_safely(driver, first_option, log)
            result_clicked = True
            log(f"  Selected first customer result", 'SUCCESS')
            break
        except:
            continue
    if not result_clicked:
        try:
            js_result = driver.execute_script("""
                var boxes = document.querySelectorAll('kat-box');
                if (boxes.length > 0) { boxes[0].click(); return 'clicked'; }
                var items = document.querySelectorAll('.list-group > *');
                if (items.length > 0) { items[0].click(); return 'clicked'; }
                return 'not_found';
            """)
            if 'clicked' in js_result:
                result_clicked = True
        except:
            pass
    if not result_clicked:
        return False
    time.sleep(2)
    for selector in [
        "//kat-dropdown[@label='Queue']",
        "//div[@id='case-composer-area']",
        "//textarea[@placeholder='Insert annotations here.']",
        "//input[@placeholder='Enter emails separated by a space, comma, or semicolon.']",
    ]:
        try:
            WebDriverWait(driver, 15).until(
                EC.presence_of_element_located((By.XPATH, selector)))
            log(f"  Email form loaded", 'SUCCESS')
            break
        except:
            continue
    return True

# ============================================================
# FILE ATTACHMENT
# ============================================================
def attach_file_paragon(driver, file_path, log):
    log(f"  > Attaching file: {os.path.basename(file_path)}", 'INFO')
    try:
        file_inputs = driver.find_elements(By.XPATH, "//input[@type='file']")
        for file_input in file_inputs:
            try:
                file_input.send_keys(os.path.abspath(file_path))
                log("  File attached", 'SUCCESS')
                time.sleep(3)
                return True
            except:
                continue
        log("  Could not find file upload element", 'WARNING')
        return False
    except Exception as e:
        log(f"  File attach error: {e}", 'WARNING')
        return False

def attach_multiple_files(driver, attachment_str, attachments_folder, log):
    if not attachment_str or attachment_str.strip().upper() in ('N/A', 'NA', ''):
        return
    filenames = [f.strip() for f in attachment_str.split('|') if f.strip()]
    for filename in filenames:
        file_path = os.path.join(attachments_folder, filename) if attachments_folder else filename
        if os.path.exists(file_path):
            attach_file_paragon(driver, file_path, log)
        else:
            log(f"  WARNING Attachment not found: {file_path}", 'WARNING')

# ============================================================
# EXCEL HELPERS
# ============================================================
def read_excel_data(excel_file):
    try:
        df = pd.read_excel(excel_file, sheet_name='Data')
    except:
        df = pd.read_excel(excel_file, sheet_name=0)
    required_cols = ['To', 'Subject', 'Body']
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {', '.join(missing)}")
    for col in ['CaseID', 'Status', 'SentDate']:
        if col not in df.columns:
            df[col] = ''
    if 'Attachment' not in df.columns:
        df['Attachment'] = 'N/A'
    return df

def is_case_id_valid(case_id):
    if pd.isna(case_id):
        return False
    val = str(case_id).strip().upper()
    return val not in ('', 'NA', 'N/A', 'NAN', 'NONE')

def update_excel(excel_file, row_index, case_id=None, status="Sent"):
    try:
        wb = load_workbook(excel_file)
        ws = wb['Data'] if 'Data' in wb.sheetnames else wb[wb.sheetnames[0]]
        headers = [cell.value for cell in ws[1]]
        if case_id and 'CaseID' in headers:
            ws.cell(row=row_index + 2, column=headers.index('CaseID') + 1, value=case_id)
        if 'Status' in headers:
            ws.cell(row=row_index + 2, column=headers.index('Status') + 1, value=status)
        if 'SentDate' in headers:
            ws.cell(row=row_index + 2, column=headers.index('SentDate') + 1,
                    value=datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        wb.save(excel_file)
    except Exception as e:
        print(f"Excel update error: {e}")

# ============================================================
# BODY FILL HELPER - JS injection to prevent UI lag
# ============================================================
def _fill_body_field(driver, wait, body_text, log):
    """Fill textarea body using JS injection - prevents UI freeze on long text."""
    body_field = find_element_safe(driver, wait, [
        (By.XPATH, "//textarea[@placeholder='Insert email body here']"),
        (By.XPATH, "//textarea[@spellcheck='true']"),
        (By.XPATH, "//textarea[contains(@class, 'form-control')]"),
        (By.XPATH, "//textarea"),
    ], timeout=8)
    if not body_field:
        log("  Could not find body field", 'WARNING')
        return False
    driver.execute_script(
        "arguments[0].scrollIntoView({block: 'center'});", body_field)
    time.sleep(0.5)
    body_text = str(body_text).strip() or '.'
    # Primary: JS injection - no UI lag, instant
    driver.execute_script(
        "arguments[0].focus();"
        "arguments[0].value = arguments[1];"
        "arguments[0].dispatchEvent(new Event('input',{bubbles:true}));"
        "arguments[0].dispatchEvent(new Event('change',{bubbles:true}));",
        body_field, body_text)
    time.sleep(0.3)
    entered = body_field.get_attribute('value') or ''
    if len(entered.strip()) > 0:
        log("  Body filled", 'SUCCESS')
        return True
    # Fallback: chunked send_keys
    log("  JS fill failed, using chunked send_keys...", 'WARNING')
    body_field.click()
    time.sleep(0.3)
    body_field.clear()
    chunk_size = 500
    for i in range(0, len(body_text), chunk_size):
        body_field.send_keys(body_text[i:i + chunk_size])
        time.sleep(0.05)
    log("  Body filled via chunked send_keys", 'SUCCESS')
    return True

# ============================================================
# SHARED: Reply + Annotate helper (R2)
# ============================================================
def _do_reply_annotate(driver, wait, excel_file, index, case_id, row, followup_num,
                       config, base_url, attachments_folder, log, select_resolved=False):
    resolution_reason = config.get('resolution_reason', config['reason_code'])

    log(f"  > Navigate to case: {case_id}", 'INFO')
    driver.get(f"{base_url}/hz/view-case?caseId={case_id}")
    time.sleep(1.5)

    log("  > Click Reply button", 'INFO')
    if not click_element_safe(driver, wait, [
        (By.XPATH, "//button[normalize-space()='Reply']"),
        (By.XPATH, "//button[contains(text(), 'Reply')]"),
        (By.XPATH, "//kat-button[@label='Reply']//button"),
    ], timeout=15):
        log("  Could not find Reply button", 'WARNING')
        update_excel(excel_file, index, status='Failed')
        return False
    time.sleep(1)

    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(0.5)

    if select_resolved:
        log("  > Selecting Case Status: Resolved", 'INFO')
        resolved_selected = False
        for by, selector in [
            (By.XPATH, "//input[@type='radio' and @value='Resolved']"),
            (By.XPATH, "//input[@type='radio'][following-sibling::*[contains(text(),'Resolved')] or @id[contains(.,'resolved')]]"),
            (By.XPATH, "//label[normalize-space()='Resolved']"),
            (By.XPATH, "//span[normalize-space()='Resolved']"),
            (By.XPATH, "//div[contains(text(),'Resolved')]"),
        ]:
            try:
                elem = WebDriverWait(driver, 8).until(EC.presence_of_element_located((by, selector)))
                scroll_element_to_center(driver, elem)
                time.sleep(0.3)
                click_element_safely(driver, elem, log)
                resolved_selected = True
                log("  Case Status: Resolved selected", 'SUCCESS')
                break
            except:
                continue
        if not resolved_selected:
            try:
                js_result = driver.execute_script("""
                    var radios = document.querySelectorAll('input[type="radio"]');
                    for (var i = 0; i < radios.length; i++) {
                        var radio = radios[i];
                        var label = radio.closest('label') || document.querySelector('label[for="' + radio.id + '"]');
                        var labelText = label ? label.textContent.trim() : '';
                        var value = radio.value || '';
                        if (value.toLowerCase() === 'resolved' || labelText.toLowerCase().includes('resolved')) {
                            radio.scrollIntoView({block: 'center'});
                            radio.click();
                            return 'clicked_radio';
                        }
                    }
                    return 'not_found';
                """)
                if 'clicked' in js_result:
                    resolved_selected = True
                    log(f"  Resolved selected via JS", 'SUCCESS')
            except Exception as e:
                log(f"  JS Resolved fallback failed: {e}", 'WARNING')
        if not resolved_selected:
            log("  Could not select Resolved status - continuing anyway", 'WARNING')
        time.sleep(2)

    log(f"  > Open Resolution Reason dropdown", 'INFO')
    resolution_dropdown_opened = False
    for by, selector in [
        (By.XPATH, "//kat-dropdown[@id='resolutionReasonFormDropdown']//div[@class='select-header']"),
        (By.XPATH, "//kat-dropdown[@id='resolutionReasonFormDropdown']"),
        (By.CSS_SELECTOR, "#resolutionReasonFormDropdown .select-header"),
        (By.CSS_SELECTOR, "#resolutionReasonFormDropdown"),
    ]:
        try:
            elem = WebDriverWait(driver, 10).until(EC.presence_of_element_located((by, selector)))
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", elem)
            time.sleep(0.5)
            try:
                elem.click()
            except:
                driver.execute_script("arguments[0].click();", elem)
            resolution_dropdown_opened = True
            log("  Resolution Reason dropdown opened", 'SUCCESS')
            break
        except:
            continue
    if not resolution_dropdown_opened:
        try:
            kat_dropdown = driver.find_element(By.ID, "resolutionReasonFormDropdown")
            driver.execute_script("arguments[0].click();", kat_dropdown)
            resolution_dropdown_opened = True
            time.sleep(1)
        except:
            pass
    if not resolution_dropdown_opened:
        log("  Could not open Resolution Reason dropdown", 'WARNING')
        update_excel(excel_file, index, status='Failed')
        return False
    time.sleep(2)

    log(f"  > Select option: '{resolution_reason}'", 'INFO')
    option_selected = False
    for by, selector in [
        (By.XPATH, f"//div[normalize-space()='{resolution_reason}']"),
        (By.XPATH, f"//kat-option[normalize-space()='{resolution_reason}']"),
        (By.XPATH, f"//kat-option[@label='{resolution_reason}']"),
        (By.XPATH, f"//li[normalize-space()='{resolution_reason}']"),
        (By.XPATH, f"//div[contains(text(), '{resolution_reason}')]"),
    ]:
        try:
            option_elem = WebDriverWait(driver, 5).until(EC.element_to_be_clickable((by, selector)))
            option_elem.click()
            option_selected = True
            log(f"  Selected: '{resolution_reason}'", 'SUCCESS')
            break
        except:
            continue
    if not option_selected:
        try:
            kat_dropdown = driver.find_element(By.ID, "resolutionReasonFormDropdown")
            driver.execute_script("""
                var dropdown = arguments[0];
                dropdown.value = arguments[1];
                dropdown.dispatchEvent(new Event('change', { bubbles: true }));
                dropdown.dispatchEvent(new Event('input', { bubbles: true }));
            """, kat_dropdown, resolution_reason)
            option_selected = True
            log(f"  Set via JS: '{resolution_reason}'", 'SUCCESS')
        except:
            pass
    if not option_selected:
        log(f"  Could not select resolution reason", 'WARNING')
        update_excel(excel_file, index, status='Failed')
        return False
    time.sleep(1.5)

    driver.execute_script("window.scrollBy(0, 300);")
    time.sleep(1)

    log("  > Fill Message Body", 'INFO')
    _fill_body_field(driver, wait, str(row.get('Body', '.')), log)
    time.sleep(1)

    attach_str = str(row.get('Attachment', 'N/A'))
    attach_multiple_files(driver, attach_str, attachments_folder, log)
    time.sleep(5)

    log("  > Click Review", 'INFO')
    driver.execute_script("window.scrollBy(0, 200);")
    time.sleep(1)
    if not click_element_safe(driver, wait, [
        (By.XPATH, "//button[normalize-space()='Review']"),
        (By.XPATH, "//button[contains(text(), 'Review')]"),
        (By.XPATH, "//kat-button[@label='Review']//button"),
    ], timeout=5):
        log("  Could not click Review", 'WARNING')
        update_excel(excel_file, index, status='Failed')
        return False
    time.sleep(3)

    log("  > Click Send", 'INFO')
    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(1)
    driver.execute_script("window.scrollBy(0, 300);")
    time.sleep(1)
    if not click_element_safe(driver, wait, [
        (By.XPATH, "//button[normalize-space()='Send']"),
        (By.XPATH, "//button[contains(text(), 'Send')]"),
        (By.XPATH, "//kat-button[@label='Send']//button"),
    ], timeout=7):
        log("  Could not click Send", 'WARNING')
        update_excel(excel_file, index, status='Failed')
        return False
    time.sleep(5)
    log("  Reply sent successfully!", 'SUCCESS')

    log(f"  > Navigate back to case: {case_id}", 'INFO')
    driver.get(f"{base_url}/hz/view-case?caseId={case_id}")
    time.sleep(1)
    try:
        WebDriverWait(driver, 7).until(
            EC.presence_of_element_located((By.XPATH, "//section[contains(.,'Correspondence')]")))
        log("  Case page loaded", 'SUCCESS')
    except:
        log("  Case page may not be fully loaded, continuing...", 'WARNING')
    time.sleep(0.5)

    log("  > Click Annotate button", 'INFO')
    annotate_clicked = False
    driver.execute_script("window.scrollBy(0, 500);")
    time.sleep(2)
    for by, selector in [
        (By.CSS_SELECTOR,
         "div.react-grid-item:nth-child(7) > div:nth-child(1) > div:nth-child(1) > "
         "div:nth-child(1) > section:nth-child(1) > div:nth-child(1) > div:nth-child(4) > "
         "section:nth-child(1) > header:nth-child(1) > div:nth-child(3) > div:nth-child(1) > "
         "div:nth-child(1) > kat-button:nth-child(1) > button:nth-child(1)"),
        (By.XPATH, "//button[normalize-space()='Annotate']"),
        (By.XPATH, "//button[contains(text(), 'Annotate')]"),
        (By.XPATH, "//kat-button[@label='Annotate']//button"),
        (By.XPATH, "//kat-button[contains(@label, 'Annotate')]//button"),
    ]:
        try:
            annotate_btn = WebDriverWait(driver, 8).until(EC.element_to_be_clickable((by, selector)))
            scroll_element_to_center(driver, annotate_btn)
            time.sleep(2)
            click_element_safely(driver, annotate_btn, log)
            annotate_clicked = True
            log("  Annotate button clicked", 'SUCCESS')
            break
        except:
            continue
    if not annotate_clicked:
        try:
            js_result = driver.execute_script("""
                var buttons = document.querySelectorAll('button');
                for (var i = 0; i < buttons.length; i++) {
                    if (buttons[i].textContent.trim() === 'Annotate') {
                        buttons[i].scrollIntoView({block: 'center'});
                        buttons[i].click();
                        return 'clicked';
                    }
                }
                return 'not_found';
            """)
            if 'clicked' in js_result:
                annotate_clicked = True
                log(f"  Annotate clicked via JS", 'SUCCESS')
        except:
            pass
    if not annotate_clicked:
        log("  Could not click Annotate - skipping annotation", 'WARNING')
        update_excel(excel_file, index, status='Sent')
        return True
    time.sleep(0.5)

    annotation_text = f"Reminder {followup_num} - {config['reason_code']} - {datetime.now().strftime('%Y-%m-%d')}"
    log(f"  > Fill annotation: '{annotation_text}'", 'INFO')
    annotation_filled = False
    time.sleep(0.5)
    for by, selector in [
        (By.XPATH, "//div[contains(.,'Add annotation')]//textarea"),
        (By.XPATH, "//textarea[ancestor::*[contains(.,'Add annotation')]]"),
        (By.XPATH, "(//section[contains(.,'Correspondence')]//textarea)[last()]"),
        (By.XPATH, "(//textarea)[last()]"),
        (By.CSS_SELECTOR, "textarea"),
    ]:
        try:
            ann_field = WebDriverWait(driver, 8).until(EC.presence_of_element_located((by, selector)))
            scroll_element_to_center(driver, ann_field)
            time.sleep(0.5)
            ann_field.click()
            time.sleep(0.3)
            ann_field.clear()
            ann_field.send_keys(annotation_text)
            entered = ann_field.get_attribute('value') or ''
            if len(entered.strip()) > 0:
                annotation_filled = True
                log(f"  Annotation text entered", 'SUCCESS')
                break
            else:
                driver.execute_script("""
                    arguments[0].value = arguments[1];
                    arguments[0].dispatchEvent(new Event('input', {bubbles: true}));
                """, ann_field, annotation_text)
                annotation_filled = True
                log(f"  Annotation text entered via JS", 'SUCCESS')
                break
        except:
            continue
    if not annotation_filled:
        try:
            js_result = driver.execute_script("""
                var textareas = document.querySelectorAll('textarea');
                for (var i = textareas.length - 1; i >= 0; i--) {
                    var ta = textareas[i];
                    var rect = ta.getBoundingClientRect();
                    if (rect.width > 0 && rect.height > 0) {
                        ta.scrollIntoView({block: 'center'});
                        ta.focus();
                        ta.value = arguments[0];
                        ta.dispatchEvent(new Event('input', {bubbles: true}));
                        ta.dispatchEvent(new Event('change', {bubbles: true}));
                        return 'filled';
                    }
                }
                return 'not_found';
            """, annotation_text)
            if 'filled' in js_result:
                annotation_filled = True
                log(f"  Annotation filled via JS", 'SUCCESS')
        except:
            pass
    time.sleep(1)

    log("  > Click Save annotation", 'INFO')
    save_clicked = False
    for by, selector in [
        (By.XPATH, "//button[normalize-space()='Save annotation']"),
        (By.XPATH, "//button[contains(text(), 'Save annotation')]"),
        (By.XPATH, "//kat-button[@label='Save annotation']//button"),
        (By.XPATH, "//kat-button[contains(@label, 'Save')]//button"),
    ]:
        try:
            save_btn = WebDriverWait(driver, 8).until(EC.element_to_be_clickable((by, selector)))
            scroll_element_to_center(driver, save_btn)
            time.sleep(0.5)
            click_element_safely(driver, save_btn, log)
            save_clicked = True
            log("  Annotation saved!", 'SUCCESS')
            break
        except:
            continue
    if not save_clicked:
        try:
            js_result = driver.execute_script("""
                var buttons = document.querySelectorAll('button');
                for (var i = 0; i < buttons.length; i++) {
                    var text = buttons[i].textContent.trim();
                    if (text === 'Save annotation' || text === 'Save Annotation') {
                        buttons[i].scrollIntoView({block: 'center'});
                        buttons[i].click();
                        return 'clicked';
                    }
                }
                return 'not_found';
            """)
            if 'clicked' in js_result:
                save_clicked = True
                log(f"  Annotation saved via JS", 'SUCCESS')
        except:
            pass
    time.sleep(1.5)

    if save_clicked and annotation_filled:
        update_excel(excel_file, index, status='Sent')
        log(f"  R{followup_num} COMPLETE for Case {case_id}! (Reply + Annotation)", 'SUCCESS')
    else:
        update_excel(excel_file, index, status='Sent')
        log(f"  R{followup_num} PARTIAL for Case {case_id} (Reply sent, annotation may have failed)", 'WARNING')
    return True

def select_resolved_on_create(driver, log):
    log("  > Selecting Case Status: Resolved", 'INFO')
    resolved_selected = False
    for by, selector in [
        (By.XPATH, "//input[@type='radio' and @value='Resolved']"),
        (By.XPATH, "//input[@type='radio'][following-sibling::*[contains(text(),'Resolved')] or @id[contains(.,'resolved')]]"),
        (By.XPATH, "//label[normalize-space()='Resolved']"),
        (By.XPATH, "//span[normalize-space()='Resolved']"),
    ]:
        try:
            elem = WebDriverWait(driver, 8).until(EC.presence_of_element_located((by, selector)))
            scroll_element_to_center(driver, elem)
            time.sleep(0.3)
            click_element_safely(driver, elem, log)
            resolved_selected = True
            log("  Case Status: Resolved selected", 'SUCCESS')
            break
        except:
            continue
    if not resolved_selected:
        try:
            js_result = driver.execute_script("""
                var radios = document.querySelectorAll('input[type="radio"]');
                for (var i = 0; i < radios.length; i++) {
                    var radio = radios[i];
                    var label = radio.closest('label') || document.querySelector('label[for="' + radio.id + '"]');
                    var labelText = label ? label.textContent.trim() : '';
                    var value = radio.value || '';
                    if (value.toLowerCase() === 'resolved' || labelText.toLowerCase().includes('resolved')) {
                        radio.scrollIntoView({block: 'center'});
                        radio.click();
                        return 'clicked';
                    }
                }
                return 'not_found';
            """)
            if 'clicked' in js_result:
                resolved_selected = True
                log(f"  Resolved selected via JS", 'SUCCESS')
        except Exception as e:
            log(f"  JS fallback failed: {e}", 'WARNING')
    if not resolved_selected:
        log("  Could not select Resolved - will remain Pending Merchant Action", 'WARNING')
    time.sleep(1)
    return resolved_selected

# ============================================================
# R3/R4/R5: Reply + Clear + Replace
# ============================================================
def _do_reply_clear_and_replace(driver, wait, excel_file, index, case_id, row,
                                 followup_num, config, base_url, attachments_folder,
                                 log, select_resolved=False):
    resolution_reason = config.get('resolution_reason', config['reason_code'])

    log(f"  > Navigate to case: {case_id}", 'INFO')
    driver.get(f"{base_url}/hz/view-case?caseId={case_id}")
    time.sleep(1.5)

    log("  > Click Reply button", 'INFO')
    if not click_element_safe(driver, wait, [
        (By.XPATH, "//button[normalize-space()='Reply']"),
        (By.XPATH, "//button[contains(text(), 'Reply')]"),
        (By.XPATH, "//kat-button[@label='Reply']//button"),
    ], timeout=7):
        log("  Could not find Reply button", 'WARNING')
        update_excel(excel_file, index, status='Failed')
        return False
    time.sleep(1.5)

    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(1)

    if select_resolved:
        log("  > Selecting Case Status: Resolved", 'INFO')
        resolved_selected = False
        for by, selector in [
            (By.XPATH, "//input[@type='radio' and @value='Resolved']"),
            (By.XPATH, "//label[normalize-space()='Resolved']"),
            (By.XPATH, "//span[normalize-space()='Resolved']"),
            (By.XPATH, "//div[contains(text(),'Resolved')]"),
        ]:
            try:
                elem = WebDriverWait(driver, 8).until(EC.presence_of_element_located((by, selector)))
                scroll_element_to_center(driver, elem)
                time.sleep(0.3)
                click_element_safely(driver, elem, log)
                resolved_selected = True
                log("  Case Status: Resolved selected", 'SUCCESS')
                break
            except:
                continue
        if not resolved_selected:
            try:
                js_result = driver.execute_script("""
                    var radios = document.querySelectorAll('input[type="radio"]');
                    for (var i = 0; i < radios.length; i++) {
                        var radio = radios[i];
                        var label = radio.closest('label') || document.querySelector('label[for="' + radio.id + '"]');
                        var labelText = label ? label.textContent.trim() : '';
                        var value = radio.value || '';
                        if (value.toLowerCase() === 'resolved' || labelText.toLowerCase().includes('resolved')) {
                            radio.scrollIntoView({block: 'center'});
                            radio.click();
                            return 'clicked_radio';
                        }
                    }
                    var allElements = document.querySelectorAll('*');
                    for (var i = 0; i < allElements.length; i++) {
                        var el = allElements[i];
                        if (el.textContent.trim() === 'Resolved' &&
                            (el.tagName === 'LABEL' || el.tagName === 'SPAN' || el.tagName === 'DIV')) {
                            el.scrollIntoView({block: 'center'});
                            el.click();
                            return 'clicked_element';
                        }
                    }
                    return 'not_found';
                """)
                if 'clicked' in js_result:
                    resolved_selected = True
                    log(f"  Resolved selected via JS: {js_result}", 'SUCCESS')
            except Exception as e:
                log(f"  JS Resolved fallback failed: {e}", 'WARNING')
        if not resolved_selected:
            log("  Could not select Resolved status - continuing anyway", 'WARNING')
        time.sleep(2)

    log(f"  > Open Resolution Reason dropdown", 'INFO')
    resolution_dropdown_opened = False
    for by, selector in [
        (By.XPATH, "//kat-dropdown[@id='resolutionReasonFormDropdown']//div[@class='select-header']"),
        (By.XPATH, "//kat-dropdown[@id='resolutionReasonFormDropdown']"),
        (By.CSS_SELECTOR, "#resolutionReasonFormDropdown .select-header"),
        (By.CSS_SELECTOR, "#resolutionReasonFormDropdown"),
    ]:
        try:
            elem = WebDriverWait(driver, 10).until(EC.presence_of_element_located((by, selector)))
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", elem)
            time.sleep(0.5)
            try:
                elem.click()
            except:
                driver.execute_script("arguments[0].click();", elem)
            resolution_dropdown_opened = True
            log("  Resolution Reason dropdown opened", 'SUCCESS')
            break
        except:
            continue
    if not resolution_dropdown_opened:
        try:
            kat_dropdown = driver.find_element(By.ID, "resolutionReasonFormDropdown")
            driver.execute_script("arguments[0].click();", kat_dropdown)
            resolution_dropdown_opened = True
            time.sleep(1)
        except:
            pass
    if not resolution_dropdown_opened:
        log("  Could not open Resolution Reason dropdown", 'WARNING')
        update_excel(excel_file, index, status='Failed')
        return False
    time.sleep(1.5)

    log(f"  > Select option: '{resolution_reason}'", 'INFO')
    option_selected = False
    for by, selector in [
        (By.XPATH, f"//div[normalize-space()='{resolution_reason}']"),
        (By.XPATH, f"//kat-option[normalize-space()='{resolution_reason}']"),
        (By.XPATH, f"//kat-option[@label='{resolution_reason}']"),
        (By.XPATH, f"//li[normalize-space()='{resolution_reason}']"),
        (By.XPATH, f"//div[contains(text(), '{resolution_reason}')]"),
    ]:
        try:
            option_elem = WebDriverWait(driver, 5).until(EC.element_to_be_clickable((by, selector)))
            option_elem.click()
            option_selected = True
            log(f"  Selected: '{resolution_reason}'", 'SUCCESS')
            break
        except:
            continue
    if not option_selected:
        try:
            kat_dropdown = driver.find_element(By.ID, "resolutionReasonFormDropdown")
            driver.execute_script("""
                var dropdown = arguments[0];
                dropdown.value = arguments[1];
                dropdown.dispatchEvent(new Event('change', { bubbles: true }));
                dropdown.dispatchEvent(new Event('input', { bubbles: true }));
            """, kat_dropdown, resolution_reason)
            option_selected = True
            log(f"  Set via JS: '{resolution_reason}'", 'SUCCESS')
        except:
            pass
    if not option_selected:
        log(f"  Could not select resolution reason", 'WARNING')
        update_excel(excel_file, index, status='Failed')
        return False
    time.sleep(1.5)

    driver.execute_script("window.scrollBy(0, 300);")
    time.sleep(1)

    log("  > Fill Message Body", 'INFO')
    _fill_body_field(driver, wait, str(row.get('Body', '.')), log)
    time.sleep(1)

    # Clear existing To/CC/Subject with extra settle time
    log("  -- Clearing existing To/CC/Subject --", 'HEADER')
    to_cleared = clear_email_tags_in_field(driver, log, field_index=0)
    time.sleep(0.8)
    cc_cleared = clear_email_tags_in_field(driver, log, field_index=1)
    time.sleep(0.8)
    subject_cleared = clear_subject_field(driver, log)
    time.sleep(1.0)  # Extra DOM settle time before filling

    if not to_cleared or not cc_cleared:
        failed_fields = []
        if not to_cleared:
            failed_fields.append("To")
        if not cc_cleared:
            failed_fields.append("CC")
        field_list = " & ".join(failed_fields)
        log(f"  CRITICAL: {field_list} field(s) NOT cleared!", 'ERROR')
        log(f"  ABORTING row {index + 1} to prevent sending to wrong recipients.", 'ERROR')
        update_excel(excel_file, index, status=f'Failed - {field_list} Not Cleared')
        return False
    if not subject_cleared:
        log("  Subject not confirmed empty - proceeding with caution", 'WARNING')

    time.sleep(0.5)
    input_fields = driver.find_elements(
        By.XPATH,
        "//input[@placeholder='Enter emails separated by a space, comma, or semicolon.']")
    for fi in range(min(2, len(input_fields))):
        if not _is_tag_field_empty(driver, input_fields[fi], fi):
            field_name = "To" if fi == 0 else "CC"
            log(f"  ABORT: {field_name} still has tags after clearing!", 'ERROR')
            update_excel(excel_file, index, status=f'Failed - {field_name} Stale Tags')
            return False
    log("  Verified: To and CC fields are empty. Safe to proceed.", 'SUCCESS')

    # Fill To - re-query fresh DOM after clear
    log(f"  > Fill To: {row['To']}", 'INFO')
    _fill_email_token_field(driver, str(row['To']), 0, "To", log)
    time.sleep(0.5)

    # Fill CC
    if ('CC' in row and pd.notna(row['CC'])
            and str(row['CC']).strip().upper() not in ('N/A', 'NA', '')):
        log(f"  > Fill CC: {row['CC']}", 'INFO')
        _fill_email_token_field(driver, str(row['CC']), 1, "CC", log)
        time.sleep(0.5)

    # Fill Subject
    if ('Subject' in row and pd.notna(row['Subject'])
            and str(row['Subject']).strip().upper() not in ('N/A', 'NA', '')):
        log(f"  > Fill Subject: {row['Subject']}", 'INFO')
        _fill_subject_field(driver, str(row['Subject']), log)

    attach_str = str(row.get('Attachment', 'N/A'))
    attach_multiple_files(driver, attach_str, attachments_folder, log)
    time.sleep(2)

    log("  > Click Review", 'INFO')
    driver.execute_script("window.scrollBy(0, 200);")
    time.sleep(1)
    if not click_element_safe(driver, wait, [
        (By.XPATH, "//button[normalize-space()='Review']"),
        (By.XPATH, "//button[contains(text(), 'Review')]"),
        (By.XPATH, "//kat-button[@label='Review']//button"),
    ], timeout=10):
        log("  Could not click Review", 'WARNING')
        update_excel(excel_file, index, status='Failed')
        return False
    time.sleep(2)

    log("  > Click Send", 'INFO')
    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(1)
    driver.execute_script("window.scrollBy(0, 300);")
    time.sleep(1)
    if not click_element_safe(driver, wait, [
        (By.XPATH, "//button[normalize-space()='Send']"),
        (By.XPATH, "//button[contains(text(), 'Send')]"),
        (By.XPATH, "//kat-button[@label='Send']//button"),
    ], timeout=10):
        log("  Could not click Send", 'WARNING')
        update_excel(excel_file, index, status='Failed')
        return False
    time.sleep(4)
    log("  Reply sent successfully!", 'SUCCESS')

    log(f"  > Navigate back to case for annotation: {case_id}", 'INFO')
    driver.get(f"{base_url}/hz/view-case?caseId={case_id}")
    time.sleep(1)
    try:
        WebDriverWait(driver, 7).until(
            EC.presence_of_element_located((By.XPATH, "//section[contains(.,'Correspondence')]")))
        log("  Case page loaded", 'SUCCESS')
    except:
        log("  Case page may not be fully loaded, continuing...", 'WARNING')
    time.sleep(2)

    log("  > Click Annotate button", 'INFO')
    annotate_clicked = False
    driver.execute_script("window.scrollBy(0, 500);")
    time.sleep(1)
    for by, selector in [
        (By.CSS_SELECTOR,
         "div.react-grid-item:nth-child(7) > div:nth-child(1) > div:nth-child(1) > "
         "div:nth-child(1) > section:nth-child(1) > div:nth-child(1) > div:nth-child(4) > "
         "section:nth-child(1) > header:nth-child(1) > div:nth-child(3) > div:nth-child(1) > "
         "div:nth-child(1) > kat-button:nth-child(1) > button:nth-child(1)"),
        (By.XPATH, "//button[normalize-space()='Annotate']"),
        (By.XPATH, "//button[contains(text(), 'Annotate')]"),
        (By.XPATH, "//kat-button[@label='Annotate']//button"),
        (By.XPATH, "//kat-button[contains(@label, 'Annotate')]//button"),
    ]:
        try:
            annotate_btn = WebDriverWait(driver, 8).until(EC.element_to_be_clickable((by, selector)))
            scroll_element_to_center(driver, annotate_btn)
            time.sleep(0.5)
            click_element_safely(driver, annotate_btn, log)
            annotate_clicked = True
            log("  Annotate button clicked", 'SUCCESS')
            break
        except:
            continue
    if not annotate_clicked:
        try:
            js_result = driver.execute_script("""
                var buttons = document.querySelectorAll('button');
                for (var i = 0; i < buttons.length; i++) {
                    if (buttons[i].textContent.trim() === 'Annotate') {
                        buttons[i].scrollIntoView({block: 'center'});
                        buttons[i].click();
                        return 'clicked';
                    }
                }
                return 'not_found';
            """)
            if 'clicked' in js_result:
                annotate_clicked = True
                log(f"  Annotate clicked via JS", 'SUCCESS')
        except:
            pass
    if not annotate_clicked:
        log("  Could not click Annotate - skipping", 'WARNING')
        update_excel(excel_file, index, status='Sent')
        return True
    time.sleep(2)

    annotation_text = f"Reminder {followup_num} - {config['reason_code']} - {datetime.now().strftime('%Y-%m-%d')}"
    log(f"  > Fill annotation: '{annotation_text}'", 'INFO')
    annotation_filled = False
    time.sleep(2)
    for by, selector in [
        (By.XPATH, "//div[contains(.,'Add annotation')]//textarea"),
        (By.XPATH, "//textarea[ancestor::*[contains(.,'Add annotation')]]"),
        (By.XPATH, "(//section[contains(.,'Correspondence')]//textarea)[last()]"),
        (By.XPATH, "(//textarea)[last()]"),
        (By.CSS_SELECTOR, "textarea"),
    ]:
        try:
            ann_field = WebDriverWait(driver, 8).until(EC.presence_of_element_located((by, selector)))
            scroll_element_to_center(driver, ann_field)
            time.sleep(0.5)
            ann_field.click()
            time.sleep(0.3)
            ann_field.clear()
            ann_field.send_keys(annotation_text)
            entered = ann_field.get_attribute('value') or ''
            if len(entered.strip()) > 0:
                annotation_filled = True
                log(f"  Annotation text entered", 'SUCCESS')
                break
            else:
                driver.execute_script("""
                    arguments[0].value = arguments[1];
                    arguments[0].dispatchEvent(new Event('input', {bubbles: true}));
                """, ann_field, annotation_text)
                annotation_filled = True
                log(f"  Annotation entered via JS", 'SUCCESS')
                break
        except:
            continue
    if not annotation_filled:
        try:
            js_result = driver.execute_script("""
                var textareas = document.querySelectorAll('textarea');
                for (var i = textareas.length - 1; i >= 0; i--) {
                    var ta = textareas[i];
                    var rect = ta.getBoundingClientRect();
                    if (rect.width > 0 && rect.height > 0) {
                        ta.scrollIntoView({block: 'center'});
                        ta.focus();
                        ta.value = arguments[0];
                        ta.dispatchEvent(new Event('input', {bubbles: true}));
                        ta.dispatchEvent(new Event('change', {bubbles: true}));
                        return 'filled';
                    }
                }
                return 'not_found';
            """, annotation_text)
            if 'filled' in js_result:
                annotation_filled = True
                log(f"  Annotation filled via JS", 'SUCCESS')
        except:
            pass
    time.sleep(1)

    log("  > Click Save annotation", 'INFO')
    save_clicked = False
    for by, selector in [
        (By.XPATH, "//button[normalize-space()='Save annotation']"),
        (By.XPATH, "//button[contains(text(), 'Save annotation')]"),
        (By.XPATH, "//kat-button[@label='Save annotation']//button"),
        (By.XPATH, "//kat-button[contains(@label, 'Save')]//button"),
    ]:
        try:
            save_btn = WebDriverWait(driver, 8).until(EC.element_to_be_clickable((by, selector)))
            scroll_element_to_center(driver, save_btn)
            time.sleep(0.5)
            click_element_safely(driver, save_btn, log)
            save_clicked = True
            log("  Annotation saved!", 'SUCCESS')
            break
        except:
            continue
    if not save_clicked:
        try:
            js_result = driver.execute_script("""
                var buttons = document.querySelectorAll('button');
                for (var i = 0; i < buttons.length; i++) {
                    var text = buttons[i].textContent.trim();
                    if (text === 'Save annotation' || text === 'Save Annotation') {
                        buttons[i].scrollIntoView({block: 'center'});
                        buttons[i].click();
                        return 'clicked';
                    }
                }
                return 'not_found';
            """)
            if 'clicked' in js_result:
                save_clicked = True
                log(f"  Annotation saved via JS", 'SUCCESS')
        except:
            pass
    time.sleep(1.5)

    if save_clicked and annotation_filled:
        update_excel(excel_file, index, status='Sent')
        log(f"  R{followup_num} COMPLETE for Case {case_id}! (Reply + Annotation)", 'SUCCESS')
    else:
        update_excel(excel_file, index, status='Sent')
        log(f"  R{followup_num} PARTIAL for Case {case_id} (Reply sent, annotation may have failed)", 'WARNING')
    return True

# ============================================================
# REMINDER 1: NEW CASE
# ============================================================
def process_reminder_1(driver, wait, excel_file, attachments_folder, queue_email,
                       followup_num, config, base_url, log, set_progress, set_status, is_running):
    log(f"\n{'=' * 50}", 'HEADER')
    log(f"  REMINDER #1 - Creating New Cases", 'HEADER')
    log(f"{'=' * 50}", 'HEADER')
    log(f"  Category: {config['reason_category']}", 'INFO')
    log(f"  Code: {config['reason_code']}", 'INFO')
    select_resolved = config.get('select_resolved_on_create', False)
    if select_resolved:
        log(f"  Status: Will set to RESOLVED on create", 'WARNING')

    df = read_excel_data(excel_file)
    total = len(df)
    pending = df[df.get('Status', pd.Series([''] * len(df))) != 'Sent']
    if pending.empty:
        log("No pending rows to process.", 'WARNING')
        return
    log(f"Found {len(pending)} pending row(s) out of {total} total.", 'INFO')

    for idx, row in df.iterrows():
        if not is_running():
            break
        if not is_browser_alive(driver):
            raise NoSuchWindowException("Browser closed")
        if row.get('Status') == 'Sent':
            log(f"  [{idx + 1}/{total}] Already sent - skipping", 'INFO')
            continue
        set_status(f"Reminder 1: {idx + 1}/{total}")
        set_progress((idx / total) * 100)
        log(f"\n  [{idx + 1}/{total}] To: {row['To']}", 'INFO')
        try:
            log("  > Navigate to create-case", 'INFO')
            driver.get(f"{base_url}/hz/create-case")
            time.sleep(4)
            log("  > Create case with Customer ID", 'INFO')
            if not create_case_with_customer_id(driver, wait, log):
                messagebox.showinfo("Manual", "Create case manually, then click OK")
            time.sleep(1.5)
            if not select_queue_dropdown(driver, wait, queue_email, log):
                messagebox.showinfo("Manual", f"Select queue: {queue_email}")
            time.sleep(2)
            if not select_reason_category(driver, wait, config['reason_category'], log):
                messagebox.showinfo("Manual", "Select Reason Category manually, then click OK")
            time.sleep(1.5)

            log("  > Fill annotation", 'INFO')
            try:
                ann = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((
                        By.XPATH, "//textarea[@placeholder='Insert annotations here.']")))
                scroll_element_to_center(driver, ann)
                annotation_text = config.get('annotation_text') or (
                    f"Reminder {followup_num} - {config['reason_code']} - {datetime.now().strftime('%Y-%m-%d')}")
                send_keys_safely(driver, ann, annotation_text, log)
                log(f"  Annotation filled: {annotation_text}", 'SUCCESS')
            except:
                log("  Could not fill annotation", 'WARNING')
            time.sleep(2)

            if not select_reason_code(driver, wait, config['reason_code'], log):
                messagebox.showinfo("Manual", "Select Reason Code manually, then click OK")
            time.sleep(2)

            attach_str = str(row.get('Attachment', 'N/A'))
            attach_multiple_files(driver, attach_str, attachments_folder, log)
            time.sleep(5)
            driver.execute_script("window.scrollBy(0, 400);")
            time.sleep(1)
            clear_email_tags(driver, log)
            time.sleep(1)

            log(f"  > Fill To: {row['To']}", 'INFO')
            to_field = find_element_safe(driver, wait, [
                (By.XPATH, "//input[@placeholder='Enter emails separated by a space, comma, or semicolon.']"),
            ])
            if to_field:
                send_keys_safely(driver, to_field, str(row['To']), log)
                log("  To filled", 'SUCCESS')
            time.sleep(1)

            if ('CC' in row and pd.notna(row['CC'])
                    and str(row['CC']).strip().upper() not in ('N/A', 'NA', '')):
                log(f"  > Fill CC: {row['CC']}", 'INFO')
                for by, selector in [
                    (By.XPATH, "//span[text()='Cc']/../../../../..//input[@placeholder='Enter emails separated by a space, comma, or semicolon.']"),
                    (By.XPATH, "(//input[@placeholder='Enter emails separated by a space, comma, or semicolon.'])[2]"),
                ]:
                    try:
                        cc_field = WebDriverWait(driver, 5).until(
                            EC.presence_of_element_located((by, selector)))
                        scroll_element_to_center(driver, cc_field)
                        time.sleep(0.3)
                        send_keys_safely(driver, cc_field, str(row['CC']), log)
                        log("  CC filled", 'SUCCESS')
                        break
                    except:
                        continue

            log("  > Fill Subject", 'INFO')
            subj = find_element_safe(driver, wait, [
                (By.XPATH, "//input[@placeholder='This field is required.']"),
            ])
            if subj:
                send_keys_safely(driver, subj, str(row['Subject']), log)
                log("  Subject filled", 'SUCCESS')

            log("  > Fill Body", 'INFO')
            _fill_body_field(driver, wait, str(row['Body']), log)
            time.sleep(2)

            if select_resolved:
                select_resolved_on_create(driver, log)
                time.sleep(1)

            log("  > Click Review Case", 'INFO')
            click_element_safe(driver, wait, [
                (By.XPATH, "//button[text()='Review Case']"),
                (By.XPATH, "//button[contains(text(), 'Review')]"),
            ])
            time.sleep(2)

            log("  > Click Create Case (Send)", 'INFO')
            click_element_safe(driver, wait, [
                (By.XPATH, "//button[text()='Create Case']"),
                (By.XPATH, "//button[contains(text(), 'Create Case')]"),
                (By.XPATH, "//button[text()='Send']"),
            ])
            time.sleep(3)

            case_id = re.search(r'caseId=(\d+)', driver.current_url)
            case_id = (case_id.group(1) if case_id else "UNKNOWN")
            update_excel(excel_file, idx, case_id, 'Sent')
            log(f"  Sent! Case: {case_id}", 'SUCCESS')
            if select_resolved:
                log(f"  Case Status: RESOLVED", 'SUCCESS')

        except NoSuchWindowException:
            raise
        except Exception as e:
            log(f"  Error: {e}", 'ERROR')
            update_excel(excel_file, idx, None, 'Failed')
        time.sleep(2)

    set_progress(100)
    log(f"\n  Reminder 1 processing complete.", 'HEADER')

# ============================================================
# REMINDER 2: REPLY
# ============================================================
def process_reminder_2(driver, wait, excel_file, attachments_folder, config,
                       base_url, log, set_progress, set_status, is_running):
    followup_num = 2
    log(f"\n{'=' * 50}", 'HEADER')
    log(f"  REMINDER #2 - Reply to Existing Cases", 'HEADER')
    log(f"{'=' * 50}", 'HEADER')
    df = read_excel_data(excel_file)
    total = len(df)
    pending = df[df.get('Status', pd.Series([''] * len(df))) != 'Sent']
    pending = pending[pending['CaseID'].apply(is_case_id_valid)]
    if pending.empty:
        log("No pending rows to process.", 'WARNING')
        return
    log(f"Found {len(pending)} pending row(s) out of {total} total.", 'INFO')
    for index, row in df.iterrows():
        if not is_running():
            break
        if not is_browser_alive(driver):
            raise NoSuchWindowException("Browser closed")
        if row.get('Status') == 'Sent':
            log(f"  [{index + 1}/{total}] Already sent - skipping", 'INFO')
            continue
        if not is_case_id_valid(row.get('CaseID')):
            log(f"  [{index + 1}/{total}] No valid CaseID - skipping", 'WARNING')
            continue
        case_id = str(row['CaseID']).strip()
        if '.' in case_id:
            case_id = case_id.split('.')[0]
        set_status(f"Reminder 2: {index + 1}/{total}")
        set_progress((index / total) * 100)
        log(f"\n  [{index + 1}/{total}] Case {case_id}", 'INFO')
        try:
            _do_reply_annotate(driver, wait, excel_file, index, case_id, row,
                               followup_num, config, base_url, attachments_folder, log)
        except NoSuchWindowException:
            raise
        except Exception as e:
            log(f"  Error on Case {case_id}: {e}", 'ERROR')
            update_excel(excel_file, index, status='Failed')
        time.sleep(2)
    set_progress(100)
    log(f"\n  Reminder 2 processing complete.", 'HEADER')

# ============================================================
# REMINDERS 3, 4, 5
# ============================================================
def _process_reply_clear_replace(driver, wait, excel_file, attachments_folder, config,
                                  base_url, log, set_progress, set_status, is_running,
                                  followup_num, select_resolved=False):
    log(f"\n{'=' * 50}", 'HEADER')
    log(f"  REMINDER #{followup_num} - Reply (Clear & Replace Recipients)", 'HEADER')
    log(f"{'=' * 50}", 'HEADER')
    log(f"  Resolution Reason: {config.get('resolution_reason', config['reason_code'])}", 'INFO')
    df = read_excel_data(excel_file)
    total = len(df)
    pending = df[df.get('Status', pd.Series([''] * len(df))) != 'Sent']
    pending = pending[pending['CaseID'].apply(is_case_id_valid)]
    if pending.empty:
        log("No pending rows to process.", 'WARNING')
        return
    log(f"Found {len(pending)} pending row(s) out of {total} total.", 'INFO')
    sent_count = failed_count = skipped_count = 0
    for index, row in df.iterrows():
        if not is_running():
            break
        if not is_browser_alive(driver):
            raise NoSuchWindowException("Browser closed")
        if row.get('Status') == 'Sent':
            log(f"  [{index + 1}/{total}] Already sent - skipping", 'INFO')
            skipped_count += 1
            continue
        if not is_case_id_valid(row.get('CaseID')):
            log(f"  [{index + 1}/{total}] No valid CaseID - skipping", 'WARNING')
            skipped_count += 1
            continue
        case_id = str(row['CaseID']).strip()
        if '.' in case_id:
            case_id = case_id.split('.')[0]
        set_status(f"Reminder {followup_num}: {index + 1}/{total}")
        set_progress((index / total) * 100)
        log(f"\n  [{index + 1}/{total}] Case {case_id} > {row['To']}", 'INFO')
        try:
            result = _do_reply_clear_and_replace(
                driver, wait, excel_file, index, case_id, row, followup_num,
                config, base_url, attachments_folder, log, select_resolved=select_resolved)
            if result:
                sent_count += 1
            else:
                failed_count += 1
        except NoSuchWindowException:
            raise
        except Exception as e:
            log(f"  Error on Case {case_id}: {e}", 'ERROR')
            update_excel(excel_file, index, status='Failed')
            failed_count += 1
        time.sleep(2)
    set_progress(100)
    log(f"\n{'=' * 50}", 'HEADER')
    log(f"  Reminder {followup_num} processing complete.", 'HEADER')
    log(f"  Sent: {sent_count}", 'SUCCESS')
    log(f"  Failed: {failed_count}", 'ERROR' if failed_count > 0 else 'INFO')
    log(f"  Skipped: {skipped_count}", 'INFO')
    log(f"  Total: {total}", 'INFO')
    log(f"{'=' * 50}", 'HEADER')

def process_reminder_3(driver, wait, excel_file, attachments_folder, config,
                       base_url, log, set_progress, set_status, is_running):
    _process_reply_clear_replace(
        driver, wait, excel_file, attachments_folder, config,
        base_url, log, set_progress, set_status, is_running,
        followup_num=3, select_resolved=False)

def process_reminder_4(driver, wait, excel_file, attachments_folder, config,
                       base_url, log, set_progress, set_status, is_running):
    _process_reply_clear_replace(
        driver, wait, excel_file, attachments_folder, config,
        base_url, log, set_progress, set_status, is_running,
        followup_num=4, select_resolved=False)

def process_reminder_5(driver, wait, excel_file, attachments_folder, config,
                       base_url, log, set_progress, set_status, is_running):
    _process_reply_clear_replace(
        driver, wait, excel_file, attachments_folder, config,
        base_url, log, set_progress, set_status, is_running,
        followup_num=5, select_resolved=True)

# ============================================================
# MAIN DISPATCHER
# ============================================================
def send_paragon_emails(excel_file, attachments_folder, queue_email, followup_num,
                        process_type='IAA', log_callback=None, progress_callback=None,
                        status_callback=None, check_running=None, gui_ref=None):
    log = log_callback or print
    set_progress = progress_callback or (lambda x: None)
    set_status = status_callback or (lambda x: None)
    is_running = check_running or (lambda: True)
    config = PROCESS_CONFIGS[process_type]['followup_config'][followup_num]
    base_url = PARAGON_BASE_URL

    log(f"Starting Chrome... (Process: {process_type})", 'INFO')
    options = webdriver.ChromeOptions()
    options.add_experimental_option("detach", True)
    options.add_argument("--disable-popup-blocking")
    options.add_argument("--start-maximized")
    driver = webdriver.Chrome(options=options)
    driver.maximize_window()
    wait = WebDriverWait(driver, 20)
    if gui_ref:
        gui_ref.driver = driver

    try:
        log("Opening Paragon...", 'INFO')
        driver.get(f"{base_url}/hz/lobby")
        log("Please login to Paragon in the Chrome browser!", 'WARNING')
        set_status("Waiting for login... Click 'I Have Logged In' when ready")
        if gui_ref:
            gui_ref.root.after(0, lambda: gui_ref.login_confirm_btn.config(
                state=tk.NORMAL, bg='#2980b9'))
            gui_ref.root.after(0, lambda: gui_ref.login_status_var.set(
                "Chrome opened - Please log in to Paragon"))
            gui_ref.root.after(0, lambda: gui_ref.login_status_label.config(
                fg='#e67e22'))
            # Give tkinter main loop time to process and render UI updates
            time.sleep(0.5)
        log("Waiting for login confirmation via GUI button...", 'INFO')
        timeout_seconds = 300
        elapsed = 0
        while not gui_ref.login_confirmed and elapsed < timeout_seconds:
            if not is_running():
                raise Exception("Automation stopped by user.")
            time.sleep(0.5)      # Shorter sleep = more responsive UI
            elapsed += 0.5
            if elapsed % 30 == 0:
                log(f"  Still waiting for login confirmation... ({int(elapsed)}s)", 'WARNING')
        if not gui_ref.login_confirmed:
            raise Exception("Login confirmation timed out after 5 minutes.")
        if not is_browser_alive(driver):
            raise Exception("Chrome was closed!")
        log("Login confirmed - Starting automation", 'SUCCESS')
        time.sleep(3)

        if followup_num == 1:
            process_reminder_1(driver, wait, excel_file, attachments_folder, queue_email,
                               followup_num, config, base_url, log, set_progress, set_status, is_running)
        elif followup_num == 2:
            process_reminder_2(driver, wait, excel_file, attachments_folder, config,
                               base_url, log, set_progress, set_status, is_running)
        elif followup_num == 3:
            process_reminder_3(driver, wait, excel_file, attachments_folder, config,
                               base_url, log, set_progress, set_status, is_running)
        elif followup_num == 4:
            process_reminder_4(driver, wait, excel_file, attachments_folder, config,
                               base_url, log, set_progress, set_status, is_running)
        elif followup_num == 5:
            process_reminder_5(driver, wait, excel_file, attachments_folder, config,
                               base_url, log, set_progress, set_status, is_running)

        set_progress(100)
        set_status("Complete!")
        log("All done!", 'SUCCESS')
    except Exception as e:
        log(f"Error: {e}", 'ERROR')
        raise
    finally:
        log("Automation finished. Browser left open for review.", 'INFO')

# ============================================================
# TAB 3: ROSEBREAD SCHEDULING
# ============================================================
def generate_rosebread_scheduling_comment(row, login, process_type='IAA'):
    reminder = int(row["remindertype"])
    paragon = str(row["caseid"]).strip()
    date = pd.to_datetime(row["sentdate"]).strftime("%m/%d/%Y")
    prefix = PROCESS_CONFIGS[process_type]['scheduling_comment_prefix']
    if reminder == 1:
        return f"{date}: {prefix} pre-audit notification sent to supplier on Paragon Case ID - {paragon}: {login}"
    elif reminder == 2:
        return f"{date}: {prefix} Reminder sent on Paragon Case ID - {paragon}: {login}"
    elif reminder == 3:
        return f"{date}: {prefix} MA Audit report due from supplier, escalated to SM as per escalation matrix on Paragon Case ID - {paragon}: {login}"
    elif reminder == 4:
        return f"{date}: {prefix} MA Audit report due from supplier, second reminder to SM as per escalation matrix on Paragon Case ID - {paragon}: {login}"
    elif reminder == 5:
        return f"{date}: {prefix} BU Not Responsive - Due Diligence Needed, Paragon case ID - {paragon}: {login}"
    else:
        return "Invalid Reminder"

def rosebread_click_save(driver, wait, log):
    try:
        log("  Clicking Save...", 'INFO')
        save_btn = WebDriverWait(driver, 30).until(EC.element_to_be_clickable((
            By.XPATH,
            "//input[@value='Save']"
            "| //button[normalize-space(text())='Save']"
            "| //a[normalize-space(text())='Save']"
            "| //*[contains(@class,'a-button')][.//*[normalize-space(text())='Save']]"
        )))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", save_btn)
        time.sleep(0.5)
        driver.execute_script("arguments[0].click();", save_btn)
        log("  Save clicked!", 'SUCCESS')
        time.sleep(2)
        try:
            WebDriverWait(driver, 30).until(EC.presence_of_element_located((
                By.XPATH,
                "(//*[contains(text(),'Schedule Type')]/following::a[contains(text(),'Edit')])[1]"
            )))
            log("  Save confirmed - Edit button visible again!", 'SUCCESS')
            return True
        except:
            log("  Save may have worked - continuing...", 'WARNING')
            return True
    except Exception as e:
        log(f"  Save button error: {e}", 'WARNING')
        try:
            save_btns = driver.find_elements(By.XPATH, "//*[normalize-space(text())='Save']")
            for btn in save_btns:
                if btn.is_displayed():
                    driver.execute_script("arguments[0].click();", btn)
                    log("  Fallback Save clicked!", 'SUCCESS')
                    time.sleep(2)
                    return True
        except Exception as e2:
            log(f"  Fallback save failed: {e2}", 'ERROR')
        return False

def rosebread_validate_field(element, expected_text, field_name, log):
    actual = element.get_attribute("value") or ""
    if expected_text in actual:
        log(f"  {field_name} validated OK", 'SUCCESS')
        return True
    else:
        log(f"  WARNING: {field_name} mismatch!", 'WARNING')
        log(f"  Expected to contain: {expected_text[:60]}", 'WARNING')
        log(f"  Actual: {actual[:60]}", 'WARNING')
        return False

def run_rosebread_scheduling(excel_file, login, process_type='IAA', log=None,
                              set_progress=None, set_status=None, is_running=None, gui_ref=None):
    log = log or print
    set_progress = set_progress or (lambda x: None)
    set_status = set_status or (lambda x: None)
    is_running = is_running or (lambda: True)
    process_label = PROCESS_CONFIGS[process_type]['label']

    log("=" * 50, 'HEADER')
    log(f" TAB 3 - ROSEBREAD SCHEDULING ({process_label})", 'HEADER')
    log("=" * 50, 'HEADER')
    log(f"  Login: {login}", 'INFO')
    log(f"  Process: {process_type}", 'INFO')

    log("\n[1/4] Connecting to Chrome on port 9222...", 'INFO')
    set_status("Connecting to Chrome...")
    try:
        from selenium.webdriver.chrome.options import Options
        chrome_options = Options()
        chrome_options.add_experimental_option("debuggerAddress", "localhost:9222")
        driver = webdriver.Chrome(options=chrome_options)
        rb_wait = WebDriverWait(driver, 30)
        rosebread_found = False
        for handle in driver.window_handles:
            driver.switch_to.window(handle)
            if 'rosebread' in driver.current_url.lower():
                rosebread_found = True
                break
        if rosebread_found:
            log(f"  Connected to Rosebread tab: {driver.current_url[:60]}", 'SUCCESS')
        else:
            log("  Connected but no Rosebread tab. Navigating...", 'WARNING')
            driver.get(ROSEBREAD_BASE_URL)
            time.sleep(3)
            log(f"  Current URL: {driver.current_url[:60]}", 'INFO')
    except Exception as e:
        log(f"  Cannot connect to Chrome: {e}", 'ERROR')
        log("", 'INFO')
        log("  FIX:", 'WARNING')
        log("  1. Click 'Launch Chrome for Rosebread'", 'INFO')
        log("  2. Refresh AEA extension", 'INFO')
        log("  3. Login to Rosebread", 'INFO')
        log("  4. Click 'Test Connection'", 'INFO')
        log("  5. Then click START ROSEBREAD", 'INFO')
        raise Exception(
            "Chrome not running on port 9222.\n\n"
            "1. Click 'Launch Chrome for Rosebread'\n"
            "2. Refresh AEA & Login to Rosebread\n"
            "3. Click 'Test Connection'\n"
            "4. Then click START ROSEBREAD"
        )

    log("\n[2/4] Loading Excel...", 'INFO')
    set_status("Loading Excel...")
    try:
        df = pd.read_excel(excel_file)
        df.columns = df.columns.str.strip().str.lower()
        log(f"  Loaded {len(df)} rows", 'SUCCESS')
        log(f"  Columns: {list(df.columns)}", 'INFO')
    except Exception as e:
        log(f"  Excel error: {e}", 'ERROR')
        raise Exception(f"Cannot read Excel file:\n{e}")

    required_cols = ['audit_id', 'siteid', 'caseid', 'remindertype', 'sentdate']
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        log(f"  Missing columns: {missing}", 'ERROR')
        raise Exception(f"Missing required columns: {missing}")

    total = len(df)
    log("\n[3/4] Processing rows...", 'INFO')
    set_status("Processing...")
    success_count = 0
    fail_count = 0
    failed_rows = []

    for index, row in df.iterrows():
        if not is_running():
            log("  Stopped by user.", 'WARNING')
            break
        try:
            _ = driver.current_url
        except:
            log("  Chrome was closed!", 'ERROR')
            break

        row_num = index + 1
        set_status(f"Rosebread: {row_num}/{total}")
        set_progress((index / total) * 100)

        try:
            audit_id = str(row["audit_id"]).strip()
            site_id = str(row["siteid"]).strip()
            if '.' in audit_id:
                audit_id = audit_id.split('.')[0]
            if '.' in site_id:
                site_id = site_id.split('.')[0]
            paragon_id = ''.join(filter(str.isdigit, str(row["caseid"]).strip()))
            row_process = str(row.get('processtype', process_type)).strip().upper()
            if row_process not in PROCESS_CONFIGS:
                row_process = process_type

            url = f"{ROSEBREAD_BASE_URL}/#audit?siteId={site_id}&auditId={audit_id}"
            log(f"\n{'=' * 50}", 'HEADER')
            log(f"  Row {row_num}/{total} | Audit: {audit_id} | Site: {site_id} | Process: {row_process}", 'HEADER')
            log(f"{'=' * 50}", 'HEADER')

            driver.get(url)
            time.sleep(3)
            page_loaded = False
            for attempt in range(3):
                try:
                    WebDriverWait(driver, 15).until(EC.presence_of_element_located((
                        By.XPATH,
                        "//*[contains(text(),'Schedule Type')] | //*[contains(text(),'Audit ID')] | //a[contains(text(),'Edit')]"
                    )))
                    page_loaded = True
                    log("  Page loaded!", 'SUCCESS')
                    break
                except:
                    if attempt < 2:
                        log(f"  Retrying... ({attempt + 2}/3)", 'WARNING')
                        driver.refresh()
                        time.sleep(3)
            if not page_loaded:
                log(f"  SKIP row {row_num} - page did not load", 'ERROR')
                fail_count += 1
                failed_rows.append(row_num)
                continue

            time.sleep(2)
            try:
                edit_btn = rb_wait.until(EC.element_to_be_clickable((
                    By.XPATH,
                    "(//*[contains(text(),'Schedule Type')]/following::a[contains(text(),'Edit')])[1]"
                )))
                driver.execute_script("arguments[0].click();", edit_btn)
                log("  Edit clicked!", 'SUCCESS')
                time.sleep(3)
            except Exception as e:
                log(f"  Edit failed: {e}", 'ERROR')
                fail_count += 1
                failed_rows.append(row_num)
                continue

            sched_comment = generate_rosebread_scheduling_comment(row, login, row_process)
            log(f"  Sched: {sched_comment[:70]}...", 'INFO')
            try:
                sched_box = rb_wait.until(EC.presence_of_element_located((
                    By.XPATH,
                    "//label[contains(text(),'Scheduling Comments')]/following::textarea[1]"
                )))
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", sched_box)
                time.sleep(0.5)
                existing = sched_box.get_attribute("value") or ""
                new_sched = (sched_comment + "\n" + existing if existing else sched_comment)
                sched_box.clear()
                sched_box.send_keys(new_sched)
                log("  Scheduling comment added!", 'SUCCESS')
            except Exception as e:
                log(f"  Sched failed: {e}", 'ERROR')
                fail_count += 1
                failed_rows.append(row_num)
                continue

            time.sleep(1)
            audit_comment = paragon_id
            log(f"  Audit comment: {audit_comment}", 'INFO')
            try:
                audit_box = rb_wait.until(EC.presence_of_element_located((
                    By.XPATH, "//textarea[@placeholder='Enter audit comments']"
                )))
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", audit_box)
                time.sleep(0.5)
                driver.execute_script("arguments[0].click();", audit_box)
                time.sleep(0.3)
                existing_audit = audit_box.get_attribute("value") or ""
                new_audit = (audit_comment + "\n" + existing_audit if existing_audit else audit_comment)
                audit_box.clear()
                audit_box.send_keys(new_audit)
                log("  Audit comment added!", 'SUCCESS')
            except Exception as e:
                log(f"  Audit failed: {e}", 'ERROR')
                fail_count += 1
                failed_rows.append(row_num)
                continue

            time.sleep(1)
            sched_ok = rosebread_validate_field(sched_box, sched_comment, "Scheduling", log)
            audit_ok = rosebread_validate_field(audit_box, audit_comment, "Audit", log)
            if not (sched_ok and audit_ok):
                log(f"  SKIP row {row_num} - validation failed", 'ERROR')
                fail_count += 1
                failed_rows.append(row_num)
                continue

            saved = rosebread_click_save(driver, rb_wait, log)
            if saved:
                success_count += 1
                log(f"  Row {row_num} SAVED!", 'SUCCESS')
            else:
                fail_count += 1
                failed_rows.append(row_num)
                log(f"  Row {row_num} save may have failed", 'WARNING')
            time.sleep(3)

        except Exception as e:
            log(f"  Error row {row_num}: {e}", 'ERROR')
            fail_count += 1
            failed_rows.append(row_num)

        set_progress(((index + 1) / total) * 100)

    set_progress(100)
    log(f"\n{'=' * 50}", 'HEADER')
    log(f"  [4/4] COMPLETE", 'HEADER')
    log(f"{'=' * 50}", 'HEADER')
    log(f"  Total rows: {total}", 'INFO')
    log(f"  Success: {success_count}", 'SUCCESS')
    log(f"  Failed: {fail_count}", 'ERROR' if fail_count > 0 else 'INFO')
    if failed_rows:
        log(f"  Failed rows: {failed_rows}", 'WARNING')
    log("  Browser left open for review.", 'INFO')
    set_status(f"Done! {success_count} saved, {fail_count} failed")

# ============================================================
# GUI
# ============================================================
class ReminderToolGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("MAGNIZENT V2.0")
        self.root.geometry("900x900")
        self.root.configure(bg='#f0f0f0')
        self.is_running = False
        self.login_confirmed = False
        self.driver = None

        self.etlm_path = tk.StringVar()
        self.precheck_reminder = tk.IntVar(value=1)
        self.process_type_tab1 = tk.StringVar(value='IAA')
        self.tab1_log_queue = queue.Queue()
        self.tab1_reminder_widgets = []

        self.excel_path = tk.StringVar()
        self.attachments_path = tk.StringVar(value="")
        self.queue_email = tk.StringVar(value=IAA_QUEUE_EMAIL)
        self.selected_followup = tk.IntVar(value=1)
        self.process_type_tab2 = tk.StringVar(value='IAA')
        self.tab2_log_queue = queue.Queue()
        self.tab2_reminder_widgets = []

        self.rb_excel_path = tk.StringVar()
        _default_login = os.environ.get('USERNAME', '').lower() or ''
        self.rb_login = tk.StringVar(value=_default_login)
        self.process_type_tab3 = tk.StringVar(value='IAA')
        self.tab3_log_queue = queue.Queue()
        self.tab3_running = False

        self._build_gui()
        self._check_log_queues()

    def _build_gui(self):
        title_frame = tk.Frame(self.root, bg='#2c3e50', pady=10)
        title_frame.pack(fill=tk.X)
        tk.Label(title_frame, text="MAGNIZENT V2.0",
                 font=('Segoe UI', 16, 'bold'), fg='white', bg='#2c3e50').pack()
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        self.tab1 = ttk.Frame(self.notebook)
        self.notebook.add(self.tab1, text=" Tab 1: Pre-Check Generator ")
        self._build_tab1()
        self.tab2 = ttk.Frame(self.notebook)
        self.notebook.add(self.tab2, text=" Tab 2: Outbound Sender ")
        self._build_tab2()
        self.tab3 = ttk.Frame(self.notebook)
        self.notebook.add(self.tab3, text=" Tab 3: Rosebread Scheduling ")
        self._build_tab3()

    def _build_tab1(self):
        main = ttk.Frame(self.tab1, padding=15)
        main.pack(fill=tk.BOTH, expand=True)
        file_frame = ttk.LabelFrame(main, text="ETLM Input File", padding=10)
        file_frame.pack(fill=tk.X, pady=(0, 10))
        row1 = ttk.Frame(file_frame)
        row1.pack(fill=tk.X, pady=3)
        ttk.Label(row1, text="ETLM File:", width=15, anchor='w').pack(side=tk.LEFT)
        ttk.Entry(row1, textvariable=self.etlm_path, width=50).pack(side=tk.LEFT, padx=5)
        ttk.Button(row1, text="Browse", command=self._browse_etlm).pack(side=tk.LEFT, padx=2)
        process_frame = ttk.LabelFrame(main, text="Process Type", padding=10)
        process_frame.pack(fill=tk.X, pady=(0, 10))
        process_row = ttk.Frame(process_frame)
        process_row.pack(fill=tk.X)
        tk.Radiobutton(process_row, text=" IAA (Industry Association Audit)",
                       variable=self.process_type_tab1, value='IAA',
                       font=('Segoe UI', 10, 'bold'), fg='#2E86AB', bg='#f0f0f0',
                       activebackground='#f0f0f0',
                       command=self._on_process_type_change_tab1).pack(side=tk.LEFT, padx=10)
        tk.Radiobutton(process_row, text=" AMA (Amazon Manufacturing Audit)",
                       variable=self.process_type_tab1, value='AMA',
                       font=('Segoe UI', 10, 'bold'), fg='#8e44ad', bg='#f0f0f0',
                       activebackground='#f0f0f0',
                       command=self._on_process_type_change_tab1).pack(side=tk.LEFT, padx=10)
        self.tab1_reminder_frame = ttk.LabelFrame(
            main, text="Select Reminder Type (applies to ALL rows)", padding=10)
        self.tab1_reminder_frame.pack(fill=tk.X, pady=(0, 10))
        self._build_tab1_reminder_options()
        action_frame = ttk.Frame(main)
        action_frame.pack(fill=tk.X, pady=10)
        self.generate_btn = tk.Button(
            action_frame, text="Generate Pre-Check",
            font=('Segoe UI', 11, 'bold'), bg='#27ae60', fg='white',
            padx=20, pady=8, command=self._start_precheck)
        self.generate_btn.pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Open Output Folder",
                   command=self._open_output_folder).pack(side=tk.LEFT, padx=5)
        progress_frame = ttk.LabelFrame(main, text="Progress", padding=10)
        progress_frame.pack(fill=tk.X, pady=(0, 10))
        self.tab1_progress_var = tk.DoubleVar()
        ttk.Progressbar(progress_frame, variable=self.tab1_progress_var,
                        maximum=100).pack(fill=tk.X, pady=5)
        self.tab1_status_var = tk.StringVar(value="Ready")
        ttk.Label(progress_frame, textvariable=self.tab1_status_var,
                  font=('Segoe UI', 10)).pack()
        log_frame = ttk.LabelFrame(main, text="Log", padding=10)
        log_frame.pack(fill=tk.BOTH, expand=True)
        self.tab1_log = scrolledtext.ScrolledText(log_frame, height=10, font=('Consolas', 9))
        self.tab1_log.pack(fill=tk.BOTH, expand=True)
        for tag, color in [('INFO', 'black'), ('SUCCESS', '#27ae60'),
                           ('ERROR', '#e74c3c'), ('WARNING', '#f39c12')]:
            self.tab1_log.tag_configure(tag, foreground=color)
        self.tab1_log.tag_configure('HEADER', foreground='#2980b9', font=('Consolas', 9, 'bold'))
        ttk.Button(log_frame, text="Clear Log",
                   command=lambda: self.tab1_log.delete(1.0, tk.END)).pack(pady=5)

    def _build_tab1_reminder_options(self):
        for widget in self.tab1_reminder_widgets:
            widget.destroy()
        self.tab1_reminder_widgets.clear()
        process_type = self.process_type_tab1.get()
        cfg = PROCESS_CONFIGS[process_type]
        IAA_INFO = {
            1: ("Reminder 1", "New Case | EN + local blurb | 2-3 attachments", "#3498db"),
            2: ("Reminder 2", "Reply (R1 thread) | EN + local blurb | 2-3 attachments", "#27ae60"),
            3: ("Reminder 3", "Escalation | EN only | new To/CC/Subject required", "#f39c12"),
            4: ("Reminder 4", "Final Escalation | EN only | reply to thread", "#e67e22"),
            5: ("Reminder 5", "Final Notice | static EN | reply to thread", "#e74c3c"),
        }
        AMA_INFO = {1: ("AMA Notification", "New Case | EN + local blurb | AMA attachments", "#8e44ad")}
        info_map = AMA_INFO if process_type == 'AMA' else IAA_INFO
        self.precheck_reminder.set(1)
        for num in cfg['reminder_options']:
            name, desc, color = info_map[num]
            row = ttk.Frame(self.tab1_reminder_frame)
            row.pack(fill=tk.X, pady=2)
            self.tab1_reminder_widgets.append(row)
            ttk.Radiobutton(row, text=name,
                            variable=self.precheck_reminder, value=num).pack(side=tk.LEFT)
            tk.Label(row, text=f"  {desc}", fg=color, bg='#f0f0f0',
                     font=('Segoe UI', 8)).pack(side=tk.LEFT)

    def _on_process_type_change_tab1(self):
        self._build_tab1_reminder_options()
        process_type = self.process_type_tab1.get()
        self.process_type_tab2.set(process_type)
        cfg = PROCESS_CONFIGS[process_type]
        self.queue_email.set(cfg['default_queue'])
        self.root.after(0, self._build_tab2_reminder_options)
        self._log_tab1(f"Process type: {process_type} | Queue: {cfg['default_queue']}", 'INFO')

    def _build_tab2(self):
        main = ttk.Frame(self.tab2, padding=15)
        main.pack(fill=tk.BOTH, expand=True)
        tk.Label(main, text="DO NOT CLOSE Chrome browser during automation!",
                 font=('Segoe UI', 10, 'bold'), fg='#e74c3c', bg='#f0f0f0').pack(pady=(0, 10))
        file_frame = ttk.LabelFrame(main, text="File Configuration", padding=10)
        file_frame.pack(fill=tk.X, pady=(0, 10))
        row1 = ttk.Frame(file_frame)
        row1.pack(fill=tk.X, pady=3)
        ttk.Label(row1, text="Precheck Excel:", width=18, anchor='w').pack(side=tk.LEFT)
        ttk.Entry(row1, textvariable=self.excel_path, width=42).pack(side=tk.LEFT, padx=5)
        ttk.Button(row1, text="Browse", command=self._browse_excel).pack(side=tk.LEFT, padx=2)
        row2 = ttk.Frame(file_frame)
        row2.pack(fill=tk.X, pady=3)
        ttk.Label(row2, text="Attachments Folder:", width=18, anchor='w').pack(side=tk.LEFT)
        ttk.Entry(row2, textvariable=self.attachments_path, width=42).pack(side=tk.LEFT, padx=5)
        ttk.Button(row2, text="Browse", command=self._browse_attachments).pack(side=tk.LEFT, padx=2)
        self.attach_status_label = tk.Label(row2, text="", fg='#e74c3c', bg='#f0f0f0',
                                            font=('Segoe UI', 8))
        self.attach_status_label.pack(side=tk.LEFT, padx=5)
        row3 = ttk.Frame(file_frame)
        row3.pack(fill=tk.X, pady=3)
        ttk.Label(row3, text="Queue Email:", width=18, anchor='w').pack(side=tk.LEFT)
        ttk.Entry(row3, textvariable=self.queue_email, width=42).pack(side=tk.LEFT, padx=5)
        process_frame = ttk.LabelFrame(main, text="Process Type", padding=10)
        process_frame.pack(fill=tk.X, pady=(0, 10))
        process_row = ttk.Frame(process_frame)
        process_row.pack(fill=tk.X)
        tk.Radiobutton(process_row, text=" IAA", variable=self.process_type_tab2, value='IAA',
                       font=('Segoe UI', 10, 'bold'), fg='#2E86AB', bg='#f0f0f0',
                       activebackground='#f0f0f0',
                       command=self._on_process_type_change_tab2).pack(side=tk.LEFT, padx=10)
        tk.Radiobutton(process_row, text=" AMA", variable=self.process_type_tab2, value='AMA',
                       font=('Segoe UI', 10, 'bold'), fg='#8e44ad', bg='#f0f0f0',
                       activebackground='#f0f0f0',
                       command=self._on_process_type_change_tab2).pack(side=tk.LEFT, padx=10)
        self.tab2_followup_frame = ttk.LabelFrame(main, text="Select Reminder Type", padding=10)
        self.tab2_followup_frame.pack(fill=tk.X, pady=(0, 10))
        self._build_tab2_reminder_options()
        action_frame = ttk.Frame(main)
        action_frame.pack(fill=tk.X, pady=10)
        self.start_btn = tk.Button(
            action_frame, text="START",
            font=('Segoe UI', 12, 'bold'), bg='#27ae60', fg='white',
            padx=25, pady=10, command=self._start_automation)
        self.start_btn.pack(side=tk.LEFT, padx=5)
        self.stop_btn = tk.Button(
            action_frame, text="STOP",
            font=('Segoe UI', 12, 'bold'), bg='#e74c3c', fg='white',
            padx=25, pady=10, command=self._stop_automation, state=tk.DISABLED)
        self.stop_btn.pack(side=tk.LEFT, padx=5)
        ttk.Button(action_frame, text="Open Excel",
                   command=self._open_excel).pack(side=tk.LEFT, padx=5)
        login_frame = ttk.LabelFrame(main, text="Browser Login Status", padding=10)
        login_frame.pack(fill=tk.X, pady=(0, 10))
        login_row = ttk.Frame(login_frame)
        login_row.pack(fill=tk.X)
        self.login_status_var = tk.StringVar(value="Not logged in")
        self.login_status_label = tk.Label(
            login_row, textvariable=self.login_status_var,
            font=('Segoe UI', 10, 'bold'), fg='#e74c3c', bg='#f0f0f0')
        self.login_status_label.pack(side=tk.LEFT, padx=5)
        self.login_confirm_btn = tk.Button(
            login_row, text="I Have Logged In to Paragon",
            font=('Segoe UI', 10, 'bold'), bg='#2980b9', fg='white',
            padx=15, pady=5, state=tk.DISABLED, command=self._confirm_login)
        self.login_confirm_btn.pack(side=tk.RIGHT, padx=5)
        tk.Label(login_frame,
                 text="After Chrome opens, log in to Paragon fully, then click the button above to confirm.",
                 font=('Segoe UI', 8), fg='#7f8c8d', bg='#f0f0f0').pack(anchor='w', pady=(5, 0))
        progress_frame = ttk.LabelFrame(main, text="Progress", padding=10)
        progress_frame.pack(fill=tk.X, pady=(0, 10))
        self.tab2_progress_var = tk.DoubleVar()
        ttk.Progressbar(progress_frame, variable=self.tab2_progress_var,
                        maximum=100).pack(fill=tk.X, pady=5)
        self.tab2_status_var = tk.StringVar(value="Ready")
        ttk.Label(progress_frame, textvariable=self.tab2_status_var,
                  font=('Segoe UI', 10)).pack()
        log_frame = ttk.LabelFrame(main, text="Log", padding=10)
        log_frame.pack(fill=tk.BOTH, expand=True)
        self.tab2_log = scrolledtext.ScrolledText(log_frame, height=8, font=('Consolas', 9))
        self.tab2_log.pack(fill=tk.BOTH, expand=True)
        for tag, color in [('INFO', 'black'), ('SUCCESS', '#27ae60'),
                           ('ERROR', '#e74c3c'), ('WARNING', '#f39c12')]:
            self.tab2_log.tag_configure(tag, foreground=color)
        self.tab2_log.tag_configure('HEADER', foreground='#2980b9', font=('Consolas', 9, 'bold'))
        ttk.Button(log_frame, text="Clear Log",
                   command=lambda: self.tab2_log.delete(1.0, tk.END)).pack(pady=5)

    def _build_tab2_reminder_options(self):
        for widget in self.tab2_reminder_widgets:
            widget.destroy()
        self.tab2_reminder_widgets.clear()
        process_type = self.process_type_tab2.get()
        cfg = PROCESS_CONFIGS[process_type]
        IAA_INFO = {
            1: ("1st Reminder", "NEW CASE | Reason Cat + Code | Attachments Required", "#3498db"),
            2: ("2nd Reminder", "REPLY | Resolution Reason + Annotation | Attachments Required", "#27ae60"),
            3: ("3rd Reminder", "REPLY | Clear To/CC/Subject > Fill from Excel + Annotation", "#f39c12"),
            4: ("4th Reminder", "REPLY | Clear To/CC/Subject > Fill from Excel + Annotation", "#e67e22"),
            5: ("5th Reminder", "REPLY | Clear To/CC/Subject > Fill from Excel + Resolve Case", "#e74c3c"),
        }
        AMA_INFO = {1: ("AMA Notification", "NEW CASE | AMA Reason Cat + Code | AMA Attachments", "#8e44ad")}
        info_map = AMA_INFO if process_type == 'AMA' else IAA_INFO
        self.selected_followup.set(1)
        for num in cfg['reminder_options']:
            name, desc, color = info_map[num]
            row = ttk.Frame(self.tab2_followup_frame)
            row.pack(fill=tk.X, pady=2)
            self.tab2_reminder_widgets.append(row)
            ttk.Radiobutton(row, text=name,
                            variable=self.selected_followup, value=num).pack(side=tk.LEFT)
            tk.Label(row, text=f"  {desc}", fg=color, bg='#f0f0f0',
                     font=('Segoe UI', 8)).pack(side=tk.LEFT)

    def _on_process_type_change_tab2(self):
        self._build_tab2_reminder_options()
        process_type = self.process_type_tab2.get()
        cfg = PROCESS_CONFIGS[process_type]
        self.queue_email.set(cfg['default_queue'])
        self._log_tab2(f"Process type: {process_type} | Queue: {cfg['default_queue']}", 'INFO')

    def _build_tab3(self):
        main = ttk.Frame(self.tab3, padding=10)
        main.pack(fill=tk.BOTH, expand=True)
        tk.Label(main, text="ROSEBREAD SCHEDULING COMMENTS (PROD + AUTO SAVE)",
                 font=('Segoe UI', 11, 'bold'), fg='#8e44ad', bg='#f0f0f0').pack(pady=(0, 3))
        tk.Label(main,
                 text="Step 1: Launch Chrome | Step 2: Login to Rosebread | Step 3: Test Connection | Step 4: Start",
                 font=('Segoe UI', 9), fg='#e67e22', bg='#f0f0f0').pack(pady=(0, 8))
        top_frame = ttk.Frame(main)
        top_frame.pack(fill=tk.X, pady=(0, 5))
        left_frame = ttk.Frame(top_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        config_frame = ttk.LabelFrame(left_frame, text="Configuration", padding=6)
        config_frame.pack(fill=tk.X)
        row1 = ttk.Frame(config_frame)
        row1.pack(fill=tk.X, pady=2)
        ttk.Label(row1, text="Input Excel:", width=12, anchor='w').pack(side=tk.LEFT)
        ttk.Entry(row1, textvariable=self.rb_excel_path, width=40).pack(side=tk.LEFT, padx=3)
        ttk.Button(row1, text="Browse", command=self._browse_rb_excel).pack(side=tk.LEFT)
        row2 = ttk.Frame(config_frame)
        row2.pack(fill=tk.X, pady=2)
        ttk.Label(row2, text="Your Login:", width=12, anchor='w').pack(side=tk.LEFT)
        ttk.Entry(row2, textvariable=self.rb_login, width=20).pack(side=tk.LEFT, padx=3)
        tk.Label(row2, text="(e.g. aljianto)", fg='#7f8c8d', bg='#f0f0f0',
                 font=('Segoe UI', 8)).pack(side=tk.LEFT)
        row3 = ttk.Frame(config_frame)
        row3.pack(fill=tk.X, pady=2)
        ttk.Label(row3, text="Process:", width=12, anchor='w').pack(side=tk.LEFT)
        tk.Radiobutton(row3, text="IAA", variable=self.process_type_tab3, value='IAA',
                       font=('Segoe UI', 9, 'bold'), fg='#2E86AB', bg='#f0f0f0',
                       activebackground='#f0f0f0').pack(side=tk.LEFT, padx=5)
        tk.Radiobutton(row3, text="AMA", variable=self.process_type_tab3, value='AMA',
                       font=('Segoe UI', 9, 'bold'), fg='#8e44ad', bg='#f0f0f0',
                       activebackground='#f0f0f0').pack(side=tk.LEFT, padx=5)
        tk.Label(config_frame,
                 text="Columns: audit_id | siteid | caseid | remindertype | sentdate",
                 font=('Consolas', 8), fg='#7f8c8d', bg='#f0f0f0').pack(anchor='w', pady=(3, 0))
        chrome_frame = ttk.LabelFrame(left_frame, text="Chrome Connection", padding=6)
        chrome_frame.pack(fill=tk.X, pady=(5, 0))
        chrome_btn_row = ttk.Frame(chrome_frame)
        chrome_btn_row.pack(fill=tk.X, pady=2)
        self.rb_launch_btn = tk.Button(
            chrome_btn_row, text="Launch Chrome for Rosebread",
            font=('Segoe UI', 9, 'bold'), bg='#3498db', fg='white',
            padx=10, pady=4, cursor='hand2', command=self._launch_chrome_for_rosebread)
        self.rb_launch_btn.pack(side=tk.LEFT, padx=(0, 5))
        self.rb_test_btn = tk.Button(
            chrome_btn_row, text="Test Connection",
            font=('Segoe UI', 9), bg='#1abc9c', fg='white',
            padx=10, pady=4, cursor='hand2', command=self._test_rb_connection)
        self.rb_test_btn.pack(side=tk.LEFT)
        status_row = ttk.Frame(chrome_frame)
        status_row.pack(fill=tk.X, pady=(3, 0))
        tk.Label(status_row, text="Status:", font=('Segoe UI', 8, 'bold'),
                 bg='#f0f0f0').pack(side=tk.LEFT)
        self.rb_connect_status_var = tk.StringVar(value="Not connected")
        self.rb_connect_status_label = tk.Label(
            status_row, textvariable=self.rb_connect_status_var,
            font=('Segoe UI', 9, 'bold'), fg='#e74c3c', bg='#f0f0f0')
        self.rb_connect_status_label.pack(side=tk.LEFT, padx=5)
        tk.Label(chrome_frame,
                 text="Your main Chrome stays open. A separate debug Chrome is used.",
                 font=('Segoe UI', 8), fg='#7f8c8d', bg='#f0f0f0').pack(anchor='w', pady=(3, 0))
        right_frame = ttk.LabelFrame(top_frame, text="Run", padding=6)
        right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=(5, 0))
        self.rb_start_btn = tk.Button(
            right_frame, text="START\nROSEBREAD",
            font=('Segoe UI', 11, 'bold'), bg='#8e44ad', fg='white',
            padx=15, pady=12, cursor='hand2', command=self._start_rosebread)
        self.rb_start_btn.pack(fill=tk.X, pady=(0, 5))
        self.rb_stop_btn = tk.Button(
            right_frame, text="STOP",
            font=('Segoe UI', 10, 'bold'), bg='#e74c3c', fg='white',
            padx=15, pady=8, cursor='hand2', command=self._stop_rosebread, state=tk.DISABLED)
        self.rb_stop_btn.pack(fill=tk.X)
        tk.Label(right_frame,
                 text="1. Launch Chrome\n2. Login\n3. Test Connection\n4. START",
                 font=('Segoe UI', 8), fg='#27ae60', bg='#f0f0f0',
                 justify=tk.CENTER).pack(pady=(8, 0))
        progress_frame = ttk.Frame(main)
        progress_frame.pack(fill=tk.X, pady=(5, 5))
        self.tab3_progress_var = tk.DoubleVar()
        ttk.Progressbar(progress_frame, variable=self.tab3_progress_var,
                        maximum=100).pack(fill=tk.X, pady=2)
        self.tab3_status_var = tk.StringVar(value="Ready - Launch Chrome first")
        ttk.Label(progress_frame, textvariable=self.tab3_status_var,
                  font=('Segoe UI', 9)).pack()
        log_frame = ttk.LabelFrame(main, text="Log", padding=5)
        log_frame.pack(fill=tk.BOTH, expand=True)
        self.tab3_log = scrolledtext.ScrolledText(log_frame, height=10, font=('Consolas', 9))
        self.tab3_log.pack(fill=tk.BOTH, expand=True)
        for tag, color in [('INFO', 'black'), ('SUCCESS', '#27ae60'),
                           ('ERROR', '#e74c3c'), ('WARNING', '#f39c12')]:
            self.tab3_log.tag_configure(tag, foreground=color)
        self.tab3_log.tag_configure('HEADER', foreground='#8e44ad', font=('Consolas', 9, 'bold'))
        ttk.Button(log_frame, text="Clear Log",
                   command=lambda: self.tab3_log.delete(1.0, tk.END)).pack(pady=3)

    # ==================== TAB 1 ACTIONS ====================
    def _browse_etlm(self):
        path = filedialog.askopenfilename(
            title="Select ETLM File", filetypes=[("Excel", "*.xlsx *.xls")])
        if path:
            self.etlm_path.set(path)
            self._log_tab1(f"Selected ETLM: {path}", 'INFO')

    def _open_output_folder(self):
        os.makedirs('output', exist_ok=True)
        os.startfile('output')

    def _log_tab1(self, message, level='INFO'):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.tab1_log_queue.put((f"[{timestamp}] {message}", level))

    def _start_precheck(self):
        if not self.etlm_path.get():
            messagebox.showerror("Error", "Please select an ETLM file.")
            return
        if not os.path.exists(self.etlm_path.get()):
            messagebox.showerror("Error", "ETLM file not found.")
            return
        reminder_type = self.precheck_reminder.get()
        process_type = self.process_type_tab1.get()
        confirm = messagebox.askyesno(
            "Confirm",
            f"Generate Pre-Check file?\n\nETLM: {os.path.basename(self.etlm_path.get())}\n"
            f"Process: {process_type}\nReminder Type: {reminder_type}\n\n"
            f"All rows will be processed as {process_type} Reminder {reminder_type}.")
        if not confirm:
            return
        self.generate_btn.config(state=tk.DISABLED)
        self.tab1_status_var.set("Generating...")
        threading.Thread(
            target=self._run_precheck, args=(reminder_type, process_type), daemon=True).start()

    def _run_precheck(self, reminder_type, process_type='IAA'):
        try:
            output_path = generate_precheck_file(
                filepath=self.etlm_path.get(),
                reminder_type=reminder_type,
                process_type=process_type,
                log_callback=self._log_tab1,
                progress_callback=lambda v: self.tab1_progress_var.set(v))
            if output_path:
                self.tab1_status_var.set("Pre-check file generated!")
                self.root.after(0, lambda: messagebox.showinfo(
                    "Success", f"Pre-check file generated!\n\n{output_path}"))
                self.excel_path.set(output_path)
                self.selected_followup.set(reminder_type)
                self.process_type_tab2.set(process_type)
                self.queue_email.set(PROCESS_CONFIGS[process_type]['default_queue'])
                self.root.after(0, self._build_tab2_reminder_options)
            else:
                self.tab1_status_var.set("Pre-check failed. See log.")
                self.root.after(0, lambda: messagebox.showerror("Failed", "Pre-check failed."))
        except Exception as e:
            err_msg = str(e)
            self._log_tab1(f"ERROR: {err_msg}", 'ERROR')
            self.tab1_status_var.set("Error!")
            self.root.after(0, lambda m=err_msg: messagebox.showerror("Error", m))
        finally:
            self.root.after(0, lambda: self.generate_btn.config(state=tk.NORMAL))

    # ==================== TAB 2 ACTIONS ====================
    def _browse_excel(self):
        path = filedialog.askopenfilename(
            title="Select Precheck Excel", filetypes=[("Excel", "*.xlsx *.xls")])
        if path:
            self.excel_path.set(path)
            self._log_tab2(f"Selected: {path}", 'INFO')

    def _browse_attachments(self):
        path = filedialog.askdirectory(title="Select Attachments Folder")
        if path:
            self.attachments_path.set(path)

    def _open_excel(self):
        path = self.excel_path.get()
        if path and os.path.exists(path):
            os.startfile(path)

    def _log_tab2(self, message, level='INFO'):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.tab2_log_queue.put((f"[{timestamp}] {message}", level))

    def _check_excel_accessible(self):
        try:
            with open(self.excel_path.get(), 'a'):
                pass
            return True
        except PermissionError:
            return False
        except:
            return True

    def _confirm_login(self):
        if self.driver is None:
            messagebox.showerror("Error", "Browser is not open. Click START first.")
            return
        try:
            current_url = self.driver.current_url
            if 'paragon' not in current_url.lower():
                messagebox.showwarning(
                    "Not on Paragon",
                    f"Browser does not appear to be on Paragon.\n\nCurrent URL: {current_url}\n\n"
                    f"Please navigate to Paragon and log in first.")
                return
        except Exception:
            messagebox.showerror("Browser Error",
                                 "Cannot communicate with Chrome. Was it closed?")
            return
        confirm = messagebox.askyesno(
            "Confirm Login",
            "Please verify:\n\n1. You are logged in to Paragon\n"
            "2. You can see the Lobby/Dashboard page\n"
            "3. No login popups are pending\n\nAre you fully logged in?")
        if confirm:
            self.login_confirmed = True
            self.login_status_var.set("Logged in - Ready to process")
            self.login_status_label.config(fg='#27ae60')
            self.login_confirm_btn.config(state=tk.DISABLED, bg='#95a5a6')
            self._log_tab2("Login confirmed by associate.", 'SUCCESS')
        else:
            self._log_tab2("Login not confirmed. Please log in and try again.", 'WARNING')

    def _validate_tab2(self):
        if not self.excel_path.get():
            messagebox.showerror("Error", "Select a Precheck Excel file.")
            return False
        if not os.path.exists(self.excel_path.get()):
            messagebox.showerror("Error", "Excel file not found.")
            return False
        if not self._check_excel_accessible():
            messagebox.showerror("Excel Locked", "Close the Excel file first!")
            return False
        followup_num = self.selected_followup.get()
        process_type = self.process_type_tab2.get()
        valid_reminders = PROCESS_CONFIGS[process_type]['reminder_options']
        if followup_num not in valid_reminders:
            messagebox.showerror(
                "Invalid Reminder",
                f"{process_type} only supports Reminder(s): {valid_reminders}\n\n"
                f"You selected Reminder {followup_num}.")
            return False
        try:
            df = read_excel_data(self.excel_path.get())
        except Exception as e:
            messagebox.showerror("Error", f"Cannot read Excel file:\n{e}")
            return False
        if 'ReminderType' in df.columns:
            excel_reminder_types = df['ReminderType'].dropna().unique()
            if len(excel_reminder_types) > 0:
                excel_types = set(int(x) for x in excel_reminder_types
                                  if str(x).strip().isdigit())
                if excel_types and followup_num not in excel_types:
                    types_str = ', '.join(str(t) for t in sorted(excel_types))
                    messagebox.showerror(
                        "Reminder Mismatch",
                        f"You selected Reminder {followup_num} but the Excel file contains "
                        f"Reminder type(s): {types_str}.\n\nPlease select the correct Reminder type.")
                    return False
        expected_queue = PROCESS_CONFIGS[process_type]['default_queue']
        actual_queue = self.queue_email.get().strip()
        if actual_queue.lower() != expected_queue.lower():
            proceed = messagebox.askyesno(
                "Queue Mismatch",
                f"Process type is {process_type} but queue is:\n  {actual_queue}\n\n"
                f"Expected queue for {process_type}:\n  {expected_queue}\n\nContinue anyway?")
            if not proceed:
                return False
        if followup_num in (1, 2):
            attach_folder = self.attachments_path.get().strip()
            if not attach_folder:
                messagebox.showerror(
                    "Attachments Required",
                    f"Reminder {followup_num} requires attachments.\n\n"
                    f"Please select the Attachments Folder.")
                return False
            if not os.path.isdir(attach_folder):
                messagebox.showerror("Folder Not Found",
                                     f"Attachments folder does not exist:\n{attach_folder}")
                return False
            pending = df[df.get('Status', pd.Series([''] * len(df))) != 'Sent']
            missing_files = []
            for _, row in pending.iterrows():
                attach_str = str(row.get('Attachment', 'N/A')).strip()
                if attach_str.upper() in ('N/A', 'NA', ''):
                    continue
                for filename in [f.strip() for f in attach_str.split('|') if f.strip()]:
                    full_path = os.path.join(attach_folder, filename)
                    if not os.path.exists(full_path) and filename not in missing_files:
                        missing_files.append(filename)
            if missing_files:
                file_list = '\n'.join(f"  - {f}" for f in missing_files[:10])
                extra = (f"\n  ... and {len(missing_files) - 10} more"
                         if len(missing_files) > 10 else "")
                messagebox.showerror(
                    "Missing Attachment Files",
                    f"The following attachment files were not found in:\n{attach_folder}\n\n"
                    f"{file_list}{extra}\n\nPlease verify the folder contains all required files.")
                return False
        if followup_num >= 2:
            pending = df[df.get('Status', pd.Series([''] * len(df))) != 'Sent']
            missing_case = pending[
                pending['CaseID'].isna() |
                (pending['CaseID'].astype(str).str.strip().str.upper()
                 .isin(['', 'NA', 'N/A', 'NAN']))]
            if not missing_case.empty:
                rows = ', '.join(str(i + 2) for i in missing_case.index[:10])
                messagebox.showerror(
                    "CaseID Required",
                    f"Reminder {followup_num} requires CaseID for all rows.\n\n"
                    f"Missing CaseID in Excel rows: {rows}")
                return False
        if followup_num in (3, 4, 5):
            pending = df[df.get('Status', pd.Series([''] * len(df))) != 'Sent']
            missing_fields = []
            missing_to = pending[
                pending['To'].isna() |
                (pending['To'].astype(str).str.strip().str.upper().isin(['', 'NA', 'N/A']))]
            if not missing_to.empty:
                rows = ', '.join(str(i + 2) for i in missing_to.index[:10])
                missing_fields.append(f"To (rows: {rows})")
            missing_subj = pending[
                pending['Subject'].isna() |
                (pending['Subject'].astype(str).str.strip().str.upper().isin(['', 'NA', 'N/A']))]
            if not missing_subj.empty:
                rows = ', '.join(str(i + 2) for i in missing_subj.index[:10])
                missing_fields.append(f"Subject (rows: {rows})")
            if missing_fields:
                messagebox.showerror(
                    f"R{followup_num} Requires To/Subject",
                    f"Reminder {followup_num} clears existing To/CC/Subject and replaces from Excel.\n\n"
                    f"Missing required fields:\n" +
                    "\n".join(f"  - {f}" for f in missing_fields) +
                    f"\n\nPlease fill these columns and try again.")
                return False
        return True

    def _start_automation(self):
        if not self._validate_tab2():
            return
        followup_num = self.selected_followup.get()
        process_type = self.process_type_tab2.get()
        config = PROCESS_CONFIGS[process_type]['followup_config'][followup_num]
        extra_note = ""
        if followup_num in (1, 2):
            extra_note = f"\nAttachments Folder: {self.attachments_path.get()}\n"
        if followup_num in (3, 4, 5):
            extra_note += (f"\nR{followup_num} MODE: Will CLEAR existing To/CC/Subject\n"
                           f"and replace with values from Excel.\n")
        msg = (f"Process: {process_type}\nReminder: #{followup_num}\n"
               f"Mode: {'CREATE new cases' if config['mode'] == 'new_case' else 'REPLY to existing cases'}\n"
               f"Queue: {self.queue_email.get()}\nReason: {config['reason_code']}\n{extra_note}\n"
               f"IMPORTANT:\n  - Chrome will open automatically\n"
               f"  - Log in to Paragon in the browser\n"
               f"  - Click 'I Have Logged In' button in the app\n"
               f"  - DO NOT close Chrome during processing!\n\nStart?")
        if not messagebox.askyesno("Confirm", msg):
            return
        self.start_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        self.is_running = True
        self.login_confirmed = False
        self.driver = None
        self.login_status_var.set("Starting Chrome...")
        self.login_status_label.config(fg='#e67e22')
        self.login_confirm_btn.config(state=tk.DISABLED, bg='#95a5a6')
        threading.Thread(
            target=self._run_automation, args=(followup_num, process_type), daemon=True).start()

    def _run_automation(self, followup_num, process_type='IAA'):
        try:
            config = PROCESS_CONFIGS[process_type]['followup_config'][followup_num]
            self._log_tab2("=" * 50, 'HEADER')
            self._log_tab2(f"REMINDER #{followup_num} ({process_type})", 'HEADER')
            self._log_tab2(f"  Code: {config['reason_code']}", 'HEADER')
            self._log_tab2(f"  Queue: {self.queue_email.get()}", 'HEADER')
            self._log_tab2("=" * 50, 'HEADER')
            send_paragon_emails(
                excel_file=self.excel_path.get(),
                attachments_folder=self.attachments_path.get() or None,
                queue_email=self.queue_email.get(),
                followup_num=followup_num,
                process_type=process_type,
                log_callback=self._log_tab2,
                progress_callback=lambda v: self.tab2_progress_var.set(v),
                status_callback=lambda s: self.tab2_status_var.set(s),
                check_running=lambda: self.is_running,
                gui_ref=self)
            self._log_tab2("=" * 50, 'HEADER')
            self._log_tab2("COMPLETE!", 'SUCCESS')
            self._log_tab2("=" * 50, 'HEADER')
            self.root.after(0, lambda: messagebox.showinfo("Done", "Automation finished!"))
        except Exception as e:
            err_msg = str(e)
            self._log_tab2(f"ERROR: {err_msg}", 'ERROR')
            self.root.after(0, lambda m=err_msg: messagebox.showerror("Error", m))
        finally:
            self.root.after(0, self._reset_tab2_ui)

    def _reset_tab2_ui(self):
        self.start_btn.config(state=tk.NORMAL)
        self.stop_btn.config(state=tk.DISABLED)
        self.is_running = False
        self.login_confirmed = False
        self.login_status_var.set("Not logged in")
        self.login_status_label.config(fg='#e74c3c')
        self.login_confirm_btn.config(state=tk.DISABLED, bg='#95a5a6')

    def _stop_automation(self):
        self.is_running = False
        self._log_tab2("Stopping...", 'WARNING')

    # ==================== TAB 3 ACTIONS ====================
    def _browse_rb_excel(self):
        path = filedialog.askopenfilename(
            title="Select Rosebread Input Excel", filetypes=[("Excel", "*.xlsx *.xls")])
        if path:
            self.rb_excel_path.set(path)
            self._log_tab3(f"Selected: {path}", 'INFO')

    def _log_tab3(self, message, level='INFO'):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.tab3_log_queue.put((f"[{timestamp}] {message}", level))

    def _launch_chrome_for_rosebread(self):
        confirm = messagebox.askyesno(
            "Launch Chrome for Rosebread",
            "This will:\n\n1. CLOSE all existing Chrome windows\n"
            "2. Relaunch Chrome with debug port + extensions\n"
            "3. Open Rosebread automatically\n\nAny unsaved Chrome work will be lost!\n\n"
            "After Chrome opens:\n  - Refresh AEA extension (right-click > Refresh)\n"
            "  - Login to Rosebread (Midway/AEA)\n  - Click 'Test Connection'\n"
            "  - Click START ROSEBREAD\n\nContinue?")
        if not confirm:
            return
        self.rb_launch_btn.config(state=tk.DISABLED, text="Working...")
        self.rb_connect_status_var.set("Launching...")
        self.rb_connect_status_label.config(fg='#e67e22')

        def do_launch():
            import subprocess
            self._log_tab3("=" * 50, 'HEADER')
            self._log_tab3(" LAUNCHING CHROME WITH DEBUG PORT", 'HEADER')
            self._log_tab3("=" * 50, 'HEADER')
            try:
                chrome_path = None
                for p in [
                    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
                    os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe")
                ]:
                    if os.path.exists(p):
                        chrome_path = p
                        break
                if not chrome_path:
                    self._log_tab3("  chrome.exe not found!", 'ERROR')
                    self.root.after(0, lambda: [
                        self.rb_connect_status_var.set("Chrome not found"),
                        self.rb_connect_status_label.config(fg='#e74c3c')])
                    return
                self._log_tab3(f"  Chrome: {chrome_path}", 'INFO')
                bat_path = os.path.join(
                    os.path.dirname(os.path.abspath(__file__)), "_launch_rosebread.bat")
                bat_content = (
                    '@echo off\necho Closing any existing Chrome...\n'
                    'taskkill /F /IM chrome.exe >nul 2>&1\ntaskkill /F /IM chrome.exe >nul 2>&1\n'
                    'taskkill /F /IM GoogleCrashHandler.exe >nul 2>&1\n'
                    'taskkill /F /IM GoogleCrashHandler64.exe >nul 2>&1\n'
                    'taskkill /F /IM GoogleUpdate.exe >nul 2>&1\n'
                    'echo Waiting for Chrome to fully exit...\ntimeout /t 5 /nobreak >nul\n'
                    'echo Launching Chrome with debug port 9222...\n'
                    f'start "" "{chrome_path}" --remote-debugging-port=9222 '
                    '--user-data-dir="C:\\temp_debug_chrome" --no-first-run '
                    '--disable-first-run-ui --no-default-browser-check '
                    ROSEBREAD_BASE_URL + '\n'
                    'echo Chrome launched! This window will close...\ntimeout /t 3 /nobreak >nul\n')
                with open(bat_path, 'w') as f:
                    f.write(bat_content)
                self._log_tab3("  Closing existing Chrome...", 'WARNING')
                self._log_tab3("  Running batch file...", 'INFO')
                process = subprocess.Popen(
                    ["cmd", "/c", bat_path], creationflags=subprocess.CREATE_NEW_CONSOLE)
                process.wait(timeout=30)
                self._log_tab3("  Batch file completed!", 'SUCCESS')
                try:
                    os.remove(bat_path)
                except:
                    pass
                self._log_tab3("  Waiting for debug port 9222...", 'INFO')
                port_active = False
                data = ""
                for attempt in range(20):
                    time.sleep(2)
                    try:
                        import urllib.request
                        response = urllib.request.urlopen(
                            "http://localhost:9222/json", timeout=3)
                        data = response.read().decode()
                        if data and len(data) > 10:
                            port_active = True
                            self._log_tab3(
                                f"  Port 9222 ACTIVE! (attempt {attempt + 1})", 'SUCCESS')
                            break
                    except:
                        if attempt % 5 == 4:
                            self._log_tab3(f"  Waiting... ({attempt + 1}/20)", 'INFO')
                if port_active:
                    try:
                        import json
                        tabs = json.loads(data)
                        for tab in tabs[:5]:
                            url = tab.get('url', '?')
                            if not url.startswith('chrome'):
                                self._log_tab3(f"  Tab: {url[:60]}", 'INFO')
                    except:
                        pass
                    self._log_tab3("", 'INFO')
                    self._log_tab3("  CHROME IS READY!", 'SUCCESS')
                    self._log_tab3("  1. Refresh AEA extension", 'WARNING')
                    self._log_tab3("  2. Login to Rosebread", 'INFO')
                    self._log_tab3("  3. Click 'Test Connection'", 'INFO')
                    self._log_tab3("  4. Click START ROSEBREAD", 'INFO')
                    self.root.after(0, lambda: [
                        self.rb_connect_status_var.set("Chrome ready - Refresh AEA & Login!"),
                        self.rb_connect_status_label.config(fg='#27ae60')])
                else:
                    self._log_tab3("  Debug port not active.", 'ERROR')
                    self.root.after(0, lambda: [
                        self.rb_connect_status_var.set("Port not active"),
                        self.rb_connect_status_label.config(fg='#e74c3c')])
            except subprocess.TimeoutExpired:
                self._log_tab3("  Batch file timed out!", 'ERROR')
                self.root.after(0, lambda: [
                    self.rb_connect_status_var.set("Timed out"),
                    self.rb_connect_status_label.config(fg='#e74c3c')])
            except Exception as e:
                err_msg = str(e)
                self._log_tab3(f"  Error: {err_msg}", 'ERROR')
                self.root.after(0, lambda: [
                    self.rb_connect_status_var.set("Error - See log"),
                    self.rb_connect_status_label.config(fg='#e74c3c')])
            finally:
                self.root.after(0, lambda: self.rb_launch_btn.config(
                    state=tk.NORMAL, text="Launch Chrome for Rosebread"))

        self.tab3_thread = threading.Thread(target=do_launch, daemon=True)
        self.tab3_thread.start()

    def _test_rb_connection(self):
        self.rb_connect_status_var.set("Checking...")
        self.rb_connect_status_label.config(fg='#e67e22')
        self._log_tab3("Testing connection on port 9222...", 'INFO')

        def do_test():
            try:
                import urllib.request, json
                response = urllib.request.urlopen("http://localhost:9222/json", timeout=5)
                data = response.read().decode()
                if data and len(data) > 10:
                    tabs = json.loads(data)
                    has_rosebread = any('rosebread' in t.get('url', '').lower() for t in tabs)
                    real_tabs = [t for t in tabs if not t.get('url', '').startswith('chrome')]
                    self._log_tab3(f"  Connected! {len(real_tabs)} page tab(s).", 'SUCCESS')
                    for tab in tabs[:5]:
                        url = tab.get('url', '?')
                        if url.startswith('chrome'):
                            continue
                        marker = " << ROSEBREAD" if 'rosebread' in url.lower() else ""
                        self._log_tab3(f"  Tab: {url[:60]}{marker}", 'INFO')
                    if has_rosebread:
                        self._log_tab3("  READY! Click START ROSEBREAD.", 'SUCCESS')
                        self.root.after(0, lambda: [
                            self.rb_connect_status_var.set("Connected - Rosebread ready!"),
                            self.rb_connect_status_label.config(fg='#27ae60')])
                    else:
                        self._log_tab3("  Connected but Rosebread not open yet.", 'WARNING')
                        self.root.after(0, lambda: [
                            self.rb_connect_status_var.set("Connected - Open Rosebread in Chrome"),
                            self.rb_connect_status_label.config(fg='#e67e22')])
                else:
                    raise Exception("Empty response")
            except Exception as e:
                err_msg = str(e)
                self._log_tab3(f"  Not connected: {err_msg}", 'ERROR')
                self._log_tab3("  Click 'Launch Chrome for Rosebread' first.", 'INFO')
                self.root.after(0, lambda: [
                    self.rb_connect_status_var.set("NOT connected"),
                    self.rb_connect_status_label.config(fg='#e74c3c')])

        self.tab3_thread = threading.Thread(target=do_test, daemon=True)
        self.tab3_thread.start()

    def _validate_tab3(self):
        if not self.rb_excel_path.get():
            messagebox.showerror("Error", "Please select an Input Excel file.")
            return False
        if not os.path.exists(self.rb_excel_path.get()):
            messagebox.showerror("Error", "Excel file not found.")
            return False
        if not self.rb_login.get().strip():
            messagebox.showerror("Error", "Please enter your Amazon login alias.")
            return False
        try:
            df = pd.read_excel(self.rb_excel_path.get())
            df.columns = df.columns.str.strip().str.lower()
            required = ['audit_id', 'siteid', 'caseid', 'remindertype', 'sentdate']
            missing = [c for c in required if c not in df.columns]
            if missing:
                messagebox.showerror(
                    "Missing Columns",
                    f"Missing: {', '.join(missing)}\n\nAvailable: {', '.join(df.columns)}")
                return False
        except Exception as e:
            messagebox.showerror("Error", f"Cannot read Excel:\n{e}")
            return False
        return True

    def _start_rosebread(self):
        if self.tab3_running:
            return
        if not self._validate_tab3():
            return
        process_type = self.process_type_tab3.get()
        confirm = messagebox.askyesno(
            "Confirm Rosebread",
            f"Start Rosebread Scheduling Comments?\n\n"
            f"Excel: {os.path.basename(self.rb_excel_path.get())}\n"
            f"Login: {self.rb_login.get()}\nProcess: {process_type}\n"
            f"Environment: PROD\nMode: AUTO SAVE\n\nStart processing?")
        if not confirm:
            return
        self.rb_start_btn.config(state=tk.DISABLED)
        self.rb_stop_btn.config(state=tk.NORMAL)
        self.tab3_running = True
        self.tab3_thread = threading.Thread(target=self._run_rosebread, daemon=True)
        self.tab3_thread.start()

    def _run_rosebread(self):
        try:
            process_type = self.process_type_tab3.get()
            run_rosebread_scheduling(
                excel_file=self.rb_excel_path.get(),
                login=self.rb_login.get().strip(),
                process_type=process_type,
                log=self._log_tab3,
                set_progress=lambda v: self.tab3_progress_var.set(v),
                set_status=lambda s: self.tab3_status_var.set(s),
                is_running=lambda: self.tab3_running)
            self.root.after(0, lambda: messagebox.showinfo("Done", "Rosebread scheduling complete!"))
        except Exception as e:
            err_msg = str(e)
            self._log_tab3(f"ERROR: {err_msg}", 'ERROR')
            self.root.after(0, lambda m=err_msg: messagebox.showerror("Error", m))
        finally:
            self.root.after(0, self._reset_tab3_ui)

    def _stop_rosebread(self):
        self.tab3_running = False
        self._log_tab3("Stopping...", 'WARNING')

    def _reset_tab3_ui(self):
        self.rb_start_btn.config(state=tk.NORMAL)
        self.rb_stop_btn.config(state=tk.DISABLED)
        self.tab3_running = False

    def _check_log_queues(self):
        while not self.tab1_log_queue.empty():
            msg, level = self.tab1_log_queue.get()
            self.tab1_log.insert(tk.END, msg + "\n", level)
            self.tab1_log.see(tk.END)
        while not self.tab2_log_queue.empty():
            msg, level = self.tab2_log_queue.get()
            self.tab2_log.insert(tk.END, msg + "\n", level)
            self.tab2_log.see(tk.END)
        while not self.tab3_log_queue.empty():
            msg, level = self.tab3_log_queue.get()
            self.tab3_log.insert(tk.END, msg + "\n", level)
            self.tab3_log.see(tk.END)
        # Force tkinter to process all pending UI events every cycle
        self.root.update_idletasks()
        self.root.after(100, self._check_log_queues)

# ============================================================
# ENTRY POINT
# ============================================================
if __name__ == "__main__":
    root = tk.Tk()
    app = ReminderToolGUI(root)
    root.mainloop()
