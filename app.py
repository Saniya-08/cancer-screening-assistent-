from __future__ import annotations

import io
import re
from datetime import datetime
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

import pandas as pd
import pdfplumber
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import LongTable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


st.set_page_config(
    page_title="AI Cancer Screening Assistant",
    page_icon="🩺",
    layout="wide",
)

BASE_DIR = Path(__file__).resolve().parent
KNOWLEDGE_BASE_PATH = BASE_DIR / "data" / "cancer_knowledge_base.xlsx"
UPLOAD_DIR = BASE_DIR / "data" / "uploads"

COLUMN_ALIASES = {
    "patient_id": ["patient id", "patientid", "mrn", "record id", "case id", "id"],
    "name": ["name", "patient name", "fullname", "full name"],
    "age": ["age", "years"],
    "gender": ["gender", "sex"],
    "cancer_type": ["cancer type", "suspected cancer", "diagnosis", "condition"],
    "symptoms": ["symptoms", "signs", "presenting complaints", "complaints"],
    "risk_factors": ["risk factors", "risk factor", "history", "medical history"],
    "test_result": ["test result", "lab result", "report result", "result"],
    "screening": ["screening", "screening test", "recommended screening"],
    "notes": ["notes", "remarks", "comments", "details"],
    "date": ["date", "visit date", "report date"],
}

URGENT_PHRASES = [
    "blood in cough",
    "blood in stool",
    "rectal bleeding",
    "severe pain",
    "difficulty breathing",
    "shortness of breath",
    "unexplained weight loss",
    "jaundice",
    "yellowing",
    "new lump",
    "breathing difficulty",
    "neurological",
    "seizure",
    "black stool",
]

POSITIVE_TEST_TERMS = [
    "positive",
    "malignant",
    "cancer",
    "confirmed",
    "high risk",
    "suspicious",
]


def normalize_key(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(value).lower()).strip()


def canonical_column(value: Any) -> str:
    normalized = normalize_key(value)
    for canonical, aliases in COLUMN_ALIASES.items():
        if normalized == canonical or normalized in aliases:
            return canonical
    return "notes"


def clean_value(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\n", " ").strip()
    return re.sub(r"\s+", " ", text)


@st.cache_data
def load_knowledge_base() -> pd.DataFrame:
    if not KNOWLEDGE_BASE_PATH.exists():
        return pd.DataFrame(
            columns=["Cancer Type", "Symptoms", "Risk Factors", "Screening", "Specialist"]
        )
    return pd.read_excel(KNOWLEDGE_BASE_PATH)


def is_patient_table(rows: list[list[Any]]) -> bool:
    if not rows:
        return False
    header = [normalize_key(cell) for cell in rows[0]]
    recognized = 0
    for cell in header:
        if canonical_column(cell) != "notes":
            recognized += 1
    return recognized >= 2


def table_to_records(rows: list[list[Any]], source: str, page: int) -> list[dict[str, str]]:
    if not is_patient_table(rows):
        return []

    headers = [canonical_column(cell) for cell in rows[0]]
    records = []
    for row in rows[1:]:
        if not any(clean_value(cell) for cell in row):
            continue
        record = {
            "patient_id": "",
            "name": "",
            "age": "",
            "gender": "",
            "cancer_type": "",
            "symptoms": "",
            "risk_factors": "",
            "test_result": "",
            "screening": "",
            "notes": "",
            "date": "",
            "source": source,
            "page": str(page),
        }
        for index, value in enumerate(row):
            if index >= len(headers):
                break
            key = headers[index]
            record[key] = clean_value(value)
        records.append(record)
    return records


def parse_key_value_text(text: str, source: str, page: int) -> dict[str, str]:
    record = {
        "patient_id": "",
        "name": "",
        "age": "",
        "gender": "",
        "cancer_type": "",
        "symptoms": "",
        "risk_factors": "",
        "test_result": "",
        "screening": "",
        "notes": "",
        "date": "",
        "source": source,
        "page": str(page),
    }
    unmatched = []
    key_pattern = re.compile(
        r"^\s*(Patient\s*ID|MRN|Record\s*ID|Case\s*ID|Name|Patient\s*Name|"
        r"Age|Gender|Sex|Cancer\s*Type|Suspected\s*Cancer|Diagnosis|Condition|"
        r"Symptoms?|Signs|Presenting\s*Complaints|Complaints|Risk\s*Factors?|"
        r"History|Medical\s*History|Test\s*Result|Lab\s*Result|Report\s*Result|"
        r"Result|Screening|Screening\s*Test|Notes?|Remarks?|Comments?|Details?|"
        r"Date|Visit\s*Date|Report\s*Date)\s*[:=-]\s*(.*)$",
        flags=re.IGNORECASE,
    )
    for line in text.splitlines():
        match = key_pattern.match(line)
        if not match:
            if line.strip():
                unmatched.append(line.strip())
            continue
        key = canonical_column(match.group(1))
        value = clean_value(match.group(2))
        if record[key]:
            record[key] += "; " + value
        else:
            record[key] = value
    record["notes"] = "; ".join(filter(None, [record["notes"], *unmatched]))
    return record


def split_text_records(text: str) -> list[str]:
    marker_patterns = [
        re.compile(
            r"(?im)(?=^(?:Patient\s*ID|Case\s*ID|Record\s*ID|MRN)\s*[:#=-]?\s*)"
        ),
        re.compile(r"(?im)(?=^Name\s*[:#=-]?\s*)"),
    ]
    matches = []
    for marker in marker_patterns:
        current_matches = list(marker.finditer(text))
        if len(current_matches) > 1:
            matches = current_matches
            break
    if not matches:
        return [text]

    parts = []
    for index, match in enumerate(matches):
        end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
        part = text[match.start():end].strip()
        if part:
            parts.append(part)
    return parts


def extract_pdf_records(uploaded_file: Any) -> list[dict[str, str]]:
    records = []
    source = clean_value(uploaded_file.name)
    with pdfplumber.open(io.BytesIO(uploaded_file.getvalue())) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            page_records = []
            tables = page.extract_tables() or []
            for table in tables:
                page_records.extend(table_to_records(table, source, page_number))

            if page_records:
                records.extend(page_records)
                continue

            text = page.extract_text() or ""
            for part in split_text_records(text):
                record = parse_key_value_text(part, source, page_number)
                if any(record[key] for key in record if key not in {"source", "page"}):
                    records.append(record)
    return records


def phrase_matches(text: str, phrase: str) -> bool:
    haystack = normalize_key(text)
    needle = normalize_key(phrase)
    if not needle:
        return False
    if needle in haystack:
        return True
    words = [word for word in needle.split() if len(word) >= 4]
    return bool(words) and any(word in haystack.split() for word in words)


def text_contains(text: str, terms: list[str]) -> list[str]:
    return [term for term in terms if phrase_matches(text, term)]


def knowledge_matches(
    patient_text: str,
    knowledge: pd.DataFrame,
) -> tuple[list[str], list[str], list[str], str, str]:
    cancer_matches = []
    symptom_matches = []
    risk_matches = []
    recommended_screening = ""
    specialist = ""

    for _, row in knowledge.iterrows():
        cancer_type = clean_value(row.get("Cancer Type"))
        symptoms = clean_value(row.get("Symptoms"))
        risks = clean_value(row.get("Risk Factors"))
        if not cancer_type:
            continue

        cancer_match = phrase_matches(patient_text, cancer_type)
        matched_symptoms = [
            item.strip()
            for item in symptoms.split(";")
            if item.strip() and phrase_matches(patient_text, item)
        ]
        matched_risks = [
            item.strip()
            for item in risks.split(";")
            if item.strip() and phrase_matches(patient_text, item)
        ]
        match_score = (
            (5 if cancer_match else 0)
            + (1.2 * len(matched_symptoms))
            + (0.8 * len(matched_risks))
        )
        if match_score > 0:
            cancer_matches.append((match_score, cancer_type))
            symptom_matches.extend(matched_symptoms)
            risk_matches.extend(matched_risks)
            if not recommended_screening:
                recommended_screening = clean_value(row.get("Screening"))
                specialist = clean_value(row.get("Specialist"))

    cancer_matches.sort(reverse=True)
    return (
        [item[1] for item in cancer_matches],
        list(dict.fromkeys(symptom_matches)),
        list(dict.fromkeys(risk_matches)),
        recommended_screening,
        specialist,
    )


def save_uploaded_pdf(uploaded_file: Any) -> Path:
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    safe_name = re.sub(r"[^\w.-]+", "_", Path(uploaded_file.name).name)
    destination = UPLOAD_DIR / safe_name
    if destination.exists():
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        destination = UPLOAD_DIR / f"{destination.stem}_{timestamp}{destination.suffix}"
    destination.write_bytes(uploaded_file.getvalue())
    return destination


def analyze_records(records: list[dict[str, str]]) -> pd.DataFrame:
    knowledge = load_knowledge_base()
    analyzed = []

    for record in records:
        patient_text = " ".join(
            clean_value(record.get(key))
            for key in [
                "cancer_type",
                "symptoms",
                "risk_factors",
                "test_result",
                "notes",
            ]
        )
        matches, symptom_matches, risk_matches, screening, specialist = knowledge_matches(
            patient_text, knowledge
        )
        urgent_matches = text_contains(patient_text, URGENT_PHRASES)
        positive_matches = text_contains(
            clean_value(record.get("test_result")), POSITIVE_TEST_TERMS
        )

        score = 0.0
        reasons = []
        if matches:
            score += 5.0
            reasons.append("Cancer condition/match identified")
        if urgent_matches:
            score += min(8.0, len(urgent_matches) * 2.0)
            reasons.append("Urgent symptom: " + ", ".join(urgent_matches))
        if symptom_matches:
            score += min(4.0, len(symptom_matches) * 1.2)
            reasons.append("Matching symptoms: " + ", ".join(symptom_matches))
        if risk_matches:
            score += min(3.0, len(risk_matches) * 0.8)
            reasons.append("Risk factors: " + ", ".join(risk_matches))
        if positive_matches:
            score += 5.0
            reasons.append("Positive/suspicious test result")

        try:
            age = float(clean_value(record.get("age")))
            if age >= 65:
                score += 0.5
                reasons.append("Age 65 or older")
        except ValueError:
            pass

        if score >= 8.0 or (positive_matches and urgent_matches):
            priority = "Critical"
            treatment_need = "Immediate clinical review"
        elif score >= 5.0:
            priority = "High"
            treatment_need = "Urgent specialist review"
        elif score >= 2.0:
            priority = "Medium"
            treatment_need = "Prompt screening review"
        else:
            priority = "Low"
            treatment_need = "Routine follow-up"

        analyzed.append(
            {
                "Patient ID": clean_value(record.get("patient_id")) or "Not provided",
                "Patient Name": clean_value(record.get("name")) or "Not provided",
                "Age": clean_value(record.get("age")) or "Not provided",
                "Gender": clean_value(record.get("gender")) or "Not provided",
                "Symptoms": clean_value(record.get("symptoms")) or "Not provided",
                "Risk Factors": clean_value(record.get("risk_factors")) or "Not provided",
                "Test Result": clean_value(record.get("test_result")) or "Not provided",
                "Matched Cancer": ", ".join(matches[:3]) or "No strong match",
                "Recommended Screening": screening or "Clinical assessment",
                "Specialist": specialist or "General physician",
                "Priority": priority,
                "Treatment Need": treatment_need,
                "Priority Score": round(score, 1),
                "Reason": "; ".join(reasons) or "No strong cancer-risk indicators found",
                "Source": record.get("source", ""),
                "Page": record.get("page", ""),
            }
        )

    priority_order = {"Critical": 0, "High": 1, "Medium": 2, "Low": 3}
    result = pd.DataFrame(analyzed)
    result["_priority_order"] = result["Priority"].map(priority_order)
    result = result.sort_values(
        ["_priority_order", "Priority Score", "Patient ID"],
        ascending=[True, False, True],
    ).drop(columns=["_priority_order"])
    result.insert(0, "Serial", range(1, len(result) + 1))
    return result.reset_index(drop=True)


def create_excel_report(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    summary = (
        df.groupby("Priority", observed=True)
        .size()
        .reindex(["Critical", "High", "Medium", "Low"], fill_value=0)
        .rename("Patient Count")
        .reset_index()
    )
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Prioritized Patients", index=False)
        summary.to_excel(writer, sheet_name="Priority Summary", index=False)

        workbook = writer.book
        worksheet = workbook["Prioritized Patients"]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        for column in worksheet.columns:
            max_length = max(len(str(cell.value or "")) for cell in column)
            worksheet.column_dimensions[column[0].column_letter].width = min(max_length + 2, 45)
        for cell in worksheet[1]:
            cell.font = cell.font.copy(bold=True)

        summary_sheet = workbook["Priority Summary"]
        summary_sheet.freeze_panes = "A2"
        for cell in summary_sheet[1]:
            cell.font = cell.font.copy(bold=True)
        summary_sheet.column_dimensions["A"].width = 18
        summary_sheet.column_dimensions["B"].width = 18

    return output.getvalue()


def create_pdf_report(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    styles = getSampleStyleSheet()
    document = SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        rightMargin=12 * mm,
        leftMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=12 * mm,
    )
    story = [
        Paragraph("AI Cancer Screening Assistant - Patient Priority Report", styles["Title"]),
        Paragraph(
            f"Generated: {datetime.now().strftime('%d %b %Y, %H:%M')}",
            styles["Normal"],
        ),
        Spacer(1, 8),
        Paragraph(
            "This report supports clinical triage only and is not a medical diagnosis.",
            styles["Italic"],
        ),
        Spacer(1, 12),
    ]

    summary = df["Priority"].value_counts().to_dict()
    summary_data = [["Priority", "Patient Count"]]
    for priority in ["Critical", "High", "Medium", "Low"]:
        summary_data.append([priority, str(summary.get(priority, 0))])
    summary_table = Table(summary_data, colWidths=[45 * mm, 35 * mm])
    summary_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1f4e78")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("ALIGN", (1, 1), (1, -1), "CENTER"),
            ]
        )
    )
    story.extend([summary_table, Spacer(1, 12)])

    columns = [
        "Serial",
        "Patient ID",
        "Patient Name",
        "Age",
        "Priority",
        "Priority Score",
        "Matched Cancer",
        "Recommended Screening",
        "Treatment Need",
    ]
    table_data = [["Serial", "Patient ID", "Name", "Age", "Priority", "Score", "Cancer Match", "Screening", "Treatment Need"]]
    for _, row in df.iterrows():
        table_data.append(
            [
                Paragraph(escape(str(row[column])), styles["BodyText"])
                for column in columns
            ]
        )

    table = LongTable(
        table_data,
        repeatRows=1,
        colWidths=[12 * mm, 24 * mm, 34 * mm, 12 * mm, 21 * mm, 15 * mm, 46 * mm, 55 * mm, 52 * mm],
    )
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1f4e78")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#eef4f8")]),
            ]
        )
    )
    story.append(table)
    document.build(story)
    return output.getvalue()


def render_priority_badge(priority: str) -> str:
    return {
        "Critical": "🔴 Critical",
        "High": "🟠 High",
        "Medium": "🟡 Medium",
        "Low": "🟢 Low",
    }.get(priority, priority)


def main() -> None:
    st.title("AI Cancer Screening Assistant")
    st.caption("Local PDF processing for hospital patient triage and priority analysis")

    st.warning(
        "Clinical decision support only. This tool does not diagnose cancer or replace "
        "a qualified medical professional."
    )

    with st.sidebar:
        st.header("Upload Patient Data")
        uploaded_files = st.file_uploader(
            "Upload patient-data PDF(s)",
            type=["pdf"],
            accept_multiple_files=True,
            help="PDFs should contain patient ID, name, age, symptoms, risk factors, and test results.",
        )
        analyze_button = st.button("Analyze Patient Data", type="primary", use_container_width=True)

    if analyze_button:
        if not uploaded_files:
            st.error("Please upload at least one patient-data PDF.")
            return

        with st.spinner("Extracting and analyzing patient records..."):
            records = []
            errors = []
            saved_files = []
            for uploaded_file in uploaded_files:
                try:
                    saved_files.append(save_uploaded_pdf(uploaded_file))
                    records.extend(extract_pdf_records(uploaded_file))
                except Exception as exc:
                    errors.append(f"{uploaded_file.name}: {exc}")

            if errors:
                st.error("Some PDFs could not be processed:\n" + "\n".join(errors))
            if saved_files:
                st.success(
                    "Uploaded PDFs saved to project folder:\n"
                    + "\n".join(f"- {path.relative_to(BASE_DIR)}" for path in saved_files)
                )
            if not records:
                st.error(
                    "No patient records were found. Use clear labels such as "
                    "'Patient ID:', 'Name:', 'Age:', 'Symptoms:', and 'Risk Factors:'."
                )
                return

            st.session_state["analysis"] = analyze_records(records)

    if "analysis" not in st.session_state:
        st.info(
            "Upload patient-data PDFs from the sidebar. The app will extract records, "
            "rank treatment need, and create downloadable Excel/PDF reports."
        )
        return

    result = st.session_state["analysis"]
    st.subheader("Patient Priority Overview")

    metric_columns = st.columns(4)
    priority_counts = result["Priority"].value_counts()
    for column, priority in zip(metric_columns, ["Critical", "High", "Medium", "Low"]):
        column.metric(
            render_priority_badge(priority),
            int(priority_counts.get(priority, 0)),
        )

    st.divider()
    selected_priority = st.multiselect(
        "Filter by priority",
        ["Critical", "High", "Medium", "Low"],
        default=[],
    )
    filtered = result
    if selected_priority:
        filtered = result[result["Priority"].isin(selected_priority)]

    display_columns = [
        "Serial",
        "Patient ID",
        "Patient Name",
        "Age",
        "Priority",
        "Priority Score",
        "Matched Cancer",
        "Recommended Screening",
        "Treatment Need",
    ]
    st.dataframe(
        filtered[display_columns],
        hide_index=True,
        use_container_width=True,
        column_config={
            "Priority": st.column_config.TextColumn("Priority"),
            "Priority Score": st.column_config.ProgressColumn(
                "Priority Score",
                min_value=0,
                max_value=10,
                format="%.1f",
            ),
        },
    )

    with st.expander("View detailed patient reasons and source data"):
        detail_columns = [
            "Serial",
            "Patient ID",
            "Patient Name",
            "Symptoms",
            "Risk Factors",
            "Test Result",
            "Reason",
            "Source",
            "Page",
        ]
        st.dataframe(
            filtered[detail_columns],
            hide_index=True,
            use_container_width=True,
        )

    st.divider()
    st.subheader("Download Results")
    excel_data = create_excel_report(filtered)
    pdf_data = create_pdf_report(filtered)
    download_columns = st.columns(2)
    download_columns[0].download_button(
        "Download Excel",
        data=excel_data,
        file_name="patient_priority_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    download_columns[1].download_button(
        "Download PDF",
        data=pdf_data,
        file_name="patient_priority_report.pdf",
        mime="application/pdf",
        use_container_width=True,
    )


if __name__ == "__main__":
    main()
