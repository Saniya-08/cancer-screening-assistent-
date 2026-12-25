# AI Cancer Screening Assistant

A local Streamlit application for hospital patient-data triage. It processes PDF
patient records, identifies cancer-risk indicators, ranks patients by treatment
need, and exports priority reports as Excel or PDF.

## Features

- Upload one or more patient-data PDFs
- Save uploaded PDFs inside `data/uploads` for local project access
- Extract patient records from PDF tables or labeled text
- Rank patients as Critical, High, Medium, or Low
- Display serial-wise priority and detailed clinical reasons
- Filter results by priority
- Download the complete report in Excel or PDF
- Use the bundled cancer knowledge workbook for screening and specialist suggestions

## PDF format

Use clear labels in the PDF, for example:

```text
Patient ID: P001
Name: Example Patient
Age: 68
Gender: Female
Symptoms: Persistent cough; unexplained weight loss
Risk Factors: Smoking
Test Result: Suspicious lesion
```

PDF tables are also supported when the header row contains recognized fields.

## Run

```powershell
pip install -r requirements.txt
python -m streamlit run app.py
```

## Important

This project provides clinical decision support only. It does not diagnose cancer
and must not replace assessment by qualified medical professionals. For real
hospital deployment, add authentication, role-based access, encryption,
audit logging, retention controls, and applicable data protection requirements.
The `data/uploads` folder is ignored by Git because patient PDFs can contain
personal and medical information.
