# SAP EAM Business Function Test Report

Professional test report for SAP Plant Maintenance (EAM) business functions:

- `LOG_EAM_CI_14` + `LOG_EAM_CI_17` *(grouped — IA38/IA39 foundation + mass change & End-of-Use)*
- `LOG_EAM_CI_10`
- `LOG_EAM_CI_3`
- `LOG_EAM_CI_6`
- `LOG_EAM_CI_8`
- `LOG_EAM_CI_20`

## Deliverable

**[SAP_EAM_Business_Function_Test_Report_LOG_EAM_CI.docx](./SAP_EAM_Business_Function_Test_Report_LOG_EAM_CI.docx)**

Open in Microsoft Word / LibreOffice. For each test case:

1. Follow the numbered **Test Steps**
2. Replace each **📷 SCREENSHOT PLACEHOLDER** box with your SAP screenshot (Paste or Insert → Pictures)
3. Mark **Pass / Fail / Blocked / N/A**
4. Complete the summary and sign-off section at the end

## Regenerate

```bash
python3 generate_test_report.py
```

Requires `python-docx`.
