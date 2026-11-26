# Data Integrity Auditing (ALCOA+)

A Streamlit application that guides auditors through a 4-step workflow to audit paper batch records against ALCOA+ principles.

# The Problem
Data Integrity is a requirement for regulatory bodies such as Ghana FDA and WHO. Having a QA officer review paper batch records is time-consuming and inconsistent; patterns are not noticed as easily during manual review.

# The Solution
This tool provides a structured framework:
1. Checklist: Develops a 27 item checklist using ALCOA+ (Attributable, Legible, Contemporaneous, etc.).
2. Template: Generates a template for excel/datframe.
3. Digitize: Enables the auditor to enter findings (Pass/Fail, Description of Anomaly).
4. Statistical Detection: automatically identifies suspicious patterns, like uniform timestamps, repeated anomaly descriptions, or failure clusters.


# Limitations

This tool aids a human auditor, without substituting for human judgement.

· It needs the paper records to be checked by the auditor manually with the checklist provided in the app.