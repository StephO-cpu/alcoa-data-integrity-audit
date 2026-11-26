# PROJECT 2: Data Integrity Auditing
"""
**Purpose:** Audit paper records against ALCOA+ principles.

**Repository:** `data-integrity-audit-app`

**Structure:**
```
data-integrity-audit-app/
├── app.py
├── requirements.txt
└── README.md
```

---

## requirements.txt

```
streamlit
pandas
openpyxl
```

---

## app.py — Complete Code

```python
"""
"""
Data Integrity Auditing
A Streamlit app for auditing paper batch records against ALCOA+ principles.
Four-step workflow: checklist → template → digitized form → statistical detection.
"""

import streamlit as st
import pandas as pd
from collections import Counter
from datetime import datetime, date

# ---- PAGE CONFIG ----



# ---- ALCOA+ CHECKLIST ----
ALCOA_CHECKLIST = [
    # Attributable
    {'check_id': 'A1', 'principle': 'Attributable',
     'question': 'Is there a signature or initials for every entry?',
     'risk_if_failed': 'Cannot identify who performed the action'},
    {'check_id': 'A2', 'principle': 'Attributable',
     'question': 'Is the signature legible and identifiable?',
     'risk_if_failed': "Cannot verify the person's identity"},
    {'check_id': 'A3', 'principle': 'Attributable',
     'question': 'Is the full name and role of the signer recorded?',
     'risk_if_failed': 'Cannot confirm authority to perform the action'},

    # Legible
    {'check_id': 'L1', 'principle': 'Legible',
     'question': 'Is the handwriting readable without ambiguity?',
     'risk_if_failed': 'Values may be misinterpreted'},
    {'check_id': 'L2', 'principle': 'Legible',
     'question': 'Are corrections made with a single line, initial, and date?',
     'risk_if_failed': 'Corrections may hide original values'},
    {'check_id': 'L3', 'principle': 'Legible',
     'question': 'Is the ink permanent (not pencil or erasable pen)?',
     'risk_if_failed': 'Entries can be altered without trace'},

    # Contemporaneous
    {'check_id': 'C1', 'principle': 'Contemporaneous',
     'question': 'Is the date recorded next to every entry?',
     'risk_if_failed': 'Cannot verify when the action occurred'},
    {'check_id': 'C2', 'principle': 'Contemporaneous',
     'question': 'Is the time recorded for time-sensitive steps?',
     'risk_if_failed': 'Cannot verify process timing'},
    {'check_id': 'C3', 'principle': 'Contemporaneous',
     'question': 'Are entries in chronological order (no gaps or backdating)?',
     'risk_if_failed': 'Indicates possible backdating or fabrication'},

    # Original
    {'check_id': 'O1', 'principle': 'Original',
     'question': 'Is this the first capture of the data (not a copy)?',
     'risk_if_failed': 'Cannot verify the data is authentic'},
    {'check_id': 'O2', 'principle': 'Original',
     'question': 'Are all values written directly (not transcribed from another source)?',
     'risk_if_failed': 'Transcription errors may have occurred'},
    {'check_id': 'O3', 'principle': 'Original',
     'question': 'If a value was transcribed, is the source documented?',
     'risk_if_failed': 'Cannot trace the data back to its origin'},

    # Accurate
    {'check_id': 'AC1', 'principle': 'Accurate',
     'question': 'Are all values within specification?',
     'risk_if_failed': 'Product quality may be compromised'},
    {'check_id': 'AC2', 'principle': 'Accurate',
     'question': 'Are calculations correct and independently verified?',
     'risk_if_failed': 'Errors may propagate through the record'},
    {'check_id': 'AC3', 'principle': 'Accurate',
     'question': 'Are instrument readings consistent with calibration records?',
     'risk_if_failed': 'Measurements may be unreliable'},

    # Complete
    {'check_id': 'CO1', 'principle': 'Complete',
     'question': 'Are all required fields filled in?',
     'risk_if_failed': 'Missing data may hide problems'},
    {'check_id': 'CO2', 'principle': 'Complete',
     'question': 'Are all required signatures present?',
     'risk_if_failed': 'Cannot confirm approval or verification'},
    {'check_id': 'CO3', 'principle': 'Complete',
     'question': 'Are all pages present and numbered?',
     'risk_if_failed': 'Pages may have been removed'},

    # Consistent
    {'check_id': 'CS1', 'principle': 'Consistent',
     'question': 'Do values match across different sections of the record?',
     'risk_if_failed': 'Contradictory data indicates errors or tampering'},
    {'check_id': 'CS2', 'principle': 'Consistent',
     'question': 'Do batch numbers match throughout the record?',
     'risk_if_failed': 'Records may be from different batches'},
    {'check_id': 'CS3', 'principle': 'Consistent',
     'question': 'Are dates and times internally consistent?',
     'risk_if_failed': 'Timeline may be fabricated'},

    # Enduring
    {'check_id': 'E1', 'principle': 'Enduring',
     'question': 'Is the record in good physical condition?',
     'risk_if_failed': 'Data may be lost over time'},
    {'check_id': 'E2', 'principle': 'Enduring',
     'question': 'Is the ink or print still legible?',
     'risk_if_failed': 'Data may become unreadable'},
    {'check_id': 'E3', 'principle': 'Enduring',
     'question': 'Is the record stored in a secure, dry location?',
     'risk_if_failed': 'Record may be damaged or lost'},

    # Available
    {'check_id': 'AV1', 'principle': 'Available',
     'question': 'Can the record be retrieved within a reasonable time?',
     'risk_if_failed': 'Inspection may be delayed or failed'},
    {'check_id': 'AV2', 'principle': 'Available',
     'question': 'Is the record accessible to authorized personnel only?',
     'risk_if_failed': 'Unauthorized access may lead to tampering'},
    {'check_id': 'AV3', 'principle': 'Available',
     'question': 'Is there a backup or duplicate in case of loss?',
     'risk_if_failed': 'Permanent loss of data in case of damage'},
]

PASS_FAIL_OPTIONS = ['Pass', 'Fail', 'N/A']
RISK_LEVEL_OPTIONS = ['Low', 'Medium', 'High', 'Critical']


# ---- TEMPLATE GENERATION ----
def create_audit_template(batch_id, pages_in_record):
    """Create an empty audit template."""
    rows = []
    for page_num in range(1, pages_in_record + 1):
        for item in ALCOA_CHECKLIST:
            rows.append({
                'record_id': f"{batch_id}-P{page_num:03d}",
                'batch_id': batch_id,
                'page_number': page_num,
                'check_id': item['check_id'],
                'principle': item['principle'],
                'criterion': item['question'],
                'pass_fail': '',
                'anomaly_description': '',
                'risk_level': '',
                'auditor_id': '',
                'audit_date': ''
            })
    return pd.DataFrame(rows)


# ---- STATISTICAL DETECTION ----
class StatisticalAnomalyDetector:
    def __init__(self, audit_data):
        self.data = audit_data
        self.anomalies = []

    def detect_all(self):
        self.anomalies = []
        self._detect_uniform_timestamps()
        self._detect_missing_signatures()
        self._detect_identical_descriptions()
        self._detect_suspicious_failure_clusters()
        return self.anomalies

    def _detect_uniform_timestamps(self):
        if 'audit_date' not in self.data.columns:
            return
        valid_dates = self.data[self.data['audit_date'] != '']['audit_date']
        if len(valid_dates) == 0:
            return
        date_counts = valid_dates.value_counts()
        total = len(valid_dates)
        for d, count in date_counts.items():
            if count / total > 0.9 and total > 5:
                self.anomalies.append({
                    'type': 'Uniform Timestamps',
                    'severity': 'Major',
                    'details': f'{count}/{total} entries share date {d}',
                    'implication': 'Data may have been entered in bulk rather than contemporaneously'
                })

    def _detect_missing_signatures(self):
        sig_checks = self.data[
            self.data['criterion'].str.contains('signature|initial', case=False, na=False)
        ]
        failures = sig_checks[sig_checks['pass_fail'] == 'Fail']
        if len(failures) > 0:
            self.anomalies.append({
                'type': 'Missing Signatures',
                'severity': 'Critical',
                'details': f'{len(failures)} signature-related items failed',
                'implication': 'Records may not be attributable to a specific person'
            })

    def _detect_identical_descriptions(self):
        descs = self.data[
            (self.data['pass_fail'] == 'Fail') &
            (self.data['anomaly_description'] != '')
        ]['anomaly_description']
        counter = Counter(descs)
        for desc, count in counter.items():
            if count > 3:
                self.anomalies.append({
                    'type': 'Repeated Anomaly Description',
                    'severity': 'Medium',
                    'details': f'"{desc}" appears {count} times',
                    'implication': 'Auditor may be copying descriptions rather than investigating each'
                })

    def _detect_suspicious_failure_clusters(self):
        if 'page_number' not in self.data.columns:
            return
        failures = self.data[self.data['pass_fail'] == 'Fail']
        if failures.empty:
            return
        page_counts = failures['page_number'].value_counts()
        for page, count in page_counts.items():
            if count > 5:
                self.anomalies.append({
                    'type': 'Failure Cluster',
                    'severity': 'High',
                    'details': f'Page {page} has {count} failures',
                    'implication': 'That page may have systematic problems'
                })


def validate_dropdowns(df):
    """Check that dropdown values are valid."""
    errors = []
    invalid_pf = df[~df['pass_fail'].isin(PASS_FAIL_OPTIONS + [''])]
    if not invalid_pf.empty:
        errors.append(f"Invalid pass_fail values in {len(invalid_pf)} rows")
    invalid_rl = df[~df['risk_level'].isin(RISK_LEVEL_OPTIONS + [''])]
    if not invalid_rl.empty:
        errors.append(f"Invalid risk_level values in {len(invalid_rl)} rows")
    fails_no_desc = df[
        (df['pass_fail'] == 'Fail') &
        (df['anomaly_description'] == '')
    ]
    if not fails_no_desc.empty:
        errors.append(f"{len(fails_no_desc)} failed items have no anomaly description")
    return errors


# ---- UI ----
st.title("✅ Data Integrity Auditing")
st.markdown("""
Audit paper batch records against ALCOA+ principles:
**Attributable, Legible, Contemporaneous, Original, Accurate, Complete, Consistent, Enduring, Available.**
""")

# Session state
if 'template' not in st.session_state:
    st.session_state.template = None
if 'batch_id' not in st.session_state:
    st.session_state.batch_id = None
if 'pages' not in st.session_state:
    st.session_state.pages = None

page = st.sidebar.radio(
    "Steps:",
    [
        "🏠 Home",
        "📋 Step 1: ALCOA+ Checklist",
        "📄 Step 2: Build Audit Template",
        "📝 Step 3: Perform Audit",
        "🔬 Step 4: Statistical Detection"
    ]
)

# ---- HOME ----
if page == "🏠 Home":
    st.header("Welcome")
    st.markdown(f"""
    ### Four-Step Audit Workflow
    
    1. **ALCOA+ Checklist** — {len(ALCOA_CHECKLIST)} items across 9 principles
    2. **Audit Template** — Structured rows for each page × each checklist item
    3. **Perform Audit** — Fill in Pass/Fail, anomaly description, risk level
    4. **Statistical Detection** — Detect uniform timestamps, missing signatures,
       repeated descriptions, failure clusters
    
    ### How the workflow connects
    
    ```
    Step 1: Define checklist  →  Step 2: Generate template
                ↓
    Step 3: Auditor fills in the template
                ↓
    Step 4: Automated detection finds patterns
    ```
    
    ### The key principle
    
    The computer does not audit the paper. The human audits the paper.
    The computer helps organize and analyze the audit.
    """)

    col1, col2, col3 = st.columns(3)
    col1.metric("Checklist Items", len(ALCOA_CHECKLIST))
    col2.metric("Principles", 9)
    col3.metric("Steps", 4)

# ---- STEP 1: CHECKLIST ----
elif page == "📋 Step 1: ALCOA+ Checklist":
    st.header("📋 Step 1: ALCOA+ Checklist")
    st.markdown("Each item is a question the auditor must answer for each record.")

    # Group by principle
    df = pd.DataFrame(ALCOA_CHECKLIST)

    current = None
    for item in ALCOA_CHECKLIST:
        if item['principle'] != current:
            current = item['principle']
            st.subheader(f"🔹 {current}")
        with st.expander(f"[{item['check_id']}] {item['question']}"):
            st.write(f"**Risk if failed:** {item['risk_if_failed']}")

    st.markdown("---")
    st.dataframe(df, use_container_width=True, hide_index=True)

    csv = df.to_csv(index=False).encode('utf-8')
    st.download_button("📥 Download Checklist", data=csv,
                       file_name="alcoa_checklist.csv", mime="text/csv")

# ---- STEP 2: BUILD TEMPLATE ----
elif page == "📄 Step 2: Build Audit Template":
    st.header("📄 Step 2: Build Audit Template")
    st.markdown("Generate a structured template for the auditor to fill in.")

    col1, col2 = st.columns(2)
    with col1:
        batch_id = st.text_input("Batch ID", value="BZ-2024-001")
    with col2:
        pages = st.number_input("Pages in Batch Record", min_value=1, max_value=100, value=10)

    if st.button("Generate Template", type="primary"):
        template = create_audit_template(batch_id, int(pages))
        st.session_state.template = template
        st.session_state.batch_id = batch_id
        st.session_state.pages = int(pages)
        st.success(f"✅ Template created: {len(template)} rows ({pages} pages × {len(ALCOA_CHECKLIST)} items).")

    if st.session_state.template is not None:
        st.subheader("Preview (first 15 rows)")
        st.dataframe(st.session_state.template.head(15), use_container_width=True, hide_index=True)

        # Download as Excel
        from io import BytesIO
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            st.session_state.template.to_excel(writer, index=False, sheet_name='AuditTemplate')
        st.download_button(
            "📥 Download Template as Excel",
            data=output.getvalue(),
            file_name=f"audit_template_{st.session_state.batch_id}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.info("👉 Fill this Excel file manually (as an auditor would), then upload it in Step 3.")

# ---- STEP 3: PERFORM AUDIT ----
elif page == "📝 Step 3: Perform Audit":
    st.header("📝 Step 3: Perform Audit")
    st.markdown("""
    **Two options:**
    
    1. **Upload a filled Excel file** (auditor completed the template offline)
    2. **Fill in the audit form directly** (interactive, one row at a time)
    """)

    tab1, tab2 = st.tabs(["📤 Upload Filled Template", "✍️ Fill Directly"])

    with tab1:
        st.subheader("Upload Filled Audit File")
        uploaded = st.file_uploader("Choose an Excel file", type=['xlsx'])

        if uploaded is not None:
            try:
                df = pd.read_excel(uploaded)
                st.success(f"✅ Loaded {len(df)} rows.")
                st.dataframe(df, use_container_width=True, hide_index=True)

                # Validate
                errors = validate_dropdowns(df)
                if errors:
                    st.warning("Validation issues:")
                    for e in errors:
                        st.write(f"• {e}")

                st.session_state.template = df
            except Exception as e:
                st.error(f"Could not read file: {e}")

    with tab2:
        st.subheader("Fill Audit Directly")
        st.markdown("Fill in the audit form. Each checklist item appears per page.")

        col1, col2 = st.columns(2)
        with col1:
            batch_id = st.text_input("Batch ID", value=st.session_state.batch_id or "BZ-2024-001")
        with col2:
            pages = st.number_input("Pages", min_value=1, max_value=50,
                                    value=st.session_state.pages or 3)

        auditor = st.text_input("Auditor ID", value="AUD-001")
        audit_date = st.date_input("Audit Date", value=date.today())

        st.markdown("---")
        st.markdown("### Fill Checklist")

        # Create editable dataframe per page
        rows = []
        for page_num in range(1, int(pages) + 1):
            st.markdown(f"**Page {page_num}**")
            for item in ALCOA_CHECKLIST:
                cols = st.columns([3, 1, 3, 1])
                cols[0].markdown(f"*[{item['check_id']}]* {item['question']}")
                pf = cols[1].selectbox(
                    "Result", PASS_FAIL_OPTIONS,
                    key=f"pf_{page_num}_{item['check_id']}",
                    label_visibility="collapsed"
                )
                anomaly = cols[2].text_input(
                    "Anomaly", key=f"an_{page_num}_{item['check_id']}",
                    label_visibility="collapsed",
                    placeholder="Describe anomaly (if Fail)"
                )
                risk = cols[3].selectbox(
                    "Risk", RISK_LEVEL_OPTIONS,
                    key=f"rk_{page_num}_{item['check_id']}",
                    label_visibility="collapsed"
                )

                rows.append({
                    'record_id': f"{batch_id}-P{page_num:03d}",
                    'batch_id': batch_id,
                    'page_number': page_num,
                    'check_id': item['check_id'],
                    'principle': item['principle'],
                    'criterion': item['question'],
                    'pass_fail': pf,
                    'anomaly_description': anomaly,
                    'risk_level': risk,
                    'auditor_id': auditor,
                    'audit_date': str(audit_date)
                })

        if st.button("💾 Save Audit", type="primary"):
            df = pd.DataFrame(rows)
            st.session_state.template = df
            st.success(f"✅ Audit saved: {len(df)} rows.")
            st.dataframe(df, use_container_width=True, hide_index=True)

# ---- STEP 4: STATISTICAL DETECTION ----
elif page == "🔬 Step 4: Statistical Detection":
    st.header("🔬 Step 4: Statistical Anomaly Detection")

    if st.session_state.template is None:
        st.warning("No audit data loaded. Complete Steps 2 and 3 first.")
    else:
        df = st.session_state.template
        st.metric("Audit rows", len(df))

        # Show findings summary
        failures = df[df['pass_fail'] == 'Fail']
        col1, col2 = st.columns(2)
        col1.metric("Total Failures", len(failures))
        col2.metric("Unique Failures", len(failures['anomaly_description'].unique()) if not failures.empty else 0)

        # Run detection
        detector = StatisticalAnomalyDetector(df)
        anomalies = detector.detect_all()

        st.subheader("Statistical Anomalies")
        if not anomalies:
            st.success("✅ No statistical anomalies detected.")
        else:
            for a in anomalies:
                with st.expander(f"[{a['severity']}] {a['type']}", expanded=True):
                    st.write(f"**Details:** {a['details']}")
                    st.write(f"**Implication:** {a['implication']}")

            # Convert to dataframe for download
            anom_df = pd.DataFrame(anomalies)
            csv = anom_df.to_csv(index=False).encode('utf-8')
            st.download_button("📥 Download Anomalies", data=csv,
                               file_name="statistical_anomalies.csv", mime="text/csv")

        # Show all failures
        st.subheader("All Failures")
        if not failures.empty:
            st.dataframe(
                failures[['record_id', 'principle', 'criterion',
                          'anomaly_description', 'risk_level']],
                use_container_width=True, hide_index=True
            )
        else:
            st.info("No failures recorded.")

st.sidebar.markdown("---")
st.sidebar.caption("Data Integrity Audit | ALCOA+ | 4-Step Workflow")

