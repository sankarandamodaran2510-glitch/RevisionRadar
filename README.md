# RevisionRadar 🔎
### Investigating Data Revisions and Their Downstream Impact

**RevisionRadar is a proposed data investigation tool designed to detect changes between previously consumed datasets and their newer versions, analyse their impact on existing analytical results, and identify recorded decisions that may require reassessment.**

Data doesn't always remain static. Published datasets can be corrected, revised, restructured, or updated after analysts and organisations have already used them to generate insights and make decisions.

RevisionRadar aims to help answer a critical question:

> **When the underlying data changes, what happens to the insights, conclusions, and decisions that depended on it?**

---

## 🎯 The Problem

Traditional data analysis often focuses on producing insights from the latest available data. However, changes to previously published data can create a different challenge: understanding how those changes affect analyses that have already been completed and decisions that have already been made.

For example:
- A revised economic indicator may change a conclusion drawn from an earlier report.
- Corrected sales figures may alter product rankings and inventory recommendations.
- Changes in historical sensor readings may affect the interpretation of equipment degradation.
- Schema changes or unexpected data anomalies may compromise downstream analytical workflows.

Identifying a changed value is only the beginning. Understanding its significance and tracing its consequences are equally important.

## 💡 Our Approach

RevisionRadar aims to investigate dataset revisions through three connected layers:

### 1. Data Change Detection
Compare dataset versions to identify modified values, added or removed records, schema changes, and potentially suspicious anomalies.

### 2. Analytical Impact Analysis
Recalculate defined metrics and identify how changes in underlying data affect previously generated results, reports, or model outputs.

### 3. Decision Exposure Analysis
Where decision records and their dependencies are available, trace potentially affected decisions and flag them for review, supported by evidence explaining the underlying changes.

The objective is not to assume that every revision is an error. It is to distinguish observed changes from suspected problems and make their potential consequences easier to investigate.

## 🏗️ Proposed Architecture

Dataset Versions  
↓  
Version Comparison and Change Detection  
↓  
Anomaly Investigation and Validation  
↓  
Metric Recalculation and Dependency Analysis  
↓  
Potential Decision Impact Assessment  
↓  
Evidence-Backed Investigation Report

Each stage will be developed and evaluated incrementally.

## 🛠️ Planned Technology Stack

The initial implementation is expected to use:

- **Python** — core processing and investigation logic
- **pandas and NumPy** — dataset processing and numerical analysis
- **SQL / PostgreSQL** — structured storage and querying, as required
- **scikit-learn** — selected anomaly-detection experiments, where appropriate
- **Git and GitHub** — version control and project documentation

The final stack may evolve as the project requirements become clearer.

## 🗺️ Development Roadmap

- [ ] **Phase 1 — Problem Definition:** Establish the scope, identify existing approaches, and select a suitable real-world dataset.
- [ ] **Phase 2 — Version Comparison:** Implement reproducible comparisons between historical dataset versions.
- [ ] **Phase 3 — Change Investigation:** Classify changes and investigate potentially suspicious patterns.
- [ ] **Phase 4 — Analytical Impact:** Recalculate selected metrics and quantify the effects of data revisions.
- [ ] **Phase 5 — Dependency Tracking:** Represent relationships between source data, analytical outputs, and recorded decisions.
- [ ] **Phase 6 — Impact Reporting:** Produce clear reports with evidence, uncertainty, and recommended areas for review.
- [ ] **Phase 7 — Evaluation:** Test against controlled changes, known anomalies, and relevant existing tools.

## 🔬 Evaluation Principles

RevisionRadar will aim to evaluate its capabilities using reproducible experiments, including:

- Whether known changes are detected correctly.
- Whether unchanged records remain unaffected.
- Whether analytical metrics are recalculated accurately.
- Whether suspicious anomalies can be distinguished from legitimate revisions.
- Whether downstream impacts can be traced when dependencies are available.
- Where the system produces uncertainty or requires human investigation.

Claims about performance and effectiveness will be supported by measured results rather than assumptions.

## ⚖️ Design Principles

- **Evidence over assumptions:** Report observed changes separately from inferred explanations.
- **Reproducibility:** Preserve the information needed to reproduce comparisons and analytical results.
- **Traceability:** Connect changes to affected outputs whenever dependencies are known.
- **Responsible alerts:** A revision is not automatically an error.
- **Transparent limitations:** Clearly identify cases where impact cannot be established from the available evidence.

## 📌 Current Status

**Stage: Initial project planning and repository setup.**

RevisionRadar is currently a proposed project. Its implementation, dataset selection, evaluation results, and supported capabilities will be documented as development progresses.

The architecture and roadmap above describe intended work, not completed functionality.

## 👨‍💻 Author

**Sankaran Damodaran**  
B.Tech — Artificial Intelligence and Data Science  
Shiv Nadar University Chennai

---

*RevisionRadar — Because a change in data can mean a change in what we believe.*
