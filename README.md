# case_insights

**AI-powered consulting interview intelligence**

An industry-agnostic proof of concept that transforms unstructured customer interviews into structured, evidence-backed business insights and consulting-ready Excel reports.

## Business problem & solution

- Manual interview coding, synthesis and evidence checking are time-consuming and difficult to scale.
- case_insights combines LLM-based qualitative analysis with deterministic Python calculations and verification.
- Designed to reduce repetitive work, improve consistency and make recommendations traceable to source evidence. Time savings have not yet been measured.

## Technical architecture

```mermaid
flowchart TD
    A[Raw synthetic interviews] --> B[Local Python redaction]
    B --> C[Human privacy review]
    C --> D[Claude: secondary privacy screening]
    E[Business context, metadata and labeled examples] --> F[LLM structured extraction and thematic coding]
    D --> F
    F --> G[Python aggregation and quote verification]
    G --> H[OpenPyXL: Excel report]
    H --> I[Human analytical review]
    H --> J[Separate ground truth evaluation]
```

The workflow is manually triggered; it is not an autonomous agent or a standalone API integration.

## Tools, technologies & concepts

| Area | Tools / concepts |
| --- | --- |
| AI | Claude, prompt engineering, few-shot prompting, context engineering, structured extraction |
| Programming | Python, regular expressions (regex), standard-library local preprocessing |
| Reporting & data | OpenPyXL, Excel, CSV, text transcripts |
| Qualitative analytics | Thematic coding, sentiment analysis, customer segmentation, theme co-occurrence, customer journey mapping, hypothesis assessment |
| Automation & verification | Multi-stage workflow, deterministic aggregation, unique-interviewee counts, exact quotation matching, human-in-the-loop review |
| Evaluation | Ground truth benchmarking, precision, recall, F1, classification accuracy and numerical agreement |
| Version control | GitHub (repository and documentation) |

Few-shot examples guide the model's coding; no model fine-tuning is performed.

## Demonstration case: AeroNova Airlines

A fictional European airline seeking to improve customer experience and passenger retention.

- 20 synthetic English interviews, approximately three minutes each (60 minutes of simulated interview material).
- Four segments: 6 business, 6 leisure, 4 family and 4 visiting friends and relatives travelers.
- Three separate labeled development examples, excluded from analysis counts.
- Five hypotheses covering disruption communication, pricing trust, traveler priorities, complaint handling and cabin crew mitigation.
- Findings are exploratory; stated booking intentions are not actual retention, and associations do not establish causation.

## Excel deliverable

| Worksheet | Content |
| --- | --- |
| Executive Dashboard | Key metrics, five strategic takeaways and native Excel charts |
| Patterns & Insights | Segment heatmaps, theme co-occurrence, journey friction, hypothesis assessment, contradictions and recommendations |
| Evidence Matrix | Filterable theme and interview-level tables with quotations, interview IDs and source locations |

## Performance evaluation

Reported results from Claude's original coding compared with a separate synthetic reference workbook, without changing the original coding after comparison.

| Metric | Result |
| --- | ---: |
| Interview coverage | 20/20 (100%) |
| Theme precision | 98.9% |
| Theme recall | 98.9% |
| Theme F1 (micro) | 98.9% |
| Theme F1 (macro, 12 themes) | 98.1% |
| Overall sentiment agreement | 20/20 (100%) |
| Booking intention agreement | 19/20 (95%) |
| Exact quotation matches | 94/94 (100%) |
| Numerical agreement | 220/239 (92.1%) |

- Theme coding: 93 matches, one false positive and one false negative.
- Classification differences propagated into 19 numerical discrepancies; no hypothesis verdict or headline takeaway changed, according to the evaluation.
- Six matched quotations needed surrounding context to support their assigned code clearly.
- These are model-reported benchmark agreement results, not independently validated real-world accuracy. The reference annotations were authored alongside the synthetic transcripts and coding guide.

## Privacy & confidentiality

- Synthetic data only for the current cloud-based prototype.
- Local Python regex and field-based masking, with manual review of potentially sensitive free text before upload.
- Data minimization: share only reviewed inputs; avoid original identifiers in redaction logs.
- Secondary AI screening: the model rejected a synthetic raw privacy test containing eight identifier categories.
- Secondary screening occurs after upload and cannot prevent initial cloud exposure. Regex masking is not complete anonymization.

## Repository structure

Suggested layout for the collected project files (rename files or adjust paths as needed):

```text
case_insights/
├── README.md
├── prompts/
│   └── system_prompt.txt
├── data/
│   ├── 01_Interview_Transcripts.txt
│   ├── 02_Segment_Metadata.csv
│   ├── 03_Business_Context.txt
│   └── 04_Labeled_Examples.txt
├── scripts/
│   ├── insightflow_redact.py
│   └── analysis.py
├── outputs/
│   └── Customer_Experience_Report.xlsx
├── evaluation/
│   ├── 05_Ground_Truth.xlsx
│   └── Evaluation_Report.xlsx
└── privacy_test/
    ├── 06_Raw_Privacy_Test.txt
    ├── 06_Raw_Privacy_Test_REDACTED.txt
    └── 06_Raw_Privacy_Test_redaction_log.csv
```

## Reproduce the demonstration

1. Install Python 3 and, for local workbook generation, OpenPyXL (`python -m pip install openpyxl`).
2. Test the local redaction script on synthetic data only:
   ```bash
   python scripts/insightflow_redact.py privacy_test/06_Raw_Privacy_Test.txt
   ```
3. Review the masked output and resolve all privacy flags before any upload. Keep raw privacy-test files and logs local.
4. Configure Claude with the system prompt and attach the four reviewed files in `data/`. Request the three-sheet Excel report in English.
5. Save the original report and coding results. Only then compare them with the separate ground truth workbook; record disagreements without changing the original results.
6. Review source evidence, interpretations and recommendations manually. Use the exported analysis script with its actual dependencies and invocation instructions if running report generation locally.

## Limitations & enterprise deployment

- Small, clean, synthetic sample; real interviews may be noisier and more ambiguous.
- Reference labels and reported scores require independent human validation.
- Free-text names, addresses and confidential details cannot be reliably detected by regex alone.
- Time savings and robustness at larger scale remain unmeasured.
- Production deployment would require company-approved AI infrastructure, authorized data processing, access controls, retention policies, security assessment and real-world accuracy validation.

## Future improvements

- API-based orchestration and batch processing.
- Larger, more diverse datasets and independently annotated benchmarks.
- Improved free-text privacy detection and stronger automated validation.
- Measured end-to-end efficiency and robustness testing.

---
**Privacy by design. Accuracy by verification. Efficiency by automation.**
