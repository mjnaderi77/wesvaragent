# WES Variant Interpretation Agent

An AI-assisted bioinformatics pipeline for Whole Exome Sequencing (WES) variant annotation, prioritization, and clinical interpretation.

The project integrates variant quality control, VEP annotation, ClinVar, gnomAD, AlphaMissense, AlphaGenome (optional), and a Gemini-powered Clinical Impact Engine to generate structured analysis reports.

## Overview

The WES Variant Interpretation Agent is designed to automate several stages of genomic variant analysis through a modular, tool-based architecture.

Given an input VCF file, the agent coordinates multiple analysis tools, collects their outputs, records execution traces, and generates a consolidated JSON report and a Word document.

**Important:** This is a research and computational support tool. It is not a clinically validated diagnostic system and must not be used as the sole basis for medical decisions.

## Key Features

- **Variant Quality Control:** Evaluates input variants using configurable quality and read-depth thresholds.
- **VEP Annotation:** Annotates variants using the Variant Effect Predictor integration.
- **ClinVar Integration:** Retrieves clinical variant information.
- **gnomAD Integration:** Supports population-frequency analysis.
- **AlphaMissense Integration:** Supports missense variant assessment.
- **AlphaGenome Integration:** Optional analysis of regulatory and non-coding consequences.
- **AI-assisted Clinical Interpretation:** Uses Google's Gemini API through the Clinical Impact Engine.
- **Dynamic Tool Selection:** Selects additional analysis tools based on detected variant consequences.
- **Execution Trace:** Records agent decisions and execution events.
- **Automated Reporting:** Generates JSON and Microsoft Word reports.

## Architecture

```text
Input VCF
   |
   v
WES Master Agent
   |
   +--> Quality Control
   |
   +--> VEP Annotation
   |
   +--> Planning
   |      |
   |      +--> ClinVar
   |      +--> gnomAD
   |      +--> AlphaMissense
   |      +--> AlphaGenome (optional)
   |
   +--> Observation and Reflection
   |
   +--> Clinical Impact Engine
   |      |
   |      +--> Google Gemini API
   |
   v
Final Reports
   |
   +--> master_wes_report.json
   +--> master_wes_report.docx
   +--> master_trace.json
```

## Project Structure

```text
.
├── data/
│   ├── input/
│   │   └── sample.vcf
│   └── output/
├── models/
├── requirements.txt
├── src/
│   ├── __init__.py
│   ├── alphagenome_agent.py
│   ├── alphagenome_tool.py
│   ├── alphamissense_agent.py
│   ├── clinical_impact_engine.py
│   ├── clinvar_agent.py
│   ├── gnomad_agent.py
│   ├── master_agent.py
│   ├── preprocessing.py
│   ├── quality_control.py
│   ├── vcf_reader.py
│   └── vep_agent.py
└── tests/
```

## Requirements

- Python 3.10 or later (the project should be tested against the Python version used in deployment).
- Dependencies listed in `requirements.txt`.
- Internet connectivity for external annotation services.
- Google Gemini API key for the optional AI-powered Clinical Impact Engine.
- AlphaGenome API credentials if the optional AlphaGenome integration is enabled.

## Installation

Clone the repository:

```bash
git clone https://github.com/YOUR_USERNAME/wes-variant-interpretation-agent.git
cd wes-variant-interpretation-agent
```

Create a virtual environment:

```bash
python -m venv .venv
```

Activate it:

**Linux / macOS**

```bash
source .venv/bin/activate
```

**Windows PowerShell**

```powershell
.venv\Scripts\Activate.ps1
```

Install dependencies:

```bash
python -m pip install --upgrade pip
pip install -r requirements.txt
```

## Configuration

Create a `.env` file in the project root:

```env
GEMINI_API_KEY=your_gemini_api_key
ALPHAGENOME_API_KEY=your_alphagenome_api_key
```

The Gemini key is required only if the Clinical Impact Engine is to be enabled.

AlphaGenome is optional. If its module or API key is unavailable, the master agent disables that integration.

**Security:** Never commit `.env` or real API keys to GitHub. Use `.env.example` with placeholder values when sharing configuration instructions.

## Usage

Run the agent with the default input:

```bash
python -m src.master_agent
```

Or specify a VCF file:

```bash
python -m src.master_agent --vcf data/input/sample.vcf
```

Specify the maximum number of variants:

```bash
python -m src.master_agent --vcf data/input/sample.vcf --top 20
```

## Output Files

The agent writes its results to `data/output/`.

| File | Description |
|---|---|
| `vep_annotation.json` | VEP annotation results |
| `clinvar_results.json` | ClinVar results |
| `gnomad_results.json` | gnomAD results |
| `clinical_impact.json` | Clinical Impact Engine results |
| `master_wes_report.json` | Consolidated analysis report |
| `master_wes_report.docx` | Word version of the final report |
| `master_trace.json` | Agent execution trace |

Some outputs are generated only when the corresponding tool is available and successfully executed.

## Workflow

1. Load and validate the input VCF file.
2. Run variant quality control.
3. Annotate variants using VEP.
4. Extract consequence terms from annotation results.
5. Select additional tools based on detected consequences.
6. Execute the selected annotation and prediction tools.
7. Collect observations and execution statuses.
8. Run the Clinical Impact Engine when Gemini and VEP results are available.
9. Generate consolidated JSON and Word reports.
10. Save the execution trace.

## Limitations

- Results depend on the availability and reliability of external annotation services.
- Some integrations require separate API credentials.
- Computational predictions do not establish clinical pathogenicity.
- Tool availability can affect the completeness of the final report.
- The current implementation should undergo further testing and validation before clinical or production use.

## Disclaimer

This project is intended for research, educational, and computational experimentation.

It does not replace professional clinical interpretation, genetic counseling, or laboratory validation. All findings must be independently reviewed by qualified clinical genetics professionals before any clinical application.

## License

A license has not yet been specified. Please add an appropriate license before distributing or reusing this project.
