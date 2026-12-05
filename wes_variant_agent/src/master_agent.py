import os
import json
import argparse
import inspect
from pathlib import Path
from datetime import datetime, timezone

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass  # اگر python-dotenv نصب نباشد مشکلی نیست

from .quality_control import VariantQC
from .vep_agent import VEPAgent
from .clinvar_agent import ClinVarAgent
from .gnomad_agent import GnomADAgent
from .alphamissense_agent import AlphaMissenseAgent
from .clinical_impact_engine import ClinicalImpactEngine

# AlphaGenome اختیاری است
try:
    from .alphagenome_agent import AlphaGenomeAgent
    HAS_ALPHAGENOME = True
except ImportError:
    AlphaGenomeAgent = None
    HAS_ALPHAGENOME = False


from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def export_json_to_word(report, output_path):
    """
    Convert the final WES JSON report into a structured Word document.
    """

    doc = Document()

    # Page settings
    section = doc.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    # Default font
    styles = doc.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = Pt(10)

    for style_name in ["Heading 1", "Heading 2", "Heading 3"]:
        styles[style_name].font.name = "Arial"

    # Helper: table header color
    def shade_cell(cell, color="17365D"):
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), color)
        cell._tc.get_or_add_tcPr().append(shading)

    # Helper: JSON value to readable string
    def value_to_string(value):
        if value is None:
            return "Not available"

        if isinstance(value, (dict, list)):
            return json.dumps(
                value,
                ensure_ascii=False,
                indent=2,
                default=str
            )

        return str(value)

    # Helper: create a table
    def add_table(headers, rows):
        table = doc.add_table(rows=1, cols=len(headers))
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        # Header
        for i, header in enumerate(headers):
            cell = table.rows[0].cells[i]
            cell.text = str(header)
            shade_cell(cell)

            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
                    run.font.color.rgb = RGBColor(255, 255, 255)

        # Rows
        for row_data in rows:
            cells = table.add_row().cells

            for i, value in enumerate(row_data):
                cells[i].text = str(value)[:3000]
                cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        doc.add_paragraph()

    # Helper: render nested JSON
    def render_json(data, level=1):

        if isinstance(data, dict):

            for key, value in data.items():

                title = str(key).replace("_", " ").title()

                if isinstance(value, dict):
                    doc.add_heading(title, level=min(level, 3))
                    render_json(value, level + 1)

                elif isinstance(value, list):

                    doc.add_heading(title, level=min(level, 3))

                    if not value:
                        doc.add_paragraph("No data available.")
                        continue

                    # Lists containing dictionaries -> table
                    if all(isinstance(item, dict) for item in value):

                        headers = list(dict.fromkeys(
                            key
                            for item in value
                            for key in item.keys()
                        ))[:8]

                        rows = []

                        for item in value[:100]:
                            rows.append([
                                value_to_string(item.get(h))
                                for h in headers
                            ])

                        if headers:
                            add_table(headers, rows)

                        if len(value) > 100:
                            doc.add_paragraph(
                                f"Showing first 100 of {len(value)} records."
                            )

                    else:
                        for index, item in enumerate(value, 1):
                            doc.add_paragraph(
                                f"{index}. {value_to_string(item)}"
                            )

                else:
                    paragraph = doc.add_paragraph()
                    paragraph.add_run(f"{title}: ").bold = True
                    paragraph.add_run(value_to_string(value))

        else:
            doc.add_paragraph(value_to_string(data))

    # -------------------------------------------------
    # Document title
    # -------------------------------------------------

    title = doc.add_heading(
        "WES Variant Interpretation Report",
        level=0
    )
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitle = doc.add_paragraph(
        "Automated Genomic Variant Analysis"
    )
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    # -------------------------------------------------
    # Project summary
    # -------------------------------------------------

    doc.add_heading("1. Project Information", level=1)

    summary = [
        ["Project", report.get("project", "WES Analysis")],
        ["Input VCF", report.get("input_vcf", "Unknown")],
        ["Analysis Date", report.get("timestamp", "Unknown")],
        ["Selected Tools", ", ".join(report.get("selected_tools", []))]
    ]

    add_table(["Parameter", "Value"], summary)

    # -------------------------------------------------
    # Main report sections
    # -------------------------------------------------

    sections = [
        ("2. Quality Control", "qc"),
        ("3. VEP Annotation", "vep"),
        ("4. Tool Results", "tool_results"),
        ("5. Observations", "observations"),
        ("6. Clinical Interpretation", "clinical_interpretation"),
        ("7. Agent Execution Trace", "agent_trace")
    ]

    for heading, key in sections:

        doc.add_heading(heading, level=1)

        data = report.get(key)

        if data is None:
            doc.add_paragraph("No results available for this section.")
        else:
            render_json(data, level=2)

    # -------------------------------------------------
    # Workflow
    # -------------------------------------------------

    doc.add_heading("8. Analysis Workflow", level=1)

    for step in report.get("workflow", []):
        doc.add_paragraph(step, style="List Number")

    # -------------------------------------------------
    # Disclaimer
    # -------------------------------------------------

    doc.add_heading("Important Note", level=1)

    doc.add_paragraph(
        "This report is generated automatically by a computational "
        "WES variant interpretation pipeline. Computational predictions "
        "and database annotations should be reviewed by qualified "
        "clinical genetics professionals. This report alone is not "
        "a clinical diagnosis."
    )

    # -------------------------------------------------
    # Save document
    # -------------------------------------------------

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    doc.save(str(output_path))

    print(f"[WORD] Report generated: {output_path}")

    return output_path

class WESVariantAgent:

    def __init__(self, tools=None, engine=None):
        self.output_dir = Path("data/output")
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.trace = []
        self.tools = tools or self.default_tools()
        self.engine = engine or self.initialize_engine()

    # -------------------------------------------------
    # Initialize tools
    # -------------------------------------------------
    def default_tools(self):
        tools = {}

        # Quality control
        tools["qc"] = VariantQC(min_qual=30, min_dp=10)

        # VEP
        tools["vep"] = VEPAgent()

        # ClinVar
        try:
            tools["clinvar"] = ClinVarAgent()
        except Exception as e:
            tools["clinvar"] = None
            self.log("INIT", "ClinVar disabled", str(e))

        # gnomAD
        try:
            tools["gnomad"] = GnomADAgent()
        except Exception as e:
            tools["gnomad"] = None
            self.log("INIT", "gnomAD disabled", str(e))

        # AlphaMissense
        try:
            tools["alphamissense"] = AlphaMissenseAgent()
        except Exception as e:
            tools["alphamissense"] = None
            self.log("INIT", "AlphaMissense disabled", str(e))

        # AlphaGenome (اختیاری)
        if HAS_ALPHAGENOME and os.getenv("ALPHAGENOME_API_KEY"):
            try:
                tools["alphagenome"] = AlphaGenomeAgent()
            except Exception as e:
                tools["alphagenome"] = None
                self.log("INIT", "AlphaGenome disabled", str(e))
        else:
            tools["alphagenome"] = None
            reason = "module not found or ALPHAGENOME_API_KEY missing"
            self.log("INIT", "AlphaGenome disabled", reason)

        return tools

    # -------------------------------------------------
    # Initialize Clinical Engine
    # -------------------------------------------------
    def initialize_engine(self):
        if not os.getenv("GEMINI_API_KEY"):
            self.log("INIT", "ClinicalImpactEngine disabled", "GEMINI_API_KEY is not set")
            return None

        try:
            return ClinicalImpactEngine()
        except Exception as e:
            self.log("INIT", "ClinicalImpactEngine disabled", str(e))
            return None

    # -------------------------------------------------
    # Logging
    # -------------------------------------------------
    def log(self, step, decision, reason=""):
        entry = {
            "timestamp": datetime.now(timezone.utc).isoformat(),
            "step": step,
            "decision": decision,
            "reason": reason
        }
        self.trace.append(entry)

        print(f"[{step}] {decision}")
        if reason:
            print(f"       → {reason}")

    # -------------------------------------------------
    # Save / Read JSON
    # -------------------------------------------------
    def save_json(self, filename, data):
        path = self.output_dir / filename
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=4, ensure_ascii=False, default=str)
        return path

    @staticmethod
    def read_json(path):
        path = Path(path)
        if not path.exists():
            return None
        try:
            with open(path, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return None

    # -------------------------------------------------
    # Call any tool safely
    # -------------------------------------------------
    def call_tool(self, name, input_path, output_path, method_name="run", top_n=None):
        tool = self.tools.get(name)

        if tool is None:
            self.log("ACT", f"{name} skipped", "Tool is unavailable")
            return None

        method = getattr(tool, method_name, None)
        if method is None:
            # سعی می‌کنیم متدهای رایج را پیدا کنیم
            for candidate in ["run", "annotate_vcf", "annotate", "process", "execute"]:
                method = getattr(tool, candidate, None)
                if method is not None:
                    method_name = candidate
                    break

        if method is None:
            self.log("ACT", f"{name} failed", f"No suitable method found")
            return None

        try:
            parameters = inspect.signature(method).parameters
            kwargs = {}

            if "output_path" in parameters:
                kwargs["output_path"] = str(output_path)
            if top_n is not None and "top_n" in parameters:
                kwargs["top_n"] = top_n

            self.log("ACT", f"Running {name}.{method_name}")

            result = method(str(input_path), **kwargs)

            if result is not None:
                self.save_json(output_path.name, result)
            else:
                result = self.read_json(output_path)

            self.log("OBSERVE", f"{name} completed", f"Output → {output_path}")
            return result

        except Exception as e:
            self.log("ERROR", f"{name} failed", str(e))
            return {"status": "error", "tool": name, "error": str(e)}

    # -------------------------------------------------
    # QC
    # -------------------------------------------------
    def run_qc(self, vcf_path):
        qc_tool = self.tools["qc"]
        output_path = self.output_dir / "qc_report.json"

        self.log("QC", "Running quality control", str(vcf_path))

        try:
            # سعی می‌کنیم متد مناسب را پیدا کنیم
            if hasattr(qc_tool, "run_qc"):
                result = qc_tool.run_qc(str(vcf_path), output_path=str(output_path))
            elif hasattr(qc_tool, "run"):
                result = qc_tool.run(str(vcf_path), output_path=str(output_path))
            else:
                raise AttributeError("VariantQC has neither run_qc nor run method")

            if result is not None:
                self.save_json(output_path.name, result)
            else:
                result = self.read_json(output_path)

            return result

        except Exception as e:
            self.log("ERROR", "QC failed", str(e))
            return {"status": "error", "error": str(e)}

    # -------------------------------------------------
    # Extract consequences from VEP result
    # -------------------------------------------------
    @staticmethod
    def extract_consequences(data):
        consequences = set()

        def walk(obj):
            if isinstance(obj, dict):
                for key, value in obj.items():
                    if "consequence" in key.lower():
                        if isinstance(value, str):
                            consequences.add(value)
                        elif isinstance(value, list):
                            for item in value:
                                if isinstance(item, str):
                                    consequences.add(item)
                    walk(value)
            elif isinstance(obj, list):
                for item in obj:
                    walk(item)

        walk(data)
        return consequences

    # -------------------------------------------------
    # PLAN
    # -------------------------------------------------
    def plan(self, vep_results):
        plan = ["gnomad", "clinvar"]

        consequences = self.extract_consequences(vep_results)

        missense_terms = {"missense_variant"}
        alphagenome_terms = {
            "intron_variant", "intergenic_variant",
            "upstream_gene_variant", "downstream_gene_variant",
            "regulatory_region_variant", "TF_binding_site_variant",
            "non_coding_transcript_variant", "non_coding_transcript_exon_variant",
            "5_prime_UTR_variant", "3_prime_UTR_variant",
            "splice_region_variant", "splice_donor_variant", "splice_acceptor_variant"
        }

        if consequences & missense_terms:
            plan.append("alphamissense")

        if consequences & alphagenome_terms and self.tools.get("alphagenome") is not None:
            plan.append("alphagenome")

        self.log("PLAN", "Tool selection completed", f"Consequences: {sorted(consequences)}")
        self.log("PLAN", "Selected tools", str(plan))
        return plan

    # -------------------------------------------------
    # REFLECT
    # -------------------------------------------------
    def reflect(self, qc_result, tool_results):
        observations = []

        if qc_result:
            observations.append({
                "type": "quality_control",
                "total_variants": qc_result.get("total_records"),
                "passed": qc_result.get("passed"),
                "failed": qc_result.get("failed")
            })

        for name, result in tool_results.items():
            if result is None:
                observations.append({"type": "tool_unavailable", "tool": name})
            elif isinstance(result, dict):
                observations.append({
                    "type": "tool_execution",
                    "tool": name,
                    "status": result.get("status", "completed")
                })

        self.log("REFLECT", "Evidence review completed", f"{len(observations)} observations")
        return observations

    # -------------------------------------------------
    # MAIN RUN
    # -------------------------------------------------
    def run(self, vcf_path, top_n=20):
        vcf_path = Path(vcf_path)
        if not vcf_path.exists():
            raise FileNotFoundError(f"VCF file not found: {vcf_path}")

        self.log("START", "WES Variant Agent started", str(vcf_path))

        # 1. QC
        qc_result = self.run_qc(vcf_path)

        # 2. VEP
        vep_result = self.call_tool(
            name="vep",
            input_path=vcf_path,
            output_path=self.output_dir / "vep_annotation.json",
            method_name="annotate_vcf",
            top_n=top_n
        )

        # 3. PLAN
        if vep_result:
            selected_tools = self.plan(vep_result)
        else:
            selected_tools = ["gnomad", "clinvar"]
            self.log("PLAN", "VEP unavailable", "Falling back to basic tools")

        # 4. ACT
        tool_results = {}
        for name in selected_tools:
            output_path = self.output_dir / f"{name}_results.json"
            tool_results[name] = self.call_tool(
                name=name,
                input_path=vcf_path,
                output_path=output_path
            )

        # 5. REFLECT
        observations = self.reflect(qc_result, tool_results)

        # 6. Clinical Impact
        clinical_result = None
        if self.engine is not None and vep_result is not None:
            try:
                vep_path = self.output_dir / "vep_annotation.json"
                clinical_output = self.output_dir / "clinical_impact.json"

                self.log("SCORE", "Running Clinical Impact Engine")

                # سعی می‌کنیم متد مناسب engine را پیدا کنیم
                if hasattr(self.engine, "run"):
                    clinical_result = self.engine.run(
                        input_path=str(vep_path),
                        output_path=str(clinical_output)
                    )
                elif hasattr(self.engine, "interpret"):
                    clinical_result = self.engine.interpret(vep_result)
                else:
                    raise AttributeError("ClinicalImpactEngine has no run/interpret method")

                if clinical_result is not None:
                    self.save_json(clinical_output.name, clinical_result)
                else:
                    clinical_result = self.read_json(clinical_output)

            except Exception as e:
                self.log("ERROR", "Clinical interpretation failed", str(e))
                clinical_result = {"status": "error", "error": str(e)}
        else:
            self.log("SCORE", "Clinical interpretation skipped",
                     "Gemini engine or VEP result unavailable")

        # 7. Final Report
        report = {
            "project": "WES Variant Interpretation Agent",
            "input_vcf": str(vcf_path),
            "timestamp": datetime.now(timezone.utc).isoformat(),
            "workflow": ["QC", "VEP", "PLAN", "ACT", "OBSERVE", "REFLECT", "SCORE"],
            "qc": qc_result,
            "vep": vep_result,
            "selected_tools": selected_tools,
            "tool_results": tool_results,
            "observations": observations,
            "clinical_interpretation": clinical_result,
            "agent_trace": self.trace
        }

                # Save final JSON report
        json_path = self.save_json(
            "master_wes_report.json",
            report
        )

        # Save execution trace
        self.save_json(
            "master_trace.json",
            self.trace
        )

        # Convert JSON report to Word
        word_path = self.output_dir / "master_wes_report.docx"

        export_json_to_word(
            report=report,
            output_path=word_path
        )

        self.log(
            "FINISH",
            "WES analysis completed",
            f"JSON: {json_path} | WORD: {word_path}"
        )

        return report


# -------------------------------------------------
# CLI
# -------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="WES Master Variant Interpretation Agent")
    parser.add_argument("--vcf", default="data/input/sample.vcf", help="Input VCF file")
    parser.add_argument("--top", type=int, default=20, help="Maximum variants")
    args = parser.parse_args()

    agent = WESVariantAgent()
    agent.run(args.vcf, top_n=args.top)


if __name__ == "__main__":
    main()