"""Tool 6 (optional) - AlphaGenome placeholder for non-coding variants.

AlphaGenome (Google DeepMind) predicts regulatory effects of non-coding
variants. Access needs its own API key and terms of use. This class keeps the
slot in the architecture; implement `run` against the official client docs
once you have access. Until then the agent skips it automatically.
"""
from .config import env


class AlphaGenomeTool:
    name = "alphagenome"
    description = "Regulatory-effect prediction for non-coding variants."

    def available(self) -> bool:
        return False  # flip to bool(env("ALPHAGENOME_API_KEY")) after implementing run()

    def run(self, variant: dict) -> dict:
        return {"ok": False, "error": "AlphaGenome integration not implemented yet"}
