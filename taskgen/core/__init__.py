"""Generate auditable LibreOffice benchmark tasks.

The machinery both generation routes share: the Agent backends, the rule-contract catalog, the
OOXML primitives, and the build-loop checks and prompts. The routes themselves are
taskgen.synth_doc (synthetic baselines) and taskgen.real_doc (real documents).
"""
