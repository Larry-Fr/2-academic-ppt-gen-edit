# Reproduce the regression suite

Use Python 3.12 on Windows from the repository root. The historical renderer simulation uses Windows command files.
The test dependencies cover PowerPoint fixtures, image processing and PDF parsing. No model runtime or OCR stack is required.

```powershell
python -m pip install --target .tmp/libs -r tests/test-requirements.txt
$env:PYTHONUTF8 = "1"
$env:TEST_TOOL = "scripts/ppt_tool.py"
python -B tests/test_v4.py
python -B tests/test_slim.py
python -B tests/test_evidence.py
```

The suite builds synthetic inputs inside temporary directories. It exercises the two earlier regression scripts,
contract handling, slide preservation and preview metadata. Converter simulations do not measure real rendering fidelity.
For a real slide task, follow [SKILL.md](../SKILL.md) with the tools listed in [SUBMISSION.md](../SUBMISSION.md).

Keep this directory outside the competition package. The six Skill resources are SKILL.md, FORMAT.md,
SUBMISSION.md, GITHUB_URL.txt, scripts/ppt_tool.py and scripts/evidence.py.
