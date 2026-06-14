@echo off
cd /d "%~dp0"
if not exist "evidence" mkdir evidence
pip install -q -r requirements-sqa.txt
python sqa_evidence_portal.py
