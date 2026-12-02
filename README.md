# Artifact for "Compliant and still intrusive: smart home device placement, disclosure, and verifiability in Saudi short-term rentals"

Proceedings on Privacy Enhancing Technologies (PoPETs) 2027, issue 2.

This repository holds the study materials released with the paper (interview protocols, coded response matrix, codebook) and a script that recomputes the participant counts reported in the paper from those materials.

The artifact appendix for the PoPETs artifact evaluation is in **[ARTIFACT-APPENDIX.md](ARTIFACT-APPENDIX.md)**.

## Quick start

```bash
pip install -r requirements.txt
python3 scripts/reproduce_claims.py
```

The last line of the output should read `104 of 104 values match the paper.` A full table, with the paper section for each value, is written to `results/claims_report.md`.

With Docker:

```bash
docker build -t paper88-artifact .
docker run --rm paper88-artifact
```

## What is in the repository

```
ARTIFACT-APPENDIX.md         artifact appendix (badges, requirements, experiments)
README.md                    this file
LICENSE                      MIT License, for the scripts
LICENSE-DATA.md              CC BY 4.0, for the study materials
Dockerfile, requirements.txt pinned environment
run_all.sh                   environment check, then the recomputation

study_materials/             the files released with the paper, unchanged
  README.txt
  interview_protocols_EN_AR.docx
  interview_protocols_EN_AR.pdf
  coded_response_matrix_H_G_ids.xlsx
  codebook.xlsx

scripts/
  reproduce_claims.py        recomputes the paper's counts and compares them
  check_environment.py       checks Python, openpyxl, and the study files

results/
  expected_output.txt        console output of reproduce_claims.py
  claims_report.md           table written by reproduce_claims.py
```

`study_materials/README.txt` describes the protocols, the matrix, and the codebook. The scripts only read the spreadsheets and never change them.

## Ethics

The study was approved by the research ethics committee of the authors' institution, and all participants gave informed consent. Audio recordings and full transcripts are not released. Please do not try to re-identify participants. More detail is in the artifact appendix.

## Citation

If you use these materials, please cite the paper:

> Compliant and still intrusive: smart home device placement, disclosure, and verifiability in Saudi short-term rentals. Proceedings on Privacy Enhancing Technologies 2027(2).
