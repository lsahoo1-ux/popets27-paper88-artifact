# Artifact Appendix

Paper title: **Compliant and still intrusive: smart home device placement, disclosure, and verifiability in Saudi short-term rentals**

Requested Badge(s):
  - [x] **Available**
  - [x] **Functional**
  - [x] **Reproduced**

## Description

Artifact for the paper **Compliant and still intrusive: smart home device placement, disclosure, and verifiability in Saudi short-term rentals**, to appear in the Proceedings on Privacy Enhancing Technologies 2027(2).

The folder `study_materials/` holds the files released with the paper:

1. `interview_protocols_EN_AR.docx` and `.pdf`: host protocol (31 questions) and guest protocol (28 questions), in English and Arabic, with the definition of smart home devices read to participants.
2. `coded_response_matrix_H_G_ids.xlsx`: one row per participant and, for every protocol question, the participant's answer (English translation) and the code assigned to it.
3. `codebook.xlsx`: every code with its count and participant IDs, and the code audit corrections described in Section 3.2 of the paper.
4. `README.txt`: a description of these files.

The script `scripts/reproduce_claims.py` reads the two spreadsheets, without modifying them, and recomputes the participant counts reported in the paper.

### Security/Privacy Issues and Ethical Concerns

Running the artifact poses no security or privacy risk to the evaluator's machine. The scripts only read the local spreadsheets and write one report file to `results/`. They need no network access and no elevated privileges.

The data comes from human participants, so we describe how it was protected:

- **Ethics approval.** The study was approved by the research ethics committee of the authors' institution.
- **Consent.** All participants gave informed consent in writing and confirmed it orally before recording began. Participation was voluntary and confidential, and participants could decline any question or withdraw at any time. Participants consented on the basis that their identities and property details would not be made public. Participants agreed to release of the anonymized responses.
- **Compensation.** 
- **What is released.** Participants appear only as H1 to H17 and G1 to G23. The matrix holds English translations of the answers. It contains no names, contact details, addresses, or property names; a few answers name the city of a stay. The spreadsheet metadata carries no author or participant names.
- **What is not released.** Audio recordings and full transcripts are not released, because they cannot be de-identified. The protocol did not ask gender, so no gender data exists.
- **Request to users.** Please do not try to re-identify participants or combine this data with other sources for that purpose (see `LICENSE-DATA.md`).

## Basic Requirements

### Hardware Requirements

Can run on a laptop (no special hardware requirements).

### Software Requirements

- Any operating system with Python 3.8 or newer. We tested on Linux with Python 3.11.18, 3.12.3, and 3.13.18.
- One Python package, `openpyxl==3.1.5`, pinned in `requirements.txt`, to read the spreadsheets.
- Optional: Docker, using the provided `Dockerfile` (based on `python:3.12.8-slim`).
- To open the spreadsheets by hand: Microsoft Excel, LibreOffice Calc, or any program that reads `.xlsx`.

### Estimated Time and Storage Consumption

- Overall human time: about 5 minutes to run; 30 to 60 minutes if the evaluator also spot-checks answers in the matrix.
- Overall compute time: under 10 seconds.
- Overall disk space: under 1 MB, plus about 5 MB for openpyxl (under 200 MB with the Docker image).

## Environment

### Accessibility

- Repository: https://github.com/lsahoo1-ux/popets27-paper88-artifact
- License: MIT for the scripts (`LICENSE`), CC BY 4.0 for the data and study materials (`LICENSE-DATA.md`).

### Set up the environment

Option A, plain Python:

```bash
git clone https://github.com/lsahoo1-ux/popets27-paper88-artifact.git
cd popets27-paper88-artifact
python3 -m venv .venv
. .venv/bin/activate              # on Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

Option B, Docker:

```bash
git clone https://github.com/lsahoo1-ux/popets27-paper88-artifact.git
cd popets27-paper88-artifact
docker build -t paper88-artifact .
```

### Testing the Environment

```bash
python3 scripts/check_environment.py
```

Expected output:

```
openpyxl 3.1.5 found
Environment OK
```

## Artifact Evaluation

### Main Results and Claims

The paper's results are participant counts. Each count comes from one of four sources, and the script reproduces all four:

1. a code recorded in the matrix (for example, host question 29 coded "Early disclosure" for all 17 hosts);
2. a recorded code after the code audit corrections listed in Section 3.2 of the paper and in `codebook.xlsx`, sheet "Audit corrections";
3. a variable recoded for the revision against an explicit definition (`codebook.xlsx`, sheet "Revision codes");
4. a count made by reading the answers to one question; for these, the script lists the participant IDs, the question, and the rule in one block (`THEME`), so the evaluator can read those answers in the matrix.

Three pairs of cells that contain the same long answer word for word are treated as transcription errors and excluded before counting, as the paper states (Section 3.2). They are marked red in the matrix and listed in its sheet "Data notes".

#### Main Result 1: Hosts place cameras where platform rules allow, and that is the entryway

12 of the 14 camera-owning hosts place a camera at the entryway under the strict definition (door, entrance, corridor or hallway, staircase), and 14 of 14 when the yard and gate are added. All five hosts recording interior space exclude bedrooms and bathrooms. (Sections 1.1, 4.1.2, 4.1.3; Appendix A.) Reproduced by claims P2 and P3 in Experiment 1.

#### Main Result 2: Disclosure is endorsed by every host but did not reach most guests

All 17 hosts name early or clear disclosure as what prevents problems, yet 9 of the 13 guests who stayed in a commercial short-term rental received no usable disclosure before arrival (7 were told nothing, 2 found only a mention they could not use). Six of the 15 device-owning hosts wait to be asked, and seven guests read a listing or house rules without learning what was installed. (Abstract; Sections 1, 4.2.1 to 4.2.5; Appendices B and C.) Reproduced by claims D1 to D12.

#### Main Result 3: What guests were told could not be checked

16 of 23 guests (10 of the 13 commercial-STR guests) received no instruction on using or disabling any device; 6 hosts report guests asking about states the guest cannot observe; 3 of the 4 hosts reporting an incident describe guest suspicion of interior monitoring that they regard as unfounded. (Sections 1, 4.2.8; Appendix B.) Reproduced by claims V1 to V3.

#### Main Result 4: Guest concern, guest action, and demand for rules

17 of 23 guests (11 of 13 in commercial stays) report privacy concern; 11 of 23 took protective action, 8 alone and 3 by raising it with the host; 22 of 23 support stricter rules; 12 of 17 hosts want clear platform rules. Concern is lower in stays with friends or relatives (4 of 6 report none, against 2 of 13 in commercial stays). (Sections 4.2.7, 4.2.9, 4.2.10, 4.4; Appendices B and C.) Reproduced by claims C1 to C4, A1, and R1 to R7.

#### Main Result 5: Sample description

17 hosts and 23 guests; host and guest age bands and education; 9 hosts operating from a private residence; 14 hosts with cameras; 13 guests in a commercial short-term rental, 6 with friends or relatives, and 4 in other settings. (Section 3.1; Appendix A.) Reproduced by claims S1 to S12.

### Experiments

#### Experiment 1: Recompute every count and compare it with the paper

- Time: under 10 seconds. Storage: under 1 MB.

```bash
python3 scripts/reproduce_claims.py
```

or, with Docker:

```bash
docker run --rm paper88-artifact
```

(The Docker image runs `run_all.sh`, which runs the environment check and then this experiment. Without Docker, `sh run_all.sh` does the same.)

The script prints one line per value, with the value printed in the paper, the value computed from the data, and PASS or FAIL. The last line should read:

```
104 of 104 values match the paper.
```

The full table, with the paper section where each value appears, is written to `results/claims_report.md`. The expected console output is in `results/expected_output.txt`. Every value is a count of participants, so it must match exactly rather than within a tolerance. The exit code is 0 only if all values match.

#### Experiment 2 (optional): Spot-check the coding by hand

Open `study_materials/coded_response_matrix_H_G_ids.xlsx`. Each question has an answer column and a code column; question numbers match the protocols in `study_materials/` and the questions in Appendix E of the paper. For any claim in `results/claims_report.md`, its line in `scripts/reproduce_claims.py` shows the question and code it counts, and the `THEME` block lists the participants behind each count made by reading answers, so an evaluator can read those answers and judge the coding.

## Limitations

- The artifact reproduces the counts, not the interviews. The interviews cannot be repeated with the same participants, and the audio and full transcripts are withheld to protect participants (see above).
- Coding is a judgment. The scripts show that the paper's counts follow from the released codes, the documented corrections, and the stated rules; they cannot show that a different coder would assign the same codes. The matrix lets an evaluator read every coded answer and judge this directly.
- Eight rows of the code summary in Appendix B are thematic counts that we did not script: hosts who experienced guest questions as a burden (4), named a negative review as the feared outcome (5), proposed a listing device inventory or placement proof (4), or described viewers of footage other than the host (2); and guests who tied concern to covering at the entryway (3), objected to a camera at an apartment door (1), asked or worried who could see the footage (3), or volunteered a bedroom and bathroom exclusion (1). Each rests on answers that can be read in the matrix.
- Answers are English translations of interviews held in Arabic. Spelling in the matrix is kept as recorded; the paper corrects obvious spelling errors in quotations.

## Notes on Reusability

- The protocols can be reused for interview studies of smart home devices in short-term rentals or other shared housing, in English or Arabic. The study extends the host interviews of Park et al. (SOUPS 2024) to both hosts and guests, so the two protocols can be used together or separately.
- The coded matrix can be re-analyzed with a different codebook. Every answer is kept next to its original code, so other researchers can recode a question without our codes.
- The script shows a simple way to make a qualitative paper's counts checkable: each reported number is written as a rule over the coded data, next to the value printed in the paper. Other qualitative studies can copy this structure.
