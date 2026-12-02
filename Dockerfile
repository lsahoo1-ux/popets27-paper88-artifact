# Pinned environment for the PoPETs 2027 artifact of paper #88.
FROM python:3.12.8-slim

WORKDIR /artifact
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

# Check the environment, then recompute every count reported in the paper.
CMD ["sh", "run_all.sh"]
