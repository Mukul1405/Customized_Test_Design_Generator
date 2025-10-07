#!/usr/bin/env python3
"""
azdo_to_testdesign.py

What it does:
- Authenticate to Azure DevOps (Personal Access Token)
- Run a WIQL query
- For each returned work item (user story), extract Description + Acceptance Criteria
- Send story info to Groq API to generate test design rows
- Save result into an Excel file where each story has its own sheet

Requirements:
pip install requests pandas openpyxl beautifulsoup4 groq python-dotenv
"""

import os
import re
import base64
import time
import requests
import pandas as pd
from bs4 import BeautifulSoup
from groq import Groq
from dotenv import load_dotenv

load_dotenv()

# ========== CONFIG ==========
AZURE_ORG_URL = os.getenv("AZURE_ORG_URL")  # e.g. "https://dev.azure.com/your_org"
AZURE_PROJECT = os.getenv("AZURE_PROJECT")  # e.g. "MyProject"
AZURE_PAT = os.getenv("AZURE_PAT")          # Personal Access Token
GROQ_API_KEY = os.getenv("GROQ_API_KEY")    # Groq API key
GROQ_MODEL = os.getenv("GROQ_MODEL", "llama-3.3-70b-versatile")  # Updated recommended model
OUTPUT_XLSX = os.getenv("OUTPUT_XLSX", "azdo_test_designs.xlsx")

# Example WIQL (adjust as needed)
WIQL_QUERY = """
SELECT
    [System.Id],
    [System.WorkItemType],
    [System.Title],
    [Custom.StoryOwner],
    [System.AssignedTo],
    [Custom.QAEngineer],
    [Custom.POD],
    [System.State],
    [Custom.UxReady],
    [System.Tags]
FROM workitems
WHERE
    [System.TeamProject] = 'DTLP'
    AND (
        [System.WorkItemType] IN ('User Story')
        AND (
            [System.Tags] CONTAINS 'Runner 3.1'
            OR [System.Tags] CONTAINS 'Shipment 3.1'
        )
        AND NOT [System.State] IN ('Removed')
        AND NOT [System.Tags] CONTAINS 'Descoped'
    )
    AND [Custom.QAEngineer] = 'Mukul Aggarwal'
    AND [System.Id] = '248674'
ORDER BY [Custom.QAEngineer]
"""

MAX_WORKITEMS = int(os.getenv("MAX_WORKITEMS", "100"))


# ========== AZURE DEVOPS HELPERS ==========
def azure_auth_headers(pat: str):
    token_bytes = f":{pat}".encode("utf-8")
    b64 = base64.b64encode(token_bytes).decode("utf-8")
    return {
        "Authorization": f"Basic {b64}",
        "Content-Type": "application/json"
    }


def run_wiql(org_url: str, project: str, pat: str, wiql: str):
    url = f"{org_url}/{project}/_apis/wit/wiql?api-version=7.1-preview.2"
    headers = azure_auth_headers(pat)
    r = requests.post(url, json={"query": wiql}, headers=headers, timeout=30)
    r.raise_for_status()
    data = r.json()
    ids = [w["id"] for w in data.get("workItems", [])]
    return ids[:MAX_WORKITEMS]


def get_workitems_by_ids(org_url: str, pat: str, ids, fields=None):
    if not ids:
        return []
    ids_str = ",".join(map(str, ids))
    fields_part = ""
    if fields:
        fields_part = "&fields=" + ",".join(fields)
    url = f"{org_url}/_apis/wit/workitems?ids={ids_str}{fields_part}&api-version=7.1"
    headers = azure_auth_headers(pat)
    r = requests.get(url, headers=headers, timeout=30)
    r.raise_for_status()
    return r.json().get("value", [])


# ========== TEXT CLEANUP ==========
def html_to_text(html: str) -> str:
    if not html:
        return ""
    soup = BeautifulSoup(html, "html.parser")
    for s in soup(["script", "style"]):
        s.decompose()
    text = soup.get_text(separator="\n")
    text = re.sub(r"\n\s*\n+", "\n\n", text).strip()
    return text


# ========== OUTPUT SANITIZATION ==========
def sanitize_groq_output(text: str) -> str:
    """
    Fix common invalid JSON issues from AI output:
    - Escape unescaped backslashes
    - Replace invalid single quotes in keys with double quotes
    - Remove control chars if needed
    """
    import re

    # Escape unescaped backslashes (excluding already escaped ones)
    text = re.sub(r'(?<!\\)\\(?!["\\/bfnrtu])', r'\\\\', text)
    
    # Replace single quoted property names with double quotes
    text = re.sub(r"(?<=\{|\s)'([^']+)':", r'"\1":', text)

    # Remove control characters that can break JSON parsing
    text = re.sub(r"[\x00-\x1f\x7f]", "", text)

    return text


# ========== GROQ HELPERS ==========
def make_groq_prompt(title: str, description: str, acceptance_criteria: str) -> str:
    prompt = f"""
You are a senior test-design engineer. For the user story below, produce a highly comprehensive, structured list of test cases.
Your output MUST be valid JSON (an array of objects). Each object should have:
  - test_case_id
  - priority (High/Medium/Low)
  - test_case (short title)
  - precondition
  - test_steps (ordered list of steps as an array)
  - expected_result

User Story Title:
{title}

Description:
{description}

Acceptance Criteria:
{acceptance_criteria}

RULES:
1. Generate complete set of test cases ranging(30-100 cases), covering all realistic, edge, boundary, integration, negative, performance, usability, security, accessibility, and error handling scenarios based on the story and typical project risks.
2. Go beyond acceptance criteria: include positive, negative, boundary value, data validation, regression, integration, compatibility, performance, security, usability, and accessibility test cases.
3. Assign priority based on risk, business value, and acceptance criteria.
4. Each expected_result must be 1–2 sentences, concise yet clear.
5. Ensure deep coverage so that even if acceptance criteria are limited, cases extrapolate all flows, error paths, user types, devices, and data inputs that might reasonably affect quality or outcomes.
6. If relevant, suggest test cases for workflows across modules and for special user profiles or edge hardware/software settings.
7. Return only the JSON array, no extra commentary.
"""
    return prompt.strip()


def call_groq(prompt: str, api_key: str, model: str = "llama-3.3-70b-versatile", timeout: int = 120):
    client = Groq(api_key=api_key)
    response = client.chat.completions.create(
        model=model,
        messages=[{"role": "user", "content": prompt}],
        temperature=0,
        max_tokens=32768,
        timeout=timeout,
    )
    text = response.choices[0].message.content.strip()

    # Sanitize the output to fix JSON issues before loading
    sanitized_text = sanitize_groq_output(text)

    import json
    try:
        return json.loads(sanitized_text)
    except Exception:
        first, last = sanitized_text.find("["), sanitized_text.rfind("]")
        if first != -1 and last != -1:
            try:
                return json.loads(sanitized_text[first:last+1])
            except Exception as e:
                raise ValueError(f"Groq output not valid JSON after sanitizing:\n{sanitized_text[:1000]}\nError: {str(e)}")
        raise ValueError(f"Groq output not valid JSON:\n{sanitized_text[:1000]}")


# ========== MAIN PROCESS ==========
def story_to_testcases(title: str, description_html: str, acceptance_html: str, groq_api_key: str, model: str):
    desc_text = html_to_text(description_html)
    ac_text = html_to_text(acceptance_html)

    prompt = make_groq_prompt(title, desc_text, ac_text)
    ai_results = call_groq(prompt, api_key=groq_api_key, model=model)

    rows = []
    for idx, item in enumerate(ai_results, start=1):
        tc_id = item.get("test_case_id") or f"TC_{idx}"
        priority = item.get("priority") or "Medium"
        tc_title = item.get("test_case") or ""
        pre = item.get("precondition") or ""
        steps = item.get("test_steps") or []
        if isinstance(steps, str):
            steps = [s.strip() for s in steps.splitlines() if s.strip()]
        expected = item.get("expected_result") or ""

        rows.append({
            "Test Case ID": tc_id,
            "Priority": priority,
            "Test Case": tc_title,
            "Pre-condition / Test Data": pre,
            "Test Steps": "<br>".join([f"{i+1}. {s}" for i, s in enumerate(steps)]),
            "Expected Result": expected
        })

    return pd.DataFrame(rows, columns=[
        "Test Case ID", "Priority", "Test Case",
        "Pre-condition / Test Data", "Test Steps", "Expected Result"
    ])


def main():
    if not AZURE_ORG_URL or not AZURE_PAT:
        raise SystemExit("AZURE_ORG_URL and AZURE_PAT must be provided as environment variables.")
    if not GROQ_API_KEY:
        raise SystemExit("GROQ_API_KEY must be provided as environment variables.")

    print("Running WIQL...")
    ids = run_wiql(AZURE_ORG_URL, AZURE_PROJECT, AZURE_PAT, WIQL_QUERY)
    if not ids:
        print("No work items found for the WIQL query.")
        return

    print(f"Found {len(ids)} work items. Fetching details...")
    fields = [
        "System.Id",
        "System.Title",
        "System.Description",
        "Microsoft.VSTS.Common.AcceptanceCriteria"
    ]
    items = get_workitems_by_ids(AZURE_ORG_URL, AZURE_PAT, ids, fields=fields)

    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
        for w in items:
            fields_map = w.get("fields", {})
            wid = w.get("id")
            title = fields_map.get("System.Title", f"WorkItem_{wid}")
            description_html = fields_map.get("System.Description", "") or ""
            acceptance_html = fields_map.get("Microsoft.VSTS.Common.AcceptanceCriteria", "") or ""

            print(f"Processing {wid} - {title}")

            try:
                df = story_to_testcases(title, description_html, acceptance_html, GROQ_API_KEY, GROQ_MODEL)
            except Exception as e:
                print(f"AI generation failed for {wid}: {str(e)}. Creating fallback sheet with description only.")
                df = pd.DataFrame([{
                    "Test Case ID": "NA",
                    "Priority": "NA",
                    "Test Case": "AI generation failed - see description",
                    "Pre-condition / Test Data": "",
                    "Test Steps": html_to_text(description_html)[:1000],
                    "Expected Result": ""
                }])

            safe_sheet = f"{wid}"
            df.to_excel(writer, sheet_name=safe_sheet, index=False)
            time.sleep(0.25)

    print(f"Saved Excel file: {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
