import base64
from datetime import date
import os
import requests
from flask import Flask, render_template, request
from dilution_logic import (
    EXCEL_FILENAME,
    append_result_to_workbook,
    calculate_protocol,
    load_strains,
)

app = Flask(__name__)

GITHUB_TOKEN = os.environ.get("GITHUB_TOKEN", "")
GITHUB_REPO = os.environ.get("GITHUB_REPO", "taliweizmann/aa_lab")
GITHUB_BRANCH = os.environ.get("GITHUB_BRANCH", "main")
GITHUB_FILE_PATH = f"BacteriaODCalibration/{EXCEL_FILENAME}"


def push_excel_to_github(file_bytes: bytes, commit_message: str) -> tuple[bool, str]:
    """Update BacteriaODCalibration.xlsx in GitHub via the Contents API."""
    if not GITHUB_TOKEN:
        return (
            False,
            "Saved locally in server session only (set GITHUB_TOKEN in Render to persist to GitHub).",
        )

    api_url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{GITHUB_FILE_PATH}"
    headers = {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
    }

    # Fetch current file SHA required by GitHub API for updates
    get_resp = requests.get(api_url, headers=headers, params={"ref": GITHUB_BRANCH}, timeout=15)
    if get_resp.status_code != 200:
        return False, f"GitHub fetch failed ({get_resp.status_code}): {get_resp.text}"

    sha = get_resp.json().get("sha")
    payload = {
        "message": commit_message,
        "content": base64.b64encode(file_bytes).decode("utf-8"),
        "sha": sha,
        "branch": GITHUB_BRANCH,
    }

    put_resp = requests.put(api_url, headers=headers, json=payload, timeout=15)
    if put_resp.status_code in (200, 201):
        return True, f"Saved directly to GitHub ({GITHUB_REPO}/{GITHUB_FILE_PATH})!"
    return False, f"GitHub save failed ({put_resp.status_code}): {put_resp.text}"


@app.route("/", methods=["GET", "POST"])
def index():
    strains = load_strains(EXCEL_FILENAME)
    selected_strain_name = strains[0]["name"] if strains else ""
    current_od_input = ""
    calc = None
    error = None
    save_status = None
    save_ok = False

    if request.method == "POST":
        selected_strain_name = request.form.get("strain", "").strip()
        current_od_input = request.form.get("current_od", "").strip()

        try:
            current_od = float(current_od_input)
            strain_obj = next((s for s in strains if s["name"] == selected_strain_name), None)
            if not strain_obj:
                raise ValueError("Please select a valid bacterial strain.")

            # Calculate protocol and immediately append row to Excel & push to GitHub
            calc = calculate_protocol(strain_obj, current_od)
            updated_bytes = append_result_to_workbook(calc, EXCEL_FILENAME)
            save_ok, save_status = push_excel_to_github(
                updated_bytes,
                f"Log {calc['bacteria']} (OD={calc['current_od']}) on {calc['date']}",
            )
        except ValueError as exc:
            error = str(exc)
        except Exception as exc:
            error = f"Unexpected error: {exc}"

    return render_template(
        "index.html",
        strains=strains,
        selected_strain_name=selected_strain_name,
        current_od_input=current_od_input,
        calc=calc,
        error=error,
        save_status=save_status,
        save_ok=save_ok,
        today=date.today().isoformat(),
    )


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)
