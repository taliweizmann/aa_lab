import base64
import os
import requests
from flask import Flask, Response, render_template, request
from dilution_logic import (
    EXCEL_FILENAME,
    append_result_to_workbook,
    calculate_protocol,
    load_strains,
)

app = Flask(__name__)

# Optional GitHub sync settings (configured via Render Environment Variables)
GITHUB_TOKEN = os.environ.get("GITHUB_TOKEN", "").strip()
GITHUB_REPO = os.environ.get("GITHUB_REPO", "taliweizmann/aa_lab").strip()
GITHUB_BRANCH = os.environ.get("GITHUB_BRANCH", "main").strip()


def push_excel_to_github(file_bytes: bytes, commit_message: str) -> tuple[bool, str]:
    """Commit and push the updated BacteriaODCalibration.xlsx directly to GitHub."""
    if not GITHUB_TOKEN:
        return False, "GITHUB_TOKEN is not set on server (saved locally & ready for download)."

    api_url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/BacteriaODCalibration/{EXCEL_FILENAME}"
    headers = {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
    }

    # 1. Fetch current file SHA from GitHub
    get_resp = requests.get(api_url, headers=headers, params={"ref": GITHUB_BRANCH}, timeout=15)
    if get_resp.status_code != 200:
        return False, f"Could not fetch file SHA from GitHub ({get_resp.status_code})."

    sha = get_resp.json()["sha"]

    # 2. Upload updated Excel content
    payload = {
        "message": commit_message,
        "content": base64.b64encode(file_bytes).decode("ascii"),
        "sha": sha,
        "branch": GITHUB_BRANCH,
    }
    put_resp = requests.put(api_url, headers=headers, json=payload, timeout=15)
    if put_resp.status_code in (200, 201):
        return True, f"Saved directly to GitHub ({GITHUB_REPO}/{EXCEL_FILENAME})!"
    return False, f"GitHub update failed ({put_resp.status_code}): {put_resp.text}"


@app.route("/", methods=["GET", "POST"])
def index():
    strains = load_strains()
    strain_map = {s["name"]: s for s in strains}

    selected_strain = strains[0]["name"] if strains else ""
    current_od_str = ""
    calc = None
    error = None
    save_status = None

    if request.method == "POST":
        selected_strain = request.form.get("bacteria", "")
        current_od_str = request.form.get("current_od", "").strip()
        action = request.form.get("action", "calculate")

        try:
            if selected_strain not in strain_map:
                raise ValueError("Please select a valid bacterial strain.")
            current_od = float(current_od_str)
            calc = calculate_protocol(strain_map[selected_strain], current_od)

            if action == "save_excel":
                updated_bytes = append_result_to_workbook(calc)
                ok, msg = push_excel_to_github(
                    updated_bytes,
                    f"Log {calc['bacteria']} (OD={calc['current_od']}) on {calc['date']}",
                )
                save_status = {"ok": ok, "message": msg}

        except ValueError as exc:
            error = str(exc)

    return render_template(
        "index.html",
        strains=strains,
        selected_strain=selected_strain,
        current_od=current_od_str,
        calc=calc,
        error=error,
        save_status=save_status,
        github_connected=bool(GITHUB_TOKEN),
    )


@app.route("/download-excel")
def download_excel():
    """Download the current BacteriaODCalibration.xlsx file."""
    with open(EXCEL_FILENAME, "rb") as f:
        data = f.read()
    return Response(
        data,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={EXCEL_FILENAME}"},
    )


if __name__ == "__main__":
    app.run(debug=True, host="127.0.0.1", port=5000)
