from flask import Flask, request, jsonify
import subprocess, os, json, base64, tempfile, glob, shutil

app = Flask(__name__)

@app.route("/health")
def health():
    return "OK"

@app.route("/generate", methods=["POST"])
def generate():
    data = request.json

    work_dir = tempfile.mkdtemp(prefix="zwl_")
    excel_dir = os.path.join(work_dir, "excel")
    out_dir = os.path.join(work_dir, "output")
    os.makedirs(excel_dir)
    os.makedirs(out_dir)

    # Save Excel files
    for fname, b64 in data["files"].items():
        with open(os.path.join(excel_dir, fname), "wb") as f:
            f.write(base64.b64decode(b64))

    # Run pipeline script
    cmd = [
        "python3", "zwl_complete_pipeline.py",
        "--client", data["clientShort"],
        "--clientfull", data["clientFull"],
        "--year", data["year"],
        "--folder", excel_dir,
        "--date", data["assessmentDate"],
        "--report_no", data["reportNumber"],
        "--site_desc", data["siteDesc"],
        "--outdir", out_dir
    ]

    result = subprocess.run(cmd, capture_output=True, text=True)

    if result.returncode != 0:
        return jsonify({"error": result.stderr[-1000:]}), 500

    # Find generated docx
    files = glob.glob(os.path.join(out_dir, "*.docx"))
    if not files:
        return jsonify({"error": "No docx generated"}), 500

    with open(files[0], "rb") as f:
        docx_b64 = base64.b64encode(f.read()).decode()

    # Read calculated JSON if exists
    calcs = {}
    json_path = os.path.join(out_dir, "zwl_data.json")
    if os.path.exists(json_path):
        with open(json_path) as f:
            calcs = json.load(f).get("calcs", {})

    shutil.rmtree(work_dir, ignore_errors=True)

    return jsonify({
        "docxBase64": docx_b64,
        "fileName": os.path.basename(files[0]),
        "calcs": calcs
    })

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
