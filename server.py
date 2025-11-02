import os
import traceback
from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
import pandas as pd
import io
import requests

app = Flask(__name__)
CORS(app, resources={
    r"/api/*": {
        "origins": ["http://localhost:3000", "http://your-production-domain.com"],
        "methods": ["GET", "POST", "OPTIONS"],
        "allow_headers": ["Content-Type"]
    }
})

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_PATH = os.path.join(BASE_DIR, "data.csv")  # persisted dataset

# ---------- Helpers ----------
def save_dataframe(df):
    try:
        # Ensure directory exists
        os.makedirs(os.path.dirname(DATA_PATH), exist_ok=True)
        df.to_csv(DATA_PATH, index=False)
    except Exception as e:
        print(f"Error saving dataframe: {str(e)}")
        raise

def load_dataframe():
    if os.path.exists(DATA_PATH):
        try:
            return pd.read_csv(DATA_PATH)
        except pd.errors.EmptyDataError:
            return pd.DataFrame()
        except Exception as e:
            print(f"Error loading dataframe: {str(e)}")
            return pd.DataFrame()
    return pd.DataFrame()

def df_to_json_records(df, limit=None, offset=0):
    records = df.to_dict(orient="records")
    if limit is not None:
        return records[offset: offset + limit]
    return records[offset:]

# ---------- Routes ----------
@app.route("/")
def root():
    return jsonify({"status": "ok", "msg": "Kroger Dashboard backend running"})

@app.route("/api/data", methods=["GET"])
def api_data():
    """
    Returns: { data: [ ... ] }
    query params:
      - limit (int)
      - offset (int)
    """
    try:
        df = load_dataframe()
        if df.empty:
            return jsonify({"data": []})
        limit = request.args.get("limit", type=int)
        offset = request.args.get("offset", default=0, type=int)
        records = df_to_json_records(df, limit=limit, offset=offset)
        return jsonify({"data": records, "total_rows": len(df)})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": "server error", "detail": str(e)}), 500

@app.route("/api/columns", methods=["GET"])
def api_columns():
    try:
        df = load_dataframe()
        if df.empty:
            return jsonify({"columns": [], "types": {}})
        cols = list(df.columns)
        types = {c: str(df[c].dtype) for c in cols}
        return jsonify({"columns": cols, "types": types})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": "server error", "detail": str(e)}), 500

@app.route("/api/summary", methods=["GET"])
def api_summary():
    """
    Query params:
      - num_col (optional): column name to compute sum/avg
      - cat_col (optional): column name to count unique categories
    Returns { summary: { total_rows, sum, avg, unique_categories } }
    """
    try:
        df = load_dataframe()
        if df.empty:
            return jsonify({"summary": {"total_rows": 0}})
        total_rows = len(df)
        result = {"total_rows": total_rows}
        num_col = request.args.get("num_col")
        cat_col = request.args.get("cat_col")
        if num_col and num_col in df.columns:
            try:
                nums = pd.to_numeric(df[num_col], errors="coerce").fillna(0)
                result["sum"] = int(nums.sum())
                result["avg"] = int(nums.mean())
            except Exception:
                result["sum"] = 0
                result["avg"] = 0
        if cat_col and cat_col in df.columns:
            result["unique_categories"] = int(df[cat_col].nunique())
        return jsonify({"summary": result})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": "server error", "detail": str(e)}), 500

@app.route("/api/upload", methods=["POST"])
def api_upload():
    """
    Upload file (multipart/form-data, field name 'file').
    Accepts .csv or .xlsx/.xls
    Will replace backend data store with parsed file contents.
    """
    try:
        if "file" not in request.files:
            return jsonify({"error": "no file provided"}), 400
        f = request.files["file"]
        name = (f.filename or "").lower()
        if not name:
            return jsonify({"error": "file must have a filename"}), 400
        
        # Validate file extension
        allowed_extensions = {'.csv', '.xlsx', '.xls'}
        if not any(name.endswith(ext) for ext in allowed_extensions):
            return jsonify({"error": "unsupported file format"}), 400

        # Read into pandas
        if name.endswith(".csv"):
            # Read CSV with robust options
            s = f.read().decode("utf-8", errors="replace")
            df = pd.read_csv(io.StringIO(s))
        else:
            # Excel - read first sheet
            in_memory = io.BytesIO(f.read())
            df = pd.read_excel(in_memory, engine="openpyxl")

        # Save and respond
        save_dataframe(df)
        return jsonify({"status": "ok", "rows": len(df)})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": "failed to parse file", "detail": str(e)}), 400

@app.route("/api/fetch_external", methods=["POST"])
def api_fetch_external():
    """
    Body JSON: { url: "...", headers?: { ... } }
    Fetches an external JSON endpoint. If response is a list of objects,
    it is saved server-side as CSV. Returns a sample.
    """
    try:
        body = request.get_json() or {}
        url = body.get("url") or os.environ.get("EXTERNAL_API_URL")
        headers = body.get("headers") or {}
        if not url:
            return jsonify({"error": "no url provided"}), 400
        resp = requests.get(url, headers=headers, timeout=15)
        resp.raise_for_status()
        data = resp.json()
        # If it's a list of dicts, save as DataFrame
        if isinstance(data, list) and data and isinstance(data[0], dict):
            df = pd.DataFrame(data)
            save_dataframe(df)
            return jsonify({"status": "saved", "sample": data[:5]})
        return jsonify({"status": "fetched", "data_sample": data})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": "fetch failed", "detail": str(e)}), 500

@app.route("/api/download", methods=["GET"])
def api_download():
    """Download current stored CSV (if exists)"""
    if not os.path.exists(DATA_PATH):
        return jsonify({"error": "no data stored"}), 404
    return send_file(DATA_PATH, as_attachment=True, download_name="data.csv", mimetype="text/csv")

# ---------- Run ----------
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    # debug=True for local dev only; in production use gunicorn or similar
    app.run(host="0.0.0.0", port=port, debug=True)