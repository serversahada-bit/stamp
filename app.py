# app.py
import os, uuid, time
from flask import Flask, render_template, request, redirect, url_for, flash, send_file, session
import pandas as pd

import engine as eng

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TMP_DIR = os.path.join(BASE_DIR, "tmp")
os.makedirs(TMP_DIR, exist_ok=True)

app = Flask(__name__)
app.secret_key = "change-this-secret-arga"


# -------------------------
# Helpers
# -------------------------
def job_id():
    if "job_id" not in session:
        session["job_id"] = uuid.uuid4().hex
    return session["job_id"]

def p_job(name: str):
    return os.path.join(TMP_DIR, f"{job_id()}_{name}")

def save_df_csv(df: pd.DataFrame, path: str):
    df.to_csv(path, index=False, encoding="utf-8")

def load_df_csv(path: str) -> pd.DataFrame:
    return pd.read_csv(path, dtype=str, keep_default_na=False)

def build_ctx():
    order_path = session.get("order_path")
    report_path = session.get("report_path")
    out_pdf_path = session.get("out_pdf_path")
    preview_pdf_path = session.get("preview_pdf_path")

    # order
    cols = []
    total_orders = 0
    if order_path and os.path.isfile(order_path):
        try:
            odf = load_df_csv(order_path)
            cols = list(odf.columns)
            total_orders = len(odf)
        except Exception:
            cols, total_orders = [], 0

    # report
    rows = []
    matched = 0
    not_matched = 0
    total = 0
    if report_path and os.path.isfile(report_path):
        try:
            rdf = pd.read_csv(report_path, dtype=str, keep_default_na=False)
            total = len(rdf)
            if "status" in rdf.columns:
                matched = int((rdf["status"] == "MATCHED").sum())
                not_matched = int((rdf["status"] == "NOT_MATCHED").sum())
            rows = rdf.tail(200).to_dict(orient="records")
        except Exception:
            rows, matched, not_matched, total = [], 0, 0, 0

    return dict(
        title="A6 Resi Generator",
        cols=cols,
        total_orders=total_orders,

        preview_ready=bool(preview_pdf_path and os.path.isfile(preview_pdf_path)),
        report_ready=bool(report_path and os.path.isfile(report_path)),
        out_ready=bool(out_pdf_path and os.path.isfile(out_pdf_path)),

        rows=rows,
        total=total,
        matched=matched,
        not_matched=not_matched,
    )


def _read_common_process_inputs(df: pd.DataFrame):
    col_resi = request.form.get("col_resi", "")
    col_nama = request.form.get("col_nama", "")
    col_telp = request.form.get("col_telp", "")
    match_mode = request.form.get("match_mode", "Auto (Resi → Telp → Nama)")

    try:
        max_pages = int(request.form.get("max_pages", "200") or 200)
    except Exception:
        max_pages = 200

    try:
        zoom = float(request.form.get("zoom", "3.5") or 3.5)
    except Exception:
        zoom = 3.5

    try:
        max_produk = int(request.form.get("max_produk", "6") or 6)
    except Exception:
        max_produk = 6

    if col_resi not in df.columns or col_nama not in df.columns or col_telp not in df.columns:
        raise ValueError("Mapping kolom tidak valid. Pastikan pilih dari dropdown.")

    pdfs = request.files.getlist("pdf_files")
    if not pdfs or not any(p.filename for p in pdfs):
        raise ValueError("Upload minimal 1 PDF.")

    pdf_items = []
    for p in pdfs:
        if not p.filename:
            continue
        pdf_items.append((p.filename, p.read()))

    return col_resi, col_nama, col_telp, match_mode, max_pages, zoom, max_produk, pdf_items


# -------------------------
# Routes
# -------------------------
@app.get("/")
def home():
    return redirect(url_for("app_page"))

@app.get("/app")
def app_page():
    return render_template("app.html", **build_ctx())


# -------------------------
# Load Order
# -------------------------
@app.post("/load_order")
def load_order():
    # reset saat load order
    session.pop("report_path", None)
    session.pop("out_pdf_path", None)
    session.pop("preview_pdf_path", None)

    source = request.form.get("order_source", "upload")

    try:
        if source == "gsheet":
            url = (request.form.get("order_gsheet_url") or "").strip()
            if not url:
                flash("Link Google Sheets order kosong.", "error")
                return redirect(url_for("app_page") + "#generate")
            df = eng.fetch_gsheet_df(url)
        else:
            f = request.files.get("order_file")
            if not f or not f.filename:
                flash("Upload file order dulu.", "error")
                return redirect(url_for("app_page") + "#generate")
            df = eng.read_uploaded_table_bytes(f.filename, f.read())

        df = df.dropna(how="all").reset_index(drop=True)
        if len(df) == 0:
            flash("Data order kosong.", "error")
            return redirect(url_for("app_page") + "#generate")

        path = p_job("order.csv")
        save_df_csv(df, path)
        session["order_path"] = path

        flash(f"Order loaded: {len(df)} baris.", "ok")
        return redirect(url_for("app_page") + "#generate")

    except Exception as e:
        flash(f"Gagal load order: {e}", "error")
        return redirect(url_for("app_page") + "#generate")


# -------------------------
# Preview PDF (inline) - ini akan menampilkan output yang sudah di-stamp
# -------------------------
@app.get("/preview_pdf")
def preview_pdf():
    pth = session.get("preview_pdf_path")
    if not pth or not os.path.isfile(pth):
        return ("", 404)
    return send_file(pth, mimetype="application/pdf", as_attachment=False)


# -------------------------
# Generate Output -> langsung tampil preview STAMP
# -------------------------
@app.post("/process")
def process():
    order_path = session.get("order_path")
    if not order_path or not os.path.isfile(order_path):
        flash("Load data order dulu.", "error")
        return redirect(url_for("app_page") + "#generate")

    df = load_df_csv(order_path)

    # reset sebelum generate baru
    session.pop("report_path", None)
    session.pop("out_pdf_path", None)
    session.pop("preview_pdf_path", None)

    try:
        col_resi, col_nama, col_telp, match_mode, max_pages, zoom, max_produk, pdf_items = _read_common_process_inputs(df)

        # indexes
        resi_index, phone_index, name_index = eng.build_lookup_indexes(df, col_resi, col_nama, col_telp)

        # match
        results_df, debug_df, matched_items, page_total = eng.match_pdfs(
            df=df,
            pdf_file_items=pdf_items,
            col_resi=col_resi,
            col_nama=col_nama,
            col_telp=col_telp,
            match_mode=match_mode,
            max_pages=max_pages,
            resi_index=resi_index,
            phone_index=phone_index,
            name_index=name_index,
            debug_collect=False,
            debug_limit=0
        )

        import fitz
        from collections import defaultdict

        # open pdf docs
        docs = {}
        for fname, b in pdf_items:
            try:
                docs[fname] = fitz.open(stream=b, filetype="pdf")
            except Exception:
                docs[fname] = None

        groups = defaultdict(list)
        for it in matched_items:
            groups[it["resi"]].append(it)

        export_pages = []
        for resi_key in sorted(groups.keys()):
            for it in sorted(groups[resi_key], key=lambda x: (x["pdf_file"], x["page0"], x["found_order"])):
                doc = docs.get(it["pdf_file"])
                if not doc:
                    continue

                png = eng.pdf_page_to_png_bytes(doc, it["page0"], zoom=zoom)
                row = df.iloc[int(it["matched_idx"])]

                # Master rules sudah dihapus: ambil dari row langsung
                produk_lines = eng.build_product_lines_from_row(row, max_items=max_produk)

                export_pages.append({"png_bytes": png, "produk": produk_lines, "resi": it["resi"]})

        for d in docs.values():
            try:
                if d:
                    d.close()
            except Exception:
                pass

        # save report always
        report_path = p_job("report.csv")
        results_df.to_csv(report_path, index=False, encoding="utf-8")
        session["report_path"] = report_path

        if not export_pages:
            flash("0 MATCHED. PDF kemungkinan scan gambar (butuh OCR) atau resi tidak cocok.", "error")
            return redirect(url_for("app_page") + "#report")

        # export final pdf
        logo_bytes = eng.load_scale_logo_bytes()
        out_pdf_bytes = eng.export_pdf_a6_style_produk(export_pages, logo_bytes)

        out_pdf_path = p_job("output.pdf")
        with open(out_pdf_path, "wb") as f:
            f.write(out_pdf_bytes)

        session["out_pdf_path"] = out_pdf_path

        # ✅ INI YANG KAMU MAU:
        # setelah generate output, preview langsung pakai file output itu
        session["preview_pdf_path"] = out_pdf_path

        flash(f"Sukses: total scan {page_total} halaman, output {len(export_pages)} halaman A6. Preview tampil di kanan.", "ok")
        return redirect(url_for("app_page") + "#preview")

    except Exception as e:
        flash(f"Gagal proses: {e}", "error")
        return redirect(url_for("app_page") + "#generate")


@app.get("/download")
def download():
    out_pdf_path = session.get("out_pdf_path")
    if not out_pdf_path or not os.path.isfile(out_pdf_path):
        flash("Output PDF belum ada.", "error")
        return redirect(url_for("app_page") + "#generate")

    import datetime
    jakarta_tz = datetime.timezone(datetime.timedelta(hours=7))
    ts = datetime.datetime.now(jakarta_tz).strftime('%Y%m%d_%H%M%S')
    return send_file(
        out_pdf_path,
        as_attachment=True,
        download_name=f"A6_STAMP_{ts}.pdf"
    )


@app.get("/reset")
def reset():
    for k in ["order_path", "report_path", "out_pdf_path", "preview_pdf_path", "master_path"]:
        session.pop(k, None)
    flash("Reset OK.", "ok")
    return redirect(url_for("app_page") + "#generate")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5001, debug=True)