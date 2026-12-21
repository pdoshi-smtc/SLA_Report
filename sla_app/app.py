"""SLA Report web app - run with:  python app.py  then open http://127.0.0.1:5000"""
import io
import secrets
from datetime import date, datetime
from pathlib import Path

import openpyxl
from flask import Flask, flash, redirect, render_template, request, send_file, url_for

from sla import apply, comments, config, downtime, fill, output, rolling, store, weeks
from sla.downtime import Incident
from sla.hours import column_hours
from sla.weeks import WeekNotFound


def fmt_hours(v) -> str:
    if v is None:
        return ""
    return f"{v:.4f}".rstrip("0").rstrip(".") or "0"


def iso_date(text) -> str:
    """Any accepted date text -> YYYY-MM-DD for <input type="date">; '' if not a date."""
    try:
        return weeks.parse_mdy(text).isoformat() if text else ""
    except WeekNotFound:
        return ""


def fmt_pct(v) -> str:
    return f"{v * 100:.4f}%"


def create_app(master: Path = config.MASTER_PATH, source: Path = config.SOURCE_XLSM,
               backups: Path = config.BACKUP_DIR, today=date.today) -> Flask:
    app = Flask(__name__)
    app.secret_key = secrets.token_hex(16)
    app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024  # uploads
    store.init_master(source, master)

    def refresh(wb, rolling_until=None):
        """Weeks up to today count as entered (blank = 0 h); later weeks stay blank. Then
        rebuild Month/Qtr/Year and Rolling, and refresh every downtime cell's comment."""
        fill.fill_to_today(wb, today())
        rolling.rebuild_rolling(wb, max(today(), rolling_until or today()))
        comments.apply_comments(wb)

    _wb = store.load(master)
    refresh(_wb)
    store.save(_wb, master, backups)
    del _wb
    app.jinja_env.filters["hours"] = fmt_hours
    app.jinja_env.filters["pct"] = fmt_pct
    app.jinja_env.filters["iso_date"] = iso_date
    app.jinja_env.globals.update(rag=output.rag, sc_groups=config.SC_GROUPS,
                                 av_inputs=config.AV_INPUT_ROWS, av_group_sources=config.AV_GROUP_SOURCES)

    def save(wb) -> bool:
        try:
            store.save(wb, master, backups)
            return True
        except store.MasterLockedError as exc:
            flash(str(exc), "error")
            return False

    def resolve(wb, args):
        """Week selector -> WeekCol (adds columns in memory if the week is past the last one)."""
        ws = wb[config.SC["week"]]
        if args.get("mode") == "date":
            return weeks.resolve_date(ws, args.get("date", ""), wb=wb)
        try:
            week, year = int(args.get("week", "")), int(args.get("year", ""))
        except ValueError:
            raise WeekNotFound("Enter a week number and a year.") from None
        return weeks.resolve_week(ws, week, year, wb=wb)

    @app.get("/")
    def index():
        return redirect(url_for("week_page"))

    # ---------------- Enter Week Data ----------------
    @app.get("/week")
    def week_page():
        wb = store.load(master)
        args = request.args
        if not args.get("mode"):
            # Open on the most recent week that has ended, showing what is saved for it.
            done = [wc for wc in weeks.week_columns(wb[config.SC["week"]]) if wc.end <= today()]
            if done:
                args = {"mode": "date", "date": done[-1].end.isoformat()}
        ctx = {"args": args, "wc": None, "values": None, "has_data": False, "today_year": today().year}
        if args.get("mode"):
            try:
                wc = resolve(wb, args)
                values = fill.read_week(wb, wc.col)
                has_data = any(v is not None for part in values.values() for v in part.values())
                logged = apply.incidents_in_week(downtime.read_incidents(wb[config.DOWNTIME_SHEET]), wc.end)
                ctx.update(wc=wc, values=values, has_data=has_data,
                           logged=[(i, apply.contributions(i)) for i in logged])
            except WeekNotFound as exc:
                flash(str(exc), "error")
        return render_template("week.html", **ctx)

    @app.post("/week")
    def week_save():
        form = request.form
        wb = store.load(master)
        try:
            end = date.fromisoformat(form.get("end", ""))
            wc = weeks.ensure_week(wb, end)
            max_h = column_hours(wb[config.SC["week"]], wc.col)
            sc = fill.parse_hours(form, "sc", config.SC_ROWS, max_h)
            av = fill.parse_hours(form, "av", list(config.AV_INPUT_ROWS), max_h)
        except (ValueError, WeekNotFound) as exc:
            flash(str(exc), "error")
            return render_template("week.html", args={"mode": "date"}, today_year=today().year,
                                   wc=_wc_or_none(wb, form.get("end")), values=_form_values(form))
        fill.write_week(wb, wc.col, sc, av)
        refresh(wb)
        if save(wb):
            flash(f"Saved week {wc.week} (ending {wc.end:%m-%d-%Y}). Month, Qtr, Year and Rolling updated.",
                  "success")
        return redirect(url_for("week_page", mode="date", date=wc.end.isoformat()))

    # ---------------- Downtime Entries ----------------
    def incident_from_form(form) -> Incident:
        try:
            d = date.fromisoformat(form.get("date", ""))
        except ValueError:
            raise ValueError("Enter the incident date.") from None
        impact = ", ".join(form.getlist("impact"))
        if not impact:
            raise ValueError("Choose at least one Service Impact.")
        try:
            duration = float(form.get("duration", ""))
        except ValueError:
            duration = -1
        if duration <= 0:
            raise ValueError("Duration must be a number of hours greater than 0.")
        return Incident(date=d, title=form.get("title", "").strip(), impact=impact,
                        services=", ".join(form.getlist("services")), ticket=form.get("ticket", "").strip(),
                        priority=form.get("priority", ""), duration=duration,
                        culpable=form.get("culpable", "").strip())

    @app.get("/downtime")
    def downtime_page():
        wb = store.load(master)
        incs = downtime.read_incidents(wb[config.DOWNTIME_SHEET])
        edit_row = request.args.get("edit", type=int)
        editing = next((i for i in incs if i.row == edit_row), None)
        culprits = sorted({i.culpable for i in incs if i.culpable})
        has_services = downtime.row_has_services(wb[config.DOWNTIME_SHEET], editing.row) if editing else True
        return render_template("downtime.html", incidents=sorted(incs, key=lambda i: i.date, reverse=True),
                               editing=editing, culprits=culprits, has_services=has_services, impacts=downtime.IMPACT_OPTIONS,
                               priorities=downtime.PRIORITIES, services=downtime.SERVICES,
                               clean=downtime.clean_text)

    def _change_log(action):
        """Run an incident change, move its hours in/out of the week, rebuild and save."""
        wb = store.load(master)
        try:
            msg = action(wb, wb[config.DOWNTIME_SHEET])
        except ValueError as exc:
            flash(str(exc), "error")
            return redirect(request.referrer or url_for("downtime_page"))
        refresh(wb)
        if save(wb):
            flash(msg, "success")
        return redirect(url_for("downtime_page"))

    def _existing(ws, row):
        inc = next((i for i in downtime.read_incidents(ws) if i.row == row), None)
        if inc is None:
            raise ValueError("That incident no longer exists. Reload the page.")
        return inc

    @app.post("/downtime")
    def downtime_add():
        def act(wb, ws):
            inc = incident_from_form(request.form)
            downtime.add_incident(ws, inc)
            apply.apply_incident(wb, inc, +1)
            wk = apply.week_end_for(inc.date)
            return (f"Incident logged in Downtime Entries. Its hours were added to the week ending "
                    f"{wk:%m-%d-%Y} and Month, Qtr, Year and Rolling 12 Months were updated.")
        return _change_log(act)

    @app.post("/downtime/<int:row>/edit")
    def downtime_edit(row):
        def act(wb, ws):
            old, new = _existing(ws, row), incident_from_form(request.form)
            downtime.update_incident(ws, row, new)
            apply.apply_incident(wb, old, -1)
            apply.apply_incident(wb, new, +1)
            return "Incident updated and the week's hours adjusted."
        return _change_log(act)

    @app.post("/downtime/<int:row>/delete")
    def downtime_delete(row):
        def act(wb, ws):
            old = _existing(ws, row)
            downtime.delete_incident(ws, row)
            apply.apply_incident(wb, old, -1)
            return "Incident deleted and its hours taken out of that week."
        return _change_log(act)

    @app.post("/downtime/rebuild")
    def downtime_rebuild():
        def act(wb, ws):
            n = apply.rebuild_from_log(wb, today())
            total = len(downtime.read_incidents(ws))
            return (f"Rebuilt from all {total} incident(s) in Downtime Entries: {n} put into their weeks, "
                    f"{total - n} dated before {config.COVERAGE_START:%m-%d-%Y} (no week column) counted in "
                    "Rolling 12 Months only. Month, Qtr, Year and Rolling 12 Months updated.")
        return _change_log(act)

    # ---------------- SLA Output ----------------
    @app.route("/output", methods=["GET", "POST"])
    def output_page():
        data = request.form if request.method == "POST" else request.args
        if request.method == "GET" and not data.get("mode"):
            # Reopen whatever week/date was last generated, instead of an empty form.
            last = output.last_output_date(store.load(master))
            if last is not None:
                data = {"mode": "date", "date": last.isoformat()}
        ctx = {"args": data, "out": None, "today_year": today().year}
        if data.get("mode"):
            wb = store.load(master)
            try:
                wc = resolve(wb, data)
                # Reporting a week that ends after today: Rolling must cover that week too,
                # otherwise its blank (future) column would read as 100%.
                refresh(wb, rolling_until=wc.end)
                out = output.compute_output(wb, wc.end)
                ctx["out"] = out
                if request.method == "POST":
                    output.write_output_sheet(wb, out, data.get("notes_av", ""), data.get("notes_sc", ""))
                    if save(wb):
                        flash(f"SLA Output for week {out.week_no} saved into the workbook.", "success")
            except WeekNotFound as exc:
                flash(str(exc), "error")
        return render_template("output.html", **ctx)

    # ---------------- Workbook: upload a replacement master ----------------
    @app.get("/workbook")
    def workbook_page():
        return render_template("workbook.html")

    @app.post("/workbook/upload")
    def workbook_upload():
        f = request.files.get("file")
        name = (f.filename or "") if f else ""
        if not name.lower().endswith((".xlsx", ".xlsm")):
            flash("Upload an Excel file (.xlsx or .xlsm).", "error")
            return redirect(url_for("workbook_page"))
        try:
            wb = openpyxl.load_workbook(io.BytesIO(f.read()), keep_vba=False)
        except Exception:  # openpyxl raises several types for damaged files
            flash(f"'{name}' could not be opened as an Excel workbook.", "error")
            return redirect(url_for("workbook_page"))
        missing = store.missing_sheets(wb)
        if missing:
            flash("That workbook is missing sheet(s): " + ", ".join(m.strip() for m in missing)
                  + ". Nothing was changed.", "error")
            return redirect(url_for("workbook_page"))
        try:
            store.prepare_workbook(wb)
            refresh(wb)
        except (ValueError, WeekNotFound) as exc:
            flash(f"That workbook could not be used: {exc}. Nothing was changed.", "error")
            return redirect(url_for("workbook_page"))
        if save(wb):
            flash(f"Workbook uploaded from '{name}'. The previous master was backed up.", "success")
        return redirect(url_for("workbook_page"))

    @app.get("/download")
    def download():
        return send_file(master, as_attachment=True, download_name=f"SLA_Report_{today():%Y-%m-%d}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    return app


def _wc_or_none(wb, end_text):
    try:
        return weeks.ensure_week(wb, date.fromisoformat(end_text or ""))
    except (ValueError, WeekNotFound):
        return None


def _form_values(form) -> dict:
    """Echo what the user typed back into the form after a validation error."""
    return {"sc": {r: form.get(f"sc_{r}", "") for r in config.SC_ROWS},
            "av": {r: form.get(f"av_{r}", "") for r in config.AV_ROWS}}


if __name__ == "__main__":
    create_app().run(host="127.0.0.1", port=5000, debug=False)
