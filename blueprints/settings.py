"""Routy pro běžné aplikační nastavení."""

from flask import Blueprint, flash, g, render_template, request, session

from performance_optimizations import invalidate_user_settings_cache
from services.settings_service import save_app_settings
from utils.logger import setup_logger

logger = setup_logger("settings_routes")

settings_bp = Blueprint("settings", __name__)


@settings_bp.route("/settings", methods=["GET", "POST"])
def settings_page():
    """Nastavení výchozí pracovní doby a základních údajů projektu."""
    if request.method == "POST":
        try:
            settings_to_save = session["settings"].copy()
            settings_to_save.update(
                {
                    "start_time": request.form["start_time"],
                    "end_time": request.form["end_time"],
                    "lunch_duration": float(request.form["lunch_duration"].replace(",", ".")),
                    "preferred_employee_name": request.form.get("preferred_employee_name", "").strip(),
                }
            )
            advance_options = [
                request.form.get("advance_option_1", "").strip(),
                request.form.get("advance_option_2", "").strip(),
            ]
            settings_to_save["advance_options"] = advance_options
            settings_to_save["project_info"] = {
                "name": request.form.get("project_name", "").strip(),
                "start_date": request.form.get("start_date", "").strip(),
                "end_date": request.form.get("end_date", "").strip(),
                "firma": request.form.get("firma", "").strip(),
                "mesto": request.form.get("mesto", "").strip(),
            }
            if not save_app_settings(settings_to_save):
                raise IOError("Nepodařilo se uložit nastavení.")
            session["settings"] = settings_to_save
            invalidate_user_settings_cache()
            write_ok = True
            try:
                zalohy_manager = getattr(g, "zalohy_manager", None)
                if zalohy_manager is not None:
                    write_ok = zalohy_manager.ulozit_nazvy_moznosti(advance_options)
            except Exception as exc:
                logger.error("Chyba při zápisu názvů možností záloh do Excelu: %s", exc, exc_info=True)
                write_ok = False
            if write_ok:
                flash("Nastavení bylo úspěšně uloženo.", "success")
            else:
                flash(
                    "Nastavení bylo uloženo, ale názvy možností záloh se nepodařilo zapsat do Excel souboru "
                    "(není založený ani vybraný turnus k úpravě).",
                    "warning",
                )
        except (ValueError, IOError) as exc:
            flash(str(exc), "error")

    return render_template("settings_page.html", settings=session.get("settings", {}))
