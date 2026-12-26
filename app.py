from engine.core import paths
import base64
import time
from datetime import datetime
from flask import has_request_context, Flask, render_template, request, redirect, url_for, send_file, abort
import os
import filecmp
import shutil
import tempfile
import json
import pymupdf as fitz
import io
import re
import sys
import stat
import socket
import subprocess
import pandas as pd
from werkzeug.utils import secure_filename
from werkzeug.exceptions import HTTPException, InternalServerError
from urllib.parse import urlencode, urlsplit
from engine.label_shuffler.pdf_engine import process_and_shuffle_pdf
from engine.packing_sheets.matrix_engine import (scan_excel_tabs, generate_tab_map, generate_all_outputs, convert_legacy_excel_to_xlsx,
                                                 job_groups, find_shared_job_numbers)
from engine.core.core_math import job_series, JOB_NUMBER, unused_name, clean_file_name, close_if_open_elsewhere, save_if_open_elsewhere, clean_store_name, NOT_STORE_TABS, read_divider_barcodes, \
    free_name
from engine.packing_sheets.subgroup_engine import execute_subgroups, SubgroupValidationError
from engine.packing_labels.packing_label_generator import (_address_key, parse_packing_data, generate_packing_labels, PackCheckError, _norm, MAPPABLE_FIELDS,
                                     group_issues, issue_text, _row_ranges,
                                     detect_columns, header_columns, similar_addresses, cell_preview, label_title)
from openpyxl.utils.cell import column_index_from_string, get_column_letter
from engine.addresses.address_book import AddressBook, AddressBookError
from engine.addresses.address_import import build_review, apply_review, all_label_maps, ImportProblem
from engine.addresses.address_match import suggestions as closest_addresses
from engine.courier.packing_specs import SpecStore, parse_formula, likely_meant, FORMULA_PREFIXES, FORMULA_LABELS, FORMULA_EXAMPLES, ITEM_TYPES
from engine.courier.courier_import import read_allocation, scan_columns, mapping_fields, reference_in_sheets, PACK_FIELD, \
    FIELD_NAMES as IMPORT_FIELD_NAMES
from engine.addresses import address_reference
from engine.cut_stack.impose import (ImposeError, SHEETS as CUT_SHEETS, GAP_MM as CUT_GAP, MAX_PER_SHEET as CUT_MAX,
                                     MM as CUT_MM, layouts as cut_layouts, impose as cut_impose, page_size,
                                     preview_png as cut_preview, describe as cut_describe)
from engine.acr_labels.acr_labels import AcrError, read_acr, generate_acr_labels, acr_tabs, qty_text
from engine.addresses.collectors import (KYLE_COLOUR, PALETTE, PALLET_PALETTE, STANDARD, CLIENT_COLOUR, RESERVED, name_key,
                                         label_text as collector_label)
from engine.core import data_transfer
from engine.addresses.address_book import one_line as address_one_line
from engine.packing_labels.label_stitcher import (read_courier_csv, courier_csv_names, address_changes, plan_stitch, render_stitch, match_session, packing_slots, StitchError, render_label,
                                                 pack_services, csv_kind)
import threading
from collections import Counter
import secrets
from engine.courier.courier_export import (collect_summary, pallet_summary, unique_codes, build_consignments, detect_series, write_label_map, one_line, DEFAULT_FIXED,
                            write_courier_csv, open360_item_references, clean_export, load_export_defaults,
                            save_export_defaults, EXPORT_DEFAULTS, open360_items, write_open360_csv,
                            source_destinations, sendable, fill_store_names, bulk_entries, bulk_item_references,
                            EDITABLE_FIELDS, load_service_usage, service_options, record_service_usage,
                            write_csv_recipe, csv_from_recipe, RECIPE_SUFFIX, CSV_KINDS)
from engine.courier.courier_services import ServiceStore, ServiceError, LOGO_MAX_BYTES, LOGO_DIR_NAME, LEGACY_LOGO_DIR_NAME, REGION_FILTERS
import openpyxl
from engine.core import app_log, project_record, log_view, progress, env_file
from engine.packing_labels.horizontal_distribution import read_horizontal, read_signature_file
from engine.packing_labels.horizontal_labels import generate_horizontal_labels
import logging





BASE_DIR = paths.BASE_DIR  # the app folder (next to the .exe when built)
env_file.load(os.path.join(BASE_DIR, '.env'))  # this computer's settings (env_file.py), before anything reads them

        

app_log.setup(BASE_DIR)  # terminal + logs/warehouse.log (app_log.py)
LOG_DIR = app_log.log_dir(BASE_DIR)  # read back by the Logs page (log_view.py)
log_pack, log_stitch, log_book = app_log.get('packing'), app_log.get('stitch'), app_log.get('book')
log_specs = app_log.get('specs')
log_import = app_log.get('import')
log_sheets, log_subgroup, log_shuffler = app_log.get('sheets'), app_log.get('subgroup'), app_log.get('shuffler')
log_app = app_log.get('app')  # anything that failed without its own handling (_failed)
log_cut, log_acr = app_log.get('cutstack'), app_log.get('acr')
# The matching page's "finished yet?" checks and label pictures aren't worth a terminal line each
logging.getLogger('werkzeug').addFilter(lambda r: not re.search(r'"GET /stitch/[^ ]*/(status|label/)', r.getMessage()))

PROJECTS_FOLDER = os.path.join(BASE_DIR, 'projects')
SERVICE_USAGE_FILE = os.path.join(BASE_DIR, 'data', 'service_code_usage.json')
EXPORT_FILE = os.path.join(BASE_DIR, 'data', 'export_details.json')  # OpenFreight export details: saved defaults
ADDRESS_BOOK = AddressBook(os.path.join(BASE_DIR, 'data', 'address_book.db'))
SPEC_STORE = SpecStore(os.path.join(BASE_DIR, 'data', 'packing_specs.json'))
# Courier services and their groups' logos (the logo Stitch Labels puts on each label)
SERVICE_STORE = ServiceStore(os.path.join(BASE_DIR, 'data', 'courier_services.json'), os.path.join(BASE_DIR, 'data', LOGO_DIR_NAME),
                             legacy_dir=os.path.join(BASE_DIR, 'data', LEGACY_LOGO_DIR_NAME))
os.makedirs(PROJECTS_FOLDER, exist_ok=True)
temp_dir = os.path.join(BASE_DIR, 'temp_pdf_engine')
os.makedirs(temp_dir, exist_ok=True)

def force_delete_upload(file_path):
    """Deletes an abandoned upload, closing it in Excel first (unsaved edits there are discarded)."""
    try:
        close_if_open_elsewhere(file_path)
    except Exception as e:
        print(f"[WARNING] Could not check Excel for {file_path}: {e}")
    for _ in range(10):  # Excel can hold the lock for a moment after closing
        try:
            os.remove(file_path)
            break
        except FileNotFoundError:
            break
        except OSError:
            time.sleep(0.3)
    else:
        print(f"[WARNING] Could not delete {file_path}; the startup cleanup will retry.")
    lock_file = os.path.join(os.path.dirname(file_path), "~$" + os.path.basename(file_path))
    try:
        os.remove(lock_file)
    except OSError:
        pass


def is_abandoned_project(folder_path):
    """Nothing was ever generated here: the folder holds only spreadsheets (the uploaded input).
    Every real project has a generated .pdf or .json next to them."""
    files = [f for f in os.listdir(folder_path) if not f.startswith('~$')]
    return all(f.lower().endswith(('.xlsx', '.xls')) and os.path.isfile(os.path.join(folder_path, f)) for f in files)


def force_delete_project(folder_path):
    for f in os.listdir(folder_path):
        if not f.startswith('~$'):
            force_delete_upload(os.path.join(folder_path, f))
    shutil.rmtree(folder_path, ignore_errors=True)


# --- 7-DAY AUTO CLEANUP function---
def clean_old_projects():
    """Deletes any project folder older than 7 days on system boot."""
    if not os.path.exists(PROJECTS_FOLDER):
        return
        
    current_time = time.time()
    seven_days_in_seconds = 7 * 24 * 60 * 60  # 7 days in seconds
    
    for folder_name in os.listdir(PROJECTS_FOLDER):
        folder_path = os.path.join(PROJECTS_FOLDER, folder_name)
        
        if os.path.isdir(folder_path):
            creation_time = os.path.getctime(folder_path)
            if (current_time - creation_time) > 24 * 60 * 60 and is_abandoned_project(folder_path):
                force_delete_project(folder_path)
                print(f"Cleaned up abandoned project: {folder_name}")
            elif (current_time - creation_time) > seven_days_in_seconds:
                try:
                    shutil.rmtree(folder_path, ignore_errors=True)
                    print(f"Cleaned up old project: {folder_name}")
                except Exception as e:
                    print(f"Could not delete {folder_name}: {e}")
        elif folder_name.lower().endswith(('.xlsx', '.xls')) and not folder_name.startswith('~$'):
            if (current_time - os.path.getmtime(folder_path)) > 24 * 60 * 60:
                force_delete_upload(folder_path)
                print(f"Cleaned up abandoned upload: {folder_name}")
        elif folder_name.startswith('cutstack_') and folder_name.lower().endswith('.pdf'):
            # A PDF uploaded to Cut & Stack and never imposed (an imposed one moves into its project)
            if (current_time - os.path.getmtime(folder_path)) > 24 * 60 * 60:
                try:
                    os.remove(folder_path)
                    print(f"Cleaned up abandoned upload: {folder_name}")
                except OSError:
                    pass

app = Flask(__name__,
            template_folder=os.path.join(BASE_DIR, 'templates'),
            static_folder=os.path.join(BASE_DIR, 'static'))
app.config['UPLOAD_FOLDER'] = PROJECTS_FOLDER
app.config['TEMP_FOLDER'] = temp_dir
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['TEMP_FOLDER'], exist_ok=True)
# Uploads are Excel files and courier label PDFs: anything far bigger is a mistake (or an attack), refused early
app.config['MAX_CONTENT_LENGTH'] = int(os.environ.get('WAREHOUSE_MAX_UPLOAD_MB', '500')) * 1024 * 1024

def _help_url(url):
    """WAREHOUSE_HELP_URL from .env: only a web address becomes the nav's Help link. One written without its
    https:// ('www.example.com/help', 'help.example.com') gets it; anything else (a file path, javascript:) is left out."""
    url = str(url or '').strip().strip('<>').strip()
    if url and not re.match(r'[a-z][a-z0-9+.-]*:', url, re.I) and re.match(r'[\w-]+(\.[\w-]+)+(/|$)', url):
        url = f"https://{url}"
    return url if re.match(r'https?://[^\s"<>]+$', url, re.I) else ''


HELP_URL = _help_url(os.environ.get('WAREHOUSE_HELP_URL'))
# Said once at start (terminal and Logs page): whether the Help link is on, and why not. Never the address itself
if HELP_URL:
    log_app.info("Help link: on (WAREHOUSE_HELP_URL)")
elif os.environ.get('WAREHOUSE_HELP_URL', '').strip():
    log_app.warning("Help link: off - WAREHOUSE_HELP_URL in .env isn't a web address (it needs to look like "
                    "https://example.com/help)")
else:
    log_app.info("Help link: off - no WAREHOUSE_HELP_URL in %s (one line: WAREHOUSE_HELP_URL=https://…)",
                 os.path.join(BASE_DIR, '.env') if os.path.exists(os.path.join(BASE_DIR, '.env')) else
                 f"the environment, and there's no .env file in {BASE_DIR}")


@app.context_processor
def nav_settings():
    """What the nav bar on every page needs: the Help link (none when .env doesn't set one)."""
    return {'help_url': HELP_URL}


# Routes that do something (every POST, and the GET links that open a file in Windows). Any web page open in the
# same browser could otherwise make the browser call them on 127.0.0.1 (cross-site request forgery).
ACTION_GETS = {'open_local_file', 'open_upload_file', 'stitch_page'}  # stitch_page: ?run= picks the run


def script_json(value):
    """JSON safe to put inside a <script> tag: '<', '>' and '&' escaped, so a folder or file name holding
    '</script>' can't end the tag and run as code. JSON.parse reads it back unchanged."""
    return json.dumps(value).replace('<', '\\u003c').replace('>', '\\u003e').replace('&', '\\u0026')


@app.before_request
def same_origin_only():
    """Refuses actions started by another website. Browsers say where a request comes from (Sec-Fetch-Site, else
    Origin); this app's own pages are same-origin, typing a URL or a bookmark is 'none'."""
    if request.method != 'POST' and request.endpoint not in ACTION_GETS:
        return None
    site = request.headers.get('Sec-Fetch-Site')
    if site in ('cross-site', 'same-site'):
        return 'Refused: this request came from another website.', 403
    origin = request.headers.get('Origin')
    if not site and origin and origin != 'null' and origin.split('://', 1)[-1] != request.host:
        return 'Refused: this request came from another website.', 403
    return None


# Live progress for the loading overlay (progress.py): a form posted with a progress_id is followed by
# /api/progress/<id> while it runs. Only form posts: a JSON body is left for the route to read.
logging.getLogger(app_log.ROOT).addHandler(progress.Handler())


def _logs_for_error(back=None, error=None):
    """Where a failed action lands: the Logs page opened at what went wrong (the last error this thread logged, or
    `error` = (time, message)), with a link back to the page (`back`: this app's own address only)."""
    error = error or app_log.last_error()
    args = {'at': error[0], 'find': error[1][:120]} if error else {}
    if back:
        parts = urlsplit(back)
        if not parts.netloc or (has_request_context() and parts.netloc == request.host):
            local = parts.path + (f"?{parts.query}" if parts.query else '')
            if local.startswith('/') and not local.startswith('//'):
                args['back'] = local
    return '/logs' + (f"?{urlencode(args)}" if args else '')


def _wants_json():
    """A page's script asked (fetch), not the browser for a page."""
    return (request.path.startswith('/api/') or request.is_json or 'X-Progress-Id' in request.headers
            or 'application/json' in request.headers.get('Accept', ''))


@app.errorhandler(Exception)
def _failed(e):
    """A task behind the loading overlay (it carries a progress id) that failed without its own handling: logged with
    its traceback, then the browser lands on the Logs page at it (a script gets the address in X-Log-Url and goes
    there itself). Anything else keeps the usual error page (it's in the log too); 404s and the like stay as they are."""
    if isinstance(e, HTTPException):
        return e
    log_app.exception("%s %s FAILED: %s", request.method, request.path, e)
    if not progress.current():
        return InternalServerError(original_exception=e)
    url = _logs_for_error(back=request.referrer if request.method == 'POST' else None)
    if _wants_json():
        return {'error': f"That didn't work: {e}. What happened is on the Logs page.", 'log_url': url}, 500, {'X-Log-Url': url}
    return redirect(url, code=303)


@app.before_request
def follow_progress():
    app_log.forget_error()  # each request's own errors (_logs_for_error)
    if request.method != 'POST':
        return
    # A page's script (the matching page's Finalise) sends it in a header; a form, as a field
    run_id = request.headers.get('X-Progress-Id', '')
    if not run_id and request.mimetype in ('multipart/form-data', 'application/x-www-form-urlencoded'):
        run_id = request.form.get('progress_id', '')
    progress.start(run_id)


@app.teardown_request
def end_progress(_error=None):
    progress.finish()


@app.route('/api/progress/<run_id>')
def api_progress(run_id):
    run = progress.get(run_id)
    return run if run is not None else ({'unknown': True}, 404)

# Project names go into the folder name and every file name: kept short enough that every file of a project still
# opens in Excel (whose limit is about 218 characters for a file's full path)
PROJECT_NAME_MAX = 50


def _project_name(raw, default):
    """The project name typed, cut to PROJECT_NAME_MAX characters (the box doesn't take more either)."""
    return (str(raw or '').strip() or default)[:PROJECT_NAME_MAX].strip()


# The courier CSVs Generate can write, chosen just above the project name ('courier_csv'); Open360 by default
CSV_FORMATS = {'open360': 'Open360', 'openfreight': 'OpenFreight'}


# --- PAGES THAT SURVIVE A REFRESH ---
# A page shown after a form is sent (an upload, a preview, a result) is kept in data/page_views and the browser is
# sent to a plain address for it (?view=<id>), so refreshing shows it again instead of sending the form again.
# Leaving a page with an upload not yet used asks for it to be deleted (discard-on-leave), but only after
# DISCARD_GRACE seconds, and coming back to the page (a refresh, Back, the kept ?view= address) keeps it.
# A working day, not minutes: fixing addresses means going to the Address Book or Packing Specs (the nav links leave
# the page) and coming back to Generate, which took longer than the 2 minutes this used to be, and the file was gone.
# Uploads left for good are still removed: here after the grace, and by the startup cleanup after a day.
VIEW_FOLDER = os.path.join(BASE_DIR, 'data', 'page_views')
VIEW_DAYS = 2
DISCARD_GRACE = 8 * 60 * 60
PENDING_DISCARD = {}  # path -> threading.Timer that deletes it


def _keep(*paths):
    """A page is using these uploads again: don't delete them."""
    for path in paths:
        timer = PENDING_DISCARD.pop(os.path.normcase(os.path.abspath(path)), None) if path else None
        if timer:
            timer.cancel()


def _discard_later(path, delete):
    """delete() after DISCARD_GRACE seconds, unless a page uses the upload again before then (_keep)."""
    key = os.path.normcase(os.path.abspath(path))
    _keep(path)
    def run():
        if PENDING_DISCARD.pop(key, None) is not None:
            delete()
    timer = threading.Timer(DISCARD_GRACE, run)
    timer.daemon = True
    PENDING_DISCARD[key] = timer
    timer.start()


def _keep_from(context):
    """The uploads a page shows (Distribution Mapper / Packing Labels file, Label Shuffler project) stay."""
    name = os.path.basename(str(context.get('filename') or ''))
    project = os.path.basename(str(context.get('project_name') or context.get('duplicate_project_name') or ''))
    _keep(os.path.join(PROJECTS_FOLDER, name) if name else None, os.path.join(PROJECTS_FOLDER, project) if project else None)


def _show(template, _at=None, **context):
    """Shows a page. After a form post, the page is kept and the browser is sent to it with a GET (?view=<id> on
    _at, the page's own address by default), so a refresh shows the same page and the form isn't sent again."""
    _keep_from(context)
    if request.method != 'POST':
        return render_template(template, **context)
    os.makedirs(VIEW_FOLDER, exist_ok=True)
    token = secrets.token_urlsafe(12)
    try:
        with open(os.path.join(VIEW_FOLDER, f"{token}.json"), 'w', encoding='utf-8') as f:
            json.dump({'template': template, 'context': context}, f, ensure_ascii=False, default=str)
    except (OSError, TypeError, ValueError) as e:
        log_pack.warning("Couldn't keep the page for a refresh (%s); showing it as is", e)
        return render_template(template, **context)
    # Old kept pages go after VIEW_DAYS days
    cutoff = time.time() - VIEW_DAYS * 86400
    for f in os.listdir(VIEW_FOLDER):
        try:
            if os.path.getmtime(os.path.join(VIEW_FOLDER, f)) < cutoff:
                os.remove(os.path.join(VIEW_FOLDER, f))
        except OSError:
            pass
    return redirect(f"{_at or request.path}?view={token}", code=303)


def _kept_view():
    """The kept page for ?view=<id> (see _show), or None."""
    token = request.args.get('view', '')
    if request.method != 'GET' or not re.fullmatch(r'[\w-]{8,40}', token):
        return None
    data = _read_json(os.path.join(VIEW_FOLDER, f"{token}.json"), None)
    if not data:
        return None
    _keep_from(data['context'])
    return render_template(data['template'], **data['context'])


# --- PART 1: MATRIX ENGINE ---
@app.route('/matrix', methods=['GET', 'POST'])
def matrix():
    kept = _kept_view()
    if kept:
        return kept
    tabs = None
    filename = None
    
    if request.method == 'POST':
        if 'file' not in request.files:
            return "No file part"
            
        file = request.files['file']
        
        if file.filename != '':
            filename = secure_filename(file.filename)
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            try:
                close_if_open_elsewhere(filepath)
            except Exception:
                pass
            file.save(filepath)

            filepath = convert_legacy_excel_to_xlsx(filepath)
            filename = os.path.basename(filepath)

            tabs = scan_excel_tabs(filepath)
            log_sheets.info("Upload %s: %d tab(s) %s", filename, len(tabs or []), tabs)

    return _show('matrix.html', tabs=tabs, filename=filename)

def _shared_jobs(previews, log):
    """Job numbers in more than one pack, across every previewed tab ("J476699-01 is in Spring Sale | Pack 1, Easter |
    Pack 1"), for the Blueprint Previews: the warning the download page gives, before anything is made. Each preview's
    'pack_jobs' (Packing Sheets' generate_tab_map), or its blueprint's (horizontal labels' read_horizontal)."""
    groups = []
    for bp in previews:
        pack_jobs = bp.get('pack_jobs') or (bp.get('blueprint') or {}).get('pack_jobs') or []
        groups += job_groups(bp['sheet_name'], pack_jobs)
    shared = find_shared_job_numbers(groups)
    for w in shared:
        log.warning("  needs a look: job number %s", w)
    return shared


@app.route('/preview', methods=['POST'])
def preview():
    filename = request.form.get('filename')
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    
    all_tabs = request.form.getlist('all_tabs')
    selected_tabs = request.form.getlist('selected_tabs')
    
    previews = []
    user_inputs = {}
    blueprints = {}
    log_sheets.info("Preview %s: tabs %s", filename, selected_tabs)
    started = time.perf_counter()

    for tab in all_tabs:
        safe_tab = tab.replace(" ", "_")
        
        start_cell = request.form.get(f"start_{tab}") or request.form.get(f"start_{safe_tab}") or "B8"
        job_id_cell = request.form.get(f"job_{tab}") or request.form.get(f"job_{safe_tab}") or "E1"
        store_col = request.form.get(f"store_{tab}") or request.form.get(f"store_{safe_tab}") or "A"
        
        user_inputs[tab] = {
            "start": start_cell,
            "job": job_id_cell,
            "store": store_col,
            "selected": tab in selected_tabs
        }
        
        if tab in selected_tabs:
            try:
                blueprint = generate_tab_map(filepath, tab, start_cell, job_id_cell, store_col)
                # Extract the raw backend data into our dictionary, removing it from the frontend view
                blueprints[tab] = blueprint.pop("backend_data")
                previews.append(blueprint)
                log_sheets.info("  tab %s (start %s, job %s, stores in %s): %d pack(s), stores to row %s", tab, start_cell,
                                job_id_cell, store_col, len(blueprints[tab].get("pack_ranges") or []),
                                blueprints[tab].get("last_row"))
            except Exception as e:
                log_sheets.warning("  tab %s could not be mapped (start %s, job %s, stores in %s): %s", tab, start_cell,
                                   job_id_cell, store_col, e)
                previews.append({
                    "sheet_name": tab,
                    "error": f"Failed to map. Check your coordinates! ({str(e)})"
                })
                
    blueprints_json = json.dumps(blueprints)
    shared_job_warnings = _shared_jobs(previews, log_sheets)
    log_sheets.info("Preview ready in %.2fs", time.perf_counter() - started)

    return _show('matrix.html', _at='/matrix', tabs=all_tabs, previews=previews, filename=filename, user_inputs=user_inputs,
                 blueprints_json=blueprints_json, shared_job_warnings=shared_job_warnings, no_tabs=not selected_tabs)

@app.route('/generate', methods=['POST'])
def generate():
    filename = request.form.get('filename')
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    
    all_tabs = request.form.getlist('all_tabs')
    selected_tabs = request.form.getlist('selected_tabs')
    
    blueprints_json = request.form.get('blueprints_json')
    blueprints = json.loads(blueprints_json) if blueprints_json else {}
    
    user_inputs = {}
    for tab in all_tabs:
        safe_tab = tab.replace(" ", "_")
        user_inputs[tab] = {
            "start": request.form.get(f"start_{tab}") or request.form.get(f"start_{safe_tab}"),
            "job": request.form.get(f"job_{tab}") or request.form.get(f"job_{safe_tab}"),
            "store": request.form.get(f"store_{tab}") or request.form.get(f"store_{safe_tab}"),
            "selected_packs": request.form.getlist(f"packs_{tab}") or request.form.getlist(f"packs_{safe_tab}")
        }
        # "Sent to an installer": every pack in the tab gets signature codes, so every divider
        # sheet can carry its job-number barcodes (the page locks those pack checkboxes on).
        if (request.form.get(f"installer_{tab}") or request.form.get(f"installer_{safe_tab}")) == "true" and tab in blueprints:
            user_inputs[tab]["installer"] = True
            user_inputs[tab]["selected_packs"] = [p["name"] for p in blueprints[tab]["pack_ranges"]]

   # 1. Grab the user's custom project name from the form
    raw_project_name = _project_name(request.form.get('project_name'), 'Untitled_Project')
    safe_project_name = clean_file_name(raw_project_name)
    
    # 2. Extract the Job ID from the first selected tab's blueprint
    first_tab = selected_tabs[0] if selected_tabs else None
    job_id = "UNKNOWN"
    if first_tab and first_tab in blueprints:
        # The job number itself (J476523, not J476523-01 or -001): the folder name the dashboard reads it from
        job_id = clean_file_name(job_series(blueprints[first_tab].get("raw_job_id", "UNKNOWN")) or "UNKNOWN")
        
    # 3. Create a clean, readable timestamp (YYMMDD_HHMM)
    time_stamp = datetime.now().strftime("%y%m%d_%H%M")
    
    # 4. Build the final folder name: e.g., CampaignName_Job-12345_240725_1430
    final_folder_name = f"{safe_project_name}_Job-{job_id}_{time_stamp}"
    
    project_dir = os.path.join(app.config['UPLOAD_FOLDER'], final_folder_name)
    os.makedirs(project_dir, exist_ok=True)
    
    # 5. MOVE THE ORIGINAL FILE INTO THE PROJECT FOLDER
    new_filepath = os.path.join(project_dir, filename)
    if os.path.exists(filepath):
        # If the user still has this file open (e.g. via the "Open Excel File" button used to
        # fix duplicate store names), Excel's lock would make this move crash with a
        # PermissionError. Force-close that copy first, discarding any unsaved edits - by this
        # point the user has already saved what they meant to keep and clicked Generate.
        close_if_open_elsewhere(filepath)
        shutil.move(filepath, new_filepath)
    
    # 6. Pass the NEW filepath and project_dir to the engine
    started = time.perf_counter()
    log_sheets.info("Packing Sheets %s: tabs %s, project '%s', packs %s", filename, selected_tabs, raw_project_name,
                    {t: user_inputs.get(t, {}).get("selected_packs") for t in selected_tabs})
    try:
        file1_name, file2_name, file3_name, shared_job_warnings = generate_all_outputs(
            new_filepath, filename, selected_tabs, user_inputs, blueprints, project_dir
        )
    except Exception:
        log_sheets.exception("Packing Sheets FAILED after %.2fs", time.perf_counter() - started)
        raise
    log_sheets.info("Packing Sheets done in %.2fs: %s", time.perf_counter() - started, final_folder_name)
    raw_files = [file1_name, file2_name, file3_name]

    # Filter the list to ONLY keep actual file names (removes None/Empty strings)
    files_to_download = [f for f in raw_files if f]
    _record(project_dir, 'packing_sheets', files_to_download + [filename])

    # 3. Pass the clean list to the template
    return _show('matrix.html', _at='/matrix',
                           generation_complete=True,
                           project_folder=final_folder_name,
                           generated_files=files_to_download,
                           shared_job_warnings=shared_job_warnings)

def numbered_name(folder, kind, *parts, ext=".pdf"):
    """'Complete Labels 2 - J477161 - Lux Test 30 - 261005_2016.pdf': the kind of file, numbered after the ones of that
    kind already in the folder (so a project can hold several), then job number, project and timestamp."""
    taken = [int(m.group(1)) for f in (os.listdir(folder) if os.path.isdir(folder) else [])
             for m in [re.match(re.escape(kind) + r' (\d+) - ', f)] if m]
    return " - ".join([f"{kind} {max(taken, default=0) + 1}"] + [p for p in parts if p]) + ext


def _project_job(folder, files, project):
    """A project's job number for the dashboard, the number itself (J477130, not J477130-03: job_series)."""
    return job_series(_project_job_text(folder, files, project))


def _project_job_text(folder, files, project):
    """Where the dashboard finds a project's job: the one its record keeps (a Label Shuffler project), else the Packing
    Sheet's ('Packing Sheet_J477130-03.xlsx'), else the Consignment Reference Generate Labels / Courier Import put in
    front of its files' names ('J477130 - Macpac - Open360.csv'), else the label map's own record of it. '' when none."""
    kept = project_record.job(folder)
    if kept:
        return kept
    for f in files:
        if f.startswith("Packing Sheet_"):
            return re.sub(r' \(\d+\)$', '', f[len("Packing Sheet_"):].rsplit(".", 1)[0])
    for f in files:
        for tail in (".labelmap.json", " - Open360.csv", " - OpenFreight.csv"):
            if f.endswith(tail):
                base = re.sub(r' \(\d+\)$', '', f[:-len(tail)])
                if base.endswith(f" - {project}"):
                    return base[:-len(f" - {project}")]
    for f in files:
        if f.endswith(".labelmap.json"):
            try:
                with open(os.path.join(folder, f), encoding='utf-8') as fh:
                    return str(json.load(fh).get('consignment_reference') or '')
            except (OSError, ValueError):
                pass
    return ''


def newest_first(folder, names):
    return sorted(names, key=lambda f: os.path.getmtime(os.path.join(folder, f)), reverse=True)


def _generation_report(job, project, shipment_reference, courier_warnings,
                       all_cartons, cartons, consignments, by_number, service, sender, csv_formats=None, ref_issues=None,
                       collect=None, pallets=None):
    """The job report on page 1 of the packing labels: job number, project, and what needs a look while preparing
    labels (draw_report_pages). Read before Generate saves the new addresses to the address book. collect:
    _collect_lines(), the packs collected rather than sent (counted on their own, not as left out). pallets:
    pallet_summary(), the bulk packs: one courier CSV entry each, their packs with no courier label of their own (not
    left out either).
    The spreadsheet's own checks aren't listed here: a job can have hundreds (one per merged address) and each is
    already on its pack's audit page, by row and store, and in the preview's To check."""
    def receiver(c):
        d = c['destination']
        return d['receiver'] + (f" (Attn {d['contact']})" if d.get('contact') else '')
    collect, pallets = collect or [], pallets or []
    left_out = [x for x in all_cartons if x not in cartons and not by_number[x['consignment']].get('collect')
                and not x.get('pallet')]
    try:
        new_addresses = [c for c in consignments if not ADDRESS_BOOK.at_address(c['destination'])]
    except Exception:
        new_addresses = []
    no_size = [x for x in cartons if x.get('spec_kind') in ('unknown', 'incomplete')]
    installers = [x for x in all_cartons if x.get('install')]
    by_installer = {}
    for x in installers:  # one line per installer: the boxes to pack and label for them
        by_installer.setdefault(receiver(by_number[x['consignment']]), []).append(x['item_reference'])
    own = ("No address for ", "No size saved for packing spec")  # shown as their own sections below
    sections = [
        {'title': "Not in the courier CSV - no complete address, no courier label will come", 'level': 'bad', 'kind': 'left_out',
         'items': [f"{x['item_reference']} ({x['packing_spec']}) - {receiver(by_number[x['consignment']])}" for x in left_out]},
        {'title': "No size saved for the packing spec - dimensions blank in the CSV", 'level': 'warn',
         'items': [f"{x['item_reference']}: {x['packing_spec']}" for x in no_size]},
        {'title': "Don't match the official address data (G-NAF / LINZ), or the street isn't on record - check before dispatch", 'level': 'warn',
         'items': list(ref_issues or [])},
        {'title': "New to the address book - check before dispatch", 'level': 'warn',
         'items': [f"#{c['number']} {receiver(c)} - {one_line(c['destination'])}" for c in new_addresses]},
        {'title': "Courier checks", 'level': 'warn', 'items': [w for w in courier_warnings if not w.startswith(own)]},
        {'title': f"Going to installers - {len(installers)} pack{'s' if len(installers) != 1 else ''} labelled for the installer",
         'level': 'info', 'items': [f"{who} x{len(refs)}" for who, refs in by_installer.items()]},
        {'title': "Collected, not sent - no courier label by design", 'level': 'info',
         'items': [line['text'] + (f" ({line['detail']})" if line['detail'] else '') for line in collect]},
        {'title': "Bulk packs - one courier CSV entry each, its label stuck on the bulk pack; the packs in it get none",
         'level': 'info',
         'items': [f"{p['name']}{' (' + _bulk_facts(p) + ')' if _bulk_facts(p) else ''}: {p['packs']} pack{'s' if p['packs'] != 1 else ''} - "
                   + ", ".join(f"{q['receiver']}{' (Attn ' + q['contact'] + ')' if q['contact'] else ''} x{q['packs']}"
                               for q in p['people'])
                   + (f" - rows {_row_ranges(p['rows'])}" if p['rows'] else '')
                   + (f" - to {p['destination']['receiver']}, {one_line(p['destination'])} (#{p['goes_to']})" if p.get('destination')
                      else " - NO COMPLETE ADDRESS: not in the courier CSV")
                   + (f" - DIFFERENT ADDRESSES in this bulk pack, check where it goes: {' / '.join(p['addresses'])}"
                      if p.get('mixed') else '') for p in pallets]},
    ]
    facts = [("Packing labels", len(all_cartons)), ("Courier labels to come", len(cartons)), ("Consignments", len(consignments)),
             ("Installer packs", len(installers)),
             # Every service in use, most used first: a consignment can have its own ("IPECX ×2, BORDERP ×1")
             ("Service", ", ".join(f"{code} ×{n}" for code, n in Counter(c['service_code_used'] for c in consignments).most_common())
                         if consignments else (service or '-'))]
    if csv_formats:
        facts.append(("Courier CSV", " + ".join(CSV_FORMATS[f] for f in csv_formats)))
    for line in collect:  # 'Kyle to collect: 6 labels'
        who, count = line['text'].rsplit(': ', 1)
        facts.insert(2, (who, count.split()[0]))
    for p in reversed(pallets):  # 'Bulk Pack 1: 6 packs'
        facts.insert(2, (p['name'].title(), f"{p['packs']} pack{'s' if p['packs'] != 1 else ''}"))
    if left_out:
        facts.insert(2, ("Not in courier CSV", len(left_out), 'bad'))
    return {'title': "Packing Labels Only", 'job': job, 'project': project,
            'when': "Generated " + datetime.now().strftime("%d/%m/%Y %H:%M"), 'facts': facts, 'sections': sections}


def _bulk_facts(p):
    """A bulk pack's courier CSV entry in a few words: 'Pallet2601260500, 26 × 126 × 50 cm, 200 kg, Pallet'."""
    size = " × ".join(f"{v:g}" for v in p['size_cm']) + " cm" if p.get('size_cm') else "no size"
    return ", ".join(x for x in (p.get('spec') or 'no Packing Spec', size, f"{p['weight_kg']:g} kg", p.get('item_type')) if x)


def _pallet_specs(form):
    """The bulk packs' Packing Specs typed in the preview: {pallet token: spec}, from a hidden JSON field."""
    try:
        data = json.loads(form.get('pallet_specs') or '{}')
    except ValueError:
        return {}
    return {str(k): str(v).strip() for k, v in data.items() if str(v or '').strip()} if isinstance(data, dict) else {}


def _pallet_edits(form):
    """A bulk pack's courier CSV entry edited in its card: {pallet token: {receiver, contact, line1, line2, suburb, state,
    postcode, country, authority_to_leave}}, from a hidden JSON field. Only those fields, as text (ATL as true/false)."""
    try:
        data = json.loads(form.get('pallet_edits') or '{}')
    except ValueError:
        return {}
    out = {}
    for token, edit in (data.items() if isinstance(data, dict) else []):
        if isinstance(edit, dict):
            clean = {k: str(edit[k] or '').strip() for k in EDITABLE_FIELDS if k in edit}
            if 'authority_to_leave' in edit:
                clean['authority_to_leave'] = bool(edit['authority_to_leave'])
            if clean:
                out[str(token)] = clean
    return out


def _label_maps(folder):
    """The project's label maps, newest first: one per Generate run (a Packing Sheets project can have one per Final
    file, Stage files included)."""
    return newest_first(folder, [f for f in os.listdir(folder) if f.endswith('.labelmap.json')]) if os.path.isdir(folder) else []


def _current_run(folder):
    """The run (label map) the Stitch pages are on: the one picked on the Stitch page, else the newest."""
    maps = _label_maps(folder)
    chosen = _read_json(os.path.join(folder, CURRENT_RUN_FILE), {}).get('label_map')
    return chosen if chosen in maps else (maps[0] if maps else None)


def _stitch_project(project_name):
    """(project folder, label map file name, label map) of the run being stitched (_current_run), else None."""
    folder = os.path.join(app.config['UPLOAD_FOLDER'], os.path.basename(project_name))
    run = _current_run(folder)
    if not run:
        return None
    with open(os.path.join(folder, run), encoding='utf-8') as f:
        label_map = json.load(f)
    # The run this stitch is of, kept with it to the end: picking another run meanwhile (another tab) doesn't move it
    label_map['_run'] = run
    return folder, run, label_map


def _run_file(folder, kind, run=None):
    """This run's stitching file: its session ('stitch_session - <label map>.json') or its hand matches
    ('stitch_matches - …'), so each run of a project is stitched on its own. A project stitched before runs were kept
    apart has one 'stitch_session.json': it belongs to the run that was newest then (_keep_earlier_session)."""
    run = run or _current_run(folder)
    legacy = os.path.join(folder, f"stitch_{kind}.json")
    if not run:
        return legacy
    path = os.path.join(folder, f"stitch_{kind} - {run[:-len('.labelmap.json')]}.json")
    if not os.path.exists(path) and os.path.exists(legacy) and run == _label_maps(folder)[0]:
        return legacy
    return path


def _keep_earlier_session(folder, new_map):
    """A new run in a project: the stitching files of before (one per project then) are the earlier run's, so they
    take its name, and the Stitch pages move on to the new run."""
    earlier = [m for m in _label_maps(folder) if m != new_map]
    for kind in ('session', 'matches'):
        legacy = os.path.join(folder, f"stitch_{kind}.json")
        if os.path.exists(legacy):
            if earlier:
                os.replace(legacy, os.path.join(folder, f"stitch_{kind} - {earlier[0][:-len('.labelmap.json')]}.json"))
            else:
                os.remove(legacy)
    if os.path.exists(os.path.join(folder, CURRENT_RUN_FILE)):
        os.remove(os.path.join(folder, CURRENT_RUN_FILE))


def _stitch_file(name):
    """The app's own stitching files, kept out of the project's file lists."""
    return name == CURRENT_RUN_FILE or (name.startswith(('stitch_session', 'stitch_matches', 'stitch_history'))
                                        and name.endswith('.json'))


CURRENT_RUN_FILE = "stitch_run.json"  # the run picked on the Stitch page
STITCH_JOBS = {}  # project folder -> {'state': 'running' | 'done' | 'error', ...} for the matching page's Save
STITCH_DONE = {}  # project folder -> threading.Event, set when its background stitch finishes (status waits on it)


def _read_json(path, default):
    try:
        with open(path, encoding='utf-8') as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def _write_json(path, data):
    tmp = f"{path}.tmp"
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(data, f, indent=1, ensure_ascii=False)
    os.replace(tmp, path)


def _courier_pdfs(folder, names):
    """[(name, bytes)] for the courier label PDFs of a project that are still in its folder."""
    pdfs = []
    for name in names:
        path = os.path.join(folder, os.path.basename(name))
        if os.path.isfile(path):
            with open(path, 'rb') as f:
                pdfs.append((os.path.basename(name), f.read()))
    return pdfs


def _plan(folder, label_map, pdfs, add_unmatched=None, layers=None, rebook=None, base=None):
    """Matches every courier label to its packing label from the labels' text and the matches saved by hand (fast:
    nothing is drawn) and keeps the result for the matching page. layers / rebook / base: the courier PDFs by stitch,
    the choices for packs booked again and the earlier stitch this one builds on (_stitch_base); left out, the
    session's own (Save, Finalise and Add on the matching page go on with the stitch started on the Stitch page).
    Returns (plan, session)."""
    started = time.perf_counter()
    progress.stage("Reading the courier labels and matching them", 2, 10)
    manual = _read_json(_run_file(folder, 'matches', label_map.get('_run')), {})
    old = _read_json(_run_file(folder, 'session', label_map.get('_run')), {})
    layers = old.get('layers') if layers is None else layers
    rebook = (old.get('rebook_choices') or {}) if rebook is None else rebook
    base = old.get('base') or {} if base is None else base
    log_stitch.info("Match %s: %s, %d saved hand match(es)%s", os.path.basename(folder),
                    ", ".join(f"{n} ({len(d) // 1024} KB)" for n, d in pdfs), len(manual),
                    f", built on stitch {base['id']} ({base.get('output')})" if base.get('id') else '')
    plan = plan_stitch(folder, label_map, pdfs, manual, layers, rebook)
    session = match_session(label_map, plan)
    session.update(layers=layers, rebook_choices=rebook, base=base)
    session['added_unmatched'] = old.get('added_unmatched', True) if add_unmatched is None else add_unmatched
    session['output'] = old.get('output') if old.get('output') and os.path.isfile(os.path.join(folder, old['output'])) else None
    _write_json(_run_file(folder, 'session', label_map.get('_run')), session)
    log_stitch.info("  matched in %.2fs: %d placed, %d courier label(s) unmatched, %d packing label(s) waiting%s",
                    time.perf_counter() - started, len(plan['placed']), len(plan['unmatched']), len(plan['missing']),
                    " - complete" if plan['complete'] else '')
    return plan, session


def _history(folder, label_map):
    """This run's stitches, oldest first: [{'id', 'output' (its Complete Labels PDF, kept), 'when', 'base' (the id of
    the stitch it was built on, or None), 'layers' (the courier PDFs by stitch, the base's first), 'added', 'rebook'
    (choices for packs booked again), 'placed', 'expected', 'new', 'remaining' ([{'slot', 'page'}] still without a
    courier label), 'not_in_csv', 'collected'}]. A run stitched before stitches were kept has its last stitch (its
    session) as stitch 1."""
    run = label_map.get('_run')
    data = _read_json(_run_file(folder, 'history', run), None)
    if data is not None:
        return data.get('stitches') or []
    session = _read_json(_run_file(folder, 'session', run), {})
    if session.get('finalised') and session.get('output') and session.get('files'):
        return [{'id': 1, 'output': session['output'], 'when': '', 'base': None, 'layers': [session['files']],
                 'added': session['files'], 'rebook': session.get('rebook_choices') or {}, 'placed': session.get('placed'),
                 'expected': session.get('expected'), 'new': session.get('placed'), 'remaining': None,
                 'not_in_csv': None, 'collected': None}]
    return []


def _stitch_base(history, wanted):
    """The stitch a new one builds on: the one picked on the Stitch page ('base': its id), 'none' for a fresh start,
    else the latest."""
    if wanted == 'none' or not history:
        return None
    return next((h for h in history if str(h['id']) == str(wanted)), history[-1])


def _keep_upload(folder, name, data, taken=()):
    """An uploaded courier label PDF saved in the project under its own name, or a new one when a different file of
    that name is there already (an earlier stitch's PDF is never overwritten). Returns the name it's kept under."""
    path = os.path.join(folder, name)
    if os.path.isfile(path):
        with open(path, 'rb') as f:
            if f.read() == data:
                return name
        name = unused_name(folder, name)
        path = os.path.join(folder, name)
    elif name in taken:
        name = unused_name(folder, name)
        path = os.path.join(folder, name)
    with open(path, 'wb') as f:
        f.write(data)
    return name


def _stitch_logos(folder, label_map):
    """{pack item reference: (service code, its group's logo or None)}: the service each label books, read from the
    courier CSV picked on the Stitch page (_service_csv)."""
    source = _service_csv(folder, label_map)
    return {ref: (code, SERVICE_STORE.logo_for(code) if code else None)
            for ref, code in pack_services(folder, label_map, source).items()}


CSV_UPLOAD_MAX = 20 * 1024 * 1024


def _keep_courier_csv(folder, map_name, label_map, upload):
    """The courier CSV attached on the Stitch page (changed after Generate, e.g. in the courier portal's file): checked
    to be an Open360 or OpenFreight CSV with rows of this job, then kept in the project beside the others under its own
    name (never over the project's copy) and listed in the label map. Returns (saved name, None) or (None, problem)."""
    raw = upload.read(CSV_UPLOAD_MAX + 1)
    if len(raw) > CSV_UPLOAD_MAX:
        return None, f"{upload.filename} is over 20 MB: that isn't a courier CSV of one job."
    name = unused_name(folder, secure_filename(upload.filename) or "courier.csv")
    path = os.path.join(folder, name)
    with open(path, 'wb') as f:  # as attached, byte for byte
        f.write(raw)
    kind, rows = read_courier_csv(path)
    problem = None
    if not kind:
        problem = f"{upload.filename} isn't an Open360 or OpenFreight courier CSV (its header row isn't one)."
    elif not any(pack_services(folder, {**label_map, 'consignments': []}, name).values()):
        problem = (f"None of the rows in {upload.filename} are this job's labels (their Item References don't match): "
                   f"attach the courier CSV of this job.")
    if problem:
        os.remove(path)
        return None, problem
    files = label_map.setdefault('files', {})
    files['courier_csvs'] = list(dict.fromkeys(list(files.get('courier_csvs') or []) + [name]))
    _write_json(os.path.join(folder, map_name), label_map)
    log_stitch.info("Stitch %s: courier CSV attached: %s, kept as %s (%s, %d rows)", os.path.basename(folder),
                    upload.filename, name, CSV_KINDS[kind], len(rows) - 1)
    return name, None


def _run_choices(folder, current):
    """The project's runs for the Stitch page when it has more than one: [{'map', 'pdf', 'when', 'current',
    'stitched'}], newest first ([] for one run)."""
    maps = _label_maps(folder)
    if len(maps) < 2:
        return []
    out = []
    for m in maps:
        lm = _read_json(os.path.join(folder, m), {}) or {}
        files = lm.get('files') or {}
        out.append({'map': m, 'pdf': files.get('packing_labels_pdf') or m, 'current': m == current,
                    'when': datetime.fromtimestamp(os.path.getmtime(os.path.join(folder, m))).strftime('%d/%m/%Y %I:%M %p').replace(' 0', ' '),
                    'stitched': [f for f in files.get('complete_labels') or [] if os.path.isfile(os.path.join(folder, f))]})
    return out


def _courier_csv_choices(folder, label_map):
    """The job's courier CSVs in the project, newest first, for 'which file has the current services' on the Stitch
    page: [{'name', 'kind', 'saved', 'changed'}]. changed: saved after the labels were generated (edited since)."""
    files = label_map.get('files') or {}
    pdf = os.path.join(folder, os.path.basename(files.get('packing_labels_pdf') or ''))
    generated = os.path.getmtime(pdf) if os.path.isfile(pdf) else None
    out = []
    for name in newest_first(folder, [n for n in courier_csv_names(label_map) if os.path.isfile(os.path.join(folder, n))]):
        kind, _ = read_courier_csv(os.path.join(folder, name))
        if kind:
            when = os.path.getmtime(os.path.join(folder, name))
            out.append({'name': name, 'kind': CSV_KINDS[kind],
                        'saved': datetime.fromtimestamp(when).strftime('%d/%m/%Y %I:%M %p').replace(' 0', ' '),
                        'changed': generated is not None and when > generated + 60})
    return out


def _service_csv(folder, label_map):
    """The courier CSV whose services go on the labels: the one picked on the Stitch page (kept in the label map),
    else the newest of the job's."""
    names = [c['name'] for c in _courier_csv_choices(folder, label_map)]
    chosen = (label_map.get('files') or {}).get('service_csv')
    return chosen if chosen in names else (names[0] if names else None)


def _finalise(folder, label_map, pdfs, add_unmatched=True):
    """Stitches once: the plan (codes + saved hand matches) drawn into a new Complete Labels PDF, which replaces the
    earlier ones. Returns (output name, result, earlier files that were open elsewhere and stayed)."""
    plan, session = _plan(folder, label_map, pdfs, add_unmatched)
    project_label = (label_map.get('project') or {}).get('name') or re.sub(r'_\d{6}_\d{4}$', '', os.path.basename(folder))
    output_name = free_name(folder, numbered_name(folder, "Complete Labels", label_map.get('consignment_reference'), project_label,
                                                  datetime.now().strftime("%y%m%d_%H%M")))
    started = time.perf_counter()
    base = session.get('base') or {}
    try:
        result = render_stitch(folder, label_map, pdfs, plan, os.path.join(folder, output_name), add_unmatched,
                               logos=_stitch_logos(folder, label_map), built_on=base.get('output') or '')
    except Exception:
        log_stitch.exception("Stitch FAILED after %.2fs", time.perf_counter() - started)
        raise
    run = label_map.get('_run') or _current_run(folder)  # the run it started on, not one picked since
    # Every stitch's Complete Labels is kept (a later one can be built on any of them): listed with the run's history
    history = _history(folder, label_map)
    layers = session.get('layers') or [plan['files']]
    history.append({'id': max([h['id'] for h in history], default=0) + 1, 'output': output_name,
                    'when': datetime.now().strftime('%d/%m/%Y %I:%M %p').replace(' 0', ' '), 'base': base.get('id'),
                    'layers': layers, 'added': layers[-1] if len(layers) > (base.get('layers') or 0) else [],
                    'rebook': session.get('rebook_choices') or {}, 'placed': len(result['placed']),
                    'expected': session.get('expected'), 'new': len(plan.get('new_slots', [])),
                    'remaining': [{'slot': m['slot'], 'page': m['page']} for m in result.get('missing_pages', []) if not m['not_in_csv']],
                    'not_in_csv': sum(1 for m in result.get('missing_pages', []) if m['not_in_csv']),
                    'collected': len(plan.get('collected', []))})
    _write_json(_run_file(folder, 'history', run), {'stitches': history})
    files = label_map.setdefault('files', {})
    files['complete_labels'] = list(dict.fromkeys(list(files.get('complete_labels') or []) + [output_name]))
    locked = []
    if run:
        _write_json(os.path.join(folder, run), label_map)
    source = _service_csv(folder, label_map)
    moved = address_changes(folder, label_map, source) if source else []
    for m in moved:  # the courier label is printed from the CSV, the packing label from Generate
        log_stitch.warning("  #%s %s: the address in %s isn't the one on its packing labels. Labels: %s. CSV: %s",
                           m['number'], ', '.join(m['stores']), source, m['labels'], m['now'])
    result = {**result, 'service_csv': source, 'address_changes': moved}
    _record(folder, 'stitch', [output_name])
    session.update(output=output_name, added_unmatched=add_unmatched, finalised=True)
    _write_json(_run_file(folder, 'session', run), session)
    log_stitch.info("Stitched in %.2fs -> %s: %d placed, %d courier label(s) unmatched, %d packing label(s) without one, %d duplicate(s)",
                    time.perf_counter() - started, output_name, len(result['placed']), len(result['unmatched']),
                    len(result['without_label']), len(result['duplicates']))
    # The first few in the terminal; all of them in logs/warehouse.log
    for n, u in enumerate(result['unmatched']):
        log_stitch.log(logging.INFO if n < 8 else logging.DEBUG, "  unmatched %s p%s: %s", u['file'], u['page'], u['reason'])
    if len(result['unmatched']) > 8:
        log_stitch.info("  ... and %d more unmatched (all in logs/warehouse.log)", len(result['unmatched']) - 8)
    for n, r in enumerate(result['without_label']):
        log_stitch.log(logging.INFO if n < 8 else logging.DEBUG, "  without a courier label: %s", r)
    if len(result['without_label']) > 8:
        log_stitch.info("  ... and %d more without a courier label (all in logs/warehouse.log)", len(result['without_label']) - 8)
    for d in result['duplicates']:
        log_stitch.warning("  duplicate %s p%s: %s (first used %s)", d['file'], d['page'], d['item_reference'], d['first'])
    return output_name, {**result, 'session': session, 'complete': plan['complete'],
                         'new_slots': plan.get('new_slots', [])}, locked


def _start_finalise(folder, label_map, pdfs, add_unmatched, **extra):
    """_finalise in the background; the page asks /status (which waits for it)."""
    STITCH_JOBS[folder] = {'state': 'running', **extra}
    STITCH_DONE[folder] = finished = threading.Event()
    run_id = progress.detach()  # the overlay keeps following the stitch in its thread, not this request

    def work():
        progress.attach(run_id)
        try:
            output_name, result, locked = _finalise(folder, label_map, pdfs, add_unmatched)
            STITCH_JOBS[folder] = {'state': 'done', 'output': output_name, 'placed': len(result['placed']),
                                   'added_unmatched': add_unmatched, 'locked': locked, **extra,
                                   'unmatched': len(result['unmatched']),  # really matched nothing (hand matches aren't)
                                   'waiting': sum(1 for w in result['without_label'] if not w.endswith("(not in the courier CSV)")),
                                   'new': len(result.get('new_slots', [])),
                                   'built_on': ((result.get('session') or {}).get('base') or {}).get('output'),
                                   # each packing label still without a courier label, with its page in the new file
                                   'without': [m for m in result.get('missing_pages', []) if not m['not_in_csv']],
                                   'not_in_csv': [m for m in result.get('missing_pages', []) if m['not_in_csv']]}
        except Exception as e:  # the page goes to the Logs page at it; the traceback is in the log (_finalise)
            STITCH_JOBS[folder] = {'state': 'error', 'error': str(e), 'log_url': _logs_for_error()}
        finally:
            progress.finish()
            finished.set()
    threading.Thread(target=work, daemon=True, name="stitch").start()


def _history_view(folder, history):
    """The run's stitches for the Stitch page, newest first, each with the file it built on and every courier PDF
    in it (data for 'Build on': which ticked PDFs it already has)."""
    by_id = {h['id']: h for h in history}
    return [{**h, 'exists': os.path.isfile(os.path.join(folder, h['output'])),
             'base_output': (by_id.get(h['base']) or {}).get('output', ''),
             'files': [f for layer in h['layers'] for f in layer]} for h in reversed(history)]


@app.route('/stitch/<project_name>', methods=['GET', 'POST'])
def stitch_page(project_name):
    """Stitch Labels: the courier portal's label PDFs onto the project's packing labels (label_stitcher.py).
    Every courier label is read and matched first (text only). All matched: the Complete Labels PDF is made straight
    away and the page just offers it. Anything left over: straight on to the matching page."""
    kept = _kept_view()
    if kept:
        return kept
    picked = os.path.basename(request.args.get('run', ''))
    if picked:  # a run picked from the list (a project with labels from more than one Final file)
        here = os.path.join(app.config['UPLOAD_FOLDER'], os.path.basename(project_name))
        if (STITCH_JOBS.get(here) or {}).get('state') == 'running':
            return _show('stitch.html', project=os.path.basename(project_name),
                         error="Still stitching the other labels of this project: pick another run when it's done.")
        if picked in _label_maps(here):
            _write_json(os.path.join(here, CURRENT_RUN_FILE), {'label_map': picked})
        return redirect(url_for('stitch_page', project_name=os.path.basename(project_name)))
    found = _stitch_project(project_name)
    if not found:
        return _show('stitch.html', project=project_name, error="This project has no label map, so there's nothing to stitch to.")
    folder, map_name, label_map = found
    stitched = newest_first(folder, [f for f in os.listdir(folder) if f.startswith("Complete Labels") and f.endswith(".pdf")])
    own = {(label_map.get('files') or {}).get('packing_labels_pdf')} | set(stitched)
    candidates = newest_first(folder, [f for f in os.listdir(folder) if f.lower().endswith('.pdf') and f not in own])
    slots = packing_slots(label_map)
    session = _read_json(_run_file(folder, 'session'), None)
    info = {'packs': sum(1 for sl in slots if not sl['not_in_csv']),
            'boxed': sum(1 for sl in slots if sl['boxes'] > 1 and sl['box'] == 1),
            'with_code': sum(1 for pk in (p for ps in label_map.get('stores', {}).values() for p in ps) if pk.get('open360_code')),
            'left_out': sum(1 for x in label_map.get('not_in_courier_csv') or [] if not x.get('collect') and not x.get('pallet')),
            'collected': sum(1 for x in label_map.get('not_in_courier_csv') or [] if x.get('collect')),
            'palleted': sum(1 for x in label_map.get('not_in_courier_csv') or [] if x.get('pallet')),
            'latest': stitched[0] if stitched else None, 'stitched': stitched, 'candidates': candidates,
            'matching': bool(session and not session.get('complete') and (session.get('unmatched') or session.get('waiting'))
                             and not session.get('finalised')),
            'csvs': _courier_csv_choices(folder, label_map), 'service_csv': _service_csv(folder, label_map),
            'runs': _run_choices(folder, map_name)}
    info['matching'] = info['matching'] or bool(session and not session.get('finalised') and any(
        r.get('choice') not in ('new', 'keep') for r in session.get('rebooked') or []))
    history = _history(folder, label_map)
    info['history'] = _history_view(folder, history)
    if request.method == 'GET':
        return _show('stitch.html', project=os.path.basename(folder), info=info)

    if (STITCH_JOBS.get(folder) or {}).get('state') == 'running':  # one stitch of a project at a time
        return _show('stitch.html', project=os.path.basename(folder), info=info,
                     error="Still stitching this project in the background: stitch again when it's done.")
    csv_upload = request.files.get('courier_csv')
    if csv_upload and csv_upload.filename:
        if not secure_filename(csv_upload.filename).lower().endswith('.csv'):
            return _show('stitch.html', project=os.path.basename(folder), info=info,
                         error=f"{csv_upload.filename} isn't a CSV. Drop the Open360 or OpenFreight CSV of this job.")
        source, problem = _keep_courier_csv(folder, map_name, label_map, csv_upload)
        if problem:
            return _show('stitch.html', project=os.path.basename(folder), info=info, error=problem)
    else:  # the file picked on the page as the one with the current services
        source = os.path.basename(request.form.get('service_csv', ''))
        source = source if source in {c['name'] for c in info['csvs']} else info['service_csv']
    if source and source != (label_map.get('files') or {}).get('service_csv'):
        label_map.setdefault('files', {})['service_csv'] = source  # kept: Finalise on the matching page uses it too
        _write_json(os.path.join(folder, map_name), label_map)
        log_stitch.info("Stitch %s: services and addresses from %s", os.path.basename(folder), source)
    # Built on an earlier stitch (the latest unless another is picked): its courier PDFs and choices come first, the
    # new ones after them, so nothing it placed is lost and a pack booked again is asked about
    base = _stitch_base(history, request.form.get('base'))
    base_layers = [list(layer) for layer in (base['layers'] if base else [])]
    in_base = {f for layer in base_layers for f in layer}
    added = []
    for upload in request.files.getlist('labels'):
        if upload and upload.filename:
            name = secure_filename(upload.filename) or 'courier-labels.pdf'
            if not name.lower().endswith('.pdf'):
                return _show('stitch.html', project=os.path.basename(folder), info=info,
                                       error=f"{upload.filename} isn't a PDF. Upload the label PDF from the courier portal.")
            if name in own:
                name = f"courier-{name}"
            name = _keep_upload(folder, name, upload.read(), added)  # kept with the project
            if name not in in_base and name not in added:
                added.append(name)
    for name in request.form.getlist('existing'):
        name = os.path.basename(name)
        if name in candidates and name not in in_base and name not in added:
            added.append(name)
    layers = base_layers + ([added] if added else [])
    names = [f for layer in layers for f in layer]
    pdfs = _courier_pdfs(folder, names)
    gone = [n for n in names if n not in {m for m, _ in pdfs}]
    if gone:
        return _show('stitch.html', project=os.path.basename(folder), info=info,
                     error=f"{', '.join(gone)} of the stitch you're building on isn't in the project folder any more: "
                           "put it back, or pick another stitch to build on.")
    if not added and not base:
        log_stitch.warning("Stitch %s: no courier label PDF chosen", os.path.basename(folder))
        return _show('stitch.html', project=os.path.basename(folder), info=info,
                               error="Choose the courier label PDF (upload it, or tick one already in this project).")
    log_stitch.info("Stitch %s: %s, new: %s", os.path.basename(folder),
                    f"built on stitch {base['id']} ({base['output']})" if base else "a fresh stitch", added or 'none')
    add_unmatched = request.form.get('unmatched', 'add') != 'leave'
    try:
        plan, session = _plan(folder, label_map, pdfs, add_unmatched, layers=layers,
                              rebook=dict(base['rebook'] or {}) if base else {},
                              base={'id': base['id'], 'output': base['output'], 'layers': len(base_layers)} if base else {})
        if not plan['complete']:
            # Something to match by hand: straight to the matching page; nothing is stitched until Finalise
            return redirect(url_for('stitch_match_page', project_name=os.path.basename(folder)))
        output_name, report, locked = _finalise(folder, label_map, pdfs, add_unmatched)
    except StitchError as e:
        log_stitch.warning("Stitch stopped: %s", e)
        return _show('stitch.html', project=os.path.basename(folder), info=info, error=str(e))
    info.update(latest=output_name, stitched=[output_name], matching=False,
                candidates=newest_first(folder, list(set(candidates) | {n for n, _ in pdfs})),
                history=_history_view(folder, _history(folder, label_map)))
    return _show('stitch.html', project=os.path.basename(folder), info=info, report=report,
                           files=added, locked=locked)


@app.route('/stitch/<project_name>/match')
def stitch_match_page(project_name):
    """Match by hand: unmatched courier labels on the left, packing labels still waiting on the right."""
    found = _stitch_project(project_name)
    if not found:
        return redirect(url_for('stitch_page', project_name=project_name))
    folder, _, label_map = found
    session = _read_json(_run_file(folder, 'session'), None)
    if not session:
        return redirect(url_for('stitch_page', project_name=project_name))
    return render_template('stitch_match.html', project=os.path.basename(folder), session=session,
                           session_json=json.dumps(session), job=label_map.get('consignment_reference'),
                           project_label=(label_map.get('project') or {}).get('name') or os.path.basename(folder))


_LABEL_IMAGES = {}


@app.route('/stitch/<project_name>/label/<int:index>.png')
def stitch_label_image(project_name, index):
    """An unmatched courier label as a picture for the matching page: upright, margins cropped (render_label)."""
    found = _stitch_project(project_name)
    if not found:
        return "Not found", 404
    folder = found[0]
    session = _read_json(_run_file(folder, 'session'), {})
    if request.args.get('list') == 'rebooked':  # a pack booked again: its earlier or its new courier label
        which = 'earlier' if request.args.get('which') == 'earlier' else 'new'
        rows = [r[which] for r in session.get('rebooked') or []]
    else:
        rows = session.get('unmatched') or []
    if not 0 <= index < len(rows):
        return "Not found", 404
    row, dpi = rows[index], 200 if request.args.get('size') == 'zoom' else 70
    path = os.path.join(folder, os.path.basename(row['file']))
    cache_key = (path, row['page'], dpi, os.path.getmtime(path) if os.path.exists(path) else 0)
    if cache_key not in _LABEL_IMAGES:
        try:
            doc = fitz.open(path)
            img = render_label(doc[row['page'] - 1], dpi=dpi)
            doc.close()
        except Exception:
            log_stitch.exception("Could not draw courier label %s p%s for the matching page", row['file'], row['page'])
            return "Not found", 404
        buf = io.BytesIO()
        img.save(buf, format="PNG", optimize=True)
        if len(_LABEL_IMAGES) > 400:
            _LABEL_IMAGES.clear()
        _LABEL_IMAGES[cache_key] = buf.getvalue()
    return send_file(io.BytesIO(_LABEL_IMAGES[cache_key]), mimetype='image/png', max_age=300)


def _valid_matches(folder, matches):
    """The hand-made matches ({courier page key: slot}) that still fit what's on the matching page."""
    session = _read_json(_run_file(folder, 'session'), {})
    known_keys = {u['key'] for u in session.get('unmatched') or []}
    known_slots = {w['item_reference'] for w in session.get('waiting') or []}
    return {k: v for k, v in (matches or {}).items() if k in known_keys and v in known_slots}, session, known_keys


def _save_rebook(folder, sent):
    """The choices made on the matching page for packs booked again ({new courier page key: 'new' | 'keep'}), kept in
    the session for Finalise. Only the packs it lists count."""
    path = _run_file(folder, 'session')
    session = _read_json(path, {})
    known = {r['new']['key'] for r in session.get('rebooked') or []}
    choices = dict(session.get('rebook_choices') or {})
    choices.update({k: v for k, v in (sent or {}).items() if k in known and v in ('new', 'keep')})
    session['rebook_choices'] = choices
    _write_json(path, session)
    return choices


def _save_matches(folder, matches, known_keys):
    """The page's pairs replace what was saved for its courier labels (a pair undone there is dropped too)."""
    saved = {k: v for k, v in _read_json(_run_file(folder, 'matches'), {}).items() if k not in known_keys}
    saved.update(matches)
    _write_json(_run_file(folder, 'matches'), saved)
    for k, v in matches.items():
        log_stitch.debug("  pair %s -> %s", k, v)


@app.route('/stitch/<project_name>/match', methods=['POST'])
def stitch_match_save(project_name):
    """Save changes: keeps the hand-made matches ({courier page key: slot}) for this project. Nothing is stitched
    (that's Finalise); the matching is just worked out again, which takes a moment."""
    found = _stitch_project(project_name)
    if not found:
        return {'error': "Project not found."}, 404
    folder, _, label_map = found
    if (STITCH_JOBS.get(folder) or {}).get('state') == 'running':
        return {'error': "Still stitching - wait for it to finish."}, 409
    body = request.get_json(silent=True) or {}
    sent = body.get('matches') or {}
    matches, session, known_keys = _valid_matches(folder, sent)
    log_stitch.info("Matching page save %s: %d pair(s) sent, %d valid (%d ignored: label or pack no longer waiting)",
                    os.path.basename(folder), len(sent), len(matches), len(sent) - len(matches))
    if not known_keys and not session.get('rebooked'):
        return {'error': "Nothing to match on this page any more: open it again."}, 409
    if known_keys:
        _save_matches(folder, matches, known_keys)
    _save_rebook(folder, body.get('rebook'))
    try:
        plan, _ = _plan(folder, label_map, _courier_pdfs(folder, session.get('files') or []))
    except StitchError as e:
        return {'error': str(e)}, 400
    return {'saved': len(matches), 'complete': plan['complete'], 'placed': len(plan['placed']),
            'unmatched': len(plan['unmatched']), 'waiting': len(plan['missing'])}


@app.route('/stitch/<project_name>/finalise', methods=['POST'])
def stitch_finalise(project_name):
    """Finalise: saves the matches sent with it, then stitches once, in the background, into a Complete Labels PDF
    that replaces the earlier one."""
    found = _stitch_project(project_name)
    if not found:
        return {'error': "Project not found."}, 404
    folder, _, label_map = found
    if (STITCH_JOBS.get(folder) or {}).get('state') == 'running':
        return {'error': "Still stitching - wait for it to finish."}, 409
    body = request.get_json(silent=True) or {}
    matches, session, known_keys = _valid_matches(folder, body.get('matches'))
    if known_keys and 'matches' in body:
        _save_matches(folder, matches, known_keys)
    choices = _save_rebook(folder, body.get('rebook'))
    undecided = [r['slot'] for r in session.get('rebooked') or [] if choices.get(r['new']['key']) not in ('new', 'keep')]
    if undecided:
        return {'error': f"Choose the new or the earlier courier label for {', '.join(undecided)} (booked again) first."}, 400
    add_unmatched = bool(body.get('add_unmatched', True))
    pdfs = _courier_pdfs(folder, session.get('files') or [])
    if not pdfs:
        return {'error': "The courier label PDFs aren't in the project folder any more: add them again."}, 400
    log_stitch.info("Finalise %s: %d new match(es), unmatched labels %s", os.path.basename(folder), len(matches),
                    "added 4-up" if add_unmatched else "left out")
    _start_finalise(folder, label_map, pdfs, add_unmatched, matched=len(matches))
    return {'state': 'running', 'saved': len(matches)}, 202


@app.route('/stitch/<project_name>/add', methods=['POST'])
def stitch_add_pdfs(project_name):
    """More courier label PDFs from the matching page: kept in the project, and the matching is worked out again with
    them and the ones already used. The earlier Complete Labels PDF is removed (it's out of date). If everything
    now matches, it's stitched straight away (in the background)."""
    found = _stitch_project(project_name)
    if not found:
        return {'error': "Project not found."}, 404
    folder, _, label_map = found
    if (STITCH_JOBS.get(folder) or {}).get('state') == 'running':
        return {'error': "Still stitching - wait for it to finish."}, 409
    session = _read_json(_run_file(folder, 'session'), {})
    own = {(label_map.get('files') or {}).get('packing_labels_pdf')}
    names = [os.path.basename(n) for n in session.get('files') or []]
    added = []
    for upload in request.files.getlist('labels'):
        if not (upload and upload.filename):
            continue
        name = secure_filename(upload.filename) or 'courier-labels.pdf'
        if not name.lower().endswith('.pdf'):
            return {'error': f"{upload.filename} isn't a PDF."}, 400
        if name in own or name.startswith("Complete Labels"):
            name = f"courier-{name}"
        name = _keep_upload(folder, name, upload.read(), added)
        if name not in names:
            names.append(name)
            added.append(name)
    if not added:
        return {'error': "Choose one or more courier label PDFs (new ones: these are in this stitch already)."}, 400
    log_stitch.info("Matching page: courier label PDF(s) added to %s: %s", os.path.basename(folder), added)
    locked = []  # every stitch's Complete Labels is kept
    # They join this stitch's own courier PDFs (after the ones of the stitch it builds on)
    layers = [list(layer) for layer in session.get('layers') or []]
    first_new = (session.get('base') or {}).get('layers') or 0
    if len(layers) <= first_new:
        layers.append([])
    layers[-1] += added
    pdfs = _courier_pdfs(folder, names)
    add_unmatched = session.get('added_unmatched', True)
    try:
        plan, _ = _plan(folder, label_map, pdfs, add_unmatched, layers=layers if session.get('layers') else None)
    except StitchError as e:
        return {'error': str(e)}, 400
    if plan['complete']:
        _start_finalise(folder, label_map, pdfs, add_unmatched, added_files=added)
        return {'state': 'running', 'added': added, 'complete': True, 'locked': locked}, 202
    return {'state': 'matching', 'added': added, 'complete': False, 'locked': locked,
            'unmatched': len(plan['unmatched']), 'waiting': len(plan['missing'])}


@app.route('/stitch/<project_name>/status')
def stitch_match_status(project_name):
    """The background stitch's state. With ?wait=1 it waits (up to 25 s) for the stitch to finish before answering,
    so the matching page asks once in a while instead of every second."""
    found = _stitch_project(project_name)
    if not found:
        return {'state': 'none'}
    job = STITCH_JOBS.get(found[0]) or {'state': 'none'}
    if request.args.get('wait') and job.get('state') == 'running' and found[0] in STITCH_DONE:
        STITCH_DONE[found[0]].wait(timeout=25)
        job = STITCH_JOBS.get(found[0]) or {'state': 'none'}
    return job


@app.route('/download/<folder_name>/<filename>')
def download_file(folder_name, filename):
    """Secure endpoint allowing users to pull individual output sheets from their specific project folder."""
    safe_folder = os.path.basename(folder_name)
    safe_filename = os.path.basename(filename)
    
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], safe_folder, safe_filename)
    
    if os.path.exists(file_path):
        return send_file(file_path, as_attachment=True)
        
    return "File Not Found", 404


def _sheet_outputs(folder_path, files=None):
    """A Packing Sheets project's outputs for Generate Labels (horizontal) and the Label Shuffler: its Final files
    (the Final file, and the Stage - n - Final files Sub-Group makes), newest first, and its Signature Links file
    (one per project). Returns (finals, signature or None)."""
    files = files if files is not None else os.listdir(folder_path)
    finals = newest_first(folder_path, [f for f in files if f.lower().endswith('.xlsx') and not f.startswith('~$')
                                        and re.match(r'(Stage - \d+ - )?Final ', f)])
    signature = next((f for f in newest_first(folder_path, files)
                      if f.lower().startswith('signature links') and f.lower().endswith(('.xlsx', '.xlsm'))), None)
    return finals, signature


def _keep_used_copy(filepath, project_dir, filename, time_stamp, log):
    """After Generate into a Packing Sheets project: the page's copy of the Final file goes when it's the same as the
    project's own; when it was changed (Open Excel on the page), it's kept in the project as 'Used for labels - <Final
    file> - <time>.xlsx', so the edits aren't lost and the project shows what the labels came from. Returns that name,
    or None. 'Used ...' isn't read as a Final file (_sheet_outputs)."""
    if not os.path.exists(filepath):
        return None
    finals, _ = _sheet_outputs(project_dir)
    original = next((f for f in finals if secure_filename(f) == filename), None)
    if original and filecmp.cmp(filepath, os.path.join(project_dir, original), shallow=False):
        os.remove(filepath)
        return None
    name = free_name(project_dir, f"Used for labels - {os.path.splitext(original or filename)[0]} - {time_stamp}.xlsx")
    shutil.move(filepath, os.path.join(project_dir, name))
    log.info("  the Final file was changed on this page: kept as %s", name)
    return name


def _sheet_project(name):
    """name when it's one of the Packing Sheets projects with a Final file (_sheet_projects), else '': a project name
    sent by a form is only ever one of those, never '.', '..' or another folder, so Generate can't write into (or,
    on a failure, clear) anything else."""
    name = os.path.basename(str(name or '').strip())
    if not name or name.startswith('.'):
        return ''
    return name if any(p['name'] == name for p in _sheet_projects()) else ''


def _sheet_projects():
    """The Packing Sheets projects that have a Final file, newest first, for 'use a project' on Generate Labels:
    [{'name', 'label', 'finals', 'signature'}]."""
    out = []
    root = app.config['UPLOAD_FOLDER']
    for name in os.listdir(root) if os.path.isdir(root) else []:
        path = os.path.join(root, name)
        if not os.path.isdir(path) or ('_Job-' not in name and not any(f.startswith('Packing Sheet_') for f in os.listdir(path))):
            continue
        finals, signature = _sheet_outputs(path)
        if finals:
            project, _, job = re.sub(r'_\d{6}_\d{4}$', '', name).partition('_Job-')
            out.append({'name': name, 'label': f"{job} | {project}" if job else project,  # as on the dashboard
                        'finals': finals, 'signature': signature, 'time': os.path.getmtime(path)})
    return sorted(out, key=lambda p: -p['time'])


def _courier_csvs(folder_path, files):
    """The project's courier CSVs by kind ({'open360': name, 'openfreight': name}, read from their header rows) and
    its newest recipe (write_csv_recipe), or None."""
    import csv as csv_module
    kinds = {}
    for f in files:
        if f.lower().endswith('.csv'):
            kind = None
            # The app writes UTF-8; Excel's "CSV (Comma delimited)" saves in Windows' own code page, so a CSV
            # edited and saved in Excel is still known for what it is
            for encoding in ('utf-8-sig', 'cp1252'):
                try:
                    with open(os.path.join(folder_path, f), encoding=encoding, newline='') as fh:
                        kind = csv_kind(next(csv_module.reader(fh), []))
                    break
                except UnicodeDecodeError:
                    continue
                except OSError:
                    break
            if kind and kind not in kinds:
                kinds[kind] = f
    recipes = newest_first(folder_path, [f for f in files if f.endswith(RECIPE_SUFFIX)])
    recipe = recipes[0] if recipes else None
    # Several runs in a project: the newest run's own CSVs (named in its recipe), so another run's file isn't taken
    # for this run's
    made = (_read_json(os.path.join(folder_path, recipe), {}) or {}).get('made') if recipe else None
    if made:
        kinds = {k: n for k, n in made.items() if k in CSV_KINDS and n in files}
    return kinds, recipe


@app.route('/project/<folder_name>/courier-csv', methods=['POST'])
def make_other_csv(folder_name):
    """The courier CSV kind a project doesn't have yet, made from its recipe in the same folder (a few ms), then back
    to the dashboard with the project open at its courier CSVs and the new file marked."""
    folder = os.path.join(app.config['UPLOAD_FOLDER'], os.path.basename(folder_name))
    kind = request.form.get('kind', '')
    if not os.path.isdir(folder) or kind not in CSV_KINDS:
        abort(404)
    files = os.listdir(folder)
    kinds, recipe = _courier_csvs(folder, files)
    if not recipe:
        return "This project has no courier CSV details saved (it was made before they were kept). Generate it again.", 400
    if kind in kinds:
        return redirect(url_for('dashboard', open=os.path.basename(folder), new=kinds[kind]) + '#dashboard-section')
    # The new CSV is made from what Generate saved. A courier CSV changed since (edited in Excel, or replaced on the
    # Stitch page) has changes the new one won't: say so on the card first, and make it only when asked again
    recipe_time = os.path.getmtime(os.path.join(folder, recipe))
    changed = [f for f in kinds.values() if os.path.getmtime(os.path.join(folder, f)) > recipe_time + 2]
    if changed and request.form.get('confirm') != '1':
        return redirect(url_for('dashboard', open=os.path.basename(folder), stale=changed[0]) + '#dashboard-section')
    started = time.perf_counter()
    name = csv_from_recipe(folder, recipe, kind)
    # The label map lists every courier CSV, so Stitch Labels and the Open360 codes know the new one too
    maps = newest_first(folder, [f for f in files if f.endswith('.labelmap.json')])
    if maps:
        label_map = _read_json(os.path.join(folder, maps[0]), None)
        if label_map:
            lf = label_map.setdefault('files', {})
            lf['courier_csvs'] = list(dict.fromkeys(list(lf.get('courier_csvs') or [lf.get('courier_csv')]) + [name]))
            if kind == 'open360' and not lf.get('open360_csv'):
                lf['open360_csv'] = name
            _write_json(os.path.join(folder, maps[0]), label_map)
    _record(folder, 'courier_csv', [name], kind=kind)
    log_pack.info("%s CSV made from %s in %s: %s (%.0f ms)", CSV_KINDS[kind], recipe, os.path.basename(folder), name,
                  (time.perf_counter() - started) * 1000)
    return redirect(url_for('dashboard', open=os.path.basename(folder), new=name) + '#dashboard-section')


def _features_from_files(folder_name, files):
    """What a project from before records were kept was made with, read from its files' names."""
    pdfs = [f for f in files if f.lower().endswith('.pdf')]
    csvs = [f for f in files if f.lower().endswith('.csv')]
    has_map = any(f.endswith('.labelmap.json') for f in files)
    found = set()
    if '_Job-' in folder_name or any(f.startswith('Packing Sheet_') for f in files):
        found.add('packing_sheets')
    if any('_Shuffled' in f for f in pdfs):
        found.add('shuffler')
    if has_map or any(f.startswith(('Packing Labels', 'Complete Labels')) for f in pdfs):
        found.add('labels')
    if csvs and not pdfs and not has_map:
        found.add('courier_import')
    return found


def _record(folder, feature, files=(), **details):
    """project_record.record, starting a project's first record from what its files show (an older project)."""
    project_record.record(folder, feature, files, seed=lambda: _features_from_files(os.path.basename(folder), os.listdir(folder)),
                          **details)


@app.route('/')
def dashboard():
    """Main dashboard displaying job history."""
    projects = []
    if os.path.exists(app.config['UPLOAD_FOLDER']):
        for folder_name in os.listdir(app.config['UPLOAD_FOLDER']):
            folder_path = os.path.join(app.config['UPLOAD_FOLDER'], folder_name)
            if os.path.isdir(folder_path):
                
                # Get files inside the project
                files = os.listdir(folder_path)
                
                # --- THE ZOMBIE SWEEPER ---
                if len(files) == 0:
                    try:
                        # If Windows has finally unlocked the folder, delete it permanently!
                        shutil.rmdir(folder_path, ignore_errors=True)
                    except Exception:
                        pass
                    continue # Always skip showing empty folders in the UI

                # --- FILTER AND GROUP FILES ---
                files = newest_first(folder_path, files)  # last modified first
                display_files = [f for f in files if not f.endswith('.json')]
                # Sort JSON files by creation time (newest first)
                json_files = sorted([f for f in files if f.endswith('.json') and not f.endswith(('.labelmap.json', RECIPE_SUFFIX))
                                     and not _stitch_file(f) and f != project_record.RECORD_FILE], key=lambda x: os.path.getctime(os.path.join(folder_path, x)), reverse=True )

                
                excel_files = [f for f in display_files if f.lower().endswith(('.xlsx', '.xls'))]
                pdf_files = [f for f in display_files if f.lower().endswith('.pdf')]
                csv_files = [f for f in display_files if f.lower().endswith('.csv')]
                
                # Get human-readable date
                timestamp = os.path.getctime(folder_path)
                date_str = datetime.fromtimestamp(timestamp).strftime('%Y-%m-%d %H:%M')

                # The project name the user gave (the folder's name without the job and the time it was made), and
                # its job number: shown as 'J477130 | Macpac'
                display_name = re.sub(r'_\d{6}_\d{4}$', '', folder_name.split('_Job-')[0] if '_Job-' in folder_name else folder_name)
                job_id = _project_job(folder_path, files, display_name)
                        
                has_label_map = any(f.endswith('.labelmap.json') for f in files)
                csv_kinds, csv_recipe = _courier_csvs(folder_path, files) if csv_files else ({}, None)

                # What the project was made with: its record (project_record.json, written by each tool), else, for a
                # project from before records were kept, read from its files. It sets the card's colours (the same as
                # the tools' tiles on Home, sharing the band) and which buttons it offers.
                features = project_record.features(folder_path)
                if features is None:
                    features = _features_from_files(folder_name, files)
                kinds = [k for f, k in (('packing_sheets', 'sheets'), ('shuffler', 'shuffler'), ('labels', 'labels'),
                                        ('courier_import', 'import')) if f in features] or (['labels'] if pdf_files else ['sheets'])
                courier_only = 'courier_import' in features and 'labels' not in features and 'packing_sheets' not in features

                projects.append({
                    "name": folder_name,          
                    "display_name": display_name, 
                    "date": date_str,
                    "timestamp": timestamp,
                    "job_id": job_id,
                    "excel_files": excel_files,  # Pass the grouped Excel files
                    "pdf_files": pdf_files,       # Pass the grouped PDFs
                    "csv_files": csv_files,
                    "has_label_map": has_label_map,
                    "courier_only": courier_only,  # Courier Import: the courier CSV only, nothing to stitch or sub-group
                    "kinds": kinds,
                    # Only one kind of courier CSV and the details to make the other: offer it
                    "csv_missing": next((k for k in CSV_KINDS if k not in csv_kinds), None)
                                   if csv_recipe and len(csv_kinds) == 1 else None,
                    "json_files": json_files,    # Pass the grouped JSON files
                    # ACR labels projects only: Cut & Stack with the Zebra labels PDF by its generated name ('ACR Labels
                    # 2 - J… .pdf', the newest), so the button keeps working after every Cut & Stack ('Cut and Stack N
                    # - …' sits beside it and is never picked)
                    "acr_pdf": next((f for f in pdf_files if ACR_LABELS_PDF.match(f)), None)
                               if 'acr_labels' in features else None,
                    # Cut & Stack projects: the PDF it imposed, so the card's button does it again with the same PDF
                    "cut_source": _cut_stack_source(folder_path, pdf_files) if 'cut_stack' in features else None,
                    # Packing Sheets projects: Generate Labels from a Final file, the Label Shuffler with its Signature Links
                    **dict(zip(('final_files', 'signature_file'),
                               _sheet_outputs(folder_path, files) if 'sheets' in kinds else ([], None))),
                })
                
    # Sort projects newest to oldest
    projects.sort(key=lambda x: x['timestamp'], reverse=True)
    
    return render_template('index.html', projects=projects, csv_kinds=CSV_KINDS,
                           open_project=request.args.get('open', ''), new_file=request.args.get('new', ''),
                           stale_csv=request.args.get('stale', ''))

@app.route('/delete/<folder_name>', methods=['POST'])
def delete_project(folder_name):
    """Aggressively deletes a specific project folder."""
    safe_folder = os.path.basename(folder_name)
    folder_path = os.path.join(app.config['UPLOAD_FOLDER'], safe_folder)
    
    if os.path.exists(folder_path) and os.path.isdir(folder_path):
        # 1. Forcefully delete all files inside and strip read-only locks
        for root, dirs, files in os.walk(folder_path, topdown=False):
            for name in files:
                file_path = os.path.join(root, name)
                try:
                    os.chmod(file_path, stat.S_IWRITE)
                    os.remove(file_path)
                except Exception:
                    pass
        try:
            shutil.rmtree(folder_path)
        except Exception as e1:
            print(f"[DEBUG] FAILED: shutil.rmtree error -> {e1}")
            print("[DEBUG] Falling back to Method B (os.rmdir)...")
            
    return redirect(url_for('dashboard'))
@app.route('/delete_file/<folder_name>/<filename>', methods=['POST'])
def delete_single_file(folder_name, filename):
    """Deletes a specific file inside a project."""
    safe_folder = os.path.basename(folder_name)
    safe_filename = os.path.basename(filename)
    
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], safe_folder, safe_filename)
    
    if os.path.exists(file_path):
        try:
            os.chmod(file_path, stat.S_IWRITE)
            os.remove(file_path)
        except Exception as e:
            print(f"[DEBUG] Could not delete file: {e}")
            
            
    return redirect(url_for('dashboard'))

@app.route('/open_local/<folder_name>/<filename>')
def open_local_file(folder_name, filename):
    """Commands Windows to open the file directly using its default application."""
    safe_folder = os.path.basename(folder_name)
    safe_filename = os.path.basename(filename)
    
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], safe_folder, safe_filename)
    
    if os.path.exists(file_path):
        try:
            # os.startfile is a built-in Windows command that opens a file natively
            os.startfile(file_path)
        except Exception as e:
            print(f"[DEBUG] Could not open file locally: {e}")

    return '', 204  # Prevents the browser from reloading the page

@app.route('/discard_upload', methods=['POST'])
def discard_upload():
    """Deletes a scanned-but-never-generated upload when the user leaves the page."""
    safe_filename = os.path.basename(request.form.get('filename', ''))
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], safe_filename)
    if safe_filename.lower().endswith(('.xlsx', '.xls')) and os.path.isfile(file_path):
        # Not at once: a refresh also leaves the page, and comes straight back to it (which keeps the upload)
        _discard_later(file_path, lambda: os.path.isfile(file_path) and force_delete_upload(file_path))
    return '', 204

@app.route('/discard_project', methods=['POST'])
def discard_project():
    """Deletes a Label Shuffler project folder the user left before generating anything."""
    safe_folder = os.path.basename(request.form.get('project', ''))
    folder_path = os.path.join(PROJECTS_FOLDER, safe_folder)
    if safe_folder not in ('', '.', '..') and os.path.isdir(folder_path) and is_abandoned_project(folder_path):
        _discard_later(folder_path, lambda: os.path.isdir(folder_path) and is_abandoned_project(folder_path)
                       and force_delete_project(folder_path))
    return '', 204

@app.route('/open_upload/<filename>')
def open_upload_file(filename):
    """Same as /open_local, but for a freshly-uploaded file that still sits directly in the
    uploads root (Distribution Mapper flow, before a project folder is created at /generate)."""
    safe_filename = os.path.basename(filename)
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], safe_filename)

    if os.path.exists(file_path):
        try:
            os.startfile(file_path)
        except Exception as e:
            print(f"[DEBUG] Could not open file locally: {e}")

    return '', 204  # Prevents the browser from reloading the page

@app.route('/subgroup/<project_name>', methods=['GET', 'POST'])
def setup_subgroup(project_name):
    safe_project = os.path.basename(project_name)
    project_dir = os.path.join(app.config['UPLOAD_FOLDER'], safe_project)

    # ADD THIS: Get the specific JSON file chosen by the user (defaults to project_metadata.json)
    target_json = request.values.get('target_json')
    # 2. Dynamic Fallback: If target_json is missing, grab the first available .json file in the project folder
    if not target_json or target_json == 'default':
        json_files = [f for f in os.listdir(project_dir) if f.endswith('.json') and not f.endswith(('.labelmap.json', RECIPE_SUFFIX))
                      and not _stitch_file(f) and f != project_record.RECORD_FILE]
        target_json = json_files[0] if json_files else f"{safe_project}.json"
        log_subgroup.debug("Sub-Group %s: no details file chosen, using %s", safe_project, target_json)
    metadata_path = os.path.join(project_dir, target_json)
    
    

    
    if not os.path.exists(metadata_path):
        return "Metadata not found for this project. Cannot create sub-groups.", 404
        
    with open(metadata_path, 'r') as f:
        metadata = json.load(f)
        
    if request.method == 'POST':
        # 1. Grab the list of selected tabs
        selected_tabs = request.form.getlist('selected_tabs[]')
        
        # 2. Build a clean dictionary of instructions for the engine
        subgroup_instructions = {}
        
        for tab in selected_tabs:
            item_row = int(request.form.get(f'item_row_{tab}'))
            selected_packs = request.form.getlist(f'target_pack_{tab}[]')
            
            tab_instructions = {
                "item_row": item_row,
                "packs": {}
            }
            
            for pack in selected_packs:
                # Grab the paired arrays of start and end numbers
                starts = request.form.getlist(f'start_item_{tab}_{pack}[]')
                ends = request.form.getlist(f'end_item_{tab}_{pack}[]')
                
                # Zip them together into neat pairs (e.g., [[1, 5], [6, 10]])
                ranges = [[int(s), int(e)] for s, e in zip(starts, ends) if s and e]
                
                if ranges:
                    tab_instructions["packs"][pack] = ranges
                    
            if tab_instructions["packs"]:
                subgroup_instructions[tab] = tab_instructions
                
        started = time.perf_counter()
        log_subgroup.info("Sub-Group %s from %s: %s", safe_project, target_json,
                          "; ".join(f"tab {t} (item row {i['item_row']}): " +
                                    ", ".join(f"pack {p} items {' '.join(f'{a}-{b}' for a, b in r)}" for p, r in i['packs'].items())
                                    for t, i in subgroup_instructions.items()) or "nothing chosen")

        # 3. Trigger the Engine
        try:
            before = set(os.listdir(project_dir))
            execute_subgroups(project_dir, metadata, subgroup_instructions)
            made = sorted(set(os.listdir(project_dir)) - before)
            _record(project_dir, 'sub_group', made,
                                  tabs=sorted(subgroup_instructions) if isinstance(subgroup_instructions, dict) else None)
            log_subgroup.info("Sub-Group done in %.2fs: %s", time.perf_counter() - started, ", ".join(made) or "no new files")
        except SubgroupValidationError as e:
            log_subgroup.warning("Sub-Group stopped: %s", e)
            return render_template('sub-group.html', project_name=project_name, metadata=metadata,
                                   metadata_json=json.dumps(metadata), target_json=target_json,
                                   error=str(e))

        # 4. Redirect back to dashboard upon completion
        return redirect(url_for('dashboard'))
        
    return render_template('sub-group.html', project_name=project_name, metadata=metadata, metadata_json=json.dumps(metadata), target_json=target_json)

@app.route('/pdf', methods=['GET', 'POST'])
def pdf_engine():
    kept = _kept_view()
    if kept:
        return kept
    os.makedirs(PROJECTS_FOLDER, exist_ok=True)
    
    if request.method == 'POST':
        step = request.form.get('step')
        
       # STEP 1: Process Excel and Project Name
        if step == '1':
            excel_file = request.files.get('excel_file')
            existing_project = request.form.get('existing_project')
            new_project = _project_name(request.form.get('new_project'), '') or None
            job_number = re.sub(r'\s+', '', request.form.get('job_number', '')).upper()
            if new_project and not JOB_NUMBER.match(job_number):
                # The dashboard shows each project's job number: a new project has nothing else to read it from
                return _show('pdf.html', **_shuffler_step1(), new_project=new_project, job_number=job_number,
                             error="Type the job number of this project, e.g. J476523.")
            time_stamp = datetime.now().strftime("%y%m%d_%H%M")
            safe_project_name = clean_file_name(new_project)
            final_folder_name = f"{safe_project_name}_{time_stamp}"

            
            project_name = final_folder_name.strip() if new_project and new_project.strip() else existing_project
            
            if not project_name:
                return "Please select or enter a Project Name.", 400
            
            # --- THE FIX: Point directly to the final Project Folder ---
            project_folder = os.path.join(PROJECTS_FOLDER, os.path.basename(project_name))
            os.makedirs(project_folder, exist_ok=True)
            if new_project:
                project_record.set_job(project_folder, job_series(job_number))
                log_shuffler.info("New project %s, job %s", os.path.basename(project_folder), job_series(job_number))

            excel_path = None
            
            # Scenario A: User uploaded a new file (Save it directly to the project folder)
            if excel_file and excel_file.filename != '':
                filename = secure_filename(excel_file.filename)
                excel_path = os.path.join(project_folder, filename)
                excel_file.save(excel_path)
            
            # Scenario B: Existing project selected (Just point to the file already in the folder!)
            elif existing_project:
                # If we got here from the duplicate modal's "Recheck File" button, it tells us
                # the exact filename to reload instead of guessing by naming convention.
                resume_filename = request.form.get('resume_filename')
                if resume_filename:
                    candidate_path = os.path.join(project_folder, secure_filename(resume_filename))
                    if os.path.exists(candidate_path):
                        excel_path = candidate_path

                if not excel_path and os.path.exists(project_folder):
                    for f in os.listdir(project_folder):
                        if f.lower().startswith("signature links") and (f.lower().endswith(".xlsx") or f.lower().endswith(".xls")):
                            excel_path = os.path.join(project_folder, f)
                            break
                            
            # Failsafe if no file was uploaded AND no file was found
            if not excel_path or not os.path.exists(excel_path):
                return "No Signature links file found or uploaded. Please try again.", 400
            
            tabs_data = {}
            duplicate_errors = []
            installer_tabs = []
            try:
                with pd.ExcelFile(excel_path) as xls:
                    installer_tabs = sorted({tab for tab, _ in read_divider_barcodes(xls)})
                    for sheet in xls.sheet_names:
                        if sheet in NOT_STORE_TABS:
                            continue  # divider barcodes / the Label Plugin: not a tab of store codes
                        df = pd.read_excel(xls, sheet_name=sheet)
                        packs = df.columns[1:].tolist()
                        tabs_data[sheet] = packs
                        # --- CHECK FOR DUPLICATE STORE NAMES (COLUMN 0) ---
                        if not df.empty:
                            # Store names live in column 0
                            store_col = df.iloc[:, 0].dropna().astype(str).str.strip()
                            store_col = store_col[store_col.str.lower() != 'nan']  # Remove string 'nan'
                            store_col = store_col.apply(clean_store_name)

                            # Identify duplicates
                            dupes = store_col[store_col.duplicated()].unique().tolist()
                            if dupes:
                                duplicate_errors.append(f"Tab '{sheet}': {', '.join(dupes)}")
            except Exception as e:
                return f"Error reading Excel file: {e}", 500
            # --- HALT PROCESS IF DUPLICATES EXIST ---
            if duplicate_errors:
                # NOTE: We deliberately do NOT delete project_folder here. Deleting it used to
                # wipe out prior work whenever an existing project's replacement Excel still had
                # duplicates. The folder and the uploaded file are left in place so the user can
                # open the file, fix it, and recheck without losing anything.

                # Reload project list to safely render Step 1 again
                projects_info = {}
                if os.path.exists(PROJECTS_FOLDER):
                    for folder_name in os.listdir(PROJECTS_FOLDER):
                        folder_path = os.path.join(PROJECTS_FOLDER, folder_name)
                        if os.path.isdir(folder_path):
                            sig_file = None
                            for f in os.listdir(folder_path):
                                if f.lower().startswith("signature links") and (f.lower().endswith(".xlsx") or f.lower().endswith(".xls")):
                                    sig_file = f
                                    break
                            projects_info[folder_name] = sig_file

                projects_json = script_json(projects_info)

                log_shuffler.warning("Signature Links %s: duplicate store names: %s", os.path.basename(excel_path),
                                     "; ".join(map(str, duplicate_errors)))
                # Re-render Step 1 with duplicate errors, plus enough context for the
                # "Open Excel File" / "Recheck File" buttons to target the exact file.
                return _show('pdf.html',
                                       step=1,
                                       existing_projects=list(projects_info.keys()),
                                       projects_json=projects_json,
                                       duplicate_errors=duplicate_errors,
                                       duplicate_project_name=os.path.basename(project_folder),
                                       duplicate_excel_filename=os.path.basename(excel_path))
                
            log_shuffler.info("Signature Links %s for %s: %s", os.path.basename(excel_path), project_name,
                              {t: len(p) for t, p in tabs_data.items()})
            return _show('pdf.html', step=2, tabs_data=tabs_data, excel_path=excel_path, project_name=project_name, installer_tabs=installer_tabs)
            
        # STEP 2: Process the PDFs and Go to Success Screen
        elif step == '2':
            excel_path = request.form.get('excel_path')
            project_name = request.form.get('project_name')
            # Close any copy of the Signature Links file open in Excel, without saving
            if excel_path and os.path.isfile(excel_path):
                close_if_open_elsewhere(excel_path)
            temp_dir = os.path.join(BASE_DIR, 'temp_pdf_engine')
            os.makedirs(temp_dir, exist_ok=True)
            # ---> THE FIX: Define project_folder HERE, before any loops!
            project_folder = os.path.join(PROJECTS_FOLDER, os.path.basename(project_name))
            os.makedirs(project_folder, exist_ok=True)

            all_sheets_data = {}
            barcode_lookup = {}

            try:
                with pd.ExcelFile(excel_path) as xls:
                    barcode_lookup = read_divider_barcodes(xls)
                    for sheet in xls.sheet_names:
                        all_sheets_data[sheet] = pd.read_excel(xls, sheet_name=sheet)
            except Exception as e:
                return f"Could not load Excel file for mapping: {e}", 500

            generated_files = []
            attached = []  # (held copy, its name): every label PDF attached, kept in the project (_keep_attached_pdfs)
            # Only the PDFs actually attached; each is a step of the overlay's bar (progress.py)
            uploads = [(k, f) for k, f in request.files.items() if k.startswith('pdf---') and f and f.filename]
            started = time.perf_counter()
            log_shuffler.info("Shuffle %s: %d PDF(s) with %s", os.path.basename(project_name), len(uploads),
                              os.path.basename(excel_path or ''))
            for done, (key, file) in enumerate(uploads):
                progress.stage(f"Shuffling {file.filename} ({done + 1} of {len(uploads)})",
                               5 + 90 * done / len(uploads), 5 + 90 * (done + 1) / len(uploads))
                if key.count('---') == 2:  # pdf---<tab>---<pack>
                    parts = key.split('---')
                    
                    if len(parts) == 3:
                        tab_name = parts[1]
                        pack_name = parts[2]
                        
                        df = all_sheets_data.get(tab_name)
                        
                        # Failsafe: Prevent crashes if the tab name is completely invalid
                        if df is None:
                            log_shuffler.warning("  %s: no tab '%s' in the Signature Links file: skipped", file.filename, tab_name)
                            continue 
                        
                        # 1. Build the mapping for THIS specific tab and pack
                        store_mapping = {}
                        
                        # Failsafe: Prevent KeyErrors if the pack name isn't found
                        if pack_name not in df.columns:
                            log_shuffler.warning("  %s: no pack '%s' in tab '%s' of the Signature Links file: skipped",
                                                 file.filename, pack_name, tab_name)
                            continue
                            
                        for index, row in df.iterrows():
                            store_cell = str(row.iloc[0]).strip()
                            code_cell = str(row[pack_name]).strip()
                            
                            if store_cell != 'nan' and code_cell != 'nan':
                                store_mapping[store_cell] = code_cell

                        # 2. Check the divider flag from the form
                        checkbox_key = f"divider---{tab_name}---{pack_name}"
                        add_dividers_flag = request.form.get(checkbox_key) == "true"
                        
                        # 3. Generate the clean "_Shuffled" filename
                        safe_orig = secure_filename(file.filename)
                        name_part, ext_part = os.path.splitext(safe_orig) 
                        final_filename = f"{name_part}_Shuffled{ext_part}"
                        
                        # 4. Define Paths & Save temp file
                        temp_pdf_path = os.path.join(temp_dir, secure_filename(file.filename))
                        output_pdf_path = os.path.join(project_folder, final_filename)
                        file.save(temp_pdf_path)
                        
                        # 5. Run the Engine!
                        process_and_shuffle_pdf(
                            input_pdf_path=temp_pdf_path,
                            store_mapping=store_mapping,
                            output_pdf_path=output_pdf_path,
                            signature_header=pack_name,
                            add_dividers=add_dividers_flag,
                            # Installer tabs only: job-number barcodes on each code's divider
                            divider_barcodes=barcode_lookup.get((tab_name, pack_name)) if add_dividers_flag else None
                        )
                        
                        # Log it for the download screen
                        generated_files.append(final_filename)
                        log_shuffler.info("  %s (tab %s, pack %s%s) -> %s", file.filename, tab_name, pack_name,
                                          ", divider sheets" if add_dividers_flag else "", final_filename)
                        # The attached PDF is kept for the project (moved in once every shuffled PDF is written, so
                        # none of those can replace it); held under its own name, as the next upload may share it
                        held = f"{temp_pdf_path}.{len(attached)}.held"
                        os.replace(temp_pdf_path, held)
                        attached.append((held, safe_orig))

            _keep_attached_pdfs(attached, project_folder, log_shuffler)
            try:
                shutil.rmtree(temp_dir)
            except Exception:
                pass

            if generated_files:
                _record(project_folder, 'shuffler', generated_files)
            log_shuffler.info("Shuffle done in %.2fs: %d file(s) in %s", time.perf_counter() - started,
                              len(generated_files), os.path.basename(project_folder))
            return _show('pdf.html', step=3, project_name=project_name, generated_files=generated_files)

    chosen = os.path.basename(request.args.get('project', ''))  # from the dashboard's Label Shuffler button
    step1 = _shuffler_step1()
    return _show('pdf.html', **step1, chosen=chosen if chosen in step1['existing_projects'] else '')


def _keep_attached_pdfs(held, project_folder, log):
    """Every upload ends up in its project: the label PDFs attached to the Label Shuffler stay beside the shuffled ones
    made from them, under their own names. held: [(held copy, name)]. One already there with the same content (shuffled
    again) isn't kept twice; a different file with that name is never replaced ('name (2).pdf')."""
    for path, name in held:
        target = os.path.join(project_folder, name)
        try:
            if os.path.exists(target) and filecmp.cmp(path, target, shallow=False):
                continue
            shutil.move(path, os.path.join(project_folder, unused_name(project_folder, name)))
        except OSError as e:
            log.warning("  couldn't keep the attached PDF %s in the project: %s", name, e)


def _shuffler_step1():
    """Step 1 of the Label Shuffler: the projects to pick from, with each one's Signature Links file."""
    projects_info = {}
    if os.path.exists(PROJECTS_FOLDER):
        for folder_name in os.listdir(PROJECTS_FOLDER):
            folder_path = os.path.join(PROJECTS_FOLDER, folder_name)
            if os.path.isdir(folder_path):
                sig_file = None
                for f in os.listdir(folder_path):
                    # FIXED: Case-insensitive check for the GET request as well
                    if f.lower().startswith("signature links") and (f.lower().endswith(".xlsx") or f.lower().endswith(".xls")):
                        sig_file = f
                        break
                projects_info[folder_name] = sig_file
                
    return {'step': 1, 'existing_projects': list(projects_info.keys()), 'projects_json': script_json(projects_info)}


# Make sure you have an upload folder configured in your app
# app.config['UPLOAD_FOLDER'] = 'uploads/'



def _edits_field(form):
    try:
        data = json.loads(form.get('consignment_edits') or '{}')
    except ValueError:
        return {}
    return data if isinstance(data, dict) else {}


def _tab_layouts(form, tabs):
    """Each tab's item-box layout, as its own Customize Cell Layout set it ('attribute_order::<tab>': the blocks top
    to bottom). A tab's rows of the file differ from another's ('row_4' is Kinds in one, a description in another),
    so each has its own. A tab with none sent uses the page's 'attribute_order'. {tab: [blocks]}"""
    out = {}
    for tab in tabs:
        blocks = [b for b in str(form.get(f'attribute_order::{tab}') or '').split(',') if b and b != 'empty']
        if blocks:
            out[tab] = blocks
    return out


def _consignment_edits(form):
    """Edits made in the preview's consignment table, sent back as JSON in a hidden field."""
    return {str(k): v for k, v in _edits_field(form).items() if isinstance(v, dict)}


def _signature_path(filepath):
    """Where the Signature Links file uploaded with a horizontal distribution file is kept until Generate."""
    return filepath + '.signature.xlsx'


def _signature_for(filepath):
    """The Signature Links file uploaded with this distribution file (read_signature_file), or None."""
    path = _signature_path(filepath)
    if not os.path.isfile(path):
        return None
    try:
        return read_signature_file(path)
    except Exception as e:
        log_pack.warning("  Signature Links file %s couldn't be read: %s", os.path.basename(path), e)
        return None


def _read_tab(filepath, header_row, tab, columns=None, mode='labels', tab_no=1):
    """parse_packing_data() (Courier Import: read_allocation(); horizontal files: read_horizontal()), plus store
    names for files whose only address info is one combined cell. columns: the tab's Column mapping set by hand in
    the preview (_column_choices). tab_no: the tab's place among the selected tabs (T1, T2 … in references)."""
    if mode == 'horizontal':
        pack_groups, last_row, found_headers, warnings = read_horizontal(filepath, header_row, tab, columns, tab_no,
                                                                         _signature_for(filepath))
        return fill_store_names(pack_groups), last_row, found_headers, warnings
    read = read_allocation if mode == 'courier' else parse_packing_data
    pack_groups, last_row, found_headers, warnings = read(filepath, header_row, sheet_name=tab, columns=columns)
    return fill_store_names(pack_groups), last_row, found_headers, warnings


def _column_choices(form, tab, mode='labels'):
    """The preview's Column mapping for a tab: {field: column letter, or '-' for not used}; automatic ones left out.
    Sent as 'colmap::<tab>::<field>' (the page also puts back what was chosen for this file last time). Courier
    Import's fields are the address list's, and 'pack_<n>' for its pack columns."""
    choices = {}
    prefix = f'colmap::{tab}::'
    if mode in ('courier', 'horizontal'):
        fields = [k[len(prefix):] for k in form if k.startswith(prefix)]
        fields = [f for f in fields if f in IMPORT_FIELD_NAMES or PACK_FIELD.match(f)]
    else:
        fields = [f for f, _, _ in MAPPABLE_FIELDS]
    for field in fields:
        value = form.get(prefix + field, '').strip().upper()
        if value == '-' or re.fullmatch(r'[A-Z]{1,3}', value):
            choices[field] = value
    return choices


def _mapping_view(filepath, header_row, tab, choices, mode='labels'):
    """What the Column mapping shows for a tab: each field, the header it's matched to and that header's cell."""
    try:
        columns = header_columns(filepath, header_row, tab)
    except Exception as e:
        log_pack.warning("  tab %s: couldn't read header row %s for the column mapping: %s", tab, header_row, e)
        columns = []
    text_of = dict(columns)
    if mode in ('courier', 'horizontal'):
        try:
            found, packs, _ = scan_columns(filepath, header_row, tab)
        except Exception as e:
            log_import.warning("  tab %s: couldn't find the columns in header row %s: %s", tab, header_row, e)
            found, packs = {}, {}
        auto = {f: get_column_letter(i) for f, i in found.items()} | {f"pack_{n}": get_column_letter(i) for n, i in packs.items()}
        fields = mapping_fields(packs, choices)
    else:
        auto = {f: get_column_letter(i) for f, i in detect_columns([(column_index_from_string(l), t) for l, t in columns]).items()}
        fields = MAPPABLE_FIELDS
    items = []
    for field, label, required in fields:
        chosen = choices.get(field, '')
        used = None if chosen == '-' else (chosen or auto.get(field))
        items.append({'field': field, 'label': label, 'required': required, 'auto': auto.get(field, ''),
                      'auto_text': text_of.get(auto.get(field, ''), ''), 'chosen': chosen, 'used': used or '',
                      'used_text': text_of.get(used, '') if used else '',
                      'cell': f"{used}{header_row}" if used else ''})
    return {'header_row': header_row, 'columns': columns, 'items': items, 'by_hand': sum(1 for i in items if i['chosen'])}


def _label_serials(pack_groups, tab_of, horizontal):
    """Each pack's serial in its tab, in the distribution file's order: '01T1', '02T1' ... '01T2' (horizontal files:
    '03T1P2', the store's number in its tab, T + the tab, P + the pack). It's printed before the store name on the
    packing label (label_title), starts the label's Open360 Item Reference, and names the preview's item cards.
    tab_of: {pack key: its tab's number among the selected tabs}."""
    if horizontal:
        return {key: g['serial'] for key, g in pack_groups.items()}
    per_tab = Counter(tab_of.values())
    seen, serials = Counter(), {}
    for key in pack_groups:
        n = tab_of[key]
        seen[n] += 1
        serials[key] = f"{seen[n]:0{max(2, len(str(per_tab[n])))}d}T{n}"
    return serials


def _postcode_fills(pack_groups, edits, log=None):
    """Postcodes the official data fills in by itself (address_reference.postcode_for): every Excel address with a
    suburb and no postcode, not edited by the user (nor reset to Excel after a fill: 'no_fill'), whose suburb is one
    place with one postcode (the state written decides between places of that name; a suburb New Zealand has too
    needs the state). Each is an edit like a click on its "Use ..." fix, tagged 'official', with 'filled' saying what
    was filled; the preview sends it back, so Generate gets the same.
    Returns (edits with the fills, {consignment id: why its postcode was left to the user})."""
    if not address_reference.available():
        return edits, {}
    out, notes, filled = dict(edits), {}, 0
    for sid, dest in source_destinations(pack_groups).items():
        edit = edits.get(sid) or {}
        if dest['postcode'] or not dest['suburb'] or edit.get('no_fill') or any(k in edit for k in EDITABLE_FIELDS):
            continue
        # The verified addresses settle this suburb: their postcode goes in (build_consignments), not the official one
        if (dest['line1'] or dest['line2']) and _verified_place(dest['suburb'], dest['state'], dest['country']):
            continue
        try:
            fill, why = address_reference.postcode_for(dest['suburb'], dest['state'], dest['country'])
        except Exception as e:  # the address is left as it is: the usual checks still flag it
            log_book.warning("Postcode lookup failed for %s: %s", one_line(dest), e)
            continue
        if fill:
            out[sid] = {**edit, **{k: dest[k] for k in EDITABLE_FIELDS}, 'postcode': fill['postcode'],
                        'state': fill['state'], 'source': 'official', 'filled': f"From the official data: {fill['place']}"}
            filled += 1
        elif why:
            notes[sid] = why
    if log and (filled or notes):
        log.info("  postcodes filled from the official data: %d; left to the user: %d", filled, len(notes))
        for why in notes.values():
            log.info("    postcode not filled: %s", why)
    return out, notes


def _pallet_order(consignments):
    """Each address's people (a pallet set, courier_export.mark_pallets) next to each other under their banner, where
    the first of them was. Left where they are when one of them is in a same-receiver group (_receiver_groups keeps
    those together instead)."""
    sets = {}
    for c in consignments:
        if c.get('pallet_set'):
            sets.setdefault(c['pallet_set']['id'], []).append(c)
    for members in sets.values():
        members.sort(key=lambda m: m['number'])
    ordered, placed = [], set()
    for c in consignments:
        if c['number'] in placed:
            continue
        members = sets.get((c.get('pallet_set') or {}).get('id'), [c])
        if any(m.get('group') for m in members):
            members = [c]
        for m in members:
            ordered.append(m)
            placed.add(m['number'])
    return ordered


def _table_group_heads(consignments):
    """A bulk pack's consignments are shown in its card, not in the table (packing_labels.html): a same-receiver group
    (_receiver_groups) whose first member is in a card gets its heading on its first member still in the table."""
    heads = {c['group']['id']: c['group'] for c in consignments if c.get('group') and c['group']['first']}
    placed = set()
    for c in consignments:
        g = c.get('group')
        if not g or c.get('pallet') or g['id'] in placed:
            continue
        placed.add(g['id'])
        if not g['first']:
            c['group'] = {**g, 'first': True, 'members': heads[g['id']]['members']}
    return consignments


def _receiver_groups(consignments, separate=()):
    """Consignments for the same receiver (a store, or an installer) at different addresses, put next to each other
    so they can be merged into one in the preview. Names count as the same when they're equal ignoring capitals,
    spacing and punctuation, or one small typo apart. Returns the consignments in the new order, each in a group
    carrying c['group'] = {'id', 'first', 'size', 'receiver', 'similar', 'members'}; 'similar' says whether every
    address looks like the same place written differently (similar_addresses) or some really differ.
    separate: the consignment sources the user chose to keep apart (Keep separate): a group of only those isn't one."""
    from difflib import SequenceMatcher
    separate = set(separate)

    def typo_apart(a, b):
        # One character changed, added or dropped (two in a long name): 'Macpac Chadstone' / 'Macpac Chadston'. Not
        # two different places that happen to look alike ('Macpac Perth' / 'Macpac Penrith' is two letters apart)
        changed = sum(max(i2 - i1, j2 - j1) for op, i1, i2, j1, j2 in SequenceMatcher(None, a, b).get_opcodes() if op != 'equal')
        return min(len(a), len(b)) > 5 and changed <= (2 if max(len(a), len(b)) >= 20 else 1)

    keys = []  # one per receiver name, in order of first appearance: (name, state of its first address)
    group_of = {}
    for c in consignments:
        name = _norm(c['destination']['receiver'])
        if not name:
            continue
        state = (c['destination'].get('state') or '').upper()
        # A name spelt slightly differently is the same receiver only in the same state (or where one has no address)
        key = next((k for k, st in keys if k == name or (typo_apart(k, name) and (not st or not state or st == state))), None)
        if key is None:
            keys.append((name, state))
            key = name
        group_of[c['number']] = key
    sizes = {}
    for k in group_of.values():
        sizes[k] = sizes.get(k, 0) + 1
    ordered, placed = [], set()
    for c in consignments:
        if c['number'] in placed:
            continue
        key = group_of.get(c['number'])
        members = [m for m in consignments if group_of.get(m['number']) == key] if key and sizes[key] > 1 else [c]
        if len(members) > 1 and all(x['source_id'] in separate for m in members for x in m['cartons']):
            # kept apart on purpose: still next to each other, without the merge heading
            for m in members:
                m['kept_separate'] = True
        elif len(members) > 1:
            addressed = [m for m in members if not m.get('no_address')]
            similar = all(similar_addresses(one_line(addressed[0]['destination']), one_line(m['destination'])) for m in addressed[1:])
            info = [{'number': m['number'], 'id': m.get('id', ''), 'receiver': m['destination']['receiver'],
                     'address': one_line(m['destination']) or 'no address', 'cartons': len(m['cartons']),
                     'no_address': bool(m.get('no_address')),
                     'service': m.get('service_code') or '', 'service_used': m.get('service_code_used') or '',
                     'sources': sorted({x['source_id'] for x in m['cartons']}),
                     'fields': {k: m['destination'][k] for k in ('line1', 'line2', 'suburb', 'state', 'postcode', 'country')}}
                    for m in members]
            for i, m in enumerate(members):
                m['group'] = {'id': f"g{members[0]['number']}", 'first': i == 0, 'size': len(members),
                              'receiver': members[0]['destination']['receiver'], 'similar': similar,
                              'services': sorted({x['service_used'] for x in info if x['service_used']}),
                              'members': info if i == 0 else None}
        for m in members:
            ordered.append(m)
            placed.add(m['number'])
    return ordered


def _import_refs(groups, tab_number):
    """Courier Import: each pack's code, T<tab>P<pack> ('T1P2' = pack 2 of the first selected tab)."""
    for g in groups.values():
        g['item_ref'] = f"T{tab_number}P{g['pack_no']}"
    return groups


def _import_item_refs(cartons, groups):
    """Courier Import: each carton's Item Reference, its pack's code and its store: 'T1P2 Corio Village' (the Store
    Name, else the Receiver Name). In the table and both CSVs."""
    for x in cartons:
        x['ref_code'] = groups[x['pack_key']]['item_ref']
        x['item_reference'] = f"{x['ref_code']} {x['store']}".strip()


def _import_csvs(project_dir, reference, project, csv_formats, cartons, consignments, fixed, form, log, bulk=None):
    """Courier Import's Generate: the courier CSVs chosen, with each pack's T<tab>P<pack> as its Item Reference
    (Open360's Item Reference, OpenFreight's Reference). bulk: bulk_entries(), one row per bulk pack after the packs'
    ('BULK PACK 1 - Rebel Miranda'). Returns the file names."""
    bulk_cons, bulk_cartons = bulk or ([], [])
    cartons, consignments = list(cartons) + list(bulk_cartons), list(consignments) + list(bulk_cons)
    base_name = f"{reference} - {project}" if reference else project
    refs = [(x['item_reference'], x['item_reference']) for x in cartons]
    items = open360_items(cartons, consignments)
    export, _ = clean_export(_export_values(form))
    csv_files, made = [], {}
    wanted = [k for k in ('open360', 'openfreight') if k in csv_formats]
    # The overlay's bar (progress.py): each CSV a step of 20 % … 90 %, then the details for the other CSV
    step = lambda kind, n: progress.stage(f"Writing the {CSV_KINDS[kind]} CSV ({len(cartons)} carton(s), "
                                          f"{len(consignments)} consignment(s))", 20 + 70 * n / len(wanted), 20 + 70 * (n + 1) / len(wanted))
    if 'open360' in csv_formats:
        step('open360', wanted.index('open360'))
        name = unused_name(project_dir, f"{base_name} - Open360.csv")
        with app_log.step(log, f"  Open360 CSV {name}"):
            write_open360_csv(os.path.join(project_dir, name), items, reference, item_refs=refs)
        log.info("    %d row(s), Shipment Reference %s", len(refs), reference)
        csv_files.append(name)
        made['open360'] = name
    if 'openfreight' in csv_formats:
        step('openfreight', wanted.index('openfreight'))
        name = unused_name(project_dir, f"{base_name} - OpenFreight.csv")
        with app_log.step(log, f"  OpenFreight CSV {name}"):
            write_courier_csv(os.path.join(project_dir, name), cartons, consignments, reference, fixed, export=export)
            abroad = sum(1 for c in consignments if (c['destination'].get('country') or 'AU').upper() != 'AU')
            if abroad:
                log.info("    export details on %d consignment(s) outside Australia: %s", abroad, export)
        log.info("    %d row(s), Reference %s", len(cartons), reference)
        csv_files.append(name)
        made['openfreight'] = name
    # What both CSVs are made from, so the other one can be made later from the dashboard
    progress.stage("Saving the details for the other courier CSV", 90, 99)
    recipe = unused_name(project_dir, base_name + RECIPE_SUFFIX)
    write_csv_recipe(os.path.join(project_dir, recipe), base_name, reference,
                     reference, fixed, export, cartons, consignments, items, refs, None, made)
    log.info("  details for the other courier CSV: %s", recipe)
    return csv_files


def _carton_weights(form):
    """Carton weights typed in the preview's consignment table: {pack key: kg}, from a hidden JSON field."""
    try:
        data = json.loads(form.get('carton_weights') or '{}')
    except ValueError:
        return {}
    return {str(k): v for k, v in data.items()} if isinstance(data, dict) else {}


def _same_address(a, b):
    return all(str(a.get(k) or '').strip() == str(b.get(k) or '').strip() for k in EDITABLE_FIELDS) \
        and bool(a.get('authority_to_leave')) == bool(b.get('authority_to_leave'))


def _book_options(pack_groups, edits):
    """What the address book knows for each Excel address, offered in the preview (nothing is filled in by itself:
    the preview shows the Excel address, and the user picks an option with one click). {source id: [(entry, why)]}:
      - the address the book learned for this exact Excel spelling (a correction made before)
      - an address with no name in it: who the book has at that address
      - a receiver with no address in the file: the receiver's saved addresses (up to 3)
      - a receiver whose Excel address isn't what the book has for them: the receiver's saved addresses (up to 2,
        verified first), so a store that moved or was spelt differently shows its saved address with what differs marked
    A street from the address book, verified or not, is offered only for the same store: the saved receiver has the
    same name (capitals and punctuation aside), never just a similar one ('Macpac Rouse Hill' isn't 'ROUSE HILL').
    Excel addresses the user has already edited in this preview get none, nor do ones kept as is ('book_keep')."""
    sources = source_destinations(pack_groups)
    ask = [sid for sid in sources if not any(k in edits.get(sid, {}) for k in EDITABLE_FIELDS)
           and not (isinstance(edits.get(sid, {}).get('book_keep'), dict) and _same_place(edits[sid]['book_keep'], sources[sid]))]
    options = {}
    try:
        learned = ADDRESS_BOOK.lookup_aliases(ask)
        for sid in ask:
            dest = sources[sid]
            same_store = lambda e: _norm(e.get('receiver')) == _norm(dest['receiver'])  # noqa: E731
            if sid in learned and (not dest['receiver'] or same_store(learned[sid])):
                options[sid] = [(learned[sid], "Saved for this Excel spelling")]
            elif dest['postcode'] and not dest['receiver']:
                here = ADDRESS_BOOK.at_address(dest)
                if here:
                    options[sid] = [({**dest, **{k: here[0][k] for k in ('receiver', 'contact')}}, "Saved at this address")]
            elif dest['postcode'] and dest['receiver']:
                # The receiver is saved, at another address (or this one spelt differently): offer theirs, unless
                # the book already holds this exact address for them
                saved = [e for e in ADDRESS_BOOK.receiver_entries(dest['receiver']) if same_store(e)]
                if saved and not any(_same_place(e, dest) for e in saved):
                    seen, found = set(), []
                    for e in saved:
                        place = _address_key(one_line(e))
                        if place not in seen:
                            seen.add(place)
                            found.append((e, "Verified for this receiver" if e['verified_at'] else "Saved for this receiver"))
                    options[sid] = found[:2]
            elif not dest['postcode'] and dest['receiver']:
                seen, found = set(), []
                for e in ADDRESS_BOOK.find_by_receiver(dest['receiver']):  # most used first
                    place = _address_key(one_line(e))
                    if place not in seen:
                        seen.add(place)
                        found.append((e, "Saved for this receiver"))
                if found:
                    options[sid] = found[:3]
    except Exception as e:
        log_book.exception("Address book lookup failed: %s", e)
    log_book.info("Address book: %d Excel addresses, %d with an address-book option", len(sources), len(options))
    return options


app.add_template_filter(group_issues, 'group_issues')

# Courier checks shown in the To check list in their own way: per packing spec with a link, and per row
SPEC_WARNINGS = ("No size saved for packing spec", "Couldn't read the size from")
# Courier checks that mean the courier can't take a consignment as it is: listed with the major problems
MAJOR_COURIER_WARNINGS = ("No store / receiver name and no address", "No receiver name for", "Consignment ", "BULK PACK ")


def _unfixed_preview_problems(consignments, refs):
    """The consignment preview's problems still there at Generate, as file problems for the PACK AUDIT pages:
    [(pack key, issue)], one per pack of the consignment, on that pack's Excel rows and store. The ones the preview
    ranks first: no address, a suburb / state / postcode missing, no receiver name, the official data disagreeing or
    a street not on record (not for an address saved in the book). refs: {consignment number: _reference_for(...)}."""
    out = []
    for c in consignments:
        d = c['destination']
        problems = []
        if c.get('collect'):
            continue  # collected, not sent: no address by design (the job report counts them)
        if c.get('no_address'):
            problems.append("No address: left out of the courier CSV")
        else:
            au = (d.get('country') or 'AU').upper() == 'AU'
            missing = [k for k in (('suburb', 'state', 'postcode') if au else ('suburb', 'postcode')) if not d.get(k)]
            if missing:
                problems.append("Address incomplete: " + ", ".join(f"no {k}" for k in missing))
            r = refs.get(c['number']) or {}
            if (r.get('level') == 'mismatch' or (r.get('level') == 'note' and not r.get('soft'))) \
                    and not (missing and str(r.get('message', '')).startswith('No ')):  # said already, just above
                problems.append(f"Official address data: {r.get('message', '')}")
        if not d.get('receiver'):
            problems.append("No receiver name: the courier needs one")
        for text in problems:
            for x in c['cartons']:
                rows = sorted(int(r) for r in x.get('excel_rows') or [] if str(r).isdigit())
                out.append((x['pack_key'], {
                    'rows': _row_ranges(rows) if rows else '', 'col': f"Consignment #{c['number']}",
                    'text': f"{text} (not fixed in the preview)", 'detail': '', 'major': True,
                    'stores': [[r, x['store']] for r in rows] if x.get('store') else []}))
    return out


def _review(previews, cartons, courier_warnings):
    """What the To check list shows besides the rows' own problems (script.js section 25 adds those):
      file     each tab's problems, grouped (group_issues), with the tab's name
      specs    packing specs with no size saved (or a size that can't be read), the consignments they're in and a
               link to put it in on the Packing Specs page: their dimensions are blank in the courier CSV
      courier  the other courier checks, major or not"""
    file = [{**g, 'tab': bp['sheet_name']} for bp in previews for g in group_issues(bp.get('warnings'))]
    specs = {}
    for x in cartons:
        if x['size_cm'] is None:
            s = specs.setdefault(x['packing_spec'], {'spec': x['packing_spec'], 'cartons': 0, 'consignments': [],
                                                     'unread': x['spec_kind'] in ('OB', 'CS', 'PALLET', 'FP')})
            s['cartons'] += 1
            if x['consignment'] not in s['consignments']:
                s['consignments'].append(x['consignment'])
    for s in specs.values():
        # A code the size couldn't be read from goes to Check a code; any other spec to its own row
        s['url'] = (url_for('packing_specs_page', code=s['spec']) + '#ps-try' if s['unread']
                    else url_for('packing_specs_page', spec=s['spec']))
        # A 0 typed twice ('OB11800170170'): the code it most likely is, with its size, for the person fixing the file
        meant = likely_meant(s['spec']) if s['unread'] else ''
        size = parse_formula(meant)[1] if meant else None
        s['meant'] = f"{meant} ({' × '.join(f'{v:g}' for v in size)} cm)" if size else ''
    # The consignments a check names ('#4 …', 'Consignment 5 …') come with it, so the list can go to them. An
    # incomplete address is left to the rows' own 'missing' check (it follows edits)
    courier = []
    for w in courier_warnings:
        if w.startswith(SPEC_WARNINGS + ("No address for ",)) or re.match(r"Consignment \d+ \(.*\): incomplete address", w):
            continue
        numbers = list(dict.fromkeys(int(n) for n in re.findall(r"#(\d+)", w) + re.findall(r"^Consignment (\d+)", w)))
        courier.append({'text': w, 'major': w.startswith(MAJOR_COURIER_WARNINGS), 'numbers': numbers})
    return {'file': file, 'specs': list(specs.values()), 'courier': courier}


def _collect_lines(summary):
    """collect_summary() as the preview's and the job report's lines: 'Kyle to collect: 6 labels', with each pack's count
    ('Pack 1: 2 · Pack 2: 4') and the consignments they're in."""
    return [{'text': f"{s['who']}: {s['labels']} label{'s' if s['labels'] != 1 else ''}",
             'detail': " · ".join(f"{name}: {n}" for name, n in s['packs']), 'numbers': s['numbers']} for s in summary]


def _option_view(entry, why, current=None):
    """An address-book option as the preview shows it, with the fields one click puts in. 'parts': the address as
    [(text, changed)] against the current one, so the page can mark what differs ('Shop 2 *Woolworths* Curlewis Town
    Centre … VIC *3222*'): words of the street lines the current address doesn't have, whole fields otherwise."""
    fields = {k: str(entry.get(k) or '') for k in EDITABLE_FIELDS}
    fields['country'] = fields['country'] or 'AU'
    fields['authority_to_leave'] = bool(entry.get('authority_to_leave'))
    label = one_line(fields) + (f", {fields['country']}" if fields['country'] != 'AU' else '')
    parts, changed = [], []
    current = current or {}
    have_words = set(_norm(" ".join(str(current.get(k) or '') for k in ('line1', 'line2'))).split())
    order = ['line1', 'line2', 'suburb', 'state', 'postcode'] + (['country'] if fields['country'] != 'AU' else [])
    for k in order:
        value = fields[k]
        if not value:
            continue
        if parts:
            parts.append((', ', False))
        if k in ('line1', 'line2'):
            words = value.split(' ')
            for i, w in enumerate(words):
                diff = bool(current) and bool(_norm(w)) and _norm(w) not in have_words
                parts.append((w + (' ' if i < len(words) - 1 else ''), diff))
                if diff and k not in changed:
                    changed.append(k)
        else:
            diff = bool(current) and _norm(value) != _norm(current.get(k) or ('AU' if k == 'country' else ''))
            parts.append((value, diff))
            if diff:
                changed.append(k)
    return {'label': label, 'receiver': fields['receiver'], 'contact': fields['contact'], 'why': why,
            'verified': bool(entry.get('verified_at')), 'fields': fields, 'parts': parts, 'changed': changed}


LOCALITY_FIELD_NAMES = {'suburb': 'Suburb', 'state': 'State', 'postcode': 'Postcode', 'country': 'Country'}


def _locality_hints(dest, ref):
    """What the saved addresses say about this address's suburb, field by field: the state, postcode and country
    other saved (verified first) addresses in that suburb have, and the suburb other addresses with this postcode
    have. Offered only for a field that's empty, or that the official data can't check (New Zealand postcodes and
    regions, or no official data loaded); a field the official data checks is left to it. Each hint changes only its
    own field. [{'field', 'value', 'label', 'why', 'verified'}]"""
    country = (dest.get('country') or 'AU').upper()
    official = address_reference.available() and ref.get('level') not in ('none', None)
    checked_by_official = {'suburb', 'state', 'postcode'} if (official and country == 'AU') else ({'suburb'} if official else set())
    hints = []
    try:
        suburb, postcode = (dest.get('suburb') or '').strip(), (dest.get('postcode') or '').strip()
        if suburb:
            rows = [r for r in ADDRESS_BOOK.localities(suburb) if (r['country'] or 'AU') == country] or ADDRESS_BOOK.localities(suburb)
            best = rows[0] if rows else None
            # Supported well enough: verified, or saved more than once, and not contradicted by an equal alternative
            if best and (best['verified'] or best['entries'] > 1) and not (len(rows) > 1 and rows[1]['verified'] == best['verified']
                                                                          and rows[1]['entries'] == best['entries']):
                for field in ('state', 'postcode', 'country'):
                    value = (best[field] or ('AU' if field == 'country' else '')).strip()
                    have = (dest.get(field) or ('AU' if field == 'country' else '')).strip()
                    if not value or _norm(value) == _norm(have):
                        continue
                    if have and field in checked_by_official:
                        continue
                    if field == 'country' and official and ref.get('level') in ('ok', 'note', 'verified'):
                        continue  # the official data recognised it in this country
                    hints.append({'field': field, 'value': value,
                                  'label': f"{LOCALITY_FIELD_NAMES[field]} {value}",
                                  'why': f"{suburb.upper()} is {value} in {best['verified'] or best['entries']} "
                                         f"{'verified' if best['verified'] else 'saved'} address{'es' if (best['verified'] or best['entries']) != 1 else ''}"
                                         + (f" (this says {have})" if have else ''),
                                  'verified': bool(best['verified'])})
        elif postcode:
            rows = ADDRESS_BOOK.suburbs_at(postcode, country)
            if rows and (rows[0]['verified'] or rows[0]['entries'] > 1) and len({r['suburb'] for r in rows[:2]}) == 1:
                r = rows[0]
                hints.append({'field': 'suburb', 'value': r['suburb'], 'label': f"Suburb {r['suburb']}",
                              'why': f"{postcode} is {r['suburb']} in your {'verified' if r['verified'] else 'saved'} addresses",
                              'verified': bool(r['verified'])})
    except Exception as e:
        log_book.warning("Saved-address suburb lookup failed for %s: %s", one_line(dest), e)
    return hints





def _verified_place(suburb, state, country):
    """build_consignments' verified_place: the postcode (and state) the courier-verified addresses settle, or None."""
    try:
        return ADDRESS_BOOK.verified_place(suburb, state, country)
    except Exception as e:  # the book can't be read: the file's postcode stays, and the official data checks it
        log_book.warning("Verified postcode lookup failed for %s %s: %s", suburb, state, e)
        return None


def _verified_choices(dest):
    """One-click choices when the verified addresses don't settle a suburb: they give it different postcodes, or
    have it only in another state. [hint with 'fields': {'state', 'postcode'}], at most 4."""
    try:
        places = ADDRESS_BOOK.verified_places(dest.get('suburb'), dest.get('country') or 'AU')
    except Exception as e:
        log_book.warning("Verified places lookup failed for %s: %s", one_line(dest), e)
        return []
    have = ((dest.get('state') or '').upper(), dest.get('postcode') or '')
    out = []
    for p in places[:4]:
        if (p['state'], p['postcode']) == have:
            continue
        out.append({'field': 'postcode', 'value': p['postcode'], 'fields': {'state': p['state'], 'postcode': p['postcode']},
                    'label': f"{dest.get('suburb', '').upper()} {p['state']} {p['postcode']}".strip(),
                    'why': f"in {p['verified']} verified address{'es' if p['verified'] != 1 else ''}", 'verified': True})
    return out


def _collectors_for_page():
    """The preview's "Collect from warehouse" data: {'saved': [{'name', 'key', 'fill', 'ink'}], 'palette': [...]}."""
    try:
        saved = [{k: c[k] for k in ('name', 'key', 'fill', 'ink')} for c in ADDRESS_BOOK.collectors()]
    except Exception as e:
        log_book.warning("Couldn't read who collects: %s", e)
        saved = []
    return {'saved': saved, 'palette': PALETTE, 'kyle': KYLE_COLOUR, 'standard': STANDARD, 'client': CLIENT_COLOUR,
            'reserved': sorted(RESERVED)}


SUGGESTION_FIELDS = EDITABLE_FIELDS + ('authority_to_leave',)


def _closest(address, cache=None):
    """Closest saved addresses for the ✏️ form, best first, each with the fields a click fills in."""
    return [{**s, 'json': json.dumps({k: s[k] for k in SUGGESTION_FIELDS})}
            for s in closest_addresses(address, ADDRESS_BOOK.candidates(address, cache))]


def _same_place(a, b):
    """Two addresses are the same place as the address book compares them (capitals, spacing, St = Street …)."""
    pick = lambda x: {k: str((x or {}).get(k) or '') for k in ('line1', 'line2', 'suburb', 'state', 'postcode')}
    return _address_key(one_line(pick(a))) == _address_key(one_line(pick(b)))


def _reference_for(dest, edit=None, here=None, postcode_from=None, collected=False):
    """What the official address data says about a consignment address, after the address book has had its say:
      verified  an address-book entry here was verified by the courier portal, or its postcode was put in from the
                verified addresses (postcode_from, build_consignments): nothing more is checked
      kept      the user chose to keep this exact address as is (in this preview, or before in the book)
      ok / note / mismatch / none   address_reference.assess(), with 'soft' when the address is saved in the book
                (not verified): the official data's view is then only a note, the book's address may well be right
    collected: packs collected from the warehouse: nothing is sent, nothing checked ('none')."""
    if collected or not address_reference.available() or not any(dest.get(k) for k in ('postcode', 'suburb', 'line1', 'line2')):
        return {'level': 'none', 'message': '', 'fields': {}, 'options': []}
    if postcode_from:
        return {'level': 'verified', 'fields': {}, 'options': [],
                'message': f"Postcode {postcode_from[1]} from your verified addresses in {dest.get('suburb', '')}"}
    try:
        here = ADDRESS_BOOK.at_address(dest) if here is None else here
    except Exception as e:
        log_book.warning("Address book read failed while checking %s: %s", one_line(dest), e)
        here = []
    if any(e.get('verified_at') for e in here):
        return {'level': 'verified', 'message': 'Verified by the courier portal', 'fields': {}, 'options': []}
    keep = (edit or {}).get('ref_keep')
    if any(e['ref']['status'] == 'kept' for e in here) or (isinstance(keep, dict) and _same_place(keep, dest)):
        return {'level': 'kept', 'message': 'Kept as is', 'fields': {}, 'options': []}
    try:
        r = address_reference.assess(dest)
    except Exception as e:
        log_book.exception("Official address check failed for %s: %s", one_line(dest), e)
        return {'level': 'none', 'message': '', 'fields': {}, 'options': []}
    # A suburb, state or postcode missing is never soft, saved in the book or not: the courier can't take it
    missing = any(str(r['fields'].get(k, {}).get('text', '')).startswith('No ') for k in ('suburb', 'state', 'postcode'))
    return {'level': r['level'], 'message': r['message'], 'fields': r['fields'], 'options': r['options'],
            'country': r.get('country', ''), 'soft': bool(here) and not missing}


def _check_against_book(consignments, edits, book_options=None):
    """Sets each consignment's 'book' status for the preview:
      book       filled in from the address book (a spelling it learned)
      matched    the book holds this address, under this receiver or another one (an address can have several
                 receivers / Attn names). A receiver or Attn new to it gets 'book_note': it's added on Generate.
      checked    not in the book, but the user has reviewed it in the edit form
      unverified not in the book: listed first, with 'suggestions' (closest saved addresses, best first)
      missing    no address at all (only a receiver name): listed first of all, with the receiver's saved
                 addresses as suggestions. Left out of the courier CSV until it has one."""
    cache = {}
    book_options = book_options or {}
    for c in consignments:
        d = c['destination']
        c['book'], c['book_note'], c['suggestions'] = 'unverified', '', []
        # The address book's options for this consignment's Excel address(es), unless they're what it already says
        offered = []
        for sid in dict.fromkeys([c['id']] + [x['source_id'] for x in c['cartons']]):
            for entry, why in book_options.get(sid, []):
                view = _option_view(entry, why, d)
                same = _same_place(view['fields'], d) and _norm(view['receiver']) == _norm(d['receiver'])
                if not same and view['label'] not in [o['label'] for o in offered]:
                    offered.append(view)
        c['book_options'] = offered[:3]
        # Every ✏️ form lists the closest saved addresses (for a row filled from the book, that entry comes
        # first), so undoing a fill or a wrong edit leaves the good address one click away
        try:
            c['suggestions'] = _closest(d, cache)
        except Exception as e:
            log_book.exception("Address book suggestions failed for #%s: %s", c.get('number'), e)
        if c['collection']['on']:
            c['book'] = 'collect'  # collected from the warehouse: nothing is sent, so nothing to check
            continue
        if c.get('no_address'):
            c['book'] = 'missing'
            continue
        if c['edit_source'] == 'book':
            c['book'] = 'book'
            continue
        try:
            here = ADDRESS_BOOK.at_address(d)
            if here:
                c['book'] = 'matched'
                same_receiver = [e for e in here if _norm(e['receiver']) == _norm(d['receiver'])]
                if not same_receiver:
                    others = list(dict.fromkeys(e['receiver'] for e in here))
                    c['book_note'] = (f"Address saved for {', '.join(others[:3])}{' …' if len(others) > 3 else ''}. "
                                      f"This receiver will be added to the address book on Generate.")
                elif d['contact'] and not any(_norm(e['contact']) == _norm(d['contact']) for e in same_receiver):
                    saved = [e['contact'] for e in same_receiver if e['contact']]
                    c['book_note'] = (f"New Attn for this address{' (saved: ' + ', '.join(saved[:3]) + ')' if saved else ''}. "
                                      f"It will be added to the address book on Generate.")
            # An address typed or changed counts as checked; turning ATL on or off (the button under the receiver)
            # doesn't check the address, so a new one stays flagged
            elif (c['edited'] and any(d.get(k) != c['original'].get(k) for k in EDITABLE_FIELDS)) \
                    or edits.get(c['id'], {}).get('checked'):
                c['book'] = 'checked'
        except Exception as e:
            log_book.exception("Address book check failed for #%s: %s", c.get('number'), e)
            c['book'] = 'checked'  # don't flag every row because the book couldn't be read
    # The official address data: book entries first (a verified one settles it), then the reference
    started = time.perf_counter()
    for c in consignments:
        # A row with no postcode (no complete address yet) is checked too: what it has (a suburb and state, or an
        # address line with the suburb in it) is often all the official data needs to offer the rest in one click
        # ('No postcode: WILEY PARK NSW is 2195'), with no address book entry needed.
        # Packs collected rather than sent (the "Collect from warehouse" box) have no address to check: a note on the
        # label. A postcode put in from the verified addresses settles it: the official data isn't asked.
        c['ref'] = _reference_for(c['destination'], edits.get(c['id'], {}), postcode_from=c.get('postcode_from'),
                                  collected=c['collection']['on'])
        # What the saved addresses say about its suburb: only fields left empty or the official data can't check
        # (a row with no postcode included: its suburb may be all it needs to be completed)
        c['locality_hints'] = [] if c['ref']['level'] == 'verified' else _locality_hints(c['destination'], c['ref'])
        if not c.get('postcode_from') and not c['collection']['on'] and c['destination'].get('suburb'):
            # Verified addresses that give this suburb more than one postcode (or another state): each one a click
            choices = _verified_choices(c['destination'])
            if choices:
                c['locality_hints'] = choices + [h for h in c['locality_hints'] if h['field'] not in ('state', 'postcode')]
        # Book first: the same store's saved address is offered; the official data's street suggestions only when the
        # book has none for it. Held back, not lost: "Keep as is" on the book's address brings them up (script.js)
        c['ref_held'] = None
        if c['book_options'] and c['ref']['level'] == 'note' and not c['ref'].get('soft'):
            c['ref_held'], c['ref'] = c['ref'], {'level': 'none', 'message': '', 'fields': {}, 'options': []}
    if address_reference.available():
        levels = Counter(c['ref']['level'] + ('-saved' if c['ref'].get('soft') else '') for c in consignments)
        log_book.info("  official address data: %s in %.2fs", ", ".join(f"{k} {v}" for k, v in sorted(levels.items())),
                      time.perf_counter() - started)
    # What would make a consignment go wrong first: no address (left out of the CSV), then the official data saying
    # a suburb, state, postcode, country or street doesn't exist there; then the address book's options and hints;
    # then addresses that are only new to the address book (they're saved on Generate); then the rest
    def rank(c):
        if c['book'] == 'missing' and not c.get('collect'):
            return 0
        if c['ref']['level'] in ('mismatch', 'note') and not c['ref'].get('soft'):
            return 1
        if c['ref']['level'] == 'mismatch' or c['book_options'] or c['locality_hints']:
            return 2
        return 3 if c['book'] == 'unverified' else 4
    return sorted(consignments, key=rank)


@app.route('/address-book/update', methods=['GET', 'POST'])
def bulk_update_addresses():
    """Update the address book in bulk from the courier portal's CSV of verified addresses.
    Rows are matched against every project's label map and the address book (see address_import.py)."""
    kept = _kept_view()
    if kept:
        return kept
    if request.method == 'POST' and 'apply' in request.form:
        try:
            proposals = json.loads(request.form.get('proposals') or '[]')
        except ValueError:
            proposals = []
        actions = {k[len('action_'):]: v for k, v in request.form.items() if k.startswith('action_')}
        with app_log.step(log_book, f"Bulk update: apply {len(proposals)} reviewed address(es)"):
            applied, confirmed, added, merged, joined, problems = apply_review(
                proposals, set(request.form.getlist('choose')), ADDRESS_BOOK, actions if actions else None)
        log_book.info("  updated %s, confirmed %s, added %s, merged %s, joined %s, problems %d",
                      *(len(v) if isinstance(v, (list, dict, set)) else v for v in (applied, confirmed, added, merged, joined)),
                      len(problems))
        for p in problems:
            log_book.warning("  problem: %s", p)
        return _show('address_verify.html', done=True, applied=applied, confirmed=confirmed, added=added,
                               merged=merged, joined=joined, problems=problems)

    if request.method == 'POST':
        upload = request.files.get('file')
        if not upload or not upload.filename:
            return _show('address_verify.html', error="Choose the file of verified addresses (CSV or Excel).")
        if not upload.filename.lower().endswith(('.csv', '.xlsx', '.xlsm', '.xls')):
            return _show('address_verify.html', error="Use a CSV or Excel file (.csv, .xlsx or .xls).")
        try:
            with app_log.step(log_book, f"Bulk update: read {upload.filename}"):
                proposals, columns = build_review(upload.read(), upload.filename, all_label_maps(PROJECTS_FOLDER), ADDRESS_BOOK)
            log_book.info("  %d address(es) to review; columns used %s", len(proposals), sorted(columns))
        except ImportProblem as e:
            log_book.warning("Bulk update: %s", e)
            return _show('address_verify.html', error=str(e))
        if not proposals:
            return _show('address_verify.html', error="No addresses found in that file.")
        return _show('address_verify.html', proposals=proposals, proposals_json=json.dumps(proposals),
                               filename=upload.filename, columns=sorted(columns))

    return _show('address_verify.html')


def _spec_rows_from(form):
    formula = {p: {'weight': form.get(f'formula_{p}_weight'), 'item_type': form.get(f'formula_{p}_item_type'),
                   'third_size': form.get(f'formula_{p}_third_size')} for p in FORMULA_PREFIXES}
    named = []
    for i in form.getlist('row'):
        named.append({k: form.get(f'named_{i}_{k}') for k in ('name', 'length', 'width', 'height', 'weight', 'item_type')}
                     | {'remove': form.get(f'named_{i}_remove'), 'seen_at': form.get(f'named_{i}_seen_at')})
    return formula, named


@app.route('/packing-specs', methods=['GET', 'POST'])
def packing_specs_page():
    """Sizes, weights and item types for every Packing Spec, used for the courier CSV."""
    errors, saved = {}, request.args.get('saved') == '1'
    if request.method == 'POST':
        formula, named = _spec_rows_from(request.form)
        errors = SPEC_STORE.save_page(formula, named)
        log_specs.info("Packing Specs saved: %d named row(s), %s", len(named), f"{len(errors)} error(s): {errors}" if errors else "no errors")
        if not errors:
            return redirect(url_for('packing_specs_page', saved=1))
        data = {'formula': formula, 'named': [r for r in named if not r.get('remove')]}
        named_rows = list(enumerate(named))
    else:
        data = SPEC_STORE.load()
        named_rows = list(enumerate(data['named']))
    code = request.args.get('code', '').strip()
    tried = None
    if code:
        found = parse_formula(code, SPEC_STORE.load()['formula']['FP']['third_size'])
        tried = {'code': code, 'kind': found[0] if found else None, 'size': found[1] if found else None,
                 'named': SPEC_STORE.resolver()(code) if not found else None}
    return render_template('packing_specs.html', formula=data['formula'], named_rows=named_rows, errors=errors,
                           saved=saved, prefixes=FORMULA_PREFIXES, labels=FORMULA_LABELS, examples=FORMULA_EXAMPLES,
                           item_types=ITEM_TYPES, tried=tried)


@app.route('/address-book')
def address_book_page():
    return render_template('address_book.html', total=ADDRESS_BOOK.count(), collectors=ADDRESS_BOOK.collectors())


@app.route('/api/collectors/delete', methods=['POST'])
def api_collector_delete():
    """Removes a name from who collects (a typo, someone who left): its colour is free for the next new name.
    Kyle stays. A POST, so same_origin_only guards it."""
    key = str((request.get_json(silent=True) or {}).get('key') or '')
    if ADDRESS_BOOK.delete_collector(key):
        log_book.info("Collector %r removed", key)
        return {'ok': True}
    return {'error': "That name can't be removed."}, 400


# --- BACK UP OR MOVE THE APP'S DATA (data_transfer.py) ---
DATA_DIR = os.path.join(BASE_DIR, 'data')
TRANSFER_UPLOADS = os.path.join(DATA_DIR, 'transfer_uploads')


# ---------- Logs: what the app is doing and has done, from its own log file (log_view.py) ----------
# Read-only GETs: nothing here changes anything.

@app.route('/logs')
def logs_page():
    return render_template('logs.html')


@app.route('/api/logs')
def api_logs():
    a = request.args
    if a.get('since') and a.get('since') == log_view.version(LOG_DIR):
        return {'unchanged': True}  # the page asks every few seconds: nothing new, nothing read
    before, limit = a.get('before', ''), a.get('limit', '')
    return log_view.view(LOG_DIR, area=a.get('area', ''), show=a.get('show', 'all'), q=a.get('q', '')[:200],
                         day=a.get('day', 'today'), limit=min(int(limit), 500) if limit.isdigit() else 150,
                         before=int(before) if before.isdigit() else None,
                         focus_at=a.get('at') or None, focus_text=a.get('find', '')[:200])


@app.route('/data-transfer')
def data_transfer_page():
    """Export any of the address book, packing specs and settings as one zip, or import such a zip."""
    kept = _kept_view()  # an import's next step or result, reopened on refresh
    if kept:
        return kept
    return render_template('data_transfer.html', here=data_transfer.what_is_here(DATA_DIR, ADDRESS_BOOK, SERVICE_STORE))


@app.route('/data-transfer/export', methods=['POST'])
def data_transfer_export():
    chosen = request.form.getlist('item')
    try:
        data, manifest = data_transfer.export_zip(DATA_DIR, ADDRESS_BOOK, chosen, SERVICE_STORE)
    except data_transfer.TransferError as e:
        return render_template('data_transfer.html', here=data_transfer.what_is_here(DATA_DIR, ADDRESS_BOOK, SERVICE_STORE), error=str(e))
    log_book.info("Data export: %s", ", ".join(manifest['items']))
    return send_file(io.BytesIO(data), as_attachment=True, mimetype='application/zip',
                     download_name=f"warehouse-data-{datetime.now():%Y%m%d-%H%M}.zip")


@app.route('/data-transfer/import', methods=['POST'])
def data_transfer_import():
    """Step 1: an exported zip is uploaded and its contents listed. Step 2 ('apply'): the parts chosen are taken."""
    here = data_transfer.what_is_here(DATA_DIR, ADDRESS_BOOK, SERVICE_STORE)
    os.makedirs(TRANSFER_UPLOADS, exist_ok=True)
    if 'apply' not in request.form:
        upload = request.files.get('file')
        if not upload or not upload.filename:
            return _show('data_transfer.html', _at=url_for('data_transfer_page'), here=here, error="Choose the exported zip (warehouse-data-….zip).")
        data = upload.read()
        try:
            manifest, items = data_transfer.describe_zip(data)
        except data_transfer.TransferError as e:
            return _show('data_transfer.html', _at=url_for('data_transfer_page'), here=here, error=str(e))
        token = secrets.token_urlsafe(10)
        with open(os.path.join(TRANSFER_UPLOADS, f"{token}.zip"), 'wb') as f:
            f.write(data)
        # Uploads not imported within a day go
        for name in os.listdir(TRANSFER_UPLOADS):
            path = os.path.join(TRANSFER_UPLOADS, name)
            if time.time() - os.path.getmtime(path) > 86400:
                os.remove(path)
        return _show('data_transfer.html', _at=url_for('data_transfer_page'), here=here, incoming=items, token=token, filename=upload.filename,
                     exported_at=manifest.get('exported_at', '').replace('T', ' '))
    token = request.form.get('token', '')
    path = os.path.join(TRANSFER_UPLOADS, f"{os.path.basename(token)}.zip")
    if not re.fullmatch(r'[\w-]{8,40}', token) or not os.path.exists(path):
        return _show('data_transfer.html', _at=url_for('data_transfer_page'), here=here, error="That upload is no longer available: choose the zip again.")
    # Each chosen item's mode; an item with only one way to import (settings: replace) needs no choice
    choices = {k: request.form.get(f'mode_{k}') or data_transfer.ITEMS[k][3][0]
               for k in request.form.getlist('item') if k in data_transfer.ITEMS}
    try:
        with open(path, 'rb') as f:
            result = data_transfer.import_zip(f.read(), choices, DATA_DIR, ADDRESS_BOOK, SPEC_STORE, SERVICE_STORE)
    except data_transfer.TransferError as e:
        return _show('data_transfer.html', _at=url_for('data_transfer_page'), here=here, error=str(e))
    except Exception as e:
        log_book.exception("Data import failed")
        return _show('data_transfer.html', _at=url_for('data_transfer_page'), here=here, error=f"The import failed: {e}. Nothing after the failure was changed; "
                                                           f"a copy of the data from before is in data/backups.")
    os.remove(path)
    log_book.info("Data import: %s (backup %s)", result['done'], result['backup'])
    recheck_book_async('import')  # imported addresses checked against the official data
    return _show('data_transfer.html', _at=url_for('data_transfer_page'), here=data_transfer.what_is_here(DATA_DIR, ADDRESS_BOOK, SERVICE_STORE), done=result['done'],
                 backup=os.path.relpath(result['backup'], BASE_DIR))


@app.route('/address-data')
def address_data_page():
    """Official address data (G-NAF for Australia, LINZ for New Zealand): what's loaded, updates, a lookup tester."""
    return render_template('address_data.html', au=address_reference.loaded_info('AU'), nz=address_reference.loaded_info('NZ'),
                           due=address_reference.reminder(), settings=address_reference.load_settings(),
                           job=address_reference.job_status(), remind_days=address_reference.REMIND_DAYS,
                           linz_layer=address_reference.linz_layer_info())


@app.route('/api/address-data/key', methods=['POST'])
def api_address_data_key():
    """Saves the LINZ API key (kept in data/address_reference.json, on this computer only)."""
    key = str((request.get_json(silent=True) or {}).get('linz_key', '')).strip()
    address_reference.save_settings({'linz_key': key})
    log_book.info("Address data: LINZ API key %s", "saved" if key else "removed")
    return {'saved': bool(key)}


@app.route('/api/address-data/layer', methods=['POST'])
def api_address_data_layer():
    """Sets NZ Addresses' LINZ layer number by hand, for when LINZ republishes it under a new one; blank goes back
    to looking it up in LINZ's catalogue."""
    layer = str((request.get_json(silent=True) or {}).get('linz_layer', '')).strip()
    if layer and not (layer.isdigit() and len(layer) <= 9):
        return {'error': "A layer number is digits only, e.g. 123113 (from the layer's page address on data.linz.govt.nz)."}, 400
    address_reference.save_settings({'linz_layer': layer})
    log_book.info("Address data: NZ Addresses layer %s", f"set by hand to {layer}" if layer else "back to automatic")
    return {'layer': int(layer) if layer else None}


@app.route('/api/address-data/updates')
def api_address_data_updates():
    """What the sources have now against what's loaded (only when the user asks)."""
    return address_reference.check_updates()


@app.route('/api/address-data/load', methods=['POST'])
def api_address_data_load():
    """Downloads and loads a country's data in the background ({'country': 'AU' or 'NZ'})."""
    country = str((request.get_json(silent=True) or {}).get('country', '')).upper()
    if country not in ('AU', 'NZ'):
        return {'error': 'Choose AU or NZ.'}, 400
    address_reference.close_all()
    error = address_reference.start(country, log_book, on_done=lambda: recheck_book_async(f'{country} data updated'))
    log_book.info("Address data: load %s %s", country, error or "started")
    return ({'error': error}, 409) if error else {'started': country}


@app.route('/api/address-data/status')
def api_address_data_status():
    job = address_reference.job_status()
    if job.get('state') in ('done', 'failed'):
        job['au'], job['nz'] = address_reference.loaded_info('AU'), address_reference.loaded_info('NZ')
    return job


@app.route('/api/address-data/lookup')
def api_address_data_lookup():
    """Checks one address against the official data: suburb + postcode + state, street, number."""
    return address_reference.check_address({k: request.args.get(k, '') for k in
                                            ('line1', 'line2', 'suburb', 'state', 'postcode', 'country')})


@app.route('/api/address-data/check-book', methods=['POST'])
def api_address_data_check_book():
    """Every address-book entry checked against the official data: counts per result and each entry's result."""
    started = time.perf_counter()
    rows, offset = [], 0
    while True:
        page, more = ADDRESS_BOOK.search('', 200, offset)
        rows += page
        offset += len(page)
        if not more or not page:
            break
    results = []
    for e in rows:
        r = address_reference.check_address(e)
        ADDRESS_BOOK.set_reference(e['id'], address_reference.assess(e))  # the book's own check, kept up to date
        results.append({'id': e['id'], 'receiver': e['receiver'], 'address': address_one_line(e),
                        'status': r['status'], 'country': r['country'], 'ms': r['ms'],
                        'checks': r['checks'], 'suggestions': r['suggestions']})
    counts = Counter(r['status'] for r in results)
    took = time.perf_counter() - started
    log_book.info("Address data: checked %d address-book entries in %.2fs: %s", len(results), took, dict(counts))
    return {'results': results, 'counts': counts, 'seconds': round(took, 2),
            'average_ms': round(sum(r['ms'] for r in results) / len(results), 1) if results else 0}


RECHECK = {'running': False, 'done': 0, 'reason': ''}
_RECHECK_LOCK = threading.Lock()


def recheck_book_async(reason):
    """Checks, in the background, the address-book entries not yet checked against the current official data (or
    changed since). Runs once after each update of the official data (every entry), and after a Generate or an import
    (only the entries those just saved). Never on a timer, never just because a page was opened."""
    if not address_reference.available():
        return
    with _RECHECK_LOCK:
        if RECHECK['running']:
            return
        RECHECK.update(running=True, done=0, reason=reason)
    book = ADDRESS_BOOK

    def work():
        started, seen = time.perf_counter(), set()
        try:
            version = address_reference.data_version()
            while True:
                batch = [e for e in book.stale_for_reference(version, 500) if e['id'] not in seen]
                if not batch:
                    break
                for e in batch:
                    seen.add(e['id'])
                    book.set_reference(e['id'], address_reference.assess(e))
                    RECHECK['done'] += 1
            if RECHECK['done']:
                log_book.info("Address book checked against the official data (%s): %d entries in %.1fs, %d need a look",
                              reason, RECHECK['done'], time.perf_counter() - started, book.needs_look_count())
        except Exception as e:
            log_book.exception("Address book check against the official data failed: %s", e)
        finally:
            RECHECK['running'] = False
    threading.Thread(target=work, daemon=True).start()


def _check_entry(row):
    """An entry just added or changed: checked against the official data straight away."""
    if address_reference.available() and isinstance(row, dict) and row.get('id'):
        try:
            ADDRESS_BOOK.set_reference(row['id'], address_reference.assess(row))
            return ADDRESS_BOOK.get(row['id'])
        except Exception as e:
            log_book.exception("Official address check failed for #%s: %s", row.get('id'), e)
    return row


@app.route('/api/addresses')
def api_addresses():
    query, offset = request.args.get('q', ''), request.args.get('offset', 0, type=int)
    rows, has_more = ADDRESS_BOOK.search(query, request.args.get('limit', 50, type=int), offset,
                                         needs_look=request.args.get('needs') == '1')
    # Nothing is checked from here: the book is checked once after each update of the official data
    return {'rows': rows, 'has_more': has_more, 'needs_look': ADDRESS_BOOK.needs_look_count(),
            'checking': RECHECK['running'], 'reference': address_reference.available()}


@app.route('/api/addresses/<int:address_id>/keep', methods=['POST'])
def api_address_keep(address_id):
    """Keep this address as is: the official data's mismatch stops being flagged until the address changes."""
    if not ADDRESS_BOOK.keep_as_is(address_id):
        return {'error': 'That address no longer exists.'}, 404
    log_book.info("Address #%s kept as is despite the official data", address_id)
    return ADDRESS_BOOK.get(address_id)


@app.route('/api/address-data/assess', methods=['POST'])
def api_address_data_assess():
    """One consignment address checked again after an edit in the preview ({'address', 'keep'})."""
    data = request.get_json(silent=True) or {}
    address = {k: str((data.get('address') or {}).get(k) or '') for k in ('line1', 'line2', 'suburb', 'state', 'postcode', 'country')}
    return _reference_for(address, {'ref_keep': data.get('keep')})


@app.route('/api/address-data/complete')
def api_address_data_complete():
    """Suggestions for one address field as it's typed: saved addresses the courier verified first, then other saved
    addresses (both as whole addresses), then places from the saved addresses, then the official data for that field.
    In the suburb and postcode fields a whole address is offered only when it's this receiver's own (receiver= the
    name in the form): anyone else's would put their street in; places fill just the suburb, state and postcode."""
    from engine.addresses.address_match import name_score
    field = request.args.get('field', '')
    value = request.args.get('value', '').strip()
    receiver = request.args.get('receiver', '').strip()
    ctx = {k: request.args.get(k, '') for k in ('line1', 'line2', 'suburb', 'state', 'postcode', 'country')}
    out = []
    if field in ('line1', 'line2', 'suburb', 'postcode') and len(value) >= 2:
        try:
            rows = ADDRESS_BOOK.search(value, 30)[0]
        except Exception:
            rows = []
        typed = _norm(value)
        rows = [r for r in rows if typed in _norm(r.get(field)) or _norm(r.get(field)).startswith(typed)]
        if field in ('suburb', 'postcode'):
            rows = [r for r in rows if receiver and name_score(receiver, r['receiver']) >= 0.85]
        seen = set()
        for verified in (True, False):
            n = 0
            for r in rows:
                key = _address_key(r['address'])
                if bool(r.get('verified_at')) != verified or key in seen or n >= 3:
                    continue
                seen.add(key)
                n += 1
                out.append({'source': 'verified' if verified else 'saved', 'label': r['address'] + (f", {r['country']}" if r['country'] != 'AU' else ''),
                            'detail': f"saved for {r['receiver']}" if r['receiver'] else 'saved address',
                            'fields': {k: r[k] for k in ('line1', 'line2', 'suburb', 'state', 'postcode', 'country')}})
    # Places from the saved addresses (verified first): a suburb with its state, postcode and country, or the suburbs
    # of a postcode. They come before the official data, and are the only source for NZ postcodes and regions.
    try:
        places = []
        if field == 'suburb':
            places = ADDRESS_BOOK.localities_starting(value)
        elif field == 'postcode' and re.fullmatch(r'\d{4}', value):
            places = [{**r, 'postcode': value} for r in ADDRESS_BOOK.suburbs_at(value)]
        shown = {o['label'] for o in out}
        for p in places[:4]:
            label = " ".join(x for x in (p['suburb'], p['state'], p['postcode']) if x) + (f", {p['country']}" if p['country'] != 'AU' else '')
            if label in shown:
                continue
            shown.add(label)
            n = p['verified'] or p['entries']
            out.append({'source': 'verified' if p['verified'] else 'saved', 'label': label,
                        'detail': f"in {n} {'verified' if p['verified'] else 'saved'} address{'es' if n != 1 else ''}",
                        'fields': {'suburb': p['suburb'], 'state': p['state'], 'postcode': p['postcode'], 'country': p['country'] or 'AU'}})
    except Exception as e:
        log_book.warning("Saved-place suggestions failed for %s=%r: %s", field, value, e)
    try:
        out += [{**o, 'source': 'official'} for o in address_reference.complete(field, value, ctx)]
    except Exception as e:
        log_book.warning("Official suggestions failed for %s=%r: %s", field, value, e)
    return {'options': out[:10]}


def _export_values(form):
    """The export details on the page: what's been typed (export_<field>), else the saved defaults."""
    typed = {k: form.get(f'export_{k}') for k in EXPORT_DEFAULTS if form.get(f'export_{k}') is not None}
    return clean_export({**load_export_defaults(EXPORT_FILE), **typed})[0]


@app.route('/api/export-defaults', methods=['GET', 'POST'])
def api_export_defaults():
    """The saved export defaults (GET), or keep these as the defaults (POST {field: value})."""
    if request.method == 'GET':
        return load_export_defaults(EXPORT_FILE)
    saved, problems = save_export_defaults(EXPORT_FILE, request.get_json(silent=True) or {})
    log_pack.info("Export defaults saved: %s%s", saved, f" (not usable, kept as before: {problems})" if problems else '')
    return {'saved': saved, 'problems': problems}


@app.route('/api/addresses/suggest')
def api_address_suggest():
    """Closest saved addresses to what's typed in a consignment's ✏️ form so far (any field), best first."""
    address = {k: request.args.get(k, '').strip() for k in EDITABLE_FIELDS}
    if not any(address.values()):
        return {'rows': []}
    return {'rows': [{k: s[k] for k in SUGGESTION_FIELDS + ('id', 'address', 'why', 'verified_at')} for s in _closest(address)]}


@app.route('/api/addresses', methods=['POST'])
def api_address_create():
    try:
        row = ADDRESS_BOOK.create(request.get_json(silent=True) or {})
        log_book.info("Address added #%s: %s", row.get('id'), row.get('receiver'))
        return _check_entry(row), 201
    except AddressBookError as e:
        log_book.warning("Address not added: %s", e)
        return {'error': str(e)}, 400


@app.route('/api/addresses/<int:address_id>', methods=['PUT'])
def api_address_update(address_id):
    try:
        row = ADDRESS_BOOK.update(address_id, request.get_json(silent=True) or {})
        log_book.info("Address #%s updated: %s", address_id, row.get('receiver') if isinstance(row, dict) else row)
        return _check_entry(row)
    except AddressBookError as e:
        log_book.warning("Address #%s not updated: %s", address_id, e)
        return {'error': str(e)}, 400


@app.route('/api/addresses/delete', methods=['POST'])
def api_addresses_delete():
    """Deletes the addresses picked on the Address Book page ({ids: [...]}), all in one go."""
    try:
        ids = sorted({int(i) for i in (request.get_json(silent=True) or {}).get('ids') or []})
    except (TypeError, ValueError):
        return {'error': 'Those addresses could not be read. Refresh the page and try again.'}, 400
    if not ids:
        return {'error': 'Pick the addresses to delete first.'}, 400
    n = ADDRESS_BOOK.delete_many(ids)
    log_book.info("Deleted %d address(es) at once: %s", n, ", ".join(f"#{i}" for i in ids[:50]) + (" …" if len(ids) > 50 else ''))
    return {'deleted': n}


@app.route('/api/addresses/<int:address_id>', methods=['DELETE'])
def api_address_delete(address_id):
    if ADDRESS_BOOK.delete(address_id):
        log_book.info("Address #%s deleted", address_id)
        return '', 204
    return {'error': 'That address no longer exists.'}, 404


# ---------- courier services (Address Book page, and "+ Add service" in the consignment preview) ----------
# Every change is a POST, so same_origin_only guards it.

def _services_payload():
    groups = SERVICE_STORE.load()['groups']
    for g in groups:
        g['logo_url'] = url_for('courier_logo', group_id=g['id'], v=os.path.getmtime(p)) if (p := SERVICE_STORE.logo_path(g)) else ''
    return {'groups': groups}


def _service_change(fn, what):
    try:
        result = fn()
        log_book.info("Courier services: %s", what)
        return {'ok': True, 'result': result, **_services_payload()}
    except ServiceError as e:
        log_book.warning("Courier services: %s not saved: %s", what, e)
        return {'error': str(e)}, 400


@app.route('/api/courier-services')
def api_courier_services():
    return _services_payload()


@app.route('/api/courier-services', methods=['POST'])
def api_courier_service_add():
    d = request.get_json(silent=True) or {}
    # Added in a group's card: a code already in another group moves into this one (the preview's + Add service
    # doesn't move anything: a code that's there already is an error)
    return _service_change(lambda: SERVICE_STORE.add_service(d.get('code'), d.get('name'), d.get('group') or None,
                                                             d.get('new_group') or '', move=bool(d.get('move'))),
                           f"added {d.get('code')}")


@app.route('/api/courier-services/<code>/update', methods=['POST'])
def api_courier_service_update(code):
    d = request.get_json(silent=True) or {}
    return _service_change(lambda: SERVICE_STORE.update_service(code, d.get('code'), d.get('name'), d.get('group') or None,
                                                                d.get('new_group') or ''), f"updated {code}")


@app.route('/api/courier-services/<code>/delete', methods=['POST'])
def api_courier_service_delete(code):
    return _service_change(lambda: SERVICE_STORE.delete_service(code), f"deleted {code}")


@app.route('/api/courier-groups', methods=['POST'])
def api_courier_group_add():
    name = (request.get_json(silent=True) or {}).get('name')
    return _service_change(lambda: SERVICE_STORE.add_group(name), f"group {name!r} added")


@app.route('/api/courier-groups/<group_id>/rename', methods=['POST'])
def api_courier_group_rename(group_id):
    name = (request.get_json(silent=True) or {}).get('name')
    return _service_change(lambda: SERVICE_STORE.rename_group(group_id, name), f"group {group_id} renamed {name!r}")


@app.route('/api/courier-groups/<group_id>/delete', methods=['POST'])
def api_courier_group_delete(group_id):
    return _service_change(lambda: SERVICE_STORE.delete_group(group_id), f"group {group_id} deleted")


@app.route('/api/courier-groups/<group_id>/logo', methods=['POST'])
def api_courier_group_logo(group_id):
    f = request.files.get('logo')
    if not f or not f.filename or os.path.splitext(secure_filename(f.filename))[1].lower() not in ('.png', '.jpg', '.jpeg', '.webp'):
        return {'error': 'Drop a PNG or JPG logo.'}, 400
    raw = f.read(LOGO_MAX_BYTES + 1)
    return _service_change(lambda: SERVICE_STORE.set_logo(group_id, raw), f"logo for {group_id}")


@app.route('/api/courier-groups/<group_id>/logo/delete', methods=['POST'])
def api_courier_group_logo_delete(group_id):
    return _service_change(lambda: SERVICE_STORE.delete_logo(group_id), f"logo for {group_id} removed")


@app.route('/courier-logo/<group_id>.png')
def courier_logo(group_id):
    group = next((g for g in SERVICE_STORE.load()['groups'] if g['id'] == group_id), None)
    path = SERVICE_STORE.logo_path(group)
    if not path:
        abort(404)
    return send_file(path, mimetype='image/png', max_age=0)


# ---------- Cut & Stack (engine/cut_stack/impose.py) ----------
# A PDF's pages imposed N to a sheet so the cut stack, piles stacked 1 on 2 on 3 ..., reads in order. Preview first:
# at 100% with a gap when the pages fit, else the choices (butted, scaled, fewer to a sheet), each shown as its first
# sheet. The PDF comes from an upload or from a project (ACR labels' "Open in Cut & Stack"): ?folder=…&file=….

# The PDF ACR labels Generate writes: 'ACR Labels 1 - J483074 - Spares run - 261213_1242.pdf' (numbered_name)
ACR_LABELS_PDF = re.compile(r'ACR Labels \d+ - .+\.pdf$', re.I)
CUT_STACK_PDF = re.compile(r'Cut and Stack \d+ - .+\.pdf$', re.I)


def _cut_stack_source(folder_path, pdf_files):
    """The PDF Cut & Stack last imposed in this project, for the card's Cut & Stack button to do it again: the record's
    'source' (the newest run whose PDF is still there), else, for a project from before the record kept it, the one
    PDF that isn't a Cut & Stack sheet or an earlier upload. None when there's no telling which."""
    for run in reversed((project_record.read(folder_path) or {}).get('history', [])):
        source = (run.get('details') or {}).get('source') if run.get('feature') == 'cut_stack' else None
        if source in pdf_files:
            return source
    left = [f for f in pdf_files if not CUT_STACK_PDF.match(f) and '(earlier upload ' not in f]
    return left[0] if len(left) == 1 else None

CUT_FITS = {'gap': "100%, with a gap", 'butted': "100%, butted together (one cut between pages)",
            'scaled': "Scaled down to fit, with a gap", 'fewer': "Fewer to a sheet, at 100% with a gap"}


def _project_pdf(folder, name):
    """A PDF in a project folder, from the address bar or a form: only a real file in a real project, or None."""
    folder, name = os.path.basename(str(folder or '')), os.path.basename(str(name or ''))
    if folder in ('', '.', '..') or not name.lower().endswith('.pdf'):
        return None
    # A file directly in a folder directly in projects/: '..' or a link never reaches anything else
    root = os.path.normcase(os.path.realpath(PROJECTS_FOLDER))
    path = os.path.realpath(os.path.join(PROJECTS_FOLDER, folder, name))
    if os.path.normcase(os.path.dirname(os.path.dirname(path))) != root or not os.path.isfile(path):
        return None
    return path


def _cut_source(form):
    """(path of the PDF to impose, project folder it's in or None) from the form: a new upload, the upload kept from
    the preview ('upload'), or a project's PDF ('folder' + 'file')."""
    file = request.files.get('pdf_file')
    if file and file.filename:
        if not file.filename.lower().endswith('.pdf'):
            raise ImposeError("Choose a PDF file.")
        name = f"cutstack_{datetime.now().strftime('%y%m%d_%H%M%S')}_{secure_filename(file.filename) or 'file.pdf'}"
        path = os.path.join(PROJECTS_FOLDER, name)
        file.save(path)
        return path, None
    upload = os.path.basename(form.get('upload', ''))
    if upload.startswith('cutstack_') and upload.lower().endswith('.pdf') and os.path.isfile(os.path.join(PROJECTS_FOLDER, upload)):
        return os.path.join(PROJECTS_FOLDER, upload), None
    path = _project_pdf(form.get('folder'), form.get('file'))
    if path:
        return path, os.path.basename(os.path.dirname(path))
    raise ImposeError("Choose the PDF to impose.")


def _cut_settings(form):
    sheet = form.get('sheet') if form.get('sheet') in CUT_SHEETS else 'A4'
    try:
        per_sheet = max(1, min(CUT_MAX, int(form.get('per_sheet') or 4)))
    except ValueError:
        per_sheet = 4
    try:
        gap = max(0.0, min(20.0, float(form.get('gap') or CUT_GAP)))
    except ValueError:
        gap = CUT_GAP
    return sheet, per_sheet, gap


@app.route('/cut-stack', methods=['GET', 'POST'])
def cut_stack_page():
    kept = _kept_view()
    if kept:
        return kept
    context = {'sheets': list(CUT_SHEETS), 'sheet': 'A4', 'per_sheet': 4, 'gap': CUT_GAP, 'fits': CUT_FITS}
    if request.method == 'GET':
        path = _project_pdf(request.args.get('folder'), request.args.get('file'))
        if path:
            context.update(folder=os.path.basename(os.path.dirname(path)), file=os.path.basename(path))
        return render_template('cut_stack.html', **context)
    try:
        path, folder = _cut_source(request.form)
        sheet, per_sheet, gap = _cut_settings(request.form)
        context.update(sheet=sheet, per_sheet=per_sheet, gap=gap,
                       source_name=re.sub(r'^cutstack_\d{6}_\d{6}_', '', os.path.basename(path)),
                       folder=folder or '', file=os.path.basename(path) if folder else '',
                       upload='' if folder else os.path.basename(path))
        size, count = page_size(path)
        options = cut_layouts(size, CUT_SHEETS[sheet], per_sheet, gap)
        context.update(page_count=count, page_mm=(round(size[0] / CUT_MM), round(size[1] / CUT_MM)))
        fit = request.form.get('fit') or 'gap'
        if 'generate' in request.form:
            layout = options.get(fit)
            if not layout:
                raise ImposeError("That choice doesn't work for these settings: preview again and pick another.")
            title = re.sub(r'^cutstack_\d{6}_\d{6}_', '', os.path.splitext(os.path.basename(path))[0])
            if not folder:
                folder = f"{clean_file_name(title)[:40] or 'Cut and Stack'}_{datetime.now().strftime('%y%m%d_%H%M')}"
                os.makedirs(os.path.join(PROJECTS_FOLDER, folder), exist_ok=True)
                source = os.path.basename(path)[len('cutstack_YYMMDD_HHMMSS_'):] or 'source.pdf'
                moved = os.path.join(PROJECTS_FOLDER, folder, source)
                earlier = _earlier_uploads(path, 'cutstack_')
                shutil.move(path, moved)
                path = moved
                _move_earlier_uploads(earlier, os.path.join(PROJECTS_FOLDER, folder), source, log_cut)
            out_name = numbered_name(os.path.join(PROJECTS_FOLDER, folder), "Cut and Stack", clean_file_name(title)[:40],
                                     f"{layout['per_sheet']} up {sheet}")
            out_path = os.path.join(PROJECTS_FOLDER, folder, out_name)
            info = cut_impose(path, out_path, layout, title)
            project_record.record(os.path.join(PROJECTS_FOLDER, folder), 'cut_stack', [out_name],
                                  per_sheet=layout['per_sheet'], sheet=sheet, source=os.path.basename(path))
            log_cut.info("Cut & Stack %s: %d pages, %d to a %s sheet (%s), %d sheets + guide -> %s/%s", title, info['pages'],
                         layout['per_sheet'], sheet, cut_describe(layout), info['sheets'], folder, out_name)
            context.update(done=True, folder=folder, out_name=out_name, info=info, layout_text=cut_describe(layout))
            return _show('cut_stack.html', **context)
        # Preview: the choices and each one's first sheet
        choices = []
        for key in ('gap', 'butted', 'scaled', 'fewer'):
            layout = options.get(key)
            if not layout or (key != 'gap' and options.get('gap')):
                continue  # at 100% with the gap it fits: nothing else to choose
            if key == 'fewer' and layout['per_sheet'] == per_sheet:
                continue
            # Big enough to check the pages on it: 100 dpi (as wide as its card), a JPEG to keep the page light
            png = cut_preview(path, layout, dpi=100, jpeg=True)
            choices.append({'key': key, 'label': CUT_FITS[key], 'text': cut_describe(layout),
                            'per_sheet': layout['per_sheet'], 'scale': round(layout['scale'] * 100),
                            'image': "data:image/jpeg;base64," + base64.b64encode(png).decode('ascii')})
        if not choices:
            raise ImposeError(f"{per_sheet} pages of {context['page_mm'][0]} x {context['page_mm'][1]} mm don't go on {sheet} "
                              f"in any way: choose a bigger sheet or fewer to a sheet.")
        return _show('cut_stack.html', **context, choices=choices, fits_as_asked=bool(options.get('gap')),
                     filename=context['upload'])
    except ImposeError as e:
        return _show('cut_stack.html', **context, error=str(e))
    except Exception as e:
        log_cut.exception("Cut & Stack failed: %s", e)
        return _show('cut_stack.html', **context, error=f"Couldn't impose this PDF: {e}")


# ---------- ACR labels (engine/acr_labels/acr_labels.py) ----------
# Generate Labels' second group: Zebra labels from a horizontal file whose column A names the rows. Upload, see what
# each column / ACR group makes (and what doesn't split evenly), then Generate into a project.

def _acr_upload(form):
    """The workbook: a new upload (kept at the top of projects/, like Generate Labels' uploads), or the one already
    uploaded ('filename')."""
    file = request.files.get('excel_file')
    if file and file.filename:
        if not file.filename.lower().endswith(('.xlsx', '.xlsm')):
            raise AcrError("Choose an Excel file (.xlsx).")
        name = f"acr_{datetime.now().strftime('%y%m%d_%H%M%S')}_{secure_filename(file.filename) or 'file.xlsx'}"
        path = os.path.join(PROJECTS_FOLDER, name)
        file.save(path)
        return path
    name = os.path.basename(form.get('filename', ''))
    path = os.path.join(PROJECTS_FOLDER, name)
    if name.startswith('acr_') and os.path.isfile(path):
        return path
    raise AcrError("Choose the distribution file.")


def _earlier_uploads(path, prefix):
    """Other uploads of the same file still loose at the top of projects/, oldest first: copies made while this job was
    prepared. ACR labels ('acr_') and Cut & Stack ('cutstack_') give each upload its own <prefix><time>_ name, so
    uploading the file again leaves the earlier copy there; Generate Labels and Packing Sheets replace it instead."""
    used = os.path.basename(path)
    stamp = re.escape(prefix) + r'\d{6}_\d{6}_'
    copy = re.compile(stamp + re.escape(re.sub('^' + stamp, '', used)))
    return sorted(os.path.join(PROJECTS_FOLDER, n) for n in os.listdir(PROJECTS_FOLDER)
                  if n != used and copy.fullmatch(n) and os.path.isfile(os.path.join(PROJECTS_FOLDER, n)))


def _move_earlier_uploads(earlier, folder_path, source_name, log):
    """Every upload ends up in its job's project: the earlier ones go in with the one used, named by when they were
    uploaded ('Spares (earlier upload 13-12 09.42.00).xlsx'). Nothing is lost (an earlier workbook could hold edits
    made through Open Excel). One that can't move (still open somewhere) stays, and the log says so."""
    stem, ext = os.path.splitext(source_name)
    for old in earlier:
        m = re.search(r'_(\d{2})(\d{2})(\d{2})_(\d{2})(\d{2})(\d{2})_', os.path.basename(old))
        when = f"{m.group(3)}-{m.group(2)} {m.group(4)}.{m.group(5)}.{m.group(6)}"
        try:
            if old.lower().endswith(('.xlsx', '.xlsm')):
                close_if_open_elsewhere(old)
            shutil.move(old, os.path.join(folder_path, unused_name(folder_path, f"{stem} (earlier upload {when}){ext}")))
        except OSError as e:
            log.warning("  couldn't move the earlier upload %s into the project: %s", os.path.basename(old), e)


def _acr_view(data):
    """What the page shows of read_acr(): each group's columns, labels and notes (no picture bytes)."""
    groups = []
    for g in data['groups']:
        first = g['labels'][0] if g['labels'] else {}
        groups.append({'where': g['where'], 'acr': g['acr'], 'bulk': g['bulk'], 'labels': len(g['labels']),
                       'notes': g['notes'], 'shared_qty': g.get('shared_qty', False),
                       'columns': [{'letter': x['letter'], 'job': x['job'], 'desc': x['desc'], 'item': x['item'],
                                    'qty': qty_text(x['qty'], x['unit']) if x['qty'] is not None else (x['qty_text'] or '-'),
                                    'per_label': qty_text(first[x['letter']], x['unit']) if x['letter'] in first else '',
                                    'art': bool(x['art'])} for x in g['columns']]})
    return groups


@app.route('/acr-labels', methods=['GET', 'POST'])
def acr_labels_page():
    kept = _kept_view()
    if kept:
        return kept
    if request.method == 'GET':
        return render_template('acr_labels.html')
    context = {}
    try:
        path = _acr_upload(request.form)
        context['filename'] = os.path.basename(path)
        context['source_name'] = re.sub(r'^acr_\d{6}_\d{6}_', '', context['filename'])
        # Open in Excel (the Open Excel button) with changes not saved yet: saved first, so Update Previews and
        # Generate read what's in Excel; the page says which saved version it read
        excel = save_if_open_elsewhere(path)
        context['file_note'] = {'saved_at': datetime.fromtimestamp(os.path.getmtime(path)).strftime('%d/%m/%Y %H:%M:%S'),
                                'excel': excel}
        # The tab asked for, else the first one laid out for ACR labels. Whatever happens next, the page keeps the
        # file and its tabs, so another tab can be picked (a tab that isn't for ACR labels only says so)
        sheets, ready = acr_tabs(path)
        asked = request.form.get('sheet')
        sheet = asked if asked in sheets else (ready or sheets[0])
        context.update(sheets=sheets, sheet=sheet, ready=ready, project_name=request.form.get('project_name', ''))
        try:
            data = read_acr(path, sheet)
        except AcrError as e:
            hint = f" Tab '{ready}' looks laid out for ACR labels." if ready and ready != sheet else ''
            raise AcrError(f"Tab '{sheet}' isn't laid out for ACR labels: {e}{hint} Pick another tab above.")
        context.update(rows=data['rows'], groups=_acr_view(data), warnings=data['warnings'],
                       no_labels=data['no_labels'], total=sum(len(g['labels']) for g in data['groups']))
        if 'generate' not in request.form:
            return _show('acr_labels.html', **context)
        if excel == 'busy':
            raise AcrError(f"{context['source_name']} is open in Excel in the middle of editing a cell, so it can't be "
                           f"saved. Press Enter (or Esc) in Excel, then Update Previews and Generate again.")
        close_if_open_elsewhere(path)  # it moves into the project folder: Excel would hold it
        jobs = [x['job'] for g in data['groups'] for x in g['columns'] if x['job']]
        job = job_series(jobs[0]) if jobs else ''
        name = clean_file_name(_project_name(request.form.get('project_name'), os.path.splitext(context['source_name'])[0]))
        stamp = datetime.now().strftime("%y%m%d_%H%M")
        folder = f"{name}_{stamp}"
        folder_path = os.path.join(PROJECTS_FOLDER, folder)
        os.makedirs(folder_path, exist_ok=True)
        earlier = _earlier_uploads(path, 'acr_')
        shutil.move(path, os.path.join(folder_path, context['source_name']))
        _move_earlier_uploads(earlier, folder_path, context['source_name'], log_acr)
        out_name = numbered_name(folder_path, "ACR Labels", job, name, stamp)
        info = generate_acr_labels(data, os.path.join(folder_path, out_name))
        if job:
            project_record.set_job(folder_path, job)
        project_record.record(folder_path, 'acr_labels', [out_name], labels=info['labels'])
        log_acr.info("ACR labels %s: %d labels from %d groups -> %s/%s", context['source_name'], info['labels'],
                     info['groups'], folder, out_name)
        for w in data['warnings']:
            log_acr.info("  %s", w)
        context.update(done=True, folder=folder, out_name=out_name, info=info, filename='')
        return _show('acr_labels.html', **context)
    except AcrError as e:
        return _show('acr_labels.html', **context, error=str(e))
    except Exception as e:
        log_acr.exception("ACR labels failed: %s", e)
        return _show('acr_labels.html', **context, error=f"Couldn't read this file: {e}")


@app.route('/packing-labels', methods=['GET', 'POST'])
def create_packing_labels():
    """Packing labels (PDF) and courier CSVs from a packing list (a Packing Spec column, rows merged per box)."""
    return _distribution_page('labels')


@app.route('/packing-labels/horizontal', methods=['GET', 'POST'])
def create_horizontal_labels():
    """Packing labels from a horizontal distribution file (a row per store, a column per item, packs under merged
    headers), in packing-sheet order, optionally with the Signature Links file of its Packing Sheets run."""
    return _distribution_page('horizontal')


@app.route('/courier-import', methods=['GET', 'POST'])
def courier_import():
    """Courier Import: only the courier CSV, from an address list with a column per pack (courier_import.py)."""
    return _distribution_page('courier')


def _signature_note(signature):
    """What the preview says about the Signature Links file of a horizontal job."""
    if not signature:
        return {'loaded': False}
    return {'loaded': True, 'plugin': sorted(signature.get('plugin') or {}), 'codes': sorted(signature.get('codes') or {}),
            'barcodes': len(signature.get('barcodes') or {})}


def _keep_signature_upload(upload, filepath, tabs):
    """Keeps the Signature Links file sent with a horizontal distribution file next to it (an older one is
    removed, so a re-scan without one doesn't use it). upload: the uploaded file, or a project's file path. With a Label Plugin tab, the tabs it describes come
    with their header rows filled in, still unticked: the user ticks the tabs to use, as on Packing Sheets.
    Returns (user_inputs or None, error text or None)."""
    path = _signature_path(filepath)
    if os.path.exists(path):
        os.remove(path)
    if isinstance(upload, str):  # a project's own Signature Links file: copied, the project keeps its own
        shutil.copy2(upload, path)
        shown = os.path.basename(upload)
    elif not upload or not upload.filename:
        return None, None
    elif os.path.splitext(upload.filename)[1].lower() not in ('.xlsx', '.xlsm'):
        return None, "The Signature Links file must be an .xlsx file (the one Packing Sheets made)."
    else:
        upload.save(path)
        shown = upload.filename
    try:
        signature = read_signature_file(path)
    except Exception as e:
        os.remove(path)
        return None, f"Could not read the Signature Links file: {e}"
    plugin = signature.get('plugin') or {}
    log_pack.info("  Signature Links %s: codes for %d tab(s), Label Plugin for %s", secure_filename(shown),
                  len(signature['codes']), sorted(plugin) or 'none')
    if not plugin:
        return None, None
    inputs = {}
    for tab in tabs:
        t = plugin.get(tab)
        above = (t['first_row'] - 1 if t and t.get('first_row') else
                 max([r for r in (t.get('pack_group_row'), t.get('job_id_row')) if r] or [1]) if t else 1)
        # Header rows filled in from the Label Plugin; every tab starts unticked, as in every tool: the user picks them
        inputs[tab] = {'selected': False, 'header_row': str(above)}
    return inputs, None


def _sheets_for_labels(project_dir, excel_path, filename, tabs, blueprints, log):
    """The Packing Sheet and Signature Links of a horizontal file whose labels were made without a Signature Links
    file: Packing Sheets (generate_all_outputs, Excel) run on it with every pack of each tab, from the layout the
    labels were read with (read_horizontal's blueprint: the first Packing Spec cell on the pack row, the first item's
    job number, the store column). Only the two files go into the project, under their usual names. The labels don't
    wait on it: a tab it can't do, or Excel failing, is a note on the result page.
    Returns ([file names put in the project], note: why it wasn't (fully) made, '' when it was)."""
    usable, skipped = [], []
    for tab in tabs:
        b = blueprints.get(tab) or {}
        if b.get('final_file'):  # a Packing Sheets output already: its codes would be coded again
            skipped.append(f"{tab} already has packing-sheet code columns (a Final file): use its own Signature Links file")
        elif not b.get('start_cell') or not b.get('job_cell'):
            skipped.append(f"{tab} has no Packing Spec columns on its pack header row (Packing Sheets reads them there)")
        else:
            usable.append(tab)
    note = "; ".join(skipped)
    if not usable:
        log.info("  no Packing Sheet made: %s", note)
        return [], f"No Packing Sheet or Signature Links made: {note}."
    made = []
    try:
        progress.stage("Making the Packing Sheet and Signature Links", 99, 100)
        tab_data, inputs = {}, {}
        for tab in usable:
            b = blueprints[tab]
            tab_data[tab] = generate_tab_map(excel_path, tab, b['start_cell'], b['job_cell'], b['store_col'])['backend_data']
            inputs[tab] = {'start': b['start_cell'], 'job': b['job_cell'], 'store': b['store_col'],
                           'selected_packs': [p['name'] for p in tab_data[tab]['pack_ranges']]}
        with tempfile.TemporaryDirectory() as work:
            with app_log.step(log, f"  Packing Sheet and Signature Links for {', '.join(usable)}"):
                _, sheet, links, _ = generate_all_outputs(excel_path, filename, usable, inputs, tab_data, work)
            for name in (sheet, links):
                if name:
                    kept = unused_name(project_dir, name)
                    shutil.move(os.path.join(work, name), os.path.join(project_dir, kept))
                    made.append(kept)
    except Exception as e:
        log.exception("  the Packing Sheet couldn't be made (the labels are done): %s", e)
        return made, f"The labels are done, but the Packing Sheet and Signature Links couldn't be made: {e}. Make them " \
                     "on the Packing Sheets page."
    return made, (f"Packing Sheet made for {', '.join(usable)} only: {note}." if note else '')


def _distribution_page(mode):
    """Packing Labels and Courier Import share one page and its steps: upload, tabs and header rows, the preview
    (Column mapping, consignment table with the address book, ✏️ edits, merges, service codes, weights), the
    courier CSV choice and Generate. mode 'labels': packing labels PDF + courier CSVs + label map, from a packing
    list. mode 'courier': the courier CSV(s) only, from an address list whose pack columns are headed 1, 2, 3 …;
    each pack's Item Reference is T<tab>P<pack> ('T1P2')."""
    kept = _kept_view()
    if kept:
        return kept
    courier_mode = mode == 'courier'
    horizontal_mode = mode == 'horizontal'
    log = log_import if courier_mode else log_pack
    # Started from a Packing Sheets project: every step keeps it, and Generate saves into it
    into = _sheet_project(request.form.get('from_project')) if horizontal_mode and request.method == 'POST' else ''
    into_label = (lambda p, _, j: f"{j} | {p}" if j else p)(*re.sub(r'_\d{6}_\d{4}$', '', into).partition('_Job-')) if into else ''

    def show(**context):
        if context.get('page_error'):  # what the run did before it stopped, and where: shown under the message
            context.setdefault('run_log', progress.lines_now())
            context.setdefault('run_failure', next((f for f in (log_view.stopped_at(x.get('more')) for x in context['run_log']) if f), None))
        context.setdefault('from_project', into)
        context.setdefault('from_project_label', into_label if context['from_project'] == into else '')
        return _show('packing_labels.html', mode=mode, **context)
    if request.method == 'GET':
        return show(sheet_projects=_sheet_projects() if horizontal_mode else [])

    # STEP 1b: a Packing Sheets project's Final file and its Signature Links (the dashboard's Generate Labels button,
    # or 'Use a Packing Sheets project' on this page): copied in as the upload, so the project itself stays as it is
    if (horizontal_mode and request.form.get('from_project') and not request.form.get('filename')
            and not (request.files.get('file') and request.files['file'].filename)):
        project = _sheet_project(request.form['from_project'])
        if not project:
            return show(page_error="That Packing Sheets project isn't on the dashboard any more: pick one from the list.",
                        sheet_projects=_sheet_projects())
        folder = os.path.join(app.config['UPLOAD_FOLDER'], project)
        finals, signature = _sheet_outputs(folder)
        final = os.path.basename(request.form.get('final_file', '')) or (finals[0] if len(finals) == 1 else '')
        if final not in finals:
            return show(page_error="Choose the project's Final file to make the labels from.", sheet_projects=_sheet_projects())
        filename = secure_filename(final)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        try:
            close_if_open_elsewhere(filepath)
            shutil.copy2(os.path.join(folder, final), filepath)
            wb = openpyxl.load_workbook(filepath, read_only=True)
            try:
                tabs = wb.sheetnames
            finally:
                wb.close()
            log.info("From project %s: %s (%d tab(s)), Signature Links %s", project, final, len(tabs), signature or 'none')
            inputs, sig_error = _keep_signature_upload(os.path.join(folder, signature) if signature else None, filepath, tabs)
            if sig_error:
                return show(page_error=sig_error, sheet_projects=_sheet_projects())
            return show(tabs=tabs, filename=filename, user_inputs=inputs, from_project=project)
        except Exception as e:
            log.exception("Could not load %s from project %s", final, project)
            return show(page_error=f"Could not read '{final}' from the project: {e}", sheet_projects=_sheet_projects())

    # STEP 1: Handle File Upload
    if 'file' in request.files:
        file = request.files['file']
        original_filename = file.filename or ''
        extension = os.path.splitext(original_filename)[1].lower()
        if not original_filename:
            return show(page_error="Choose an Excel file to scan.")
        if extension not in ('.xlsx', '.xls'):
            return show(page_error="Unsupported file type. Choose an .xlsx or .xls file.")
        filename = secure_filename(original_filename)
        if not filename:
            return show(page_error="The uploaded filename is not valid.")
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        try:
            close_if_open_elsewhere(filepath)
            file.save(filepath)
            filepath = convert_legacy_excel_to_xlsx(filepath)
            filename = os.path.basename(filepath)

            wb = openpyxl.load_workbook(filepath, read_only=True)
            try:
                tabs = wb.sheetnames
            finally:
                wb.close()

            log.info("Upload %s: %d tab(s) %s", filename, len(tabs), tabs)
            inputs = None
            if horizontal_mode:
                inputs, sig_error = _keep_signature_upload(request.files.get('signature_file'), filepath, tabs)
                if sig_error:
                    return show(page_error=sig_error)
            return show(tabs=tabs, filename=filename, user_inputs=inputs)
        except Exception as e:
            log.exception("Could not scan upload %s", original_filename)
            return show(page_error=f"Could not scan '{original_filename}': {e}")
    # Base variables for Step 2 & 3
    filename = request.form.get('filename')
    if not filename:
        return redirect(url_for(request.endpoint))
        
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], os.path.basename(filename))
    if not os.path.isfile(filepath):
        return show(page_error="The uploaded file is no longer available. Scan it again.")
    all_tabs = request.form.getlist('all_tabs')
    selected_tabs = request.form.getlist('selected_tabs')
    
    # Save inputs so UI remembers what user typed
    user_inputs = {}
    for tab in all_tabs:
        user_inputs[tab] = {
            'selected': tab in selected_tabs,
            'header_row': request.form.get(f'header_row_{tab}', '1')
        }

    # Tabs start unticked, so Auto-Map (or Generate) with none ticked says so instead of quietly showing nothing
    if not selected_tabs and ('preview' in request.form or 'generate' in request.form):
        log.info("%s %s: no tab ticked", 'Generate' if 'generate' in request.form else 'Preview', filename)
        return show(tabs=all_tabs, filename=filename, user_inputs=user_inputs, no_tabs=True)

    # Action: Update Previews
    if 'preview' in request.form:
        log.info("Preview %s: tabs %s", filename, selected_tabs)
        started = time.perf_counter()
        # The upload may be open in Excel (the Open button): changes not saved yet are saved first, so the preview
        # shows what's in Excel. The page says which saved version it read.
        excel = save_if_open_elsewhere(filepath)
        saved_at = datetime.fromtimestamp(os.path.getmtime(filepath))
        file_note = {'saved_at': saved_at.strftime('%d/%m/%Y %H:%M:%S'), 'excel': excel}
        log.info("  file saved %s; open in Excel: %s", file_note['saved_at'], excel or 'no')
        previews = []
        header_rows = {}  # each tab's header row as a number (a blank, 0 or text one is read as row 1)
        tab_groups = {}  # each tab's packs as read here: its live cell preview, and the consignments (read once)
        for tab in selected_tabs:
            choices = _column_choices(request.form, tab, mode)
            try:
                header_row = max(1, int(user_inputs[tab]['header_row']))
            except ValueError:
                header_row = 1
            header_rows[tab] = header_row
            mapping = _mapping_view(filepath, header_row, tab, choices, mode)
            if choices:
                log.info("  tab %s: columns set by hand %s", tab, choices)
            try:
                pack_groups, last_row, found_headers, warnings = _read_tab(filepath, header_row, tab, choices, mode,
                                                                           selected_tabs.index(tab) + 1)
                
                total_packs = len(pack_groups)
                total_stores = len(set(g['store_name'] for g in pack_groups.values()))
                log.info("  tab %s (header row %d): %d packs, %d stores, last row %s, %d warning(s)",
                              tab, header_row, total_packs, total_stores, last_row, len(warnings))
                for w in warnings:  # each on its own line, where it is and what it is, for the Logs page
                    (log.warning if w.get('major') else log.info)("    needs a look: %s", issue_text(w))
                tab_groups[tab] = pack_groups

                previews.append({
                    'sheet_name': tab, 
                    'total_packs': total_packs, 
                    'total_stores': total_stores, 
                    'last_row': last_row,
                    'found_headers': found_headers, # Pass headers to the UI
                    'warnings': warnings,
                    'mapping': mapping,
                    'blueprint': found_headers.get('blueprint'),  # horizontal files: the layout, as Packing Sheets shows it
                    'error': None
                })
            except PackCheckError as e:
                log.warning("  tab %s: %d problem(s) stop it from generating; fix them in the Excel file, then Update Previews",
                            tab, len(e.issues))
                for i in e.issues:  # every one, where it is: the Logs page lists them under the preview
                    log.warning("    %s", issue_text(i))
                for w in e.warnings:
                    log.info("    needs a look: %s", issue_text(w))
                previews.append({'sheet_name': tab, 'error': True, 'issues': e.issues, 'warnings': e.warnings, 'mapping': mapping,
                                 'blueprint': getattr(e, 'blueprint', None)})  # the layout, to see where it went wrong
            except ValueError as e:  # a column that can't be found: picked in the Column mapping
                log.warning("  tab %s: %s", tab, e)
                previews.append({'sheet_name': tab, 'error': True, 'issues': [{'rows': '', 'col': '', 'text': str(e), 'detail': ''}],
                                 'warnings': [], 'mapping': mapping})
            except Exception as e:
                log.exception("  tab %s could not be read", tab)
                previews.append({'sheet_name': tab, 'error': True, 'issues': [{'rows': '', 'col': '', 'text': str(e), 'detail': ''}],
                                 'warnings': [], 'mapping': mapping})

        courier = None
        if previews and not any(p['error'] for p in previews):
            combined, tab_of = {}, {}
            for tab in selected_tabs:
                groups = tab_groups[tab]
                combined.update({f"{tab} - {k}": v for k, v in groups.items()})
                tab_of.update({f"{tab} - {k}": selected_tabs.index(tab) + 1 for k in groups})
                if courier_mode:
                    _import_refs(groups, selected_tabs.index(tab) + 1)
            # The Excel address as written; what the address book knows is offered in the row, never filled in by itself.
            # Asked before the postcodes are filled, so a saved (verified) address is still offered for those rows
            edits = _consignment_edits(request.form)
            edits.pop('__offered__', None)
            book_options = _book_options(combined, edits)
            edits, fill_notes = _postcode_fills(combined, edits, log)
            services = SERVICE_STORE.services()
            options = service_options(load_service_usage(SERVICE_USAGE_FILE, {x['code'] for x in services}), services)
            most_used = options[0]['code'] if options and options[0]['used'] else ''
            fixed = {**DEFAULT_FIXED, 'service_code': most_used,
                     **{k: request.form[k] for k in ('who_pays', 'charge_account', 'service_code', 'reference') if k in request.form}}
            weights = _carton_weights(request.form)
            pallet_specs = _pallet_specs(request.form)  # the bulk packs' Packing Specs typed in their boxes
            pallet_edits = _pallet_edits(request.form)  # their courier CSV entries' receiver and address, typed in their cards
            consignments, cartons, courier_warnings = build_consignments(combined, edits, fixed['service_code'],
                                                                         SPEC_STORE.resolver(), weights, _verified_place,
                                                                         pallet_specs, pallet_edits)
            if courier_mode:
                _import_item_refs(cartons, combined)
            elif horizontal_mode:  # each item card named as its packing label prints it ('145T2P1. Rebel Karrinyup')
                serials = _label_serials(combined, tab_of, horizontal_mode)
                for x in cartons:
                    x['label_name'] = label_title(serials.get(x['pack_key']), x['store'])
            # Each consignment's S.No in the distribution file, under its number: '01' (one tab) or '01T2' (several).
            # Horizontal files give it with the pack (build_consignments); vertical ones by their label serials
            if not courier_mode:
                pack_serials = _label_serials(combined, tab_of, horizontal_mode)
                for c in consignments:
                    sno = c.get('sno') or re.sub(r'P\d+$', '', pack_serials.get(c['cartons'][0]['pack_key'], '') if c['cartons'] else '')
                    c['sno'] = re.sub(r'T\d+$', '', sno) if len(selected_tabs) == 1 else sno
            for c in consignments:  # the postcode the official data filled in, or why it couldn't
                c['filled'] = (edits.get(c['id']) or {}).get('filled', '') if c['edit_source'] == 'official' else ''
                # Kept out of the bulk pack at its address (Keep separate in its card): sent on its own
                c['bulk_separate'] = bool((edits.get(c['id']) or {}).get('bulk_separate')) and not c.get('pallet')
                c['fill_note'] = fill_notes.get(c['id'], '') if c.get('no_address') else ''
            kept_apart = {sid for sid, e in edits.items() if isinstance(e, dict) and e.get('separate')}
            consignments = _receiver_groups(_check_against_book(consignments, edits, book_options), kept_apart)  # one receiver's next to each other
            consignments = _pallet_order(consignments)  # one address's people next to each other, under its banner
            consignments = _table_group_heads(consignments)  # a bulk pack's consignments are in its card
            # A store kept at its different addresses on purpose: the file's warning about its addresses goes too
            apart = {_norm(c['destination']['receiver']) for c in consignments if c.get('kept_separate')}
            if apart:
                for bp in previews:
                    bp['warnings'] = [w for w in bp.get('warnings') or []
                                      if not any(_norm(w.get('text', '')).startswith(f"{n} store address") or
                                                 _norm(w.get('text', '')).startswith(f"{n} installer addresses") for n in apart)]
            # Specs the Packing Specs page doesn't know yet are listed there for the user to fill in
            try:
                SPEC_STORE.note_unknown(x['packing_spec'] for x in cartons if x['spec_kind'] == 'unknown')
            except OSError as e:
                log_specs.warning("Could not note new packing specs: %s", e)
            # Courier Import: the job numbers above the header rows (or in the file name)
            series, all_series = (reference_in_sheets(filepath, [(t, header_rows[t]) for t in selected_tabs], filename)
                                  if courier_mode else detect_series(combined))
            if len(all_series) > 1:
                courier_warnings.insert(0, f"Job numbers use more than one series ({', '.join(all_series)}). Using {series}; change it below if needed.")
            status = {}
            for c in consignments:
                status[c['book']] = status.get(c['book'], 0) + 1
            log.info("  %d cartons in %d consignments | job %s (found %s) | service %s | address book: %s",
                          len(cartons), len(consignments), series or '-', all_series or 'none', fixed.get('service_code') or '-',
                          ", ".join(f"{k} {v}" for k, v in sorted(status.items())))
            for w in courier_warnings:
                log.info("  courier check: %s", w)
            log.info("Preview ready in %.2fs", time.perf_counter() - started)
            courier = {
                'consignments': [{**c, 'address': one_line(c['destination']),
                                  'source_text': (c['original']['raw'] if c['original']['postcode'] in c['original']['raw']
                                                  else ", ".join(x for x in (c['original']['raw'], c['original']['suburb'], c['original']['state'], c['original']['postcode']) if x))
                                                 or f"{c['original']['receiver']} (no address in the file)",
                                  'original_json': json.dumps({k: c['original'][k] for k in EDITABLE_FIELDS + ('authority_to_leave',)})}
                                 for c in consignments],
                # Couriers' own areas in the State filter ('Flash-NSW': Greater Metro Sydney), by postcode
                'regions': REGION_FILTERS,
                'carton_count': len(cartons),
                # "Collect from warehouse": the saved names and their colours, and the colours a new name can get, so
                # the page shows a typed name's colour straight away (script.js section 30, collectors.assign)
                'collectors': _collectors_for_page(),
                'collected': sum(1 for c in consignments if c['collection']['on']),
                # Pallets (mark_pallets): the colours the page gives pallet 1, 2 … as they're grouped
                'pallet_palette': PALLET_PALETTE,
                # The bulk packs (pallets) as they stand: each one courier CSV entry, shown with what goes in it
                'pallets': [{**p, 'ref': _reference_for(p['destination']) if p.get('destination') else None}
                            for p in pallet_summary(consignments)],
                'pallet_specs_json': json.dumps(pallet_specs),
                'pallet_edits_json': json.dumps(pallet_edits),
                'weights_json': json.dumps(weights),
                'spec_gaps': any(x['spec_kind'] in ('unknown', 'incomplete') for x in cartons),
                'unverified': sum(c['book'] == 'unverified' for c in consignments),
                'ref_mismatch': sum(c['ref']['level'] == 'mismatch' and not c['ref'].get('soft') for c in consignments),
                'ref_loaded': address_reference.available(),
                'missing': sum(c['book'] == 'missing' and not c.get('collect') for c in consignments),
                'warnings': courier_warnings,
                'review': {**_review(previews, cartons, courier_warnings), 'collect': _collect_lines(collect_summary(consignments, combined))},
                'fixed': {'reference': series, **fixed},
                'edits_json': json.dumps(edits),
                'book_option_rows': sum(1 for c in consignments if c['book_options']),
                # Export details for deliveries outside Australia (OpenFreight): as typed so far, else the defaults
                'export': _export_values(request.form),
                'international': sum(1 for c in consignments if (c['destination'].get('country') or 'AU').upper() != 'AU'),
                'service_options': options,
                'service_groups': [{'id': g['id'], 'name': g['name']} for g in SERVICE_STORE.load()['groups']],
                # Horizontal labels: grouped by allocation or not, dividers or not, as chosen (kept through a preview)
                'label_grouping': 'store' if request.form.get('label_grouping') == 'store' else 'code',
                'code_dividers': request.form.get('code_dividers', '1') == '1',
            }

        preview_cells = {}  # each tab's first package group, for its own live preview under its own cell layout
        if not courier_mode:
            try:
                preview_cells = {tab: cell_preview(groups) for tab, groups in tab_groups.items() if groups}
            except Exception:
                log.exception("  live cell preview could not be built")

        signature = _signature_for(filepath) if horizontal_mode else None
        return show(tabs=all_tabs, filename=filename, user_inputs=user_inputs, previews=previews, courier=courier,
                               file_note=file_note, cell_previews=preview_cells,
                               signature_note=_signature_note(signature) if horizontal_mode else None,
                               shared_job_warnings=_shared_jobs(previews, log) if horizontal_mode else [])

    # Action: Generate Final PDF & Save to Project
    if 'generate' in request.form:
        combined_pack_groups = {}
        
        # Grab the sorted layout order from the frontend, and filter out 'empty' slots
        attribute_order_str = request.form.get('attribute_order', 'thumbnail,desc,dimension,item_no,job_no,barcode,qty')
        attribute_order = [attr for attr in attribute_order_str.split(',') if attr and attr != 'empty']
        
        missing = [label for key, label in (('who_pays', 'Who Pays'), ('service_code', 'Service Code'), ('reference', 'Consignment Reference'),
                                            ('project_name', 'Project Name'))
                   if not request.form.get(key, '').strip() and not (key == 'project_name' and into)]  # into: its own project
        csv_formats = [f for f in CSV_FORMATS if f in request.form.getlist('courier_csv')]
        if not csv_formats:
            missing.append('Courier CSV (Open360, OpenFreight or both)')
        log.info("Generate %s: tabs %s, project %r, reference %r, service %r", filename, selected_tabs,
                      request.form.get('project_name', ''), request.form.get('reference', ''), request.form.get('service_code', ''))
        if missing:
            log.warning("Generate stopped: %s not filled in", ", ".join(missing))
            return show(tabs=all_tabs, filename=filename, user_inputs=user_inputs,
                                   page_error=f"Fill in {', '.join(missing)} before generating.")
        sender = None  # the portal uses the account's sender (the Open360 CSV leaves it empty)

        # Edits made in Excel and not saved yet are saved first (what the preview showed is what's generated);
        # then that copy is closed, so nothing stops the file moving into the project folder
        excel = save_if_open_elsewhere(filepath)
        if excel == 'busy':
            log.warning("Generate stopped: %s is open in Excel in the middle of editing a cell", filename)
            return show(tabs=all_tabs, filename=filename, user_inputs=user_inputs,
                                   page_error=f"{filename} is open in Excel in the middle of editing a cell, so it can't be saved. "
                                              f"Press Enter (or Esc) in Excel, then Update Previews and Generate again.")
        if excel == 'saved':
            log.info("  saved the changes made in Excel to %s before generating", filename)
        close_if_open_elsewhere(filepath)

        project_dir = None
        sheets_note = ''  # horizontal labels without Signature Links: why its Packing Sheet wasn't made, if it wasn't
        project_had = None  # into a Packing Sheets project: the files it had, so a failure takes back only this run's
        started = time.perf_counter()
        tab_of = {}  # pack key -> its tab's number among the selected tabs, for the Item Reference ('01T2QWXK Store')
        pack_notes = {}  # horizontal: (tab number, pack number) -> the warnings about that pack, for its audit page
        tab_notes = {}   # vertical: tab number -> its warnings, for the tab's audit page
        blueprints = {}  # horizontal: tab -> its layout (read_horizontal's 'blueprint'), for its Packing Sheet
        try:
            # 1. Parse Data
            sheet_warnings = []
            progress.stage("Reading the Excel file", 2, 15)  # the loading overlay's bar (progress.py)
            for tab in selected_tabs:
                progress.tick(selected_tabs.index(tab), len(selected_tabs), f"Reading tab {tab}")
                header_row = int(user_inputs[tab]['header_row'])
                pack_groups, _, found_tab, tab_warnings = _read_tab(filepath, header_row, tab, _column_choices(request.form, tab, mode),
                                                                    mode, selected_tabs.index(tab) + 1)
                if horizontal_mode:
                    blueprints[tab] = (found_tab or {}).get('blueprint')
                    for g in pack_groups.values():
                        key = (g['tab_no'], g['pack_no'])
                        pack_notes.setdefault(key, [w for w in tab_warnings
                                                    if f"pack {g['pack_name']}".lower() in f"{w.get('col', '')} {w.get('text', '')}".lower()])
                if courier_mode:
                    _import_refs(pack_groups, selected_tabs.index(tab) + 1)
                tab_notes[selected_tabs.index(tab) + 1] = list(tab_warnings)
                sheet_warnings += [{**w, 'col': f"{tab} {w.get('col', '')}".strip() if len(selected_tabs) > 1 else w.get('col', '')}
                                   for w in tab_warnings]
                for key, val in pack_groups.items():
                    combined_pack_groups[f"{tab} - {key}"] = val
                    tab_of[f"{tab} - {key}"] = selected_tabs.index(tab) + 1  # T1 = the first selected tab, to the right

            serials = _label_serials(combined_pack_groups, tab_of, horizontal_mode)

            # 2. Courier consignments, checked before anything is written or moved
            progress.stage("Checking the consignments and addresses", 15, 20)
            fixed = {k: request.form.get(k, '').strip() for k in ('who_pays', 'charge_account', 'service_code')}
            reference = request.form.get('reference', '').strip() or detect_series(combined_pack_groups)[0]
            # Postcodes the official data fills in by itself, as in the preview (the page sends them back already)
            edits, _ = _postcode_fills(combined_pack_groups, _consignment_edits(request.form), log)
            consignments, cartons, courier_warnings = build_consignments(combined_pack_groups, edits,
                                                                         fixed['service_code'], SPEC_STORE.resolver(),
                                                                         _carton_weights(request.form), _verified_place,
                                                                         _pallet_specs(request.form), _pallet_edits(request.form))
            if courier_mode:
                _import_item_refs(cartons, combined_pack_groups)
            all_consignments, all_cartons = consignments, cartons
            consignments, cartons = sendable(consignments, cartons)  # still no address: left out of the CSV
            # Each bulk pack is one courier CSV entry of its own, after the packs' rows; the packs in it have none
            bulk_cons, bulk_cartons = bulk_entries(all_consignments)
            log.info("  %d packing labels; %d cartons in %d consignments go in the courier CSV, %d bulk pack(s), %d pack(s) "
                     "not in it (in a bulk pack, collected, or no complete address)",
                     len(all_cartons), len(cartons), len(consignments), len(bulk_cartons), len(all_cartons) - len(cartons))
            for x in bulk_cartons:
                log.info("    bulk pack %s: %s, %s kg, to #%s %s", x['bulk'], x['packing_spec'], x['weight_kg'],
                         x['consignment'], x['store'])
            for x in all_cartons:
                if x not in cartons:
                    log.info("    not in the CSV: %s (%s)%s", x['item_reference'], x.get('packing_spec', ''),
                             f" - in {x['pallet']['name']}" if x.get('pallet') else '')
            unknown = sorted({c['service_code_used'] for c in consignments + bulk_cons} - SERVICE_STORE.codes())
            if unknown:
                raise ValueError(f"Unknown service code {', '.join(repr(u) for u in unknown)}. Pick a service from the list.")

            # 3. Setup Project Folder structure
            raw_project_name = _project_name(request.form.get('project_name'), 'Courier_Import_Job' if courier_mode else
                                             'Horizontal_Labels_Job' if horizontal_mode else 'Packing_Labels_Job')
            safe_project_name = clean_file_name(raw_project_name)
            time_stamp = datetime.now().strftime("%y%m%d_%H%M")
            signature_used = _signature_for(filepath) if horizontal_mode else None
            if into:
                # From a Packing Sheets project: everything goes into that project, which already has the Final file and
                # its Signature Links. Nothing of the project is changed until the run has worked (see the end), and a
                # failure takes back only the files this run wrote: the project itself is never removed.
                final_folder_name = into
                project_dir = os.path.join(app.config['UPLOAD_FOLDER'], into)
                project_had = set(os.listdir(project_dir))
                safe_project_name = clean_file_name(re.sub(r'_\d{6}_\d{4}$', '', into).split('_Job-')[0])
                log.info("  into project %s", into)
            else:
                final_folder_name = f"{safe_project_name}_{time_stamp}"
                project_dir = os.path.join(app.config['UPLOAD_FOLDER'], final_folder_name)
                os.makedirs(project_dir, exist_ok=True)

                # 4. Move the Excel File into the Project
                new_filepath = os.path.join(project_dir, filename)
                if signature_used:  # the project keeps the Signature Links file it was made with (not named 'Signature links…',
                    # so the Label Shuffler doesn't take this project for one of its own)
                    shutil.copy(_signature_path(filepath), os.path.join(project_dir, f"Used Signature Links - {os.path.splitext(filename)[0]}.xlsx"))
                shutil.move(filepath, new_filepath)
                log.info("  project folder %s", final_folder_name)

            if courier_mode:
                csv_files = _import_csvs(project_dir, reference, safe_project_name, csv_formats, cartons, consignments,
                                         fixed, request.form, log, (bulk_cons, bulk_cartons))
                output_files = csv_files
            else:
                # 5. Generate the PDF with Custom Layout
                # 'Packing Labels Only 1 - J477161 - Lux Test 30 - 261005_1732.pdf' (stitched: 'Complete Labels 1 - ...')
                output_pdf_name = unused_name(project_dir, numbered_name(project_dir, "Packing Labels Only", reference, safe_project_name, time_stamp))
                output_pdf = os.path.join(project_dir, output_pdf_name)
                # Each label shows who and where its consignment goes (after address-book fills and ✏️ edits),
                # exactly as in the preview, not the raw Excel text. Every pack gets its label, sent or not.
                by_number = {c['number']: c for c in all_consignments}
                # Who collects from the warehouse: new names are saved with their colour, so the next project's labels
                # show the same colour for the same person (collectors.py)
                collected = [c for c in all_consignments if c['collection']['on']]
                try:
                    colours = ADDRESS_BOOK.remember_collectors([c['collection']['name'] for c in collected])
                except Exception as e:  # a label in Kyle's yellow is better than no labels: said in the log
                    log_book.exception("Couldn't save who collects: %s", e)
                    colours = {}
                label_addresses = {}
                for x in all_cartons:
                    c = by_number[x['consignment']]
                    d = c['destination']
                    col = c['collection']
                    colour = colours.get(name_key(col['name'])) or (KYLE_COLOUR if not col['name'] else {})
                    # On a pallet, each pack is for its own person (the consignment shows its first pack's)
                    who = x['pallet'] if x.get('pallet') else d
                    label_addresses[x['pack_key']] = {'address': one_line(d), 'receiver': who['receiver'], 'contact': who['contact'],
                                                      'sent': not c.get('no_address') and not col['on'] and not x.get('pallet'),
                                                      # 'PALLET 1' and 'PACK 3 OF 5' in the pallet's colour (mark_pallets)
                                                      'pallet': x.get('pallet'),
                                                      # 'KYLE TO COLLECT': collected, not sent (its courier region says so,
                                                      # filled with that person's colour)
                                                      'collect': collector_label(col['name']) if col['on'] else '',
                                                      'collect_colour': colour if col['on'] else None}
                shipment_reference = reference  # the Open360 Shipment Reference is the Consignment Reference
                ref_issues = []
                edits_now = _consignment_edits(request.form)
                refs = {c['number']: _reference_for(c['destination'], edits_now.get(c['id'], {}), postcode_from=c.get('postcode_from'),
                                                    collected=c['collection']['on'])
                        for c in all_consignments if not c.get('no_address')}
                for c in consignments:
                    r = refs[c['number']]
                    # A street not on record counts too (unless the address is saved in the book): the preview
                    # ranks it with the major problems
                    if r['level'] == 'mismatch' or (r['level'] == 'note' and not r.get('soft')):
                        ref_issues.append(f"#{c['number']} {c['destination']['receiver']} - {one_line(c['destination'])}: {r['message']}")
                # The consignment preview's problems not fixed before Generate go on the audit pages too: each pack's
                # (horizontal) or each tab's (vertical), with the rows and stores they're on
                for key, issue in _unfixed_preview_problems(all_consignments, refs):
                    if horizontal_mode:
                        g = combined_pack_groups[key]
                        pack_notes.setdefault((g['tab_no'], g['pack_no']), []).append(issue)
                    elif key in tab_of:
                        tab_notes.setdefault(tab_of[key], []).append(issue)
                report = _generation_report(reference, safe_project_name, shipment_reference, courier_warnings,
                                            all_cartons, cartons, consignments, by_number, fixed['service_code'], sender, csv_formats,
                                            ref_issues, _collect_lines(collect_summary(all_consignments, combined_pack_groups)),
                                            pallet_summary(all_consignments))
                progress.stage("Drawing the packing labels", 20, 90)
                with app_log.step(log, f"  packing labels PDF {output_pdf_name}"):
                    # Each tab's own item-box layout (its Customize Cell Layout), for every pack of that tab
                    tab_layouts = _tab_layouts(request.form, selected_tabs)
                    layouts = {k: tab_layouts[selected_tabs[n - 1]] for k, n in tab_of.items() if selected_tabs[n - 1] in tab_layouts}
                    if horizontal_mode:  # packing-sheet order: an audit page per pack, a divider per code
                        page_info = generate_horizontal_labels(combined_pack_groups, output_pdf, attribute_order, label_addresses,
                                                               report, serials, add_dividers=request.form.get('code_dividers') == '1',
                                                               group_by_code=request.form.get('label_grouping', 'code') != 'store',
                                                               notes=pack_notes, on_progress=progress.tick, layouts=layouts)
                    else:
                        page_info = generate_packing_labels(combined_pack_groups, output_pdf, attribute_order, label_addresses, report,
                                                            serials, {k: (n, selected_tabs[n - 1]) for k, n in tab_of.items()},
                                                            tab_notes=tab_notes, on_progress=progress.tick, layouts=layouts)
                log.info("    %d page(s), %d report page(s)", len(fitz.open(output_pdf)), page_info.get('report_pages', 0))

                # 6. The courier CSVs chosen (TIG Open360's bulk upload and / or OpenFreight's), and the label map used to
                # match courier labels back to packing label pages. Both files carry the same Item References
                # ('01T1QWXK Store': serial + the row's own code), so courier labels booked from either stitch by code.
                progress.stage("Writing the courier CSVs and the label map", 90, 99)
                base_name = f"{reference} - {safe_project_name}" if reference else safe_project_name
                map_name = unused_name(project_dir, f"{base_name}.labelmap.json")  # never over an earlier run's
                items = open360_items(cartons, consignments, tab_of, serials)
                if horizontal_mode:
                    # '03T1P2QWXK Chadstone': the serial printed on the packing label (store number, T + tab, P + pack)
                    # and a random code of this Generate, as vertical files have: serial + code is what Stitch Labels
                    # matches, so a courier label of another job (whose serials repeat) can't land on this one
                    codes = unique_codes(len(cartons))
                    open360_refs = [(f"{serials[x['pack_key']]}{code} {x['store']}", f"{serials[x['pack_key']]}{code}")
                                    for x, code in zip(cartons, codes)]
                else:
                    open360_refs = open360_item_references(items)
                # The bulk packs' rows after the packs': 'BULKPACK1QWXK Rebel Miranda', a code no pack has, which Stitch
                # Labels knows as a bulk pack's courier label and sets aside
                bulk_refs = bulk_item_references(bulk_cartons, [r[1] for r in open360_refs])
                items += open360_items(bulk_cartons, bulk_cons)
                open360_refs = open360_refs + bulk_refs
                csv_cartons, csv_consignments = cartons + bulk_cartons, consignments + bulk_cons
                ref_of = {x['item_reference']: r[0] for x, r in zip(csv_cartons, open360_refs)}
                csv_files = []
                export, export_problems = clean_export(_export_values(request.form))
                if 'open360' in csv_formats:
                    open360_name = unused_name(project_dir, f"{base_name} - Open360.csv")
                    with app_log.step(log, f"  Open360 CSV {open360_name}"):
                        write_open360_csv(os.path.join(project_dir, open360_name), items, shipment_reference, item_refs=open360_refs)
                    csv_files.append(open360_name)
                    log.info("    %d row(s), Shipment Reference %s", len(open360_refs), shipment_reference)
                if 'openfreight' in csv_formats:
                    openfreight_name = unused_name(project_dir, f"{base_name} - OpenFreight.csv")
                    with app_log.step(log, f"  OpenFreight CSV {openfreight_name}"):
                        write_courier_csv(os.path.join(project_dir, openfreight_name), csv_cartons, csv_consignments, reference,
                                          fixed, item_refs=ref_of, export=export)
                        abroad = sum(1 for c in consignments if (c['destination'].get('country') or 'AU').upper() != 'AU')
                        if abroad:
                            log.info("    export details on %d consignment(s) outside Australia: %s", abroad, export)
                    csv_files.append(openfreight_name)
                for x, r in zip(csv_cartons, open360_refs):
                    log.debug("    %s -> %s", x['item_reference'], r)
                # What both CSVs are made from, so the other one can be made later from the dashboard
                write_csv_recipe(os.path.join(project_dir, unused_name(project_dir, base_name + RECIPE_SUFFIX)), base_name,
                                 reference, shipment_reference, fixed, export, csv_cartons, csv_consignments, items,
                                 open360_refs, ref_of,
                                 {k: n for k, n in zip([f for f in CSV_FORMATS if f in csv_formats], csv_files)})
                left_out = [x for x in all_cartons if x not in cartons]
                write_label_map(os.path.join(project_dir, map_name), cartons, csv_consignments, reference,
                                output_pdf_name, csv_files[0], page_info, left_out, sender,
                                {'file': csv_files[0] if 'open360' in csv_formats else None, 'shipment_reference': shipment_reference,
                                 'item_references': {x['item_reference']: r for x, r in zip(csv_cartons, open360_refs)},
                                 'csv_files': csv_files},
                                {'name': safe_project_name, 'generated': time_stamp, 'report': report,
                                 'report_pages': page_info.get('report_pages', 0)}, bulk_cartons)
                log.info("  label map %s", map_name)
                output_files = [output_pdf_name] + csv_files
                if horizontal_mode and not signature_used and not into:
                    # Labels made without a Signature Links file: Packing Sheets makes this file's Packing Sheet and
                    # Signature Links too, into this project, whatever the label order chosen (a Packing Sheets
                    # project, or a Signature Links file sent with the file, has them already)
                    made, sheets_note = _sheets_for_labels(project_dir, new_filepath, filename, selected_tabs, blueprints, log)
                    output_files += made
            used_copy = None
            if into:
                # It worked: a new label map starts a new stitching session, and the copy of the Final file the labels
                # were made from stays with them when it was changed (edited with Open Excel on this page), so the
                # project shows what the labels came from; an unchanged copy goes
                _keep_earlier_session(project_dir, map_name)
                used_copy = _keep_used_copy(filepath, project_dir, filename, time_stamp, log)
                if used_copy:
                    output_files.append(used_copy)
            _record(project_dir, 'courier_import' if courier_mode else 'labels',
                                  output_files + ([map_name] if not courier_mode else []) + ([] if into else [filename]),
                                  **({} if courier_mode else {'layout': 'horizontal' if horizontal_mode else 'vertical',
                                                              'from_final_file': bool(into)}))
            record_service_usage(SERVICE_USAGE_FILE, consignments + bulk_cons, SERVICE_STORE.codes())
            try:
                ADDRESS_BOOK.record_used([(c['destination'], [x['source_id'] for x in c['cartons']]) for c in consignments + bulk_cons])
                log_book.info("Address book: %d consignment address(es) saved / marked used", len(consignments) + len(bulk_cons))
                # Kept as is in the preview despite the official data: the book remembers, so it isn't flagged again
                edits = _consignment_edits(request.form)
                kept = [c for c in consignments if isinstance(edits.get(c['id'], {}).get('ref_keep'), dict)
                        and _same_place(edits[c['id']]['ref_keep'], c['destination'])]
                for c in kept:
                    ADDRESS_BOOK.keep_address_as_is(c['destination'])
                if kept:
                    log_book.info("Address book: %d address(es) kept as is despite the official data", len(kept))
                recheck_book_async('generate')
            except Exception as e:
                log_book.exception("Could not update the address book after Generate: %s", e)

            if horizontal_mode and os.path.exists(_signature_path(filepath)):
                os.remove(_signature_path(filepath))
            log.info("Generate done in %.2fs: %s", time.perf_counter() - started, final_folder_name)
            # Collected or on a pallet: left out of the CSV by design
            left_out = [x for x in all_cartons if x not in cartons and not x.get('collect') and not x.get('pallet')]
            summary = {'items': len(cartons) + len(bulk_cartons), 'consignments': len(consignments) + len(bulk_cons), 'left_out': [
                f"{x['item_reference']} ({x['packing_spec']}) - {x['store']}" for x in left_out]} if courier_mode else None
            # Job numbers in more than one pack (horizontal files): warned about on the Blueprint Previews, and again here
            shared = _shared_jobs([{'sheet_name': t, 'blueprint': blueprints.get(t)} for t in selected_tabs], log) \
                if horizontal_mode else []
            return show(generation_complete=True, project_folder=final_folder_name, generated_files=output_files,
                        summary=summary, sheets_note=sheets_note, shared_job_warnings=shared)

        except Exception as e:
            log.exception("Generate FAILED after %.2fs (project folder undone)", time.perf_counter() - started)
            for i in getattr(e, 'issues', None) or []:  # a check that stopped it: each problem, where it is
                log.warning("    %s", issue_text(i))
            failed_at = app_log.last_error()
            # Undo a half-made project so the upload is back where it was and Generate can be retried
            if project_had is not None and os.path.isdir(project_dir):
                # An existing Packing Sheets project: only what this run wrote goes; the project and the copy being
                # worked on stay, so Generate can be retried
                for name in set(os.listdir(project_dir)) - project_had:
                    try:
                        os.remove(os.path.join(project_dir, name))
                    except OSError:
                        log.warning("  could not take back %s from %s", name, into)
            elif project_dir and os.path.isdir(project_dir):
                moved = os.path.join(project_dir, filename)
                if os.path.exists(moved) and not os.path.exists(filepath):
                    shutil.move(moved, filepath)
                shutil.rmtree(project_dir, ignore_errors=True)
            page = show(tabs=all_tabs, filename=filename, user_inputs=user_inputs, page_error=str(e))
            if isinstance(e, (PackCheckError, ValueError)):
                return page  # a check of the file or the choices (a service code, a column): fixed on this page
            # Anything else lands on the Logs page at the failure; its Back link is this page as it was, to try again
            return redirect(_logs_for_error(back=getattr(page, 'location', None), error=failed_at), code=303)

    return show()

PORT = 5001


def _port_taken(port):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
        try:
            probe.bind(('127.0.0.1', port))
            return False
        except OSError:
            return True


def free_port(port):
    """Stops every process serving the port (e.g. an earlier copy of this app left running), then waits until the
    port is free so this copy can start. Found by netstat, else Get-NetTCPConnection, else this folder's app.py
    processes (engine/core/app_process.py: netstat now and then leaves the listening socket out); the last two only
    when the port really is taken. Never this process or the one that started it (the venv's python.exe launcher)."""
    from engine.core.app_process import netstat_pids, serving_pids
    mine = {os.getpid(), os.getppid()}
    pids = netstat_pids(port) - mine
    if not pids and _port_taken(port):
        pids = set(serving_pids(port, BASE_DIR, exclude=mine))

    for pid in sorted(pids):
        info = subprocess.run(['tasklist', '/FI', f'PID eq {pid}', '/FO', 'CSV', '/NH'],
                              capture_output=True, text=True).stdout.strip()
        name = info.split('","')[0].strip('"') if info.startswith('"') else 'unknown program'
        result = subprocess.run(['taskkill', '/PID', str(pid), '/T', '/F'], capture_output=True, text=True)
        if result.returncode == 0:
            print(f"Stopped {name} (PID {pid}), which was using port {port}.")
        else:
            print(f"[WARNING] Could not stop {name} (PID {pid}) on port {port}: {result.stderr.strip() or result.stdout.strip()}")

    if pids:
        for _ in range(50):  # Windows can take a moment to release the port
            if not _port_taken(port):
                return
            time.sleep(0.2)
        print(f"[WARNING] Port {port} is still in use.")


if __name__ == '__main__':
    # Old projects are cleared when the app starts (python app.py, the .bat, the .exe), never when another script
    # imports app.py: tests and tools that import it must not delete the user's projects
    clean_old_projects()
    # In debug mode Flask runs this file twice: a watcher that restarts the server on code changes, and the
    # server itself (WERKZEUG_RUN_MAIN=true). Only the first may clear the port, or the server would stop its own watcher.
    if os.environ.get('WERKZEUG_RUN_MAIN') != 'true':
        free_port(PORT)
    # The Flask debugger runs any code typed into its error page: only on request (set WAREHOUSE_DEBUG=1), never in
    # the .exe, and never reachable from another computer (no host= here: 127.0.0.1 only)
    debug = os.environ.get('WAREHOUSE_DEBUG') == '1' and not getattr(sys, 'frozen', False)
    app.run(debug=debug, port=PORT)

    
