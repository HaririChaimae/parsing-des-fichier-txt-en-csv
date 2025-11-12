from flask import Flask, render_template, request, redirect, url_for, send_from_directory, flash, send_file
import os
import re
import xml.etree.ElementTree as ET
from io import BytesIO
import pandas as pd
from datetime import datetime 
import openpyxl 
from werkzeug.exceptions import RequestEntityTooLarge 
import json

app = Flask(__name__)
app.secret_key = "secret123"

# ✅ Définir une limite de taille raisonnable (200 MB ici)
app.config['MAX_CONTENT_LENGTH'] = 200 * 1024 * 1024  # 200 MB
print(f"[INFO] MAX_CONTENT_LENGTH = {app.config['MAX_CONTENT_LENGTH'] / (1024 * 1024)} MB")

# ✅ Répertoires pour les fichiers XML et les fichiers uploadés
CONFIG_DIR = os.path.join(os.path.dirname(__file__), "configs")
UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), "uploads")
os.makedirs(CONFIG_DIR, exist_ok=True)
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# ✅ Gérer proprement les erreurs 413
@app.errorhandler(RequestEntityTooLarge)
def handle_413(e):
    flash("Fichier trop volumineux. Veuillez réduire la taille du fichier ou diviser les colonnes.", "danger")
    return redirect(request.referrer or url_for("index"))

# ---------------- Utils ----------------
SAFE_NAME_RE = re.compile(r"[^A-Za-z0-9_\-\.]")

def safe_filename(name: str) -> str:
    name = name.strip()
    name = SAFE_NAME_RE.sub("_", name)
    if not name.endswith(".xml"):
        name += ".xml"
    return name

def xml_get_text(node, tag, default=""):
    el = node.find(tag)
    return el.text if el is not None and el.text is not None else default

def xml_set_text(node, tag, value):
    el = node.find(tag)
    if el is None:
        el = ET.SubElement(node, tag)
    el.text = str(value)

def ensure_sections(root):
    sec = root.find("sections")
    if sec is None:
        sec = ET.SubElement(root, "sections")
    return sec

def load_config(path):
    tree = ET.parse(path)
    root = tree.getroot()
    return tree, root

# ---------------- Conversion valeurs ----------------
def convert_value(val):
    """Convertit correctement les dates (YYYYMMDD), floats et strings"""
    if val is None:
        return val
    # Essayer date YYYYMMDD
    if isinstance(val, str) and val.isdigit() and len(val) == 8:
        try:
            return datetime.strptime(val, "%Y%m%d")
        except:
            return val
    # Essayer float
    try:
        f = float(val)
        if "." in str(val) or "e" in str(val).lower():
            return f
        elif f.is_integer():
            return int(f)
        else:
            return f
    except:
        return val

# ---------------- Helpers (généraux) ----------------
def xml_get_text(root, tag, default=None):
    node = root.find(tag)
    if node is not None and node.text:
        return node.text.strip()
    return default


def xml_set_text(root, tag, text):
    node = root.find(tag)
    if node is None:
        node = ET.SubElement(root, tag)
    node.text = str(text)

def load_config(path):
    tree = ET.parse(path)
    root = tree.getroot()
    return tree, root

def ensure_sections(root):
    sections = root.find("sections")
    if sections is None:
        sections = ET.SubElement(root, "sections")
    return sections

# ---------------- Helpers: Body Levels / Groups ----------------
def level_xml_to_dict(xlevel):
    """<level name=... repeat='0|1'>
         [<column .../> | <group ...> | <level .../>]*
       </level>
    """
    d = {
        "name": xlevel.get("name", ""),
        "repeat": xlevel.get("repeat", "0") == "1",
        "columns": [],
        "groups": [],
        "levels": []
    }
    # columns
    for xc in xlevel.findall("./column"):
        d["columns"].append({
            "name": xc.get("name",""),
            "type": xc.get("type","char"),
            "length": xc.get("length",""),
            "start": xc.get("start",""),
            "end": xc.get("end","")
        })
    # groups
    for xg in xlevel.findall("./group"):
        g = {"name": xg.get("name",""), "columns": []}
        for xc in xg.findall("./column"):
            g["columns"].append({
                "name": xc.get("name",""),
                "type": xc.get("type","char"),
                "length": xc.get("length",""),
                "start": xc.get("start",""),
                "end": xc.get("end","")
            })
        d["groups"].append(g)
    # sous-niveaux
    for xl in xlevel.findall("./level"):
        d["levels"].append(level_xml_to_dict(xl))
    return d

def body_xml_to_dict(xbody):
    """Transforme <body> en structure dict récursive."""
    res = {"levels": []}
    for xl in xbody.findall("./level"):
        res["levels"].append(level_xml_to_dict(xl))
    # rétrocompatibilité: si ancien schéma <column> directement dans <body>
    flat_cols = xbody.findall("./column")
    if flat_cols:
        res["levels"].append({
            "name": "Body",
            "repeat": False,
            "columns": [{
                "name": c.get("name",""),
                "type": c.get("type","char"),
                "length": c.get("length",""),
                "start": c.get("start",""),
                "end": c.get("end","")
            } for c in flat_cols],
            "groups": [],
            "levels": []
        })
    return res

def dict_to_level_xml(parent, dlevel):
    """Ecrit un dict niveau dans XML sous 'parent'."""
    xl = ET.SubElement(parent, "level")
    xl.set("name", dlevel.get("name",""))
    xl.set("repeat", "1" if dlevel.get("repeat") else "0")

    # columns
    for c in dlevel.get("columns", []):
        xc = ET.SubElement(xl, "column")
        xc.set("name", str(c.get("name","")))
        xc.set("type", str(c.get("type","char")))
        xc.set("length", str(c.get("length","")))
        xc.set("start", str(c.get("start","")))
        xc.set("end", str(c.get("end","")))

    # groups
    for g in dlevel.get("groups", []):
        xg = ET.SubElement(xl, "group")
        xg.set("name", str(g.get("name","")))
        for c in g.get("columns", []):
            xc = ET.SubElement(xg, "column")
            xc.set("name", str(c.get("name","")))
            xc.set("type", str(c.get("type","char")))
            xc.set("length", str(c.get("length","")))
            xc.set("start", str(c.get("start","")))
            xc.set("end", str(c.get("end","")))

    # sous-niveaux
    for sub in dlevel.get("levels", []):
        dict_to_level_xml(xl, sub)

def write_body_from_json(sections, body_json_str):
    """Efface <body> courant et réécrit selon body_json."""
    try:
        payload = json.loads(body_json_str or "{}")
    except Exception:
        payload = {}
    # purge ancien body
    for old in sections.findall("./body"):
        sections.remove(old)
    xbody = ET.SubElement(sections, "body")

    levels = (payload or {}).get("levels", [])
    for dlevel in levels:
        dict_to_level_xml(xbody, dlevel)

# ----------- utilitaires import Excel pour body niveaux ----------- #
def _auto_place_next_span(book, level_key, L_int):
    """
    Gestion auto des start/end pour Body/Niveaux :
    - book['cursors'][level_key] contient le dernier 'end' utilisé pour ce niveau.
    """
    last_end = book["cursors"].get(level_key, 0)
    start = last_end + 1
    end = start + L_int - 1
    book["cursors"][level_key] = end
    return start, end

def _get_or_make_level(body_node, level_name):
    """Retourne le <level name=...> sous <body>, le crée si absent."""
    for xl in body_node.findall("./level"):
        if xl.get("name","") == level_name:
            return xl
    xl = ET.SubElement(body_node, "level")
    xl.set("name", level_name)
    xl.set("repeat", "0")
    return xl

def _get_or_make_group(level_node, group_name):
    """Retourne le <group name=...> sous <level>, le crée si absent."""
    for xg in level_node.findall("./group"):
        if xg.get("name","") == group_name:
            return xg
    xg = ET.SubElement(level_node, "group")
    xg.set("name", group_name)
    return xg

# ---------------- Routes ----------------
@app.route("/")
def index():
    files_data = []
    for f in sorted([f for f in os.listdir(CONFIG_DIR) if f.endswith(".xml")]):
        path = os.path.join(CONFIG_DIR, f)
        try:
            tree = ET.parse(path)
            root = tree.getroot()
            parser_type = xml_get_text(root, "type") or "body"
            max_char = xml_get_text(root, "max_char") or "—"
            status = xml_get_text(root, "status") or "pending"
        except Exception:
            parser_type = "invalide"
            max_char = "—"
            status = "pending"

        # ✅ Traduction en français
        if status == "active":
            status_fr = "Actif"
        else:
            status_fr = "En attente"

        files_data.append({
            "name": f,
            "type": parser_type,
            "max_char": max_char,
            "status": status_fr  # en français
        })

    return render_template("index.html", files=files_data)


@app.route("/download/<filename>")
def download(filename):
    return send_from_directory(CONFIG_DIR, filename, as_attachment=True)

@app.route("/delete/<filename>")
def delete(filename):
    path = os.path.join(CONFIG_DIR, filename)
    if os.path.exists(path):
        os.remove(path)
        flash("Configuration supprimée.", "success")
    else:
        flash("Fichier introuvable.", "danger")
    return redirect(url_for("index"))

@app.route("/add", methods=["GET", "POST"])
def add():
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        label = request.form.get("label", "").strip()
        ctype = request.form.get("type", "body").strip()
        max_char = request.form.get("max_char", "0").strip()

        if not name:
            flash("Le nom est obligatoire.", "danger")
            return redirect(url_for("add"))

        filename = safe_filename(name)
        path = os.path.join(CONFIG_DIR, filename)
        if os.path.exists(path):
            flash("Un fichier avec ce nom existe déjà.", "danger")
            return redirect(url_for("add"))

        root = ET.Element("config")
        xml_set_text(root, "name", name)
        xml_set_text(root, "label", label)
        xml_set_text(root, "type", ctype)
        xml_set_text(root, "max_char", max_char)
        xml_set_text(root, "status", "pending")  # Nouveau : statut par défaut
        ET.SubElement(root, "sections")
        ET.ElementTree(root).write(path, encoding="utf-8", xml_declaration=True)

        flash("Configuration créée. Vous pouvez maintenant définir les colonnes.", "success")
        return redirect(url_for("configure_sections", filename=filename))

    return render_template("add.html")

@app.route("/configure_sections/<filename>", methods=["GET", "POST"])
def configure_sections(filename):
    if not filename.endswith(".xml"):
        filename += ".xml"
    path = os.path.join(CONFIG_DIR, filename)
    if not os.path.exists(path):
        flash("Fichier introuvable.", "danger")
        return redirect(url_for("index"))

    tree, root = load_config(path)
    current_name = xml_get_text(root, "name")
    label = xml_get_text(root, "label")
    saved_type = xml_get_text(root, "type")
    max_char = int((xml_get_text(root, "max_char") or "0") or "0")
    sections = ensure_sections(root)

    # readonly mode
    readonly = request.args.get('readonly', 'false').lower() == 'true'

    if request.method == "POST" and not readonly:
        new_name = (request.form.get("name") or current_name or "").strip()
        new_label = (request.form.get("label") or label or "").strip()
        new_type = (request.form.get("type") or saved_type or "").strip()
        new_max_char = int(request.form.get("max_char") or max_char or 0)
        action = request.form.get("action", "save")
        save_as_name = (request.form.get("save_as_name") or "").strip()
        body_json = (request.form.get("body_json") or "").strip()

        # ----------- IMPORT EXCEL ----------- #
        excel_file = request.files.get("excel_file")
        if excel_file and excel_file.filename:
            try:
                wb = openpyxl.load_workbook(excel_file)
                ws = wb.active

                headers = [str(c).strip().lower() for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
                col = {name: (headers.index(name) if name in headers else None) for name in
                       ["section", "level", "group", "name", "type", "start", "end", "length"]}

                if col["name"] is None or col["length"] is None:
                    flash("Excel doit contenir au minimum les colonnes : name, length", "danger")
                    return redirect(url_for("configure_sections", filename=filename))

                # 🔥 vider toutes les sections avant import
                for old in list(sections):
                    sections.remove(old)

                xheader = ET.SubElement(sections, "header")
                xbody = ET.SubElement(sections, "body")
                xfooter = ET.SubElement(sections, "footer")

                book = {"cursors": {}}
                for row in ws.iter_rows(min_row=2, values_only=True):
                    name = row[col["name"]] if col["name"] is not None else None
                    typ = row[col["type"]] if col["type"] is not None else "char"
                    sec = row[col["section"]] if col["section"] is not None else "body"
                    level = row[col["level"]] if col["level"] is not None else None
                    group = row[col["group"]] if col["group"] is not None else None
                    start = row[col["start"]] if col["start"] is not None else None
                    end = row[col["end"]] if col["end"] is not None else None
                    length = row[col["length"]] if col["length"] is not None else None

                    if not name or not length:
                        continue
                    try:
                        L_int = int(length)
                    except Exception:
                        continue

                    if start is None or end is None:
                        if str(sec).lower() == "body":
                            levkey = str(level or "Level1")
                            start, end = _auto_place_next_span(book, levkey, L_int)
                        else:
                            target = xheader if str(sec).lower() == "header" else xfooter
                            last_cols = target.findall("./column")
                            last_end = int(last_cols[-1].get("end")) if last_cols else 0
                            start = last_end + 1
                            end = start + L_int - 1
                    else:
                        try:
                            start = int(start)
                            end = int(end)
                        except Exception:
                            continue

                    if new_max_char > 0 and end > new_max_char:
                        end = new_max_char
                        L_int = max(1, end - int(start) + 1)

                    if str(sec).lower() == "header":
                        xc = ET.SubElement(xheader, "column")
                    elif str(sec).lower() == "footer":
                        xc = ET.SubElement(xfooter, "column")
                    else:
                        xc = ET.SubElement(xbody, "column")

                    xc.set("name", str(name))
                    xc.set("type", str(typ or "char"))
                    xc.set("length", str(L_int))
                    xc.set("start", str(start))
                    xc.set("end", str(end))

                xml_set_text(root, "name", new_name)
                xml_set_text(root, "label", new_label)
                xml_set_text(root, "type", new_type)
                xml_set_text(root, "max_char", new_max_char)
                tree.write(path, encoding="utf-8", xml_declaration=True)

                flash("Configuration importée depuis Excel.", "success")
                return redirect(url_for("configure_sections", filename=filename))

            except Exception as e:
                flash(f"Erreur import Excel : {e}", "danger")
                return redirect(url_for("configure_sections", filename=filename))

        # ----------- MODE MANUEL ----------- #
        # 🔥 vider toutes les sections avant réécriture
        for old in list(sections):
            sections.remove(old)

        if body_json:
            # Mode éditeur hiérarchique
            write_body_from_json(sections, body_json)
        else:
            # --- Mode legacy : Body ---
            body_names = request.form.getlist("body_name[]")
            body_starts = request.form.getlist("body_start[]")
            body_lengths = request.form.getlist("body_length[]")
            body_types = request.form.getlist("body_type[]") or ["char"] * len(body_names)

            if any(body_names):
                xbody = ET.SubElement(sections, "body")
                for n, s, L, t in zip(body_names, body_starts, body_lengths, body_types):
                    n = (n or "").strip()
                    if not n or not s or not L:
                        continue
                    try:
                        s_int = int(s)
                        L_int = int(L)
                        end_int = s_int + L_int - 1
                        if new_max_char > 0 and end_int > new_max_char:
                            end_int = new_max_char
                            L_int = max(1, end_int - s_int + 1)
                    except Exception:
                        continue

                    col = ET.SubElement(xbody, "column")
                    col.set("name", n)
                    col.set("type", str(t or "char"))
                    col.set("start", str(s_int))
                    col.set("length", str(L_int))
                    col.set("end", str(end_int))

            # --- Header & Footer ---
            for sec in ["header", "footer"]:
                names = request.form.getlist(f"{sec}_name[]")
                starts = request.form.getlist(f"{sec}_start[]")
                lengths = request.form.getlist(f"{sec}_length[]")
                types = request.form.getlist(f"{sec}_type[]") or ["char"] * len(names)

                if not any([names, starts, lengths]):
                    continue

                sec_node = ET.SubElement(sections, sec)
                for n, s, L, t in zip(names, starts, lengths, types):
                    n = (n or "").strip()
                    if not n:
                        continue
                    try:
                        s_int = int(s)
                        L_int = int(L)
                        if s_int < 1 or L_int < 1:
                            continue
                        end_int = s_int + L_int - 1
                        if new_max_char > 0 and end_int > new_max_char:
                            end_int = new_max_char
                            L_int = max(1, end_int - s_int + 1)
                    except Exception:
                        continue
                    col = ET.SubElement(sec_node, "column")
                    col.set("name", n)
                    col.set("type", str(t or "char"))
                    col.set("start", str(s_int))
                    col.set("length", str(L_int))
                    col.set("end", str(end_int))

        # ------------ VALIDATION DES LENGTHS ------------ #
        total_length = 0
        for sec in ["header", "body", "footer"]:
            sec_node = sections.find(f"./{sec}")
            if sec_node is not None:
                for col in sec_node.findall("column"):
                    try:
                        total_length += int(col.get("length") or 0)
                    except:
                        pass

        print(f"[DEBUG] total_length={total_length}, max_char={new_max_char}")

        if total_length < new_max_char:
            diff = new_max_char - total_length
            flash(f"⚠️ Somme incorrecte : il manque {diff} caractères.", "danger")
            xml_set_text(root, "status", "pending")
        elif total_length > new_max_char:
            diff = total_length - new_max_char
            flash(f"⚠️ Somme incorrecte : vous avez dépassé de {diff} caractères.", "danger")
            xml_set_text(root, "status", "pending")
        else:
            # ✅ somme exacte
            xml_set_text(root, "status", "active")

        # Sauvegarde finale
        xml_set_text(root, "name", new_name)
        xml_set_text(root, "label", new_label)
        xml_set_text(root, "type", new_type)
        xml_set_text(root, "max_char", new_max_char)

        if action == "save_as":
            if not save_as_name:
                flash("Veuillez fournir un nouveau nom pour 'Enregistrer sous'.", "danger")
                return redirect(url_for("configure_sections", filename=filename))

            new_filename = safe_filename(save_as_name)
            new_path = os.path.join(CONFIG_DIR, new_filename)

            if os.path.exists(new_path):
                flash(f"Un fichier avec ce nom existe déjà.", "danger")
                return redirect(url_for("configure_sections", filename=filename))

            xml_set_text(root, "name", new_filename.replace(".xml", ""))
            tree.write(new_path, encoding="utf-8", xml_declaration=True)

            flash(f"Enregistré sous « {new_filename} ».", "success")
            return redirect(url_for("configure_sections", filename=new_filename))

        print("[DEBUG] STATUS avant sauvegarde finale =", xml_get_text(root, "status"))
        tree.write(path, encoding="utf-8", xml_declaration=True)
        flash("Configuration sauvegardée.", "success")
        return redirect(url_for("configure_sections", filename=filename))

    # ----------- AFFICHAGE (GET) ----------- #
    effective_type = saved_type
    section_order = ["body"] if effective_type == "body" else ["header", "body", "footer"]
    data = {sec: [] for sec in section_order}
    body_levels_json = None

    for sec in section_order:
        node = sections.find(f"./{sec}")
        if node is not None:
            for col in node.findall("column"):
                data[sec].append({
                    "name": col.get("name", ""),
                    "start": col.get("start", ""),
                    "length": col.get("length", ""),
                    "end": col.get("end", ""),
                    "type": col.get("type", "")
                })

            if sec == "body":
                levels = node.findall("level")
                if levels:
                    bd = body_xml_to_dict(node)
                    try:
                        body_levels_json = json.dumps(bd, ensure_ascii=False)
                    except Exception:
                        body_levels_json = None

    return render_template(
        "configure_sections.html",
        filename=filename,
        config_name=current_name,
        label=label,
        ctype=effective_type,
        max_char=max_char,
        section_order=section_order,
        data=data,
        readonly=readonly,
        body_json=body_levels_json
    )


# ----------- NOUVELLE ROUTE PAGINATION (legacy tables) ----------- #
@app.route("/get_section_rows/<filename>/<section>")
def get_section_rows(filename, section):
    page = int(request.args.get("page", 1))
    per_page = 100

    path = os.path.join(CONFIG_DIR, filename)
    if not os.path.exists(path):
        return "Fichier introuvable", 404

    tree, root = load_config(path)
    sections = ensure_sections(root)

    node = sections.find(f"./{section}")
    rows = []
    if node is not None:
        for col in node.findall("column"):
            rows.append({
                "name": col.get("name", ""),
                "start": col.get("start", ""),
                "length": col.get("length", ""),
                "end": col.get("end", ""),
                "type": col.get("type", "")
            })

    start = (page - 1) * per_page
    end = start + per_page
    sliced = rows[start:end]
    has_more = end < len(rows)

    return render_template(
        "section_rows.html",
        filename=filename,
        section=section,
        rows=sliced,
        has_more=has_more,
        page=page
    )

# ---------------- Partie Utilisateur ----------------
@app.route("/user", methods=["GET", "POST"])
def user():
    print("[DEBUG] /user appelé, méthode =", request.method)

    # Charger uniquement les parseurs "active"
    parseurs = []
    for f in sorted([f for f in os.listdir(CONFIG_DIR) if f.endswith(".xml")]):
        xml_path = os.path.join(CONFIG_DIR, f)
        try:
            tree = ET.parse(xml_path)
            root = tree.getroot()
            status = xml_get_text(root, "status") or "pending"
            if status.lower() == "active":
                parseurs.append(f)
        except Exception as e:
            print(f"[ERREUR] Impossible de lire le parseur {f} :", e)

    if request.method == "POST":
        print("[DEBUG] POST détecté")
        fichier_txt = request.files.get("fichier_txt")
        parseur_xml = request.form.get("parseur")

        if not fichier_txt or not parseur_xml:
            flash("Veuillez uploader un fichier TXT et choisir un parseur XML.", "danger")
            return redirect(url_for("user"))

        txt_path = os.path.join(UPLOAD_FOLDER, fichier_txt.filename)
        fichier_txt.save(txt_path)
        xml_path = os.path.join(CONFIG_DIR, parseur_xml)

        try:
            print(f"[DEBUG] Fichier TXT : {txt_path}")
            print(f"[DEBUG] Fichier XML : {xml_path}")

            dfs = parser_txt_avec_xml(txt_path, xml_path)
            print("[DEBUG] Feuilles après parsing :", list(dfs.keys()))

            if not dfs:
                flash("Aucune donnée parsée. Génération d'un fichier vide pour diagnostic.", "warning")
                dfs = {"VIDE": pd.DataFrame([{"INFO": "Aucune donnée parsée"}])}

            # --- Export CSV ---
            import io, zipfile
            csv_outputs = []
            for sheet_name, df in dfs.items():
                print(f"[DEBUG] Export de la feuille '{sheet_name}' ({len(df)} lignes)")
                df = df.map(convert_value) if hasattr(df, "map") else df.applymap(convert_value)

                buf = io.StringIO()
                df.to_csv(buf, index=False, sep=";")
                buf.seek(0)
                csv_outputs.append((sheet_name, buf))

            # Si une seule feuille → renvoyer direct en CSV
            if len(csv_outputs) == 1:
                sheet_name, buf = csv_outputs[0]
                print("[DEBUG] Envoi du CSV au client...")
                return send_file(
                    io.BytesIO(buf.getvalue().encode("utf-8")),
                    as_attachment=True,
                    download_name=f"{sheet_name}.csv",
                    mimetype="text/csv"
                )

            # Si plusieurs feuilles → renvoyer un ZIP contenant tous les CSV
            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for sheet_name, buf in csv_outputs:
                    zf.writestr(f"{sheet_name}.csv", buf.getvalue())

            zip_buf.seek(0)
            print("[DEBUG] Envoi du ZIP contenant tous les CSV au client...")
            return send_file(
                zip_buf,
                as_attachment=True,
                download_name="resultat_csv.zip",
                mimetype="application/zip"
            )

        except Exception as e:
            import traceback
            print("[ERREUR PARSING] Traceback complet :")
            traceback.print_exc()
            flash(f"Erreur lors du parsing : {str(e)}", "danger")
            return redirect(url_for("user"))

    return render_template("user.html", parseurs=parseurs)



# ---------------- Fonction de Parsing ----------------
def parser_txt_avec_xml(txt_path, xml_path):
    tree = ET.parse(xml_path)
    root = tree.getroot()
    type_ = xml_get_text(root, "type", "body")

    sections = root.find("sections")
    if sections is None:
        raise Exception("Aucune section définie dans le fichier XML.")

    with open(txt_path, "r", encoding="utf-8") as f:
        raw_lines = [line.rstrip("\n") for line in f]

    dfs = {}

    if type_ == "body":
        body_node = sections.find("body")
        if body_node is None:
            raise Exception("Aucun <body> trouvé dans le XML.")

        levels = body_node.findall("level")
        print("[DEBUG] Niveaux trouvés :", [l.get("name") for l in levels])

        if levels:
            # ⚡ Préparer les colonnes de chaque niveau UNE SEULE FOIS
            level_specs = {
                level.get("name", "Niveau"): [
                    (col.get("name"), int(col.get("start")) - 1, int(col.get("length")))
                    for col in level.findall("column")
                    if col.get("start") and col.get("length")
                ]
                for level in levels
            }

            # Initialiser les DataFrames
            for name in level_specs.keys():
                dfs[name] = []

            for i, line in enumerate(raw_lines, start=1):
                # print(f"[DEBUG] Ligne {i} (longueur={len(line)}): [{line}]")  # ⚠️ à commenter en prod

                for level_name, colspecs in level_specs.items():
                    row, has_data = {}, False
                    for col_name, start, length in colspecs:
                        if start >= len(line):
                            val = ""
                        else:
                            val = line[start:start + length].strip()
                        row[col_name] = val
                        if val:
                            has_data = True
                    if has_data:
                        dfs[level_name].append(row)

            # Convertir en DataFrame
            for k, v in dfs.items():
                dfs[k] = pd.DataFrame(v)

        else:
            # ⚡ Préparer les colonnes UNE SEULE FOIS
            colspecs = [
                (col.get("name"), int(col.get("start")) - 1, int(col.get("length")))
                for col in body_node.findall("column")
                if col.get("start") and col.get("length")
            ]

            rows = []
            for i, line in enumerate(raw_lines, start=1):
                row = {}
                for col_name, start, length in colspecs:
                    if start >= len(line):
                        val = ""
                    else:
                        val = line[start:start + length].strip()
                    row[col_name] = val
                rows.append(row)
            dfs["Body"] = pd.DataFrame(rows)

    else:  # HEADER-BODY-FOOTER
        data = {"Header": [], "Body": [], "Footer": []}
        section_map = {"header": "Header", "body": "Body", "footer": "Footer"}

        # ⚡ Préparer les colonnes UNE FOIS par section
        section_specs = {
            sec: [
                (col.get("name"), int(col.get("start")) - 1, int(col.get("length")))
                for col in sections.find(sec).findall("column")
                if col.get("start") and col.get("length")
            ]
            for sec in ["header", "body", "footer"]
            if sections.find(sec) is not None
        }

        for idx, line in enumerate(raw_lines):
            if idx == 0:
                sec_type = "header"
            elif idx == len(raw_lines) - 1:
                sec_type = "footer"
            else:
                sec_type = "body"

            row_data = {}
            for col_name, start, length in section_specs.get(sec_type, []):
                if start >= len(line):
                    val = ""
                else:
                    val = line[start:start + length].strip()
                row_data[col_name] = val

            data[section_map[sec_type]].append(row_data)

        for k, v in data.items():
            dfs[k] = pd.DataFrame(v)

    print("[DEBUG] Résumé parsing :", {k: len(v) for k, v in dfs.items()})
    return dfs


if __name__ == "__main__":
    app.run(debug=False, host="127.0.0.1", port=5000, use_reloader=False)

