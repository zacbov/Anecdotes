"""Générateur de storyboards EGO — un .xlsx par plante, avec rotation de modèles gratuits."""
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
from datetime import datetime, timezone

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PLANTS_FILE = os.path.join(ROOT, "plants.json")
PROGRESS_FILE = os.path.join(ROOT, "progress.json")
MANUAL_FILE = os.path.join(ROOT, "manual-done.json")
PROGRESS_DIR = os.path.join(ROOT, "progress")
EXAMPLES_DIR = os.path.join(ROOT, "examples")
STORYBOARDS_DIR = os.path.join(ROOT, "storyboards")

API_URL = "https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
ALLOWED_TYPES = {"VISUEL", "AUDIO", "VOIX OFF", "FACE CAMÉRA", "PAUSE"}
REQUIRED_SECTIONS = ("INTRO", "PARTIE 1", "PARTIE 2", "PARTIE 3", "OUTRO")

THIN = Side(style="thin", color="b8a888")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill("solid", fgColor="1c1814")
HEADER_FONT = Font(color="e9e2d0", bold=True, size=11)
WRAP = Alignment(wrap_text=True, vertical="top")


def log(msg):
    print(msg, flush=True)


def load_json(path, default):
    if not os.path.exists(path):
        return default
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def pending_plants():
    import progress as progress_view
    plants = load_json(PLANTS_FILE, [])
    done = {d["slug"] for d in progress_view.collect_done()}
    todo = [
        p for p in plants
        if p["slug"] not in done
        and not os.path.exists(os.path.join(STORYBOARDS_DIR, p["slug"] + ".xlsx"))
    ]
    return todo


def build_prompt(plant, example):
    return f"""Tu es scénariste vidéo documentaire. Tu écris dans le style de la chaîne YouTube EGO : ton confidentiel et posé, récit immersif, histoire vraie de plante médicinale ou toxique qui bascule entre superstition, science et héritage moderne. Tu produis un storyboard de production complet, en français.

## Données de la plante (SEULE source de faits autorisée)
- Nom : {plant['name']} ({plant['latin']})
- Famille : {plant['family']}
- Toxicité : {plant['tox']}
- Accroche : {plant['hook']}
- Période : {plant['periode']}
- Univers : {', '.join(plant['univers'])}
- Émotions : {', '.join(plant['emotions']) or 'aucune'}
- Anecdote en 3 axes (histoire / science / héritage) :
{plant['anecdote_3_axes']}
- Source principale : {plant['src']}

## Structure imposée
Sections dans cet ordre, timecodes exacts :
- "INTRO – <sous-titre>" : timecode 00:00-01:15, environ 13 lignes. On ouvre sur une image forte, on installe le mystère, on termine par le titre de la vidéo.
- "PARTIE 1 – <sous-titre>" : 01:15-03:30, environ 9 lignes (axe histoire).
- "PARTIE 2 – <sous-titre>" : 03:30-06:00, environ 9 lignes (axe science).
- "PARTIE 3 – <sous-titre>" : 06:00-08:30, environ 7 lignes (axe héritage).
- "OUTRO – <sous-titre>" : 08:30-10:00, environ 7 lignes, chute + rappel d'abonnement en VISUEL final.
Total : 40 à 48 lignes. Alterner VISUEL, AUDIO, VOIX OFF, FACE CAMÉRA. Insérer 2 ou 3 PAUSE de 1s à 1.5s. Les lignes VOIX OFF peuvent porter une indication de ton entre parenthèses (ex : "VOIX OFF (ton confidentiel, posé)").

## Règles de contenu
- Types autorisés : VISUEL, AUDIO, VOIX OFF, FACE CAMÉRA, PAUSE.
- Tout fait, date ou personnage doit venir des données ci-dessus. Tu peux enrichir l'ambiance, les images et les sonorités, jamais les faits. N'invente ni chiffre, ni découverte, ni citation.
- VOIX OFF et FACE CAMÉRA : textes longs, denses, rythmés, prêts à être lus (2 à 4 phrases). VISUEL et AUDIO : descriptions techniques de montage courtes.
- La Partie 2 (science) cite les molécules ou mécanismes présents dans les données.

## Annexe (après le storyboard)
4 à 6 entrées de sources visuelles et d'objets d'époque cohérentes avec l'histoire : gravures, planches botaniques, œuvres, objets de musée. Privilégier les fonds numérisés réels et génériques (Gallica/BnF, Wellcome Collection, Europeana, Rijksmuseum, Mucem, Met Museum) avec une recherche précise à y faire.

## Exemple de style et de structure (à imiter, autre plante)
{example}

## Sortie
Réponds UNIQUEMENT avec ce JSON, sans texte autour :
{{"titre_video": "<titre accrocheur, phrase complète, pas le nom de la plante>", "rows": [{{"no": 1, "timecode": "00:00-01:15", "section": "INTRO – ...", "type": "VISUEL", "contenu": "...", "idee": ""}}, ...], "annexe": [{{"label": "...", "description": "...", "ou": "Où la trouver : ..."}}]}}"""


def call_gemini(model, prompt, api_key, timeout=480, max_output_tokens=65536):
    body = {
        "contents": [{"role": "user", "parts": [{"text": prompt}]}],
        "generationConfig": {
            "temperature": 0.85,
            "maxOutputTokens": max_output_tokens,
            "responseMimeType": "application/json",
        },
    }
    req = urllib.request.Request(
        API_URL.format(model=model),
        data=json.dumps(body).encode("utf-8"),
        headers={"Content-Type": "application/json", "x-goog-api-key": api_key},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8")), None
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", "replace")[:1200]
        return None, {"status": e.code, "detail": detail}
    except Exception as e:
        return None, {"status": 0, "detail": str(e)[:1200]}



def extract_json(payload):
    try:
        text = payload["candidates"][0]["content"]["parts"][0]["text"]
    except (KeyError, IndexError, TypeError):
        return None, "réponse vide ou bloquée"
    try:
        return json.loads(text), None
    except json.JSONDecodeError as e:
        match = re.search(r"\{.*\}", text, re.S)
        if match:
            try:
                return json.loads(match.group(0)), None
            except json.JSONDecodeError:
                pass
        return None, f"JSON invalide : {e}"


def validate(story):
    if not isinstance(story, dict):
        return "racine non objet"
    rows = story.get("rows")
    if not isinstance(rows, list) or len(rows) < 30:
        return "moins de 30 lignes de storyboard"
    seen_sections = set()
    for i, row in enumerate(rows, 1):
        if not isinstance(row, dict):
            return f"ligne {i} non objet"
        raw_type = str(row.get("type", "")).strip()
        base_type = re.sub(r"\s*\(.*$", "", raw_type).strip().upper()
        if base_type not in ALLOWED_TYPES:
            return f"ligne {i} : type invalide '{raw_type}'"
        if not str(row.get("contenu", "")).strip() and base_type != "PAUSE":
            return f"ligne {i} : contenu vide"
        row["no"] = i
        row["type"] = raw_type
        row["idee"] = str(row.get("idee") or "")
        section = str(row.get("section", ""))
        for req in REQUIRED_SECTIONS:
            if section.upper().startswith(req):
                seen_sections.add(req)
    missing = [s for s in REQUIRED_SECTIONS if s not in seen_sections]
    if missing:
        return f"sections manquantes : {', '.join(missing)}"
    annexe = story.get("annexe")
    if not isinstance(annexe, list) or len(annexe) < 3:
        return "annexe absente ou trop courte"
    for entry in annexe:
        if not isinstance(entry, dict) or not str(entry.get("label", "")).strip():
            return "entrée d'annexe invalide"
    return None


def write_xlsx(plant, story, path):
    wb = Workbook()
    ws = wb.active
    ws.title = re.sub(r"[/\\?*\[\]:]", " ", plant["name"]).strip()[:31] or "Storyboard"
    ws["A1"] = f"STORYBOARD EGO — {plant['name']} — {story.get('titre_video', '')}"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:F1")
    headers = ["N°", "Timecode", "Section", "Type", "Contenu", "Idées d'amélioration"]
    for col, head in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col, value=head)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = BORDER
    for r, row in enumerate(story["rows"], 4):
        values = [row["no"], row.get("timecode", ""), row.get("section", ""), row["type"], row["contenu"], row.get("idee", "")]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=r, column=col, value=value)
            cell.alignment = WRAP
            cell.border = BORDER
    start = len(story["rows"]) + 6
    ws.cell(row=start, column=1, value="ANNEXE — SOURCES VISUELLES & OBJETS D'ÉPOQUE").font = Font(bold=True, size=12)
    for i, entry in enumerate(story["annexe"], 1):
        r = start + 2 * i - 1
        ws.cell(row=r, column=1, value=f"{i}. {entry['label']}").font = Font(bold=True)
        ws.cell(row=r + 1, column=1, value=entry.get("description", "")).alignment = WRAP
        ws.cell(row=r + 2, column=1, value=entry.get("ou", "")).alignment = WRAP
    widths = [5, 14, 30, 16, 70, 40]
    for col, width in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + col)].width = width
    wb.save(path)


def main():
    api_key = os.environ.get("GEMINI_API_KEY", "")
    batch_size = int(os.environ.get("BATCH_SIZE", "6"))
    models = [m.strip() for m in os.environ.get("MODELS", "gemini-4-hydrogen,gemini-3.8-flash,gemini-4-helium").split(",") if m.strip()]
    sleep_seconds = float(os.environ.get("SLEEP_SECONDS", "6"))
    dry_run = "--dry-run" in sys.argv

    todo = pending_plants()
    log(f"Reste à produire : {len(todo)} storyboard(s)")
    if not todo:
        log("Tout est terminé.")
        return
    if dry_run:
        for p in todo[:batch_size]:
            log(f"[dry-run] {p['slug']} — {p['name']}")
        return
    if not api_key:
        log("ERREUR : GEMINI_API_KEY manquant.")
        sys.exit(1)

    os.makedirs(STORYBOARDS_DIR, exist_ok=True)
    with open(os.path.join(EXAMPLES_DIR, "exemple-parisette.md"), encoding="utf-8") as f:
        example = f.read()

    keys = [k.strip() for k in api_key.split(",") if k.strip()]
    pairs = [(model, key) for model in models for key in keys]
    log(f"Rotation : {len(models)} modèle(s) × {len(keys)} clé(s), sans ping (un 429 ne consomme pas le quota journalier).")

    produced, failed = [], []
    max_attempts = int(os.environ.get("MAX_ATTEMPTS", "5"))
    for plant in todo[:batch_size]:
        if not pairs:
            log("Toutes les paires modèle/clé ont épuisé leur quota. Arrêt propre.")
            break
        story, used_model = None, None
        for attempt in range(1, max_attempts + 1):
            model, key = pairs[(attempt - 1) % max(len(pairs), 1)]
            prompt = build_prompt(plant, example)
            if attempt > 1:
                prompt += "\n\nTa réponse précédente était invalide : corrige et réponds à nouveau UNIQUEMENT avec le JSON attendu."
            log(f"[{plant['slug']}] tentative {attempt}/{max_attempts} via {model} (clé {keys.index(key) + 1})")
            payload, err = call_gemini(model, prompt, key)
            if err:
                log(f"  échec API ({err['status']}) : {err['detail']}")
                if err["status"] == 429:
                    log(f"  {model} : quota du jour épuisé sur cette clé, retirée de la rotation.")
                    if (model, key) in pairs:
                        pairs.remove((model, key))
                    if not pairs:
                        log("Toutes les paires modèle/clé ont épuisé leur quota. Arrêt propre.")
                        break
                    continue
                if err["status"] in (500, 503, 0):
                    time.sleep(min(10 * attempt, 40))
                    continue
                if err["status"] == 404:
                    log(f"  {model} : modèle introuvable, retiré de la rotation.")
                    if (model, key) in pairs:
                        pairs.remove((model, key))
                    if not pairs:
                        log("Toutes les paires modèle/clé ont épuisé leur quota. Arrêt propre.")
                        break
                    continue
                break
            candidate, parse_err = extract_json(payload)
            if parse_err:
                log(f"  {parse_err}")
                continue
            validation_err = validate(candidate)
            if validation_err:
                log(f"  invalide : {validation_err}")
                continue
            story, used_model = candidate, model
            break
        if story is None:
            failed.append(plant["slug"])
            log(f"[{plant['slug']}] ABANDON pour cette exécution")
            continue
        path = os.path.join(STORYBOARDS_DIR, plant["slug"] + ".xlsx")
        write_xlsx(plant, story, path)
        os.makedirs(PROGRESS_DIR, exist_ok=True)
        with open(os.path.join(PROGRESS_DIR, plant["slug"] + ".json"), "w", encoding="utf-8") as f:
            json.dump({
                "slug": plant["slug"],
                "name": plant["name"],
                "date": datetime.now(timezone.utc).strftime("%Y-%m-%d"),
                "model": used_model,
            }, f, ensure_ascii=False, indent=1)
        import progress as progress_view
        progress_view.rebuild()
        produced.append(plant["slug"])
        log(f"[{plant['slug']}] OK ({used_model})")
        time.sleep(sleep_seconds)

    log(f"Terminé : {len(produced)} produit(s), {len(failed)} échec(s)")
    if produced:
        log("Nouveaux : " + ", ".join(produced))
    if failed:
        log("Échecs : " + ", ".join(failed))


if __name__ == "__main__":
    main()
