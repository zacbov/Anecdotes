"""Reconstruit progress.json (vue) depuis manual-done.json et progress/*.json."""
import glob
import json
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PLANTS_FILE = os.path.join(ROOT, "plants.json")
MANUAL_FILE = os.path.join(ROOT, "manual-done.json")
PROGRESS_DIR = os.path.join(ROOT, "progress")
VIEW_FILE = os.path.join(ROOT, "progress.json")


def collect_done():
    done, seen = [], set()
    with open(MANUAL_FILE, encoding="utf-8") as f:
        for entry in json.load(f).get("done", []):
            if entry["slug"] not in seen:
                seen.add(entry["slug"])
                done.append(entry)
    for path in sorted(glob.glob(os.path.join(PROGRESS_DIR, "*.json"))):
        with open(path, encoding="utf-8") as f:
            entry = json.load(f)
        if entry.get("slug") not in seen:
            seen.add(entry["slug"])
            done.append(entry)
    return done


def rebuild():
    with open(PLANTS_FILE, encoding="utf-8") as f:
        total = len(json.load(f))
    done = collect_done()
    view = {"total": total, "fait": len(done), "reste": total - len(done), "done": done}
    with open(VIEW_FILE, "w", encoding="utf-8") as f:
        json.dump(view, f, ensure_ascii=False, indent=1)
    return view


if __name__ == "__main__":
    view = rebuild()
    print(f"progress.json : {view['fait']}/{view['total']} fait, {view['reste']} restant")
