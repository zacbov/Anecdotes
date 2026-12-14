# Anecdotes — bot de storyboards EGO

Agent autonome qui génère, un fichier `.xlsx` par plante, les storyboards vidéo
(faççon EGO) des 805 plantes du PharmAtlas, à partir des anecdotes à 3 axes du Codex.

## Fonctionnement

1. GitHub Actions lance `generator/generate.py` toutes les heures (cron `40 * * * *`).
2. Le script lit `plants.json` (805 plantes) et `progress.json` (avancement), prend le
   prochain lot de plantes non traitées (`BATCH_SIZE`, 6 par défaut).
3. Pour chaque plante : appel à l'API Gemini (rotation automatique entre les modèles
   gratuits `gemini-4-hydrogen` puis `gemini-3.8-flash` si un quota est épuisé), avec
   comme consigne de style les storyboards de référence du dossier `examples/`.
4. Le storyboard est validé (structure INTRO / PARTIE 1-3 / OUTRO, types
   VISUEL / AUDIO / VOIX OFF / FACE CAMÉRA / PAUSE, annexe de sources) puis écrit dans
   `storyboards/<slug>.xlsx`.
5. `progress.json` est mis à jour et tout est commité sur `main`.

Aucun coût : minutes GitHub Actions gratuites (dépôt public), palier gratuit de l'API
Gemini, aucun serveur.

## Mise en place (une seule fois)

1. Créer une clé API gratuite sur [Google AI Studio](https://aistudio.google.com/).
2. `Settings > Secrets and variables > Actions > New repository secret` :
   nom `GEMINI_API_KEY`, valeur = la clé.
3. Lancer manuellement `Actions > Génération des storyboards > Run workflow` pour le
   premier lot, puis laisser le cron faire.

## Réglages

| Variable | Défaut | Rôle |
| --- | --- | --- |
| `BATCH_SIZE` | `6` | plantes traitées par exécution |
| `MODELS` | `gemini-4-hydrogen,gemini-3.8-flash` | rotation des modèles gratuits |
| `SLEEP_SECONDS` | `6` | pause entre deux appels API |
| `MAX_ATTEMPTS` | `5` | tentatives par plante |

Avant chaque exécution, un ping léger teste chaque modèle (surcharge ou quota épuisé) :
seuls les modèles en feu vert travaillent, et l'exécution s'arrête proprement si tous
sont en feu rouge — reprise au prochain cycle, sans gaspillage.

Le rythme dépend des quotas quotidiens gratuits : si tous les quotas du jour sont
épuisés, l'exécution s'arrête proprement et reprend à la prochaine. À 6 par heure,
les 805 plantes demandent environ 9 à 20 jours selon les quotas réels ; augmentez
`BATCH_SIZE` pour aller plus vite si vos quotas le permettent.

## Fichiers

- `plants.json` — les 805 plantes du Codex (nom, latin, hook, anecdote 3 axes, sources…)
- `progress.json` — registre d'avancement (les ~24 storyboards déjà faits à la main y figurent)
- `examples/` — storyboards de référence extraits du classeur d'origine
- `generator/generate.py` — le générateur
- `storyboards/` — les storyboards produits (un `.xlsx` par plante)

Commandes utiles :

```bash
python generator/generate.py --dry-run   # liste le prochain lot sans appeler l'API
python generator/generate.py             # un lot complet (nécessite GEMINI_API_KEY)
```
