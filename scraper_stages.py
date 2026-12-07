"""
Scraper quotidien d'offres de stage data (data science / ML / data engineering).

Chaque exécution :
  1. interroge LinkedIn et Indeed (via python-jobspy) + des ATS directs si configurés ;
  2. ne garde que les stages data (filtre par mots entiers, pas par sous-chaînes) ;
  3. signale les offres qui demandent un allemand courant et les secteurs prioritaires
     (sport, outdoor, horlogerie) ;
  4. compare avec l'historique pour marquer les nouvelles offres ;
  5. écrit data/offres_AAAA-MM-JJ.xlsx, data/latest.xlsx et met à jour data/historique.csv.
"""

import re
import time
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import requests
from jobspy import scrape_jobs

# ---------------------------------------------------------------------------
# 1. PARAMÈTRES DE RECHERCHE
# ---------------------------------------------------------------------------

# Moins de requêtes = moins de blocages LinkedIn (erreur 429).
# "Switzerland" couvre tout le pays ; Genève / Lausanne ajoutent les offres locales.
TERMES_SUISSE = [
    "data science intern",
    "data engineer intern",
    "machine learning intern",
    "stage data scientist",
]
TERMES_LOCAUX = ["data intern", "stage data"]
TERMES_SPORT = ["data intern sports", "data science intern outdoor"]

# (lieu, pays pour Indeed, termes à utiliser)
RECHERCHES = [
    ("Switzerland", "switzerland", TERMES_SUISSE + TERMES_SPORT),
    ("Geneva, Switzerland", "switzerland", TERMES_LOCAUX),
    ("Lausanne, Switzerland", "switzerland", TERMES_LOCAUX),
    ("Annecy, France", "france", TERMES_LOCAUX + TERMES_SPORT),
    ("Chambéry, France", "france", TERMES_LOCAUX),
    ("United States", "usa", TERMES_SPORT),
    ("Canada", "canada", TERMES_SPORT),
]

# Google Jobs ne renvoie rien depuis les serveurs GitHub : retiré.
SITES = ["linkedin", "indeed"]
RESULTATS_PAR_REQUETE = 25
HEURES_MAX = 72           # offres publiées ces 3 derniers jours (les doublons sont gérés par l'historique)
PAUSE_ENTRE_REQUETES = 12  # secondes : LinkedIn bloque (429) si on enchaîne trop vite

# ATS directs (API publiques Greenhouse / Lever).
# Les identifiants précédents répondaient tous 404 : liste vidée.
# Pour ajouter une entreprise, prendre l'identifiant dans l'URL de sa page carrière
# (boards.greenhouse.io/<identifiant> ou jobs.lever.co/<identifiant>).
ATS_TARGETS = {
    "greenhouse": [],
    "lever": [],
}

# ---------------------------------------------------------------------------
# 2. FILTRES (expressions régulières sur mots entiers)
# ---------------------------------------------------------------------------

RE_STAGE = re.compile(
    r"\b(intern|interns|internship|stage|stagiaire|praktikum|praktikant(?:in)?|"
    r"trainee|werkstudent(?:in)?|alternance|apprenti)\b",
    re.IGNORECASE,
)
RE_DATA = re.compile(
    r"\b(data|donn[ée]es|machine learning|deep learning|ml|ai|ia|"
    r"computer vision|vision par ordinateur|analytics|mlops|nlp|llm)\b",
    re.IGNORECASE,
)
# Exclut les postes qui ne sont pas des stages au sens recherché
RE_EXCLU = re.compile(
    r"\b(senior|lead|principal|head of|director|manager|data ?cent(?:er|re)s?)\b", re.IGNORECASE
)
# Stages réservés aux doctorants (on garde "MS/PhD", ouvert aux masters)
RE_PHD_SEUL = re.compile(r"\bph\.?d\b", re.IGNORECASE)
RE_MASTER = re.compile(r"\b(ms|msc|master'?s?|bs/ms)\s*/\s*ph\.?d\b|\bmaster", re.IGNORECASE)

# Zones où l'on ne garde que le sport / l'outdoor
RE_PAYS_SPORT_SEULEMENT = re.compile(
    r"\b(usa|united states|canada|ontario|alberta|british columbia|qu[ée]bec)\b", re.IGNORECASE
)

# Suisse alémanique : l'allemand y est souvent attendu même si l'offre ne le dit pas
RE_SUISSE_ALEMANIQUE = re.compile(
    r"\b(z[uü]rich|basel|b[aâ]le|bern|berne|luzern|lucerne|zug|zoug|st\.? gallen|winterthur|"
    r"aarau|baden|schaffhausen|olten|thun|chur|solothurn|kreuzlingen|schwyz)\b",
    re.IGNORECASE,
)

RE_ALLEMAND = re.compile(
    r"(flie(?:ss|ß)end(?:e|es)?\s+deutsch|deutsch\w*\s+(?:flie(?:ss|ß)end|verhandlungssicher|"
    r"sehr gut|muttersprach)|(?:sehr gute|ausgezeichnete|fliessende|fließende)\s+deutschkenntnisse|verhandlungssicher\w*\s+deutsch|"
    r"fluent\s+(?:in\s+)?german|german\s+(?:is\s+)?(?:required|mandatory|a must)|"
    r"(?:native|business)[- ]level\s+german|allemand\s+(?:courant|indispensable|exig[ée]))",
    re.IGNORECASE,
)

RE_SECTEUR = re.compile(
    r"\b(sport\w*|outdoor|running|trail|ski|skiing|cycling|bike|bicycles?|v[ée]lo|fitness|athlet\w*|"
    r"football|soccer|tennis|golf|hockey|basketball|baseball|olympi\w*|f[ée]d[ée]ration|fc|"
    r"watch(?:es|making)?|horlog\w*|uhren)\b",
    re.IGNORECASE,
)
ENTREPRISES_PRIORITAIRES = [
    # Sport / outdoor
    "salomon", "amer sports", "on running", "scott sports", "mammut", "decathlon",
    "rossignol", "dynastar", "millet", "arc'teryx", "arcteryx", "atomic", "wilson",
    "suunto", "garmin", "polar", "strava", "komoot", "zwift", "whoop", "peloton", "alltrails",
    "nike", "adidas", "puma", "under armour", "lululemon", "patagonia", "the north face",
    "columbia sportswear", "trek", "specialized", "shimano", "hoka", "deckers", "life time",
    "black diamond", "vaude", "jack wolfskin", "ortovox", "dynafit", "la sportiva",
    "uefa", "fifa", "ioc", "international olympic committee", "comité international olympique",
    "swiss timing", "swiss olympic",
    # Horlogerie
    "swatch", "omega", "longines", "tissot", "rolex", "tudor", "richemont", "cartier",
    "iwc", "jaeger-lecoultre", "patek philippe", "audemars piguet", "tag heuer", "breitling",
    "hublot", "vacheron constantin",
]

RE_ENTREPRISES = re.compile(
    r"\b(" + "|".join(re.escape(n) for n in ENTREPRISES_PRIORITAIRES) + r")\b", re.IGNORECASE
)

# ---------------------------------------------------------------------------
# 3. FICHIERS
# ---------------------------------------------------------------------------

DOSSIER = Path("data")
HISTORIQUE = DOSSIER / "historique.csv"

COLONNES = [
    "nouveau", "secteur_prioritaire", "allemand_requis", "title", "company", "location",
    "date_posted", "site", "job_url", "recherche", "description",
]


def log(msg: str) -> None:
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


# ---------------------------------------------------------------------------
# 4. COLLECTE
# ---------------------------------------------------------------------------

def scrape_job_boards() -> pd.DataFrame:
    resultats = []
    for lieu, pays, termes in RECHERCHES:
        for terme in termes:
            log(f"Recherche : {terme} | {lieu}")
            try:
                jobs = scrape_jobs(
                    site_name=SITES,
                    search_term=terme,
                    location=lieu,
                    country_indeed=pays,
                    results_wanted=RESULTATS_PAR_REQUETE,
                    hours_old=HEURES_MAX,
                    fetch_description=False,  # récupérer chaque description déclenche le blocage LinkedIn
                    verbose=1,  # affiche les erreurs de chaque site dans le journal GitHub
                )
                if not jobs.empty:
                    jobs["recherche"] = f"{terme} | {lieu}"
                    resultats.append(jobs)
                    par_site = jobs["site"].value_counts().to_dict() if "site" in jobs else {}
                    log(f"  -> {len(jobs)} résultats bruts {par_site}")
                else:
                    log("  -> 0 résultat")
            except Exception as e:  # une requête qui échoue ne doit pas tout arrêter
                log(f"  -> ERREUR : {e}")
            time.sleep(PAUSE_ENTRE_REQUETES)

    if not resultats:
        return pd.DataFrame()
    return pd.concat(resultats, ignore_index=True)


def scrape_ats_apis() -> pd.DataFrame:
    offres = []

    for company in ATS_TARGETS["greenhouse"]:
        url = f"https://boards-api.greenhouse.io/v1/boards/{company}/jobs?content=true"
        try:
            res = requests.get(url, timeout=15)
            if res.status_code != 200:
                log(f"Greenhouse '{company}' : HTTP {res.status_code} (identifiant à vérifier)")
                continue
            for job in res.json().get("jobs", []):
                offres.append({
                    "title": job.get("title"),
                    "company": company.capitalize(),
                    "location": (job.get("location") or {}).get("name", ""),
                    "job_url": job.get("absolute_url"),
                    "date_posted": (job.get("updated_at") or "")[:10],
                    "site": "ATS Greenhouse",
                    "description": job.get("content", ""),
                    "recherche": "ATS direct",
                })
        except Exception as e:
            log(f"Greenhouse '{company}' : ERREUR {e}")

    for company in ATS_TARGETS["lever"]:
        url = f"https://api.lever.co/v0/postings/{company}?mode=json"
        try:
            res = requests.get(url, timeout=15)
            if res.status_code != 200:
                log(f"Lever '{company}' : HTTP {res.status_code} (identifiant à vérifier)")
                continue
            for job in res.json():
                created = job.get("createdAt")
                offres.append({
                    "title": job.get("text"),
                    "company": company.capitalize(),
                    "location": (job.get("categories") or {}).get("location", ""),
                    "job_url": job.get("hostedUrl"),
                    "date_posted": (
                        datetime.fromtimestamp(created / 1000, tz=timezone.utc).strftime("%Y-%m-%d")
                        if created else ""
                    ),
                    "site": "ATS Lever",
                    "description": job.get("descriptionPlain", ""),
                    "recherche": "ATS direct",
                })
        except Exception as e:
            log(f"Lever '{company}' : ERREUR {e}")

    return pd.DataFrame(offres)


# ---------------------------------------------------------------------------
# 5. FILTRAGE ET ENRICHISSEMENT
# ---------------------------------------------------------------------------

def _txt(x) -> str:
    return "" if pd.isna(x) else str(x)


def est_stage_data(row) -> bool:
    titre = _txt(row.get("title"))
    if not RE_DATA.search(titre) or RE_EXCLU.search(titre):
        return False
    if RE_PHD_SEUL.search(titre) and not RE_MASTER.search(titre):
        return False
    type_poste = _txt(row.get("job_type")).lower()
    return bool(RE_STAGE.search(titre)) or "internship" in type_poste


def secteur_prioritaire(row) -> bool:
    entreprise = _txt(row.get("company")).lower().strip()
    if entreprise in ("on", "on ag", "on holding", "on holding ag"):
        return True
    if RE_ENTREPRISES.search(entreprise):
        return True
    return bool(RE_SECTEUR.search(f"{_txt(row.get('title'))} {entreprise}"))


def allemand_requis(row) -> str:
    """'oui' si l'offre l'exige, 'probable' en Suisse alémanique, 'inconnu' sans description."""
    description = _txt(row.get("description"))
    if RE_ALLEMAND.search(description) or RE_ALLEMAND.search(_txt(row.get("title"))):
        return "oui"
    if RE_SUISSE_ALEMANIQUE.search(_txt(row.get("location"))):
        return "probable"
    return "non" if description.strip() else "inconnu"


def filtrer_et_enrichir(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    for col in COLONNES + ["job_type"]:
        if col not in df.columns:
            df[col] = ""

    df = df[df["job_url"].notna() & (df["job_url"].astype(str) != "")]
    df = df[df.apply(est_stage_data, axis=1)].copy()

    # Doublons : même URL, ou même (titre, entreprise) trouvé sur deux sites
    df["_cle"] = (df["title"].map(_txt).str.lower().str.strip() + "|"
                  + df["company"].map(_txt).str.lower().str.strip())
    df = df.drop_duplicates(subset=["job_url"]).drop_duplicates(subset=["_cle"])

    df["secteur_prioritaire"] = df.apply(secteur_prioritaire, axis=1)

    # USA / Canada : seulement si l'offre est dans le sport ou l'outdoor
    hors_zone = df["location"].map(lambda l: bool(RE_PAYS_SPORT_SEULEMENT.search(_txt(l))))
    df = df[~hors_zone | df["secteur_prioritaire"]].copy()

    df["allemand_requis"] = df.apply(allemand_requis, axis=1)
    df["description"] = df["description"].map(lambda d: _txt(d)[:2000])  # Excel reste lisible
    df["date_posted"] = df["date_posted"].map(_txt).str[:10]
    return df


def marquer_nouveautes(df: pd.DataFrame) -> pd.DataFrame:
    aujourd_hui = datetime.now().strftime("%Y-%m-%d")
    if HISTORIQUE.exists():
        hist = pd.read_csv(HISTORIQUE)
    else:
        hist = pd.DataFrame(columns=["_cle", "job_url", "premiere_vue"])

    deja_vues = set(hist["_cle"].astype(str))
    df["nouveau"] = ~df["_cle"].isin(deja_vues)

    nouvelles = df.loc[df["nouveau"], ["_cle", "job_url"]].assign(premiere_vue=aujourd_hui)
    hist = pd.concat([hist, nouvelles], ignore_index=True)
    hist.to_csv(HISTORIQUE, index=False)
    return df


# ---------------------------------------------------------------------------
# 6. PROGRAMME PRINCIPAL
# ---------------------------------------------------------------------------

def main() -> None:
    DOSSIER.mkdir(exist_ok=True)

    brut = pd.concat([scrape_ats_apis(), scrape_job_boards()], ignore_index=True)
    log(f"Total brut : {len(brut)} offres")

    df = filtrer_et_enrichir(brut)
    log(f"Après filtre stage + data et doublons : {len(df)} offres")

    if df.empty:
        df = pd.DataFrame(columns=COLONNES)
    else:
        df = marquer_nouveautes(df)
        ordre_allemand = {"non": 0, "inconnu": 1, "probable": 2, "oui": 3}
        df["_allemand"] = df["allemand_requis"].map(ordre_allemand)
        df = df.sort_values(
            ["nouveau", "secteur_prioritaire", "_allemand", "date_posted"],
            ascending=[False, False, True, False],
        )
        df = df[COLONNES]

    date = datetime.now().strftime("%Y-%m-%d")
    for chemin in (DOSSIER / f"offres_{date}.xlsx", DOSSIER / "latest.xlsx"):
        df.to_excel(chemin, index=False)
    # Version texte, lisible directement dans un navigateur ou par Claude sans outil Excel
    df.assign(date_fichier=date).to_csv(DOSSIER / "latest.csv", index=False)
    n_new = int(df["nouveau"].sum()) if len(df) else 0
    log(f"Terminé : {len(df)} offres dont {n_new} nouvelles -> data/offres_{date}.xlsx")


if __name__ == "__main__":
    main()
