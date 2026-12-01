import pandas as pd
import requests
from jobspy import scrape_jobs
from datetime import datetime

# --- 1. PARAMÈTRES DE RECHERCHE ---
SEARCH_TERMS = [
    '"Data Scientist" OR "Data Engineer" sport',
    '"Data Science" OR "Data Engineering" outdoor',
    '"Data" internship running OR ski OR cycling',
    'Stage Data Sport'
]

LOCATIONS = ["Switzerland", "France", "United States", "Canada"]

# Entreprises utilisant Greenhouse ou Lever (identifiants d'URL à vérifier/compléter)
ATS_TARGETS = {
    "greenhouse": ["strava", "whoop", "zwift", "peloton", "alltrails", "komoot"],
    "lever": ["arcteryx", "blackdiamond"]
}

KEYWORDS_ROLE = ["data", "machine learning", "ml", "ai", "analytics", "bi"]
KEYWORDS_INTERN = ["intern", "internship", "stage", "stagiaire", "praktikum", "student"]

def scrape_job_boards():
    all_jobs = []
    for loc in LOCATIONS:
        for term in SEARCH_TERMS:
            print(f"Recherche : {term} | Lieu : {loc}...")
            try:
                jobs = scrape_jobs(
                    site_name=["linkedin", "indeed", "google"],
                    search_term=term,
                    location=loc,
                    results_wanted=25,
                    hours_old=72,  # Offres publiées ces 3 derniers jours
                    job_type="internship",
                    country_indeed=loc
                )
                if not jobs.empty:
                    jobs["source_zone"] = loc
                    all_jobs.append(jobs)
            except Exception as e:
                print(f"Erreur sur {term} ({loc}) : {e}")
    
    if not all_jobs:
        return pd.DataFrame()
    
    df = pd.concat(all_jobs, ignore_index=True)
    # Sélection et nettoyage des colonnes utiles
    cols = [c for c in ["title", "company", "location", "job_url", "date_posted", "site"] if c in df.columns]
    return df[cols]

def scrape_ats_apis():
    ats_jobs = []
    
    # Interrogation API Greenhouse
    for company in ATS_TARGETS["greenhouse"]:
        url = f"https://boards-api.greenhouse.io/v1/boards/{company}/jobs"
        try:
            res = requests.get(url, timeout=10)
            if res.status_code == 200:
                for job in res.json().get("jobs", []):
                    title = job.get("title", "").lower()
                    if any(k in title for k in KEYWORDS_ROLE) and any(i in title for i in KEYWORDS_INTERN):
                        ats_jobs.append({
                            "title": job.get("title"),
                            "company": company.capitalize(),
                            "location": job.get("location", {}).get("name", "N/A"),
                            "job_url": job.get("absolute_url"),
                            "date_posted": datetime.today().strftime('%Y-%m-%d'),
                            "site": "Direct ATS (Greenhouse)"
                        })
        except Exception:
            pass

    # Interrogation API Lever
    for company in ATS_TARGETS["lever"]:
        url = f"https://api.lever.co/v0/postings/{company}?mode=json"
        try:
            res = requests.get(url, timeout=10)
            if res.status_code == 200:
                for job in res.json():
                    title = job.get("text", "").lower()
                    if any(k in title for k in KEYWORDS_ROLE) and any(i in title for i in KEYWORDS_INTERN):
                        ats_jobs.append({
                            "title": job.get("text"),
                            "company": company.capitalize(),
                            "location": job.get("categories", {}).get("location", "N/A"),
                            "job_url": job.get("hostedUrl"),
                            "date_posted": datetime.today().strftime('%Y-%m-%d'),
                            "site": "Direct ATS (Lever)"
                        })
        except Exception:
            pass

    return pd.DataFrame(ats_jobs)

if __name__ == "__main__":
    df_boards = scrape_job_boards()
    df_ats = scrape_ats_apis()
    
    final_df = pd.concat([df_ats, df_boards], ignore_index=True)
    if not final_df.empty:
        final_df.drop_duplicates(subset=["job_url"], inplace=True)
        filename = f"stages_sport_data_{datetime.today().strftime('%Y%m%d')}.xlsx"
        final_df.to_excel(filename, index=False)
        print(f"Terminé : {len(final_df)} offres uniques sauvegardées dans {filename}.")
    else:
        print("Aucune nouvelle offre trouvée sur cette exécution.")
