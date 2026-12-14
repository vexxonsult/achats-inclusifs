#!/usr/bin/env python3
"""Récolte hebdomadaire des prospects 4S (données publiques gratuites).

Pourquoi ici et pas dans Google Apps Script : l'API Recherche d'entreprises refuse les
appels venant des serveurs Google (erreur 502). GitHub Actions y accède sans problème.

Sources :
- API Recherche d'entreprises (recherche-entreprises.api.gouv.fr) : SIRENE + tranches d'effectif
- API Annuaire de l'administration (service-public.gouv.fr) : standard et e-mail de service des mairies

Aucune donnée nominative n'est publiée (ni dirigeant, ni élu, ni e-mail nominatif).
Sortie : data/recolte.json, que la Google Sheet « Prospects 4S » importe toute seule.
"""
import json, os, sys, time, urllib.parse, urllib.request, datetime

UA = {"User-Agent": "prospects-4s/1.0"}
RE = "https://recherche-entreprises.api.gouv.fr/search"
ANN = "https://api-lannuaire.service-public.gouv.fr/api/explore/v2.1/catalog/datasets/api-lannuaire-administration/records"
DEPTS = [f"{i:02d}" for i in range(1, 96) if i != 20] + ["2A", "2B", "971", "972", "973", "974", "976"]
TRANCHE = {"12": "20-49", "21": "50-99", "22": "100-199", "31": "200-249", "32": "250-499", "41": "500-999"}
PUBLIC_NJ = {"7210": "Commune", "7346": "Communauté de communes", "7348": "Communauté d'agglomération",
             "7343": "Communauté urbaine", "7344": "Métropole", "7361": "CCAS"}
# Secteurs privés où l'emploi direct de travailleurs handicapés est le plus faible (Dares)
SECTIONS = {"J": ("Information et communication", 30), "K": ("Finance et assurance", 30),
            "M": ("Conseil, ingénierie, activités techniques", 25)}
PRIVATE_PAGES = int(os.environ.get("PRIVATE_PAGES", "4"))  # 25 entreprises par page

_last = [0.0]
def get(url, params=None, tries=6):
    if params:
        url += "?" + urllib.parse.urlencode(params)
    for k in range(tries):
        wait = 0.16 - (time.time() - _last[0])
        if wait > 0:
            time.sleep(wait)
        _last[0] = time.time()
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=40) as r:
                return json.load(r)
        except urllib.error.HTTPError as e:
            if e.code == 400:
                return None
            time.sleep(2 * (k + 1))
        except Exception:
            time.sleep(2 * (k + 1))
    print("ECHEC", url, file=sys.stderr)
    return None

def search(params, max_pages=40):
    for p in range(1, max_pages + 1):
        d = get(RE, dict(params, per_page=25, page=p, etat_administratif="A"))
        if not d or not d.get("results"):
            return
        yield from d["results"]
        if p >= d.get("total_pages", 1):
            return

def jload(s):
    try:
        return json.loads(s) if isinstance(s, str) else (s or [])
    except Exception:
        return []

def annuaire(sirens):
    out = {}
    sirens = list(sirens)
    for i in range(0, len(sirens), 50):
        where = "siren in (" + ",".join(f'"{s}"' for s in sirens[i:i + 50]) + ")"
        d = get(ANN, {"where": where, "limit": 100, "select": "siren,telephone,adresse_courriel,url_service_public,pivot"})
        for r in (d or {}).get("results", []):
            s, piv = r.get("siren"), r.get("pivot") or ""
            tels = jload(r.get("telephone"))
            rec = {"tel": (tels[0].get("valeur", "") if tels else ""), "mail": r.get("adresse_courriel") or "",
                   "url": r.get("url_service_public") or ""}
            if s not in out or ("mairie" in piv and "annexe" not in piv) or (rec["tel"] and not out[s]["tel"]):
                out[s] = rec
    return out

def same_dep(r, dep):
    d = (r.get("siege") or {}).get("departement")
    return not d or d == dep

def run_public():
    rows = {}
    for dep in DEPTS:
        for r in search({"departement": dep, "nature_juridique": ",".join(PUBLIC_NJ),
                         "tranche_effectif_salarie": "12,21,22,31,32,41"}):
            if not same_dep(r, dep):
                continue
            tr, nj, s = r.get("tranche_effectif_salarie") or "", r.get("nature_juridique") or "", r.get("siege") or {}
            rows[r["siren"]] = {"cible": "Public", "nj": nj, "tr": tr, "nom": r.get("nom_complet", ""),
                                "type": PUBLIC_NJ.get(nj, nj), "eff": TRANCHE.get(tr, tr), "dep": dep,
                                "commune": s.get("libelle_commune", ""), "siren": r["siren"]}
        print("public", dep, len(rows), flush=True)
    ann = annuaire(rows)
    for s, row in rows.items():
        a = ann.get(s, {})
        row["tel"], row["mail"] = a.get("tel", ""), a.get("mail", "")
        row["lien"] = a.get("url") or f"https://annuaire-entreprises.data.gouv.fr/entreprise/{s}"
        row["prio"] = ({"12": 40, "21": 30, "22": 20, "31": 15}.get(row["tr"], 10)
                       + {"7210": 20, "7346": 15, "7361": 10}.get(row["nj"], 5) + (5 if row["tel"] else -20))
        del row["nj"], row["tr"]
    return list(rows.values())

def run_prive():
    rows, year = {}, datetime.date.today().year
    for dep in DEPTS:
        for sec, (label, base) in SECTIONS.items():
            for r in search({"departement": dep, "section_activite_principale": sec,
                             "tranche_effectif_salarie": "12,21,22,31"}, PRIVATE_PAGES):
                nj = r.get("nature_juridique") or ""
                if not same_dep(r, dep) or nj[:1] in ("7", "8", "9"):
                    continue
                tr, c, s = r.get("tranche_effectif_salarie") or "", r.get("complements") or {}, r.get("siege") or {}
                prio = base + {"12": 25, "21": 20, "22": 15, "31": 10}.get(tr, 0)
                if tr != "12" and not c.get("egapro_renseignee"):
                    prio += 10
                if c.get("est_achats_responsables"):
                    prio += 5
                if c.get("est_ess") or c.get("est_siae"):
                    prio -= 30
                created = (r.get("date_creation") or "1900")[:4]
                if created.isdigit() and int(created) > year - 5:
                    prio -= 15
                q = urllib.parse.quote(f"{r.get('nom_complet', '')} {s.get('libelle_commune', '')} téléphone standard")
                rows[r["siren"]] = {"cible": "Privé", "prio": prio, "nom": r.get("nom_complet", ""), "type": label,
                                    "eff": TRANCHE.get(tr, tr), "dep": dep, "commune": s.get("libelle_commune", ""),
                                    "tel": "", "mail": "", "lien": "https://www.google.com/search?q=" + q, "siren": r["siren"]}
            print("prive", dep, sec, len(rows), flush=True)
    return list(rows.values())

if __name__ == "__main__":
    if os.environ.get("DEPTS"):
        DEPTS[:] = os.environ["DEPTS"].split(",")
    rows = run_public() + run_prive()
    rows.sort(key=lambda r: -r["prio"])
    os.makedirs("data", exist_ok=True)
    with open("data/recolte.json", "w", encoding="utf-8") as f:
        json.dump({"date": datetime.datetime.utcnow().isoformat() + "Z", "n": len(rows), "rows": rows},
                  f, ensure_ascii=False, separators=(",", ":"))
    print("total", len(rows))
