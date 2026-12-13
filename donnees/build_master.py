#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Base unique Shop Sénégal : fusionne l'appli, le formulaire « Point des ventes »,
l'Excel de suivi et le relevé flash.

Entrées  (dossier sources/) :
  appli_export_*.pdf                    export de l'appli (commandes, sans montant)
  formulaire_point_des_ventes.csv       export du Google Form (montants, frais, dépenses)
  excel_commandes_*.xlsx                suivi manuel des recettes (juillet à septembre)
  releve_flash_*.pdf                    relevé du 24/06 au 10/07

Sorties :
  master.xlsx, commandes.csv, master.json
  ../dashboard-web/master.js            lu par le tableau de bord web

Identification : les clients du formulaire et de l'Excel sont identifiés en interne par
une empreinte (K + 6 caractères). Les numéros de téléphone ne sont écrits en sortie QUE
dans les libellés des « top clients » (graphique et tableau), à la demande du propriétaire ;
le garde-fou de write_outputs refuse tout autre numéro (master.json, commandes.csv, xlsx).

Usage : python3 build_master.py
"""
from __future__ import annotations

import copy
import csv
import datetime as dt
import glob
import hashlib
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pypdf import PdfReader

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "sources"
WEB = ROOT.parent / "dashboard-web"

REF_DATE = "2026-12-05"  # dernière date couverte par le tableau de bord avant la fusion
MOIS_LONG = {
    "2026-06": "Juin", "2026-07": "Juillet", "2026-08": "Août", "2026-09": "Septembre",
    "2026-10": "Octobre", "2026-11": "Novembre", "2026-12": "Décembre",
}


# --------------------------------------------------------------------------- outils
def fr_int(n: float) -> str:
    s = f"{abs(round(n)):,}".replace(",", " ")
    return ("−" if n < 0 else "") + s


def fr_signed(n: float) -> str:
    return ("+" if n > 0 else "") + fr_int(n)


def fr_dec(x: float, nd: int = 2) -> str:
    return f"{x:.{nd}f}".replace(".", ",")


def monday(d: dt.date) -> dt.date:
    return d - dt.timedelta(days=d.weekday())


def normalize_phone(raw: str | None) -> str | None:
    """Renvoie des chiffres seulement (Sénégal à 9 chiffres, ou 229/221 + numéro), sinon None."""
    if not raw:
        return None
    d = re.sub(r"\D", "", str(raw))
    if d.startswith("221") and len(d) == 12:
        d = d[3:]
    if len(d) == 9 and d[0] == "7":
        return d
    if d.startswith("229") and len(d) == 11:
        return d
    if d.startswith("225") and len(d) in (12, 13):  # Côte d'Ivoire
        return d
    if d.startswith("0") and len(d) == 10:  # mobile CI saisi sans indicatif
        return "225" + d
    return None


MANUAL_CLIENT_NAMES = {
    "773274474": "Abé Eliel",
}


def format_phone(phone: str) -> str:
    """77 753 30 48  /  +229 01 23 45 67 (affichage)."""
    if len(phone) == 9:
        return f"{phone[:2]} {phone[2:5]} {phone[5:7]} {phone[7:]}"
    if phone.startswith("225"):
        local = phone[3:]
        return "+225 " + " ".join(local[i:i+2] for i in range(0, len(local), 2))
    return "+229 " + " ".join(phone[3 + i:5 + i] for i in range(0, 8, 2))


def client_id_from_phone(phone: str) -> str:
    return "K" + hashlib.sha1(("sn:" + phone).encode()).hexdigest()[:6]


def slug(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", s.lower()).strip("-")


def pdf_text(path: Path) -> str:
    return "\n".join(p.extract_text() or "" for p in PdfReader(str(path)).pages)


def one(pattern: str) -> Path:
    files = sorted(glob.glob(str(SRC / pattern)))
    if not files:
        sys.exit(f"Source introuvable : sources/{pattern}")
    return Path(files[-1])


# --------------------------------------------------------------------------- 1. appli
def load_app() -> tuple[list[dict], dict]:
    text = pdf_text(one("appli_export_*.pdf"))
    pat = re.compile(
        r"(o-\d+)\s+(\d{4}-\d{2}-\d{2})\s+(C\d+)\s+\S+\s+(Livree|Retournee|Nouvelle)\s+"
        r"(\S+)\s+(a_la_livraison|wave|orange_money)\s+(\d+)\s+(oui|non)"
    )
    seen: dict[str, dict] = {}
    for m in pat.finditer(text):
        ref, date, client, statut, paie, mode, art, parr = m.groups()
        seen[ref] = {
            "commande_id": ref,
            "source": "appli",
            "date": date,
            "heure": "",
            "client_id": client,
            "statut": {"Livree": "livree", "Retournee": "retournee", "Nouvelle": "nouvelle"}[statut],
            "paiement": {"Paye": "paye", "Rembourse": "rembourse"}.get(paie, paie.lower()),
            "mode_paiement": mode,
            "articles": int(art),
            "parrainage": parr,
            "agent": "",
            "montant_fcfa": None,
            "frais_livraison_fcfa": None,
            "depense_livraison_fcfa": None,
            "incident": "",
            "commentaire": "",
        }
    assert len(seen) == 56, f"appli : {len(seen)} commandes lues au lieu de 56"
    meta = {
        "recettes_appli_par_mois": {"2026-07": 68676, "2026-08": 34336, "2026-09": 131016, "2026-10": 288503},
        "produits_par_panier_export": 6.5,
        "panier_export": 10049,
    }
    # contrôle croisé avec le total imprimé dans l'export
    assert "522 531" in text and sum(meta["recettes_appli_par_mois"].values()) == 522531
    return list(seen.values()), meta


# --------------------------------------------------------------------------- 2. formulaire
def load_form() -> list[dict]:
    path = SRC / "formulaire_point_des_ventes.csv"
    rows = []
    with path.open(encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            raw_ts = r["Horodateur"].strip()
            has_time = " " in raw_ts
            ts = dt.datetime.strptime(raw_ts, "%m/%d/%Y %H:%M:%S" if has_time else "%m/%d/%Y")
            phone_raw = r["Téléphone du client (WhatsApp)"].strip()
            phone = normalize_phone(phone_raw)
            assert phone or not phone_raw, f"téléphone illisible ligne {raw_ts}"
            cid = client_id_from_phone(phone) if phone else "N-form-" + ts.strftime("%Y%m%d") + f"-{len(rows) + 1}"
            montant = int(r["Montant total de la commande"])
            frais = int(r["Frais de livraison payé par le client"])
            dep = int(r["Dépense pour livrer"])
            cid_base = "f-" + ts.strftime("%Y%m%d%H%M%S")
            n_same = sum(1 for x in rows if x["commande_id"].startswith(cid_base))
            rows.append({
                "commande_id": cid_base if n_same == 0 else f"{cid_base}-{n_same + 1}",
                "source": "formulaire",
                "date": ts.date().isoformat(),
                "heure": ts.strftime("%H:%M") if has_time else "",
                "client_id": cid,
                "_phone": phone,
                "statut": "livree" if montant > 0 else "refusee",
                "paiement": "paye" if montant > 0 else "non_paye",
                "mode_paiement": r.get("Mode de paiement", "").strip(),
                "articles": None,
                "parrainage": "",
                "agent": r["Nom de l'agent"].strip(),
                "montant_fcfa": montant,
                "frais_livraison_fcfa": frais,
                "depense_livraison_fcfa": dep,
                "incident": r.get("Incident", "").strip(),
                "commentaire": r.get("Commentaire (résumé)", "").strip(),
            })
    assert len(rows) >= 18
    return rows


# --------------------------------------------------------------------------- 3. Excel + flash
FLASH = [  # n, courses, transport, livreur, reçu, marge, client (nom connu au relevé)
    (1, 8662, 0, 0, 9665, 1003, None),
    (2, 3415, 0, 600, 4490, 475, None),
    (3, 1200, 0, 400, 2200, 600, None),
    (4, 11648, 0, 600, 12648, 400, "Tobi"),
    (5, 5000, 0, 0, 6000, 1000, None),
    (6, 2910, 400, 0, 4000, 690, "Astrit M"),
    (7, 18179, 300, 500, 19210, 231, "Fifa Ganlaky"),
    (8, 4625, 0, 0, 4825, 200, "Virgile"),
    (9, 3713, 300, 600, 4750, 137, "Linda Mayou"),
]


def load_excel_lines() -> list[dict]:
    df = pd.read_excel(one("excel_commandes_*.xlsx"), sheet_name="ShopSenegal", header=None)
    month_key = {"juillet": "2026-07", "aout": "2026-08", "août": "2026-08", "septembre": "2026-09"}
    current = None
    out = []
    for i in range(8, len(df)):
        mois, raw, amt = df.iat[i, 2], df.iat[i, 4], df.iat[i, 5]
        if isinstance(mois, str) and mois.strip().lower() in month_key:
            current = month_key[mois.strip().lower()]
        if isinstance(raw, (int, float)) and not pd.isna(raw):
            raw = str(int(raw))  # ligne où seul le numéro est saisi
        if current is None or not isinstance(raw, str) or raw.strip() in ("_", ""):
            continue
        if not isinstance(amt, (int, float)) or pd.isna(amt):
            continue
        s = raw.strip()
        annul = bool(re.search(r"annulation", s, re.I))
        s2 = re.sub(r"\(.*?\)", "", s).strip()
        if "=" in s2:
            name, ph = [x.strip() for x in s2.split("=", 1)]
        else:
            m = re.match(r"^(?P<n>[^\d+]*?)\s*(?P<p>[\d +]{7,})?$", s2)
            name, ph = (m.group("n").strip(), m.group("p")) if m else (s2, None)
        out.append({
            "ligne_excel": i + 1,
            "mois": current,
            "nom": name.title() if name else "",
            "phone": normalize_phone(ph),
            "montant": int(amt),
            "annulation": annul,
        })
    return out


def build_lines(excel: list[dict], form: list[dict]) -> tuple[list[dict], dict[str, dict]]:
    """Lignes de recettes (Excel + relevé flash + total octobre) et table des clients identifiés par téléphone."""
    # carte nom -> téléphone pour rattacher les lignes sans numéro (Mr Aly, Tino, ...)
    name_phone: dict[str, str] = {}
    phone_name: dict[str, str] = {}
    for l in excel:
        if l["phone"] and l["nom"]:
            name_phone.setdefault(l["nom"].lower(), l["phone"])
            phone_name.setdefault(l["phone"], l["nom"])
    for l in excel:
        if not l["phone"] and l["nom"]:
            l["phone"] = name_phone.get(l["nom"].lower())
        if not l["nom"] and l["phone"]:
            l["nom"] = phone_name.get(l["phone"], "")

    clients: dict[str, dict] = {}

    def client_for(phone: str | None, name: str) -> str:
        if phone:
            cid = client_id_from_phone(phone)
        elif name:
            cid = "N-" + slug(name)
        else:
            return ""
        c = clients.setdefault(cid, {"client_id": cid, "type": "tel", "noms": Counter(), "sources": set(), "phone": None})
        if phone:
            c["phone"] = phone
            if phone in MANUAL_CLIENT_NAMES:
                c["noms"][MANUAL_CLIENT_NAMES[phone]] += 1
        if name:
            c["noms"][name] += 1
        return cid

    lines: list[dict] = []

    # relevé flash
    flash_ids: dict[int, str] = {}
    for n, courses, transport, livreur, recu, marge, client in FLASH:
        assert recu - courses - transport - livreur == marge, f"flash {n}"
        flash_ids[n] = client or ""
    assert sum(r[4] for r in FLASH) == 67788 and sum(r[5] for r in FLASH) == 4736

    # Excel : repérage des doublons avec le relevé flash (même client, montant à 50 F près)
    flash_by_first = {c.split()[0].lower(): (n, recu) for n, _, _, _, recu, _, c in FLASH if c}
    for l in excel:
        l["statut"] = "nul" if (l["annulation"] or l["montant"] == 0) else "compte"
        l["flash_n"] = None
        if l["mois"] == "2026-07" and l["statut"] == "compte" and l["nom"]:
            hit = flash_by_first.get(l["nom"].split()[0].lower())
            if hit and abs(hit[1] - l["montant"]) <= 50:
                l["statut"] = "doublon_flash"
                l["flash_n"] = hit[0]

    for l in excel:
        cid = client_for(l["phone"], l["nom"])
        if cid:
            clients[cid]["sources"].add("excel")
        l["client_id"] = cid

    flash_cid = {l["flash_n"]: l["client_id"] for l in excel if l["flash_n"]}
    for n, courses, transport, livreur, recu, marge, client in FLASH:
        cid = flash_cid.get(n, "")
        if cid:
            clients[cid]["sources"].add("flash")
        lines.append({
            "source": "flash", "ligne": f"flash #{n}", "periode": "Juin–juil.", "mois": "2026-06/07",
            "client_id": cid, "nom": client or "", "montant_fcfa": recu, "statut": "compte",
            "note": f"courses {courses}, transport {transport}, livreur {livreur}, marge {marge}",
        })
    period_excel = {"2026-07": "Juin–juil.", "2026-08": "Août", "2026-09": "Sept."}
    for l in excel:
        note = ""
        if l["statut"] == "doublon_flash":
            note = f"déjà au relevé flash (#{l['flash_n']}), non recompté"
        elif l["statut"] == "nul":
            note = "annulation ou montant nul"
        lines.append({
            "source": "excel", "ligne": f"Excel ligne {l['ligne_excel']}", "periode": period_excel[l["mois"]],
            "mois": l["mois"], "client_id": l["client_id"], "nom": l["nom"], "montant_fcfa": l["montant"],
            "statut": l["statut"], "note": note,
        })
    lines.append({
        "source": "excel", "ligne": "Total octobre", "periode": "Oct.", "mois": "2026-10", "client_id": "",
        "nom": "", "montant_fcfa": 288503, "statut": "compte",
        "note": "total du mois saisi à la main ; pas de détail par client",
    })

    # clients du formulaire
    for o in form:
        if o["_phone"]:
            cid = client_for(o["_phone"], "")
            assert cid == o["client_id"]
        else:  # saisie sans numéro : client inconnu, compté à part
            cid = o["client_id"]
            clients.setdefault(cid, {"client_id": cid, "type": "tel", "noms": Counter(), "sources": set(), "phone": None})
        clients[cid]["sources"].add("formulaire")
    return lines, clients


# --------------------------------------------------------------------------- 4. calculs
def build(orders: list[dict], lines: list[dict], tel_clients: dict[str, dict], meta: dict) -> dict:
    orders.sort(key=lambda o: (o["date"], o["heure"], o["commande_id"]))
    for o in orders:
        d = dt.date.fromisoformat(o["date"])
        o["semaine_lundi"] = monday(d).isoformat()
        o["mois"] = d.strftime("%Y-%m")
        if o["montant_fcfa"] is not None:
            o["marge_livraison_fcfa"] = o["frais_livraison_fcfa"] - o["depense_livraison_fcfa"]
        else:
            o["marge_livraison_fcfa"] = None

    app = [o for o in orders if o["source"] == "appli"]
    form = [o for o in orders if o["source"] == "formulaire"]
    livrees = [o for o in orders if o["statut"] == "livree"]
    d0 = min(dt.date.fromisoformat(o["date"]) for o in orders)
    d1 = max(dt.date.fromisoformat(o["date"]) for o in orders)
    jours = (d1 - d0).days + 1

    # mois
    mois_keys = sorted({o["mois"] for o in orders})
    jours_mois = {}
    for k in mois_keys:
        y, m = map(int, k.split("-"))
        first = dt.date(y, m, 1)
        last = (dt.date(y + (m == 12), (m % 12) + 1, 1) - dt.timedelta(days=1))
        jours_mois[k] = (min(last, d1) - max(first, d0)).days + 1

    def label_mois(k: str) -> str:
        if k == mois_keys[-1] and (d1 + dt.timedelta(days=1)).month == d1.month:  # dernier mois incomplet
            return f"{MOIS_LONG[k]} (1–{d1.day})"
        return MOIS_LONG[k]

    mois_labels = [label_mois(k) for k in mois_keys]
    livrees_mois = [sum(1 for o in livrees if o["mois"] == k) for k in mois_keys]
    recues_mois = [sum(1 for o in orders if o["mois"] == k) for k in mois_keys]
    cmd_jour_mois = [round(n / jours_mois[k], 2) for n, k in zip(livrees_mois, mois_keys)]
    clients_actifs = [len({o["client_id"] for o in orders if o["mois"] == k}) for k in mois_keys]
    # Acquisition / rétention sur identité téléphone (Excel + flash + formulaire).
    # L'appli n'a pas de numéros : ses codes C01–C28 sont exclus de ces deux indicateurs.
    actifs_tel: dict[str, set[str]] = {k: set() for k in mois_keys}
    premiere_tel: dict[str, str] = {}

    def mark_tel(cid: str, mois: str) -> None:
        if not cid or not cid.startswith("K"):
            return
        if mois == "2026-06/07":
            mois_list = ["2026-06", "2026-07"]
        else:
            mois_list = [mois]
        for mk in mois_list:
            if mk not in actifs_tel:
                continue
            actifs_tel[mk].add(cid)
            if cid not in premiere_tel or mk < premiere_tel[cid]:
                premiere_tel[cid] = mk

    for o in orders:
        mark_tel(o["client_id"], o["mois"])
    for l in lines:
        if l["statut"] in ("compte", "doublon_flash"):
            mark_tel(l["client_id"], l["mois"])

    actifs_tel_list = [actifs_tel[k] for k in mois_keys]
    acquisition_mois = [sum(1 for cid, m in premiere_tel.items() if m == k) for k in mois_keys]
    clients_actifs_tel = [len(s) for s in actifs_tel_list]
    retention_mois: list[float | None] = []
    for i, actifs in enumerate(actifs_tel_list):
        if i == 0:
            retention_mois.append(None)
            continue
        prev = actifs_tel_list[i - 1]
        if not prev or not actifs:
            # pas assez de clients téléphone identifiés (ex. octobre sans détail Excel)
            retention_mois.append(None)
        else:
            retention_mois.append(round(100 * len(prev & actifs) / len(prev), 1))
    articles_mois = []
    for k in mois_keys:
        a = [o["articles"] for o in livrees if o["mois"] == k and o["articles"] is not None]
        articles_mois.append(round(sum(a) / len(a), 1) if a else None)

    # recettes par période (Excel/flash pour juin–oct., formulaire ensuite)
    form_months = sorted({o["mois"] for o in form})
    last_form_label = f"1–{d1.day} déc." if form_months[-1] == "2026-12" else "Déc."
    periodes = [("Juin–juil.", ["2026-06", "2026-07"]), ("Août", ["2026-08"]), ("Sept.", ["2026-09"]), ("Oct.", ["2026-10"])]
    periodes += [("Nov.", ["2026-11"]), (last_form_label, ["2026-12"])]
    rec_p, liv_p, src_p = [], [], []
    for lab, ks in periodes:
        r_lines = sum(l["montant_fcfa"] for l in lines if l["periode"] == lab and l["statut"] == "compte")
        r_form = sum(o["montant_fcfa"] for o in form if o["mois"] in ks)
        rec_p.append(r_lines + r_form)
        liv_p.append(sum(1 for o in livrees if o["mois"] in ks))
    flash_total = sum(l["montant_fcfa"] for l in lines if l["source"] == "flash")
    excel_juil_nodup = sum(l["montant_fcfa"] for l in lines if l["source"] == "excel" and l["periode"] == "Juin–juil." and l["statut"] == "compte")
    src_p = [
        f"Relevé flash {fr_int(flash_total)} + Excel juillet hors doublons {fr_int(excel_juil_nodup)}",
        "Excel (4 lignes saisies)", "Excel (16 lignes payantes)", "Excel (total du mois)",
        "Formulaire (montant des commandes)", "Formulaire (montant des commandes)",
    ]
    panier_p = [round(r / n) if n else 0 for r, n in zip(rec_p, liv_p)]
    recettes = sum(rec_p)
    recettes_juin_oct = sum(rec_p[:4])
    n_liv = len(livrees)
    panier = recettes / n_liv

    # semaines
    w0 = monday(d0)
    semaines = []
    w = w0
    while w <= d1:
        semaines.append(w)
        w += dt.timedelta(days=7)
    sem_labels = [s.strftime("%d/%m") for s in semaines]
    sem_livrees = [sum(1 for o in livrees if o["semaine_lundi"] == s.isoformat()) for s in semaines]
    # semaines complètes = lundi → dimanche entièrement écoulés ; la dernière peut être en cours
    sem_completes = [i for i, s in enumerate(semaines) if s + dt.timedelta(days=6) <= d1]
    sem_4 = [sem_livrees[i] for i in sem_completes[-4:]]
    moy_4_sem = sum(sem_4) / len(sem_4) if sem_4 else 0
    i_cour = len(semaines) - 1
    sem_cour_en_cours = i_cour not in sem_completes
    jours_cour = (d1 - semaines[i_cour]).days + 1
    i_best = max(range(len(semaines)), key=lambda i: (sem_livrees[i], -i))
    sem_articles = []
    for s in semaines:
        a = [o["articles"] for o in livrees if o["semaine_lundi"] == s.isoformat() and o["articles"] is not None]
        sem_articles.append(round(sum(a) / len(a), 1) if a else None)
    n_app_weeks = sum(1 for s in semaines if s <= max(dt.date.fromisoformat(o["date"]) for o in app))
    app_articles = [o["articles"] for o in app if o["statut"] == "livree"]

    # formulaire
    f_paid = [o for o in form if o["statut"] == "livree"]
    f_montant = sum(o["montant_fcfa"] for o in f_paid)
    f_frais = sum(o["frais_livraison_fcfa"] for o in form)
    f_dep = sum(o["depense_livraison_fcfa"] for o in form)
    f_sem = [s for s in semaines if any(o["semaine_lundi"] == s.isoformat() for o in form)]
    f_sem_panier = []
    for s in f_sem:
        v = [o["montant_fcfa"] for o in f_paid if o["semaine_lundi"] == s.isoformat()]
        f_sem_panier.append(round(sum(v) / len(v)) if v else 0)
    f_by_month = {}
    for k in form_months:
        mo = [o for o in form if o["mois"] == k]
        pa = [o for o in mo if o["statut"] == "livree"]
        days = sorted(dt.date.fromisoformat(o["date"]).day for o in mo)
        f_by_month[k] = {
            "label": (f"{MOIS_LONG[k]} ({days[0]}–{days[-1]})" if k == form_months[0] else f"1–{days[-1]} {MOIS_LONG[k][:3].lower()}." if k == "2026-12" else MOIS_LONG[k]),
            "n": len(pa), "montant": sum(o["montant_fcfa"] for o in pa),
            "frais": sum(o["frais_livraison_fcfa"] for o in mo), "dep": sum(o["depense_livraison_fcfa"] for o in mo),
        }
    agents = {}
    for o in form:
        a = agents.setdefault(o["agent"], {"n": 0, "montant": 0, "dep": 0})
        if o["statut"] == "livree":
            a["n"] += 1
        a["montant"] += o["montant_fcfa"]
        a["dep"] += o["depense_livraison_fcfa"]

    # clients
    by_client = defaultdict(list)
    for o in orders:
        by_client[o["client_id"]].append(o)
    app_codes = sorted({o["client_id"] for o in app})
    app_counts = Counter(o["client_id"] for o in app)
    top_app = sorted(app_counts.items(), key=lambda kv: (-kv[1], kv[0]))[:10]
    recurrents = sum(1 for c, n in app_counts.items() if n >= 2)
    orders_recurrents = sum(n for c, n in app_counts.items() if n >= 2)

    # montants par client (lignes comptées + commandes du formulaire)
    montant_client: dict[str, int] = defaultdict(int)
    achats_client: dict[str, int] = defaultdict(int)
    for l in lines:
        if l["statut"] == "compte" and l["client_id"]:
            montant_client[l["client_id"]] += l["montant_fcfa"]
            achats_client[l["client_id"]] += 1
    for o in f_paid:
        montant_client[o["client_id"]] += o["montant_fcfa"]
        achats_client[o["client_id"]] += 1
    for cid, c in tel_clients.items():
        names = c["noms"]
        if names:
            c["nom"] = sorted(names, key=lambda n: (" " not in n, -names[n], n))[0]
            c["alias"] = ", ".join(n for n in names if n != c["nom"])
        else:
            c["nom"], c["alias"] = "", ""
        c["montant"] = montant_client.get(cid, 0)
        c["achats"] = achats_client.get(cid, 0)
    form_ids = {o["client_id"] for o in form}
    excel_ids = {cid for cid, c in tel_clients.items() if c["sources"] & {"excel", "flash"}}
    nouveaux_form = form_ids - excel_ids
    clients_distincts = len(app_codes) + len(nouveaux_form)

    def label_client(cid: str) -> str:
        c = tel_clients[cid]
        nom = c["nom"] + (f" / {c['alias']}" if c["alias"] else "") if c["nom"] else ""
        if c["phone"]:
            return format_phone(c["phone"]) + (f" · {nom}" if nom else "")
        return (nom + " (sans n°)") if nom else "Client sans numéro"

    top_rec = sorted(((cid, m) for cid, m in montant_client.items() if cid in tel_clients), key=lambda kv: (-kv[1], kv[0]))[:10]
    f_client_stats = defaultdict(lambda: [0, 0])
    for o in f_paid:
        f_client_stats[o["client_id"]][0] += 1
        f_client_stats[o["client_id"]][1] += o["montant_fcfa"]
    top_form = sorted(f_client_stats.items(), key=lambda kv: (-kv[1][1], kv[0]))[:5]
    form_payeurs = len(f_client_stats)
    form_recurrents = sum(1 for v in f_client_stats.values() if v[0] >= 2)

    # habitudes (appli, toutes les commandes reçues)
    def periode_mois(d: int) -> int:
        return 0 if d <= 10 else 1 if d <= 20 else 2
    moment = [0, 0, 0]
    for o in app:
        moment[periode_mois(int(o["date"][8:10]))] += 1
    paiements = Counter(o["mode_paiement"] for o in app)
    parrainage = sum(1 for o in app if o["parrainage"] == "oui")

    stats = {
        "recettes": fr_int(recettes), "panier": fr_int(panier), "cmd_jour": fr_dec(n_liv / jours),
        "cmd_semaine": fr_dec(n_liv / len(semaines)), "cmd_semaine_4": fr_dec(moy_4_sem, 1),
        "cmd_semaine_courante": str(sem_livrees[i_cour]),
        "cmd_semaine_courante_label": (f"Semaine du {sem_labels[i_cour]} (en cours, {jours_cour} j)" if sem_cour_en_cours
                                       else f"Semaine du {sem_labels[i_cour]}"),
        "cmd_semaine_best": str(sem_livrees[i_best]), "cmd_semaine_best_label": f"Meilleure semaine : du {sem_labels[i_best]}",
        "clients": str(clients_distincts), "recues": str(len(orders)),
        "livrees": f"{n_liv} ({round(100 * n_liv / len(orders))} %)",
        "marge_livraison": fr_int(f_frais - f_dep), "fin_de_mois": f"{round(100 * moment[2] / len(app))} %",
        "form_cmd": str(len(f_paid)), "form_montant": fr_int(f_montant), "form_panier": fr_int(f_montant / len(f_paid)),
        "parrainage": str(parrainage), "parrainage_pct": fr_dec(100 * parrainage / len(app), 1) + " %",
        "articles": fr_dec(sum(app_articles) / len(app_articles), 1),
        "quantite_export": fr_dec(meta["produits_par_panier_export"], 1),
    }

    tables = {
        "mensuel": {
            "headers": ["Mois", "Cmd livrées", "Cmd / jour", "Clients actifs", "Articles / cmd (appli)"],
            "rows": [[l, str(n), fr_dec(c), str(a), fr_dec(x, 1) if x else "—"]
                     for l, n, c, a, x in zip(mois_labels, livrees_mois, cmd_jour_mois, clients_actifs, articles_mois)]
                    + [["Total", str(n_liv), fr_dec(n_liv / jours), f"{clients_distincts} (estim.)", fr_dec(sum(app_articles) / len(app_articles), 1)]],
            "tones": [""] * (len(mois_keys) - 2) + ["warn", "warn", "total"],
        },
        "recettes": {
            "headers": ["Période", "Recettes (FCFA)", "Cmd livrées", "Panier moyen", "Source des recettes"],
            "rows": [[(f"Novembre ({min(int(o['date'][8:10]) for o in form if o['mois']=='2026-11')}–{max(int(o['date'][8:10]) for o in form if o['mois']=='2026-11')})" if lab == "Nov." else lab), fr_int(r), str(n), fr_int(p), s]
                     for (lab, _), r, n, p, s in zip(periodes, rec_p, liv_p, panier_p, src_p)]
                    + [["Total", fr_int(recettes), str(n_liv), fr_int(panier), "Recettes encaissées, hors frais de livraison"]],
            "tones": ["warn", "", "", "ok", "", "", "total"],
        },
        "periode_form": {
            "headers": ["Période", "Commandes", "Montant", "Panier moyen", "Frais client", "Dépenses livraison", "Marge livraison"],
            "rows": [[v["label"], str(v["n"]), fr_int(v["montant"]), fr_int(v["montant"] / v["n"]), fr_int(v["frais"]), fr_int(v["dep"]), fr_signed(v["frais"] - v["dep"])]
                     for v in f_by_month.values()]
                    + [["Total", str(len(f_paid)), fr_int(f_montant), fr_int(f_montant / len(f_paid)), fr_int(f_frais), fr_int(f_dep), fr_signed(f_frais - f_dep)]],
            "tones": ["warn", "ok", "total"],
        },
        "agents": {
            "headers": ["Agent", "Commandes", "Montant", "Dépenses livraison"],
            "rows": [[a, str(v["n"]), fr_int(v["montant"]), fr_int(v["dep"])] for a, v in sorted(agents.items())],
            "tones": [],
        },
        "top_form": {
            "headers": ["Client", "Commandes", "Montant (FCFA)"],
            "rows": [[label_client(cid), str(v[0]), fr_int(v[1])] for cid, v in top_form],
            "tones": [],
        },
        "semaines_form": {
            "headers": ["Semaine du", "Commandes livrées", "Montant (FCFA)", "Panier moyen", "vs semaine précédente"],
            "rows": [],
            "tones": [],
        },
        "clients_mois": {
            "headers": ["Mois", "Actifs (tous)", "Actifs (n° tél.)", "Nouveaux (tél.)", "Rétention MoM (tél.)"],
            "rows": [[lab, str(a), str(at), str(n), ("—" if r is None else fr_dec(r, 1) + " %")]
                     for lab, a, at, n, r in zip(mois_labels, clients_actifs, clients_actifs_tel, acquisition_mois, retention_mois)],
            "tones": [""] * (len(mois_keys) - 2) + ["warn", "warn"],
        },
        "flash": {
            "headers": ["N°", "Courses", "Transport", "Livreur", "Reçu", "Marge", "Client"],
            "rows": [[str(n), fr_int(c), fr_int(t) if t else "—", fr_int(lv) if lv else "—", fr_int(r), fr_int(m), cl or "—"] for n, c, t, lv, r, m, cl in FLASH]
                    + [["Total", fr_int(sum(r[1] for r in FLASH)), fr_int(sum(r[2] for r in FLASH)), fr_int(sum(r[3] for r in FLASH)), fr_int(sum(r[4] for r in FLASH)), fr_int(sum(r[5] for r in FLASH)), "—"]],
            "tones": [""] * 9 + ["ok"],
        },
    }

    sem_rows, sem_tones = [], []
    prev_n = None
    for s_ in f_sem:
        sl = [o for o in f_paid if o["semaine_lundi"] == s_.isoformat()]
        n_ = len(sl)
        m_ = sum(o["montant_fcfa"] for o in sl)
        partiel = s_ == semaines[-1] and sem_cour_en_cours
        delta = "—" if prev_n is None else ("semaine en cours" if partiel else ("=" if n_ == prev_n else (f"+{n_ - prev_n}" if n_ > prev_n else f"−{prev_n - n_}")))
        sem_rows.append([s_.strftime("%d/%m") + (" (en cours)" if partiel else ""), str(n_), fr_int(m_), fr_int(m_ / n_) if n_ else "—", delta])
        sem_tones.append("warn" if partiel else "")
        prev_n = n_
    tables["semaines_form"]["rows"] = sem_rows
    tables["semaines_form"]["tones"] = sem_tones

    f_labels = list(f_by_month.values())
    agg = {
        "periode": {"debut": d0.isoformat(), "fin": d1.isoformat(), "jours": jours},
        "kpi": {
            "recettes": recettes, "recettes_juin_oct": recettes_juin_oct, "panier": round(panier),
            "cmd_jour": round(n_liv / jours, 4), "clients": clients_distincts, "recues": len(orders), "livrees": n_liv,
            "marge_livraison": f_frais - f_dep, "fin_de_mois_pct": round(100 * moment[2] / len(app)),
        },
        "stats": stats,
        "tables": tables,
        "mois": {"labels": mois_labels, "livrees": livrees_mois, "recues": recues_mois, "cmd_jour": cmd_jour_mois,
                 "clients_actifs": clients_actifs, "clients_actifs_tel": clients_actifs_tel,
                 "acquisition": acquisition_mois, "retention_pct": retention_mois, "articles": articles_mois},
        "periodes": {"labels": [p[0] for p in periodes], "recettes": rec_p, "panier": panier_p, "livrees": liv_p},
        "semaines": {"labels": sem_labels, "livrees": sem_livrees, "articles_appli": sem_articles[:n_app_weeks],
                     "labels_appli": sem_labels[:n_app_weeks], "moyenne_cmd": round(n_liv / len(semaines), 2),
                     "moyenne_4_dernieres": round(moy_4_sem, 2), "semaine_en_cours": sem_cour_en_cours,
                     "meilleure": {"label": sem_labels[i_best], "cmd": sem_livrees[i_best]},
                     "moyenne_articles": round(sum(app_articles) / len(app_articles), 1)},
        "formulaire": {
            "semaines": [s.strftime("%d/%m") for s in f_sem], "panier_semaine": f_sem_panier,
            "panier_moyen": round(f_montant / len(f_paid)),
            "periodes": [v["label"] for v in f_labels],
            "frais": [v["frais"] for v in f_labels], "depenses": [v["dep"] for v in f_labels],
            "payeurs": form_payeurs, "recurrents": form_recurrents,
        },
        "clients": {
            "top_app": {"labels": [c for c, _ in top_app], "data": [n for _, n in top_app]},
            "top_recettes": {"labels": [label_client(c) for c, _ in top_rec], "data": [m for _, m in top_rec]},
            "fidelite": {"recurrents": recurrents, "uniques": len(app_codes) - recurrents, "cmd_recurrents": orders_recurrents},
            "appli": len(app_codes), "nouveaux_formulaire": len(nouveaux_form),
            "acquisition_mois": acquisition_mois, "retention_pct": retention_mois,
        },
        "habitudes": {"moment": moment, "paiement": {"labels": ["À la livraison", "Wave", "Orange Money"],
                      "data": [paiements["a_la_livraison"], paiements["wave"], paiements["orange_money"]]}},
        "app_n": len(app),
    }
    internal = {
        "orders": orders, "jours": jours, "mois_keys": mois_keys, "n_app_weeks": n_app_weeks, "d1": d1,
        "tel_clients": tel_clients, "montant_client": montant_client, "achats_client": achats_client,
        "f_by_month": f_by_month, "flash_total": flash_total, "excel_juil_nodup": excel_juil_nodup,
        "form_ids": form_ids, "excel_ids": excel_ids, "periodes": periodes, "rec_p": rec_p,
        "app_codes": app_codes, "app_counts": app_counts, "by_client": by_client, "sem_livrees": sem_livrees,
        "sem_articles": sem_articles, "top_rec": top_rec,
    }
    return agg, internal


# --------------------------------------------------------------------------- 5. contrôles
def reconcile(agg: dict, lines: list[dict]) -> list[dict]:
    """Compare la base aux chiffres déjà publiés dans le tableau de bord (avant fusion)."""
    k = agg["kpi"]
    P = agg["periodes"]
    M = agg["mois"]
    S = agg["semaines"]
    old_sem = [0, 3, 5, 2, 0, 3, 0, 0, 2, 1, 3, 2, 2, 1, 13, 0, 4, 3, 4, 7, 2, 4, 2, 4, 5]
    old_art = [0, 4.3, 3.6, 3.0, 0, 8.0, 0, 0, 4.5, 5.0, 5.7, 10.0, 4.0, 1.0, 3.2, 0, 5.2, 2.3, 2.8, 8.1]
    rows = [
        ("Recettes totales (FCFA)", k["recettes"], 726254, ""),
        ("Recettes juin–octobre (FCFA)", k["recettes_juin_oct"], 544923, ""),
        ("Commandes reçues", k["recues"], 74, ""),
        ("Commandes livrées", k["livrees"], 72, ""),
        ("Panier moyen (FCFA)", k["panier"], 10087, ""),
        ("Commandes livrées par jour", round(k["cmd_jour"], 2), 0.43, ""),
        ("Marge de livraison nov.–déc. (FCFA)", k["marge_livraison"], -55, ""),
        ("Recettes par période", P["recettes"], [91068, 34336, 131016, 288503, 91104, 90227], ""),
        ("Panier moyen par période", P["panier"], [7005, 5723, 7279, 16028, 7592, 18045], ""),
        ("Commandes livrées par mois", M["livrees"], [6, 7, 6, 18, 18, 12, 5], ""),
        ("Commandes par jour et par mois", M["cmd_jour"], [0.6, 0.23, 0.19, 0.6, 0.58, 0.4, 1.0], ""),
        ("Clients actifs, juin–octobre", M["clients_actifs"][:5], [7, 7, 4, 11, 11], ""),
        ("Clients actifs, novembre–décembre", M["clients_actifs"][5:], [9, 5],
         "Le tableau de bord ignorait la cliente de la commande refusée du 08/11 ; la base la compte, comme l'appli compte la commande retournée de juin."),
        ("Clients distincts (estimation)", k["clients"], 33,
         "Même raison : la cliente refusée du 08/11 est un 6e nouveau numéro (28 codes appli + 6)."),
        ("Commandes livrées par semaine", S["livrees"], old_sem, ""),
        ("Articles par commande, par semaine (appli)", [x or 0 for x in S["articles_appli"]], old_art, ""),
        ("Moyenne hebdomadaire des commandes", S["moyenne_cmd"], 2.88, ""),
        ("Moment du mois (début, milieu, fin)", agg["habitudes"]["moment"], [13, 5, 38], ""),
        ("Mode de paiement (livraison, Wave, Orange Money)", agg["habitudes"]["paiement"]["data"], [51, 4, 1], ""),
        ("Commandes avec parrainage", agg["stats"]["parrainage"], "7", ""),
        ("Articles par commande (moyenne appli)", agg["stats"]["articles"], "4,7", ""),
        ("Clients récurrents (appli)", agg["clients"]["fidelite"]["recurrents"], 12, ""),
        ("Top 10 clients appli (commandes)", agg["clients"]["top_app"]["data"], [7, 6, 4, 4, 3, 3, 3, 2, 2, 2], ""),
        ("Top 10 clients par recettes", agg["clients"]["top_recettes"]["data"],
         [72726, 56011, 42725, 38138, 31380, 28540, 28101, 12648, 11836, 11275], ""),
        ("Panier par semaine du formulaire", agg["formulaire"]["panier_semaine"], [10622, 5838, 7875, 7689, 18045], ""),
        ("Frais perçus (nov., 1–5 déc.)", agg["formulaire"]["frais"], [12000, 5000], ""),
        ("Dépenses de livraison (nov., 1–5 déc.)", agg["formulaire"]["depenses"], [13155, 3900], ""),
    ]
    out = []
    for name, master, old, why in rows:
        if isinstance(master, list) and isinstance(old, list):
            ok = len(master) == len(old) and all(abs(float(a) - float(b)) < 0.051 for a, b in zip(master, old))
        elif isinstance(master, (int, float)) and isinstance(old, (int, float)):
            ok = abs(master - old) < 0.006
        else:
            ok = str(master) == str(old)
        out.append({"controle": name, "base": master, "tableau_de_bord": old, "statut": "OK" if ok else "ÉCART", "explication": why if not ok else ""})
    return out


QUALITE = [
    ("Trou de données", "Du 1er au 5 novembre : aucune commande dans l'appli (export arrêté au 31/10) ni dans le formulaire (première saisie le 06/11). Les moyennes de novembre sont probablement sous-estimées."),
    ("Montants de l'appli", "L'appli n'enregistre pas le montant de chaque commande : le montant n'existe par commande que pour le formulaire. De juin à octobre, les recettes viennent de l'Excel (par mois, et par client de juillet à septembre) et du relevé flash."),
    ("Juin–juillet", "Recettes regroupées : relevé flash (9 commandes, 67 788 F) + lignes de l'Excel de juillet absentes du relevé (23 280 F). Les 5 commandes communes ne sont comptées qu'une fois. L'export de l'appli indique 68 676 F pour juillet (somme des lignes de l'Excel) : le total consolidé de juin–juillet (91 068 F) est plus élevé de 22 392 F, car 4 commandes du relevé (22 355 F) ne figurent pas dans l'Excel, plus 37 F d'écart sur une commande."),
    ("Excel août et septembre", "Moins de lignes saisies que de commandes dans l'appli (4 contre 6 en août, 16 contre 18 en septembre) : les recettes de ces mois sont probablement sous-estimées."),
    ("Clients", "L'appli identifie les clients par un code anonyme (C01 à C28), le formulaire et l'Excel par un numéro de téléphone (affiché dans les top clients, remplacé ailleurs par une empreinte). Les deux ne sont pas rapprochables. Le total de clients distincts suppose que les clients de l'Excel et ceux du formulaire déjà connus sont parmi les 28 de l'appli."),
    ("Même numéro, deux noms", "« Yvan » (août) et « Sandra Boukem » (septembre, novembre) partagent le même numéro dans l'Excel et sont fusionnés. À séparer s'il s'agit de deux personnes."),
    ("Panier de l'export", "L'appli annonce un panier de 10 049 F sur juillet–octobre ; la base calcule 9 908 F sur juin–octobre (recettes ÷ commandes livrées). Bases de calcul différentes."),
    ("Commande refusée du 08/11", "Montant 0, mais 500 F de transport payés par l'agent : comptés dans les dépenses de livraison (marge de novembre −1 155 F, et non −655 F)."),
    ("Frais de livraison", "Les recettes sont les montants des commandes, hors frais de livraison. Les frais (1 000 F par commande) et les dépenses de livraison sont suivis à part."),
    ("Saisie du 06/12", "Commande de 9 450 F ajoutée à la main (Betty) : heure de saisie et numéro du client non fournis, client compté comme nouveau. Transport de 2 000 F en taxi pour 10 bidons d'eau de 10 L livrés à un domicile éloigné."),
    ("Saisie du 08/12", "Deux commandes Jeff à Thiès Azur (hors centre-ville) : 35 700 F (frais 2 142 F, dépense 2 500 F) pour Abé Eliel, et 9 900 F (frais 1 000 F, dépense 1 800 F) pour un client au +225. Caisse insuffisante sur la 1re : M. Zeus a déposé 15 000 F en OM (renfort de caisse, hors recettes)."),
    ("Saisie du 11/12", "Ligne « 12/11/2026 20:31 » (Betty, 10 990 F) lue comme le 11 décembre, comme toutes les dates du formulaire (mois/jour/année). Cliente très satisfaite ; nouveau numéro."),
    ("Acquisition / rétention", "Calculés sur numéro de téléphone (Excel, relevé flash, formulaire). Nouveau = première apparition de ce numéro. Rétention MoM = part des numéros actifs le mois précédent encore actifs. L'appli n'expose pas les téléphones : ses clients C01–C28 sont exclus. Octobre n'a pas de détail par client dans l'Excel : actifs téléphone = 0, rétention sep.→oct. et oct.→nov. non calculables (—)."),
    ("Heure de saisie", "Les dates du formulaire sont celles de la saisie par l'agent, pas forcément celles de la livraison."),
]


# --------------------------------------------------------------------------- 6. sorties
COLS_ORDERS = [
    ("commande_id", "Commande"), ("source", "Source"), ("date", "Date"), ("heure", "Heure"),
    ("semaine_lundi", "Semaine (lundi)"), ("mois", "Mois"), ("client_id", "Client"), ("statut", "Statut"),
    ("paiement", "Paiement"), ("mode_paiement", "Mode de paiement"), ("articles", "Articles"),
    ("parrainage", "Parrainage"), ("agent", "Agent"), ("montant_fcfa", "Montant (FCFA)"),
    ("frais_livraison_fcfa", "Frais livraison payés (FCFA)"), ("depense_livraison_fcfa", "Dépense livraison (FCFA)"),
    ("marge_livraison_fcfa", "Marge livraison (FCFA)"), ("incident", "Incident"), ("commentaire", "Commentaire"),
]


def style_sheet(ws, widths: dict[int, int] | None = None):
    head = PatternFill("solid", fgColor="1F2937")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = head
        c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    for i, col in enumerate(ws.columns, start=1):
        w = (widths or {}).get(i)
        if not w:
            w = min(60, max(10, max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2))
        ws.column_dimensions[get_column_letter(i)].width = w


def write_outputs(agg: dict, internal: dict, lines: list[dict], checks: list[dict]) -> None:
    orders = internal["orders"]
    tel = internal["tel_clients"]
    clean_orders = [{k: o.get(k) for k, _ in COLS_ORDERS} for o in orders]

    # clients
    client_rows = []
    app_by = defaultdict(list)
    for o in orders:
        if o["source"] == "appli":
            app_by[o["client_id"]].append(o)
    for code in internal["app_codes"]:
        os_ = app_by[code]
        liv = [o for o in os_ if o["statut"] == "livree"]
        client_rows.append({
            "client_id": code, "type": "appli", "nom": "", "alias": "", "sources": "appli",
            "commandes": len(os_), "achats_payes": len(liv), "recettes_connues_fcfa": None,
            "premiere_commande": min(o["date"] for o in os_), "derniere_commande": max(o["date"] for o in os_),
            "recurrent": "oui" if len(liv) >= 2 else "non",
        })
    for cid, c in sorted(tel.items()):
        os_ = [o for o in orders if o["client_id"] == cid]
        client_rows.append({
            "client_id": cid, "type": "tel", "nom": c["nom"], "alias": c["alias"],
            "sources": "+".join(sorted(c["sources"])), "commandes": len(os_), "achats_payes": c["achats"],
            "recettes_connues_fcfa": c["montant"],
            "premiere_commande": min((o["date"] for o in os_), default=""), "derniere_commande": max((o["date"] for o in os_), default=""),
            "recurrent": "oui" if c["achats"] >= 2 else "non",
        })

    # CSV (Excel français : BOM)
    with (ROOT / "commandes.csv").open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow([h for _, h in COLS_ORDERS])
        for o in clean_orders:
            w.writerow(["" if o[k] is None else o[k] for k, _ in COLS_ORDERS])

    # XLSX
    wb = Workbook()
    ws = wb.active
    ws.title = "Lisez-moi"
    readme = [
        ["Shop Sénégal — base unique des commandes et recettes"],
        [f"Période : {agg['periode']['debut']} → {agg['periode']['fin']} ({agg['periode']['jours']} jours)"],
        [""],
        ["Feuilles"],
        ["Commandes", "Une ligne par commande : appli (56, juin–octobre) + formulaire « Point des ventes » (18, novembre–décembre). Aucun doublon : les périodes ne se chevauchent pas."],
        ["Recettes_lignes", "Les montants de juin à octobre (Excel, relevé flash). Le relevé et l'Excel se chevauchent : les doublons sont marqués et exclus du total."],
        ["Mensuel", "Résultats par période et par mois, calculés à partir des feuilles précédentes."],
        ["Hebdo", "Commandes livrées par semaine (du lundi au dimanche)."],
        ["Clients", "Un client par ligne. Codes C01–C28 pour l'appli, K + 6 caractères pour les clients identifiés par téléphone (le numéro n'est affiché que dans les top clients)."],
        ["Controles", "Chaque chiffre publié dans le tableau de bord, comparé à la base."],
        ["Qualite", "Limites connues des données."],
        [""],
        ["Définitions"],
        ["Recettes", "Montants des commandes encaissés, hors frais de livraison."],
        ["Commande livrée", "Statut « livree » : livrée et payée. Retournée (appli) et refusée (formulaire) ne comptent pas comme livrées mais comptent comme reçues."],
        ["Panier moyen", "Recettes ÷ commandes livrées de la même période."],
        ["Clients actifs", "Clients ayant au moins une commande reçue dans le mois."],
        [""],
        ["Mise à jour", "Remplacer le fichier d'export de l'appli (sources/) et ajouter les nouvelles lignes du formulaire à sources/formulaire_point_des_ventes.csv, puis lancer : python3 build_master.py"],
    ]
    for r in readme:
        ws.append(r)
    ws["A1"].font = Font(bold=True, size=14)
    for r in (4, 13):
        ws.cell(row=r, column=1).font = Font(bold=True)
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 120
    for row in ws.iter_rows(min_row=1, max_row=len(readme)):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    ws = wb.create_sheet("Commandes")
    ws.append([h for _, h in COLS_ORDERS])
    for o in clean_orders:
        ws.append([o[k] for k, _ in COLS_ORDERS])
    style_sheet(ws, {19: 70})
    for row in ws.iter_rows(min_row=2):
        for idx in (14, 15, 16, 17):
            row[idx - 1].number_format = "#,##0"

    ws = wb.create_sheet("Recettes_lignes")
    ws.append(["Source", "Référence", "Période", "Client", "Nom", "Montant (FCFA)", "Statut", "Note"])
    for l in lines:
        ws.append([l["source"], l["ligne"], l["periode"], l["client_id"], l["nom"], l["montant_fcfa"], l["statut"], l["note"]])
    style_sheet(ws)
    for row in ws.iter_rows(min_row=2):
        row[5].number_format = "#,##0"

    ws = wb.create_sheet("Mensuel")
    ws.append(["Période", "Recettes (FCFA)", "Commandes livrées", "Panier moyen (FCFA)", "Source"])
    for lab, r, n, p, s in zip(agg["periodes"]["labels"], agg["periodes"]["recettes"], agg["periodes"]["livrees"], agg["periodes"]["panier"], [row[4] for row in agg["tables"]["recettes"]["rows"]]):
        ws.append([lab, r, n, p, s])
    ws.append(["Total", agg["kpi"]["recettes"], agg["kpi"]["livrees"], agg["kpi"]["panier"], ""])
    ws.append([])
    ws.append(["Mois", "Commandes reçues", "Commandes livrées", "Commandes / jour", "Clients actifs", "Articles / commande (appli)"])
    start_row = ws.max_row
    for i, lab in enumerate(agg["mois"]["labels"]):
        ws.append([lab, agg["mois"]["recues"][i], agg["mois"]["livrees"][i], agg["mois"]["cmd_jour"][i], agg["mois"]["clients_actifs"][i], agg["mois"]["articles"][i]])
    style_sheet(ws, {1: 20, 5: 52})
    for c in ws[start_row]:
        c.font = Font(bold=True)
    for row in ws.iter_rows(min_row=2, max_row=8):
        row[1].number_format = "#,##0"
        row[3].number_format = "#,##0"

    ws = wb.create_sheet("Hebdo")
    ws.append(["Semaine (lundi)", "Commandes livrées", "Articles / commande (appli)"])
    for i, lab in enumerate(agg["semaines"]["labels"]):
        art = agg["semaines"]["articles_appli"][i] if i < len(agg["semaines"]["articles_appli"]) else None
        ws.append([lab, agg["semaines"]["livrees"][i], art])
    style_sheet(ws)

    ws = wb.create_sheet("Clients")
    ws.append(["Client", "Type", "Nom connu", "Alias", "Sources", "Commandes", "Achats payés", "Recettes connues (FCFA)", "1re commande", "Dernière commande", "Récurrent"])
    for r in client_rows:
        ws.append([r["client_id"], r["type"], r["nom"], r["alias"], r["sources"], r["commandes"], r["achats_payes"], r["recettes_connues_fcfa"], r["premiere_commande"], r["derniere_commande"], r["recurrent"]])
    style_sheet(ws)
    for row in ws.iter_rows(min_row=2):
        row[7].number_format = "#,##0"

    ws = wb.create_sheet("Controles")
    ws.append(["Contrôle", "Base (données au 05/12)", "Tableau de bord (avant fusion)", "Statut", "Explication"])
    for c in checks:
        ws.append([c["controle"], json.dumps(c["base"], ensure_ascii=False), json.dumps(c["tableau_de_bord"], ensure_ascii=False), c["statut"], c["explication"]])
    style_sheet(ws, {1: 46, 2: 50, 3: 50, 5: 80})
    for row in ws.iter_rows(min_row=2):
        row[3].font = Font(bold=True, color="15803D" if row[3].value == "OK" else "B91C1C")

    ws = wb.create_sheet("Qualite")
    ws.append(["Sujet", "Détail"])
    for a, b in QUALITE:
        ws.append([a, b])
    style_sheet(ws, {1: 28, 2: 140})
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    wb.save(ROOT / "master.xlsx")

    payload = {
        "genere_le": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "agg": agg,
        "controles": checks,
        "qualite": [{"sujet": a, "detail": b} for a, b in QUALITE],
        "commandes": clean_orders,
        "recettes_lignes": lines,
        "clients": client_rows,
        "flash": [dict(zip(["n", "courses", "transport", "livreur", "recu", "marge", "client"], r)) for r in FLASH],
    }
    text = json.dumps(payload, ensure_ascii=False, indent=1)
    (ROOT / "master.json").write_text(text, encoding="utf-8")
    WEB.mkdir(exist_ok=True)
    slim = dict(payload)
    (WEB / "master.js").write_text("window.MASTER = " + json.dumps(slim, ensure_ascii=False) + ";\n", encoding="utf-8")

    # garde-fou : un numéro n'est autorisé que dans les libellés des « top clients »
    phone_re = re.compile(r"(?<!\d)(?:7[0-9]{8}|22[19][0-9]{8,9})(?!\d)|(?<!\d)7\d \d{3} \d{2} \d{2}(?!\d)|\+229 (?:\d{2} ){3}\d{2}|\+225 (?:\d{2} ){4}\d{2}")
    allowed = sorted({l for l in agg["clients"]["top_recettes"]["labels"]} | {r[0] for r in agg["tables"]["top_form"]["rows"]}, key=len, reverse=True)
    blobs = [text, (ROOT / "commandes.csv").read_text(encoding="utf-8-sig")]
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            blobs.append(" ".join(str(v) for v in row if v is not None))
    for lab in allowed:
        blobs = [b.replace(lab, "[TOP]") for b in blobs]
    leaks = [m.group(0)[:3] + "…" for b in blobs for m in phone_re.finditer(b)]
    assert not leaks, f"numéro de téléphone détecté en sortie : {leaks[:3]}"


def main() -> None:
    app, meta = load_app()
    form = load_form()
    excel = load_excel_lines()
    lines, tel_clients = build_lines(excel, form)
    ledger = sum(l["montant_fcfa"] for l in lines if l["statut"] == "compte")
    assert ledger == 544923, f"recettes juin–octobre : {ledger}"
    orders = app + form
    agg, internal = build(orders, lines, tel_clients, meta)
    # Contrôles : on rejoue le calcul sur les données au 05/12 (celles du tableau de bord d'origine)
    ref_orders = [copy.deepcopy(o) for o in orders if o["date"] <= REF_DATE]
    agg_ref, _ = build(ref_orders, lines, copy.deepcopy(tel_clients), meta)
    checks = reconcile(agg_ref, lines)
    write_outputs(agg, internal, lines, checks)

    k = agg["kpi"]
    print(f"Commandes : {len(orders)} ({len(app)} appli + {len(form)} formulaire) · livrées {k['livrees']}")
    print(f"Recettes : {fr_int(k['recettes'])} F · panier {fr_int(k['panier'])} F · {agg['stats']['cmd_jour']} cmd/jour · clients ≈ {k['clients']}")
    ko = [c for c in checks if c["statut"] != "OK"]
    print(f"Contrôles : {len(checks) - len(ko)}/{len(checks)} identiques au tableau de bord")
    for c in ko:
        print(f"  ÉCART — {c['controle']} : base {c['base']} / tableau de bord {c['tableau_de_bord']}")
    print("Écrit : master.xlsx, commandes.csv, master.json, ../dashboard-web/master.js")


if __name__ == "__main__":
    main()
