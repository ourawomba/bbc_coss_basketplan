#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Basketplan Collector
====================
Collecte les matchs d'un club depuis basketplan.ch (export Excel officiel
par équipe : https://www.basketplan.ch/exportTeamGames.do?teamId=...),
les stocke dans une base SQLite locale, génère le résumé hebdomadaire
(semaine lundi -> dimanche) et prépare la future synchronisation WordPress.

Historique des versions (aussi visible via : --version) :
    v0.8  commande sync : envoie à WordPress (POST /wp-json/bbc/v1/matches,
          auth Application Passwords) les matchs modifiés depuis la dernière
          synchronisation (curseur persistant sur updated_at, table sync_state)
    v0.7  notification optionnelle après chaque collecte : rapport détaillé
          (matchs lus/nouveaux/mis à jour/inchangés, erreurs, champs modifiés
          avec ancienne -> nouvelle valeur) écrit dans out/collect_report.html
          et envoyé par e-mail si « notify.enabled » est vrai ou avec
          « collect --notify » ; envoi réutilise le SMTP de « email »
    v0.6  l'export téléchargé sans navigateur est en ALLEMAND (« Körbe
          (Resultat) » = score, « Punkte (für Rangliste) » = points de
          classement) : mappage allemand corrigé (le score se prend dans
          « Körbe », jamais dans « Punkte »/« Rangliste »), colonnes
          « Meisterschaft » et « SpielNr. » reconnues, suffixe « (-) »
          retiré des noms de salles
    v0.5  colonnes du vrai export Basketplan (« recevante », « Paniers (le
          résultat) » en deux colonnes, forfaits), score composé automatiquement,
          statut dérivé du score/de la date, affichage « score non saisi »
    v0.4  lecteur .xls binaire intégré (Excel 97-2003 : conteneur OLE2 + BIFF8),
          détection automatique de la ligne d'en-têtes (lignes de titre ignorées)
    v0.3  détection du format réel (xlsx / CSV / HTML / .xls 97-2003),
          correctif CSV fins de ligne Windows, diagnostic intégré à dump
    v0.2  commande probe (test des endpoints de niveau club)
    v0.1  version initiale : collecte, SQLite, week, email, dump, status

Commandes :
    collect                          télécharge les exports de toutes les équipes configurées
    collect --from-file F --team "N" importe un export Excel local (test / offline)
    collect --notify                 force l'envoi du rapport de collecte par e-mail
    week                             affiche les matchs de la semaine en cours (tout le club)
    sync                             pousse vers WordPress les matchs modifiés depuis la
                                     dernière synchronisation (section « wordpress » de la config)
    email                            génère le résumé hebdo (résultats de la semaine
                                     écoulée + matchs à venir) dans out/weekly_email.html
    email --send                     génère ET envoie via SMTP (Brevo, Mailgun, hébergeur...)
    dump <teamId>                    télécharge l'export brut et affiche ses colonnes (diagnostic)
    status                           statistiques de la base
    probe <clubId>                   teste s'il existe un export global du club (diagnostic)

100 % bibliothèque standard Python : aucun paquet à installer.
"""

import argparse
import base64
import csv
import hashlib
import io
import json
import logging
import re
import smtplib
import sqlite3
import struct
import sys
import time
import urllib.error
import urllib.request
import zipfile
from datetime import date, datetime, time as dtime, timedelta
from email.message import EmailMessage
from html import escape as html_escape
from pathlib import Path
from xml.etree import ElementTree as ET

# --------------------------------------------------------------------------
# Version
# --------------------------------------------------------------------------

VERSION = "0.8"

# --------------------------------------------------------------------------
# Journalisation
# --------------------------------------------------------------------------

log = logging.getLogger("basketplan")


def setup_logging(base_dir: Path) -> None:
    log_dir = base_dir / "logs"
    log_dir.mkdir(parents=True, exist_ok=True)
    fmt = logging.Formatter("%(asctime)s - %(levelname)s - %(message)s")
    fh = logging.FileHandler(log_dir / "collector.log", encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler()
    sh.setFormatter(fmt)
    log.addHandler(fh)
    log.addHandler(sh)
    log.setLevel(logging.INFO)


# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------

DEFAULT_CONFIG = {
    "club_name": "Mon Club",
    "database": "basketplan.db",
    "request": {
        "delay_seconds": 3,
        "timeout_seconds": 30,
        "user_agent": "BasketplanCollector/0.1 (club newsletter; contact: contact@monclub.ch)"
    },
    "teams": {
        "Exemple U17": {"id": "358"},
        "Exemple Seniors 1": {"id": "359"}
    },
    "email": {
        "enabled": False,
        "from": "newsletter@monclub.ch",
        "recipients": [],
        "reply_to": None,
        "smtp": {
            "host": "smtp-relay.brevo.com",
            "port": 587,
            "user": "",
            "password": "",
            "starttls": True
        }
    },
    "notify": {
        "enabled": False,
        "recipients": []
    },
    "wordpress": {
        "enabled": False,
        "site_url": "https://www.monclub.ch",
        "username": "",
        "application_password": ""
    }
}


def load_config(path: Path) -> dict:
    if not path.exists():
        path.write_text(json.dumps(DEFAULT_CONFIG, indent=2, ensure_ascii=False), encoding="utf-8")
        log.info("Configuration créée : %s (à compléter avec vos équipes)", path)
        return json.loads(json.dumps(DEFAULT_CONFIG))
    with open(path, encoding="utf-8") as f:
        cfg = json.load(f)
    for key, val in DEFAULT_CONFIG.items():
        cfg.setdefault(key, json.loads(json.dumps(val)))
    return cfg


# --------------------------------------------------------------------------
# Lecture de fichiers Excel (.xlsx) et CSV - bibliothèque standard uniquement
# --------------------------------------------------------------------------

def _local(tag: str) -> str:
    """Nom local d'un tag XML, sans namespace."""
    return tag.rsplit('}', 1)[-1]


def _col_index(ref: str):
    """'B7' -> 1 (index 0 de la colonne B), None si référence absente."""
    m = re.match(r"([A-Z]+)", ref or "")
    if not m:
        return None
    idx = 0
    for ch in m.group(1):
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def _load_shared_strings(z: zipfile.ZipFile) -> list:
    try:
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    out = []
    for si in root:
        if _local(si.tag) != "si":
            continue
        out.append("".join(t.text or "" for t in si.iter() if _local(t.tag) == "t"))
    return out


def _is_temporal_format(num_fmt_id: str, fmt: str) -> bool:
    if num_fmt_id in {"14", "15", "16", "17", "18", "19", "20", "21", "22",
                      "45", "46", "47"}:
        return True  # formats date/heure intégrés d'Excel
    if not fmt:
        return False
    return any(tok in fmt for tok in ("Y", "J", "D", "T", "H", "M"))


def _load_temporal_styles(z: zipfile.ZipFile) -> set:
    """IDs de style (attribut s des cellules) correspondant à un format date/heure."""
    try:
        root = ET.fromstring(z.read("xl/styles.xml"))
    except KeyError:
        return set()
    custom = {}
    for el in root.iter():
        if _local(el.tag) == "numFmt":
            custom[el.get("numFmtId")] = (el.get("formatCode") or "").upper()
    styles = set()
    for el in root.iter():
        if _local(el.tag) != "cellXfs":
            continue
        for i, xf in enumerate(el):
            if _is_temporal_format(xf.get("numFmtId") or "",
                                   custom.get(xf.get("numFmtId"), "")):
                styles.add(i)
    return styles


def _find_sheet_path(z: zipfile.ZipFile) -> str:
    """Chemin de la première feuille, via les relations du classeur."""
    try:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid = None
        for el in wb.iter():
            if _local(el.tag) == "sheet":
                for k, v in el.attrib.items():
                    if k.endswith("}id"):
                        rid = v
                break
        if rid:
            for rel in rels.iter():
                if _local(rel.tag) == "Relationship" and rel.get("Id") == rid:
                    target = rel.get("Target", "")
                    return target.lstrip("/") if target.startswith("/") \
                        else "xl/" + target.lstrip("/")
    except KeyError:
        pass
    sheets = sorted(n for n in z.namelist()
                    if re.match(r"xl/worksheets/sheet\d*\.xml$", n))
    if sheets:
        return sheets[0]
    raise ValueError("Aucune feuille trouvée dans le fichier xlsx")


def _serial_to_temporal(serial: float):
    """Numéro de série Excel -> date, datetime ou time (fraction de journée)."""
    days = int(serial)
    frac = serial - days
    d = date(1899, 12, 30) + timedelta(days=days)
    if days == 0:
        total = int(round(frac * 86400))
        return dtime(total // 3600, (total % 3600) // 60, total % 60)
    if frac > 0:
        total = int(round(frac * 86400))
        return datetime.combine(d, dtime(total // 3600, (total % 3600) // 60, total % 60))
    return d


def _cell_value(cell, shared: list, temporal_styles: set):
    t = cell.get("t")
    v_text = None
    for child in cell:
        if _local(child.tag) == "v":
            v_text = child.text
    if t == "inlineStr":
        return "".join(x.text or "" for x in cell.iter() if _local(x.tag) == "t")
    if t == "s" and v_text is not None:
        i = int(v_text)
        return shared[i] if 0 <= i < len(shared) else ""
    if t == "b":
        return v_text == "1"
    if v_text is None or v_text == "":
        return None
    try:
        num = float(v_text)
    except ValueError:
        return v_text
    style = cell.get("s")
    if style is not None and int(style) in temporal_styles:
        return _serial_to_temporal(num)
    return num


def read_xlsx(data: bytes):
    """Lit un .xlsx et retourne (en-têtes, lignes) où chaque ligne est une liste."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        shared = _load_shared_strings(z)
        temporal = _load_temporal_styles(z)
        sheet_path = _find_sheet_path(z)
        root = ET.fromstring(z.read(sheet_path))
    lines = []
    for row_el in root.iter():
        if _local(row_el.tag) != "row":
            continue
        cells = {}
        for c in row_el:
            if _local(c.tag) != "c":
                continue
            idx = _col_index(c.get("r"))
            if idx is not None:
                cells[idx] = _cell_value(c, shared, temporal)
        if not cells:
            continue
        width = max(cells) + 1
        lines.append([cells.get(i) for i in range(width)])
    if not lines:
        raise ValueError("Fichier xlsx vide.")
    headers = [("" if h is None else str(h)).strip() for h in lines[0]]
    return headers, lines[1:]


def read_csv_bytes(data: bytes):
    for enc in ("utf-8-sig", "latin-1"):
        try:
            text = data.decode(enc)
        except UnicodeDecodeError:
            continue
        lines = text.splitlines()
        sample = lines[0] if lines else ""
        delim = ";" if sample.count(";") > sample.count(",") else ","
        if sample.count("\t") > sample.count(delim):
            delim = "\t"
        rows = [r for r in csv.reader(io.StringIO(text, newline=""),
                                      delimiter=delim) if r]
        if not rows:
            raise ValueError("Fichier CSV vide.")
        return [str(h).strip() for h in rows[0]], rows[1:]
    raise ValueError("Encodage du fichier non reconnu.")


# --------------------------------------------------------------------------
# Lecture des fichiers .xls binaires (Excel 97-2003 : conteneur OLE2 + BIFF8)
# --------------------------------------------------------------------------

_OLE_END = 0xFFFFFFFE   # fin de chaîne dans les tables d'allocation
_OLE_FREE = 0xFFFFFFFF  # secteur inutilisé


def _u16(b: bytes, off: int) -> int:
    return b[off] | (b[off + 1] << 8)


def _u32(b: bytes, off: int) -> int:
    return b[off] | (b[off + 1] << 8) | (b[off + 2] << 16) | (b[off + 3] << 24)


def _ole_sector(data: bytes, n: int, sect_size: int) -> bytes:
    """Secteur n d'un conteneur OLE2 (le secteur 0 commence à l'octet 512)."""
    off = (n + 1) * sect_size
    chunk = data[off:off + sect_size]
    if len(chunk) < sect_size:
        chunk += b"\x00" * (sect_size - len(chunk))
    return chunk


def _ole_chain(fat: list, start: int) -> list:
    """Suite des secteurs d'une chaîne, jusqu'à la marque de fin."""
    out, s, seen = [], start, set()
    while s < _OLE_END and s not in seen:
        seen.add(s)
        out.append(s)
        s = fat[s] if s < len(fat) else _OLE_END
    return out


def _ole_workbook_stream(data: bytes) -> bytes:
    """Extrait le flux « Workbook » (ou « Book ») d'un conteneur OLE2."""
    sect_size = 1 << _u16(data, 0x1E)
    mini_size = 1 << _u16(data, 0x20)
    dir_start = _u32(data, 0x30)
    cutoff = _u32(data, 0x38)
    minifat_start = _u32(data, 0x3C)
    difat_start = _u32(data, 0x44)
    n_difat = _u32(data, 0x48)

    # Secteurs FAT : 109 entrées dans l'en-tête (à 0x4C) + secteurs DIFAT
    fat_sects = [v for i in range(109)
                 if (v := _u32(data, 0x4C + 4 * i)) < _OLE_FREE]
    sec = difat_start
    for _ in range(n_difat):
        d = _ole_sector(data, sec, sect_size)
        fat_sects += [v for i in range(sect_size // 4 - 1)
                      if (v := _u32(d, 4 * i)) < _OLE_FREE]
        sec = _u32(d, sect_size - 4)
    fat = []
    for s in fat_sects:
        d = _ole_sector(data, s, sect_size)
        fat += [_u32(d, i) for i in range(0, sect_size, 4)]

    # Répertoire : recherche du flux Workbook / Book et de l'entrée racine
    dirdata = b"".join(_ole_sector(data, s, sect_size)
                       for s in _ole_chain(fat, dir_start))
    entry, root = None, None
    for off in range(0, len(dirdata) - 127, 128):
        e = dirdata[off:off + 128]
        nlen = _u16(e, 64)
        name = e[:max(0, nlen - 2)].decode("utf-16-le", errors="replace")
        typ, start, size = e[66], _u32(e, 116), _u32(e, 120)
        if typ == 5 and root is None:
            root = (start, size)
        if typ == 2 and name.lower() in ("workbook", "book") and entry is None:
            entry = (start, size)
    if entry is None:
        raise ValueError(".xls : flux « Workbook » introuvable dans le conteneur.")
    start, size = entry

    if size >= cutoff or root is None:
        # grand flux : secteurs normaux
        buf = b"".join(_ole_sector(data, s, sect_size)
                       for s in _ole_chain(fat, start))
    else:
        # petit flux : mini-secteurs de 64 octets dans le mini stream
        mini_stream = b"".join(_ole_sector(data, s, sect_size)
                              for s in _ole_chain(fat, root[0]))
        minifat = []
        for s in _ole_chain(fat, minifat_start):
            d = _ole_sector(data, s, sect_size)
            minifat += [_u32(d, i) for i in range(0, sect_size, 4)]
        chunks, s, seen = [], start, set()
        while s < _OLE_END and s not in seen:
            seen.add(s)
            chunks.append(mini_stream[s * mini_size:(s + 1) * mini_size])
            s = minifat[s] if s < len(minifat) else _OLE_END
        buf = b"".join(chunks)
    return buf[:size] if size else buf


class _Chunks:
    """Curseur sur la charge utile d'un enregistrement + ses CONTINUE."""

    def __init__(self, chunks: list):
        self.chunks = chunks
        self.ci = 0
        self.pos = 0

    def read(self, n: int) -> bytes:
        d = self.chunks[self.ci]
        if self.pos + n > len(d):
            raise ValueError("SST tronqué")
        b = d[self.pos:self.pos + n]
        self.pos += n
        return b

    def left(self) -> int:
        return len(self.chunks[self.ci]) - self.pos

    def next(self) -> None:
        self.ci += 1
        self.pos = 0
        if self.ci >= len(self.chunks):
            raise ValueError("SST : CONTINUE manquant")


def _parse_sst(chunks: list) -> list:
    """Table de chaînes partagées (SST + CONTINUE) -> liste de chaînes."""
    strings = []
    if not chunks or len(chunks[0]) < 8:
        return strings
    cur = _Chunks(chunks)
    cur.pos = 8
    unique = _u32(chunks[0], 4)
    for _ in range(unique):
        cch = _u16(cur.read(2), 0)
        flags = cur.read(1)[0]
        rich, ext = flags & 0x08, flags & 0x04
        c_run = _u16(cur.read(2), 0) if rich else 0
        cb_ext = _u32(cur.read(4), 0) if ext else 0
        high = flags & 0x01
        parts, remaining = [], cch
        while remaining > 0:
            if cur.left() == 0:
                cur.next()
                high = cur.read(1)[0] & 0x01  # nouveau drapeau par CONTINUE
            width = 2 if high else 1
            n = min(remaining, cur.left() // width)
            if n == 0:
                cur.next()
                high = cur.read(1)[0] & 0x01
                continue
            raw = cur.read(n * width)
            parts.append(raw.decode("utf-16-le", errors="replace") if width == 2
                         else raw.decode("latin-1"))
            remaining -= n
        for skip_len in (c_run * 4, cb_ext):  # style / phonétique : ignorés
            while skip_len > 0:
                if cur.left() == 0:
                    cur.next()
                    continue
                take = min(skip_len, cur.left())
                cur.read(take)
                skip_len -= take
        strings.append("".join(parts))
    return strings


def _biff_short_string(payload: bytes, off: int) -> str:
    """XLUnicodeStringNoContinue (utilisé par FORMAT, BOUNDSHEET, LABEL)."""
    if len(payload) < off + 3:
        return ""
    cch = _u16(payload, off)
    flags = payload[off + 2]
    width = 2 if flags & 0x01 else 1
    raw = payload[off + 3:off + 3 + cch * width]
    return raw.decode("utf-16-le", errors="replace") if width == 2 \
        else raw.decode("latin-1")


def _biff_rk(raw4: bytes) -> float:
    """Décode une valeur RK (entier 30 bits ou double tronqué)."""
    raw = _u32(raw4, 0)
    cent = raw & 0x01
    if raw & 0x02:  # double IEEE dont les 2 bits de poids faible sont à 0
        val = struct.unpack("<d", struct.pack("<II", raw & 0xFFFFFFFC, 0))[0]
    else:           # entier signé sur 30 bits
        v = (raw & 0xFFFFFFFC) >> 2
        if v >= (1 << 29):
            v -= (1 << 30)
        val = float(v)
    return val / 100.0 if cent else val


def _biff_temporal(xfi, xf_fmt: list, formats: dict) -> bool:
    """Vrai si le format de nombre associé à la cellule est date/heure."""
    if xfi is None or xfi >= len(xf_fmt):
        return False
    ifmt = xf_fmt[xfi]
    return _is_temporal_format(str(ifmt), formats.get(ifmt, ""))


def _biff_value(val: float, xfi, xf_fmt: list, formats: dict):
    return _serial_to_temporal(val) if _biff_temporal(xfi, xf_fmt, formats) else val


def read_xls(data: bytes):
    """Lit un .xls binaire (Excel 97-2003). Retourne (en-têtes, lignes)."""
    buf = _ole_workbook_stream(data)
    if len(buf) < 4 or _u16(buf, 0) != 0x0809:
        raise ValueError(".xls : en-tête BIFF inattendu.")
    if _u16(buf, 4) != 0x0600:
        raise ValueError(".xls : seule la version BIFF8 (Excel 97-2003) est gérée.")
    end = len(buf)
    formats, xf_fmt, sst, sheets = {}, [], [], []
    pos = 0
    while pos + 4 <= end:  # partie globale du classeur
        rc = _u16(buf, pos)
        ln = _u16(buf, pos + 2)
        payload = buf[pos + 4:pos + 4 + ln]
        pos += 4 + ln
        if rc == 0x041E:  # FORMAT : format de nombre personnalisé
            ifmt = _u16(payload, 0)
            formats[ifmt] = _biff_short_string(payload, 2)
        elif rc == 0x00E0:  # XF : format de nombre par index de style
            xf_fmt.append(_u16(payload, 0) if len(payload) >= 2 else 0)
        elif rc == 0x0085 and len(payload) >= 6 and payload[5] in (0x00, 0x01):
            sheets.append(_u32(payload, 0))  # BOUNDSHEET : position du flux
        elif rc == 0x00FC:  # SST + CONTINUE
            chunks = [payload]
            while pos + 4 <= end and _u16(buf, pos) == 0x003C:
                cln = _u16(buf, pos + 2)
                chunks.append(buf[pos + 4:pos + 4 + cln])
                pos += 4 + cln
            sst = _parse_sst(chunks)
        elif rc == 0x000A:  # EOF de la partie globale
            break
    if not sheets:
        raise ValueError(".xls : aucune feuille de calcul trouvée.")
    pos = sheets[0]
    grid = {}
    while pos + 4 <= end:  # première feuille
        rc = _u16(buf, pos)
        ln = _u16(buf, pos + 2)
        payload = buf[pos + 4:pos + 4 + ln]
        pos += 4 + ln
        if rc == 0x000A:
            break
        if rc == 0x00FD and len(payload) >= 8:  # LABELSST : texte
            row, col, s = _u16(payload, 0), _u16(payload, 2), _u16(payload, 6)
            grid[(row, col)] = sst[s] if s < len(sst) else ""
        elif rc == 0x0203 and len(payload) >= 14:  # NUMBER
            row, col, xfi = _u16(payload, 0), _u16(payload, 2), _u16(payload, 4)
            grid[(row, col)] = _biff_value(
                struct.unpack("<d", payload[6:14])[0], xfi, xf_fmt, formats)
        elif rc == 0x027E and len(payload) >= 10:  # RK
            row, col, xfi = _u16(payload, 0), _u16(payload, 2), _u16(payload, 4)
            grid[(row, col)] = _biff_value(
                _biff_rk(payload[6:10]), xfi, xf_fmt, formats)
        elif rc == 0x00BD and ln >= 6:  # MULRK : plusieurs RK consécutifs
            row, first = _u16(payload, 0), _u16(payload, 2)
            for i in range((ln - 6) // 6):
                xfi = _u16(payload, 4 + i * 6)
                grid[(row, first + i)] = _biff_value(
                    _biff_rk(payload[6 + i * 6:10 + i * 6]), xfi, xf_fmt, formats)
    if not grid:
        raise ValueError(".xls : feuille vide.")
    max_row = max(r for r, _ in grid)
    max_col = max(c for _, c in grid)
    lines = [[grid.get((r, c)) for c in range(max_col + 1)]
             for r in range(max_row + 1)]
    lines = [l for l in lines if any(v not in (None, "") for v in l)]
    return [("" if h is None else str(h)).strip() for h in lines[0]], lines[1:]


def _detect_header_row(lines: list):
    """Ignore les lignes de titre éventuelles : la vraie ligne d'en-têtes est
    celle qui contient les colonnes date + équipes. Retourne (en-têtes, lignes)."""
    best, best_score = 0, 0
    for i, line in enumerate(lines[:10]):
        cleaned = [("" if h is None else str(h)).strip() for h in line]
        mapped = map_columns(cleaned)
        if "date" in mapped and "home" in mapped and "away" in mapped:
            return cleaned, lines[i + 1:]
        if len(mapped) > best_score:
            best, best_score = i, len(mapped)
    cleaned = [("" if h is None else str(h)).strip() for h in lines[best]]
    return cleaned, lines[best + 1:]


def read_table(data: bytes = None, path: str = None):
    """Retourne (en-têtes, lignes) depuis des octets .xlsx/.xls/.csv ou un
    fichier. Détecte le format réel, rejette proprement l'HTML et ignore
    les lignes de titre au-dessus des en-têtes."""
    if path is not None:
        data = Path(path).read_bytes()
    if data[:2] == b"PK":
        headers, lines = read_xlsx(data)
    elif data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        headers, lines = read_xls(data)
    elif data[:2] == b"\x1f\x8b":
        raise ValueError("Contenu compressé gzip détecté (inattendu). "
                         "Transmettez le fichier téléchargé pour diagnostic.")
    elif data[:512].lstrip()[:1] == b"<" or b"<html" in data[:512].lower():
        raise ValueError(
            "Basketplan a renvoyé une page HTML au lieu de l'export. Ouvrez la "
            "même URL dans un navigateur pour vérifier ce que le site renvoie.")
    else:
        headers, lines = read_csv_bytes(data)
    return _detect_header_row([headers] + lines)


# --------------------------------------------------------------------------
# Normalisation des matchs
# --------------------------------------------------------------------------

# Candidats de noms de colonnes (français / allemand / anglais), en minuscules.
# Une chaîne doit correspondre exactement à l'en-tête normalisé ; un tuple
# signifie que TOUS les mots-clés doivent apparaître dans le même en-tête.
# NB : sans session navigateur, Basketplan renvoie l'export en ALLEMAND ;
# « Körbe (Resultat) » = le score, « Punkte (für Rangliste) » = les points
# de classement FIBA (2 = victoire, 1 = défaite). Le score ne doit donc
# JAMAIS être lu dans une colonne « Punkte »/« Rangliste ».
COLUMN_CANDIDATES = {
    "game_no": ["nr", "nummer", "no", "no mat", "spiel nr", "spielnr",
                "game id", "numero"],
    "date": ["datum", "date", "spieltag"],
    "time": ["zeit", "beginn", "uhrzeit", "heure", "time", "begin"],
    "home": ["heim", "heimmannschaft", "home", "recevante", "club recevant",
             "recevant", "domicile", "equipe a", "team a"],
    "away": ["gast", "gastmannschaft", "away", "visiteur", "club visiteur",
             "visiteuse", "exterieur", "equipe b", "team b"],
    "league": ["liga", "league", "ligue", "championnat", "meisterschaft"],
    "round": ["runde", "round", "ronde", "tour", "phase"],
    "hall": ["halle", "hall", "salle", "gymnase", "lieu"],
    "result": ["resultat", "result", "ergebnis", "score"],
    "score_home": [("paniers", "recevante"), ("körbe", "heim"),
                   ("körbe", "home"), ("resultat", "recevante"),
                   ("resultat", "domicile"), ("resultat", "heim"),
                   ("punkte", "heim"), ("score", "domicile"),
                   ("score", "home"), ("resultat", "equipe a"),
                   ("score", "equipe a")],
    "score_away": [("paniers", "visiteur"), ("körbe", "gast"),
                   ("körbe", "away"), ("resultat", "visiteur"),
                   ("resultat", "visiteuse"), ("resultat", "gast"),
                   ("punkte", "gast"), ("score", "exterieur"),
                   ("score", "away"), ("resultat", "equipe b"),
                   ("score", "equipe b")],
    "forfait": ["forfaits", "forfait", "forfeit"],
}

# Un en-tête contenant l'un de ces mots n'est jamais une colonne de score ni
# de résultat : ce sont les points de classement FIBA (ex. « Punkte (für
# Rangliste) Heimmannschaft », « Points (pour classement) Équipe recevante »).
_NOT_SCORE = ("rangliste", "classement", "ranking")


def normalize_header(h) -> str:
    """Normalise un en-tête : minuscules, espaces uniques, points finaux retirés."""
    return " ".join(str(h).strip().lower().split()).rstrip(".")


def map_columns(headers: list) -> dict:
    """Retourne {colonne canonique -> en-tête réel reconnu}."""
    normalized = {normalize_header(h): h for h in headers}
    mapping = {}
    for canon, candidates in COLUMN_CANDIDATES.items():
        exclude = _NOT_SCORE if canon in ("result", "score_home", "score_away") \
            else ()
        for cand in candidates:
            if isinstance(cand, tuple):  # mots-clés à trouver dans l'en-tête
                for nh, h in normalized.items():
                    if all(tok in nh for tok in cand) \
                            and not any(b in nh for b in exclude):
                        mapping[canon] = h
                        break
            elif cand in normalized:
                mapping[canon] = normalized[cand]
            if canon in mapping:
                break
    return mapping


def _is_empty(v) -> bool:
    return v is None or v == "" or (isinstance(v, float) and v != v)


def parse_date_value(v):
    """Convertit une valeur de date en 'YYYY-MM-DD' ou None."""
    if _is_empty(v):
        return None
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, (int, float)):  # numéro de série Excel sans style date
        if 20000 <= float(v) <= 80000:
            return _serial_to_temporal(float(v)).isoformat()
        return None
    s = str(v).strip()
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d.%m.%y", "%d/%m/%Y", "%d.%m.%Y %H:%M"):
        try:
            return datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            continue
    return None


def parse_time_value(v):
    """Convertit une valeur d'heure en 'HH:MM' ou None."""
    if _is_empty(v):
        return None
    if isinstance(v, dtime):
        return v.strftime("%H:%M")
    if isinstance(v, datetime):
        return v.strftime("%H:%M")
    if isinstance(v, (int, float)):  # fraction de journée (0.75 -> 18:00)
        f = float(v)
        if 0 <= f < 1:
            total = int(round(f * 24 * 60))
            return f"{total // 60:02d}:{total % 60:02d}"
        return None
    s = str(v).strip()
    for fmt in ("%H:%M:%S", "%H:%M", "%H.%M"):
        try:
            return datetime.strptime(s, fmt).strftime("%H:%M")
        except ValueError:
            continue
    return None


def clean_str(v) -> str:
    if _is_empty(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return " ".join(str(v).split())


def build_match_id(match_date: str, match_time, home: str, away: str) -> str:
    """Identifiant stable : le même match vu depuis deux pages d'équipes
    (domicile / extérieur) produit le même id -> pas de doublon en base."""
    raw = f"{match_date}|{match_time or ''}|{home}|{away}"
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:12]


def rows_from_table(headers: list, lines: list, team_name: str, club_name: str) -> list:
    """Transforme (en-têtes, lignes) en liste de matchs normalisés."""
    mapping = map_columns(headers)
    missing = [c for c in ("date", "home", "away") if c not in mapping]
    if missing:
        raise ValueError(
            f"Colonnes indispensables absentes de l'export : {missing}. "
            f"Colonnes trouvées : {headers}. Utilisez la commande 'dump' "
            f"pour inspecter un export réel et compléter COLUMN_CANDIDATES."
        )
    rows = []
    for line in lines:
        row = dict(zip(headers, line))

        def get(canon):
            key = mapping.get(canon)
            return row.get(key) if key else None

        mdate = parse_date_value(get("date"))
        if not mdate:
            continue
        home, away = clean_str(get("home")), clean_str(get("away"))
        if not home and not away:
            continue
        mtime = parse_time_value(get("time"))
        result = clean_str(get("result"))
        # Vrai export Basketplan : le score est en deux colonnes
        # (« Paniers (le résultat) » en FR, « Körbe (Resultat) » en DE)
        score_h, score_a = clean_str(get("score_home")), clean_str(get("score_away"))
        if not result and score_h and score_a:
            result = f"{score_h}:{score_a}"
        # Statut : dérivé (il n'existe pas de colonne statut dans l'export)
        forf = clean_str(get("forfeit"))
        if forf not in ("", "0"):
            status = "forfait"
        elif result:
            status = "joue"
        elif date.fromisoformat(mdate) < date.today():
            status = "joue"          # passé, score pas encore saisi
        else:
            status = "programme"
        club = (club_name or "").lower()
        if club and club in home.lower():
            is_home = 1
        elif club and club in away.lower():
            is_home = 0
        else:
            is_home = None
        rows.append({
            "id": build_match_id(mdate, mtime, home, away),
            "team": team_name,
            "game_no": clean_str(get("game_no")),
            "league": clean_str(get("league")),
            "round": clean_str(get("round")),
            "date": mdate,
            "time": mtime or "",
            "home": home,
            "away": away,
            "is_home": is_home,
            "hall": re.sub(r"\s*\(-\)\s*$", "", clean_str(get("hall"))),
            "result": result,
            "status": status,
        })
    return rows


def fetch_team_excel(team_id: str, cfg: dict) -> bytes:
    """Télécharge l'export Excel officiel d'une équipe depuis basketplan.ch."""
    url = f"https://www.basketplan.ch/exportTeamGames.do?teamId={team_id}"
    req_cfg = cfg.get("request", {})
    headers = {"User-Agent": req_cfg.get("user_agent", "BasketplanCollector/0.1")}
    log.info("Téléchargement : %s", url)
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=req_cfg.get("timeout_seconds", 30)) as resp:
        if resp.status != 200:
            raise RuntimeError(f"Réponse HTTP {resp.status} pour {url}")
        return resp.read()


# --------------------------------------------------------------------------
# Base SQLite
# --------------------------------------------------------------------------

SCHEMA = """
CREATE TABLE IF NOT EXISTS matches (
    id         TEXT PRIMARY KEY,
    team       TEXT NOT NULL,
    game_no    TEXT,
    league     TEXT,
    round      TEXT,
    date       TEXT NOT NULL,
    time       TEXT,
    home       TEXT NOT NULL,
    away       TEXT NOT NULL,
    is_home    INTEGER,
    hall       TEXT,
    result     TEXT,
    status     TEXT NOT NULL,
    fetched_at TEXT NOT NULL,
    updated_at TEXT,
    last_seen  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_matches_date ON matches(date);
CREATE INDEX IF NOT EXISTS idx_matches_team ON matches(team);
CREATE TABLE IF NOT EXISTS sync_state (
    key   TEXT PRIMARY KEY,
    value TEXT NOT NULL
);
"""


class Database:
    def __init__(self, path: Path):
        if path.parent and not path.parent.exists():
            path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(path)
        self.conn.row_factory = sqlite3.Row
        self.conn.executescript(SCHEMA)
        self.conn.commit()

    def upsert(self, m: dict, now: str):
        """Insère ou met à jour un match. Retourne (état, changements) où
        état vaut 'new' / 'updated' / 'unchanged' et où changements vaut,
        pour 'updated', {champ: (ancienne, nouvelle)}."""
        existing = self.conn.execute(
            "SELECT * FROM matches WHERE id = ?", (m["id"],)).fetchone()
        if existing is None:
            self.conn.execute(
                """INSERT INTO matches
                   (id, team, game_no, league, round, date, time, home, away,
                    is_home, hall, result, status, fetched_at, updated_at, last_seen)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (m["id"], m["team"], m["game_no"], m["league"], m["round"],
                 m["date"], m["time"], m["home"], m["away"], m["is_home"],
                 m["hall"], m["result"], m["status"], now, now, now))
            self.conn.commit()
            return "new", None
        compare = ("team", "game_no", "league", "round", "date", "time", "home",
                   "away", "is_home", "hall", "result", "status")
        changes = {c: (existing[c], m[c]) for c in compare if existing[c] != m[c]}
        if changes:
            self.conn.execute(
                """UPDATE matches SET team=?, game_no=?, league=?, round=?, date=?,
                   time=?, home=?, away=?, is_home=?, hall=?, result=?, status=?,
                   updated_at=?, last_seen=? WHERE id=?""",
                (m["team"], m["game_no"], m["league"], m["round"], m["date"],
                 m["time"], m["home"], m["away"], m["is_home"], m["hall"],
                 m["result"], m["status"], now, now, m["id"]))
            self.conn.commit()
            return "updated", changes
        self.conn.execute("UPDATE matches SET last_seen=? WHERE id=?",
                          (now, m["id"]))
        self.conn.commit()
        return "unchanged", None

    def between(self, start: str, end: str) -> list:
        cur = self.conn.execute(
            """SELECT * FROM matches WHERE date >= ? AND date <= ?
               ORDER BY date, time, team""", (start, end))
        return [dict(r) for r in cur.fetchall()]

    def upcoming(self, from_date: str, days: int) -> list:
        end = (date.fromisoformat(from_date) + timedelta(days=days)).isoformat()
        return [m for m in self.between(from_date, end) if m["status"] == "programme"]

    def stats(self) -> list:
        cur = self.conn.execute(
            """SELECT team, status, COUNT(*) AS n FROM matches
               GROUP BY team, status ORDER BY team, status""")
        return [(r["team"], r["status"], r["n"]) for r in cur.fetchall()]

    def modified_since(self, cursor: str) -> list:
        """Matchs dont updated_at est strictement après le curseur ISO."""
        cur = self.conn.execute(
            """SELECT * FROM matches WHERE updated_at > ?
               ORDER BY updated_at, id""", (cursor,))
        return [dict(r) for r in cur.fetchall()]

    def get_sync_cursor(self) -> str:
        row = self.conn.execute(
            "SELECT value FROM sync_state WHERE key = 'wordpress_last_sync'"
        ).fetchone()
        return row["value"] if row else "1970-01-01T00:00:00"

    def set_sync_cursor(self, value: str) -> None:
        self.conn.execute(
            """INSERT INTO sync_state (key, value) VALUES ('wordpress_last_sync', ?)
               ON CONFLICT(key) DO UPDATE SET value = excluded.value""",
            (value,))
        self.conn.commit()


# --------------------------------------------------------------------------
# Semaine ISO (lundi -> dimanche)
# --------------------------------------------------------------------------

def week_bounds(d: date) -> tuple:
    """Retourne (lundi, dimanche) de la semaine de d."""
    monday = d - timedelta(days=d.weekday())
    return monday, monday + timedelta(days=6)


# --------------------------------------------------------------------------
# Mise en forme
# --------------------------------------------------------------------------

DAYS_FR = ["lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi", "dimanche"]
MONTHS_FR = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet",
             "août", "septembre", "octobre", "novembre", "décembre"]


def fr_date(iso: str, with_weekday: bool = True) -> str:
    d = date.fromisoformat(iso)
    base = f"{d.day} {MONTHS_FR[d.month - 1]}"
    return f"{DAYS_FR[d.weekday()]} {base}" if with_weekday else base


def group_by_team(matches: list) -> dict:
    out = {}
    for m in matches:
        out.setdefault(m["team"], []).append(m)
    return out


def result_label(m: dict) -> str:
    """Texte à afficher pour le résultat d'un match joué / forfait."""
    if m["result"]:
        return m["result"]
    return "forfait" if m["status"] == "forfait" else "non saisi"


# --------------------------------------------------------------------------
# Commandes
# --------------------------------------------------------------------------

def cmd_collect(cfg: dict, args) -> None:
    db = Database(Path(cfg.get("database", "basketplan.db")))
    now = datetime.now().isoformat(timespec="seconds")
    delay = cfg.get("request", {}).get("delay_seconds", 3)
    totals = {"new": 0, "updated": 0, "unchanged": 0}
    report = {"started": now, "teams": [], "fatal": None}

    def match_label(m):
        when = f"{fr_date(m['date'])} {m['time']}".strip()
        return f"{when} {m['home']} - {m['away']}"

    def ingest(headers, lines, team_name):
        rows = rows_from_table(headers, lines, team_name, cfg.get("club_name", ""))
        log.info("%s : %d matchs lus", team_name, len(rows))
        entry = {"team": team_name, "read": len(rows), "new": 0, "updated": 0,
                 "unchanged": 0, "error": None, "changes": []}
        for m in rows:
            state, changes = db.upsert(m, now)
            totals[state] += 1
            entry[state] += 1
            if changes:
                entry["changes"].append(
                    {"match": match_label(m), "fields": changes})
        report["teams"].append(entry)

    def team_error(team_name, e):
        log.error("Échec pour %s : %s", team_name, e)
        report["teams"].append(
            {"team": team_name, "read": 0, "new": 0, "updated": 0,
             "unchanged": 0, "error": str(e), "changes": []})

    try:
        if args.from_file:
            if not args.team:
                log.error("--from-file exige --team \"Nom de l'équipe\"")
                sys.exit(2)
            headers, lines = read_table(path=args.from_file)
            ingest(headers, lines, args.team)
        else:
            teams = cfg.get("teams", {})
            if not teams:
                log.error("Aucune équipe configurée dans le fichier de configuration.")
                sys.exit(2)
            for i, (name, data) in enumerate(teams.items()):
                team_id = data.get("id", "")
                if not team_id:
                    log.warning("Équipe %s ignorée : pas d'ID Basketplan", name)
                    continue
                if i > 0 and delay:
                    time.sleep(delay)  # politesse : on espace les requêtes
                try:
                    headers, lines = read_table(data=fetch_team_excel(team_id, cfg))
                    ingest(headers, lines, name)
                except Exception as e:
                    team_error(name, e)
    except SystemExit:
        raise
    except Exception as e:  # erreur fatale : journalisée ET notifiée
        log.error("Collecte interrompue : %s", e)
        report["fatal"] = str(e)
        send_collect_report(cfg, report, args)
        raise

    log.info("Synchro terminée : %d nouveaux, %d mis à jour, %d inchangés",
             totals["new"], totals["updated"], totals["unchanged"])
    send_collect_report(cfg, report, args)


def cmd_week(cfg: dict, args) -> None:
    db = Database(Path(cfg.get("database", "basketplan.db")))
    monday, sunday = week_bounds(date.today())
    rows = db.between(monday.isoformat(), sunday.isoformat())
    print(f"Matchs de la semaine : {fr_date(monday.isoformat())} -> {fr_date(sunday.isoformat())}")
    if not rows:
        print("  (aucun match enregistré cette semaine)")
        return
    print("-" * 72)
    for team, ms in sorted(group_by_team(rows).items()):
        print(f"\n{team}")
        for m in ms:
            when = f"{fr_date(m['date'])} {m['time']}".strip()
            if m["result"]:
                state = m["result"]
            elif m["status"] == "forfait":
                state = "(forfait)"
            elif m["status"] == "joue":
                state = "(score non saisi)"
            else:
                state = "(à jouer)"
            print(f"  {when:<34} {m['home']} - {m['away']}  {state}")
            if m["hall"]:
                print(f"  {'':34} Salle : {m['hall']}")


def build_weekly_email_html(cfg: dict) -> tuple:
    """Construit le résumé : résultats de la semaine écoulée + matchs à venir.
    Retourne (html, sujet)."""
    db = Database(Path(cfg.get("database", "basketplan.db")))
    today = date.today()
    monday, _ = week_bounds(today)
    prev_monday, prev_sunday = monday - timedelta(days=7), monday - timedelta(days=1)

    played = [m for m in db.between(prev_monday.isoformat(), prev_sunday.isoformat())
              if m["status"] != "programme"]
    upcoming = db.upcoming(today.isoformat(), 10)

    club = cfg.get("club_name", "Le club")
    subject = f"{club} : résultats de la semaine"

    rows_html = []
    for team, ms in sorted(group_by_team(played).items()):
        rows_html.append(f"<h3>{team}</h3>"
                         f"<table cellpadding='6' cellspacing='0' "
                         f"style='border-collapse:collapse;width:100%;'>")
        for m in ms:
            rows_html.append(
                f"<tr>"
                f"<td style='border-bottom:1px solid #eee;color:#666;white-space:nowrap;'>"
                f"{fr_date(m['date'])} {m['time']}</td>"
                f"<td style='border-bottom:1px solid #eee;'>{m['home']} - {m['away']}</td>"
                f"<td style='border-bottom:1px solid #eee;font-weight:bold;text-align:right;'>"
                f"{result_label(m)}</td></tr>")
        rows_html.append("</table>")
    results_html = "\n".join(rows_html) or "<p>Aucun match joué cette semaine.</p>"

    up_html = []
    for team, ms in sorted(group_by_team(upcoming).items()):
        up_html.append(f"<h3>{team}</h3>"
                       f"<table cellpadding='6' cellspacing='0' "
                       f"style='border-collapse:collapse;width:100%;'>")
        for m in ms:
            up_html.append(
                f"<tr>"
                f"<td style='border-bottom:1px solid #eee;color:#666;white-space:nowrap;'>"
                f"{fr_date(m['date'])} {m['time']}</td>"
                f"<td style='border-bottom:1px solid #eee;'>{m['home']} - {m['away']}</td>"
                f"<td style='border-bottom:1px solid #eee;color:#666;text-align:right;'>"
                f"{m['hall'] or ''}</td></tr>")
        up_html.append("</table>")
    upcoming_html = "\n".join(up_html) or \
        "<p>Aucun match à venir dans les 10 prochains jours.</p>"

    html = f"""<html><body style="font-family:Arial,Helvetica,sans-serif;color:#333;max-width:640px;margin:auto;">
<h2 style="color:#1a5276;">{club} : résumé de la semaine</h2>
<p>Semaine écoulée : {fr_date(prev_monday.isoformat(), False)} au {fr_date(prev_sunday.isoformat(), False)}</p>
<h3 style="margin-bottom:4px;">Résultats de la semaine écoulée</h3>
{results_html}
<h3 style="margin-top:24px;">Matchs à venir</h3>
{upcoming_html}
<p style="color:#999;font-size:12px;margin-top:24px;">E-mail généré automatiquement
par le collecteur Basketplan du club.</p>
</body></html>"""
    return html, subject


FIELD_LABELS = {
    "team": "équipe", "game_no": "n° match", "league": "championnat",
    "round": "tour", "date": "date", "time": "heure", "home": "recevante",
    "away": "visiteur", "is_home": "à domicile ?", "hall": "salle",
    "result": "score", "status": "statut",
}


def build_collect_report_html(cfg: dict, report: dict) -> tuple:
    """Construit le rapport de collecte (état + détail des modifications).
    Retourne (html, sujet)."""
    club = cfg.get("club_name", "Le club")
    teams = report["teams"]
    errors = sum(1 for t in teams if t["error"]) + (1 if report["fatal"] else 0)
    new = sum(t["new"] for t in teams)
    updated = sum(t["updated"] for t in teams)
    unchanged = sum(t["unchanged"] for t in teams)
    start_day, start_time = report["started"].split("T")

    subject = f"{club} : collecte Basketplan du {fr_date(start_day, False)}"
    if errors:
        subject += f" ({errors} erreur(s))"

    state_html = (f"<p style='color:#c0392b;font-weight:bold;'>"
                  f"Collecte terminée avec {errors} erreur(s)</p>" if errors
                  else "<p style='color:#1e8449;font-weight:bold;'>Collecte réussie</p>")
    fatal_html = ""
    if report["fatal"]:
        fatal_html = (f"<p style='background:#fdebd0;border-left:4px solid #e67e22;"
                      f"padding:8px;'><b>Collecte interrompue :</b> "
                      f"{html_escape(str(report['fatal']))}</p>")
    summary = (f"{new} nouveau(x), {updated} mis à jour, {unchanged} inchangé(s), "
               f"{errors} erreur(s)")

    body = []
    for t in teams:
        head = f"<h3>{html_escape(t['team'])}</h3>"
        if t["error"]:
            body.append(head + f"<p style='color:#c0392b;'>Erreur : "
                                f"{html_escape(t['error'])}</p>")
            continue
        body.append(head + f"<p style='color:#666;'>{t['read']} match(s) lu(s) : "
                           f"{t['new']} nouveau(x), {t['updated']} mis à jour, "
                           f"{t['unchanged']} inchangé(s).</p>")
        for ch in t["changes"]:
            lines = ", ".join(
                f"{FIELD_LABELS.get(f, f)} : "
                f"{html_escape(str(old)) or '« vide »'} -> "
                f"{html_escape(str(new_v)) or '« vide »'}"
                for f, (old, new_v) in ch["fields"].items())
            body.append(f"<p style='margin:4px 0;'>• {html_escape(ch['match'])} : "
                        f"<b>{lines}</b></p>")
    body_html = "\n".join(body) or "<p>(aucune équipe traitée)</p>"

    html = f"""<html><body style="font-family:Arial,Helvetica,sans-serif;color:#333;max-width:640px;margin:auto;">
<h2 style="color:#1a5276;">{club} : collecte Basketplan</h2>
<p>Collecte du {fr_date(start_day, False)} à {start_time}</p>
{state_html}{fatal_html}
<p>{summary}</p>
{body_html}
<p style="color:#999;font-size:12px;margin-top:24px;">Rapport généré automatiquement
par le collecteur Basketplan du club.</p>
</body></html>"""
    return html, subject


def send_collect_report(cfg: dict, report: dict, args) -> None:
    """Écrit le rapport de collecte dans out/collect_report.html et, si la
    notification est activée (config « notify » ou option --notify), l'envoie
    par e-mail. Une erreur d'envoi n'échoue pas la collecte elle-même."""
    html, subject = build_collect_report_html(cfg, report)
    out_dir = Path("out")
    out_dir.mkdir(exist_ok=True)
    out_file = out_dir / "collect_report.html"
    out_file.write_text(html, encoding="utf-8")
    log.info("Rapport de collecte écrit : %s", out_file.resolve())

    notify = cfg.get("notify") or {}
    forced = getattr(args, "notify", False)
    if not (notify.get("enabled") or forced):
        return
    recipients = notify.get("recipients") or cfg.get("email", {}).get("recipients") or []
    if not recipients:
        log.error("Notification de collecte : aucun destinataire configuré "
                  "(« notify.recipients » ni « email.recipients »).")
        return
    try:
        n = send_html_email(cfg, subject, html, recipients)
        log.info("Rapport de collecte envoyé à %d destinataire(s).", n)
    except Exception as e:
        log.error("Notification de collecte non envoyée : %s", e)


def send_html_email(cfg: dict, subject: str, html: str, recipients: list) -> int:
    """Envoie un e-mail HTML via le SMTP de la section 'email'.
    Retourne le nombre de destinataires."""
    ecfg = cfg.get("email", {})
    smtp = ecfg.get("smtp", {})
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = ecfg.get("from", "newsletter@monclub.ch")
    msg["To"] = ", ".join(recipients)
    if ecfg.get("reply_to"):
        msg["Reply-To"] = ecfg["reply_to"]
    msg.set_content("Votre logiciel de messagerie n'affiche pas les e-mails HTML.")
    msg.add_alternative(html, subtype="html")

    with smtplib.SMTP(smtp.get("host"), smtp.get("port", 587), timeout=30) as server:
        if smtp.get("starttls", True):
            server.starttls()
        if smtp.get("user"):
            server.login(smtp["user"], smtp.get("password", ""))
        server.send_message(msg)
    return len(recipients)


def cmd_email(cfg: dict, args) -> None:
    html, subject = build_weekly_email_html(cfg)
    out_dir = Path("out")
    out_dir.mkdir(exist_ok=True)
    out_file = out_dir / "weekly_email.html"
    out_file.write_text(html, encoding="utf-8")
    log.info("Résumé écrit : %s", out_file.resolve())

    if not args.send:
        log.info("Aperçu sans envoi. Relancez avec --send pour expédier réellement.")
        return

    ecfg = cfg.get("email", {})
    if not ecfg.get("enabled") or not ecfg.get("recipients"):
        log.error("Envoi impossible : section 'email' désactivée ou sans destinataires.")
        sys.exit(2)
    try:
        n = send_html_email(cfg, subject, html, ecfg["recipients"])
    except Exception as e:
        log.error("Envoi de l'e-mail hebdomadaire impossible : %s", e)
        sys.exit(1)
    log.info("E-mail envoyé à %d destinataire(s).", n)


def cmd_dump(cfg: dict, args) -> None:
    data = fetch_team_excel(args.team_id, cfg)
    out_dir = Path(args.out or "dumps")
    out_dir.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    ext = ".xls" if data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" else ".xlsx"
    out = out_dir / f"team_{args.team_id}_{stamp}{ext}"
    out.write_bytes(data)
    log.info("Export brut sauvegardé : %s (%d octets)", out, len(data))
    try:
        headers, lines = read_table(data=data)
    except Exception as e:
        log.error("Lecture de l'export impossible : %s", e)
        print("\n=== Diagnostic (copiez-collez ce bloc si besoin) ===")
        print(f"Taille : {len(data)} octets")
        print(f"Signature (16 premiers octets, hex) : {data[:16].hex(' ')}")
        preview = data[:160].decode("latin-1", errors="replace")
        print(f"Aperçu brut : {preview!r}")
        print("=====================================================")
        raise SystemExit(1)
    print("Colonnes détectées :", headers)
    print("\nMapping reconnu :", map_columns(headers))
    print("\n5 premières lignes :")
    for line in lines[:5]:
        print("  ", line)


def cmd_status(cfg: dict, args) -> None:
    db = Database(Path(cfg.get("database", "basketplan.db")))
    stats = db.stats()
    if not stats:
        print("Base vide : lancez d'abord la commande 'collect'.")
        return
    print(f"{'Équipe':<30} {'Statut':<12} Matchs")
    for team, status, n in stats:
        print(f"{team:<30} {status:<12} {n}")


def cmd_probe(cfg: dict, args) -> None:
    """Teste des endpoints potentiels de niveau club sur basketplan.ch.
    À lancer une fois depuis le Pi : si un export global du club existe,
    il apparaîtra ici (réponse 200 et contenu xlsx), et le collecteur
    pourra être adapté pour un seul appel au lieu d'un appel par équipe."""
    candidates = [
        "exportClubGames.do?clubId=",
        "exportClubTeams.do?clubId=",
        "exportGamesByClub.do?clubId=",
        "findClubGames.do?clubId=",
        "findClubById.do?clubId=",
    ]
    req_cfg = cfg.get("request", {})
    headers = {"User-Agent": req_cfg.get("user_agent", "BasketplanCollector/0.1")}
    timeout = req_cfg.get("timeout_seconds", 30)
    print(f"Sonde des endpoints 'club' (clubId={args.club_id}) sur basketplan.ch\n")
    for i, tpl in enumerate(candidates):
        if i:
            time.sleep(1)  # politesse
        url = f"https://www.basketplan.ch/{tpl}{args.club_id}"
        req = urllib.request.Request(url, headers=headers)
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                head = resp.read(64)
                kind = "xlsx" if head[:2] == b"PK" else \
                    ("html" if b"<" in head[:32] else "binaire/autre")
                print(f"HTTP {resp.status}  {kind:<12} {url}")
        except urllib.error.HTTPError as e:
            print(f"HTTP {e.code}   {'-':<12} {url}")
        except Exception as e:
            print(f"ERREUR {'':<7} {url}  ({e})")
    print("\nInterprétation : un 'HTTP 200 xlsx' sur un endpoint export* signifie "
          "qu'un export global du club existe (à signaler pour adaptation du collecteur). "
          "Un 'html' correspond à la page club classique, exploitable seulement "
          "par scraping HTML (déconseillé, fragile).")


# --------------------------------------------------------------------------
# Synchronisation WordPress (v0.8)
# --------------------------------------------------------------------------

# Champs du contrat de données du plugin (POST /wp-json/bbc/v1/matches),
# dans l'ordre du cahier des charges.
WP_MATCH_FIELDS = ("id", "team", "game_no", "league", "round", "date", "time",
                   "home", "away", "is_home", "hall", "result", "status")

WP_SYNC_BATCH_SIZE = 100


def match_to_payload(m: dict) -> dict:
    """Ligne SQLite -> objet JSON du contrat WordPress (is_home: int ou null)."""
    out = {}
    for f in WP_MATCH_FIELDS:
        v = m.get(f)
        if f == "is_home":
            out[f] = None if v is None else int(v)
        else:
            out[f] = "" if v is None else str(v)
    return out


def wp_post_matches(site_url: str, username: str, password: str,
                    matches: list, timeout: int) -> dict:
    """POST un batch de matchs vers l'endpoint du plugin. Retourne le JSON
    de réponse {results, created, updated, errors}. Lève RuntimeError sinon."""
    url = site_url.rstrip("/") + "/wp-json/bbc/v1/matches"
    body = json.dumps(matches, ensure_ascii=False).encode("utf-8")
    token = base64.b64encode(f"{username}:{password}".encode("utf-8")).decode("ascii")
    req = urllib.request.Request(url, data=body, method="POST", headers={
        "Content-Type": "application/json; charset=utf-8",
        "Authorization": f"Basic {token}",
    })
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", errors="replace")[:500]
        raise RuntimeError(f"HTTP {e.code} de WordPress pour {url} : {detail}")
    except urllib.error.URLError as e:
        raise RuntimeError(f"WordPress injoignable ({url}) : {e.reason}")


def cmd_sync(cfg: dict, args) -> None:
    """Envoie à WordPress les matchs modifiés depuis la dernière synchro
    (curseur persistant sur updated_at). Le curseur n'avance que si
    l'envoi a réussi, donc un échec est repris au prochain appel."""
    wcfg = cfg.get("wordpress") or {}
    if not wcfg.get("enabled"):
        log.error("Synchronisation désactivée : passer « wordpress.enabled » à true "
                  "dans la configuration.")
        sys.exit(2)
    site_url = (wcfg.get("site_url") or "").rstrip("/")
    username = wcfg.get("username") or ""
    password = wcfg.get("application_password") or ""
    if not (site_url and username and password):
        log.error("Configuration « wordpress » incomplète : site_url, username "
                  "et application_password sont requis.")
        sys.exit(2)
    if not site_url.startswith(("https://", "http://")):
        log.error("wordpress.site_url doit commencer par https:// (ou http:// en test local).")
        sys.exit(2)

    db = Database(Path(cfg.get("database", "basketplan.db")))
    cursor = db.get_sync_cursor()
    rows = db.modified_since(cursor)
    if not rows:
        log.info("Aucun match modifié depuis la dernière synchro (%s).", cursor)
        return
    log.info("%d match(s) à synchroniser depuis %s vers %s",
             len(rows), cursor, site_url)

    timeout = cfg.get("request", {}).get("timeout_seconds", 30)
    created = updated = 0
    errors = []
    for i in range(0, len(rows), WP_SYNC_BATCH_SIZE):
        batch = [match_to_payload(m) for m in rows[i:i + WP_SYNC_BATCH_SIZE]]
        result = wp_post_matches(site_url, username, password, batch, timeout)
        created += result.get("created", 0)
        updated += result.get("updated", 0)
        for err in result.get("errors", []):
            errors.append(err)
            log.error("Erreur WordPress : %s", err)
        log.info("Batch %d-%d envoyé : %d créé(s), %d mis à jour",
                 i + 1, i + len(batch), result.get("created", 0), result.get("updated", 0))

    if errors:
        log.error("Synchronisation partielle : %d erreur(s), curseur NON avancé.",
                  len(errors))
        sys.exit(1)

    db.set_sync_cursor(max(r["updated_at"] for r in rows))
    log.info("Synchronisation terminée : %d créé(s), %d mis à jour. "
             "Curseur avancé à %s.", created, updated,
             max(r["updated_at"] for r in rows))


# --------------------------------------------------------------------------
# Point d'entrée
# --------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Collecteur Basketplan pour club de basketball")
    parser.add_argument("--version", action="version",
                        version=f"basketplan_collector v{VERSION}")
    parser.add_argument("--config", default="config.json",
                        help="chemin du fichier de configuration")
    parser.add_argument("--db", help="chemin de la base SQLite (surcharge la config)")
    sub = parser.add_subparsers(dest="command", required=True)

    p_collect = sub.add_parser("collect", help="télécharge et enregistre les matchs")
    p_collect.add_argument("--from-file",
                           help="importe un fichier Excel local au lieu de télécharger")
    p_collect.add_argument("--team", help="nom d'équipe (requis avec --from-file)")
    p_collect.add_argument("--notify", action="store_true",
                           help="envoie le rapport de collecte par e-mail, "
                                "même si « notify.enabled » est faux")

    sub.add_parser("week", help="matchs de la semaine en cours (tout le club)")

    sub.add_parser("sync", help="pousse vers WordPress les matchs modifiés "
                                "depuis la dernière synchronisation")

    p_email = sub.add_parser("email", help="résumé hebdomadaire")
    p_email.add_argument("--send", action="store_true",
                         help="envoie réellement via SMTP")

    p_dump = sub.add_parser("dump", help="diagnostic : export brut + colonnes")
    p_dump.add_argument("team_id")
    p_dump.add_argument("--out", help="dossier de sauvegarde")

    sub.add_parser("status", help="statistiques de la base")

    p_probe = sub.add_parser(
        "probe", help="teste s'il existe un export global du club (à lancer depuis le Pi)")
    p_probe.add_argument("club_id", help="clubId visible dans l'URL de n'importe quelle équipe")

    args = parser.parse_args()
    config_path = Path(args.config)
    setup_logging(config_path.parent if str(config_path.parent)
                  not in ("", ".") else Path("."))
    log.info("basketplan_collector v%s", VERSION)
    cfg = load_config(config_path)
    if args.db:
        cfg["database"] = args.db

    if args.command == "collect":
        cmd_collect(cfg, args)
    elif args.command == "week":
        cmd_week(cfg, args)
    elif args.command == "sync":
        cmd_sync(cfg, args)
    elif args.command == "email":
        cmd_email(cfg, args)
    elif args.command == "dump":
        cmd_dump(cfg, args)
    elif args.command == "status":
        cmd_status(cfg, args)
    elif args.command == "probe":
        cmd_probe(cfg, args)


if __name__ == "__main__":
    main()