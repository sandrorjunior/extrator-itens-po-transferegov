#!/usr/bin/env python3
"""
po_uf_itens.py
==============
Extrai todas as Planilhas Orçamentárias (nível de ITEM) de uma UF,
combinando os CSVs públicos para identificar convênios e a API do
TransfereGov para obter os dados detalhados.

18 colunas de saída
───────────────────
  NR_CONVENIO | VRPL (SIM/NAO) | Referência | Data Base
  Nome Submeta | Macrosservico | Nr Item | Codigo | Descricao
  Und | Qtd | Custo Ref. Unit. (R$) | BDI Ref. (%) | Preco Unit. Ref. (R$)
  Preco Total Ref. (R$) | BDI Licit. (%) | Preco Unit. Licit. (R$)
  Preco Total Licit. (R$)

Notas
─────
  • Preco Unit. Ref. = Custo Ref. Unit. × (1 + BDI Ref. / 100)
  • Preco Total Ref. = Preco Unit. Ref. × Qtd
  • Datas de base: usa a MAIS RECENTE por convênio (MAX)

Fluxo
─────
  1. CSVs públicos (~48 MB, cache 24 h) → identifica convênios com PO na UF
  2. Para convênios COM VRPL  → JWT (capturado 1x, reutilizado) + REST API
  3. Para convênios SEM VRPL  → browser scraping do Projeto Básico (mandatarias)
  4. Excel único com todas as linhas

Uso
───
  python po_uf_itens.py                          # pergunta UF e ano
  python po_uf_itens.py --uf GO
  python po_uf_itens.py --uf GO --ano-base 2024  # filtra por ano
  python po_uf_itens.py --uf RS --headed         # mostra browser
  python po_uf_itens.py --uf AP --limite 30      # testa com 30 convênios
  python po_uf_itens.py --uf AP --so-vrpl        # pula PB-only
  python po_uf_itens.py --uf AP --saida minha_uf.xlsx

Dependências
────────────
  pip install requests openpyxl playwright
  playwright install chromium
"""

from __future__ import annotations

import argparse
import csv
import io
import sys
import tempfile
import time
import zipfile
from pathlib import Path

try:
    import requests
except ImportError:
    sys.exit("Instale: pip install requests")

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("Instale: pip install openpyxl")

try:
    from playwright.sync_api import sync_playwright
except ImportError:
    sys.exit("Instale: pip install playwright && playwright install chromium")


# ── Constantes ────────────────────────────────────────────────────────────────
REPO      = "http://repositorio.dados.gov.br/seges/detru"
VRPL_SPA  = "https://vrpl.transferegov.sistema.gov.br"
VRPL_API  = "https://vrpl.transferegov.sistema.gov.br/siconv-vrpl-backend"
DISC_BASE = "https://discricionarias.transferegov.sistema.gov.br/voluntarias"
MAND_BASE = "https://mandatarias.transferegov.sistema.gov.br"

CSVS = {
    "convenio":   f"{REPO}/siconv_convenio.csv.zip",
    "pb":         f"{REPO}/siconv_projeto_basico_mod_empresas.csv.zip",
    "vrpl":       f"{REPO}/siconv_vrpl_mod_empresas.csv.zip",
}
CACHE_DIR = Path(tempfile.gettempdir())
CACHE_TTL = 24  # horas

UFS_VALIDAS = {
    "AC","AL","AM","AP","BA","CE","DF","ES","GO","MA","MG","MS",
    "MT","PA","PB","PE","PI","PR","RJ","RN","RO","RR","RS","SC",
    "SE","SP","TO",
}

# 18 colunas
CABECALHO = [
    "NR_CONVENIO",
    "VRPL",
    "Referência",
    "Data Base",
    "Nome Submeta",
    "Macrosservico",
    "Nr Item",
    "Codigo",
    "Descricao",
    "Und",
    "Qtd",
    "Custo Ref. Unit. (R$)",
    "BDI Ref. (%)",
    "Preco Unit. Ref. (R$)",
    "Preco Total Ref. (R$)",
    "BDI Licit. (%)",
    "Preco Unit. Licit. (R$)",
    "Preco Total Licit. (R$)",
]

# Índices das colunas fixas (adicionadas antes dos dados de PO)
_I_NR       = 0   # NR_CONVENIO
_I_VRPL     = 1   # VRPL
_I_REF      = 2   # Referência
_I_DB_REF   = 3   # Data Base
_I_SUBMETA  = 4   # Nome Submeta
# colunas 5-17 → campos vindos da API


# ── Utilidades ────────────────────────────────────────────────────────────────
def fmt_br(v) -> str:
    try:
        n = float(v) if not isinstance(v, float) else v
        return f"{n:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except (TypeError, ValueError):
        return str(v) if v is not None else ""


def fmt_pct(v) -> str:
    return (fmt_br(v) + " %") if v is not None else ""


def fmt_data(v: str) -> str:
    if not v or not v.strip():
        return ""
    return v[:10] if "-" in v else v


def limpar_nome_aba(nome: str, maxlen: int = 31) -> str:
    for ch in r':\\/[]*?':
        nome = nome.replace(ch, "_")
    return nome[:maxlen]


def auto_fit(ws):
    for col in ws.columns:
        w = max((len(str(c.value or "")) for c in col), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(w + 2, 60)


def estilizar_cabecalho(ws, row: int = 1):
    fill = PatternFill("solid", fgColor="1F4E79")
    font = Font(bold=True, color="FFFFFF", size=10)
    for cell in ws[row]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(wrap_text=True, vertical="center")


# ── Download / cache ──────────────────────────────────────────────────────────
def baixar_zip(nome: str, url: str) -> bytes:
    cache = CACHE_DIR / f"po_uf_{nome}.zip"
    if cache.exists():
        age_h = (time.time() - cache.stat().st_mtime) / 3600
        if age_h < CACHE_TTL:
            print(f"  {nome}: cache ({age_h:.0f}h)")
            return cache.read_bytes()
    for tentativa in range(1, 4):
        try:
            print(f"  {nome}: baixando...", end="", flush=True)
            resp = requests.get(url, allow_redirects=True,
                                timeout=(30, 600), stream=True)
            resp.raise_for_status()
            chunks, total = [], 0
            for chunk in resp.iter_content(1024 * 1024):
                if chunk:
                    chunks.append(chunk)
                    total += len(chunk)
                    print(f"\r  {nome}: {total / 1e6:.1f} MB", end="", flush=True)
            data = b"".join(chunks)
            cache.write_bytes(data)
            print(f"\r  {nome}: OK ({total / 1e6:.1f} MB)          ")
            return data
        except Exception as exc:
            print(f"\r  {nome}: erro tentativa {tentativa}/3 ({exc})")
            if tentativa < 3:
                time.sleep(5 * tentativa)
    raise RuntimeError(f"Falha ao baixar {nome} após 3 tentativas")


def ler_csv_zip(zip_data: bytes, csv_name: str) -> list[dict]:
    with zipfile.ZipFile(io.BytesIO(zip_data)) as z:
        raw = z.read(csv_name)
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            return list(csv.DictReader(raw.decode(enc).splitlines(), delimiter=";"))
        except UnicodeDecodeError:
            continue
    return list(csv.DictReader(
        raw.decode("latin-1", errors="replace").splitlines(), delimiter=";"))


# ══════════════════════════════════════════════════════════════════════════════
# FASE 1 — CSV: identificar convênios com PO na UF
# ══════════════════════════════════════════════════════════════════════════════

def fase_csv(uf: str) -> tuple[list[dict], list[str]]:
    """
    Retorna:
      convenios : lista de dicts com chaves:
                    nr_convenio, id_proposta,
                    tem_vrpl, tem_pb,
                    tipo_comp,   (Aceita no LAE | Atualizada | "")
                    db_ref,      (data base referência)
                    db_licit,    (data aceite licitação)
                    po_ids       (lista de ID_PO_VRPL para chamadas API)
      candidatos: NR_CONVENIOs em execução → para estabelecer sessão guest
    """
    print("\n── FASE 1: CSVs públicos ──────────────────────────────────────────")
    print("Baixando arquivos...")
    zip_conv = baixar_zip("convenio",  CSVS["convenio"])
    zip_pb   = baixar_zip("pb",        CSVS["pb"])
    zip_vrpl = baixar_zip("vrpl",      CSVS["vrpl"])

    # ── Convênios: id_proposta → nr_convenio ──────────────────────────────────
    print("\nIndexando convênios...")
    prop_to_nr  = {}   # id_proposta → nr_convenio
    candidatos  = []   # NR_CONVENIO em execução (sessão guest)
    for r in ler_csv_zip(zip_conv, "siconv_convenio.csv"):
        id_p = r.get("ID_PROPOSTA", "").strip()
        nr   = r.get("NR_CONVENIO", "").strip()
        sit  = r.get("SIT_CONVENIO", "").strip().lower()
        ativ = r.get("INSTRUMENTO_ATIVO", "").strip()
        if id_p:
            prop_to_nr[id_p] = nr
        if ativ == "SIM" and "execu" in sit and len(candidatos) < 30:
            candidatos.append(nr)
    print(f"  {len(prop_to_nr)} convênios | {len(candidatos)} candidatos de sessão")

    # ── PB: cadeia submeta → meta → lae → id_proposta ────────────────────────
    print("Processando PB...")
    lae_rows = ler_csv_zip(zip_pb, "siconv_projeto_basico_lae_modulo_empresas.csv")
    qci_to_prop = {}
    for r in lae_rows:
        qci  = r.get("ID_QCI_ACFFO", "").strip()
        prop = r.get("ID_PROPOSTA",  "").strip()
        if qci and prop:
            qci_to_prop[qci] = prop

    meta_rows = ler_csv_zip(zip_pb, "siconv_projeto_basico_metas_modulo_empresas.csv")
    meta_to_qci = {}
    for r in meta_rows:
        mid = r.get("ID_META_PROJETO_BASICO", "").strip()
        qci = r.get("ID_QCI_ACFFO",           "").strip()
        if mid and qci:
            meta_to_qci[mid] = qci

    pb_uf = set()   # id_propostas com submeta na UF alvo
    pb_db = {}      # id_proposta → database PB (mais recente / MAX)
    for r in ler_csv_zip(zip_pb, "siconv_projeto_basico_submetas_modulo_empresas.csv"):
        uf_sub = r.get("SIGLA_LOCALIDADE_OBRA_PROJETO_BASICO", "").strip().upper()
        if uf_sub != uf:
            continue
        meta_id = r.get("ID_META_PROJETO_BASICO", "").strip()
        qci     = meta_to_qci.get(meta_id, "")
        id_prop = qci_to_prop.get(qci, "")
        if not id_prop:
            continue
        val = r.get("VALOR_TOTAL_SUBMETA_PROJETO_BASICO", "").strip()
        try:
            if float(val.replace(",", ".")) <= 0:
                continue
        except (ValueError, TypeError):
            continue
        pb_uf.add(id_prop)
        db = r.get("DATABASE_OBRA_PROJETO_BASICO", "").strip()
        if db:
            if id_prop not in pb_db or db > pb_db[id_prop]:
                pb_db[id_prop] = db   # mais recente (MAX)

    print(f"  {len(pb_uf)} propostas com PO PB na UF={uf}")

    # ── VRPL: id_proposta_vrpl → id_proposta + metadados ─────────────────────
    print("Processando VRPL...")
    vrpl_prop_rows = ler_csv_zip(
        zip_vrpl, "siconv_vrpl_proposta_licitacao_modulo_empresas.csv")
    id_vrpl_to_prop = {}   # ID_PROPOSTA_VRPL → ID_PROPOSTA
    vrpl_meta = {}         # id_proposta → {db_vrpl, db_licit, tem_lic_aceita, po_ids, ...}
    for r in vrpl_prop_rows:
        id_prop = r.get("ID_PROPOSTA",      "").strip()
        id_vrpl = r.get("ID_PROPOSTA_VRPL", "").strip()
        id_lic  = r.get("ID_LICITACAO_VRPL","").strip()
        sit     = r.get("SITUACAO_VRPL",    "").strip()
        db_licit = r.get("DATA_ACEITE_LICITACAO_VRPL", "").strip()
        if id_vrpl and id_prop:
            id_vrpl_to_prop[id_vrpl] = id_prop
        if id_prop:
            entry = vrpl_meta.setdefault(id_prop, {
                "db_vrpl":          "",    # preenchido abaixo via metas_submetas
                "db_licit":         "",
                "tem_lic_aceita":   False,
                "lic_ids":          [],
                "po_ids":           [],    # ID_PO_VRPL — chave correta para a API
                "id_proposta_vrpl": "",
            })
            # Registrar ID_PROPOSTA_VRPL com ACT preferido
            if sit == "ACT" and id_vrpl:
                entry["id_proposta_vrpl"] = id_vrpl
            elif not entry["id_proposta_vrpl"] and id_vrpl:
                entry["id_proposta_vrpl"] = id_vrpl
            # Preferir data e status da licitação ACT (Aceita)
            if sit == "ACT":
                entry["tem_lic_aceita"] = True
                if db_licit:
                    entry["db_licit"] = db_licit
                if id_lic and id_lic not in entry["lic_ids"]:
                    entry["lic_ids"].append(id_lic)  # só ACT
            elif not entry["db_licit"] and db_licit:
                entry["db_licit"] = db_licit

    # DATABASE_PO_VRPL e ID_PO_VRPL estão em metas_submetas
    # ID_PO_VRPL é a chave correta para chamar /macroservico/po/{id} na API
    # (ID_LICITACAO_VRPL retorna dados de outros convênios na API!)
    vrpl_uf = set()   # id_proposta com submeta VRPL aceita na UF alvo
    n_vrpl_skip = 0
    for r in ler_csv_zip(zip_vrpl, "siconv_vrpl_metas_submetas_modulo_empresas.csv"):
        uf_sub  = r.get("SIGLA_LOCALIDADE_PO_VRPL", "").strip().upper()
        id_vrpl = r.get("ID_PROPOSTA_VRPL", "").strip()
        id_po   = r.get("ID_PO_VRPL", "").strip()
        id_prop = id_vrpl_to_prop.get(id_vrpl, "")
        if not id_prop:
            continue
        # Preencher db_vrpl com o valor mais recente (MAX)
        db = r.get("DATABASE_PO_VRPL", "").strip()
        if db:
            existing = vrpl_meta.get(id_prop, {}).get("db_vrpl", "")
            if not existing or db > existing:
                vrpl_meta[id_prop]["db_vrpl"] = db
        # Coletar ID_PO_VRPL para chamadas API
        if id_po and id_prop in vrpl_meta:
            if id_po not in vrpl_meta[id_prop]["po_ids"]:
                vrpl_meta[id_prop]["po_ids"].append(id_po)
        if uf_sub == uf:
            if vrpl_meta.get(id_prop, {}).get("tem_lic_aceita"):
                vrpl_uf.add(id_prop)
            else:
                n_vrpl_skip += 1

    print(f"  {len(vrpl_uf)} propostas com VRPL aceita (ACT) na UF={uf}")
    if n_vrpl_skip:
        print(f"  {n_vrpl_skip} registros ignorados (VRPL sem licitação ACT)")

    # ── Montar lista de convênios ─────────────────────────────────────────────
    todas = pb_uf | vrpl_uf
    convenios = []
    for id_prop in sorted(todas):
        nr      = prop_to_nr.get(id_prop, "")
        tem_vrpl = id_prop in vrpl_uf
        tem_pb   = id_prop in pb_uf
        vm       = vrpl_meta.get(id_prop, {})
        db_vrpl  = vm.get("db_vrpl", "")
        db_licit = vm.get("db_licit", "")
        db_pb    = pb_db.get(id_prop, "")

        # Tipo de comparação
        if tem_vrpl:
            sit = vm.get("sit", "").lower()
            if any(x in sit for x in ("cancelad", "arquivad", "suspenso")):
                tem_vrpl = False

        if tem_vrpl:
            if tem_pb and db_vrpl and db_pb:
                tipo_comp = "Aceita no LAE" if db_vrpl == db_pb else "Atualizada"
            else:
                tipo_comp = ""
            db_ref = db_vrpl or db_pb
        else:
            tipo_comp = ""
            db_ref    = db_pb

        convenios.append({
            "id_proposta": id_prop,
            "nr_convenio": nr,
            "tem_vrpl":    tem_vrpl,
            "tem_pb":      tem_pb,
            "tipo_comp":   tipo_comp,
            "db_ref":      fmt_data(db_ref),
            "db_licit":    fmt_data(db_licit),
            "po_ids":           vm.get("po_ids", []),
            "id_proposta_vrpl": vm.get("id_proposta_vrpl", ""),
        })

    ambos   = sum(1 for c in convenios if c["tem_vrpl"] and c["tem_pb"])
    so_vrpl = sum(1 for c in convenios if c["tem_vrpl"] and not c["tem_pb"])
    so_pb   = sum(1 for c in convenios if not c["tem_vrpl"])
    print(f"\n  Total: {len(convenios)} convênios com PO na UF={uf}")
    print(f"    Ambos (VRPL+PB): {ambos}")
    print(f"    Só VRPL:         {so_vrpl}")
    print(f"    Só PB:           {so_pb}")
    return convenios, candidatos


# ── FASE 1-B: modo --convenio (busca por NR_CONVENIO específicos) ────────────

def fase_csv_convenio(nr_convenios: set[str]) -> tuple[list[dict], list[str]]:
    """
    Mesma lógica de fase_csv, mas filtra apenas os convênios solicitados.
    Descobre a UF automaticamente a partir do CSV do PB ou VRPL.
    """
    print("\n── FASE 1: CSVs (modo convênio) ───────────────────────────────────")
    print(f"  Buscando convênio(s): {', '.join(sorted(nr_convenios))}")
    print("Baixando arquivos...")
    zip_conv = baixar_zip("convenio",  CSVS["convenio"])
    zip_pb   = baixar_zip("pb",        CSVS["pb"])
    zip_vrpl = baixar_zip("vrpl",      CSVS["vrpl"])

    # ── Convênios: nr_convenio → id_proposta ──────────────────────────────────
    print("\nIndexando convênios...")
    nr_to_prop = {}
    candidatos = []
    for r in ler_csv_zip(zip_conv, "siconv_convenio.csv"):
        id_p = r.get("ID_PROPOSTA", "").strip()
        nr   = r.get("NR_CONVENIO", "").strip()
        sit  = r.get("SIT_CONVENIO", "").strip().lower()
        ativ = r.get("INSTRUMENTO_ATIVO", "").strip()
        if nr in nr_convenios and id_p:
            nr_to_prop[nr] = id_p
        if ativ == "SIM" and "execu" in sit and len(candidatos) < 30:
            candidatos.append(nr)

    if not nr_to_prop:
        print(f"  Nenhum dos convênios encontrado no CSV")
        return [], candidatos
    print(f"  Encontrados: {list(nr_to_prop.keys())}")

    id_props_alvo = set(nr_to_prop.values())
    prop_to_nr = {v: k for k, v in nr_to_prop.items()}

    # ── PB: cadeia submeta → meta → lae → id_proposta ────────────────────────
    print("Processando PB...")
    lae_rows = ler_csv_zip(zip_pb, "siconv_projeto_basico_lae_modulo_empresas.csv")
    qci_to_prop = {}
    for r in lae_rows:
        qci  = r.get("ID_QCI_ACFFO", "").strip()
        prop = r.get("ID_PROPOSTA",  "").strip()
        if qci and prop:
            qci_to_prop[qci] = prop

    meta_rows = ler_csv_zip(zip_pb, "siconv_projeto_basico_metas_modulo_empresas.csv")
    meta_to_qci = {}
    for r in meta_rows:
        mid = r.get("ID_META_PROJETO_BASICO", "").strip()
        qci = r.get("ID_QCI_ACFFO",           "").strip()
        if mid and qci:
            meta_to_qci[mid] = qci

    pb_props = set()
    pb_db    = {}
    uf_detectada = ""
    for r in ler_csv_zip(zip_pb, "siconv_projeto_basico_submetas_modulo_empresas.csv"):
        meta_id = r.get("ID_META_PROJETO_BASICO", "").strip()
        qci     = meta_to_qci.get(meta_id, "")
        id_prop = qci_to_prop.get(qci, "")
        if id_prop not in id_props_alvo:
            continue
        val = r.get("VALOR_TOTAL_SUBMETA_PROJETO_BASICO", "").strip()
        try:
            if float(val.replace(",", ".")) <= 0:
                continue
        except (ValueError, TypeError):
            continue
        pb_props.add(id_prop)
        db = r.get("DATABASE_OBRA_PROJETO_BASICO", "").strip()
        if db:
            if id_prop not in pb_db or db > pb_db[id_prop]:
                pb_db[id_prop] = db   # mais recente (MAX)
        uf_sub = r.get("SIGLA_LOCALIDADE_OBRA_PROJETO_BASICO", "").strip().upper()
        if uf_sub and not uf_detectada:
            uf_detectada = uf_sub

    # ── VRPL ─────────────────────────────────────────────────────────────────
    print("Processando VRPL...")
    vrpl_prop_rows = ler_csv_zip(
        zip_vrpl, "siconv_vrpl_proposta_licitacao_modulo_empresas.csv")
    id_vrpl_to_prop = {}
    vrpl_meta = {}
    for r in vrpl_prop_rows:
        id_prop  = r.get("ID_PROPOSTA",      "").strip()
        id_vrpl  = r.get("ID_PROPOSTA_VRPL", "").strip()
        id_lic   = r.get("ID_LICITACAO_VRPL","").strip()
        sit      = r.get("SITUACAO_VRPL",    "").strip()
        db_licit = r.get("DATA_ACEITE_LICITACAO_VRPL", "").strip()
        if id_vrpl and id_prop:
            id_vrpl_to_prop[id_vrpl] = id_prop
        if id_prop in id_props_alvo:
            entry = vrpl_meta.setdefault(id_prop, {
                "db_vrpl": "", "db_licit": "",
                "tem_lic_aceita": False, "lic_ids": [],
                "po_ids": [],
                "id_proposta_vrpl": "",
            })
            if sit == "ACT" and id_vrpl:
                entry["id_proposta_vrpl"] = id_vrpl
            elif not entry["id_proposta_vrpl"] and id_vrpl:
                entry["id_proposta_vrpl"] = id_vrpl
            if sit == "ACT":
                entry["tem_lic_aceita"] = True
                if db_licit:
                    entry["db_licit"] = db_licit
                if id_lic and id_lic not in entry["lic_ids"]:
                    entry["lic_ids"].append(id_lic)  # só ACT
            elif not entry["db_licit"] and db_licit:
                entry["db_licit"] = db_licit

    vrpl_props = set()
    for r in ler_csv_zip(zip_vrpl, "siconv_vrpl_metas_submetas_modulo_empresas.csv"):
        id_vrpl = r.get("ID_PROPOSTA_VRPL", "").strip()
        id_po   = r.get("ID_PO_VRPL", "").strip()
        id_prop = id_vrpl_to_prop.get(id_vrpl, "")
        if id_prop not in id_props_alvo:
            continue
        db = r.get("DATABASE_PO_VRPL", "").strip()
        if db:
            existing = vrpl_meta.get(id_prop, {}).get("db_vrpl", "")
            if not existing or db > existing:
                vrpl_meta[id_prop]["db_vrpl"] = db   # mais recente (MAX)
        # Coletar ID_PO_VRPL — chave correta para a API
        if id_po and id_prop in vrpl_meta:
            if id_po not in vrpl_meta[id_prop]["po_ids"]:
                vrpl_meta[id_prop]["po_ids"].append(id_po)
        uf_sub = r.get("SIGLA_LOCALIDADE_PO_VRPL", "").strip().upper()
        if uf_sub and not uf_detectada:
            uf_detectada = uf_sub
        if vrpl_meta.get(id_prop, {}).get("tem_lic_aceita"):
            vrpl_props.add(id_prop)

    # ── Montar lista ─────────────────────────────────────────────────────────
    todas = pb_props | vrpl_props
    convenios = []
    for id_prop in sorted(todas):
        nr       = prop_to_nr.get(id_prop, "")
        tem_vrpl = id_prop in vrpl_props
        tem_pb   = id_prop in pb_props
        vm       = vrpl_meta.get(id_prop, {})
        db_vrpl  = vm.get("db_vrpl", "")
        db_licit = vm.get("db_licit", "")
        db_pb_v  = pb_db.get(id_prop, "")
        if tem_vrpl:
            if tem_pb and db_vrpl and db_pb_v:
                tipo_comp = "Aceita no LAE" if db_vrpl == db_pb_v else "Atualizada"
            else:
                tipo_comp = ""
            db_ref = db_vrpl or db_pb_v
        else:
            tipo_comp = ""
            db_ref    = db_pb_v
        convenios.append({
            "id_proposta": id_prop,
            "nr_convenio": nr,
            "tem_vrpl":    tem_vrpl,
            "tem_pb":      tem_pb,
            "tipo_comp":   tipo_comp,
            "db_ref":      fmt_data(db_ref),
            "db_licit":    fmt_data(db_licit),
            "po_ids":           vm.get("po_ids", []),
            "id_proposta_vrpl": vm.get("id_proposta_vrpl", ""),
            "_uf":              uf_detectada,
        })

    vrpl_c = sum(1 for c in convenios if c["tem_vrpl"])
    pb_c   = sum(1 for c in convenios if not c["tem_vrpl"])
    print(f"\n  Total: {len(convenios)} ({vrpl_c} VRPL + {pb_c} PB-only)")
    if uf_detectada:
        print(f"  UF detectada: {uf_detectada}")
    return convenios, candidatos


# ══════════════════════════════════════════════════════════════════════════════
# FASE 2 — VRPL: extrair itens via API REST
# ══════════════════════════════════════════════════════════════════════════════

class VRPLClient:
    """
    Mantém um browser vivo para todo o lote.

    Sessão guest estabelecida UMA vez → cookies salvos em _session_state.
    Para cada proposta, cria um CONTEXTO ISOLADO seeded com esses cookies mas
    sem nenhum estado do SPA anterior (localStorage, sessionStorage, IndexedDB,
    workers). Isso garante que o JWT capturado pertence EXATAMENTE à proposta
    sendo processada — idêntico ao comportamento de extrair_vrpl_po.py (browser
    novo por proposta), mas sem o custo de lançar um novo processo.
    """

    def __init__(self, headed: bool = False, pw=None):
        self.headed        = headed
        self.jwt: str | None = None
        self._ext_pw       = pw
        self._pw           = None
        self._browser      = None

    def __enter__(self):
        self._pw      = self._ext_pw or sync_playwright().__enter__()
        self._browser = self._pw.chromium.launch(headless=not self.headed)
        return self

    def __exit__(self, *args):
        try:
            self._browser.close()
        except Exception:
            pass
        if not self._ext_pw:
            try:
                self._pw.__exit__(*args)
            except Exception:
                pass

    # ── Captura JWT — reproduz exatamente o fluxo de extrair_vrpl_po.py ─────
    #
    # Fluxo do script original que FUNCIONA:
    #   1. Contexto ÚNICO para guest+VRPL
    #   2. Guest login genérico: PropConsulta.do?Usr=guest&Pwd=guest
    #      (NÃO usa idConvenio — isso associava o JWT a outro convênio!)
    #   3. Navega para VRPL SPA no MESMO contexto (mesmos cookies)
    #   4. Captura Bearer JWT das chamadas ao backend
    #
    # Para múltiplos convênios, cria contexto NOVO a cada proposta
    # (equivalente a abrir browser novo, como o script original fazia).

    def _capturar_jwt_proposta(self, id_proposta: str) -> bool:
        """
        Cria contexto novo, faz login guest genérico,
        navega para SPA VRPL e captura JWT — tudo no mesmo contexto.
        """
        bearer = {"token": None}
        ctx = self._browser.new_context()

        # 1. Login guest genérico (sem idConvenio!)
        pg_guest = ctx.new_page()
        try:
            pg_guest.goto(
                f"{DISC_BASE}/PropConsulta.do?Usr=guest&Pwd=guest",
                wait_until="domcontentloaded", timeout=60_000,
            )
        except Exception:
            pass
        pg_guest.wait_for_timeout(3000)
        # NÃO fechar pg_guest — mantém cookies ativos no contexto

        # 2. Interceptar JWT nas chamadas ao backend VRPL
        def on_req(req):
            if "siconv-vrpl-backend" in req.url and not bearer["token"]:
                auth = req.headers.get("authorization", "")
                if auth.startswith("Bearer "):
                    bearer["token"] = auth[7:]

        ctx.on("request", on_req)

        # 3. Navegar para SPA VRPL no MESMO contexto
        pg_vrpl = ctx.new_page()
        try:
            pg_vrpl.goto(
                f"{VRPL_SPA}/vrpl?idProposta={id_proposta}",
                wait_until="networkidle", timeout=60_000,
            )
        except Exception:
            pass
        pg_vrpl.wait_for_timeout(4000)

        if not bearer["token"]:
            pg_vrpl.wait_for_timeout(4000)  # espera extra

        pg_guest.close()
        pg_vrpl.close()
        ctx.close()

        if bearer["token"]:
            self.jwt = bearer["token"]
            return True
        return False

    # ── GET API ──────────────────────────────────────────────────────────────

    def _get(self, path: str) -> dict | None:
        if not self.jwt:
            return None
        url  = f"{VRPL_API}{path}"
        hdrs = {"Authorization": f"Bearer {self.jwt}", "Accept": "application/json"}
        try:
            resp = requests.get(url, headers=hdrs, timeout=45)
            if resp.status_code == 401:
                self.jwt = None
                return None
            if resp.status_code == 404:
                return None
            resp.raise_for_status()
            return resp.json()
        except Exception as exc:
            print(f"    [API] erro em {path}: {exc}")
            return None

    # ── Extração de um convênio ──────────────────────────────────────────────

    def extrair_convenio(
        self,
        conv: dict,
        candidatos: list[str],
        nr_atual: int,
        nr_total: int,
    ) -> list[list]:
        """
        Mesma lógica de extrair_vrpl_po.py::extrair_vrpl(), mas para
        um convênio dentro de uma sessão browser persistente.
        Retorna lista de linhas (18 colunas) sem cabeçalho.
        """
        nr_conv   = conv["nr_convenio"]
        id_prop   = conv["id_proposta"]
        tipo_comp = conv["tipo_comp"]
        db_ref    = conv["db_ref"]
        po_ids    = conv.get("po_ids", [])

        print(f"\n  [{nr_atual}/{nr_total}] convênio {nr_conv} (idProposta={id_prop})")

        if not po_ids:
            print(f"    AVISO: sem ID_PO_VRPL do CSV — convênio ignorado")
            return []

        # Capturar JWT (guest + SPA no mesmo contexto, como extrair_vrpl_po.py)
        print(f"    capturando JWT...", end="", flush=True)
        ok = self._capturar_jwt_proposta(id_prop)
        if not ok:
            print(" retry...", end="", flush=True)
            ok = self._capturar_jwt_proposta(id_prop)
        print(f" {'JWT OK' if ok else 'sem JWT'}")
        if not ok:
            print(f"    AVISO: JWT não capturado — convênio ignorado")
            return []

        # ── Usar ID_PO_VRPL do CSV como chave para a API ────────────
        # IMPORTANTE: a API VRPL usa ID_PO_VRPL (campo do CSV metas_submetas)
        # como chave para /po/{id} e /macroservico/po/{id}.
        # ID_LICITACAO_VRPL retorna dados de OUTROS convênios!
        print(f"    PO IDs do CSV: {po_ids}")

        rows_conv = []
        for po_id in po_ids:
            # Nome da submeta
            po_info  = self._get(f"/po/{po_id}")
            nome_sub = ""
            if po_info and isinstance(po_info, dict) and po_info.get("data"):
                pi = po_info["data"]
                if isinstance(pi, dict):
                    n  = pi.get("numeroSubmeta", "")
                    d  = pi.get("descricao",     "")
                    nome_sub = f"{n}: {d}".strip(": ") if (n or d) else ""

            # Macroserviços / itens
            macro_resp = self._get(f"/macroservico/po/{po_id}")
            if not macro_resp:
                print(f"    PO {po_id}: sem resposta")
                continue

            data = macro_resp.get("data", {})
            if not isinstance(data, dict):
                print(f"    PO {po_id}: resposta inesperada")
                continue

            macros = (
                data.get("macroservicos")
                or data.get("macroServicos")
                or []
            )
            if not macros:
                print(f"    PO {po_id}: macroserviços vazio")
                continue

            n_antes = len(rows_conv)
            for macro in macros:
                ms        = macro.get("macroServico") or macro.get("macroservico") or {}
                nr_ms     = ms.get("nrMacroServico", "")
                desc_ms   = ms.get("txDescricao",    "")
                macro_str = f"{nr_ms} - {desc_ms}".strip(" -")

                for s in (macro.get("servicos") or []):
                    # Preco Ref. = Custo × (1 + BDI/100)
                    custo_ref = s.get("vlCustoUnitarioRef")
                    bdi_ref   = s.get("pcBdi")
                    qtd_val   = s.get("quantidade")
                    preco_unit_ref  = None
                    preco_total_ref = None
                    try:
                        if custo_ref is not None and bdi_ref is not None:
                            c = float(custo_ref)
                            b = float(bdi_ref)
                            preco_unit_ref = c * (1 + b / 100)
                            if qtd_val is not None:
                                preco_total_ref = preco_unit_ref * float(qtd_val)
                    except (TypeError, ValueError):
                        pass

                    rows_conv.append([
                        nr_conv,                                           # NR_CONVENIO
                        "SIM",                                             # VRPL
                        tipo_comp,                                         # Referência
                        db_ref,                                            # Data Base
                        nome_sub,                                          # Nome Submeta
                        macro_str,                                         # Macrosservico
                        s.get("nrServico",  ""),                           # Nr Item
                        s.get("cdServico",  ""),                           # Codigo
                        s.get("txDescricao",""),                           # Descricao
                        s.get("sgUnidade",  ""),                           # Und
                        s.get("quantidade", ""),                           # Qtd
                        fmt_br(custo_ref),                                 # Custo Ref. Unit.
                        fmt_pct(bdi_ref),                                  # BDI Ref.
                        fmt_br(preco_unit_ref),                            # Preco Unit. Ref.
                        fmt_br(preco_total_ref),                           # Preco Total Ref.
                        fmt_pct(s.get("pcBdiLicitado")),                   # BDI Licit.
                        fmt_br(s.get("vlPrecoUnitarioDaLicitacao")),       # Preco Unit. Licit.
                        fmt_br(s.get("vlPrecoTotalDaLicitacao")),          # Preco Total Licit.
                    ])

            print(f"    PO {po_id}: {len(rows_conv) - n_antes} itens"
                  f" [{nome_sub[:50]}]")

        print(f"    total convênio: {len(rows_conv)} itens")
        return rows_conv


# ══════════════════════════════════════════════════════════════════════════════
# FASE 3 — PB-only: extrair itens via browser scraping
# ══════════════════════════════════════════════════════════════════════════════

# Índices posicionais fixos da tabela HTML do PB (Projeto Básico)
# Cabeçalho real: ['Item','','Fonte','Macrosserviço / Serviço','Qtd.','Und.',
#                  'Custo Referência','Custo Unitário','BDI','Preço Unitário',
#                  'Preço Total','Ações']
_PB_IDX_NR_ITEM  = 0
_PB_IDX_FONTE    = 2
_PB_IDX_DESCR    = 3
_PB_IDX_QTD      = 4
_PB_IDX_UND      = 5
_PB_IDX_CUSTO    = 6   # Custo Referência (= Custo Ref. Unit.)
_PB_IDX_BDI      = 8   # BDI (%)
_PB_IDX_UNIT_REF = 9   # Preço Unitário
_PB_IDX_TOT_REF  = 10  # Preço Total
_PB_N_COLS_MIN   = 11  # número mínimo de colunas para ser linha de item

_JS_EXTRAIR_PO_PB = """
() => {
    const table = document.querySelector('[id*="frmItensPo"] table');
    if (!table) return { submetaNome: '', headers: [], rows: [] };

    // Cabeçalho da tabela
    const headerEls = Array.from(table.querySelectorAll('thead th, thead td'));
    const headers = headerEls.map(th => th.innerText.trim());

    // Linhas do tbody
    const bodyRows = Array.from(table.querySelectorAll('tbody tr')).map(tr =>
        Array.from(tr.querySelectorAll('td')).map(td => td.innerText.trim())
    );

    // Nome da submeta
    const subLabel = document.querySelector('label[id*=":submeta_label"]');
    const submetaNome = subLabel ? subLabel.innerText.trim() : '';

    return { submetaNome, headers, rows: bodyRows };
}
"""


def _pb_moeda(v: str) -> str:
    """Remove prefixo 'R$ ' de valor monetário vindo do HTML do PB."""
    return v.replace("R$", "").strip() if v else ""


def _pb_codigo(fonte: str) -> str:
    """
    Extrai o código do item a partir da coluna Fonte.
    Ex: 'SINAPI - 74209/1' → '74209/1'
        'ORSE - 001234'    → '001234'
        'COMPOSICAO'       → 'COMPOSICAO'  (sem separador ' - ')
    """
    if " - " in fonte:
        return fonte.split(" - ", 1)[1].strip()
    return fonte.strip()


def _linha_pb_para_row(
    linha: list[str],
    nr_conv: str,
    db_ref: str,
    nome_sub: str,
    macro_atual: str,
) -> list | None:
    """
    Converte uma linha de item HTML do PB para os 18 campos do CABECALHO.
    Usa mapeamento posicional fixo baseado na estrutura real da tabela.
    Retorna None se a linha não tiver colunas suficientes (< _PB_N_COLS_MIN).
    """
    n = len(linha)
    if n < _PB_N_COLS_MIN:
        return None

    def col(idx: int) -> str:
        return linha[idx].strip() if idx < n else ""

    return [
        nr_conv,                              # NR_CONVENIO
        "NÃO",                                # VRPL
        "",                                   # Referência (PB-only: sem VRPL)
        db_ref,                               # Data Base
        nome_sub,                             # Nome Submeta
        macro_atual,                          # Macrosservico
        col(_PB_IDX_NR_ITEM),                 # Nr Item
        _pb_codigo(col(_PB_IDX_FONTE)),       # Codigo
        col(_PB_IDX_DESCR),                   # Descricao
        col(_PB_IDX_UND),                     # Und
        col(_PB_IDX_QTD),                     # Qtd
        _pb_moeda(col(_PB_IDX_CUSTO)),        # Custo Ref. Unit. (R$)
        col(_PB_IDX_BDI),                     # BDI Ref. (%)
        _pb_moeda(col(_PB_IDX_UNIT_REF)),     # Preco Unit. Ref. (R$)
        _pb_moeda(col(_PB_IDX_TOT_REF)),      # Preco Total Ref. (R$)
        "",                                   # BDI Licit.        (PB-only: vazio)
        "",                                   # Preco Unit. Licit.
        "",                                   # Preco Total Licit.
    ]


class PBClient:
    """Mantém sessão Playwright aberta para scraping do Projeto Básico."""

    def __init__(self, headed: bool = False, pw=None):
        self.headed   = headed
        self._ext_pw  = pw
        self._pw      = None
        self._browser = None
        self._context = None
        self._page    = None
        self._sessao_ok = False

    def __enter__(self):
        self._pw      = self._ext_pw or sync_playwright().__enter__()
        self._browser = self._pw.chromium.launch(headless=not self.headed)
        self._context = self._browser.new_context()
        self._page    = self._context.new_page()
        return self

    def __exit__(self, *args):
        try:
            self._browser.close()
        except Exception:
            pass
        if not self._ext_pw:
            try:
                self._pw.__exit__(*args)
            except Exception:
                pass

    def estabelecer_sessao(self, candidatos: list[str], id_proposta_alvo: str) -> bool:
        """Tenta cada candidato até obter sessão válida no mandatarias."""
        mand_test = (
            f"{MAND_BASE}/projeto-basico/private/index.jsf"
            f"?idProposta={id_proposta_alvo}"
        )
        for nr in candidatos:
            try:
                self._page.goto(
                    f"{DISC_BASE}/ConsultarProposta/"
                    f"ResultadoDaConsultaDeConvenioSelecionarConvenio.do"
                    f"?idConvenio={nr}&Usr=guest&Pwd=guest",
                    wait_until="networkidle", timeout=30_000,
                )
            except Exception:
                pass
            pg_test = self._context.new_page()
            try:
                pg_test.goto(mand_test, wait_until="networkidle", timeout=30_000)
            except Exception:
                pass
            final_url = pg_test.url
            pg_test.close()
            if "idp.transferegov" not in final_url:
                print(f"    [PB] sessão OK via convênio {nr}")
                self._sessao_ok = True
                return True
        print("    [PB] AVISO: não foi possível estabelecer sessão guest válida")
        return False

    def extrair_convenio(
        self,
        conv: dict,
        candidatos: list[str],
        nr_atual: int,
        nr_total: int,
    ) -> list[list]:
        """
        Faz scraping da PO do Projeto Básico de um convênio.
        Retorna lista de linhas (21 colunas) sem cabeçalho.
        """
        nr_conv  = conv["nr_convenio"]
        id_prop  = conv["id_proposta"]
        db_ref   = conv["db_ref"]

        print(f"\n  [{nr_atual}/{nr_total}] convênio {nr_conv} (PB-only)")

        # Estabelecer sessão se ainda não foi feita
        if not self._sessao_ok:
            if not self.estabelecer_sessao(candidatos, id_prop):
                return []

        # Navegar para a página do PB
        url = (f"{MAND_BASE}/projeto-basico/private/index.jsf"
               f"?idProposta={id_prop}")
        try:
            self._page.goto(url, wait_until="networkidle", timeout=60_000)
        except Exception as exc:
            print(f"    ERRO ao navegar: {exc}")
            return []

        # Verificar se fomos redirecionados para login
        if "idp.transferegov" in self._page.url:
            print("    sessão expirou, re-estabelecendo...")
            self._sessao_ok = False
            if not self.estabelecer_sessao(candidatos, id_prop):
                return []
            try:
                self._page.goto(url, wait_until="networkidle", timeout=60_000)
            except Exception:
                return []

        # Clicar na aba PO
        try:
            self._page.wait_for_selector(
                'a[href="#tabViewMandatarias:tabPO"]',
                state="attached", timeout=20_000,
            )
            self._page.evaluate(
                'document.querySelector(\'a[href="#tabViewMandatarias:tabPO"]\').click()'
            )
            time.sleep(1)
            self._page.wait_for_selector(
                '[id*="idPoDataTableLista"]', state="attached", timeout=20_000
            )
        except Exception as exc:
            print(f"    ERRO ao abrir aba PO: {exc}")
            return []

        # Número de submetas
        try:
            num_submetas = self._page.evaluate(
                'document.querySelectorAll(\'[id*="idPoDataTableLista"]'
                '[id*="btnDetalhar"]\').length'
            )
        except Exception:
            num_submetas = 0

        if num_submetas == 0:
            print(f"    sem submetas encontradas")
            return []

        print(f"    {num_submetas} submeta(s)")
        rows_conv = []

        for i in range(num_submetas):
            btn_id = (
                f"tabViewMandatarias:frmPoDadosGeraisListagem:"
                f"idPoDataTableLista:{i}:btnDetalhar"
            )
            try:
                self._page.evaluate(
                    f'document.querySelector(\'button[id="{btn_id}"]\').click()'
                )
                self._page.wait_for_selector(
                    'a[href="#tabViewMandatarias:poTab:po_itens"]',
                    state="attached", timeout=15_000,
                )
                time.sleep(0.5)
                self._page.evaluate(
                    'document.querySelector('
                    '\'a[href="#tabViewMandatarias:poTab:po_itens"]\').click()'
                )
                self._page.wait_for_selector(
                    '[id*="frmItensPo"] table tbody tr',
                    state="attached", timeout=15_000,
                )
                time.sleep(0.5)
            except Exception as exc:
                print(f"    ERRO submeta {i+1}: {exc}")
                # Tentar voltar
                try:
                    self._page.evaluate(
                        "document.querySelector("
                        "'button[id=\"tabViewMandatarias:frmPoVoltar:btnVoltarGeralPo\"]'"
                        ").click()"
                    )
                    time.sleep(0.5)
                except Exception:
                    pass
                continue

            # Extrair dados da tabela
            try:
                dados = self._page.evaluate(_JS_EXTRAIR_PO_PB)
            except Exception as exc:
                print(f"    ERRO ao extrair tabela submeta {i+1}: {exc}")
                dados = {"submetaNome": "", "headers": [], "rows": []}

            nome_sub = dados.get("submetaNome", "") or f"Submeta {i+1}"
            body     = dados.get("rows", [])

            macro_atual = ""
            for linha in body:
                n = len(linha)
                if n == 0:
                    continue
                # Macroserviço: Qtd. (col[4]) está vazio → apenas agrupador
                if n > _PB_IDX_QTD and not linha[_PB_IDX_QTD].strip():
                    macro_atual = (
                        linha[_PB_IDX_DESCR].strip()
                        if n > _PB_IDX_DESCR
                        else linha[0].strip()
                    )
                    continue
                row = _linha_pb_para_row(linha, nr_conv, db_ref, nome_sub, macro_atual)
                if row:
                    rows_conv.append(row)

            print(f"    submeta {i+1} ({nome_sub[:40]}): {len(rows_conv)} itens acumulados")

            # Voltar para a lista de submetas
            try:
                self._page.evaluate(
                    "document.querySelector("
                    "'button[id=\"tabViewMandatarias:frmPoVoltar:btnVoltarGeralPo\"]'"
                    ").click()"
                )
                self._page.wait_for_selector(
                    '[id*="idPoDataTableLista"]', state="attached", timeout=15_000
                )
                time.sleep(0.5)
            except Exception:
                pass

        print(f"    total: {len(rows_conv)} itens")
        return rows_conv


# ══════════════════════════════════════════════════════════════════════════════
# FASE 4 — Salvar Excel
# ══════════════════════════════════════════════════════════════════════════════

def salvar_excel(rows: list[list], caminho: Path, uf: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = limpar_nome_aba(f"PO_itens_{uf}")

    ws.append(CABECALHO)
    estilizar_cabecalho(ws)

    for row in rows:
        ws.append(row)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    auto_fit(ws)

    wb.save(caminho)
    print(f"\n  Salvo: {caminho}  ({len(rows)} linhas de dados)")


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Extrai PO nível-item de todos os convênios de uma UF"
    )
    parser.add_argument("--uf",      type=str, help="Sigla da UF (ex: GO, RS)")
    parser.add_argument("--ano-base", type=str,
                        help="Ano da data base ref para filtrar (ex: 2024)")
    parser.add_argument("--convenio", type=str, nargs="+",
                        help="NR_CONVENIO específico(s) para extrair (ex: 879216 902403)")
    parser.add_argument("--saida",   type=str, help="Caminho do Excel de saída")
    parser.add_argument("--headed",  action="store_true", help="Exibe o browser")
    parser.add_argument("--so-vrpl", action="store_true",
                        help="Processa apenas convênios com VRPL (mais rápido)")
    parser.add_argument("--limite",  type=int, default=0,
                        help="Processa no máximo N convênios (0 = todos)")
    args = parser.parse_args()

    # --convenio implica descobrir a UF automaticamente (não exige --uf)
    if args.convenio and not args.uf:
        uf = "_CONV"  # placeholder — será resolvido a partir do CSV
    else:
        uf = (args.uf or input("UF (ex: GO, AP, MA): ").strip()).upper()
        if uf not in UFS_VALIDAS:
            sys.exit(f"UF inválida: {uf}. Válidas: {', '.join(sorted(UFS_VALIDAS))}")

    conv_filter = set(args.convenio) if args.convenio else set()

    print("=" * 60)
    if conv_filter:
        print(f"  PO nível-item  |  Convênio(s): {', '.join(sorted(conv_filter))}")
    else:
        print(f"  PO por UF — nível de item  |  UF: {uf}")
    print("=" * 60)

    # ── Fase 1: CSV ────────────────────────────────────────────────────────────
    if conv_filter:
        # Modo convênio: descobre UF e filtra direto
        convenios, candidatos = fase_csv_convenio(conv_filter)
        if convenios:
            uf = convenios[0].get("_uf", "XX")
    else:
        convenios, candidatos = fase_csv(uf)

    if not convenios:
        alvo = ", ".join(sorted(conv_filter)) if conv_filter else f"UF={uf}"
        sys.exit(f"Nenhum convênio com PO encontrado para {alvo}")

    # ── Filtro por ano da data base ref ────────────────────────────────────────
    ano_base = ""
    if not conv_filter:
        # Contabilizar anos disponíveis
        anos_count: dict[str, int] = {}
        for c in convenios:
            ano = c["db_ref"][:4] if c["db_ref"] else "s/d"
            anos_count[ano] = anos_count.get(ano, 0) + 1

        print(f"\n  Anos da Data Base disponíveis:")
        for a in sorted(anos_count.keys()):
            print(f"    {a}: {anos_count[a]} convênios")

        # Pedir ano via argumento ou input
        if args.ano_base:
            ano_base = args.ano_base.strip()
        else:
            ano_base = input(
                "\nAno da Data Base para filtrar (ex: 2024, ou ENTER = todos): "
            ).strip()

        if ano_base:
            antes = len(convenios)
            convenios = [
                c for c in convenios
                if c["db_ref"][:4] == ano_base
            ]
            print(f"\n  Filtrado: {antes} → {len(convenios)} convênios (ano={ano_base})")
            if not convenios:
                sys.exit(f"Nenhum convênio com Data Base no ano {ano_base}")

    # Separar listas
    lista_vrpl = [c for c in convenios if c["tem_vrpl"] and c.get("po_ids")]
    lista_pb   = [c for c in convenios if not c["tem_vrpl"] and c["tem_pb"]] if not args.so_vrpl else []

    if args.limite > 0 and not conv_filter:
        lista_vrpl = lista_vrpl[:args.limite]
        rest_pb    = max(0, args.limite - len(lista_vrpl))
        lista_pb   = lista_pb[:rest_pb]

    total_vrpl = len(lista_vrpl)
    total_pb   = len(lista_pb)
    print(f"\n  Processando: {total_vrpl} VRPL + {total_pb} PB-only")

    todas_rows: list[list] = []

    with sync_playwright() as pw:
        # ── Fase 2: VRPL ──────────────────────────────────────────────────────
        if lista_vrpl:
            print("\n── FASE 2: Extração VRPL (API REST) ──────────────────────────────")
            with VRPLClient(headed=args.headed, pw=pw) as vrpl_cli:
                for i, conv in enumerate(lista_vrpl, 1):
                    try:
                        rows = vrpl_cli.extrair_convenio(conv, candidatos, i, total_vrpl)
                        todas_rows.extend(rows)
                    except Exception as exc:
                        print(f"    ERRO no convênio {conv['nr_convenio']}: {exc}")
            print(f"\n  Fase VRPL concluída: {len(todas_rows)} itens")

        # ── Fase 3: PB-only ───────────────────────────────────────────────────
        if lista_pb:
            print("\n── FASE 3: Extração PB-only (browser scraping) ──────────────────")
            n_antes = len(todas_rows)
            with PBClient(headed=args.headed, pw=pw) as pb_cli:
                for i, conv in enumerate(lista_pb, 1):
                    try:
                        rows = pb_cli.extrair_convenio(conv, candidatos, i, total_pb)
                        todas_rows.extend(rows)
                    except Exception as exc:
                        print(f"    ERRO no convênio {conv['nr_convenio']}: {exc}")
            print(f"\n  Fase PB-only concluída: {len(todas_rows) - n_antes} itens")

    # ── Fase 4: Salvar ─────────────────────────────────────────────────────────
    if not todas_rows:
        sys.exit("\n  Nenhum item extraído.")

    if args.saida:
        caminho = Path(args.saida)
    elif conv_filter:
        caminho = Path(f"po_itens_conv_{'_'.join(sorted(conv_filter))}.xlsx")
    elif ano_base:
        caminho = Path(f"po_itens_{uf}_{ano_base}.xlsx")
    else:
        caminho = Path(f"po_itens_{uf}.xlsx")
    print(f"\n── FASE 4: Salvando Excel ─────────────────────────────────────────")
    salvar_excel(todas_rows, caminho, uf)

    vrpl_count = sum(1 for r in todas_rows if r[1] == "SIM")
    pb_count   = sum(1 for r in todas_rows if r[1] == "NÃO")
    print(f"\n  Resumo final:")
    print(f"    Itens VRPL : {vrpl_count}")
    print(f"    Itens PB   : {pb_count}")
    print(f"    Total      : {len(todas_rows)}")
    print("\nConcluído!")


if __name__ == "__main__":
    main()
