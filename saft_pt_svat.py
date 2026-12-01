"""Validações SVAT / taxonomias sobre um SAF-T (PT) 1.04_01 de contabilidade.

Uso:
    python -I saft_pt_svat.py <saft.xml|.zip> <saida.xlsx> [svat.xlsx]

Fontes (todas oficiais; o código de cada regra no Excel de saída diz qual):
  [P302]  Portaria n.º 302/2016, de 2 de dezembro (estrutura 1.04_01), págs. 9 a 11
          (tabela de contas) e 19 a 21 (movimentos) do PDF do Diário da República.
  [SVAT]  AT, «SVAT – Saldos e Demonstrações Financeiras por Taxonomia» (Excel, 3.ª versão,
          notas de janeiro de 2021; ficheiro no servidor da AT com data 29-01-2025).
          Folhas SNC_BASE, SNC_MICRO, LEGENDA, Notas e «Combinações». Não vem neste
          repositório: descarregar em Portal das Finanças > SAF-T (PT) > Selo de Validação
          AT (SVAT) e guardar em dados_svat/SVAT_Saldos_Demonst_Fin_Taxonomia.xlsx.
  [FAQ]   AT, Questões Frequentes > Outras Obrigações > SVAT > Questões Técnicas
          (n.os 2880 a 2885 e 2954 a 2957), lidas a 16-11-2026.

Classificação de cada ocorrência:
  ERRO   — contraria texto expresso da fonte.
  ALERTA — contraria um «saldo esperado» do ficheiro SVAT, ou é uma regra derivada
           (interpretação do autor, assinalada na coluna «Base»).
O envio do SAF-T da contabilidade para a IES só se aplica a períodos de 2027 e seguintes
(Lei 73-A/2025, art. 96.º, n.º 2, segundo o manual «Essencial IES 2026» da OCC). Até lá,
isto é controlo de qualidade, não rejeição pela AT.
"""
from __future__ import annotations

import collections
import decimal
import io
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

D = decimal.Decimal
ZERO = D("0")
TOL = D("0.005")
AQUI = os.path.dirname(os.path.abspath(__file__))
SVAT_DEFAULT = os.path.join(AQUI, "dados_svat", "SVAT_Saldos_Demonst_Fin_Taxonomia.xlsx")

# --------------------------------------------------------------------------------------
# Catálogo de regras: código -> (gravidade, descrição, base)
# --------------------------------------------------------------------------------------
REGRAS: dict[str, tuple[str, str, str]] = {
    "E01": ("ERRO", "TaxonomyReference tem de ser S, N, M ou O",
            "[P302] 2.1.1, pág. 9"),
    "E02": ("ERRO", "Não se exportam registos das classes de contas (AccountID de 1 dígito)",
            "[P302] 2.1, pág. 9"),
    "E03": ("ERRO", "GroupingCategory tem de ser GR, GA, GM, AR, AA ou AM",
            "[P302] 2.1.2.7, pág. 10"),
    "E04": ("ERRO", "Conta de movimento (GM) sem conta agregadora (GroupingCode vazio)",
            "[FAQ] 2881; [P302] 2.1.2.8, pág. 10"),
    "E05": ("ERRO", "GroupingCode aponta para conta que não existe no plano",
            "[P302] 2.1.2.8, pág. 10"),
    "E06": ("ERRO", "GroupingCode aponta para conta de movimento (GM usada como agregadora)",
            "[FAQ] 2882"),
    "E07": ("ERRO", "GroupingCode fora da estrutura hierárquica (AccountID não começa pela agregadora)",
            "[FAQ] 2883; [P302] 2.1.2.8, pág. 10"),
    "E08": ("ERRO", "Conta GM sem TaxonomyCode",
            "[P302] 2.1.2.9, pág. 11"),
    "E09": ("ERRO", "TaxonomyCode não existe na taxonomia do referencial indicado",
            "[P302] 2.1.2.9, pág. 11; [SVAT] folhas SNC_BASE / SNC_MICRO"),
    "E10": ("ERRO", "TaxonomyReference=O e TaxonomyCode diferente de 1",
            "[P302] 2.1.2.9, pág. 11"),
    "E11": ("ERRO", "Combinação taxonomia × conta SNC não admitida",
            "[SVAT] folhas «Combinações», Nota 2.5"),
    "E12": ("ERRO", "Lançamento em conta agregadora (GR/GA) ou inexistente no plano",
            "[FAQ] 2884 e 2885"),
    "E13": ("ERRO", "Movimento sem linha a débito ou sem linha a crédito",
            "[P302] 3.4.3.11, pág. 21; [FAQ] 2954 a)"),
    "E14": ("ERRO", "Movimento não balanceado (débitos ≠ créditos)",
            "[FAQ] 2954 b)"),
    "E15": ("ERRO", "TransactionID ≠ «TransactionDate JournalID DocArchivalNumber»",
            "[P302] 3.4.3.1, pág. 20"),
    "E16": ("ERRO", "TransactionID repetido, ou DocArchivalNumber repetido no mesmo diário",
            "[P302] 3.4.3.1, pág. 20; [FAQ] 2954 c)"),
    "E17": ("ERRO", "TransactionType fora de N/R/A/J ou Period fora de 1 a 16",
            "[P302] 3.4.3.2 e 3.4.3.7, pág. 20"),
    "E18": ("ERRO", "NumberOfEntries / TotalDebit / TotalCredit não batem com os movimentos",
            "[P302] 3.1 a 3.3, pág. 19"),
    "E19": ("ERRO", "CustomerID / SupplierID do movimento não existe na tabela de clientes / fornecedores",
            "[P302] 3.4.3.9 e 3.4.3.10, pág. 21"),
    "E20": ("ERRO", "Cliente / fornecedor com AccountID que não existe no plano de contas (nem é «Desconhecido»)",
            "[P302] 2.2.2, pág. 11, e 2.3.2 (conta-corrente no plano); 2.1.2.1, pág. 9 (todas as contas exportadas)"),
    "A01": ("ALERTA", "Saldo da conta contrário ao saldo esperado da taxonomia",
            "[SVAT] coluna «Saldo esperado» + LEGENDA"),
    "A02": ("ALERTA", "Saldo de abertura não nulo em taxonomia de compras / gastos / rendimentos / resultado",
            "[SVAT] Nota 3.2"),
    "A03": ("ALERTA", "Taxonomia de equivalência patrimonial (216/221/226) com soma credora",
            "[SVAT] Nota 3.3"),
    "A04": ("ALERTA", "Movimento de apuramento (A) com contas fora das classes 6, 7 e 8",
            "Derivada de [FAQ] 2956 (o quadro só tem transferências das classes 6, 7 e 8) — interpretação"),
    "A05": ("ALERTA", "Encerramento ≠ abertura + movimentos do ficheiro",
            "Derivada de [P302] 2.1.2.3–2.1.2.6, pág. 10, e nota do ponto 3, pág. 19 — "
            "só vale para ficheiro do período inteiro"),
    "A06": ("ALERTA", "Saldo da agregadora ≠ soma das contas filhas",
            "Derivada de [P302] 2.1, pág. 9 (saldos devedores e credores das subcontas evidenciados na agregadora)"),
    "A07": ("ALERTA", "Movimento em conta 21 sem CustomerID, ou em conta 22 sem SupplierID",
            "[FAQ] 2880; a Portaria só obriga em certos casos ([P302] 3.4.3.9/10) — interpretação"),
    "A08": ("ALERTA", "Conta 21 / 22 movimentada ou com saldo, sem cliente / fornecedor que a tenha como AccountID",
            "Derivada de [P302] 2.2.2 e 2.3.2 e [FAQ] 2880 — interpretação"),
    "A09": ("ALERTA", "Ficheiro sem movimentos de apuramento (A) e com contas das classes 6/7 com saldo",
            "[FAQ] 2956 (saldar gastos e rendimentos é obrigatório) — só é erro se o ficheiro for do fim do exercício"),
}

# Nota 3.2 do ficheiro SVAT: intervalos de taxonomias com saldo nulo esperado na abertura
NULO_ABERTURA = {
    "BASE": [(156, 164), (203, 208), (353, 505), (506, 642), (643, 645)],
    "MICRO": [(92, 97), (128, 132), (188, 260), (261, 330), (331, 332)],
}
# Nota 3.2: saldo nulo esperado ANTES do apuramento
NULO_ANTES_APUR = {
    "BASE": [(156, 164), (203, 208), (643, 643), (646, 646)],
    "MICRO": [(92, 97), (128, 132), (331, 331), (333, 333)],
}
MEP = {216, 221, 226}  # Nota 3.3 (SNC base)


def em_intervalos(t: int, ints) -> bool:
    return any(a <= t <= b for a, b in ints)


def dec(txt) -> decimal.Decimal:
    if txt is None or str(txt).strip() == "":
        return ZERO
    return D(str(txt).strip())


def fmt(x: decimal.Decimal) -> float:
    return float(x.quantize(D("0.01")))


# --------------------------------------------------------------------------------------
# Ficheiro SVAT da AT
# --------------------------------------------------------------------------------------
class Svat:
    def __init__(self, caminho: str):
        wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
        self.tax: dict[str, dict[int, dict]] = {}
        self.comb: dict[str, dict[int, list[str]]] = {}
        for chave, folha, folha_comb in (("BASE", "SNC_BASE", "SNC BASE Combinações"),
                                         ("MICRO", "SNC_MICRO", "SNC MICRO Combinações")):
            t = {}
            for row in list(wb[folha].iter_rows(values_only=True))[2:]:
                if row[0] is None or not str(row[0]).strip().isdigit():
                    continue
                cod = int(row[0])
                t[cod] = {
                    "snc": str(row[1] or "").strip(),
                    "desc": str(row[2] or "").strip(),
                    "classe": re.sub(r"^\(R\d\)\s*", "", str(row[4] or "").strip()),
                    "saldo": re.sub(r"^\(R\d\)\s*", "", str(row[5] or "").strip()),
                    "df_deb": str(row[6] or "").strip(),
                    "df_cred": str(row[7] or "").strip(),
                }
            self.tax[chave] = t
            c = collections.defaultdict(list)
            for row in list(wb[folha_comb].iter_rows(values_only=True))[3:]:
                if row[0] is None or row[1] is None:
                    continue
                s0, s1 = str(row[0]).strip(), str(row[1]).strip()
                if s0.isdigit() and re.fullmatch(r"\d+", s1):
                    c[int(s0)].append(s1)
            self.comb[chave] = dict(c)


# --------------------------------------------------------------------------------------
# Leitura do SAF-T
# --------------------------------------------------------------------------------------
def abrir(caminho: str):
    if caminho.lower().endswith(".zip"):
        z = zipfile.ZipFile(caminho)
        nomes = [n for n in z.namelist() if n.lower().endswith(".xml")]
        if len(nomes) != 1:
            sys.exit(f"ZIP deve ter exatamente um .xml (tem {len(nomes)})")
        return io.BytesIO(z.read(nomes[0]))
    return open(caminho, "rb")


def local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def ler_saft(caminho: str) -> dict:
    cab, contas, clientes, fornecedores, txs = {}, {}, {}, {}, []
    gl_tot = {}
    ref = None
    pilha: list[str] = []
    pilha_journal_id: list[str] = []
    with abrir(caminho) as fh:
        for ev, el in ET.iterparse(fh, events=("start", "end")):
            nome = local(el.tag)
            if ev == "start":
                pilha.append(nome)
                continue
            pilha.pop()
            pai = pilha[-1] if pilha else ""
            if pai == "Header":
                cab[nome] = (el.text or "").strip()
            elif nome == "TaxonomyReference" and pai == "GeneralLedgerAccounts":
                ref = (el.text or "").strip()
            elif nome == "Account" and pai == "GeneralLedgerAccounts":
                g = {local(c.tag): (c.text or "").strip() for c in el}
                contas[g.get("AccountID", "")] = g
                el.clear()
            elif nome == "Customer" and pai == "MasterFiles":
                clientes[(el.findtext("{*}CustomerID") or "").strip()] = (el.findtext("{*}AccountID") or "").strip()
                el.clear()
            elif nome == "Supplier" and pai == "MasterFiles":
                fornecedores[(el.findtext("{*}SupplierID") or "").strip()] = (el.findtext("{*}AccountID") or "").strip()
                el.clear()
            elif pai == "GeneralLedgerEntries" and nome in ("NumberOfEntries", "TotalDebit", "TotalCredit"):
                gl_tot[nome] = (el.text or "").strip()
            elif nome == "Transaction" and pai == "Journal":
                jid = pilha_journal_id[-1] if pilha_journal_id else ""
                t = {local(c.tag): (c.text or "").strip() for c in el if local(c.tag) != "Lines"}
                t["JournalID"] = jid
                linhas = []
                for ln in el.iter():
                    tl = local(ln.tag)
                    if tl in ("DebitLine", "CreditLine"):
                        acc = (ln.findtext("{*}AccountID") or "").strip()
                        if tl == "DebitLine":
                            linhas.append((acc, dec(ln.findtext("{*}DebitAmount")), ZERO, "D"))
                        else:
                            linhas.append((acc, ZERO, dec(ln.findtext("{*}CreditAmount")), "C"))
                t["_linhas"] = linhas
                txs.append(t)
                el.clear()
            elif nome == "JournalID" and pai == "Journal":
                pilha_journal_id.append((el.text or "").strip())
            elif nome == "Journal":
                if pilha_journal_id:
                    pilha_journal_id.pop()
                el.clear()
            elif nome in ("SourceDocuments",):
                el.clear()
    return {"cab": cab, "ref": ref, "contas": contas, "clientes": clientes,
            "fornecedores": fornecedores, "txs": txs, "gl_tot": gl_tot}


# --------------------------------------------------------------------------------------
# Validações
# --------------------------------------------------------------------------------------
def validar(s: dict, svat: Svat) -> list[dict]:
    oc: list[dict] = []

    def add(regra, objeto, detalhe, **valores):
        oc.append({"regra": regra, "objeto": objeto, "detalhe": detalhe, **valores})

    ref = s["ref"]
    contas = s["contas"]
    if ref not in ("S", "N", "M", "O"):
        add("E01", "GeneralLedgerAccounts", f"TaxonomyReference = {ref!r}")
    chave = "MICRO" if ref == "M" else ("BASE" if ref in ("S", "N") else None)
    tax = svat.tax.get(chave, {}) if chave else {}
    comb = svat.comb.get(chave, {}) if chave else {}

    # --- movimentos: somas por conta, apuramento, regras de transação
    mov = collections.defaultdict(lambda: [ZERO, ZERO])     # todas
    mov_a = collections.defaultdict(lambda: [ZERO, ZERO])   # só TransactionType=A
    tem_apur = False
    vistos_tid, vistos_arq = set(), set()
    n_tx, tot_d, tot_c = 0, ZERO, ZERO
    for t in s["txs"]:
        n_tx += 1
        tid = t.get("TransactionID", "")
        ttype = t.get("TransactionType", "")
        linhas = t["_linhas"]
        d = sum((l[1] for l in linhas), ZERO)
        c = sum((l[2] for l in linhas), ZERO)
        tot_d += d
        tot_c += c
        tipos = {l[3] for l in linhas}
        if tipos != {"D", "C"}:
            add("E13", tid, "sem linha a débito" if "D" not in tipos else "sem linha a crédito")
        if abs(d - c) > TOL:
            add("E14", tid, "débitos ≠ créditos", debito=fmt(d), credito=fmt(c), diferenca=fmt(d - c))
        esperado = f'{t.get("TransactionDate", "")} {t.get("JournalID", "")} {t.get("DocArchivalNumber", "")}'
        if tid != esperado:
            add("E15", tid, f"esperado «{esperado}»")
        if tid in vistos_tid:
            add("E16", tid, "TransactionID repetido")
        vistos_tid.add(tid)
        arq = (t.get("JournalID", ""), t.get("DocArchivalNumber", ""))
        if arq in vistos_arq:
            add("E16", tid, f"DocArchivalNumber {arq[1]} repetido no diário {arq[0]}")
        vistos_arq.add(arq)
        per = t.get("Period", "")
        if ttype not in ("N", "R", "A", "J") or not (per.isdigit() and 1 <= int(per) <= 16):
            add("E17", tid, f"TransactionType={ttype!r}, Period={per!r}")
        for k, tabela, nome in (("CustomerID", s["clientes"], "clientes"),
                                ("SupplierID", s["fornecedores"], "fornecedores")):
            v = t.get(k, "")
            if v and v not in tabela:
                add("E19", tid, f"{k} {v} não está na tabela de {nome}")
        fora_678 = set()
        sem_terceiro = set()
        for acc, deb, cred, _tipo in linhas:
            m = mov[acc]
            m[0] += deb
            m[1] += cred
            if ttype == "A":
                ma = mov_a[acc]
                ma[0] += deb
                ma[1] += cred
                if acc[:1] not in ("6", "7", "8"):
                    fora_678.add(acc)
            g = contas.get(acc)
            if g is None or g.get("GroupingCategory") not in ("GM", "AM"):
                add("E12", tid, f"linha na conta {acc} "
                    f"({'não existe no plano' if g is None else g.get('GroupingCategory')})")
            if acc.startswith("21") and not t.get("CustomerID") and acc not in sem_terceiro:
                sem_terceiro.add(acc)
                add("A07", tid, f"conta {acc} sem CustomerID no movimento")
            if acc.startswith("22") and not t.get("SupplierID") and acc not in sem_terceiro:
                sem_terceiro.add(acc)
                add("A07", tid, f"conta {acc} sem SupplierID no movimento")
        if ttype == "A":
            tem_apur = True
            if fora_678:
                add("A04", tid, "contas: " + ", ".join(sorted(fora_678)))

    gt = s["gl_tot"]
    if gt:
        if gt.get("NumberOfEntries", "") != str(n_tx):
            add("E18", "GeneralLedgerEntries", "NumberOfEntries", declarado=gt.get("NumberOfEntries"),
                calculado=n_tx)
        for k, v in (("TotalDebit", tot_d), ("TotalCredit", tot_c)):
            if abs(dec(gt.get(k)) - v) > TOL:
                add("E18", "GeneralLedgerEntries", k, declarado=gt.get(k), calculado=fmt(v))

    # --- plano de contas
    filhos = collections.defaultdict(list)
    for aid, g in contas.items():
        cat = g.get("GroupingCategory", "")
        gc = g.get("GroupingCode", "")
        if len(aid) == 1:
            add("E02", aid, "registo de classe exportado")
        if cat not in ("GR", "GA", "GM", "AR", "AA", "AM"):
            add("E03", aid, f"GroupingCategory = {cat!r}")
        if cat in ("GA", "GM", "AA", "AM"):
            if not gc:
                if cat == "GM":
                    add("E04", aid, "sem GroupingCode")
            elif gc not in contas:
                add("E05", aid, f"GroupingCode {gc} não existe")
            else:
                filhos[gc].append(aid)
                if contas[gc].get("GroupingCategory") in ("GM", "AM"):
                    add("E06", aid, f"agregadora {gc} é conta de movimento")
                if not aid.startswith(gc):
                    add("E07", aid, f"GroupingCode {gc} fora da hierarquia")
        if cat != "GM":
            continue
        tc = g.get("TaxonomyCode", "")
        if not tc:
            add("E08", aid, "sem TaxonomyCode")
            continue
        if ref == "O":
            if tc != "1":
                add("E10", aid, f"TaxonomyCode = {tc}")
            continue
        if not tc.isdigit() or int(tc) not in tax:
            add("E09", aid, f"TaxonomyCode {tc} não existe na taxonomia {chave}")
            continue
        ti = int(tc)
        codigos = comb.get(ti, [])
        if codigos and not any(aid.startswith(c) for c in codigos):
            add("E11", aid, f"taxonomia {ti} admite contas {'|'.join(codigos)}")

    # --- saldos (contas GM com taxonomia válida)
    soma_mep = collections.defaultdict(lambda: ZERO)
    for aid, g in contas.items():
        if g.get("GroupingCategory") != "GM":
            continue
        ab = dec(g.get("OpeningDebitBalance")) - dec(g.get("OpeningCreditBalance"))
        en = dec(g.get("ClosingDebitBalance")) - dec(g.get("ClosingCreditBalance"))
        md, mc = mov.get(aid, [ZERO, ZERO])
        if abs(ab + md - mc - en) > TOL:
            add("A05", aid, "abertura + movimentos ≠ encerramento", abertura=fmt(ab), debitos=fmt(md),
                creditos=fmt(mc), encerramento=fmt(en), diferenca=fmt(en - (ab + md - mc)))
        tc = g.get("TaxonomyCode", "")
        if ref == "O" or not tc.isdigit() or int(tc) not in tax:
            continue
        ti = int(tc)
        info = tax[ti]
        ad, ac = mov_a.get(aid, [ZERO, ZERO])
        antes = en - (ad - ac)
        se = info["saldo"]
        problema = None
        if se == "D" and en < -TOL:
            problema = "esperado devedor; está credor"
        elif se == "C" and en > TOL:
            problema = "esperado credor; está devedor"
        elif se == "Da":
            if antes < -TOL:
                problema = "esperado devedor antes do apuramento; está credor"
            elif tem_apur and abs(en) > TOL:
                problema = "esperado saldado após apuramento"
        elif se == "Ca":
            if antes > TOL:
                problema = "esperado credor antes do apuramento; está devedor"
            elif tem_apur and abs(en) > TOL:
                problema = "esperado saldado após apuramento"
        elif se in ("Dc", "Cc", "Sc") and tem_apur and (abs(antes) > TOL or abs(en) > TOL):
            problema = "esperado saldado antes e após apuramento"
        elif se == "Dc" and not tem_apur and en < -TOL:
            problema = "esperado devedor antes da transferência para inventários; está credor"
        elif se == "Cc" and not tem_apur and en > TOL:
            problema = "esperado credor antes da transferência para inventários; está devedor"
        elif se == "Sa1C" and tem_apur and abs(en) > TOL:
            problema = "esperado saldado após apuramento"
        if problema:
            add("A01", aid, f"taxonomia {ti} ({info['desc'][:60]}) — saldo esperado {se}: {problema}",
                antes_apuramento=fmt(antes), encerramento=fmt(en))
        if em_intervalos(ti, NULO_ABERTURA[chave]) and abs(ab) > TOL:
            add("A02", aid, f"taxonomia {ti}: abertura não nula", abertura=fmt(ab))
        if tem_apur and em_intervalos(ti, NULO_ANTES_APUR[chave]) and abs(antes) > TOL:
            add("A02", aid, f"taxonomia {ti}: saldo antes do apuramento não nulo",
                antes_apuramento=fmt(antes))
        if chave == "BASE" and ti in MEP:
            soma_mep[ti] += en
    for ti, v in soma_mep.items():
        if v < -TOL:
            add("A03", f"taxonomia {ti}", "soma das contas credora", encerramento=fmt(v))

    # --- clientes / fornecedores ↔ plano de contas
    for tabela, nome in ((s["clientes"], "cliente"), (s["fornecedores"], "fornecedor")):
        for tid_, acc in tabela.items():
            if acc and acc != "Desconhecido" and acc not in contas:
                add("E20", f"{nome} {tid_}", f"AccountID {acc} não existe no plano")
    usadas = set(s["clientes"].values()) | set(s["fornecedores"].values())
    for aid, g in contas.items():
        com_saldo = any(abs(dec(g.get(k))) > TOL for k in ("OpeningDebitBalance", "OpeningCreditBalance",
                                                            "ClosingDebitBalance", "ClosingCreditBalance"))
        if g.get("GroupingCategory") == "GM" and aid[:2] in ("21", "22") and aid not in usadas \
                and (aid in mov or com_saldo):
            add("A08", aid, "sem cliente/fornecedor com esta conta")

    # --- apuramento em falta
    if not tem_apur:
        n67 = sum(1 for aid, g in contas.items() if g.get("GroupingCategory") == "GM" and aid[:1] in ("6", "7")
                  and abs(dec(g.get("ClosingDebitBalance")) - dec(g.get("ClosingCreditBalance"))) > TOL)
        if n67:
            add("A09", "GeneralLedgerEntries", f"{n67} contas das classes 6/7 com saldo e nenhum movimento A")

    # --- agregadoras = soma das filhas (líquido)
    for pai, fs in filhos.items():
        g = contas[pai]
        if g.get("GroupingCategory") not in ("GR", "GA"):
            continue
        for lado_ab, lado_en in ((("OpeningDebitBalance", "OpeningCreditBalance"), "abertura"),
                                 (("ClosingDebitBalance", "ClosingCreditBalance"), "encerramento")):
            dk, ck = lado_ab
            vp = dec(g.get(dk)) - dec(g.get(ck))
            vf = sum((dec(contas[f].get(dk)) - dec(contas[f].get(ck)) for f in fs), ZERO)
            if abs(vp - vf) > TOL:
                add("A06", pai, f"{lado_en}: agregadora ≠ soma das filhas", agregadora=fmt(vp),
                    soma_filhas=fmt(vf), diferenca=fmt(vp - vf))
    s["_tem_apur"] = tem_apur
    s["_chave"] = chave
    return oc


# --------------------------------------------------------------------------------------
# Saída
# --------------------------------------------------------------------------------------
def gravar(s: dict, oc: list[dict], saida: str, origem: str):
    wb = openpyxl.Workbook()
    bold = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="1F4E79")

    def cab(ws, cols, larg):
        ws.append(cols)
        for c in ws[1]:
            c.font, c.fill = bold, fill
        for i, w in enumerate(larg):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
        ws.freeze_panes = "A2"

    cont = collections.Counter(o["regra"] for o in oc)
    ws = wb.active
    ws.title = "Resumo"
    h = s["cab"]
    for linha in (
        ["Ficheiro", os.path.basename(origem)],
        ["Empresa", h.get("CompanyName", "")],
        ["NIF", h.get("TaxRegistrationNumber", "")],
        ["Período", f'{h.get("StartDate", "")} a {h.get("EndDate", "")}'],
        ["Versão", h.get("AuditFileVersion", "")],
        ["Programa", f'{h.get("ProductID", "")} {h.get("ProductVersion", "")}'],
        ["TaxonomyReference", f'{s["ref"]} → taxonomia {s["_chave"] or "não codificada"}'],
        ["Contas no plano", len(s["contas"])],
        ["Movimentos", len(s["txs"])],
        ["Há movimentos de apuramento (A)", "sim" if s["_tem_apur"] else
         "não — as regras «após apuramento» e «saldado» não foram aplicadas"],
        ["Ocorrências ERRO", sum(v for k, v in cont.items() if k.startswith("E"))],
        ["Ocorrências ALERTA", sum(v for k, v in cont.items() if k.startswith("A"))],
    ):
        ws.append(linha)
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 90

    ws = wb.create_sheet("Regras")
    cab(ws, ["Código", "Gravidade", "Regra", "Base", "Ocorrências"], [8, 10, 80, 70, 12])
    for k, (grav, desc, base) in REGRAS.items():
        ws.append([k, grav, desc, base, cont.get(k, 0)])

    ws = wb.create_sheet("Ocorrências")
    extra = []
    for o in oc:
        for k in o:
            if k not in ("regra", "objeto", "detalhe") and k not in extra:
                extra.append(k)
    cab(ws, ["Código", "Gravidade", "Conta / movimento", "Detalhe"] + extra, [8, 10, 30, 90] + [16] * len(extra))
    for o in sorted(oc, key=lambda x: (x["regra"], x["objeto"])):
        ws.append([o["regra"], REGRAS[o["regra"]][0], o["objeto"], o["detalhe"]] + [o.get(k) for k in extra])
    for row in ws.iter_rows(min_row=2):
        row[3].alignment = Alignment(wrap_text=False)
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions
    wb.save(saida)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    origem, saida = sys.argv[1], sys.argv[2]
    svat = Svat(sys.argv[3] if len(sys.argv) > 3 else SVAT_DEFAULT)
    s = ler_saft(origem)
    if not s["contas"]:
        sys.exit("O ficheiro não tem tabela de contas (GeneralLedgerAccounts): não é SAF-T de contabilidade.")
    if s["cab"].get("AuditFileVersion") != "1.04_01":
        print(f'AVISO: versão {s["cab"].get("AuditFileVersion")}; as taxonomias só existem na 1.04_01.')
    oc = validar(s, svat)
    gravar(s, oc, saida, origem)
    cont = collections.Counter(o["regra"] for o in oc)
    print(f'{s["cab"].get("CompanyName", "")}: {len(s["contas"])} contas, {len(s["txs"])} movimentos, '
          f'apuramento={"sim" if s["_tem_apur"] else "não"}')
    for k in REGRAS:
        if cont.get(k):
            print(f"  {k} {REGRAS[k][0]:6} {cont[k]:6}  {REGRAS[k][1]}")
    print("Gravado:", saida)


if __name__ == "__main__":
    main()
