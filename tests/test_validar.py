"""Testes com um SAF-T inventado e uma taxonomia mínima (não usam o ficheiro da AT)."""
import os
import sys

import openpyxl
import pytest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)

import saft_pt_svat as m  # noqa: E402

EXEMPLO = os.path.join(RAIZ, "exemplos", "exemplo_sintetico.xml")


@pytest.fixture
def svat(tmp_path):
    """Excel com a mesma disposição do ficheiro SVAT da AT, só com três taxonomias."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    linhas = [(1, 11, "Caixa", None, "AC", "D", "", ""),
              (10, 2111, "Clientes gerais", None, "(R2) APC", "(R2) S2C", "", ""),
              (506, 711, "Vendas - Mercadorias", None, "RG", "Ca", "", "")]
    for folha in ("SNC_BASE", "SNC_MICRO"):
        ws = wb.create_sheet(folha)
        ws.append(["título"])
        ws.append(["Taxonomy Code", "Código SNC SVAT", "Descrição", "Obs", "Classe", "Saldo esperado", "D", "C"])
        for linha in linhas:
            ws.append(linha)
    for folha in ("SNC BASE Combinações", "SNC MICRO Combinações"):
        ws = wb.create_sheet(folha)
        ws.append(["título"])
        ws.append([None])
        ws.append(["Taxonomy Code", "Código SNC"])
        for linha in linhas:
            ws.append(linha[:2])
    caminho = tmp_path / "svat.xlsx"
    wb.save(caminho)
    return m.Svat(str(caminho))


def regras(caminho, svat):
    return {o["regra"] for o in m.validar(m.ler_saft(str(caminho)), svat)}


def alterado(tmp_path, antigo, novo):
    with open(EXEMPLO, encoding="utf-8") as fh:
        xml = fh.read()
    assert antigo in xml
    destino = tmp_path / "alterado.xml"
    destino.write_text(xml.replace(antigo, novo, 1), encoding="utf-8")
    return destino


def test_exemplo_so_tem_o_alerta_de_apuramento(svat):
    # Janeiro, sem movimentos de apuramento: a única ocorrência é o alerta A09.
    assert regras(EXEMPLO, svat) == {"A09"}


def test_movimento_nao_balanceado(svat, tmp_path):
    f = alterado(tmp_path, "<CreditAmount>100.00</CreditAmount>", "<CreditAmount>90.00</CreditAmount>")
    assert {"E14", "E18"} <= regras(f, svat)


def test_conta_de_movimento_sem_taxonomia(svat, tmp_path):
    f = alterado(tmp_path, "<TaxonomyCode>506</TaxonomyCode>", "")
    assert "E08" in regras(f, svat)


def test_taxonomia_inexistente(svat, tmp_path):
    f = alterado(tmp_path, "<TaxonomyCode>506</TaxonomyCode>", "<TaxonomyCode>999</TaxonomyCode>")
    assert "E09" in regras(f, svat)


def test_combinacao_taxonomia_conta_nao_admitida(svat, tmp_path):
    f = alterado(tmp_path, "<TaxonomyCode>506</TaxonomyCode>", "<TaxonomyCode>1</TaxonomyCode>")
    assert "E11" in regras(f, svat)


def test_transaction_id_mal_formado(svat, tmp_path):
    f = alterado(tmp_path, "<TransactionID>2026-01-15 VD 1</TransactionID>",
                 "<TransactionID>VD-1</TransactionID>")
    assert "E15" in regras(f, svat)


def test_lancamento_em_conta_agregadora(svat, tmp_path):
    f = alterado(tmp_path, "<AccountID>711</AccountID>\n            <SystemEntryDate>",
                 "<AccountID>71</AccountID>\n            <SystemEntryDate>")
    assert "E12" in regras(f, svat)


def test_cliente_desconhecido(svat, tmp_path):
    f = alterado(tmp_path, "<CustomerID>C1</CustomerID>\n        <Lines>",
                 "<CustomerID>C9</CustomerID>\n        <Lines>")
    assert "E19" in regras(f, svat)
