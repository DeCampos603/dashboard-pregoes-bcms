# -*- coding: utf-8 -*-
"""Compra gravada sob a gerenciadora errada (clone do extrator): regra por id
de compra + linha "Gerenciadora", nunca pelo número do pregão."""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import gerar_dashboard as g  # noqa: E402

LINK = "https://contratos.sistema.gov.br/compras/{c}/itens/{i}/show"


def _item(ger, pregao, compra, item, ger_tela, carona="160329 - BCMS"):
    """Linhas de um item como o robô grava: uma por UASG da tabela de unidades."""
    ln = LINK.format(c=compra, i=item)
    base = {"UASG_Gerenciadora": ger, "Pregão": pregao, "Link_Item": ln, "Nr Item": item}
    return [dict(base, **{"UASG": f"{ger_tela} - ORGAO", "Tipo UASG": "Gerenciadora"}),
            dict(base, **{"UASG": carona, "Tipo UASG": "Carona"})]


class TestClones(unittest.TestCase):
    def test_mesmo_numero_em_uasgs_diferentes_nao_e_clone(self):
        linhas = (_item("160274", "90001_2025", 900, 1, "160274")
                  + _item("160321", "90001_2025", 766562, 1, "160321")
                  + _item("160307", "90001_2025", 901, 1, "160307"))
        self.assertEqual(g._clones(linhas), {})
        self.assertEqual(len(g.remover_clones(linhas, log=lambda *_: None)), len(linhas))

    def test_mesma_compra_sob_duas_gerenciadoras_tira_a_que_a_tela_desmente(self):
        dono = _item("160321", "90001_2025", 766562, 2, "160321")
        copia = _item("160274", "90001_2025", 766562, 2, "160321")
        real_160274 = _item("160274", "90002_2025", 555, 1, "160274")
        avisos = []
        fica = g.remover_clones(dono + copia + real_160274, log=avisos.append)
        self.assertEqual(g._clones(dono + copia), {("160274 · 90001/2025", "766562"): "160321 · 90001/2025"})
        self.assertEqual(fica, dono + real_160274)
        self.assertEqual(len(avisos), 1)
        self.assertIn("766562", avisos[0])

    def test_clone_com_numero_diferente_do_dono(self):
        # 160277 · 90002/2025 era cópia de 160279 · 90002/2025 (compra 820264)
        dono = _item("160279", "90002_2025", 820264, 1, "160279")
        copia = _item("160277", "90002_2025", 820264, 1, "160279")
        self.assertEqual(g._clones(dono + copia), {("160277 · 90002/2025", "820264"): "160279 · 90002/2025"})

    def test_sem_dono_claro_nao_mexe(self):
        a = _item("160001", "1_2025", 7, 1, "160999")
        b = _item("160002", "1_2025", 7, 1, "160999")
        self.assertEqual(g._clones(a + b), {})

    def test_compra_id_e_codigo_da_uasg(self):
        self.assertEqual(g._compra_id(LINK.format(c=766562, i=9)), "766562")
        self.assertEqual(g._compra_id("sem link"), "")
        self.assertEqual(g._cod_uasg("160321 - ECT"), "160321")
        self.assertEqual(g._cod_uasg(None), "")


class TestLimiteAdesao(unittest.TestCase):
    def test_piso_em_quantidade_inteira(self):
        self.assertEqual(g.limite_adesao_unidades(23), 11)     # 160040 · 31/2026
        self.assertEqual(g.limite_adesao_unidades(38), 19)
        self.assertEqual(g.limite_adesao_unidades(5), 2)       # 3/5 (60%) passa do limite
        self.assertEqual(g.limite_adesao_unidades(1), 0)

    def test_fracionaria_fica_exata(self):
        self.assertAlmostEqual(g.limite_adesao_unidades(2.5), 1.25)
        self.assertEqual(g.limite_adesao_unidades(0), 0)


class TestStatusAdesaoSag(unittest.TestCase):
    """Separação entre saldo p/ empenho zerado (vermelho) e limite 50% aderido (âmbar)."""

    @staticmethod
    def _linha_carona(ger, pregao, nr, qhom, qaut, saldo, vu=1.0):
        return {
            "UASG": "160329 - BCMS",
            "UASG_Gerenciadora": ger,
            "Pregão": pregao,
            "Tipo UASG": "Carona",
            "Nr Item": nr,
            "Descrição detalhada": f"Item {nr}",
            "Fornecedor": "00.000.000/0001-00 - FORN TESTE",
            "Qtd Homologada": qhom,
            "Qtd. Autorizada": qaut,
            "Qtd. Saldo": saldo,
            "Val. Unitário": vu,
            "Início Vig Ata": "01/01/2026",
            "Fim Vig Ata": "31/12/2027",
            "Status_Ata": "Vigente",
            "Data_Coleta": "17/12/2026",
            "Link_Item": LINK.format(c=int(ger), i=nr),
        }

    def test_separa_saldo_zerado_de_limite_50(self):
        linhas = [
            # 1) Atingiu 50%, mas saldo 100% livre (caso 160265 · 90002/2025 e 160362 · 90005/2025)
            self._linha_carona("160265", "90002_2025", 1, 700000, 350000, 350000, 0.82),
            # 2) Abaixo de 50%, mas 100% empenhado (caso 160069 · 90007/2025)
            self._linha_carona("160069", "90007_2025", 4, 97, 5, 0, 100.0),
            # 3) Atingiu 50% (piso 11/23) E 100% empenhado (caso 160040 · 31/2026)
            self._linha_carona("160040", "31_2026", 42, 23, 11, 0, 500.0),
            # 4) Abaixo de 50% E ainda com saldo livre
            self._linha_carona("160321", "90001_2025", 1, 100, 20, 10, 50.0),
        ]
        m = g.etl(linhas, uasgs={"160329"}, incluir_rede_omds=False)
        por_chave = {p["key"]: p for p in m["sag_caronas"]}

        p1 = por_chave["160265 · 90002/2025"]
        self.assertFalse(p1["saldo_zerado"])
        self.assertFalse(p1["esgotado"])
        self.assertTrue(p1["limite_50_atingido"])

        p2 = por_chave["160069 · 90007/2025"]
        self.assertTrue(p2["saldo_zerado"])
        self.assertTrue(p2["esgotado"])
        self.assertFalse(p2["limite_50_atingido"])

        p3 = por_chave["160040 · 31/2026"]
        self.assertTrue(p3["saldo_zerado"])
        self.assertTrue(p3["limite_50_atingido"])

        p4 = por_chave["160321 · 90001/2025"]
        self.assertFalse(p4["saldo_zerado"])
        self.assertFalse(p4["limite_50_atingido"])

        html_out = g._tabela_sag_caronas(m["sag_caronas"])
        tr1 = [ln for ln in html_out.splitlines() if "160265 · 90002/2025" in ln][0]
        self.assertNotIn('class="sag-esgotado"', tr1)
        self.assertNotIn("Saldo p/ empenho zerado", tr1)
        self.assertIn("Limite 50% aderido", tr1)

        tr2 = [ln for ln in html_out.splitlines() if "160069 · 90007/2025" in ln][0]
        self.assertIn('class="sag-esgotado"', tr2)
        self.assertIn("Saldo p/ empenho zerado", tr2)
        self.assertNotIn("Limite 50% aderido", tr2)

        tr3 = [ln for ln in html_out.splitlines() if "160040 · 31/2026" in ln][0]
        self.assertIn('class="sag-esgotado"', tr3)
        self.assertIn("Saldo p/ empenho zerado", tr3)
        self.assertIn("Limite 50% aderido", tr3)

        tr4 = [ln for ln in html_out.splitlines() if "160321 · 90001/2025" in ln][0]
        self.assertNotIn('class="sag-esgotado"', tr4)
        self.assertNotIn("Saldo p/ empenho zerado", tr4)
        self.assertNotIn("Limite 50% aderido", tr4)


if __name__ == "__main__":
    unittest.main()
