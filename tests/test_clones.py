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


if __name__ == "__main__":
    unittest.main()
