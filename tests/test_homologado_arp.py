# -*- coding: utf-8 -*-
"""Testes sem rede do homologado do pregão (homologado_arp)."""
import json
import os
import sys
import tempfile
import unittest
from datetime import date
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import homologado_arp as ha  # noqa: E402


def _ata(num, ano, valor, itens, ata, excluida=False, modalidade="PREGÃO"):
    return {"numeroCompra": num, "anoCompra": ano, "valorTotal": valor,
            "quantidadeItens": itens, "numeroAtaRegistroPreco": ata,
            "numeroControlePncpAta": f"x-{ata}", "ataExcluido": excluida,
            "nomeModalidadeCompra": modalidade}


class TestConsultarPregao(unittest.TestCase):
    def test_soma_atas_do_pregao_e_ignora_outros(self):
        paginas = {
            1: {"totalPaginas": 2, "resultado": [
                _ata("90001", "2025", 1000.0, 3, "00010/2025"),
                _ata("90002", "2025", 9999.0, 9, "00011/2025"),      # outro pregão
                _ata("90001", "2024", 8888.0, 8, "00012/2024"),      # outro ano
            ]},
            2: {"totalPaginas": 2, "resultado": [
                _ata("00090001", "2025", 500.5, 2, "00013/2025"),
                _ata("90001", "2025", 700.0, 1, "00014/2025", excluida=True),
                _ata("90001", "2025", 1000.0, 3, "00010/2025"),      # repetida
            ]},
        }
        with mock.patch.object(ha, "_get", side_effect=lambda p: paginas[p["pagina"]]) as g:
            r = ha.consultar_pregao("160321", "90001/2025", date(2025, 12, 23))
        self.assertEqual(r["valor"], 1500.5)
        self.assertEqual(r["n_atas"], 2)
        self.assertEqual(r["n_itens"], 5)
        params = g.call_args_list[0].args[0]
        self.assertEqual(params["codigoUnidadeGerenciadora"], "160321")
        self.assertEqual(params["dataVigenciaInicialMin"], "2025-10-24")
        self.assertEqual(params["dataVigenciaInicialMax"], "2026-02-21")

    def test_prefere_pregao_quando_numero_repete_em_outra_modalidade(self):
        dados = {"totalPaginas": 1, "resultado": [
            _ata("90001", "2025", 100.0, 1, "1", modalidade="PREGÃO"),
            _ata("90001", "2025", 50.0, 1, "2", modalidade="DISPENSA"),
        ]}
        with mock.patch.object(ha, "_get", return_value=dados):
            r = ha.consultar_pregao("1", "90001/2025", date(2025, 1, 1))
        self.assertEqual(r["valor"], 100.0)


class TestAtualizar(unittest.TestCase):
    def test_falha_mantem_valor_anterior_do_cache(self):
        with tempfile.TemporaryDirectory() as d:
            caminho = os.path.join(d, "c.json")
            antigo = {"A · 1/2025": {"valor": 10.0, "n_atas": 1}}
            with open(caminho, "w", encoding="utf-8") as f:
                json.dump(antigo, f)
            pregoes = {"A · 1/2025": ("A", "1/2025", date(2025, 1, 1)),
                       "B · 2/2025": ("B", "2/2025", date(2025, 1, 1))}

            def falso(ger, pregao, ini):
                if ger == "A":
                    raise RuntimeError("timeout")
                return {"valor": 20.0, "n_atas": 1, "n_itens": 1, "atas": ["x"],
                        "consultado_em": "2026-12-14", "fonte": "t"}

            with mock.patch.object(ha, "consultar_pregao", side_effect=falso):
                cache = ha.atualizar(pregoes, caminho, log=lambda *_: None)
            self.assertEqual(cache["A · 1/2025"]["valor"], 10.0)
            self.assertEqual(cache["B · 2/2025"]["valor"], 20.0)
            with open(caminho, encoding="utf-8") as f:
                self.assertEqual(json.load(f), cache)

    def test_desligado_por_variavel(self):
        with mock.patch.dict(os.environ, {"ARP_HOMOLOGADO": "0"}), \
             mock.patch.object(ha, "consultar_pregao") as c:
            ha.atualizar({"A · 1/2025": ("A", "1/2025", date(2025, 1, 1))}, "/nao/existe.json")
        c.assert_not_called()


if __name__ == "__main__":
    unittest.main()
