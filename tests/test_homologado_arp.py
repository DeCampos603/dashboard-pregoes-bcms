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
        def falso(p):
            # só a primeira fatia (jan-jun/2025) tem atas
            if p["dataVigenciaInicialMin"] != "2025-01-01":
                return {"totalPaginas": 1, "resultado": []}
            return paginas[p["pagina"]]
        with mock.patch.object(ha, "_get", side_effect=falso) as g:
            r = ha.consultar_pregao("160321", "90001/2025", date(2025, 12, 23))
        self.assertEqual(r["valor"], 1500.5)
        self.assertEqual(r["n_atas"], 2)
        self.assertEqual(r["n_itens"], 5)
        params = g.call_args_list[0].args[0]
        self.assertEqual(params["codigoUnidadeGerenciadora"], "160321")
        # janela: do ano do pregão até dois anos depois, em fatias <= 365 dias
        chamadas = [c.args[0] for c in g.call_args_list]
        self.assertEqual(chamadas[0]["dataVigenciaInicialMin"], "2025-01-01")
        self.assertEqual(max(c["dataVigenciaInicialMax"] for c in chamadas), "2027-12-31")
        for c in chamadas:
            dias = (date.fromisoformat(c["dataVigenciaInicialMax"]) - date.fromisoformat(c["dataVigenciaInicialMin"])).days
            self.assertLess(dias, 365)
        self.assertEqual(r["fonte"], "Compras.gov.br (soma das atas do pregão)")
        self.assertIsNone(r["valor_pncp"])

    def test_prefere_pregao_quando_numero_repete_em_outra_modalidade(self):
        dados = {"totalPaginas": 1, "resultado": [
            _ata("90001", "2025", 100.0, 1, "1", modalidade="PREGÃO"),
            _ata("90001", "2025", 50.0, 1, "2", modalidade="DISPENSA"),
        ]}
        with mock.patch.object(ha, "_get", return_value=dados):
            r = ha.consultar_pregao("1", "90001/2025", date(2025, 1, 1))
        self.assertEqual(r["valor"], 100.0)


class TestPncp(unittest.TestCase):
    def _dados(self):
        a = _ata("90001", "2025", 1330750.0, 4, "93001/2025")
        a["numeroControlePncpCompra"] = "09591924000100-1-000123/2025"
        return {"totalPaginas": 1, "resultado": [a]}

    def test_usa_homologado_do_pncp_e_guarda_soma_das_atas(self):
        pn = {"valor": 5163671.75, "estimado": 10337500.0, "situacao": "Divulgada no PNCP",
              "controle": "09591924000100-1-000123/2025"}
        with mock.patch.object(ha, "_get", return_value=self._dados()), \
             mock.patch.object(ha, "_homologado_pncp", return_value=pn) as hp:
            r = ha.consultar_pregao("160321", "90001/2025", date(2025, 12, 23))
        hp.assert_called_once_with("09591924000100-1-000123/2025")
        self.assertEqual(r["valor"], 5163671.75)
        self.assertEqual(r["valor_atas"], 1330750.0)
        self.assertTrue(ha.diverge(r))

    def test_pncp_falha_usa_atas(self):
        with mock.patch.object(ha, "_get", return_value=self._dados()), \
             mock.patch.object(ha, "_homologado_pncp", side_effect=RuntimeError("x")):
            r = ha.consultar_pregao("160321", "90001/2025", date(2025, 12, 23))
        self.assertEqual(r["valor"], 1330750.0)
        self.assertFalse(ha.diverge(r))

    def test_le_id_de_controle_e_campo_do_pncp(self):
        with mock.patch.object(ha, "_get_url", return_value={"valorTotalHomologado": 10.5,
                                                             "valorTotalEstimado": 20,
                                                             "situacaoCompraNome": "Divulgada"}) as g:
            r = ha._homologado_pncp("09591924000100-1-000123/2025")
        self.assertEqual(g.call_args.args[0],
                         "https://pncp.gov.br/api/consulta/v1/orgaos/09591924000100/compras/2025/123")
        self.assertEqual(r["valor"], 10.5)
        self.assertIsNone(ha._homologado_pncp("lixo"))

    def test_fatias_cobrem_tudo_sem_buraco_nem_sobra(self):
        fs = ha.fatias(date(2025, 1, 1), date(2027, 12, 31))
        self.assertEqual(fs[0][0], date(2025, 1, 1))
        self.assertEqual(fs[-1][1], date(2027, 12, 31))
        for (a1, b1), (a2, _) in zip(fs, fs[1:]):
            self.assertEqual((a2 - b1).days, 1)
        self.assertTrue(all((b - a).days < 365 for a, b in fs))

    def test_janela_inclui_inicio_fora_do_padrao(self):
        self.assertEqual(ha.janela(2024, date(2027, 3, 1)), (date(2024, 1, 1), date(2027, 3, 1)))


class TestAtualizar(unittest.TestCase):
    def test_falha_mantem_valor_anterior_do_cache(self):
        with tempfile.TemporaryDirectory() as d:
            caminho = os.path.join(d, "c.json")
            antigo = {"A · 1/2025": {"valor": 10.0, "n_atas": 1, "janela": ["2025-01-01", "2027-12-31"]},
                      "C · 3/2025": {"valor": 99.0, "n_atas": 1}}   # formato antigo: descartado
            with open(caminho, "w", encoding="utf-8") as f:
                json.dump(antigo, f)
            pregoes = {"A · 1/2025": ("A", "1/2025", date(2025, 1, 1)),
                       "B · 2/2025": ("B", "2/2025", date(2025, 1, 1))}

            def falso(ger, pregao, ini):
                if ger == "A":
                    raise RuntimeError("timeout")
                return {"valor": 20.0, "n_atas": 1, "n_itens": 1, "atas": ["x"], "janela": ["a", "b"],
                        "consultado_em": "2026-12-14", "fonte": "t"}

            with mock.patch.object(ha, "consultar_pregao", side_effect=falso):
                cache = ha.atualizar(pregoes, caminho, log=lambda *_: None)
            self.assertEqual(cache["A · 1/2025"]["valor"], 10.0)
            self.assertEqual(cache["B · 2/2025"]["valor"], 20.0)
            self.assertNotIn("C · 3/2025", cache)
            with open(caminho, encoding="utf-8") as f:
                self.assertEqual(json.load(f), cache)

    def test_desligado_por_variavel(self):
        with mock.patch.dict(os.environ, {"ARP_HOMOLOGADO": "0"}), \
             mock.patch.object(ha, "consultar_pregao") as c:
            ha.atualizar({"A · 1/2025": ("A", "1/2025", date(2025, 1, 1))}, "/nao/existe.json")
        c.assert_not_called()


if __name__ == "__main__":
    unittest.main()
