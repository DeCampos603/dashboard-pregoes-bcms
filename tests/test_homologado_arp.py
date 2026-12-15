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
            # só a primeira fatia (2025) tem atas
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
            self.assertLessEqual(dias, ha.JANELA_MAX_DIAS)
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
        self.assertTrue(all((b - a).days <= ha.JANELA_MAX_DIAS for a, b in fs))
        self.assertEqual(len(fs), 3)                       # 3 anos = 3 chamadas
        self.assertEqual(len(ha.fatias(date(2024, 1, 1), date(2026, 12, 31))), 3)  # 1.096 dias (29/fev) também

    def test_janela_inclui_inicio_fora_do_padrao(self):
        self.assertEqual(ha.janela(2024, date(2027, 3, 1)), (date(2024, 1, 1), date(2027, 3, 1)))


class TestRede(unittest.TestCase):
    """_get_url: 429 espera e repete; 400 não repete; nada de rede de verdade."""

    def setUp(self):
        self.sono = mock.patch.object(ha.time, "sleep").start()
        self.addCleanup(mock.patch.stopall)

    @staticmethod
    def _http(code, retry_after=None):
        import email.message
        h = email.message.Message()
        if retry_after:
            h["Retry-After"] = retry_after
        return ha.urllib.error.HTTPError("http://x", code, "erro", h, None)

    @staticmethod
    def _ok(dados):
        r = mock.MagicMock()
        r.read.return_value = json.dumps(dados).encode()
        r.__enter__.return_value = r
        return r

    def test_429_espera_e_repete_ate_dar_certo(self):
        with mock.patch.object(ha.urllib.request, "urlopen",
                               side_effect=[self._http(429), self._http(429, "40"), self._ok({"a": 1})]) as u:
            self.assertEqual(ha._get_url("http://x/y"), {"a": 1})
        self.assertEqual(u.call_count, 3)
        esperas = [c.args[0] for c in self.sono.call_args_list if c.args[0] >= ha.ESPERA_429_S]
        self.assertEqual(esperas, [15, 40])        # 15 s × 1; depois o Retry-After (40 > 30)

    def test_429_nao_gasta_tentativas_de_erro_comum(self):
        seq = [self._http(429)] * (ha.TENTATIVAS_429 - 1) + [self._ok({"ok": True})]
        with mock.patch.object(ha.urllib.request, "urlopen", side_effect=seq):
            self.assertEqual(ha._get_url("http://x/y"), {"ok": True})

    def test_429_sem_fim_desiste(self):
        with mock.patch.object(ha.urllib.request, "urlopen", side_effect=self._http(429)) as u:
            with self.assertRaises(RuntimeError):
                ha._get_url("http://x/y")
        self.assertEqual(u.call_count, ha.TENTATIVAS_429)

    def test_400_nao_repete(self):
        with mock.patch.object(ha.urllib.request, "urlopen", side_effect=self._http(400)) as u:
            with self.assertRaises(RuntimeError):
                ha._get_url("http://x/y")
        self.assertEqual(u.call_count, 1)

    def test_intervalo_entre_chamadas_ao_mesmo_servidor(self):
        ha._ultima_chamada.clear()
        with mock.patch.object(ha.urllib.request, "urlopen", side_effect=lambda *a, **k: self._ok({})):
            ha._get_url("http://h1/a")
            ha._get_url("http://h1/b")
        self.assertTrue(any(0 < c.args[0] <= ha.INTERVALO_S for c in self.sono.call_args_list))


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

    def test_sequencial_mais_antigo_primeiro_e_orcamento(self):
        with tempfile.TemporaryDirectory() as d:
            caminho = os.path.join(d, "c.json")
            with open(caminho, "w", encoding="utf-8") as f:
                json.dump({"A · 1/2025": {"valor": 1.0, "n_atas": 1, "janela": ["x"], "consultado_em": "2026-12-10"},
                           "B · 2/2025": {"valor": 2.0, "n_atas": 1, "janela": ["x"], "consultado_em": "2026-12-01"}}, f)
            pregoes = {k: (k[0], k[4:], date(2025, 1, 1)) for k in ("A · 1/2025", "B · 2/2025", "C · 3/2025")}
            ordem = []

            def falso(ger, pregao, ini):
                ordem.append(ger)
                return {"valor": 9.0, "n_atas": 1, "janela": ["x"], "consultado_em": "2026-12-14"}

            with mock.patch.object(ha, "consultar_pregao", side_effect=falso):
                ha.atualizar(pregoes, caminho, log=lambda *_: None)
            self.assertEqual(ordem, ["C", "B", "A"])          # nunca consultado, depois o mais velho
            ordem.clear()
            with mock.patch.object(ha, "consultar_pregao", side_effect=falso), \
                 mock.patch.object(ha, "ORCAMENTO_S", -1):
                cache = ha.atualizar(pregoes, caminho, log=lambda *_: None)
            self.assertEqual(ordem, [])                       # orçamento estourado: mantém o cache
            self.assertEqual(cache["A · 1/2025"]["valor"], 9.0)

    def test_desligado_por_variavel(self):
        with mock.patch.dict(os.environ, {"ARP_HOMOLOGADO": "0"}), \
             mock.patch.object(ha, "consultar_pregao") as c:
            ha.atualizar({"A · 1/2025": ("A", "1/2025", date(2025, 1, 1))}, "/nao/existe.json")
        c.assert_not_called()


if __name__ == "__main__":
    unittest.main()
