"""Testes do JMSFicha. Rodam em qualquer sistema: as bibliotecas do Windows/GUI são
substituídas por stubs; o fluxo real (leitura de entradas, _processar_ano,
organizar_pdf_temporario, executar, main e Retorno) é exercitado sem mock.

O "PDF" gerado nos testes é um arquivo de texto; extrair_texto_pdf é trocada por
uma leitura simples desse texto (o parser de nome/ano é o original).

    python -m unittest discover -s tests -v
"""
import contextlib
import ctypes
import io
import json
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest import mock

SRC = Path(__file__).resolve().parents[1] / "src"
sys.path.insert(0, str(SRC))

# ---- stubs das dependências indisponíveis fora do Windows ------------------
ctypes.windll = mock.MagicMock()
ctypes.WINFUNCTYPE = lambda *a, **k: (lambda f: f)
for nome in ("win32print", "pyautogui", "fitz", "psutil", "pywinauto", "pyperclip"):
    sys.modules.setdefault(nome, mock.MagicMock())
sys.modules["pywinauto"].Desktop = mock.MagicMock()

import main as jms  # noqa: E402
from contrato import Retorno, parse_periodo  # noqa: E402
from openpyxl import Workbook  # noqa: E402

NOMES = {"1111": "ANA SOUZA", "2222": "BRUNO LIMA", "3333": "CARLA DIAS"}


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.downloads = self.tmp / "dl"
        self.downloads.mkdir()
        self.servidores = self.tmp / "Servidores"
        self.servidores.mkdir()
        self.estado = {"mat": None, "ano": None, "falhar": set(), "nome": dict(NOMES)}
        self.patches = [
            mock.patch.object(jms, "CAMINHO_TEMPORARIO", self.downloads / "temporario.pdf"),
            mock.patch.object(jms, "PASTA_SERVIDORES", self.servidores),
            mock.patch.object(jms, "PASTA_DESTINO_FIXA", None),
            mock.patch.object(jms, "RETORNO", Retorno(None)),
            mock.patch.object(jms, "PERF_ATIVO", False),
            mock.patch.object(jms.time, "sleep", lambda *_: None),
            mock.patch.object(jms, "abrir_jms", lambda: True),
            mock.patch.object(jms, "login", lambda: True),
            mock.patch.object(jms, "abrir_janela_interna", lambda: True),
            mock.patch.object(jms, "verificar_janela_interna", lambda *_: True),
            mock.patch.object(jms, "fechar_jms", lambda: None),
            mock.patch.object(jms, "gerarFicha", self.fake_gerar),
            mock.patch.object(jms, "tratar_saida_impressao", lambda: True),
            mock.patch.object(jms, "extrair_texto_pdf", self.fake_extrair),
            mock.patch.object(jms, "avancar_para_proximo_ano", lambda: True),
            mock.patch.object(jms, "preparar_proxima_matricula", lambda: True),
            mock.patch.object(jms, "definir_impressora", lambda: True),
        ]
        for p in self.patches:
            p.start()
        self.addCleanup(lambda: [p.stop() for p in self.patches])

    # simula o Folha: grava o "PDF" temporário com o texto no modelo antigo
    def fake_gerar(self, matricula, ano):
        if (matricula, ano) in self.estado["falhar"]:
            return  # nada é salvo -> organizar falha (PDF temporário ausente)
        nome = self.estado["nome"][matricula]
        jms.CAMINHO_TEMPORARIO.write_text(
            f"Relatório da Ficha Financeira {ano}\nMatricula: {matricula} {nome}\nCargo: X\n",
            encoding="utf-8")

    def fake_extrair(self, caminho):
        return Path(caminho).read_text(encoding="utf-8")

    def rodar_main(self, *argv):
        with mock.patch.object(sys, "argv", ["main.py", *argv]), \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            return jms.main()

    def rodar_main_invalido(self, *argv):
        with mock.patch.object(sys, "argv", ["main.py", *argv]), \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit) as cm:
                jms.main()
        self.assertEqual(cm.exception.code, 2)

    def retorno(self, nome="ret.json"):
        return json.loads((self.tmp / nome).read_text(encoding="utf-8"))

    def pdfs(self, base):
        return sorted(str(p.relative_to(base)) for p in base.rglob("*.pdf"))


class TestEntradas(Base):
    def test_planilha_periodo_aaaa_aaaa(self):
        wb = Workbook(); ws = wb.active
        ws.append(["matricula", "periodo"])
        ws.append(["1111", "2007-2008"]); ws.append(["2222", "2005-2005"]); ws.append(["1111", "2008-2009"])
        arq = self.tmp / "p.xlsx"; wb.save(arq)
        self.assertEqual(jms.ler_planilha(arq), [("1111", [2007, 2008, 2009]), ("2222", [2005])])

    def test_planilha_formato_antigo_com_datas(self):
        from datetime import date
        wb = Workbook(); ws = wb.active
        ws.append(["m", "i", "f"]); ws.append(["1111", date(2007, 3, 1), date(2008, 5, 1)])
        arq = self.tmp / "d.xlsx"; wb.save(arq)
        self.assertEqual(jms.ler_planilha(arq), [("1111", [2007, 2008])])

    def test_planilha_executa_e_gera_pdfs(self):
        wb = Workbook(); ws = wb.active
        ws.append(["m", "p"]); ws.append(["1111", "2007-2008"])
        arq = self.tmp / "p.xlsx"; wb.save(arq)
        rc = self.rodar_main(str(arq), "--servidores", str(self.servidores), "--retorno", str(self.tmp / "ret.json"))
        self.assertEqual(rc, 0)
        self.assertEqual(self.pdfs(self.servidores),
                         ["ANA SOUZA/FICHA FINANCEIRA 2007.pdf", "ANA SOUZA/FICHA FINANCEIRA 2008.pdf"])

    def test_planilha_periodo_invalido(self):
        for texto in ("2008-2007", "2007/2008", "07-08"):
            wb = Workbook(); ws = wb.active
            ws.append(["m", "p"]); ws.append(["1111", texto])
            arq = self.tmp / "x.xlsx"; wb.save(arq)
            self.rodar_main_invalido(str(arq))

    def test_mat_e_periodo(self):
        rc = self.rodar_main("--mat", "2222", "2003-2004", "--servidores", str(self.servidores))
        self.assertEqual(rc, 0)
        self.assertEqual(self.pdfs(self.servidores),
                         ["BRUNO LIMA/FICHA FINANCEIRA 2003.pdf", "BRUNO LIMA/FICHA FINANCEIRA 2004.pdf"])

    def test_registros(self):
        reg = json.dumps([{"matricula": "1111", "inicio": 2007, "fim": 2008}])
        rc = self.rodar_main("--servidores", str(self.servidores), "--registros", reg,
                             "--retorno", str(self.tmp / "ret.json"))
        self.assertEqual(rc, 0)
        self.assertEqual(self.retorno()["total_fichas_salvas"], 2)


class TestValidacao(Base):
    def test_combinacoes_invalidas(self):
        reg = json.dumps([{"matricula": "1111", "inicio": 2007, "fim": 2008}])
        arq = self.tmp / "p.xlsx"; Workbook().save(arq)
        casos = [
            ("--mat", "1111", "2001-2002", "--registros", reg),
            (str(arq), "--registros", reg),
            (str(arq), "--mat", "1111", "2001-2002"),
            (),                                                  # nenhuma entrada
            ("--mat", "1111", "2008-2007"),                      # inicial > final
            ("--mat", "1111", "2001/2002"),                      # formato
            ("--mat", "1111", "2001-2002", "--pasta", str(self.tmp / "nao_existe")),
            ("--registros", "isto não é json"),
            ("--registros", json.dumps([{"matricula": "1", "inicio": 2009, "fim": 2008}])),
        ]
        for c in casos:
            with self.subTest(c=c):
                self.rodar_main_invalido(*c)

    def test_parse_periodo(self):
        self.assertEqual(parse_periodo("2001-2005"), (2001, 2005))
        for ruim in ("2005-2000", "abc", "2000-20055", "1999-2000"):
            with self.assertRaises(ValueError):
                parse_periodo(ruim)


class TestDestinoEPastas(Base):
    def test_sem_pasta_uma_pasta_por_servidor_e_sem_duplicidade(self):
        reg = json.dumps([{"matricula": "1111", "inicio": 2007, "fim": 2008},
                          {"matricula": "2222", "inicio": 2007, "fim": 2007}])
        rc = self.rodar_main("--servidores", str(self.servidores), "--registros", reg,
                             "--retorno", str(self.tmp / "ret.json"))
        r = self.retorno()
        self.assertEqual(rc, 0)
        self.assertEqual(r["status"], "sucesso_total"); self.assertTrue(r["sucesso"])
        esperado = sorted(str((self.servidores / n).resolve()) for n in ("ANA SOUZA", "BRUNO LIMA"))
        self.assertEqual(sorted(r["pastas_processadas"]), esperado)      # múltiplas pastas
        self.assertEqual(len(r["pastas_processadas"]), len(set(r["pastas_processadas"])))  # sem duplicatas
        self.assertEqual(r["total_pastas"], 2)
        self.assertEqual((r["total_fichas_solicitadas"], r["total_fichas_salvas"]), (3, 3))

    def test_com_pasta_todos_na_pasta(self):
        destino = self.tmp / "Saida"; destino.mkdir()
        reg = json.dumps([{"matricula": "1111", "inicio": 2007, "fim": 2008},
                          {"matricula": "2222", "inicio": 2007, "fim": 2007}])
        rc = self.rodar_main("--servidores", str(self.servidores), "--registros", reg,
                             "--pasta", str(destino), "--retorno", str(self.tmp / "ret.json"))
        r = self.retorno()
        self.assertEqual(rc, 0)
        self.assertEqual(r["pastas_processadas"], [str(destino.resolve())])
        self.assertEqual(r["total_pastas"], 1)
        self.assertEqual(self.pdfs(destino), [
            "FICHA FINANCEIRA 2007 - ANA SOUZA.pdf", "FICHA FINANCEIRA 2007 - BRUNO LIMA.pdf",
            "FICHA FINANCEIRA 2008 - ANA SOUZA.pdf"])
        self.assertEqual(self.pdfs(self.servidores), [])   # nada em subpastas de servidores

    def test_com_pasta_vale_para_mat(self):
        destino = self.tmp / "Saida"; destino.mkdir()
        rc = self.rodar_main("--mat", "3333", "2001-2001", "--pasta", str(destino))
        self.assertEqual(rc, 0)
        self.assertEqual(self.pdfs(destino), ["FICHA FINANCEIRA 2001 - CARLA DIAS.pdf"])

    def test_pasta_so_se_pdf_valido_no_destino(self):
        # PDF vazio no destino não conta e a pasta não é registrada
        self.estado["falhar"] = set()
        jms.RETORNO = Retorno(None)
        jms.CAMINHO_TEMPORARIO.write_text("", encoding="utf-8")
        with mock.patch.object(jms, "extrair_texto_pdf",
                               lambda c: "Relatório da Ficha Financeira 2007\nMatricula: 1111 ANA SOUZA\n"), \
             contextlib.redirect_stdout(io.StringIO()):
            self.assertFalse(jms.organizar_pdf_temporario())
        self.assertEqual((jms.RETORNO.pastas, jms.RETORNO.total_fichas), ([], 0))


class TestFalhas(Base):
    def test_falha_parcial_nao_interrompe_e_json_gravado(self):
        self.estado["falhar"] = {("1111", 2008)}
        reg = json.dumps([{"matricula": "1111", "inicio": 2007, "fim": 2009},
                          {"matricula": "2222", "inicio": 2007, "fim": 2007}])
        reinicios = []
        with mock.patch.object(jms, "abrir_jms", lambda: reinicios.append(1) or True):
            rc = self.rodar_main("--servidores", str(self.servidores), "--registros", reg,
                                 "--retorno", str(self.tmp / "ret.json"))
        r = self.retorno()
        self.assertEqual(rc, 1)
        self.assertEqual(r["status"], "sucesso_parcial"); self.assertFalse(r["sucesso"])
        self.assertEqual((r["total_fichas_solicitadas"], r["total_fichas_salvas"]), (4, 3))
        self.assertEqual(len(r["falhas"]), 1)
        self.assertEqual((r["falhas"][0]["matricula"], r["falhas"][0]["ano"]), ("1111", 2008))
        self.assertEqual(len(reinicios), 2)   # início + reinício após a falha
        self.assertEqual(len(r["pastas_processadas"]), 2)
        self.assertEqual(self.pdfs(self.servidores), [
            "ANA SOUZA/FICHA FINANCEIRA 2007.pdf", "ANA SOUZA/FICHA FINANCEIRA 2009.pdf",
            "BRUNO LIMA/FICHA FINANCEIRA 2007.pdf"])

    def test_falha_nao_conta_pdf_nem_registra_pasta(self):
        # a única ficha da matrícula 2222 falha: sua pasta não pode aparecer
        self.estado["falhar"] = {("2222", 2007)}
        reg = json.dumps([{"matricula": "1111", "inicio": 2007, "fim": 2007},
                          {"matricula": "2222", "inicio": 2007, "fim": 2007}])
        self.rodar_main("--servidores", str(self.servidores), "--registros", reg,
                        "--retorno", str(self.tmp / "ret.json"))
        r = self.retorno()
        self.assertEqual(r["pastas_processadas"], [str((self.servidores / "ANA SOUZA").resolve())])
        self.assertEqual(r["total_fichas_salvas"], 1)

    def test_excecao_em_um_ano_nao_derruba_os_outros(self):
        original = self.fake_gerar
        def explode(m, a):
            if (m, a) == ("1111", 2007):
                raise RuntimeError("janela sumiu")
            original(m, a)
        with mock.patch.object(jms, "gerarFicha", explode):
            rc = self.rodar_main("--mat", "1111", "2007-2008", "--servidores", str(self.servidores),
                                 "--retorno", str(self.tmp / "ret.json"))
        r = self.retorno()
        self.assertEqual((rc, r["status"], r["total_fichas_salvas"]), (1, "sucesso_parcial", 1))
        self.assertIn("janela sumiu", r["falhas"][0]["mensagem"])

    def test_nenhum_pdf_gerado_nao_e_sucesso(self):
        self.estado["falhar"] = {("1111", 2007), ("1111", 2008)}
        rc = self.rodar_main("--mat", "1111", "2007-2008", "--servidores", str(self.servidores),
                             "--retorno", str(self.tmp / "ret.json"))
        r = self.retorno()
        self.assertEqual(rc, 1)
        self.assertEqual((r["status"], r["sucesso"], r["pastas_processadas"], r["total_pastas"],
                          r["total_fichas_salvas"]), ("falha", False, [], 0, 0))
        self.assertEqual(len(r["falhas"]), 2)

    def test_falha_ao_iniciar_grava_json(self):
        with mock.patch.object(jms, "login", lambda: False):
            rc = self.rodar_main("--mat", "1111", "2007-2007", "--retorno", str(self.tmp / "ret.json"))
        r = self.retorno()
        self.assertEqual((rc, r["status"], r["sucesso"]), (1, "falha", False))
        self.assertIn("Login", r["erro"])

    def test_reinicio_impossivel_registra_restantes_como_falha(self):
        self.estado["falhar"] = {("1111", 2007)}
        chamadas = []
        def abrir():
            chamadas.append(1)
            return len(chamadas) == 1          # só a primeira abertura funciona
        with mock.patch.object(jms, "abrir_jms", abrir):
            rc = self.rodar_main("--mat", "1111", "2007-2009", "--servidores", str(self.servidores),
                                 "--retorno", str(self.tmp / "ret.json"))
        r = self.retorno()
        self.assertEqual((rc, r["status"], len(r["falhas"])), (1, "falha", 3))
        self.assertEqual(sorted(f["ano"] for f in r["falhas"]), [2007, 2008, 2009])

    def test_json_compativel_com_campos_existentes(self):
        self.rodar_main("--mat", "1111", "2007-2007", "--servidores", str(self.servidores),
                        "--retorno", str(self.tmp / "ret.json"))
        r = self.retorno()
        for campo in ("sucesso", "pastas_processadas", "total_pastas", "total_fichas_salvas", "falhas", "erro"):
            self.assertIn(campo, r)
        self.assertFalse((self.tmp / "ret.json.tmp").exists())

    def test_sem_registros_validos_grava_falha(self):
        with mock.patch.object(jms, "obter_dados", lambda a, p: []):
            rc = self.rodar_main("--mat", "1111", "2007-2007", "--retorno", str(self.tmp / "ret.json"))
        r = self.retorno()
        self.assertEqual((rc, r["status"], r["sucesso"]), (1, "falha", False))


if __name__ == "__main__":
    unittest.main(verbosity=2)
