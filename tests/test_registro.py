import sys
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Novo programa de NF"))
from pessoas import ler_dados_pessoas
from planilha import ler_cep, ler_intervalo, validar_linha
from registro import NS_PLANILHA, Registro
from servico import ler_descricao_servico
from valores import ler_dados_valores


class TesteRegistro(unittest.TestCase):
    def test_coluna_cep_desloca_parametros_valor_chave_e_erro(self):
        with TemporaryDirectory() as pasta:
            caminho = Path(pasta, "mensal.xlsx")
            livro = Workbook()
            aba = livro.active
            aba["C2"] = aba["C3"] = "01234567890"
            aba["D2"] = aba["D3"] = 100
            aba["G2"], aba["G4"], aba["G7"] = "Descrição", 4.16, date(2026, 11, 27)
            aba["G10"], aba["G13"] = 2, 2
            livro.save(caminho)
            registro = Registro(caminho)
            _, pendencia_antiga = registro.ler_linha(2, lambda _: None)

            aba.insert_cols(4)
            aba["D1"], aba["D2"] = "CEP", "01234-567"
            livro.save(caminho)
            livro.close()
            self.assertEqual(ler_intervalo(caminho, exigir_cep=True), range(2, 4))
            self.assertEqual(ler_descricao_servico(caminho), "Descrição")
            # Competência de 2026 (IBS/CBS Não): a nota vai sem endereço e o CEP não é lido.
            self.assertEqual(ler_dados_pessoas(caminho, 2), ("27/11/2026", "01234567890", None))
            self.assertEqual(ler_dados_pessoas(caminho, 3), ("27/11/2026", "01234567890", None))
            self.assertEqual(ler_dados_pessoas(caminho, 2, com_endereco=True), ("27/11/2026", "01234567890", "01234567"))
            self.assertEqual(ler_dados_valores(caminho, 2), (Decimal("100"), Decimal("4.16")))
            with self.assertRaisesRegex(ValueError, r"D3.*CEP de 8 dígitos"):
                ler_dados_pessoas(caminho, 3, com_endereco=True)

            registro.salvar_pendente(pendencia_antiga)
            with self.assertRaisesRegex(RuntimeError, r"Se encontrar a nota, informe a chave em F2"):
                registro.conferir_pendente(registro.ler_pendente())
            self.assertEqual(registro.ler_pendente(), pendencia_antiga)

            chave = "0123456789" * 5
            registro.salvar_pendente({**pendencia_antiga, "chave": chave})
            registro.reconciliar(registro.ler_pendente())
            _, dados = registro.ler_linha(3, lambda _: None)
            self.assertEqual(registro.gravar(dados), "G3")
            self.assertIsNone(registro.ler_pendente())

            livro = load_workbook(caminho)
            try:
                aba = livro.active
                self.assertEqual((aba["D2"].value, aba["E2"].value), ("01234-567", 100))
                self.assertEqual((aba["F2"].value, aba["G3"].value), (chave, "Erro"))
                self.assertEqual(aba["F2"].data_type, "s")
                with self.assertRaisesRegex(ValueError, "coluna F já preenchida"):
                    validar_linha(aba, 2)
                for cep in ("1234-567", "00000000", "123456789", "33.400-000"):
                    aba["D3"] = cep
                    with self.subTest(cep=cep), self.assertRaises(ValueError):
                        ler_cep(aba, 3)
            finally:
                livro.close()

    def test_gravacao_preserva_cache_da_planilha_e_estilo_da_celula(self):
        with TemporaryDirectory() as pasta:
            original = Path(pasta, "original.xlsx")
            caminho = Path(pasta, "mensal.xlsx")
            livro = Workbook()
            aba = livro.active
            aba["C2"] = "01234567890"
            aba["D2"] = "=50*2"
            aba["E2"].fill = PatternFill("solid", fgColor="D1FA69")
            aba["G10"], aba["G13"] = 2, 10
            livro.save(original)
            livro.close()
            with ZipFile(original) as origem, ZipFile(caminho, "w") as destino:
                for item in origem.namelist():
                    dados = origem.read(item)
                    if item == "xl/worksheets/sheet1.xml":
                        xml = ElementTree.fromstring(dados)
                        valor = xml.find(f".//{{{NS_PLANILHA}}}c[@r='D2']/{{{NS_PLANILHA}}}v")
                        valor.text = "100"
                        dados = ElementTree.tostring(xml, encoding="utf-8")
                    destino.writestr(item, dados)

            registro = Registro(caminho)
            valor, dados = registro.ler_linha(2, lambda a: a["D2"].value)
            self.assertEqual(valor, 100)
            chave = "0123456789" * 5
            registro.gravar(dados, chave)

            livro = load_workbook(caminho, data_only=True)
            try:
                aba = livro.active
                self.assertEqual(aba["D2"].value, 100)
                self.assertEqual(aba["E2"].value, chave)
                self.assertEqual(aba["E2"].fill.fgColor.rgb[-6:], "D1FA69")
                self.assertTrue(aba["E2"].quotePrefix)
                self.assertEqual(ler_intervalo(caminho), range(2, 12))
                self.assertEqual(ler_intervalo(caminho, linha=2), range(2, 3))
            finally:
                livro.close()

    def test_cep_aceita_formatos_da_planilha_e_recusa_cep_geral(self):
        livro = Workbook()
        aba = livro.active
        aba["D1"] = "CEP"
        formatos = {
            2: "33.230-049", 3: " 33233-070", 4: "33230049", 5: 33230049,
            6: "33.233.070", 7: "33,233-070", 8: "MG 33233070",
        }
        for linha, valor in formatos.items():
            aba[f"D{linha}"] = valor
            self.assertEqual(len(ler_cep(aba, linha)), 8, valor)
        self.assertEqual(ler_cep(aba, 2), "33230049")
        for linha, valor in ((9, "33.400-000"), (10, "Lagoa Santa, MG"), (11, "3323-070"), (12, None)):
            aba[f"D{linha}"] = valor
            with self.assertRaises(ValueError, msg=valor):
                ler_cep(aba, linha)
        with self.assertRaisesRegex(ValueError, "CEP geral"):
            ler_cep(aba, 9)

    def test_anotacao_de_pulada_nao_bloqueia_e_erro_bloqueia(self):
        with TemporaryDirectory() as pasta:
            caminho = Path(pasta, "notas.xlsx")
            livro = Workbook()
            aba = livro.active
            aba["C2"] = aba["C3"] = "01234567890"
            aba["D2"] = aba["D3"] = 100
            aba["G10"], aba["G13"] = 2, 2
            livro.save(caminho)
            livro.close()
            registro = Registro(caminho)
            _, linha2 = registro.ler_linha(2, lambda _: None)
            _, linha3 = registro.ler_linha(3, lambda _: None)

            self.assertEqual(registro.anotar(linha2, "Pulada 30/11 16:20 (CEP travado): busca do CEP."), "F2")
            with self.assertRaises(ValueError):
                registro.anotar(linha2, "Erro: isto bloquearia a linha.")
            registro.marcar_incerta(linha3, "Erro 30/11 16:21: a emissão ficou sem confirmação.")

            livro = load_workbook(caminho)
            try:
                aba = livro.active
                self.assertEqual(validar_linha(aba, 2), ("01234567890", Decimal("100")))
                with self.assertRaisesRegex(ValueError, "marcada com Erro"):
                    validar_linha(aba, 3)
            finally:
                livro.close()
            with self.assertRaisesRegex(RuntimeError, "marcada com Erro"):
                registro.gravar(linha3, "0123456789" * 5)

            registro.gravar(linha2, "0123456789" * 5)
            livro = load_workbook(caminho)
            try:
                self.assertEqual((livro.active["E2"].value, livro.active["F2"].value), ("0123456789" * 5, None))
            finally:
                livro.close()

    def test_salvar_planilha_tenta_de_novo_quando_arquivo_esta_bloqueado(self):
        import registro
        from unittest.mock import patch
        with TemporaryDirectory() as pasta:
            origem, destino = Path(pasta, "tmp.xlsx"), Path(pasta, "mensal.xlsx")
            original = registro.os.replace
            falhas = {"n": 0}

            def replace_bloqueado(a, b):
                if falhas["n"] < 2:
                    falhas["n"] += 1
                    raise PermissionError(5, "Acesso negado")
                original(a, b)

            origem.write_text("novo"); destino.write_text("velho")
            with patch.object(registro.os, "replace", replace_bloqueado):
                registro.substituir_planilha(origem, destino, espera_s=0)
            self.assertEqual(destino.read_text(), "novo")

            origem.write_text("novo")
            with patch.object(registro.os, "replace", side_effect=PermissionError(5, "Acesso negado")):
                with self.assertRaisesRegex(RuntimeError, "Feche a planilha no Excel"):
                    registro.substituir_planilha(origem, destino, tentativas=2, espera_s=0)
