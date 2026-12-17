"""Roda com: python -m unittest discover -s tests -p "test_*.py"  (na pasta Saldo cliente)"""
import datetime
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from arquivar_historico import chave_in, chave_out, decidir  # noqa: E402


class Decidir(unittest.TestCase):
    def test_tudo_novo_arquiva(self):
        self.assertEqual(decidir(n_in=1094, dup_in=0, n_out=11, dup_out=0), "arquivar")

    def test_tudo_ja_estava_e_dia_ja_arquivado(self):
        self.assertEqual(decidir(n_in=1442, dup_in=1442, n_out=12, dup_out=12), "ja_arquivado")

    def test_parte_do_in_ja_estava_para(self):
        # antes so parava com mais da metade: 300 de 1094 repetidas entravam de novo sem aviso
        self.assertEqual(decidir(n_in=1094, dup_in=300, n_out=11, dup_out=0), "parcial")

    def test_um_out_ja_estava_para(self):
        # a Hist Out nao tinha guarda nenhuma
        self.assertEqual(decidir(n_in=1094, dup_in=0, n_out=11, dup_out=1), "parcial")

    def test_dia_so_com_out_ja_arquivado(self):
        self.assertEqual(decidir(n_in=0, dup_in=0, n_out=5, dup_out=5), "ja_arquivado")

    def test_uma_linha_do_in_repetida_passa_com_aviso(self):
        # 08/12/2026: 1 em 1.034. Lancamento atrasado digitado no dia seguinte,
        # nao lote repetido. Antes travava o rollover do dia inteiro.
        self.assertEqual(decidir(n_in=1034, dup_in=1, n_out=4, dup_out=0), "arquivar_com_aviso")

    def test_tres_linhas_do_in_repetidas_ainda_passam(self):
        self.assertEqual(decidir(n_in=1034, dup_in=3, n_out=4, dup_out=0), "arquivar_com_aviso")

    def test_quatro_linhas_do_in_repetidas_param(self):
        # acima do limite absoluto: nao e mais colisao isolada
        self.assertEqual(decidir(n_in=1034, dup_in=4, n_out=4, dup_out=0), "parcial")

    def test_in_pequeno_nao_ganha_tolerancia(self):
        # 1 de 20 e 5%: proporcao alta demais para ser lancamento atrasado
        self.assertEqual(decidir(n_in=20, dup_in=1, n_out=0, dup_out=0), "parcial")

    def test_out_repetido_nunca_tem_tolerancia(self):
        # linha de OUT e valor alto; repetida ali para sempre
        self.assertEqual(decidir(n_in=1034, dup_in=0, n_out=4, dup_out=1), "parcial")

    def test_origem_vazia_nao_grava(self):
        self.assertEqual(decidir(n_in=0, dup_in=0, n_out=0, dup_out=0), "vazio")


class Chaves(unittest.TestCase):
    def test_in_da_planilha_bate_com_o_xml_do_historico(self):
        da_planilha = chave_in("991", datetime.datetime(2026, 12, 4), datetime.time(14, 5), "CLEEND", 15000)
        do_xml = chave_in("991", 46360.0, (14 * 60 + 5) * 60 / 86400, "CLEEND", 15000.0)
        self.assertEqual(da_planilha, do_xml)

    def test_out_cliente_numero_ou_texto(self):
        # Hist Out guarda 6 como numero e 116A como texto
        self.assertEqual(chave_out(datetime.datetime(2026, 12, 5), 6.0, -600000, "OK", "OUT"),
                         chave_out(46361.0, 6, -600000.0, "OK", "OUT"))
        self.assertNotEqual(chave_out(46361.0, "116A", -1, "OK", "OUT"), chave_out(46361.0, "116", -1, "OK", "OUT"))


if __name__ == "__main__":
    unittest.main()
