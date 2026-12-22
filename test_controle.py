import tempfile
import unittest
from pathlib import Path
from datetime import date
from unittest.mock import patch
from random import Random
from openpyxl import Workbook, load_workbook
import controle as c


class ControleTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.pasta = Path(self.tmp.name)
        self.fonte = self.pasta / "Lotofácil.xlsx"
        self.controle = self.pasta / "Controle_Jogos.xlsx"
        self.patch = patch.multiple(c, PASTA=self.pasta, FONTE=self.fonte, CONTROLE=self.controle)
        self.patch.start()
        self.addCleanup(self.patch.stop)
        self.rng = Random(4)
        self.random = patch.object(c, "sample", side_effect=self.rng.sample)
        self.random.start()
        self.addCleanup(self.random.stop)
        self.w = Workbook()
        self.a = self.w.active
        self.a.append(["Concurso","Data do Sorteio"]+[f"Bola {n:02}" for n in range(1,16)])
        self.add(1, range(1,16))
        c.atualizar()

    def add(self, concurso, nums):
        self.a.append([concurso,date(2026,12,22),*nums])
        self.w.save(self.fonte)

    def estado(self):
        return c.ler_controle(self.controle)

    def test_repeticao_sem_concurso(self):
        anterior = self.controle.read_bytes()
        c.atualizar()
        self.assertEqual(anterior, self.controle.read_bytes())
        self.assertFalse((self.pasta/"backups").exists())

    def test_tres_descartes_e_backup(self):
        anterior = self.controle.read_bytes()
        _, ativos, _, _, _ = self.estado()
        for _ in range(100000):
            bolas = self.rng.sample(range(1,26),15)
            pontos = [(c.mascara(r[1].split()) & c.mascara(bolas)).bit_count() for r in ativos]
            if pontos.count(10)==3 and min(pontos)<10:
                break
        else:
            self.fail("Sem cenário de teste")
        self.add(2,bolas)
        c.atualizar()
        u, a, b, h, d = self.estado()
        self.assertEqual((u,len(a),len(b),len(h)),(2,4,3,4))
        self.assertEqual([r[5] for r in b],[10]*3)
        self.assertEqual({r[0] for r in a+b},set(range(1,8)))
        self.assertEqual(len({r[1] for r in a+b}),7)
        self.assertEqual(len([r for r in a if r[6]=="Novo"]),3)
        backups = list((self.pasta/"backups").glob("*.xlsx"))
        self.assertEqual(len(backups),1)
        self.assertEqual(backups[0].read_bytes(),anterior)
        # Um lote posterior deve registrar apenas períodos em que cada jogo era ativo.
        self.add(3,map(int,a[0][1].split()))
        self.add(4,map(int,a[-1][1].split()))
        c.atualizar()
        u,a,b,h,d=self.estado()
        self.assertEqual(u,4)
        self.assertEqual(len(a),4)
        self.assertEqual(len({(r[0],r[1]) for r in h}),len(h))
        self.assertTrue(any(r[3]==15 and r[1]==3 for r in h))
        self.assertTrue(all(r[2]==4 for r in a if r[6]=="Novo"))
        for r in a+b:
            self.assertTrue(all(cn>r[2] for jid,cn,_,_ in h if jid==r[0]))

    def test_gerador_rejeita_duplicatas_e_filtro(self):
        _,a,_,_,_=self.estado()
        # O primeiro jogo será descartado, e sua combinação reapresentada
        # antes de candidatos novos. O gerador deve ignorar todos os prévios.
        self.add(2,map(int,a[0][1].split()))
        previos=[list(map(int,r[1].split())) for r in a]
        sequencia=iter(previos + [list(range(1,16))])
        def candidatos(*args):
            return next(sequencia, None) or self.rng.sample(*args)
        with patch.object(c,"sample",side_effect=candidatos):
            c.atualizar()
        _,ativos,antigos,_,_=self.estado()
        self.assertEqual(len({r[1] for r in ativos+antigos}),len(ativos+antigos))
        dados=c.ler_historico()
        for r in ativos:
            if r[6]=="Novo":
                self.assertTrue(all((c.mascara(r[1].split()) & m).bit_count()<=12 for _,m in dados.values()))

    def test_migracao_reconstroi_resultados(self):
        _,a,_,_,_=self.estado()
        self.add(2,map(int,a[0][1].split()))
        c.atualizar()
        _,ativos,antigos,h,_=self.estado()
        self.assertEqual(len(h),4)
        w=load_workbook(self.controle)
        del w[c.ABA_HIST]
        w.save(self.controle);w.close()
        c.atualizar()
        _,a,b,novo_h,_=self.estado()
        self.assertEqual((ativos,antigos,h),(a,b,novo_h))

    def test_migracao_duas_abas(self):
        w=load_workbook(self.controle)
        del w[c.ABA_HIST]
        w.save(self.controle);w.close()
        anterior=self.controle.read_bytes()
        _,a,_,_,_=self.estado()
        c.atualizar()
        _,novos,_,h,d=self.estado()
        self.assertEqual(a,novos)
        self.assertEqual(h,[])
        self.assertEqual(next((self.pasta/"backups").glob("*.xlsx")).read_bytes(),anterior)

    def test_falha_geracao_preserva_controle(self):
        _,a,_,_,_=self.estado()
        self.add(2,map(int,a[0][1].split()))
        anterior=self.controle.read_bytes()
        with patch.object(c,"MAX_TENTATIVAS",0), self.assertRaises(RuntimeError):
            c.atualizar()
        self.assertEqual(anterior,self.controle.read_bytes())
        self.assertFalse((self.pasta/".controle.lock").exists())

    def test_alteracao_historica(self):
        anterior=self.controle.read_bytes()
        self.a.cell(2,3,25)
        self.w.save(self.fonte)
        with self.assertRaisesRegex(ValueError,"alterou"):
            c.atualizar()
        self.assertEqual(anterior,self.controle.read_bytes())

    def test_backup_falha_preserva_controle(self):
        _,a,_,_,_=self.estado()
        self.add(2,map(int,a[0][1].split()))
        anterior=self.controle.read_bytes()
        with patch.object(c,"backup",side_effect=IOError("disco")), self.assertRaises(IOError):
            c.atualizar()
        self.assertEqual(anterior,self.controle.read_bytes())

    def test_controle_ausente_com_backup(self):
        _,a,_,_,_=self.estado()
        self.add(2,map(int,a[0][1].split()))
        c.atualizar()
        self.controle.unlink()
        with self.assertRaisesRegex(FileNotFoundError,"Restaure"):
            c.atualizar()
        self.assertFalse(self.controle.exists())

    def test_id_duplicado(self):
        w=load_workbook(self.controle)
        w[c.ABAS[0]]["B7"]=w[c.ABAS[0]]["B6"].value
        w.save(self.controle);w.close()
        anterior=self.controle.read_bytes()
        with self.assertRaisesRegex(ValueError,"repetidos"):
            c.atualizar()
        self.assertEqual(anterior,self.controle.read_bytes())

    def test_lock_e_historico_adulterado(self):
        anterior=self.controle.read_bytes()
        with c.bloqueio(), self.assertRaises(RuntimeError):
            c.atualizar()
        self.assertEqual(anterior,self.controle.read_bytes())
        w=load_workbook(self.controle)
        w[c.ABA_HIST].append([None,1,1,date(2026,12,22),9])
        w.save(self.controle);w.close()
        anterior=self.controle.read_bytes()
        with self.assertRaisesRegex(ValueError,"alterado"):
            c.atualizar()
        self.assertEqual(anterior,self.controle.read_bytes())


if __name__=="__main__":
    unittest.main()
