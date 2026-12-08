"""Regression: reservation-aware deletion, never connects to production."""
import sqlite3
import unittest
import test_expansao_gestao as base
from test_expansao_gestao import db,sistema,exp

class LimpezaEstoqueTest(unittest.TestCase):
    setUp=base.GestaoTest.setUp
    def executar(self,**extra):
        return self.client.post('/api/admin/limpeza-expansao/executar',headers=self.headers,json={'confirmacao':'ZERAR EXPANSAO','backup_confirmado':True,**extra})

    def test_64_monitors_38_reserved_cleans_and_preserves_other_data(self):
        with exp.transacao(db,True) as (_,c):
            c.execute('DELETE FROM itens')
            for n in range(1,65):
                c.execute("INSERT INTO itens(id,codigo,descricao,qtde,tipo_estoque,status,site_area) VALUES(?,'MON','Monitor de LED',?,'Expansão',?,'expansao')",(n,'1' if n<=39 else '0','Disponível' if n<=39 else 'Enviado'))
            c.execute("INSERT INTO itens(id,codigo,descricao,qtde,status,site_area) VALUES(1000,'MON','Monitor CD','7','Disponível','estoque_cd')")
            c.execute("INSERT INTO imobilizados(id,codigo,descricao,qtde,site_area) VALUES(1013,'PAT13','Monitor imobilizado','1','expansao')")
            c.execute("INSERT INTO produtos(codigo,descricao,qtde_por_loja,custo) VALUES('MON13','Cadastro preservado',1,100)")
        exp.reservar(db,'001',list(range(1,39)),'teste')
        prev=self.client.get('/api/admin/limpeza-expansao/previa').json
        self.assertEqual((prev['itens_estoque_expansao'],prev['reservas_vinculadas']),(64,38))
        self.assertEqual(prev['produtos'],[{'codigo':'MON','descricao':'Monitor de LED','registros':64,'unidades':39}])
        r=self.executar();self.assertEqual(r.status_code,200,r.json)
        self.assertEqual((r.json['itens_excluidos'],r.json['reservas_liberadas']),(64,38))
        self.assertEqual(db.listar_itens(),[]);self.assertEqual(len(db.listar_acompanhamento_expansao()),2)
        with exp.transacao(db) as (_,c):
            for table,where,n in [('itens',"site_area='estoque_cd'",1),('imobilizados',"codigo='PAT13'",1),('produtos',"codigo='MON13'",1),('expansao_reservas','1=1',0)]:
                c.execute('SELECT COUNT(*) AS n FROM '+table+' WHERE '+where);self.assertEqual(c.fetchone()['n'],n)
        event=next(e for e in exp.historico(db,'001') if e['tipo']=='liberacao_reserva_exclusao')
        self.assertEqual(len(event['antes']),38);self.assertEqual(event['usuario'],'teste')
        self.assertEqual(self.executar().json['itens_excluidos'],0)

    def test_single_requires_explicit_admin_confirmation_and_csrf(self):
        exp.reservar(db,'001',[1,2],'teste')
        self.assertEqual(self.client.delete('/api/itens/1').status_code,400)
        r=self.client.delete('/api/itens/1',headers=self.headers)
        self.assertEqual(r.status_code,409,r.json);self.assertEqual(r.json['codigo'],'ITEM_RESERVADO')
        self.assertEqual(r.json['reservas'][0]['filial'],'001')
        r=self.client.delete('/api/itens/1',headers=self.headers,json={'liberar_reservas':True})
        self.assertEqual(r.status_code,200,r.json);self.assertEqual(r.json['item']['id'],1)
        self.assertIsNone(db.buscar_item_por_id(1))
        self.assertEqual([r['item_id'] for r in exp.planos_reservas(db)[1]],[2])

    def test_bulk_rejection_atomic_and_operator_cannot_override(self):
        exp.reservar(db,'001',[1],'teste');url='/api/itens/excluir-em-lote'
        r=self.client.post(url,headers=self.headers,json={'ids':[1,3]});self.assertEqual(r.status_code,409,r.json)
        self.assertTrue(db.buscar_item_por_id(3));self.assertEqual(len(exp.planos_reservas(db)[1]),1)
        with self.client.session_transaction() as s:s['role']='operador'
        r=self.client.post(url,headers=self.headers,json={'ids':[1,3],'liberar_reservas':True});self.assertEqual(r.status_code,403)
        with self.client.session_transaction() as s:s['role']='admin'
        r=self.client.post(url,headers=self.headers,json={'ids':[1,3],'liberar_reservas':True})
        self.assertEqual(r.status_code,200,r.json);self.assertEqual(r.json['excluidos'],2)
        self.assertIsNotNone(db.buscar_item_por_id(2))
        with self.client.session_transaction() as s:s.update(site_area='estoque_cd',ambiente_acesso='ambos')
        self.assertEqual(self.executar().status_code,403)

    def test_cleanup_failure_rolls_back_reservations_and_hidden_stores(self):
        exp.reservar(db,'001',[1],'teste')
        with exp.transacao(db,True) as (_,c):
            c.execute("DELETE FROM expedicao_fila_excluida WHERE site_area='expansao'")
            c.execute("CREATE TRIGGER test_reject_cleanup BEFORE DELETE ON itens WHEN OLD.id=2 BEGIN SELECT RAISE(ABORT,'simulated failure'); END")
        try:
            with self.assertRaises(sqlite3.DatabaseError):db.zerar_fila_e_estoque_expansao('teste')
            self.assertEqual(len(db.listar_itens()),3);self.assertEqual(len(exp.planos_reservas(db)[1]),1)
            self.assertEqual(db.listar_exclusoes_expedicao(),[])
            self.assertFalse(any(e['tipo']=='liberacao_reserva_exclusao' for e in exp.historico(db,'001')))
        finally:
            with exp.transacao(db,True) as (_,c):c.execute('DROP TRIGGER test_reject_cleanup')

    def test_security_and_entry_point(self):
        self.assertEqual(self.executar(backup_confirmado=False).status_code,400)
        self.assertEqual(self.executar(confirmacao='ERRADO').status_code,400)
        self.assertEqual(self.client.post('/api/admin/limpeza-expansao/executar',json={}).status_code,400)
        self.assertIn('/gestao-dados#limpeza-expansao',self.client.get('/estoque').text)
        self.assertIn('Ver produtos que serão removidos',self.client.get('/gestao-dados').text)
        with self.client.session_transaction() as s:s['role']='consulta'
        self.assertEqual(self.executar().status_code,403)
