"""Integration: tracking popup, one stock, audited debit and replay protection."""
import unittest
import test_expansao_gestao as base
from test_expansao_gestao import db,sistema,exp

class ExpedicaoPopupTest(unittest.TestCase):
    setUp=base.GestaoTest.setUp

    def body(self,ids=(1,2),token='request-expedicao-test-001',filial='001'):
        return dict(filial_destino=filial,nf_saida='NF-1414',data_saida='2026-12-08',vd_loja='Envio loja',solicitacao=token,itens=[dict(id=i,nro_imobilizado='I'+str(i),nro_serie='S'+str(i),nro_patrimonio='P'+str(i)) for i in ids])
    def send(self,body):return self.client.post('/api/baixa-rapida/confirmar',headers=self.headers,json=body)

    def test_tracking_popup_and_no_standalone_menu(self):
        r=self.client.get('/acompanhamento-expansao');self.assertEqual(r.status_code,200)
        self.assertIn('data-expedicao-filial',r.text);self.assertIn('expedicao-popup-frame',r.text)
        self.assertNotIn('href="/expedicao"',self.client.get('/estoque').text.split('</nav>')[0])
        r=self.client.get('/expedicao?filial=001');self.assertEqual(r.status_code,302);self.assertIn('expedicao=1',r.location)
        r=self.client.get('/acompanhamento-expansao/expedicao/001');self.assertEqual(r.status_code,200)
        self.assertIn('expedicao-embedded',r.text);self.assertIn('Salvar e dar baixa no estoque',r.text)
        self.assertEqual(self.client.get('/acompanhamento-expansao/expedicao/999').status_code,404)
        self.assertEqual(self.client.get('/api/baixa-rapida/filial/999').status_code,404)

    def test_open_does_not_debit_save_debits_same_stock_and_replay_does_not_repeat(self):
        exp.reservar(db,'001',[1,2],'teste')
        before=db.listar_itens();data=self.client.get('/api/baixa-rapida/filial/001').json
        self.assertEqual(data['resumo']['total_kit'],2);self.assertEqual(before,db.listar_itens())
        body=self.body();r=self.send(body);self.assertEqual(r.status_code,200,r.json)
        self.assertEqual(r.json['atualizados'],2)
        for i in (1,2):
            row=db.buscar_item_por_id(i);self.assertEqual(row['qtde'],'0');self.assertEqual(row['status'],'Enviado');self.assertEqual(row['nf_saida'],'NF-1414');self.assertEqual(row['filial_destino'],'001');self.assertEqual(row['nro_patrimonio'],'P'+str(i))
        self.assertEqual(db.buscar_item_por_id(3)['qtde'],'1')
        self.assertEqual(exp.planos_reservas(db)[1],[])
        self.assertEqual(self.client.get('/api/baixa-rapida/filial/001').json['resumo']['faltam'],0)
        self.assertEqual(next(r for r in db.listar_acompanhamento_expansao() if r['filial']=='001')['status_filial'],'PENDENTE')
        with exp.transacao(db) as (_,c):c.execute("SELECT COUNT(*) AS n FROM movimentacoes WHERE tipo='saida'");antes=c.fetchone()['n']
        repeat=self.send(body);self.assertEqual(repeat.status_code,200,repeat.json);self.assertTrue(repeat.json['repetido'])
        with exp.transacao(db) as (_,c):c.execute("SELECT COUNT(*) AS n FROM movimentacoes WHERE tipo='saida'");self.assertEqual(c.fetchone()['n'],antes)

    def test_inaugurated_hidden_store_can_complete_documents_and_custom_kit(self):
        with exp.transacao(db,True) as (_,c):
            c.execute("UPDATE acompanhamento_expansao SET status_filial='INAUGURADA' WHERE filial='001'")
            c.execute("INSERT INTO kit_filial_personalizado(filial,codigo,descricao,quantidade) VALUES('001','PC','Computador',1)")
        db.definir_exclusao_expedicao('001',True,'teste')
        data=self.client.get('/api/baixa-rapida/filial/001');self.assertEqual(data.status_code,200,data.json)
        self.assertEqual(data.json['resumo']['total_kit'],1)
        r=self.send(self.body(ids=(1,),token='request-inaugurada-001'));self.assertEqual(r.status_code,200,r.json)
        self.assertEqual(next(r for r in db.listar_acompanhamento_expansao() if r['filial']=='001')['status_filial'],'INAUGURADA')

    def test_other_store_reservation_and_changed_balance_roll_back_entire_batch(self):
        exp.reservar(db,'002',[2],'teste')
        choices=self.client.get('/api/baixa-rapida/filial/001').json
        self.assertNotIn(2,[u['id'] for k in choices['kit'] for u in k['unidades']])
        r=self.send(self.body());self.assertEqual(r.status_code,409,r.json)
        self.assertEqual(db.buscar_item_por_id(1)['qtde'],'1');self.assertEqual(db.buscar_item_por_id(2)['qtde'],'1')
        exp.liberar(db,'002','teste')
        db.atualizar_item(2,{'qtde':'0'})
        r=self.send(self.body());self.assertEqual(r.status_code,409,r.json);self.assertEqual(db.buscar_item_por_id(1)['qtde'],'1')

    def test_partial_lot_preserves_remainder_and_receipt_blocks_repeat(self):
        db.atualizar_item(1,{'qtde':'5'})
        exp.reservar(db,'001',[1],'teste')
        body=self.body(ids=(1,),token='request-lote-001')
        r=self.send(body);self.assertEqual(r.status_code,200,r.json)
        self.assertEqual(float(db.buscar_item_por_id(1)['qtde']),4)
        self.assertEqual(exp.planos_reservas(db)[1][0]['quantidade'],4)
        sent=[r for r in db.listar_itens() if r.get('status')=='Enviado' and r.get('filial_destino')=='001'];self.assertEqual(len(sent),1)
        self.assertEqual(sent[0]['nro_serie'],'S1')
        self.assertTrue(self.send(body).json['repetido']);self.assertEqual(float(db.buscar_item_por_id(1)['qtde']),4)

    def test_security_csrf_missing_fields_and_cd(self):
        self.assertEqual(self.client.post('/api/baixa-rapida/confirmar',json=self.body()).status_code,400)
        self.assertEqual(self.send({**self.body(),'nf_saida':''}).status_code,400)
        self.assertEqual(self.send(self.body(filial='999')).status_code,404)
        with self.client.session_transaction() as s:s['role']='consulta'
        self.assertEqual(self.send(self.body()).status_code,403)
        with self.client.session_transaction() as s:s.update(role='admin',site_area='estoque_cd',ambiente_acesso='ambos')
        self.assertEqual(self.send(self.body()).status_code,403)
        self.assertEqual(self.client.get('/api/baixa-rapida/filial/001').status_code,403)

    def test_mid_save_failure_rolls_back_stock_reservations_and_receipt(self):
        exp.reservar(db,'001',[1,2],'teste')
        with exp.transacao(db,True) as (_,c):
            c.execute("CREATE TRIGGER qa_reject_movement BEFORE INSERT ON movimentacoes WHEN NEW.tipo='saida' AND NEW.item_id=2 BEGIN SELECT RAISE(ABORT,'simulated movement failure'); END")
        try:
            r=self.send(self.body(token='request-rollback-001'));self.assertEqual(r.status_code,500)
            self.assertEqual(db.buscar_item_por_id(1)['qtde'],'1');self.assertEqual(db.buscar_item_por_id(2)['qtde'],'1')
            self.assertEqual(len(exp.planos_reservas(db)[1]),2)
            with exp.transacao(db) as (_,c):
                c.execute("SELECT COUNT(*) AS n FROM expedicao_confirmacoes WHERE chave='request-rollback-001'");self.assertEqual(c.fetchone()['n'],0)
        finally:
            with exp.transacao(db,True) as (_,c):c.execute('DROP TRIGGER qa_reject_movement')
