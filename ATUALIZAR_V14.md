# v14 — Expedição / NF dentro do Acompanhamento de Expansão

## Como usar

1. Abra Acompanhamento de Expansão e localize a loja.
2. Clique em Expedição / NF na linha da loja. O formulário abre em um pop-up na própria tela.
3. Confira o Kit Padrão ou o kit personalizado já cadastrado para a loja. O sistema consulta os equipamentos reais da aba Estoque e pré-seleciona os disponíveis para o kit pendente. Equipamentos reservados para outras lojas não são oferecidos.
4. Revise os equipamentos e preencha NF, data, referência e os campos de identificação pendentes (imobilizado, série e patrimônio).
5. Clique em Salvar e dar baixa no estoque e confirme. O sistema grava os dados nos registros do Estoque, registra a movimentação e atualiza o saldo.
6. Após salvar, o pop-up fecha e a tela do acompanhamento é atualizada. A inauguração continua sendo uma ação independente.

Apenas abrir ou fechar o formulário não dá baixa. Para sair com alterações não salvas, há confirmação. O fechamento é bloqueado enquanto o envio está sendo gravado.

## Regras preservadas

- Origem das lojas: exclusivamente Acompanhamento de Expansão. Inauguradas também podem concluir a documentação e os envios pendentes.
- Kits personalizados existentes permanecem vinculados às suas lojas.
- Não há outro estoque para a expedição: os mesmos IDs, dados e saldos do Estoque são utilizados.
- Em um registro com várias unidades, cada equipamento selecionado baixa uma unidade; o restante fica no estoque. Um novo registro de saída guarda a identificação da unidade enviada.
- A repetição da mesma confirmação do formulário retorna o recibo anterior, sem efetuar outra baixa.
- Falha em qualquer item reverte toda a operação, inclusive reservas, movimentações e recibo.
- A baixa não inaugura automaticamente a loja. O aviso de NF/patrimônio pendente continua sem bloquear a inauguração.
- A aba Expedição saiu do menu. Endereços antigos /expedicao levam ao Acompanhamento; links com loja abrem o pop-up correspondente.
- As correções da v13 para exclusão e limpeza com reservas continuam incluídas.

## Publicação

Extraia o ZIP e envie todo o conteúdo à raiz do repositório do Controle de Estoque, mantendo as pastas static, templates, data e tests. Aguarde o deploy do Render e atualize o navegador. Nenhum dado é excluído ao publicar; a migração adiciona somente a tabela dos recibos de confirmação. Mantenha as variáveis de ambiente e o banco Neon existentes.

## Validação

Testes de backend em banco local isolado e teste da interface real com API local: abertura sem baixa, preenchimento e gravação, kit personalizado, loja inaugurada, reservas de outras lojas, proteção contra repetição, saldo de lotes, permissões, CSRF e reversão em falha. O banco de produção não foi acessado.
