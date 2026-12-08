# Controle de Estoque — v13: exclusão com reservas

## Correção

A limpeza v12 tentava excluir equipamentos ainda presentes em expansao_reservas. A proteção do banco bloqueava a exclusão e revertia a transação. A v13 libera apenas as reservas dos itens afetados, registra a liberação por loja e exclui os equipamentos na mesma transação. Se houver erro, tudo é revertido.

- Na exclusão comum, itens reservados mostram as lojas vinculadas.
- O administrador pode confirmar a exclusão e a liberação das reservas SOMENTE dos itens selecionados.
- Operadores continuam podendo excluir itens sem reserva. A liberação por exclusão exige administrador; a liberação habitual permanece disponível no Acompanhamento.
- Estoque tem atalho Limpar Estoque Expansão.
- A prévia exibe produto, descrição, número de registros, unidades com saldo e reservas. Use-a para conferir os monitores LED antes de executar.
- A limpeza completa continua removendo todos os registros do Estoque Expansão, incluindo registros sem saldo ou já enviados. Cadastros de produtos, imobilizados, Acompanhamento, usuários, histórico e Estoque CD são preservados.
- A publicação não executa nenhuma limpeza automaticamente.

## Publicar

1. Extraia este ZIP.
2. Envie o conteúdo completo para a raiz do repositório do Controle de Estoque, preservando as pastas static, templates, data e tests.
3. Aguarde o deploy do Render. Não altere DATABASE_URL, SECRET_KEY, MFA ou o banco do Neon.
4. Abra o ambiente Expansão como administrador e atualize o navegador.
5. Para excluir um item, use Excluir na linha ou selecione itens e use Excluir selecionados. Se houver reserva, confira a loja e confirme a liberação somente se quiser excluir os equipamentos.
6. Para zerar todo o estoque, use Limpar Estoque Expansão > Ver produtos que serão removidos. Baixe e confira o backup, marque a confirmação, digite ZERAR EXPANSAO e execute. Esta opção também retira as lojas atuais da fila de Expedição, como na v12.

Não é necessário executar SQL manualmente. Este pacote é do Controle de Estoque, não do Cutover Online.

## Validação

Testes em banco local isolado: exclusão individual/em lote, bloqueio de reservas, confirmação administrativa, CSRF, isolamento entre ambientes, histórico, reversão em caso de falha e cenário com 64 registros/39 unidades/38 reservas. Sem acesso ou alteração ao banco de produção.
