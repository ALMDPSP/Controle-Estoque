/* Expedition stays inside the tracking workspace; stock remains the only source. */
(()=>{
 const dialog=document.getElementById('expedicao-popup'),frame=document.getElementById('expedicao-popup-frame');
 if(!dialog||!frame)return;
 let filial='',opener=null;
 window.abrirExpedicaoPopup=codigo=>{
  if(!codigo)return;
  opener=document.activeElement;filial=String(codigo);
  document.getElementById('expedicao-popup-title').textContent='Expedição / NF · Loja '+filial;
  frame.src='/acompanhamento-expansao/expedicao/'+encodeURIComponent(filial);
  dialog.showModal();document.getElementById('expedicao-popup-close').focus();
 };
 function fechar(force=false){
  const child=frame.contentWindow;
  if(!force&&child?.expedicaoSalvando){alert('Aguarde a confirmação da baixa no estoque.');return}
  if(!force&&child?.expedicaoTemAlteracoes?.()&&!confirm('Fechar sem salvar os dados da expedição? Nenhuma baixa será efetuada.'))return;
  dialog.close();frame.removeAttribute('src');opener?.focus();
 }
 document.getElementById('expedicao-popup-close').onclick=()=>fechar();
 dialog.addEventListener('cancel',e=>{e.preventDefault();fechar()});
 window.addEventListener('message',async e=>{
  if(e.origin!==location.origin||e.source!==frame.contentWindow||e.data?.type!=='expedicao-salva'||String(e.data.filial)!==filial)return;
  const codigo=filial;fechar(true);
  let notice=document.getElementById('expedicao-resultado');
  if(!notice){notice=document.createElement('p');notice.id='expedicao-resultado';notice.setAttribute('role','status');notice.style.cssText='padding:12px;border:1px solid var(--ok);border-radius:10px';dialog.before(notice)}
  notice.textContent='Expedição da loja '+codigo+' salva. '+Number(e.data.atualizados||0)+' equipamento(s) baixado(s) no Estoque.';
  if(typeof init==='function')await init();
 });
 const params=new URLSearchParams(location.search);
 if(params.get('expedicao')==='1'&&params.get('filial'))window.abrirExpedicaoPopup(params.get('filial'));
})();
