'use strict';
const $=id=>document.getElementById(id);
// Acesso salvo: guarda só o token revogável do aparelho, nunca a senha.
let acessoSalvo=null; try{acessoSalvo=JSON.parse(localStorage.getItem('fin-acesso-salvo')||'null');}catch(e){}
let token=(acessoSalvo&&acessoSalvo.token)||sessionStorage.getItem('fin-token')||'';
let papel=(acessoSalvo&&acessoSalvo.papel)||sessionStorage.getItem('fin-papel')||'';
function apagarAcessoSalvo(){localStorage.removeItem('fin-acesso-salvo');sessionStorage.removeItem('fin-token');sessionStorage.removeItem('fin-papel');}
// Privacidade como nos bancos: os valores sempre nascem ocultos a cada
// abertura/entrada. Esta preferência NÃO é salva em nenhum armazenamento.
let valoresVisiveis=false;
let dadosPainel=null, dadosRelatorios=null, dadosDizimos=null, dadosCompromissos=null;
let tipoLancamento='receita', lancamentoPendente=null, enviandoLancamento=false;
const CATEGORIAS={
  receita:['Dízimo','Oferta','Ofertas Específicas','Parcerias','Outras Receitas'],
  despesa:['Causas Locais','Patrimônio','Sustento Pastoral','Verba Presbiterial','Outras Despesas','Ação Social','Evangelismo Local']
};
const backend=()=>localStorage.getItem('fin-backend')||'';
const moedaReal=v=>'R$ '+Number(v||0).toLocaleString('pt-BR',{minimumFractionDigits:2});
const moeda=v=>valoresVisiveis?moedaReal(v):'R$ ••••';
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const olhoAberto='<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg>';
const olhoFechado='<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9.9 4.6A10.8 10.8 0 0 1 12 4c6.5 0 10 8 10 8a18.5 18.5 0 0 1-2.2 3.1M6.6 6.6C3.8 8.4 2 12 2 12s3.5 8 10 8c1.5 0 2.9-.4 4.1-1"/><path d="M9.9 9.9a3 3 0 0 0 4.2 4.2"/><path d="m2 2 20 20"/></svg>';
async function api(acao,extra={}){
  if(!backend())throw new Error('Configure a URL do backend na instalação.');
  const r=await fetch(backend(),{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({acao,token,...extra})});
  const j=await r.json(); if(!j.ok)throw new Error(j.erro||'Erro no servidor.'); return j.dados;
}
function mostrar(tela){
  if(tela==='lancar'&&papel==='conselho')tela='relatorios'; // Conselho não vê a tela de lançar
  ['painel','lancar','relatorios','dizimos','mais'].forEach(t=>$(t).hidden=t!==tela);
  document.querySelectorAll('.barra [data-tela]').forEach(b=>b.classList.toggle('ativo',b.dataset.tela===tela));
}
function renderizar(){
  document.querySelectorAll('[data-olho]').forEach(b=>{
    b.setAttribute('aria-pressed',String(valoresVisiveis));
    b.setAttribute('aria-label',valoresVisiveis?'Ocultar valores':'Mostrar valores');
    b.title=valoresVisiveis?'Ocultar valores':'Mostrar valores';
    b.querySelector('span').innerHTML=valoresVisiveis?olhoAberto:olhoFechado;
  });
  const p=dadosPainel;
  if(p){
    $('saldo').textContent=moeda(p.saldo);
    $('resumo').textContent=valoresVisiveis?'Receitas '+moeda(p.receitasTotal)+' · Despesas '+moeda(p.despesasTotal):'Valores ocultos';
    $('rec-mes').textContent=moeda(p.receitasMes); $('des-mes').textContent=moeda(p.despesasMes);
    $('ultimos').innerHTML=(p.ultimos||[]).map(x=>'<li><span>'+esc(x.data)+' · '+esc(x.descricao)+'</span><b>'+moeda(x.valor)+'</b></li>').join('')||'<li>Sem lançamentos visíveis para este acesso.</li>';
  }
  const rel=dadosRelatorios;
  if(rel){
    const tabela=(titulo,itens)=>'<h3>'+titulo+'</h3><table><thead><tr><th>Categoria</th><th>Total</th></tr></thead><tbody>'+itens.map(x=>'<tr><td>'+esc(x.categoria)+'</td><td><b>'+moeda(x.total)+'</b></td></tr>').join('')+'</tbody></table>';
    $('rel-conteudo').innerHTML=tabela('Receitas por categoria',rel.receitas)+tabela('Despesas por categoria',rel.despesas);
  }
  if(papel&&papel!=='conselho'){
    if(dadosDizimos)$('diz-lista').innerHTML=dadosDizimos.map(x=>'<li><span>'+esc(x.data)+' · '+esc(x.descricao)+'</span><b>'+moeda(x.valor)+'</b></li>').join('');
    if(dadosCompromissos)$('comp-lista').innerHTML=dadosCompromissos.map(x=>'<li><span>'+esc(x.nome)+'</span><b>'+moeda(x.valor)+'</b></li>').join('');
  }else if(papel==='conselho'){
    $('diz-lista').innerHTML='<li>Acesso do Conselho: somente relatórios.</li>';
    $('comp-lista').innerHTML='<li>Somente relatórios.</li>';
  }
}
function ocultarValores(){if(valoresVisiveis){valoresVisiveis=false;renderizar();}}
document.querySelectorAll('[data-olho]').forEach(b=>b.onclick=()=>{valoresVisiveis=!valoresVisiveis;renderizar();});
// Ao sair da tela, trocar de app/aba ou voltar ao aplicativo, oculta de novo.
document.addEventListener('visibilitychange',()=>{if(document.hidden)ocultarValores();});
window.addEventListener('pagehide',ocultarValores);
window.addEventListener('blur',ocultarValores);
window.addEventListener('focus',ocultarValores);
window.addEventListener('pageshow',ocultarValores);
document.querySelectorAll('.barra [data-tela]').forEach(b=>b.onclick=()=>mostrar(b.dataset.tela));
$('tema').onclick=()=>{const e=document.documentElement.dataset.tema!=='escuro';document.documentElement.dataset.tema=e?'escuro':'';localStorage.setItem('fin-tema',e?'escuro':'claro');};
$('salvar-backend').onclick=()=>{localStorage.setItem('fin-backend',$('backend').value.trim());alert('URL salva neste aparelho.');};
$('backend').value=backend();
async function carregar(){
  valoresVisiveis=false; // sempre oculto ao abrir/entrar, mesmo com sessão salva
  const p=await api('painel');
  dadosPainel=p;
  $('login').hidden=true; mostrar('painel');
  $('quem').textContent=p.nome; $('mais-quem').textContent=p.nome+' · '+(papel==='conselho'?'somente relatórios':'pode lançar (escrita '+(p.escritaAtivada?'ativada':'desativada nesta fase')+')');
  $('nav-lancar').hidden=papel==='conselho';
  $('lancar-aviso').hidden=!!p.escritaAtivada;
  renderizar();
  dadosRelatorios=await api('relatorios'); renderizar();
  if(papel!=='conselho'){
    try{const op=await api('lancar-opcoes'); preencherMembros(op.membros||[]);}catch(e){}
    dadosDizimos=await api('dizimos'); renderizar();
    dadosCompromissos=await api('compromissos'); renderizar();
  }else{renderizar();}
}
$('login-form').onsubmit=async(ev)=>{
  ev.preventDefault();
  $('login-erro').textContent='';
  valoresVisiveis=false;
  const usuario=$('usuario').value.trim().toLowerCase();
  const salvar=$('salvar-senha').checked;
  try{
    const d=await api('login',{usuario,senha:$('senha').value,salvar});
    token=d.token; papel=d.papel;
    apagarAcessoSalvo();
    if(salvar)localStorage.setItem('fin-acesso-salvo',JSON.stringify({token,papel,usuario}));
    else{sessionStorage.setItem('fin-token',token);sessionStorage.setItem('fin-papel',papel);}
    $('senha').value=''; await carregar();
  }catch(e){$('login-erro').textContent=e.message;}
};
$('sair').onclick=async()=>{
  ocultarValores();
  try{await api('sair');}catch(e){} // revoga o acesso salvo no servidor
  apagarAcessoSalvo(); token=''; papel=''; location.reload();
};
function preencherCategorias(){
  $('lan-categoria').innerHTML=CATEGORIAS[tipoLancamento].map(c=>'<option>'+esc(c)+'</option>').join('');
  atualizarCampoMembro();
}
function preencherMembros(membros){
  $('lan-membro').innerHTML='<option value="">Selecione o membro</option>'+membros.map(m=>'<option>'+esc(m)+'</option>').join('');
}
function atualizarCampoMembro(){
  const dizimo=tipoLancamento==='receita'&&$('lan-categoria').value==='Dízimo';
  $('lan-membro-campo').hidden=!dizimo;
  $('lan-membro').required=dizimo;
}
document.querySelectorAll('[data-tipo]').forEach(b=>b.onclick=()=>{
  tipoLancamento=b.dataset.tipo;
  document.querySelectorAll('[data-tipo]').forEach(x=>x.classList.toggle('ativo',x===b));
  preencherCategorias();
});
$('lan-categoria').onchange=atualizarCampoMembro;
$('lan-membro').onchange=()=>{if($('lan-membro').value&&!$('lan-descricao').value)$('lan-descricao').value=$('lan-membro').value;};
$('lan-data').value=new Date().toISOString().slice(0,10);
preencherCategorias();
$('lancar-form').onsubmit=ev=>{
  ev.preventDefault();
  $('lan-erro').textContent=''; $('lan-resultado').textContent='';
  const valor=Number($('lan-valor').value);
  const categoria=$('lan-categoria').value;
  const membro=$('lan-membro-campo').hidden?'':$('lan-membro').value;
  if(!valor||valor<=0){$('lan-erro').textContent='Informe um valor maior que zero.';return;}
  if(categoria==='Dízimo'&&!membro){$('lan-erro').textContent='Selecione o membro do dízimo.';return;}
  // Chave única deste lançamento: toque duplo/reenvio não duplica.
  lancamentoPendente={
    tipo:tipoLancamento,data:$('lan-data').value,categoria,membro,
    descricao:$('lan-descricao').value.trim(),valor,
    chave:(crypto.randomUUID?crypto.randomUUID():'lan-'+Date.now()+'-'+Math.random().toString(16).slice(2))
  };
  const dataBr=lancamentoPendente.data.split('-').reverse().join('/');
  $('lan-resumo').innerHTML=
    '<dt>Tipo</dt><dd>'+(tipoLancamento==='receita'?'Receita':'Despesa')+'</dd>'+
    '<dt>Data</dt><dd>'+esc(dataBr)+'</dd>'+
    '<dt>Categoria</dt><dd>'+esc(categoria)+'</dd>'+
    (membro?'<dt>Membro</dt><dd>'+esc(membro)+'</dd>':'')+
    '<dt>Descrição</dt><dd>'+esc(lancamentoPendente.descricao)+'</dd>'+
    '<dt>Valor</dt><dd>'+moedaReal(valor)+'</dd>';
  $('lan-confirmacao').hidden=false;
  $('lan-confirmacao').scrollIntoView({behavior:'smooth',block:'center'});
};
$('lan-voltar').onclick=()=>{$('lan-confirmacao').hidden=true;lancamentoPendente=null;};
$('lan-confirmar').onclick=async()=>{
  if(!lancamentoPendente||enviandoLancamento)return; // trava contra toque duplo
  enviandoLancamento=true;
  $('lan-confirmar').disabled=true; $('lan-voltar').disabled=true;
  $('lan-confirmar').textContent='Gravando…';
  try{
    const d=await api('lancar',{lancamento:lancamentoPendente});
    $('lan-resultado').textContent='Lançamento gravado. ID '+d.id+'.';
    lancamentoPendente=null; $('lancar-form').reset();
    $('lan-data').value=new Date().toISOString().slice(0,10); preencherCategorias();
    dadosPainel=await api('painel'); dadosRelatorios=await api('relatorios'); renderizar();
  }catch(e){
    $('lan-resultado').textContent=e.message;
  }finally{
    enviandoLancamento=false;
    $('lan-confirmar').disabled=false; $('lan-voltar').disabled=false;
    $('lan-confirmar').textContent='Confirmar lançamento';
  }
};

renderizar();
if(token)carregar().catch(()=>{apagarAcessoSalvo();token='';papel='';});
if('serviceWorker' in navigator){
  navigator.serviceWorker.register('sw.js').then(reg=>{
    reg.addEventListener('updatefound',()=>{const w=reg.installing;if(!w)return;w.addEventListener('statechange',()=>{
      if(w.state==='installed'&&navigator.serviceWorker.controller){const a=$('aviso');a.hidden=false;a.innerHTML='Nova versão disponível. <button onclick="location.reload()">Atualizar agora</button>';}
    });});
  }).catch(()=>{});
}
