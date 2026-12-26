/**
 * Financeiro IPVP — backend Apps Script (Tesouraria IPVP 2.0).
 * ESCRITA ATIVADA na planilha NOVA 2027 (autorização do Pr. Fredson em 2026-12-24).
 * Instale num projeto Apps Script SEPARADO (não apague nem substitua o
 * código atual da planilha). PLANILHA_ID abaixo aponta para a planilha
 * NOVA "Tesouraria IPVP 2.0 — 2027" (mesmo formato, começando do zero
 * em 2027, com Histórico 2026). A planilha original Sistema Financeiro
 * IPVP fica INTACTA; a trava 2 continua protegendo-a.
 *
 * Paridade com o sistema atual: lançamentos (listar/editar/excluir),
 * recibos, comprovantes no Drive, membros, compromissos (CRUD), logs e
 * importação de extrato com anti-duplicidade por hash. Conselho vê SOMENTE
 * painel/relatórios (totais e gráficos) e o Histórico 2026 (relatório);
 * o servidor barra todo o resto. O lançamento de abertura "Saldo 2026"
 * (01/01/2027) é só do pastor, com as mesmas travas e anti-duplicidade.
 * Toda escrita passa por escrita_(): trava 1 + trava 2 (original),
 * LockService, validações e registro na aba Logs.
 *
 * Instalação: rode definirSenhasNaInstalacao() uma vez, trocando os
 * textos de exemplo pelas senhas escolhidas, e depois apague as senhas
 * do código. Ficam guardados apenas hash SHA-256 + salt, nas
 * Propriedades do Script — nunca a senha em si.
 *
 * Acesso decidido pelo Pr. Fredson: login somente no aplicativo, sem
 * login Google. Por isso o web app é publicado como "Qualquer pessoa":
 * qualquer pessoa que descubra a URL /exec consegue CHAMAR o backend,
 * mas nenhum dado sai sem usuário+senha corretos e token de sessão
 * válido. A proteção são as senhas fortes (hash+salt), o token curto
 * e a URL tratada como segredo — não compartilhe a URL /exec.
 */

var USUARIOS_PADRAO = {
  tesoureira: { nome: 'Jucirene Lopes da Silva Cunha', papel: 'tesoureira', ativo: true, versaoAuth: 1 },
  pastor:     { nome: 'Fredson Fagundes Cerqueira',   papel: 'pastor',     ativo: true, versaoAuth: 1 },
  conselho:   { nome: 'Conselho IPVP',                papel: 'conselho',   ativo: true, versaoAuth: 1 }
};
var PAPEIS = ['pastor', 'tesoureira', 'conselho'];
// Registro dinâmico de usuários (admin do pastor, atualização 32): fica nas
// Propriedades do Script (usuarios_json), nunca na planilha. Sem registro,
// valem os três acessos padrão acima. Senhas continuam só como hash+salt
// (salt_<login>/hash_<login>); a lista devolvida ao app nunca traz hash.
var SESSAO_MINUTOS = 30;
var ACESSO_SALVO_DIAS = 30; // token longo revogável, renovado a cada uso
var ESCRITA_ATIVADA = true; // TRAVA 1: ativada na planilha nova 2027 por autorização do Pr. Fredson (2026-12-24)
var PLANILHA_ID = '1Bl9KU7zMe-0s3HenKtpX3Um03e5w0im__hKtQFeKOMM'; // Tesouraria IPVP 2.0 — 2027 (nova, 2026-12-24)
var PLANILHA_ORIGINAL_ID = '1RxiCKGXxcSVdagGPx53-q8uklDw0ZOq2ZOvCV9w23zc';
var ESCRITA_NA_ORIGINAL_AUTORIZADA = false; // TRAVA 2: escrita na original exige esta segunda trava
var PASTA_COMPROVANTES = 'Tesouraria IPVP 2.0 — Comprovantes';
var PASTA_DOCUMENTOS = 'Tesouraria IPVP 2.0 — Documentos';
var ABA_DOCUMENTOS = 'Documentos';
var CABECALHO_DOCUMENTOS = ['ID','Tipo','MesRef','DataRef','Nome','Mime','DriveId','Url','VinculoTipo','VinculoId','Origem','Hash','Tamanho','CriadoEm','Usuario','Status','Descricao','Categoria'];
var CATEGORIAS_DOCUMENTO = ['despesas','entradas','recibos','extratos'];
var TIPOS_DOCUMENTO = ['extrato','recibo-criado','recibo-importado','comprovante','nota'];
var DOCUMENTO_MAX_BYTES = 15 * 1024 * 1024;
var COMPROVANTE_MAX_BYTES = 10 * 1024 * 1024;
var COMPROVANTE_MIMES = ['image/png', 'image/jpeg', 'image/jpg', 'image/gif', 'image/webp', 'image/heic', 'image/heif', 'application/pdf'];
function planilha_() {
  return PLANILHA_ID ? SpreadsheetApp.openById(PLANILHA_ID)
                     : SpreadsheetApp.getActiveSpreadsheet();
}
function ambiente_() {
  return PLANILHA_ID === PLANILHA_ORIGINAL_ID ? 'original' : '2027 (nova)';
}
var CATEGORIAS = {
  receita: ['Dízimo', 'Oferta', 'Ofertas Específicas', 'Parcerias', 'Outras Receitas'],
  despesa: ['Causas Locais', 'Patrimônio', 'Sustento Pastoral', 'Verba Presbiterial', 'Outras Despesas', 'Ação Social', 'Evangelismo Local']
};
// Histórico 2026 (arquivo morto) e lançamento de abertura de 2027.
// A aba Historico_2026 guarda linhas AGREGADAS (uma por tipo+categoria+mês):
//   Tipo | Categoria | Mes | Total     (ex.: receita | Dízimo | 1 | 1234.56)
// Sem a aba, o histórico é só uma PRÉVIA somente leitura dos lançamentos
// de 2026 da planilha apontada (cópia de teste nesta fase).
var ANO_HISTORICO = 2026;
var ABA_HISTORICO_2026 = 'Historico_2026';
var SALDO_ABERTURA_2026 = {
  dataISO: '2027-01-01', data: '01/01/2027',
  categoria: 'Outras Receitas', descricao: 'Saldo 2026'
};

function definirSenhasNaInstalacao() {
  // TROQUE os três textos abaixo na instalação e apague depois de rodar.
  var senhas = {
    tesoureira: 'TROCAR-NA-INSTALACAO-1',
    pastor:     'TROCAR-NA-INSTALACAO-2',
    conselho:   'TROCAR-NA-INSTALACAO-3'
  };
  var props = PropertiesService.getScriptProperties();
  var anteriores = usuarios_();
  var registro = {};
  Object.keys(senhas).forEach(function (u) {
    definirSenhaUsuario_(u, senhas[u]);
    registro[u] = { nome: USUARIOS_PADRAO[u].nome, papel: USUARIOS_PADRAO[u].papel,
      ativo: true, versaoAuth: ((anteriores[u] || {}).versaoAuth || 1) + 1 };
  });
  props.setProperty('usuarios_json', JSON.stringify(registro));
  revogarTodosAcessosSalvos_(); // trocar senha derruba acessos salvos antigos
  Logger.log('Senhas definidas. Agora apague as senhas desta função e salve.');
}

function hash_(texto) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, texto, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function usuarios_() {
  var bruto = PropertiesService.getScriptProperties().getProperty('usuarios_json');
  if (!bruto) return JSON.parse(JSON.stringify(USUARIOS_PADRAO));
  try {
    var mapa = JSON.parse(bruto);
    return (mapa && typeof mapa === 'object') ? mapa : {};
  } catch (e) { return {}; }
}
function salvarUsuarios_(mapa) {
  PropertiesService.getScriptProperties().setProperty('usuarios_json', JSON.stringify(mapa));
}
function normalizarLogin_(v) { return String(v == null ? '' : v).trim().toLowerCase(); }
function comparacaoSegura_(a, b) {
  a = String(a || ''); b = String(b || '');
  var dif = a.length ^ b.length;
  for (var i = 0; i < Math.max(a.length, b.length); i++) {
    dif |= (a.charCodeAt(i % Math.max(1, a.length)) || 0) ^ (b.charCodeAt(i % Math.max(1, b.length)) || 0);
  }
  return dif === 0;
}
// Hash de senha v2: SHA-256 iterado (2000 voltas) com salt único por usuário.
// O formato antigo (hash único) continua aceito no login e é atualizado
// automaticamente para v2 no primeiro acesso correto.
var SENHA_ITERACOES = 2000;
function hashSenha_(salt, senha, iteracoes) {
  var h = hash_(salt + ':' + senha);
  for (var i = 1; i < iteracoes; i++) h = hash_(h + ':' + salt);
  return h;
}
function definirSenhaUsuario_(login, senha) {
  var props = PropertiesService.getScriptProperties();
  var salt = Utilities.getUuid() + Utilities.getUuid();
  props.setProperty('salt_' + login, salt);
  props.setProperty('hash_' + login,
    'v2$' + SENHA_ITERACOES + '$' + hashSenha_(salt, String(senha), SENHA_ITERACOES));
}
function verificarSenhaUsuario_(login, senha) {
  var props = PropertiesService.getScriptProperties();
  var salt = props.getProperty('salt_' + login);
  var esperado = props.getProperty('hash_' + login);
  if (!salt || !esperado) return false;
  senha = String(senha == null ? '' : senha);
  if (esperado.indexOf('v2$') === 0) {
    var partes = esperado.split('$');
    var iter = Math.min(20000, Math.max(1, parseInt(partes[1], 10) || SENHA_ITERACOES));
    return comparacaoSegura_(hashSenha_(salt, senha, iter), partes[2] || '');
  }
  return comparacaoSegura_(hash_(salt + ':' + senha), esperado);
}
function validarSenhaNova_(login, senha) {
  senha = String(senha == null ? '' : senha);
  if (senha.length < 8) throw new Error('A senha nova precisa ter pelo menos 8 caracteres.');
  if (senha.length > 128) throw new Error('A senha nova é longa demais (máximo de 128 caracteres).');
  if (!/[A-Za-zÀ-ÿ]/.test(senha) || !/[0-9]/.test(senha)) {
    throw new Error('A senha nova precisa ter letras e números.');
  }
  if (senha.toLowerCase() === login) throw new Error('A senha não pode ser igual ao login.');
}
function revogarAcessosSalvosDoUsuario_(login) {
  var props = PropertiesService.getScriptProperties();
  props.getKeys().forEach(function (k) {
    if (k.indexOf('acesso_') !== 0) return;
    try {
      var sessao = JSON.parse(props.getProperty(k) || '{}');
      if (sessao.usuario === login) props.deleteProperty(k);
    } catch (e) {}
  });
}
function registrarAdmin_(sessao, acao, detalhes) {
  try {
    var abaLogs = planilha_().getSheetByName('Logs');
    if (abaLogs) anexarLinha_(abaLogs, [new Date(), sessao.nome, acao, detalhes]);
  } catch (e) { /* auditoria não pode travar a administração */ }
}
function confirmarSenhaPastor_(sessao, senhaAtual) {
  if (!senhaAtual || !verificarSenhaUsuario_(sessao.usuario, senhaAtual)) {
    loginRegistrarFalha_(sessao.usuario);
    Utilities.sleep(800);
    throw new Error('Confirme com a sua senha atual de pastor para administrar usuários.');
  }
  loginLimparFalhas_(sessao.usuario);
}
function contarPastoresAtivos_(mapa) {
  return Object.keys(mapa).filter(function (k) {
    return mapa[k] && mapa[k].papel === 'pastor' && mapa[k].ativo !== false;
  }).length;
}
// Recuperação de senha (atualização 38): o pedido NÃO troca a senha.
// Fica pendente para o pastor analisar; ele é avisado por e-mail na hora
// e vê o pedido ao entrar (Painel) e em Usuários e senhas. Só depois da
// análise ele redefine (ou recusa) — nada é automático.
var RECUPERACOES_SENHA_PROP = 'recuperacoes_senha_json';
var RECUPERACAO_MENSAGEM = 'Pedido registrado. Em breve você receberá uma nova senha, após a análise do administrador.';
function recuperacoesSenha_() {
  try {
    var lista = JSON.parse(PropertiesService.getScriptProperties()
      .getProperty(RECUPERACOES_SENHA_PROP) || '[]');
    return Array.isArray(lista) ? lista.filter(function (x) { return x && x.usuario; }) : [];
  } catch (e) { return []; }
}
function salvarRecuperacoesSenha_(lista) {
  PropertiesService.getScriptProperties().setProperty(
    RECUPERACOES_SENHA_PROP, JSON.stringify((lista || []).slice(-50)));
}
function limparRecuperacaoSenha_(login) {
  login = normalizarLogin_(login);
  var lista = recuperacoesSenha_();
  var nova = lista.filter(function (x) { return x.usuario !== login; });
  if (nova.length !== lista.length) salvarRecuperacoesSenha_(nova);
}
function recuperacoesPendentes_() {
  var mapa = usuarios_();
  return recuperacoesSenha_().map(function (x) {
    var u = mapa[x.usuario] || {};
    return { id: String(x.id || ''), usuario: x.usuario,
      nome: String(u.nome || x.nome || x.usuario), papel: String(u.papel || x.papel || ''),
      contato: String(x.contato || ''), mensagem: String(x.mensagem || ''),
      criadoEm: String(x.criadoEm || ''), atualizadoEm: String(x.atualizadoEm || x.criadoEm || ''),
      tentativas: Number(x.tentativas) || 1 };
  }).sort(function (a, b) { return String(b.atualizadoEm).localeCompare(String(a.atualizadoEm)); });
}
function avisarPastorRecuperacao_(pedido) {
  var destino = '';
  try { destino = String(EMAIL_PASTOR || '').trim(); } catch (e) {}
  if (!destino) { try { destino = emailPadraoLembretes_(); } catch (e) {} }
  if (!destino) return false;
  var quando = Utilities.formatDate(new Date(), 'America/Bahia', 'dd/MM/yyyy HH:mm');
  MailApp.sendEmail({
    to: destino,
    subject: '[Tesouraria IPVP] Pedido de recuperação de senha — ' + pedido.usuario,
    body: 'Fredson, chegou um pedido de recuperação de senha na Tesouraria IPVP 2.0.\n\n' +
      'Usuário: ' + pedido.usuario + '\nNome: ' + pedido.nome +
      '\nPerfil: ' + pedido.papel + '\nData/hora: ' + quando +
      (pedido.contato ? '\nContato informado: ' + pedido.contato : '') +
      (pedido.mensagem ? '\nMensagem: ' + pedido.mensagem : '') +
      '\n\nA senha NÃO foi trocada automaticamente. Analise se faz ou não uma nova senha: ' +
      'abra a Tesouraria IPVP 2.0, entre como pastor e vá em Mais > Usuários e senhas. ' +
      'Lá o pedido fica pendente para redefinir ou recusar.',
    name: 'Tesouraria IPVP 2.0'
  });
  return true;
}

// Atualização 41 — redefinição do ADMINISTRADOR (pastor) por código no
// e-mail cadastrado (EMAIL_PASTOR fixo no servidor, nunca endereço
// informado na tela). Código de 6 dígitos, só hash+salt guardado,
// validade de 15 minutos, no máximo 5 tentativas e reenvio com freio.
// Outros perfis continuam no fluxo de análise do pastor (atualização 38).
var RECUPERACAO_PASTOR_MINUTOS = 15;
var RECUPERACAO_PASTOR_MAX_TENTATIVAS = 5;
function chaveRecuperacaoPastor_(login) {
  return 'recuperacao_pastor_' + hash_(normalizarLogin_(login));
}
function gerarCodigoPastor_() {
  var bruto = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  var numero = parseInt(bruto.slice(0, 12), 16) % 1000000;
  return ('000000' + numero).slice(-6);
}
function enviarCodigoPastor_(login, u) {
  var props = PropertiesService.getScriptProperties();
  var chave = chaveRecuperacaoPastor_(login);
  var anterior = null;
  try { anterior = JSON.parse(props.getProperty(chave) || 'null'); } catch (e) {}
  var agora = Date.now();
  // Freio de reenvio: um código a cada 2 minutos por pastor.
  if (anterior && anterior.criadoEm && agora - anterior.criadoEm < 2 * 60 * 1000) {
    return { recebido: true, etapa: 'codigo',
      mensagem: 'Se o usuário for o pastor, o código já foi enviado ao e-mail cadastrado. Aguarde 2 minutos para pedir outro.' };
  }
  var codigo = gerarCodigoPastor_();
  var salt = Utilities.getUuid();
  props.setProperty(chave, JSON.stringify({
    salt: salt, hash: hash_(salt + ':' + login + ':' + codigo),
    criadoEm: agora, expiraEm: agora + RECUPERACAO_PASTOR_MINUTOS * 60 * 1000,
    tentativas: 0
  }));
  var destino = '';
  try { destino = String(EMAIL_PASTOR || '').trim(); } catch (e) {}
  if (!destino) { try { destino = emailPadraoLembretes_(); } catch (e) {} }
  if (!destino) {
    props.deleteProperty(chave);
    throw new Error('E-mail do pastor não cadastrado no servidor.');
  }
  MailApp.sendEmail({
    to: destino,
    subject: '[Tesouraria IPVP] Código para redefinir a senha do pastor',
    body: 'Fredson, foi pedida a redefinição da senha do pastor na Tesouraria IPVP 2.0.\n\n' +
      'Usuário: ' + login + '\nCódigo: ' + codigo +
      '\nValidade: ' + RECUPERACAO_PASTOR_MINUTOS + ' minutos.\n\n' +
      'Digite o código somente no aplicativo. Se não foi você, ignore este e-mail: ' +
      'a senha atual continua valendo e o código expira sozinho.',
    name: 'Tesouraria IPVP 2.0'
  });
  registrarAdmin_({ nome: 'Sistema' }, 'Código de redefinição do pastor enviado',
    login + ' · código enviado ao e-mail cadastrado, validade de ' +
    RECUPERACAO_PASTOR_MINUTOS + ' minutos');
  return { recebido: true, etapa: 'codigo',
    mensagem: 'Código enviado ao e-mail cadastrado do pastor. Ele vale por ' +
      RECUPERACAO_PASTOR_MINUTOS + ' minutos.' };
}
function redefinirSenhaPastorComCodigo_(req) {
  var login = normalizarLogin_(req && req.usuario);
  var codigo = String((req && req.codigo) || '').trim();
  var senhaNova = String((req && req.senhaNova) || '');
  var erroGenerico = 'Código inválido ou expirado. Peça um novo código.';
  if (!/^[a-z0-9._-]{3,30}$/.test(login) || !/^[0-9]{6}$/.test(codigo)) {
    Utilities.sleep(800); throw new Error(erroGenerico);
  }
  validarSenhaNova_(login, senhaNova);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var mapa = usuarios_();
    var u = mapa[login];
    if (!u || u.ativo === false || u.papel !== 'pastor') {
      Utilities.sleep(800); throw new Error(erroGenerico);
    }
    var props = PropertiesService.getScriptProperties();
    var chave = chaveRecuperacaoPastor_(login);
    var registro = null;
    try { registro = JSON.parse(props.getProperty(chave) || 'null'); } catch (e) {}
    if (!registro || !registro.hash || Date.now() > Number(registro.expiraEm || 0)) {
      props.deleteProperty(chave); Utilities.sleep(800); throw new Error(erroGenerico);
    }
    if ((Number(registro.tentativas) || 0) >= RECUPERACAO_PASTOR_MAX_TENTATIVAS) {
      props.deleteProperty(chave); throw new Error('Muitas tentativas. Peça um novo código.');
    }
    var esperado = hash_(registro.salt + ':' + login + ':' + codigo);
    if (!comparacaoSegura_(esperado, registro.hash)) {
      registro.tentativas = (Number(registro.tentativas) || 0) + 1;
      if (registro.tentativas >= RECUPERACAO_PASTOR_MAX_TENTATIVAS) props.deleteProperty(chave);
      else props.setProperty(chave, JSON.stringify(registro));
      Utilities.sleep(800); throw new Error(erroGenerico);
    }
    // Código certo: troca a senha, derruba sessões/acessos salvos e
    // invalida o código (uso único).
    definirSenhaUsuario_(login, senhaNova);
    u.versaoAuth = (Number(u.versaoAuth) || 1) + 1;
    u.atualizadoEm = new Date().toISOString();
    mapa[login] = u; salvarUsuarios_(mapa);
    props.deleteProperty(chave);
    revogarAcessosSalvosDoUsuario_(login);
    loginLimparFalhas_(login);
    limparRecuperacaoSenha_(login);
    registrarAdmin_({ nome: 'Sistema' }, 'Senha do pastor redefinida por código',
      login + ' · código do e-mail cadastrado confirmado; sessões anteriores revogadas');
    try {
      var destino = String(EMAIL_PASTOR || '').trim();
      if (destino) MailApp.sendEmail({
        to: destino,
        subject: '[Tesouraria IPVP] Senha do pastor redefinida',
        body: 'Fredson, a senha do usuário ' + login + ' foi redefinida com o código ' +
          'enviado ao seu e-mail. As sessões anteriores foram encerradas. ' +
          'Se não foi você, entre em contato e troque a senha imediatamente.',
        name: 'Tesouraria IPVP 2.0'
      });
    } catch (e) {}
    return { redefinida: true,
      mensagem: 'Senha do pastor redefinida. Entre com a nova senha.' };
  } finally { lock.releaseLock(); }
}

function solicitarRecuperacaoSenha_(req) {
  // Resposta sempre igual, exista ou não o usuário: não revela cadastros.
  var resposta = { recebido: true, mensagem: RECUPERACAO_MENSAGEM };
  var login = normalizarLogin_(req && req.usuario);
  if (!/^[a-z0-9._-]{3,30}$/.test(login)) return resposta;
  var contato = String((req && req.contato) || '').replace(/[\u0000-\u001f\u007f]/g, ' ')
    .trim().replace(/\s+/g, ' ').slice(0, 120);
  var mensagem = String((req && req.mensagem) || '').replace(/[\u0000-\u001f\u007f]/g, ' ')
    .trim().replace(/\s+/g, ' ').slice(0, 300);
  // Freio anti-spam por usuário: no máximo um aviso a cada 10 minutos.
  // Pastor tem freio próprio de reenvio do código (2 minutos).
  var ehPastor = false;
  try { var possivel = usuarios_()[login]; ehPastor = !!(possivel && possivel.papel === 'pastor' && possivel.ativo !== false); } catch (e) {}
  var chaveFreio = 'recuperacao_freio_' + hash_(login);
  if (!ehPastor) {
    try {
      if (CacheService.getScriptCache().get(chaveFreio)) return resposta;
      CacheService.getScriptCache().put(chaveFreio, '1', 600);
    } catch (e) {}
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var u = usuarios_()[login];
    if (!u || u.ativo === false || PAPEIS.indexOf(u.papel) < 0) return resposta;
    if (u.papel === 'pastor') return enviarCodigoPastor_(login, u);
    var lista = recuperacoesSenha_();
    var agora = new Date(), agoraISO = agora.toISOString();
    var pedido = null;
    for (var i = 0; i < lista.length; i++) {
      if (lista[i].usuario === login) { pedido = lista[i]; break; }
    }
    var avisar = false;
    if (pedido) {
      var ultimoAviso = Date.parse(pedido.ultimoAvisoEm || pedido.criadoEm || '') || 0;
      pedido.contato = contato || pedido.contato || '';
      pedido.mensagem = mensagem || pedido.mensagem || '';
      pedido.atualizadoEm = agoraISO;
      pedido.tentativas = (Number(pedido.tentativas) || 1) + 1;
      avisar = agora.getTime() - ultimoAviso >= 24 * 60 * 60 * 1000;
    } else {
      pedido = { id: Utilities.getUuid(), usuario: login,
        nome: String(u.nome || login), papel: u.papel, contato: contato,
        mensagem: mensagem, criadoEm: agoraISO, atualizadoEm: agoraISO, tentativas: 1 };
      lista.push(pedido);
      avisar = true;
    }
    pedido.nome = String(u.nome || login); pedido.papel = u.papel;
    salvarRecuperacoesSenha_(lista);
    if (avisar) {
      try {
        if (avisarPastorRecuperacao_(pedido)) {
          pedido.ultimoAvisoEm = agoraISO;
          salvarRecuperacoesSenha_(lista);
        }
      } catch (e) { /* pedido continua pendente no app mesmo sem e-mail */ }
    }
    registrarAdmin_({ nome: 'Sistema' }, 'Pedido de recuperação de senha',
      login + ' · ' + pedido.nome + ' · aguardando análise do pastor');
    return resposta;
  } finally { lock.releaseLock(); }
}
function resolverRecuperacaoSenha_(sessao, req) {
  confirmarSenhaPastor_(sessao, req && req.senhaAtual);
  var id = String((req && req.id) || '');
  var login = normalizarLogin_(req && req.usuario);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var lista = recuperacoesSenha_();
    var nova = lista.filter(function (x) {
      return id ? String(x.id || '') !== id : x.usuario !== login;
    });
    if (nova.length === lista.length) throw new Error('Pedido não encontrado. Atualize a lista.');
    salvarRecuperacoesSenha_(nova);
    registrarAdmin_(sessao, 'Pedido de recuperação recusado/concluído',
      (login || id) + ' · analisado pelo pastor, sem troca automática de senha');
    return { resolvido: true, recuperacoes: recuperacoesPendentes_() };
  } finally { lock.releaseLock(); }
}
function usuariosListar_(sessao) {
  var mapa = usuarios_();
  var props = PropertiesService.getScriptProperties();
  var itens = Object.keys(mapa).sort().map(function (login) {
    var u = mapa[login] || {};
    return { usuario: login, nome: String(u.nome || login), papel: u.papel,
      ativo: u.ativo !== false, temSenha: !!props.getProperty('hash_' + login),
      ehVoce: login === sessao.usuario };
  });
  return { itens: itens, papeis: PAPEIS.slice(), recuperacoes: recuperacoesPendentes_() };
}
function usuarioSalvar_(sessao, req) {
  confirmarSenhaPastor_(sessao, req.senhaAtual);
  var original = normalizarLogin_(req.usuarioOriginal);
  var login = normalizarLogin_(req.usuario);
  var nome = String(req.nome == null ? '' : req.nome).trim().replace(/\s+/g, ' ');
  var papel = String(req.papel || '');
  var ativo = req.ativo !== false;
  var senhaNova = req.senhaNova == null ? '' : String(req.senhaNova);
  if (!/^[a-z0-9._-]{3,30}$/.test(login)) {
    throw new Error('Login inválido: use de 3 a 30 letras minúsculas, números, ponto, hífen ou sublinhado.');
  }
  if (nome.length < 2 || nome.length > 80) throw new Error('Informe o nome (de 2 a 80 caracteres).');
  if (PAPEIS.indexOf(papel) < 0) throw new Error('Perfil inválido.');
  if (senhaNova) validarSenhaNova_(login, senhaNova);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var mapa = usuarios_();
    var existente = original ? mapa[original] : null;
    if (original && !existente) throw new Error('Usuário não encontrado. Atualize a lista e tente de novo.');
    if (!original && mapa[login]) throw new Error('Já existe um usuário com este login.');
    if (original && login !== original && mapa[login]) throw new Error('Já existe um usuário com este login.');
    if (!original && !senhaNova) throw new Error('Informe a senha do novo usuário.');
    var ehVoce = original && original === sessao.usuario;
    if (ehVoce && login !== original) throw new Error('Você não pode trocar o seu próprio login. Crie outro pastor, entre com ele e altere depois.');
    if (ehVoce && (papel !== 'pastor' || !ativo)) throw new Error('Você não pode rebaixar nem desativar o seu próprio acesso de pastor.');
    if (existente && existente.papel === 'pastor' && existente.ativo !== false &&
        (papel !== 'pastor' || !ativo) && contarPastoresAtivos_(mapa) <= 1) {
      throw new Error('Este é o único pastor ativo. Crie outro pastor antes de alterar este acesso.');
    }
    var props = PropertiesService.getScriptProperties();
    var agora = new Date().toISOString();
    var anterior = existente || {};
    var mudouAcesso = !existente || login !== original || papel !== anterior.papel ||
      ativo !== (anterior.ativo !== false) || !!senhaNova;
    if (original && login !== original) {
      // Troca de login: move hash/salt (a senha continua a mesma, salvo
      // se uma nova foi informada) e derruba os acessos salvos antigos.
      if (!senhaNova) {
        var saltAntigo = props.getProperty('salt_' + original);
        var hashAntigo = props.getProperty('hash_' + original);
        if (saltAntigo) props.setProperty('salt_' + login, saltAntigo);
        if (hashAntigo) props.setProperty('hash_' + login, hashAntigo);
      }
      props.deleteProperty('salt_' + original);
      props.deleteProperty('hash_' + original);
      delete mapa[original];
      revogarAcessosSalvosDoUsuario_(original);
      loginLimparFalhas_(original);
    }
    if (senhaNova) { definirSenhaUsuario_(login, senhaNova); limparRecuperacaoSenha_(login); if (original) limparRecuperacaoSenha_(original); }
    mapa[login] = { nome: nome, papel: papel, ativo: ativo,
      versaoAuth: (anterior.versaoAuth || 1) + (mudouAcesso && existente ? 1 : 0),
      criadoEm: anterior.criadoEm || agora, atualizadoEm: agora };
    salvarUsuarios_(mapa);
    if (mudouAcesso) revogarAcessosSalvosDoUsuario_(login);
    registrarAdmin_(sessao, existente ? 'Usuário alterado' : 'Usuário criado',
      login + ' · ' + nome + ' · perfil ' + papel + (ativo ? ' · ativo' : ' · desativado') +
      (senhaNova ? ' · senha redefinida' : '') +
      (original && login !== original ? ' · login anterior: ' + original : ''));
    return { usuario: login, nome: nome, papel: papel, ativo: ativo,
      // Trocar a própria senha derruba as sessões (inclusive esta):
      // o app pede login de novo com a senha nova.
      relogar: !!(ehVoce && senhaNova), itens: usuariosListar_(sessao).itens,
      recuperacoes: recuperacoesPendentes_() };
  } finally { lock.releaseLock(); }
}
function usuarioExcluir_(sessao, req) {
  confirmarSenhaPastor_(sessao, req.senhaAtual);
  var login = normalizarLogin_(req.usuario);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var mapa = usuarios_();
    var existente = mapa[login];
    if (!existente) throw new Error('Usuário não encontrado. Atualize a lista e tente de novo.');
    if (login === sessao.usuario) throw new Error('Você não pode excluir o seu próprio acesso. Desative os outros ou crie outro pastor antes.');
    if (existente.papel === 'pastor' && existente.ativo !== false && contarPastoresAtivos_(mapa) <= 1) {
      throw new Error('Este é o único pastor ativo e não pode ser excluído.');
    }
    var props = PropertiesService.getScriptProperties();
    delete mapa[login];
    salvarUsuarios_(mapa);
    props.deleteProperty('salt_' + login);
    props.deleteProperty('hash_' + login);
    revogarAcessosSalvosDoUsuario_(login);
    loginLimparFalhas_(login);
    limparRecuperacaoSenha_(login);
    registrarAdmin_(sessao, 'Usuário excluído',
      login + ' · ' + String(existente.nome || '') + ' · perfil ' + existente.papel);
    return { usuario: login, excluido: true, itens: usuariosListar_(sessao).itens, recuperacoes: recuperacoesPendentes_() };
  } finally { lock.releaseLock(); }
}

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    if (req.acao === 'login') return json_({ ok: true, dados: login_(req.usuario, req.senha, !!req.salvar) });
    if (req.acao === 'recuperacao-senha-solicitar') return json_({ ok: true, dados: solicitarRecuperacaoSenha_(req) });
    if (req.acao === 'recuperacao-pastor-redefinir') return json_({ ok: true, dados: redefinirSenhaPastorComCodigo_(req) });
    var sessao = validarToken_(req.token);
    if (req.acao === 'sair') { revogarToken_(req.token); return json_({ ok: true, dados: { saiu: true } }); }
    switch (req.acao) {
      // Conselho: somente painel e relatórios (totais/gráficos).
      // Histórico 2026 é relatório: conselho, tesoureira e pastor podem ver.
      case 'painel':       return json_({ ok: true, dados: painel_(sessao) });
      case 'relatorios':   return json_({ ok: true, dados: relatorios_(req) });
      case 'sincronizar-ano': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: sincronizarAno_(sessao) });
      case 'historico-2026': return json_({ ok: true, dados: historico2026_() });
      case 'relatorio-email': return json_({ ok: true, dados: relatorioEmail_(sessao, req) });
      // Saldo de abertura: SOMENTE pastor (prévia e confirmação).
      case 'saldo-abertura-2026': exigir_(sessao, ['pastor']); return json_({ ok: true, dados: saldoAbertura2026_(sessao, req) });
      // Administração de usuários/senhas/perfis: SOMENTE pastor, com
      // confirmação da senha atual a cada alteração (servidor barra o resto).
      case 'usuarios-listar': exigir_(sessao, ['pastor']); return json_({ ok: true, dados: usuariosListar_(sessao) });
      case 'usuario-salvar': exigir_(sessao, ['pastor']); return json_({ ok: true, dados: usuarioSalvar_(sessao, req) });
      case 'usuario-excluir': exigir_(sessao, ['pastor']); return json_({ ok: true, dados: usuarioExcluir_(sessao, req) });
      case 'recuperacao-senha-resolver': exigir_(sessao, ['pastor']); return json_({ ok: true, dados: resolverRecuperacaoSenha_(sessao, req) });
      // Todo o resto: tesoureira e pastor (servidor barra o conselho).
      case 'dizimos':      exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: dizimos_() });
      case 'compromissos': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: compromissos_() });
      case 'lancar-opcoes': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: { categorias: CATEGORIAS, membros: membros_(), escritaAtivada: ESCRITA_ATIVADA } });
      case 'lancar': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: lancar_(sessao, req.lancamento || {}) });
      case 'lancar-lote': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: lancarLote_(sessao, req.lancamentos || []) });
      case 'lancamentos': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: lancamentos_(req) });
      case 'lancamento-editar': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: lancamentoEditar_(sessao, req.lancamento || {}) });
      case 'lancamento-excluir': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: lancamentoExcluir_(sessao, req.tipo, req.id) });
      case 'recibos': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: recibos_() });
      case 'recibo-salvar': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: reciboSalvar_(sessao, req.recibo || {}) });
      case 'recibo-excluir': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: reciboExcluir_(sessao, req.id) });
      case 'comprovante-upload': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: comprovanteUpload_(sessao, req) });
      // Documentos/Anexos: extrato/recibo/comprovante podem ter nome de
      // dizimista — Conselho NÃO acessa (só relatórios agregados).
      case 'documentos': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: documentos_(req) });
      case 'documento-baixar': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: documentoBaixar_(req.id) });
      case 'documento-upload': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: documentoUpload_(sessao, req) });
      case 'extrato-hashes': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: extratoHashes_() });
      case 'membros': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: { membros: membros_() } });
      case 'membro-salvar': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: membroSalvar_(sessao, req.nome) });
      case 'compromisso-salvar': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: compromissoSalvar_(sessao, req.compromisso || {}) });
      case 'compromisso-excluir': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: compromissoExcluir_(sessao, req.id) });
      case 'lembretes-status': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: lembretesStatus_() });
      case 'lembretes-instalar': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: lembretesInstalar_(sessao) });
      case 'backup-status': exigir_(sessao, ['pastor']); return json_({ ok: true, dados: backupStatus_() });
      case 'backup-instalar': exigir_(sessao, ['pastor']); return json_({ ok: true, dados: backupInstalar_(sessao) });
      case 'backup-agora': exigir_(sessao, ['pastor']); return json_({ ok: true, dados: backupAgora_(sessao) });
      case 'logs': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: logs_() });
      case 'extrato-importar': exigir_(sessao, ['tesoureira', 'pastor']); return json_({ ok: true, dados: extratoImportar_(sessao, req.lote || {}) });
      default: throw new Error('Ação desconhecida.');
    }
  } catch (err) {
    return json_({ ok: false, erro: String(err.message || err) });
  }
}

var LOGIN_MAX_FALHAS = 5;
var LOGIN_BLOQUEIO_SEGUNDOS = 15 * 60;
// Trava de tentativas: 5 senhas erradas seguidas bloqueiam o usuário
// por 15 minutos (contador no CacheService; acerto zera o contador).
function loginFalhas_(usuario) {
  try {
    var bruto = CacheService.getScriptCache().get('login_falhas_' + hash_(String(usuario || '')));
    return bruto ? JSON.parse(bruto) : { falhas: 0, bloqueadoAte: 0 };
  } catch (e) { return { falhas: 0, bloqueadoAte: 0 }; }
}
function loginRegistrarFalha_(usuario) {
  try {
    var estado = loginFalhas_(usuario);
    estado.falhas = (estado.falhas || 0) + 1;
    if (estado.falhas >= LOGIN_MAX_FALHAS) estado.bloqueadoAte = Date.now() + LOGIN_BLOQUEIO_SEGUNDOS * 1000;
    CacheService.getScriptCache().put('login_falhas_' + hash_(String(usuario || '')),
      JSON.stringify(estado), LOGIN_BLOQUEIO_SEGUNDOS);
  } catch (e) {}
}
function loginLimparFalhas_(usuario) {
  try { CacheService.getScriptCache().remove('login_falhas_' + hash_(String(usuario || ''))); } catch (e) {}
}
function login_(usuario, senha, salvar) {
  usuario = normalizarLogin_(usuario);
  var estadoLogin = loginFalhas_(usuario);
  if (estadoLogin.bloqueadoAte && estadoLogin.bloqueadoAte > Date.now()) {
    var minutos = Math.max(1, Math.ceil((estadoLogin.bloqueadoAte - Date.now()) / 60000));
    throw new Error('Muitas tentativas de senha. Aguarde ' + minutos + ' minuto(s) e tente novamente.');
  }
  var u = usuarios_()[usuario];
  var props = PropertiesService.getScriptProperties();
  if (!u || u.ativo === false || PAPEIS.indexOf(u.papel) < 0 ||
      !verificarSenhaUsuario_(usuario, senha)) {
    loginRegistrarFalha_(usuario);
    Utilities.sleep(800); // freio simples contra tentativa repetida
    throw new Error('Usuário ou senha incorretos.');
  }
  loginLimparFalhas_(usuario);
  // Migra hash antigo (único) para o formato iterado v2, sem trocar a senha.
  var hashAtual = props.getProperty('hash_' + usuario) || '';
  if (hashAtual.indexOf('v2$') !== 0) definirSenhaUsuario_(usuario, senha);
  var token = Utilities.getUuid() + Utilities.getUuid();
  var sessao = { usuario: usuario, papel: u.papel, nome: u.nome,
    versaoAuth: u.versaoAuth || 1 };
  if (salvar) {
    // Acesso salvo: o aparelho guarda só este token (nunca a senha).
    // No servidor fica apenas o hash do token, com validade renovável.
    sessao.expira = Date.now() + ACESSO_SALVO_DIAS * 24 * 60 * 60 * 1000;
    props.setProperty('acesso_' + hash_(token), JSON.stringify(sessao));
  } else {
    CacheService.getScriptCache().put('sessao_' + token,
      JSON.stringify(sessao), SESSAO_MINUTOS * 60);
  }
  // registrarLog_(u.nome, 'Login', ''); // DESATIVADO nesta fase: não gravar nada.
  return { token: token, papel: u.papel, nome: u.nome, salvo: !!salvar };
}

// A sessão vale só enquanto o usuário existir, estiver ativo e a versão
// de autenticação for a mesma: trocar senha/perfil, desativar ou excluir
// derruba na hora as sessões abertas e os acessos salvos daquele usuário.
function conferirSessaoAtual_(sessao) {
  var u = usuarios_()[sessao.usuario];
  if (!u || u.ativo === false || PAPEIS.indexOf(u.papel) < 0 ||
      (sessao.versaoAuth || 1) !== (u.versaoAuth || 1)) {
    throw new Error('Sessão expirada. Entre novamente.');
  }
  sessao.papel = u.papel;
  sessao.nome = u.nome;
  return sessao;
}
function validarToken_(token) {
  if (!token) throw new Error('Sessão expirada. Entre novamente.');
  var bruto = CacheService.getScriptCache().get('sessao_' + token);
  if (bruto) return conferirSessaoAtual_(JSON.parse(bruto));
  // Acesso salvo neste aparelho (token longo revogável).
  var props = PropertiesService.getScriptProperties();
  var chave = 'acesso_' + hash_(token);
  bruto = props.getProperty(chave);
  if (!bruto) throw new Error('Sessão expirada. Entre novamente.');
  var sessao = JSON.parse(bruto);
  if (!sessao.expira || sessao.expira < Date.now()) {
    props.deleteProperty(chave);
    throw new Error('Acesso salvo expirado. Entre novamente.');
  }
  sessao = conferirSessaoAtual_(sessao);
  // Renova a validade no uso (no máximo uma gravação por dia).
  var novaValidade = Date.now() + ACESSO_SALVO_DIAS * 24 * 60 * 60 * 1000;
  if (sessao.expira < novaValidade - 24 * 60 * 60 * 1000) {
    sessao.expira = novaValidade;
    props.setProperty(chave, JSON.stringify(sessao));
  }
  return sessao;
}

function revogarToken_(token) {
  if (!token) return;
  CacheService.getScriptCache().remove('sessao_' + token);
  PropertiesService.getScriptProperties().deleteProperty('acesso_' + hash_(token));
}

function revogarTodosAcessosSalvos_() {
  var props = PropertiesService.getScriptProperties();
  props.getKeys().forEach(function (k) {
    if (k.indexOf('acesso_') === 0) props.deleteProperty(k);
  });
}

function exigir_(sessao, papeis) {
  if (papeis.indexOf(sessao.papel) < 0) throw new Error('Este acesso é somente para relatórios.');
}

// ---------- Trava única de escrita ----------
// TODA escrita (lançar/editar/excluir/recibo/membro/compromisso/upload/
// importar) passa por aqui: trava 1 (ESCRITA_ATIVADA), trava 2 (original),
// LockService e registro na aba Logs. `executar` valida e grava, devolvendo
// { dados, detalhes } — detalhes vai para o log.
function escrita_(sessao, acaoLog, executar) {
  if (!ESCRITA_ATIVADA) {
    throw new Error('Escrita desativada nesta fase de teste. Nada foi gravado. Ativar só após testar na cópia e com autorização do Pr. Fredson.');
  }
  if (PLANILHA_ID === PLANILHA_ORIGINAL_ID && !ESCRITA_NA_ORIGINAL_AUTORIZADA) {
    throw new Error('Escrita na planilha original bloqueada pela segunda trava. Nada foi gravado.');
  }
  var abaLogs = planilha_().getSheetByName('Logs');
  if (!abaLogs) throw new Error('Aba não encontrada: Logs');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var resultado = executar();
    anexarLinha_(abaLogs, [new Date(), sessao.nome, acaoLog, String(resultado.detalhes || '')]);
    return resultado.dados;
  } finally {
    lock.releaseLock();
  }
}

// ---------- Utilidades ----------
function abaSheet_(nome) {
  var sh = planilha_().getSheetByName(nome);
  if (!sh) throw new Error('Aba não encontrada: ' + nome);
  return sh;
}
function aba_(nome) {
  return abaSheet_(nome).getDataRange().getValues();
}
function num_(v) {
  if (typeof v === 'number') return v;
  var s = String(v == null ? '' : v).trim().replace(/\s/g, '');
  if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.'); // 1.234,56
  return parseFloat(s) || 0;
}
function arredondar2_(v) { return Math.round(num_(v) * 100) / 100; }
function normalizarTexto_(v) {
  return String(v == null ? '' : v).toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ').trim();
}
function dataObj_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  var s = String(v == null ? '' : v).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return montarData_(Number(m[1]), Number(m[2]), Number(m[3]));
  m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  if (m) return montarData_(Number(m[3]), Number(m[2]), Number(m[1]));
  return null;
}
function montarData_(ano, mes, dia) {
  var d = new Date(ano, mes - 1, dia);
  return (d.getFullYear() === ano && d.getMonth() === mes - 1 && d.getDate() === dia) ? d : null;
}
function dois_(n) { return ('0' + n).slice(-2); }
function data_(v) {
  var d = dataObj_(v);
  return d ? dois_(d.getDate()) + '/' + dois_(d.getMonth() + 1) + '/' + d.getFullYear() : String(v || '');
}
function dataISO_(v) {
  var d = dataObj_(v);
  return d ? d.getFullYear() + '-' + dois_(d.getMonth() + 1) + '-' + dois_(d.getDate()) : '';
}
function dataHora_(v) {
  var d = v instanceof Date ? v : dataObj_(v);
  if (!d) return String(v || '');
  return data_(d) + ' ' + dois_(d.getHours()) + ':' + dois_(d.getMinutes());
}
function mesmoMes_(v) {
  var h = new Date(), d = dataObj_(v);
  return !!d && d.getMonth() === h.getMonth() && d.getFullYear() === h.getFullYear();
}
function idSaida_(v) {
  var n = num_(v);
  return (String(v).trim() !== '' && n > 0 && String(n) === String(v).trim()) ? n : v;
}
function proximoId_(nomeAba, colunaId) {
  // Só a coluna de IDs (não a aba inteira): rápido mesmo com milhares de linhas.
  var sheet = abaSheet_(nomeAba);
  if (!sheet.getLastRow || !sheet.getRange(1,1,1,1).getValues) { // ambiente limitado (testes simulados)
    var maiorAlt = 0;
    aba_(nomeAba).slice(1).forEach(function (r) { var n = num_(r[colunaId]); if (n > maiorAlt) maiorAlt = n; });
    return maiorAlt + 1;
  }
  var ultima = sheet.getLastRow();
  if (ultima < 2) return 1;
  var maior = 0;
  sheet.getRange(2, colunaId + 1, ultima - 1, 1).getValues().forEach(function (r) {
    var n = num_(r[0]); if (n > maior) maior = n;
  });
  return maior + 1;
}
// Localiza a linha (1-based na planilha) pelo ID; lança erro se não existir.
function encontrarLinha_(nomeAba, colunaId, id, rotulo) {
  if (id === undefined || id === null || String(id).trim() === '') throw new Error('Informe o ID de ' + rotulo + '.');
  var sheet = abaSheet_(nomeAba);
  if (!sheet.getLastRow || !sheet.getRange(1,1,1,1).getValues) {
    var valoresAlt = aba_(nomeAba);
    for (var j = 1; j < valoresAlt.length; j++) {
      if (String(valoresAlt[j][colunaId]).trim() === String(id).trim())
        return { linha: j + 1, valores: valoresAlt[j] };
    }
    throw new Error(rotulo.charAt(0).toUpperCase() + rotulo.slice(1) + ' não encontrado (ID ' + id + ').');
  }
  var ultima = sheet.getLastRow();
  if (ultima >= 2) {
    var ids = sheet.getRange(2, colunaId + 1, ultima - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() === String(id).trim()) {
        var largura = sheet.getLastColumn ? Math.max(sheet.getLastColumn(), colunaId + 1) : colunaId + 1;
        return { linha: i + 2, valores: sheet.getRange(i + 2, 1, 1, largura).getValues()[0] };
      }
    }
  }
  throw new Error(rotulo.charAt(0).toUpperCase() + rotulo.slice(1) + ' não encontrado (ID ' + id + ').');
}
// Anti-injeção de fórmula: texto começando com = + - @ (ou tab/CR) viraria
// fórmula ao gravar/exportar. Prefixa apóstrofo (marca de texto no Sheets)
// e textoLido_ remove a marca ao ler, para a tela mostrar o original.
function textoSeguroPlanilha_(valor) {
  if (typeof valor !== 'string') return valor;
  return /^[=+\-@\t\r]/.test(valor) ? "'" + valor : valor;
}
function textoLido_(valor) {
  var s = String(valor == null ? '' : valor);
  return /^'[=+\-@\t\r]/.test(s) ? s.slice(1) : s;
}
function linhaSeguraPlanilha_(valores) {
  return valores.map(textoSeguroPlanilha_);
}
function anexarLinha_(sheet, valores) {
  sheet.appendRow(linhaSeguraPlanilha_(valores));
}
function gravarCelula_(sheet, linha, coluna0, valor) {
  sheet.getRange(linha, coluna0 + 1).setValue(textoSeguroPlanilha_(valor));
}
function gravarLinha_(sheet, linha, valores) {
  sheet.getRange(linha, 1, 1, valores.length).setValues([linhaSeguraPlanilha_(valores)]);
}

// ---------- Leitura base ----------
// Receitas: Data, Descrição, Categoria, Valor, ID, Hash_Extrato, Status_Lote, ID_Lote
function receitas_() {
  return aba_('Receitas').slice(1).filter(function (r) { return r[0]; }).map(function (r) {
    return { tipo: 'receita', id: idSaida_(r[4]), data: r[0], descricao: textoLido_(r[1]),
      categoria: String(r[2] || ''), valor: num_(r[3]),
      hashExtrato: String(r[5] || ''), statusLote: String(r[6] || ''), idLote: String(r[7] || '') };
  });
}
// Despesas: na prática B=categoria e C=descrição (cabeçalho está invertido; respeitar o uso real).
// Colunas: Data, Categoria(B), Descrição(C), Valor, ID, Comprovante, Usuário, Hash_Extrato
function despesas_() {
  return aba_('Despesas').slice(1).filter(function (r) { return r[0]; }).map(function (r) {
    return { tipo: 'despesa', id: idSaida_(r[4]), data: r[0], categoria: String(r[1] || ''),
      descricao: textoLido_(r[2]), valor: num_(r[3]),
      comprovante: String(r[5] || ''), usuario: String(r[6] || ''), hashExtrato: String(r[7] || '') };
  });
}
function soma_(lista) { return lista.reduce(function (s, x) { return s + x.valor; }, 0); }
function porCategoria_(lista) {
  var mapa = {};
  lista.forEach(function (x) { mapa[x.categoria] = (mapa[x.categoria] || 0) + x.valor; });
  return Object.keys(mapa).sort().map(function (c) { return { categoria: c, total: arredondar2_(mapa[c]) }; });
}
function graficos_(rec, des) {
  var nomes = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
  var hoje = new Date(), meses = [], indice = {};
  for (var i = 11; i >= 0; i--) {
    var d = new Date(hoje.getFullYear(), hoje.getMonth() - i, 1);
    var chave = d.getFullYear() + '-' + dois_(d.getMonth() + 1);
    indice[chave] = meses.length;
    meses.push({ rotulo: nomes[d.getMonth()] + '/' + String(d.getFullYear()).slice(-2), receitas: 0, despesas: 0 });
  }
  function acumular(lista, campo) {
    lista.forEach(function (x) {
      var d = dataObj_(x.data);
      if (!d) return;
      var pos = indice[d.getFullYear() + '-' + dois_(d.getMonth() + 1)];
      if (pos !== undefined) meses[pos][campo] = arredondar2_(meses[pos][campo] + x.valor);
    });
  }
  acumular(rec, 'receitas');
  acumular(des, 'despesas');
  return { meses: meses, receitasCategoria: porCategoria_(rec), despesasCategoria: porCategoria_(des) };
}

/* Cálculos conferidos: saldo anterior (antes do mês) + entradas do mês
   − saídas do mês = saldo atual; dízimos hoje/semana/mês; mês a mês com
   saldo acumulado. Tudo derivado dos lançamentos (valores iniciais como
   "Saldo 2026" entram como receita e compõem o saldo). */
function resumoFinanceiro_(rec, des) {
  var hoje = new Date(); hoje.setHours(0,0,0,0);
  var inicioMes = new Date(hoje.getFullYear(), hoje.getMonth(), 1);
  var diaSemana = (hoje.getDay() + 6) % 7; // segunda = 0
  var inicioSemana = new Date(hoje); inicioSemana.setDate(hoje.getDate() - diaSemana);
  function somaFiltro(lista, fn) { return arredondar2_(soma_(lista.filter(fn))); }
  function antesMes(x) { var d=dataObj_(x.data); return d && d < inicioMes; }
  function noMes(x) { var d=dataObj_(x.data); return d && d >= inicioMes && d.getMonth()===hoje.getMonth() && d.getFullYear()===hoje.getFullYear(); }
  var saldoAnterior = arredondar2_(somaFiltro(rec,antesMes) - somaFiltro(des,antesMes));
  var entradasMes = somaFiltro(rec,noMes), saidasMes = somaFiltro(des,noMes);
  var diz = rec.filter(function(x){return /d[ií]zimo/i.test(x.categoria);});
  function desde(inicio){return function(x){var d=dataObj_(x.data);return d&&d>=inicio;};}
  var mesesMapa = {};
  rec.concat(des).forEach(function(x){
    var d=dataObj_(x.data); if(!d) return;
    var chave=d.getFullYear()+'-'+dois_(d.getMonth()+1);
    if(!mesesMapa[chave]) mesesMapa[chave]={mes:chave,entradas:0,saidas:0};
    mesesMapa[chave][x.tipo==='receita'?'entradas':'saidas']+=x.valor;
  });
  var acumulado=0;
  var meses=Object.keys(mesesMapa).sort().map(function(k){
    var m=mesesMapa[k]; m.entradas=arredondar2_(m.entradas); m.saidas=arredondar2_(m.saidas);
    m.saldoMes=arredondar2_(m.entradas-m.saidas); acumulado=arredondar2_(acumulado+m.saldoMes);
    m.saldoAcumulado=acumulado; return m;
  });
  return {
    saldoAnterior: saldoAnterior, entradasMes: entradasMes, saidasMes: saidasMes,
    saldoAtual: arredondar2_(saldoAnterior + entradasMes - saidasMes),
    receitasTotal: arredondar2_(soma_(rec)), despesasTotal: arredondar2_(soma_(des)),
    dizimosHoje: somaFiltro(diz,desde(hoje)), dizimosSemana: somaFiltro(diz,desde(inicioSemana)),
    dizimosMes: somaFiltro(diz,noMes), meses: meses
  };
}


/* ===== Cache de cálculos (otimização pedida pelo Pr. Fredson) =====
   Meses fechados ficam ARMAZENADOS na aba Cache_Calculos (uma linha por
   mês: entradas, saídas, dízimos e totais por categoria). Painel e
   relatórios leem SÓ essa aba pequena — não recalculam o ano inteiro a
   cada pedido. Lançar/editar/excluir/importar ajusta apenas o(s) mês(es)
   afetado(s) por delta, dentro da mesma trava de escrita, sem esperar
   recálculo total. Editar mês passado invalida e recalcula só aquele mês
   (delta -antigo +novo). O botão "Sincronizar ano todo" (ação
   sincronizar-ano) refaz tudo a partir dos lançamentos e regrava o cache.
   Dízimos por dia (hoje/semana) e últimos lançamentos ficam nas
   Propriedades do Script. Se algo do cache falhar, a escrita do
   lançamento NUNCA falha por isso: o mês é marcado sujo e recalculado
   na próxima leitura. */
var ABA_CACHE_CALCULOS = 'Cache_Calculos';
var CABECALHO_CACHE = ['Mes', 'Entradas', 'Saidas', 'Dizimos', 'ReceitasCategoriaJSON', 'DespesasCategoriaJSON', 'QtdLancamentos', 'AtualizadoEm'];
function mesChave_(data) { var d = dataObj_(data); return d ? d.getFullYear() + '-' + dois_(d.getMonth() + 1) : ''; }
function mesVazio_(chave) { return { mes: chave, entradas: 0, saidas: 0, dizimos: 0, recCat: {}, desCat: {}, qtd: 0 }; }
function somarMapa_(mapa, chave, delta) {
  mapa[chave] = arredondar2_((mapa[chave] || 0) + delta);
  if (!mapa[chave]) delete mapa[chave];
}
function aplicarItemMes_(meses, tipo, data, categoria, valorDelta, qtdDelta) {
  var chave = mesChave_(data); if (!chave) return '';
  var m = meses[chave] || (meses[chave] = mesVazio_(chave));
  if (tipo === 'receita') { m.entradas = arredondar2_(m.entradas + valorDelta); somarMapa_(m.recCat, categoria || 'Sem categoria', valorDelta); }
  else { m.saidas = arredondar2_(m.saidas + valorDelta); somarMapa_(m.desCat, categoria || 'Sem categoria', valorDelta); }
  if (tipo === 'receita' && /d[ií]zimo/i.test(categoria || '')) m.dizimos = arredondar2_(m.dizimos + valorDelta);
  m.qtd += qtdDelta;
  if (m.qtd <= 0 && !m.entradas && !m.saidas) delete meses[chave];
  return chave;
}
function agregarCompleto_() {
  var rec = receitas_(), des = despesas_(), meses = {}, dizDias = {};
  var limiteDias = new Date(); limiteDias.setDate(limiteDias.getDate() - 62);
  rec.forEach(function (x) {
    aplicarItemMes_(meses, 'receita', x.data, x.categoria, x.valor, 1);
    var d = dataObj_(x.data);
    if (d && d >= limiteDias && /d[ií]zimo/i.test(x.categoria)) {
      var iso = dataISO_(d); dizDias[iso] = arredondar2_((dizDias[iso] || 0) + x.valor);
    }
  });
  des.forEach(function (x) { aplicarItemMes_(meses, 'despesa', x.data, x.categoria, x.valor, 1); });
  var ultimos = rec.concat(des).sort(function (a, b) {
      var da = dataObj_(a.data), db = dataObj_(b.data);
      return (db ? db.getTime() : 0) - (da ? da.getTime() : 0);
    }).slice(0, 8).map(function (x) {
      return { tipo: x.tipo, id: x.id, data: data_(x.data), dataISO: dataISO_(x.data), descricao: x.descricao, categoria: x.categoria, valor: x.valor };
    });
  return { meses: meses, dizDias: dizDias, ultimos: ultimos, qtdTotal: rec.length + des.length };
}
function metaCache_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('cache_calc_meta') || '{}'); }
  catch (e) { return {}; }
}
function podeGravarCache_() {
  return ESCRITA_ATIVADA && !(PLANILHA_ID === PLANILHA_ORIGINAL_ID && !ESCRITA_NA_ORIGINAL_AUTORIZADA);
}
function lerCacheMeses_() {
  var aba = planilha_().getSheetByName(ABA_CACHE_CALCULOS);
  if (!aba) return null;
  var valores = aba.getDataRange().getValues();
  if (!valores.length || String(valores[0][0]) !== 'Mes') return null;
  var meses = {};
  valores.slice(1).forEach(function (r) {
    var chave = String(r[0] || '').trim();
    if (!/^\d{4}-\d{2}$/.test(chave)) return;
    var m = mesVazio_(chave);
    m.entradas = arredondar2_(r[1]); m.saidas = arredondar2_(r[2]); m.dizimos = arredondar2_(r[3]);
    try { m.recCat = JSON.parse(r[4] || '{}'); } catch (e) { m.recCat = {}; }
    try { m.desCat = JSON.parse(r[5] || '{}'); } catch (e) { m.desCat = {}; }
    m.qtd = Math.floor(num_(r[6]));
    meses[chave] = m;
  });
  return meses;
}
function salvarCache_(agg, sincronizado) {
  if (!podeGravarCache_()) return false;
  var ss = planilha_();
  var aba = ss.getSheetByName(ABA_CACHE_CALCULOS);
  if (!aba && ss.insertSheet) aba = ss.insertSheet(ABA_CACHE_CALCULOS);
  if (!aba) return false;
  var agora = new Date();
  var linhas = [CABECALHO_CACHE.slice()];
  Object.keys(agg.meses).sort().forEach(function (k) {
    var m = agg.meses[k];
    linhas.push([k, m.entradas, m.saidas, m.dizimos, JSON.stringify(m.recCat), JSON.stringify(m.desCat), m.qtd, agora]);
  });
  var antigas = aba.getDataRange ? aba.getDataRange().getValues().length : 0;
  if (aba.getRange) aba.getRange(1, 1, linhas.length, CABECALHO_CACHE.length).setValues(linhas.map(linhaSeguraPlanilha_));
  else linhas.forEach(function (l) { anexarLinha_(aba, l); });
  if (antigas > linhas.length && aba.deleteRows) aba.deleteRows(linhas.length + 1, antigas - linhas.length);
  var props = PropertiesService.getScriptProperties();
  var meta = metaCache_();
  meta.atualizadoEm = agora.toISOString();
  if (sincronizado) meta.sincronizadoEm = agora.toISOString();
  meta.qtdTotal = agg.qtdTotal;
  meta.sujos = [];
  props.setProperty('cache_calc_meta', JSON.stringify(meta));
  props.setProperty('cache_diz_dias', JSON.stringify(agg.dizDias || {}));
  props.setProperty('cache_ultimos', JSON.stringify(agg.ultimos || []));
  return true;
}
function aggDoCache_() {
  var meses = lerCacheMeses_();
  if (!meses) return null;
  var props = PropertiesService.getScriptProperties();
  var dizDias = {}, ultimos = [];
  try { dizDias = JSON.parse(props.getProperty('cache_diz_dias') || '{}'); } catch (e) {}
  try { ultimos = JSON.parse(props.getProperty('cache_ultimos') || '[]'); } catch (e) {}
  var qtd = 0; Object.keys(meses).forEach(function (k) { qtd += meses[k].qtd; });
  return { meses: meses, dizDias: dizDias, ultimos: ultimos, qtdTotal: qtd };
}
function qtdLancamentosPlanilha_() {
  try {
    var ss = planilha_();
    var r = ss.getSheetByName('Receitas'), d = ss.getSheetByName('Despesas');
    if (!r.getLastRow || !d.getLastRow) return -1;
    return Math.max(0, r.getLastRow() - 1) + Math.max(0, d.getLastRow() - 1);
  } catch (e) { return -1; }
}
/* Leitura rápida: cache; só recalcula se não há cache, se há mês sujo
   (recalcula SÓ os meses sujos) ou se a quantidade de linhas mudou fora
   do app (lançamento direto na planilha). */
function obterCalculos_() {
  var meta = metaCache_();
  var agg = null;
  try { agg = aggDoCache_(); } catch (e) { agg = null; }
  if (agg && !(meta.sujos && meta.sujos.length)) {
    var qtdPlanilha = qtdLancamentosPlanilha_();
    if (qtdPlanilha < 0 || qtdPlanilha === agg.qtdTotal) {
      return { agg: agg, fonte: 'cache', atualizadoEm: meta.atualizadoEm || '', sincronizadoEm: meta.sincronizadoEm || '' };
    }
  }
  if (agg && meta.sujos && meta.sujos.length) {
    // Invalidação cirúrgica: refaz só os meses sujos a partir dos lançamentos.
    var sujos = {}; meta.sujos.forEach(function (k) { sujos[k] = true; });
    Object.keys(sujos).forEach(function (k) { delete agg.meses[k]; });
    receitas_().forEach(function (x) { if (sujos[mesChave_(x.data)]) aplicarItemMes_(agg.meses, 'receita', x.data, x.categoria, x.valor, 1); });
    despesas_().forEach(function (x) { if (sujos[mesChave_(x.data)]) aplicarItemMes_(agg.meses, 'despesa', x.data, x.categoria, x.valor, 1); });
    agg.qtdTotal = 0; Object.keys(agg.meses).forEach(function (k) { agg.qtdTotal += agg.meses[k].qtd; });
    try { salvarCache_(agg, false); } catch (e) {}
    return { agg: agg, fonte: 'meses-recalculados', atualizadoEm: new Date().toISOString(), sincronizadoEm: meta.sincronizadoEm || '' };
  }
  agg = agregarCompleto_();
  try { salvarCache_(agg, false); } catch (e) {}
  return { agg: agg, fonte: 'recalculado', atualizadoEm: new Date().toISOString(), sincronizadoEm: meta.sincronizadoEm || '' };
}
/* Delta incremental após escrita já gravada. Nunca derruba a escrita:
   em falha, marca o mês sujo para recálculo cirúrgico na próxima leitura. */
function aplicarDeltasCache_(deltas) {
  if (!deltas || !deltas.length) return;
  try {
    var agg = aggDoCache_();
    if (!agg) return; // sem cache ainda: primeira leitura constrói
    var limiteDias = new Date(); limiteDias.setDate(limiteDias.getDate() - 62);
    deltas.forEach(function (d) {
      aplicarItemMes_(agg.meses, d.tipo, d.data, d.categoria, d.valorDelta, d.qtdDelta);
      var dt = dataObj_(d.data);
      if (dt && dt >= limiteDias && d.tipo === 'receita' && /d[ií]zimo/i.test(d.categoria || '')) {
        var iso = dataISO_(dt);
        agg.dizDias[iso] = arredondar2_((agg.dizDias[iso] || 0) + d.valorDelta);
        if (!agg.dizDias[iso]) delete agg.dizDias[iso];
      }
      if (d.qtdDelta > 0 && d.id !== undefined) {
        agg.ultimos = [{ tipo: d.tipo, id: d.id, data: data_(d.data), dataISO: dataISO_(d.data),
          descricao: d.descricao || '', categoria: d.categoria, valor: Math.abs(d.valorDelta) }]
          .concat(agg.ultimos.filter(function (u) { return !(u.tipo === d.tipo && String(u.id) === String(d.id)); })).slice(0, 8);
      } else if (d.qtdDelta < 0 && d.id !== undefined) {
        agg.ultimos = agg.ultimos.filter(function (u) { return !(u.tipo === d.tipo && String(u.id) === String(d.id)); });
      } else if (d.qtdDelta === 0 && d.id !== undefined) {
        agg.ultimos.forEach(function (u) {
          if (u.tipo === d.tipo && String(u.id) === String(d.id) && d.novo) {
            u.data = data_(d.novo.data); u.dataISO = dataISO_(d.novo.data);
            u.descricao = d.novo.descricao; u.categoria = d.novo.categoria; u.valor = d.novo.valor;
          }
        });
      }
      agg.qtdTotal += d.qtdDelta;
    });
    salvarCache_(agg, false);
  } catch (e) {
    try {
      var props = PropertiesService.getScriptProperties();
      var meta = metaCache_();
      meta.sujos = meta.sujos || [];
      deltas.forEach(function (d) { var k = mesChave_(d.data); if (k && meta.sujos.indexOf(k) < 0) meta.sujos.push(k); });
      props.setProperty('cache_calc_meta', JSON.stringify(meta));
    } catch (e2) {}
  }
}
function resumoDeMeses_(agg) {
  var hoje = new Date(); hoje.setHours(0, 0, 0, 0);
  var chaveAtual = hoje.getFullYear() + '-' + dois_(hoje.getMonth() + 1);
  var chaves = Object.keys(agg.meses).sort();
  var saldoAnterior = 0, entradasMes = 0, saidasMes = 0, dizimosMes = 0;
  var recTotal = 0, desTotal = 0, acumulado = 0;
  var recCat = {}, desCat = {};
  var meses = chaves.map(function (k) {
    var m = agg.meses[k];
    recTotal = arredondar2_(recTotal + m.entradas); desTotal = arredondar2_(desTotal + m.saidas);
    Object.keys(m.recCat).forEach(function (c) { recCat[c] = arredondar2_((recCat[c] || 0) + m.recCat[c]); });
    Object.keys(m.desCat).forEach(function (c) { desCat[c] = arredondar2_((desCat[c] || 0) + m.desCat[c]); });
    if (k < chaveAtual) saldoAnterior = arredondar2_(saldoAnterior + m.entradas - m.saidas);
    if (k === chaveAtual) { entradasMes = m.entradas; saidasMes = m.saidas; dizimosMes = m.dizimos; }
    var saldoMes = arredondar2_(m.entradas - m.saidas);
    acumulado = arredondar2_(acumulado + saldoMes);
    return { mes: k, entradas: m.entradas, saidas: m.saidas, saldoMes: saldoMes, saldoAcumulado: acumulado, recCat: m.recCat, desCat: m.desCat };
  });
  var inicioSemana = new Date(hoje); inicioSemana.setDate(hoje.getDate() - ((hoje.getDay() + 6) % 7));
  var dizHoje = 0, dizSemana = 0;
  Object.keys(agg.dizDias || {}).forEach(function (iso) {
    var d = dataObj_(iso); if (!d) return;
    if (d.getTime() === hoje.getTime()) dizHoje = arredondar2_(dizHoje + agg.dizDias[iso]);
    if (d >= inicioSemana) dizSemana = arredondar2_(dizSemana + agg.dizDias[iso]);
  });
  var nomes = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
  var grafMeses = [];
  for (var i = 11; i >= 0; i--) {
    var d = new Date(hoje.getFullYear(), hoje.getMonth() - i, 1);
    var k2 = d.getFullYear() + '-' + dois_(d.getMonth() + 1);
    var mm = agg.meses[k2];
    grafMeses.push({ rotulo: nomes[d.getMonth()] + '/' + String(d.getFullYear()).slice(-2),
      receitas: mm ? mm.entradas : 0, despesas: mm ? mm.saidas : 0 });
  }
  function listaCat(mapa) { return Object.keys(mapa).sort().map(function (c) { return { categoria: c, total: mapa[c] }; }); }
  return {
    resumo: {
      saldoAnterior: saldoAnterior, entradasMes: entradasMes, saidasMes: saidasMes,
      saldoMes: arredondar2_(entradasMes - saidasMes),
      saldoAtual: arredondar2_(saldoAnterior + entradasMes - saidasMes),
      receitasTotal: recTotal, despesasTotal: desTotal,
      dizimosHoje: dizHoje, dizimosSemana: dizSemana, dizimosMes: dizimosMes, meses: meses
    },
    receitasCategoria: listaCat(recCat), despesasCategoria: listaCat(desCat),
    graficos: { meses: grafMeses, receitasCategoria: listaCat(recCat), despesasCategoria: listaCat(desCat) }
  };
}
function sincronizarAno_(sessao) {
  var inicio = Date.now();
  return escrita_(sessao, 'Sincronização de cálculos (ano todo)', function () {
    var agg = agregarCompleto_();
    salvarCache_(agg, true);
    var calc = resumoDeMeses_(agg);
    return { dados: {
        sincronizado: true, meses: Object.keys(agg.meses).length, lancamentos: agg.qtdTotal,
        duracaoMs: Date.now() - inicio, atualizadoEm: new Date().toISOString(),
        resumo: calc.resumo, receitas: calc.receitasCategoria, despesas: calc.despesasCategoria, graficos: calc.graficos
      },
      detalhes: agg.qtdTotal + ' lançamento(s), ' + Object.keys(agg.meses).length + ' mês(es) recalculados' };
  });
}

function painel_(sessao) {
  var calc = obterCalculos_();
  var r = resumoDeMeses_(calc.agg);
  var base = {
    nome: sessao.nome,
    receitasTotal: r.resumo.receitasTotal, despesasTotal: r.resumo.despesasTotal,
    saldo: r.resumo.saldoAtual,
    receitasMes: r.resumo.entradasMes, despesasMes: r.resumo.saidasMes,
    ultimos: [], escritaAtivada: ESCRITA_ATIVADA, ambiente: ambiente_(),
    graficos: r.graficos, resumo: r.resumo,
    receitas: r.receitasCategoria, despesas: r.despesasCategoria,
    cache: { fonte: calc.fonte, atualizadoEm: calc.atualizadoEm, sincronizadoEm: calc.sincronizadoEm }
  };
  // Conselho: servidor NÃO envia dados de lançamento, só totais/relatórios.
  if (sessao.papel !== 'conselho') { base.ultimos = calc.agg.ultimos || []; garantirBackupDiario_(); }
  if (sessao.papel === 'pastor') base.recuperacoesPendentes = recuperacoesPendentes_().length;
  return base;
}

function relatorios_(req) {
  var calc = obterCalculos_();
  var r = resumoDeMeses_(calc.agg);
  // Conselho/Fiscal: saídas lançamento a lançamento (data, categoria,
  // destino/descrição, valor). Entradas NÃO vão individuais aqui:
  // só os agregados por categoria acima, sem nome de dizimista.
  var deMes = req && /^\d{4}-\d{2}$/.test(String(req.deMes || '')) ? String(req.deMes) : '';
  var ateMes = req && /^\d{4}-\d{2}$/.test(String(req.ateMes || '')) ? String(req.ateMes) : '';
  var despesasDetalhadas = despesas_().filter(function (x) {
    var chave = mesChave_(x.data);
    return (!deMes || chave >= deMes) && (!ateMes || chave <= ateMes);
  }).sort(function (a, b) {
    var da = dataObj_(a.data), db = dataObj_(b.data);
    var dif = (da ? da.getTime() : 0) - (db ? db.getTime() : 0);
    return dif !== 0 ? dif : num_(a.id) - num_(b.id);
  });
  var propsMapaRel = propsSelecionadas_(despesasDetalhadas.map(function (x) {
    return 'compromisso_despesa_' + x.id;
  }));
  despesasDetalhadas = despesasDetalhadas.map(function (x) {
    return { data: data_(x.data), dataISO: dataISO_(x.data), descricao: x.descricao,
      categoria: x.categoria, valor: x.valor,
      compromissoId: propsMapaRel['compromisso_despesa_' + x.id] || '' };
  });
  // Compromissos vao no relatorio (Conselho Fiscal: acompanhamento de
  // parcelamentos/despesas fixas) sem nenhum dado de dizimista.
  return { receitas: r.receitasCategoria, despesas: r.despesasCategoria, despesasDetalhadas: despesasDetalhadas,
    compromissos: compromissos_(),
    graficos: r.graficos, resumo: r.resumo,
    cache: { fonte: calc.fonte, atualizadoEm: calc.atualizadoEm, sincronizadoEm: calc.sincronizadoEm } };
}

// ---------- Histórico 2026 (relatório; conselho pode ver) ----------
// Fonte 1 (arquivo morto): aba Historico_2026, se existir com linhas
// válidas. Formato (cabeçalho na linha 1, uma linha agregada por
// tipo+categoria+mês — NÃO incluir linhas de total do ano, senão duplica):
//   Tipo     | Categoria        | Mes | Total
//   receita  | Dízimo           | 1   | 1234.56
//   despesa  | Patrimônio       | 1   | 567.89
// Tipo aceita receita/entrada ou despesa/saída; Mes aceita 1–12,
// "2026-01", "01/2026" ou jan/fev/...; Total é número (aceita "1.234,56").
// Fonte 2 (prévia): sem a aba (ou aba vazia), calcula SOMENTE LEITURA a
// partir dos lançamentos de 2026 da planilha apontada e avisa que é
// prévia até arquivar. Nunca grava nada nesta ação.
var MESES_HISTORICO = [
  { mes: 1, nome: 'Janeiro', rotulo: 'jan/2026' }, { mes: 2, nome: 'Fevereiro', rotulo: 'fev/2026' },
  { mes: 3, nome: 'Março', rotulo: 'mar/2026' }, { mes: 4, nome: 'Abril', rotulo: 'abr/2026' },
  { mes: 5, nome: 'Maio', rotulo: 'mai/2026' }, { mes: 6, nome: 'Junho', rotulo: 'jun/2026' },
  { mes: 7, nome: 'Julho', rotulo: 'jul/2026' }, { mes: 8, nome: 'Agosto', rotulo: 'ago/2026' },
  { mes: 9, nome: 'Setembro', rotulo: 'set/2026' }, { mes: 10, nome: 'Outubro', rotulo: 'out/2026' },
  { mes: 11, nome: 'Novembro', rotulo: 'nov/2026' }, { mes: 12, nome: 'Dezembro', rotulo: 'dez/2026' }
];
function tipoHistorico_(v) {
  var s = normalizarTexto_(v);
  if (['receita', 'receitas', 'entrada', 'entradas', 'credito'].indexOf(s) >= 0) return 'receita';
  if (['despesa', 'despesas', 'saida', 'saidas', 'debito'].indexOf(s) >= 0) return 'despesa';
  return '';
}
function mesHistorico_(v) {
  if (typeof v === 'number' && v >= 1 && v <= 12 && Math.floor(v) === v) return v;
  var s = normalizarTexto_(v);
  var m = s.match(/^(\d{1,2})$/) || s.match(/^2026-(\d{1,2})$/) || s.match(/^(\d{1,2})\/2026$/);
  if (m) { var n = Number(m[1]); return (n >= 1 && n <= 12) ? n : 0; }
  var nomes = { jan: 1, janeiro: 1, fev: 2, fevereiro: 2, mar: 3, marco: 3, abr: 4, abril: 4,
    mai: 5, maio: 5, jun: 6, junho: 6, jul: 7, julho: 7, ago: 8, agosto: 8,
    set: 9, setembro: 9, out: 10, outubro: 10, nov: 11, novembro: 11, dez: 12, dezembro: 12 };
  var chave = s.replace(/[^a-z]/g, '').replace(/2026$/, '');
  return nomes[chave] || 0;
}
// Junta linhas agregadas repetidas (mesmo tipo+categoria+mês) e ordena.
function consolidarHistorico_(linhas) {
  var mapa = {};
  linhas.forEach(function (l) {
    var chave = l.tipo + '|' + l.categoria + '|' + l.mes;
    if (!mapa[chave]) mapa[chave] = { tipo: l.tipo, categoria: l.categoria, mes: l.mes, total: 0 };
    mapa[chave].total = arredondar2_(mapa[chave].total + l.total);
  });
  return Object.keys(mapa).map(function (k) { return mapa[k]; })
    .filter(function (l) { return l.total !== 0; })
    .sort(function (a, b) {
      if (a.mes !== b.mes) return a.mes - b.mes;
      if (a.tipo !== b.tipo) return a.tipo === 'receita' ? -1 : 1;
      return a.categoria < b.categoria ? -1 : (a.categoria > b.categoria ? 1 : 0);
    });
}
function montarHistorico_(linhasBrutas, fonte, aviso, ignoradas) {
  var linhas = consolidarHistorico_(linhasBrutas);
  var entradas = 0, saidas = 0;
  var catEntradas = {}, catSaidas = {};
  var meses = MESES_HISTORICO.map(function (m) {
    return { mes: m.mes, nome: m.nome, rotulo: m.rotulo, entradas: 0, saidas: 0, saldo: 0 };
  });
  linhas.forEach(function (l) {
    var alvo = meses[l.mes - 1];
    if (l.tipo === 'receita') {
      entradas = arredondar2_(entradas + l.total);
      catEntradas[l.categoria] = arredondar2_((catEntradas[l.categoria] || 0) + l.total);
      alvo.entradas = arredondar2_(alvo.entradas + l.total);
    } else {
      saidas = arredondar2_(saidas + l.total);
      catSaidas[l.categoria] = arredondar2_((catSaidas[l.categoria] || 0) + l.total);
      alvo.saidas = arredondar2_(alvo.saidas + l.total);
    }
  });
  meses.forEach(function (m) { m.saldo = arredondar2_(m.entradas - m.saidas); });
  function listaCategorias(mapa) {
    return Object.keys(mapa).sort().map(function (c) { return { categoria: c, total: mapa[c] }; });
  }
  return {
    ano: ANO_HISTORICO, fonte: fonte, arquivado: fonte === 'arquivado',
    aviso: aviso || '', linhasIgnoradas: ignoradas || 0,
    totais: { entradas: entradas, saidas: saidas, saldo: arredondar2_(entradas - saidas) },
    porCategoria: { entradas: listaCategorias(catEntradas), saidas: listaCategorias(catSaidas) },
    meses: meses, linhas: linhas
  };
}
function historicoArquivado_(valores) {
  // Mapeia pelo cabeçalho normalizado, com fallback posicional A–D.
  var cabecalho = (valores[0] || []).map(function (c) { return normalizarTexto_(c); });
  function coluna(nomes, padrao) {
    for (var i = 0; i < nomes.length; i++) {
      var idx = cabecalho.indexOf(nomes[i]);
      if (idx >= 0) return idx;
    }
    return padrao;
  }
  var col = {
    tipo: coluna(['tipo', 'natureza'], 0),
    categoria: coluna(['categoria'], 1),
    mes: coluna(['mes', 'competencia', 'mes/ano'], 2),
    total: coluna(['total', 'valor', 'valor total'], 3)
  };
  var linhas = [], ignoradas = 0;
  valores.slice(1).forEach(function (r) {
    if (!r || !r.some(function (c) { return String(c == null ? '' : c).trim() !== ''; })) return;
    var tipo = tipoHistorico_(r[col.tipo]);
    var mes = mesHistorico_(r[col.mes]);
    var total = arredondar2_(r[col.total]);
    var categoria = String(r[col.categoria] || '').trim() || 'Sem categoria';
    if (!tipo || !mes || !total) { ignoradas++; return; }
    linhas.push({ tipo: tipo, categoria: categoria, mes: mes, total: total });
  });
  return { linhas: linhas, ignoradas: ignoradas };
}
function historicoPrevia_(aviso) {
  var linhas = [];
  function acumular(lista, tipo) {
    lista.forEach(function (x) {
      var d = dataObj_(x.data);
      if (!d || d.getFullYear() !== ANO_HISTORICO) return; // só 2026
      linhas.push({ tipo: tipo, categoria: String(x.categoria || '').trim() || 'Sem categoria',
        mes: d.getMonth() + 1, total: arredondar2_(x.valor) });
    });
  }
  acumular(receitas_(), 'receita');
  acumular(despesas_(), 'despesa');
  return montarHistorico_(linhas, 'previa', aviso, 0);
}
function historico2026_() {
  var aba = planilha_().getSheetByName(ABA_HISTORICO_2026);
  if (aba) {
    var arquivado = historicoArquivado_(aba.getDataRange().getValues());
    if (arquivado.linhas.length) return montarHistorico_(arquivado.linhas, 'arquivado', '', arquivado.ignoradas);
    return historicoPrevia_('Prévia: a aba ' + ABA_HISTORICO_2026 + ' existe, mas está vazia ou sem linhas válidas. ' +
      'Os valores abaixo foram calculados (somente leitura) dos lançamentos de 2026 da planilha apontada, ' +
      'até o arquivamento na aba ' + ABA_HISTORICO_2026 + '.');
  }
  return historicoPrevia_('Prévia: ainda não há aba ' + ABA_HISTORICO_2026 + ' (arquivo morto). ' +
    'Os valores abaixo foram calculados (somente leitura) dos lançamentos de 2026 da planilha apontada ' +
    'e podem mudar se houver lançamentos novos ou correções, até arquivar na aba ' + ABA_HISTORICO_2026 + '.');
}

// ---------- Saldo de abertura "Saldo 2026" (SÓ pastor) ----------
// Preparado para a virada do ano: receita em 01/01/2027, categoria
// "Outras Receitas", descrição "Saldo 2026", no valor confirmado pelo
// pastor (a prévia sugere o saldo do Histórico 2026). A confirmação
// passa pelas MESMAS travas de escrita_() (ESCRITA_ATIVADA + trava da
// original), exige confirmação explícita e recusa duplicidade: se já
// existir receita "Saldo 2026" em 01/01/2027, nada é gravado de novo.
function saldoAberturaExistente_() {
  var achado = null;
  receitas_().forEach(function (x) {
    if (!achado && dataISO_(x.data) === SALDO_ABERTURA_2026.dataISO &&
        normalizarTexto_(x.descricao) === normalizarTexto_(SALDO_ABERTURA_2026.descricao)) {
      achado = { id: x.id, valor: arredondar2_(x.valor), data: SALDO_ABERTURA_2026.data,
        dataISO: SALDO_ABERTURA_2026.dataISO, categoria: x.categoria, descricao: x.descricao };
    }
  });
  return achado;
}
function saldoAberturaPrevia_() {
  var hist = historico2026_();
  var existente = saldoAberturaExistente_();
  return {
    modo: 'previa',
    valorSugerido: hist.totais.saldo,
    fonteHistorico: hist.fonte, avisoHistorico: hist.aviso,
    data: SALDO_ABERTURA_2026.data, dataISO: SALDO_ABERTURA_2026.dataISO,
    categoria: SALDO_ABERTURA_2026.categoria, descricao: SALDO_ABERTURA_2026.descricao,
    jaExiste: !!existente, existente: existente,
    escritaAtivada: ESCRITA_ATIVADA, ambiente: ambiente_(),
    aviso: 'Lançamento de abertura preparado para a virada do ano: só confirme depois de fechar 2026 ' +
      '(conferir o saldo final e arquivar o Histórico 2026). Nada é gravado na prévia.'
  };
}
function saldoAbertura2026_(sessao, req) {
  var modo = String(req.modo || (req.confirmado ? 'confirmar' : 'previa'));
  if (modo === 'previa') return saldoAberturaPrevia_();
  if (modo !== 'confirmar') throw new Error('Modo inválido para o saldo de abertura (use previa ou confirmar).');
  return escrita_(sessao, 'Saldo de abertura 2026', function () {
    if (req.confirmado !== true) throw new Error('Confirme explicitamente o lançamento do Saldo 2026.');
    var valor = arredondar2_(req.valor);
    if (!valor || valor <= 0) {
      throw new Error('Valor do Saldo 2026 deve ser maior que zero. Se o saldo final for zero ou negativo, não lance a abertura e trate manualmente com a tesouraria.');
    }
    if (String(req.data || '') !== SALDO_ABERTURA_2026.dataISO) {
      throw new Error('A data do Saldo 2026 deve ser ' + SALDO_ABERTURA_2026.data + ' (abertura de 2027).');
    }
    if (String(req.categoria || '') !== SALDO_ABERTURA_2026.categoria) {
      throw new Error('A categoria do Saldo 2026 deve ser "' + SALDO_ABERTURA_2026.categoria + '".');
    }
    if (String(req.descricao || '') !== SALDO_ABERTURA_2026.descricao) {
      throw new Error('A descrição do lançamento de abertura deve ser "' + SALDO_ABERTURA_2026.descricao + '".');
    }
    var existente = saldoAberturaExistente_();
    if (existente) {
      throw new Error('O Saldo 2026 já foi lançado (ID ' + existente.id + ', ' + existente.data +
        '). Duplicidade recusada: nada foi gravado de novo.');
    }
    var sugerido = historico2026_().totais.saldo;
    var id = proximoId_('Receitas', 4);
    anexarLinha_(abaSheet_('Receitas'), [montarData_(2027, 1, 1), SALDO_ABERTURA_2026.descricao,
      SALDO_ABERTURA_2026.categoria, valor, id, '', '', '']);
    aplicarDeltasCache_([{ tipo: 'receita', data: montarData_(2027, 1, 1), categoria: SALDO_ABERTURA_2026.categoria,
      descricao: SALDO_ABERTURA_2026.descricao, id: id, valorDelta: valor, qtdDelta: 1 }]);
    return { dados: { id: id, valor: valor, data: SALDO_ABERTURA_2026.data,
        dataISO: SALDO_ABERTURA_2026.dataISO, categoria: SALDO_ABERTURA_2026.categoria,
        descricao: SALDO_ABERTURA_2026.descricao, jaExistia: false },
      detalhes: 'ID ' + id + ' · ' + SALDO_ABERTURA_2026.descricao + ' · ' + SALDO_ABERTURA_2026.data +
        ' · ' + SALDO_ABERTURA_2026.categoria + ' · R$ ' + valor.toFixed(2) +
        (sugerido !== valor ? ' · valor confirmado difere do saldo calculado de 2026 (R$ ' + sugerido.toFixed(2) + ')' : '') };
  });
}

function dizimos_() {
  return receitas_().filter(function (x) { return /d[ií]zimo/i.test(x.categoria); })
    .sort(function (a, b) { return (dataObj_(b.data) || 0) - (dataObj_(a.data) || 0); }).slice(0, 50)
    .map(function (x) { return { data: data_(x.data), descricao: x.descricao, valor: x.valor }; });
}

// ---------- Lançamentos ----------
function lancamentos_(req) {
  var tipo = req.tipo ? String(req.tipo) : '';
  if (tipo && tipo !== 'receita' && tipo !== 'despesa') throw new Error('Tipo de lançamento inválido.');
  var busca = normalizarTexto_(req.busca || '');
  var mesFiltro = /^\d{4}-\d{2}$/.test(String(req.mes || '')) ? String(req.mes) : '';
  var limite = Math.floor(num_(req.limite)) || 100;
  limite = Math.max(1, Math.min(5000, limite));
  var deslocamento = Math.max(0, Math.floor(num_(req.deslocamento)) || 0);
  var itens = [];
  if (tipo !== 'despesa') itens = itens.concat(receitas_());
  if (tipo !== 'receita') itens = itens.concat(despesas_());
  if (mesFiltro) itens = itens.filter(function (x) { return mesChave_(x.data) === mesFiltro; });
  var deISO = /^\d{4}-\d{2}-\d{2}$/.test(String(req.de || '')) ? String(req.de) : '';
  var ateISO = /^\d{4}-\d{2}-\d{2}$/.test(String(req.ate || '')) ? String(req.ate) : '';
  if (deISO || ateISO) itens = itens.filter(function (x) {
    var iso = dataISO_(x.data);
    return iso && (!deISO || iso >= deISO) && (!ateISO || iso <= ateISO);
  });
  if (busca) {
    itens = itens.filter(function (x) {
      return normalizarTexto_(x.descricao + ' ' + x.categoria).indexOf(busca) >= 0;
    });
  }
  itens.sort(function (a, b) {
    var da = dataObj_(a.data), db = dataObj_(b.data);
    var dif = (db ? db.getTime() : 0) - (da ? da.getTime() : 0);
    return dif !== 0 ? dif : num_(b.id) - num_(a.id);
  });
  var totalItens = itens.length;
  var paginaItens = itens.slice(deslocamento, deslocamento + limite);
  var propsMapa = propsSelecionadas_(paginaItens.reduce(function (acc, x) {
    acc.push('comp_receita_' + x.id); acc.push('compromisso_despesa_' + x.id); return acc;
  }, []));
  return { total: totalItens, deslocamento: deslocamento,
    temMais: deslocamento + limite < totalItens,
    itens: paginaItens.map(function (x) {
    return {
      tipo: x.tipo, id: x.id, dataISO: dataISO_(x.data), data: data_(x.data),
      descricao: x.descricao, categoria: x.categoria, valor: x.valor,
      // Receita não tem coluna de comprovante: referência fica nas
      // Propriedades do Script e é mesclada aqui.
      comprovante: x.tipo === 'despesa' ? (x.comprovante || '')
        : (propsMapa['comp_receita_' + x.id] || ''),
      compromissoId: x.tipo === 'despesa' ? (propsMapa['compromisso_despesa_' + x.id] || '') : '',
      hashExtrato: x.hashExtrato || '',
      statusLote: x.statusLote || '', idLote: x.idLote || '',
      usuario: x.usuario || ''
    };
  }) };
}
function extratoHashes_() {
  var hashes = [];
  aba_('Receitas').slice(1).forEach(function (r) { if (r[5]) hashes.push(String(r[5]).trim()); });
  aba_('Despesas').slice(1).forEach(function (r) { if (r[7]) hashes.push(String(r[7]).trim()); });
  return { hashes: hashes, total: hashes.length };
}

function validarLancamento_(lan) {
  var tipo = lan.tipo;
  if (tipo !== 'receita' && tipo !== 'despesa') throw new Error('Tipo de lançamento inválido.');
  if (CATEGORIAS[tipo].indexOf(lan.categoria) < 0) throw new Error('Categoria inválida para ' + tipo + '.');
  var valor = num_(lan.valor);
  if (!valor || valor <= 0) throw new Error('Valor deve ser maior que zero.');
  var descricao = String(lan.descricao || '').trim().slice(0, 300);
  var membroLan = String(lan.membro || '').trim().slice(0, 120);
  if (membroLan && (lan.categoria === 'Dízimo' || lan.categoria === 'Oferta') &&
      descricao.toLowerCase().indexOf(membroLan.toLowerCase()) < 0) {
    descricao = membroLan + (descricao ? ' — ' + descricao : '');
  }
  if (!descricao) throw new Error('Informe a descrição.');
  if (lan.categoria === 'Dízimo' && !String(lan.membro || '').trim()) throw new Error('Selecione o membro do dízimo.');
  var data = dataObj_(lan.data);
  if (!data) throw new Error('Data inválida.');
  return { tipo: tipo, data: data, categoria: lan.categoria, descricao: descricao, valor: arredondar2_(valor) };
}

/**
 * Escrita de lançamento — PREPARADA, mas bloqueada pelas travas (escrita_).
 * Tesoureira e pastor lançam; conselho nem chega aqui (exigir_ no doPost).
 * Respeita as colunas reais:
 * Receitas: Data, Descrição, Categoria, Valor, ID, Hash_Extrato, Status_Lote, ID_Lote
 * Despesas: Data, Categoria(B), Descrição(C), Valor, ID, Comprovante, Usuário, Hash_Extrato
 * Comprovante (URL): despesa grava na coluna; receita guarda referência
 * nas Propriedades do Script (sem coluna própria).
 */
function lancarUm_(sessao, lan, coletorDeltas, loteCtx) {
    var v = validarLancamento_(lan);
    var chave = String(lan.chave || '');
    if (!chave) throw new Error('Chave do lançamento ausente.');
    // Trava contra duplicidade: mesma chave nunca grava duas vezes.
    var props = PropertiesService.getScriptProperties();
    var chaveHash = hash_(chave);
    var jaGravada = loteCtx ? (loteCtx.chavesPlanilha[chaveHash] || loteCtx.chavesNovas[chaveHash] ||
                               props.getProperty('lanc_' + chaveHash))
                            : (chavesGravadasPlanilha_()[chaveHash] ||
                               props.getProperty('lanc_' + chaveHash));
    if (jaGravada) throw new Error('Este lançamento já foi gravado (duplicidade evitada).');

    var ss = planilha_(), id;
    var comprovante = String(lan.comprovante || '').trim();
    if (v.tipo === 'receita') {
      id = loteCtx ? loteCtx.proximoReceita++ : proximoId_('Receitas', 4);
      var linhaRec = [v.data, v.descricao, v.categoria, v.valor, id, '', '', '', chaveHash];
      if (loteCtx) loteCtx.linhasReceitas.push(linhaRec);
      else anexarLinha_(ss.getSheetByName('Receitas'), linhaRec);
      if (comprovante) {
        if (loteCtx) loteCtx.propsNovas['comp_receita_' + id] = comprovante;
        else props.setProperty('comp_receita_' + id, comprovante);
      }
    } else {
      id = loteCtx ? loteCtx.proximoDespesa++ : proximoId_('Despesas', 4);
      var linhaDes = [v.data, v.categoria, v.descricao, v.valor, id, comprovante, sessao.nome, '', chaveHash];
      if (loteCtx) loteCtx.linhasDespesas.push(linhaDes);
      else anexarLinha_(ss.getSheetByName('Despesas'), linhaDes);
      // Vínculo com compromisso fixo/parcelado: sem coluna própria, fica
      // nas Propriedades do Script (como o comprovante de receita).
      if (lan.compromissoId !== undefined && String(lan.compromissoId).trim() !== '') {
        if (loteCtx) loteCtx.propsNovas['compromisso_despesa_' + id] = String(lan.compromissoId).trim();
        else props.setProperty('compromisso_despesa_' + id, String(lan.compromissoId).trim());
      }
    }
    if (loteCtx) loteCtx.chavesNovas[chaveHash] = String(id);
    garantirCabecalhoChave_(ss.getSheetByName(v.tipo === 'receita' ? 'Receitas' : 'Despesas'));
    var delta = { tipo: v.tipo, data: v.data, categoria: v.categoria, descricao: v.descricao, id: id, valorDelta: v.valor, qtdDelta: 1 };
    if (coletorDeltas) coletorDeltas.push(delta); else aplicarDeltasCache_([delta]);
    return { id: id, tipo: v.tipo, categoria: v.categoria, descricao: v.descricao, valor: v.valor };
}
function gravarLinhasEmBloco_(nomeAba, linhas) {
  if (!linhas.length) return;
  var sheet = abaSheet_(nomeAba);
  if (!sheet.getLastRow) { linhas.forEach(function (l) { anexarLinha_(sheet, l); }); return; }
  var inicio = sheet.getLastRow() + 1;
  sheet.getRange(inicio, 1, linhas.length, linhas[0].length).setValues(linhas.map(linhaSeguraPlanilha_));
}
// Lê SOMENTE as propriedades pedidas (antes lia todas: com milhares de
// chaves lanc_/comp_ isso degradava cada gravação/listagem).
function propsSelecionadas_(chaves) {
  var mapa = {};
  try {
    var props = PropertiesService.getScriptProperties();
    (chaves || []).forEach(function (k) {
      var v = props.getProperty(k);
      if (v !== null && v !== undefined && v !== '') mapa[k] = v;
    });
  } catch (e) {}
  return mapa;
}
// Idempotência na própria planilha: coluna I (Chave_Idempotencia) de
// Receitas/Despesas guarda o hash da chave do lançamento. Não cria mais
// uma propriedade lanc_<hash> por lançamento (crescimento sem limite).
// Chaves antigas nas propriedades continuam sendo conferidas na leitura.
var COLUNA_CHAVE_IDEMPOTENCIA = 8; // coluna I (0-based)
var cabecalhoChaveOk_ = {};
function garantirCabecalhoChave_(sheet) {
  var nomeAbaChave = sheet.getName ? sheet.getName() : '';
  if (nomeAbaChave && cabecalhoChaveOk_[nomeAbaChave]) return;
  try {
    if (sheet.getLastRow && sheet.getLastRow() >= 1 &&
        !String(sheet.getRange(1, COLUNA_CHAVE_IDEMPOTENCIA + 1).getValue() || '').trim()) {
      gravarCelula_(sheet, 1, COLUNA_CHAVE_IDEMPOTENCIA, 'Chave_Idempotencia');
    }
    if (nomeAbaChave) cabecalhoChaveOk_[nomeAbaChave] = true;
  } catch (e) {}
}
function chavesGravadasPlanilha_() {
  var conjunto = {};
  ['Receitas', 'Despesas'].forEach(function (nomeAba) {
    var sheet = abaSheet_(nomeAba);
    var ultima = sheet.getLastRow ? sheet.getLastRow() : 0;
    var leuColuna = false;
    if (ultima >= 2 && sheet.getRange) {
      try {
        sheet.getRange(2, COLUNA_CHAVE_IDEMPOTENCIA + 1, ultima - 1, 1).getValues()
          .forEach(function (r) { var v = String(r[0] || '').trim(); if (v) conjunto[v] = true; });
        leuColuna = true;
      } catch (e) {}
    }
    if (!leuColuna) {
      aba_(nomeAba).slice(1).forEach(function (r) {
        var v = String(r[COLUNA_CHAVE_IDEMPOTENCIA] || '').trim(); if (v) conjunto[v] = true;
      });
    }
  });
  return conjunto;
}
function lancar_(sessao, lan) {
  return escrita_(sessao, 'Lançamento ' + (lan.tipo || ''), function () {
    var r = lancarUm_(sessao, lan);
    return { dados: { id: r.id, tipo: r.tipo },
      detalhes: 'ID ' + r.id + ' · ' + r.categoria + ' · ' + r.descricao + ' · R$ ' + r.valor.toFixed(2) };
  });
}
/* Várias linhas numa chamada só (dízimos/ofertas/entradas/saídas).
   Cada linha tem chave própria: reenviar o lote não duplica; linha com
   erro volta no resultado sem derrubar as demais. */
function lancarLote_(sessao, lancamentos) {
  if (!Array.isArray(lancamentos) || !lancamentos.length) throw new Error('Nenhuma linha para lançar.');
  if (lancamentos.length > 200) throw new Error('Muitas linhas de uma vez (máximo 200).');
  return escrita_(sessao, 'Lançamentos em lote', function () {
    var resultados = [], gravados = 0, deltas = [];
    // Em bloco: IDs calculados uma vez, linhas gravadas com um setValues
    // por aba e propriedades de uma vez — lote grande não trava.
    var loteCtx = { proximoReceita: proximoId_('Receitas', 4), proximoDespesa: proximoId_('Despesas', 4),
      linhasReceitas: [], linhasDespesas: [], propsNovas: {}, chavesNovas: {},
      chavesPlanilha: chavesGravadasPlanilha_() };
    lancamentos.forEach(function (lan, i) {
      try {
        var r = lancarUm_(sessao, lan || {}, deltas, loteCtx);
        gravados++;
        resultados.push({ indice: i, ok: true, id: r.id, tipo: r.tipo });
      } catch (e) {
        resultados.push({ indice: i, ok: false, erro: String(e.message || e) });
      }
    });
    gravarLinhasEmBloco_('Receitas', loteCtx.linhasReceitas);
    gravarLinhasEmBloco_('Despesas', loteCtx.linhasDespesas);
    if (Object.keys(loteCtx.propsNovas).length) {
      var propsLote = PropertiesService.getScriptProperties();
      if (propsLote.setProperties) propsLote.setProperties(loteCtx.propsNovas);
      else Object.keys(loteCtx.propsNovas).forEach(function (k) { propsLote.setProperty(k, loteCtx.propsNovas[k]); });
    }
    aplicarDeltasCache_(deltas);
    return { dados: { gravados: gravados, resultados: resultados },
      detalhes: gravados + ' de ' + lancamentos.length + ' linha(s) gravada(s)' };
  });
}

function lancamentoEditar_(sessao, lan) {
  return escrita_(sessao, 'Lançamento editado', function () {
    var v = validarLancamento_(lan);
    var nomeAba = v.tipo === 'receita' ? 'Receitas' : 'Despesas';
    var achado = encontrarLinha_(nomeAba, 4, lan.id, 'lançamento');
    var antigo = { data: achado.valores[0], categoria: String(v.tipo === 'receita' ? achado.valores[2] : achado.valores[1] || ''), valor: num_(achado.valores[3]) };
    var sheet = abaSheet_(nomeAba);
    gravarCelula_(sheet, achado.linha, 0, v.data);
    if (v.tipo === 'receita') {
      gravarCelula_(sheet, achado.linha, 1, v.descricao);
      gravarCelula_(sheet, achado.linha, 2, v.categoria);
    } else {
      gravarCelula_(sheet, achado.linha, 1, v.categoria); // B=categoria
      gravarCelula_(sheet, achado.linha, 2, v.descricao); // C=descrição
      gravarCelula_(sheet, achado.linha, 6, sessao.nome); // usuário = último editor
    }
    gravarCelula_(sheet, achado.linha, 3, v.valor);
    if (lan.comprovante !== undefined) {
      var comprovante = String(lan.comprovante || '').trim();
      if (v.tipo === 'despesa') {
        gravarCelula_(sheet, achado.linha, 5, comprovante);
      } else if (comprovante) {
        PropertiesService.getScriptProperties().setProperty('comp_receita_' + lan.id, comprovante);
      } else {
        PropertiesService.getScriptProperties().deleteProperty('comp_receita_' + lan.id);
      }
    }
    if (v.tipo === 'despesa' && lan.compromissoId !== undefined) {
      if (String(lan.compromissoId).trim() !== '')
        PropertiesService.getScriptProperties().setProperty('compromisso_despesa_' + lan.id, String(lan.compromissoId).trim());
      else PropertiesService.getScriptProperties().deleteProperty('compromisso_despesa_' + lan.id);
    }
    aplicarDeltasCache_([
      { tipo: v.tipo, data: antigo.data, categoria: antigo.categoria, id: lan.id, valorDelta: -antigo.valor, qtdDelta: 0 },
      { tipo: v.tipo, data: v.data, categoria: v.categoria, descricao: v.descricao, id: lan.id, valorDelta: v.valor, qtdDelta: 0,
        novo: { data: v.data, descricao: v.descricao, categoria: v.categoria, valor: v.valor } }
    ]);
    return { dados: { tipo: v.tipo, id: idSaida_(lan.id) },
      detalhes: v.tipo + ' ID ' + lan.id + ' · ' + v.categoria + ' · ' + v.descricao + ' · R$ ' + v.valor.toFixed(2) };
  });
}

function lancamentoExcluir_(sessao, tipo, id) {
  return escrita_(sessao, 'Lançamento excluído', function () {
    if (tipo !== 'receita' && tipo !== 'despesa') throw new Error('Tipo de lançamento inválido.');
    var nomeAba = tipo === 'receita' ? 'Receitas' : 'Despesas';
    var achado = encontrarLinha_(nomeAba, 4, id, 'lançamento');
    var descricao = tipo === 'receita' ? achado.valores[1] : achado.valores[2];
    var antigoEx = { data: achado.valores[0], categoria: String(tipo === 'receita' ? achado.valores[2] : achado.valores[1] || ''), valor: num_(achado.valores[3]) };
    abaSheet_(nomeAba).deleteRow(achado.linha);
    // O comprovante arquivado NÃO é apagado (é prova); só marca o vínculo.
    marcarVinculoDocumentoExcluido_(tipo, String(id));
    aplicarDeltasCache_([{ tipo: tipo, data: antigoEx.data, categoria: antigoEx.categoria, id: id, valorDelta: -antigoEx.valor, qtdDelta: -1 }]);
    if (tipo === 'receita') PropertiesService.getScriptProperties().deleteProperty('comp_receita_' + id);
    if (tipo === 'despesa') PropertiesService.getScriptProperties().deleteProperty('compromisso_despesa_' + id);
    return { dados: { tipo: tipo, id: idSaida_(id), excluido: true },
      detalhes: tipo + ' ID ' + id + ' · ' + String(descricao || '') };
  });
}

// ---------- Comprovantes (Drive) ----------
function comprovanteUpload_(sessao, req) {
  return escrita_(sessao, 'Comprovante enviado', function () {
    var mime = String(req.mime || '').toLowerCase().trim();
    if (COMPROVANTE_MIMES.indexOf(mime) < 0) throw new Error('Tipo de arquivo não permitido. Envie imagem ou PDF.');
    var base64 = String(req.base64 || '').replace(/^data:[^;]+;base64,/, '').replace(/\s/g, '');
    if (!base64 || !/^[A-Za-z0-9+/=]+$/.test(base64)) throw new Error('Arquivo inválido (base64).');
    var bytesAprox = Math.floor(base64.length * 3 / 4);
    if (bytesAprox > COMPROVANTE_MAX_BYTES) throw new Error('Arquivo muito grande (limite de 10 MB).');
    var nome = String(req.nome || 'comprovante').replace(/[\\\/]/g, '-').trim().slice(0, 120) || 'comprovante';

    var tipo = req.tipo ? String(req.tipo) : '';
    var vinculo = null;
    if (tipo) {
      if (tipo !== 'receita' && tipo !== 'despesa') throw new Error('Tipo de lançamento inválido.');
      if (req.id === undefined || req.id === null || String(req.id).trim() === '') {
        throw new Error('Informe o ID do lançamento para vincular o comprovante.');
      }
      // Confirma que o lançamento existe ANTES de criar o arquivo.
      vinculo = encontrarLinha_(tipo === 'receita' ? 'Receitas' : 'Despesas', 4, req.id, 'lançamento');
    }

    var dataRef = req.dataRef ? dataObj_(req.dataRef) : (vinculo ? dataObj_(vinculo.valores[0]) : null);
    var tipoDocumento = TIPOS_DOCUMENTO.indexOf(String(req.tipoDocumento || '')) >= 0
      ? String(req.tipoDocumento) : 'comprovante';
    var documento = arquivarDocumento_(sessao, {
      tipoDocumento: tipoDocumento, nome: nome, mime: mime, base64: base64,
      mesRef: req.mesRef || (dataRef ? mesChave_(dataRef) : ''),
      dataRef: dataRef ? dataISO_(dataRef) : '',
      origem: req.origem || 'comprovante-lancamento',
      vinculoTipo: tipo || '', vinculoId: vinculo ? String(req.id) : '',
      descricao: String(req.descricao || '').trim() ||
        (vinculo ? 'Comprovante de ' + tipo + ' ID ' + req.id : 'Comprovante')
    });
    var url = documento.url;

    if (vinculo && tipo === 'despesa') {
      gravarCelula_(abaSheet_('Despesas'), vinculo.linha, 5, url);
    } else if (vinculo && tipo === 'receita') {
      PropertiesService.getScriptProperties().setProperty('comp_receita_' + req.id, url);
    }
    return { dados: { url: url, arquivoId: documento.driveId, nome: nome, documento: documento },
      detalhes: nome + (vinculo ? ' · vinculado a ' + tipo + ' ID ' + req.id : ' · sem vínculo') +
        ' · arquivado em ' + documento.mesRef };
  });
}


// ---------- Documentos / Anexos (arquivo de provas por mês) ----------
// Extratos importados, recibos criados/importados, notas e comprovantes
// ficam catalogados na aba Documentos e os arquivos no Drive, em pastas
// Ano/Mês/Tipo. Assim nada se perde ao longo do ano e, em Relatórios,
// dá para buscar por mês/tipo e imprimir/exportar um ou todos do mês.
// Conselho não acessa: documento pode conter nome de dizimista.
var NOMES_MESES_DOC = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];
var ROTULOS_DOCUMENTO = { 'extrato': 'Extratos', 'recibo-criado': 'Recibos criados',
  'recibo-importado': 'Recibos importados', 'comprovante': 'Comprovantes', 'nota': 'Notas' };
function categoriaDocumento_(doc) {
  if (CATEGORIAS_DOCUMENTO.indexOf(String((doc && doc.categoria) || '')) >= 0) return String(doc.categoria);
  var tipo = String((doc && doc.tipo) || (doc && doc.tipoDocumento) || '');
  if (tipo === 'extrato') return 'extratos';
  if (tipo.indexOf('recibo') === 0) return 'recibos';
  if (String((doc && doc.vinculoTipo) || '') === 'receita') return 'entradas';
  return 'despesas'; // comprovante/nota de despesa ou envio manual padrão
}
function mesRefValido_(v) {
  var m = String(v || '').match(/^(\d{4})-(\d{2})$/);
  return (m && Number(m[2]) >= 1 && Number(m[2]) <= 12) ? m[1] + '-' + m[2] : '';
}
function abaDocumentos_(criar) {
  var ss = planilha_();
  var aba = ss.getSheetByName(ABA_DOCUMENTOS);
  if (!aba && criar && podeGravarCache_()) {
    aba = ss.insertSheet(ABA_DOCUMENTOS);
    aba.getRange(1, 1, 1, CABECALHO_DOCUMENTOS.length).setValues([linhaSeguraPlanilha_(CABECALHO_DOCUMENTOS)]);
    if (aba.setFrozenRows) aba.setFrozenRows(1);
  }
  return aba;
}
function linhasDocumentos_() {
  var aba = abaDocumentos_(false);
  if (!aba) return [];
  return aba.getDataRange().getValues().slice(1).filter(function (r) { return r[0]; }).map(function (r) {
    return { id: idSaida_(r[0]), tipo: String(r[1] || ''), mesRef: String(r[2] || ''),
      dataRef: dataISO_(r[3]) || String(r[3] || ''), nome: String(r[4] || ''), mime: String(r[5] || ''),
      driveId: String(r[6] || ''), url: String(r[7] || ''), vinculoTipo: String(r[8] || ''),
      vinculoId: String(r[9] || ''), origem: String(r[10] || ''), hash: String(r[11] || ''),
      tamanho: Math.floor(num_(r[12])), criadoEm: dataHora_(r[13]), usuario: String(r[14] || ''),
      status: String(r[15] || 'ativo'), descricao: String(r[16] || ''),
      categoria: categoriaDocumento_({ categoria: r[17], tipo: r[1], vinculoTipo: r[8] }) };
  });
}
function pastaFilha_(pai, nome) {
  var it = pai.getFoldersByName(nome);
  return it.hasNext() ? it.next() : pai.createFolder(nome);
}
function pastaDocumento_(mesRef, tipo) {
  var raizIt = DriveApp.getFoldersByName(PASTA_DOCUMENTOS);
  var raiz = raizIt.hasNext() ? raizIt.next() : DriveApp.createFolder(PASTA_DOCUMENTOS);
  var ano = mesRef.slice(0, 4), mes = Number(mesRef.slice(5, 7));
  var pastaAno = pastaFilha_(raiz, ano);
  var pastaMes = pastaFilha_(pastaAno, dois_(mes) + ' - ' + NOMES_MESES_DOC[mes - 1]);
  return pastaFilha_(pastaMes, ROTULOS_DOCUMENTO[tipo] || 'Documentos');
}
function hashBytes_(bytes) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function nomeArquivoSeguro_(nome, padrao) {
  return String(nome || padrao || 'documento').replace(/[\\\/:*?"<>|]/g, '-').trim().slice(0, 140) || padrao || 'documento';
}
/* Arquiva um arquivo (base64) no Drive + catálogo. Mesmo conteúdo (hash)
   não duplica: devolve o documento já arquivado. Chamado dentro de
   escrita_ (trava de escrita já conferida por quem chama). */
function arquivarDocumento_(sessao, doc) {
  var tipo = TIPOS_DOCUMENTO.indexOf(String(doc.tipoDocumento || '')) >= 0 ? String(doc.tipoDocumento) : 'comprovante';
  var mime = String(doc.mime || '').toLowerCase().trim();
  var mimesOk = COMPROVANTE_MIMES.concat(['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet']);
  if (mimesOk.indexOf(mime) < 0) throw new Error('Tipo de arquivo não permitido. Envie imagem, PDF ou XLSX de extrato.');
  var base64 = String(doc.base64 || '').replace(/^data:[^;]+;base64,/, '').replace(/\s/g, '');
  if (!base64 || !/^[A-Za-z0-9+/=]+$/.test(base64)) throw new Error('Arquivo inválido (base64).');
  if (Math.floor(base64.length * 3 / 4) > DOCUMENTO_MAX_BYTES) throw new Error('Arquivo muito grande (limite de 15 MB).');
  var bytes;
  try { bytes = Utilities.base64Decode(base64); } catch (e) { throw new Error('Arquivo inválido (base64).'); }
  var hash = hashBytes_(bytes);
  var existentes = linhasDocumentos_();
  for (var i = 0; i < existentes.length; i++) {
    if (existentes[i].hash === hash && existentes[i].status !== 'excluido') {
      var ja = existentes[i]; ja.jaArquivado = true; return ja;
    }
  }
  var mesRef = mesRefValido_(doc.mesRef) || mesChave_(doc.dataRef) || mesChave_(new Date());
  var nome = nomeArquivoSeguro_(doc.nome, tipo + '-' + mesRef);
  var arquivo = pastaDocumento_(mesRef, tipo).createFile(Utilities.newBlob(bytes, mime, nome));
  var aba = abaDocumentos_(true);
  var id = proximoId_(ABA_DOCUMENTOS, 0);
  var registro = { id: id, tipo: tipo, mesRef: mesRef, dataRef: doc.dataRef || '',
    nome: nome, mime: mime, driveId: arquivo.getId(), url: arquivo.getUrl(),
    vinculoTipo: String(doc.vinculoTipo || ''), vinculoId: String(doc.vinculoId || ''),
    origem: String(doc.origem || ''), hash: hash, tamanho: bytes.length,
    criadoEm: dataHora_(new Date()), usuario: sessao.nome, status: 'ativo',
    descricao: String(doc.descricao || '').trim(), jaArquivado: false,
    categoria: categoriaDocumento_(doc) };
  anexarLinha_(aba, [id, tipo, mesRef, doc.dataRef ? dataObj_(doc.dataRef) || '' : '', nome, mime,
    registro.driveId, registro.url, registro.vinculoTipo, registro.vinculoId, registro.origem,
    hash, bytes.length, new Date(), sessao.nome, 'ativo', registro.descricao, registro.categoria]);
  return registro;
}
function documentoUpload_(sessao, req) {
  return escrita_(sessao, 'Documento arquivado', function () {
    var tipo = TIPOS_DOCUMENTO.indexOf(String(req.tipoDocumento || '')) >= 0 ? String(req.tipoDocumento) : '';
    if (!tipo || tipo === 'recibo-criado') throw new Error('Escolha o tipo do documento (extrato, recibo importado, nota ou comprovante).');
    var documento = arquivarDocumento_(sessao, {
      tipoDocumento: tipo, nome: req.nome, mime: req.mime, base64: req.base64,
      mesRef: req.mesRef, dataRef: req.dataRef, origem: 'envio-manual',
      categoria: req.categoria,
      descricao: String(req.descricao || '').trim() });
    return { dados: { documento: documento },
      detalhes: documento.tipo + ' · ' + documento.nome + ' · ' + documento.mesRef +
        (documento.jaArquivado ? ' · já estava arquivado' : '') };
  });
}
/* Recibo criado: catálogo sem arquivo (o conteúdo vive na aba Recibos e
   a folha é gerada na hora de imprimir/exportar). Editar atualiza a linha. */
function catalogarReciboCriado_(sessao, reciboId, data, beneficiario, total) {
  try {
    var aba = abaDocumentos_(true); if (!aba) return;
    var mesRef = mesChave_(data) || mesChave_(new Date());
    var nome = 'Recibo nº ' + reciboId + ' — ' + beneficiario;
    var descricao = 'Recibo criado no aplicativo · ' + beneficiario + ' · R$ ' + Number(total).toFixed(2);
    var valores = aba.getDataRange().getValues();
    for (var i = 1; i < valores.length; i++) {
      if (String(valores[i][1]) === 'recibo-criado' && String(valores[i][9]) === String(reciboId)) {
        gravarLinha_(aba, i + 1, [valores[i][0], 'recibo-criado', mesRef, data, nome, '', '', '',
          'recibo', String(reciboId), 'recibo-criado', '', 0, valores[i][13] || new Date(),
          sessao.nome, 'ativo', descricao, 'recibos']);
        return;
      }
    }
    anexarLinha_(aba, [proximoId_(ABA_DOCUMENTOS, 0), 'recibo-criado', mesRef, data, nome, '', '', '',
      'recibo', String(reciboId), 'recibo-criado', '', 0, new Date(), sessao.nome, 'ativo', descricao, 'recibos']);
  } catch (e) { /* catálogo nunca derruba o recibo já gravado */ }
}
function marcarDocumentoExcluido_(tipo, vinculoTipo, vinculoId) {
  try {
    var aba = abaDocumentos_(false); if (!aba) return;
    var valores = aba.getDataRange().getValues();
    for (var i = 1; i < valores.length; i++) {
      if (String(valores[i][1]) === tipo && String(valores[i][8]) === vinculoTipo &&
          String(valores[i][9]) === String(vinculoId)) gravarCelula_(aba, i + 1, 15, 'excluido');
    }
  } catch (e) {}
}
function marcarVinculoDocumentoExcluido_(vinculoTipo, vinculoId) {
  try {
    var aba = abaDocumentos_(false); if (!aba) return;
    var valores = aba.getDataRange().getValues();
    for (var i = 1; i < valores.length; i++) {
      if (String(valores[i][8]) === vinculoTipo && String(valores[i][9]) === String(vinculoId) &&
          String(valores[i][15] || 'ativo') === 'ativo')
        gravarCelula_(aba, i + 1, 16, String(valores[i][16] || '') + ' (lançamento excluído; documento mantido como prova)');
    }
  } catch (e) {}
}
function driveIdDaUrl_(url) {
  var m = String(url || '').match(/\/d\/([A-Za-z0-9_-]{10,})/) || String(url || '').match(/[?&]id=([A-Za-z0-9_-]{10,})/);
  return m ? m[1] : '';
}
/* Documentos antigos (antes do catálogo): comprovantes já vinculados e
   recibos já criados aparecem na busca sem precisar regravar nada. */
function documentosLegados_(catalogados) {
  var vistos = {};
  catalogados.forEach(function (d) {
    if (d.url) vistos['url:' + d.url] = true;
    if (d.driveId) vistos['drive:' + d.driveId] = true;
    vistos[d.tipo + '|' + d.vinculoTipo + '|' + d.vinculoId] = true;
  });
  var legados = [];
  despesas_().forEach(function (x) {
    if (!x.comprovante) return;
    var driveId = driveIdDaUrl_(x.comprovante);
    if (vistos['url:' + x.comprovante] || (driveId && vistos['drive:' + driveId]) ||
        vistos['comprovante|despesa|' + x.id]) return;
    legados.push({ id: 'legado-despesa-' + x.id, tipo: 'comprovante', mesRef: mesChave_(x.data),
      dataRef: dataISO_(x.data), nome: 'Comprovante — ' + x.descricao, mime: '', driveId: driveId,
      url: x.comprovante, vinculoTipo: 'despesa', vinculoId: String(x.id), origem: 'legado',
      hash: '', tamanho: 0, criadoEm: '', usuario: x.usuario || '', status: 'ativo',
      descricao: 'Comprovante de despesa · ' + x.categoria + ' · R$ ' + Number(x.valor).toFixed(2), categoria: 'despesas' });
  });
  var receitasLegado = receitas_();
  var propsMapa = propsSelecionadas_(receitasLegado.map(function (x) { return 'comp_receita_' + x.id; }));
  receitasLegado.forEach(function (x) {
    var url = propsMapa['comp_receita_' + x.id] || '';
    if (!url) return;
    var driveId = driveIdDaUrl_(url);
    if (vistos['url:' + url] || (driveId && vistos['drive:' + driveId]) ||
        vistos['comprovante|receita|' + x.id]) return;
    legados.push({ id: 'legado-receita-' + x.id, tipo: 'comprovante', mesRef: mesChave_(x.data),
      dataRef: dataISO_(x.data), nome: 'Comprovante — ' + x.descricao, mime: '', driveId: driveId,
      url: url, vinculoTipo: 'receita', vinculoId: String(x.id), origem: 'legado',
      hash: '', tamanho: 0, criadoEm: '', usuario: '', status: 'ativo',
      descricao: 'Comprovante de receita · ' + x.categoria + ' · R$ ' + Number(x.valor).toFixed(2), categoria: 'entradas' });
  });
  recibos_().itens.forEach(function (r) {
    if (vistos['recibo-criado|recibo|' + r.id]) return;
    legados.push({ id: 'legado-recibo-' + r.id, tipo: 'recibo-criado',
      mesRef: mesChave_(dataObj_(r.data)) || '', dataRef: dataISO_(dataObj_(r.data)),
      nome: 'Recibo nº ' + r.id + ' — ' + r.beneficiario, mime: '', driveId: '', url: '',
      vinculoTipo: 'recibo', vinculoId: String(r.id), origem: 'legado', hash: '', tamanho: 0,
      criadoEm: '', usuario: r.usuario || '', status: 'ativo',
      descricao: 'Recibo criado no aplicativo · ' + r.beneficiario + ' · R$ ' + Number(r.total).toFixed(2), categoria: 'recibos' });
  });
  return legados;
}
function todosDocumentos_() {
  var catalogados = linhasDocumentos_().filter(function (d) { return d.status !== 'excluido'; });
  return catalogados.concat(documentosLegados_(catalogados));
}
function documentos_(req) {
  var mes = mesRefValido_(req.mes);
  var ano = /^\d{4}$/.test(String(req.ano || '')) ? String(req.ano) : '';
  var mesNumero = /^(0[1-9]|1[0-2])$/.test(String(req.mesNumero || '')) ? String(req.mesNumero) : '';
  var categoria = CATEGORIAS_DOCUMENTO.indexOf(String(req.categoria || '')) >= 0 ? String(req.categoria) : '';
  var tipo = TIPOS_DOCUMENTO.indexOf(String(req.tipo || '')) >= 0 ? String(req.tipo) : '';
  var busca = normalizarTexto_(req.busca || '');
  var limite = Math.max(1, Math.min(500, Math.floor(num_(req.limite)) || 200));
  var deslocamento = Math.max(0, Math.floor(num_(req.deslocamento)) || 0);
  var todos = todosDocumentos_();
  var mesesMapa = {};
  todos.forEach(function (d) { if (d.mesRef) mesesMapa[d.mesRef] = (mesesMapa[d.mesRef] || 0) + 1; });
  var filtrados = todos.filter(function (d) {
    if (mes && d.mesRef !== mes) return false;
    if (ano && String(d.mesRef).slice(0, 4) !== ano) return false;
    if (mesNumero && String(d.mesRef).slice(5, 7) !== mesNumero) return false;
    if (categoria && categoriaDocumento_(d) !== categoria) return false;
    if (tipo && d.tipo !== tipo) return false;
    if (busca) {
      var nomeMes = NOMES_MESES_DOC[Number(String(d.mesRef).slice(5, 7)) - 1] || '';
      var alvo = normalizarTexto_(d.nome + ' ' + d.descricao + ' ' + d.tipo + ' ' +
        nomeMes + ' ' + String(d.mesRef).slice(0, 4) + ' ' + d.mesRef + ' ' +
        String(d.mesRef).slice(5, 7) + '/' + String(d.mesRef).slice(0, 4));
      if (alvo.indexOf(busca) < 0) return false;
    }
    return true;
  }).sort(function (a, b) {
    var dif = String(b.mesRef).localeCompare(String(a.mesRef));
    if (dif) return dif;
    dif = String(b.dataRef).localeCompare(String(a.dataRef));
    return dif || String(b.id).localeCompare(String(a.id));
  });
  return { itens: filtrados.slice(deslocamento, deslocamento + limite),
    total: filtrados.length, deslocamento: deslocamento,
    temMais: deslocamento + limite < filtrados.length,
    meses: Object.keys(mesesMapa).sort().reverse().map(function (m) { return { mes: m, qtd: mesesMapa[m] }; }),
    categorias: CATEGORIAS_DOCUMENTO.map(function (c) {
      return { categoria: c, qtd: todos.filter(function (d) { return categoriaDocumento_(d) === c; }).length };
    }) };
}
function documentoBaixar_(id) {
  var doc = todosDocumentos_().filter(function (d) { return String(d.id) === String(id); })[0];
  if (!doc) throw new Error('Documento não encontrado.');
  if (doc.tipo === 'recibo-criado') {
    var recibo = recibos_().itens.filter(function (r) { return String(r.id) === String(doc.vinculoId); })[0];
    if (!recibo) throw new Error('Recibo deste documento não foi encontrado.');
    return { documento: doc, recibo: recibo };
  }
  var driveId = doc.driveId || driveIdDaUrl_(doc.url);
  if (!driveId) throw new Error('Este documento antigo não tem arquivo no Drive para baixar; abra pelo link.');
  var arquivo = DriveApp.getFileById(driveId);
  var blob = arquivo.getBlob();
  var bytes = blob.getBytes();
  if (bytes.length > DOCUMENTO_MAX_BYTES) throw new Error('Arquivo maior que 15 MB; abra pelo link do Drive.');
  return { documento: doc, nome: arquivo.getName(), mime: blob.getContentType() || doc.mime,
    base64: Utilities.base64Encode(bytes) };
}

// ---------- Recibos ----------
// Mapeia por cabeçalho normalizado, com fallback posicional sensato:
// ID, Data, Beneficiário, Detalhe, Itens (JSON), Desconto, Total, Usuário.
// Nunca cria/apaga colunas: grava só nas colunas mapeadas.
function mapaRecibos_(cabecalho) {
  var sinonimos = {
    id: ['id', 'numero', 'n', 'codigo'],
    data: ['data', 'data emissao', 'emissao'],
    beneficiario: ['beneficiario', 'beneficiado', 'favorecido', 'nome', 'recebedor'],
    detalhe: ['detalhe', 'descricao', 'referente', 'observacao', 'obs', 'motivo'],
    itens: ['itens', 'items', 'itens json', 'detalhes itens'],
    desconto: ['desconto'],
    total: ['total', 'valor total', 'valor'],
    usuario: ['usuario', 'emitido por', 'responsavel', 'emitente'],
    enderecoDocumento: ['endereco / documento', 'endereco documento', 'endereco', 'documento', 'cpf', 'cnpj']
  };
  var posicional = { id: 0, data: 1, beneficiario: 2, detalhe: 3, itens: 4, desconto: 5, total: 6, usuario: 7, enderecoDocumento: 8 };
  var normalizado = (cabecalho || []).map(function (c) { return normalizarTexto_(c); });
  var mapa = {};
  Object.keys(sinonimos).forEach(function (campo) {
    var idx = -1;
    sinonimos[campo].forEach(function (s) { if (idx < 0) idx = normalizado.indexOf(s); });
    mapa[campo] = idx >= 0 ? idx : posicional[campo];
  });
  return mapa;
}
function itensRecibo_(bruto) {
  if (Array.isArray(bruto)) return bruto;
  var s = String(bruto || '').trim();
  if (!s) return [];
  try {
    var parsed = JSON.parse(s);
    if (Array.isArray(parsed)) {
      return parsed.map(function (i) {
        var qtd = i && i.quantidade !== undefined ? num_(i.quantidade) : 1;
        var preco = i && i.precoUnitario !== undefined ? arredondar2_(i.precoUnitario) : arredondar2_(i && i.valor);
        return { descricao: String((i && i.descricao) || ''), quantidade: qtd, precoUnitario: preco,
          valor: arredondar2_(qtd * preco) };
      });
    }
  } catch (e) { /* texto livre antigo: vira um item só */ }
  return [{ descricao: s, valor: 0 }];
}
function recibos_() {
  var valores = aba_('Recibos');
  if (!valores.length) return { itens: [] };
  var mapa = mapaRecibos_(valores[0]);
  var itens = valores.slice(1).filter(function (r) {
    return r[mapa.beneficiario] || r[mapa.id];
  }).map(function (r) {
    return {
      id: idSaida_(r[mapa.id]), data: data_(r[mapa.data]),
      beneficiario: textoLido_(r[mapa.beneficiario]),
      detalhe: textoLido_(r[mapa.detalhe]),
      itens: itensRecibo_(r[mapa.itens]),
      enderecoDocumento: textoLido_(r[mapa.enderecoDocumento]),
      desconto: arredondar2_(r[mapa.desconto]),
      total: arredondar2_(r[mapa.total]),
      usuario: String(r[mapa.usuario] || '')
    };
  });
  itens.sort(function (a, b) { return num_(b.id) - num_(a.id); });
  return { itens: itens };
}
function reciboSalvar_(sessao, recibo) {
  return escrita_(sessao, 'Recibo salvo', function () {
    var beneficiario = String(recibo.beneficiario || '').trim();
    if (!beneficiario) throw new Error('Informe o beneficiário do recibo.');
    var itens = (Array.isArray(recibo.itens) ? recibo.itens : []).map(function (i) {
      var qtd = i && i.quantidade !== undefined ? num_(i.quantidade) : 1;
      var preco = i && i.precoUnitario !== undefined ? arredondar2_(i.precoUnitario) : arredondar2_(i && i.valor);
      return { descricao: String((i && i.descricao) || '').trim(), quantidade: qtd,
        precoUnitario: preco, valor: arredondar2_(qtd * preco) };
    }).filter(function (i) { return i.descricao || i.valor; });
    if (!itens.length) throw new Error('Informe ao menos um item do recibo.');
    itens.forEach(function (i) {
      if (!i.descricao) throw new Error('Item do recibo sem descrição.');
      if (i.quantidade <= 0) throw new Error('Quantidade do item deve ser maior que zero.');
      if (i.precoUnitario <= 0 || i.valor <= 0) throw new Error('Valor do item deve ser maior que zero.');
    });
    var somaItens = arredondar2_(soma_(itens));
    var desconto = arredondar2_(recibo.desconto);
    if (desconto < 0) throw new Error('Desconto não pode ser negativo.');
    if (desconto > somaItens) throw new Error('Desconto maior que a soma dos itens.');
    var total = arredondar2_(somaItens - desconto);
    var data = recibo.data ? dataObj_(recibo.data) : new Date();
    if (!data) throw new Error('Data inválida.');

    var sheet = abaSheet_('Recibos');
    var valores = sheet.getDataRange().getValues();
    var cabecalho = valores.length ? valores[0] : [];
    var mapa = mapaRecibos_(cabecalho);
    var largura = cabecalho.length;
    Object.keys(mapa).forEach(function (c) { largura = Math.max(largura, mapa[c] + 1); });

    var id = recibo.id, linha = null, base = null;
    if (id !== undefined && id !== null && String(id).trim() !== '') {
      var achado = encontrarLinha_('Recibos', mapa.id, id, 'recibo');
      linha = achado.linha;
      base = achado.valores.slice();
    } else {
      id = proximoId_('Recibos', mapa.id);
      base = [];
    }
    while (base.length < largura) base.push('');
    base[mapa.id] = idSaida_(id);
    base[mapa.data] = data;
    base[mapa.beneficiario] = beneficiario;
    base[mapa.detalhe] = String(recibo.detalhe || '').trim();
    base[mapa.itens] = JSON.stringify(itens);
    base[mapa.desconto] = desconto;
    base[mapa.total] = total;
    base[mapa.usuario] = sessao.nome;
    base[mapa.enderecoDocumento] = String(recibo.enderecoDocumento || '').trim();
    // Coluna nova do sistema antigo: rotula o cabeçalho se ainda estiver vazio.
    if (!cabecalho[mapa.enderecoDocumento]) {
      try { gravarCelula_(sheet, 1, mapa.enderecoDocumento, 'Endereço / Documento'); } catch (e) {}
    }
    if (linha) gravarLinha_(sheet, linha, base);
    else anexarLinha_(sheet, base);
    // Recibo criado entra no catálogo de Documentos (mês da emissão),
    // para imprimir/exportar junto com os demais documentos do mês.
    catalogarReciboCriado_(sessao, id, data, beneficiario, total);
    return { dados: { id: idSaida_(id), total: total },
      detalhes: 'Recibo ID ' + id + ' · ' + beneficiario + ' · R$ ' + total.toFixed(2) };
  });
}
function reciboExcluir_(sessao, id) {
  return escrita_(sessao, 'Recibo excluído', function () {
    var valores = aba_('Recibos');
    var mapa = mapaRecibos_(valores.length ? valores[0] : []);
    var achado = encontrarLinha_('Recibos', mapa.id, id, 'recibo');
    var beneficiario = String(achado.valores[mapa.beneficiario] || '');
    abaSheet_('Recibos').deleteRow(achado.linha);
    marcarDocumentoExcluido_('recibo-criado', 'recibo', String(id));
    return { dados: { id: idSaida_(id), excluido: true },
      detalhes: 'Recibo ID ' + id + ' · ' + beneficiario };
  });
}

// ---------- Membros ----------
// Membros: Nome Completo
function membros_() {
  return aba_('Membros').slice(1).map(function (r) { return textoLido_(r[0]).trim(); })
    .filter(function (n) { return n; }).sort();
}
function membroSalvar_(sessao, nomeBruto) {
  return escrita_(sessao, 'Membro salvo', function () {
    var nome = String(nomeBruto || '').replace(/\s+/g, ' ').trim();
    if (!nome) throw new Error('Informe o nome do membro.');
    var existente = null;
    aba_('Membros').slice(1).forEach(function (r) {
      var atual = String(r[0] || '').trim();
      if (atual && normalizarTexto_(atual) === normalizarTexto_(nome)) existente = atual;
    });
    if (existente) {
      return { dados: { nome: existente, criado: false },
        detalhes: 'Membro já existia: ' + existente };
    }
    anexarLinha_(abaSheet_('Membros'), [nome]);
    return { dados: { nome: nome, criado: true }, detalhes: 'Novo membro: ' + nome };
  });
}

// ---------- Compromissos ----------
// Compromissos: ID, Nome/Descrição, Categoria, Tipo, Total Parcelas, Valor Parcela/Base, Ativo, Obs
// Devolve array direto (compatibilidade), agora com itens completos,
// incluindo inativos (para poder editar/reativar).
function ativoBool_(v) {
  if (v === false) return false;
  var s = normalizarTexto_(v);
  return ['nao', 'false', '0', 'inativo'].indexOf(s) < 0;
}
function diaVencimento_(v) {
  var d = Math.floor(num_(v));
  return d >= 1 && d <= 31 ? d : 0;
}
function horaLembrete_(v) {
  var s = String(v == null ? '' : v).trim();
  var m = s.match(/^(\d{1,2})(?::(\d{2}))?$/);
  if (!m) return '08:00';
  var h = Math.min(23, Math.max(0, Number(m[1]))), min = Math.min(59, Math.max(0, Number(m[2] || 0)));
  return dois_(h) + ':' + dois_(min);
}
function emailLembrete_(v) {
  var s = String(v == null ? '' : v).trim().toLowerCase();
  if (!s) return '';
  if (s.length > 160 || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s)) throw new Error('E-mail do lembrete inválido.');
  return s;
}
function compromissos_() {
  return aba_('Compromissos').slice(1).filter(function (r) { return r[1] || r[0]; })
    .map(function (r) {
      return { id: idSaida_(r[0]), nome: textoLido_(r[1]), categoria: textoLido_(r[2]),
        tipo: String(r[3] || ''), parcelas: Math.floor(num_(r[4])), valor: num_(r[5]),
        ativo: ativoBool_(r[6]), obs: textoLido_(r[7]),
        diaVencimento: diaVencimento_(r[8]), lembreteAtivo: ativoBool_(r[9]) && String(r[9] || '').trim() !== '',
        lembreteHora: horaLembrete_(r[10]), lembreteEmail: String(r[11] || '').trim() };
    });
}
function garantirCabecalhoCompromissos_(sheet) {
  var cab = ['Dia_Vencimento', 'Lembrete_1Dia_Antes', 'Hora_Lembrete', 'Email_Lembrete'];
  for (var i = 0; i < cab.length; i++) {
    var celula = sheet.getRange(1, 9 + i);
    if (!String(celula.getValue() || '').trim()) celula.setValue(cab[i]);
  }
}
function compromissoSalvar_(sessao, comp) {
  return escrita_(sessao, 'Compromisso salvo', function () {
    var nome = String(comp.nome || '').trim().slice(0, 180);
    if (!nome) throw new Error('Informe o nome do compromisso.');
    var categoria = String(comp.categoria || '').trim();
    if (!categoria) throw new Error('Informe a categoria do compromisso.');
    var tipo = String(comp.tipo || 'Mensal').trim() || 'Mensal';
    var parcelas = Math.floor(num_(comp.parcelas));
    if (parcelas < 1) throw new Error('Total de parcelas deve ser ao menos 1.');
    var valor = arredondar2_(comp.valor);
    if (valor <= 0) throw new Error('Valor deve ser maior que zero.');
    var ativo = comp.ativo === undefined ? true : ativoBool_(comp.ativo);
    var obs = String(comp.obs || '').trim().slice(0, 400);
    var diaVencimento = diaVencimento_(comp.diaVencimento);
    var lembreteAtivo = comp.lembreteAtivo === true || ativoBool_(comp.lembreteAtivo) && String(comp.lembreteAtivo || '').trim() !== '';
    if (lembreteAtivo && !diaVencimento) throw new Error('Informe o dia do vencimento para ativar o lembrete.');
    var lembreteHora = horaLembrete_(comp.lembreteHora);
    var lembreteEmail = emailLembrete_(comp.lembreteEmail);

    var sheet = abaSheet_('Compromissos');
    garantirCabecalhoCompromissos_(sheet);
    var id = comp.id, linha = null;
    if (id !== undefined && id !== null && String(id).trim() !== '') {
      linha = encontrarLinha_('Compromissos', 0, id, 'compromisso').linha;
    } else {
      id = proximoId_('Compromissos', 0);
    }
    var registro = [idSaida_(id), nome, categoria, tipo, parcelas, valor, ativo ? 'Sim' : 'Não', obs,
      diaVencimento || '', lembreteAtivo ? 'Sim' : 'Não', lembreteHora, lembreteEmail];
    if (linha) gravarLinha_(sheet, linha, registro);
    else anexarLinha_(sheet, registro);
    var gatilho = null;
    if (lembreteAtivo && ativo) {
      try { gatilho = instalarGatilhoLembretes_(); }
      catch (e) { gatilho = { instalado: false, erro: String(e.message || e) }; }
    }
    return { dados: { id: idSaida_(id), diaVencimento: diaVencimento, lembreteAtivo: lembreteAtivo,
        lembreteHora: lembreteHora, gatilhoLembretes: gatilho },
      detalhes: 'Compromisso ID ' + id + ' · ' + nome + ' · R$ ' + valor.toFixed(2) +
        (diaVencimento ? ' · vence dia ' + diaVencimento : '') +
        (lembreteAtivo ? ' · lembrete 1 dia antes às ' + lembreteHora : '') + (ativo ? '' : ' · inativo') };
  });
}

// ---------- Backup diário completo e único (atualizações 35/36) ----------
// Cada lançamento já grava direto na planilha Google (Drive) na hora;
// além disso, às 23h (America/Bahia) é criado um pacote recuperável em
// "Tesouraria IPVP 2.0 — Backups/BKP_AUTO_AAAA-MM-DD", contendo:
// planilha atual (todas as abas), planilha original, Documentos e
// Comprovantes recursivos, arquivos vinculados fora dessas pastas,
// configurações/propriedades necessárias e manifesto com mapa de IDs.
// Fica sempre somente o pacote automático mais recente: o novo é criado
// e conferido primeiro; só então os BKP_AUTO_* anteriores vão à lixeira.
var PASTA_BACKUPS = 'Tesouraria IPVP 2.0 — Backups';
var BACKUP_HANDLER = 'backupDiarioTesouraria';
var BACKUP_HORA = 23;
function gatilhosBackup_() {
  try { return ScriptApp.getProjectTriggers().filter(function (t) {
    return t.getHandlerFunction && t.getHandlerFunction() === BACKUP_HANDLER; }); }
  catch (e) { return []; }
}
function instalarGatilhoBackup_() {
  var existentes = gatilhosBackup_();
  if (existentes.length) return { instalado: true, jaExistia: true, quantidade: existentes.length };
  ScriptApp.newTrigger(BACKUP_HANDLER).timeBased().atHour(BACKUP_HORA)
    .nearMinute(0).everyDays(1).inTimezone('America/Bahia').create();
  return { instalado: true, jaExistia: false, quantidade: 1 };
}
function garantirBackupDiario_() {
  try {
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty('backup_diario_instalado') === 'sim') return;
    instalarGatilhoBackup_();
    props.setProperty('backup_diario_instalado', 'sim');
  } catch (e) { /* sem permissão de gatilho: status mostra e pastor ativa */ }
}
function pastaBackups_() {
  var it = DriveApp.getFoldersByName(PASTA_BACKUPS);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_BACKUPS);
}
function nomeBackup_(data) {
  return 'BKP_AUTO_' + Utilities.formatDate(data || new Date(), 'America/Bahia', 'yyyy-MM-dd');
}
function iteradorParaLista_(it) {
  var lista = [];
  while (it && it.hasNext()) lista.push(it.next());
  return lista;
}
function pastaPorNomeBackup_(nome) {
  var it = DriveApp.getFoldersByName(nome);
  return it.hasNext() ? it.next() : null;
}
function infoArquivoBackup_(arquivo, caminho) {
  return { backupId: arquivo.getId(), url: arquivo.getUrl(), nome: arquivo.getName(),
    caminho: caminho || arquivo.getName(),
    mime: arquivo.getMimeType ? arquivo.getMimeType() : '',
    tamanho: arquivo.getSize ? Number(arquivo.getSize() || 0) : 0 };
}
function copiarPastaBackup_(origem, destino, caminho, estado, visitadas) {
  var resultado = { pastas: 0, arquivos: 0, bytes: 0 };
  if (!origem) return resultado;
  var origemId = origem.getId();
  if (visitadas[origemId]) return resultado;
  visitadas[origemId] = true;
  iteradorParaLista_(origem.getFiles()).forEach(function (arquivo) {
    if (arquivo.isTrashed && arquivo.isTrashed()) return;
    var copia = arquivo.makeCopy(arquivo.getName(), destino);
    var caminhoArquivo = caminho + '/' + arquivo.getName();
    if (!estado.mapa[arquivo.getId()]) estado.mapa[arquivo.getId()] = infoArquivoBackup_(copia, caminhoArquivo);
    resultado.arquivos++;
    resultado.bytes += copia.getSize ? Number(copia.getSize() || 0) : 0;
  });
  iteradorParaLista_(origem.getFolders()).forEach(function (subpasta) {
    if (subpasta.isTrashed && subpasta.isTrashed()) return;
    var destinoSub = destino.createFolder(subpasta.getName());
    var sub = copiarPastaBackup_(subpasta, destinoSub, caminho + '/' + subpasta.getName(), estado, visitadas);
    resultado.pastas += 1 + sub.pastas;
    resultado.arquivos += sub.arquivos;
    resultado.bytes += sub.bytes;
  });
  return resultado;
}
function inventarioPlanilhaBackup_(id) {
  var ss = SpreadsheetApp.openById(id);
  return { origemId: id, nomeOriginal: ss.getName ? ss.getName() : '',
    abas: (ss.getSheets ? ss.getSheets() : []).map(function (aba) {
      return { nome: aba.getName(), linhas: aba.getLastRow ? aba.getLastRow() : 0,
        colunas: aba.getLastColumn ? aba.getLastColumn() : 0 };
    }) };
}
function propriedadesBackup_() {
  var props = PropertiesService.getScriptProperties(), saida = {};
  props.getKeys().sort().forEach(function (chave) {
    // Sessões/acessos salvos e caches derivados não são dados a restaurar.
    if (chave.indexOf('acesso_') === 0 || chave.indexOf('cache_') === 0 || chave === 'backup_ultimo') return;
    saida[chave] = props.getProperty(chave);
  });
  return saida;
}
function idsVinculadosBackup_() {
  var ids = {};
  function adicionar(id) { id = String(id || '').trim(); if (id) ids[id] = true; }
  linhasDocumentos_().forEach(function (d) { adicionar(d.driveId || driveIdDaUrl_(d.url)); });
  despesas_().forEach(function (d) { adicionar(driveIdDaUrl_(d.comprovante)); });
  var props = PropertiesService.getScriptProperties();
  props.getKeys().forEach(function (chave) {
    if (chave.indexOf('comp_receita_') === 0) adicionar(driveIdDaUrl_(props.getProperty(chave)));
  });
  return Object.keys(ids);
}
function textoRestauracaoBackup_() {
  return [
    'TESOURARIA IPVP 2.0 — COMO RESTAURAR ESTE BACKUP',
    '',
    'Este pacote contém a planilha atual com todas as abas, a planilha original,',
    'as pastas Documentos e Comprovantes, arquivos vinculados, configurações e',
    'o manifesto.json com o mapa dos IDs antigos para os IDs das cópias.',
    '',
    '1. Faça uma cópia da planilha restaurada e confira Receitas, Despesas,',
    '   Membros, Compromissos, Recibos, Documentos, Logs e Historico_2026.',
    '2. No backend Apps Script, aponte PLANILHA_ID para a planilha restaurada',
    '   (ou substitua o conteúdo da planilha em uso, com autorização do pastor).',
    '3. Restaure as pastas Documentos/Comprovantes no Drive. Na aba Documentos',
    '   e nos comprovantes de Despesas, troque DriveId/Url antigos pelos valores',
    '   correspondentes em manifesto.json > mapaArquivos.',
    '4. Restaure as chaves de configuracao-propriedades.json nas Propriedades',
    '   do Script. Ele contém usuários e hash/salt das senhas: não compartilhe.',
    '   Sessões e acessos salvos não são restaurados; todos entram de novo.',
    '5. Reimplante o backend na mesma URL /exec, abra o aplicativo como pastor,',
    '   confira saldos/relatórios/documentos e reative backup e lembretes.',
    '',
    'Nunca apague o pacote antes de concluir e testar a restauração.'
  ].join('\n');
}
function executarBackup_(data) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  var pacote = null;
  try {
    var nome = nomeBackup_(data), raiz = pastaBackups_();
    // Coleta pacotes anteriores (arquivo da versão 35 ou pasta completa).
    // Eles só são removidos depois que o novo pacote termina.
    var anteriores = iteradorParaLista_(raiz.getFiles()).concat(iteradorParaLista_(raiz.getFolders()))
      .filter(function (item) {
        return /^BKP_AUTO_\d{4}-\d{2}-\d{2}( \(novo\))?$/.test(item.getName());
      });
    pacote = raiz.createFolder(nome + ' (novo)');
    var estado = { mapa: {} }, contagens = { arquivos: 0, pastas: 0, bytes: 0 };

    var planilhaAtual = inventarioPlanilhaBackup_(PLANILHA_ID);
    var copiaAtual = DriveApp.getFileById(PLANILHA_ID)
      .makeCopy('01-Planilha-Tesouraria-IPVP-2.0', pacote);
    planilhaAtual.backup = infoArquivoBackup_(copiaAtual, copiaAtual.getName());
    contagens.arquivos++; contagens.bytes += planilhaAtual.backup.tamanho;

    var planilhaOriginal = null;
    if (PLANILHA_ORIGINAL_ID && PLANILHA_ORIGINAL_ID !== PLANILHA_ID) {
      planilhaOriginal = inventarioPlanilhaBackup_(PLANILHA_ORIGINAL_ID);
      var copiaOriginal = DriveApp.getFileById(PLANILHA_ORIGINAL_ID)
        .makeCopy('02-Planilha-original-Sistema-Financeiro-IPVP', pacote);
      planilhaOriginal.backup = infoArquivoBackup_(copiaOriginal, copiaOriginal.getName());
      contagens.arquivos++; contagens.bytes += planilhaOriginal.backup.tamanho;
    }

    var pastas = [];
    [PASTA_DOCUMENTOS, PASTA_COMPROVANTES].forEach(function (nomePasta) {
      var origem = pastaPorNomeBackup_(nomePasta);
      var destino = pacote.createFolder(nomePasta);
      var copia = copiarPastaBackup_(origem, destino, nomePasta, estado, {});
      pastas.push({ nome: nomePasta, existia: !!origem, pastas: copia.pastas,
        arquivos: copia.arquivos, bytes: copia.bytes });
      contagens.pastas += 1 + copia.pastas;
      contagens.arquivos += copia.arquivos;
      contagens.bytes += copia.bytes;
    });

    // Arquivos citados no catálogo/vínculos, mesmo fora das pastas acima.
    var vinculados = { copiados: 0, jaNasPastas: 0, falhas: [] };
    var destinoVinculados = null;
    idsVinculadosBackup_().forEach(function (id) {
      if (estado.mapa[id]) { vinculados.jaNasPastas++; return; }
      try {
        if (!destinoVinculados) {
          destinoVinculados = pacote.createFolder('Documentos vinculados');
          contagens.pastas++;
        }
        var arquivo = DriveApp.getFileById(id);
        if (arquivo.isTrashed && arquivo.isTrashed()) throw new Error('arquivo na lixeira');
        var copia = arquivo.makeCopy(arquivo.getName(), destinoVinculados);
        estado.mapa[id] = infoArquivoBackup_(copia, 'Documentos vinculados/' + arquivo.getName());
        vinculados.copiados++;
        contagens.arquivos++;
        contagens.bytes += estado.mapa[id].tamanho;
      } catch (e) {
        vinculados.falhas.push({ driveId: id, erro: String(e.message || e) });
      }
    });

    var propriedades = propriedadesBackup_();
    var config = {
      formato: 'tesouraria-ipvp-2.0-propriedades', versao: 1,
      criadoEm: new Date().toISOString(),
      observacao: 'Contém usuários e hash/salt de senhas. Não compartilhe.',
      propriedades: propriedades
    };
    pacote.createFile(Utilities.newBlob(JSON.stringify(config, null, 2),
      'application/json', 'configuracao-propriedades.json'));
    pacote.createFile(Utilities.newBlob(textoRestauracaoBackup_(),
      'text/plain', 'COMO-RESTAURAR.txt'));
    contagens.arquivos += 2;

    var manifesto = {
      formato: 'tesouraria-ipvp-2.0-backup-completo', versao: 2,
      nome: nome, criadoEm: new Date().toISOString(), unico: true,
      substituicao: 'sempre-somente-o-mais-recente',
      planilhaAtual: planilhaAtual, planilhaOriginal: planilhaOriginal,
      pastas: pastas, arquivosVinculados: vinculados,
      configuracao: { arquivo: 'configuracao-propriedades.json',
        propriedades: Object.keys(propriedades).sort() },
      mapaArquivos: estado.mapa, contagens: contagens,
      restauracao: 'COMO-RESTAURAR.txt'
    };
    pacote.createFile(Utilities.newBlob(JSON.stringify(manifesto, null, 2),
      'application/json', 'manifesto.json'));
    contagens.arquivos++;

    // Pacote novo completo: agora sim substitui todos os anteriores.
    anteriores.forEach(function (anterior) { anterior.setTrashed(true); });
    pacote.setName(nome);
    var resumo = { nome: nome, em: new Date().toISOString(), id: pacote.getId(),
      url: pacote.getUrl(), completo: true, arquivos: contagens.arquivos,
      bytes: contagens.bytes, falhasVinculados: vinculados.falhas.length };
    PropertiesService.getScriptProperties().setProperty('backup_ultimo', JSON.stringify(resumo));
    return { nome: nome, jaExistia: false, substituidos: anteriores.length,
      completo: true, arquivos: contagens.arquivos, bytes: contagens.bytes,
      falhasVinculados: vinculados.falhas,
      id: pacote.getId(), url: pacote.getUrl(), pasta: PASTA_BACKUPS };
  } catch (e) {
    if (pacote) { try { pacote.setTrashed(true); } catch (e2) {} }
    throw e;
  } finally { lock.releaseLock(); }
}
function backupDiarioTesouraria() { return executarBackup_(new Date()); }
function backupStatus_() {
  var ultimo = null;
  try { ultimo = JSON.parse(PropertiesService.getScriptProperties().getProperty('backup_ultimo') || 'null'); } catch (e) {}
  return { gatilhoInstalado: gatilhosBackup_().length > 0, hora: BACKUP_HORA,
    fuso: 'America/Bahia', pasta: PASTA_BACKUPS, unico: true, completo: true,
    conteudo: ['planilha atual', 'planilha original', 'documentos', 'comprovantes',
      'arquivos vinculados', 'configurações', 'manifesto de restauração'],
    substituicao: 'sempre', ultimo: ultimo };
}
function backupInstalar_(sessao) {
  return escrita_(sessao, 'Backup diário ativado', function () {
    var g = instalarGatilhoBackup_();
    PropertiesService.getScriptProperties().setProperty('backup_diario_instalado', 'sim');
    return { dados: backupStatus_(), detalhes: 'Gatilho diário 23h ' + (g.jaExistia ? 'já existia' : 'instalado') };
  });
}
function backupAgora_(sessao) {
  return escrita_(sessao, 'Backup manual', function () {
    var b = executarBackup_(new Date());
    return { dados: { backup: b, status: backupStatus_() },
      detalhes: b.nome + ' completo criado · ' + b.arquivos + ' arquivo(s)' +
        (b.substituidos ? ' · substituiu ' + b.substituidos + ' backup(s) anterior(es)' : '') +
        (b.falhasVinculados.length ? ' · ' + b.falhasVinculados.length + ' vinculado(s) inacessível(is)' : '') };
  });
}

// ---------- Lembretes de pagamentos (1 dia antes) ----------
// Gatilho de hora em hora no Apps Script: na hora programada de cada
// compromisso ativo, envia e-mail (MailApp) avisando que vence AMANHÃ.
// Sem e-mail no cadastro, vai para o dono da conta Google do backend.
// Anti-duplicidade: mapa único nas Propriedades, podado a 90 dias.
var LEMBRETE_HANDLER = 'verificarLembretesPagamentos';
function gatilhosLembretes_() {
  try { return ScriptApp.getProjectTriggers().filter(function (t) {
    return t.getHandlerFunction && t.getHandlerFunction() === LEMBRETE_HANDLER; }); }
  catch (e) { return []; }
}
function instalarGatilhoLembretes_() {
  var existentes = gatilhosLembretes_();
  if (existentes.length) return { instalado: true, jaExistia: true, quantidade: existentes.length };
  ScriptApp.newTrigger(LEMBRETE_HANDLER).timeBased().everyHours(1).create();
  return { instalado: true, jaExistia: false, quantidade: 1 };
}
function emailPadraoLembretes_() {
  try { return String(Session.getEffectiveUser().getEmail() || '').trim(); } catch (e) { return ''; }
}
function lembretesStatus_() {
  var programados = compromissos_().filter(function (c) { return c.ativo && c.lembreteAtivo && c.diaVencimento; });
  return { gatilhoInstalado: gatilhosLembretes_().length > 0, programados: programados.length,
    emailPadrao: emailPadraoLembretes_(), fuso: 'America/Bahia' };
}
function lembretesInstalar_(sessao) {
  return escrita_(sessao, 'Lembretes de pagamentos ativados', function () {
    var g = instalarGatilhoLembretes_();
    return { dados: lembretesStatus_(), detalhes: 'Gatilho horário de lembretes ' + (g.jaExistia ? 'já existia' : 'instalado') };
  });
}
function partesDataFuso_(data, fuso) {
  var s = Utilities.formatDate(data, fuso || 'America/Bahia', 'yyyy-MM-dd-HH');
  var p = s.split('-').map(Number);
  return { ano: p[0], mes: p[1], dia: p[2], hora: p[3] };
}
function vencimentoAmanha_(comp, agora) {
  var hoje = partesDataFuso_(agora || new Date());
  var amanha = new Date(Date.UTC(hoje.ano, hoje.mes - 1, hoje.dia + 1));
  var ano = amanha.getUTCFullYear(), mes = amanha.getUTCMonth() + 1, dia = amanha.getUTCDate();
  var ultimoDia = new Date(Date.UTC(ano, mes, 0)).getUTCDate();
  var diaEfetivo = Math.min(comp.diaVencimento, ultimoDia);
  return dia === diaEfetivo ? { ano: ano, mes: mes, dia: dia,
    iso: ano + '-' + dois_(mes) + '-' + dois_(dia), data: dois_(dia) + '/' + dois_(mes) + '/' + ano } : null;
}
function verificarLembretesPagamentos() {
  var agora = new Date(), partes = partesDataFuso_(agora);
  var props = PropertiesService.getScriptProperties();
  var enviados = {};
  try { enviados = JSON.parse(props.getProperty('lembretes_enviados_json') || '{}'); } catch (e) { enviados = {}; }
  var limite = Date.now() - 90 * 24 * 60 * 60 * 1000;
  Object.keys(enviados).forEach(function (k) { if (Number(enviados[k]) < limite) delete enviados[k]; });
  var enviadosAgora = [];
  compromissos_().forEach(function (comp) {
    if (!comp.ativo || !comp.lembreteAtivo || !comp.diaVencimento) return;
    if (Number(String(comp.lembreteHora).slice(0, 2)) !== partes.hora) return;
    var venc = vencimentoAmanha_(comp, agora);
    if (!venc) return;
    var chave = String(comp.id) + '|' + venc.iso;
    if (enviados[chave]) return;
    var destino = comp.lembreteEmail || emailPadraoLembretes_();
    if (!destino) return;
    var valor = 'R$ ' + comp.valor.toFixed(2).replace('.', ',');
    MailApp.sendEmail({ to: destino,
      subject: 'Tesouraria IPVP: pagamento amanhã — ' + comp.nome,
      body: 'Lembrete da Tesouraria IPVP 2.0\n\n' +
        'Amanhã (' + venc.data + ') vence o pagamento:\n\n' +
        comp.nome + '\nValor: ' + valor + '\nCategoria: ' + comp.categoria +
        (comp.obs ? '\nObservações: ' + comp.obs : '') +
        '\n\nAbra a Tesouraria IPVP 2.0 para conferir e lançar o pagamento.' });
    enviados[chave] = Date.now();
    enviadosAgora.push({ id: comp.id, nome: comp.nome, vencimento: venc.data, destino: destino });
  });
  props.setProperty('lembretes_enviados_json', JSON.stringify(enviados));
  return enviadosAgora;
}
function compromissoExcluir_(sessao, id) {
  return escrita_(sessao, 'Compromisso excluído', function () {
    var achado = encontrarLinha_('Compromissos', 0, id, 'compromisso');
    var nome = String(achado.valores[1] || '');
    abaSheet_('Compromissos').deleteRow(achado.linha);
    return { dados: { id: idSaida_(id), excluido: true },
      detalhes: 'Compromisso ID ' + id + ' · ' + nome };
  });
}

// ---------- Logs ----------
// Logs: Data/Hora, Usuário, Ação, Detalhes — últimos 100, mais recentes primeiro.
function logs_() {
  var itens = aba_('Logs').slice(1).filter(function (r) { return r[0] || r[2]; })
    .map(function (r) {
      return { data: dataHora_(r[0]), usuario: String(r[1] || ''),
        acao: String(r[2] || ''), detalhes: String(r[3] || '') };
    });
  return { itens: itens.slice(-100).reverse() };
}

// ---------- Importação de extrato ----------
// Hash SHA-256 de tipo|dataISO|descrição normalizada|valor(2 casas) quando
// ausente. Anti-duplicidade contra Hash_Extrato existente (Receitas e
// Despesas) e dentro do próprio lote. Receitas recebem Status_Lote=
// 'Importado' e ID_Lote; Despesas não têm essas colunas (só Hash_Extrato).
function hashExtrato_(tipo, dataISO, descricao, valor) {
  return hash_(tipo + '|' + dataISO + '|' + normalizarTexto_(descricao) + '|' + arredondar2_(valor).toFixed(2));
}
function extratoImportar_(sessao, lote) {
  return escrita_(sessao, 'Importação de extrato', function () {
    var itens = Array.isArray(lote.itens) ? lote.itens : null;
    if (!itens || !itens.length) throw new Error('Lote de extrato sem itens.');
    if (itens.length > 500) throw new Error('Lote muito grande (máximo de 500 itens).');
    var idLote = String(lote.idLote || '').trim() ||
      'LOTE-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') +
      '-' + Utilities.getUuid().slice(0, 8);

    var hashes = {};
    aba_('Receitas').slice(1).forEach(function (r) { if (r[5]) hashes[String(r[5]).trim()] = true; });
    aba_('Despesas').slice(1).forEach(function (r) { if (r[7]) hashes[String(r[7]).trim()] = true; });
    var proximoReceita = proximoId_('Receitas', 4);
    var proximoDespesa = proximoId_('Despesas', 4);
    var sheetReceitas = abaSheet_('Receitas');
    var sheetDespesas = abaSheet_('Despesas');

    var inseridos = 0, ignorados = 0, detalhes = [], deltasExtrato = [];
    var linhasRecImp = [], linhasDesImp = [];
    itens.forEach(function (item) {
      var descricao = String((item && item.descricao) || '').trim();
      function ignorar(motivo) {
        ignorados++;
        detalhes.push({ descricao: descricao, status: 'ignorado: ' + motivo });
      }
      var tipo = item && item.tipo;
      if (tipo !== 'receita' && tipo !== 'despesa') return ignorar('tipo inválido');
      var data = dataObj_(item.data);
      if (!data) return ignorar('data inválida');
      if (!descricao) return ignorar('sem descrição');
      var valor = arredondar2_(item.valor);
      if (valor <= 0) return ignorar('valor inválido');
      var categoria = String(item.categoria || '').trim();
      if (!categoria) categoria = tipo === 'receita' ? 'Outras Receitas' : 'Outras Despesas';
      var membro = String(item.membro || '').trim();
      if ((categoria === 'Dízimo' || categoria === 'Oferta') && membro && descricao.toLowerCase().indexOf(membro.toLowerCase()) < 0) {
        descricao = membro + ' — ' + descricao;
      }
      if (CATEGORIAS[tipo].indexOf(categoria) < 0) return ignorar('categoria inválida');
      var hashItem = String(item.hash || '').trim() ||
        hashExtrato_(tipo, dataISO_(data), descricao, valor);
      if (hashes[hashItem]) return ignorar('duplicado');
      hashes[hashItem] = true;
      if (tipo === 'receita') {
        linhasRecImp.push([data, descricao, categoria, valor, proximoReceita++, hashItem, 'Importado', idLote]);
      } else {
        linhasDesImp.push([data, categoria, descricao, valor, proximoDespesa++, '', sessao.nome, hashItem]);
      }
      inseridos++;
      deltasExtrato.push({ tipo: tipo, data: data, categoria: categoria, descricao: descricao,
        id: tipo === 'receita' ? proximoReceita - 1 : proximoDespesa - 1, valorDelta: valor, qtdDelta: 1 });
      detalhes.push({ descricao: descricao, status: 'inserido' });
    });
    gravarLinhasEmBloco_('Receitas', linhasRecImp);
    gravarLinhasEmBloco_('Despesas', linhasDesImp);
    aplicarDeltasCache_(deltasExtrato);
    // Arquiva o arquivo do extrato como prova, catalogado pelo mês dos
    // lançamentos (ou mês informado). Mesmo arquivo de novo não duplica.
    var documento = null;
    if (lote.arquivo && lote.arquivo.base64) {
      var mesesItens = itens.map(function (x) { return mesChave_(x.data); }).filter(Boolean).sort();
      documento = arquivarDocumento_(sessao, {
        tipoDocumento: 'extrato', nome: lote.arquivo.nome, mime: lote.arquivo.mime,
        base64: lote.arquivo.base64, mesRef: lote.mesRef || mesesItens[0] || '',
        dataRef: lote.dataRef || '', origem: 'importacao-extrato',
        vinculoTipo: 'lote', vinculoId: idLote,
        descricao: 'Extrato importado · lote ' + idLote + ' · ' + inseridos + ' inserido(s), ' + ignorados + ' ignorado(s)'
      });
    }
    return { dados: { idLote: idLote, inseridos: inseridos, ignorados: ignorados, detalhes: detalhes,
        documento: documento },
      detalhes: 'Lote ' + idLote + ' · inseridos ' + inseridos + ' · ignorados ' + ignorados +
        (documento ? ' · extrato arquivado (' + documento.mesRef + ')' : '') };
  });
}


// ---------- Enviar relatório por e-mail (anexo PDF/XLSX) ----------
// O aplicativo manda a mesma folha HTML da impressão (PDF gerado aqui) ou
// o XLSX PNOB em base64. Conselho só envia relatórios agregados
// (relatório/conselho/PNOB), nunca extratos com lançamentos individuais.
// AUTORIZAÇÃO: na primeira reimplantação com este código, o Google pede
// autorização de envio de e-mail (MailApp) — rode autorizarEnvioEmail()
// uma vez no editor e aceite. Depois disso o envio é automático.
var EMAIL_PASTOR = 'fredsonfagundesmairi@gmail.com';
var RELATORIO_EMAIL_TIPOS_CONSELHO = ['relatorio', 'conselho', 'pnob-pdf', 'pnob-balanco', 'pnob-xlsx'];
var RELATORIO_EMAIL_MAX_HTML = 2 * 1024 * 1024;
var RELATORIO_EMAIL_MAX_ANEXO = 10 * 1024 * 1024;
function autorizarEnvioEmail() {
  var restante = MailApp.getRemainingDailyQuota();
  Logger.log('Envio de e-mail autorizado. Cota restante hoje: ' + restante);
  return restante;
}
function limparHtmlRelatorio_(html) {
  return String(html || '')
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<iframe[\s\S]*?<\/iframe>/gi, '')
    .replace(/<link[^>]*>/gi, '')
    .replace(/\son\w+\s*=\s*"[^"]*"/gi, '')
    .replace(/\son\w+\s*=\s*'[^']*'/gi, '')
    .replace(/javascript:/gi, '');
}
function htmlDocumentoRelatorio_(titulo, folhaHtml) {
  var css = 'body{font-family:Arial,Helvetica,sans-serif;color:#16232e;margin:28px}' +
    'h2{color:#123a5c}h3{color:#123a5c;margin:18px 0 6px}' +
    'table{border-collapse:collapse;width:100%;margin:6px 0 14px}' +
    'th,td{border:1px solid #c9d6e2;padding:6px 8px;text-align:left;font-size:12px}' +
    'th{background:#123a5c;color:#fff}.folha-total td{font-weight:bold;background:#e8f0f7}' +
    '.folha-cabecalho{background:#123a5c;color:#fff;border-radius:10px;padding:14px 16px}' +
    '.folha-cabecalho small{display:block;opacity:.85}' +
    '.folha-assinatura{margin-top:44px}.folha-assinatura span{display:block;border-top:1px solid #16232e;width:280px;margin-bottom:6px}' +
    '.pdf-barra{margin:4px 0;font-size:12px}.pdf-barra span{display:inline-block;width:170px}' +
    '.pnob-grade{width:100%}.pnob-bloco{margin-bottom:18px}.pnob-secao td{background:#dbe5f1;font-weight:bold}' +
    '.pnob-nota{font-size:11px;color:#445}';
  return '<!DOCTYPE html><html><head><meta charset="utf-8"><title>' +
    String(titulo || 'Relatório').replace(/</g, '') + '</title><style>' + css +
    '</style></head><body>' + limparHtmlRelatorio_(folhaHtml) + '</body></html>';
}
function relatorioEmail_(sessao, req) {
  var destino = String(req.destino || EMAIL_PASTOR).trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(destino)) throw new Error('Confira o e-mail de destino: parece incompleto.');
  var titulo = String(req.titulo || 'Relatório da Tesouraria').slice(0, 160);
  var tipo = String(req.tipoRelatorio || 'relatorio');
  if (sessao.papel === 'conselho' && RELATORIO_EMAIL_TIPOS_CONSELHO.indexOf(tipo) < 0) {
    throw new Error('Este acesso é somente para relatórios agregados; extrato com lançamentos individuais não pode ser enviado pelo Conselho.');
  }
  var nomeArquivo = String(req.nomeArquivo || 'relatorio.pdf').replace(/[\\/:*?"<>|]/g, '-').slice(0, 120);
  var anexo;
  if (req.anexoBase64) {
    var bytes;
    try { bytes = Utilities.base64Decode(String(req.anexoBase64)); }
    catch (e) { throw new Error('Anexo inválido. Gere o relatório de novo e tente outra vez.'); }
    if (!bytes.length || bytes.length > RELATORIO_EMAIL_MAX_ANEXO) throw new Error('Anexo vazio ou maior que 10 MB.');
    var mime = String(req.mime || 'application/octet-stream');
    if (mime !== 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' && mime !== 'application/pdf') {
      throw new Error('Tipo de anexo não permitido.');
    }
    anexo = Utilities.newBlob(bytes, mime, nomeArquivo);
  } else {
    var html = String(req.html || '');
    if (!html || html.length > RELATORIO_EMAIL_MAX_HTML) throw new Error('Relatório vazio ou grande demais para enviar.');
    if (!/\.pdf$/i.test(nomeArquivo)) nomeArquivo += '.pdf';
    anexo = Utilities.newBlob(htmlDocumentoRelatorio_(titulo, html), 'text/html', nomeArquivo)
      .getAs('application/pdf').setName(nomeArquivo);
  }
  return escrita_(sessao, 'Relatório enviado por e-mail', function () {
    MailApp.sendEmail({
      to: destino,
      subject: '[Tesouraria IPVP 2.0] ' + titulo,
      body: 'Segue em anexo: ' + titulo + '\n\nEnviado por ' + sessao.nome +
        ' pela Tesouraria IPVP 2.0 (Igreja Presbiteriana em Várzea do Poço) em ' +
        Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') + '.',
      name: 'Tesouraria IPVP 2.0',
      replyTo: EMAIL_PASTOR,
      attachments: [anexo]
    });
    return { dados: { enviado: true, destino: destino, nomeArquivo: nomeArquivo },
      detalhes: titulo + ' → ' + destino + ' (' + nomeArquivo + ')' };
  });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
