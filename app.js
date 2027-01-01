'use strict';
/* Tesouraria IPVP 2.0 — frontend.
   Parte 1: funções puras (sem DOM), testáveis em Node
   (testes/teste-paridade-frontend.js). Parte 2: interface. */
const Puro = (() => {
  const CATEGORIAS = {
    receita: ['Dízimo', 'Oferta', 'Ofertas Específicas', 'Parcerias', 'Outras Receitas'],
    despesa: ['Causas Locais', 'Patrimônio', 'Sustento Pastoral', 'Verba Presbiterial', 'Outras Despesas', 'Ação Social', 'Evangelismo Local']
  };
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const moedaReal = v => 'R$ ' + Number(v || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const semAcento = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();

  /* "1.234,56" | "-R$ 1.234,56" | "(1.234,56)" | "1234.56" | 1234.56 -> número */
  function parseValorBR(v) {
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    let s = String(v ?? '').trim().replace(/R\$\s*/gi, '').replace(/\s/g, '');
    if (!s) return 0;
    let negativo = false;
    if (/^\(.*\)$/.test(s)) { negativo = true; s = s.slice(1, -1); }
    if (/^-/.test(s)) { negativo = true; s = s.slice(1); }
    if (/\+$/.test(s)) s = s.slice(0, -1);
    if (/[dc]$/i.test(s)) { if (/d$/i.test(s)) negativo = true; s = s.slice(0, -1); }
    if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
    const n = parseFloat(s);
    if (!isFinite(n)) return 0;
    return negativo ? -Math.abs(n) : n;
  }

  /* Datas: aceita ISO, dd/mm/aaaa, dd/mm (anoAtual) e serial do Excel. */
  function dataParaISO(v, anoAtual) {
    if (v == null || v === '') return '';
    if (typeof v === 'number' && v > 20000 && v < 80000) { // serial Excel (base 1899-12-30)
      const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
      return d.toISOString().slice(0, 10);
    }
    const s = String(v).trim();
    let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return m[1] + '-' + m[2] + '-' + m[3];
    m = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})/);
    if (m) {
      let ano = Number(m[3]); if (ano < 100) ano += 2000;
      return ano + '-' + String(m[2]).padStart(2, '0') + '-' + String(m[1]).padStart(2, '0');
    }
    m = s.match(/^(\d{1,2})[/-](\d{1,2})$/);
    if (m) return (anoAtual || new Date().getFullYear()) + '-' + String(m[2]).padStart(2, '0') + '-' + String(m[1]).padStart(2, '0');
    return '';
  }
  function isoParaBR(iso) {
    const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? m[3] + '/' + m[2] + '/' + m[1] : String(iso || '');
  }

  /* Valor por extenso simples (reais e centavos), até milhões. */
  function valorPorExtenso(valor) {
    const unidades = ['', 'um', 'dois', 'três', 'quatro', 'cinco', 'seis', 'sete', 'oito', 'nove', 'dez', 'onze', 'doze', 'treze', 'quatorze', 'quinze', 'dezesseis', 'dezessete', 'dezoito', 'dezenove'];
    const dezenas = ['', '', 'vinte', 'trinta', 'quarenta', 'cinquenta', 'sessenta', 'setenta', 'oitenta', 'noventa'];
    const centenas = ['', 'cento', 'duzentos', 'trezentos', 'quatrocentos', 'quinhentos', 'seiscentos', 'setecentos', 'oitocentos', 'novecentos'];
    function ate999(n) {
      if (n === 0) return '';
      if (n === 100) return 'cem';
      const c = Math.floor(n / 100), r = n % 100;
      let s = centenas[c];
      if (r) {
        const d = r < 20 ? unidades[r] : dezenas[Math.floor(r / 10)] + (r % 10 ? ' e ' + unidades[r % 10] : '');
        s = s ? s + ' e ' + d : d;
      }
      return s;
    }
    function inteiro(n) {
      if (n === 0) return 'zero';
      const milhoes = Math.floor(n / 1000000), mil = Math.floor((n % 1000000) / 1000), resto = n % 1000;
      const partes = [];
      if (milhoes) partes.push(milhoes === 1 ? 'um milhão' : ate999(milhoes) + ' milhões');
      if (mil) partes.push(mil === 1 ? 'mil' : ate999(mil) + ' mil');
      if (resto) partes.push(ate999(resto));
      if (!milhoes && mil && resto) return partes[0] + (resto < 100 ? ' e ' : ' ') + partes[1];
      if (partes.length > 1) {
        const ultimo = partes.pop();
        return partes.join(', ') + (resto && resto < 100 ? ' e ' : ', ') + ultimo;
      }
      return partes[0];
    }
    const total = Math.round(Math.abs(Number(valor) || 0) * 100);
    const reais = Math.floor(total / 100), centavos = total % 100;
    let s = inteiro(reais) + (reais >= 1000000 && reais % 1000000 === 0 ? ' de reais' : reais === 1 ? ' real' : ' reais');
    if (centavos) s += ' e ' + inteiro(centavos) + (centavos === 1 ? ' centavo' : ' centavos');
    return s;
  }

  /* Sugestão de categoria a partir da descrição do extrato. */
  function sugerirCategoria(descricao, tipo) {
    const d = semAcento(descricao);
    const regras = tipo === 'receita' ? [
      [/dizimo|\bdiz\b/, 'Dízimo'],
      [/oferta especifica|oferta mission|oferta de missoes/, 'Ofertas Específicas'],
      [/oferta|coleta|culto/, 'Oferta'],
      [/presbiterio|sinodo|parceria|repasse|convenio/, 'Parcerias'],
      [/pix recebido|transferencia recebida|ted recebida|credito/, 'Oferta']
    ] : [
      [/sustento|pastor|prebenda|inss|salario|congrua|auxilio/, 'Sustento Pastoral'],
      [/verba presbiterial|presbiterio|sinodo/, 'Verba Presbiterial'],
      [/acao social|cesta|assistencia|doacao|ajuda/, 'Ação Social'],
      [/evangelismo|missao|missionari|literatura|folheto/, 'Evangelismo Local'],
      [/energia|eletric|agua|esgoto|saneamento|embasa|internet|telefone|aluguel|reforma|material|construcao|manutencao|equipamento|condicionado|som|patrimonio|limpeza|gas\b/, 'Patrimônio'],
      [/causa local|departamento|zeladoria|contabilidade|saf\b|uph\b|ump\b|upa\b|ucp\b|escola biblica|ebd\b/, 'Causas Locais'],
      [/tarifa|taxa bancaria|pacote servicos|juros|iof|pix enviado|pagamento|pagto|boleto/, 'Outras Despesas']
    ];
    for (const [re, cat] of regras) if (re.test(d)) return cat;
    return tipo === 'receita' ? 'Outras Receitas' : 'Outras Despesas';
  }

  /* Busca por digitação (atualização 42): filtra opções por todos os
     termos digitados, sem acento/caixa. Ex.: "ant" acha "Antônio...";
     "ant sil" exige os dois trechos. Opção: {valor, texto}. */
  function filtrarOpcoesBusca(opcoes, termo) {
    const termos = semAcento(termo || '').trim().split(/\s+/).filter(Boolean);
    const lista = (opcoes || []).filter(o => o && !o.disabled);
    if (!termos.length) return lista.slice();
    return lista.filter(o => {
      const alvo = semAcento((o.texto || '') + ' ' + (o.valor || ''));
      return termos.every(t => alvo.includes(t));
    });
  }
  /* Hash estável (FNV-1a) p/ deduplicação do extrato no servidor. */
  function hashExtrato(item) {
    const base = [item.tipo, item.data, semAcento(item.descricao).replace(/\s+/g, ' ').trim(),
      Math.abs(Number(item.valor) || 0).toFixed(2)].join('|');
    let h = 0x811c9dc5;
    for (let i = 0; i < base.length; i++) { h ^= base.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; }
    return 'h' + h.toString(16).padStart(8, '0');
  }

  /* Linhas tabulares (XLSX) -> itens de extrato.
     Detecta cabeçalho (data/descrição/valor/crédito/débito); sem cabeçalho,
     usa heurística por linha. Devolve [{tipo,data,descricao,categoria,valor,hash}]. */
  function linhasParaItensExtrato(linhas, anoAtual) {
    const itens = [];
    if (!Array.isArray(linhas)) return itens;
    let col = null;
    const ehCabecalho = linha => {
      const t = linha.map(c => semAcento(c));
      const acha = res => t.findIndex(c => res.some(re => re.test(c)));
      const c = {
        data: acha([/^data/, /data/]),
        descricao: acha([/descricao|historico|detalhe|memo|favorecido|remetente|lancamento/]),
        valor: acha([/^valor/, /valor/]),
        credito: acha([/credito|entrada/]),
        debito: acha([/debito|saida/]),
        tipo: acha([/^tipo/, /natureza/]),
        categoria: acha([/categoria/])
      };
      return (c.data >= 0 && (c.valor >= 0 || c.credito >= 0 || c.debito >= 0)) ? c : null;
    };
    for (const linhaBruta of linhas) {
      const linha = (linhaBruta || []).map(c => (c == null ? '' : c));
      if (!linha.some(c => String(c).trim() !== '')) continue;
      if (!col) { const c = ehCabecalho(linha); if (c) { col = c; continue; } }
      let data = '', descricao = '', valor = 0, tipo = '', categoria = '';
      if (col) {
        data = dataParaISO(linha[col.data], anoAtual);
        descricao = col.descricao >= 0 ? String(linha[col.descricao] ?? '').trim() : '';
        if (col.credito >= 0 || col.debito >= 0) {
          const cr = col.credito >= 0 ? parseValorBR(linha[col.credito]) : 0;
          const db = col.debito >= 0 ? parseValorBR(linha[col.debito]) : 0;
          if (cr) { valor = Math.abs(cr); tipo = 'receita'; }
          else if (db) { valor = Math.abs(db); tipo = 'despesa'; }
        }
        if (!valor && col.valor >= 0) {
          const v = parseValorBR(linha[col.valor]);
          valor = Math.abs(v); tipo = v < 0 ? 'despesa' : 'receita';
        }
        if (col.tipo >= 0) {
          const t = semAcento(linha[col.tipo]);
          if (/^d|debito|despesa|saida/.test(t)) tipo = 'despesa';
          else if (/^c|credito|receita|entrada/.test(t)) tipo = 'receita';
        }
        if (col.categoria >= 0) categoria = String(linha[col.categoria] ?? '').trim();
      } else {
        // Sem cabeçalho: 1ª data, maior texto = descrição, último valor monetário.
        let melhorTexto = '';
        for (const celula of linha) {
          if (!data) { const iso = dataParaISO(celula, anoAtual); if (iso && /[/-]/.test(String(celula)) || typeof celula === 'number' && Number.isInteger(celula) && iso) { data = iso; continue; } }
          const s = String(celula).trim();
          const v = parseValorBR(s);
          if (/^-?\(?R?\$?\s*\d{1,3}(\.\d{3})*,\d{2}\)?[dc]?$/i.test(s) || (typeof celula === 'number' && celula !== Math.floor(celula))) {
            valor = Math.abs(v); tipo = v < 0 ? 'despesa' : 'receita'; continue;
          }
          if (s.length > melhorTexto.length && /[a-zA-ZÀ-ÿ]/.test(s)) melhorTexto = s;
        }
        descricao = melhorTexto;
      }
      if (!data || !valor) continue;
      if (/saldo( anterior| do dia| final)?$/i.test(semAcento(descricao).trim())) continue;
      tipo = tipo || 'despesa';
      if (!CATEGORIAS[tipo].includes(categoria)) categoria = sugerirCategoria(descricao, tipo);
      const item = { tipo, data, descricao: descricao || (tipo === 'receita' ? 'Receita importada' : 'Despesa importada'), categoria, valor: Math.round(valor * 100) / 100 };
      item.hash = hashExtrato(item);
      itens.push(item);
    }
    return itens;
  }

  /* Texto de PDF -> itens. Formato Sicoob: data, histórico, documento,
     valor com C/D e saldo; descrição pode continuar na linha seguinte
     (remetente/favorecido). Saldos/cabeçalhos/totais são ignorados e o
     saldo (2º valor) nunca vira lançamento. */
  function textoPdfParaItens(texto, anoAtual) {
    const itens = [];
    const bruto = String(texto || '');
    // Ano das datas dd/mm: vem do PERÍODO do extrato (ex.: 01/11/2026 -
    // 30/11/2026), não do ano em que o arquivo é importado.
    const periodo = bruto.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})\s*-\s*(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    const dataDoExtrato = (dia, mes) => {
      if (!periodo) return dataParaISO(dia + '/' + mes, anoAtual);
      const ini = Date.UTC(+periodo[3], +periodo[2] - 1, +periodo[1]);
      const fim = Date.UTC(+periodo[6], +periodo[5] - 1, +periodo[4]);
      let melhor = '', dist = Infinity;
      for (const ano of new Set([+periodo[3], +periodo[6]])) {
        const t = Date.UTC(ano, mes - 1, dia);
        const d = t < ini ? ini - t : t > fim ? t - fim : 0;
        if (d < dist) { dist = d; melhor = ano + '-' + String(mes).padStart(2, '0') + '-' + String(dia).padStart(2, '0'); }
      }
      return melhor;
    };
    const reData = /(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2,4}))?|(\d{4})-(\d{2})-(\d{2})/;
    const reValor = /-?\(?\d{1,3}(?:\.\d{3})*,\d{2}\)?[ ]?[DCdc]?\b|-?\d+,\d{2}[ ]?[DCdc]?\b/g;
    const reValorSozinho = /^-?\(?\d{1,3}(?:\.\d{3})*,\d{2}\)?[ ]?[DCdc]$|^-?\d+,\d{2}[ ]?[DCdc]$/;
    const ignorar = d => /^(saldo|total|extrato|data\b|historico|documento|valor\b|agencia|conta\b|periodo|cooperativa|sicoob|pagina|resumo|encargos|sac:|ouvidoria)/.test(semAcento(d).trim());
    // Linha de continuação que não ajuda: documento, correspondente,
    // CPF/CNPJ mascarado e rótulos genéricos do Pix.
    const ruido = d => /^(doc\.:|corresp\.:|canal digital$|envio$|pix (recebido|enviado)$|(transferencia|pagamento|recebimento) pix$|\*\*\*\.|\d{2}\.\d{3}\.\d{3}\b)/.test(semAcento(d).trim());
    const limparCont = d => d.replace(/^(remetente|favorecido|nome|detalhe|rem\.)\s*:\s*/i, '').trim();
    const acrescentar = (item, contBruta) => {
      const cont = limparCont(contBruta);
      if (!cont || ruido(cont) || ignorar(cont) || !/[A-Za-zÀ-ÿ]{3,}/.test(cont)) return;
      if (semAcento(item.descricao).includes(semAcento(cont))) return;
      item.descricao = (item.descricao + ' — ' + cont).slice(0, 200);
      item.categoria = sugerirCategoria(item.descricao, item.tipo);
      item.hash = hashExtrato(item);
    };
    const novoItem = (dataISO, descricao, brutoValor) => {
      const v = parseValorBR(brutoValor);
      const sufixo = brutoValor.trim().slice(-1).toUpperCase();
      const tipo = sufixo === 'D' ? 'despesa' : sufixo === 'C' ? 'receita' : (v < 0 ? 'despesa' : 'receita');
      const valor = Math.abs(v);
      if (!dataISO || !valor || ignorar(descricao)) return null;
      const item = { tipo, data: dataISO, descricao: descricao || (tipo === 'receita' ? 'Receita importada' : 'Despesa importada'), categoria: '', valor: Math.round(valor * 100) / 100 };
      item.categoria = sugerirCategoria(item.descricao, tipo);
      item.hash = hashExtrato(item);
      itens.push(item);
      return item;
    };
    let pendente = null; // {dataISO, partes[]} — PDF célula a célula (Sicoob/iPhone)
    let ultimo = null;
    for (const linhaBruta of bruto.split(/\r?\n/)) {
      const linha = linhaBruta.replace(/\f/g, ' ').replace(/\s+/g, ' ').trim();
      if (!linha) continue;
      if (/^resumo$/i.test(linha)) break; // daqui em diante é resumo, não lançamento
      const mdSozinha = linha.match(/^(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2,4}))?$/);
      if (mdSozinha) {
        pendente = { dataISO: mdSozinha[3] ? dataParaISO(linha, anoAtual) : dataDoExtrato(+mdSozinha[1], +mdSozinha[2]), partes: [] };
        ultimo = null;
        continue;
      }
      if (pendente) {
        if (reValorSozinho.test(linha)) {
          ultimo = novoItem(pendente.dataISO, pendente.partes.join(' ').trim(), linha);
          pendente = null;
        } else if (!ignorar(linha) || /^saldo/i.test(linha)) {
          pendente.partes.push(linha);
        }
        continue;
      }
      const md = linha.match(reData);
      if (!md || md.index > 2) { // continuação da descrição
        if (ultimo) acrescentar(ultimo, linha);
        continue;
      }
      const resto = linha.slice(md.index + md[0].length);
      const valores = [...resto.matchAll(reValor)];
      if (!valores.length) { if (ultimo) acrescentar(ultimo, linha); continue; }
      const escolhido = valores.find(m => /[DCdc]$/.test(m[0].trim())) || valores[0];
      let descricao = resto.slice(0, escolhido.index).replace(/R\$\s*$/i, '').replace(/[-–—:;|]+$/g, '').trim();
      descricao = descricao.replace(/\s+\d{5,}$/, '').trim(); // nº do documento no fim
      if (!descricao) descricao = linha.slice(0, md.index).trim();
      const dataISO = md[4] ? md[4] + '-' + md[5] + '-' + md[6]
        : md[3] ? dataParaISO(md[0], anoAtual) : dataDoExtrato(+md[1], +md[2]);
      ultimo = novoItem(dataISO, descricao, escolhido[0]);
    }
    return itens;
  }
  /* Membro provável na descrição (nome completo ou 2+ partes do nome). */
  function sugerirMembro(descricao, membros) {
    const d = ' ' + semAcento(descricao).replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ') + ' ';
    let melhor = '', pontos = 0;
    for (const nome of membros || []) {
      const partes = semAcento(nome).split(/\s+/).filter(x => x.length > 2 && !['dos','das','de','da','do'].includes(x));
      const achadas = partes.filter(x => d.includes(' ' + x + ' ')).length;
      const score = achadas === partes.length && partes.length ? 100 + achadas : achadas;
      if (achadas >= 2 && score > pontos) { pontos = score; melhor = nome; }
    }
    return melhor;
  }

  /* Vincula pessoa à descrição sem perder quem enviou o Pix:
     "Membro — PIX RECEB... — REMETENTE". Trocar a pessoa troca o prefixo. */
  function vincularMembroDescricao(descricao, membro, membroAnterior) {
    let d = String(descricao || '').trim();
    const m = String(membro || '').trim();
    const ant = String(membroAnterior || '').trim();
    if (ant && semAcento(d).startsWith(semAcento(ant) + ' — ')) d = d.slice(ant.length + 3).trim();
    else if (ant && semAcento(d) === semAcento(ant)) d = '';
    if (!m) return d;
    if (semAcento(d) === semAcento(m)) return m;
    if (semAcento(d).startsWith(semAcento(m) + ' — ')) return d;
    return (m + (d ? ' — ' + d : '')).slice(0, 200);
  }
  function membroDaDescricao(descricao, membros) {
    const d = String(descricao || '').trim();
    const prefixo = d.split(' — ')[0].trim();
    const exato = (membros || []).find(m => semAcento(m) === semAcento(prefixo));
    return exato || sugerirMembro(d, membros);
  }
  /* Entrada identificada com nome do rol = Dízimo da pessoa
     (mantém Oferta se o extrato diz oferta). */
  function classificarEntradaMembro(item, membros) {
    const copia = { ...item };
    if (copia.tipo !== 'receita') { copia.membro = ''; return copia; }
    copia.membro = sugerirMembro(copia.descricao, membros);
    if (copia.membro && !['Oferta', 'Ofertas Específicas'].includes(copia.categoria)) copia.categoria = 'Dízimo';
    if (copia.membro) copia.descricao = vincularMembroDescricao(copia.descricao, copia.membro);
    return copia;
  }

  /* Marca duplicados: dentro do arquivo e contra lançamentos existentes
     (hash do extrato ou mesma data+tipo+valor+descrição parecida). */
  function marcarDuplicidades(itens, existentes) {
    const vistos = new Set();
    return (itens || []).map(item => {
      const copia = { ...item, duplicado: false, motivoDuplicidade: '' };
      const chave = hashExtrato(copia);
      if (vistos.has(chave)) { copia.duplicado = true; copia.motivoDuplicidade = 'repetido neste extrato'; }
      vistos.add(chave);
      if (!copia.duplicado) {
        const igual = (existentes || []).find(x => {
          const dataX = x.dataISO || dataParaISO(x.data);
          if (x.tipo !== copia.tipo || dataX !== copia.data || Math.abs((Number(x.valor)||0) - copia.valor) > 0.005) return false;
          if (x.hashExtrato && (x.hashExtrato === copia.hash || x.hashExtrato === chave)) return true;
          const a = semAcento(x.descricao), b = semAcento(copia.descricao);
          return a === b || a.includes(b) || b.includes(a);
        });
        if (igual) { copia.duplicado = true; copia.motivoDuplicidade = 'já lançado em ' + isoParaBR(copia.data); }
      }
      return copia;
    });
  }

  /* ---------- ZIP mínimo (para XLSX), sem biblioteca externa ---------- */
  async function inflarPadrao(bytes, formato) {
    if (typeof DecompressionStream === 'undefined') throw new Error('Este navegador não sabe descompactar o arquivo (sem DecompressionStream). Tente um navegador atualizado.');
    const fluxo = new Blob([bytes]).stream().pipeThrough(new DecompressionStream(formato));
    return new Uint8Array(await new Response(fluxo).arrayBuffer());
  }
  async function unzipEntradas(bytes, inflar) {
    inflar = inflar || (b => inflarPadrao(b, 'deflate-raw'));
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let eocd = -1;
    for (let i = bytes.length - 22; i >= 0 && i >= bytes.length - 22 - 65536; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('Arquivo XLSX inválido (não é um ZIP).');
    const total = dv.getUint16(eocd + 10, true);
    let pos = dv.getUint32(eocd + 16, true);
    if (total === 0xffff || pos === 0xffffffff) throw new Error('XLSX muito grande (ZIP64) não é suportado nesta leitura.');
    const entradas = new Map();
    const dec = new TextDecoder('utf-8');
    for (let n = 0; n < total; n++) {
      if (dv.getUint32(pos, true) !== 0x02014b50) break;
      const metodo = dv.getUint16(pos + 10, true);
      const tamanhoComp = dv.getUint32(pos + 20, true);
      const nomeLen = dv.getUint16(pos + 28, true);
      const extraLen = dv.getUint16(pos + 30, true);
      const comentarioLen = dv.getUint16(pos + 32, true);
      const offsetLocal = dv.getUint32(pos + 42, true);
      const nome = dec.decode(bytes.subarray(pos + 46, pos + 46 + nomeLen));
      // Cabeçalho local: os tamanhos de nome/extra podem diferir do central.
      if (dv.getUint32(offsetLocal, true) === 0x04034b50) {
        const nomeLenL = dv.getUint16(offsetLocal + 26, true);
        const extraLenL = dv.getUint16(offsetLocal + 28, true);
        const inicio = offsetLocal + 30 + nomeLenL + extraLenL;
        const dados = bytes.subarray(inicio, inicio + tamanhoComp);
        if (metodo === 0) entradas.set(nome, dados.slice());
        else if (metodo === 8) entradas.set(nome, await inflar(dados.slice()));
        // outros métodos (criptografia etc.) são ignorados -> erro claro adiante
      }
      pos += 46 + nomeLen + extraLen + comentarioLen;
    }
    return entradas;
  }

  /* ---------- XML mínimo do XLSX (regex, sem DOMParser) ---------- */
  function desescaparXml(s) {
    return String(s || '')
      .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
      .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }
  function textosXml(trecho) {
    return [...String(trecho).matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m => desescaparXml(m[1])).join('');
  }
  function parseSharedStrings(xml) {
    if (!xml) return [];
    return [...xml.matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => textosXml(m[1]));
  }
  function colunaParaIndice(letras) {
    let n = 0;
    for (const ch of letras) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }
  function parsePlanilhaXml(xml, compartilhadas) {
    const linhas = [];
    for (const mr of xml.matchAll(/<row(?:\s[^>]*)?>([\s\S]*?)<\/row>|<row(?:\s[^>]*)?\/>/g)) {
      const linha = [];
      const corpo = mr[1] || '';
      for (const mc of corpo.matchAll(/<c\s+([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const attrs = mc[1], dentro = mc[2] || '';
        const ref = (attrs.match(/\br="([A-Z]+)\d+"/) || [])[1];
        const tipo = (attrs.match(/\bt="([^"]+)"/) || [])[1] || 'n';
        let valor = '';
        if (tipo === 'inlineStr') valor = textosXml(dentro);
        else {
          const mv = dentro.match(/<v>([\s\S]*?)<\/v>/);
          const bruto = mv ? desescaparXml(mv[1]) : '';
          if (tipo === 's') valor = compartilhadas[Number(bruto)] ?? '';
          else if (tipo === 'str' || tipo === 'e') valor = bruto;
          else if (tipo === 'b') valor = bruto === '1' ? 'Sim' : 'Não';
          else valor = bruto === '' ? '' : Number(bruto);
        }
        const idx = ref ? colunaParaIndice(ref) : linha.length;
        while (linha.length < idx) linha.push('');
        linha[idx] = valor;
      }
      linhas.push(linha);
    }
    return linhas;
  }
  async function lerXlsx(bytes, inflar) {
    const entradas = await unzipEntradas(bytes, inflar);
    const dec = new TextDecoder('utf-8');
    const texto = nome => entradas.has(nome) ? dec.decode(entradas.get(nome)) : '';
    const compartilhadas = parseSharedStrings(texto('xl/sharedStrings.xml'));
    // Primeira aba declarada no workbook (respeita a ordem visível).
    let caminhoAba = '';
    const workbook = texto('xl/workbook.xml');
    const rels = texto('xl/_rels/workbook.xml.rels');
    const rid = (workbook.match(/<sheet[^>]*r:id="([^"]+)"/) || [])[1];
    if (rid && rels) {
      const alvo = (rels.match(new RegExp('Id="' + rid + '"[^>]*Target="([^"]+)"')) ||
                    rels.match(new RegExp('Target="([^"]+)"[^>]*Id="' + rid + '"')) || [])[1];
      if (alvo) caminhoAba = alvo.startsWith('/') ? alvo.slice(1) : 'xl/' + alvo.replace(/^\.\//, '');
    }
    if (!entradas.has(caminhoAba)) {
      caminhoAba = [...entradas.keys()].filter(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).sort()[0] || '';
    }
    if (!caminhoAba) throw new Error('Não encontrei a planilha dentro do XLSX.');
    return parsePlanilhaXml(texto(caminhoAba), compartilhadas);
  }

  /* ---------- PDF mínimo: texto dos streams FlateDecode ---------- */
  function decodificarPdfString(s) {
    let out = '';
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (ch !== '\\') { out += ch; continue; }
      const prox = s[++i];
      if (prox === undefined) break;
      if (prox === 'n') out += '\n';
      else if (prox === 'r') out += '\r';
      else if (prox === 't') out += '\t';
      else if (prox === '(' || prox === ')' || prox === '\\') out += prox;
      else if (/[0-7]/.test(prox)) {
        let oct = prox;
        while (oct.length < 3 && /[0-7]/.test(s[i + 1] || '')) oct += s[++i];
        out += String.fromCharCode(parseInt(oct, 8));
      } else if (prox !== '\n' && prox !== '\r') out += prox;
    }
    return out;
  }
  function decodificarPdfHex(hex) {
    const limpo = hex.replace(/\s/g, '');
    const bytes = [];
    for (let i = 0; i + 1 < limpo.length; i += 2) bytes.push(parseInt(limpo.slice(i, i + 2), 16));
    if (bytes[0] === 0xfe && bytes[1] === 0xff) { // UTF-16BE
      let s = '';
      for (let i = 2; i + 1 < bytes.length; i += 2) s += String.fromCharCode((bytes[i] << 8) | bytes[i + 1]);
      return s;
    }
    return bytes.map(b => String.fromCharCode(b)).join('');
  }
  function extrairTextoConteudoPdf(conteudo) {
    let texto = '';
    const re = /\((?:\\.|[^()\\])*\)\s*(?:Tj|'|")|\[(?:[^\]])*\]\s*TJ|<([0-9A-Fa-f\s]+)>\s*Tj|(?:\bTd\b|\bTD\b|T\*|\bET\b)/g;
    let m;
    while ((m = re.exec(conteudo))) {
      const trecho = m[0];
      if (/^(?:Td|TD|T\*|ET)$/.test(trecho)) { texto += '\n'; continue; }
      if (m[1] !== undefined) { texto += decodificarPdfHex(m[1]); continue; }
      // Strings literais dentro do trecho (Tj simples ou array TJ).
      const partes = [...trecho.matchAll(/\((?:\\.|[^()\\])*\)/g)]
        .map(p => decodificarPdfString(p[0].slice(1, -1)));
      texto += partes.join('');
      if (/(?:'|\")\s*$/.test(trecho)) texto += '\n';
    }
    return texto;
  }
  async function extrairTextoPdf(bytes, inflarZlib) {
    inflarZlib = inflarZlib || (b => inflarPadrao(b, 'deflate'));
    const bruto = new TextDecoder('latin1').decode(bytes);
    if (!bruto.startsWith('%PDF')) throw new Error('Arquivo PDF inválido.');
    let texto = '';
    const re = /stream\r?\n/g;
    let m;
    while ((m = re.exec(bruto))) {
      const inicio = m.index + m[0].length;
      const fim = bruto.indexOf('endstream', inicio);
      if (fim < 0) break;
      let dados = bytes.subarray(inicio, fim);
      while (dados.length && (dados[dados.length - 1] === 10 || dados[dados.length - 1] === 13)) dados = dados.subarray(0, -1);
      let conteudo = '';
      // PDF gerado no iPhone (Sicoob) usa MacRomanEncoding: sem isso os
      // acentos quebram (CRƒDITO). Demais PDFs seguem latin1/WinAnsi.
      const codificacao = /MacRomanEncoding/.test(bruto) ? 'macintosh' : 'latin1';
      try { conteudo = new TextDecoder(codificacao).decode(await inflarZlib(dados.slice())); }
      catch (e) { conteudo = new TextDecoder(codificacao).decode(dados); } // stream sem compressão
      if (/\b(?:Tj|TJ)\b/.test(conteudo)) texto += extrairTextoConteudoPdf(conteudo) + '\n';
      re.lastIndex = fim + 9;
    }
    return texto;
  }

  /* ---------- Histórico 2026 (linhas agregadas tipo+categoria+mês) ---------- */
  const MESES_HISTORICO = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
    'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro']
    .map((nome, i) => ({ mes: i + 1, nome,
      rotulo: ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'][i] + '/2026' }));
  const arredondar2 = v => Math.round((Number(v) || 0) * 100) / 100;
  function agregarHistorico(linhas) {
    const meses = MESES_HISTORICO.map(m => ({ ...m, entradas: 0, saidas: 0, saldo: 0 }));
    const catEntradas = {}, catSaidas = {};
    let entradas = 0, saidas = 0;
    for (const l of (linhas || [])) {
      const mes = Number(l.mes), total = arredondar2(l.total);
      if (!(mes >= 1 && mes <= 12) || !total) continue;
      const alvo = meses[mes - 1];
      if (l.tipo === 'receita') {
        entradas = arredondar2(entradas + total); alvo.entradas = arredondar2(alvo.entradas + total);
        catEntradas[l.categoria] = arredondar2((catEntradas[l.categoria] || 0) + total);
      } else if (l.tipo === 'despesa') {
        saidas = arredondar2(saidas + total); alvo.saidas = arredondar2(alvo.saidas + total);
        catSaidas[l.categoria] = arredondar2((catSaidas[l.categoria] || 0) + total);
      }
    }
    meses.forEach(m => { m.saldo = arredondar2(m.entradas - m.saidas); });
    const lista = mapa => Object.keys(mapa).sort().map(categoria => ({ categoria, total: mapa[categoria] }));
    return { totais: { entradas, saidas, saldo: arredondar2(entradas - saidas) },
      porCategoria: { entradas: lista(catEntradas), saidas: lista(catSaidas) }, meses };
  }
  /* Filtro do Histórico: busca (categoria/mês/tipo, sem acento), mês,
     categoria e tipo. Devolve linhas filtradas + agregados do filtro. */
  function filtrarHistorico(linhas, filtros = {}) {
    const busca = semAcento(filtros.busca || '').trim();
    const mes = Number(filtros.mes) || 0;
    const categoria = String(filtros.categoria || '');
    const tipo = String(filtros.tipo || '');
    const filtradas = (linhas || []).filter(l => {
      if (mes && Number(l.mes) !== mes) return false;
      if (categoria && l.categoria !== categoria) return false;
      if (tipo && l.tipo !== tipo) return false;
      if (busca) {
        const nomeMes = (MESES_HISTORICO[Number(l.mes) - 1] || {}).nome || '';
        const rotuloTipo = l.tipo === 'receita' ? 'entrada receita' : 'saida despesa';
        if (!semAcento([l.categoria, nomeMes, rotuloTipo].join(' ')).includes(busca)) return false;
      }
      return true;
    }).slice().sort((a, b) => (a.mes - b.mes) ||
      (a.tipo === b.tipo ? String(a.categoria).localeCompare(String(b.categoria)) : a.tipo === 'receita' ? -1 : 1));
    return { linhas: filtradas, ...agregarHistorico(filtradas) };
  }

  /* ---------- Saldo de abertura "Saldo 2026" (só pastor) ---------- */
  const SALDO_ABERTURA_2026 = { dataISO: '2027-01-01', data: '01/01/2027',
    categoria: 'Outras Receitas', descricao: 'Saldo 2026' };
  function validarSaldoAbertura(entrada = {}) {
    const erros = [];
    const valor = arredondar2(parseValorBR(entrada.valor));
    if (entrada.confirmado !== true) erros.push('Confirme explicitamente o lançamento do Saldo 2026.');
    if (!valor || valor <= 0) erros.push('Valor do Saldo 2026 deve ser maior que zero.');
    if (entrada.data !== undefined && entrada.data !== SALDO_ABERTURA_2026.dataISO) erros.push('A data deve ser 01/01/2027.');
    if (entrada.categoria !== undefined && entrada.categoria !== SALDO_ABERTURA_2026.categoria) erros.push('A categoria deve ser "Outras Receitas".');
    if (entrada.descricao !== undefined && entrada.descricao !== SALDO_ABERTURA_2026.descricao) erros.push('A descrição deve ser "Saldo 2026".');
    return { ok: erros.length === 0, erros, valor,
      lancamento: { valor, data: SALDO_ABERTURA_2026.dataISO,
        categoria: SALDO_ABERTURA_2026.categoria, descricao: SALDO_ABERTURA_2026.descricao } };
  }

  /* Abertura 2027 (atualização 44): o "Saldo 2026" gravado em 01/01/2027
     como Outras Receitas NÃO é entrada de janeiro — é o saldo anterior.
     normalizarMesesAbertura tira esse valor das entradas/recCat de
     2027-01 e guarda em m.abertura (saldoAcumulado não muda). Com o valor
     exato conhecido (buscado no lançamento "Saldo 2026"), juros e outras
     Outras Receitas de janeiro continuam receita; sem ele (Conselho, só
     agregados), usa a categoria "Saldo anterior" se houver, senão todo o
     Outras Receitas de janeiro (regra antiga). Idempotente. */
  function normalizarMesesAbertura(mesesBrutos, aberturaConhecida) {
    return (mesesBrutos || []).map(m => {
      const copia = { ...m, recCat: { ...(m.recCat || {}) }, desCat: { ...(m.desCat || {}) } };
      if (copia.mes !== '2027-01' || copia.abertura != null) return copia;
      let abertura;
      if (aberturaConhecida != null && isFinite(Number(aberturaConhecida)))
        abertura = arredondar2(Math.max(0, Number(aberturaConhecida)));
      else if (copia.recCat['Saldo anterior'])
        abertura = arredondar2(copia.recCat['Saldo anterior']);
      else abertura = arredondar2(copia.recCat['Outras Receitas'] || 0);
      abertura = Math.min(abertura, arredondar2(copia.entradas));
      copia.abertura = abertura;
      if (abertura > 0) {
        copia.entradas = arredondar2(copia.entradas - abertura);
        let resto = abertura;
        ['Saldo anterior', 'Outras Receitas'].forEach(cat => {
          const tira = Math.min(resto, arredondar2(copia.recCat[cat] || 0));
          if (tira > 0) { copia.recCat[cat] = arredondar2(copia.recCat[cat] - tira); resto = arredondar2(resto - tira); }
          if (!copia.recCat[cat]) delete copia.recCat[cat];
        });
      }
      copia.saldoMes = arredondar2(copia.entradas - copia.saidas);
      return copia;
    });
  }
  /* Saldo anterior ao período que começa em meses[idx]: acumulado do mês
     anterior + abertura do primeiro mês (jan/2027). Sem dobrar. */
  function saldoAnteriorInicio(meses, idx) {
    const lista = meses || [];
    const base = idx > 0 && lista[idx - 1] ? arredondar2(lista[idx - 1].saldoAcumulado) : 0;
    const abertura = lista[idx] ? arredondar2(lista[idx].abertura || 0) : 0;
    return arredondar2(base + abertura);
  }

  /* Conta rápida do mês escolhido (relatório/PDF):
     Saldo de novembro R$ 500 + Entradas dezembro R$ 15.000
     − Saídas dezembro R$ 15.300 = Saldo atual R$ 200.
     Usa só os meses guardados (resumo.meses), sem recalcular nada. */
  const NOMES_MESES = ['janeiro','fevereiro','março','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro'];
  function nomeMesChave(chave) {
    const m = String(chave || '').match(/^(\d{4})-(\d{2})$/);
    return m ? NOMES_MESES[Number(m[2]) - 1] + ' de ' + m[1] : String(chave || '');
  }
  function contaRapidaMes(resumo, chaveEscolhida) {
    const meses = normalizarMesesAbertura(((resumo && resumo.meses) || []).slice().sort((a, b) => String(a.mes).localeCompare(String(b.mes))), resumo && resumo.abertura2027);
    if (!meses.length) return null;
    let idx = meses.findIndex(m => m.mes === chaveEscolhida);
    if (idx < 0) idx = meses.length - 1;
    const atual = meses[idx];
    const anterior = idx > 0 ? meses[idx - 1] : null;
    const saldoAnterior = saldoAnteriorInicio(meses, idx);
    const entradas = arredondar2(atual.entradas), saidas = arredondar2(atual.saidas);
    const saldoAtual = arredondar2(saldoAnterior + entradas - saidas);
    const nomeAtual = nomeMesChave(atual.mes);
    const nomeAnterior = anterior ? nomeMesChave(anterior.mes) : 'antes de ' + nomeAtual;
    return { mes: atual.mes, nomeMes: nomeAtual, nomeMesAnterior: nomeAnterior,
      saldoAnterior, entradas, saidas, saldoMes: arredondar2(entradas - saidas), saldoAtual,
      texto: 'Saldo de ' + nomeAnterior + ' ' + moedaReal(saldoAnterior) +
        ' + Entradas de ' + nomeAtual + ' ' + moedaReal(entradas) +
        ' − Saídas de ' + nomeAtual + ' ' + moedaReal(saidas) +
        ' = Saldo atual ' + moedaReal(saldoAtual) };
  }

  /* ---------- Dashboard: períodos e resumo (interativo) ----------
     Períodos: 'mes' (último mês), 'trimestre' (últimos 3), 'semestre'
     (últimos 6), 'ano' (todos os meses guardados), 'personalizado'
     ({de:'2027-01', ate:'2027-06'}) e 'mes-especifico' ({mes:'2027-03'}).
     Devolve também o período anterior equivalente (mesma quantidade de
     meses, imediatamente antes) para a variação ▲▼ dos KPIs. */
  function selecionarPeriodoDashboard(mesesBrutos, periodo, opcoes) {
    const meses = normalizarMesesAbertura(mesesBrutos || []).slice().sort((a,b)=>String(a.mes).localeCompare(String(b.mes)));
    const op = opcoes || {};
    let sel = meses, rotulo = 'ano todo';
    if (periodo === 'mes' && meses.length) { sel = meses.slice(-1); rotulo = nomeMesChave(sel[0].mes); }
    else if (periodo === 'trimestre') { sel = meses.slice(-3); rotulo = 'últimos 3 meses'; }
    else if (periodo === 'semestre') { sel = meses.slice(-6); rotulo = 'últimos 6 meses'; }
    else if (periodo === 'mes-especifico' && op.mes) {
      const achado = meses.filter(m => m.mes === op.mes);
      if (achado.length) { sel = achado; rotulo = nomeMesChave(op.mes); }
    } else if (periodo === 'personalizado' && (op.de || op.ate)) {
      let de = op.de || '', ate = op.ate || '9999-12';
      if (de && ate !== '9999-12' && de > ate) { const t = de; de = ate; ate = t; }
      sel = meses.filter(m => (!de || m.mes >= de) && m.mes <= ate);
      rotulo = (de ? nomeMesChave(de) : 'início') + ' a ' + (op.ate ? nomeMesChave(op.ate) : 'hoje');
    }
    const idxInicio = sel.length ? meses.indexOf(sel[0]) : meses.length;
    const anterior = sel.length ? meses.slice(Math.max(0, idxInicio - sel.length), idxInicio) : [];
    return { meses: sel, anterior, rotulo, periodo: periodo || 'ano' };
  }
  function resumoDashboard(selBruto, anteriorBruto) {
    const sel = normalizarMesesAbertura(selBruto || []), anterior = normalizarMesesAbertura(anteriorBruto || []);
    const soma = (lista, campo) => arredondar2((lista||[]).reduce((s,m)=>s+(Number(m[campo])||0),0));
    const entradas = soma(sel,'entradas'), saidas = soma(sel,'saidas');
    const entAnt = soma(anterior,'entradas'), saiAnt = soma(anterior,'saidas');
    const variacao = (atual, antes) => (anterior && anterior.length && antes !== 0)
      ? Math.round(((atual - antes) / Math.abs(antes)) * 1000) / 10 : null;
    const n = (sel||[]).length || 1;
    return { entradas, saidas, saldo: arredondar2(entradas - saidas),
      mediaEntradas: arredondar2(entradas / n), mediaSaidas: arredondar2(saidas / n),
      meses: (sel||[]).length,
      variacaoEntradas: variacao(entradas, entAnt), variacaoSaidas: variacao(saidas, saiAnt),
      variacaoSaldo: variacao(entradas - saidas, entAnt - saiAnt) };
  }
  /* ---------- Filtro de Relatórios (tela, PDF e e-mail) ----------
     Período: ano | mes | trimestre | semestre | personalizado.
     Tipo: '' (entradas e saídas) | receita | despesa.
     Categoria: '' (todas) ou uma categoria; categoria de entrada com
     tipo=despesa (ou o contrário) é conflito e resulta em zero, nunca
     mistura silenciosamente. Usa recCat/desCat guardados por mês. */
  function tipoDaCategoriaRelatorio(categoria) {
    if (CATEGORIAS.receita.includes(categoria)) return 'receita';
    if (CATEGORIAS.despesa.includes(categoria)) return 'despesa';
    return '';
  }
  function selecionarMesesRelatorio(mesesBrutos, filtros) {
    const meses = (mesesBrutos || []).slice().sort((a,b)=>String(a.mes).localeCompare(String(b.mes)));
    const f = filtros || {};
    const periodo = f.periodo || 'ano';
    let sel = meses, rotulo = 'ano todo';
    if (periodo === 'mes' && f.mes) {
      sel = meses.filter(m => m.mes === f.mes);
      rotulo = nomeMesChave(f.mes);
    } else if (periodo === 'trimestre') {
      sel = meses.slice(-3); rotulo = 'últimos 3 meses';
    } else if (periodo === 'semestre') {
      sel = meses.slice(-6); rotulo = 'últimos 6 meses';
    } else if (periodo === 'personalizado' && (f.de || f.ate)) {
      let de = f.de || '', ate = f.ate || '9999-12';
      if (de && ate !== '9999-12' && de > ate) { const t = de; de = ate; ate = t; }
      sel = meses.filter(m => (!de || m.mes >= de) && m.mes <= ate);
      rotulo = (de ? nomeMesChave(de) : 'início') + ' a ' + (f.ate ? nomeMesChave(f.ate) : 'hoje');
    } else {
      const anos = [...new Set(meses.map(m => String(m.mes).slice(0,4)).filter(Boolean))];
      const ano = String(f.ano || anos[anos.length-1] || '');
      if (ano) { sel = meses.filter(m => String(m.mes).startsWith(ano + '-')); rotulo = 'ano de ' + ano; }
    }
    return { meses: sel, rotulo, periodo };
  }
  function filtrarRelatorio(rel, filtros) {
    const f = filtros || {};
    const resumo = (rel && rel.resumo) || {};
    const todos = normalizarMesesAbertura((resumo.meses || []).slice().sort((a,b)=>String(a.mes).localeCompare(String(b.mes))), resumo.abertura2027);
    const escolha = selecionarMesesRelatorio(todos, f);
    const tipo = f.tipo || '';
    const categoria = f.categoria || '';
    const tipoCategoria = tipoDaCategoriaRelatorio(categoria);
    const conflito = !!(tipo && tipoCategoria && tipo !== tipoCategoria);
    const querReceita = !conflito && tipo !== 'despesa' && (!categoria || tipoCategoria === 'receita');
    const querDespesa = !conflito && tipo !== 'receita' && (!categoria || tipoCategoria === 'despesa');
    const mapaRec = {}, mapaDes = {};
    let acumuladoFiltro = 0;
    const meses = escolha.meses.map(m => {
      const recCatBruto = m.recCat || {}, desCatBruto = m.desCat || {};
      const temCats = Object.keys(recCatBruto).length || Object.keys(desCatBruto).length;
      const recCat = {}, desCat = {};
      if (querReceita) {
        if (categoria) { if (recCatBruto[categoria]) recCat[categoria] = arredondar2(recCatBruto[categoria]); }
        else Object.entries(recCatBruto).forEach(([c,v]) => { recCat[c] = arredondar2(v); });
      }
      if (querDespesa) {
        if (categoria) { if (desCatBruto[categoria]) desCat[categoria] = arredondar2(desCatBruto[categoria]); }
        else Object.entries(desCatBruto).forEach(([c,v]) => { desCat[c] = arredondar2(v); });
      }
      const entradas = querReceita
        ? arredondar2(categoria ? (recCat[categoria] || 0) : (temCats ? Object.values(recCat).reduce((s,v)=>s+v,0) : (Number(m.entradas)||0)))
        : 0;
      const saidas = querDespesa
        ? arredondar2(categoria ? (desCat[categoria] || 0) : (temCats ? Object.values(desCat).reduce((s,v)=>s+v,0) : (Number(m.saidas)||0)))
        : 0;
      Object.entries(recCat).forEach(([c,v]) => { mapaRec[c] = arredondar2((mapaRec[c]||0)+v); });
      Object.entries(desCat).forEach(([c,v]) => { mapaDes[c] = arredondar2((mapaDes[c]||0)+v); });
      acumuladoFiltro = arredondar2(acumuladoFiltro + entradas - saidas);
      return { mes: m.mes, entradas, saidas, saldoMes: arredondar2(entradas-saidas),
        acumuladoFiltro, saldoAcumulado: arredondar2(m.saldoAcumulado), recCat, desCat };
    });
    // Sem categorias por mês (dado antigo): usa os totais por categoria
    // já guardados, respeitando tipo/categoria, sem inventar mês a mês.
    if (!Object.keys(mapaRec).length && querReceita && rel && rel.receitas) {
      rel.receitas.filter(x => !categoria || x.categoria === categoria)
        .forEach(x => { mapaRec[x.categoria] = arredondar2(x.total); });
    }
    if (!Object.keys(mapaDes).length && querDespesa && rel && rel.despesas) {
      rel.despesas.filter(x => !categoria || x.categoria === categoria)
        .forEach(x => { mapaDes[x.categoria] = arredondar2(x.total); });
    }
    const lista = mapa => Object.keys(mapa).sort().map(c => ({ categoria: c, total: mapa[c] }));
    const entradas = arredondar2(meses.reduce((s,m)=>s+m.entradas,0));
    const saidas = arredondar2(meses.reduce((s,m)=>s+m.saidas,0));
    const idxInicio = escolha.meses.length ? todos.indexOf(escolha.meses[0]) : todos.length;
    const saldoAnteriorPeriodo = saldoAnteriorInicio(todos, idxInicio);
    const rotuloTipo = tipo === 'receita' ? 'só entradas' : tipo === 'despesa' ? 'só saídas' : 'entradas e saídas';
    const rotuloFiltro = escolha.rotulo + ' · ' + rotuloTipo + (categoria ? ' · ' + categoria : ' · todas as categorias');
    return { meses, rotulo: escolha.rotulo, rotuloFiltro, periodo: escolha.periodo,
      tipo, categoria, conflito, querReceita, querDespesa,
      entradas, saidas, saldoFiltro: arredondar2(entradas-saidas),
      receitas: lista(mapaRec), despesas: lista(mapaDes),
      saldoAnteriorPeriodo,
      saldoFinalConta: escolha.meses.length ? arredondar2(escolha.meses[escolha.meses.length-1].saldoAcumulado) : arredondar2(resumo.saldoAtual),
      temFiltro: !!(tipo || categoria || escolha.periodo !== 'ano') };
  }
  function filtrarLancamentosRelatorio(itens, filtros, tipoForcado) {
    const f = filtros || {};
    const base = (f.mesesBase && f.mesesBase.length)
      ? f.mesesBase.map(m => ({ mes: typeof m === 'string' ? m : m.mes }))
      : [...new Set((itens || []).map(x => String(x.dataISO || dataParaISO(x.data)).slice(0,7)).filter(m => /^\d{4}-\d{2}$/.test(m)))].map(mes => ({ mes }));
    const mesesOk = new Set(selecionarMesesRelatorio(base, f).meses.map(m => m.mes));
    const tipoCategoria = tipoDaCategoriaRelatorio(f.categoria || '');
    return (itens || []).filter(x => {
      /* Abertura não é entrada do período nas listas detalhadas. */
      if (x.tipo === 'receita' && String(x.dataISO || dataParaISO(x.data)) === SALDO_ABERTURA_2026.dataISO &&
          semAcento(x.descricao).trim() === semAcento(SALDO_ABERTURA_2026.descricao)) return false;
      const chave = String(x.dataISO || dataParaISO(x.data)).slice(0,7);
      if (!mesesOk.has(chave)) return false;
      if (tipoForcado && x.tipo !== tipoForcado) return false;
      if (f.tipo && x.tipo !== f.tipo) return false;
      if (f.categoria && x.categoria !== f.categoria) return false;
      if (f.categoria && tipoCategoria && x.tipo !== tipoCategoria) return false;
      const iso = String(x.dataISO || dataParaISO(x.data) || '');
      if (f.dataInicial && iso < f.dataInicial) return false;
      if (f.dataFinal && iso > f.dataFinal) return false;
      if (f.busca && !semAcento([x.descricao, x.categoria].join(' ')).includes(semAcento(f.busca))) return false;
      return true;
    });
  }

  /* FIN24 — telas do sistema antigo: histórico mensal, PNOB e Conselho. */
  function resumoHistoricoMes(resumo, chave) {
    const meses = normalizarMesesAbertura(((resumo && resumo.meses) || []).slice().sort((a,b)=>String(a.mes).localeCompare(String(b.mes))), resumo && resumo.abertura2027);
    const alvo = chave || (meses.length ? meses[meses.length-1].mes : '');
    let saldoAnterior = 0, entradas = 0, saidas = 0;
    meses.forEach(m => {
      if (m.mes < alvo) saldoAnterior = arredondar2(saldoAnterior + (Number(m.abertura)||0) + (Number(m.entradas)||0) - (Number(m.saidas)||0));
      if (m.mes === alvo) { saldoAnterior = arredondar2(saldoAnterior + (Number(m.abertura)||0)); entradas = arredondar2(m.entradas); saidas = arredondar2(m.saidas); }
    });
    return { mes: alvo, saldoAnterior, entradas, saidas,
      saldoAtualizado: arredondar2(saldoAnterior + entradas - saidas) };
  }
  function balanceteConselho(resumo, ano, ateMes) {
    const meses = normalizarMesesAbertura(((resumo && resumo.meses) || []).slice().sort((a,b)=>String(a.mes).localeCompare(String(b.mes))), resumo && resumo.abertura2027);
    const anos = [...new Set(meses.map(m=>Number(String(m.mes).slice(0,4))).filter(Boolean))];
    const anoAlvo = Number(ano) || anos[anos.length-1] || new Date().getFullYear();
    const ate = Math.min(12, Math.max(1, Number(ateMes) || 12));
    let saldo = arredondar2(meses.filter(m=>String(m.mes) < anoAlvo+'-01')
      .reduce((soma,m)=>soma+(Number(m.abertura)||0)+(Number(m.entradas)||0)-(Number(m.saidas)||0),0)
      + ((meses.find(m=>m.mes===anoAlvo+'-01') || {}).abertura || 0));
    const saldoAnteriorAno = saldo;
    const linhas = [];
    for (let mes=1; mes<=ate; mes++) {
      const chave = anoAlvo+'-'+String(mes).padStart(2,'0');
      const m = meses.find(x=>x.mes===chave) || { entradas:0, saidas:0 };
      const entradas = arredondar2(m.entradas), saidas = arredondar2(m.saidas);
      saldo = arredondar2(saldo + entradas - saidas);
      linhas.push({ mes: chave, nomeMes: NOMES_MESES[mes-1], entradas, saidas, saldoSeguinte: saldo });
    }
    return { ano: anoAlvo, ateMes: ate, saldoAnteriorAno, linhas, saldoFinal: saldo,
      entradas: arredondar2(linhas.reduce((s,l)=>s+l.entradas,0)),
      saidas: arredondar2(linhas.reduce((s,l)=>s+l.saidas,0)) };
  }
  function movimentoFinanceiro(rel, ano, mes) {
    const meses = normalizarMesesAbertura((((rel || {}).resumo || {}).meses || []).slice().sort((a,b)=>String(a.mes).localeCompare(String(b.mes))), ((rel || {}).resumo || {}).abertura2027);
    const anos = [...new Set(meses.map(m=>Number(String(m.mes).slice(0,4))).filter(Boolean))];
    const anoAlvo = Number(ano) || anos[anos.length-1] || new Date().getFullYear();
    const mesAlvo = Number(mes) || 0;
    const inicio = mesAlvo ? anoAlvo+'-'+String(mesAlvo).padStart(2,'0') : anoAlvo+'-01';
    const sel = meses.filter(m => mesAlvo ? m.mes===inicio : String(m.mes).startsWith(anoAlvo+'-'));
    let saldoAnterior = arredondar2(meses.filter(m=>m.mes<inicio)
      .reduce((soma,m)=>soma+(Number(m.abertura)||0)+(Number(m.entradas)||0)-(Number(m.saidas)||0),0)
      + ((sel[0] || {}).abertura || 0));
    const somaCats = campo => { const mapa={}; sel.forEach(m=>Object.entries(m[campo]||{}).forEach(([c,v])=>{mapa[c]=arredondar2((mapa[c]||0)+(Number(v)||0));})); return mapa; };
    const recMapa = somaCats('recCat'), desMapa = somaCats('desCat');
    const lista = (cats,mapa)=>cats.map(c=>({categoria:c,total:arredondar2(mapa[c]||0)}));
    const receitas = lista(CATEGORIAS.receita,recMapa), despesas = lista(CATEGORIAS.despesa,desMapa);
    const totalReceita = arredondar2(receitas.reduce((s,x)=>s+x.total,0));
    const totalDespesa = arredondar2(despesas.reduce((s,x)=>s+x.total,0));
    const pct = (v,base)=>base?Math.round(v/base*10000)/100:0;
    receitas.forEach(x=>{x.percentual=pct(x.total,totalReceita);});
    despesas.forEach(x=>{x.percentual=pct(x.total,saldoAnterior+totalReceita);});
    return { ano:anoAlvo, mes:mesAlvo, saldoAnterior, receitas, despesas, totalReceita, totalDespesa,
      saldoSeguinte: arredondar2(saldoAnterior+totalReceita-totalDespesa) };
  }
  /* ---------- Extrato anual PNOB (modelo CSM-IPB salvo no app) ----------
     Replica os itens/formulas do arquivo do Presbiterio: movimento do ano
     (esquerda) + previsao do proximo exercicio (direita, formulas do modelo).
     Em 2027, o "Saldo 2026" lancado em janeiro como Outras Receitas vira
     "Saldo - Ano anterior" (nao entra de novo nas receitas do ano). */
  const PNOB_RECEITAS = [['Dízimo','Dízimo'],['Oferta','Oferta'],['Ofertas Missionárias',null],
    ['Ofertas Específicas','Ofertas Específicas'],['Receitas Financeiras',null],
    ['Empréstimos IPB / JPEF',null],['Parcerias','Parcerias'],['Outras Receitas','Outras Receitas']];
  const PNOB_DESPESAS = [['Patrimônio','Patrimônio'],['Causas Locais','Causas Locais'],
    ['Evangelismo Local','Evangelismo Local'],['Missões',null],['Ação Social','Ação Social'],
    ['Sustento Pastoral','Sustento Pastoral'],['Verba Presbiterial','Verba Presbiterial'],
    ['Dízimo ao Supremo Concílio',null],['Empréstimos IPB / JPEF',null],['Outras Despesas','Outras Despesas']];
  function dadosPnob(rel, anoEscolhido) {
    const meses = normalizarMesesAbertura((((rel || {}).resumo || {}).meses || []).slice()
      .sort((a,b) => String(a.mes).localeCompare(String(b.mes))), ((rel || {}).resumo || {}).abertura2027);
    const anos = [...new Set(meses.map(m => Number(String(m.mes).slice(0,4))).filter(Boolean))];
    const ano = Number(anoEscolhido) || anos[anos.length-1] || new Date().getFullYear();
    const doAno = meses.filter(m => String(m.mes).startsWith(ano + '-'));
    const somaCat = (campo, cat) => arredondar2(doAno.reduce((s,m) => s + (Number((m[campo]||{})[cat]) || 0), 0));
    let saldoAnterior = arredondar2(meses.filter(m => String(m.mes) < ano + '-01')
      .reduce((s,m) => s + (Number(m.abertura)||0) + (Number(m.entradas)||0) - (Number(m.saidas)||0), 0)
      + ((doAno.find(m => m.mes === ano + '-01') || {}).abertura || 0));
    const receitas = PNOB_RECEITAS.map(([rotulo, cat]) => ({ rotulo, valor: cat ? somaCat('recCat', cat) : 0 }));
    const despesas = PNOB_DESPESAS.map(([rotulo, cat]) => ({ rotulo, valor: cat ? somaCat('desCat', cat) : 0 }));
    const totalReceita = arredondar2(receitas.reduce((s,r) => s + r.valor, 0));
    const totalDespesa = arredondar2(despesas.reduce((s,r) => s + r.valor, 0));
    const grandeTotal = arredondar2(saldoAnterior + totalReceita);
    const saldoSeguinte = arredondar2(grandeTotal - totalDespesa);
    const pct = (v, base) => base ? v / base : 0;
    receitas.forEach(r => { r.percentual = pct(r.valor, totalReceita); });
    despesas.forEach(d => { d.percentual = d.rotulo === 'Verba Presbiterial'
      ? pct(d.valor, (receitas[0] || {}).valor) : pct(d.valor, grandeTotal); });
    /* Previsao: mesmas formulas/valores fixos do modelo oficial. */
    const rec = Object.fromEntries(receitas.map(r => [r.rotulo, r.valor]));
    const des = Object.fromEntries(despesas.map(d => [d.rotulo, d.valor]));
    const prevRecVals = [rec['Dízimo']*1.10, rec['Oferta']*1.10, 2000, rec['Ofertas Específicas']*1.10,
      3500, rec['Empréstimos IPB / JPEF']*1.10, 27600, 5000];
    const prevDesVals = [20000, des['Causas Locais']*1.10, 1500, 2000, 2000, 114019.52,
      des['Verba Presbiterial']*1.10, prevRecVals[0]*0.10, des['Empréstimos IPB / JPEF']*1.10,
      des['Outras Despesas']*1.10];
    const prevReceitas = PNOB_RECEITAS.map(([rotulo], i) => ({ rotulo: rotulo + ':', valor: arredondar2(prevRecVals[i]) }));
    const prevDespesas = PNOB_DESPESAS.map(([rotulo], i) => ({ rotulo: rotulo + ':', valor: arredondar2(prevDesVals[i]) }));
    const prevTotalReceita = arredondar2(prevReceitas.reduce((s,r) => s + r.valor, 0));
    const prevTotalDespesa = arredondar2(prevDespesas.reduce((s,r) => s + r.valor, 0));
    const prevGrande = arredondar2(saldoSeguinte + prevTotalReceita);
    const prevSaldoSeguinte = arredondar2(prevGrande - prevTotalDespesa);
    prevReceitas.forEach(r => { r.percentual = pct(r.valor, prevTotalReceita); });
    prevDespesas.forEach(d => { d.percentual = pct(d.valor, prevGrande); });
    return { ano, saldoAnterior, receitas, despesas, totalReceita, totalDespesa, grandeTotal, saldoSeguinte,
      percentualSaldoAnterior: pct(saldoAnterior, totalReceita),
      previsao: { saldoAnterior: saldoSeguinte, receitas: prevReceitas, despesas: prevDespesas,
        totalReceita: prevTotalReceita, totalDespesa: prevTotalDespesa, grandeTotal: prevGrande,
        saldoSeguinte: prevSaldoSeguinte, percentualSaldoAnterior: pct(saldoSeguinte, prevTotalReceita) } };
  }

  /* ---------- Balanco financeiro anual PNOB (modelo impresso) ----------
     Replica o Relatorio PNOB impresso para o balanco anual: movimento
     com % sobre o total da receita do periodo (receitas e despesas,
     como no modelo) + detalhamento das saidas por categoria em ordem
     alfabetica, com total por categoria. */
  function dadosBalancoPnob(rel, anoEscolhido, despesasDetalhadas) {
    const base = dadosPnob(rel, anoEscolhido);
    const pct = v => base.totalReceita ? v / base.totalReceita : 0;
    const receitas = base.receitas.map(r => ({ rotulo: r.rotulo, valor: r.valor, percentual: pct(r.valor) }));
    const despesas = base.despesas.map(d => ({ rotulo: d.rotulo, valor: d.valor, percentual: pct(d.valor) }));
    const doAno = (despesasDetalhadas || [])
      .filter(x => String(x.dataISO || dataParaISO(x.data)).startsWith(base.ano + '-'))
      .slice().sort((a,b) => String(a.dataISO || dataParaISO(a.data)).localeCompare(String(b.dataISO || dataParaISO(b.data))));
    const grupos = {};
    doAno.map(normalizarDespesaDetalhada).forEach(x => {
      const cat = x.categoria || 'Outras Despesas';
      if (!grupos[cat]) grupos[cat] = { categoria: cat, itens: [], total: 0 };
      grupos[cat].itens.push({ data: x.data || isoParaBR(x.dataISO), descricao: x.descricao || '', valor: arredondar2(x.valor) });
      grupos[cat].total = arredondar2(grupos[cat].total + (Number(x.valor) || 0));
    });
    const detalhamento = Object.values(grupos)
      .sort((a,b) => a.categoria.localeCompare(b.categoria, 'pt-BR'));
    return { ano: base.ano, saldoAnterior: base.saldoAnterior, receitas, despesas,
      totalReceita: base.totalReceita, totalDespesa: base.totalDespesa,
      grandeTotal: base.grandeTotal, saldoSeguinte: base.saldoSeguinte,
      percentualTotalDespesa: pct(base.totalDespesa), detalhamento,
      totalDetalhado: arredondar2(detalhamento.reduce((t,g) => t + g.total, 0)) };
  }
  /* ---------- Movimento no modelo impresso (PNOB anual / Conselho mês) ----------
     Mesmas categorias/ordem do modelo: receitas e despesas com % sobre o
     total da receita do periodo. mes=0 -> ano todo; mes 1-12 -> so o mes. */
  function dadosMovimentoModelo(rel, anoEscolhido, mesEscolhido) {
    const meses = normalizarMesesAbertura((((rel || {}).resumo || {}).meses || []).slice()
      .sort((a,b) => String(a.mes).localeCompare(String(b.mes))), ((rel || {}).resumo || {}).abertura2027);
    const anos = [...new Set(meses.map(m => Number(String(m.mes).slice(0,4))).filter(Boolean))];
    const ano = Number(anoEscolhido) || anos[anos.length-1] || new Date().getFullYear();
    const mes = Math.min(12, Math.max(0, Number(mesEscolhido) || 0));
    const inicio = mes ? ano + '-' + String(mes).padStart(2,'0') : ano + '-01';
    const sel = meses.filter(m => mes ? m.mes === inicio : String(m.mes).startsWith(ano + '-'));
    const somaCat = (campo, cat) => arredondar2(sel.reduce((t,m) => t + (Number((m[campo]||{})[cat]) || 0), 0));
    let saldoAnterior = arredondar2(meses.filter(m => String(m.mes) < inicio)
      .reduce((t,m) => t + (Number(m.abertura)||0) + (Number(m.entradas)||0) - (Number(m.saidas)||0), 0)
      + ((sel[0] || {}).abertura || 0));
    const receitas = PNOB_RECEITAS.map(([rotulo, cat]) => ({ rotulo, valor: cat ? somaCat('recCat', cat) : 0 }));
    const despesas = PNOB_DESPESAS.map(([rotulo, cat]) => ({ rotulo, valor: cat ? somaCat('desCat', cat) : 0 }));
    const totalReceita = arredondar2(receitas.reduce((t,r) => t + r.valor, 0));
    const totalDespesa = arredondar2(despesas.reduce((t,r) => t + r.valor, 0));
    const grandeTotal = arredondar2(saldoAnterior + totalReceita);
    const pct = v => totalReceita ? v / totalReceita : 0;
    receitas.forEach(r => { r.percentual = pct(r.valor); });
    despesas.forEach(d => { d.percentual = pct(d.valor); });
    return { ano, mes, saldoAnterior, receitas, despesas, totalReceita, totalDespesa,
      grandeTotal, saldoSeguinte: arredondar2(grandeTotal - totalDespesa),
      percentualTotalDespesa: pct(totalDespesa) };
  }
  const CATEGORIAS_DESPESA_CONHECIDAS = ['Causas Locais','Patrimônio','Sustento Pastoral','Verba Presbiterial','Outras Despesas','Ação Social','Evangelismo Local'];
  /* Backend antigo lia Despesas B=descrição/C=categoria; o uso real é
     B=categoria/C=descrição. Se vier trocado (categoria fora da lista e
     descrição sendo uma categoria conhecida), destroca na tela. */
  function normalizarDespesaDetalhada(x) {
    const o = { ...(x || {}) };
    const cat = String(o.categoria || '').trim(), desc = String(o.descricao || '').trim();
    if (!CATEGORIAS_DESPESA_CONHECIDAS.includes(cat) && CATEGORIAS_DESPESA_CONHECIDAS.includes(desc)) {
      o.categoria = desc; o.descricao = cat;
    }
    if (!o.categoria) o.categoria = 'Outras Despesas';
    return o;
  }
  function agruparSaidasModelo(itens) {
    const grupos = {};
    (itens || []).map(normalizarDespesaDetalhada).slice().sort((a,b) =>
      String(a.dataISO || dataParaISO(a.data)).localeCompare(String(b.dataISO || dataParaISO(b.data))))
      .forEach(x => {
        const cat = x.categoria || 'Outras Despesas';
        if (!grupos[cat]) grupos[cat] = { categoria: cat, itens: [], total: 0 };
        grupos[cat].itens.push({ data: x.data || isoParaBR(x.dataISO), descricao: x.descricao || '', valor: arredondar2(x.valor) });
        grupos[cat].total = arredondar2(grupos[cat].total + (Number(x.valor) || 0));
      });
    return Object.values(grupos).sort((a,b) => a.categoria.localeCompare(b.categoria, 'pt-BR'));
  }
  /* Conselho Fiscal no modelo impresso: balancete acumulado mes a mes ate
     o mes escolhido, acompanhamento de compromissos/despesas fixas/
     parcelamentos, movimento financeiro do mes e detalhamento das saidas
     do mes por categoria. Assinantes nomeados por Fredson (grafia do
     terceiro nome confirmado por Fredson em 25/12/2026: Ozenilde Sousa Rios). */
  const ASSINANTES_CONSELHO_FISCAL = {
    tesoureira: 'Jucirene Lopes da Silva Cunha',
    conselhoFiscal: ['Robério Evangelista', 'Izabel Mota', 'Ozenilde Sousa Rios']
  };
  function dadosConselhoFiscalModelo(rel, anoEscolhido, ateMesEscolhido, despesasDetalhadas, compromissos) {
    const bal = balanceteConselho((rel || {}).resumo, anoEscolhido, ateMesEscolhido);
    const ano = bal.ano, ateMes = bal.ateMes;
    const chaveFim = ano + '-' + String(ateMes).padStart(2,'0');
    const movimento = dadosMovimentoModelo(rel, ano, ateMes);
    /* Abertura 2027 já normalizada no balancete: saldo anterior do ano
       inclui o "Saldo 2026" e janeiro não o conta como entrada. */
    let linhas = bal.linhas.map(l => ({ ...l }));
    let saldoAnteriorAno = bal.saldoAnteriorAno;
    const norm = v => semAcento(v).replace(/[^a-z0-9]+/g, ' ').trim();
    const todas = (despesasDetalhadas || [])
      .filter(x => String(x.dataISO || dataParaISO(x.data)).slice(0,7) <= chaveFim)
      .slice().sort((a,b) => String(a.dataISO || dataParaISO(a.data)).localeCompare(String(b.dataISO || dataParaISO(b.data))));
    const doMes = todas.filter(x => String(x.dataISO || dataParaISO(x.data)).slice(0,7) === chaveFim);
    const corresponde = (comp, x) => {
      if (x.compromissoId != null && String(x.compromissoId) !== '' && comp.id != null)
        return String(x.compromissoId) === String(comp.id);
      const desc = ' ' + norm(x.descricao) + ' ';
      const alvos = [comp.nome, comp.base].map(norm).filter(t => t && t !== 'fixo mensal');
      return alvos.some(t => desc.includes(' ' + t) || desc.includes(t + ' ') || desc.trim() === t);
    };
    const ativos = (compromissos || []).filter(c =>
      c && c.ativo !== false && !/^(não|nao|inativo)$/i.test(String(c.ativo)));
    const parcelamentos = [], despesasFixas = [];
    ativos.forEach(c => {
      const nome = String(c.nome || '').trim(); if (!nome) return;
      const valor = arredondar2(c.valor);
      if (/parcel/i.test(String(c.tipo || ''))) {
        const parcelas = Math.max(1, Math.floor(Number(c.parcelas) || 1));
        const pagasItens = todas.filter(x => corresponde(c, x));
        const jaPago = arredondar2(pagasItens.reduce((t,x) => t + (Number(x.valor)||0), 0));
        const totalContratado = arredondar2(valor * parcelas);
        parcelamentos.push({ nome, plano: parcelas + 'x', valorParcela: valor, totalContratado,
          pagas: pagasItens.length, totalParcelas: parcelas, jaPago,
          saldoDevedor: arredondar2(totalContratado - jaPago),
          restam: Math.max(0, parcelas - pagasItens.length) });
      } else {
        const base = String(c.base || c.obs || '').trim() || 'Fixo Mensal';
        const pagoEfetivo = arredondar2(doMes.filter(x => corresponde({ ...c, base }, x))
          .reduce((t,x) => t + (Number(x.valor)||0), 0));
        despesasFixas.push({ nome, base, previsto: valor, pagoEfetivo,
          saldoPeriodo: arredondar2(valor - pagoEfetivo) });
      }
    });
    const detalhamento = agruparSaidasModelo(todas.filter(x => String(x.dataISO || dataParaISO(x.data)).slice(0,7) >= ano + '-01'));
    /* Categorias do movimento conferidas com o detalhamento real do
       período (cache de categorias pode estar velho/trocado). */
    const detalheMes = agruparSaidasModelo(doMes);
    if (detalheMes.length) {
      const porCat = {}; detalheMes.forEach(g => { porCat[g.categoria] = g.total; });
      movimento.despesas.forEach(d => { if (porCat[d.rotulo] != null) d.valor = porCat[d.rotulo]; });
      const somaDet = arredondar2(detalhamento.reduce((t,g) => t + g.total, 0));
      if (Math.abs(somaDet - movimento.totalDespesa) < 0.005 || ateMes > 1) {
        movimento.despesas.forEach(d => { d.percentual = movimento.totalReceita ? d.valor / movimento.totalReceita : 0; });
      }
    }
    return { ano, ateMes, nomeMes: NOMES_MESES[ateMes-1], chaveFim, saldoAnteriorAno,
      linhas, movimento, parcelamentos, despesasFixas,
      detalhamento,
      assinantes: ASSINANTES_CONSELHO_FISCAL };
  }
  /* ZIP "store" (sem compressao) + CRC32: reempacota o XLSX do modelo. */
  const CRC_TABELA = (() => { const t = []; for (let n=0;n<256;n++){let c=n;
    for(let k=0;k<8;k++) c = c & 1 ? 0xEDB88320 ^ (c>>>1) : c>>>1; t[n]=c>>>0;} return t; })();
  function crc32(bytes){ let c=0xFFFFFFFF; for (const b of bytes) c=CRC_TABELA[(c^b)&0xFF]^(c>>>8); return (c^0xFFFFFFFF)>>>0; }
  function zipStore(entradas) {
    const enc = new TextEncoder(); const partes=[]; const central=[]; let offset=0;
    for (const [nome, dados] of entradas) {
      const nomeB = enc.encode(nome); const crc = crc32(dados);
      const local = new DataView(new ArrayBuffer(30));
      local.setUint32(0,0x04034b50,true); local.setUint16(4,20,true); local.setUint16(6,0x0800,true);
      local.setUint32(14,crc,true); local.setUint32(18,dados.length,true); local.setUint32(22,dados.length,true);
      local.setUint16(26,nomeB.length,true);
      partes.push(new Uint8Array(local.buffer), nomeB, dados);
      const cen = new DataView(new ArrayBuffer(46));
      cen.setUint32(0,0x02014b50,true); cen.setUint16(4,20,true); cen.setUint16(6,20,true);
      cen.setUint16(8,0x0800,true); cen.setUint32(16,crc,true);
      cen.setUint32(20,dados.length,true); cen.setUint32(24,dados.length,true);
      cen.setUint16(28,nomeB.length,true); cen.setUint32(42,offset,true);
      central.push(new Uint8Array(cen.buffer), nomeB);
      offset += 30 + nomeB.length + dados.length;
    }
    const cenTam = central.reduce((s,p)=>s+p.length,0);
    const fim = new DataView(new ArrayBuffer(22));
    fim.setUint32(0,0x06054b50,true); fim.setUint16(8,entradas.size,true); fim.setUint16(10,entradas.size,true);
    fim.setUint32(12,cenTam,true); fim.setUint32(16,offset,true);
    const tudo=[...partes,...central,new Uint8Array(fim.buffer)];
    const out=new Uint8Array(tudo.reduce((s,p)=>s+p.length,0)); let p=0;
    for(const parte of tudo){ out.set(parte,p); p+=parte.length; }
    return out;
  }
  function patchCelulasXml(xml, valores) {
    let out = String(xml);
    for (const [ref, valor] of Object.entries(valores)) {
      const re = new RegExp('(<c\\s+r="' + ref + '"[^>]*?)(?:/>|>[\\s\\S]*?</c>)');
      if (!re.test(out)) throw new Error('Celula ' + ref + ' nao encontrada no modelo PNOB.');
      out = out.replace(re, (m, abertura) =>
        abertura.replace(/\s+t="[^"]*"/,'') + '><v>' + Number(valor).toFixed(2) + '</v></c>');
    }
    return out;
  }
  async function gerarXlsxPnob(modeloBytes, dados, inflar) {
    const entradas = await unzipEntradas(modeloBytes, inflar);
    const nomeAba = [...entradas.keys()].filter(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).sort()[0];
    if (!nomeAba) throw new Error('Modelo PNOB sem planilha.');
    const valores = { T3: dados.ano, J45: dados.saldoAnterior };
    dados.receitas.forEach((r,i) => { valores['J'+(47+i)] = r.valor; });
    dados.despesas.forEach((d,i) => { valores['J'+(59+i)] = d.valor; });
    const dec = new TextDecoder('utf-8'), enc = new TextEncoder();
    entradas.set(nomeAba, enc.encode(patchCelulasXml(dec.decode(entradas.get(nomeAba)), valores)));
    if (entradas.has('xl/calcChain.xml')) entradas.delete('xl/calcChain.xml');
    return zipStore(entradas);
  }
  const ROTULOS_DOCUMENTO = { 'extrato': 'Extrato bancário', 'recibo-criado': 'Recibo criado',
    'recibo-importado': 'Recibo importado', 'comprovante': 'Comprovante', 'nota': 'Nota' };
  const CATEGORIAS_DOCUMENTO = [
    { id: 'despesas', rotulo: 'Documentos de despesas' },
    { id: 'entradas', rotulo: 'Documentos de entradas' },
    { id: 'recibos', rotulo: 'Recibos' },
    { id: 'extratos', rotulo: 'Extratos bancários' }
  ];
  function categoriaDocumento(d) {
    if (CATEGORIAS_DOCUMENTO.some(c => c.id === (d && d.categoria))) return d.categoria;
    const tipo = String((d && (d.tipo || d.tipoDocumento)) || '');
    if (tipo === 'extrato') return 'extratos';
    if (tipo.startsWith('recibo')) return 'recibos';
    if (String((d && d.vinculoTipo) || '') === 'receita') return 'entradas';
    return 'despesas';
  }
  function filtrarDocumentos(documentos, filtros) {
    const f = filtros || {};
    const busca = semAcento(f.busca || '');
    const nomesMeses = ['janeiro','fevereiro','marco','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro'];
    return (documentos || []).filter(d => {
      if (f.mes && d.mesRef !== f.mes) return false;
      if (f.ano && String(d.mesRef || '').slice(0, 4) !== String(f.ano)) return false;
      if (f.mesNumero && String(d.mesRef || '').slice(5, 7) !== String(f.mesNumero)) return false;
      if (f.categoria && categoriaDocumento(d) !== f.categoria) return false;
      if (f.tipo && d.tipo !== f.tipo) return false;
      if (busca) {
        const nomeMes = nomesMeses[Number(String(d.mesRef || '').slice(5, 7)) - 1] || '';
        const alvo = semAcento([d.nome, d.descricao, ROTULOS_DOCUMENTO[d.tipo] || d.tipo,
          nomeMes, String(d.mesRef || '').slice(0, 4), d.mesRef,
          String(d.mesRef || '').slice(5, 7) + '/' + String(d.mesRef || '').slice(0, 4)].join(' '));
        if (!alvo.includes(busca)) return false;
      }
      return true;
    });
  }
  function mesRefPredominante(itens) {
    const contagem = {};
    (itens || []).forEach(x => { const m = String(x.data || '').slice(0, 7);
      if (/^\d{4}-\d{2}$/.test(m)) contagem[m] = (contagem[m] || 0) + 1; });
    return Object.keys(contagem).sort((a, b) => contagem[b] - contagem[a] || b.localeCompare(a))[0] || '';
  }
  function nomeArquivoDocumento(doc, indice) {
    const base = String((doc && doc.nome) || 'documento').replace(/[\\/:*?"<>|]/g, '-').trim() || 'documento';
    const prefixo = String((indice || 0) + 1).padStart(2, '0') + ' - ' +
      (ROTULOS_DOCUMENTO[doc && doc.tipo] || 'Documento') + ' - ';
    return (prefixo + base).slice(0, 160);
  }
  return { CATEGORIAS, esc, moedaReal, semAcento, parseValorBR, dataParaISO, isoParaBR, contaRapidaMes, nomeMesChave, selecionarPeriodoDashboard, resumoDashboard,
    ROTULOS_DOCUMENTO, CATEGORIAS_DOCUMENTO, categoriaDocumento, filtrarDocumentos, mesRefPredominante, nomeArquivoDocumento,
    tipoDaCategoriaRelatorio, selecionarMesesRelatorio, filtrarRelatorio, filtrarLancamentosRelatorio,
    dadosPnob, dadosBalancoPnob, dadosMovimentoModelo, dadosConselhoFiscalModelo, normalizarDespesaDetalhada, ASSINANTES_CONSELHO_FISCAL, resumoHistoricoMes, balanceteConselho, movimentoFinanceiro, crc32, zipStore, patchCelulasXml, gerarXlsxPnob,
    valorPorExtenso, sugerirCategoria, filtrarOpcoesBusca, sugerirMembro, vincularMembroDescricao, membroDaDescricao, classificarEntradaMembro, marcarDuplicidades, hashExtrato, linhasParaItensExtrato, textoPdfParaItens,
    unzipEntradas, parseSharedStrings, parsePlanilhaXml, lerXlsx,
    decodificarPdfString, decodificarPdfHex, extrairTextoConteudoPdf, extrairTextoPdf,
    MESES_HISTORICO, agregarHistorico, filtrarHistorico, SALDO_ABERTURA_2026, validarSaldoAbertura, normalizarMesesAbertura, saldoAnteriorInicio };
})();
if (typeof module !== 'undefined' && module.exports) module.exports = Puro;

/* ================= Parte 2: interface (só no navegador) ================= */
if (typeof document !== 'undefined') {
const { CATEGORIAS, esc, moedaReal, semAcento, parseValorBR, dataParaISO, isoParaBR,
  valorPorExtenso, filtrarOpcoesBusca, sugerirMembro, vincularMembroDescricao, membroDaDescricao, classificarEntradaMembro, marcarDuplicidades, hashExtrato, linhasParaItensExtrato, textoPdfParaItens, lerXlsx, extrairTextoPdf,
  MESES_HISTORICO, filtrarHistorico, SALDO_ABERTURA_2026, validarSaldoAbertura, normalizarMesesAbertura, saldoAnteriorInicio, contaRapidaMes, nomeMesChave, selecionarPeriodoDashboard, resumoDashboard,
  dadosPnob, dadosBalancoPnob, dadosMovimentoModelo, dadosConselhoFiscalModelo, resumoHistoricoMes, balanceteConselho, movimentoFinanceiro, gerarXlsxPnob, filtrarRelatorio, filtrarLancamentosRelatorio,
  ROTULOS_DOCUMENTO, CATEGORIAS_DOCUMENTO, categoriaDocumento, filtrarDocumentos, mesRefPredominante, nomeArquivoDocumento, zipStore } = Puro;
const $ = id => document.getElementById(id);
const NOMES_MESES_UI = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];
// Acesso salvo: guarda só o token revogável do aparelho, nunca a senha.
// Nenhum dado financeiro vai para cache/localStorage: só token, URL do
// backend e tema (como já era).
let acessoSalvo = null; try { acessoSalvo = JSON.parse(localStorage.getItem('tesouraria2-acesso-salvo') || 'null'); } catch (e) {}
let token = (acessoSalvo && acessoSalvo.token) || sessionStorage.getItem('tesouraria2-token') || '';
let papel = (acessoSalvo && acessoSalvo.papel) || sessionStorage.getItem('tesouraria2-papel') || '';
let nomeUsuario = (acessoSalvo && acessoSalvo.nome) || '';
function apagarAcessoSalvo() { localStorage.removeItem('tesouraria2-acesso-salvo'); sessionStorage.removeItem('tesouraria2-token'); sessionStorage.removeItem('tesouraria2-papel'); }
// Valores livres/visíveis ao abrir e entrar (inclusive acesso salvo).
// Só ocultam quando a pessoa toca no olho; sair/voltar não altera.
// Esta preferência NÃO é salva em nenhum armazenamento.
let valoresVisiveis = true;
let modoVisitante = false;
const ehVisitante = () => modoVisitante;
let dadosPainel = null, dadosRelatorios = null, dadosDizimos = null;
/* Abertura 2027 exata (lançamento "Saldo 2026"), buscada uma vez por
   carregamento; null = desconhecida (Conselho/falha) e vale a regra
   agregada. Guardada só em memória, como os demais dados. */
let abertura2027Conhecida = null;
async function buscarAbertura2027() {
  if (modoVisitante || ehConselho()) return null;
  if (abertura2027Conhecida !== null) return abertura2027Conhecida; // v45: 1x por sessão
  try {
    const d = await api('lancamentos', { tipo: 'receita', mes: '2027-01', busca: 'Saldo 2026', limite: 50 });
    const achado = ((d && d.itens) || []).find(x =>
      String(x.dataISO || '') === SALDO_ABERTURA_2026.dataISO &&
      semAcento(x.descricao).trim() === semAcento(SALDO_ABERTURA_2026.descricao));
    abertura2027Conhecida = achado ? Math.round((Number(achado.valor) || 0) * 100) / 100 : 0;
  } catch (e) { abertura2027Conhecida = null; }
  return abertura2027Conhecida;
}
/* Aplica a abertura ao resumo recebido: janeiro sem o Saldo 2026 nas
   entradas/categorias e resumo.abertura2027 para os cálculos puros. */
function normalizarResumoRecebido(dados) {
  if (!dados || !dados.resumo) return dados;
  dados.resumo.abertura2027 = abertura2027Conhecida;
  dados.resumo.meses = normalizarMesesAbertura(dados.resumo.meses || [], abertura2027Conhecida);
  const jan = dados.resumo.meses.find(m => m.mes === '2027-01');
  const abertura = jan ? Number(jan.abertura) || 0 : 0;
  if (abertura > 0) {
    const tirar = lista => (lista || []).forEach(x => {
      if (x.categoria === 'Outras Receitas' || x.categoria === 'Saldo anterior')
        x.total = Math.max(0, Math.round(((Number(x.total) || 0) - abertura) * 100) / 100);
    });
    tirar(dados.receitas);
    if (dados.graficos) tirar(dados.graficos.receitasCategoria);
  }
  return dados;
}
let dadosHistorico = null, origemHistorico = 'mais';
let dadosSaldoAbertura = null, enviandoSaldoAbertura = false;
let listaLancamentos = [], listaRecibos = [], listaMembros = [], listaCompromissos = [], listaLogs = [];
let tipoLancamento = 'receita', lancamentoPendente = null, enviandoLancamento = false;
let editandoLancamento = null, edicaoPendente = null;
let editandoReciboId = null, reciboImprimivel = null;
let editandoCompromissoId = null;
let itensImportacao = [], loteImportacao = '', arquivoImportacao = null;
const ehConselho = () => papel === 'conselho';
// Backend oficial já configurado: ninguém precisa colar URL na instalação.
// O campo de configuração continua apenas como troca opcional neste aparelho.
const BACKEND_PADRAO = 'https://script.google.com/macros/s/AKfycbxuXkZTjr3j2UBjs4VYQsOjXDEWqLawi7U2pegaiOxwp1uUae4DZVIzEAo-4jA9UxBL/exec';
const backend = () => (localStorage.getItem('tesouraria2-backend') || '').trim() || BACKEND_PADRAO;
const moeda = v => (valoresVisiveis && !modoVisitante) ? moedaReal(v) : 'R$ ••••';
const moedaAssinada = (tipo, v) => (valoresVisiveis && !modoVisitante) ? (tipo === 'despesa' ? '− ' : '+ ') + moedaReal(Math.abs(Number(v) || 0)) : 'R$ ••••';
const olhoAberto = '<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg>';
const olhoFechado = '<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9.9 4.6A10.8 10.8 0 0 1 12 4c6.5 0 10 8 10 8a18.5 18.5 0 0 1-2.2 3.1M6.6 6.6C3.8 8.4 2 12 2 12s3.5 8 10 8c1.5 0 2.9-.4 4.1-1"/><path d="M9.9 9.9a3 3 0 0 0 4.2 4.2"/><path d="m2 2 20 20"/></svg>';

/* ================= VISITANTE (somente conhecer) =================
   Sem senha, sem backend, sem dados reais e sem gravar nada. As telas
   são as mesmas, preenchidas só com rótulos genéricos de exemplo; todos
   os números ficam bloqueados/mascarados e toda ação de salvar, editar,
   excluir, importar, imprimir, baixar ou sincronizar é recusada. */
function visitanteEstadoInicial() {
  const dataExemplo = '••/••/••••';
  const lancamentos = [
    { tipo:'receita', id:1, data:dataExemplo, dataISO:'2027-01-03', descricao:'Membro de exemplo', categoria:'Dízimo', valor:1, usuario:'Visitante' },
    { tipo:'receita', id:2, data:dataExemplo, dataISO:'2027-01-04', descricao:'Oferta de exemplo', categoria:'Oferta', valor:1, usuario:'Visitante' },
    { tipo:'receita', id:3, data:dataExemplo, dataISO:'2027-01-05', descricao:'Oferta específica de exemplo', categoria:'Ofertas Específicas', valor:1, usuario:'Visitante' },
    { tipo:'receita', id:4, data:dataExemplo, dataISO:'2027-01-06', descricao:'Parceria de exemplo', categoria:'Parcerias', valor:1, usuario:'Visitante' },
    { tipo:'despesa', id:1, data:dataExemplo, dataISO:'2027-01-07', descricao:'Despesa de exemplo', categoria:'Causas Locais', valor:1, usuario:'Visitante' },
    { tipo:'despesa', id:2, data:dataExemplo, dataISO:'2027-01-08', descricao:'Patrimônio de exemplo', categoria:'Patrimônio', valor:1, usuario:'Visitante' },
    { tipo:'despesa', id:3, data:dataExemplo, dataISO:'2027-01-09', descricao:'Ação social de exemplo', categoria:'Ação Social', valor:1, usuario:'Visitante' }
  ];
  const historicoLinhas = [];
  const catsRec = ['Dízimo','Oferta','Ofertas Específicas','Parcerias'];
  const catsDes = ['Sustento Pastoral','Patrimônio','Causas Locais','Outras Despesas','Verba Presbiterial','Ação Social'];
  for (let mes = 1; mes <= 12; mes++) {
    catsRec.forEach(categoria => historicoLinhas.push({ mes, tipo:'receita', categoria, total:1 }));
    catsDes.forEach(categoria => historicoLinhas.push({ mes, tipo:'despesa', categoria, total:1 }));
  }
  return {
    lancamentos,
    membros: ['Membro de exemplo'],
    recibos: [{ id:1, data:dataExemplo, beneficiario:'Prestador de exemplo', enderecoDocumento:'Documento de exemplo',
      detalhe:'Serviço de exemplo', itens:[{descricao:'Serviço de exemplo', quantidade:1, precoUnitario:1, valor:1}],
      desconto:0, total:1, usuario:'Visitante' }],
    compromissos: [
      { id:1, nome:'Compromisso de exemplo', categoria:'Causas Locais', tipo:'Fixa', parcelas:1, valor:1, ativo:true, obs:'Exemplo', diaVencimento:10, lembreteAtivo:true, lembreteHora:'08:00', lembreteEmail:'' },
      { id:2, nome:'Parcelamento de exemplo', categoria:'Patrimônio', tipo:'Parcelada', parcelas:1, valor:1, ativo:true, obs:'Exemplo' }
    ],
    logs: [{ data:dataExemplo, usuario:'Visitante', acao:'Acesso de visitante', detalhes:'Somente conhecer o aplicativo.' }],
    documentos: [
      { id:1, tipo:'extrato', mesRef:'2027-01', dataRef:'', nome:'Extrato bancário de exemplo', mime:'application/pdf',
        driveId:'', url:'', vinculoTipo:'', vinculoId:'', origem:'visitante', tamanho:0, criadoEm:dataExemplo,
        usuario:'Visitante', status:'ativo', descricao:'Documento de exemplo', categoria:'extratos' },
      { id:2, tipo:'recibo-criado', mesRef:'2027-01', dataRef:'', nome:'Recibo de exemplo', mime:'',
        driveId:'', url:'', vinculoTipo:'recibo', vinculoId:'1', origem:'visitante', tamanho:0, criadoEm:dataExemplo,
        usuario:'Visitante', status:'ativo', descricao:'Recibo de exemplo', categoria:'recibos' },
      { id:3, tipo:'comprovante', mesRef:'2027-01', dataRef:'', nome:'Comprovante de exemplo', mime:'application/pdf',
        driveId:'', url:'', vinculoTipo:'', vinculoId:'', origem:'visitante', tamanho:0, criadoEm:dataExemplo,
        usuario:'Visitante', status:'ativo', descricao:'Documento de exemplo', categoria:'despesas' }
    ],
    historicoLinhas
  };
}
let visitante = visitanteEstadoInicial();
const visitanteSoma = lista => lista.reduce((s, x) => s + (Number(x.valor ?? x.total) || 0), 0);
function visitantePorCategoria(tipo) {
  const mapa = {};
  visitante.lancamentos.filter(x => x.tipo === tipo).forEach(x => { mapa[x.categoria] = (mapa[x.categoria] || 0) + x.valor; });
  return Object.keys(mapa).sort().map(categoria => ({ categoria, total: mapa[categoria] }));
}
function visitanteGraficos() {
  const rotulos = ['jan','fev','mar','abr','mai','jun','jul','ago','set','out','nov','dez'];
  return { meses: rotulos.map(rotulo => ({ rotulo, receitas:1, despesas:1 })),
    receitasCategoria: visitantePorCategoria('receita'), despesasCategoria: visitantePorCategoria('despesa') };
}
function visitanteResumo() {
  const rec = visitante.lancamentos.filter(x=>x.tipo==='receita');
  const des = visitante.lancamentos.filter(x=>x.tipo==='despesa');
  const entradas = visitanteSoma(rec), saidas = visitanteSoma(des);
  const recCat = Object.fromEntries(visitantePorCategoria('receita').map(x=>[x.categoria,x.total]));
  const desCat = Object.fromEntries(visitantePorCategoria('despesa').map(x=>[x.categoria,x.total]));
  const meses = Array.from({length:12}, (_,i) => ({
    mes:'2027-' + String(i+1).padStart(2,'0'), entradas, saidas,
    saldoMes:entradas-saidas, saldoAcumulado:(entradas-saidas)*(i+1), recCat, desCat
  }));
  return { saldoAnterior:0, entradasMes:entradas, saidasMes:saidas, saldoMes:entradas-saidas,
    saldoAtual:entradas-saidas, receitasTotal:entradas, despesasTotal:saidas,
    dizimosHoje:0, dizimosSemana:1, dizimosMes:1, meses };
}
const ACOES_VISITANTE = new Set(['sair','painel','relatorios','dizimos','lancar-opcoes','lancamentos',
  'documentos','recibos','membros','compromissos','logs','historico-2026','saldo-abertura-2026']);
async function apiVisitante(acao, extra = {}) {
  if (!ACOES_VISITANTE.has(acao) || (acao === 'saldo-abertura-2026' && extra.modo === 'confirmar'))
    throw new Error('Visitante: somente conhecer o aplicativo. Nenhum dado é gravado.');
  await new Promise(r => setTimeout(r, 60));
  const rec = visitante.lancamentos.filter(x => x.tipo === 'receita');
  const des = visitante.lancamentos.filter(x => x.tipo === 'despesa');
  switch (acao) {
    case 'sair': return { saiu:true };
    case 'painel': return { nome:'Visitante', receitas:visitantePorCategoria('receita'),
      despesas:visitantePorCategoria('despesa'), receitasTotal:visitanteSoma(rec), despesasTotal:visitanteSoma(des),
      saldo:visitanteSoma(rec)-visitanteSoma(des), receitasMes:visitanteSoma(rec), despesasMes:visitanteSoma(des),
      ultimos:[], escritaAtivada:false, ambiente:'visitante', graficos:visitanteGraficos(), resumo:visitanteResumo() };
    case 'relatorios': return { receitas:visitantePorCategoria('receita'), despesas:visitantePorCategoria('despesa'),
      despesasDetalhadas:des.map(x=>({data:x.data,dataISO:x.dataISO,descricao:x.descricao,categoria:x.categoria,valor:x.valor})),
      graficos:visitanteGraficos(), resumo:visitanteResumo() };
    case 'dizimos': return rec.filter(x=>x.categoria==='Dízimo')
      .map(x=>({data:x.data, descricao:x.descricao, valor:x.valor}));
    case 'lancar-opcoes': return { categorias:CATEGORIAS, membros:visitante.membros.slice(), escritaAtivada:false };
    case 'lancamentos': {
      let itens = visitante.lancamentos.slice().sort((a,b)=>b.dataISO.localeCompare(a.dataISO));
      if (extra.tipo) itens = itens.filter(x=>x.tipo===extra.tipo);
      if (extra.mes) itens = itens.filter(x=>String(x.dataISO||'').startsWith(extra.mes));
      if (extra.de) itens = itens.filter(x=>String(x.dataISO||'').slice(0,7)>=extra.de);
      if (extra.ate) itens = itens.filter(x=>String(x.dataISO||'').slice(0,7)<=extra.ate);
      if (extra.busca) { const b=semAcento(extra.busca);
        itens = itens.filter(x=>semAcento([x.descricao,x.categoria].join(' ')).includes(b)); }
      return { itens:JSON.parse(JSON.stringify(itens)), total:itens.length, deslocamento:0, temMais:false };
    }
    case 'documentos': {
      const itens = filtrarDocumentos(visitante.documentos, extra);
      return { itens:JSON.parse(JSON.stringify(itens)), total:itens.length, deslocamento:0, temMais:false,
        meses:[{mes:'2027-01', qtd:visitante.documentos.length}],
        categorias:CATEGORIAS_DOCUMENTO.map(c=>({categoria:c.id,
          qtd:visitante.documentos.filter(d=>categoriaDocumento(d)===c.id).length})) };
    }
    case 'recibos': return { itens:JSON.parse(JSON.stringify(visitante.recibos)) };
    case 'membros': return { membros:visitante.membros.slice() };
    case 'compromissos': return { itens:JSON.parse(JSON.stringify(visitante.compromissos)) };
    case 'logs': return { itens:JSON.parse(JSON.stringify(visitante.logs)) };
    case 'historico-2026': {
      const linhas = visitante.historicoLinhas;
      const entradas = visitanteSoma(linhas.filter(x=>x.tipo==='receita'));
      const saidas = visitanteSoma(linhas.filter(x=>x.tipo==='despesa'));
      const porCat = tipo => { const mapa={};
        linhas.filter(x=>x.tipo===tipo).forEach(x=>{ mapa[x.categoria]=(mapa[x.categoria]||0)+x.total; });
        return Object.keys(mapa).sort().map(categoria=>({categoria,total:mapa[categoria]})); };
      return { arquivado:true, aviso:'Visitante: números e dados bloqueados.',
        totais:{entradas,saidas,saldo:entradas-saidas},
        porCategoria:{entradas:porCat('receita'),saidas:porCat('despesa')},
        linhas:JSON.parse(JSON.stringify(linhas)) };
    }
    case 'saldo-abertura-2026':
      return { valorSugerido:0, data:'••/••/••••', categoria:'Outras Receitas', descricao:'Saldo do ano anterior',
        fonteHistorico:'visitante', escritaAtivada:false, ambiente:'visitante',
        aviso:'Visitante: números e dados bloqueados.', existente:null };
    default: throw new Error('Visitante: somente conhecer o aplicativo. Nenhum dado é gravado.');
  }
}
const mascararNumerosTexto = texto => String(texto).replace(/\d+(?:[.,/-]\d+)*/g, '••••');
function mascararNumerosVisitante() {
  if (!modoVisitante || typeof document === 'undefined') return;
  const raizes = [$('visitante-banner'), document.querySelector('main')].filter(Boolean);
  raizes.forEach(raiz => {
    const textos = [];
    const walker = document.createTreeWalker(raiz, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const no = walker.currentNode;
      const pai = no.parentElement;
      if (pai && !['SCRIPT','STYLE'].includes(pai.tagName) && /\d/.test(no.nodeValue)) textos.push(no);
    }
    textos.forEach(no => { no.nodeValue = mascararNumerosTexto(no.nodeValue); });
    raiz.querySelectorAll('input,textarea,select,button,[placeholder],[title],[aria-label]').forEach(el => {
      ['placeholder','title','aria-label'].forEach(attr => {
        if (el.hasAttribute && el.hasAttribute(attr)) el.setAttribute(attr, mascararNumerosTexto(el.getAttribute(attr)));
      });
      if (el.tagName === 'OPTION') el.textContent = mascararNumerosTexto(el.textContent);
      if (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA') {
        if (['number','date','month','datetime-local','time','file'].includes(el.type)) el.value = '';
        else if (/\d/.test(el.value || '')) el.value = mascararNumerosTexto(el.value);
        if (el.type === 'number') el.placeholder = '••••';
      }
    });
  });
}
function aplicarRestricoesVisitante() {
  if (!modoVisitante || typeof document === 'undefined') return;
  valoresVisiveis = false;
  document.body.classList.add('visitante');
  const bloqueados = [
    '[data-olho]','#lancar input','#lancar select','#lan-adicionar','#lan-salvar-todas','.lan-salvar-uma','.lan-remover',
    '#receita-form input','#receita-form select','#receita-form button',
    '#despesa-form input','#despesa-form select','#despesa-form button',
    '#importar input','#importar select','#imp-confirmar','#imp-todos','#imp-nenhum',
    '[data-hist-excluir]','[data-lanc-anexar]','[data-lanc-excluir]',
    '#lanc-editor input','#lanc-editor select','#lanc-editor button','#lanc-pdf',
    '#recibo-editor input','#recibo-editor select','#recibo-editor textarea','#recibo-editor button',
    '#recibo-imprimir','[data-rec-excluir]','#membro-form input','#membro-form button',
    '#comp-imprimir','#comp-notificacoes','#comp-lembretes-ativar','#comp-editor input','#comp-editor select','#comp-editor textarea','#comp-editor button',
    '[data-comp-excluir]','#rel-pdf','#sincronizar-ano','#sincronizar-ano-rel',
    '#doc-imprimir','#doc-baixar-zip','[data-doc-abrir]','[data-doc-imprimir-um]','[data-doc-baixar-um]',
    '.documentos-enviar input','.documentos-enviar select','.documentos-enviar button',
    '#saldo-form input','#saldo-form button','[data-atualizar-app]'
  ];
  document.querySelectorAll(bloqueados.join(',')).forEach(el => { el.disabled = true; });
  ['ed-cancelar','rec-cancelar','comp-cancelar','recibo-fechar'].forEach(id => { if ($(id)) $(id).disabled = false; });
  document.querySelectorAll('[data-olho]').forEach(el => {
    el.hidden = true; el.setAttribute('aria-label','Números bloqueados'); el.title = 'Números bloqueados';
  });
  if ($('mais-saldo-abertura')) $('mais-saldo-abertura').hidden = false;
  if ($('lancar-aviso')) { $('lancar-aviso').hidden = false;
    const avisoVisitante = 'Visitante: somente conhecer o aplicativo. Nenhum dado é gravado.';
    if ($('lancar-aviso').textContent !== avisoVisitante) $('lancar-aviso').textContent = avisoVisitante; }
  mascararNumerosVisitante();
}
let observadorVisitante = null;
function observarVisitante() {
  if (observadorVisitante || typeof MutationObserver === 'undefined') return;
  observadorVisitante = new MutationObserver(() => aplicarRestricoesVisitante());
  observadorVisitante.observe(document.body, { childList:true, subtree:true, characterData:true });
}
async function entrarVisitante() {
  modoVisitante = true; visitante = visitanteEstadoInicial();
  papel = 'visitante'; nomeUsuario = 'Visitante'; token = 'visitante';
  valoresVisiveis = false;
  $('visitante-banner').hidden = false;
  $('login-erro').textContent = '';
  dadosHistorico = null;
  observarVisitante();
  await carregar();
  aplicarRestricoesVisitante();
}

async function api(acao, extra = {}) {
  if (modoVisitante) return apiVisitante(acao, extra);
  if (!backend()) throw new Error('Configure a URL do backend na instalação.');
  let r;
  try {
    r = await fetch(backend(), { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ acao, token, ...extra }) });
  } catch (e) { throw new Error('Sem conexão com o servidor. Verifique a internet e tente de novo.'); }
  let j;
  try { j = await r.json(); } catch (e) { throw new Error('Resposta inesperada do servidor. Tente de novo.'); }
  if (!j.ok) throw new Error(j.erro || 'Erro no servidor.'); // inclui erros da trava de escrita
  return j.dados;
}
const TELAS = ['painel', 'receitas', 'despesas', 'recibos', 'lancar', 'relatorios', 'dizimos', 'mais', 'lancamentos', 'recibos', 'membros', 'compromissos', 'importar', 'logs', 'historico', 'saldo-abertura', 'usuarios'];
const TELAS_CONSELHO = ['relatorios', 'historico', 'mais']; // conselho: só relatórios (incl. Histórico 2026) + sair em Mais
let filtroTipoLancamentos = '';
function mostrar(tela) {
  if (tela === 'lancamentos') {
    filtroTipoLancamentos = ''; $('lanc-tipo').value = ''; $('lanc-titulo').textContent = 'Lançamentos';
  }
  if (ehConselho() && !TELAS_CONSELHO.includes(tela)) tela = 'relatorios';
  if (tela === 'saldo-abertura' && papel !== 'pastor' && !modoVisitante) tela = 'mais'; // abertura: pastor; visitante só conhece
  if (tela === 'usuarios' && papel !== 'pastor') tela = 'mais'; // administração: só pastor (visitante não)
  TELAS.forEach(t => { $(t).hidden = t !== tela; });
  document.querySelectorAll('.barra [data-tela]').forEach(b => {
    const ativa = b.dataset.tela === tela || (b.dataset.tela === 'painel' && ['lancar','lancamentos','membros','compromissos','importar','logs','historico','saldo-abertura','usuarios','mais','dizimos'].includes(tela));
    b.classList.toggle('ativo', ativa);
  });
  window.scrollTo({ top: 0 });
  // Carrega sob demanda (sempre fresco; nada financeiro em cache).
  if (tela === 'historico') carregarHistorico().catch(() => {}); // relatório: conselho também
  if ($('documentos-area')) $('documentos-area').hidden = ehConselho();
  if (!ehConselho()) {
    if (tela === 'lancamentos') carregarLancamentos().catch(() => {});
    if (tela === 'receitas') carregarHistoricoTipo('receita').catch(() => {});
    if (tela === 'despesas') { carregarHistoricoTipo('despesa').catch(() => {}); if (!listaCompromissos.length) carregarCompromissos().then(preencherCompromissosDespesa).catch(() => {}); else preencherCompromissosDespesa(); }
    if (tela === 'recibos') carregarRecibos().then(() => { if ($('recibo-editor').hidden) abrirEditorRecibo(null, true); }).catch(() => {});
    if (tela === 'membros') carregarMembros().catch(() => {});
    if (tela === 'compromissos') carregarCompromissos().then(() => { if ($('comp-editor').hidden) abrirEditorCompromisso(null, true); }).catch(() => {});
    if (tela === 'logs') carregarLogs().catch(() => {});
    if (tela === 'saldo-abertura') carregarSaldoAbertura().catch(() => {});
    if (tela === 'usuarios') carregarUsuarios().catch(() => {});
  }
  aplicarRestricoesVisitante();
}
/* Confirmação própria (modal), no lugar do confirm() do navegador. */
let resolverModal = null;
function confirmarAcao(titulo, texto, rotuloOk = 'Confirmar', perigo = false) {
  $('modal-titulo').textContent = titulo;
  $('modal-texto').textContent = texto;
  $('modal-ok').textContent = rotuloOk;
  $('modal-ok').classList.toggle('perigo', !!perigo);
  $('modal').hidden = false;
  $('modal-ok').focus();
  return new Promise(res => { resolverModal = res; });
}
function fecharModal(valor) { $('modal').hidden = true; if (resolverModal) { resolverModal(valor); resolverModal = null; } }
$('modal-ok').onclick = () => fecharModal(true);
$('modal-cancelar').onclick = () => fecharModal(false);
$('modal').addEventListener('click', ev => { if (ev.target === $('modal')) fecharModal(false); });
document.addEventListener('keydown', ev => { if (ev.key === 'Escape' && !$('modal').hidden) fecharModal(false); });

/* ---------------- Gráficos SVG (sem biblioteca) ---------------- */
const CORES_CATEGORIA = ['#00b894','#4361ee','#f5a623','#9b5de5','#e63b2e','#00b4d8','#f15bb5','#2ee6a8','#ff8a5c','#fee440'];
function graficoMesesSvg(graficos) {
  const meses = (graficos && graficos.meses) || [];
  if (!meses.length) return '<p class="muted">Sem dados para o gráfico.</p>';
  const W = 720, H = 260, base = 216, topo = 18, altMax = base - topo;
  const max = Math.max(1, ...meses.map(m => Math.max(Number(m.receitas) || 0, Number(m.despesas) || 0)));
  const passo = W / meses.length, larg = Math.min(22, passo / 3);
  let barras = '';
  meses.forEach((m, i) => {
    const cx = passo * i + passo / 2;
    // Oculto: barras neutras de mesma altura (não vazam proporção) + borrão.
    const hr = valoresVisiveis ? Math.max(2, (Number(m.receitas) || 0) / max * altMax) : altMax * 0.45;
    const hd = valoresVisiveis ? Math.max(2, (Number(m.despesas) || 0) / max * altMax) : altMax * 0.45;
    barras += '<g class="graf-mes" data-graf-mes="' + esc(m.mesChave || '') + '"><rect class="barra-rec" x="' + (cx - larg - 2).toFixed(1) + '" y="' + (base - hr).toFixed(1) + '" width="' + larg + '" height="' + hr.toFixed(1) + '" rx="4">' +
      (valoresVisiveis ? '<title>' + esc(m.rotulo) + ' · Receitas ' + esc(moedaReal(m.receitas)) + '</title>' : '') + '</rect>';
    barras += '<rect class="barra-des" x="' + (cx + 2).toFixed(1) + '" y="' + (base - hd).toFixed(1) + '" width="' + larg + '" height="' + hd.toFixed(1) + '" rx="4">' +
      (valoresVisiveis ? '<title>' + esc(m.rotulo) + ' · Despesas ' + esc(moedaReal(m.despesas)) + '</title>' : '') + '</rect>';
    barras += '<text class="graf-rotulo" x="' + cx.toFixed(1) + '" y="' + (base + 20) + '" text-anchor="middle">' + esc(m.rotulo) + '</text></g>';
  });
  return '<div class="graf-legenda"><span><i class="ponto-rec"></i>Receitas</span><span><i class="ponto-des"></i>Despesas</span>' +
    (valoresVisiveis ? '' : '<span class="muted">valores ocultos</span>') + '</div>' +
    '<svg class="graf-svg' + (valoresVisiveis ? '' : ' borrado') + '" viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Gráfico de barras de receitas e despesas por mês">' +
    '<defs><linearGradient id="gradRec" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#2ee6a8"/><stop offset="1" stop-color="#0e9f6e"/></linearGradient>' +
    '<linearGradient id="gradDes" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#ff8a5c"/><stop offset="1" stop-color="#e63b2e"/></linearGradient></defs>' +
    '<line class="graf-eixo" x1="0" y1="' + base + '" x2="' + W + '" y2="' + base + '"/>' + barras + '</svg>';
}
function graficoCategoriasSvg(titulo, itens, classe) {
  const lista = (itens || []).filter(x => Number(x.total) > 0).slice().sort((a, b) => b.total - a.total);
  if (!lista.length) return '';
  const max = Math.max(1, ...lista.map(x => Number(x.total) || 0));
  const totalCats = lista.reduce((s,x)=>s+(Number(x.total)||0),0);
  const linhas = lista.map((x, i) => {
    const pct = valoresVisiveis ? Math.max(2, (Number(x.total) || 0) / max * 100) : 45;
    const parte = valoresVisiveis && totalCats ? ' <small class="muted">' + Math.round(Number(x.total)/totalCats*100) + '%</small>' : '';
    const corCat = valoresVisiveis ? CORES_CATEGORIA[i % CORES_CATEGORIA.length] : '#9aa7b4';
    return '<div class="graf-cat"><span class="graf-cat-nome"><i class="graf-cat-ponto" style="background:' + corCat + '"></i>' + esc(x.categoria) + '</span>' +
      '<span class="graf-cat-trilho"><span class="graf-cat-barra ' + classe + (valoresVisiveis ? '' : ' borrado') + '" style="width:' + pct.toFixed(1) + '%;background:linear-gradient(90deg,' + corCat + 'bb,' + corCat + ')"></span></span>' +
      '<b>' + moeda(x.total) + parte + '</b></div>';
  }).join('');
  return '<h4>' + esc(titulo) + '</h4>' + linhas;
}
function graficosHtml(graficos) {
  if (!graficos) return '';
  return graficoCategoriasSvg('Receitas por categoria', graficos.receitasCategoria, 'barra-rec') +
    graficoCategoriasSvg('Despesas por categoria', graficos.despesasCategoria, 'barra-des');
}


/* Dashboard interativo: período e visualização escolhidos (só preferência
   de tela no aparelho, nenhum dado financeiro). */
let saldoPeriodoInicio = 'ano'; // padrão: ano vigente
let origemImportar = 'receitas';
function graficoLinhaSaldoSvg(mesesSel) {
  const meses = mesesSel || [];
  if (!meses.length) return '<p class="muted">Sem dados para o gráfico.</p>';
  const W = 720, H = 260, base = 216, topo = 24;
  const valores = meses.map(m => Number(m.saldoAcumulado) || 0);
  const min = Math.min(0, ...valores), max = Math.max(1, ...valores);
  const y = v => valoresVisiveis ? base - ((v - min) / (max - min || 1)) * (base - topo) : (base + topo) / 2;
  const passo = meses.length > 1 ? (W - 80) / (meses.length - 1) : 0;
  const x = i => meses.length > 1 ? 40 + passo * i : W / 2;
  const pontos = meses.map((m,i)=>x(i).toFixed(1)+','+y(valores[i]).toFixed(1)).join(' ');
  const nomesCurtos = ['jan','fev','mar','abr','mai','jun','jul','ago','set','out','nov','dez'];
  let extras = '';
  meses.forEach((m,i)=>{
    extras += '<circle class="graf-ponto" cx="'+x(i).toFixed(1)+'" cy="'+y(valores[i]).toFixed(1)+'" r="6">' +
      (valoresVisiveis ? '<title>'+esc(nomeMesChave(m.mes))+' · Saldo acumulado '+esc(moedaReal(m.saldoAcumulado))+'</title>' : '') + '</circle>' +
      '<text class="graf-rotulo" x="'+x(i).toFixed(1)+'" y="'+(base+20)+'" text-anchor="middle">'+esc(nomesCurtos[Number(m.mes.slice(5,7))-1]+'/'+m.mes.slice(2,4))+'</text>';
  });
  const area = meses.length > 1 ? '<polygon class="graf-area" points="40,'+base+' '+pontos+' '+(40+passo*(meses.length-1)).toFixed(1)+','+base+'"/>' : '';
  return '<div class="graf-legenda"><span><i class="ponto-saldo"></i>Saldo acumulado</span>' +
    (valoresVisiveis ? '' : '<span class="muted">valores ocultos</span>') + '</div>' +
    '<svg class="graf-svg'+(valoresVisiveis?'':' borrado')+'" viewBox="0 0 '+W+' '+H+'" role="img" aria-label="Linha do saldo acumulado por mês">' +
    '<defs><linearGradient id="gradSaldo" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#4361ee"/><stop offset=".55" stop-color="#9b5de5"/><stop offset="1" stop-color="#f15bb5"/></linearGradient>' +
    '<linearGradient id="gradArea" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#9b5de5" stop-opacity=".45"/><stop offset="1" stop-color="#4361ee" stop-opacity=".04"/></linearGradient></defs>' +
    '<line class="graf-eixo" x1="0" y1="'+base+'" x2="'+W+'" y2="'+base+'"/>' + area +
    (meses.length > 1 ? '<polyline class="graf-linha" points="'+pontos+'"/>' : '') + extras + '</svg>';
}
const CORES_ROSCA = ['#00b894','#4361ee','#f5a623','#9b5de5','#e63b2e','#00b4d8','#f15bb5','#2ee6a8','#ff8a5c','#fee440'];
function graficoRoscaSvg(titulo, itens) {
  const lista = (itens||[]).filter(x=>Number(x.total)>0).slice().sort((a,b)=>b.total-a.total);
  const total = lista.reduce((s,x)=>s+Number(x.total),0);
  if (!lista.length || !total) return '';
  const R = 80, C = 2 * Math.PI * R;
  let acumulado = 0, fatias = '', legenda = '';
  lista.forEach((x,i)=>{
    const frac = valoresVisiveis ? Number(x.total)/total : 1/lista.length;
    const cor = valoresVisiveis ? CORES_ROSCA[i % CORES_ROSCA.length] : '#9aa7b4';
    fatias += '<circle class="rosca-fatia" cx="110" cy="110" r="'+R+'" stroke="'+cor+'" stroke-dasharray="'+(frac*C).toFixed(1)+' '+C.toFixed(1)+'" stroke-dashoffset="'+(C*0.25-acumulado*C).toFixed(1)+'">' +
      (valoresVisiveis ? '<title>'+esc(x.categoria)+' · '+esc(moedaReal(x.total))+' ('+Math.round(frac*100)+'%)</title>' : '') + '</circle>';
    acumulado += frac;
    legenda += '<li><i style="background:'+cor+'"></i><span>'+esc(x.categoria)+'</span><b>'+moeda(x.total)+'</b><small class="muted">'+(valoresVisiveis?Math.round(Number(x.total)/total*100)+'%':'••%')+'</small></li>';
  });
  return '<div class="rosca-bloco"><h4>'+esc(titulo)+'</h4><div class="rosca-wrap">' +
    '<svg class="rosca-svg'+(valoresVisiveis?'':' borrado')+'" viewBox="0 0 220 220" role="img" aria-label="'+esc(titulo)+'">' + fatias +
    '<text class="rosca-total" x="110" y="106" text-anchor="middle">'+esc(moeda(total))+'</text>' +
    '<text class="rosca-rotulo" x="110" y="130" text-anchor="middle">total</text></svg>' +
    '<ul class="rosca-legenda">'+legenda+'</ul></div></div>';
}
function textoVariacao(v) {
  if (v === null || v === undefined || !valoresVisiveis) return '';
  const seta = v > 0 ? '▲' : (v < 0 ? '▼' : '■');
  return seta + ' ' + Math.abs(v).toLocaleString('pt-BR') + '% vs. período anterior';
}

/* Filtro de Relatórios lido da tela (topo da tela Relatórios). */
function filtrosRelatorioTela() {
  const periodo = $('rel-filtro-periodo') ? $('rel-filtro-periodo').value : 'ano';
  return { periodo,
    ano: $('rel-ano') ? $('rel-ano').value : '',
    mes: $('rel-mes') ? $('rel-mes').value : '',
    de: $('rel-de') ? $('rel-de').value : '',
    ate: $('rel-ate') ? $('rel-ate').value : '',
    tipo: $('rel-filtro-tipo') ? $('rel-filtro-tipo').value : '',
    categoria: $('rel-filtro-categoria') ? $('rel-filtro-categoria').value : '',
    busca: presbFiltro.busca || '', dataInicial: presbFiltro.dataInicial || '', dataFinal: presbFiltro.dataFinal || '' };
}
function relatorioFiltrado() {
  return filtrarRelatorio(dadosRelatorios || {}, filtrosRelatorioTela());
}
function sincronizarCamposFiltroRelatorio(mesesRel) {
  const periodo = $('rel-filtro-periodo') ? $('rel-filtro-periodo').value : 'ano';
  const mostrar = (id, sim) => { const el = $(id); if (el) el.hidden = !sim; };
  mostrar('rel-campo-ano', periodo === 'ano');
  mostrar('rel-campo-mes', periodo === 'mes');
  mostrar('rel-campo-de', periodo === 'personalizado');
  mostrar('rel-campo-ate', periodo === 'personalizado');
  const anos = [...new Set((mesesRel || []).map(m => String(m.mes).slice(0,4)).filter(Boolean))];
  const selAno = $('rel-ano');
  if (selAno) {
    const escolhido = selAno.value && anos.includes(selAno.value) ? selAno.value : (anos[anos.length-1] || '');
    selAno.innerHTML = anos.map(a => '<option value="'+esc(a)+'"'+(a===escolhido?' selected':'')+'>'+esc(a)+'</option>').join('');
  }
  const selMes = $('rel-mes');
  if (selMes) {
    const escolhido = selMes.value && mesesRel.some(m=>m.mes===selMes.value) ? selMes.value : (mesesRel.length ? mesesRel[mesesRel.length-1].mes : '');
    selMes.innerHTML = mesesRel.map(m=>'<option value="'+esc(m.mes)+'"'+(m.mes===escolhido?' selected':'')+'>'+esc(nomeMesChave(m.mes))+'</option>').join('');
  }
  if (mesesRel && mesesRel.length) {
    const de = $('rel-de'), ate = $('rel-ate');
    if (de && !de.value) de.value = mesesRel[0].mes;
    if (ate && !ate.value) ate.value = mesesRel[mesesRel.length-1].mes;
    if (de) { de.min = mesesRel[0].mes; de.max = mesesRel[mesesRel.length-1].mes; }
    if (ate) { ate.min = mesesRel[0].mes; ate.max = mesesRel[mesesRel.length-1].mes; }
  }
}
['rel-filtro-periodo','rel-ano','rel-mes','rel-de','rel-ate','rel-filtro-tipo','rel-filtro-categoria']
  .forEach(id => { const el = $(id); if (el) el.onchange = () => {
    renderizar();
  }; });
if ($('rel-formato-pnob')) $('rel-formato-pnob').onchange = () => renderizar();
if ($('rel-filtro-limpar')) $('rel-filtro-limpar').onclick = () => {
  $('rel-filtro-periodo').value = 'ano';
  $('rel-filtro-tipo').value = '';
  $('rel-filtro-categoria').value = '';
  objetivoRelatorio = 'igreja';
  presbFiltro = {};
  ['presb-data-inicial','presb-data-final','presb-contribuinte'].forEach(id=>{ if($(id)) $(id).value=''; });
  if ($('presb-categoria')) $('presb-categoria').value='';
  if ($('presb-resultado')) $('presb-resultado').innerHTML='';
  renderizar();
};
/* Relatórios: três pílulas — Presbitério (anual), Conselho Fiscal
   (mês ou ano) e Conselho da Igreja (filtro completo). */
let objetivoRelatorio = 'pnob';
let presbFiltro = {};
const ROTULOS_OBJETIVO_RELATORIO = { pnob:'Presbitério (PNOB)', conselho:'Conselho Fiscal', igreja:'Conselho da Igreja' };
document.querySelectorAll('[data-rel-objetivo]').forEach(b => b.onclick = () => {
  objetivoRelatorio = b.dataset.relObjetivo;
  renderizar();
});
document.querySelectorAll('[data-saldo-periodo]').forEach(b => b.onclick = () => {
  saldoPeriodoInicio = b.dataset.saldoPeriodo;
  renderizar();
});
document.querySelectorAll('[data-importar-origem]').forEach(b => b.onclick = () => {
  origemImportar = b.dataset.importarOrigem;
  mostrar('importar');
});
if ($('importar-voltar')) $('importar-voltar').onclick = () => mostrar(origemImportar || 'receitas');

/* ---------------- Renderização geral ---------------- */
function renderizar() {
  document.querySelectorAll('[data-olho]').forEach(b => {
    b.setAttribute('aria-pressed', String(valoresVisiveis));
    b.setAttribute('aria-label', modoVisitante ? 'Números bloqueados' : (valoresVisiveis ? 'Ocultar valores' : 'Mostrar valores'));
    b.title = modoVisitante ? 'Números bloqueados' : (valoresVisiveis ? 'Ocultar valores' : 'Mostrar valores');
    b.querySelector('span').innerHTML = valoresVisiveis ? olhoAberto : olhoFechado;
  });
  const p = dadosPainel;
  if (p && !ehConselho()) {
    if ($('cache-info') && p.cache) $('cache-info').textContent = 'Cálculos guardados' + (p.cache.atualizadoEm ? ' · atualizados em ' + new Date(p.cache.atualizadoEm).toLocaleString('pt-BR') : '') + (p.cache.fonte === 'cache' ? ' · leitura rápida, sem recalcular o ano' : '');
    const mesesP = normalizarMesesAbertura(((p.resumo && p.resumo.meses) || []).slice().sort((a,b)=>String(a.mes).localeCompare(String(b.mes))), p.resumo && p.resumo.abertura2027);
    const hoje = new Date();
    const chaveVigente = hoje.getFullYear() + '-' + String(hoje.getMonth()+1).padStart(2,'0');
    const anoVigente = mesesP.some(m=>m.mes.startsWith(hoje.getFullYear()+'-')) ? String(hoje.getFullYear())
      : (mesesP.length ? mesesP[mesesP.length-1].mes.slice(0,4) : String(hoje.getFullYear()));
    const mesVigente = mesesP.some(m=>m.mes===chaveVigente) ? chaveVigente
      : (mesesP.length ? mesesP[mesesP.length-1].mes : chaveVigente);
    const sel = saldoPeriodoInicio === 'mes'
      ? mesesP.filter(m=>m.mes===mesVigente)
      : mesesP.filter(m=>m.mes.startsWith(anoVigente+'-'));
    const idxInicio = sel.length ? mesesP.indexOf(sel[0]) : mesesP.length;
    const saldoAnterior = saldoAnteriorInicio(mesesP, idxInicio);
    const entradas = sel.reduce((t,m)=>t+(Number(m.entradas)||0),0);
    const saidas = sel.reduce((t,m)=>t+(Number(m.saidas)||0),0);
    const saldo = saldoAnterior + entradas - saidas;
    const rotuloPeriodo = saldoPeriodoInicio === 'mes' ? nomeMesChave(mesVigente) : anoVigente;
    document.querySelectorAll('[data-saldo-periodo]').forEach(b=>b.classList.toggle('ativo',b.dataset.saldoPeriodo===saldoPeriodoInicio));
    if ($('saldo-periodo-rotulo')) $('saldo-periodo-rotulo').textContent = rotuloPeriodo;
    $('saldo').textContent = moeda(saldo);
    if ($('saldo-anterior-rotulo')) $('saldo-anterior-rotulo').textContent =
      saldoPeriodoInicio === 'mes' ? 'Saldo do mês anterior' : 'Saldo do ano anterior';
    if ($('saldo-anterior')) $('saldo-anterior').textContent = moeda(saldoAnterior);
    if ($('saldo-entradas')) $('saldo-entradas').textContent = moeda(entradas);
    if ($('saldo-saidas')) $('saldo-saidas').textContent = moeda(saidas);
    if ($('inicio-graficos-periodo')) $('inicio-graficos-periodo').textContent = rotuloPeriodo + ' · por categoria';
    const somaCats = campo => { const mapa={}; sel.forEach(m=>Object.entries(m[campo]||{}).forEach(([c,v])=>{mapa[c]=Math.round(((mapa[c]||0)+v)*100)/100;}));
      return Object.keys(mapa).sort().map(categoria=>({categoria,total:mapa[categoria]})); };
    const catsSel = sel.some(m=>m.recCat || m.desCat)
      ? { receitasCategoria: somaCats('recCat'), despesasCategoria: somaCats('desCat') } : p.graficos;
    if (saldoPeriodoInicio === 'ano' && sel.length > 1) {
      const nomesCurtos = ['jan','fev','mar','abr','mai','jun','jul','ago','set','out','nov','dez'];
      $('painel-grafico-meses').innerHTML = graficoMesesSvg({ meses: sel.map(m=>({
        mesChave:m.mes, rotulo:nomesCurtos[Number(m.mes.slice(5,7))-1]+'/'+m.mes.slice(2,4),
        receitas:m.entradas, despesas:m.saidas })) });
    } else {
      $('painel-grafico-meses').innerHTML = '';
    }
    $('painel-grafico-categorias').innerHTML =
      '<div class="inicio-categorias">' + (graficosHtml(catsSel) || '<p class="muted">Sem dados por categoria neste período.</p>') + '</div>';
  }
  const rel = dadosRelatorios;
  if (rel) {
    if ($('rel-cache-info') && rel.cache) $('rel-cache-info').textContent = 'Cálculos guardados' + (rel.cache.atualizadoEm ? ' · atualizados em ' + new Date(rel.cache.atualizadoEm).toLocaleString('pt-BR') : '');
    const rr = rel.resumo || {};
    const mesesRel = (rr.meses || []).slice().sort((a,b)=>String(a.mes).localeCompare(String(b.mes)));
    sincronizarCamposFiltroRelatorio(mesesRel);
    const f = relatorioFiltrado();
    document.querySelectorAll('[data-rel-objetivo]').forEach(b=>b.classList.toggle('ativo',b.dataset.relObjetivo===objetivoRelatorio));
    if ($('presbiterio-area')) $('presbiterio-area').hidden = objetivoRelatorio !== 'pnob';
    if ($('conselho-fiscal-area')) $('conselho-fiscal-area').hidden = objetivoRelatorio !== 'conselho';
    if ($('conselho-igreja-area')) $('conselho-igreja-area').hidden = objetivoRelatorio !== 'igreja';
    if ($('rel-objetivo-resumo')) $('rel-objetivo-resumo').textContent =
      objetivoRelatorio === 'pnob' ? 'Presbitério (PNOB) · balanço financeiro anual no modelo impresso, formulário CSM-IPB ou XLSX oficial.' :
      objetivoRelatorio === 'conselho' ? 'Conselho Fiscal · balancete acumulado até o mês escolhido, compromissos, movimento do mês e detalhamento das saídas.' :
      'Conselho da Igreja · ' + f.rotuloFiltro + '.';
    if ($('rel-formato-pnob-campo')) $('rel-formato-pnob-campo').hidden = objetivoRelatorio !== 'pnob';
    if ($('rel-pdf')) $('rel-pdf').textContent = objetivoRelatorio === 'conselho'
      ? 'Imprimir Relatório do Conselho Fiscal'
      : objetivoRelatorio === 'pnob' && $('rel-formato-pnob') && $('rel-formato-pnob').value === 'xlsx'
      ? 'Baixar XLSX no modelo oficial' : 'Imprimir / salvar PDF';
    if ($('rel-filtro-resumo')) $('rel-filtro-resumo').textContent = f.conflito
      ? 'Filtro sem resultado: a categoria escolhida não é desse tipo. Troque o tipo ou a categoria.'
      : 'Mostrando: ' + f.rotuloFiltro + ' · Entradas ' + moeda(f.entradas) + ' · Saídas ' + moeda(f.saidas) + ' · Saldo do filtro ' + moeda(f.saldoFiltro) + '.';
    const tabela = (titulo, itens) => '<div class="rel-tabela-bloco"><h3>' + titulo + '</h3><table><thead><tr><th>Categoria</th><th>Total</th></tr></thead><tbody>' +
      ((itens || []).map(x => '<tr><td>' + esc(x.categoria) + '</td><td><b>' + moeda(x.total) + '</b></td></tr>').join('') ||
       '<tr><td colspan="2">Sem valores neste filtro.</td></tr>') + '</tbody></table></div>';
    $('rel-conteudo').innerHTML =
      (f.querReceita ? tabela('Entradas por categoria', f.receitas) : '') +
      (f.querDespesa ? tabela('Saídas por categoria', f.despesas) : '') ||
      '<p class="muted">Sem valores neste filtro.</p>';
    const contaMes = (f.periodo === 'mes' && !f.tipo && !f.categoria)
      ? contaRapidaMes(rr, $('rel-mes') ? $('rel-mes').value : '') : null;
    $('rel-conta-rapida').innerHTML = contaMes
      ? '<strong>Conta rápida — ' + esc(contaMes.nomeMes) + '</strong><br>Saldo de ' + esc(contaMes.nomeMesAnterior) + ' <strong>' + moeda(contaMes.saldoAnterior) + '</strong> + Entradas de ' + esc(contaMes.nomeMes) + ' <strong>' + moeda(contaMes.entradas) + '</strong> − Saídas de ' + esc(contaMes.nomeMes) + ' <strong>' + moeda(contaMes.saidas) + '</strong> = Saldo atual <strong>' + moeda(contaMes.saldoAtual) + '</strong>'
      : '<strong>Conta do filtro — ' + esc(f.rotuloFiltro) + '</strong><br>Entradas <strong>' + moeda(f.entradas) + '</strong> − Saídas <strong>' + moeda(f.saidas) + '</strong> = Saldo do filtro <strong>' + moeda(f.saldoFiltro) + '</strong>';
    $('rel-resumo').innerHTML = '<h3>Resumo do filtro</h3><dl class="resumo-dl">' +
      '<dt>Período</dt><dd>' + esc(f.rotulo) + '</dd>' +
      '<dt>Entradas no filtro</dt><dd>' + moeda(f.entradas) + '</dd>' +
      '<dt>Saídas no filtro</dt><dd>' + moeda(f.saidas) + '</dd>' +
      '<dt>Saldo do filtro</dt><dd><strong>' + moeda(f.saldoFiltro) + '</strong></dd>' +
      '<dt>Saldo da conta antes do período</dt><dd>' + moeda(f.saldoAnteriorPeriodo) + '</dd>' +
      '<dt>Saldo da conta no fim do período</dt><dd><strong>' + moeda(f.saldoFinalConta) + '</strong></dd></dl>' +
      '<h3>Mês a mês no filtro</h3><div class="tabela-wrap"><table><thead><tr><th>Mês</th><th>Entradas</th><th>Saídas</th><th>Saldo do mês</th><th>Acumulado do filtro</th></tr></thead><tbody>' +
      (f.meses.map(m => '<tr><td>' + esc(nomeMesChave(m.mes)) + '</td><td>' + moeda(m.entradas) + '</td><td>' + moeda(m.saidas) + '</td><td>' + moeda(m.saldoMes) + '</td><td><b>' + moeda(m.acumuladoFiltro) + '</b></td></tr>').join('') ||
       '<tr><td colspan="5">Sem meses neste filtro.</td></tr>') +
      '</tbody></table></div>';
  }
  if (rel) renderizarAreasRelatorio();
  if (!ehConselho() && dadosDizimos) {
    $('diz-lista').innerHTML = dadosDizimos.map(x => '<li><span>' + esc(x.data) + ' · ' + esc(x.descricao) + '</span><b>' + moeda(x.valor) + '</b></li>').join('') || '<li>Sem dízimos.</li>';
  }
  renderizarLancamentos(); renderizarRecibos(); renderizarCompromissos();
  renderizarHistorico(); renderizarSaldoAbertura();
  aplicarRestricoesVisitante();
}
/* FIN34: erro num bloco da renderização nunca deixa a tela vazia —
   a tela é mostrada antes e a falha vira aviso, não página em branco. */
function renderizarSeguro() {
  try { renderizar(); }
  catch (e) {
    try { console.error('renderizar', e); } catch (err) {}
    const aviso = $('aviso');
    if (aviso) { aviso.hidden = false; aviso.textContent = 'Algo não carregou nesta tela. Toque em Início ou feche e abra o aplicativo.'; }
  }
}
// Somente o clique/toque no olho alterna mostrar/ocultar os valores.
document.querySelectorAll('[data-olho]').forEach(b => b.onclick = () => { if (modoVisitante) return; valoresVisiveis = !valoresVisiveis; renderizar(); });
document.querySelectorAll('.barra [data-tela]').forEach(b => b.onclick = () => mostrar(b.dataset.tela));
document.querySelectorAll('[data-atalho]').forEach(b => b.onclick = () => mostrar(b.dataset.atalho));
document.querySelectorAll('[data-abrir-historico]').forEach(b => b.onclick = () => {
  origemHistorico = b.dataset.abrirHistorico || 'mais';
  mostrar('historico');
});
document.querySelectorAll('[data-voltar-mais]').forEach(b => b.onclick = () => mostrar('mais'));
$('tema').onclick = () => { const e = document.documentElement.dataset.tema !== 'escuro'; document.documentElement.dataset.tema = e ? 'escuro' : ''; localStorage.setItem('tesouraria2-tema', e ? 'escuro' : 'claro'); };
// Login limpo (atualização 38): sem configuração/informações na tela.
// O backend oficial já vem embutido; uma URL alternativa antiga deste
// aparelho continua valendo, mas não é exibida nem editável no login.


/* Cache de cálculos no aparelho (memória): painel/relatórios ficam
   guardados; lançar ajusta os totais na hora, sem pedir recálculo ao
   servidor. "Sincronizar ano todo" força o recálculo completo. */
let cacheCalculosEm = 0;
function aplicarDeltaLocal(tipo, dataISO, categoria, valorDelta) {
  const hoje = new Date();
  const chaveAtual = hoje.getFullYear() + '-' + String(hoje.getMonth() + 1).padStart(2, '0');
  const chave = String(dataISO || '').slice(0, 7);
  const sinal = tipo === 'despesa' ? -1 : 1;
  [dadosPainel, dadosRelatorios].forEach(d => {
    if (!d || !d.resumo) return;
    const r = d.resumo;
    if (tipo === 'receita') r.receitasTotal = Math.round((r.receitasTotal + valorDelta) * 100) / 100;
    else r.despesasTotal = Math.round((r.despesasTotal + valorDelta) * 100) / 100;
    if (chave < chaveAtual) r.saldoAnterior = Math.round((r.saldoAnterior + sinal * valorDelta) * 100) / 100;
    if (chave === chaveAtual) {
      if (tipo === 'receita') r.entradasMes = Math.round((r.entradasMes + valorDelta) * 100) / 100;
      else r.saidasMes = Math.round((r.saidasMes + valorDelta) * 100) / 100;
      r.saldoMes = Math.round((r.entradasMes - r.saidasMes) * 100) / 100;
      if (tipo === 'receita' && categoria === 'Dízimo') {
        r.dizimosMes = Math.round((r.dizimosMes + valorDelta) * 100) / 100;
        if (dataISO === hoje.toISOString().slice(0, 10)) r.dizimosHoje = Math.round((r.dizimosHoje + valorDelta) * 100) / 100;
      }
    }
    r.saldoAtual = Math.round((r.saldoAnterior + r.entradasMes - r.saidasMes) * 100) / 100;
    const m = (r.meses || []).find(x => x.mes === chave);
    if (m) {
      if (tipo === 'receita') m.entradas = Math.round((m.entradas + valorDelta) * 100) / 100;
      else m.saidas = Math.round((m.saidas + valorDelta) * 100) / 100;
      m.saldoMes = Math.round((m.entradas - m.saidas) * 100) / 100;
    }
    let acc = 0; (r.meses || []).forEach(x => { acc = Math.round((acc + (Number(x.abertura)||0) + x.saldoMes) * 100) / 100; x.saldoAcumulado = acc; });
  });
  if (dadosPainel) {
    dadosPainel.saldo = dadosPainel.resumo.saldoAtual;
    dadosPainel.receitasTotal = dadosPainel.resumo.receitasTotal;
    dadosPainel.despesasTotal = dadosPainel.resumo.despesasTotal;
    dadosPainel.receitasMes = dadosPainel.resumo.entradasMes;
    dadosPainel.despesasMes = dadosPainel.resumo.saidasMes;
  }
  cacheCalculosEm = Date.now();
  renderizar();
}
/* v45 agilidade: depois de salvar, a tela libera na hora (totais já
   ajustados localmente) e a conferência com o servidor roda em segundo
   plano, agrupando salvamentos seguidos numa atualização só. */
let timerAtualizacaoFundo = null, tiposAtualizacaoFundo = new Set();
function agendarAtualizacaoFundo(tipo) {
  if (tipo) tiposAtualizacaoFundo.add(tipo);
  clearTimeout(timerAtualizacaoFundo);
  timerAtualizacaoFundo = setTimeout(async () => {
    const tipos = [...tiposAtualizacaoFundo]; tiposAtualizacaoFundo.clear();
    await atualizarPainelRelatorios(true).catch(() => {});
    for (const t of tipos) await carregarHistoricoTipo(t).catch(() => {});
  }, 1200);
}
async function sincronizarAnoTodo() {
  if (modoVisitante) { mostrarToast('Visitante: somente conhecer o aplicativo.'); return; }
  const botoes = [$('sincronizar-ano'), $('sincronizar-ano-rel')].filter(Boolean);
  const caixa = $('sincronizar-progresso'), barra = $('sincronizar-barra'), status = $('sincronizar-status');
  botoes.forEach(b => { b.disabled = true; b.textContent = 'Sincronizando…'; });
  if (caixa) caixa.hidden = false;
  let pct = 8;
  if (barra) barra.style.width = pct + '%';
  if (status) status.textContent = 'Recalculando todos os meses a partir dos lançamentos…';
  const timer = setInterval(() => { pct = Math.min(92, pct + 7); if (barra) barra.style.width = pct + '%'; }, 350);
  try {
    const d = await api('sincronizar-ano');
    clearInterval(timer);
    if (barra) barra.style.width = '100%';
    await atualizarPainelRelatorios(true);
    const msg = '✓ Sincronizado: ' + (d.lancamentos ?? 0) + ' lançamento(s) em ' + (d.meses ?? 0) +
      ' mês(es)' + (d.duracaoMs != null ? ' em ' + Math.max(1, Math.round(d.duracaoMs / 100) / 10) + 's' : '') + '. Cálculos guardados.';
    if (status) status.textContent = msg;
    mostrarToast(msg);
  } catch (e) {
    clearInterval(timer);
    if (status) status.textContent = 'Não sincronizou: ' + e.message;
  } finally {
    botoes.forEach(b => { b.disabled = false; b.textContent = '↻ Sincronizar ano todo'; });
    setTimeout(() => { if (caixa) caixa.hidden = true; if (barra) barra.style.width = '0'; }, 900);
  }
}

async function atualizarPainelRelatorios(forcar) {
  if (!forcar && dadosPainel && Date.now() - cacheCalculosEm < 60000) { renderizar(); return; }
  if (ehConselho()) { dadosRelatorios = normalizarResumoRecebido(await api('relatorios')); }
  else {
    dadosPainel = await api('painel');
    await buscarAbertura2027(); normalizarResumoRecebido(dadosPainel);
    // Painel já traz categorias/gráficos/resumo: sem segunda chamada.
    dadosRelatorios = { receitas: dadosPainel.receitas, despesas: dadosPainel.despesas,
      graficos: dadosPainel.graficos, resumo: dadosPainel.resumo, cache: dadosPainel.cache };
  }
  cacheCalculosEm = Date.now();
  renderizar();
}
if ($('sincronizar-ano')) $('sincronizar-ano').onclick = sincronizarAnoTodo;
if ($('sincronizar-ano-rel')) $('sincronizar-ano-rel').onclick = sincronizarAnoTodo;
async function carregar() {
  valoresVisiveis = !modoVisitante; // usuário real vê; visitante nunca vê números
  if (ehConselho()) {
    // Conselho: nem pede painel/dízimos/etc. Só relatórios.
    dadosRelatorios = normalizarResumoRecebido(await api('relatorios'));
    document.body.classList.remove('na-tela-login');
    $('login').hidden = true;
    $('quem').textContent = nomeUsuario || 'Conselho IPVP';
    $('mais-quem').textContent = (nomeUsuario || 'Conselho IPVP') + ' · somente relatórios';
    $('mais-atalhos').hidden = true; $('mais-conselho').hidden = false;
    $('mais-saldo-abertura').hidden = true; // abertura: só pastor (histórico continua visível)
    if ($('mais-usuarios')) $('mais-usuarios').hidden = true; // administração: só pastor
    ['nav-painel','nav-receitas','nav-despesas','nav-recibos'].forEach(id => { $(id).hidden = true; }); $('nav-relatorios').hidden = false; if ($('sair-relatorios')) $('sair-relatorios').hidden = false;
    document.querySelector('.barra').classList.add('barra-conselho');
    mostrar('relatorios'); renderizarSeguro(); mostrarNovidadesAtualizacao();
    return;
  }
  const p = await api('painel');
  await buscarAbertura2027(); normalizarResumoRecebido(p);
  dadosPainel = p; nomeUsuario = p.nome || nomeUsuario;
  document.body.classList.remove('na-tela-login');
  $('login').hidden = true;
  $('quem').textContent = p.nome;
  $('mais-quem').textContent = modoVisitante ? 'Visitante · somente conhecer o aplicativo' : p.nome + ' · pode lançar (escrita ' + (p.escritaAtivada ? 'ativada' : 'desativada nesta fase') + ')';
  $('mais-atalhos').hidden = false; $('mais-conselho').hidden = true;
  $('mais-saldo-abertura').hidden = papel !== 'pastor' && !modoVisitante; // pastor usa; visitante só conhece
  if ($('mais-usuarios')) $('mais-usuarios').hidden = papel !== 'pastor' || modoVisitante; // administração: só pastor
  if ($('mais-backup')) { $('mais-backup').hidden = papel !== 'pastor' || modoVisitante; if (!$('mais-backup').hidden) carregarBackupStatus(); }
  ['nav-painel','nav-receitas','nav-despesas','nav-recibos'].forEach(id => { $(id).hidden = false; }); $('nav-relatorios').hidden = false; if ($('sair-relatorios')) $('sair-relatorios').hidden = true;
  document.querySelector('.barra').classList.remove('barra-conselho');
  $('lancar-aviso').hidden = !modoVisitante && !!p.escritaAtivada;
  mostrar('painel'); renderizarSeguro();
  dadosRelatorios = { receitas: p.receitas, despesas: p.despesas, graficos: p.graficos, resumo: p.resumo, cache: p.cache };
  cacheCalculosEm = Date.now(); renderizarSeguro();
  await Promise.all([
    api('lancar-opcoes').then(op => preencherMembros(op.membros || [])).catch(() => {}),
    api('dizimos').then(d => { dadosDizimos = d; renderizarSeguro(); }).catch(() => {})
  ]);
  const qtdRec = Number(p.recuperacoesPendentes) || 0;
  if ($('recuperacoes-alerta')) {
    $('recuperacoes-alerta').hidden = !(papel === 'pastor' && !modoVisitante && qtdRec > 0);
    if (qtdRec > 0) $('recuperacoes-alerta-texto').textContent =
      qtdRec + ' pedido(s) aguardando sua análise. A senha não foi trocada automaticamente.';
  }
  mostrarNovidadesAtualizacao();
  if (!modoVisitante) carregarCompromissos().catch(() => {}); // faixa de pagamento amanhã no Painel
}
/* Mostrar/ocultar senha (atualização 41): botão de olho em todo campo
   de senha. Começa oculto; tocar mostra só enquanto a pessoa confere. */
function instalarMostrarSenha() {
  document.querySelectorAll('input[type="password"]').forEach(campo => {
    if (campo.dataset.mostrarSenhaInstalado) return;
    campo.dataset.mostrarSenhaInstalado = '1';
    const caixa = document.createElement('span');
    caixa.className = 'campo-senha';
    campo.parentNode.insertBefore(caixa, campo);
    caixa.appendChild(campo);
    const botao = document.createElement('button');
    botao.type = 'button'; botao.className = 'mostrar-senha';
    botao.textContent = 'Mostrar';
    botao.setAttribute('aria-label', 'Mostrar senha');
    botao.setAttribute('aria-pressed', 'false');
    botao.onclick = () => {
      const mostrar = campo.type === 'password';
      campo.type = mostrar ? 'text' : 'password';
      botao.textContent = mostrar ? 'Ocultar' : 'Mostrar';
      botao.setAttribute('aria-label', mostrar ? 'Ocultar senha' : 'Mostrar senha');
      botao.setAttribute('aria-pressed', mostrar ? 'true' : 'false');
      campo.focus();
    };
    caixa.appendChild(botao);
  });
}
instalarMostrarSenha();
$('login-form').onsubmit = async ev => {
  ev.preventDefault();
  $('login-erro').textContent = '';
  valoresVisiveis = true;
  const usuario = $('usuario').value.trim().toLowerCase();
  const salvar = $('salvar-senha').checked;
  try {
    const d = await api('login', { usuario, senha: $('senha').value, salvar });
    token = d.token; papel = d.papel; nomeUsuario = d.nome || '';
    apagarAcessoSalvo();
    if (salvar) localStorage.setItem('tesouraria2-acesso-salvo', JSON.stringify({ token, papel, usuario, nome: nomeUsuario }));
    else { sessionStorage.setItem('tesouraria2-token', token); sessionStorage.setItem('tesouraria2-papel', papel); }
    $('senha').value = ''; await carregar();
  } catch (e) { $('login-erro').textContent = e.message; }
};
$('entrar-visitante').onclick = () => entrarVisitante().catch(e => { $('login-erro').textContent = e.message; });
/* Recuperação de senha: registra o pedido para o pastor analisar.
   Não troca a senha automaticamente. */
if ($('esqueci-senha')) $('esqueci-senha').onclick = () => {
  $('login-form').hidden = true; $('esqueci-senha').hidden = true;
  $('entrar-visitante').hidden = true; $('login-erro').textContent = '';
  $('recuperacao-status').textContent = '';
  $('recuperacao-usuario').value = $('usuario').value.trim().toLowerCase();
  $('recuperacao-form').hidden = false; $('recuperacao-usuario').focus();
};
if ($('recuperacao-voltar')) $('recuperacao-voltar').onclick = () => {
  $('recuperacao-form').hidden = true; $('recuperacao-codigo-form').hidden = true; $('login-form').hidden = false;
  $('esqueci-senha').hidden = false; $('entrar-visitante').hidden = false;
  $('recuperacao-status').textContent = '';
};
if ($('recuperacao-form')) $('recuperacao-form').onsubmit = async ev => {
  ev.preventDefault();
  const usuario = $('recuperacao-usuario').value.trim().toLowerCase();
  if (!usuario) return;
  $('recuperacao-enviar').disabled = true; $('recuperacao-status').textContent = 'Registrando o pedido…';
  try {
    const d = await api('recuperacao-senha-solicitar',
      { usuario, contato: $('recuperacao-contato').value.trim() });
    $('recuperacao-status').textContent = (d && d.mensagem) ||
      'Pedido registrado. Em breve você receberá uma nova senha, após a análise do administrador.';
    $('recuperacao-form').hidden = true;
    $('usuario').value = usuario;
    if (d && d.etapa === 'codigo') {
      $('recuperacao-codigo-form').hidden = false;
      $('recuperacao-codigo').focus();
    } else {
      $('login-form').hidden = false;
      $('esqueci-senha').hidden = false; $('entrar-visitante').hidden = false;
    }
  } catch (e) { $('recuperacao-status').textContent = e.message; }
  finally { $('recuperacao-enviar').disabled = false; }
};
if ($('recuperacao-codigo-voltar')) $('recuperacao-codigo-voltar').onclick = () => {
  $('recuperacao-codigo-form').hidden = true; $('login-form').hidden = false;
  $('esqueci-senha').hidden = false; $('entrar-visitante').hidden = false;
  $('recuperacao-status').textContent = '';
};
if ($('recuperacao-codigo-form')) $('recuperacao-codigo-form').onsubmit = async ev => {
  ev.preventDefault();
  const usuario = $('recuperacao-usuario').value.trim().toLowerCase();
  const senhaNova = $('recuperacao-nova-senha').value;
  if (senhaNova !== $('recuperacao-nova-senha2').value) {
    $('recuperacao-status').textContent = 'As senhas novas não conferem. Digite a mesma senha nos dois campos.';
    return;
  }
  $('recuperacao-redefinir').disabled = true;
  $('recuperacao-status').textContent = 'Conferindo o código…';
  try {
    const d = await api('recuperacao-pastor-redefinir',
      { usuario, codigo: $('recuperacao-codigo').value.trim(), senhaNova });
    $('recuperacao-status').textContent = (d && d.mensagem) ||
      'Senha do pastor redefinida. Entre com a nova senha.';
    $('recuperacao-codigo-form').hidden = true; $('login-form').hidden = false;
    $('esqueci-senha').hidden = false; $('entrar-visitante').hidden = false;
    $('usuario').value = usuario; $('senha').value = '';
    $('recuperacao-codigo').value = ''; $('recuperacao-nova-senha').value = '';
    $('recuperacao-nova-senha2').value = ''; $('senha').focus();
  } catch (e) { $('recuperacao-status').textContent = e.message; }
  finally { $('recuperacao-redefinir').disabled = false; }
};
/* Sair rápido pelo topo (atualização 40): mesmo caminho do botão em
   Mais e do Conselho em Relatórios — revoga o acesso salvo e volta
   para a tela de login. */
async function sairDoAplicativo() {
  try { await api('sair'); } catch (e) {} // revoga o acesso salvo no servidor
  if (!modoVisitante) apagarAcessoSalvo(); token = ''; papel = ''; location.reload();
}
if ($('sair-relatorios')) $('sair-relatorios').onclick = sairDoAplicativo;
if ($('topo-sair')) $('topo-sair').onclick = sairDoAplicativo;
$('sair').onclick = sairDoAplicativo;

/* Compartilhar o aplicativo (atualização 40): manda só o link público
   do app — nenhum número, dado ou senha vai junto. Quem receber pode
   entrar como visitante para conhecer, sem ver dados. */
const LINK_APLICATIVO_TESOURARIA = 'https://financeiro-ipvp.vercel.app';
async function compartilharAplicativo() {
  const texto = 'Tesouraria IPVP 2.0 — aplicativo da Tesouraria da Igreja ' +
    'Presbiteriana em Várzea do Poço. Quem não tem usuário pode entrar ' +
    'como visitante para conhecer, sem ver números ou dados.';
  if (navigator.share) {
    try {
      await navigator.share({ title: 'Tesouraria IPVP 2.0', text: texto, url: LINK_APLICATIVO_TESOURARIA });
      return;
    } catch (e) {
      if (e && e.name === 'AbortError') return; // pessoa desistiu de compartilhar
      // Sem compartilhamento nativo neste aparelho: cai para copiar o link.
    }
  }
  const completo = texto + '\n\n' + LINK_APLICATIVO_TESOURARIA;
  try {
    await navigator.clipboard.writeText(completo);
    mostrarToast('Link copiado. Cole onde quiser compartilhar.');
  } catch (e) {
    const area = document.createElement('textarea');
    area.value = completo; area.setAttribute('readonly', '');
    area.style.position = 'fixed'; area.style.opacity = '0';
    document.body.appendChild(area); area.select();
    let copiou = false;
    try { copiou = document.execCommand('copy'); } catch (err) {}
    area.remove();
    mostrarToast(copiou ? 'Link copiado. Cole onde quiser compartilhar.'
      : 'Link do aplicativo: ' + LINK_APLICATIVO_TESOURARIA);
  }
}
if ($('topo-compartilhar')) $('topo-compartilhar').onclick = compartilharAplicativo;
if ($('mais-compartilhar')) $('mais-compartilhar').onclick = compartilharAplicativo;

/* ---------------- Comprovante (foto/PDF -> base64) ---------------- */
function lerArquivoBase64(arquivo) {
  return new Promise((res, rej) => {
    if (arquivo.size > 10 * 1024 * 1024) { rej(new Error('Arquivo maior que 10 MB. Envie uma foto menor ou um PDF mais leve.')); return; }
    const leitor = new FileReader();
    leitor.onload = () => res(String(leitor.result).split(',')[1] || '');
    leitor.onerror = () => rej(new Error('Não consegui ler o arquivo escolhido.'));
    leitor.readAsDataURL(arquivo);
  });
}
async function enviarComprovante(arquivo, extra = {}) {
  const base64 = await lerArquivoBase64(arquivo);
  if (!extra.categoria && extra.tipo) extra.categoria = extra.tipo === 'receita' ? 'entradas' : 'despesas';
  const d = await api('comprovante-upload', { nome: arquivo.name, mime: arquivo.type || 'application/octet-stream', base64, ...extra });
  if (!d || !d.url) throw new Error('O servidor não devolveu o endereço do comprovante.');
  return d.url;
}

/* ---------------- Lançar rápido: várias linhas, salva na hora ----------------
   Sem tela de confirmação: tocou Salvar, a linha entra na lista na hora
   (otimista) e grava em segundo plano; confirmação clara ao concluir,
   com Editar/Excluir/Desfazer nos recém-lançados. */
let tipoLote = 'receita';
let recentes = []; // {tipo,id,dataISO,descricao,categoria,valor,estado}
const novaChave = () => (crypto.randomUUID ? crypto.randomUUID() : 'lan-' + Date.now() + '-' + Math.random().toString(16).slice(2));
function opcoesMembros(selecionado) {
  return '<option value="">Selecione o membro</option>' + listaMembros.map(m =>
    '<option' + (m === selecionado ? ' selected' : '') + '>' + esc(m) + '</option>').join('');
}
function linhaLancamentoHtml() {
  const cats = CATEGORIAS[tipoLote].map(c => '<option>' + esc(c) + '</option>').join('')
    + (tipoLote === 'receita' ? '<option value="__saldo_anterior__">Saldo anterior</option>' : '');
  return '<div class="lan-linha cartao-mini">' +
    '<div class="lan-linha-topo"><strong class="lan-linha-titulo">' + (tipoLote === 'receita' ? 'Entrada' : 'Saída') + '</strong>' +
    '<button type="button" class="botao-mini perigo-texto lan-remover">Remover</button></div>' +
    '<div class="form-grade">' +
    '<label>Categoria <select class="lan-cat">' + cats + '</select></label>' +
    '<label class="lan-membro-campo" hidden>Membro (dízimo) <select class="lan-membro">' + opcoesMembros('') + '</select></label>' +
    '<label>Valor (R$) <input class="lan-valor" type="number" inputmode="decimal" min="0.01" step="0.01" placeholder="0,00"></label>' +
    '<label class="largo">Descrição <input class="lan-desc" maxlength="160" placeholder="' +
      (tipoLote === 'receita' ? 'Ex.: nome do membro, oferta do culto' : 'Ex.: energia elétrica, material') + '"></label>' +
    '</div>' +
    '<button type="button" class="primario lan-salvar-uma">Salvar esta linha</button>' +
    '<p class="lan-linha-status" role="status"></p></div>';
}
function atualizarLinha(linha) {
  if (tipoLote === 'receita' && linha.querySelector('.lan-cat').value === '__saldo_anterior__') {
    if (!linha.querySelector('.lan-desc').value) linha.querySelector('.lan-desc').value = SALDO_ABERTURA_2026.descricao;
    $('lan-data-geral').value = SALDO_ABERTURA_2026.dataISO;
  }
  const dizimo = tipoLote === 'receita' && linha.querySelector('.lan-cat').value === 'Dízimo';
  linha.querySelector('.lan-membro-campo').hidden = !dizimo;
  atualizarTotalLote();
}
function adicionarLinha(focar) {
  const div = document.createElement('div');
  div.innerHTML = linhaLancamentoHtml();
  const linha = div.firstElementChild;
  $('lan-linhas').appendChild(linha);
  linha.querySelector('.lan-cat').onchange = () => atualizarLinha(linha);
  linha.querySelector('.lan-membro').onchange = ev => {
    if (ev.target.value && !linha.querySelector('.lan-desc').value) linha.querySelector('.lan-desc').value = ev.target.value;
  };
  linha.querySelector('.lan-valor').addEventListener('input', atualizarTotalLote);
  linha.querySelector('.lan-remover').onclick = () => { linha.remove(); if (!$('lan-linhas').children.length) adicionarLinha(false); atualizarTotalLote(); };
  linha.querySelector('.lan-salvar-uma').onclick = () => salvarLinhas([linha]);
  atualizarLinha(linha);
  if (focar) linha.querySelector('.lan-valor').focus();
  return linha;
}
function lerLinha(linha) {
  const categoria = linha.querySelector('.lan-cat').value;
  const membro = linha.querySelector('.lan-membro-campo').hidden ? '' : linha.querySelector('.lan-membro').value;
  const valor = Math.round((Number(linha.querySelector('.lan-valor').value) || 0) * 100) / 100;
  let descricao = linha.querySelector('.lan-desc').value.trim();
  if (!descricao && membro) descricao = membro;
  if (!descricao && categoria === 'Oferta') descricao = 'Oferta';
  return { tipo: tipoLote, data: $('lan-data-geral').value, categoria, membro, descricao, valor, chave: novaChave() };
}
function atualizarTotalLote() {
  const linhas = [...$('lan-linhas').children];
  const total = linhas.reduce((s, l) => s + (Number(l.querySelector('.lan-valor').value) || 0), 0);
  $('lan-total').textContent = linhas.length + ' linha(s) · Total ' + moeda(total) +
    ' · Salve uma por uma ou todas juntas.';
  $('lan-salvar-todas').textContent = 'Salvar todas (' + linhas.length + ')';
}
function mostrarToast(texto) {
  const t = $('toast'); t.textContent = texto; t.hidden = false;
  clearTimeout(mostrarToast._timer);
  mostrarToast._timer = setTimeout(() => { t.hidden = true; }, 4200);
}
function renderizarRecentes() {
  $('lan-recentes').innerHTML = recentes.map((x, i) =>
    '<li><div class="item-texto"><span>' + esc(isoParaBR(x.dataISO)) + ' · ' + esc(x.descricao) + '</span>' +
    '<small class="muted">' + (x.tipo === 'despesa' ? 'Saída' : 'Entrada') + ' · ' + esc(x.categoria) + ' · ' +
    (x.estado === 'gravando' ? 'gravando…' : x.estado === 'erro' ? 'não gravou — tente de novo' : '✓ gravado') + '</small></div>' +
    '<b class="' + (x.tipo === 'despesa' ? 'valor-des' : 'valor-rec') + '">' + moedaAssinada(x.tipo, x.valor) + '</b>' +
    '<div class="item-acoes">' +
    (x.estado === 'gravado' ? '<button type="button" class="botao-mini" data-rec-editar="' + i + '">Editar</button>' +
      '<button type="button" class="botao-mini perigo-texto" data-rec-excluir="' + i + '">Excluir / desfazer</button>' : '') +
    (x.estado === 'erro' ? '<button type="button" class="botao-mini" data-rec-repetir="' + i + '">Tentar de novo</button>' : '') +
    '</div></li>').join('') || '<li>Nada lançado ainda nesta sessão.</li>';
  $('lan-recentes').querySelectorAll('[data-rec-editar]').forEach(b => b.onclick = () => {
    mostrar(recentes[Number(b.dataset.recEditar)].tipo === 'receita' ? 'receitas' : 'despesas');
  });
  $('lan-recentes').querySelectorAll('[data-rec-excluir]').forEach(b => b.onclick = async () => {
    const x = recentes[Number(b.dataset.recExcluir)];
    await excluirLancamento(x, true);
    recentes = recentes.filter(y => y !== x); renderizarRecentes();
  });
  $('lan-recentes').querySelectorAll('[data-rec-repetir]').forEach(b => b.onclick = () => {
    const x = recentes[Number(b.dataset.recRepetir)];
    gravarRecentes([x]);
  });
}
async function gravarRecentes(itens) {
  itens.forEach(x => { x.estado = 'gravando'; });
  renderizarRecentes();
  try {
    const d = itens.length === 1
      ? { gravados: 1, resultados: [{ indice: 0, ok: true, ...(await api('lancar', { lancamento: itens[0].payload })) }] }
      : await api('lancar-lote', { lancamentos: itens.map(x => x.payload) });
    (d.resultados || []).forEach(r => {
      const x = itens[r.indice]; if (!x) return;
      if (r.ok) { x.estado = 'gravado'; x.id = r.id; }
      else { x.estado = 'erro'; x.erro = r.erro; }
    });
    const ok = itens.filter(x => x.estado === 'gravado').length;
    if (ok) mostrarToast('✓ ' + ok + ' lançamento(s) gravado(s) de verdade.');
    $('lan-resultado').textContent = ok
      ? '✓ Gravado: ' + itens.filter(x => x.estado === 'gravado').map(x => x.descricao + ' ' + moeda(x.valor)).join(' · ')
      : 'Não gravou: ' + (itens[0].erro || 'erro no servidor.');
    renderizarRecentes();
    // Instantâneo: ajusta só os totais guardados, sem recálculo no servidor.
    itens.filter(x => x.estado === 'gravado').forEach(x => aplicarDeltaLocal(x.tipo, x.dataISO, x.categoria, x.valor));
    if (dadosDizimos) itens.filter(x => x.estado === 'gravado' && x.categoria === 'Dízimo')
      .forEach(x => dadosDizimos.unshift({ data: isoParaBR(x.dataISO), descricao: x.descricao, valor: x.valor }));
  } catch (e) {
    // Backend antigo sem lancar-lote: cai para um a um (mesmas chaves).
    if (itens.length > 1 && /desconhecida/i.test(e.message)) {
      for (const x of itens) await gravarRecentes([x]);
      return;
    }
    itens.forEach(x => { x.estado = 'erro'; x.erro = e.message; });
    $('lan-resultado').textContent = 'Não gravou: ' + e.message;
    renderizarRecentes();
  }
}
async function salvarSaldoAnteriorLinha(linha, p) {
  const status = linha.querySelector('.lan-linha-status');
  if (modoVisitante) { status.textContent = 'Visitante: somente conhecer o aplicativo. Nenhum dado é gravado.'; return false; }
  if (papel !== 'pastor') { status.textContent = 'O saldo anterior (abertura) só o pastor lança.'; return false; }
  const ok = await confirmarAcao('Confirmar o saldo anterior?',
    'Lançar ' + moedaReal(p.valor) + ' em ' + SALDO_ABERTURA_2026.data + ' como abertura ("' +
    SALDO_ABERTURA_2026.descricao + '"). Nos relatórios entra como saldo anterior, não como receita do mês. Se já existir, o servidor recusa a duplicidade.',
    'Confirmar lançamento');
  if (!ok) return false;
  try {
    const d = await api('saldo-abertura-2026', { modo: 'confirmar', confirmado: true, valor: p.valor,
      data: SALDO_ABERTURA_2026.dataISO, categoria: SALDO_ABERTURA_2026.categoria,
      descricao: SALDO_ABERTURA_2026.descricao });
    recentes = [{ tipo: 'receita', id: d.id, dataISO: SALDO_ABERTURA_2026.dataISO,
      descricao: SALDO_ABERTURA_2026.descricao, categoria: 'Saldo anterior', valor: p.valor, estado: 'gravado' }]
      .concat(recentes).slice(0, 30);
    renderizarRecentes();
    mostrarToast('✓ Saldo anterior gravado de verdade.');
    $('lan-resultado').textContent = '✓ Saldo anterior lançado: ' + moedaReal(p.valor) + ' em ' + SALDO_ABERTURA_2026.data + '.';
    await atualizarPainelRelatorios(true).catch(() => {});
    return true;
  } catch (e) { status.textContent = 'Não gravou: ' + e.message; return false; }
}
function salvarLinhas(linhas) {
  $('lan-erro').textContent = '';
  const payloads = [];
  for (const linha of linhas) {
    const p = lerLinha(linha);
    const status = linha.querySelector('.lan-linha-status');
    if (!p.data) { $('lan-erro').textContent = 'Informe a data.'; return; }
    if (!p.valor || p.valor <= 0) { status.textContent = 'Informe o valor desta linha.'; linha.querySelector('.lan-valor').focus(); return; }
    if (p.categoria === 'Dízimo' && !p.membro) { status.textContent = 'Selecione o membro do dízimo.'; return; }
    if (!p.descricao) { status.textContent = 'Informe a descrição.'; linha.querySelector('.lan-desc').focus(); return; }
    status.textContent = '';
    if (p.categoria === '__saldo_anterior__') {
      salvarSaldoAnteriorLinha(linha, p).then(gravou => {
        if (gravou) { linha.remove(); if (!$('lan-linhas').children.length) adicionarLinha(false); atualizarTotalLote(); }
      });
      continue;
    }
    payloads.push(p);
  }
  if (!payloads.length) return;
  // Otimista: entra na lista na hora, formulário libera para o próximo.
  const itens = payloads.map(p => ({ tipo: p.tipo, id: null, dataISO: p.data, descricao: p.descricao,
    categoria: p.categoria, valor: p.valor, estado: 'gravando', payload: p }));
  recentes = itens.concat(recentes).slice(0, 30);
  linhas.forEach(l => l.remove());
  if (!$('lan-linhas').children.length) adicionarLinha(true);
  atualizarTotalLote(); renderizarRecentes();
  mostrarToast('Salvando ' + itens.length + ' lançamento(s)…');
  gravarRecentes(itens);
}
document.querySelectorAll('[data-tipo-lote]').forEach(b => b.onclick = () => {
  tipoLote = b.dataset.tipoLote;
  document.querySelectorAll('[data-tipo-lote]').forEach(x => x.classList.toggle('ativo', x === b));
  $('lan-linhas').innerHTML = ''; adicionarLinha(false);
});
$('lan-adicionar').onclick = () => adicionarLinha(true);
$('lan-salvar-todas').onclick = () => salvarLinhas([...$('lan-linhas').children]);
$('lan-data-geral').value = new Date().toISOString().slice(0, 10);
adicionarLinha(false); renderizarRecentes();
function preencherMembros(membros) {
  listaMembros = (membros || []).map(m => typeof m === 'string' ? m : (m.nome || '')).filter(Boolean);
  document.querySelectorAll('.lan-membro').forEach(sel => { const v = sel.value; sel.innerHTML = opcoesMembros(v); });
  const contrib = $('receita-contribuinte');
  if (contrib) { const v = contrib.value; contrib.innerHTML = '<option value="">Selecione…</option>' + listaMembros.map(m => '<option' + (m===v?' selected':'') + '>' + esc(m) + '</option>').join(''); }
  document.querySelectorAll('datalist[data-membros]').forEach(dl => {
    dl.innerHTML = listaMembros.map(m => '<option value="' + esc(m) + '"></option>').join('');
  });
  renderizarMembros();
}
async function garantirMembros() {
  if (!listaMembros.length) { try { const op = await api('lancar-opcoes'); preencherMembros(op.membros || []); } catch (e) {} }
  return listaMembros;
}
function membroExato(nome) {
  return listaMembros.find(m => semAcento(m) === semAcento(String(nome || '').trim())) || '';
}
/* Cadastra na hora (nome digitado na busca) e já deixa selecionado. */
async function cadastrarMembroNaHora(campo, statusEl) {
  let nome = campo.value.trim();
  if (!nome) nome = (prompt('Nome completo do novo membro:') || '').trim();
  if (!nome) return '';
  const existente = membroExato(nome);
  if (existente) { campo.value = existente; return existente; }
  if (statusEl) statusEl.textContent = 'Cadastrando ' + nome + '…';
  await api('membro-salvar', { nome });
  preencherMembros([...listaMembros, nome].sort((a, b) => a.localeCompare(b, 'pt-BR')));
  campo.value = nome;
  if (statusEl) statusEl.textContent = '✓ Membro cadastrado: ' + nome + '.';
  mostrarToast('✓ Membro cadastrado: ' + nome);
  return nome;
}

/* ---------------- Lançamentos: buscar/editar/excluir/comprovante ---------------- */
let lancTotal = 0, lancDeslocamento = 0;
async function carregarLancamentos(mais) {
  if (ehConselho()) return;
  $('lanc-status').textContent = 'Carregando…';
  try {
    const extra = { limite: 100, deslocamento: mais ? lancDeslocamento : 0 };
    const tipo = $('lanc-tipo').value, busca = $('lanc-busca').value.trim();
    if (tipo) extra.tipo = tipo;
    if (busca) extra.busca = busca;
    const d = await api('lancamentos', extra);
    const itens = (d && d.itens) || [];
    listaLancamentos = mais ? listaLancamentos.concat(itens) : itens;
    lancTotal = (d && d.total != null) ? d.total : listaLancamentos.length;
    lancDeslocamento = listaLancamentos.length;
    $('lanc-status').textContent = 'Mostrando ' + listaLancamentos.length + ' de ' + lancTotal +
      ' lançamento(s), do mais recente para o mais antigo. Toque em Editar para corrigir.';
    if ($('lanc-mais')) $('lanc-mais').hidden = !(d && d.temMais);
    renderizarLancamentos();
  } catch (e) {
    $('lanc-status').textContent = e.message;
  }
}
if ($('lanc-mais')) $('lanc-mais').onclick = () => carregarLancamentos(true);
function renderizarLancamentos() {
  const ul = $('lanc-lista'); if (!ul) return;
  ul.innerHTML = listaLancamentos.map((x, i) =>
    '<li data-lanc-chave="' + esc(x.tipo) + '-' + esc(x.id) + '">' +
    '<div class="item-texto"><span>' + esc(x.data || isoParaBR(x.dataISO)) + ' · ' + esc(x.descricao) + '</span>' +
    '<small class="muted">' + (x.tipo === 'despesa' ? 'Despesa' : 'Receita') + ' · ' + esc(x.categoria || '') +
    (x.usuario ? ' · ' + esc(x.usuario) : '') + (x.idLote ? ' · lote ' + esc(x.idLote) : '') + '</small></div>' +
    '<b class="' + (x.tipo === 'despesa' ? 'valor-des' : 'valor-rec') + '">' + moedaAssinada(x.tipo, x.valor) + '</b>' +
    '<div class="item-acoes">' +
    (x.comprovante ? '<a class="botao-mini" href="' + esc(x.comprovante) + '" target="_blank" rel="noopener">Comprovante</a>' : '') +
    '<button type="button" class="botao-mini" data-lanc-anexar="' + i + '">' + (x.comprovante ? 'Trocar comprovante' : 'Anexar comprovante') + '</button>' +
    '<button type="button" class="botao-mini" data-lanc-editar="' + i + '">Editar</button>' +
    '<button type="button" class="botao-mini perigo-texto" data-lanc-excluir="' + i + '">Excluir</button>' +
    '</div></li>'
  ).join('') || '<li>Nenhum lançamento encontrado.</li>';
  ul.querySelectorAll('[data-lanc-editar]').forEach(b => b.onclick = () => abrirEditorLancamento(listaLancamentos[Number(b.dataset.lancEditar)]));
  ul.querySelectorAll('[data-lanc-excluir]').forEach(b => b.onclick = () => excluirLancamento(listaLancamentos[Number(b.dataset.lancExcluir)]));
  ul.querySelectorAll('[data-lanc-anexar]').forEach(b => b.onclick = () => {
    editandoLancamento = listaLancamentos[Number(b.dataset.lancAnexar)];
    $('lanc-comprovante-arquivo').value = '';
    $('lanc-comprovante-arquivo').click();
  });
}
$('lanc-busca-form').onsubmit = ev => { ev.preventDefault(); carregarLancamentos(); };
$('lanc-tipo').onchange = () => carregarLancamentos();
let buscaTimer = null;
$('lanc-busca').addEventListener('input', () => { clearTimeout(buscaTimer); buscaTimer = setTimeout(carregarLancamentos, 450); });
$('lanc-comprovante-arquivo').onchange = async () => {
  const arquivo = $('lanc-comprovante-arquivo').files[0];
  if (!arquivo || !editandoLancamento) return;
  $('lanc-status').textContent = 'Enviando comprovante…';
  try {
    const url = await enviarComprovante(arquivo, { tipo: editandoLancamento.tipo, id: editandoLancamento.id, dataRef: editandoLancamento.dataISO || '', descricao: 'Comprovante — ' + (editandoLancamento.descricao || '') });
    editandoLancamento.comprovante = url;
    $('lanc-status').textContent = 'Comprovante anexado.';
    renderizarLancamentos();
    carregarLancamentos().catch(() => {});
  } catch (e) { $('lanc-status').textContent = e.message; }
};
async function abrirEditorLancamento(x) {
  if (!x) return;
  await garantirMembros();
  editandoLancamento = x; edicaoPendente = null;
  $('lanc-editor-titulo').textContent = 'Editar ' + (x.tipo === 'despesa' ? 'despesa' : 'receita') + ' #' + x.id;
  $('ed-data').value = x.dataISO || dataParaISO(x.data);
  $('ed-valor').value = Math.abs(Number(x.valor) || 0).toFixed(2);
  $('ed-tipo').value = x.tipo === 'despesa' ? 'Despesa' : 'Receita';
  const cats = CATEGORIAS[x.tipo] || [];
  $('ed-categoria').innerHTML = cats.map(c => '<option' + (c === x.categoria ? ' selected' : '') + '>' + esc(c) + '</option>').join('') +
    (x.categoria && !cats.includes(x.categoria) ? '<option selected>' + esc(x.categoria) + '</option>' : '');
  $('ed-descricao').value = x.descricao || '';
  const membroAtual = x.tipo === 'receita' ? membroDaDescricao(x.descricao, listaMembros) : '';
  $('ed-membro').value = membroAtual;
  $('ed-membro').dataset.anterior = membroAtual;
  $('ed-membro-campo').hidden = x.tipo !== 'receita';
  $('ed-comprovante').value = x.comprovante || '';
  $('ed-resultado').textContent = '';
  $('lanc-editor').hidden = false;
  $('lanc-editor').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
$('ed-categoria').onchange = () => {
  if (editandoLancamento && editandoLancamento.tipo === 'receita') $('ed-membro-campo').hidden = false;
};
$('ed-membro').addEventListener('change', () => {
  const exato = membroExato($('ed-membro').value);
  if (exato) {
    $('ed-membro').value = exato;
    if (!['Dízimo', 'Oferta'].includes($('ed-categoria').value)) $('ed-categoria').value = 'Dízimo';
  }
});
$('ed-membro-novo').onclick = async () => {
  try {
    const nome = await cadastrarMembroNaHora($('ed-membro'), $('ed-resultado'));
    if (nome && !['Dízimo', 'Oferta'].includes($('ed-categoria').value)) $('ed-categoria').value = 'Dízimo';
  } catch (e) { $('ed-resultado').textContent = e.message; }
};
$('ed-cancelar').onclick = () => { $('lanc-editor').hidden = true; editandoLancamento = null; edicaoPendente = null; };
$('lanc-editar-form').onsubmit = async ev => {
  ev.preventDefault();
  if (!editandoLancamento) return;
  const membroDigitado = editandoLancamento.tipo === 'receita' ? $('ed-membro').value.trim() : '';
  const membro = membroExato(membroDigitado) || membroDigitado;
  const edicao = { tipo: editandoLancamento.tipo, id: editandoLancamento.id,
    data: $('ed-data').value, categoria: $('ed-categoria').value, membro,
    descricao: vincularMembroDescricao($('ed-descricao').value.trim(), membro, $('ed-membro').dataset.anterior || ''),
    valor: Number($('ed-valor').value),
    comprovante: $('ed-comprovante').value.trim() };
  if (!edicao.valor || edicao.valor <= 0) { $('ed-resultado').textContent = 'Informe um valor maior que zero.'; return; }
  if (edicao.categoria === 'Dízimo' && !membro) { $('ed-resultado').textContent = 'Busque e selecione o membro do dízimo (ou cadastre um novo).'; $('ed-membro').focus(); return; }
  if (membro && !membroExato(membro)) { $('ed-resultado').textContent = 'Esse nome ainda não está no rol. Toque em “＋ Novo membro” para cadastrar na hora.'; return; }
  // Otimista: corrige na lista na hora e grava em segundo plano.
  const alvo = editandoLancamento;
  const antesEdicao = { dataISO: alvo.dataISO, categoria: alvo.categoria, valor: Number(alvo.valor) || 0 };
  Object.assign(alvo, { dataISO: edicao.data, data: isoParaBR(edicao.data), categoria: edicao.categoria,
    descricao: edicao.descricao, valor: edicao.valor, comprovante: edicao.comprovante });
  $('lanc-editor').hidden = true; editandoLancamento = null;
  renderizarLancamentos(); mostrarToast('Salvando correção…');
  try {
    await api('lancamento-editar', { lancamento: edicao });
    $('lanc-status').textContent = '✓ Correção gravada.';
    mostrarToast('✓ Correção gravada.');
    aplicarDeltaLocal(edicao.tipo, antesEdicao.dataISO, antesEdicao.categoria, -antesEdicao.valor);
    aplicarDeltaLocal(edicao.tipo, edicao.data, edicao.categoria, edicao.valor);
  } catch (e) {
    $('lanc-status').textContent = 'Não gravou a correção: ' + e.message;
    carregarLancamentos().catch(() => {});
  }
};
async function excluirLancamento(x, semConfirmar) {
  if (!x || x.id == null) return;
  if (!semConfirmar) {
    const ok = await confirmarAcao('Excluir lançamento?',
      (x.tipo === 'despesa' ? 'Despesa' : 'Receita') + ' de ' + (x.data || isoParaBR(x.dataISO)) + ' — ' + x.descricao + ' — ' + moeda(Math.abs(Number(x.valor) || 0)) + '.',
      'Excluir', true);
    if (!ok) return;
  }
  const pos = listaLancamentos.indexOf(x);
  if (pos >= 0) { listaLancamentos.splice(pos, 1); renderizarLancamentos(); }
  mostrarToast('Excluindo…');
  try {
    await api('lancamento-excluir', { tipo: x.tipo, id: x.id });
    $('lanc-status').textContent = '✓ Lançamento excluído.';
    mostrarToast('✓ Excluído.');
    aplicarDeltaLocal(x.tipo, x.dataISO || dataParaISO(x.data), x.categoria, -(Number(x.valor) || 0));
  } catch (e) {
    $('lanc-status').textContent = 'Não excluiu: ' + e.message;
    carregarLancamentos().catch(() => {});
  }
}


/* ---------------- Receitas / Despesas (telas do sistema antigo) ---------------- */
function mesesResumoAtual() {
  const r = (dadosRelatorios && dadosRelatorios.resumo) || (dadosPainel && dadosPainel.resumo) || {};
  return normalizarMesesAbertura((r.meses || []).slice().sort((a,b)=>String(a.mes).localeCompare(String(b.mes))), r.abertura2027);
}
const histTipoEstado = { receita: { total: 0, deslocamento: 0 }, despesa: { total: 0, deslocamento: 0 } };
async function carregarHistoricoTipo(tipo, mais) {
  if (ehConselho()) return;
  const status = $(tipo+'-hist-status');
  if (status) status.textContent = 'Carregando…';
  try {
    const estado = histTipoEstado[tipo];
    const d = await api('lancamentos', { tipo, limite: 300, deslocamento: mais ? estado.deslocamento : 0 });
    const itens = (d && d.itens) || [];
    listaLancamentos = mais ? listaLancamentos.concat(itens) : itens;
    estado.total = (d && d.total != null) ? d.total : listaLancamentos.length;
    estado.deslocamento = listaLancamentos.length;
    renderizarHistoricoTipo(tipo);
    if (status) status.textContent = 'Mostrando ' + listaLancamentos.length + ' de ' + estado.total +
      ' lançamento(s), do mais recente para o mais antigo.';
    const botao = $(tipo+'-hist-mais');
    if (botao) { botao.hidden = !(d && d.temMais);
      botao.textContent = 'Mostrar mais ' + (tipo === 'receita' ? 'entradas' : 'saídas') +
        ' (' + listaLancamentos.length + ' de ' + estado.total + ')'; }
  } catch (e) { if (status) status.textContent = e.message; }
}
if ($('receita-hist-mais')) $('receita-hist-mais').onclick = () => carregarHistoricoTipo('receita', true);
if ($('despesa-hist-mais')) $('despesa-hist-mais').onclick = () => carregarHistoricoTipo('despesa', true);
function renderizarHistoricoTipo(tipo) {
  const itens = listaLancamentos.filter(x=>x.tipo===tipo)
    .slice().sort((a,b)=>String(b.dataISO||'').localeCompare(String(a.dataISO||'')) || Number(b.id)-Number(a.id));
  const mesesNorm = normalizarMesesAbertura(mesesResumoAtual(), abertura2027Conhecida);
  const resumoMeses = {};
  mesesNorm.forEach(m=>{ resumoMeses[m.mes]=m; });
  const grupos = [];
  itens.forEach(x=>{
    const chave = String(x.dataISO||'').slice(0,7);
    if (!grupos.length || grupos[grupos.length-1].chave !== chave) grupos.push({chave, itens:[]});
    grupos[grupos.length-1].itens.push(x);
  });
  const colunas = tipo==='receita'
    ? '<th>Data</th><th>Nome / descrição</th><th>Categoria</th><th class="valor-coluna">Valor</th><th></th>'
    : '<th>Data</th><th>Categoria</th><th>Descrição / destino</th><th class="valor-coluna">Valor</th><th></th>';
  const htmlGrupos = grupos.map(g=>{
    const m = resumoMeses[g.chave] || {};
    const entradas = Number(m.entradas)||0, saidas = Number(m.saidas)||0;
    const idxMes = mesesNorm.findIndex(x=>x.mes===g.chave);
    const saldoMesAnterior = idxMes >= 0 ? saldoAnteriorInicio(mesesNorm, idxMes) : (Number(m.abertura)||0);
    const saldoMes = Math.round((saldoMesAnterior+entradas-saidas)*100)/100;
    const linhas = g.itens.map(x=>{
      const i = listaLancamentos.indexOf(x);
      const meio = tipo==='receita'
        ? '<td>'+esc(x.descricao||'')+'</td><td>'+esc(x.categoria||'')+'</td>'
        : '<td>'+esc(x.categoria||'')+'</td><td>'+esc(x.descricao||'')+(x.compromissoId?' <small class="muted">(compromisso)</small>':'')+'</td>';
      return '<tr><td class="data-coluna">'+esc(x.data||isoParaBR(x.dataISO))+'</td>'+meio+
        '<td class="valor-coluna"><b class="'+(tipo==='despesa'?'valor-saida':'valor-entrada')+'">'+moedaAssinada(tipo,x.valor)+'</b></td>'+
        '<td class="acoes-coluna"><button type="button" class="botao-mini" data-hist-editar="'+i+'">Editar</button> <button type="button" class="botao-mini perigo-texto" data-hist-excluir="'+i+'">Excluir</button></td></tr>';
    }).join('');
    return '<div class="mes-separador"><strong>'+esc(nomeMesChave(g.chave))+'</strong>'+
      '<span>Saldo mês anterior: <b>'+moeda(saldoMesAnterior)+'</b> · Entradas: <b class="valor-entrada">'+moeda(entradas)+'</b> · Saídas: <b class="valor-saida">'+moeda(saidas)+'</b> · Saldo do mês: <b>'+moeda(saldoMes)+'</b></span></div>'+
      '<table class="tabela-tipo"><thead><tr>'+colunas+'</tr></thead><tbody>'+linhas+'</tbody></table>';
  }).join('');
  $(tipo+'-historico').innerHTML = htmlGrupos || '<p class="muted">Sem lançamentos.</p>';
  $(tipo+'-historico').querySelectorAll('[data-hist-editar]').forEach(b=>b.onclick=()=>{
    const x=listaLancamentos[Number(b.dataset.histEditar)]; mostrar('lancamentos'); setTimeout(()=>abrirEditorLancamento(x),80); });
  $(tipo+'-historico').querySelectorAll('[data-hist-excluir]').forEach(b=>b.onclick=async()=>{
    await excluirLancamento(listaLancamentos[Number(b.dataset.histExcluir)]); carregarHistoricoTipo(tipo).catch(()=>{}); });
}
function preencherCompromissosDespesa() {
  const sel = $('despesa-compromisso'); if (!sel) return;
  const atual = sel.value;
  const ativos = listaCompromissos.filter(x=>x.ativo!==false && !/^(não|nao)$/i.test(String(x.ativo)));
  sel.innerHTML = '<option value="">Nenhum (Despesa Avulsa / Regular)</option>' + ativos.map(x=>
    '<option value="'+esc(x.id)+'"'+(String(x.id)===atual?' selected':'')+'>'+esc(x.nome)+' — '+esc(moeda(x.valor))+'</option>').join('');
}
function inicializarFormulariosAntigos() {
  const hoje = new Date().toISOString().slice(0,10);
  if ($('receita-data') && !$('receita-data').value) $('receita-data').value = hoje;
  if ($('despesa-data') && !$('despesa-data').value) $('despesa-data').value = hoje;
  if ($('receita-categoria') && !$('receita-categoria').options.length)
    $('receita-categoria').innerHTML = CATEGORIAS.receita.map(c=>'<option'+(c==='Dízimo'?' selected':'')+'>'+esc(c)+'</option>').join('')
      + '<option value="__saldo_anterior__">Saldo anterior</option>';
  if ($('despesa-categoria') && !$('despesa-categoria').options.length)
    $('despesa-categoria').innerHTML = CATEGORIAS.despesa.map(c=>'<option>'+esc(c)+'</option>').join('');
}
inicializarFormulariosAntigos();
if ($('despesa-compromisso')) $('despesa-compromisso').onchange = () => {
  const c = listaCompromissos.find(x=>String(x.id)===$('despesa-compromisso').value);
  if (!c) return;
  if ([...$('despesa-categoria').options].some(o=>o.value===c.categoria)) $('despesa-categoria').value = c.categoria;
  $('despesa-descricao').value = c.nome || '';
  if (Number(c.valor)>0) $('despesa-valor').value = Number(c.valor).toFixed(2);
  $('despesa-resultado').textContent = 'Compromisso vinculado: categoria, descrição e valor sugerido preenchidos. Confira e salve.';
};
if ($('receita-categoria')) $('receita-categoria').addEventListener('change', () => {
  if ($('receita-categoria').value !== '__saldo_anterior__') return;
  $('receita-data').value = SALDO_ABERTURA_2026.dataISO;
  $('receita-descricao').value = SALDO_ABERTURA_2026.descricao;
  if ($('receita-contribuinte')) $('receita-contribuinte').value = '';
  $('receita-resultado').textContent = 'Saldo anterior: confira o valor e salve. Entra como abertura (Saldo 2026), não como receita comum, e o servidor recusa se já tiver sido lançado.';
  $('receita-valor').focus();
});
if ($('receita-cancelar')) $('receita-cancelar').onclick = () => { $('receita-form').reset(); inicializarFormulariosAntigos(); $('receita-resultado').textContent=''; };
if ($('despesa-cancelar')) $('despesa-cancelar').onclick = () => { $('despesa-form').reset(); inicializarFormulariosAntigos(); $('despesa-resultado').textContent=''; };
if ($('receita-form')) $('receita-form').onsubmit = async ev => {
  ev.preventDefault();
  const categoria = $('receita-categoria').value, membro = $('receita-contribuinte').value;
  if (categoria === '__saldo_anterior__') {
    const valorSaldo = Math.round((Number($('receita-valor').value) || 0) * 100) / 100;
    if (modoVisitante) { $('receita-resultado').textContent = 'Visitante: somente conhecer o aplicativo. Nenhum dado é gravado.'; return; }
    if (papel !== 'pastor') { $('receita-resultado').textContent = 'O saldo anterior (abertura) só o pastor lança. Peça ao pastor ou use Mais → Saldo 2026 no acesso dele.'; return; }
    if (!valorSaldo || valorSaldo <= 0) { $('receita-resultado').textContent = 'Informe o valor do saldo anterior.'; $('receita-valor').focus(); return; }
    const okSaldo = await confirmarAcao('Confirmar o saldo anterior?',
      'Lançar ' + moedaReal(valorSaldo) + ' em ' + SALDO_ABERTURA_2026.data + ' como abertura ("' +
      SALDO_ABERTURA_2026.descricao + '", categoria "' + SALDO_ABERTURA_2026.categoria +
      '"). Nos relatórios entra como saldo anterior, não como receita do mês. Se já existir, o servidor recusa a duplicidade.',
      'Confirmar lançamento');
    if (!okSaldo) return;
    try {
      const d = await api('saldo-abertura-2026', { modo: 'confirmar', confirmado: true,
        valor: valorSaldo, data: SALDO_ABERTURA_2026.dataISO,
        categoria: SALDO_ABERTURA_2026.categoria, descricao: SALDO_ABERTURA_2026.descricao });
      $('receita-resultado').textContent = '✓ Saldo anterior lançado. ID ' + d.id + ' · ' + d.data + ' · ' + moedaReal(d.valor) + '.';
      $('receita-valor').value = ''; $('receita-descricao').value = '';
      $('receita-categoria').value = 'Dízimo';
      abertura2027Conhecida = valorSaldo;
      agendarAtualizacaoFundo('receita');
    } catch (e) { $('receita-resultado').textContent = e.message; }
    return;
  }
  const descricao = $('receita-descricao').value.trim() || membro || categoria;
  const lancamento = { tipo:'receita', data:$('receita-data').value, categoria, membro,
    descricao: membro && !descricao.toLowerCase().includes(membro.toLowerCase()) ? membro+' — '+descricao : descricao,
    valor:Number($('receita-valor').value), chave:novaChave() };
  if (categoria==='Dízimo' && !membro) { $('receita-resultado').textContent='Selecione o contribuinte do dízimo.'; return; }
  try {
    await api('lancar', { lancamento });
    aplicarDeltaLocal('receita', lancamento.data, categoria, lancamento.valor);
    $('receita-resultado').textContent = '✓ Receita salva.';
    $('receita-valor').value=''; $('receita-descricao').value='';
    if ($('receita-contribuinte')) $('receita-contribuinte').value='';
    agendarAtualizacaoFundo('receita');
    const proxR = document.querySelector('#receita-contribuinte + .combo-busca, #receita-contribuinte');
    if (proxR) proxR.focus();
  } catch(e){ $('receita-resultado').textContent = e.message; }
};
if ($('despesa-form')) $('despesa-form').onsubmit = async ev => {
  ev.preventDefault();
  const arquivo = $('despesa-comprovante').files[0];
  const lancamento = { tipo:'despesa', data:$('despesa-data').value, categoria:$('despesa-categoria').value,
    descricao:$('despesa-descricao').value.trim(), valor:Number($('despesa-valor').value),
    compromissoId:$('despesa-compromisso').value || '', chave:novaChave() };
  try {
    const d = await api('lancar', { lancamento });
    let aviso = '✓ Despesa salva.';
    if (arquivo && d && d.id != null) {
      try { await enviarComprovante(arquivo, { tipo:'despesa', id:d.id, dataRef: lancamento.data, descricao: 'Comprovante — ' + lancamento.descricao }); aviso += ' Comprovante anexado.'; }
      catch(e){ aviso += ' Mas o comprovante não subiu: '+e.message; }
    }
    aplicarDeltaLocal('despesa', lancamento.data, lancamento.categoria, lancamento.valor);
    $('despesa-resultado').textContent = aviso;
    $('despesa-valor').value=''; $('despesa-descricao').value=''; $('despesa-comprovante').value='';
    agendarAtualizacaoFundo('despesa');
    $('despesa-descricao').focus();
  } catch(e){ $('despesa-resultado').textContent = e.message; }
};

/* ---------------- Recibos ---------------- */
function valorItemRecibo(i) {
  if (i && i.quantidade != null && i.precoUnitario != null)
    return Math.round((Number(i.quantidade)||0)*(Number(i.precoUnitario)||0)*100)/100;
  return Number(i && i.valor) || 0;
}
function totalRecibo(itens, desconto) {
  const soma = (itens || []).reduce((s, i) => s + valorItemRecibo(i), 0);
  return Math.max(0, Math.round((soma - (Number(desconto) || 0)) * 100) / 100);
}
async function carregarRecibos() {
  if (ehConselho()) return;
  $('rec-status').textContent = 'Carregando…';
  try {
    const d = await api('recibos');
    listaRecibos = (d && d.itens) || [];
    $('rec-status').textContent = listaRecibos.length + ' recibo(s).';
    renderizarRecibos();
  } catch (e) { $('rec-status').textContent = e.message; }
}
function renderizarRecibos() {
  const ul = $('rec-lista'); if (!ul) return;
  ul.innerHTML = listaRecibos.map((x, i) =>
    '<li><div class="item-texto"><span>' + esc(x.data) + ' · ' + esc(x.beneficiario) + '</span>' +
    '<small class="muted">' + esc(x.detalhe || '') + (x.usuario ? ' · ' + esc(x.usuario) : '') + '</small></div>' +
    '<b>' + moeda(x.total != null ? x.total : totalRecibo(x.itens, x.desconto)) + '</b>' +
    '<div class="item-acoes">' +
    '<button type="button" class="botao-mini" data-rec-ver="' + i + '">Visualizar</button>' +
    '<button type="button" class="botao-mini" data-rec-editar="' + i + '">Editar</button>' +
    '<button type="button" class="botao-mini perigo-texto" data-rec-excluir="' + i + '">Excluir</button>' +
    '</div></li>'
  ).join('') || '<li>Nenhum recibo ainda.</li>';
  ul.querySelectorAll('[data-rec-ver]').forEach(b => b.onclick = () => visualizarRecibo(listaRecibos[Number(b.dataset.recVer)]));
  ul.querySelectorAll('[data-rec-editar]').forEach(b => b.onclick = () => abrirEditorRecibo(listaRecibos[Number(b.dataset.recEditar)]));
  ul.querySelectorAll('[data-rec-excluir]').forEach(b => b.onclick = () => excluirRecibo(listaRecibos[Number(b.dataset.recExcluir)]));
}
function linhaItemRecibo(item = {}) {
  const div = document.createElement('div');
  div.className = 'rec-item';
  const qtd = modoVisitante ? '' : (item.quantidade != null ? Number(item.quantidade) : 1);
  const preco = modoVisitante ? '' : (item.precoUnitario != null ? Number(item.precoUnitario) : (item.valor != null ? Number(item.valor) : ''));
  div.innerHTML = '<label>Descrição <input class="rec-item-desc" maxlength="180" placeholder="Ex.: Serviço, material…" value="' + esc(item.descricao || '') + '"></label>' +
    '<label>Qtd <input class="rec-item-qtd" type="number" inputmode="decimal" min="0" step="0.01" value="' + qtd + '"></label>' +
    '<label>Preço unitário (R$) <input class="rec-item-preco" type="number" inputmode="decimal" min="0" step="0.01" value="' + (preco!==''?Number(preco).toFixed(2):'') + '"></label>' +
    '<label>Total <input class="rec-item-total" disabled value="R$ ••••"></label>' +
    '<button type="button" class="botao-mini perigo-texto rec-item-remover" aria-label="Remover item">Remover</button>';
  div.querySelector('.rec-item-remover').onclick = () => { div.remove(); atualizarTotalRecibo(); };
  div.querySelectorAll('input').forEach(inp => inp.addEventListener('input', atualizarTotalRecibo));
  return div;
}
function itensReciboFormulario() {
  return [...document.querySelectorAll('#rec-itens .rec-item')].map(div => {
    const quantidade = Number(div.querySelector('.rec-item-qtd').value) || 0;
    const precoUnitario = Number(div.querySelector('.rec-item-preco').value) || 0;
    return { descricao: div.querySelector('.rec-item-desc').value.trim(), quantidade, precoUnitario,
      valor: Math.round(quantidade*precoUnitario*100)/100 };
  }).filter(i => i.descricao || i.valor);
}
function reciboDoFormulario() {
  const itens = itensReciboFormulario();
  const desconto = Number($('rec-desconto').value) || 0;
  return { id: editandoReciboId, data: $('rec-data').value, beneficiario: $('rec-beneficiario').value.trim(),
    enderecoDocumento: $('rec-endereco-documento') ? $('rec-endereco-documento').value.trim() : '',
    detalhe: $('rec-detalhe').value.trim(), itens, desconto, total: totalRecibo(itens, desconto) };
}
function atualizarTotalRecibo() {
  document.querySelectorAll('#rec-itens .rec-item').forEach(div => {
    const qtd = Number(div.querySelector('.rec-item-qtd').value)||0;
    const preco = Number(div.querySelector('.rec-item-preco').value)||0;
    div.querySelector('.rec-item-total').value = modoVisitante ? 'R$ ••••' : moedaReal(Math.round(qtd*preco*100)/100);
  });
  $('rec-total').value = modoVisitante ? 'R$ ••••' : moedaReal(totalRecibo(itensReciboFormulario(), Number($('rec-desconto').value) || 0));
  if ($('rec-previa')) $('rec-previa').innerHTML = folhaReciboHtml(reciboDoFormulario());
}
function abrirEditorRecibo(x, semRolar) {
  editandoReciboId = x ? x.id : null;
  $('recibo-editor-titulo').textContent = x ? 'Dados do Recibo — editar #' + x.id : 'Dados do Recibo';
  $('rec-data').value = x ? (dataParaISO(x.data) || new Date().toISOString().slice(0, 10)) : new Date().toISOString().slice(0, 10);
  $('rec-beneficiario').value = x ? (x.beneficiario || '') : '';
  if ($('rec-endereco-documento')) $('rec-endereco-documento').value = x ? (x.enderecoDocumento || '') : '';
  $('rec-detalhe').value = x ? (x.detalhe || '') : '';
  $('rec-desconto').value = modoVisitante ? '' : (x ? (Number(x.desconto) || 0).toFixed(2) : '0');
  $('rec-itens').innerHTML = '';
  const itens = x && Array.isArray(x.itens) && x.itens.length ? x.itens : [{}];
  itens.forEach(i => $('rec-itens').appendChild(linhaItemRecibo(i)));
  $('rec-resultado').textContent = '';
  atualizarTotalRecibo();
  $('recibo-editor').hidden = false;
  if (!semRolar) $('recibo-editor').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
$('recibo-novo').onclick = () => abrirEditorRecibo(null);
$('rec-item-adicionar').onclick = () => { $('rec-itens').appendChild(linhaItemRecibo()); atualizarTotalRecibo(); };
$('rec-desconto').addEventListener('input', atualizarTotalRecibo);
['rec-data','rec-beneficiario','rec-endereco-documento','rec-detalhe'].forEach(id=>{ if($(id)) $(id).addEventListener('input', atualizarTotalRecibo); });
if ($('rec-imprimir-form')) $('rec-imprimir-form').onclick = () => {
  const x = reciboDoFormulario(); reciboImprimivel = x;
  $('recibo-impressao').innerHTML = folhaReciboHtml(x); window.print();
};
$('rec-cancelar').onclick = () => { $('recibo-editor').hidden = true; editandoReciboId = null; };
$('recibo-form').onsubmit = async ev => {
  ev.preventDefault();
  const itens = itensReciboFormulario();
  if (!itens.length) { $('rec-resultado').textContent = 'Adicione pelo menos um item.'; return; }
  const recibo = reciboDoFormulario();
  if (editandoReciboId == null) delete recibo.id;
  try {
    const d = await api('recibo-salvar', { recibo });
    $('rec-resultado').textContent = 'Recibo gravado' + (d && d.id ? ' (ID ' + d.id + ')' : '') + '.';
    $('recibo-editor').hidden = true; editandoReciboId = null;
    await carregarRecibos();
  } catch (e) { $('rec-resultado').textContent = e.message; }
};
async function excluirRecibo(x) {
  if (!x) return;
  const ok = await confirmarAcao('Excluir recibo?', 'Recibo de ' + x.data + ' para ' + x.beneficiario + ' — ' + moeda(x.total != null ? x.total : totalRecibo(x.itens, x.desconto)) + '.', 'Excluir', true);
  if (!ok) return;
  try { await api('recibo-excluir', { id: x.id }); $('rec-status').textContent = 'Recibo excluído.'; await carregarRecibos(); }
  catch (e) { $('rec-status').textContent = e.message; }
}
function folhaReciboHtml(x) {
  const m = v => modoVisitante ? 'R$ ••••' : moedaReal(v);
  const itensLista = x.itens || [];
  const subtotal = Math.round(itensLista.reduce((soma,i)=>soma+valorItemRecibo(i),0)*100)/100;
  const total = x.total != null ? Number(x.total) : totalRecibo(itensLista, x.desconto);
  const itens = itensLista.map(i => {
    const qtd = i.quantidade != null ? Number(i.quantidade) : 1;
    const preco = i.precoUnitario != null ? Number(i.precoUnitario) : valorItemRecibo(i);
    return '<tr><td>' + esc(i.descricao) + '</td><td>' + (modoVisitante ? '••••' : esc(String(qtd).replace('.',','))) + '</td><td>' + m(preco) + '</td><td>' + m(valorItemRecibo(i)) + '</td></tr>';
  }).join('');
  const dataBr = modoVisitante ? '••/••/••••' : (/^\d{4}-\d{2}-\d{2}/.test(String(x.data)) ? isoParaBR(x.data) : x.data);
  return '<div class="folha-recibo">' +
    '<div class="folha-cabecalho"><img src="logo-ipvp-branca.png" alt="Igreja Presbiteriana em Várzea do Poço">' +
    '<div><strong>Igreja Presbiteriana / IPB Local</strong><small>Igreja Presbiteriana em Várzea do Poço · CNPJ ' + (modoVisitante ? '••••' : '03.507.028/0001-08') + (!modoVisitante && x.id ? ' · Recibo nº ' + esc(x.id) : '') + '</small></div></div>' +
    '<h2>RECIBO</h2>' +
    '<p><strong>Pago à:</strong> ' + esc(x.beneficiario || '—') +
    (x.enderecoDocumento ? '<br><strong>Endereço / Documento:</strong> ' + esc(x.enderecoDocumento) : '') +
    '<br><strong>Data de emissão:</strong> ' + esc(dataBr || '') + '</p>' +
    '<p>Pagamos a importância de <strong>' + m(total) + '</strong> (' + esc(modoVisitante ? 'valor bloqueado' : valorPorExtenso(total)) + ')' +
    (x.detalhe ? ', referente a ' + esc(x.detalhe) : '') + '.</p>' +
    '<table><thead><tr><th>Descrição</th><th>Qtd</th><th>Preço</th><th>Total</th></tr></thead><tbody>' + itens +
    '<tr><td colspan="3">Subtotal</td><td>' + m(subtotal) + '</td></tr>' +
    (!modoVisitante && Number(x.desconto) ? '<tr><td colspan="3">Desconto</td><td>− ' + m(x.desconto) + '</td></tr>' : '') +
    '<tr class="folha-total"><td colspan="3">Total</td><td>' + m(total) + '</td></tr></tbody></table>' +
    '<p class="folha-data">Várzea do Poço-BA, ' + esc(dataBr) + '.</p>' +
    '<div class="folha-assinatura"><span></span><small>Assinatura — Tesouraria IPVP</small></div>' +
    '</div>';
}
function visualizarRecibo(x) {
  if (!x) return;
  reciboImprimivel = x;
  $('recibo-folha-tela').innerHTML = folhaReciboHtml(x);
  $('recibo-impressao').innerHTML = folhaReciboHtml(x);
  $('recibo-visualizacao').hidden = false;
  $('recibo-visualizacao').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
$('recibo-fechar').onclick = () => { $('recibo-visualizacao').hidden = true; };
$('recibo-imprimir').onclick = () => {
  if (!reciboImprimivel) return;
  $('recibo-impressao').innerHTML = folhaReciboHtml(reciboImprimivel);
  window.print(); // CSS de impressão mostra só a folha do recibo
};

/* ---------------- Membros ---------------- */
async function carregarMembros() {
  if (ehConselho()) return;
  $('membro-status').textContent = 'Carregando…';
  try {
    const d = await api('membros');
    preencherMembros((d && d.membros) || []);
    $('membro-status').textContent = listaMembros.length + ' membro(s) cadastrado(s).';
  } catch (e) { $('membro-status').textContent = e.message; }
}
function renderizarMembros() {
  const ul = $('membro-lista'); if (!ul) return;
  const filtro = semAcento($('membro-filtro') ? $('membro-filtro').value : '');
  const lista = listaMembros.filter(m => !filtro || semAcento(m).includes(filtro));
  ul.innerHTML = lista.map(m => '<li><span>' + esc(m) + '</span></li>').join('') || '<li>Nenhum membro encontrado.</li>';
}
$('membro-filtro').addEventListener('input', renderizarMembros);
$('membro-form').onsubmit = async ev => {
  ev.preventDefault();
  const nome = $('membro-nome').value.trim();
  if (!nome) return;
  try {
    await api('membro-salvar', { nome });
    $('membro-nome').value = '';
    $('membro-status').textContent = 'Membro cadastrado: ' + nome + '.';
    await carregarMembros(); // atualiza também o select do dízimo
    $('membro-status').textContent = 'Membro cadastrado: ' + nome + ' (' + listaMembros.length + ' no total).';
  } catch (e) { $('membro-status').textContent = e.message; }
};

/* ---------------- Compromissos ---------------- */
async function carregarCompromissos() {
  if (ehConselho()) return;
  $('comp-status').textContent = 'Carregando…';
  try {
    const d = await api('compromissos');
    listaCompromissos = Array.isArray(d) ? d : ((d && d.itens) || []);
    $('comp-status').textContent = listaCompromissos.length + ' compromisso(s).';
    renderizarCompromissos(); verificarLembretesPagamentos(); atualizarStatusLembretes().catch(() => {});
  } catch (e) { $('comp-status').textContent = e.message; }
}
function tipoCompromissoRotulo(tipo) {
  if (/parcel/i.test(String(tipo))) return 'Parcelada';
  if (/mensal|fixa/i.test(String(tipo))) return 'Fixa';
  return String(tipo || 'Fixa');
}
function compromissoAtivo(x) { return x.ativo !== false && !/^(não|nao|inativo)$/i.test(String(x.ativo)); }
function renderizarCompromissos() {
  const caixa = $('comp-lista'); if (!caixa) return;
  const linhas = listaCompromissos.map((x, i) => {
    const ativo = compromissoAtivo(x);
    const parc = modoVisitante ? '••••' : (tipoCompromissoRotulo(x.tipo) === 'Parcelada' ? (x.parcelas || 1) + 'x' : 'Contínua');
    const venc = modoVisitante ? '••••' : (x.diaVencimento ? 'Dia ' + x.diaVencimento + (x.lembreteAtivo ? ' · 🔔 ' + (x.lembreteHora || '08:00') : '') : '—');
    return '<tr><td>'+esc(x.nome)+'</td><td>'+esc(tipoCompromissoRotulo(x.tipo))+'</td><td>'+esc(x.categoria||'')+'</td><td>'+esc(parc)+'</td><td><b>'+moeda(x.valor)+'</b></td><td>'+esc(venc)+'</td>'+
      '<td><span class="selo '+(ativo?'selo-ativo':'selo-inativo')+'">'+(ativo?'Ativo':'Inativo')+'</span></td><td>'+esc(x.obs||'')+'</td>'+
      '<td><button type="button" class="botao-mini" data-comp-editar="'+i+'">Editar</button> <button type="button" class="botao-mini perigo-texto" data-comp-excluir="'+i+'">Excluir</button></td></tr>';
  }).join('');
  caixa.innerHTML = '<table><thead><tr><th>Nome</th><th>Tipo</th><th>Categoria</th><th>Parc.</th><th>Valor</th><th>Situação</th><th>Observações</th><th></th></tr></thead><tbody>'+
    (linhas || '<tr><td colspan="8">Nenhum compromisso cadastrado.</td></tr>')+'</tbody></table>';
  caixa.querySelectorAll('[data-comp-editar]').forEach(b => b.onclick = () => abrirEditorCompromisso(listaCompromissos[Number(b.dataset.compEditar)]));
  caixa.querySelectorAll('[data-comp-excluir]').forEach(b => b.onclick = () => excluirCompromisso(listaCompromissos[Number(b.dataset.compExcluir)]));
  preencherCompromissosDespesa();
}
function imprimirTabelaCompromissos() {
  const linhas = listaCompromissos.map(x=>{
    const parc = modoVisitante ? '••••' : (tipoCompromissoRotulo(x.tipo)==='Parcelada' ? (x.parcelas||1)+'x' : 'Contínua');
    return '<tr><td>'+esc(x.nome)+'</td><td>'+esc(tipoCompromissoRotulo(x.tipo))+'</td><td>'+esc(x.categoria||'')+'</td><td>'+esc(parc)+'</td><td>'+moeda(x.valor)+'</td><td>'+(compromissoAtivo(x)?'Ativo':'Inativo')+'</td><td>'+esc(x.obs||'')+'</td></tr>';
  }).join('');
  imprimirFolha('Compromissos e Parcelamentos',
    '<table><thead><tr><th>Nome</th><th>Tipo</th><th>Categoria</th><th>Parc.</th><th>Valor</th><th>Situação</th><th>Observações</th></tr></thead><tbody>'+
    (linhas || '<tr><td colspan="7">Nenhum compromisso cadastrado.</td></tr>')+'</tbody></table>');
}
if ($('comp-imprimir')) $('comp-imprimir').onclick = imprimirTabelaCompromissos;
function abrirEditorCompromisso(x, semRolar) {
  editandoCompromissoId = x ? x.id : null;
  $('comp-editor-titulo').textContent = 'Cadastrar / Alterar Compromisso' + (x ? ' — ' + x.nome : '');
  const todas = [...CATEGORIAS.despesa, ...CATEGORIAS.receita];
  $('comp-categoria').innerHTML = todas.map(c => '<option' + (x && c === x.categoria ? ' selected' : '') + '>' + esc(c) + '</option>').join('') +
    (x && x.categoria && !todas.includes(x.categoria) ? '<option selected>' + esc(x.categoria) + '</option>' : '');
  $('comp-nome').value = x ? (x.nome || '') : '';
  $('comp-tipo').value = x ? tipoCompromissoRotulo(x.tipo) : 'Fixa';
  $('comp-parcelas').value = modoVisitante ? '' : (x ? (x.parcelas || 1) : 1);
  $('comp-valor').value = modoVisitante ? '' : (x ? Number(x.valor || 0).toFixed(2) : '');
  if ($('comp-situacao')) $('comp-situacao').value = x && !compromissoAtivo(x) ? 'inativo' : 'ativo';
  $('comp-vencimento').value = modoVisitante ? '' : (x && x.diaVencimento ? x.diaVencimento : '');
  $('comp-lembrete').checked = !!(x && x.lembreteAtivo);
  $('comp-lembrete-hora').value = (x && x.lembreteHora) || '08:00';
  $('comp-lembrete-email').value = modoVisitante ? '' : ((x && x.lembreteEmail) || '');
  $('comp-obs').value = x ? (x.obs || '') : '';
  $('comp-resultado').textContent = '';
  $('comp-editor').hidden = false;
  if (!semRolar) $('comp-editor').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
$('comp-novo').onclick = () => abrirEditorCompromisso(null);
$('comp-cancelar').onclick = () => { $('comp-editor').hidden = true; editandoCompromissoId = null; };
$('comp-form').onsubmit = async ev => {
  ev.preventDefault();
  const compromisso = {
    nome: $('comp-nome').value.trim(), categoria: $('comp-categoria').value,
    tipo: $('comp-tipo').value.trim(), parcelas: Number($('comp-parcelas').value) || 1,
    valor: Number($('comp-valor').value) || 0, ativo: $('comp-situacao') ? $('comp-situacao').value === 'ativo' : true,
    diaVencimento: Number($('comp-vencimento').value) || 0,
    lembreteAtivo: $('comp-lembrete').checked, lembreteHora: $('comp-lembrete-hora').value || '08:00',
    lembreteEmail: $('comp-lembrete-email').value.trim(),
    obs: $('comp-obs').value.trim()
  };
  if (editandoCompromissoId != null) compromisso.id = editandoCompromissoId;
  if (compromisso.lembreteAtivo && !compromisso.diaVencimento) {
    $('comp-resultado').textContent = 'Informe o dia do vencimento para ativar o lembrete.'; return;
  }
  try {
    const salvo = await api('compromisso-salvar', { compromisso });
    $('comp-editor').hidden = true; editandoCompromissoId = null;
    await carregarCompromissos(); verificarLembretesPagamentos();
    $('comp-status').textContent = 'Compromisso gravado.' + (compromisso.lembreteAtivo
      ? ' Lembrete programado para 1 dia antes do dia ' + compromisso.diaVencimento + ', às ' + compromisso.lembreteHora + '.' : '');
  } catch (e) { $('comp-resultado').textContent = e.message; }
};
async function excluirCompromisso(x) {
  if (!x) return;
  const ok = await confirmarAcao('Excluir compromisso?', x.nome + ' — ' + moeda(x.valor) + '.', 'Excluir', true);
  if (!ok) return;
  try { await api('compromisso-excluir', { id: x.id }); await carregarCompromissos(); $('comp-status').textContent = 'Compromisso excluído.'; }
  catch (e) { $('comp-status').textContent = e.message; }
}


/* ---------------- Lembretes de pagamentos ----------------
   Aviso 1 dia antes: faixa no Painel + notificação do aparelho (se a
   pessoa ativou) + e-mail automático pelo backend (gatilho horário). */
function vencimentoAmanha(comp, agora = new Date()) {
  const dia = Number(comp.diaVencimento) || 0;
  if (!dia) return null;
  const amanha = new Date(agora.getFullYear(), agora.getMonth(), agora.getDate() + 1);
  const ultimoDia = new Date(amanha.getFullYear(), amanha.getMonth() + 1, 0).getDate();
  if (amanha.getDate() !== Math.min(dia, ultimoDia)) return null;
  return amanha;
}
function pagamentosAmanha() {
  if (modoVisitante || ehConselho()) return [];
  return listaCompromissos.filter(x => compromissoAtivo(x) && x.lembreteAtivo)
    .map(x => ({ compromisso:x, vencimento:vencimentoAmanha(x) })).filter(x => x.vencimento);
}
function verificarLembretesPagamentos() {
  const caixa = $('lembretes-pagamentos'); if (!caixa) return;
  const itens = pagamentosAmanha();
  caixa.hidden = !itens.length;
  if (!itens.length) { caixa.innerHTML = ''; return; }
  caixa.innerHTML = '<strong>🔔 Pagamento amanhã</strong><ul>' + itens.map(({compromisso:x, vencimento}) =>
    '<li><strong>' + esc(x.nome) + '</strong> — ' + moeda(x.valor) + ' · vence ' +
    vencimento.toLocaleDateString('pt-BR') + '</li>').join('') + '</ul>' +
    '<button type="button" class="secundario" data-lembrete-compromissos>Ver compromissos</button>';
  const b = caixa.querySelector('[data-lembrete-compromissos]');
  if (b) b.onclick = () => mostrar('compromissos');
  // Notificação do aparelho: no máximo uma vez por compromisso/dia.
  if ('Notification' in window && Notification.permission === 'granted') {
    let avisados = {};
    try { avisados = JSON.parse(localStorage.getItem('tesouraria2-lembretes-avisados') || '{}'); } catch (e) {}
    itens.forEach(({compromisso:x, vencimento}) => {
      const chave = x.id + '|' + vencimento.toISOString().slice(0, 10);
      if (avisados[chave]) return;
      avisados[chave] = Date.now();
      const titulo = 'Pagamento amanhã — ' + x.nome;
      const opcoes = { body: moeda(x.valor) + ' · vence ' + vencimento.toLocaleDateString('pt-BR'),
        icon:'icone-192.png', tag:'tesouraria-pagamento-' + chave };
      if (navigator.serviceWorker && navigator.serviceWorker.ready) {
        navigator.serviceWorker.ready.then(reg => reg.showNotification(titulo, opcoes)).catch(() => new Notification(titulo, opcoes));
      } else new Notification(titulo, opcoes);
    });
    localStorage.setItem('tesouraria2-lembretes-avisados', JSON.stringify(avisados));
  }
}
async function atualizarStatusLembretes() {
  const el = $('comp-lembrete-status'); if (!el) return;
  if (modoVisitante) { el.textContent = 'Visitante: somente conhecer. Nenhum lembrete é programado.'; return; }
  try {
    const d = await api('lembretes-status');
    el.textContent = (d.gatilhoInstalado ? '✅ Lembretes por e-mail ativados' : '⚠️ Lembretes por e-mail ainda não ativados') +
      ' · ' + d.programados + ' pagamento(s) programado(s)' +
      (d.emailPadrao ? ' · e-mail padrão: ' + d.emailPadrao : '') + '.';
  } catch (e) { el.textContent = 'Aviso no aplicativo ativo. E-mail: ' + e.message; }
}
if ($('comp-notificacoes')) $('comp-notificacoes').onclick = async () => {
  const el = $('comp-lembrete-status');
  if (modoVisitante) { el.textContent = 'Visitante: somente conhecer.'; return; }
  if (!('Notification' in window)) { el.textContent = 'Este aparelho/navegador não oferece notificações. O aviso no aplicativo e o e-mail continuam valendo.'; return; }
  const permissao = await Notification.requestPermission();
  el.textContent = permissao === 'granted'
    ? '✅ Notificações ativadas neste aparelho. Você será avisado 1 dia antes ao abrir/usar o aplicativo.'
    : 'Notificações não autorizadas neste aparelho. O aviso no aplicativo e o e-mail continuam valendo.';
  verificarLembretesPagamentos();
};
if ($('comp-lembretes-ativar')) $('comp-lembretes-ativar').onclick = async () => {
  const el = $('comp-lembrete-status');
  if (modoVisitante) { el.textContent = 'Visitante: somente conhecer.'; return; }
  el.textContent = 'Ativando lembretes por e-mail…';
  try { await api('lembretes-instalar'); await atualizarStatusLembretes(); }
  catch (e) { el.textContent = e.message; }
};

/* ---------------- Logs ---------------- */
async function carregarLogs() {
  if (ehConselho()) return;
  $('log-status').textContent = 'Carregando…';
  try {
    const d = await api('logs');
    listaLogs = (d && d.itens) || [];
    $('log-status').textContent = listaLogs.length + ' registro(s).';
    renderizarLogs();
  } catch (e) { $('log-status').textContent = e.message; }
}
function renderizarLogs() {
  const filtro = semAcento($('log-filtro').value);
  const lista = listaLogs.filter(x => !filtro || semAcento([x.data, x.usuario, x.acao, x.detalhes].join(' ')).includes(filtro));
  $('log-lista').innerHTML = lista.map(x =>
    '<li><div class="item-texto"><span><strong>' + esc(x.acao) + '</strong> · ' + esc(x.usuario) + '</span>' +
    '<small class="muted">' + esc(x.data) + (x.detalhes ? ' · ' + esc(x.detalhes) : '') + '</small></div></li>'
  ).join('') || '<li>Nenhum registro encontrado.</li>';
}
$('log-filtro').addEventListener('input', renderizarLogs);

/* ---------------- Importar extrato (XLSX/PDF, leitura no aparelho) ---------------- */
function opcoesCategoria(tipo, selecionada) {
  return CATEGORIAS[tipo].map(c => '<option' + (c === selecionada ? ' selected' : '') + '>' + esc(c) + '</option>').join('');
}
function renderizarPreviaImportacao() {
  $('imp-previa').hidden = !itensImportacao.length;
  document.querySelector('.imp-tabela-wrap').style.display = '';
  $('imp-confirmar').hidden = false;
  $('imp-linhas').innerHTML = itensImportacao.map((x, i) =>
    '<tr data-imp="' + i + '">' +
    '<td><input type="checkbox" class="imp-selecionado"' + (x.duplicado ? '' : ' checked') + ' aria-label="Importar esta linha"></td>' +
    '<td><input type="date" class="imp-data" value="' + esc(x.data) + '"></td>' +
    '<td><input type="text" class="imp-descricao" maxlength="200" value="' + esc(x.descricao) + '"></td>' +
    '<td><select class="imp-tipo"><option value="receita"' + (x.tipo === 'receita' ? ' selected' : '') + '>Receita</option>' +
    '<option value="despesa"' + (x.tipo === 'despesa' ? ' selected' : '') + '>Despesa</option></select></td>' +
    '<td><select class="imp-categoria">' + opcoesCategoria(x.tipo, x.categoria) + '</select></td>' +
    '<td>' + (x.tipo === 'receita'
      ? '<input type="search" class="imp-membro" list="imp-membros-lista" autocomplete="off" placeholder="Buscar membro…" value="' + esc(x.membro || '') + '" data-anterior="' + esc(x.membro || '') + '">' +
        '<button type="button" class="botao-mini imp-membro-novo">＋ Novo membro</button>'
      : '<span class="muted">—</span>') + '</td>' +
    '<td><input type="number" class="imp-valor" inputmode="decimal" min="0.01" step="0.01" value="' + Number(x.valor).toFixed(2) + '"></td>' +
    '<td>' + (x.duplicado ? '<span class="selo selo-dup">⚠ já lançado</span><small class="muted">' + esc(x.motivoDuplicidade || '') + '</small>' : '<span class="selo selo-ativo">novo</span>') + '</td></tr>'
  ).join('');
  document.querySelectorAll('#imp-linhas tr').forEach(tr => {
    tr.querySelector('.imp-tipo').onchange = ev => {
      const tipo = ev.target.value;
      tr.querySelector('.imp-categoria').innerHTML = opcoesCategoria(tipo, Puro.sugerirCategoria(tr.querySelector('.imp-descricao').value, tipo));
      atualizarResumoImportacao();
    };
    const campoMembro = tr.querySelector('.imp-membro');
    if (campoMembro) {
      campoMembro.addEventListener('change', () => {
        const exato = membroExato(campoMembro.value);
        if (exato) {
          campoMembro.value = exato;
          const cat = tr.querySelector('.imp-categoria');
          if (!['Dízimo', 'Oferta', 'Ofertas Específicas'].includes(cat.value)) cat.value = 'Dízimo';
          const desc = tr.querySelector('.imp-descricao');
          desc.value = vincularMembroDescricao(desc.value, exato, campoMembro.dataset.anterior || '');
          campoMembro.dataset.anterior = exato;
        }
        atualizarResumoImportacao();
      });
      tr.querySelector('.imp-membro-novo').onclick = async () => {
        try {
          const nome = await cadastrarMembroNaHora(campoMembro, $('imp-resultado'));
          if (nome) campoMembro.dispatchEvent(new Event('change'));
        } catch (e) { $('imp-resultado').textContent = e.message; }
      };
    }
    tr.querySelectorAll('input,select').forEach(el => el.addEventListener('change', atualizarResumoImportacao));
  });
  atualizarResumoImportacao();
}
function itensSelecionadosImportacao() {
  return [...document.querySelectorAll('#imp-linhas tr')]
    .filter(tr => tr.querySelector('.imp-selecionado').checked)
    .map(tr => {
      const item = {
        tipo: tr.querySelector('.imp-tipo').value,
        data: tr.querySelector('.imp-data').value,
        descricao: tr.querySelector('.imp-descricao').value.trim(),
        categoria: tr.querySelector('.imp-categoria').value,
        membro: tr.querySelector('.imp-membro') ? (membroExato(tr.querySelector('.imp-membro').value) || tr.querySelector('.imp-membro').value.trim()) : '',
        valor: Math.round((Number(tr.querySelector('.imp-valor').value) || 0) * 100) / 100
      };
      if (item.membro && item.tipo === 'receita') {
        item.descricao = vincularMembroDescricao(item.descricao, item.membro,
          tr.querySelector('.imp-membro') ? tr.querySelector('.imp-membro').dataset.anterior || '' : '');
      }
      item.hash = hashExtrato(item); // recalcula após edição da prévia
      return item;
    })
    .filter(x => x.data && x.descricao && x.valor > 0);
}
function atualizarResumoImportacao() {
  const sel = itensSelecionadosImportacao();
  const rec = sel.filter(x => x.tipo === 'receita').reduce((s, x) => s + x.valor, 0);
  const des = sel.filter(x => x.tipo === 'despesa').reduce((s, x) => s + x.valor, 0);
  $('imp-resumo-texto').textContent = sel.length + ' de ' + itensImportacao.length + ' linha(s) selecionada(s) · Receitas ' + moedaReal(rec) + ' · Despesas ' + moedaReal(des) + (loteImportacao ? ' · Lote ' + loteImportacao : '');
}
$('imp-todos').onclick = () => { document.querySelectorAll('.imp-selecionado').forEach(c => { c.checked = true; }); atualizarResumoImportacao(); };
$('imp-nenhum').onclick = () => { document.querySelectorAll('.imp-selecionado').forEach(c => { c.checked = false; }); atualizarResumoImportacao(); };
$('imp-arquivo').onchange = async () => {
  const arquivo = $('imp-arquivo').files[0];
  $('imp-resultado').textContent = '';
  if (!arquivo) return;
  $('imp-status').textContent = 'Lendo ' + arquivo.name + ' neste aparelho…';
  itensImportacao = []; loteImportacao = ''; arquivoImportacao = null;
  renderizarPreviaImportacao();
  try {
    if (arquivo.size > 15 * 1024 * 1024) throw new Error('Arquivo maior que 15 MB. Envie um extrato mais leve (mês a mês).');
    const bytes = new Uint8Array(await arquivo.arrayBuffer());
    arquivoImportacao = { nome: arquivo.name,
      mime: arquivo.type || (arquivo.name.toLowerCase().endsWith('.pdf') ? 'application/pdf'
        : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
      base64: await lerArquivoBase64(arquivo) };
    const nome = arquivo.name.toLowerCase();
    if (nome.endsWith('.xlsx')) {
      const linhas = await lerXlsx(bytes);
      itensImportacao = linhasParaItensExtrato(linhas);
    } else if (nome.endsWith('.pdf')) {
      const texto = await extrairTextoPdf(bytes);
      itensImportacao = textoPdfParaItens(texto);
      if (!itensImportacao.length && !texto.trim()) {
        throw new Error('Não consegui extrair texto deste PDF (pode ser imagem escaneada ou usar fontes codificadas). Peça o extrato em XLSX ao banco, se possível.');
      }
    } else {
      throw new Error('Formato não suportado. Envie o extrato em XLSX ou PDF (arquivos .xls antigos precisam ser salvos como .xlsx).');
    }
    if (!itensImportacao.length) throw new Error('Nenhuma linha de lançamento foi reconhecida neste arquivo. Confira se é o extrato certo.');
    // Sugere membro do dízimo e confere duplicidade contra o já lançado.
    if (!listaMembros.length) { try { const op = await api('lancar-opcoes'); preencherMembros(op.membros || []); } catch (e) {} }
    itensImportacao = itensImportacao.map(x => classificarEntradaMembro(x, listaMembros));
    let existentes = [];
    try {
      const h = await api('extrato-hashes');
      existentes = ((h && h.hashes) || []).map(hashExtrato => ({ tipo: '', dataISO: '', valor: 0, descricao: '', hashExtrato }));
      // marcarDuplicidades compara tipo/data/valor antes do hash: usa os
      // hashes direto aqui para cobrir o ano inteiro sem baixar tudo.
      const conjunto = new Set((h && h.hashes) || []);
      itensImportacao = marcarDuplicidades(itensImportacao, []).map(x =>
        conjunto.has(x.hash) ? { ...x, duplicado: true, motivoDuplicidade: 'já lançado (extrato anterior)' } : x);
    } catch (e) {
      try { const d = await api('lancamentos', { limite: 500 }); existentes = (d && d.itens) || []; } catch (e2) {}
      itensImportacao = marcarDuplicidades(itensImportacao, existentes);
    }
    const agora = new Date();
    loteImportacao = 'LOTE-' + agora.toISOString().slice(0, 10).replace(/-/g, '') + '-' +
      String(agora.getHours()).padStart(2, '0') + String(agora.getMinutes()).padStart(2, '0') + String(agora.getSeconds()).padStart(2, '0') +
      '-' + Math.random().toString(16).slice(2, 6).toUpperCase();
    const dup = itensImportacao.filter(x => x.duplicado).length;
    $('imp-status').textContent = itensImportacao.length + ' linha(s) reconhecida(s) do extrato' +
      (dup ? ' · ' + dup + ' já lançada(s), desmarcada(s) para não duplicar' : ' · nenhuma duplicidade') +
      '. Confira categoria/membro e toque em Importar.';
    renderizarPreviaImportacao();
  } catch (e) {
    $('imp-status').textContent = e.message;
  }
};
$('imp-confirmar').onclick = async () => {
  const itens = itensSelecionadosImportacao();
  if (!itens.length) { $('imp-resultado').textContent = 'Selecione pelo menos uma linha válida.'; return; }
  const semMembro = itens.find(x => x.categoria === 'Dízimo' && !x.membro);
  if (semMembro) { $('imp-resultado').textContent = 'Dízimo sem membro: busque a pessoa na coluna Membro (ou cadastre um novo) em “' + semMembro.descricao + '”.'; return; }
  const foraDoRol = itens.find(x => x.membro && !membroExato(x.membro));
  if (foraDoRol) { $('imp-resultado').textContent = '“' + foraDoRol.membro + '” ainda não está no rol. Toque em “＋ Novo membro” na linha para cadastrar na hora.'; return; }
  $('imp-confirmar').disabled = true;
  $('imp-confirmar').textContent = 'Importando…';
  try {
    // Mesmo lote numa nova tentativa: reenvio não duplica.
    const d = await api('extrato-importar', { lote: { idLote: loteImportacao, itens,
      arquivo: arquivoImportacao, mesRef: mesRefPredominante(itens) } });
    $('imp-resultado').textContent = 'Importação concluída (lote ' + (d.idLote || loteImportacao) + '): ' +
      (d.inseridos ?? 0) + ' inserido(s), ' + (d.ignorados ?? 0) + ' ignorado(s) por já existirem.' +
      (d.documento ? ' Extrato arquivado como prova em Relatórios → Exportar documentos → Extratos bancários (' +
        nomeMesChave(d.documento.mesRef) + ').' : '');
    itensImportacao = []; loteImportacao = ''; arquivoImportacao = null; $('imp-arquivo').value = '';
    documentosCarregados = false;
    $('imp-linhas').innerHTML = ''; $('imp-resumo-texto').textContent = '';
    document.querySelector('.imp-tabela-wrap').style.display = 'none';
    $('imp-confirmar').hidden = true;
    $('imp-previa').hidden = false; // mantém só o resultado visível
    await atualizarPainelRelatorios(true); // leitura do cache do servidor, sem recalcular o ano
  } catch (e) {
    $('imp-resultado').textContent = e.message; // ex.: trava de escrita — prévia mantida p/ tentar de novo
  } finally {
    $('imp-confirmar').disabled = false;
    $('imp-confirmar').textContent = 'Importar selecionados agora';
  }
};



/* Gráficos SVG para PDF (sem biblioteca) */
function graficoBarrasPdf(titulo, itens, cor){
  const max=Math.max(1,...(itens||[]).map(x=>Math.abs(x.total||x.valor||0)));
  const barras=(itens||[]).map(x=>{const v=x.total||x.valor||0;const w=Math.max(2,Math.round(Math.abs(v)/max*320));
    return '<div class="pdf-barra"><span>'+esc(x.categoria||x.mes||'')+'</span><svg width="330" height="16"><rect width="'+w+'" height="14" rx="4" fill="'+cor+'"/></svg><strong>'+moedaReal(v)+'</strong></div>';}).join('');
  return '<h3>'+esc(titulo)+'</h3><div class="pdf-grafico">'+(barras||'<p>Sem dados.</p>')+'</div>';
}
function graficoMesesPdf(meses){
  const itens=(meses||[]).flatMap(m=>[{categoria:m.mes+' entradas',total:m.entradas},{categoria:m.mes+' saídas',total:m.saidas}]);
  return graficoBarrasPdf('Entradas e saídas mês a mês',itens,'#123a5c');
}

/* ---------------- PDF: relatórios e extrato (imprimir/salvar) ---------------- */
function folhaRelatorioHtml(titulo, corpoHtml) {
  return '<div class="folha-recibo folha-relatorio">' +
    '<div class="folha-cabecalho"><div><strong>Igreja Presbiteriana em Várzea do Poço</strong><small>Tesouraria IPVP 2.0 · ' +
    new Date().toLocaleDateString('pt-BR') + '</small></div></div>' +
    '<h2>' + esc(titulo) + '</h2>' + corpoHtml + '</div>';
}
function imprimirFolha(titulo, corpoHtml, opcoes) {
  if (modoVisitante) { mostrarToast('Visitante: somente conhecer o aplicativo.'); return; }
  const folha = (opcoes && opcoes.semCabecalho)
    ? '<div class="folha-recibo folha-relatorio folha-balanco-pnob">' + corpoHtml + '</div>'
    : folhaRelatorioHtml(titulo, corpoHtml).replace('<div class="folha-cabecalho">','<div class="folha-cabecalho"><img src="logo-ipvp-branca.png" alt="">');
  $('relatorio-impressao').innerHTML = folha;
  document.body.classList.add('imprimindo-relatorio');
  window.print();
  setTimeout(() => document.body.classList.remove('imprimindo-relatorio'), 600);
}
function gerarRelatorioMesAno() {
  const rel = dadosRelatorios || {}, rr = rel.resumo || {};
  const f = relatorioFiltrado();
  const tab = (t, itens) => '<h3>' + t + '</h3><table><thead><tr><th>Categoria</th><th>Total</th></tr></thead><tbody>' +
    ((itens || []).map(x => '<tr><td>' + esc(x.categoria) + '</td><td>' + moedaReal(x.total) + '</td></tr>').join('') ||
     '<tr><td colspan="2">Sem valores neste filtro.</td></tr>') + '</tbody></table>';
  const contaPdf = (f.periodo === 'mes' && !f.tipo && !f.categoria)
    ? contaRapidaMes(rr, $('rel-mes') ? $('rel-mes').value : '') : null;
  return { titulo:'Relatório da Tesouraria — ' + f.rotuloFiltro, tipoRelatorio:'relatorio', corpo:
    '<p><strong>Filtro:</strong> ' + esc(f.rotuloFiltro) + '</p>' +
    (contaPdf ? '<h3>Conta rápida do mês</h3><p style="font-size:1.1rem;line-height:1.6"><strong>' + esc(contaPdf.texto) + '</strong></p>' +
      '<table><tbody>' +
      '<tr><td>Saldo de ' + esc(contaPdf.nomeMesAnterior) + '</td><td>' + moedaReal(contaPdf.saldoAnterior) + '</td></tr>' +
      '<tr><td>+ Entradas de ' + esc(contaPdf.nomeMes) + '</td><td>' + moedaReal(contaPdf.entradas) + '</td></tr>' +
      '<tr><td>− Saídas de ' + esc(contaPdf.nomeMes) + '</td><td>' + moedaReal(contaPdf.saidas) + '</td></tr>' +
      '<tr><td>Saldo só de ' + esc(contaPdf.nomeMes) + '</td><td>' + moedaReal(contaPdf.saldoMes) + '</td></tr>' +
      '<tr class="folha-total"><td>= Saldo atual</td><td>' + moedaReal(contaPdf.saldoAtual) + '</td></tr>' +
      '</tbody></table>'
    : '<h3>Conta do filtro</h3><table><tbody>' +
      '<tr><td>Entradas no filtro</td><td>' + moedaReal(f.entradas) + '</td></tr>' +
      '<tr><td>− Saídas no filtro</td><td>' + moedaReal(f.saidas) + '</td></tr>' +
      '<tr class="folha-total"><td>= Saldo do filtro</td><td>' + moedaReal(f.saldoFiltro) + '</td></tr>' +
      '<tr><td>Saldo da conta antes do período</td><td>' + moedaReal(f.saldoAnteriorPeriodo) + '</td></tr>' +
      '<tr><td>Saldo da conta no fim do período</td><td>' + moedaReal(f.saldoFinalConta) + '</td></tr>' +
      '</tbody></table>') +
    (f.querReceita ? tab('Entradas por categoria', f.receitas) : '') +
    (f.querDespesa ? tab('Saídas por categoria', f.despesas) : '') +
    '<h3>Mês a mês no filtro</h3><table><thead><tr><th>Mês</th><th>Entradas</th><th>Saídas</th><th>Acumulado do filtro</th></tr></thead><tbody>' +
    (f.meses.map(m => '<tr><td>' + esc(nomeMesChave(m.mes)) + '</td><td>' + moedaReal(m.entradas) + '</td><td>' + moedaReal(m.saidas) + '</td><td>' + moedaReal(m.acumuladoFiltro) + '</td></tr>').join('') ||
     '<tr><td colspan="4">Sem meses neste filtro.</td></tr>') +
    '</tbody></table>' };
}

async function gerarExtratoTipo(tipo,titulo){
  let itens=listaLancamentos||[];
  try{const d=await api('lancamentos',{limite:5000});itens=(d&&d.itens)||itens;}catch(e){}
  const filtros = filtrosRelatorioTela();
  filtros.mesesBase = (((dadosRelatorios || {}).resumo || {}).meses || []).map(m => m.mes);
  const f = relatorioFiltrado();
  itens = filtrarLancamentosRelatorio(itens, filtros, tipo);
  const rec=itens.filter(x=>x.tipo==='receita').reduce((a,x)=>a+Number(x.valor||0),0);
  const des=itens.filter(x=>x.tipo==='despesa').reduce((a,x)=>a+Number(x.valor||0),0);
  return { titulo: titulo + ' — ' + f.rotuloFiltro, tipoRelatorio: tipo==='receita'?'receitas':tipo==='despesa'?'despesas':'lancamentos',
   corpo:'<p><strong>Filtro:</strong> ' + esc(f.rotuloFiltro) + ' · ' + itens.length + ' lançamento(s)</p>' +
   '<table><thead><tr><th>Data</th><th>Descrição</th><th>Categoria</th><th>Valor</th></tr></thead><tbody>'+
   (itens.map(x=>'<tr><td>'+esc(x.data||isoParaBR(x.dataISO))+'</td><td>'+esc(x.descricao)+'</td><td>'+esc(x.categoria||'')+'</td><td>'+(x.tipo==='despesa'?'− ':'+ ')+moeda(x.valor)+'</td></tr>').join('') ||
    '<tr><td colspan="4">Sem lançamentos neste filtro.</td></tr>') +
   '</tbody></table><table><tbody><tr><td>Total de entradas</td><td>'+moedaReal(rec)+'</td></tr><tr><td>Total de saídas</td><td>'+moedaReal(des)+'</td></tr><tr class="folha-total"><td>Saldo</td><td>'+moedaReal(rec-des)+'</td></tr></tbody></table>' };
}
async function imprimirExtratoTipo(tipo,titulo){ const r=await gerarExtratoTipo(tipo,titulo); imprimirFolha(r.titulo,r.corpo); }
function gerarExtratoLancamentos() {
  const titulo = $('lanc-titulo').textContent;
  const rec = listaLancamentos.filter(x => x.tipo === 'receita').reduce((s, x) => s + x.valor, 0);
  const des = listaLancamentos.filter(x => x.tipo === 'despesa').reduce((s, x) => s + x.valor, 0);
  return { titulo:'Extrato — ' + titulo, tipoRelatorio:'lancamentos', corpo:
    '<table><thead><tr><th>Data</th><th>Descrição</th><th>Categoria</th><th>Valor</th></tr></thead><tbody>' +
    listaLancamentos.map(x => '<tr><td>' + esc(x.data || isoParaBR(x.dataISO)) + '</td><td>' + esc(x.descricao) +
      '</td><td>' + esc(x.categoria || '') + '</td><td>' + (x.tipo === 'despesa' ? '− ' : '+ ') + moeda(x.valor) + '</td></tr>').join('') +
    '</tbody></table><table><tbody>' +
    '<tr><td>Total de entradas</td><td>' + moedaReal(rec) + '</td></tr>' +
    '<tr><td>Total de saídas</td><td>' + moedaReal(des) + '</td></tr>' +
    '<tr class="folha-total"><td>Saldo do período listado</td><td>' + moedaReal(rec - des) + '</td></tr></tbody></table>' };
}
$('lanc-pdf').onclick = () => { const r=gerarExtratoLancamentos(); imprimirFolha(r.titulo,r.corpo); };


/* Conselho Fiscal no modelo impresso (CONSELHO_FISCAL.pdf): balancete
   acumulado mês a mês até o mês escolhido, acompanhamento de
   compromissos/despesas fixas/parcelamentos, movimento financeiro do
   mês, detalhamento das saídas do mês e assinaturas nomeadas. */
async function dadosConselhoFiscal() {
  const rel = dadosRelatorios || {};
  const ano = $('conselho-ano') && $('conselho-ano').value ? $('conselho-ano').value
    : String(new Date().getFullYear());
  const ateMes = $('conselho-ate-mes') && $('conselho-ate-mes').value ? $('conselho-ate-mes').value : '12';
  const fim = ano + '-' + String(ateMes).padStart(2,'0');
  let despesas = (rel.despesasDetalhadas || []).slice();
  let compromissos = rel.compromissos || listaCompromissos || [];
  /* Sempre buscar fresco: cache por mês guardava lista vazia de antes dos
     lançamentos e o detalhamento nunca aparecia. */
  try {
    const d = await api('relatorios', { deMes: ano + '-01', ateMes: fim });
    if (d && Array.isArray(d.despesasDetalhadas) && d.despesasDetalhadas.length) despesas = d.despesasDetalhadas;
    if (d && Array.isArray(d.compromissos)) compromissos = d.compromissos;
  } catch(e) { /* mantém o que está em memória */ }
  /* Backend antigo pode não enviar despesasDetalhadas: pastor/tesoureira
     buscam as saídas lançamento a lançamento pela ação lancamentos. */
  const noPeriodo = despesas.filter(x => String(x.dataISO || dataParaISO(x.data)).slice(0,7) >= ano + '-01' &&
    String(x.dataISO || dataParaISO(x.data)).slice(0,7) <= fim);
  if (!noPeriodo.length && !ehConselho() && !modoVisitante) {
    try {
      const ultimoDia = new Date(Number(ano), Number(ateMes), 0).getDate();
      const d = await api('lancamentos', { tipo: 'despesa', limite: 5000,
        de: ano + '-01-01', ate: fim + '-' + String(ultimoDia).padStart(2,'0') });
      if (d && Array.isArray(d.itens) && d.itens.length) despesas = d.itens;
    } catch(e) { /* sem reserva: mostra o que houver */ }
  }
  return dadosConselhoFiscalModelo(rel, ano, ateMes, despesas, compromissos);
}
function tabelasConselhoFiscal(d, paraImprimir) {
  const m = paraImprimir ? moedaReal : moeda;
  const pct = v => modoVisitante && !paraImprimir ? '••%' :
    (Number(v || 0) * 100).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + '%';
  const nomeMesCap = d.nomeMes.charAt(0).toUpperCase() + d.nomeMes.slice(1);
  const balancete = '<h2 class="balanco-titulo conselho-titulo">CONSELHO FISCAL - BALANCETE ACUMULADO</h2>' +
    '<table class="balanco-tab conselho-balancete"><thead><tr><th>MÊS</th><th class="balanco-valor">ENTRADAS</th>' +
    '<th class="balanco-valor">SAÍDAS</th><th class="balanco-valor">SALDO P/ MÊS SEGUINTE</th></tr></thead><tbody>' +
    d.linhas.map(l => '<tr><td>' + esc(l.nomeMes.charAt(0).toUpperCase() + l.nomeMes.slice(1)) + ' / ' + d.ano + '</td>' +
      '<td class="balanco-valor valor-entrada">' + m(l.entradas) + '</td>' +
      '<td class="balanco-valor valor-saida">' + m(l.saidas) + '</td>' +
      '<td class="balanco-valor"><b>' + m(l.saldoSeguinte) + '</b></td></tr>').join('') +
    '</tbody></table>';
  const parcelamentos = '<h3>1. PARCELAMENTOS E INVESTIMENTOS EM ANDAMENTO</h3>' +
    '<table class="balanco-tab conselho-compromissos"><thead><tr><th>ITEM / CREDOR</th><th>PLANO</th>' +
    '<th class="balanco-valor">VALOR PARC.</th><th class="balanco-valor">TOTAL CONTRATADO</th><th>PAGAS</th>' +
    '<th class="balanco-valor">JÁ PAGO</th><th class="balanco-valor">SALDO DEVEDOR</th><th>RESTAM</th></tr></thead><tbody>' +
    (d.parcelamentos.map(x => '<tr><td><b>' + esc(x.nome) + '</b></td><td>' + esc(x.plano) + '</td>' +
      '<td class="balanco-valor">' + m(x.valorParcela) + '</td><td class="balanco-valor">' + m(x.totalContratado) + '</td>' +
      '<td>' + x.pagas + ' de ' + x.totalParcelas + '</td>' +
      '<td class="balanco-valor valor-entrada"><b>' + m(x.jaPago) + '</b></td>' +
      '<td class="balanco-valor valor-saida"><b>' + m(x.saldoDevedor) + '</b></td>' +
      '<td>' + x.restam + ' parc.</td></tr>').join('') ||
     '<tr><td colspan="8">Nenhum parcelamento em andamento.</td></tr>') + '</tbody></table>';
  const fixas = '<h3>2. ENCARGOS MINISTERIAIS E DESPESAS FIXAS (APURAÇÃO: ' +
    esc(nomeMesCap.toUpperCase()) + ' DE ' + d.ano + ')</h3>' +
    '<table class="balanco-tab conselho-compromissos"><thead><tr><th>DESPESA FIXA</th><th>BASE / PARÂMETRO</th>' +
    '<th class="balanco-valor">PREVISTO</th><th class="balanco-valor">PAGO EFETIVO</th>' +
    '<th class="balanco-valor">SALDO DO PERÍODO</th></tr></thead><tbody>' +
    (d.despesasFixas.map(x => '<tr><td><b>' + esc(x.nome) + '</b></td><td>' + esc(x.base) + '</td>' +
      '<td class="balanco-valor">' + m(x.previsto) + '</td>' +
      '<td class="balanco-valor' + (x.pagoEfetivo ? ' valor-entrada' : '') + '">' +
      (x.pagoEfetivo ? '<b>' + m(x.pagoEfetivo) + '</b>' : m(x.pagoEfetivo)) + '</td>' +
      '<td class="balanco-valor' + (x.saldoPeriodo > 0 ? ' valor-saida' : x.saldoPeriodo < 0 ? ' valor-negativo-azul' : '') + '">' +
      (x.saldoPeriodo ? '<b>' + (x.saldoPeriodo < 0 ? '-' + m(Math.abs(x.saldoPeriodo)) : m(x.saldoPeriodo)) + '</b>' : m(0)) +
      '</td></tr>').join('') ||
     '<tr><td colspan="5">Nenhuma despesa fixa cadastrada.</td></tr>') + '</tbody></table>';
  const acompanhamento = '<h2 class="balanco-titulo conselho-titulo">ACOMPANHAMENTO DE COMPROMISSOS, DESPESAS FIXAS E PARCELAMENTOS</h2>' +
    '<p>Período em Apuração: <strong>' + esc(nomeMesCap) + ' de ' + d.ano + '</strong></p>' + parcelamentos + fixas;
  const mov = d.movimento;
  const linha = (rotulo, valor, percentual, classe) =>
    '<tr' + (classe ? ' class="' + classe + '"' : '') + '><td>' + esc(rotulo) + '</td>' +
    '<td class="balanco-valor">' + m(valor) + '</td><td class="balanco-pct">' +
    (percentual == null ? '' : pct(percentual)) + '</td></tr>';
  const secao = rotulo => '<tr class="pnob-secao"><td colspan="3">' + esc(rotulo) + '</td></tr>';
  const movimento = '<div class="balanco-cab"><p><strong>Igreja Presbiteriana de Várzea do Poço-IPVP</strong> | CNPJ: 03.507.028/0001-08</p>' +
    '<p>Período: ' + String(d.ateMes).padStart(2,'0') + '/' + d.ano + ' | Emitido em: ' +
    new Date().toLocaleDateString('pt-BR') + '</p></div>' +
    '<h2 class="balanco-titulo conselho-titulo">MOVIMENTO FINANCEIRO ' +
    String(d.ateMes).padStart(2,'0') + '/' + d.ano + '</h2>' +
    '<table class="balanco-tab"><thead><tr><th>ITENS</th><th class="balanco-valor">VALORES</th>' +
    '<th class="balanco-pct">%</th></tr></thead><tbody>' +
    linha('Saldo Anterior:', mov.saldoAnterior, null) + secao('RECEITAS:') +
    mov.receitas.map(r => linha(r.rotulo + ':', r.valor, r.percentual)).join('') +
    linha('Total da Receita no Período:', mov.totalReceita, mov.totalReceita ? 1 : 0, 'folha-total') +
    linha('Grande Total:', mov.grandeTotal, null, 'folha-total') + secao('DESPESAS:') +
    mov.despesas.map(x => linha(x.rotulo + ':', x.valor, x.percentual)).join('') +
    linha('Total das Despesas no Período:', mov.totalDespesa, mov.percentualTotalDespesa, 'folha-total') +
    linha('Saldo-Período seguinte:', mov.saldoSeguinte, null) +
    linha('Grande Total:', mov.grandeTotal, null, 'folha-total') + '</tbody></table>';
  const detalhe = '<h2 class="balanco-titulo conselho-titulo">DETALHAMENTO DAS TRANSAÇÕES-SAÍDAS</h2>' +
    (d.detalhamento.map(g =>
      '<h3 class="balanco-categoria">' + esc(g.categoria) + '-Total: ' + m(g.total) + '</h3>' +
      '<table class="balanco-detalhe"><tbody>' +
      g.itens.map(x => '<tr><td>' + esc(x.data) + ' - ' + esc(x.descricao) + '</td>' +
        '<td class="balanco-valor">' + m(x.valor) + '</td></tr>').join('') +
      '</tbody></table>').join('') || '<p>Sem saídas detalhadas neste mês.</p>');
  return balancete + acompanhamento + movimento + detalhe;
}
async function gerarConselhoFiscal() {
  const d = await dadosConselhoFiscal();
  const titulo = 'Relatório - Conselho Fiscal — até ' +
    d.nomeMes.charAt(0).toUpperCase() + d.nomeMes.slice(1) + ' de ' + d.ano;
  const assinatura = (nome, cargo) =>
    '<div class="folha-assinatura"><span></span>' + esc(nome) + '<br><small>' + esc(cargo) + '</small></div>';
  return { titulo, tipoRelatorio: 'conselho', semCabecalho: true,
    corpo: tabelasConselhoFiscal(d, true) +
    '<div class="assinaturas-relatorio assinaturas-conselho-fiscal">' +
    assinatura(d.assinantes.tesoureira, 'Tesoureira') +
    d.assinantes.conselhoFiscal.map(nome => assinatura(nome, 'Conselho Fiscal')).join('') +
    '</div>' };
}

/* Áreas dentro de Relatórios: Presbitério, Conselho Fiscal e Conselho da Igreja. */
function preencherSelectMesAno(selMes, selAno, comTodoAno) {
  const meses = mesesResumoAtual();
  const anos = [...new Set(meses.map(m=>m.mes.slice(0,4)))];
  const ultimo = meses.length ? meses[meses.length-1].mes : new Date().toISOString().slice(0,7);
  if (selAno) {
    if (!selAno.value || !anos.includes(selAno.value)) selAno.value = ultimo.slice(0,4);
    selAno.innerHTML = anos.map(a=>'<option value="'+a+'"'+(a===selAno.value?' selected':'')+'>'+a+'</option>').join('');
  }
  if (selMes) {
    if (!comTodoAno && !selMes.value) selMes.value = ultimo.slice(5,7);
    selMes.innerHTML = (comTodoAno?'<option value="">Todo o Ano</option>':'') + NOMES_MESES_UI.map((nome,i)=>{
      const v=String(i+1).padStart(2,'0'); return '<option value="'+v+'"'+(v===selMes.value?' selected':'')+'>'+nome+'</option>';}).join('');
  }
}
function tabelaMovimentoHtml(mov, titulo) {
  const pct = v => modoVisitante ? '••%' : String(v).replace('.',',')+'%';
  const linha = (nome,valor,percentual,classe='')=>'<tr class="'+classe+'"><td>'+esc(nome)+'</td><td class="valor-coluna">'+moeda(valor)+'</td><td>'+(percentual==null?'':pct(percentual))+'</td></tr>';
  return '<h4>'+esc(titulo)+'</h4><table><thead><tr><th>Itens</th><th class="valor-coluna">Valores</th><th>%</th></tr></thead><tbody>'+
    linha('Saldo Anterior',mov.saldoAnterior,null)+
    '<tr class="pnob-secao"><td colspan="3">Receitas</td></tr>'+
    mov.receitas.map(x=>linha(x.categoria,x.total,x.percentual)).join('')+
    linha('Total da Receita',mov.totalReceita,100,'folha-total')+
    '<tr class="pnob-secao"><td colspan="3">Despesas</td></tr>'+
    mov.despesas.map(x=>linha(x.categoria,x.total,x.percentual)).join('')+
    linha('Total da Despesa',mov.totalDespesa,null,'folha-total')+
    linha('Saldo para o ano seguinte',mov.saldoSeguinte,null,'folha-total')+
    '</tbody></table>';
}
async function renderizarAreasRelatorio() {
  if (!$('pnob-previa') || !dadosRelatorios) return;
  if ($('presb-busca-card')) $('presb-busca-card').hidden = ehConselho();
  preencherSelectMesAno(null, $('pnob-ano'), false);
  preencherSelectMesAno($('conselho-ate-mes'), $('conselho-ano'), false);
  const mov = movimentoFinanceiro(dadosRelatorios, $('pnob-ano').value, '');
  $('pnob-previa').innerHTML = tabelaMovimentoHtml(mov, 'MOVIMENTO FINANCEIRO ANO ' + mov.ano);
  const d = await dadosConselhoFiscal();
  if ($('conselho-previa')) $('conselho-previa').innerHTML = tabelasConselhoFiscal(d,false);
  ['pnob-ano','conselho-ate-mes','conselho-ano'].forEach(id=>{ if($(id)) $(id).onchange=()=>renderizar(); });
}
async function filtrarPresbiterio() {
  if (ehConselho()) return;
  const de = $('presb-data-inicial').value, ate = $('presb-data-final').value;
  presbFiltro = { busca: $('presb-contribuinte').value.trim(), dataInicial: de, dataFinal: ate };
  objetivoRelatorio = 'igreja';
  if (de || ate) {
    $('rel-filtro-periodo').value = 'personalizado';
    if (de) $('rel-de').value = de.slice(0,7);
    if (ate) $('rel-ate').value = ate.slice(0,7);
  }
  $('rel-filtro-tipo').value = 'receita';
  $('rel-filtro-categoria').value = $('presb-categoria').value;
  renderizar();
  $('presb-resultado').innerHTML = '<p class="muted">Filtrando entradas…</p>';
  try {
    const d = await api('lancamentos', { tipo:'receita', limite:5000, de: de || '', ate: ate || '' });
    const filtros = filtrosRelatorioTela();
    filtros.mesesBase = mesesResumoAtual().map(m=>m.mes);
    const itens = filtrarLancamentosRelatorio((d&&d.itens)||[], filtros, 'receita')
      .slice().sort((a,b)=>String(a.dataISO||'').localeCompare(String(b.dataISO||'')));
    const total = itens.reduce((soma,x)=>soma+(Number(x.valor)||0),0);
    $('presb-resultado').innerHTML = '<table><thead><tr><th>Data</th><th>Nome</th><th>Categoria</th><th class="valor-coluna">Valor</th></tr></thead><tbody>'+
      (itens.map(x=>'<tr><td>'+esc(x.data||isoParaBR(x.dataISO))+'</td><td>'+esc(x.descricao||'')+'</td><td>'+esc(x.categoria||'')+'</td><td class="valor-coluna valor-entrada">'+moeda(x.valor)+'</td></tr>').join('') ||
       '<tr><td colspan="4">Sem entradas neste filtro.</td></tr>')+
      '<tr class="folha-total"><td colspan="3">Total ('+itens.length+' entrada(s))</td><td class="valor-coluna">'+moeda(total)+'</td></tr></tbody></table>'+
      '<p class="muted">Este filtro também vale para gerar o relatório abaixo.</p>';
  } catch(e){ $('presb-resultado').innerHTML = '<p class="erro">'+esc(e.message)+'</p>'; }
}
if ($('presb-filtrar')) $('presb-filtrar').onclick = filtrarPresbiterio;

/* Extrato anual Presbitério/PNOB no modelo oficial CSM-IPB salvo no app
   (modelo-pnob.xlsx): PDF replica a seção financeira do formulário;
   XLSX preenche o próprio arquivo do modelo, formatação intacta. */
function anoPnobEscolhido(){
  const ano=($('pnob-ano')&&$('pnob-ano').value)||($('rel-ano')?$('rel-ano').value:'');
  if (/^\d{4}$/.test(ano)) return Number(ano);
  const v=$('rel-mes')?$('rel-mes').value:''; const m=String(v).match(/^(\d{4})-/);
  return m?Number(m[1]):undefined;
}
function gerarPnobPdf(){
  const d=dadosPnob(dadosRelatorios||{},anoPnobEscolhido());
  const pct=v=>(Number(v||0)*100).toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2})+'%';
  const linha=(rotulo,valor,percentual,classe)=>'<tr'+(classe?' class="'+classe+'"':'')+'><td>'+esc(rotulo)+'</td><td>R$</td><td>'+moedaReal(valor).replace('R$ ','')+'</td><td>'+pct(percentual)+'</td></tr>';
  const bloco=(titulo,saldoAnt,pctSaldo,receitas,totalRec,grande,despesas,totalDes,saldoSeg)=>'<div class="pnob-bloco"><h3>'+esc(titulo)+'</h3><table class="pnob-tab"><thead><tr><th>ITENS</th><th></th><th>Valores</th><th>%</th></tr></thead><tbody>'+
    linha('Saldo - Ano anterior:',saldoAnt,pctSaldo)+
    '<tr class="pnob-secao"><td colspan="4">RECEITAS:</td></tr>'+
    receitas.map(r=>linha(r.rotulo,r.valor,r.percentual)).join('')+
    linha('Total da Receita Anual:',totalRec,totalRec?1:0,'folha-total')+
    linha('Grande Total:',grande,totalRec?1:0,'folha-total')+
    '<tr class="pnob-secao"><td colspan="4">DESPESAS:</td></tr>'+
    despesas.map(x=>linha(x.rotulo,x.valor,x.percentual)).join('')+
    linha('Total da Despesa Anual:',totalDes,grande?totalDes/grande:0,'folha-total')+
    linha('Saldo - Ano seguinte:',saldoSeg,grande?saldoSeg/grande:0)+
    linha('Grande Total:',totalDes+saldoSeg,grande?1:0,'folha-total')+
    '</tbody></table></div>';
  const p=d.previsao;
  return { titulo:'Informações Cadastrais e Estatísticas — PNOB '+d.ano, tipoRelatorio:'pnob-pdf', corpo:
    '<div class="pnob-cab"><p><strong>ANO:</strong> '+d.ano+' &nbsp; <strong>SÍNODO:</strong> NOROESTE DA BAHIA &nbsp; <strong>PRESBITÉRIO:</strong> PRESBITÉRIO NOROESTE DA BAHIA (PNOB)</p>'+
    '<p><strong>I - Identificação:</strong> IGREJA PRESBITERIANA EM VÁRZEA DO POÇO · Av. Durval Gama, 17 — Centro, Várzea do Poço-BA · CNPJ 03.507.028/0001-08</p></div>'+
    '<h3 class="pnob-titulo">IV - Informações Financeiras</h3><div class="pnob-grade">'+
    bloco('MOVIMENTO FINANCEIRO DO ANO ANTERIOR',d.saldoAnterior,d.percentualSaldoAnterior,d.receitas,d.totalReceita,d.grandeTotal,d.despesas,d.totalDespesa,d.saldoSeguinte)+
    bloco('PREVISÃO ORÇAMENTÁRIA AO PRÓXIMO EXERCÍCIO',p.saldoAnterior,p.percentualSaldoAnterior,p.receitas,p.totalReceita,p.grandeTotal,p.despesas,p.totalDespesa,p.saldoSeguinte)+
    '</div><p class="pnob-nota">Preenchido pela Tesouraria IPVP 2.0 a partir dos lançamentos do ano; previsão pelas fórmulas do modelo oficial. Identificação, estrutura e rol de membros constam do arquivo XLSX no modelo do Presbitério.</p>'+
    '<div class="pnob-final"><p><strong>VI - Informações Finais</strong></p><p>Secretário do Conselho: ADEVALDO MARQUES RIOS</p>'+
    '<p>Local: ______________________ &nbsp; Data: ____/____/________</p>'+
    '<div class="folha-assinatura"><span></span>Assinatura do Secretário do Conselho</div>'+
    '<p class="pnob-nota">CSM-IPB - 2021-v.8.0</p></div>' };
}

/* Balanco financeiro anual PNOB no modelo impresso (Relatorio PNOB):
   cabecalho, movimento, detalhamento das saidas e assinaturas. */
async function gerarBalancoPnobPdf(){
  const ano = anoPnobEscolhido();
  let detalhadas = (dadosRelatorios || {}).despesasDetalhadas || [];
  const anoBase = dadosPnob(dadosRelatorios || {}, ano).ano;
  if (!detalhadas.some(x => String(x.dataISO || '').startsWith(anoBase + '-'))) {
    try {
      const d = await api('relatorios', { deMes: anoBase + '-01', ateMes: anoBase + '-12' });
      if (d && Array.isArray(d.despesasDetalhadas)) detalhadas = d.despesasDetalhadas;
    } catch(e) { /* mantem o que ja esta em memoria */ }
  }
  const d = dadosBalancoPnob(dadosRelatorios || {}, ano, detalhadas);
  const pct = v => (Number(v || 0) * 100).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + '%';
  const linha = (rotulo, valor, percentual, classe) =>
    '<tr' + (classe ? ' class="' + classe + '"' : '') + '><td>' + esc(rotulo) + '</td><td class="balanco-valor">' +
    moedaReal(valor) + '</td><td class="balanco-pct">' + (percentual == null ? '' : pct(percentual)) + '</td></tr>';
  const secao = rotulo => '<tr class="pnob-secao"><td colspan="3">' + esc(rotulo) + '</td></tr>';
  const emitido = new Date().toLocaleDateString('pt-BR');
  const movimento = '<table class="balanco-tab"><thead><tr><th>ITENS</th><th class="balanco-valor">VALORES</th><th class="balanco-pct">%</th></tr></thead><tbody>' +
    linha('Saldo Anterior:', d.saldoAnterior, null) + secao('RECEITAS:') +
    d.receitas.map(r => linha(r.rotulo + ':', r.valor, r.percentual)).join('') +
    linha('Total da Receita no Período:', d.totalReceita, d.totalReceita ? 1 : 0, 'folha-total') +
    linha('Grande Total:', d.grandeTotal, null, 'folha-total') + secao('DESPESAS:') +
    d.despesas.map(x => linha(x.rotulo + ':', x.valor, x.percentual)).join('') +
    linha('Total das Despesas no Período:', d.totalDespesa, d.percentualTotalDespesa, 'folha-total') +
    linha('Saldo-Período seguinte:', d.saldoSeguinte, null) +
    linha('Grande Total:', d.grandeTotal, null, 'folha-total') + '</tbody></table>';
  const detalhe = d.detalhamento.map(g =>
    '<h3 class="balanco-categoria">' + esc(g.categoria) + '-Total: ' + moedaReal(g.total) + '</h3>' +
    '<table class="balanco-detalhe"><tbody>' +
    g.itens.map(x => '<tr><td>' + esc(x.data) + ' - ' + esc(x.descricao) + '</td><td class="balanco-valor">' + moedaReal(x.valor) + '</td></tr>').join('') +
    '</tbody></table>').join('') || '<p>Sem saídas detalhadas neste ano.</p>';
  return { titulo: 'Relatório PNOB — Balanço Financeiro Anual ' + d.ano, tipoRelatorio: 'pnob-balanco', semCabecalho: true,
    corpo: '<div class="balanco-cab"><p><strong>Igreja Presbiteriana de Várzea do Poço-IPVP</strong> | CNPJ: 03.507.028/0001-08</p>' +
    '<p>Período: ANO ' + d.ano + ' | Emitido em: ' + emitido + '</p></div>' +
    '<h2 class="balanco-titulo">MOVIMENTO FINANCEIRO ANO ' + d.ano + '</h2>' + movimento +
    '<h2 class="balanco-titulo">DETALHAMENTO DAS TRANSAÇÕES-SAÍDAS</h2>' + detalhe +
    '<div class="assinaturas-relatorio assinaturas-balanco">' +
    '<div class="folha-assinatura"><span></span>Tesoureiro(a)</div>' +
    '<div class="folha-assinatura"><span></span>Pastor</div>' +
    '<div class="folha-assinatura"><span></span>Conselho Fiscal</div></div>' };
}

async function gerarPnobXlsxBytes(){
  const d=dadosPnob(dadosRelatorios||{},anoPnobEscolhido());
  const resp=await fetch('modelo-pnob.xlsx');
  if(!resp.ok) throw new Error('Modelo PNOB não encontrado no aplicativo.');
  const modelo=new Uint8Array(await resp.arrayBuffer());
  return { d, bytes: await gerarXlsxPnob(modelo,d) };
}
async function baixarPnobXlsx(){
  if (modoVisitante) { mostrarToast('Visitante: somente conhecer o aplicativo.'); return; }
  const {d,bytes}=await gerarPnobXlsxBytes();
  const url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const a=document.createElement('a'); a.href=url; a.download='FINANCEIRO-'+d.ano+'-PNOB-IPVP.xlsx';
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),4000);
  mostrarToast('XLSX PNOB '+d.ano+' gerado no modelo oficial.');
}


/* Gerar relatório: imprimir/salvar PDF ou baixar XLSX do Presbitério. */
async function gerarRelatorioAtual(){
  if (objetivoRelatorio === 'conselho') return gerarConselhoFiscal();
  if (objetivoRelatorio === 'pnob') {
    const formato = $('rel-formato-pnob') ? $('rel-formato-pnob').value : 'balanco';
    return formato === 'pdf' ? gerarPnobPdf() : gerarBalancoPnobPdf();
  }
  return gerarRelatorioMesAno();
}
const btnRelPdf=document.getElementById('rel-pdf');
if(btnRelPdf) btnRelPdf.onclick=async()=>{
  const textoOriginal=btnRelPdf.textContent;
  try{
    btnRelPdf.disabled=true; btnRelPdf.textContent='Preparando…';
    if(objetivoRelatorio==='pnob' && $('rel-formato-pnob') && $('rel-formato-pnob').value==='xlsx'){
      await baixarPnobXlsx();
    }else{
      const r=await gerarRelatorioAtual(); imprimirFolha(r.titulo,r.corpo,{semCabecalho:!!r.semCabecalho});
    }
  }catch(e){ mostrarToast('Não consegui gerar: '+(e.message||e)); }
  finally{ btnRelPdf.disabled=false; btnRelPdf.textContent=textoOriginal; renderizar(); }
};


/* ---------------- Exportar documentos (pílula recolhida) ----------------
   Categorias: Documentos de despesas, Documentos de entradas, Recibos e
   Extratos bancários. Filtro Ano/Mês + busca por nome ou mês.
   Imprimir/exportar PDF e baixar os arquivos originais em ZIP. */
let docCategoria = '', listaDocumentos = [], docTotal = 0, docDeslocamento = 0;
let documentosCarregados = false, docAnos = [];
function filtrosDocumentosTela() {
  return { categoria: docCategoria,
    ano: $('doc-ano') ? $('doc-ano').value : '',
    mesNumero: $('doc-mes-numero') ? $('doc-mes-numero').value : '',
    busca: $('doc-busca') ? $('doc-busca').value.trim() : '' };
}
function rotuloCategoriaDocumento(id) {
  const c = CATEGORIAS_DOCUMENTO.find(x => x.id === id);
  return c ? c.rotulo : 'Documentos';
}
async function carregarDocumentos(mais) {
  if (ehConselho() || !$('doc-lista')) return;
  if (!docCategoria) { $('doc-status').textContent = 'Toque numa categoria para ver os documentos arquivados.'; return; }
  $('doc-status').textContent = 'Carregando documentos…';
  try {
    const d = await api('documentos', { ...filtrosDocumentosTela(), limite: 100,
      deslocamento: mais ? docDeslocamento : 0 });
    const itens = (d && d.itens) || [];
    listaDocumentos = mais ? listaDocumentos.concat(itens) : itens;
    docTotal = (d && d.total != null) ? d.total : listaDocumentos.length;
    docDeslocamento = listaDocumentos.length;
    documentosCarregados = true;
    // Anos disponíveis a partir dos meses arquivados.
    const anos = [...new Set(((d && d.meses) || []).map(m => String(m.mes).slice(0, 4)))].sort().reverse();
    if (anos.join() !== docAnos.join()) {
      docAnos = anos;
      const atual = $('doc-ano').value;
      $('doc-ano').innerHTML = '<option value="">Todos os anos</option>' +
        anos.map(a => '<option value="' + esc(a) + '"' + (a === atual ? ' selected' : '') + '>' + esc(a) + '</option>').join('');
    }
    const f = filtrosDocumentosTela();
    $('doc-status').textContent = rotuloCategoriaDocumento(docCategoria) + ': ' + docTotal + ' documento(s)' +
      (f.ano || f.mesNumero ? ' em ' + (f.mesNumero ? NOMES_MESES_UI[Number(f.mesNumero) - 1] + ' ' : '') + (f.ano || '') : '') +
      (f.busca ? ' · busca “' + f.busca + '”' : '') + '. Mostrando ' + listaDocumentos.length + '.';
    if ($('doc-mais')) $('doc-mais').hidden = !(d && d.temMais);
    renderizarDocumentos();
  } catch (e) { $('doc-status').textContent = e.message; }
}
function renderizarDocumentos() {
  const ul = $('doc-lista'); if (!ul) return;
  document.querySelectorAll('[data-doc-categoria]').forEach(b =>
    b.classList.toggle('ativo', b.dataset.docCategoria === docCategoria));
  ul.innerHTML = listaDocumentos.map((d, i) =>
    '<li><div class="item-texto"><span>' + esc(d.nome || 'Documento') + '</span>' +
    '<small class="muted">' + esc(ROTULOS_DOCUMENTO[d.tipo] || d.tipo) + ' · ' +
    esc(d.mesRef ? nomeMesChave(d.mesRef) : 'sem mês') +
    (d.descricao ? ' · ' + esc(d.descricao) : '') +
    (d.origem === 'legado' ? ' · já estava no sistema' : '') + '</small></div>' +
    '<div class="item-acoes">' +
    '<button type="button" class="botao-mini" data-doc-abrir="' + i + '">Abrir</button>' +
    '<button type="button" class="botao-mini" data-doc-imprimir-um="' + i + '">Imprimir / PDF</button>' +
    '<button type="button" class="botao-mini" data-doc-baixar-um="' + i + '">Baixar</button>' +
    '</div></li>').join('') ||
    '<li>Nenhum documento nesta categoria/filtro ainda. Extratos importados, recibos e comprovantes aparecem aqui automaticamente.</li>';
  ul.querySelectorAll('[data-doc-abrir]').forEach(b => b.onclick = () =>
    abrirDocumento(listaDocumentos[Number(b.dataset.docAbrir)]).catch(e => { $('doc-status').textContent = e.message; }));
  ul.querySelectorAll('[data-doc-imprimir-um]').forEach(b => b.onclick = () =>
    imprimirDocumentos([listaDocumentos[Number(b.dataset.docImprimirUm)]]).catch(e => { $('doc-status').textContent = e.message; }));
  ul.querySelectorAll('[data-doc-baixar-um]').forEach(b => b.onclick = () =>
    baixarDocumento(listaDocumentos[Number(b.dataset.docBaixarUm)]).catch(e => { $('doc-status').textContent = e.message; }));
}
function base64ParaBytes(base64) {
  const bin = atob(String(base64 || ''));
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}
function baixarBytes(bytes, nome, mime) {
  if (modoVisitante) { mostrarToast('Visitante: somente conhecer o aplicativo.'); return; }
  const url = URL.createObjectURL(new Blob([bytes], { type: mime || 'application/octet-stream' }));
  const a = document.createElement('a'); a.href = url; a.download = nome;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}
async function conteudoDocumento(doc) {
  const d = await api('documento-baixar', { id: doc.id });
  return d;
}
async function abrirDocumento(doc) {
  if (!doc) return;
  if (doc.tipo === 'recibo-criado') {
    const d = await conteudoDocumento(doc);
    if (d.recibo) { mostrar('recibos'); setTimeout(() => visualizarRecibo(d.recibo), 80); return; }
  }
  if (doc.url && !modoVisitante) { window.open(doc.url, '_blank', 'noopener'); return; }
  const d = await conteudoDocumento(doc);
  const bytes = base64ParaBytes(d.base64);
  const url = URL.createObjectURL(new Blob([bytes], { type: d.mime || doc.mime || 'application/pdf' }));
  window.open(url, '_blank', 'noopener');
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}
async function baixarDocumento(doc) {
  if (!doc) return;
  const d = await conteudoDocumento(doc);
  if (d.recibo) { imprimirDocumentos([doc]); return; }
  baixarBytes(base64ParaBytes(d.base64), d.nome || doc.nome || 'documento', d.mime || doc.mime);
  mostrarToast('Documento baixado: ' + (d.nome || doc.nome));
}
/* Folha de impressão/PDF: índice + cada documento numa página.
   Recibo criado vira a folha do recibo; foto entra inteira; PDF entra
   incorporado (o navegador imprime o conteúdo) e o original também pode
   ser baixado em ZIP, sem perda. */
async function imprimirDocumentos(documentos) {
  const lista = (documentos || []).filter(Boolean);
  if (!lista.length) { $('doc-status').textContent = 'Nenhum documento para imprimir neste filtro.'; return; }
  $('doc-status').textContent = 'Preparando ' + lista.length + ' documento(s) para imprimir/exportar PDF…';
  const f = filtrosDocumentosTela();
  const titulo = rotuloCategoriaDocumento(docCategoria) +
    (f.mesNumero || f.ano ? ' — ' + (f.mesNumero ? NOMES_MESES_UI[Number(f.mesNumero) - 1] + ' ' : '') + (f.ano || '') : '');
  let corpo = '<table><thead><tr><th>#</th><th>Documento</th><th>Tipo</th><th>Mês</th></tr></thead><tbody>' +
    lista.map((d, i) => '<tr><td>' + (i + 1) + '</td><td>' + esc(d.nome) + '</td><td>' +
      esc(ROTULOS_DOCUMENTO[d.tipo] || d.tipo) + '</td><td>' + esc(d.mesRef ? nomeMesChave(d.mesRef) : '') +
      '</td></tr>').join('') + '</tbody></table>';
  for (let i = 0; i < lista.length; i++) {
    const doc = lista[i];
    corpo += '<div class="doc-pagina"><h3>' + (i + 1) + '. ' + esc(doc.nome) + '</h3>' +
      '<p class="muted">' + esc(ROTULOS_DOCUMENTO[doc.tipo] || doc.tipo) + ' · ' +
      esc(doc.mesRef ? nomeMesChave(doc.mesRef) : '') + (doc.descricao ? ' · ' + esc(doc.descricao) : '') + '</p>';
    try {
      const d = await conteudoDocumento(doc);
      if (d.recibo) corpo += folhaReciboHtml(d.recibo);
      else if (String(d.mime || doc.mime).startsWith('image/')) {
        corpo += '<img class="doc-imagem" src="data:' + esc(d.mime || doc.mime) + ';base64,' + d.base64 + '" alt="' + esc(doc.nome) + '">';
      } else if ((d.mime || doc.mime) === 'application/pdf') {
        const url = URL.createObjectURL(new Blob([base64ParaBytes(d.base64)], { type: 'application/pdf' }));
        corpo += '<object class="doc-pdf" data="' + url + '" type="application/pdf">' +
          '<p>PDF: ' + esc(doc.nome) + ' — se não aparecer na impressão, baixe o arquivo original em “Baixar arquivos (ZIP)”.</p></object>';
      } else {
        corpo += '<p>Arquivo ' + esc(doc.nome) + ' (' + esc(d.mime || doc.mime || 'documento') +
          '): baixe o original em “Baixar arquivos (ZIP)” para anexar como prova.</p>';
      }
    } catch (e) {
      corpo += '<p>Não consegui carregar este documento agora: ' + esc(e.message) + '</p>';
    }
    corpo += '</div>';
  }
  $('doc-status').textContent = lista.length + ' documento(s) prontos. Na janela de impressão, escolha “Salvar como PDF” para exportar.';
  imprimirFolha(titulo, corpo);
}
async function baixarDocumentosZip() {
  if (!listaDocumentos.length) { $('doc-status').textContent = 'Nenhum documento para baixar neste filtro.'; return; }
  $('doc-status').textContent = 'Preparando ZIP com ' + listaDocumentos.length + ' documento(s)…';
  const entradas = new Map();
  const indice = ['Tesouraria IPVP 2.0 — ' + rotuloCategoriaDocumento(docCategoria), ''];
  for (let i = 0; i < listaDocumentos.length; i++) {
    const doc = listaDocumentos[i];
    indice.push((i + 1) + '. ' + doc.nome + ' · ' + (ROTULOS_DOCUMENTO[doc.tipo] || doc.tipo) +
      ' · ' + (doc.mesRef || '') + (doc.descricao ? ' · ' + doc.descricao : ''));
    try {
      const d = await conteudoDocumento(doc);
      if (d.recibo) {
        const html = '<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><title>' +
          esc(doc.nome) + '</title></head><body>' + folhaReciboHtml(d.recibo) + '</body></html>';
        entradas.set(nomeArquivoDocumento(doc, i).replace(/\.[^.]+$/, '') + '.html',
          new TextEncoder().encode(html));
      } else {
        entradas.set(nomeArquivoDocumento(doc, i), base64ParaBytes(d.base64));
      }
    } catch (e) { indice.push('   (não baixou: ' + e.message + ')'); }
  }
  entradas.set('00 - Indice.txt', new TextEncoder().encode(indice.join('\n')));
  const f = filtrosDocumentosTela();
  const nomeZip = 'documentos-' + (docCategoria || 'todos') +
    (f.ano ? '-' + f.ano : '') + (f.mesNumero ? '-' + f.mesNumero : '') + '.zip';
  baixarBytes(zipStore(entradas), nomeZip, 'application/zip');
  $('doc-status').textContent = 'ZIP baixado com ' + (entradas.size - 1) + ' documento(s) originais + índice.';
}
document.querySelectorAll('[data-doc-categoria]').forEach(b => b.onclick = () => {
  docCategoria = b.dataset.docCategoria;
  const envio = $('doc-envio-categoria'); if (envio) envio.value = docCategoria;
  renderizarDocumentos();
  carregarDocumentos(false).catch(() => {});
});
if ($('documentos-area')) $('documentos-area').addEventListener('toggle', ev => {
  if (ev.target.open && !ehConselho() && docCategoria && !documentosCarregados) carregarDocumentos(false).catch(() => {});
});
['doc-ano', 'doc-mes-numero'].forEach(id => { if ($(id)) $(id).onchange = () => carregarDocumentos(false).catch(() => {}); });
if ($('doc-buscar')) $('doc-buscar').onclick = () => carregarDocumentos(false).catch(() => {});
let docBuscaTimer = null;
if ($('doc-busca')) $('doc-busca').addEventListener('input', () => {
  clearTimeout(docBuscaTimer); docBuscaTimer = setTimeout(() => carregarDocumentos(false).catch(() => {}), 450);
});
if ($('doc-mais')) $('doc-mais').onclick = () => carregarDocumentos(true).catch(() => {});
if ($('doc-imprimir')) $('doc-imprimir').onclick = () => imprimirDocumentos(listaDocumentos).catch(e => { $('doc-status').textContent = e.message; });
if ($('doc-baixar-zip')) $('doc-baixar-zip').onclick = () => baixarDocumentosZip().catch(e => { $('doc-status').textContent = e.message; });
if ($('doc-envio-botao')) $('doc-envio-botao').onclick = async () => {
  const arquivo = $('doc-envio-arquivo').files[0];
  const categoria = $('doc-envio-categoria').value;
  const mesRef = $('doc-envio-mes').value;
  if (!arquivo) { $('doc-envio-status').textContent = 'Escolha o arquivo para arquivar.'; return; }
  if (!mesRef) { $('doc-envio-status').textContent = 'Escolha o mês de referência do documento.'; return; }
  const tipoPorCategoria = { despesas: 'comprovante', entradas: 'comprovante', recibos: 'recibo-importado', extratos: 'extrato' };
  $('doc-envio-botao').disabled = true;
  $('doc-envio-status').textContent = 'Arquivando ' + arquivo.name + '…';
  try {
    const base64 = await lerArquivoBase64(arquivo);
    const d = await api('documento-upload', { tipoDocumento: tipoPorCategoria[categoria] || 'comprovante',
      categoria, mesRef, nome: arquivo.name,
      mime: arquivo.type || (arquivo.name.toLowerCase().endsWith('.pdf') ? 'application/pdf'
        : arquivo.name.toLowerCase().endsWith('.xlsx')
          ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' : 'application/octet-stream'),
      base64, descricao: $('doc-envio-descricao').value.trim() });
    const doc = d && d.documento;
    $('doc-envio-status').textContent = doc && doc.jaArquivado
      ? 'Este arquivo já estava arquivado (' + nomeMesChave(doc.mesRef) + '); não duplicou.'
      : '✓ Documento arquivado em ' + rotuloCategoriaDocumento(categoria) + ' · ' + nomeMesChave(mesRef) + '.';
    $('doc-envio-arquivo').value = ''; $('doc-envio-descricao').value = '';
    docCategoria = categoria; documentosCarregados = false;
    await carregarDocumentos(false);
  } catch (e) { $('doc-envio-status').textContent = e.message; }
  finally { $('doc-envio-botao').disabled = false; }
};


/* ---------------- Histórico 2026 (relatório; conselho pode ver) ---------------- */
let listaHistoricoPdf = [];
async function carregarHistoricoPdf() {
  const area = $('hist-pdf'); if (!area) return;
  // PDF lançamento por lançamento: só pastor/tesoureira (backend também barra).
  if (modoVisitante || ehConselho()) { area.hidden = true; return; }
  area.hidden = false;
  $('hist-pdf-status').textContent = 'Carregando os PDFs de 2026…';
  try {
    const d = await api('documentos', { ano: '2026', busca: 'Relatório 2026', limite: 20 });
    listaHistoricoPdf = ((d && d.itens) || []).filter(x =>
      /relat[óo]rio 2026/i.test(x.nome || '') && /entradas|despesas/i.test(x.nome || ''))
      .sort((a, b) => String(a.nome).localeCompare(String(b.nome)));
    $('hist-pdf-status').textContent = listaHistoricoPdf.length
      ? listaHistoricoPdf.length + ' relatório(s) de 2026 guardado(s) para consulta.'
      : 'Nenhum PDF de 2026 encontrado ainda.';
    $('hist-pdf-lista').innerHTML = listaHistoricoPdf.map((doc, i) =>
      '<li><div class="item-texto"><span>' + esc(doc.nome) + '</span>' +
      '<small class="muted">' + esc(doc.descricao || 'Histórico 2026 em PDF') + '</small></div>' +
      '<div class="item-acoes">' +
      '<button type="button" class="botao-mini" data-hist-pdf-abrir="' + i + '">Abrir PDF</button>' +
      '<button type="button" class="botao-mini" data-hist-pdf-baixar="' + i + '">Baixar</button>' +
      '</div></li>').join('');
    $('hist-pdf-lista').querySelectorAll('[data-hist-pdf-abrir]').forEach(b => b.onclick = async () => {
      // Abre pelo backend (base64): não depende de login no Drive.
      const doc = listaHistoricoPdf[Number(b.dataset.histPdfAbrir)];
      const janela = window.open('', '_blank');
      try {
        const d = await conteudoDocumento(doc);
        const url = URL.createObjectURL(new Blob([base64ParaBytes(d.base64)],
          { type: d.mime || doc.mime || 'application/pdf' }));
        if (janela) janela.location = url; else window.open(url, '_blank', 'noopener');
        setTimeout(() => URL.revokeObjectURL(url), 120000);
      } catch (e) {
        if (janela) janela.close();
        $('hist-pdf-status').textContent = e.message;
      }
    });
    $('hist-pdf-lista').querySelectorAll('[data-hist-pdf-baixar]').forEach(b => b.onclick = () =>
      baixarDocumento(listaHistoricoPdf[Number(b.dataset.histPdfBaixar)])
        .catch(e => { $('hist-pdf-status').textContent = e.message; }));
  } catch (e) { $('hist-pdf-status').textContent = e.message; }
}
async function carregarHistorico() {
  carregarHistoricoPdf().catch(() => {});
  $('hist-status').textContent = 'Carregando…';
  try {
    dadosHistorico = await api('historico-2026');
    preencherCategoriasHistorico();
    $('hist-status').textContent = modoVisitante ? 'Visitante: números e dados bloqueados.' : (dadosHistorico.arquivado
      ? 'Arquivo morto: valores da aba Historico_2026.'
      : 'Prévia calculada dos lançamentos de 2026 (ainda não arquivado).');
    renderizarHistorico();
  } catch (e) { $('hist-status').textContent = e.message; }
}
function preencherCategoriasHistorico() {
  if (!dadosHistorico) return;
  const atual = $('hist-categoria').value;
  const grupo = (rotulo, itens) => (itens && itens.length)
    ? '<optgroup label="' + rotulo + '">' + itens.map(x => '<option>' + esc(x.categoria) + '</option>').join('') + '</optgroup>' : '';
  $('hist-categoria').innerHTML = '<option value="">Todas as categorias</option>' +
    grupo('Entradas', dadosHistorico.porCategoria && dadosHistorico.porCategoria.entradas) +
    grupo('Saídas', dadosHistorico.porCategoria && dadosHistorico.porCategoria.saidas);
  const existe = [...$('hist-categoria').options].some(o => o.value === atual);
  $('hist-categoria').value = existe ? atual : '';
}
function filtrosHistorico() {
  return { busca: $('hist-busca').value.trim(), mes: $('hist-mes').value,
    categoria: $('hist-categoria').value, tipo: $('hist-tipo').value };
}
function renderizarHistorico() {
  if (!dadosHistorico || !$('hist-conteudo')) return;
  const t = dadosHistorico.totais || {};
  $('hist-entradas').textContent = moeda(t.entradas);
  $('hist-saidas').textContent = moeda(t.saidas);
  $('hist-saldo').textContent = moeda(t.saldo);
  $('hist-aviso').hidden = !dadosHistorico.aviso;
  $('hist-aviso').textContent = dadosHistorico.aviso || '';
  const f = filtrosHistorico();
  const r = filtrarHistorico(dadosHistorico.linhas || [], f);
  const filtrando = !!(f.busca || f.mes || f.categoria || f.tipo);
  $('hist-filtro-resumo').textContent = filtrando
    ? 'Filtro: ' + r.linhas.length + ' linha(s) · Entradas ' + moeda(r.totais.entradas) +
      ' · Saídas ' + moeda(r.totais.saidas) + ' · Saldo ' + moeda(r.totais.saldo)
    : 'Mostrando o ano todo (' + r.linhas.length + ' linha(s) agregada(s) por categoria e mês).';
  const tabelaCategorias = (titulo, itens) => '<h3>' + titulo + '</h3><div class="tabela-wrap"><table>' +
    '<thead><tr><th>Categoria</th><th>Total</th></tr></thead><tbody>' +
    ((itens || []).map(x => '<tr><td>' + esc(x.categoria) + '</td><td><b>' + moeda(x.total) + '</b></td></tr>').join('') ||
      '<tr><td colspan="2">Sem valores neste filtro.</td></tr>') + '</tbody></table></div>';
  const tabelaMeses = '<h3>Mês a mês</h3><div class="tabela-wrap"><table>' +
    '<thead><tr><th>Mês</th><th>Entradas</th><th>Saídas</th><th>Saldo</th></tr></thead><tbody>' +
    r.meses.map(m => '<tr><td>' + esc(m.nome) + '</td><td>' + moeda(m.entradas) + '</td><td>' +
      moeda(m.saidas) + '</td><td><b>' + moeda(m.saldo) + '</b></td></tr>').join('') + '</tbody></table></div>';
  const tabelaLinhas = '<h3>Detalhe por categoria e mês</h3><div class="tabela-wrap"><table>' +
    '<thead><tr><th>Mês</th><th>Tipo</th><th>Categoria</th><th>Total</th></tr></thead><tbody>' +
    (r.linhas.map(l => '<tr><td>' + esc((MESES_HISTORICO[l.mes - 1] || {}).nome || l.mes) + '</td><td>' +
      (l.tipo === 'receita' ? 'Entrada' : 'Saída') + '</td><td>' + esc(l.categoria) + '</td>' +
      '<td><b class="' + (l.tipo === 'receita' ? 'valor-rec' : 'valor-des') + '">' + moeda(l.total) + '</b></td></tr>').join('') ||
      '<tr><td colspan="4">Nenhuma linha neste filtro.</td></tr>') + '</tbody></table></div>';
  $('hist-conteudo').innerHTML =
    tabelaCategorias('Entradas por categoria', r.porCategoria.entradas) +
    tabelaCategorias('Saídas por categoria', r.porCategoria.saidas) +
    tabelaMeses + tabelaLinhas;
}
let histBuscaTimer = null;
$('hist-busca').addEventListener('input', () => { clearTimeout(histBuscaTimer); histBuscaTimer = setTimeout(renderizarHistorico, 250); });
['hist-mes', 'hist-categoria', 'hist-tipo'].forEach(id => { $(id).onchange = renderizarHistorico; });
$('hist-filtros').onsubmit = ev => { ev.preventDefault(); renderizarHistorico(); };
$('hist-limpar').onclick = () => {
  $('hist-busca').value = ''; $('hist-mes').value = ''; $('hist-categoria').value = ''; $('hist-tipo').value = '';
  renderizarHistorico();
};
$('hist-voltar').onclick = () => mostrar(origemHistorico || 'mais');

/* ---------------- Saldo 2026 — abertura de 2027 (só pastor) ---------------- */
async function carregarSaldoAbertura() {
  if (papel !== 'pastor' && !modoVisitante) return;
  $('saldo-status').textContent = 'Carregando prévia…';
  try {
    dadosSaldoAbertura = await api('saldo-abertura-2026', { modo: 'previa' });
    $('saldo-status').textContent = dadosSaldoAbertura.aviso || '';
    renderizarSaldoAbertura();
  } catch (e) { $('saldo-status').textContent = e.message; }
}
function renderizarSaldoAbertura() {
  if (!dadosSaldoAbertura || !$('saldo-previa')) return;
  const d = dadosSaldoAbertura;
  $('saldo-previa').innerHTML =
    '<dt>Valor sugerido (saldo 2026)</dt><dd>' + moeda(d.valorSugerido) + '</dd>' +
    '<dt>Data do lançamento</dt><dd>' + esc(d.data || SALDO_ABERTURA_2026.data) + '</dd>' +
    '<dt>Categoria</dt><dd>' + esc(d.categoria || SALDO_ABERTURA_2026.categoria) + '</dd>' +
    '<dt>Descrição</dt><dd>' + esc(d.descricao || SALDO_ABERTURA_2026.descricao) + '</dd>' +
    '<dt>Fonte do saldo</dt><dd>' + (d.fonteHistorico === 'arquivado' ? 'Histórico 2026 arquivado' : 'Prévia do Histórico 2026 (ainda não arquivado)') + '</dd>' +
    '<dt>Escrita</dt><dd>' + (d.escritaAtivada ? 'Ativada' : 'Desativada nesta fase — confirmar não grava') +
      (d.ambiente ? ' · ' + esc(d.ambiente) : '') + '</dd>';
  const existente = d.existente;
  $('saldo-existente').hidden = !existente;
  if (existente) {
    $('saldo-existente').textContent = 'O Saldo 2026 já foi lançado (ID ' + existente.id + ', ' +
      existente.data + ', ' + moeda(existente.valor) + '). Uma nova confirmação será recusada por duplicidade.';
  }
  $('saldo-confirmar').disabled = modoVisitante || !!existente || enviandoSaldoAbertura;
  $('saldo-preencher').disabled = modoVisitante || !!existente;
}
$('saldo-preencher').onclick = () => {
  if (modoVisitante || !dadosSaldoAbertura) return;
  const valor = Number(dadosSaldoAbertura.valorSugerido) || 0;
  if (valor <= 0) {
    $('saldo-resultado').textContent = 'O saldo calculado de 2026 não é positivo: não lance a abertura sem tratar manualmente com a tesouraria.';
    return;
  }
  $('saldo-valor').value = valor.toFixed(2); // revelação explícita, a pedido do pastor
  $('saldo-resultado').textContent = '';
};
$('saldo-form').onsubmit = async ev => {
  ev.preventDefault();
  if (modoVisitante || papel !== 'pastor' || enviandoSaldoAbertura) return;
  const validacao = validarSaldoAbertura({
    valor: $('saldo-valor').value, confirmado: $('saldo-confirmado').checked,
    data: SALDO_ABERTURA_2026.dataISO, categoria: SALDO_ABERTURA_2026.categoria,
    descricao: SALDO_ABERTURA_2026.descricao
  });
  if (!validacao.ok) { $('saldo-resultado').textContent = validacao.erros.join(' '); return; }
  const ok = await confirmarAcao('Confirmar o Saldo 2026?',
    'Lançar receita de ' + moedaReal(validacao.valor) + ' em ' + SALDO_ABERTURA_2026.data +
    ', categoria "' + SALDO_ABERTURA_2026.categoria + '", descrição "' + SALDO_ABERTURA_2026.descricao +
    '". Só confirme na virada, depois de fechar 2026. Se já existir, o servidor recusa a duplicidade.',
    'Confirmar lançamento');
  if (!ok) return;
  enviandoSaldoAbertura = true; renderizarSaldoAbertura();
  try {
    const d = await api('saldo-abertura-2026', { modo: 'confirmar', confirmado: true, ...validacao.lancamento });
    $('saldo-resultado').textContent = 'Saldo 2026 lançado. ID ' + d.id + ' · ' + d.data + ' · ' + moedaReal(d.valor) + '.';
    $('saldo-confirmado').checked = false; $('saldo-valor').value = '';
    await carregarSaldoAbertura(); // prévia passa a mostrar "já lançado"
    await atualizarPainelRelatorios();
  } catch (e) {
    $('saldo-resultado').textContent = e.message; // travas/duplicidade — nada gravado
  } finally {
    enviandoSaldoAbertura = false; renderizarSaldoAbertura();
  }
};


/* ---------------- Usuários e senhas (administração, só pastor) ----------------
   Criar/alterar login, nome, perfil, senha e ativo. O servidor exige o
   papel pastor E a senha atual a cada alteração; trocar senha/perfil ou
   desativar derruba as sessões daquele usuário (versaoAuth no backend). */
const ROTULOS_PAPEL = { pastor:'Pastor · acesso total', tesoureira:'Tesoureira · lançar e relatórios', conselho:'Conselho · somente relatórios' };
let usuariosAdmin = [], recuperacoesAdmin = [], usuarioEditandoOriginal = '';
function renderizarUsuarios() {
  const lista = $('usuarios-lista'); if (!lista) return;
  lista.innerHTML = usuariosAdmin.map(u =>
    '<li class="usuario-item' + (u.ativo ? '' : ' usuario-inativo') + '">' +
    '<span class="usuario-info"><strong>' + esc(u.nome) + (u.ehVoce ? ' (você)' : '') + '</strong>' +
    '<small>' + esc(u.usuario) + ' · ' + esc(ROTULOS_PAPEL[u.papel] || u.papel) +
    (u.ativo ? '' : ' · DESATIVADO') + (u.temSenha ? '' : ' · sem senha') + '</small></span>' +
    '<button type="button" class="secundario pequeno" data-editar-usuario="' + esc(u.usuario) + '">Editar</button></li>'
  ).join('') || '<li class="muted">Nenhum usuário.</li>';
  lista.querySelectorAll('[data-editar-usuario]').forEach(b =>
    b.onclick = () => editarUsuario(b.dataset.editarUsuario));
}

function renderizarRecuperacoes() {
  const caixa = $('recuperacoes-pendentes'), lista = $('recuperacoes-lista');
  if (!caixa || !lista) return;
  caixa.hidden = !recuperacoesAdmin.length;
  lista.innerHTML = recuperacoesAdmin.map(r =>
    '<li class="usuario-item"><span class="usuario-info"><strong>' + esc(r.nome) + '</strong>' +
    '<small>' + esc(r.usuario) + ' · ' + esc(ROTULOS_PAPEL[r.papel] || r.papel) +
    (r.criadoEm ? ' · pedido em ' + esc(new Date(r.criadoEm).toLocaleString('pt-BR')) : '') +
    (r.contato ? ' · contato: ' + esc(r.contato) : '') +
    (r.mensagem ? ' · ' + esc(r.mensagem) : '') + '</small></span>' +
    '<span class="recuperacao-acoes">' +
    '<button type="button" class="secundario pequeno" data-recuperacao-analisar="' + esc(r.usuario) + '">Analisar e redefinir</button>' +
    '<button type="button" class="secundario pequeno perigo-texto" data-recuperacao-recusar="' + esc(r.id) + '" data-usuario="' + esc(r.usuario) + '">Recusar pedido</button>' +
    '</span></li>').join('');
  lista.querySelectorAll('[data-recuperacao-analisar]').forEach(b => b.onclick = () => {
    editarUsuario(b.dataset.recuperacaoAnalisar);
    $('usuario-resultado').textContent = 'Pedido de recuperação: defina a senha nova e confirme com a sua senha atual para aprovar. Para não fazer, use “Recusar pedido”.';
    $('usuario-senha').focus();
  });
  lista.querySelectorAll('[data-recuperacao-recusar]').forEach(b => b.onclick = async () => {
    const senhaAtual = $('usuario-senha-atual').value;
    if (!senhaAtual) {
      $('usuario-resultado').textContent = 'Para recusar, confirme com a sua senha atual de pastor no formulário abaixo.';
      $('usuario-senha-atual').focus(); return;
    }
    const ok = await confirmarAcao('Recusar pedido',
      'Recusar o pedido de recuperação de "' + b.dataset.usuario + '"? A senha atual continua a mesma.',
      'Recusar pedido', true);
    if (!ok) return;
    try {
      const d = await api('recuperacao-senha-resolver',
        { id: b.dataset.recuperacaoRecusar, usuario: b.dataset.usuario, senhaAtual });
      recuperacoesAdmin = d.recuperacoes || []; renderizarRecuperacoes();
      $('usuario-senha-atual').value = '';
      $('usuario-resultado').textContent = 'Pedido recusado. Nenhuma senha foi trocada.';
      mostrarToast('Pedido recusado.');
    } catch (e) { $('usuario-resultado').textContent = e.message; }
  });
}
async function carregarUsuarios() {
  if (papel !== 'pastor' || modoVisitante) return;
  $('usuarios-status').textContent = 'Carregando…';
  try {
    const d = await api('usuarios-listar');
    usuariosAdmin = d.itens || []; recuperacoesAdmin = d.recuperacoes || [];
    renderizarRecuperacoes();
    $('usuarios-status').textContent = usuariosAdmin.length + ' usuário(s). Toque em Editar ou crie um novo abaixo.';
    renderizarUsuarios();
  } catch (e) { $('usuarios-status').textContent = e.message; }
}
function limparFormularioUsuario() {
  usuarioEditandoOriginal = '';
  $('usuario-form-titulo').textContent = 'Novo usuário';
  $('usuario-nome').value = ''; $('usuario-login').value = '';
  $('usuario-papel').value = 'tesoureira'; $('usuario-senha').value = '';
  $('usuario-ativo').checked = true; $('usuario-senha-atual').value = '';
  $('usuario-senha-ajuda').textContent = 'Mínimo de 8 caracteres, com letras e números.';
  $('usuario-excluir').hidden = true; $('usuario-resultado').textContent = '';
}
function editarUsuario(login) {
  const u = usuariosAdmin.find(x => x.usuario === login); if (!u) return;
  usuarioEditandoOriginal = u.usuario;
  $('usuario-form-titulo').textContent = 'Editar: ' + u.nome;
  $('usuario-nome').value = u.nome; $('usuario-login').value = u.usuario;
  $('usuario-papel').value = u.papel; $('usuario-senha').value = '';
  $('usuario-ativo').checked = !!u.ativo; $('usuario-senha-atual').value = '';
  $('usuario-senha-ajuda').textContent = 'Deixe em branco para manter a senha atual. Preencha só para redefinir (mínimo de 8, com letras e números).';
  $('usuario-excluir').hidden = !!u.ehVoce;
  $('usuario-resultado').textContent = u.ehVoce
    ? 'Este é o seu acesso: dá para mudar nome e senha (trocar a senha pede login de novo), mas não rebaixar, desativar nem excluir.'
    : '';
  $('usuario-form').scrollIntoView({ behavior:'smooth', block:'start' });
}
if ($('usuario-novo')) $('usuario-novo').onclick = limparFormularioUsuario;
if ($('usuario-form')) $('usuario-form').onsubmit = async ev => {
  ev.preventDefault();
  if (papel !== 'pastor' || modoVisitante) return;
  const dados = { usuarioOriginal: usuarioEditandoOriginal,
    usuario: $('usuario-login').value.trim().toLowerCase(),
    nome: $('usuario-nome').value.trim(), papel: $('usuario-papel').value,
    ativo: $('usuario-ativo').checked, senhaNova: $('usuario-senha').value,
    senhaAtual: $('usuario-senha-atual').value };
  if (!dados.senhaAtual) { $('usuario-resultado').textContent = 'Confirme com a sua senha atual de pastor.'; return; }
  $('usuario-salvar').disabled = true;
  try {
    const d = await api('usuario-salvar', dados);
    usuariosAdmin = d.itens || usuariosAdmin; recuperacoesAdmin = d.recuperacoes || recuperacoesAdmin;
    renderizarUsuarios(); renderizarRecuperacoes();
    $('usuario-senha').value = ''; $('usuario-senha-atual').value = '';
    if (d.relogar) {
      $('usuario-resultado').textContent = 'Sua senha foi trocada. Entre novamente com a senha nova.';
      apagarAcessoSalvo(); token = ''; papel = '';
      setTimeout(() => location.reload(), 1200); return;
    }
    usuarioEditandoOriginal = d.usuario;
    $('usuario-form-titulo').textContent = 'Editar: ' + d.nome;
    $('usuario-excluir').hidden = d.usuario === (usuariosAdmin.find(u => u.ehVoce) || {}).usuario;
    $('usuario-resultado').textContent = 'Usuário salvo: ' + d.usuario + ' · ' + (ROTULOS_PAPEL[d.papel] || d.papel) + (d.ativo ? ' · ativo.' : ' · desativado.');
    mostrarToast('Usuário salvo.');
  } catch (e) { $('usuario-resultado').textContent = e.message; }
  finally { $('usuario-salvar').disabled = false; }
};
if ($('usuario-excluir')) $('usuario-excluir').onclick = async () => {
  if (papel !== 'pastor' || modoVisitante || !usuarioEditandoOriginal) return;
  const senhaAtual = $('usuario-senha-atual').value;
  if (!senhaAtual) { $('usuario-resultado').textContent = 'Confirme com a sua senha atual de pastor para excluir.'; return; }
  const ok = await confirmarAcao('Excluir usuário',
    'Excluir o acesso "' + usuarioEditandoOriginal + '"? A pessoa não conseguirá mais entrar. Para só bloquear por um tempo, desmarque "Acesso ativo" e salve.',
    'Excluir', true);
  if (!ok) return;
  try {
    const d = await api('usuario-excluir', { usuario: usuarioEditandoOriginal, senhaAtual });
    usuariosAdmin = d.itens || usuariosAdmin; recuperacoesAdmin = d.recuperacoes || recuperacoesAdmin;
    renderizarUsuarios(); renderizarRecuperacoes();
    limparFormularioUsuario();
    $('usuario-resultado').textContent = 'Usuário excluído.';
    mostrarToast('Usuário excluído.');
  } catch (e) { $('usuario-resultado').textContent = e.message; }
};

/* ---------------- Atualização do aplicativo (PWA) ----------------
   FIN14: versão visível na tela, checagem forçada ao abrir/voltar e
   botão em Mais para atualizar/limpar o cache. Antes o tablet ficou
   preso numa versão antiga: ninguém chamava skipWaiting nem update(). */
const VERSAO_APP = '20270101-tesouraria2-45';
document.querySelectorAll('[data-versao-app]').forEach(el => {
  el.textContent = 'Versão 2.0 · 2027 · atualização ' + VERSAO_APP.slice(-2) + ' (' + VERSAO_APP + ')';
});
/* Novidades pontuadas: a cada atualização publicada, troque VERSAO_APP
   e esta lista — a telinha aparece uma vez, após o login (nunca no
   login limpo nem para o visitante). */
const NOVIDADES_ATUALIZACAO = [
  'Lançamento mais ágil: salvou, já pode lançar o próximo — os totais ajustam na hora e a conferência roda em segundo plano.',
  'Depois de salvar, o cursor volta sozinho para o próximo lançamento.'
];
function mostrarNovidadesAtualizacao() {
  if (modoVisitante || !$('novidades')) return;
  try {
    if (localStorage.getItem('tesouraria2-novidades-vista') === VERSAO_APP) return;
  } catch (e) {}
  $('novidades-lista').innerHTML = NOVIDADES_ATUALIZACAO.map(x => '<li>' + esc(x) + '</li>').join('');
  $('novidades').hidden = false;
  $('novidades-ok').focus();
}
if ($('novidades-ok')) $('novidades-ok').onclick = () => {
  try { localStorage.setItem('tesouraria2-novidades-vista', VERSAO_APP); } catch (e) {}
  $('novidades').hidden = true;
};
let registroSW = null, ultimaChecagemSW = 0, recarregandoPorAtualizacao = false;
function aplicarAtualizacaoSW() {
  // Manda a versão nova assumir; o controllerchange recarrega uma vez.
  const alvo = registroSW && (registroSW.waiting || registroSW.installing);
  if (alvo) { alvo.postMessage('SKIP_WAITING'); return true; }
  return false;
}
function checarAtualizacaoSW(forcar) {
  if (!registroSW) return;
  const agora = Date.now();
  if (!forcar && agora - ultimaChecagemSW < 10000) return; // no máx. 1 checagem/10s
  ultimaChecagemSW = agora;
  registroSW.update().catch(() => {});
  if (registroSW.waiting) aplicarAtualizacaoSW(); // já baixada: aplica ao abrir/voltar
}
async function atualizarAplicativoLimparCache() {
  const ok = await confirmarAcao('Atualizar aplicativo',
    'Baixa a versão mais nova e limpa o cache deste aparelho. Lançamentos e senhas salvas não são apagados.',
    'Atualizar agora');
  if (!ok) return;
  try {
    if ('serviceWorker' in navigator) {
      const regs = await navigator.serviceWorker.getRegistrations();
      await Promise.all(regs.map(r => r.unregister()));
    }
    if ('caches' in window) {
      const chaves = await caches.keys();
      await Promise.all(chaves.map(k => caches.delete(k)));
    }
  } catch (e) { /* mesmo se algo falhar, recarrega buscando do servidor */ }
  location.replace(location.pathname + '?atualizado=' + Date.now());
}
document.querySelectorAll('[data-atualizar-app]').forEach(b => { b.onclick = atualizarAplicativoLimparCache; });

/* ---------------- Busca por digitação em todos os campos (atualização 42) ----------------
   Todo <select> vira combobox: clicar dentro, digitar filtra (sem acento),
   clicar no item filtrado seleciona. O <select> original continua no DOM
   (oculto) guardando value/change/validação do código existente; opções
   dinâmicas (membros, categorias, compromissos, importação) são
   acompanhadas por MutationObserver. Dropdown próprio (não datalist),
   para funcionar igual no iPhone/Safari. Inputs com datalist (membro/
   contribuinte) ganham a mesma lista clicável, mantendo texto livre
   (cadastrar membro novo continua possível). */
let comboSeq = 0;
function fecharCombos(exceto) {
  document.querySelectorAll('.combo-lista').forEach(l => { if (l !== exceto) l.hidden = true; });
  document.querySelectorAll('.combo-entrada[aria-expanded="true"]').forEach(i => {
    if (!exceto || i.getAttribute('aria-controls') !== exceto.id) i.setAttribute('aria-expanded', 'false');
  });
}
document.addEventListener('pointerdown', ev => {
  if (!ev.target.closest('.combo-busca')) fecharCombos(null);
}, true);
function montarListaCombo(entrada, lista, itens, aoEscolher) {
  lista.innerHTML = '';
  if (!itens.length) {
    const li = document.createElement('li');
    li.className = 'combo-vazio'; li.textContent = 'Nada encontrado para o que foi digitado.';
    lista.appendChild(li);
  }
  itens.slice(0, 200).forEach((item, i) => {
    const li = document.createElement('li');
    li.className = 'combo-item'; li.setAttribute('role', 'option');
    li.id = lista.id + '-op' + i; li.textContent = item.texto;
    if (item.selecionado) { li.classList.add('selecionado'); li.setAttribute('aria-selected', 'true'); }
    li.addEventListener('pointerdown', ev => { ev.preventDefault(); aoEscolher(item); });
    lista.appendChild(li);
  });
  lista.hidden = false;
  entrada.setAttribute('aria-expanded', 'true');
}
function teclasCombo(entrada, lista, escolherAtivo) {
  entrada.addEventListener('keydown', ev => {
    const itens = [...lista.querySelectorAll('.combo-item')];
    const ativo = lista.querySelector('.combo-item.ativo');
    if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
      ev.preventDefault();
      if (lista.hidden) { entrada.dispatchEvent(new Event('combo-abrir')); return; }
      let idx = itens.indexOf(ativo) + (ev.key === 'ArrowDown' ? 1 : -1);
      idx = Math.max(0, Math.min(itens.length - 1, idx));
      itens.forEach(x => x.classList.remove('ativo'));
      if (itens[idx]) { itens[idx].classList.add('ativo'); itens[idx].scrollIntoView({ block: 'nearest' }); entrada.setAttribute('aria-activedescendant', itens[idx].id); }
    } else if (ev.key === 'Enter' && !lista.hidden && ativo) {
      ev.preventDefault(); escolherAtivo(ativo);
    } else if (ev.key === 'Escape') {
      fecharCombos(null); entrada.blur();
    }
  });
}
function transformarSelectBuscavel(sel) {
  if (!sel || sel.dataset.comboBusca || sel.multiple) return;
  sel.dataset.comboBusca = '1';
  const wrap = document.createElement('span');
  wrap.className = 'combo-busca';
  sel.parentNode.insertBefore(wrap, sel);
  wrap.appendChild(sel);
  const entrada = document.createElement('input');
  entrada.type = 'search'; entrada.className = 'combo-entrada';
  entrada.autocomplete = 'off'; entrada.setAttribute('autocapitalize', 'off');
  entrada.setAttribute('role', 'combobox'); entrada.setAttribute('aria-autocomplete', 'list');
  entrada.setAttribute('aria-expanded', 'false');
  const lista = document.createElement('ul');
  lista.className = 'combo-lista'; lista.setAttribute('role', 'listbox');
  lista.id = 'combo-lista-' + (++comboSeq); lista.hidden = true;
  entrada.setAttribute('aria-controls', lista.id);
  const seta = document.createElement('span');
  seta.className = 'combo-seta'; seta.setAttribute('aria-hidden', 'true'); seta.textContent = '▾';
  wrap.insertBefore(entrada, sel); wrap.appendChild(seta); wrap.appendChild(lista);
  sel.classList.add('combo-original');
  sel.setAttribute('aria-hidden', 'true'); sel.tabIndex = -1;
  if (sel.required) { entrada.required = true; sel.required = false; }
  let digitando = false;
  const opcoes = () => [...sel.options].map(o => ({ valor: o.value, texto: o.textContent.trim(), disabled: o.disabled, selecionado: o.selected }));
  const textoSelecionado = () => {
    const o = sel.options[sel.selectedIndex];
    return o && o.value !== '' ? o.textContent.trim() : '';
  };
  const sincronizar = () => {
    entrada.disabled = sel.disabled;
    const vazia = [...sel.options].find(o => o.value === '');
    entrada.placeholder = vazia ? vazia.textContent.trim() : 'Digite para buscar…';
    if (!digitando) entrada.value = textoSelecionado();
  };
  const escolher = item => {
    digitando = false;
    if (sel.value !== item.valor) {
      sel.value = item.valor;
      sel.dispatchEvent(new Event('input', { bubbles: true }));
      sel.dispatchEvent(new Event('change', { bubbles: true }));
    }
    entrada.value = item.valor === '' ? '' : item.texto;
    fecharCombos(null);
  };
  const abrir = termo => {
    fecharCombos(lista);
    montarListaCombo(entrada, lista, filtrarOpcoesBusca(opcoes(), termo), escolher);
  };
  entrada.addEventListener('combo-abrir', () => abrir(digitando ? entrada.value : ''));
  entrada.addEventListener('focus', () => { if (!entrada.disabled) { abrir(''); entrada.select(); } });
  entrada.addEventListener('click', () => { if (!entrada.disabled && lista.hidden) abrir(digitando ? entrada.value : ''); });
  entrada.addEventListener('input', () => {
    digitando = true;
    const termo = entrada.value.trim();
    if (!termo && sel.value !== '') {
      sel.value = '';
      sel.dispatchEvent(new Event('input', { bubbles: true }));
      sel.dispatchEvent(new Event('change', { bubbles: true }));
    }
    abrir(termo);
  });
  entrada.addEventListener('blur', () => {
    setTimeout(() => {
      if (digitando) {
        const exata = opcoes().find(o => semAcento(o.texto) === semAcento(entrada.value.trim()) || o.valor === entrada.value.trim());
        if (exata) { escolher(exata); return; }
        digitando = false; entrada.value = textoSelecionado();
      }
      fecharCombos(null);
    }, 150);
  });
  teclasCombo(entrada, lista, li => {
    const item = filtrarOpcoesBusca(opcoes(), digitando ? entrada.value : '')
      .find(o => o.texto === li.textContent);
    if (item) escolher(item);
  });
  // Código existente muda value/opções/disabled por fora: acompanha tudo.
  const descValor = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value');
  Object.defineProperty(sel, 'value', {
    configurable: true,
    get() { return descValor.get.call(sel); },
    set(v) { descValor.set.call(sel, v); sincronizar(); }
  });
  const descIndice = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'selectedIndex');
  Object.defineProperty(sel, 'selectedIndex', {
    configurable: true,
    get() { return descIndice.get.call(sel); },
    set(v) { descIndice.set.call(sel, v); sincronizar(); }
  });
  new MutationObserver(sincronizar).observe(sel, { childList: true, subtree: true, attributes: true, attributeFilter: ['disabled'] });
  if (sel.form) sel.form.addEventListener('reset', () => setTimeout(sincronizar, 0));
  sincronizar();
}
function transformarInputListaBuscavel(entrada) {
  if (!entrada || entrada.dataset.comboBusca || !entrada.getAttribute('list')) return;
  const dl = document.getElementById(entrada.getAttribute('list'));
  if (!dl) return;
  entrada.dataset.comboBusca = '1';
  entrada.removeAttribute('list'); // dropdown próprio, igual no iPhone
  const wrap = document.createElement('span');
  wrap.className = 'combo-busca combo-busca-livre';
  entrada.parentNode.insertBefore(wrap, entrada);
  wrap.appendChild(entrada);
  entrada.classList.add('combo-entrada');
  entrada.setAttribute('role', 'combobox'); entrada.setAttribute('aria-autocomplete', 'list');
  entrada.setAttribute('aria-expanded', 'false');
  const lista = document.createElement('ul');
  lista.className = 'combo-lista'; lista.setAttribute('role', 'listbox');
  lista.id = 'combo-lista-' + (++comboSeq); lista.hidden = true;
  entrada.setAttribute('aria-controls', lista.id);
  wrap.appendChild(lista);
  const opcoes = () => [...dl.options].map(o => ({ valor: o.value, texto: (o.label || o.value).trim(), selecionado: o.value === entrada.value }));
  const escolher = item => {
    entrada.value = item.valor;
    entrada.dispatchEvent(new Event('input', { bubbles: true }));
    entrada.dispatchEvent(new Event('change', { bubbles: true }));
    fecharCombos(null);
  };
  const abrir = termo => { fecharCombos(lista); montarListaCombo(entrada, lista, filtrarOpcoesBusca(opcoes(), termo), escolher); };
  entrada.addEventListener('combo-abrir', () => abrir(entrada.value));
  entrada.addEventListener('focus', () => { if (!entrada.disabled) abrir(entrada.value); });
  entrada.addEventListener('input', () => abrir(entrada.value));
  entrada.addEventListener('blur', () => setTimeout(() => fecharCombos(null), 150));
  teclasCombo(entrada, lista, li => {
    const item = opcoes().find(o => o.texto === li.textContent);
    if (item) escolher(item);
  });
}
function aplicarBuscaDigitacao(raiz) {
  (raiz || document).querySelectorAll('select').forEach(transformarSelectBuscavel);
  (raiz || document).querySelectorAll('input[list]').forEach(transformarInputListaBuscavel);
}
aplicarBuscaDigitacao(document);
new MutationObserver(muts => {
  muts.forEach(m => m.addedNodes.forEach(no => {
    if (no.nodeType !== 1) return;
    if (no.tagName === 'SELECT') transformarSelectBuscavel(no);
    else if (no.tagName === 'INPUT' && no.getAttribute('list')) transformarInputListaBuscavel(no);
    else if (no.querySelectorAll) aplicarBuscaDigitacao(no);
  }));
}).observe(document.body, { childList: true, subtree: true });
/* Busca detalhada de entradas: filtra enquanto digita o contribuinte. */
if ($('presb-contribuinte')) {
  let presbTimer = null;
  $('presb-contribuinte').addEventListener('input', () => {
    clearTimeout(presbTimer);
    presbTimer = setTimeout(() => { if (!ehConselho() && !modoVisitante) filtrarPresbiterio().catch(() => {}); }, 700);
  });
}

/* ---------------- Início ---------------- */
renderizar();
if (token) carregar().catch(() => { apagarAcessoSalvo(); token = ''; papel = ''; $('login').hidden = false; });
if ('serviceWorker' in navigator) {
  const tinhaControlador = !!navigator.serviceWorker.controller;
  const abertoEm = Date.now();
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    // Versão nova assumiu. Ao abrir (primeiros 20s) ou com a tela oculta,
    // recarrega direto; no meio do uso, só avisa — não perde linha digitada.
    if (!tinhaControlador || recarregandoPorAtualizacao) return;
    if (Date.now() - abertoEm > 60000 && document.visibilityState === 'visible' && $('login').hidden) {
      const a = $('aviso'); a.hidden = false;
      a.innerHTML = '✨ Nova versão disponível. <button type="button" id="aviso-atualizar">Atualizar agora</button>';
      const b = $('aviso-atualizar'); if (b) b.onclick = () => location.reload();
      return;
    }
    try {
      const ultimo = Number(sessionStorage.getItem('tesouraria2-recarregou-em') || 0);
      if (Date.now() - ultimo < 60000) return;
      sessionStorage.setItem('tesouraria2-recarregou-em', String(Date.now()));
    } catch (e) {}
    recarregandoPorAtualizacao = true;
    location.reload();
  });
  // updateViaCache:'none' — o sw.js nunca vem do cache HTTP do navegador.
  navigator.serviceWorker.register('sw.js?v=' + VERSAO_APP, { updateViaCache: 'none' }).then(reg => {
    registroSW = reg;
    checarAtualizacaoSW(true); // força a checagem já na abertura
    reg.addEventListener('updatefound', () => {
      const w = reg.installing; if (!w) return;
      w.addEventListener('statechange', () => {
        if (w.state === 'installed' && navigator.serviceWorker.controller) {
          // Força a atualização: a versão baixada assume na hora
          // (skipWaiting). O controllerchange recarrega ao abrir/voltar;
          // no meio de uma digitação, avisa para não perder a linha.
          aplicarAtualizacaoSW();
        }
      });
    });
  }).catch(() => {});
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') checarAtualizacaoSW(true); });
  window.addEventListener('focus', () => checarAtualizacaoSW(true));
  window.addEventListener('pageshow', () => checarAtualizacaoSW(true));
  setInterval(() => checarAtualizacaoSW(true), 5 * 60 * 1000); // força checagem periódica
}
}

/* Backup diário (atualização 38): status/ativar/agora, só pastor. */
async function carregarBackupStatus() {
  const el = $('backup-status'); if (!el) return;
  try {
    const d = await api('backup-status');
    el.textContent = (d.gatilhoInstalado ? '✅ Backup diário completo e único ativado às 23h' : '⚠️ Backup diário ainda não ativado') +
      (d.ultimo ? ' · último: ' + d.ultimo.nome : ' · nenhum backup registrado ainda');
  } catch (e) { el.textContent = 'Não foi possível verificar o backup.'; }
}
if (typeof document !== 'undefined') document.addEventListener('click', async e => {
  if (e.target.id === 'backup-ativar' || e.target.id === 'backup-agora') {
    e.target.disabled = true;
    try { await api(e.target.id === 'backup-ativar' ? 'backup-instalar' : 'backup-agora'); await carregarBackupStatus(); }
    catch (err) { const el = $('backup-status'); if (el) el.textContent = String(err.message || err); }
    e.target.disabled = false;
  }
});
