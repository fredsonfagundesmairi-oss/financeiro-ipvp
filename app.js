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
      [/dizimo/, 'Dízimo'],
      [/oferta especifica|oferta mission|oferta de missoes/, 'Ofertas Específicas'],
      [/oferta|coleta|culto/, 'Oferta'],
      [/presbiterio|sinodo|parceria|repasse|convenio/, 'Parcerias']
    ] : [
      [/sustento|pastor|prebenda|inss|salario/, 'Sustento Pastoral'],
      [/verba presbiterial|presbiterio|sinodo/, 'Verba Presbiterial'],
      [/acao social|cesta|assistencia|doacao|ajuda/, 'Ação Social'],
      [/evangelismo|missao|missionari|literatura|folheto/, 'Evangelismo Local'],
      [/energia|eletric|agua|esgoto|internet|telefone|aluguel|reforma|material|construcao|manutencao|equipamento|som|patrimonio|limpeza|gas\b/, 'Patrimônio'],
      [/causa local|departamento|saf\b|uph\b|ump\b|upa\b|ucp\b|escola biblica|ebd\b/, 'Causas Locais']
    ];
    for (const [re, cat] of regras) if (re.test(d)) return cat;
    return tipo === 'receita' ? 'Outras Receitas' : 'Outras Despesas';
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

  /* Texto extraído de PDF -> itens (heurística data + descrição + valor).
     Se houver dois valores na linha (valor e saldo), usa o primeiro. */
  function textoPdfParaItens(texto, anoAtual) {
    const itens = [];
    const reData = /(\d{1,2}[/-]\d{1,2}(?:[/-]\d{2,4})?|\d{4}-\d{2}-\d{2})/;
    const reValor = /-?\(?\d{1,3}(?:\.\d{3})*,\d{2}\)?[ ]?[DCdc]?\b|-?\d+,\d{2}[ ]?[DCdc]?\b/g;
    for (const linhaBruta of String(texto || '').split(/\r?\n/)) {
      const linha = linhaBruta.replace(/\s+/g, ' ').trim();
      const md = linha.match(reData);
      if (!md) continue;
      const resto = linha.slice(md.index + md[0].length);
      const valores = [...resto.matchAll(reValor)];
      if (!valores.length) continue;
      const bruto = valores[0][0];
      let v = parseValorBR(bruto);
      const sufixo = bruto.trim().slice(-1).toUpperCase();
      let tipo;
      if (sufixo === 'D') tipo = 'despesa';
      else if (sufixo === 'C') tipo = 'receita';
      else tipo = v < 0 ? 'despesa' : 'receita';
      const valor = Math.abs(v);
      if (!valor) continue;
      let descricao = resto.slice(0, valores[0].index).replace(/R\$\s*$/i, '').replace(/[-–—:;|]+$/g, '').trim();
      if (!descricao) descricao = linha.slice(0, md.index).trim();
      if (/^saldo/i.test(semAcento(descricao))) continue;
      const data = dataParaISO(md[1], anoAtual);
      if (!data) continue;
      const item = { tipo, data, descricao: descricao || (tipo === 'receita' ? 'Receita importada' : 'Despesa importada'), categoria: '', valor: Math.round(valor * 100) / 100 };
      item.categoria = sugerirCategoria(item.descricao, tipo);
      item.hash = hashExtrato(item);
      itens.push(item);
    }
    return itens;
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
      try { conteudo = new TextDecoder('latin1').decode(await inflarZlib(dados.slice())); }
      catch (e) { conteudo = new TextDecoder('latin1').decode(dados); } // stream sem compressão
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

  return { CATEGORIAS, esc, moedaReal, semAcento, parseValorBR, dataParaISO, isoParaBR,
    valorPorExtenso, sugerirCategoria, hashExtrato, linhasParaItensExtrato, textoPdfParaItens,
    unzipEntradas, parseSharedStrings, parsePlanilhaXml, lerXlsx,
    decodificarPdfString, decodificarPdfHex, extrairTextoConteudoPdf, extrairTextoPdf,
    MESES_HISTORICO, agregarHistorico, filtrarHistorico, SALDO_ABERTURA_2026, validarSaldoAbertura };
})();
if (typeof module !== 'undefined' && module.exports) module.exports = Puro;

/* ================= Parte 2: interface (só no navegador) ================= */
if (typeof document !== 'undefined') {
const { CATEGORIAS, esc, moedaReal, semAcento, parseValorBR, dataParaISO, isoParaBR,
  valorPorExtenso, hashExtrato, linhasParaItensExtrato, textoPdfParaItens, lerXlsx, extrairTextoPdf,
  MESES_HISTORICO, filtrarHistorico, SALDO_ABERTURA_2026, validarSaldoAbertura } = Puro;
const $ = id => document.getElementById(id);
// Acesso salvo: guarda só o token revogável do aparelho, nunca a senha.
// Nenhum dado financeiro vai para cache/localStorage: só token, URL do
// backend e tema (como já era).
let acessoSalvo = null; try { acessoSalvo = JSON.parse(localStorage.getItem('tesouraria2-acesso-salvo') || 'null'); } catch (e) {}
let token = (acessoSalvo && acessoSalvo.token) || sessionStorage.getItem('tesouraria2-token') || '';
let papel = (acessoSalvo && acessoSalvo.papel) || sessionStorage.getItem('tesouraria2-papel') || '';
let nomeUsuario = (acessoSalvo && acessoSalvo.nome) || '';
function apagarAcessoSalvo() { localStorage.removeItem('tesouraria2-acesso-salvo'); sessionStorage.removeItem('tesouraria2-token'); sessionStorage.removeItem('tesouraria2-papel'); }
// Privacidade como nos bancos: valores sempre nascem ocultos a cada
// abertura/entrada. Esta preferência NÃO é salva em nenhum armazenamento.
let valoresVisiveis = false;
let dadosPainel = null, dadosRelatorios = null, dadosDizimos = null;
let dadosHistorico = null, origemHistorico = 'mais';
let dadosSaldoAbertura = null, enviandoSaldoAbertura = false;
let listaLancamentos = [], listaRecibos = [], listaMembros = [], listaCompromissos = [], listaLogs = [];
let tipoLancamento = 'receita', lancamentoPendente = null, enviandoLancamento = false;
let editandoLancamento = null, edicaoPendente = null;
let editandoReciboId = null, reciboImprimivel = null;
let editandoCompromissoId = null;
let itensImportacao = [], loteImportacao = '';
const ehConselho = () => papel === 'conselho';
// Backend oficial já configurado: ninguém precisa colar URL na instalação.
// O campo de configuração continua apenas como troca opcional neste aparelho.
const BACKEND_PADRAO = 'https://script.google.com/macros/s/AKfycbxuXkZTjr3j2UBjs4VYQsOjXDEWqLawi7U2pegaiOxwp1uUae4DZVIzEAo-4jA9UxBL/exec';
const backend = () => (localStorage.getItem('tesouraria2-backend') || '').trim() || BACKEND_PADRAO;
const moeda = v => valoresVisiveis ? moedaReal(v) : 'R$ ••••';
const moedaAssinada = (tipo, v) => valoresVisiveis ? (tipo === 'despesa' ? '− ' : '+ ') + moedaReal(Math.abs(Number(v) || 0)) : 'R$ ••••';
const olhoAberto = '<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg>';
const olhoFechado = '<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9.9 4.6A10.8 10.8 0 0 1 12 4c6.5 0 10 8 10 8a18.5 18.5 0 0 1-2.2 3.1M6.6 6.6C3.8 8.4 2 12 2 12s3.5 8 10 8c1.5 0 2.9-.4 4.1-1"/><path d="M9.9 9.9a3 3 0 0 0 4.2 4.2"/><path d="m2 2 20 20"/></svg>';

/* ================= MODO DEMONSTRAÇÃO (dados fictícios) =================
   Para o Pr. Fredson ver/assimilar antes da instalação definitiva.
   Nada aqui chama o backend nem toca na planilha: tudo vive só na
   memória desta aba e some ao fechar/recarregar. */
let modoDemo = false;
const DEMO_NOMES = { pastor: 'Pr. Fredson (demonstração)', tesoureira: 'Jucirene (demonstração)', conselho: 'Conselho (demonstração)' };
function demoEstadoInicial() {
  const lanc = [
    { tipo:'receita', id:1, data:'01/01/2027', dataISO:'2027-01-01', descricao:'Saldo 2026', categoria:'Outras Receitas', valor:583.15, usuario:'Demonstração' },
    { tipo:'receita', id:2, data:'03/01/2027', dataISO:'2027-01-03', descricao:'Membro Exemplo A', categoria:'Dízimo', valor:450, usuario:'Demonstração' },
    { tipo:'receita', id:3, data:'03/01/2027', dataISO:'2027-01-03', descricao:'Oferta do culto de domingo', categoria:'Oferta', valor:286.50, usuario:'Demonstração' },
    { tipo:'receita', id:4, data:'10/01/2027', dataISO:'2027-01-10', descricao:'Membro Exemplo B', categoria:'Dízimo', valor:620, usuario:'Demonstração' },
    { tipo:'receita', id:5, data:'10/01/2027', dataISO:'2027-01-10', descricao:'Oferta missões', categoria:'Ofertas Específicas', valor:340, usuario:'Demonstração' },
    { tipo:'despesa', id:1, data:'05/01/2027', dataISO:'2027-01-05', descricao:'Energia elétrica (exemplo)', categoria:'Causas Locais', valor:312.40, usuario:'Demonstração' },
    { tipo:'despesa', id:2, data:'08/01/2027', dataISO:'2027-01-08', descricao:'Material de limpeza (exemplo)', categoria:'Patrimônio', valor:148.90, usuario:'Demonstração' },
    { tipo:'despesa', id:3, data:'12/01/2027', dataISO:'2027-01-12', descricao:'Ajuda social (exemplo)', categoria:'Ação Social', valor:200, usuario:'Demonstração' }
  ];
  const linhasHist = [];
  const catsRec = [['Dízimo', 11800], ['Oferta', 760], ['Ofertas Específicas', 1550], ['Parcerias', 1500]];
  const catsDes = [['Sustento Pastoral', 7900], ['Patrimônio', 3900], ['Causas Locais', 1950], ['Outras Despesas', 1720], ['Verba Presbiterial', 335], ['Ação Social', 45]];
  for (let mes = 1; mes <= 12; mes++) {
    const fator = 0.92 + ((mes * 7) % 5) * 0.04;
    catsRec.forEach(([categoria, base]) => linhasHist.push({ mes, tipo:'receita', categoria, total: Math.round(base * fator * 100) / 100 }));
    catsDes.forEach(([categoria, base]) => linhasHist.push({ mes, tipo:'despesa', categoria, total: Math.round(base * fator * 100) / 100 }));
  }
  return {
    lancamentos: lanc,
    membros: ['Membro Exemplo A', 'Membro Exemplo B', 'Membro Exemplo C', 'Membro Exemplo D'],
    recibos: [{ id:1, data:'08/01/2027', beneficiario:'Prestador Exemplo', detalhe:'Serviço de exemplo', itens:[{descricao:'Serviço (exemplo)', valor:300}], desconto:0, total:300, usuario:'Demonstração' }],
    compromissos: [
      { id:1, nome:'Energia elétrica (exemplo)', categoria:'Causas Locais', tipo:'Mensal', parcelas:1, valor:320, ativo:true, obs:'Demonstração' },
      { id:2, nome:'Internet da igreja (exemplo)', categoria:'Causas Locais', tipo:'Mensal', parcelas:1, valor:119.90, ativo:true, obs:'Demonstração' }
    ],
    logs: [{ data:'01/01/2027 08:00', usuario:'Demonstração', acao:'Demonstração iniciada', detalhes:'Dados fictícios, sem gravar na planilha.' }],
    historicoLinhas: linhasHist,
    proximoId: { receita: 6, despesa: 4, recibo: 2, compromisso: 3 },
    saldoAberturaLancado: true
  };
}
let demo = demoEstadoInicial();
const demoSoma = lista => lista.reduce((s, x) => s + (Number(x.valor ?? x.total) || 0), 0);
function demoPorCategoria(tipo) {
  const mapa = {};
  demo.lancamentos.filter(x => x.tipo === tipo).forEach(x => { mapa[x.categoria] = (mapa[x.categoria] || 0) + x.valor; });
  return Object.keys(mapa).sort().map(categoria => ({ categoria, total: Math.round(mapa[categoria] * 100) / 100 }));
}
function demoGraficos() {
  const rotulos = ['fev','mar','abr','mai','jun','jul','ago','set','out','nov','dez','jan'];
  const meses = rotulos.map((rotulo, i) => ({
    rotulo,
    receitas: i === 11 ? demoSoma(demo.lancamentos.filter(x => x.tipo === 'receita')) : 12500 + ((i * 137) % 900),
    despesas: i === 11 ? demoSoma(demo.lancamentos.filter(x => x.tipo === 'despesa')) : 12100 + ((i * 211) % 850)
  }));
  return { meses, receitasCategoria: demoPorCategoria('receita'), despesasCategoria: demoPorCategoria('despesa') };
}
function demoLog(acao, detalhes) {
  demo.logs.unshift({ data: new Date().toLocaleString('pt-BR'), usuario: DEMO_NOMES[papel] || 'Demonstração', acao, detalhes: detalhes || '' });
}
function demoExigir() { if (papel === 'conselho') throw new Error('Demonstração: o Conselho vê somente relatórios.'); }
async function apiDemo(acao, extra = {}) {
  await new Promise(r => setTimeout(r, 120)); // sensação de carregamento, sem rede
  const rec = demo.lancamentos.filter(x => x.tipo === 'receita');
  const des = demo.lancamentos.filter(x => x.tipo === 'despesa');
  switch (acao) {
    case 'login': return { token: 'demo', papel, nome: DEMO_NOMES[papel], salvo: false };
    case 'sair': return { saiu: true };
    case 'painel': demoExigir(); return {
      nome: DEMO_NOMES[papel], receitasTotal: demoSoma(rec), despesasTotal: demoSoma(des),
      saldo: demoSoma(rec) - demoSoma(des), receitasMes: demoSoma(rec), despesasMes: demoSoma(des),
      ultimos: demo.lancamentos.slice().sort((a, b) => b.dataISO.localeCompare(a.dataISO)).slice(0, 8),
      escritaAtivada: true, ambiente: 'demonstração', graficos: demoGraficos() };
    case 'relatorios': return { receitas: demoPorCategoria('receita'), despesas: demoPorCategoria('despesa'), graficos: demoGraficos() };
    case 'dizimos': demoExigir(); return rec.filter(x => x.categoria === 'Dízimo')
      .sort((a, b) => b.dataISO.localeCompare(a.dataISO)).map(x => ({ data: x.data, descricao: x.descricao, valor: x.valor }));
    case 'lancar-opcoes': demoExigir(); return { categorias: CATEGORIAS, membros: demo.membros.slice(), escritaAtivada: true };
    case 'lancar': {
      demoExigir();
      const l = extra.lancamento || {};
      const item = { tipo: l.tipo, id: demo.proximoId[l.tipo]++, data: isoParaBR(l.data), dataISO: l.data,
        descricao: l.descricao, categoria: l.categoria, valor: Number(l.valor) || 0,
        comprovante: l.comprovante || '', usuario: DEMO_NOMES[papel] };
      demo.lancamentos.push(item); demoLog('Lançamento ' + l.tipo + ' (demonstração)', item.descricao);
      return { id: item.id, tipo: item.tipo };
    }
    case 'lancamentos': {
      demoExigir();
      let itens = demo.lancamentos.slice().sort((a, b) => b.dataISO.localeCompare(a.dataISO));
      if (extra.tipo) itens = itens.filter(x => x.tipo === extra.tipo);
      if (extra.busca) { const b = semAcento(extra.busca); itens = itens.filter(x => semAcento([x.descricao, x.categoria].join(' ')).includes(b)); }
      return { itens: JSON.parse(JSON.stringify(itens)) };
    }
    case 'lancamento-editar': {
      demoExigir(); const l = extra.lancamento || {};
      const item = demo.lancamentos.find(x => x.tipo === l.tipo && String(x.id) === String(l.id));
      if (!item) throw new Error('Demonstração: lançamento não encontrado.');
      Object.assign(item, { data: isoParaBR(l.data), dataISO: l.data, categoria: l.categoria,
        descricao: l.descricao, valor: Number(l.valor) || 0, comprovante: l.comprovante || '' });
      demoLog('Edição (demonstração)', item.descricao); return { ok: true };
    }
    case 'lancamento-excluir':
      demoExigir();
      demo.lancamentos = demo.lancamentos.filter(x => !(x.tipo === extra.tipo && String(x.id) === String(extra.id)));
      demoLog('Exclusão (demonstração)', extra.tipo + ' #' + extra.id); return { ok: true };
    case 'comprovante-upload': demoExigir(); return { url: 'https://example.invalid/comprovante-demonstracao' };
    case 'recibos': demoExigir(); return { itens: JSON.parse(JSON.stringify(demo.recibos)) };
    case 'recibo-salvar': {
      demoExigir(); const r = extra.recibo || {};
      const total = Math.max(0, (r.itens || []).reduce((s, i) => s + (Number(i.valor) || 0), 0) - (Number(r.desconto) || 0));
      if (r.id != null) {
        const atual = demo.recibos.find(x => String(x.id) === String(r.id));
        if (atual) Object.assign(atual, { data: isoParaBR(r.data), beneficiario: r.beneficiario, detalhe: r.detalhe, itens: r.itens, desconto: r.desconto, total });
        demoLog('Recibo editado (demonstração)', r.beneficiario); return { id: r.id };
      }
      const novo = { id: demo.proximoId.recibo++, data: isoParaBR(r.data), beneficiario: r.beneficiario,
        detalhe: r.detalhe, itens: r.itens, desconto: r.desconto, total, usuario: DEMO_NOMES[papel] };
      demo.recibos.unshift(novo); demoLog('Recibo criado (demonstração)', r.beneficiario); return { id: novo.id };
    }
    case 'recibo-excluir':
      demoExigir(); demo.recibos = demo.recibos.filter(x => String(x.id) !== String(extra.id)); return { ok: true };
    case 'membros': demoExigir(); return { membros: demo.membros.slice() };
    case 'membro-salvar':
      demoExigir();
      if (!demo.membros.includes(extra.nome)) demo.membros.push(extra.nome);
      demo.membros.sort(); demoLog('Membro cadastrado (demonstração)', extra.nome); return { ok: true };
    case 'compromissos': demoExigir(); return { itens: JSON.parse(JSON.stringify(demo.compromissos)) };
    case 'compromisso-salvar': {
      demoExigir(); const c = extra.compromisso || {};
      if (c.id != null) {
        const atual = demo.compromissos.find(x => String(x.id) === String(c.id));
        if (atual) Object.assign(atual, c);
        return { id: c.id };
      }
      const novo = { id: demo.proximoId.compromisso++, ...c };
      demo.compromissos.push(novo); demoLog('Compromisso criado (demonstração)', c.nome); return { id: novo.id };
    }
    case 'compromisso-excluir':
      demoExigir(); demo.compromissos = demo.compromissos.filter(x => String(x.id) !== String(extra.id)); return { ok: true };
    case 'logs': demoExigir(); return { itens: JSON.parse(JSON.stringify(demo.logs)) };
    case 'extrato-importar': {
      demoExigir();
      const itens = (extra.lote && extra.lote.itens) || [];
      itens.forEach(l => demo.lancamentos.push({ tipo: l.tipo, id: demo.proximoId[l.tipo]++,
        data: isoParaBR(l.data), dataISO: l.data, descricao: l.descricao, categoria: l.categoria,
        valor: Number(l.valor) || 0, usuario: DEMO_NOMES[papel], idLote: extra.lote.idLote }));
      demoLog('Importação de extrato (demonstração)', itens.length + ' linha(s)');
      return { idLote: extra.lote.idLote, inseridos: itens.length, ignorados: 0 };
    }
    case 'historico-2026': {
      const linhas = demo.historicoLinhas;
      const entradas = demoSoma(linhas.filter(x => x.tipo === 'receita'));
      const saidas = demoSoma(linhas.filter(x => x.tipo === 'despesa'));
      const porCat = tipo => {
        const mapa = {};
        linhas.filter(x => x.tipo === tipo).forEach(x => { mapa[x.categoria] = (mapa[x.categoria] || 0) + x.total; });
        return Object.keys(mapa).sort().map(categoria => ({ categoria, total: Math.round(mapa[categoria] * 100) / 100 }));
      };
      return { arquivado: true, aviso: 'DEMONSTRAÇÃO: Histórico 2026 com valores fictícios, só para conhecer a tela.',
        totais: { entradas, saidas, saldo: entradas - saidas },
        porCategoria: { entradas: porCat('receita'), saidas: porCat('despesa') },
        linhas: JSON.parse(JSON.stringify(linhas)) };
    }
    case 'saldo-abertura-2026': {
      if (papel !== 'pastor') throw new Error('Demonstração: abertura só para o pastor.');
      if (extra.modo === 'confirmar') {
        if (demo.saldoAberturaLancado) throw new Error('Demonstração: o Saldo 2026 já aparece lançado (duplicidade evitada).');
        demo.saldoAberturaLancado = true;
        return { id: 1, data: '01/01/2027', valor: Number(extra.valor) || 583.15 };
      }
      return { valorSugerido: 583.15, data: '01/01/2027', categoria: 'Outras Receitas', descricao: 'Saldo 2026',
        fonteHistorico: 'arquivado', escritaAtivada: true, ambiente: 'demonstração',
        aviso: 'DEMONSTRAÇÃO: prévia fictícia da abertura de 2027.',
        existente: demo.saldoAberturaLancado ? { id: 1, data: '01/01/2027', valor: 583.15 } : null };
    }
    default: throw new Error('Demonstração: ação não simulada (' + acao + ').');
  }
}
async function entrarDemonstracao(papelDemo) {
  modoDemo = true; demo = demoEstadoInicial();
  papel = papelDemo || 'pastor'; nomeUsuario = DEMO_NOMES[papel]; token = 'demo';
  valoresVisiveis = false;
  $('demo-banner').hidden = false;
  $('login-erro').textContent = '';
  dadosHistorico = null;
  await carregar();
}

async function api(acao, extra = {}) {
  if (modoDemo) return apiDemo(acao, extra);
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
const TELAS = ['painel', 'lancar', 'relatorios', 'dizimos', 'mais', 'lancamentos', 'recibos', 'membros', 'compromissos', 'importar', 'logs', 'historico', 'saldo-abertura'];
const TELAS_CONSELHO = ['relatorios', 'historico', 'mais']; // conselho: só relatórios (incl. Histórico 2026) + sair em Mais
function mostrar(tela) {
  if (ehConselho() && !TELAS_CONSELHO.includes(tela)) tela = 'relatorios';
  if (tela === 'saldo-abertura' && papel !== 'pastor') tela = 'mais'; // abertura: só pastor
  TELAS.forEach(t => { $(t).hidden = t !== tela; });
  document.querySelectorAll('.barra [data-tela]').forEach(b => {
    const ativa = b.dataset.tela === tela || (b.dataset.tela === 'mais' && ['lancamentos', 'recibos', 'membros', 'compromissos', 'importar', 'logs', 'historico', 'saldo-abertura'].includes(tela));
    b.classList.toggle('ativo', ativa);
  });
  window.scrollTo({ top: 0 });
  // Carrega sob demanda (sempre fresco; nada financeiro em cache).
  if (tela === 'historico') carregarHistorico().catch(() => {}); // relatório: conselho também
  if (!ehConselho()) {
    if (tela === 'lancamentos') carregarLancamentos().catch(() => {});
    if (tela === 'recibos') carregarRecibos().catch(() => {});
    if (tela === 'membros') carregarMembros().catch(() => {});
    if (tela === 'compromissos') carregarCompromissos().catch(() => {});
    if (tela === 'logs') carregarLogs().catch(() => {});
    if (tela === 'saldo-abertura') carregarSaldoAbertura().catch(() => {});
  }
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
    barras += '<rect class="barra-rec" x="' + (cx - larg - 2).toFixed(1) + '" y="' + (base - hr).toFixed(1) + '" width="' + larg + '" height="' + hr.toFixed(1) + '" rx="4">' +
      (valoresVisiveis ? '<title>' + esc(m.rotulo) + ' · Receitas ' + esc(moedaReal(m.receitas)) + '</title>' : '') + '</rect>';
    barras += '<rect class="barra-des" x="' + (cx + 2).toFixed(1) + '" y="' + (base - hd).toFixed(1) + '" width="' + larg + '" height="' + hd.toFixed(1) + '" rx="4">' +
      (valoresVisiveis ? '<title>' + esc(m.rotulo) + ' · Despesas ' + esc(moedaReal(m.despesas)) + '</title>' : '') + '</rect>';
    barras += '<text class="graf-rotulo" x="' + cx.toFixed(1) + '" y="' + (base + 20) + '" text-anchor="middle">' + esc(m.rotulo) + '</text>';
  });
  return '<div class="graf-legenda"><span><i class="ponto-rec"></i>Receitas</span><span><i class="ponto-des"></i>Despesas</span>' +
    (valoresVisiveis ? '' : '<span class="muted">valores ocultos</span>') + '</div>' +
    '<svg class="graf-svg' + (valoresVisiveis ? '' : ' borrado') + '" viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Gráfico de barras de receitas e despesas por mês">' +
    '<line class="graf-eixo" x1="0" y1="' + base + '" x2="' + W + '" y2="' + base + '"/>' + barras + '</svg>';
}
function graficoCategoriasSvg(titulo, itens, classe) {
  const lista = (itens || []).filter(x => Number(x.total) > 0).slice().sort((a, b) => b.total - a.total);
  if (!lista.length) return '';
  const max = Math.max(1, ...lista.map(x => Number(x.total) || 0));
  const linhas = lista.map(x => {
    const pct = valoresVisiveis ? Math.max(2, (Number(x.total) || 0) / max * 100) : 45;
    return '<div class="graf-cat"><span class="graf-cat-nome">' + esc(x.categoria) + '</span>' +
      '<span class="graf-cat-trilho"><span class="graf-cat-barra ' + classe + (valoresVisiveis ? '' : ' borrado') + '" style="width:' + pct.toFixed(1) + '%"></span></span>' +
      '<b>' + moeda(x.total) + '</b></div>';
  }).join('');
  return '<h4>' + esc(titulo) + '</h4>' + linhas;
}
function graficosHtml(graficos) {
  if (!graficos) return '';
  return graficoCategoriasSvg('Receitas por categoria', graficos.receitasCategoria, 'barra-rec') +
    graficoCategoriasSvg('Despesas por categoria', graficos.despesasCategoria, 'barra-des');
}

/* ---------------- Renderização geral ---------------- */
function renderizar() {
  document.querySelectorAll('[data-olho]').forEach(b => {
    b.setAttribute('aria-pressed', String(valoresVisiveis));
    b.setAttribute('aria-label', valoresVisiveis ? 'Ocultar valores' : 'Mostrar valores');
    b.title = valoresVisiveis ? 'Ocultar valores' : 'Mostrar valores';
    b.querySelector('span').innerHTML = valoresVisiveis ? olhoAberto : olhoFechado;
  });
  const p = dadosPainel;
  if (p && !ehConselho()) {
    $('saldo').textContent = moeda(p.saldo);
    $('resumo').textContent = valoresVisiveis ? 'Receitas ' + moeda(p.receitasTotal) + ' · Despesas ' + moeda(p.despesasTotal) : 'Valores ocultos';
    $('rec-mes').textContent = moeda(p.receitasMes); $('des-mes').textContent = moeda(p.despesasMes);
    $('painel-grafico-meses').innerHTML = graficoMesesSvg(p.graficos);
    $('painel-grafico-categorias').innerHTML = graficosHtml(p.graficos) || '<p class="muted">Sem dados por categoria.</p>';
    $('ultimos').innerHTML = (p.ultimos || []).map(x =>
      '<li><button type="button" class="linha-botao" data-ultimo-tipo="' + esc(x.tipo || '') + '" data-ultimo-id="' + esc(x.id ?? '') + '">' +
      '<span>' + esc(x.data) + ' · ' + esc(x.descricao) + (x.categoria ? ' <small class="muted">(' + esc(x.categoria) + ')</small>' : '') + '</span>' +
      '<b class="' + (x.tipo === 'despesa' ? 'valor-des' : 'valor-rec') + '">' + moedaAssinada(x.tipo, x.valor) + '</b></button></li>'
    ).join('') || '<li>Sem lançamentos.</li>';
    document.querySelectorAll('[data-ultimo-id]').forEach(b => b.onclick = () => {
      mostrar('lancamentos');
      setTimeout(() => {
        const alvo = document.querySelector('[data-lanc-chave="' + b.dataset.ultimoTipo + '-' + b.dataset.ultimoId + '"]');
        if (alvo) { alvo.scrollIntoView({ behavior: 'smooth', block: 'center' }); alvo.classList.add('destacado'); setTimeout(() => alvo.classList.remove('destacado'), 2400); }
      }, 650);
    });
  }
  const rel = dadosRelatorios;
  if (rel) {
    $('rel-grafico-meses').innerHTML = '<h3>Receitas × despesas — últimos 12 meses</h3>' + graficoMesesSvg(rel.graficos);
    $('rel-grafico-categorias').innerHTML = graficosHtml(rel.graficos);
    const tabela = (titulo, itens) => '<h3>' + titulo + '</h3><table><thead><tr><th>Categoria</th><th>Total</th></tr></thead><tbody>' +
      (itens || []).map(x => '<tr><td>' + esc(x.categoria) + '</td><td><b>' + moeda(x.total) + '</b></td></tr>').join('') + '</tbody></table>';
    $('rel-conteudo').innerHTML = tabela('Receitas por categoria', rel.receitas) + tabela('Despesas por categoria', rel.despesas);
  }
  if (!ehConselho() && dadosDizimos) {
    $('diz-lista').innerHTML = dadosDizimos.map(x => '<li><span>' + esc(x.data) + ' · ' + esc(x.descricao) + '</span><b>' + moeda(x.valor) + '</b></li>').join('') || '<li>Sem dízimos.</li>';
  }
  renderizarLancamentos(); renderizarRecibos(); renderizarCompromissos();
  renderizarHistorico(); renderizarSaldoAbertura();
}
function ocultarValores() { if (valoresVisiveis) { valoresVisiveis = false; renderizar(); } }
document.querySelectorAll('[data-olho]').forEach(b => b.onclick = () => { valoresVisiveis = !valoresVisiveis; renderizar(); });
// Ao sair da tela, trocar de app/aba ou voltar ao aplicativo, oculta de novo.
document.addEventListener('visibilitychange', () => { if (document.hidden) ocultarValores(); });
window.addEventListener('pagehide', ocultarValores);
window.addEventListener('blur', ocultarValores);
window.addEventListener('focus', ocultarValores);
window.addEventListener('pageshow', ocultarValores);
document.querySelectorAll('.barra [data-tela]').forEach(b => b.onclick = () => mostrar(b.dataset.tela));
document.querySelectorAll('[data-atalho]').forEach(b => b.onclick = () => mostrar(b.dataset.atalho));
document.querySelectorAll('[data-abrir-historico]').forEach(b => b.onclick = () => {
  origemHistorico = b.dataset.abrirHistorico || 'mais';
  mostrar('historico');
});
document.querySelectorAll('[data-voltar-mais]').forEach(b => b.onclick = () => mostrar('mais'));
$('tema').onclick = () => { const e = document.documentElement.dataset.tema !== 'escuro'; document.documentElement.dataset.tema = e ? 'escuro' : ''; localStorage.setItem('tesouraria2-tema', e ? 'escuro' : 'claro'); };
$('salvar-backend').onclick = () => {
  const urlAlternativa = $('backend').value.trim();
  if (urlAlternativa) localStorage.setItem('tesouraria2-backend', urlAlternativa);
  else localStorage.removeItem('tesouraria2-backend');
  $('backend').value = '';
  alert(urlAlternativa ? 'URL alternativa salva neste aparelho.' : 'Backend padrão restaurado neste aparelho.');
};
// Não exibir a URL configurada na tela; o campo serve só para uma troca futura.
$('backend').value = '';

async function atualizarPainelRelatorios() {
  if (!ehConselho()) dadosPainel = await api('painel');
  dadosRelatorios = await api('relatorios');
  renderizar();
}
async function carregar() {
  valoresVisiveis = false; // sempre oculto ao abrir/entrar, mesmo com sessão salva
  if (ehConselho()) {
    // Conselho: nem pede painel/dízimos/etc. Só relatórios.
    dadosRelatorios = await api('relatorios');
    $('login').hidden = true;
    $('quem').textContent = nomeUsuario || 'Conselho IPVP';
    $('mais-quem').textContent = (nomeUsuario || 'Conselho IPVP') + ' · somente relatórios';
    $('mais-atalhos').hidden = true; $('mais-conselho').hidden = false;
    $('mais-saldo-abertura').hidden = true; // abertura: só pastor (histórico continua visível)
    ['nav-painel', 'nav-lancar', 'nav-dizimos'].forEach(id => { $(id).hidden = true; });
    document.querySelector('.barra').classList.add('barra-conselho');
    renderizar(); mostrar('relatorios');
    return;
  }
  const p = await api('painel');
  dadosPainel = p; nomeUsuario = p.nome || nomeUsuario;
  $('login').hidden = true;
  $('quem').textContent = p.nome;
  $('mais-quem').textContent = p.nome + ' · pode lançar (escrita ' + (p.escritaAtivada ? 'ativada' : 'desativada nesta fase') + ')';
  $('mais-atalhos').hidden = false; $('mais-conselho').hidden = true;
  $('mais-saldo-abertura').hidden = papel !== 'pastor'; // abertura: só pastor
  ['nav-painel', 'nav-lancar', 'nav-dizimos'].forEach(id => { $(id).hidden = false; });
  document.querySelector('.barra').classList.remove('barra-conselho');
  $('lancar-aviso').hidden = !!p.escritaAtivada;
  renderizar(); mostrar('painel');
  dadosRelatorios = await api('relatorios'); renderizar();
  try { const op = await api('lancar-opcoes'); preencherMembros(op.membros || []); } catch (e) {}
  try { dadosDizimos = await api('dizimos'); renderizar(); } catch (e) {}
}
$('login-form').onsubmit = async ev => {
  ev.preventDefault();
  $('login-erro').textContent = '';
  valoresVisiveis = false;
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
document.querySelectorAll('[data-demo-papel]').forEach(b => b.onclick = () => entrarDemonstracao(b.dataset.demoPapel).catch(e => { $('login-erro').textContent = e.message; }));
$('ver-demonstracao').onclick = () => entrarDemonstracao('pastor').catch(e => { $('login-erro').textContent = e.message; });
$('sair').onclick = async () => {
  ocultarValores();
  try { await api('sair'); } catch (e) {} // revoga o acesso salvo no servidor
  apagarAcessoSalvo(); token = ''; papel = ''; location.reload();
};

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
  const d = await api('comprovante-upload', { nome: arquivo.name, mime: arquivo.type || 'application/octet-stream', base64, ...extra });
  if (!d || !d.url) throw new Error('O servidor não devolveu o endereço do comprovante.');
  return d.url;
}

/* ---------------- Lançar ---------------- */
function preencherCategorias() {
  $('lan-categoria').innerHTML = CATEGORIAS[tipoLancamento].map(c => '<option>' + esc(c) + '</option>').join('');
  atualizarCampoMembro();
}
function preencherMembros(membros) {
  listaMembros = (membros || []).map(m => typeof m === 'string' ? m : (m.nome || '')).filter(Boolean);
  const atual = $('lan-membro').value;
  $('lan-membro').innerHTML = '<option value="">Selecione o membro</option>' + listaMembros.map(m => '<option>' + esc(m) + '</option>').join('');
  if (atual) $('lan-membro').value = atual;
  renderizarMembros();
}
function atualizarCampoMembro() {
  const dizimo = tipoLancamento === 'receita' && $('lan-categoria').value === 'Dízimo';
  $('lan-membro-campo').hidden = !dizimo;
  $('lan-membro').required = dizimo;
}
document.querySelectorAll('[data-tipo]').forEach(b => b.onclick = () => {
  tipoLancamento = b.dataset.tipo;
  document.querySelectorAll('[data-tipo]').forEach(x => x.classList.toggle('ativo', x === b));
  preencherCategorias();
});
$('lan-categoria').onchange = atualizarCampoMembro;
$('lan-membro').onchange = () => { if ($('lan-membro').value && !$('lan-descricao').value) $('lan-descricao').value = $('lan-membro').value; };
$('lan-comprovante').onchange = () => {
  const f = $('lan-comprovante').files[0];
  $('lan-comprovante-nome').textContent = f ? f.name + ' (' + Math.max(1, Math.round(f.size / 1024)) + ' KB) — será enviado ao confirmar.' : 'Nenhum arquivo escolhido. O envio acontece ao confirmar.';
};
$('lan-data').value = new Date().toISOString().slice(0, 10);
preencherCategorias();
$('lancar-form').onsubmit = ev => {
  ev.preventDefault();
  $('lan-erro').textContent = ''; $('lan-resultado').textContent = '';
  const valor = Number($('lan-valor').value);
  const categoria = $('lan-categoria').value;
  const membro = $('lan-membro-campo').hidden ? '' : $('lan-membro').value;
  if (!valor || valor <= 0) { $('lan-erro').textContent = 'Informe um valor maior que zero.'; return; }
  if (categoria === 'Dízimo' && !membro) { $('lan-erro').textContent = 'Selecione o membro do dízimo.'; return; }
  // Chave única deste lançamento: toque duplo/reenvio não duplica.
  lancamentoPendente = {
    tipo: tipoLancamento, data: $('lan-data').value, categoria, membro,
    descricao: $('lan-descricao').value.trim(), valor,
    chave: (crypto.randomUUID ? crypto.randomUUID() : 'lan-' + Date.now() + '-' + Math.random().toString(16).slice(2))
  };
  $('lan-resumo').innerHTML =
    '<dt>Tipo</dt><dd>' + (tipoLancamento === 'receita' ? 'Receita' : 'Despesa') + '</dd>' +
    '<dt>Data</dt><dd>' + esc(isoParaBR(lancamentoPendente.data)) + '</dd>' +
    '<dt>Categoria</dt><dd>' + esc(categoria) + '</dd>' +
    (membro ? '<dt>Membro</dt><dd>' + esc(membro) + '</dd>' : '') +
    '<dt>Descrição</dt><dd>' + esc(lancamentoPendente.descricao) + '</dd>' +
    '<dt>Valor</dt><dd>' + moedaReal(valor) + '</dd>' +
    '<dt>Comprovante</dt><dd>' + esc($('lan-comprovante').files[0] ? $('lan-comprovante').files[0].name : 'Nenhum') + '</dd>';
  $('lan-confirmacao').hidden = false;
  $('lan-confirmacao').scrollIntoView({ behavior: 'smooth', block: 'center' });
};
$('lan-voltar').onclick = () => { $('lan-confirmacao').hidden = true; lancamentoPendente = null; };
$('lan-confirmar').onclick = async () => {
  if (!lancamentoPendente || enviandoLancamento) return; // trava contra toque duplo
  enviandoLancamento = true;
  $('lan-confirmar').disabled = true; $('lan-voltar').disabled = true;
  try {
    const arquivo = $('lan-comprovante').files[0];
    if (arquivo && !lancamentoPendente.comprovante) {
      $('lan-confirmar').textContent = 'Enviando comprovante…';
      // Se a trava de escrita barrar, o erro aparece aqui e nada é lançado.
      lancamentoPendente.comprovante = await enviarComprovante(arquivo);
    }
    $('lan-confirmar').textContent = 'Gravando…';
    const d = await api('lancar', { lancamento: lancamentoPendente });
    $('lan-resultado').textContent = 'Lançamento gravado. ID ' + d.id + '.';
    lancamentoPendente = null; $('lancar-form').reset();
    $('lan-data').value = new Date().toISOString().slice(0, 10); preencherCategorias();
    $('lan-comprovante-nome').textContent = 'Nenhum arquivo escolhido. O envio acontece ao confirmar.';
    await atualizarPainelRelatorios();
    try { dadosDizimos = await api('dizimos'); renderizar(); } catch (e) {}
  } catch (e) {
    $('lan-resultado').textContent = e.message; // ex.: trava de escrita — sem quebrar a tela
  } finally {
    enviandoLancamento = false;
    $('lan-confirmar').disabled = false; $('lan-voltar').disabled = false;
    $('lan-confirmar').textContent = 'Confirmar lançamento';
  }
};

/* ---------------- Lançamentos: buscar/editar/excluir/comprovante ---------------- */
async function carregarLancamentos() {
  if (ehConselho()) return;
  $('lanc-status').textContent = 'Carregando…';
  try {
    const extra = {};
    const tipo = $('lanc-tipo').value, busca = $('lanc-busca').value.trim();
    if (tipo) extra.tipo = tipo;
    if (busca) extra.busca = busca;
    const d = await api('lancamentos', extra);
    listaLancamentos = (d && d.itens) || [];
    $('lanc-status').textContent = listaLancamentos.length + ' lançamento(s). Toque em Editar para corrigir.';
    renderizarLancamentos();
  } catch (e) {
    $('lanc-status').textContent = e.message;
  }
}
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
    const url = await enviarComprovante(arquivo, { tipo: editandoLancamento.tipo, id: editandoLancamento.id });
    editandoLancamento.comprovante = url;
    $('lanc-status').textContent = 'Comprovante anexado.';
    renderizarLancamentos();
    carregarLancamentos().catch(() => {});
  } catch (e) { $('lanc-status').textContent = e.message; }
};
function abrirEditorLancamento(x) {
  if (!x) return;
  editandoLancamento = x; edicaoPendente = null;
  $('lanc-editor-titulo').textContent = 'Editar ' + (x.tipo === 'despesa' ? 'despesa' : 'receita') + ' #' + x.id;
  $('ed-data').value = x.dataISO || dataParaISO(x.data);
  $('ed-valor').value = Math.abs(Number(x.valor) || 0).toFixed(2);
  $('ed-tipo').value = x.tipo === 'despesa' ? 'Despesa' : 'Receita';
  const cats = CATEGORIAS[x.tipo] || [];
  $('ed-categoria').innerHTML = cats.map(c => '<option' + (c === x.categoria ? ' selected' : '') + '>' + esc(c) + '</option>').join('') +
    (x.categoria && !cats.includes(x.categoria) ? '<option selected>' + esc(x.categoria) + '</option>' : '');
  $('ed-descricao').value = x.descricao || '';
  $('ed-comprovante').value = x.comprovante || '';
  $('ed-confirmacao').hidden = true; $('ed-resultado').textContent = '';
  $('lanc-editor').hidden = false;
  $('lanc-editor').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
$('ed-cancelar').onclick = () => { $('lanc-editor').hidden = true; editandoLancamento = null; edicaoPendente = null; };
$('lanc-editar-form').onsubmit = ev => {
  ev.preventDefault();
  if (!editandoLancamento) return;
  edicaoPendente = {
    tipo: editandoLancamento.tipo, id: editandoLancamento.id,
    data: $('ed-data').value, categoria: $('ed-categoria').value,
    descricao: $('ed-descricao').value.trim(), valor: Number($('ed-valor').value),
    comprovante: $('ed-comprovante').value.trim()
  };
  if (!edicaoPendente.valor || edicaoPendente.valor <= 0) { $('ed-resultado').textContent = 'Informe um valor maior que zero.'; return; }
  $('ed-resumo').innerHTML =
    '<dt>Tipo</dt><dd>' + (edicaoPendente.tipo === 'despesa' ? 'Despesa' : 'Receita') + ' #' + esc(edicaoPendente.id) + '</dd>' +
    '<dt>Data</dt><dd>' + esc(isoParaBR(edicaoPendente.data)) + '</dd>' +
    '<dt>Categoria</dt><dd>' + esc(edicaoPendente.categoria) + '</dd>' +
    '<dt>Descrição</dt><dd>' + esc(edicaoPendente.descricao) + '</dd>' +
    '<dt>Valor</dt><dd>' + moedaReal(edicaoPendente.valor) + '</dd>' +
    '<dt>Comprovante</dt><dd>' + (edicaoPendente.comprovante ? 'Sim' : 'Nenhum') + '</dd>';
  $('ed-confirmacao').hidden = false;
  $('ed-confirmacao').scrollIntoView({ behavior: 'smooth', block: 'center' });
};
$('ed-voltar').onclick = () => { $('ed-confirmacao').hidden = true; edicaoPendente = null; };
$('ed-confirmar').onclick = async () => {
  if (!edicaoPendente) return;
  $('ed-confirmar').disabled = true;
  try {
    await api('lancamento-editar', { lancamento: edicaoPendente });
    $('ed-resultado').textContent = 'Alteração gravada.';
    $('lanc-editor').hidden = true; edicaoPendente = null; editandoLancamento = null;
    await carregarLancamentos(); await atualizarPainelRelatorios();
  } catch (e) { $('ed-resultado').textContent = e.message; }
  finally { $('ed-confirmar').disabled = false; }
};
async function excluirLancamento(x) {
  if (!x) return;
  const ok = await confirmarAcao('Excluir lançamento?',
    (x.tipo === 'despesa' ? 'Despesa' : 'Receita') + ' de ' + (x.data || isoParaBR(x.dataISO)) + ' — ' + x.descricao + ' — ' + moedaReal(Math.abs(Number(x.valor) || 0)) + '. Esta exclusão fica registrada nos logs.',
    'Excluir', true);
  if (!ok) return;
  try {
    await api('lancamento-excluir', { tipo: x.tipo, id: x.id });
    $('lanc-status').textContent = 'Lançamento excluído.';
    await carregarLancamentos(); await atualizarPainelRelatorios();
  } catch (e) { $('lanc-status').textContent = e.message; }
}

/* ---------------- Recibos ---------------- */
function totalRecibo(itens, desconto) {
  const soma = (itens || []).reduce((s, i) => s + (Number(i.valor) || 0), 0);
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
  div.innerHTML = '<label>Descrição do item <input class="rec-item-desc" maxlength="180" placeholder="Ex.: Serviço, material…" value="' + esc(item.descricao || '') + '"></label>' +
    '<label>Valor (R$) <input class="rec-item-valor" type="number" inputmode="decimal" min="0" step="0.01" value="' + (item.valor != null ? Number(item.valor).toFixed(2) : '') + '"></label>' +
    '<button type="button" class="botao-mini perigo-texto rec-item-remover" aria-label="Remover item">Remover</button>';
  div.querySelector('.rec-item-remover').onclick = () => { div.remove(); atualizarTotalRecibo(); };
  div.querySelectorAll('input').forEach(inp => inp.addEventListener('input', atualizarTotalRecibo));
  return div;
}
function itensReciboFormulario() {
  return [...document.querySelectorAll('#rec-itens .rec-item')].map(div => ({
    descricao: div.querySelector('.rec-item-desc').value.trim(),
    valor: Number(div.querySelector('.rec-item-valor').value) || 0
  })).filter(i => i.descricao || i.valor);
}
function atualizarTotalRecibo() {
  $('rec-total').value = moedaReal(totalRecibo(itensReciboFormulario(), Number($('rec-desconto').value) || 0));
}
function abrirEditorRecibo(x) {
  editandoReciboId = x ? x.id : null;
  $('recibo-editor-titulo').textContent = x ? 'Editar recibo #' + x.id : 'Novo recibo';
  $('rec-data').value = x ? (dataParaISO(x.data) || new Date().toISOString().slice(0, 10)) : new Date().toISOString().slice(0, 10);
  $('rec-beneficiario').value = x ? (x.beneficiario || '') : '';
  $('rec-detalhe').value = x ? (x.detalhe || '') : '';
  $('rec-desconto').value = x ? (Number(x.desconto) || 0).toFixed(2) : '0';
  $('rec-itens').innerHTML = '';
  const itens = x && Array.isArray(x.itens) && x.itens.length ? x.itens : [{}];
  itens.forEach(i => $('rec-itens').appendChild(linhaItemRecibo(i)));
  $('rec-resultado').textContent = '';
  atualizarTotalRecibo();
  $('recibo-editor').hidden = false;
  $('recibo-editor').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
$('recibo-novo').onclick = () => abrirEditorRecibo(null);
$('rec-item-adicionar').onclick = () => { $('rec-itens').appendChild(linhaItemRecibo()); atualizarTotalRecibo(); };
$('rec-desconto').addEventListener('input', atualizarTotalRecibo);
$('rec-cancelar').onclick = () => { $('recibo-editor').hidden = true; editandoReciboId = null; };
$('recibo-form').onsubmit = async ev => {
  ev.preventDefault();
  const itens = itensReciboFormulario();
  if (!itens.length) { $('rec-resultado').textContent = 'Adicione pelo menos um item.'; return; }
  const recibo = {
    data: $('rec-data').value, beneficiario: $('rec-beneficiario').value.trim(),
    detalhe: $('rec-detalhe').value.trim(), itens, desconto: Number($('rec-desconto').value) || 0
  };
  if (editandoReciboId != null) recibo.id = editandoReciboId;
  try {
    const d = await api('recibo-salvar', { recibo });
    $('rec-resultado').textContent = 'Recibo gravado' + (d && d.id ? ' (ID ' + d.id + ')' : '') + '.';
    $('recibo-editor').hidden = true; editandoReciboId = null;
    await carregarRecibos();
  } catch (e) { $('rec-resultado').textContent = e.message; }
};
async function excluirRecibo(x) {
  if (!x) return;
  const ok = await confirmarAcao('Excluir recibo?', 'Recibo de ' + x.data + ' para ' + x.beneficiario + ' — ' + moedaReal(x.total != null ? x.total : totalRecibo(x.itens, x.desconto)) + '.', 'Excluir', true);
  if (!ok) return;
  try { await api('recibo-excluir', { id: x.id }); $('rec-status').textContent = 'Recibo excluído.'; await carregarRecibos(); }
  catch (e) { $('rec-status').textContent = e.message; }
}
function folhaReciboHtml(x) {
  const total = x.total != null ? Number(x.total) : totalRecibo(x.itens, x.desconto);
  const itens = (x.itens || []).map(i => '<tr><td>' + esc(i.descricao) + '</td><td>' + moedaReal(i.valor) + '</td></tr>').join('');
  const dataBr = /^\d{4}-\d{2}-\d{2}/.test(String(x.data)) ? isoParaBR(x.data) : x.data;
  return '<div class="folha-recibo">' +
    '<div class="folha-cabecalho"><img src="logo-ipvp-branca.png" alt="Igreja Presbiteriana em Várzea do Poço">' +
    '<div><strong>Igreja Presbiteriana em Várzea do Poço</strong><small>Tesouraria IPVP' + (x.id ? ' · Recibo nº ' + esc(x.id) : '') + '</small></div></div>' +
    '<h2>Recibo</h2>' +
    '<p>Pagamos a <strong>' + esc(x.beneficiario) + '</strong> a importância de <strong>' + moedaReal(total) + '</strong> (' + esc(valorPorExtenso(total)) + ')' +
    (x.detalhe ? ', referente a ' + esc(x.detalhe) : '') + '.</p>' +
    '<table><thead><tr><th>Item</th><th>Valor</th></tr></thead><tbody>' + itens +
    (Number(x.desconto) ? '<tr><td>Desconto</td><td>− ' + moedaReal(x.desconto) + '</td></tr>' : '') +
    '<tr class="folha-total"><td>Total</td><td>' + moedaReal(total) + '</td></tr></tbody></table>' +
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
    renderizarCompromissos();
  } catch (e) { $('comp-status').textContent = e.message; }
}
function renderizarCompromissos() {
  const ul = $('comp-lista'); if (!ul) return;
  ul.innerHTML = listaCompromissos.map((x, i) => {
    const ativo = x.ativo !== false && String(x.ativo).toLowerCase() !== 'não' && String(x.ativo).toLowerCase() !== 'nao';
    return '<li><div class="item-texto"><span>' + esc(x.nome) + ' <span class="selo ' + (ativo ? 'selo-ativo' : 'selo-inativo') + '">' + (ativo ? 'Ativo' : 'Inativo') + '</span></span>' +
      '<small class="muted">' + esc(x.categoria || '') + (x.tipo ? ' · ' + esc(x.tipo) : '') +
      (x.parcelas ? ' · ' + esc(x.parcelas) + ' parcela(s)' : '') + (x.obs ? ' · ' + esc(x.obs) : '') + '</small></div>' +
      '<b>' + moeda(x.valor) + '</b>' +
      '<div class="item-acoes">' +
      '<button type="button" class="botao-mini" data-comp-editar="' + i + '">Editar</button>' +
      '<button type="button" class="botao-mini perigo-texto" data-comp-excluir="' + i + '">Excluir</button>' +
      '</div></li>';
  }).join('') || '<li>Nenhum compromisso cadastrado.</li>';
  ul.querySelectorAll('[data-comp-editar]').forEach(b => b.onclick = () => abrirEditorCompromisso(listaCompromissos[Number(b.dataset.compEditar)]));
  ul.querySelectorAll('[data-comp-excluir]').forEach(b => b.onclick = () => excluirCompromisso(listaCompromissos[Number(b.dataset.compExcluir)]));
}
function abrirEditorCompromisso(x) {
  editandoCompromissoId = x ? x.id : null;
  $('comp-editor-titulo').textContent = x ? 'Editar compromisso' : 'Novo compromisso';
  const todas = [...CATEGORIAS.despesa, ...CATEGORIAS.receita];
  $('comp-categoria').innerHTML = todas.map(c => '<option' + (x && c === x.categoria ? ' selected' : '') + '>' + esc(c) + '</option>').join('') +
    (x && x.categoria && !todas.includes(x.categoria) ? '<option selected>' + esc(x.categoria) + '</option>' : '');
  $('comp-nome').value = x ? (x.nome || '') : '';
  $('comp-tipo').value = x ? (x.tipo || '') : 'Mensal';
  $('comp-parcelas').value = x ? (x.parcelas || 1) : 1;
  $('comp-valor').value = x ? Number(x.valor || 0).toFixed(2) : '';
  $('comp-ativo').checked = x ? !(x.ativo === false || /^(não|nao)$/i.test(String(x.ativo))) : true;
  $('comp-obs').value = x ? (x.obs || '') : '';
  $('comp-resultado').textContent = '';
  $('comp-editor').hidden = false;
  $('comp-editor').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
$('comp-novo').onclick = () => abrirEditorCompromisso(null);
$('comp-cancelar').onclick = () => { $('comp-editor').hidden = true; editandoCompromissoId = null; };
$('comp-form').onsubmit = async ev => {
  ev.preventDefault();
  const compromisso = {
    nome: $('comp-nome').value.trim(), categoria: $('comp-categoria').value,
    tipo: $('comp-tipo').value.trim(), parcelas: Number($('comp-parcelas').value) || 1,
    valor: Number($('comp-valor').value) || 0, ativo: $('comp-ativo').checked,
    obs: $('comp-obs').value.trim()
  };
  if (editandoCompromissoId != null) compromisso.id = editandoCompromissoId;
  try {
    await api('compromisso-salvar', { compromisso });
    $('comp-editor').hidden = true; editandoCompromissoId = null;
    await carregarCompromissos();
    $('comp-status').textContent = 'Compromisso gravado.';
  } catch (e) { $('comp-resultado').textContent = e.message; }
};
async function excluirCompromisso(x) {
  if (!x) return;
  const ok = await confirmarAcao('Excluir compromisso?', x.nome + ' — ' + moedaReal(x.valor) + '.', 'Excluir', true);
  if (!ok) return;
  try { await api('compromisso-excluir', { id: x.id }); await carregarCompromissos(); $('comp-status').textContent = 'Compromisso excluído.'; }
  catch (e) { $('comp-status').textContent = e.message; }
}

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
    '<td><input type="checkbox" class="imp-selecionado" checked aria-label="Importar esta linha"></td>' +
    '<td><input type="date" class="imp-data" value="' + esc(x.data) + '"></td>' +
    '<td><input type="text" class="imp-descricao" maxlength="200" value="' + esc(x.descricao) + '"></td>' +
    '<td><select class="imp-tipo"><option value="receita"' + (x.tipo === 'receita' ? ' selected' : '') + '>Receita</option>' +
    '<option value="despesa"' + (x.tipo === 'despesa' ? ' selected' : '') + '>Despesa</option></select></td>' +
    '<td><select class="imp-categoria">' + opcoesCategoria(x.tipo, x.categoria) + '</select></td>' +
    '<td><input type="number" class="imp-valor" inputmode="decimal" min="0.01" step="0.01" value="' + Number(x.valor).toFixed(2) + '"></td></tr>'
  ).join('');
  document.querySelectorAll('#imp-linhas tr').forEach(tr => {
    tr.querySelector('.imp-tipo').onchange = ev => {
      const tipo = ev.target.value;
      tr.querySelector('.imp-categoria').innerHTML = opcoesCategoria(tipo, Puro.sugerirCategoria(tr.querySelector('.imp-descricao').value, tipo));
      atualizarResumoImportacao();
    };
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
        valor: Math.round((Number(tr.querySelector('.imp-valor').value) || 0) * 100) / 100
      };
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
  itensImportacao = []; loteImportacao = '';
  renderizarPreviaImportacao();
  try {
    const bytes = new Uint8Array(await arquivo.arrayBuffer());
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
    const agora = new Date();
    loteImportacao = 'LOTE-' + agora.toISOString().slice(0, 10).replace(/-/g, '') + '-' +
      String(agora.getHours()).padStart(2, '0') + String(agora.getMinutes()).padStart(2, '0') + String(agora.getSeconds()).padStart(2, '0') +
      '-' + Math.random().toString(16).slice(2, 6).toUpperCase();
    $('imp-status').textContent = itensImportacao.length + ' linha(s) reconhecida(s). Revise tipo, categoria e valores antes de importar — linhas repetidas são ignoradas pelo servidor.';
    renderizarPreviaImportacao();
  } catch (e) {
    $('imp-status').textContent = e.message;
  }
};
$('imp-confirmar').onclick = async () => {
  const itens = itensSelecionadosImportacao();
  if (!itens.length) { $('imp-resultado').textContent = 'Selecione pelo menos uma linha válida.'; return; }
  const ok = await confirmarAcao('Importar extrato?',
    itens.length + ' lançamento(s) serão enviados no lote ' + loteImportacao + '. Linhas já importadas antes (mesma data, descrição e valor) são ignoradas.',
    'Importar');
  if (!ok) return;
  $('imp-confirmar').disabled = true;
  $('imp-confirmar').textContent = 'Importando…';
  try {
    // Mesmo lote numa nova tentativa: reenvio não duplica.
    const d = await api('extrato-importar', { lote: { idLote: loteImportacao, itens } });
    $('imp-resultado').textContent = 'Importação concluída (lote ' + (d.idLote || loteImportacao) + '): ' +
      (d.inseridos ?? 0) + ' inserido(s), ' + (d.ignorados ?? 0) + ' ignorado(s) por já existirem.';
    itensImportacao = []; loteImportacao = ''; $('imp-arquivo').value = '';
    $('imp-linhas').innerHTML = ''; $('imp-resumo-texto').textContent = '';
    document.querySelector('.imp-tabela-wrap').style.display = 'none';
    $('imp-confirmar').hidden = true;
    $('imp-previa').hidden = false; // mantém só o resultado visível
    await atualizarPainelRelatorios();
  } catch (e) {
    $('imp-resultado').textContent = e.message; // ex.: trava de escrita — prévia mantida p/ tentar de novo
  } finally {
    $('imp-confirmar').disabled = false;
    $('imp-confirmar').textContent = 'Revisar e importar selecionados';
  }
};

/* ---------------- Histórico 2026 (relatório; conselho pode ver) ---------------- */
async function carregarHistorico() {
  $('hist-status').textContent = 'Carregando…';
  try {
    dadosHistorico = await api('historico-2026');
    preencherCategoriasHistorico();
    $('hist-status').textContent = dadosHistorico.arquivado
      ? 'Arquivo morto: valores da aba Historico_2026.'
      : 'Prévia calculada dos lançamentos de 2026 (ainda não arquivado).';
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
  if (papel !== 'pastor') return;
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
  $('saldo-confirmar').disabled = !!existente || enviandoSaldoAbertura;
  $('saldo-preencher').disabled = !!existente;
}
$('saldo-preencher').onclick = () => {
  if (!dadosSaldoAbertura) return;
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
  if (papel !== 'pastor' || enviandoSaldoAbertura) return;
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

/* ---------------- Início ---------------- */
renderizar();
if (token) carregar().catch(() => { apagarAcessoSalvo(); token = ''; papel = ''; $('login').hidden = false; });
if ('serviceWorker' in navigator) {
  navigator.serviceWorker.register('sw.js').then(reg => {
    reg.addEventListener('updatefound', () => { const w = reg.installing; if (!w) return; w.addEventListener('statechange', () => {
      if (w.state === 'installed' && navigator.serviceWorker.controller) { const a = $('aviso'); a.hidden = false; a.innerHTML = 'Nova versão disponível. <button onclick="location.reload()">Atualizar agora</button>'; }
    }); });
  }).catch(() => {});
}
}
