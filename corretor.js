/* Corretor dos testes. Lê o .xlsx no próprio navegador: o arquivo não é enviado para lugar nenhum. */
(function () {
  'use strict';
  var ERROS = { '#DIV/0!': '#DIV/0! (divisão por zero ou por célula vazia)', '#NAME?': '#NOME? (nome da função escrito errado)', '#VALUE!': '#VALOR! (há texto no lugar de número)', '#REF!': '#REF! (a célula usada foi excluída)', '#NUM!': '#NÚM! (número inválido, confira a posição)', '#N/A': '#N/D (valor não encontrado)' };
  function falha(m) { var e = new Error(m); e.aviso = true; return e; }

  async function abrirZip(buf) {
    var v = new DataView(buf), n = buf.byteLength, p = n - 22;
    if (n > 8 && v.getUint32(0) === 0xD0CF11E0) throw falha('Este arquivo está em um formato antigo ou tem senha. No Excel, use Salvar como e escolha Pasta de Trabalho do Excel (.xlsx).');
    while (p >= 0 && v.getUint32(p, true) !== 0x06054b50) p--;
    if (p < 0) throw falha('Este arquivo não é uma planilha .xlsx.');
    var qtd = v.getUint16(p + 10, true), pos = v.getUint32(p + 16, true), itens = {}, d = new TextDecoder();
    for (var i = 0; i < qtd; i++) {
      var tn = v.getUint16(pos + 28, true);
      itens[d.decode(new Uint8Array(buf, pos + 46, tn))] = { met: v.getUint16(pos + 10, true), tam: v.getUint32(pos + 20, true), ini: v.getUint32(pos + 42, true) };
      pos += 46 + tn + v.getUint16(pos + 30, true) + v.getUint16(pos + 32, true);
    }
    return async function (nome) {
      var x = itens[nome]; if (!x) return null;
      var ini = x.ini + 30 + v.getUint16(x.ini + 26, true) + v.getUint16(x.ini + 28, true), dados = new Uint8Array(buf, ini, x.tam);
      if (x.met !== 0) {
        if (typeof DecompressionStream === 'undefined') throw falha('Seu navegador é antigo e não consegue abrir a planilha. Atualize o navegador ou use o Chrome ou o Edge.');
        dados = await new Response(new Blob([dados]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer();
      }
      return new DOMParser().parseFromString(new TextDecoder().decode(dados), 'application/xml');
    };
  }
  var tags = function (no, t) { return Array.prototype.slice.call(no.getElementsByTagNameNS('*', t)); };

  async function lerAba(buf, aba) {
    var ler = await abrirZip(buf), wb = await ler('xl/workbook.xml'), rel = await ler('xl/_rels/workbook.xml.rels');
    if (!wb || !rel) throw falha('Este arquivo não é uma planilha .xlsx.');
    var s = tags(wb, 'sheet').filter(function (x) { return x.getAttribute('name') === aba; })[0];
    if (!s) throw falha('Não encontrei a aba "' + aba + '". Confira se este é o arquivo do teste e se você não mudou o nome da aba.');
    var id = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    var alvo = tags(rel, 'Relationship').filter(function (x) { return x.getAttribute('Id') === id; })[0].getAttribute('Target');
    var folha = await ler(alvo.charAt(0) === '/' ? alvo.slice(1) : 'xl/' + alvo), ss = await ler('xl/sharedStrings.xml');
    var texto = function (n) { return tags(n, 't').map(function (t) { return t.textContent; }).join(''); };
    var frases = ss ? tags(ss, 'si').map(texto) : [], cel = {}, grupo = {};
    tags(folha, 'c').forEach(function (c) {
      var t = c.getAttribute('t'), v = tags(c, 'v')[0], f = tags(c, 'f')[0], valor = null, form = null;
      if (t === 'inlineStr') valor = texto(c);
      else if (v && v.textContent !== '') valor = t === 's' ? frases[+v.textContent] : (t === 'str' || t === 'e') ? v.textContent : Number(v.textContent);
      if (f) {
        form = f.textContent; var si = f.getAttribute('si');
        if (f.getAttribute('t') === 'shared') { if (form) grupo[si] = form; else form = grupo[si] || '?'; }
      }
      if (typeof valor === 'string' && valor.trim() === '') valor = null;
      if (valor !== null || form !== null) cel[c.getAttribute('r')] = { valor: valor, erro: t === 'e', logico: t === 'b', formula: form };
    });
    return cel;
  }

  function funcoes(f) { return (f.replace(/"[^"]*"/g, '').replace(/_xl(fn|ws)\./gi, '').toUpperCase().match(/[A-Z][A-Z0-9.]*(?=\()/g) || []); }
  var igual = function (a, b) { return Math.abs(a - b) <= Math.max(1e-6, Math.abs(b) * 1e-9); };

  /* Erro em cascata: refaz a conta com as respostas do próprio aluno, para um engano no começo não derrubar o resto. */
  function cascata(cel, k) {
    if (!k) return null;
    var col = k.de.replace(/\d/g, ''), l = [], v = function (r) { return cel[r] && typeof cel[r].valor === 'number' ? cel[r].valor : null; };
    for (var i = +k.de.replace(/\D/g, ''); i <= +k.ate.replace(/\D/g, ''); i++) if (v(col + i) !== null) l.push(v(col + i));
    if (!l.length) return null;
    var soma = l.reduce(function (a, b) { return a + b; }, 0);
    return k.conta === 'SUM' ? soma : k.conta === 'AVERAGE' ? soma / l.length : k.conta === 'MAX' ? Math.max.apply(null, l) : k.conta === 'MIN' ? Math.min.apply(null, l) : Math.round(l[0] / k.divisor * 100) / 100;
  }

  function conferir(c, alvo, item, cel) {
    if (!c) return [0, 'Está vazia. ' + item.dica];
    if (c.erro) return [0, 'Mostra o erro ' + (ERROS[c.valor] || c.valor) + '. ' + item.dica];
    if (c.valor === null) return [0, 'A fórmula ainda não foi calculada. Abra o arquivo no Excel, salve e carregue de novo.'];
    var txt = typeof alvo.valor === 'string', logico = typeof alvo.valor === 'boolean', plano = function (t) { return String(t).trim().replace(/\s+/g, ' ').toUpperCase(); };
    if (logico && !c.logico) return [0, 'Deveria mostrar VERDADEIRO ou FALSO. ' + item.dica];
    if (!txt && !logico && (typeof c.valor !== 'number' || isNaN(c.valor))) return [0, 'Tem um texto, e não um número. ' + item.dica];
    var certo = txt ? plano(c.valor) === plano(alvo.valor) : logico ? !!c.valor === alvo.valor : alvo.valor === null ? c.valor % 1 === 0 && c.valor >= alvo.min && c.valor <= alvo.max : igual(c.valor, alvo.valor);
    if (!certo && c.formula !== null) { var k = cascata(cel, alvo.cascata); certo = k !== null && igual(c.valor, k); }
    if (!certo) return [0, (txt ? 'A resposta não confere. Veja também se o texto está igual ao do enunciado. ' : 'O valor não confere. ') + item.dica];
    if (c.formula === null) return [0.5, 'O valor está certo, mas foi digitado. ' + item.dica];
    if (item.funcoes.length && !(item.todas ? item.funcoes.every(function (f) { return funcoes(c.formula).indexOf(f) >= 0; }) : funcoes(c.formula).some(function (f) { return item.funcoes.indexOf(f) >= 0; }))) return [0.5, 'O valor está certo, mas falta a função pedida. ' + item.dica];
    return [1, ''];
  }

  function corrigir(cel, regra) {
    var r = { nota: 0, certas: 0, total: 0, itens: [], mudou: [] };
    Object.keys(regra.dados).forEach(function (k) { var c = cel[k]; if (!c || typeof c.valor !== 'number' || !igual(c.valor, regra.dados[k])) r.mudou.push(k); });
    regra.itens.forEach(function (item) {
      var soma = 0, erros = [];
      item.celulas.forEach(function (a) { var x = conferir(cel[a.ref], a, item, cel); soma += x[0]; r.total++; if (x[0] === 1) r.certas++; else erros.push([a.ref, x[1]]); });
      var pontos = item.pontos * soma / item.celulas.length; r.nota += pontos;
      r.itens.push({ titulo: item.titulo, pontos: pontos, vale: item.pontos, erros: erros });
    });
    r.nota = Math.round(r.nota * 10 + 1e-9) / 10;
    if (r.nota === 10 && r.certas < r.total) r.nota = 9.9;
    r.conceito = r.nota >= 9 ? 'Excelente' : r.nota >= 7 ? 'Bom' : r.nota >= 5 ? 'Regular' : 'Precisa revisar';
    return r;
  }

  function el(t, cls, txt) { var e = document.createElement(t); if (cls) e.className = cls; if (txt !== undefined) e.textContent = txt; return e; }
  var num = function (n, d) { return n.toFixed(d).replace('.', ','); };
  function mostrar(alvo, r) {
    alvo.textContent = '';
    var topo = el('div', 'nota'), n = el('p', 'valor', num(r.nota, 1)), d = el('div');
    d.appendChild(el('p', 'conceito', r.conceito)); d.appendChild(el('p', '', 'Você acertou ' + r.certas + ' de ' + r.total + ' respostas.'));
    topo.appendChild(n); topo.appendChild(d); alvo.appendChild(topo);
    if (r.mudou.length) alvo.appendChild(el('p', 'aviso', 'Alguns dados do teste foram alterados ou mudaram de lugar: ' + r.mudou.slice(0, 6).join(', ') + (r.mudou.length > 6 ? ' e outros' : '') + '. Isso pode derrubar a nota. Se foi sem querer, baixe o arquivo de novo.'));
    var ol = el('ul', 'itens');
    r.itens.forEach(function (i) {
      var li = el('li', i.erros.length ? (i.pontos > 0 ? 'meio' : 'zero') : 'ok'), c = el('div', 'cab');
      c.appendChild(el('strong', '', i.titulo)); c.appendChild(el('span', '', num(i.pontos, 2) + ' de ' + num(i.vale, 2))); li.appendChild(c);
      if (!i.erros.length) li.appendChild(el('p', '', 'Tudo certo.'));
      var grupos = {}; i.erros.forEach(function (e) { (grupos[e[1]] = grupos[e[1]] || []).push(e[0]); });
      Object.keys(grupos).forEach(function (m) { var p = el('p'); p.appendChild(el('b', '', grupos[m].join(', ') + ': ')); p.appendChild(document.createTextNode(m)); li.appendChild(p); });
      ol.appendChild(li);
    });
    alvo.appendChild(ol);
    alvo.appendChild(el('p', '', r.certas === r.total ? 'Parabéns, você dominou esta aula.' : 'Corrija as células indicadas, salve no Excel e carregue de novo. Você pode tentar quantas vezes quiser.'));
  }

  window.Corretor = { lerAba: lerAba, corrigir: corrigir, mostrar: mostrar };
  document.addEventListener('DOMContentLoaded', function () {
    var campo = document.getElementById('arquivo-teste'); if (!campo) return;
    var regra = JSON.parse(document.getElementById('regras-teste').textContent), alvo = document.getElementById('resultado-teste');
    campo.addEventListener('change', async function () {
      var f = campo.files[0]; if (!f) return;
      alvo.textContent = ''; alvo.appendChild(el('p', '', 'Corrigindo...'));
      try { mostrar(alvo, corrigir(await lerAba(await f.arrayBuffer(), regra.aba), regra)); }
      catch (e) { alvo.textContent = ''; alvo.appendChild(el('p', 'aviso', e.aviso ? e.message : 'Não consegui ler este arquivo. Feche a planilha no Excel, confira se ela foi salva como .xlsx e tente de novo.')); }
      campo.value = '';
    });
  });
})();
