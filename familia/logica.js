/* ===== Minhas Contas (versão família): os dados ficam só neste aparelho =====
   Imita, dentro do navegador, a planilha e os serviços do Google que o servidor do app usa.
   Assim a lógica (ciclo do cartão, parcelas, plano semanal, histórico) é a mesma já testada. */
var MC = (function () {
  var CHAVE = 'mcf_dados_v1';
  var dados = { abas: {}, props: {} };
  // Vários cartões: cada cartão tem suas próprias abas de Ajustes, Fatura e Plano, e seus alertas.
  // O 1º cartão ("c1") usa os nomes originais, para os dados de quem já usava o app continuarem valendo.
  var cartao = 'c1';
  var ABAS_DO_CARTAO = { 'Configurações': 1, 'Fatura': 1, 'Plano Semanal': 1 };
  function nomeReal(n) { return ABAS_DO_CARTAO[n] && cartao !== 'c1' ? n + '#' + cartao : n; }
  function propReal(k) { return /^alerta_/.test(k) && cartao !== 'c1' ? cartao + ':' + k : k; }

  function reviver(k, v) { return v && typeof v === 'object' && v.$d ? new Date(v.$d) : v; }
  function serializar() {
    return JSON.stringify(dados, function (k, v) {
      var o = this[k];
      return o instanceof Date ? { $d: o.toISOString() } : v;
    });
  }
  function carregar() {
    try { var t = localStorage.getItem(CHAVE); if (t) dados = JSON.parse(t, reviver); } catch (e) {}
    if (!dados.abas) dados.abas = {}; if (!dados.props) dados.props = {};
  }
  function salvar() {
    try { localStorage.setItem(CHAVE, serializar()); }
    catch (e) { throw new Error('O celular está sem espaço para salvar. Libere espaço e tente de novo.'); }
  }
  carregar();

  // ---------- Planilha de mentira ----------
  function col(l) { var n = 0; for (var i = 0; i < l.length; i++) n = n * 26 + (l.charCodeAt(i) - 64); return n; }
  function intervalo(sh, r, c, nr, nc) {
    var d = dados.abas[sh];
    var R = {
      getValues: function () {
        var out = [];
        for (var i = 0; i < nr; i++) {
          var row = d[r - 1 + i] || [], o = [];
          for (var j = 0; j < nc; j++) { var v = row[c - 1 + j]; o.push(v === undefined || v === null ? '' : v); }
          out.push(o);
        }
        return out;
      },
      getValue: function () { return R.getValues()[0][0]; },
      setValues: function (v) {
        v.forEach(function (row, i) {
          var idx = r - 1 + i; d[idx] = d[idx] || [];
          row.forEach(function (x, j) { d[idx][c - 1 + j] = x; });
        });
        return R;
      },
      setValue: function (x) { return R.setValues([[x]]); }
    };
    // formatação de planilha não tem efeito aqui
    ['setNumberFormat', 'setFontWeight', 'setFontColor', 'setBackground', 'setHorizontalAlignment'].forEach(function (m) { R[m] = function () { return R; }; });
    return R;
  }
  function aba(nome) {
    var S = {
      getName: function () { return nome; },
      getLastRow: function () {
        var d = dados.abas[nome], n = d.length;
        while (n > 0 && !(d[n - 1] || []).some(function (x) { return x !== '' && x !== null && x !== undefined; })) n--;
        return n;
      },
      getRange: function (r, c, nr, nc) {
        if (typeof r === 'string') {
          var m = /^([A-Z]+)(\d*)(?::([A-Z]+)(\d*))?$/.exec(r);
          var c1 = col(m[1]), r1 = m[2] ? Number(m[2]) : 1, c2 = m[3] ? col(m[3]) : c1, r2 = m[4] ? Number(m[4]) : Math.max(1, S.getLastRow());
          return intervalo(nome, r1, c1, r2 - r1 + 1, c2 - c1 + 1);
        }
        return intervalo(nome, r, c, nr || 1, nc || 1);
      },
      appendRow: function (row) { dados.abas[nome].splice(S.getLastRow(), 0, row.slice()); return S; },
      deleteRow: function (i) { dados.abas[nome].splice(i - 1, 1); return S; },
      clear: function () { dados.abas[nome] = []; return S; },
      setFrozenRows: function () { return S; },
      setColumnWidth: function () { return S; }
    };
    return S;
  }
  var planilhaFalsa = {
    getSheetByName: function (n) { n = nomeReal(n); return dados.abas[n] ? aba(n) : null; },
    insertSheet: function (n) { n = nomeReal(n); dados.abas[n] = dados.abas[n] || []; return aba(n); },
    getUrl: function () { return '#'; }, getId: function () { return 'local'; },
    rename: function () {}, setActiveSheet: function () {}
  };

  // ---------- Serviços do Google imitados ----------
  var pad = function (n) { return ('0' + n).slice(-2); };
  window.SpreadsheetApp = { openById: function () { return planilhaFalsa; }, flush: function () {} };
  window.PropertiesService = { getScriptProperties: function () {
    return {
      getProperty: function (k) { k = propReal(k); return Object.prototype.hasOwnProperty.call(dados.props, k) ? dados.props[k] : null; },
      setProperty: function (k, v) { dados.props[propReal(k)] = String(v); },
      deleteProperty: function (k) { delete dados.props[propReal(k)]; },
      getKeys: function () { return Object.keys(dados.props); },
      getProperties: function () { return Object.assign({}, dados.props); }
    };
  } };
  window.LockService = { getScriptLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } };
  window.MailApp = { sendEmail: function () {} };
  window.Logger = { log: function () {} };
  window.Utilities = {
    formatDate: function (d, tz, f) {
      var lit = []; f = f.replace(/'([^']*)'/g, function (_, t) { lit.push(t); return '\u0001'; });
      f = f.replace('yyyy', d.getFullYear()).replace('MM', pad(d.getMonth() + 1)).replace('dd', pad(d.getDate()))
        .replace('HH', pad(d.getHours())).replace('mm', pad(d.getMinutes()));
      return f.replace(/\u0001/g, function () { return lit.shift(); });
    },
    formatString: function (f, v) { return Number(v).toFixed(2); },
    getUuid: function () {
      if (window.crypto && crypto.randomUUID) return crypto.randomUUID();
      return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (ch) { var r = Math.random() * 16 | 0; return (ch === 'x' ? r : (r & 3 | 8)).toString(16); });
    }
  };

  return {
    vazio: function () { return !dados.abas['Configurações']; },
    usar: function (id) { cartao = id || 'c1'; },
    cartaoAtual: function () { return cartao; },
    /** Os nomes de quem usa valem para todos os cartões: ficam nos Ajustes do 1º cartão. */
    pessoasBase: function () { var c = dados.abas['Configurações']; return c && c[8] ? String(c[8][1] || '') : ''; },
    gravarPessoas: function (t) { var c = dados.abas['Configurações']; if (c) { c[8] = c[8] || ['Pessoas']; c[8][1] = t; } },
    apagarAbasCartao: function (id) {
      Object.keys(ABAS_DO_CARTAO).forEach(function (n) {
        if (id === 'c1') { if (n !== 'Configurações') dados.abas[n] = [dados.abas[n] && dados.abas[n][0] || []]; }
        else delete dados.abas[n + '#' + id];
      });
      Object.keys(dados.props).forEach(function (k) { if (k.indexOf(id + ':') === 0 || (id === 'c1' && /^alerta_/.test(k))) delete dados.props[k]; });
    },
    salvar: salvar,
    exportar: function () { return serializar(); },
    importar: function (texto) {
      var novo = JSON.parse(texto, reviver);
      if (!novo || !novo.abas || !novo.abas['Configurações']) throw new Error('Este arquivo não é uma cópia do Minhas Contas.');
      dados = novo; salvar();
    },
    apagarTudo: function () { dados = { abas: {}, props: {} }; try { localStorage.removeItem(CHAVE); } catch (e) {} }
  };
})();

/**
 * MINHAS CONTAS — versão família (os dados ficam só neste aparelho)
 *
 *  💳 Cartão Caixa: teto global da fatura, meta, alertas 50/70/90% por cor e e-mail
 *  📋 Contas do mês: checklist com "pago", parcelas que avançam sozinhas (inclusive na virada do ano)
 *  💰 Mês: entradas de Nillo e Dani, saldo real, comparação com o mês anterior e histórico do ano
 *  ✉️ Resumo semanal por e-mail com as contas que vencem na semana
 *
 * Abas: Configurações · Fatura · Contas Fixas · Pagamentos · Entradas
 * Implantação: Executar como "Eu"; acesso "Qualquer pessoa". A tela fica no GitHub Pages
 * (nctcordeiro.github.io/minhas-contas) e só conversa com o servidor por doPost, com sessão aberta por PIN.
 */

const PLANILHA_ID = '1jmydyYnjmRfLm_V9M30NF7qjVGCbyIOnp3gz_GMG4UU';
const FUSO = 'America/Sao_Paulo';
const ABA_CONFIG = 'Configurações';
const ABA_FATURA = 'Fatura';
const ABA_CONTAS = 'Contas Fixas';
const ABA_PAG = 'Pagamentos';
const ABA_ENT = 'Entradas';
const MESES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho',
  'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];
const NIVEIS = ['Tranquilo', 'Atenção', 'Cuidado', 'Perto do limite', 'Estourou o teto'];


/* ============================ Chamadas do app ============================ */

function obterInicio_() {
  const cfg = lerConfig_();
  return { pessoas: cfg.pessoas, cartao: montarCartao_() };
}

function obterCartao_() { return montarCartao_(); }

function atualizarFatura_(valor, quem) {
  valor = arred_(Number(valor));
  if (!(valor >= 0) || valor > 10000000) throw new Error('Valor inválido.');
  const cfg = lerConfig_();
  const c = ciclo_(cfg, hoje_());
  cfg.teto = tetoDoCiclo_(cfg, c);
  let alerta = null;
  comTrava_(function () {
    aba_(ABA_FATURA).appendRow([c.fecha, new Date(), valor, quemValido_(quem, cfg)]);
    SpreadsheetApp.flush();
    const props = PropertiesService.getScriptProperties();
    const chave = 'alerta_' + c.id;
    const anterior = Number(props.getProperty(chave) || 0);
    const pct = cfg.teto > 0 ? valor * 100 / cfg.teto : 0;
    const nivel = nivel_(pct, cfg.faixas);
    if (nivel > anterior) {
      props.setProperty(chave, String(nivel));
      if (cfg.emails.length) { enviarAlerta_(cfg, c, valor, pct, nivel); alerta = { nivel: nivel }; }
    }
  });
  const dados = montarCartao_();
  dados.alerta = alerta;
  return dados;
}

function obterContas_(ym) {
  const v = validarYm_(ym);
  return montarContas_(!ym && v < inicioYm_() ? inicioYm_() : v);
}

/** Inclui ou edita uma despesa (conta fixa, parcelada ou só de um mês). */
function salvarConta_(d, ym) {
  ym = validarYm_(ym);
  d = d || {};
  const nome = String(d.nome || '').trim().replace(/\s+/g, ' ').slice(0, 60);
  if (!nome) throw new Error('Informe o nome da despesa.');
  if (/^[=+\-@]/.test(nome)) throw new Error('O nome não pode começar com =, +, - ou @.');
  const valor = arred_(Number(d.valor));
  if (!(valor >= 0)) throw new Error('Valor inválido.');
  const dia = Math.round(Number(d.dia)) || '';
  if (dia && (dia < 1 || dia > 31)) throw new Error('Dia de vencimento deve ser de 1 a 31.');
  const tipo = ['Fixa', 'Quitação', 'Cartão'].indexOf(d.tipo) >= 0 ? d.tipo : 'Fixa';
  let ini = '', total = '';
  if (d.modo === 'parcelada') {
    const k = Math.round(Number(d.parcela)), t = Math.round(Number(d.total));
    if (!(t >= 1 && t <= 600 && k >= 1 && k <= t)) throw new Error('Parcela inválida. Informe, por exemplo, 10 de 12.');
    ini = somaMes_(ym, -(k - 1)); total = t;
  } else if (d.modo === 'avulsa') { ini = ym; total = 1; }
  const original = String(d.original || '').trim();
  comTrava_(function () {
    const sh = aba_(ABA_CONTAS);
    garantirColunaAte_(sh);
    const n = sh.getLastRow() - 1;
    const vals = n > 0 ? sh.getRange(2, 1, n, 8).getValues() : [];
    const ativaNo = function (r) {
      return String(r[0]).trim() && !/^n/i.test(String(r[5] || 'Sim')) && !(textoYm_(r[7]) && textoYm_(r[7]) < ym);
    };
    let linha = -1;
    if (original) {
      for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === original && ativaNo(vals[i])) { linha = i + 2; break; }
      if (linha < 0) throw new Error('Despesa não encontrada.');
    }
    for (let i = 0; i < vals.length; i++) {
      if (i + 2 !== linha && String(vals[i][0]).trim() === nome && ativaNo(vals[i])) throw new Error('Já existe uma despesa com esse nome.');
    }
    const ate = linha > 0 ? textoYm_(vals[linha - 2][7]) : '';
    const row = [nome, valor, dia, ini, total, 'Sim', tipo, ate];
    if (linha > 0) sh.getRange(linha, 1, 1, 8).setValues([row]);
    else sh.appendRow(row);
    // Renomeou: os pagamentos já registrados acompanham o novo nome
    if (linha > 0 && original !== nome) {
      const pg = aba_(ABA_PAG);
      const np = pg.getLastRow() - 1;
      if (np > 0) {
        const nomesPg = pg.getRange(2, 2, np, 1).getValues();
        let mudou = false;
        nomesPg.forEach(function (r) { if (String(r[0]) === original) { r[0] = nome; mudou = true; } });
        if (mudou) pg.getRange(2, 2, np, 1).setValues(nomesPg);
      }
    }
  });
  return montarContas_(ym);
}

/** Remove a despesa a partir do mês informado (os meses anteriores ficam preservados). */
function removerConta_(nome, ym) {
  ym = validarYm_(ym);
  nome = String(nome || '').trim();
  comTrava_(function () {
    const sh = aba_(ABA_CONTAS);
    garantirColunaAte_(sh);
    const n = sh.getLastRow() - 1;
    const vals = n > 0 ? sh.getRange(2, 1, n, 8).getValues() : [];
    for (let i = 0; i < vals.length; i++) {
      const r = vals[i];
      if (String(r[0]).trim() === nome && !/^n/i.test(String(r[5] || 'Sim')) && !(textoYm_(r[7]) && textoYm_(r[7]) < ym)) {
        sh.getRange(i + 2, 8).setValue(somaMes_(ym, -1));
        return;
      }
    }
    throw new Error('Despesa não encontrada.');
  });
  return montarContas_(ym);
}

function garantirColunaAte_(sh) {
  if (!sh.getRange(1, 8).getValue()) {
    sh.getRange(1, 8).setValue('Até (aaaa-mm)').setFontWeight('bold').setBackground('#1f3b57').setFontColor('#ffffff');
    sh.setColumnWidth(8, 140);
  }
  sh.getRange('D:D').setNumberFormat('@');
  sh.getRange('H:H').setNumberFormat('@');
}

function pagarConta_(ym, nome, valor, data, quem) {
  ym = validarYm_(ym);
  nome = String(nome || '').trim();
  valor = arred_(Number(valor));
  if (!nome) throw new Error('Conta inválida.');
  if (!(valor >= 0)) throw new Error('Valor inválido.');
  const cfg = lerConfig_();
  comTrava_(function () {
    aba_(ABA_PAG).appendRow([ym, nome, valor, lerData_(data), Utilities.getUuid(), quemValido_(quem, cfg)]);
  });
  return montarContas_(ym);
}

function desfazerPagamento_(ym, id) {
  apagarPorId_(ABA_PAG, 5, id);
  return montarContas_(validarYm_(ym));
}

function obterMes_(ym) { return montarMes_(validarYm_(ym)); }

function registrarEntrada_(ym, fonte, valor, quem) {
  ym = validarYm_(ym);
  fonte = String(fonte || '').trim().replace(/\s+/g, ' ').slice(0, 40);
  if (/^[=+\-@]/.test(fonte)) fonte = "'" + fonte;
  valor = arred_(Number(valor));
  if (!fonte) throw new Error('Informe de onde veio a entrada.');
  if (!(valor > 0)) throw new Error('Valor inválido.');
  const cfg = lerConfig_();
  comTrava_(function () {
    aba_(ABA_ENT).appendRow([ym, fonte, valor, quemValido_(quem, cfg), new Date(), Utilities.getUuid()]);
  });
  return montarMes_(ym);
}

function apagarEntrada_(ym, id) {
  apagarPorId_(ABA_ENT, 6, id);
  return montarMes_(validarYm_(ym));
}

function obterAno_(ano) { return montarAno_(Number(ano) || Number(Utilities.formatDate(new Date(), FUSO, 'yyyy'))); }

function obterAjustes_() {
  const cfg = lerConfig_();
  return {
    teto: cfg.teto, meta: cfg.meta, fechamento: cfg.fechamento, vencimento: cfg.vencimento,
    faixas: cfg.faixas, emails: cfg.emails, cartao: cfg.cartao, pessoas: cfg.pessoas,
    url: planilha_().getUrl()
  };
}

function salvarAjustes_(a) {
  a = a || {};
  const teto = Number(a.teto), meta = Number(a.meta) || 0;
  const fech = Math.round(Number(a.fechamento)), venc = Math.round(Number(a.vencimento));
  const faixas = (a.faixas || []).map(Number).filter(function (x) { return x > 0 && x < 100; }).sort(function (x, y) { return x - y; });
  const emails = String(a.emails || '').split(/[\s,;]+/).filter(function (e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e); });
  if (!(teto > 0)) throw new Error('Informe um teto maior que zero.');
  if (meta < 0 || meta > teto) throw new Error('A meta deve ficar entre zero e o teto.');
  if (!(fech >= 1 && fech <= 28) || !(venc >= 1 && venc <= 28)) throw new Error('Dias de fechamento e vencimento: de 1 a 28.');
  if (faixas.length !== 3) throw new Error('Informe 3 faixas de alerta entre 1 e 99.');
  aba_(ABA_CONFIG).getRange(2, 2, 7, 1).setValues([[teto], [meta], [fech], [venc],
    [String(a.cartao || 'Meu cartão').slice(0, 40)], [faixas.join(', ')], [emails.join(', ')]]);
  const pes = String(a.pessoas || '').split(/[,;]+/).map(function (p) { return p.trim().slice(0, 20); }).filter(String).slice(0, 4);
  if (pes.length) MC.gravarPessoas(pes.join(', '));
  SpreadsheetApp.flush();
  return obterAjustes_();
}

/* ============================ Cartão ============================ */

function montarCartao_() {
  const cfg = lerConfig_();
  const hoje = hoje_();
  const c = ciclo_(cfg, hoje);
  const tetoBase = cfg.teto;
  const plano = planoDoCiclo_(cfg, c);
  if (plano) cfg.teto = plano.total;
  const tetosSalvos = tetosSalvos_();
  let atual = null, primeiro = null;
  const porCiclo = {};
  lerFatura_(cfg).forEach(function (r) {
    if (r.cicloId === c.id) {
      if (!atual || r.em > atual.em) atual = r;
      if (!primeiro || r.em < primeiro.em) primeiro = r;
    } else if (!porCiclo[r.cicloId] || r.em > porCiclo[r.cicloId].em) porCiclo[r.cicloId] = r;
  });

  const valor = atual ? atual.valor : 0;
  const pct = cfg.teto > 0 ? valor * 100 / cfg.teto : 0;
  const total = dias_(c.inicio, c.fecha) + 1;
  const decorridos = Math.min(total, Math.max(1, dias_(c.inicio, hoje) + 1));
  const restantes = Math.max(1, total - decorridos + 1);
  const sobra = arred_(cfg.teto - valor);
  const usaMeta = cfg.meta > 0 && cfg.meta < cfg.teto;
  const ateMeta = usaMeta ? arred_(cfg.meta - valor) : null;
  let semana = null;
  if (plano) plano.semanas.forEach(function (s) { if (s.atual) semana = s; });
  const semanas = Math.max(1, restantes / 7);

  // Projeção pelo ritmo entre a 1ª e a última atualização do ciclo
  // (as parcelas antigas já entram no início da fatura; não se projeta a partir do zero).
  let projecao = null;
  if (atual && primeiro && atual !== primeiro) {
    const intervalo = dias_(primeiro.em, atual.em);
    if (intervalo >= 3) {
      projecao = arred_(atual.valor + Math.max(0, (atual.valor - primeiro.valor) / intervalo) * Math.max(0, restantes - 1));
    }
  }
  const historico = Object.keys(porCiclo).filter(function (k) { return k < c.id; }).sort().reverse().slice(0, 12)
    .map(function (k) {
      const r = porCiclo[k];
      const tt = tetosSalvos[k] || tetoBase;
      const p = tt > 0 ? r.valor * 100 / tt : 0;
      return { rotulo: rotuloCiclo_(r.fecha, cfg), valor: r.valor, pct: Math.round(p), nivel: nivel_(p, cfg.faixas) };
    });
  const nivel = nivel_(pct, cfg.faixas);
  return {
    cartao: cfg.cartao, teto: cfg.teto, meta: usaMeta ? cfg.meta : 0, faixas: cfg.faixas,
    tetoPlano: !!plano, plano: plano, semana: semana,
    semanasCiclo: semanasDoCiclo_(c).map(function (s) {
      return { n: s.n, de: Utilities.formatDate(s.de, FUSO, 'dd/MM'), ate: Utilities.formatDate(s.ate, FUSO, 'dd/MM') };
    }),
    inicio: Utilities.formatDate(c.inicio, FUSO, 'dd/MM'),
    valor: valor, pct: Math.round(pct * 10) / 10, nivel: nivel, nomeNivel: NIVEIS[nivel],
    sobra: sobra, ateMeta: ateMeta,
    porDia: sobra > 0 ? arred_(sobra / restantes) : 0,
    porSemana: sobra > 0 ? arred_(sobra / semanas) : 0,
    metaPorSemana: ateMeta > 0 ? arred_(ateMeta / semanas) : 0,
    restantes: restantes,
    projecao: projecao,
    nivelProjecao: projecao == null ? null : nivel_(projecao * 100 / cfg.teto, cfg.faixas),
    fecha: Utilities.formatDate(c.fecha, FUSO, 'dd/MM'),
    vence: Utilities.formatDate(c.vence, FUSO, 'dd/MM'),
    atualizado: atual ? Utilities.formatDate(atual.em, FUSO, "dd/MM 'às' HH:mm") + (atual.quem ? ' por ' + atual.quem : '') : null,
    diasSemAtualizar: atual ? dias_(atual.em, new Date()) : null,
    historico: historico
  };
}

function lerFatura_(cfg) {
  const sh = aba_(ABA_FATURA);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 4).getValues().filter(function (r) {
    return (r[1] instanceof Date || r[0] instanceof Date) && r[2] !== '';
  }).map(function (r) {
    const em = r[1] instanceof Date ? r[1] : r[0];
    const c = ciclo_(cfg, meioDia_(em));
    return { fecha: c.fecha, cicloId: c.id, em: em, valor: Number(r[2]) || 0, quem: String(r[3] || '') };
  });
}

/**
 * Ciclo da fatura que contém o dia informado. Com fechamento no dia 24, as compras vão do dia 24
 * de um mês até o dia 23 do mês seguinte (a compra do dia 24 já entra na fatura seguinte).
 * "fecha" é o último dia de compras do ciclo.
 */
function ciclo_(cfg, hoje) {
  const y = hoje.getFullYear(), m = hoje.getMonth(), d = hoje.getDate(), f = cfg.fechamento;
  const fecha = d >= f ? new Date(y, m + 1, f - 1, 12) : new Date(y, m, f - 1, 12);
  const inicio = new Date(fecha.getFullYear(), fecha.getMonth() - 1, f, 12);
  const vence = vencimentoDe_(fecha, cfg);
  return { inicio: inicio, fecha: fecha, vence: vence, id: Utilities.formatDate(fecha, FUSO, 'yyyy-MM-dd') };
}

function meioDia_(d) {
  const p = Utilities.formatDate(d, FUSO, 'yyyy-MM-dd').split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2], 12);
}

/* ============================ Plano semanal do cartão ============================ */

const ABA_PLANO = 'Plano Semanal';

/** Semanas do ciclo em blocos de 7 dias a partir do 1º dia (a última pode ser menor). */
function semanasDoCiclo_(c) {
  const out = [];
  let ini = new Date(c.inicio.getFullYear(), c.inicio.getMonth(), c.inicio.getDate(), 12);
  let n = 1;
  while (dias_(ini, c.fecha) >= 0 && n <= 6) {
    const fim7 = new Date(ini.getFullYear(), ini.getMonth(), ini.getDate() + 6, 12);
    const ate = dias_(fim7, c.fecha) < 0 ? c.fecha : fim7;
    out.push({ n: n, de: ini, ate: ate, dias: dias_(ini, ate) + 1 });
    ini = new Date(ate.getFullYear(), ate.getMonth(), ate.getDate() + 1, 12);
    n++;
  }
  return out;
}

function abaPlano_(criar) {
  const ss = planilha_();
  let sh = ss.getSheetByName(ABA_PLANO);
  if (!sh && criar) {
    sh = ss.insertSheet(ABA_PLANO);
    sh.getRange(1, 1, 1, 6).setValues([['Ciclo (último dia)', 'Semana', 'De', 'Até', 'Essencial', 'Flexível']])
      .setFontWeight('bold').setBackground('#1f3b57').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('C:D').setNumberFormat('dd/mm/yyyy');
    sh.getRange('E:F').setNumberFormat('"R$" #,##0.00');
  }
  return sh;
}

/** Planos salvos: { 'aaaa-mm-dd': [{ n, ess, flex, dias }] } */
function lerPlano_() {
  const sh = abaPlano_(false);
  const mapa = {};
  if (!sh) return mapa;
  const n = sh.getLastRow() - 1;
  if (n < 1) return mapa;
  sh.getRange(2, 1, n, 6).getValues().forEach(function (r) {
    const id = r[0] instanceof Date ? Utilities.formatDate(r[0], FUSO, 'yyyy-MM-dd') : String(r[0] || '').trim();
    if (!id) return;
    const dd = (r[2] instanceof Date && r[3] instanceof Date) ? dias_(r[2], r[3]) + 1 : 7;
    (mapa[id] = mapa[id] || []).push({ n: Number(r[1]) || 0, ess: Number(r[4]) || 0, flex: Number(r[5]) || 0, dias: dd });
  });
  Object.keys(mapa).forEach(function (k) { mapa[k].sort(function (a, b) { return a.n - b.n; }); });
  return mapa;
}

function tetosSalvos_() {
  const m = lerPlano_(), out = {};
  Object.keys(m).forEach(function (k) {
    out[k] = arred_(m[k].reduce(function (s, w) { return s + w.ess + w.flex; }, 0));
  });
  return out;
}

/** Plano do ciclo: o salvo ou, se não houver, um sugerido a partir do último plano salvo. */
function planoDoCiclo_(cfg, c) {
  const todos = lerPlano_();
  const sem = semanasDoCiclo_(c);
  const salvo = todos[c.id];
  let valores;
  if (salvo) {
    valores = sem.map(function (s) {
      const w = salvo.filter(function (x) { return x.n === s.n; })[0];
      return w ? { ess: w.ess, flex: w.flex } : { ess: 0, flex: 0 };
    });
  } else {
    const ids = Object.keys(todos).filter(function (k) { return k < c.id; }).sort();
    if (!ids.length) return null;
    const ult = todos[ids[ids.length - 1]];
    const base = ult.filter(function (w) { return w.dias === 7; })[0] || ult[0];
    const dez = function (v) { return Math.ceil(v / 10) * 10; };
    valores = sem.map(function (s) {
      return s.dias === 7 ? { ess: base.ess, flex: base.flex }
        : { ess: dez(base.ess * s.dias / 7), flex: dez(base.flex * s.dias / 7) };
    });
  }
  const hoje = hoje_();
  let acum = 0;
  const semanas = sem.map(function (s, i) {
    const teto = arred_(valores[i].ess + valores[i].flex);
    acum = arred_(acum + teto);
    return { n: s.n, de: Utilities.formatDate(s.de, FUSO, 'dd/MM'), ate: Utilities.formatDate(s.ate, FUSO, 'dd/MM'),
      ess: valores[i].ess, flex: valores[i].flex, teto: teto, acum: acum,
      atual: dias_(s.de, hoje) >= 0 && dias_(hoje, s.ate) >= 0 };
  });
  return { salvo: !!salvo, semanas: semanas, total: acum };
}

function tetoDoCiclo_(cfg, c) {
  const p = planoDoCiclo_(cfg, c);
  return p ? p.total : cfg.teto;
}

/** Salva o plano semanal do ciclo atual. semanas = [{ ess, flex }] na ordem das semanas. */
function salvarPlano_(semanas) {
  const cfg = lerConfig_();
  const c = ciclo_(cfg, hoje_());
  const sem = semanasDoCiclo_(c);
  if (!Array.isArray(semanas) || semanas.length !== sem.length) throw new Error('Plano inválido.');
  const linhas = sem.map(function (s, i) {
    const e = arred_(Number(semanas[i].ess) || 0), f = arred_(Number(semanas[i].flex) || 0);
    if (e < 0 || f < 0) throw new Error('Os valores do plano não podem ser negativos.');
    return [c.id, s.n, s.de, s.ate, e, f];
  });
  if (!linhas.some(function (l) { return l[4] + l[5] > 0; })) throw new Error('Informe ao menos um valor no plano.');
  comTrava_(function () {
    const sh = abaPlano_(true);
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const ids = sh.getRange(2, 1, n, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        const id = ids[i][0] instanceof Date ? Utilities.formatDate(ids[i][0], FUSO, 'yyyy-MM-dd') : String(ids[i][0]).trim();
        if (id === c.id) sh.deleteRow(i + 2);
      }
    }
    sh.getRange(sh.getLastRow() + 1, 1, linhas.length, 6).setValues(linhas);
  });
  return montarCartao_();
}

/** Rode UMA vez pelo editor: cria a aba do plano e cadastra o Ciclo 3 (24/11 a 23/12/2026). */
function configurarPlano_() {
  const sh = abaPlano_(true);
  if (lerPlano_()['2026-12-23']) { Logger.log('O plano do ciclo 24/11 a 23/12 já existe.'); return; }
  const c = ciclo_(lerConfig_(), new Date(2026, 11, 1, 12));
  const sem = semanasDoCiclo_(c);
  const valores = [[770, 895], [770, 895], [770, 895], [770, 895], [220, 270]];
  const linhas = sem.map(function (s, i) { return [c.id, s.n, s.de, s.ate, valores[i][0], valores[i][1]]; });
  sh.getRange(sh.getLastRow() + 1, 1, linhas.length, 6).setValues(linhas);
  Logger.log('Plano cadastrado: ciclo ' + c.id + ', ' + linhas.length + ' semanas, total R$ ' + tetosSalvos_()[c.id]);
}

function vencimentoDe_(fecha, cfg) {
  return new Date(fecha.getFullYear(), fecha.getMonth() + (cfg.vencimento <= cfg.fechamento ? 1 : 0), cfg.vencimento, 12);
}

function rotuloCiclo_(fecha, cfg) {
  const v = vencimentoDe_(fecha, cfg);
  return 'Venc. ' + MESES[v.getMonth()].slice(0, 3) + '/' + v.getFullYear();
}

function nivel_(pct, faixas) {
  if (pct >= 100) return 4;
  if (pct >= faixas[2]) return 3;
  if (pct >= faixas[1]) return 2;
  if (pct >= faixas[0]) return 1;
  return 0;
}

function enviarAlerta_(cfg, c, valor, pct, nivel) {
  const cores = ['#2e7d32', '#f9a825', '#ef6c00', '#c62828', '#4a0000'];
  const restantes = Math.max(1, dias_(hoje_(), c.fecha) + 1);
  const sobra = cfg.teto - valor;
  const assunto = (nivel >= 3 ? '🔴 ' : nivel === 2 ? '🟠 ' : '🟡 ') + cfg.cartao + ': ' +
    Math.round(pct) + '% do teto (' + brl_(valor) + ' de ' + brl_(cfg.teto) + ')';
  const html =
    '<div style="font-family:Arial,sans-serif;max-width:480px">' +
    '<h2 style="margin:0 0 6px;color:' + cores[nivel] + '">' + NIVEIS[nivel] + ': ' + Math.round(pct) + '% do teto</h2>' +
    '<p style="font-size:16px;margin:0 0 12px">A fatura do ' + cfg.cartao + ' (compras até <b>' +
    Utilities.formatDate(c.fecha, FUSO, 'dd/MM') + '</b>) está em <b>' + brl_(valor) + '</b> de um teto de ' + brl_(cfg.teto) + '.</p>' +
    barraHtml_(Math.min(100, Math.round(pct)), cores[nivel]) +
    '<p style="font-size:16px">' + (sobra > 0
      ? 'Ainda dá para gastar <b>' + brl_(sobra) + '</b> em ' + restantes + ' dia(s): cerca de <b>' + brl_(sobra / restantes) + ' por dia</b>.'
      : '<b>O teto foi ultrapassado em ' + brl_(-sobra) + '.</b>') + '</p>' +
    rodape_() + '</div>';
  MailApp.sendEmail({ to: cfg.emails.join(','), subject: assunto, htmlBody: html });
}

/* ============================ Contas fixas ============================ */

function lerContas_() {
  const sh = aba_(ABA_CONTAS);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 8).getValues().map(function (r) {
    return { nome: String(r[0] || '').trim(), valor: Number(r[1]) || 0, dia: Number(r[2]) || null,
      ini: textoYm_(r[3]), total: Number(r[4]) || 0, ativa: !/^n/i.test(String(r[5] || 'Sim')),
      tipo: String(r[6] || 'Fixa').trim(), ate: textoYm_(r[7]) };
  }).filter(function (c) { return c.nome && c.ativa; });
}

function lerPagamentos_() {
  const sh = aba_(ABA_PAG);
  const n = sh.getLastRow() - 1;
  const mapa = {};
  if (n < 1) return mapa;
  sh.getRange(2, 1, n, 6).getValues().forEach(function (r) {
    const ym = textoYm_(r[0]);
    if (!ym) return;
    (mapa[ym] = mapa[ym] || {})[String(r[1])] = {
      valor: Number(r[2]) || 0, em: r[3] instanceof Date ? Utilities.formatDate(r[3], FUSO, 'dd/MM') : '',
      id: String(r[4]), quem: String(r[5] || '')
    };
  });
  return mapa;
}

/** Valor da fatura do cartão que vence em cada mês (última atualização do ciclo). */
function faturaPorVencimento_(cfg) {
  const ult = {};
  lerFatura_(cfg).forEach(function (r) {
    if (!ult[r.cicloId] || r.em > ult[r.cicloId].em) ult[r.cicloId] = r;
  });
  const mapa = {};
  Object.keys(ult).forEach(function (k) {
    mapa[Utilities.formatDate(vencimentoDe_(ult[k].fecha, cfg), FUSO, 'yyyy-MM')] = ult[k].valor;
  });
  return mapa;
}

/** Parcela de uma conta num mês (aaaa-mm). Funciona na virada do ano: o mês é contado como ano*12 + mês. */
function parcelaNoMes_(c, ym) {
  if (!(c.total > 0 && c.ini)) return { mostra: true, k: 0 };
  const k = idxMes_(ym) - idxMes_(c.ini) + 1;
  return { mostra: k >= 1 && k <= c.total, k: k };
}

function contasDoMes_(ym, contas, pagos, fatVenc, hoje) {
  // Meses anteriores ao início do uso do app não têm checklist (foram pagos fora dele)
  if (ym < inicioYm_()) return [];
  const hojeYm = Utilities.formatDate(hoje, FUSO, 'yyyy-MM');
  const pagosMes = pagos[ym] || {};
  const lista = [];
  contas.forEach(function (c) {
    if (c.ate && ym > c.ate) return;
    const p = parcelaNoMes_(c, ym);
    if (!p.mostra) return;
    const pago = pagosMes[c.nome] || null;
    let valor = c.valor;
    const fv = fatVenc[c.nome] || fatVenc._padrao || {};
    if (/cart/i.test(c.tipo) && fv[ym] != null) valor = fv[ym];
    if (/cart/i.test(c.tipo) && fv[ym] == null && !pago && !(c.valor > 0)) return;
    let situacao = '';
    if (!pago) {
      if (ym < hojeYm) situacao = 'vencida';
      else if (ym === hojeYm && c.dia) {
        if (c.dia < hoje.getDate()) situacao = 'vencida';
        else if (c.dia - hoje.getDate() <= 3) situacao = 'vence-logo';
      }
    }
    lista.push({
      nome: c.nome, valor: valor, valorPadrao: c.valor, dia: c.dia, tipo: c.tipo, k: p.k, total: c.total,
      parcela: p.k && c.total > 1 ? ('0' + p.k).slice(-2) + '/' + ('0' + c.total).slice(-2) : '',
      ultima: p.k > 0 && c.total > 1 && p.k === c.total,
      pago: pago, situacao: situacao, efetivo: pago ? pago.valor : valor
    });
  });
  lista.sort(function (a, b) {
    if (!!a.pago !== !!b.pago) return a.pago ? 1 : -1;
    return (a.dia || 99) - (b.dia || 99);
  });
  return lista;
}

function montarContas_(ym) {
  const cfg = lerConfig_();
  const hoje = hoje_();
  const lista = contasDoMes_(ym, lerContas_(), lerPagamentos_(), fatVencTodos_(), hoje);
  let prev = 0, pago = 0, qtdPagas = 0;
  lista.forEach(function (c) { prev += c.efetivo; if (c.pago) { pago += c.pago.valor; qtdPagas++; } });
  return {
    ym: ym, mes: rotuloMes_(ym), hojeYm: Utilities.formatDate(hoje, FUSO, 'yyyy-MM'), hoje: Utilities.formatDate(hoje, FUSO, 'yyyy-MM-dd'),
    contas: lista, qtd: lista.length, qtdPagas: qtdPagas, totalPrevisto: arred_(prev), totalPago: arred_(pago)
  };
}

/* ============================ Entradas, mês e ano ============================ */

function lerEntradas_() {
  const sh = aba_(ABA_ENT);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 6).getValues().map(function (r) {
    return { ym: textoYm_(r[0]), fonte: String(r[1] || '').replace(/^'/, ''), valor: Number(r[2]) || 0,
      quem: String(r[3] || ''), em: r[4] instanceof Date ? r[4] : new Date(0), id: String(r[5]) };
  }).filter(function (e) { return e.ym && e.fonte; });
}

function resumoMes_(ym, base) {
  const contas = contasDoMes_(ym, base.contas, base.pagos, base.fatVenc, base.hoje);
  const ent = base.entradas.filter(function (e) { return e.ym === ym; });
  let entrou = 0, saiu = 0, pago = 0;
  ent.forEach(function (e) { entrou += e.valor; });
  contas.forEach(function (c) { saiu += c.efetivo; if (c.pago) pago += c.pago.valor; });
  return { contas: contas, entradas: ent, entrou: arred_(entrou), saiu: arred_(saiu), pago: arred_(pago), sobra: arred_(entrou - saiu) };
}

function base_() {
  const cfg = lerConfig_();
  return { cfg: cfg, hoje: hoje_(), contas: lerContas_(), pagos: lerPagamentos_(),
    fatVenc: fatVencTodos_(), entradas: lerEntradas_() };
}

function montarMes_(ym) {
  const b = base_();
  const atual = resumoMes_(ym, b);
  const ant = resumoMes_(somaMes_(ym, -1), b);

  // Divisão da renda por pessoa (a fonte com o nome da pessoa conta para ela)
  const porPessoa = {};
  atual.entradas.forEach(function (e) {
    const dono = b.cfg.pessoas.filter(function (p) { return e.fonte.toLowerCase().indexOf(p.toLowerCase()) >= 0; })[0] || 'Outras';
    porPessoa[dono] = arred_((porPessoa[dono] || 0) + e.valor);
  });

  // Comparação conta a conta com o mês anterior
  const nomes = {};
  atual.contas.forEach(function (c) { nomes[c.nome] = { nome: c.nome, atual: c.efetivo, anterior: null }; });
  ant.contas.forEach(function (c) { (nomes[c.nome] = nomes[c.nome] || { nome: c.nome, atual: null }).anterior = c.efetivo; });
  const comparacao = Object.keys(nomes).map(function (k) { return nomes[k]; })
    .sort(function (a, b2) { return Math.abs((b2.atual || 0) - (b2.anterior || 0)) - Math.abs((a.atual || 0) - (a.anterior || 0)); });

  // Último valor de cada fonte de renda (para vir preenchido)
  const ultimo = {};
  b.entradas.slice().sort(function (x, y) { return y.em - x.em; }).forEach(function (e) {
    if (!(e.fonte in ultimo)) ultimo[e.fonte] = e.valor;
  });
  const fontes = b.cfg.pessoas.map(function (p) { return 'Renda ' + p; });
  const extras = [];
  b.entradas.slice().sort(function (x, y) { return y.em - x.em; }).forEach(function (e) {
    if (fontes.indexOf(e.fonte) < 0 && extras.indexOf(e.fonte) < 0 && extras.length < 3) extras.push(e.fonte);
  });

  return {
    ym: ym, mes: rotuloMes_(ym), hojeYm: Utilities.formatDate(b.hoje, FUSO, 'yyyy-MM'),
    entrou: atual.entrou, saiu: atual.saiu, pago: atual.pago, sobra: atual.sobra,
    anterior: { mes: rotuloMes_(somaMes_(ym, -1)), entrou: ant.entrou, saiu: ant.saiu, sobra: ant.sobra },
    entradas: atual.entradas.sort(function (x, y) { return x.em - y.em; }).map(function (e) {
      return { id: e.id, fonte: e.fonte, valor: e.valor, quem: e.quem };
    }),
    porPessoa: porPessoa, comparacao: comparacao,
    fontes: fontes, extras: extras, ultimoValor: ultimo
  };
}

function montarAno_(ano) {
  const b = base_();
  const ymAtual = Utilities.formatDate(b.hoje, FUSO, 'yyyy-MM');
  let entrou = 0, saiu = 0;
  const meses = [];
  for (let m = 1; m <= 12; m++) {
    const ym = ano + '-' + ('0' + m).slice(-2);
    if (ym > ymAtual && ym > inicioYm_()) continue;
    if (ym < inicioYm_() && !b.entradas.some(function (e) { return e.ym === ym; })) continue;
    const r = resumoMes_(ym, b);
    entrou += r.entrou; saiu += r.saiu;
    meses.push({ ym: ym, nome: MESES[m - 1], entrou: r.entrou, saiu: r.saiu, sobra: r.sobra, temEntrada: r.entradas.length > 0 });
  }
  return { ano: ano, anoAtual: b.hoje.getFullYear(), ymAtual: ymAtual, meses: meses.reverse(),
    entrou: arred_(entrou), saiu: arred_(saiu), sobra: arred_(entrou - saiu) };
}

/* ============================ Resumo semanal por e-mail ============================ */

/** Executada toda semana por um acionador. Envia as contas que vencem nos próximos 7 dias e as atrasadas. */
function resumoSemanal() {
  const props = PropertiesService.getScriptProperties();
  const ultimo = Number(props.getProperty('resumo_enviado') || 0);
  if (Date.now() - ultimo < 3600000) return; // no máximo 1 resumo por hora
  props.setProperty('resumo_enviado', String(Date.now()));
  const b = base_();
  if (!b.cfg.emails.length) return;
  const hoje = b.hoje;
  const ymHoje = Utilities.formatDate(hoje, FUSO, 'yyyy-MM');
  const semana = [], atrasadas = [], semDia = [];

  // Atrasadas: mês anterior e mês atual
  [somaMes_(ymHoje, -1), ymHoje].forEach(function (ym) {
    contasDoMes_(ym, b.contas, b.pagos, b.fatVenc, hoje).forEach(function (c) {
      if (c.situacao === 'vencida') atrasadas.push({ c: c, quando: ym === ymHoje ? 'dia ' + c.dia : rotuloMes_(ym) });
      if (ym === ymHoje && !c.pago && !c.dia) semDia.push(c);
    });
  });
  // Próximos 7 dias (atravessa a virada de mês e de ano)
  for (let i = 0; i < 7; i++) {
    const d = new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate() + i, 12);
    const ym = Utilities.formatDate(d, FUSO, 'yyyy-MM');
    const ultimoDia = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
    contasDoMes_(ym, b.contas, b.pagos, b.fatVenc, hoje).forEach(function (c) {
      if (c.pago || !c.dia) return;
      if (Math.min(c.dia, ultimoDia) === d.getDate()) semana.push({ c: c, d: d });
    });
  }
  const cartao = montarCartao_();
  const linha = function (nome, extra, valor, cor) {
    return '<tr><td style="padding:6px 8px;border-bottom:1px solid #eee"><b>' + nome + '</b><br><span style="color:#666;font-size:13px">' +
      extra + '</span></td><td style="padding:6px 8px;border-bottom:1px solid #eee;text-align:right;color:' + (cor || '#111') +
      ';white-space:nowrap"><b>' + brl_(valor) + '</b></td></tr>';
  };
  const dsem = ['domingo', 'segunda', 'terça', 'quarta', 'quinta', 'sexta', 'sábado'];
  let total = 0;
  let html = '<div style="font-family:Arial,sans-serif;max-width:520px">' +
    '<h2 style="margin:0 0 4px">Contas da semana</h2><p style="color:#666;margin:0 0 14px">' +
    Utilities.formatDate(hoje, FUSO, 'dd/MM') + ' a ' + Utilities.formatDate(new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate() + 6, 12), FUSO, 'dd/MM') + '</p>';
  if (atrasadas.length) {
    html += '<h3 style="color:#c62828;margin:14px 0 6px">⚠️ Atrasadas</h3><table style="width:100%;border-collapse:collapse">';
    atrasadas.forEach(function (x) { total += x.c.efetivo; html += linha(x.c.nome + (x.c.parcela ? ' (' + x.c.parcela + ')' : ''), 'Venceu ' + x.quando, x.c.efetivo, '#c62828'); });
    html += '</table>';
  }
  html += '<h3 style="margin:14px 0 6px">📅 Vencem nos próximos 7 dias</h3>';
  if (semana.length) {
    html += '<table style="width:100%;border-collapse:collapse">';
    semana.forEach(function (x) {
      total += x.c.efetivo;
      html += linha(x.c.nome + (x.c.parcela ? ' (' + x.c.parcela + ')' : ''),
        dsem[x.d.getDay()] + ', ' + Utilities.formatDate(x.d, FUSO, 'dd/MM') + (x.c.ultima ? ' · última parcela!' : ''), x.c.efetivo);
    });
    html += '</table>';
  } else html += '<p style="color:#666">Nenhuma conta com vencimento nesta semana.</p>';
  html += '<p style="font-size:16px;margin:14px 0"><b>Total a pagar: ' + brl_(total) + '</b></p>';
  if (semDia.length) html += '<p style="color:#666;font-size:13px">' + semDia.length + ' conta(s) ainda sem dia de vencimento cadastrado: ' +
    semDia.map(function (c) { return c.nome; }).join(', ') + '.</p>';
  const cores = ['#2e7d32', '#f9a825', '#ef6c00', '#c62828', '#4a0000'];
  html += '<h3 style="margin:18px 0 6px">💳 ' + cartao.cartao + '</h3><p style="margin:0 0 8px">' +
    (cartao.atualizado ? 'Fatura em <b>' + brl_(cartao.valor) + '</b> de ' + brl_(cartao.teto) + ' (' + Math.round(cartao.pct) + '%) · compras até ' + cartao.fecha +
      (cartao.semana ? '<br>Plano: semana ' + cartao.semana.n + ' (' + cartao.semana.de + ' a ' + cartao.semana.ate + '), previsto até lá ' +
        brl_(cartao.semana.acum) + ': ' + (cartao.semana.acum >= cartao.valor ? 'folga de ' : '<b style="color:#c62828">acima em ') +
        brl_(Math.abs(cartao.semana.acum - cartao.valor)) + (cartao.semana.acum >= cartao.valor ? '' : '</b>') : '') +
      '<br><span style="color:#666;font-size:13px">Última atualização: ' + cartao.atualizado + '</span>'
      : 'Ainda sem valor atualizado nesta fatura. Abra o app e informe o total da fatura aberta.') + '</p>' +
    barraHtml_(Math.min(100, Math.round(cartao.pct)), cores[cartao.nivel]) + rodape_() + '</div>';
  MailApp.sendEmail({ to: b.cfg.emails.join(','), subject: '📋 Contas da semana: ' + brl_(total) + (atrasadas.length ? ' (' + atrasadas.length + ' atrasada' + (atrasadas.length > 1 ? 's' : '') + ')' : ''), htmlBody: html });
}

/* ============================ Utilidades ============================ */

let _ss = null;
function planilha_() {
  if (_ss) return _ss;
  try { _ss = SpreadsheetApp.openById(PLANILHA_ID); }
  catch (e) { throw new Error('Não foi possível abrir os dados.'); }
  return _ss;
}

function aba_(nome) {
  const sh = planilha_().getSheetByName(nome);
  if (!sh) throw new Error('Aba "' + nome + '" não encontrada. Rode a função configurar.');
  return sh;
}

function lerConfig_() {
  const v = aba_(ABA_CONFIG).getRange(2, 2, 8, 1).getValues().map(function (r) { return r[0]; });
  let faixas = String(v[5] || '50, 70, 90').split(/[^\d.]+/).map(Number).filter(function (x) { return x > 0 && x < 100; });
  if (faixas.length !== 3) faixas = [50, 70, 90];
  const pessoas = String(MC.pessoasBase() || v[7] || 'Eu').split(/[,;]+/).map(function (p) { return p.trim(); }).filter(String);
  return {
    teto: Number(v[0]) || 0, meta: Number(v[1]) || 0,
    fechamento: Math.min(28, Math.max(1, Number(v[2]) || 24)),
    vencimento: Math.min(28, Math.max(1, Number(v[3]) || 3)),
    cartao: String(v[4] || 'Meu cartão'),
    faixas: faixas.sort(function (a, b) { return a - b; }),
    emails: String(v[6] || '').split(/[\s,;]+/).filter(function (e) { return e.indexOf('@') > 0; }),
    pessoas: pessoas
  };
}

function quemValido_(quem, cfg) {
  quem = String(quem || '').trim();
  return cfg.pessoas.indexOf(quem) >= 0 ? quem : '';
}

function comTrava_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { fn(); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
}

function apagarPorId_(nomeAba, colId, id) {
  comTrava_(function () {
    const sh = aba_(nomeAba);
    const n = sh.getLastRow() - 1;
    if (n < 1) return;
    const ids = sh.getRange(2, colId, n, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]) === String(id)) { sh.deleteRow(i + 2); return; }
    }
  });
}

function hoje_() {
  const h = Utilities.formatDate(new Date(), FUSO, 'yyyy-MM-dd').split('-').map(Number);
  return new Date(h[0], h[1] - 1, h[2], 12);
}

let _inicio = null;
function inicioYm_() {
  if (_inicio == null) _inicio = PropertiesService.getScriptProperties().getProperty('INICIO_YM') || '2026-12';
  return _inicio;
}

function idxMes_(ym) { return Number(ym.slice(0, 4)) * 12 + Number(ym.slice(5, 7)) - 1; }

function somaMes_(ym, n) {
  const i = idxMes_(ym) + n;
  return Math.floor(i / 12) + '-' + ('0' + (i % 12 + 1)).slice(-2);
}

function rotuloMes_(ym) { return MESES[Number(ym.slice(5, 7)) - 1] + ' de ' + ym.slice(0, 4); }

function textoYm_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, FUSO, 'yyyy-MM');
  const m = /^(\d{4})-(\d{1,2})/.exec(String(v || '').trim());
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) : '';
}

function validarYm_(ym) {
  ym = String(ym || '');
  return /^\d{4}-\d{2}$/.test(ym) ? ym : Utilities.formatDate(new Date(), FUSO, 'yyyy-MM');
}

function lerData_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12) : new Date();
}

function dias_(a, b) {
  const f = function (d) { return Utilities.formatDate(d, FUSO, 'yyyy-MM-dd').split('-').map(Number); };
  const x = f(a), y = f(b);
  return Math.round((Date.UTC(y[0], y[1] - 1, y[2]) - Date.UTC(x[0], x[1] - 1, x[2])) / 86400000);
}

function arred_(v) { return Math.round(v * 100) / 100; }

function brl_(v) {
  const s = Utilities.formatString('%.2f', Math.abs(v)).split('.');
  return (v < 0 ? '-' : '') + 'R$ ' + s[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + s[1];
}

function barraHtml_(largura, cor) {
  return '<div style="background:#e0e0e0;border-radius:8px;height:16px;overflow:hidden;margin:6px 0 10px">' +
    '<div style="width:' + largura + '%;height:16px;background:' + cor + '"></div></div>';
}

function rodape_() { return '<p style="color:#888;font-size:12px;margin-top:18px">Aviso automático do app Minhas Contas Pro.</p>'; }

/* ============================ Configuração ============================ */

/**
 * Rode UMA vez pelo editor (dono). Prepara a planilha para a versão Pro:
 * configurações, abas novas, tipo das contas e remoção do histórico importado na versão anterior.
 */

/* ============================ Primeiro uso ============================ */
function prepararNovo_(d) {
  d = d || {};
  const nome = String(d.nome || '').trim().slice(0, 20);
  const teto = arred_(Number(d.teto));
  const fech = Math.round(Number(d.fechamento)), venc = Math.round(Number(d.vencimento));
  const cartao = String(d.cartao || '').trim().slice(0, 40) || 'Meu cartão';
  if (!nome) throw new Error('Digite o seu nome.');
  if (!(teto > 0)) throw new Error('Digite o teto da fatura (quanto você quer gastar no máximo por mês no cartão).');
  if (!(fech >= 1 && fech <= 28) || !(venc >= 1 && venc <= 28)) throw new Error('Dias de fechamento e vencimento: de 1 a 28.');
  const ss = planilha_();
  const nova = function (n, titulos) { const sh = ss.insertSheet(n); sh.clear(); sh.getRange(1, 1, 1, titulos.length).setValues([titulos]); return sh; };
  const cfg = nova(ABA_CONFIG, ['Item', 'Valor', 'Explicação']);
  cfg.getRange(2, 1, 8, 2).setValues([
    ['Teto da fatura (R$)', teto], ['Meta da fatura (R$)', 0], ['Dia de fechamento', fech], ['Dia de vencimento', venc],
    ['Nome do cartão', cartao], ['Faixas de alerta (%)', '50, 70, 90'], ['E-mails', ''], ['Pessoas', nome]]);
  nova(ABA_FATURA, ['Fatura que fecha em', 'Atualizado em', 'Valor da fatura', 'Quem atualizou']);
  const ct = nova(ABA_CONTAS, ['Conta', 'Valor padrão', 'Dia de vencimento', '1ª parcela (aaaa-mm)', 'Total de parcelas', 'Ativa? (Sim/Não)', 'Tipo', 'Até (aaaa-mm)']);
  ct.appendRow(['Fatura ' + cartao, 0, venc, '', '', 'Sim', 'Cartão', '']);
  PropertiesService.getScriptProperties().setProperty('CARTOES', JSON.stringify([{ id: 'c1', nome: cartao, conta: 'Fatura ' + cartao }]));
  nova(ABA_PAG, ['Mês (aaaa-mm)', 'Conta', 'Valor pago', 'Pago em', 'ID', 'Quem pagou']);
  nova(ABA_ENT, ['Mês (aaaa-mm)', 'Fonte', 'Valor', 'Quem lançou', 'Registrado em', 'ID']);
  PropertiesService.getScriptProperties().setProperty('INICIO_YM', Utilities.formatDate(new Date(), FUSO, 'yyyy-MM'));
  _inicio = null;
  return true;
}

/* ============================ Vários cartões ============================ */
function cartoes_() {
  const props = PropertiesService.getScriptProperties();
  let lista = null;
  try { lista = JSON.parse(props.getProperty('CARTOES') || 'null'); } catch (e) {}
  if (!Array.isArray(lista) || !lista.length) {
    // quem já usava o app antes dos vários cartões: o cartão existente vira o 1º
    const atual = MC.cartaoAtual(); MC.usar('c1');
    const cfg = lerConfig_(); MC.usar(atual);
    const conta = lerContas_().filter(function (c) { return /cart/i.test(c.tipo); })[0];
    lista = [{ id: 'c1', nome: cfg.cartao, conta: conta ? conta.nome : 'Fatura ' + cfg.cartao }];
    props.setProperty('CARTOES', JSON.stringify(lista));
  }
  return lista;
}
function gravarCartoes_(lista) { PropertiesService.getScriptProperties().setProperty('CARTOES', JSON.stringify(lista)); }

/** Valor da fatura de cada cartão por mês de vencimento, indexado pelo nome da conta ligada ao cartão. */
function fatVencTodos_() {
  const lista = cartoes_(), atual = MC.cartaoAtual(), out = {};
  lista.forEach(function (k) {
    MC.usar(k.id);
    const m = faturaPorVencimento_(lerConfig_());
    out[k.conta] = m;
    if (lista.length === 1) out._padrao = m;
  });
  MC.usar(atual);
  return out;
}

function listarCartoes_() {
  const lista = cartoes_(), atual = MC.cartaoAtual();
  let valor = 0, teto = 0;
  const itens = lista.map(function (k) {
    MC.usar(k.id);
    const d = montarCartao_();
    valor += d.valor; teto += d.teto;
    return { id: k.id, nome: d.cartao, valor: d.valor, teto: d.teto, pct: d.pct, nivel: d.nivel, nomeNivel: d.nomeNivel, fecha: d.fecha, vence: d.vence };
  });
  MC.usar(atual);
  const cfg = lerConfig_();
  const pct = teto > 0 ? valor * 100 / teto : 0;
  return { cartoes: itens, total: { valor: arred_(valor), teto: arred_(teto), pct: Math.round(pct * 10) / 10, nivel: nivel_(pct, cfg.faixas), nomeNivel: NIVEIS[nivel_(pct, cfg.faixas)] } };
}

function novoCartao_(d) {
  d = d || {};
  const nome = String(d.nome || '').trim().slice(0, 40);
  const teto = arred_(Number(d.teto));
  const fech = Math.round(Number(d.fechamento)), venc = Math.round(Number(d.vencimento));
  if (!nome) throw new Error('Digite o nome do cartão.');
  if (!(teto > 0)) throw new Error('Digite o teto deste cartão.');
  if (!(fech >= 1 && fech <= 28) || !(venc >= 1 && venc <= 28)) throw new Error('Dias de fechamento e vencimento: de 1 a 28.');
  const lista = cartoes_();
  if (lista.length >= 6) throw new Error('O app aceita até 6 cartões.');
  if (lista.some(function (k) { return k.nome.toLowerCase() === nome.toLowerCase(); })) throw new Error('Já existe um cartão com esse nome.');
  let n = 1; lista.forEach(function (k) { n = Math.max(n, Number(String(k.id).slice(1)) || 1); });
  const id = 'c' + (n + 1);
  const atual = MC.cartaoAtual();
  MC.usar(id);
  const ss = planilha_();
  const cfg = ss.insertSheet(ABA_CONFIG); cfg.clear();
  cfg.getRange(1, 1, 9, 2).setValues([['Item', 'Valor'],
    ['Teto da fatura (R$)', teto], ['Meta da fatura (R$)', 0], ['Dia de fechamento', fech], ['Dia de vencimento', venc],
    ['Nome do cartão', nome], ['Faixas de alerta (%)', '50, 70, 90'], ['E-mails', ''], ['Pessoas', '']]);
  const fat = ss.insertSheet(ABA_FATURA); fat.clear();
  fat.getRange(1, 1, 1, 4).setValues([['Fatura que fecha em', 'Atualizado em', 'Valor da fatura', 'Quem atualizou']]);
  MC.usar(atual);
  let conta = 'Fatura ' + nome, i = 2;
  const nomesContas = lerContas_().map(function (c) { return c.nome.toLowerCase(); });
  while (nomesContas.indexOf(conta.toLowerCase()) >= 0) conta = 'Fatura ' + nome + ' ' + (i++);
  aba_(ABA_CONTAS).appendRow([conta, 0, venc, '', '', 'Sim', 'Cartão', '']);
  lista.push({ id: id, nome: nome, conta: conta });
  gravarCartoes_(lista);
  return { id: id, lista: listarCartoes_() };
}

function removerCartao_(id) {
  const lista = cartoes_();
  if (lista.length < 2) throw new Error('É preciso ter pelo menos um cartão.');
  const k = lista.filter(function (x) { return x.id === id; })[0];
  if (!k) throw new Error('Cartão não encontrado.');
  // a conta da fatura some a partir do mês que vem (o mês atual continua no histórico)
  const ym = Utilities.formatDate(hoje_(), FUSO, 'yyyy-MM');
  try { removerConta_(k.conta, somaMes_(ym, 1)); } catch (e) {}
  MC.apagarAbasCartao(id);
  const resto = lista.filter(function (x) { return x.id !== id; });
  gravarCartoes_(resto);
  MC.usar(resto[0].id);
  return listarCartoes_();
}

/** Mantém o nome do cartão no registro igual ao dos Ajustes. */
function sincronizarNomeCartao_() {
  const lista = cartoes_(), id = MC.cartaoAtual(), cfg = lerConfig_();
  lista.forEach(function (k) { if (k.id === id) k.nome = cfg.cartao; });
  gravarCartoes_(lista);
}

const ACOES_ = {
  obterInicio: function (a) { return obterInicio_(); },
  obterCartao: function (a) { return obterCartao_(); },
  atualizarFatura: function (a) { return atualizarFatura_(a[0], a[1]); },
  obterContas: function (a) { return obterContas_(a[0]); },
  salvarConta: function (a) { return salvarConta_(a[0], a[1]); },
  removerConta: function (a) { return removerConta_(a[0], a[1]); },
  pagarConta: function (a) { return pagarConta_(a[0], a[1], a[2], a[3], a[4]); },
  desfazerPagamento: function (a) { return desfazerPagamento_(a[0], a[1]); },
  obterMes: function (a) { return obterMes_(a[0]); },
  registrarEntrada: function (a) { return registrarEntrada_(a[0], a[1], a[2], a[3]); },
  apagarEntrada: function (a) { return apagarEntrada_(a[0], a[1]); },
  obterAno: function (a) { return obterAno_(a[0]); },
  obterAjustes: function (a) { return obterAjustes_(); },
  salvarAjustes: function (a) { return salvarAjustes_(a[0]); },
  salvarPlano: function (a) { return salvarPlano_(a[0]); },
  prepararNovo: function (a) { return prepararNovo_(a[0]); },
  listarCartoes: function (a) { return listarCartoes_(); },
  novoCartao: function (a) { return novoCartao_(a[0]); },
  removerCartao: function (a) { return removerCartao_(a[0]); }
};
const SO_LEITURA_ = { obterInicio: 1, obterCartao: 1, obterContas: 1, obterMes: 1, obterAno: 1, obterAjustes: 1, listarCartoes: 1 };
function executarLocal(acao, args) {
  const fn = ACOES_[acao];
  if (!fn) throw new Error('Ação desconhecida.');
  _ss = null; _inicio = null;
  // cartão escolhido na tela (se ainda existir); senão, o primeiro
  if (acao !== 'prepararNovo' && !MC.vazio()) {
    const lista = cartoes_();
    const quer = (typeof CARTAO_ATUAL !== 'undefined' && CARTAO_ATUAL) || '';
    MC.usar(lista.some(function (k) { return k.id === quer; }) ? quer : lista[0].id);
  } else MC.usar('c1');
  const r = fn(args || []);
  if (acao === 'salvarAjustes') sincronizarNomeCartao_();
  if (!SO_LEITURA_[acao]) MC.salvar();
  return JSON.parse(JSON.stringify(r)); // mesma forma que chegaria do servidor
}

/* ===== Cópia automática no Google Drive de cada pessoa =====
   Usa a "pasta do app" do Drive (appDataFolder): só este app enxerga o arquivo, e ele fica na conta da própria pessoa.
   O acesso (token) fica apenas neste celular; ninguém mais recebe os dados. */
var DRIVE = (function () {
  var CLIENT_ID = '631434912233-nl16hbvnlnvgf10pt6l2oh80k208j34o.apps.googleusercontent.com';
  var ESCOPO = 'https://www.googleapis.com/auth/drive.appdata';
  var ARQ = 'minhas-contas.json';
  var tok = null, exp = 0, cliente = null, esperando = null, pendente = false, timer = null, enviando = false;

  function lerL(k) { try { return localStorage.getItem(k) || ''; } catch (e) { return ''; } }
  function gravL(k, v) { try { if (v) localStorage.setItem(k, v); else localStorage.removeItem(k); } catch (e) {} }
  function ligado() { return lerL('mcf_drive') === '1'; }
  function tokenOk() { return tok && Date.now() < exp - 60000; }

  function carregarGis() {
    return new Promise(function (ok, erro) {
      if (window.google && google.accounts && google.accounts.oauth2) return ok();
      var s = document.createElement('script');
      s.src = 'https://accounts.google.com/gsi/client'; s.async = true;
      s.onload = function () { ok(); };
      s.onerror = function () { erro(new Error('Sem conexão com o Google. Verifique a internet.')); };
      document.head.appendChild(s);
    });
  }
  function obterCliente() {
    if (!cliente) {
      cliente = google.accounts.oauth2.initTokenClient({
        client_id: CLIENT_ID, scope: ESCOPO,
        callback: function (r) {
          var w = esperando; esperando = null;
          if (r && r.access_token && google.accounts.oauth2.hasGrantedAllScopes(r, ESCOPO)) {
            tok = r.access_token; exp = Date.now() + (Number(r.expires_in) || 3600) * 1000;
            if (w) w.ok(tok);
          } else if (w) w.erro(new Error('Sem permissão para salvar no Drive. Marque a opção do Drive na tela do Google.'));
        },
        error_callback: function (e) {
          var w = esperando; esperando = null;
          if (w) w.erro(new Error(e && e.type === 'popup_closed' ? 'A janela do Google foi fechada antes de terminar.' : 'Não foi possível falar com o Google agora.'));
        }
      });
    }
    return cliente;
  }
  /** Precisa ser chamado dentro de um toque da pessoa (o celular bloqueia janelas abertas sem toque). */
  function pedirToken(primeiraVez) {
    if (tokenOk()) return Promise.resolve(tok);
    if (!(window.google && google.accounts && google.accounts.oauth2)) return Promise.reject(new Error('Ainda carregando o Google. Tente de novo em alguns segundos.'));
    return new Promise(function (ok, erro) {
      esperando = { ok: ok, erro: erro };
      obterCliente().requestAccessToken({ prompt: primeiraVez ? 'consent' : '' });
    });
  }

  function api(metodo, url, corpo, tipo) {
    var h = { Authorization: 'Bearer ' + tok };
    if (tipo) h['Content-Type'] = tipo;
    return fetch(url, { method: metodo, headers: h, body: corpo }).then(function (r) {
      if (r.status === 401) { tok = null; throw new Error('O acesso ao Drive expirou. Toque para salvar de novo.'); }
      if (!r.ok) throw new Error('O Drive não aceitou o pedido (' + r.status + ').');
      return r;
    });
  }
  function acharArquivo() {
    var q = encodeURIComponent("name='" + ARQ + "'");
    return api('GET', 'https://www.googleapis.com/drive/v3/files?spaces=appDataFolder&q=' + q + '&fields=files(id,modifiedTime)&orderBy=modifiedTime desc')
      .then(function (r) { return r.json(); })
      .then(function (j) { return (j.files || [])[0] || null; });
  }
  function enviar() {
    var conteudo = MC.exportar();
    return acharArquivo().then(function (f) {
      if (f) return api('PATCH', 'https://www.googleapis.com/upload/drive/v3/files/' + f.id + '?uploadType=media', conteudo, 'application/json');
      var b = 'mcf' + Date.now();
      var corpo = '--' + b + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
        JSON.stringify({ name: ARQ, parents: ['appDataFolder'] }) + '\r\n--' + b + '\r\nContent-Type: application/json\r\n\r\n' + conteudo + '\r\n--' + b + '--';
      return api('POST', 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', corpo, 'multipart/related; boundary=' + b);
    }).then(function () {
      pendente = false; gravL('mcf_drive_pend', ''); gravL('mcf_drive_ult', new Date().toISOString()); avisar();
    });
  }
  function salvarJa() {
    if (!ligado() || enviando) return;
    if (!tokenOk()) { pendente = true; gravL('mcf_drive_pend', '1'); avisar(); return; }
    enviando = true;
    enviar().catch(function () { pendente = true; gravL('mcf_drive_pend', '1'); avisar(); })
      .then(function () { enviando = false; });
  }

  // Aviso discreto no topo quando há alterações ainda não salvas no Drive
  function avisar() {
    var a = document.getElementById('avisoDrive');
    if (a) a.style.display = ligado() && pendente && !tokenOk() ? 'block' : 'none';
    if (window.mostrarDrive) window.mostrarDrive();
  }

  pendente = lerL('mcf_drive_pend') === '1';
  carregarGis().catch(function () {});

  return {
    ligado: ligado,
    ultimo: function () { return lerL('mcf_drive_ult'); },
    /** Chamado no toque que vai alterar dados: renova o acesso, se preciso, enquanto ainda vale o toque. */
    antesDeAlterar: function () {
      if (ligado() && !tokenOk()) pedirToken(false).then(function () { if (pendente) salvarJa(); }).catch(function () {});
    },
    /** Chamado depois de cada alteração salva no celular. */
    alterou: function () {
      if (!ligado()) return;
      pendente = true; gravL('mcf_drive_pend', '1');
      clearTimeout(timer); timer = setTimeout(salvarJa, 2500);
    },
    /** Botão "Salvar agora" / aviso do topo. */
    salvarAgora: function () {
      return pedirToken(false).then(function () { return enviar(); });
    },
    /** Liga a cópia automática e já envia os dados atuais. */
    conectar: function () {
      return pedirToken(true).then(function () { gravL('mcf_drive', '1'); return enviar(); });
    },
    /** Celular novo: busca a cópia no Drive e restaura. */
    recuperar: function () {
      return pedirToken(true).then(function () { return acharArquivo(); }).then(function (f) {
        if (!f) throw new Error('Não achei cópia do Minhas Contas neste Google Drive. Confira se escolheu a mesma conta Google.');
        return api('GET', 'https://www.googleapis.com/drive/v3/files/' + f.id + '?alt=media').then(function (r) { return r.text(); });
      }).then(function (txt) {
        MC.importar(txt); gravL('mcf_drive', '1'); gravL('mcf_drive_ult', new Date().toISOString());
        pendente = false; gravL('mcf_drive_pend', '');
      });
    },
    desconectar: function () {
      try { if (tok) google.accounts.oauth2.revoke(tok, function () {}); } catch (e) {}
      tok = null; exp = 0; pendente = false;
      gravL('mcf_drive', ''); gravL('mcf_drive_pend', ''); gravL('mcf_drive_ult', ''); avisar();
    },
    avisar: avisar
  };
})();
