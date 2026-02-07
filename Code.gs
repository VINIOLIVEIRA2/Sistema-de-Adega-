// ====== CONFIG ======
const DB_SPREADSHEET_ID = 'COLE_AQUI_O_ID_DA_SUA_PLANILHA'; // importante
const SHEETS = {
  usuarios: 'usuarios',
  produtos: 'produtos',
  clientes: 'clientes',
  vendas: 'vendas',
  itens: 'itens_venda',
  mov: 'mov_estoque',
  fiado: 'fiado_lancamentos',
};

// ====== WEB APP ======
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Sistema Adega')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ====== HELPERS ======
function db() {
  return SpreadsheetApp.openById(DB_SPREADSHEET_ID);
}

function getActiveEmail_() {
  const email = Session.getActiveUser().getEmail();
  if (email) return email;

  // Gmail pessoal: fallback por chave temporaria
  const key = Session.getTemporaryActiveUserKey();
  const props = PropertiesService.getScriptProperties();
  return props.getProperty('EMAIL_' + key) || '';
}

function sheetToObjects_(sheetName) {
  const sh = db().getSheetByName(sheetName);
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h).trim());
  return values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => (obj[h] = row[i]));
    return obj;
  });
}

function appendObject_(sheetName, obj) {
  const sh = db().getSheetByName(sheetName);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const row = headers.map(h => (obj[h] !== undefined ? obj[h] : ''));
  sh.appendRow(row);
}

function updateById_(sheetName, idField, idValue, patchObj) {
  const sh = db().getSheetByName(sheetName);
  const range = sh.getDataRange();
  const values = range.getValues();
  const headers = values[0].map(h => String(h).trim());
  const idCol = headers.indexOf(idField);
  if (idCol === -1) throw new Error(`Coluna ${idField} nao encontrada em ${sheetName}`);

  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idCol]) === String(idValue)) {
      Object.keys(patchObj).forEach(k => {
        const c = headers.indexOf(k);
        if (c >= 0) values[r][c] = patchObj[k];
      });
      range.setValues(values);
      return true;
    }
  }
  return false;
}

function normalizeAtivo_(v) {
  return String(v || '').toUpperCase() === 'SIM' ? 'SIM' : 'NAO';
}

// ====== AUTH / BOOTSTRAP ======
function linkEmail(email) {
  email = String(email || '').trim().toLowerCase();
  if (!email) throw new Error('Informe um e-mail.');

  const usuarios = sheetToObjects_(SHEETS.usuarios);
  const u = usuarios.find(x =>
    String(x.email).toLowerCase() === email &&
    String(x.ativo).toUpperCase() === 'SIM'
  );
  if (!u) throw new Error('E-mail nao autorizado. Cadastre na aba usuarios.');

  const key = Session.getTemporaryActiveUserKey();
  PropertiesService.getScriptProperties().setProperty('EMAIL_' + key, email);
  return { ok: true };
}

function getBootstrap() {
  const email = getActiveEmail_();
  if (!email) return { ok: false, needLink: true, error: 'Vincule seu e-mail uma vez.' };

  const usuarios = sheetToObjects_(SHEETS.usuarios);
  const u = usuarios.find(x =>
    String(x.email).toLowerCase() === email.toLowerCase() &&
    String(x.ativo).toUpperCase() === 'SIM'
  );

  if (!u) return { ok: false, error: `Acesso negado para ${email}.` };

  return {
    ok: true,
    user: { email, nome: u.nome, perfil: u.perfil },
  };
}

// ====== CADASTROS ======
function addProduto(payload) {
  const boot = getBootstrap();
  if (!boot.ok) throw new Error(boot.error);

  const p = payload || {};
  const nome = String(p.nome || '').trim();
  if (!nome) throw new Error('Informe o nome do produto.');

  const id = String(p.id_produto || '').trim() || ('P' + new Date().getTime());
  const categoria = String(p.categoria || '').trim();
  const preco = Number(p.preco_venda) || 0;
  const estoque = Number(p.estoque_atual) || 0;
  const ativo = normalizeAtivo_(p.ativo);

  appendObject_(SHEETS.produtos, {
    id_produto: id,
    nome,
    categoria,
    preco_venda: Number(preco.toFixed(2)),
    estoque_atual: estoque,
    ativo,
  });

  return { ok: true, id_produto: id };
}

function addCliente(payload) {
  const boot = getBootstrap();
  if (!boot.ok) throw new Error(boot.error);

  const c = payload || {};
  const nome = String(c.nome || '').trim();
  if (!nome) throw new Error('Informe o nome do cliente.');

  const id = String(c.id_cliente || '').trim() || ('C' + new Date().getTime());
  const telefone = String(c.telefone || '').trim();
  const limite = Number(c.limite_fiado) || 0;
  const ativo = normalizeAtivo_(c.ativo);

  appendObject_(SHEETS.clientes, {
    id_cliente: id,
    nome,
    telefone,
    limite_fiado: Number(limite.toFixed(2)),
    ativo,
  });

  return { ok: true, id_cliente: id };
}

// ====== PRODUTOS ======
function listProdutos(query) {
  const produtos = sheetToObjects_(SHEETS.produtos).filter(p => String(p.ativo).toUpperCase() === 'SIM');
  const q = (query || '').trim().toLowerCase();
  if (!q) return produtos;

  return produtos.filter(p =>
    String(p.nome).toLowerCase().includes(q) ||
    String(p.categoria).toLowerCase().includes(q)
  );
}

function listClientes(query){
  const all = sheetToObjects_(SHEETS.clientes).filter(c => String(c.ativo).toUpperCase() === 'SIM');
  const q = (query || '').trim().toLowerCase();
  if (!q) return all;
  return all.filter(c =>
    String(c.nome).toLowerCase().includes(q) ||
    String(c.telefone).toLowerCase().includes(q)
  );
}

// ====== CLIENTES / FIADO ======
function listClientesDevedores() {
  const clientes = sheetToObjects_(SHEETS.clientes).filter(c => String(c.ativo).toUpperCase() === 'SIM');
  const lanc = sheetToObjects_(SHEETS.fiado);

  const saldoByCliente = new Map();
  for (const l of lanc) {
    const id = String(l.id_cliente);
    const tipo = String(l.tipo).toUpperCase();
    const v = Number(l.valor) || 0;
    const cur = saldoByCliente.get(id) || 0;
    // Padronizando: DEBITO aumenta divida, CREDITO reduz
    saldoByCliente.set(id, cur + (tipo === 'DEBITO' ? v : -v));
  }

  const devedores = clientes
    .map(c => {
      const saldo = saldoByCliente.get(String(c.id_cliente)) || 0;
      return { ...c, saldo_fiado: saldo };
    })
    .filter(c => c.saldo_fiado > 0)
    .sort((a, b) => b.saldo_fiado - a.saldo_fiado);

  return devedores;
}

function registrarPagamentoFiado(id_cliente, valor, obs) {
  const boot = getBootstrap();
  if (!boot.ok) throw new Error(boot.error);

  const v = Number(valor);
  if (!v || v <= 0) throw new Error('Valor invalido.');

  appendObject_(SHEETS.fiado, {
    id_lanc: 'L' + new Date().getTime(),
    data_hora: new Date(),
    id_cliente: String(id_cliente),
    tipo: 'CREDITO',
    valor: v,
    referencia: 'pagamento',
    observacao: obs || '',
    id_usuario: boot.user.email,
  });

  return { ok: true };
}

function getSaldoELimiteCliente(id_cliente) {
  const clientes = sheetToObjects_(SHEETS.clientes);
  const c = clientes.find(x => String(x.id_cliente) === String(id_cliente));
  if (!c) throw new Error('Cliente nao encontrado.');

  const limite = Number(c.limite_fiado) || 0;

  const lanc = sheetToObjects_(SHEETS.fiado).filter(l => String(l.id_cliente) === String(id_cliente));
  let saldo = 0;
  for (const l of lanc) {
    const tipo = String(l.tipo).toUpperCase();
    const v = Number(l.valor) || 0;
    saldo += (tipo === 'DEBITO' ? v : -v);
  }
  return { id_cliente: String(id_cliente), limite_fiado: limite, saldo_fiado: saldo };
}

// ====== VENDAS ======
function criarVenda(payload) {
  const boot = getBootstrap();
  if (!boot.ok) throw new Error(boot.error);

  const lock = LockService.getScriptLock();
  lock.waitLock(15000); // 15s

  try {
    const { itens, forma_pagamento, id_cliente } = payload || {};
    if (!Array.isArray(itens) || itens.length === 0) throw new Error('Sem itens na venda.');
    const forma = String(forma_pagamento || '').toUpperCase();
    if (!['DINHEIRO', 'PIX', 'CARTAO', 'FIADO'].includes(forma)) throw new Error('Forma de pagamento invalida.');

    // Carregar produtos
    const produtos = sheetToObjects_(SHEETS.produtos);
    const produtosById = new Map(produtos.map(p => [String(p.id_produto), p]));

    // Total + valida estoque
    let total = 0;
    for (const it of itens) {
      const p = produtosById.get(String(it.id_produto));
      if (!p) throw new Error('Produto nao encontrado: ' + it.id_produto);

      const qtd = Number(it.qtd);
      if (!qtd || qtd <= 0) throw new Error('Quantidade invalida.');

      const estoque = Number(p.estoque_atual) || 0;
      if (estoque < qtd) throw new Error(`Estoque insuficiente para ${p.nome}. Disponivel: ${estoque}`);

      const preco = Number(p.preco_venda) || 0;
      total += preco * qtd;
    }

    // Se fiado: validar limite
    let clienteId = id_cliente ? String(id_cliente) : '';
    if (forma === 'FIADO') {
      if (!clienteId) throw new Error('Selecione um cliente para venda fiado.');
      const info = getSaldoELimiteCliente(clienteId);
      if (info.limite_fiado > 0 && (info.saldo_fiado + total) > info.limite_fiado) {
        throw new Error(`Limite de fiado excedido. Saldo atual: R$ ${info.saldo_fiado.toFixed(2)} | Limite: R$ ${info.limite_fiado.toFixed(2)}.`);
      }
    }

    // Criar venda
    const idVenda = 'V' + new Date().getTime();
    appendObject_(SHEETS.vendas, {
      id_venda: idVenda,
      data_hora: new Date(),
      id_cliente: clienteId,
      total: Number(total.toFixed(2)),
      forma_pagamento: forma,
      status: 'OK',
      id_usuario: boot.user.email,
    });

    // Inserir itens + baixar estoque + mov_estoque
    for (const it of itens) {
      const p = produtosById.get(String(it.id_produto));
      const qtd = Number(it.qtd);
      const preco = Number(p.preco_venda) || 0;

      appendObject_(SHEETS.itens, {
        id_item: 'I' + new Date().getTime() + Math.floor(Math.random() * 1000),
        id_venda: idVenda,
        id_produto: String(it.id_produto),
        qtd,
        preco_unit: preco,
        subtotal: Number((preco * qtd).toFixed(2)),
      });

      // Baixa estoque
      const novoEstoque = (Number(p.estoque_atual) || 0) - qtd;
      updateById_(SHEETS.produtos, 'id_produto', String(it.id_produto), { estoque_atual: novoEstoque });

      appendObject_(SHEETS.mov, {
        id_mov: 'M' + new Date().getTime() + Math.floor(Math.random() * 1000),
        data_hora: new Date(),
        id_produto: String(it.id_produto),
        tipo: 'SAIDA',
        qtd,
        motivo: 'VENDA',
        referencia: idVenda,
        id_usuario: boot.user.email,
      });
    }

    // Se FIADO: lancar debito
    if (forma === 'FIADO') {
      appendObject_(SHEETS.fiado, {
        id_lanc: 'L' + new Date().getTime() + Math.floor(Math.random() * 1000),
        data_hora: new Date(),
        id_cliente: clienteId,
        tipo: 'DEBITO',
        valor: Number(total.toFixed(2)),
        referencia: idVenda,
        observacao: 'Venda fiado',
        id_usuario: boot.user.email,
      });
    }

    log_('CREATE','venda', idVenda, {total, forma, clienteId});
    return { ok: true, id_venda: idVenda, total: Number(total.toFixed(2)) };
  } finally {
    lock.releaseLock();
  }
}

function getDashboard() {
  const boot = getBootstrap();
  if (!boot.ok) throw new Error(boot.error);

  const hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const vendas = sheetToObjects_(SHEETS.vendas)
    .filter(v => String(v.data_hora).startsWith(hoje) && v.status === 'OK');

  let total = 0, dinheiro = 0, pix = 0, cartao = 0, fiado = 0;

  vendas.forEach(v => {
    const t = Number(v.total) || 0;
    total += t;
    if (v.forma_pagamento === 'DINHEIRO') dinheiro += t;
    if (v.forma_pagamento === 'PIX') pix += t;
    if (v.forma_pagamento === 'CARTAO') cartao += t;
    if (v.forma_pagamento === 'FIADO') fiado += t;
  });

  const produtos = sheetToObjects_(SHEETS.produtos).filter(p => {
    const atual = Number(p.estoque_atual) || 0;
    const min = Number(p.estoque_minimo) || 0;
    return atual <= min;
  });

  const lanc = sheetToObjects_(SHEETS.fiado);
  let fiadoAberto = 0;
  lanc.forEach(l => {
    const v = Number(l.valor) || 0;
    fiadoAberto += (l.tipo === 'DEBITO' ? v : -v);
  });

  return {
    total,
    dinheiro,
    pix,
    cartao,
    fiado,
    fiadoAberto,
    estoqueBaixo: produtos.length
  };
}

function getCaixaDoDia() {
  const boot = getBootstrap();
  if (!boot.ok) throw new Error(boot.error);

  const tz = Session.getScriptTimeZone();
  const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  const caixas = sheetToObjects_('caixa');
  const cx = caixas.find(r => String(r.data) === hoje);

  const vendasHoje = sheetToObjects_(SHEETS.vendas)
    .filter(v => {
      const dh = String(v.data_hora || '');
      return dh.includes(hoje) && String(v.status).toUpperCase() === 'OK';
    });

  let dinheiro = 0, pix = 0, cartao = 0, fiado = 0, total = 0;
  for (const v of vendasHoje) {
    const t = Number(v.total) || 0;
    total += t;
    const f = String(v.forma_pagamento).toUpperCase();
    if (f === 'DINHEIRO') dinheiro += t;
    if (f === 'PIX') pix += t;
    if (f === 'CARTAO') cartao += t;
    if (f === 'FIADO') fiado += t;
  }

  return {
    ok: true,
    hoje,
    caixa: cx || null,
    resumo: {
      total,
      dinheiro,
      pix,
      cartao,
      fiado
    }
  };
}

function abrirCaixa(abertura_valor) {
  const boot = getBootstrap();
  if (!boot.ok) throw new Error(boot.error);

  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') {
    throw new Error('Apenas ADMIN pode abrir o caixa.');
  }

  const tz = Session.getScriptTimeZone();
  const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  const caixas = sheetToObjects_('caixa');
  const jaExiste = caixas.find(r => String(r.data) === hoje && String(r.status).toUpperCase() === 'ABERTO');
  if (jaExiste) throw new Error('Caixa ja esta ABERTO hoje.');

  const v = Number(abertura_valor);
  if (isNaN(v) || v < 0) throw new Error('Valor de abertura invalido.');

  appendObject_('caixa', {
    data: hoje,
    abertura_hora: new Date(),
    abertura_valor: Number(v.toFixed(2)),
    fechamento_hora: '',
    fechamento_valor: '',
    total_dinheiro: 0,
    total_pix: 0,
    total_cartao: 0,
    total_fiado: 0,
    observacao: '',
    status: 'ABERTO',
    id_usuario: boot.user.email
  });

  log_('CAIXA','caixa', hoje, {abertura_valor});
  return { ok: true };
}

function fecharCaixa(fechamento_valor, observacao) {
  const boot = getBootstrap();
  if (!boot.ok) throw new Error(boot.error);

  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') {
    throw new Error('Apenas ADMIN pode fechar o caixa.');
  }

  const tz = Session.getScriptTimeZone();
  const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  const info = getCaixaDoDia();
  const cx = info.caixa;
  if (!cx || String(cx.status).toUpperCase() !== 'ABERTO') throw new Error('Nao existe caixa ABERTO hoje.');

  const v = Number(fechamento_valor);
  if (isNaN(v) || v < 0) throw new Error('Valor de fechamento invalido.');

  // Atualiza totais com base nas vendas do dia
  const patch = {
    fechamento_hora: new Date(),
    fechamento_valor: Number(v.toFixed(2)),
    total_dinheiro: Number(info.resumo.dinheiro.toFixed(2)),
    total_pix: Number(info.resumo.pix.toFixed(2)),
    total_cartao: Number(info.resumo.cartao.toFixed(2)),
    total_fiado: Number(info.resumo.fiado.toFixed(2)),
    observacao: observacao || '',
    status: 'FECHADO',
    id_usuario: boot.user.email
  };

  const ok = updateById_('caixa', 'data', hoje, patch);
  if (!ok) throw new Error('Falha ao atualizar aba caixa.');

  log_('CAIXA','caixa', hoje, {fechamento_valor, observacao});
  return { ok: true };
}

function createProduto(p){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);
  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') throw new Error('Apenas ADMIN.');

  const nome = String(p.nome||'').trim();
  if(!nome) throw new Error('Nome obrigatorio.');

  appendObject_(SHEETS.produtos, {
    id_produto: 'P' + Date.now(),
    nome,
    categoria: String(p.categoria||'').trim(),
    custo: Number(p.custo)||0,
    preco_venda: Number(p.preco_venda)||0,
    estoque_atual: Number(p.estoque_atual)||0,
    estoque_minimo: Number(p.estoque_minimo)||0,
    ativo: 'SIM',
    criado_em: new Date()
  });

  log_('CREATE','produto', nome, p);
  return { ok:true };
}

function updateProduto(id_produto, patch){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);
  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') throw new Error('Apenas ADMIN.');

  const ok = updateById_(SHEETS.produtos, 'id_produto', String(id_produto), patch);
  if(!ok) throw new Error('Produto nao encontrado.');
  log_('UPDATE','produto', id_produto, patch);
  return { ok:true };
}

function ajusteEstoque(id_produto, qtd, motivo){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);
  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') throw new Error('Apenas ADMIN.');

  const produtos = sheetToObjects_(SHEETS.produtos);
  const p = produtos.find(x => String(x.id_produto) === String(id_produto));
  if(!p) throw new Error('Produto nao encontrado.');

  const q = Number(qtd);
  if (!q || q === 0) throw new Error('Qtd invalida.');

  const atual = Number(p.estoque_atual)||0;
  const novo = atual + q;
  if (novo < 0) throw new Error('Estoque nao pode ficar negativo.');

  updateById_(SHEETS.produtos, 'id_produto', String(id_produto), { estoque_atual: novo });

  appendObject_(SHEETS.mov, {
    id_mov: 'M' + Date.now(),
    data_hora: new Date(),
    id_produto: String(id_produto),
    tipo: q > 0 ? 'ENTRADA' : 'AJUSTE',
    qtd: Math.abs(q),
    motivo: motivo || 'AJUSTE',
    referencia: 'manual',
    id_usuario: boot.user.email
  });

  log_('ESTOQUE','produto', id_produto, {qtd, motivo});
  return { ok:true, estoque_atual: novo };
}

function createCliente(c){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);
  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') throw new Error('Apenas ADMIN.');

  const nome = String(c.nome||'').trim();
  if(!nome) throw new Error('Nome obrigatorio.');

  appendObject_(SHEETS.clientes, {
    id_cliente: 'C' + Date.now(),
    nome,
    telefone: String(c.telefone||'').trim(),
    endereco: String(c.endereco||'').trim(),
    limite_fiado: Number(c.limite_fiado)||0,
    ativo: 'SIM',
    criado_em: new Date()
  });

  log_('CREATE','cliente', nome, c);
  return { ok:true };
}

function updateCliente(id_cliente, patch){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);
  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') throw new Error('Apenas ADMIN.');

  const ok = updateById_(SHEETS.clientes, 'id_cliente', String(id_cliente), patch);
  if(!ok) throw new Error('Cliente nao encontrado.');
  log_('UPDATE','cliente', id_cliente, patch);
  return { ok:true };
}

function relatorioVendas(inicio, fim){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);

  const ini = new Date(inicio);
  const end = new Date(fim);
  if (isNaN(ini) || isNaN(end)) throw new Error('Datas invalidas.');

  const vendas = sheetToObjects_(SHEETS.vendas)
    .filter(v => String(v.status).toUpperCase() === 'OK')
    .filter(v => {
      const d = new Date(v.data_hora);
      return d >= ini && d <= end;
    });

  let total=0,din=0,pix=0,car=0,fia=0;
  vendas.forEach(v=>{
    const t = Number(v.total)||0; total+=t;
    const f = String(v.forma_pagamento).toUpperCase();
    if(f==='DINHEIRO') din+=t;
    if(f==='PIX') pix+=t;
    if(f==='CARTAO') car+=t;
    if(f==='FIADO') fia+=t;
  });

  return { total, din, pix, car, fia, count: vendas.length, vendas };
}

function relatorioFiadoAberto(){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);

  const clientes = sheetToObjects_(SHEETS.clientes).filter(c => String(c.ativo).toUpperCase()==='SIM');
  const lanc = sheetToObjects_(SHEETS.fiado);

  const saldo = new Map();
  lanc.forEach(l=>{
    const id = String(l.id_cliente);
    const v = Number(l.valor)||0;
    const cur = saldo.get(id)||0;
    saldo.set(id, cur + (String(l.tipo).toUpperCase()==='DEBITO' ? v : -v));
  });

  const lista = clientes.map(c=>{
    const s = saldo.get(String(c.id_cliente))||0;
    return { id_cliente: c.id_cliente, nome: c.nome, telefone: c.telefone, saldo: s, limite: Number(c.limite_fiado)||0 };
  }).filter(x=>x.saldo>0).sort((a,b)=>b.saldo-a.saldo);

  const total = lista.reduce((acc,x)=>acc+x.saldo,0);
  return { total, lista };
}

function relatorioEstoqueBaixo(){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);

  const produtos = sheetToObjects_(SHEETS.produtos)
    .filter(p => String(p.ativo).toUpperCase()==='SIM')
    .map(p => ({
      id_produto: p.id_produto,
      nome: p.nome,
      categoria: p.categoria,
      estoque_atual: Number(p.estoque_atual)||0,
      estoque_minimo: Number(p.estoque_minimo)||0
    }))
    .filter(p => p.estoque_atual <= p.estoque_minimo)
    .sort((a,b)=>a.estoque_atual-b.estoque_atual);

  return { count: produtos.length, produtos };
}

function log_(acao, entidade, referencia, detalhe){
  try{
    const email = getActiveEmail_() || '';
    appendObject_('logs', {
      data_hora: new Date(),
      email,
      acao,
      entidade,
      referencia,
      detalhe: detalhe ? JSON.stringify(detalhe).slice(0, 5000) : ''
    });
  } catch(e){}
}

function backupDb(){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);
  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') throw new Error('Apenas ADMIN.');

  const ss = db();
  const copyName = 'BACKUP_ADEGA_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmm');
  const copy = ss.copy(copyName);

  log_('BACKUP','db', copy.getId(), {name: copyName});
  return { ok:true, name: copyName, id: copy.getId() };
}

function listLogs(limit){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);
  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') throw new Error('Apenas ADMIN.');

  const n = Math.min(Number(limit)||100, 500);
  const logs = sheetToObjects_('logs');
  return logs.slice(-n).reverse();
}

function setupDailyBackupTrigger(){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);
  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') throw new Error('Apenas ADMIN.');

  ScriptApp.getProjectTriggers().forEach(t=>{
    if (t.getHandlerFunction() === 'dailyBackupJob') ScriptApp.deleteTrigger(t);
  });

  ScriptApp.newTrigger('dailyBackupJob')
    .timeBased()
    .everyDays(1)
    .atHour(2)
    .create();

  log_('TRIGGER','backup','dailyBackupJob',{atHour:2});
  return { ok:true };
}

function dailyBackupJob(){
  try{
    backupDb();
  }catch(e){
    log_('ERROR','backup','dailyBackupJob',{msg:String(e)});
  }
}

function exportLogsCsv(limit){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);
  if (String(boot.user.perfil).toUpperCase() !== 'ADMIN') throw new Error('Apenas ADMIN.');

  const n = Math.min(Number(limit)||200, 2000);
  const logs = sheetToObjects_('logs').slice(-n);

  const headers = ['data_hora','email','acao','entidade','referencia','detalhe'];
  const csv = exportCsv_(headers, logs);
  const blob = Utilities.newBlob(csv, 'text/csv', 'logs.csv');
  return { filename: blob.getName(), data: Utilities.base64Encode(blob.getBytes()) };
}

function getTopProdutos(limit){
  const boot = getBootstrap(); if(!boot.ok) throw new Error(boot.error);

  const n = Math.min(Number(limit)||10, 30);

  const itens = sheetToObjects_(SHEETS.itens);
  const vendas = sheetToObjects_(SHEETS.vendas);
  const okVendas = new Set(
    vendas.filter(v => String(v.status).toUpperCase()==='OK').map(v => String(v.id_venda))
  );

  const qtdByProduto = new Map();
  for (const it of itens){
    if (!okVendas.has(String(it.id_venda))) continue;
    const idp = String(it.id_produto);
    const qtd = Number(it.qtd)||0;
    qtdByProduto.set(idp, (qtdByProduto.get(idp)||0) + qtd);
  }

  const produtos = sheetToObjects_(SHEETS.produtos).filter(p => String(p.ativo).toUpperCase()==='SIM');
  const byId = new Map(produtos.map(p => [String(p.id_produto), p]));

  const top = [...qtdByProduto.entries()]
    .sort((a,b)=>b[1]-a[1])
    .slice(0, n)
    .map(([id_produto, qtd_total]) => {
      const p = byId.get(id_produto) || {};
      return {
        id_produto,
        nome: p.nome || id_produto,
        categoria: p.categoria || '',
        preco_venda: Number(p.preco_venda)||0,
        estoque_atual: Number(p.estoque_atual)||0,
        qtd_total
      };
    });

  return top;
}

function exportCsv_(headers, rows){
  const esc = (v) => {
    const s = String(v ?? '');
    return `"${s.replace(/"/g,'""')}"`;
  };
  const lines = [];
  lines.push(headers.map(esc).join(','));
  rows.forEach(r => lines.push(headers.map(h => esc(r[h])).join(',')));
  return lines.join('\n');
}

function exportRelatorioVendasCsv(inicio, fim){
  const r = relatorioVendas(inicio, fim);
  const headers = ['id_venda','data_hora','id_cliente','total','forma_pagamento','status','id_usuario'];
  const csv = exportCsv_(headers, r.vendas);
  const blob = Utilities.newBlob(csv, 'text/csv', 'relatorio_vendas.csv');
  return { filename: blob.getName(), data: Utilities.base64Encode(blob.getBytes()) };
}

function exportRelatorioFiadoCsv(){
  const r = relatorioFiadoAberto();
  const headers = ['id_cliente','nome','telefone','saldo','limite'];
  const csv = exportCsv_(headers, r.lista);
  const blob = Utilities.newBlob(csv, 'text/csv', 'relatorio_fiado.csv');
  return { filename: blob.getName(), data: Utilities.base64Encode(blob.getBytes()) };
}
