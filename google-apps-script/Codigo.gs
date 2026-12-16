/**
 * Apontamento de Terceiros — servidor (Google Apps Script)
 *
 * O que faz:
 *  - Recebe o apontamento do formulário, envia por e-mail com a planilha anexa,
 *    guarda o .xlsx no Google Drive e grava cada linha na planilha BASE (histórico).
 *  - Guarda o cadastro central de empresas e funcionários (só o administrador altera, com a senha mestre).
 *  - Não envia duas vezes o mesmo envio (o formulário pode tentar de novo quando volta a internet).
 *
 * IMPORTANTE: troque a SENHA_MESTRE abaixo SOMENTE aqui no Apps Script.
 * Não coloque a senha no GitHub (lá o código é público).
 */

const DESTINO = 'pcm@linsagro.com.br';       // para onde vão os e-mails (vários: separe por vírgula)
const CHAVE = 'apont-terceiros-2026';           // igual à do formulário
const SENHA_MESTRE = 'TROQUE_AQUI';             // senha da área do administrador (troque antes de implantar)
const PASTA = 'Apontamentos Terceiros';

// E-mails a mais SÓ para uma empresa (vão em cópia, além do DESTINO).
// Use o nome da empresa exatamente como está no cadastro. Vários e-mails: separe por vírgula.
const EMAILS_EXTRAS = {
  // 'Montec': 'fiscal@exemplo.com.br',
  // 'Jato Dois Irmãos': 'pessoa1@exemplo.com.br, pessoa2@exemplo.com.br',
};         // pasta no seu Google Drive

const ABAS = {
  REGISTRO: ['RECEBIDO EM', 'ID ENVIO', 'EMPRESA', 'DATA', 'ENVIO Nº', 'SITUAÇÃO', 'MOTIVO DO REENVIO', 'ENCARREGADO', 'PESSOAS', 'ARQUIVO', 'ANEXOS'],
  BASE: ['ID ENVIO', 'RECEBIDO EM', 'ENVIO Nº', 'SITUAÇÃO', 'EMPRESA', 'DATA', 'MATRÍCULA', 'COLABORADOR', 'ENTRADA', 'SAÍDA ALMOÇO',
         'VOLTA ALMOÇO', 'SAÍDA', 'TOTAL', 'ORDEM', 'SETOR / ÁREA', 'RESPONSÁVEL / SUB-ÁREA', 'DESCRIÇÃO SERVIÇOS', 'STATUS DA ORDEM', 'OBSERVAÇÃO',
         'ENCARREGADO', 'MOTIVO DO REENVIO', 'EQUIPE', 'INÍCIO ESPERA LT', 'FIM ESPERA LT', 'TEMPO ESPERA LT',
         'MODALIDADE', 'RECURSO', 'LOCAL DE INSTALAÇÃO', 'FORA DA BASE', 'PERÍODO'],
  SETORES: ['SETOR', 'E-MAILS (CÓPIA)'],
  EMAILS_EMPRESAS: ['EMPRESA', 'E-MAILS (CÓPIA)'],
  RASCUNHOS: ['EMPRESA', 'DATA', 'APARELHO', 'ID DO APARELHO', 'ATUALIZADO', 'TELA', 'ARQUIVO'],
  EMPRESAS: ['EMPRESA', 'LINK (#)'],
  FUNCIONARIOS: ['EMPRESA', 'COLABORADOR', 'MATRÍCULA']
};

/* ---------------- entradas ---------------- */

function doGet(e) {
  const acao = e && e.parameter && e.parameter.acao;
  if (acao === 'cadastro') {
    if (e.parameter.chave !== CHAVE) return resp({ ok: false, erro: 'chave inválida' });
    return resp(Object.assign({ ok: true }, lerCadastro_()));
  }
  return resp({ ok: true, status: 'Apontamento de Terceiros no ar' });
}

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return resp({ ok: false, erro: 'pedido inválido' }); }
  if (!p || typeof p !== 'object' || p.chave !== CHAVE) return resp({ ok: false, erro: 'chave inválida' });

  if (p.acao === 'login') return resp(senhaOk_(p.senha) ? { ok: true } : { ok: false, erro: senhaBloqueada_() ? 'muitas tentativas' : 'senha incorreta' });

  // rascunho do dia: para continuar o preenchimento em outro aparelho (sem as fotos)
  // (segurança) só empresas do cadastro
  if (p.acao === 'rascunho' || p.acao === 'buscarRascunho' || p.acao === 'apagarRascunho') {
    if (!empresaValida_(p.empresa)) return resp({ ok: false, erro: 'empresa inválida' });
  }
  if (p.acao === 'rascunho') return comTrava_(() => salvarRascunho_(p));
  if (p.acao === 'buscarRascunho') return resp({ ok: true, rascunho: buscarRascunho_(p.empresa, p.data) });
  if (p.acao === 'apagarRascunho') return comTrava_(() => { apagarRascunho_(p.empresa, p.data); return { ok: true }; });

  if (p.acao === 'setores') {
    if (!senhaOk_(p.senha)) return resp({ ok: false, erro: 'senha incorreta' });
    return resp({ ok: true, setores: lerSetores_(), empresas: lerMapa_('EMAILS_EMPRESAS') });
  }
  if (p.acao === 'salvarSetores') {
    if (!senhaOk_(p.senha)) return resp({ ok: false, erro: 'senha incorreta' });
    return comTrava_(() => { salvarSetores_(p.setores || {}); return { ok: true }; });
  }
  if (p.acao === 'salvarEmailsEmpresas') {
    if (!senhaOk_(p.senha)) return resp({ ok: false, erro: 'senha incorreta' });
    return comTrava_(() => { salvarMapa_('EMAILS_EMPRESAS', p.empresas || {}); return { ok: true }; });
  }
  if (p.acao === 'relatorio') {
    if (!senhaOk_(p.senha)) return resp({ ok: false, erro: 'senha incorreta' });
    return resp({ ok: true, linhas: relatorio_(p.empresa, p.de, p.ate) });
  }

  if (p.acao === 'salvarCadastro') {
    if (!senhaOk_(p.senha)) return resp({ ok: false, erro: 'senha incorreta' });
    return comTrava_(() => { salvarCadastro_(p.cadastro); return { ok: true }; });
  }

  return comTrava_(() => receberEnvio_(p));
}

/* ---------------- envio do apontamento ---------------- */

function receberEnvio_(p) {
  if (!p.id || !p.arquivo || !p.nomeArquivo) return { ok: false, erro: 'envio incompleto' };
  // (segurança) empresa do cadastro, data no formato dd/mm/aaaa e limite de envios
  if (!empresaValida_(p.empresa)) return { ok: false, erro: 'empresa inválida' };
  if (!/^\d{2}\/\d{2}\/\d{4}$/.test(String(p.data || ''))) return { ok: false, erro: 'data inválida' };
  if (!Array.isArray(p.linhas) || p.linhas.length > MAX_LINHAS) return { ok: false, erro: 'envio inválido' };
  const ss = planilha_();
  const reg = ss.getSheetByName('REGISTRO');

  // já recebido? (o formulário reenviou depois de cair a internet) → não manda de novo
  const ids = reg.getLastRow() > 1 ? reg.getRange(2, 2, reg.getLastRow() - 1, 1).getValues().map(r => r[0]) : [];
  if (ids.indexOf(p.id) >= 0) return { ok: true, repetido: true };
  if (!dentroDoLimite_('envio|' + p.empresa + '|' + p.data, MAX_ENVIOS_EMPRESA_DIA) || !dentroDoLimite_('envio-total', MAX_ENVIOS_TOTAL_HORA, 3600)) {
    return { ok: false, erro: 'limite de envios atingido, tente mais tarde' };
  }

  // (segurança) a planilha é sempre .xlsx e os anexos só podem ser PDF (o RDO), com limite de quantidade e tamanho
  const xlsx = Utilities.newBlob(Utilities.base64Decode(String(p.arquivo)),
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', nomeArquivo_(p.nomeArquivo, '.xlsx'));
  let total = xlsx.getBytes().length;
  const extras = [];
  (Array.isArray(p.anexos) ? p.anexos : []).forEach(a => {
    if (!a || a.tipo !== 'application/pdf' || extras.length >= MAX_ANEXOS) return;
    const b = Utilities.newBlob(Utilities.base64Decode(String(a.b64 || '')), 'application/pdf', nomeArquivo_(a.nome, '.pdf'));
    const tam = b.getBytes().length;
    if (total + tam > MAX_BYTES_EMAIL) return;
    total += tam; extras.push(b);
  });

  const entressafra = p.periodo === 'entressafra'; // formulário da entressafra (recurso + base de ordens)
  MailApp.sendEmail({
    to: DESTINO,
    cc: copias_(p),
    subject: (entressafra ? 'APONTAMENTO ENTRESSAFRA | ' : 'APONTAMENTO | ') + p.empresa + ' | ' + p.data, // (segurança) o assunto é montado aqui, não vem do formulário
    body: String(p.corpo || '').slice(0, 20000),
    attachments: [xlsx].concat(extras),
    name: 'Apontamento de Terceiros'
  });

  const arquivo = pasta_().createFile(xlsx);
  let linksAnexos = '';
  if (extras.length) {
    const sub = subpasta_(pasta_(), 'Anexos');
    linksAnexos = extras.map(b => { b.setName(p.empresa + ' ' + String(p.data).replace(/\//g, '-') + ' - ' + b.getName()); return sub.createFile(b).getUrl(); }).join('\n');
  }
  const agora = new Date();

  // envios anteriores da mesma empresa + data passam a "SUBSTITUÍDO"
  marcarSubstituidos_(reg, 3, 4, 6, p.empresa, p.data);
  const base = ss.getSheetByName('BASE');
  marcarSubstituidos_(base, 5, 6, 4, p.empresa, p.data);

  // (segurança) txt_ impede que um texto que começa com = + - @ vire fórmula na planilha
  const envioN = Math.max(1, Math.min(99, parseInt(p.envio, 10) || 1));
  reg.appendRow([agora, txt_(p.id), p.empresa, "'" + p.data, envioN, 'VÁLIDO', txt_(p.motivo), txt_(p.encarregado), parseInt(p.pessoas, 10) || '', arquivo.getUrl(), linksAnexos]);

  const linhas = p.linhas.map(l => (l = l || {}, [txt_(p.id), agora, envioN, 'VÁLIDO', p.empresa, "'" + p.data, l.mat ? "'" + String(l.mat) : '', txt_(l.nome),
    txt_(l.entrada), txt_(l.saidaAlm), txt_(l.voltaAlm), txt_(l.saida), txt_(l.total), txt_(l.ordem), txt_(l.setor), txt_(l.solicitante), txt_(l.desc),
    txt_(l.status), txt_(l.obs), txt_(l.encarregado || p.encarregado), txt_(p.motivo), txt_(l.equipe), txt_(l.ltIni), txt_(l.ltFim), txt_(l.ltTempo),
    txt_(l.modalidade), txt_(l.recurso), txt_(l.local), txt_(l.fora), entressafra ? 'ENTRESSAFRA' : 'SAFRA']));
  if (linhas.length) base.getRange(base.getLastRow() + 1, 1, linhas.length, linhas[0].length).setValues(linhas);

  // o dia foi enviado: o rascunho não serve mais
  const m = String(p.data || '').match(/(\d{2})\/(\d{2})\/(\d{4})/);
  if (m) apagarRascunho_(p.empresa, m[3] + '-' + m[2] + '-' + m[1]);

  return { ok: true };
}

function marcarSubstituidos_(aba, colEmp, colData, colSit, empresa, data) {
  const n = aba.getLastRow() - 1;
  if (n < 1) return;
  const vals = aba.getRange(2, 1, n, aba.getLastColumn()).getDisplayValues();
  vals.forEach((r, i) => {
    if (r[colEmp - 1] === empresa && r[colData - 1] === data && r[colSit - 1] === 'VÁLIDO') {
      aba.getRange(i + 2, colSit).setValue('SUBSTITUÍDO');
    }
  });
}

/* ---------------- cadastro central ---------------- */

function lerCadastro_() {
  const ss = planilha_();
  const emp = ss.getSheetByName('EMPRESAS'), fun = ss.getSheetByName('FUNCIONARIOS');
  const empresas = emp.getLastRow() > 1
    ? emp.getRange(2, 1, emp.getLastRow() - 1, 2).getDisplayValues().filter(r => r[0]).map(r => ({ nome: r[0], slug: r[1] }))
    : [];
  const funcionarios = {};
  empresas.forEach(e => funcionarios[e.nome] = []);
  if (fun.getLastRow() > 1) {
    fun.getRange(2, 1, fun.getLastRow() - 1, 3).getDisplayValues().forEach(r => {
      if (r[0] && r[1]) (funcionarios[r[0]] = funcionarios[r[0]] || []).push({ nome: r[1], mat: r[2] });
    });
  }
  return { empresas: empresas, funcionarios: funcionarios };
}

function salvarCadastro_(c) {
  if (!c || typeof c !== 'object' || !Array.isArray(c.empresas)) throw new Error('cadastro inválido');
  const ss = planilha_();
  const emp = ss.getSheetByName('EMPRESAS'), fun = ss.getSheetByName('FUNCIONARIOS');
  [emp, fun].forEach(a => { if (a.getLastRow() > 1) a.getRange(2, 1, a.getLastRow() - 1, a.getLastColumn()).clearContent(); });
  const e = (c.empresas || []).map(x => [x.nome, x.slug || '']);
  if (e.length) emp.getRange(2, 1, e.length, 2).setValues(e);
  const f = [];
  Object.keys(c.funcionarios || {}).forEach(n => (c.funcionarios[n] || []).forEach(x => f.push([n, x.nome, x.mat || ''])));
  if (f.length) {
    fun.getRange(2, 3, f.length, 1).setNumberFormat('@'); // matrícula como texto
    fun.getRange(2, 1, f.length, 3).setValues(f);
  }
  CacheService.getScriptCache().remove('empresas');
}

/* ---------------- apoio ---------------- */

/* ---------------- e-mails em cópia: por empresa (código) + por setor (área do administrador) ---------------- */

function copias_(p) {
  const lista = extrasDe_(p.empresa).split(',');
  const porSetor = lerSetores_();
  const setores = {};
  (p.linhas || []).forEach(l => { if (l.setor) setores[String(l.setor).trim().toLowerCase()] = true; });
  Object.keys(porSetor).forEach(s => { if (setores[s.trim().toLowerCase()]) lista.push.apply(lista, String(porSetor[s]).split(/[,;\s]+/)); });
  const vistos = {};
  return lista.map(e => e.trim()).filter(e => /@/.test(e) && !vistos[e.toLowerCase()] && (vistos[e.toLowerCase()] = true)).join(',');
}

// abas de duas colunas (nome → e-mails)
function lerMapa_(nomeAba) {
  const aba = planilha_().getSheetByName(nomeAba), out = {};
  if (aba && aba.getLastRow() > 1) aba.getRange(2, 1, aba.getLastRow() - 1, 2).getDisplayValues().forEach(r => { if (r[0]) out[r[0]] = r[1]; });
  return out;
}
function salvarMapa_(nomeAba, m) {
  const aba = planilha_().getSheetByName(nomeAba);
  if (aba.getLastRow() > 1) aba.getRange(2, 1, aba.getLastRow() - 1, 2).clearContent();
  const linhas = Object.keys(m).filter(s => String(m[s] || '').trim()).map(s => [s, String(m[s]).trim()]);
  if (linhas.length) aba.getRange(2, 1, linhas.length, 2).setValues(linhas);
}

function lerSetores_() {
  const aba = planilha_().getSheetByName('SETORES'), out = {};
  if (aba.getLastRow() > 1) aba.getRange(2, 1, aba.getLastRow() - 1, 2).getDisplayValues().forEach(r => { if (r[0]) out[r[0]] = r[1]; });
  return out;
}

function salvarSetores_(m) {
  const aba = planilha_().getSheetByName('SETORES');
  if (aba.getLastRow() > 1) aba.getRange(2, 1, aba.getLastRow() - 1, 2).clearContent();
  const linhas = Object.keys(m).filter(s => String(m[s] || '').trim()).map(s => [s, String(m[s]).trim()]);
  if (linhas.length) aba.getRange(2, 1, linhas.length, 2).setValues(linhas);
}

/* ---------------- rascunhos (continuar em outro aparelho) ---------------- */

function linhaRascunho_(aba, empresa, data) {
  if (aba.getLastRow() < 2) return 0;
  const v = aba.getRange(2, 1, aba.getLastRow() - 1, 2).getDisplayValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === empresa && v[i][1] === data) return i + 2;
  return 0;
}

function salvarRascunho_(p) {
  if (!p.empresa || !/^\d{4}-\d{2}-\d{2}$/.test(p.data || '') || !p.conteudo) return { ok: false, erro: 'rascunho incompleto' };
  if (typeof p.conteudo !== 'string' || p.conteudo.length > MAX_RASCUNHO) return { ok: false, erro: 'rascunho grande demais' };
  const aba = planilha_().getSheetByName('RASCUNHOS'), n = linhaRascunho_(aba, p.empresa, p.data);
  if (n) {
    const r = aba.getRange(n, 1, 1, 7).getDisplayValues()[0];
    // outro aparelho salvou depois da última versão que este aparelho conhece: avisa em vez de sobrescrever
    if (!p.forcar && r[3] !== p.aparelho && r[4] > String(p.base || '')) {
      return { ok: false, conflito: true, rascunho: { aparelhoNome: r[2], aparelho: r[3], atualizado: r[4], passo: passo_(r[5]), conteudo: lerArquivo_(r[6]) } };
    }
  }
  const agora = new Date().toISOString();
  const pasta = subpasta_(pasta_(), 'Rascunhos'), nome = p.empresa + ' ' + p.data + '.json';
  let id = n ? aba.getRange(n, 7).getDisplayValue() : '';
  let arq = null;
  if (id) { try { arq = DriveApp.getFileById(id); arq.setContent(p.conteudo); } catch (e) { arq = null; } }
  if (!arq) arq = pasta.createFile(nome, p.conteudo, 'application/json');
  const linha = [p.empresa, "'" + p.data, txt_(String(p.aparelhoNome || '').slice(0, 40)), txt_(String(p.aparelho || '').slice(0, 40)), "'" + agora, passo_(p.passo), arq.getId()];
  if (n) aba.getRange(n, 1, 1, 7).setValues([linha]); else aba.appendRow(linha);
  return { ok: true, atualizado: agora };
}

function buscarRascunho_(empresa, data) {
  const aba = planilha_().getSheetByName('RASCUNHOS'), n = linhaRascunho_(aba, empresa, data);
  if (!n) return null;
  const r = aba.getRange(n, 1, 1, 7).getDisplayValues()[0];
  const conteudo = lerArquivo_(r[6]);
  return conteudo ? { aparelhoNome: r[2], aparelho: r[3], atualizado: r[4], passo: passo_(r[5]), conteudo: conteudo } : null;
}

function apagarRascunho_(empresa, data) {
  const aba = planilha_().getSheetByName('RASCUNHOS'), n = linhaRascunho_(aba, empresa, data);
  if (!n) return;
  const id = aba.getRange(n, 7).getDisplayValue();
  try { if (id) DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
  aba.deleteRow(n);
}

function lerArquivo_(id) { try { return id ? DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8') : ''; } catch (e) { return ''; } }

/* ---------------- planilha do período (área do administrador) ---------------- */

function relatorio_(empresa, de, ate) {
  const iso = s => { const m = String(s || '').match(/(\d{2})\/(\d{2})\/(\d{4})/); return m ? m[3] + '-' + m[2] + '-' + m[1] : ''; };
  const a = iso(de), b = iso(ate), base = planilha_().getSheetByName('BASE');
  if (base.getLastRow() < 2) return [];
  const n = ABAS.BASE.length;
  return base.getRange(2, 1, base.getLastRow() - 1, n).getDisplayValues()
    .filter(r => r[3] === 'VÁLIDO' && r[4] === empresa && iso(r[5]) >= a && iso(r[5]) <= b)
    .map(r => ({ envio: r[2], data: r[5], mat: r[6], nome: r[7], entrada: r[8], saidaAlm: r[9], voltaAlm: r[10], saida: r[11], total: r[12],
      ordem: r[13], setor: r[14], solicitante: r[15], desc: r[16], status: r[17], obs: r[18], encarregado: r[19],
      equipe: r[21], ltIni: r[22], ltFim: r[23], ltTempo: r[24], modalidade: r[25], recurso: r[26], local: r[27], fora: r[28], periodo: r[29] }));
}

// e-mails em cópia da empresa: os da Área do administrador (aba EMAILS_EMPRESAS) + os fixos em EMAILS_EXTRAS
function extrasDe_(empresa) {
  const alvo = String(empresa || '').trim().toLowerCase(), lista = [];
  [EMAILS_EXTRAS, lerMapa_('EMAILS_EMPRESAS')].forEach(m => Object.keys(m).forEach(n => {
    if (n.trim().toLowerCase() === alvo) lista.push.apply(lista, String(m[n]).split(/[,;\s]+/));
  }));
  return lista.filter(e => /@/.test(e)).join(',');
}

// (segurança) depois de MAX_TENTATIVAS_SENHA erros em 15 minutos, a senha fica bloqueada até passar esse tempo
function senhaOk_(s) {
  if (SENHA_MESTRE === 'TROQUE_AQUI' || senhaBloqueada_()) return false;
  if (typeof s === 'string' && s === SENHA_MESTRE) return true;
  const c = CacheService.getScriptCache(), n = (parseInt(c.get('senha-erros'), 10) || 0) + 1;
  c.put('senha-erros', String(n), 900);
  return false;
}
function senhaBloqueada_() { return (parseInt(CacheService.getScriptCache().get('senha-erros'), 10) || 0) >= MAX_TENTATIVAS_SENHA; }

/* ---------------- segurança: validações ---------------- */

const MAX_TENTATIVAS_SENHA = 8;
const MAX_ENVIOS_EMPRESA_DIA = 15;   // envios (incluindo reenvios) da mesma empresa para o mesmo dia
const MAX_ENVIOS_TOTAL_HORA = 120;   // todos os envios juntos, por hora
const MAX_ANEXOS = 12;               // RDOs em PDF por envio
const MAX_BYTES_EMAIL = 20 * 1024 * 1024;
const MAX_LINHAS = 1500;
const MAX_RASCUNHO = 600000;         // caracteres

// texto vindo do formulário: nunca vira fórmula na planilha
function txt_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return isFinite(v) ? v : '';
  if (typeof v === 'boolean') return v;
  const s = String(v).slice(0, 5000);
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}
function passo_(v) { const n = parseInt(v, 10); return n >= 2 && n <= 5 ? n : 2; }
function nomeArquivo_(nome, ext) {
  let s = String(nome || 'arquivo').replace(/[^\w .()\-À-ÿ]/g, '_').slice(0, 100);
  if (!s.toLowerCase().endsWith(ext)) s += ext;
  return s;
}
// a empresa precisa existir no cadastro (aba EMPRESAS); se o cadastro ainda estiver vazio, aceita
function empresaValida_(nome) {
  if (typeof nome !== 'string' || !nome.trim() || nome.length > 80) return false;
  const c = CacheService.getScriptCache();
  let lista = c.get('empresas');
  if (!lista) { lista = JSON.stringify(lerCadastro_().empresas.map(e => e.nome)); c.put('empresas', lista, 300); }
  const nomes = JSON.parse(lista);
  return !nomes.length || nomes.indexOf(nome) >= 0;
}
function dentroDoLimite_(chave, max, segundos) {
  const c = CacheService.getScriptCache(), k = 'lim|' + chave, n = (parseInt(c.get(k), 10) || 0) + 1;
  if (n > max) return false;
  c.put(k, String(n), segundos || 21600);
  return true;
}

function comTrava_(fn) {
  const trava = LockService.getScriptLock();
  try { trava.waitLock(20000); return resp(fn()); }
  catch (err) { console.error(err); return resp({ ok: false, erro: 'erro no servidor, tente de novo' }); }
  finally { try { trava.releaseLock(); } catch (e) {} }
}

function pasta_() {
  const it = DriveApp.getFoldersByName(PASTA);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PASTA);
}

function subpasta_(pai, nome) {
  const it = pai.getFoldersByName(nome);
  return it.hasNext() ? it.next() : pai.createFolder(nome);
}

function planilha_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('BASE_ID');
  let ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Base - Apontamento Terceiros');
    DriveApp.getFileById(ss.getId()).moveTo(pasta_());
    props.setProperty('BASE_ID', ss.getId());
  }
  Object.keys(ABAS).forEach(nome => {
    let aba = ss.getSheetByName(nome);
    if (!aba) {
      aba = ss.insertSheet(nome);
      aba.appendRow(ABAS[nome]);
      aba.setFrozenRows(1);
      aba.getRange(1, 1, 1, ABAS[nome].length).setFontWeight('bold').setBackground('#1d6a48').setFontColor('#ffffff');
    } else if (aba.getLastColumn() < ABAS[nome].length) { // coluna nova numa versão mais recente
      aba.getRange(1, 1, 1, ABAS[nome].length).setValues([ABAS[nome]]).setFontWeight('bold').setBackground('#1d6a48').setFontColor('#ffffff');
    }
  });
  const sobra = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1');
  if (sobra && ss.getSheets().length > 1) ss.deleteSheet(sobra);
  return ss;
}

function resp(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Rode uma vez pelo editor: autoriza Gmail/Drive/Planilhas e cria a planilha "Base - Apontamento Terceiros"
function testarAutorizacao() {
  const ss = planilha_();
  Logger.log('Planilha: ' + ss.getUrl());
  Logger.log('E-mails restantes hoje: ' + MailApp.getRemainingDailyQuota());
  if (SENHA_MESTRE === 'TROQUE_AQUI') Logger.log('ATENÇÃO: troque a SENHA_MESTRE no topo do código.');
}
