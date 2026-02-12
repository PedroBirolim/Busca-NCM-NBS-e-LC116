// Conteúdo copiado da versão atual de app.js, ajustando caminhos relativos
// Este arquivo é idêntico ao app.js do diretório raiz
const tipoEntradaEl = document.getElementById('tipoEntrada');
const entradaLoteEl = document.getElementById('entradaLote');
const btnConsultar = document.getElementById('btnConsultar');
const btnLimpar = document.getElementById('btnLimpar');
const tabelaResultados = document.getElementById('tabelaResultados').querySelector('tbody');
const statusInfoEl = document.getElementById('statusInfo');
const btnExportExcel = document.getElementById('btnExportExcel');
const btnExportTxt = document.getElementById('btnExportTxt');
const avisoVigenciaEl = document.getElementById('avisoVigencia');
const baseFileEl = document.getElementById('baseFile');
const baseStatusEl = document.getElementById('baseStatus');
const avisoNenhumEl = document.getElementById('avisoNenhum');

let baseMap = {};
function norm(s){ return String(s||'').trim(); }
function slug(s){ return norm(s).toLowerCase().replace(/[^\w]+/g,''); }
function pick(obj, candidates){
  const keys = Object.keys(obj);
  for(const cand of candidates){
    const key = keys.find(k => slug(k).includes(slug(cand)));
    if(key) return obj[key];
  }
  return undefined;
}
function parseWorkbook(wb){
  const wsName = wb.SheetNames[0];
  const ws = wb.Sheets[wsName];
  const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
  const today = new Date();
  const set = new Set();
  const map = {};
  rows.forEach(r => {
    const rawNcm = pick(r, ['ncm','ncm/nbs','codigo','código']);
    const ncm = norm(rawNcm).replace(/\D/g,'').slice(0,8);
    if(ncm.length !== 8) return;
    const cclasstrib = norm(pick(r, ['cclasstrib','classe','classe tributária','cclass']));
    const anexo = norm(pick(r, ['anexo']));
    const cst = norm(pick(r, ['cst']));
    const descricao = norm(pick(r, ['descrição','descricao','desc']));
    const reducao = norm(pick(r, ['redução','reducao','redução ibs','reducao ibs']));
    const vigIniStr = norm(pick(r, ['vig_inicio','vigência início','inicio']));
    const vigFimStr = norm(pick(r, ['vig_fim','vigência fim','fim']));
    const vigText = norm(pick(r, ['vigência','status']));
    let vig_fim = vigFimStr ? new Date(vigFimStr) : null;
    let vigente = true;
    if (vigText && /não\s+vigente/i.test(vigText)) vigente = false;
    else if (vig_fim && !isNaN(vig_fim) && vig_fim < today) vigente = false;
    const key = `${ncm}|${cclasstrib}|${anexo}|${cst}|${descricao}|${reducao}|${vigIniStr}|${vigFimStr}`;
    if (set.has(key)) return;
    set.add(key);
    const rec = { cclasstrib, anexo: anexo || '—', cst: cst || '200', descricao: descricao || '', reducao: reducao || '—', vig_inicio: vigIniStr || '', vig_fim: vigFimStr || '', vigente };
    if (!map[ncm]) map[ncm] = [];
    map[ncm].push(rec);
  });
  return map;
}
baseFileEl.addEventListener('change', async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  baseMap = parseWorkbook(wb);
  const totalReg = Object.values(baseMap).reduce((acc, arr) => acc + arr.length, 0);
  baseStatusEl.textContent = `Base carregada: ${Object.keys(baseMap).length} NCM(s), ${totalReg} registro(s) (duplicados removidos)`;
});
function parseEntradas(texto){
  const linhas = texto.split('\n');
  const tokens = [];
  linhas.forEach(l => {
    l.split(/[,;\s]+/).forEach(t => {
      const v = t.trim();
      if (v.length > 0) tokens.push(v);
    });
  });
  return [...new Set(tokens)];
}
function validarPorTipo(tipo, codigo){
  if (tipo === 'NCM') return /^\d{8}$/.test(codigo);
  if (tipo === 'NBC') return codigo.length > 0;
  if (tipo === 'LC116') return codigo.length > 0;
  return true;
}
function vigencia(tipo, codigo){
  if (tipo === 'NCM') {
    const arr = baseMap[codigo];
    if (!arr || arr.length === 0) return { status: 'Desconhecida', vigente: null, observacao: '' };
    const anyVigente = arr.some(r => r.vigente);
    return { status: anyVigente ? 'Vigente' : 'Não vigente', vigente: anyVigente, observacao: '' };
  }
  return { status: 'N/A', vigente: null, observacao: '' };
}
function limparResultados(){
  tabelaResultados.innerHTML = '';
  statusInfoEl.textContent = '';
  avisoVigenciaEl.style.display = 'none';
  avisoVigenciaEl.textContent = '';
  avisoNenhumEl.style.display = 'none';
  avisoNenhumEl.textContent = '';
}
function renderResultados(tipo, codigos){
  limparResultados();
  const totais = { entradas: codigos.length, unicos: codigos.length };
  statusInfoEl.textContent = `${totais.unicos} código(s) consultado(s) | ${totais.unicos} resultado(s)`;
  const linhas = codigos.map((codigo, idx) => {
    const valido = validarPorTipo(tipo, codigo);
    const v = vigencia(tipo, codigo);
    const baseRows = tipo === 'NCM' && baseMap[codigo] ? baseMap[codigo] : [];
    const defaultRow = { anexo: '—', cst: '200', cclasstrib: '000001', descricao: 'TRIBUTAÇÃO INTEGRAL', reducao: '—', vigente: v.vigente ?? true };
    const obs = [];
    if (!valido) obs.push('Formato inválido');
    if (v.status === 'Desconhecida') obs.push('Vigência não encontrada');
    if (v.status === 'Não vigente') obs.push('Não vigente');
    const rowsOut = [];
    rowsOut.push({
      ordem: idx + 1, tipo, codigo,
      anexo: defaultRow.anexo, cst: defaultRow.cst, classe: defaultRow.cclasstrib,
      descricao: defaultRow.descricao, reducao: defaultRow.reducao,
      vigencia: v.status, observacoes: obs.join(' • ')
    });
    baseRows.forEach(br => {
      rowsOut.push({
        ordem: idx + 1, tipo, codigo,
        anexo: br.anexo, cst: br.cst, classe: br.cclasstrib || '—',
        descricao: br.descricao || '', reducao: br.reducao || '—',
        vigencia: br.vigente ? 'Vigente' : 'Não vigente',
        observacoes: ''
      });
    });
    return rowsOut;
  });
  const flat = linhas.flat();
  flat.sort((a, b) => a.descricao === 'TRIBUTAÇÃO INTEGRAL' ? -1 : 1);
  const naoVigentes = [];
  flat.forEach(linha => {
    const tr = document.createElement('tr');
    const vigBadgeClass = linha.vigencia === 'Vigente' ? 'badge success' : (linha.vigencia === 'Não vigente' ? 'badge warning' : 'badge');
    tr.innerHTML = `
      <td>${linha.codigo}</td>
      <td>${linha.tipo}</td>
      <td>${linha.anexo}</td>
      <td>${linha.cst}</td>
      <td>${linha.classe}</td>
      <td>${linha.descricao}</td>
      <td>${linha.reducao}</td>
      <td><span class="${vigBadgeClass}">${linha.vigencia}</span></td>
    `;
    tabelaResultados.appendChild(tr);
    if (linha.vigencia === 'Não vigente') naoVigentes.push(linha.codigo);
  });
  const foundAnyBase = flat.some(r => r.descricao !== 'TRIBUTAÇÃO INTEGRAL');
  if (!foundAnyBase) {
    avisoNenhumEl.style.display = 'block';
    avisoNenhumEl.textContent = 'Nenhum registro oficial foi encontrado para a pesquisa. Exibindo classificação padrão: TRIBUTAÇÃO INTEGRAL (cclasstrib 000001).';
  }
  if (naoVigentes.length > 0) {
    avisoVigenciaEl.style.display = 'block';
    avisoVigenciaEl.textContent = `Este(s) código(s) NÃO está(ão) vigente(s) na tabela oficial: ${naoVigentes.join(', ')}.`;
  }
}
btnConsultar.addEventListener('click', () => {
  const tipo = tipoEntradaEl.value;
  const entradas = parseEntradas(entradaLoteEl.value);
  if (entradas.length === 0) {
    statusInfoEl.textContent = 'Insira ao menos um código.';
    return;
  }
  renderResultados(tipo, entradas);
});
btnLimpar.addEventListener('click', () => {
  entradaLoteEl.value = '';
  limparResultados();
});
btnExportExcel.addEventListener('click', () => {
  const linhas = [...tabelaResultados.querySelectorAll('tr')].map(tr => [...tr.children].map(td => td.textContent));
  const header = ['NCM/NBS', 'TIPO', 'ANEXO', 'CST', 'CCLASSTRIB', 'DESCRIÇÃO', 'REDUÇÃO', 'VIGÊNCIA'];
  const data = [header, ...linhas];
  const ws = XLSX.utils.aoa_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Resultados');
  XLSX.writeFile(wb, 'consulta.xlsx');
});
btnExportTxt.addEventListener('click', () => {
  const linhas = [...tabelaResultados.querySelectorAll('tr')].map(tr => [...tr.children].map(td => td.textContent).join('\t'));
  const header = ['NCM/NBS','TIPO','ANEXO','CST','CCLASSTRIB','DESCRIÇÃO','REDUÇÃO','VIGÊNCIA'].join('\t');
  const conteudo = [header, ...linhas].join('\n');
  const blob = new Blob([conteudo], { type: 'text/plain;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'consulta.txt';
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
});
