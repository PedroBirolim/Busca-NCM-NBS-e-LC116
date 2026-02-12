const tipoEntradaEls = document.querySelectorAll('input[name="tipoEntrada"]');
const entradaLoteEl = document.getElementById('entradaLote');
const btnConsultar = document.getElementById('btnConsultar');
const btnLimpar = document.getElementById('btnLimpar');
const blocosResultadosEl = document.getElementById('blocosResultados');
const statusInfoEl = document.getElementById('statusInfo');
const btnExportExcel = document.getElementById('btnExportExcel');
const btnExportTxt = document.getElementById('btnExportTxt');
const exportActionsEl = document.getElementById('exportActions');
const avisoVigenciaEl = document.getElementById('avisoVigencia');
const baseStatusEl = document.getElementById('baseStatus');

let baseData = { ncm: {}, nbs: {}, lc116: {} };
const baseSets = { ncm: new Set(), nbs: new Set(), lc116: new Set() };
let baseLoadPromise = null;
let lastResultados = [];

function norm(s) {
  return String(s || '').trim();
}
function slug(s) {
  return norm(s).toLowerCase().replace(/[^\w]+/g, '');
}
function pick(obj, candidates) {
  const keys = Object.keys(obj);
  for (const cand of candidates) {
    const key = keys.find(k => slug(k).includes(slug(cand)));
    if (key) return obj[key];
  }
  return undefined;
}
function isEmptyValue(v) {
  return v === null || v === undefined || (typeof v === 'string' && v.trim() === '');
}
function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (m) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
}
function formatDetalhes(raw) {
  if (!raw) return '—';
  const entries = Object.entries(raw).filter(([, v]) => !isEmptyValue(v));
  if (entries.length === 0) return '—';
  const items = entries.map(([k, v]) => `
    <div class="detail-item">
      <div class="detail-key">${escapeHtml(k)}</div>
      <div class="detail-val">${escapeHtml(v)}</div>
    </div>
  `).join('');
  return `<details class="details"><summary>Ver</summary><div class="details-grid">${items}</div></details>`;
}
function getDescricaoCapitulo(rows) {
  for (const row of rows) {
    if (!row.raw) continue;
    const valor = pick(row.raw, [
      'desc_capitulo',
      'descricao capitulo',
      'descrição do capítulo',
      'descricao do capitulo',
      'descrição do capitulo',
      'descricao capítulo',
      'capitulo descricao'
    ]);
    if (valor) return norm(valor);
  }
  return '';
}
function formatVigenciaRow(row) {
  if (row.vigencia && row.vigencia !== 'Vigente' && row.vigencia !== 'Não vigente') return row.vigencia;
  if (row.vig_inicio) return row.vig_inicio;
  if (row.vig_fim) return row.vig_fim;
  if (row.vigencia) return row.vigencia;
  return '—';
}
function toNcm(value) {
  const digits = norm(value).replace(/\D/g, '');
  if (!digits) return '';
  const clipped = digits.length > 8 ? digits.slice(0, 8) : digits;
  return clipped.padStart(8, '0');
}
function normalizeCodigo(tipo, codigo) {
  if (tipo === 'NCM') return toNcm(codigo);
  return norm(codigo);
}
function makeKey(code, rec) {
  return `${code}|${rec.cclasstrib}|${rec.anexo}|${rec.cst}|${rec.descricao}|${rec.reducao}|${rec.vig_inicio}|${rec.vig_fim}`;
}
function addRecord(map, set, code, rec) {
  const key = makeKey(code, rec);
  if (set.has(key)) return;
  set.add(key);
  if (!map[code]) map[code] = [];
  map[code].push(rec);
}
function parseWorkbook(wb) {
  const today = new Date();
  const out = { ncm: {}, nbs: {}, lc116: {} };
  const sets = { ncm: new Set(), nbs: new Set(), lc116: new Set() };
  wb.SheetNames.forEach(wsName => {
    const ws = wb.Sheets[wsName];
    const rows = XLSX.utils.sheet_to_json(ws, { defval: '', raw: false });
    rows.forEach(r => {
      const raw = { ...r };
      if (!raw.Planilha) raw.Planilha = wsName;
      const ncm = toNcm(pick(r, ['ncm','ncm/nbs','codigo','código']));
      const nbs = norm(pick(r, ['nbs','nbc','servico','serviço']));
      const lc = norm(pick(r, ['lc116','lc 116','atividade','item']));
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
      const rec = {
        cclasstrib,
        anexo: anexo || '—',
        cst: cst || '200',
        descricao: descricao || '',
        reducao: reducao || '—',
        vig_inicio: vigIniStr || '',
        vig_fim: vigFimStr || '',
        vigente,
        raw
      };
      if (ncm) addRecord(out.ncm, sets.ncm, ncm, rec);
      if (nbs) addRecord(out.nbs, sets.nbs, nbs, rec);
      if (lc) addRecord(out.lc116, sets.lc116, lc, rec);
    });
  });
  return out;
}
function mergeData(parsed) {
  Object.entries(parsed.ncm).forEach(([code, recs]) => recs.forEach(r => addRecord(baseData.ncm, baseSets.ncm, code, r)));
  Object.entries(parsed.nbs).forEach(([code, recs]) => recs.forEach(r => addRecord(baseData.nbs, baseSets.nbs, code, r)));
  Object.entries(parsed.lc116).forEach(([code, recs]) => recs.forEach(r => addRecord(baseData.lc116, baseSets.lc116, code, r)));
}
function countRecords(map) {
  return Object.values(map).reduce((acc, arr) => acc + arr.length, 0);
}
function atualizarStatusGeral() {
  const totalNcm = countRecords(baseData.ncm);
  const totalNbs = countRecords(baseData.nbs);
  const totalLc = countRecords(baseData.lc116);
  baseStatusEl.textContent = `Total carregado: ${Object.keys(baseData.ncm).length} NCM(s), ${Object.keys(baseData.nbs).length} NBS(s), ${Object.keys(baseData.lc116).length} LC116 | ${totalNcm + totalNbs + totalLc} registro(s)`;
}
async function carregarBases() {
  const bases = [
    { path: 'NBS_LC116.xlsx', label: 'NBS_LC116' },
    { path: 'NCM_CCLASSTRIB.xlsx', label: 'NCM_CCLASSTRIB' },
    { path: 'Base de dados NCMs.xlsm', label: 'Base de dados NCMs' }
  ];
  const status = [];
  for (const base of bases) {
    try {
      const resp = await fetch(encodeURI(base.path));
      if (!resp.ok) throw new Error('Erro ao carregar');
      const buf = await resp.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const parsed = parseWorkbook(wb);
      mergeData(parsed);
      const total = countRecords(parsed.ncm) + countRecords(parsed.nbs) + countRecords(parsed.lc116);
      status.push(`${base.label}: ${total} registro(s)`);
    } catch (e) {
      status.push(`${base.label}: erro ao carregar (abra via servidor local)`);
    }
  }
  atualizarStatusGeral();
  baseStatusEl.textContent = status.join(' | ');
}

function parseEntradas(texto) {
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
function getTipoSelecionado() {
  const sel = [...tipoEntradaEls].find(el => el.checked);
  return sel ? sel.value : 'NCM';
}

function validarPorTipo(tipo, codigo) {
  if (tipo === 'NCM') return /^\d{8}$/.test(codigo);
  if (tipo === 'NBC') return codigo.length > 0;
  if (tipo === 'LC116') return codigo.length > 0;
  return true;
}

function vigencia(tipo, codigo) {
  if (tipo === 'NCM') {
    const arr = baseData.ncm[codigo];
    if (!arr || arr.length === 0) return { status: 'Desconhecida', vigente: null, observacao: '' };
    const anyVigente = arr.some(r => r.vigente);
    return { status: anyVigente ? 'Vigente' : 'Não vigente', vigente: anyVigente, observacao: '' };
  }
  if (tipo === 'NBC') {
    const arr = baseData.nbs[codigo];
    if (!arr || arr.length === 0) return { status: 'Desconhecida', vigente: null, observacao: '' };
    const anyVigente = arr.some(r => r.vigente);
    return { status: anyVigente ? 'Vigente' : 'Não vigente', vigente: anyVigente, observacao: '' };
  }
  if (tipo === 'LC116') {
    const arr = baseData.lc116[codigo];
    if (!arr || arr.length === 0) return { status: 'Desconhecida', vigente: null, observacao: '' };
    const anyVigente = arr.some(r => r.vigente);
    return { status: anyVigente ? 'Vigente' : 'Não vigente', vigente: anyVigente, observacao: '' };
  }
  return { status: 'N/A', vigente: null, observacao: '' };
}

function limparResultados() {
  blocosResultadosEl.innerHTML = '';
  statusInfoEl.textContent = '';
  avisoVigenciaEl.style.display = 'none';
  avisoVigenciaEl.textContent = '';
  exportActionsEl.classList.add('is-hidden');
  lastResultados = [];
}

function renderResultados(tipo, codigos) {
  limparResultados();
  let totalResultados = 0;
  const linhas = codigos.map((codigo, idx) => {
    const codigoNorm = normalizeCodigo(tipo, codigo);
    const valido = validarPorTipo(tipo, codigoNorm);
    const v = vigencia(tipo, codigoNorm);
    const baseRows = (
      tipo === 'NCM' ? (baseData.ncm[codigoNorm] || []) :
      tipo === 'NBC' ? (baseData.nbs[codigoNorm] || []) :
      tipo === 'LC116' ? (baseData.lc116[codigoNorm] || []) : []
    );
    const obs = [];
    if (!valido) obs.push('Formato inválido');
    if (v.status === 'Desconhecida') obs.push('Vigência não encontrada');
    if (v.status === 'Não vigente') obs.push('Não vigente');
    const rowsOut = [];
    if (tipo === 'NCM') {
      const defaultRow = { anexo: '—', cst: '200', cclasstrib: '000001', descricao: 'TRIBUTAÇÃO INTEGRAL', reducao: '—', vigente: v.vigente ?? true };
      rowsOut.push({
        ordem: idx + 1, tipo, codigo: codigoNorm,
        anexo: defaultRow.anexo, cst: defaultRow.cst, classe: defaultRow.cclasstrib,
        descricao: defaultRow.descricao, reducao: defaultRow.reducao,
        vigencia: v.status, vig_inicio: '', vig_fim: '', observacoes: obs.join(' • '), raw: null
      });
    }
    baseRows.forEach(br => {
      rowsOut.push({
        ordem: idx + 1, tipo, codigo: codigoNorm,
        anexo: br.anexo, cst: br.cst, classe: br.cclasstrib || '—',
        descricao: br.descricao || '', reducao: br.reducao || '—',
        vigencia: br.vigente ? 'Vigente' : 'Não vigente', vig_inicio: br.vig_inicio || '', vig_fim: br.vig_fim || '',
        observacoes: obs.join(' • '), raw: br.raw
      });
    });
    const resultadoCount = baseRows.length;
    totalResultados += resultadoCount;
    const descCapitulo = getDescricaoCapitulo(rowsOut);
    const rowsHtml = rowsOut.map(row => `
      <tr>
        <td>${row.codigo}</td>
        <td>${row.tipo}</td>
        <td>${row.anexo}</td>
        <td>${row.cst}</td>
        <td>${row.classe}</td>
        <td>${row.descricao}</td>
        <td>${row.reducao}</td>
        <td>${formatVigenciaRow(row)}</td>
      </tr>
    `).join('');
    const descHtml = descCapitulo ? `
      <div class="resultado-desc">
        <div>DESCRIÇÃO DO CAPÍTULO (4 DÍGITOS)</div>
        <div>${escapeHtml(descCapitulo)}</div>
      </div>
    ` : '';
    const infoHtml = resultadoCount === 0 ? `
      <div class="resultado-info">
        Este código NÃO possui benefícios fiscais cadastrados na Reforma Tributária. Portanto, ele segue a tributação integral (sem reduções de alíquota).
      </div>
    ` : '';
    const bloco = document.createElement('div');
    bloco.className = 'resultado-bloco';
    bloco.innerHTML = `
      <div class="resultado-top">
        <div class="resultado-codigo">Código: <strong>${codigoNorm}</strong></div>
        <div class="resultado-count">${resultadoCount} resultado(s)</div>
      </div>
      ${descHtml}
      <table class="resultado-table">
        <thead>
          <tr>
            <th>NCM/NBS</th>
            <th>TIPO</th>
            <th>ANEXO</th>
            <th>CST</th>
            <th>CCLASSTRIB</th>
            <th>DESCRIÇÃO</th>
            <th>REDUÇÃO</th>
            <th>VIGÊNCIA</th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>
      ${infoHtml}
    `;
    blocosResultadosEl.appendChild(bloco);
    return rowsOut;
  });
  const flat = linhas.flat();
  statusInfoEl.textContent = `${codigos.length} código(s) consultado(s) | ${totalResultados} resultado(s)`;
  flat.sort((a, b) => a.descricao === 'TRIBUTAÇÃO INTEGRAL' ? -1 : 1);
  const naoVigentes = [];
  flat.forEach(linha => {
    if (linha.vigencia === 'Não vigente') naoVigentes.push(linha.codigo);
  });
  if (naoVigentes.length > 0) {
    avisoVigenciaEl.style.display = 'block';
    avisoVigenciaEl.textContent = `Este(s) código(s) NÃO está(ão) vigente(s) na tabela oficial: ${naoVigentes.join(', ')}.`;
  }
  exportActionsEl.classList.remove('is-hidden');
  lastResultados = flat;
}

baseLoadPromise = carregarBases();

btnConsultar.addEventListener('click', () => {
  const tipo = getTipoSelecionado();
  const entradas = parseEntradas(entradaLoteEl.value);
  if (entradas.length === 0) {
    statusInfoEl.textContent = 'Insira ao menos um código.';
    return;
  }
  if (baseLoadPromise) {
    baseLoadPromise.then(() => renderResultados(tipo, entradas));
    return;
  }
  renderResultados(tipo, entradas);
});

btnLimpar.addEventListener('click', () => {
  entradaLoteEl.value = '';
  limparResultados();
});

btnExportExcel.addEventListener('click', () => {
  const linhas = lastResultados.map(row => [
    row.codigo,
    row.tipo,
    row.anexo,
    row.cst,
    row.classe,
    row.descricao,
    row.reducao,
    formatVigenciaRow(row)
  ]);
  const header = ['NCM/NBS', 'TIPO', 'ANEXO', 'CST', 'CCLASSTRIB', 'DESCRIÇÃO', 'REDUÇÃO', 'VIGÊNCIA'];
  const data = [header, ...linhas];
  const ws = XLSX.utils.aoa_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Resultados');
  XLSX.writeFile(wb, 'consulta.xlsx');
});

btnExportTxt.addEventListener('click', () => {
  const linhas = lastResultados.map(row => [
    row.codigo,
    row.tipo,
    row.anexo,
    row.cst,
    row.classe,
    row.descricao,
    row.reducao,
    formatVigenciaRow(row)
  ].join('\t'));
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
