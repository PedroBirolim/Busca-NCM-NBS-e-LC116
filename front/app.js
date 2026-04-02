const requiredFields = [
  "NCM/NBS",
  "Tipo",
  "Anexo",
  "CST",
  "CCLASSTRIB",
  "Descricao",
  "Reducao",
  "Vigencia inicio",
  "Vigencia fim",
  "Permissao",
  "Tipo de aliquota",
  "Fonte",
  "Texto adicional",
];

const entradaCodigosEl = document.getElementById("entradaCodigos");
const btnConsultarEl = document.getElementById("btnConsultar");
const btnLimparEl = document.getElementById("btnLimpar");
const btnExportExcelEl = document.getElementById("btnExportExcel");
const btnExportTxtEl = document.getElementById("btnExportTxt");
const btnExportResumoEl = document.getElementById("btnExportResumo");
const cardsContainerEl = document.getElementById("cardsContainer");
const baseStatusEl = document.getElementById("baseStatus");
const statusInfoEl = document.getElementById("statusInfo");
const exportActionsEl = document.getElementById("exportActions");
const errorBoxEl = document.getElementById("errorBox");

let lastResponse = null;
let baseReady = false;
let activeSummaryRow = null;
let activeDetailRow = null;

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function normalizeValue(value) {
  const text = String(value == null ? "" : value).trim();
  if (!text) {
    return "Não informado";
  }
  return text === "Nao informado" ? "Não informado" : text;
}

function normalizeCclasstribValue(value) {
  const normalized = normalizeValue(value);
  return normalized === "Não informado" ? "-" : normalized;
}

function normalizeAnexoValue(value) {
  const normalized = normalizeValue(value);
  return normalized === "Não informado" ? "-" : normalized;
}

function normalizeFieldValue(field, value) {
  return field === "Anexo" ? normalizeAnexoValue(value) : normalizeValue(value);
}

function truncateText(value, maxLen = 110) {
  const text = normalizeValue(value);
  if (text.length <= maxLen) {
    return text;
  }
  return `${text.slice(0, maxLen - 1)}…`;
}

function formatReduction(value) {
  const normalized = normalizeValue(value);
  if (normalized === "Não informado") {
    return normalized;
  }

  const cleaned = normalized.replace("%", "").replace(",", ".").trim();
  const numeric = Number(cleaned);
  if (Number.isNaN(numeric)) {
    return normalized;
  }

  const pct = numeric >= 0 && numeric <= 1 ? numeric * 100 : numeric;
  const rounded = Math.round((pct + Number.EPSILON) * 100) / 100;
  const output = Number.isInteger(rounded)
    ? String(rounded)
    : rounded.toString().replace(".", ",");
  return `${output}%`;
}

function formatTimestamp() {
  const now = new Date();
  const pad = (num) => String(num).padStart(2, "0");
  return `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
}

function downloadText(content, fileName) {
  const blob = new Blob([content], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  URL.revokeObjectURL(url);
}

function showError(message) {
  errorBoxEl.textContent = message;
  errorBoxEl.classList.remove("hidden");
}

function hideError() {
  errorBoxEl.textContent = "";
  errorBoxEl.classList.add("hidden");
}

function setLoading(loading) {
  btnConsultarEl.disabled = loading;
  btnLimparEl.disabled = loading;
  btnConsultarEl.textContent = loading ? "Consultando..." : "Consultar";
}

function getTipoSelecionado() {
  const selected = document.querySelector('input[name="tipoEntrada"]:checked');
  return selected ? selected.value : "NCM";
}

function parseCodigos(texto) {
  const seen = new Set();
  const codigos = [];

  texto
    .split(/\n+/)
    .map((linha) => linha.trim())
    .filter(Boolean)
    .forEach((linha) => {
      linha
        .split(/[;,\s]+/)
        .map((parte) => parte.trim())
        .filter(Boolean)
        .forEach((codigo) => {
          if (!seen.has(codigo)) {
            seen.add(codigo);
            codigos.push(codigo);
          }
        });
    });

  return codigos;
}

function formatBaseStatus(payload) {
  if (!payload) {
    return "Nao foi possivel validar a base de dados.";
  }

  if (payload.ready) {
    const counts = payload.codigos_indexados || {};
    return [
      "Base carregada com sucesso.",
      `NCM: ${counts.NCM || 0}`,
      `NBS: ${counts.NBS || 0}`,
      `LC116: ${counts.LC116 || 0}`,
      `Registros indexados: ${payload.total_registros_indexados || 0}`,
    ].join(" | ");
  }

  const errors = Array.isArray(payload.errors) && payload.errors.length > 0
    ? payload.errors.join(" | ")
    : "Erro ao carregar arquivos Excel.";
  return `Falha no carregamento da base: ${errors}`;
}

async function carregarStatusBase() {
  try {
    const response = await fetch("/api/status");
    const payload = await response.json();
    baseReady = Boolean(payload.ready);
    baseStatusEl.textContent = formatBaseStatus(payload);
    baseStatusEl.classList.toggle("error", !baseReady);

    if (!baseReady) {
      showError("A base de dados nao esta pronta. Verifique os arquivos Excel e recarregue a pagina.");
      btnConsultarEl.disabled = true;
    } else {
      btnConsultarEl.disabled = false;
    }
  } catch (error) {
    baseReady = false;
    baseStatusEl.textContent = "Falha ao consultar status da base.";
    baseStatusEl.classList.add("error");
    btnConsultarEl.disabled = true;
    showError("Nao foi possivel conectar com o servidor. Confirme se o sistema esta rodando.");
  }
}

function buildMainTableRows(resultados) {
  return resultados
    .map((item) => {
      const row = item.registro || {};
      const cells = requiredFields
        .map((field) => {
          const value = normalizeFieldValue(field, row[field]);
          return `<td>${escapeHtml(value)}</td>`;
        })
        .join("");
      return `<tr>${cells}</tr>`;
    })
    .join("");
}

function buildExpandableTableRows(resultados, resultIndex) {
  return resultados
    .map((item, rowIndex) => {
      const row = item.registro || {};
      const detailId = `detail-${resultIndex}-${rowIndex}`;
      const origem = item.origem || {};

      const descricaoCompleta = firstNonEmpty([
        row["Descricao"],
        item.campos_completos?.ncm_desc_completa,
        item.campos_completos?.descricao_regra,
      ]);

      const detailFields = [
        ["NCM/NBS", row["NCM/NBS"]],
        ["Tipo", row["Tipo"]],
        ["Anexo", normalizeAnexoValue(row["Anexo"])],
        ["CST", row["CST"]],
        ["CCLASSTRIB", normalizeCclasstribValue(row["CCLASSTRIB"])],
        ["Descrição completa", descricaoCompleta],
        ["Redução", formatReduction(row["Reducao"])],
        ["Vigência início", row["Vigencia inicio"]],
        ["Vigência fim", row["Vigencia fim"]],
        ["Permissão", row["Permissao"]],
        ["Tipo de alíquota", row["Tipo de aliquota"]],
        ["Fonte", row["Fonte"]],
        ["Texto adicional", row["Texto adicional"]],
      ];

      const detailsHtml = detailFields
        .map(([label, value]) => `<div class="key">${escapeHtml(label)}</div><div>${escapeHtml(normalizeValue(value))}</div>`)
        .join("");

      const origemLabel = `Origem: ${normalizeValue(origem.arquivo)} | Planilha: ${normalizeValue(origem.planilha)} | Linha: ${normalizeValue(origem.linha)}`;

      return `
        <tr class="summary-row" data-detail-id="${escapeHtml(detailId)}" tabindex="0" role="button" aria-expanded="false">
          <td class="col-code">${escapeHtml(normalizeValue(row["NCM/NBS"]))}</td>
          <td class="col-type">${escapeHtml(normalizeValue(row["Tipo"]))}</td>
          <td class="col-anexo">${escapeHtml(normalizeAnexoValue(row["Anexo"]))}</td>
          <td class="col-cclass">${escapeHtml(normalizeCclasstribValue(row["CCLASSTRIB"]))}</td>
          <td class="col-desc">${escapeHtml(truncateText(row["Descricao"], 120))}</td>
          <td class="col-red">${escapeHtml(formatReduction(row["Reducao"]))}</td>
          <td class="col-vig">${escapeHtml(normalizeValue(row["Vigencia inicio"]))}</td>
          <td class="col-perm">${escapeHtml(normalizeValue(row["Permissao"]))}</td>
        </tr>
        <tr class="detail-row" id="${escapeHtml(detailId)}">
          <td colspan="8">
            <div class="detail-content">
              <div class="kv-grid">${detailsHtml}</div>
              <div class="origin-line">${escapeHtml(origemLabel)}</div>
            </div>
          </td>
        </tr>
      `;
    })
    .join("");
}

function firstNonEmpty(values) {
  for (const value of values) {
    const normalized = normalizeValue(value);
    if (normalized !== "Não informado") {
      return normalized;
    }
  }
  return "Não informado";
}

function closeActiveDetail() {
  if (activeSummaryRow) {
    activeSummaryRow.classList.remove("active");
    activeSummaryRow.setAttribute("aria-expanded", "false");
  }
  if (activeDetailRow) {
    activeDetailRow.classList.remove("expanded");
  }
  activeSummaryRow = null;
  activeDetailRow = null;
}

function toggleRow(rowId, summaryRow) {
  const current = document.getElementById(rowId);
  if (!current || !summaryRow) {
    return;
  }

  const isCurrentOpen = current.classList.contains("expanded");
  closeActiveDetail();

  if (isCurrentOpen) {
    return;
  }

  current.classList.add("expanded");
  summaryRow.classList.add("active");
  summaryRow.setAttribute("aria-expanded", "true");
  activeSummaryRow = summaryRow;
  activeDetailRow = current;
}

function renderResultados(payload) {
  cardsContainerEl.innerHTML = "";
  hideError();

  const resultados = Array.isArray(payload.resultados) ? payload.resultados : [];
  const totalCodigos = Number(payload.total_codigos || 0);
  const totalRegistros = Number(payload.total_registros || 0);

  statusInfoEl.textContent = `${totalCodigos} codigo(s) consultado(s) | ${totalRegistros} registro(s) encontrado(s)`;

  closeActiveDetail();

  resultados.forEach((resultado, resultIndex) => {
    const registros = Array.isArray(resultado.registros) ? resultado.registros : [];
    const card = document.createElement("article");
    card.className = `result-card ${resultado.encontrado ? "" : "not-found"}`;
    const tituloPrincipal = normalizeValue(resultado.titulo_principal || resultado.descricao_hierarquica);
    const tituloPrincipalHtml = tituloPrincipal !== "Não informado"
      ? `<div class="main-title">${escapeHtml(tituloPrincipal)}</div>`
      : "";

    const chapter = resultado.capitulo || null;
    const chapterText = chapter
      ? `Capítulo: ${normalizeValue(chapter.codigo)} - ${normalizeValue(chapter.descricao)}`
      : "";
    const chapterHtml = chapterText
      ? `<p class="chapter-line">${escapeHtml(chapterText)}</p>`
      : "";

    if (!resultado.encontrado) {
      card.innerHTML = `
        <div class="card-head">
          <div class="head-main">
            <div class="code-badge">Codigo: <strong>${escapeHtml(normalizeValue(resultado.codigo_normalizado || resultado.codigo_informado))}</strong></div>
            ${tituloPrincipalHtml}
          </div>
          <div class="result-meta">Nao encontrado</div>
        </div>
        ${chapterHtml}
        <p class="card-message">${escapeHtml(normalizeValue(resultado.mensagem))}</p>
      `;
      cardsContainerEl.appendChild(card);
      return;
    }

    const tableRows = buildExpandableTableRows(registros, resultIndex);

    card.innerHTML = `
      <div class="card-head">
        <div class="head-main">
          <div class="code-badge">Codigo: <strong>${escapeHtml(normalizeValue(resultado.codigo_normalizado || resultado.codigo_informado))}</strong></div>
          ${tituloPrincipalHtml}
        </div>
        <div class="result-meta">${registros.length} registro(s)</div>
      </div>
      ${chapterHtml}
      <p class="card-message">${escapeHtml(normalizeValue(resultado.mensagem))}</p>
      <div class="table-scroll">
        <table class="result-table">
          <thead>
            <tr>
              <th class="col-code">NCM/NBS</th>
              <th class="col-type">Tipo</th>
              <th class="col-anexo">Anexo</th>
              <th class="col-cclass">CCLASSTRIB</th>
              <th class="col-desc">Descrição</th>
              <th class="col-red">Redução</th>
              <th class="col-vig">Vigência início</th>
              <th class="col-perm">Permissão</th>
            </tr>
          </thead>
          <tbody>${tableRows}</tbody>
        </table>
      </div>
    `;

    cardsContainerEl.appendChild(card);
  });

  exportActionsEl.classList.toggle("hidden", totalRegistros <= 0);
  document.body.classList.add("has-search");
  document.body.classList.add("results-ready");
  lastResponse = payload;
}

async function consultar() {
  hideError();

  if (!baseReady) {
    showError("A base ainda nao foi carregada corretamente.");
    return;
  }

  const codigos = parseCodigos(entradaCodigosEl.value);
  if (codigos.length === 0) {
    showError("Informe ao menos um codigo para consultar.");
    return;
  }

  setLoading(true);

  try {
    const response = await fetch("/api/consultar", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        tipo: getTipoSelecionado(),
        codigos,
      }),
    });

    const payload = await response.json();

    if (!response.ok) {
      const errorMsg = payload.error || "Falha na consulta.";
      throw new Error(errorMsg);
    }

    renderResultados(payload);
  } catch (error) {
    showError(`Erro na consulta: ${error.message}`);
  } finally {
    setLoading(false);
  }
}

function limparTela() {
  entradaCodigosEl.value = "";
  statusInfoEl.textContent = "";
  cardsContainerEl.innerHTML = "";
  hideError();
  exportActionsEl.classList.add("hidden");
  lastResponse = null;
  document.body.classList.remove("has-search");
  document.body.classList.remove("results-ready");
}

function flattenForExport() {
  if (!lastResponse || !Array.isArray(lastResponse.resultados)) {
    return [];
  }

  const rows = [];
  lastResponse.resultados.forEach((resultado) => {
    if (!resultado.encontrado || !Array.isArray(resultado.registros)) {
      return;
    }
    resultado.registros.forEach((registroItem) => {
      const row = registroItem.registro || {};
      const origem = registroItem.origem || {};
      const out = {};
      requiredFields.forEach((field) => {
        out[field] = normalizeFieldValue(field, row[field]);
      });
      out["Arquivo origem"] = normalizeValue(origem.arquivo);
      out["Planilha origem"] = normalizeValue(origem.planilha);
      out["Linha origem"] = normalizeValue(origem.linha);
      out["Codigo consultado"] = normalizeValue(resultado.codigo_normalizado || resultado.codigo_informado);
      rows.push(out);
    });
  });

  return rows;
}

function exportarExcel() {
  const rows = flattenForExport();
  if (rows.length === 0) {
    showError("Nao ha resultados para exportar.");
    return;
  }

  const headers = Object.keys(rows[0]);
  const data = [headers, ...rows.map((row) => headers.map((header) => row[header]))];

  if (window.XLSX && window.XLSX.utils) {
    const ws = window.XLSX.utils.aoa_to_sheet(data);
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Consulta");
    window.XLSX.writeFile(wb, `consulta_ncm_nbs_${formatTimestamp()}.xlsx`);
    return;
  }

  const csv = [
    headers.join(";"),
    ...rows.map((row) => headers.map((header) => `"${String(row[header]).replace(/"/g, "\"\"")}"`).join(";")),
  ].join("\n");
  downloadText(csv, `consulta_ncm_nbs_${formatTimestamp()}.csv`);
}

function exportarTxtCompleto() {
  if (!lastResponse || !Array.isArray(lastResponse.resultados) || lastResponse.resultados.length === 0) {
    showError("Nao ha resultados para exportar.");
    return;
  }

  const lines = [];
  lastResponse.resultados.forEach((resultado) => {
    lines.push("=".repeat(90));
    lines.push(`Codigo informado: ${normalizeValue(resultado.codigo_informado)}`);
    lines.push(`Codigo normalizado: ${normalizeValue(resultado.codigo_normalizado)}`);
    lines.push(`Status: ${resultado.encontrado ? "Encontrado" : "Nao encontrado"}`);
    lines.push(`Mensagem: ${normalizeValue(resultado.mensagem)}`);

    if (!resultado.encontrado) {
      lines.push("");
      return;
    }

    resultado.registros.forEach((registroItem, index) => {
      lines.push(`-- Registro ${index + 1} --`);
      const registro = registroItem.registro || {};
      requiredFields.forEach((field) => {
        lines.push(`${field}: ${normalizeFieldValue(field, registro[field])}`);
      });
      lines.push("Todos os campos da base:");
      const completos = registroItem.campos_completos || {};
      Object.keys(completos)
        .sort((a, b) => a.localeCompare(b, "pt-BR"))
        .forEach((key) => {
          lines.push(`  ${key}: ${normalizeValue(completos[key])}`);
        });
      const origem = registroItem.origem || {};
      lines.push(`Origem: ${normalizeValue(origem.arquivo)} | ${normalizeValue(origem.planilha)} | Linha ${normalizeValue(origem.linha)}`);
      lines.push("");
    });
  });

  downloadText(lines.join("\n"), `consulta_ncm_nbs_completa_${formatTimestamp()}.txt`);
}

function exportarResumo() {
  if (!lastResponse || !Array.isArray(lastResponse.resultados) || lastResponse.resultados.length === 0) {
    showError("Nao ha resultados para exportar.");
    return;
  }

  const lines = [
    "RESUMO DA CONSULTA",
    `Data: ${new Date().toLocaleString("pt-BR")}`,
    `Tipo: ${normalizeValue(lastResponse.tipo)}`,
    `Total de codigos: ${normalizeValue(lastResponse.total_codigos)}`,
    `Total de registros: ${normalizeValue(lastResponse.total_registros)}`,
    "",
  ];

  lastResponse.resultados.forEach((resultado) => {
    const totalReg = Array.isArray(resultado.registros) ? resultado.registros.length : 0;
    lines.push(`${normalizeValue(resultado.codigo_normalizado || resultado.codigo_informado)} -> ${resultado.encontrado ? `${totalReg} registro(s)` : "Nao encontrado"}`);
  });

  downloadText(lines.join("\n"), `consulta_ncm_nbs_resumo_${formatTimestamp()}.txt`);
}

btnConsultarEl.addEventListener("click", consultar);
btnLimparEl.addEventListener("click", limparTela);
btnExportExcelEl.addEventListener("click", exportarExcel);
btnExportTxtEl.addEventListener("click", exportarTxtCompleto);
btnExportResumoEl.addEventListener("click", exportarResumo);

cardsContainerEl.addEventListener("click", (event) => {
  const summaryRow = event.target.closest(".summary-row");
  if (!summaryRow) {
    return;
  }
  toggleRow(summaryRow.dataset.detailId, summaryRow);
});

cardsContainerEl.addEventListener("keydown", (event) => {
  if (event.key !== "Enter" && event.key !== " ") {
    return;
  }
  const summaryRow = event.target.closest(".summary-row");
  if (!summaryRow) {
    return;
  }
  event.preventDefault();
  toggleRow(summaryRow.dataset.detailId, summaryRow);
});

carregarStatusBase();
