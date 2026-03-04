// ===== DICIONÁRIO DE REGRAS PARA BASES (ESCALÁVEL) =====
// Para adicionar uma base nova, basta adicionar uma linha aqui. 
// flexivel: true permite que a base seja encontrada mesmo se vier com traço, espaço, etc.
const REGRAS_DE_BASES = [
  { baseOriginal: "GRU-SP",    condicao: (driver) => driver.startsWith("TRANFACIL"),  novaBase: "GRU-SP (TRANFACIL)", flexivel: false },
  { baseOriginal: "GRU 03 SP", condicao: (driver) => driver.includes("TRANFACIL"),    novaBase: "TRANFACIL (GRU 03 SP)", flexivel: true },
  { baseOriginal: "GRU 03 SP", condicao: (driver) => driver.includes("MEXPRESS") || driver.includes("M EXPRESS"), novaBase: "MEXPRESS (GRU 03 SP)", flexivel: true },
  { baseOriginal: "S-FREG-SP", condicao: (driver) => driver.startsWith("LUANA LINS"), novaBase: "S-FREG-SP (LUANA LINS)", flexivel: false },
  { baseOriginal: "S-FREG-SP", condicao: (driver) => driver.startsWith("AR EXPRESS"), novaBase: "AR EXPRESS (S-FREG-SP)", flexivel: false }
];

let globalTotals = { total: 0, entregue: 0, insucesso: 0, pendente: 0 };
let rankingBases = []; // Armazena dados para a aba de Ranking

// ===== TABS CONTROLLER =====
document.querySelectorAll('.tab-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    // Remove active
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.tab-content').forEach(c => c.classList.remove('active'));
    document.querySelectorAll('.tab-content').forEach(c => c.style.display = 'none');
    
    // Add active
    btn.classList.add('active');
    const target = document.getElementById(`tab-${btn.dataset.tab}`);
    target.classList.add('active');
    target.style.display = 'block';
  });
});

// ===== GRID CONTROL =====
const gridSelectorEl = document.getElementById("gridSelector");
if (gridSelectorEl) {
  gridSelectorEl.addEventListener("change", function () {
    const value = parseInt(this.value) || 2;
    const container = document.getElementById("dashboards-content");
    if (container) container.style.gridTemplateColumns = `repeat(${value}, 1fr)`;
  });
}

// ===== SEARCH FILTER =====
const searchInputEl = document.getElementById("searchInput");
if (searchInputEl) {
  searchInputEl.addEventListener("input", function () {
    const term = String(this.value || '').toLowerCase();
    const blocks = document.querySelectorAll(".dashboard-block");
    blocks.forEach(block => {
      const nameNode = block.querySelector(".base-name-value");
      const base = nameNode ? nameNode.textContent.toLowerCase() : '';
      block.style.display = base.includes(term) ? "" : "none";
    });
  });
}

// ===== FILE IMPORT & PROCESSING =====
const fileInputEl = document.getElementById('fileInput');
if (fileInputEl) {
  fileInputEl.addEventListener('change', async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;

    // Esconder Empty State
    document.getElementById('emptyState').style.display = 'none';

    const dashboardsContent = document.getElementById('dashboards-content');
    dashboardsContent.innerHTML = `<div class="card t-center" style="grid-column: 1 / -1; padding:40px;"> PROCESSANDO PLANILHAS...⏳ </div>`;

    globalTotals = { total: 0, entregue: 0, insucesso: 0, pendente: 0 };
    rankingBases = [];
    let allRows = [];

    // Lendo arquivos
    for (const file of files) {
      try {
        const buffer = await file.arrayBuffer();
        const workbook = XLSX.read(buffer, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet, { defval: null });
        if (Array.isArray(json)) allRows = allRows.concat(json);
      } catch (err) {
        console.error('Erro lendo arquivo', file.name, err);
      }
    }

    // ===== LÓGICA DE SEGMENTAÇÃO ESCALÁVEL =====
    const grouped = allRows.reduce((acc, row) => {
      let rawBase = (row['Base de entrega'] || 'BASE INDEFINIDA').toString().trim().toUpperCase();
      const driver = (row['Entregador'] || '').toString().trim().toUpperCase();
      let targetBase = rawBase;

      // Percorre o dicionário para ver se a base atual se encaixa em alguma regra
      for (const regra of REGRAS_DE_BASES) {
        let matchBase = regra.flexivel 
          ? rawBase.replace(/-/g, ' ').includes(regra.baseOriginal.replace(/-/g, ' ')) 
          : rawBase === regra.baseOriginal;

        if (matchBase && regra.condicao(driver)) {
          targetBase = regra.novaBase;
          break; // Achou a regra, aplica e para de procurar
        }
      }

      // Se entrar uma base nova que não está no dicionário, ela usa o rawBase normal!
      if (!acc[targetBase]) acc[targetBase] = [];
      acc[targetBase].push(row);
      return acc;
    }, {});

    dashboardsContent.innerHTML = '';

    // Renderizar Bases
    const sortedBases = Object.keys(grouped).sort();
    sortedBases.forEach(baseName => renderBaseDashboard(baseName, grouped[baseName]));

    updateGlobalSummary();
    renderGlobalChart();
    renderRankingTable();
    attachExpandHandlers();
    populateDownloadList();
  });
}

// ===== RENDER DASHBOARD (MONITORAMENTO) =====
function renderBaseDashboard(baseName, rows) {
  const totals = { total: 0, entregue: 0, insucesso: 0, pendente: 0 };
  const drivers = {};

  rows.forEach(r => {
    totals.total++;
    const driver = (r['Entregador'] || 'NÃO ATRIBUÍDO').toString().trim();

    if (!drivers[driver])
      drivers[driver] = { total: 0, entregue: 0, insucesso: 0, pendente: 0 };

    drivers[driver].total++;

    const temHorario = !!(r['Horário da entrega'] || '').toString().trim();
    const temInsucesso = !!(r['Motivos dos pacotes problemáticos'] || '').toString().trim();

    if (temHorario && !temInsucesso) {
      totals.entregue++;
      drivers[driver].entregue++;
    } else if (temInsucesso) {
      totals.insucesso++;
      drivers[driver].insucesso++;
    } else {
      totals.pendente++;
      drivers[driver].pendente++;
    }
  });

  globalTotals.total += totals.total;
  globalTotals.entregue += totals.entregue;
  globalTotals.insucesso += totals.insucesso;
  globalTotals.pendente += totals.pendente;

  const efficiency = totals.total ? ((totals.entregue / totals.total) * 100).toFixed(1) : '0.0';

  // Alimentar Array de Ranking
  rankingBases.push({ baseName, totals, efficiency: parseFloat(efficiency) });

  const safeId = `panel-${baseName.replace(/[^a-z0-9]/gi, '-').toLowerCase()}`;

  const driverRows = Object.entries(drivers)
    .sort((a, b) => b[1].total - a[1].total)
    .map(([name, d]) => {
      const pct = d.total ? ((d.entregue / d.total) * 100).toFixed(1) : '0.0';
      
      // Classificação do Motorista
      let classBadge = 'badge-bom';
      let classText = 'BOM';
      let statusClass = 'status-ok';

      if (pct < 80) { classBadge = 'badge-ruim'; classText = 'RUIM'; statusClass = 'status-bad'; }
      else if (pct < 90) { classBadge = 'badge-medio'; classText = 'MÉDIO'; statusClass = 'status-warn'; }

      return `<tr>
        <td>
          <div style="font-weight:700">${escapeHtml(name)}</div>
          <span class="badge ${classBadge}">${classText}</span>
        </td>
        <td class="t-center">${d.total}</td>
        <td class="t-center" style="color:#f59e0b; font-weight:700">${d.pendente}</td>
        <td class="t-center status-ok">${d.entregue}</td>
        <td class="t-center status-bad">${d.insucesso}</td>
        <td class="t-right">
          <span class="${statusClass}" style="font-size:16px;">${pct}%</span>
        </td>
      </tr>`;
    }).join('');

  const html = `
  <div class="card dashboard-block">
    <div id="${safeId}" class="capture-container">
      <div class="capture-header">
        <div>
          <div class="base-name-label muted">UNIDADE OPERACIONAL</div>
          <h2 class="base-name-value">${escapeHtml(baseName)}</h2>
        </div>
        <div class="base-meta t-right">
          <div class="report-date">${new Date().toLocaleDateString()} ${new Date().toLocaleTimeString()}</div>
          <div class="eficacia-pill">
            EFICÁCIA: <strong style="color:var(--red);margin-left:8px">${efficiency}%</strong>
          </div>
        </div>
      </div>

      <div class="kpi-grid">
        <div class="kpi-card kpi-highlight">
          <small>Pendente</small>
          <div class="kpi-value">${totals.pendente}</div>
        </div>
        <div class="kpi-card">
          <small>Entregue</small>
          <div class="kpi-value" style="color:var(--green)">${totals.entregue}</div>
        </div>
        <div class="kpi-card">
          <small>Insucesso</small>
          <div class="kpi-value">${totals.insucesso}</div>
        </div>
        <div class="kpi-card">
          <small>Total</small>
          <div class="kpi-value">${totals.total}</div>
        </div>
      </div>

      <div class="data-table-wrapper">
        <table>
          <thead>
            <tr>
              <th>Motorista</th>
              <th class="t-center">Carga</th>
              <th class="t-center">Pendente</th>
              <th class="t-center">Entregue</th>
              <th class="t-center">Insucesso</th>
              <th class="t-right">Eficácia</th>
            </tr>
          </thead>
          <tbody>${driverRows}</tbody>
        </table>
      </div>
    </div>

    <div class="action-area">
      <button class="btn-secondary" onclick="downloadReportPNG('${safeId}','${escapeJs(baseName)}')">📥 BAIXAR PNG</button>
      <button class="expand-btn" data-target="${safeId}">Expandir</button>
    </div>
  </div>`;

  document.getElementById('dashboards-content').insertAdjacentHTML('beforeend', html);
}

// ===== RENDER RANKING (PRODUTIVIDADE) =====
function renderRankingTable() {
  const tbody = document.getElementById('ranking-table-body');
  if (!tbody) return;
  
  // Ordenar do maior para o menor (Melhor eficácia)
  rankingBases.sort((a, b) => b.efficiency - a.efficiency);

  if(rankingBases.length === 0) {
    tbody.innerHTML = `<tr><td colspan="6" class="t-center muted">Importe planilhas para gerar o ranking.</td></tr>`;
    return;
  }

  tbody.innerHTML = rankingBases.map((b, index) => {
    // Medalhas para o top 3
    let position = index + 1;
    if(position === 1) position = '🥇 1º';
    else if(position === 2) position = '🥈 2º';
    else if(position === 3) position = '🥉 3º';
    else position = `${position}º`;

    const statusClass = b.efficiency >= 90 ? 'status-ok' : (b.efficiency >= 80 ? 'status-warn' : 'status-bad');

    return `<tr>
      <td class="t-center" style="font-weight:800; font-size:16px;">${position}</td>
      <td style="font-weight:700">${escapeHtml(b.baseName)}</td>
      <td class="t-center">${b.totals.total}</td>
      <td class="t-center status-ok">${b.totals.entregue}</td>
      <td class="t-center" style="color:var(--orange)">${b.totals.pendente}</td>
      <td class="t-right ${statusClass}" style="font-size:16px;">${b.efficiency.toFixed(1)}%</td>
    </tr>`;
  }).join('');
}


// ===== ATUALIZAR GRÁFICO E RESUMO GERAL =====
function updateGlobalSummary(){
  const el = document.getElementById("globalSummary");
  const eficiencia = globalTotals.total ? ((globalTotals.entregue/globalTotals.total)*100).toFixed(1) : "0.0";
  if (el) {
    el.innerHTML = `
      TOTAL GERAL: <strong>${globalTotals.total}</strong><br>
      ENTREGUE: <span style="color:#1f9d55; font-weight:700">${globalTotals.entregue}</span> | 
      INSUCESSO: <span style="color:var(--red); font-weight:700">${globalTotals.insucesso}</span> | 
      PENDENTE: <span style="color:var(--orange); font-weight:700">${globalTotals.pendente}</span><br>
      EFICÁCIA: <strong style="font-size:16px;">${eficiencia}%</strong>
    `;
  }
}

let globalChartInstance = null;
function renderGlobalChart() {
  const ctx = document.getElementById('globalChart');
  if (!ctx || typeof Chart === 'undefined') return;

  const data = {
    labels: ['Entregue', 'Insucesso', 'Pendente'],
    datasets: [{
      data: [globalTotals.entregue, globalTotals.insucesso, globalTotals.pendente],
      backgroundColor: ['#1f9d55', '#e30613', '#f59e0b']
    }]
  };

  if (globalChartInstance) {
    globalChartInstance.data = data;
    globalChartInstance.update();
    return;
  }

  globalChartInstance = new Chart(ctx.getContext('2d'), {
    type: 'doughnut',
    data,
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      cutout: '70%'
    }
  });
}

// ===== UTILITÁRIOS E DOWNLOADS =====
function populateDownloadList() {
  const container = document.getElementById('downloadItems');
  if (!container) return;
  container.innerHTML = '';
  const panels = document.querySelectorAll('.capture-container');
  panels.forEach(p => {
    const id = p.id;
    const base = (p.querySelector('.base-name-value') || { textContent: '' }).textContent.trim();
    const label = document.createElement('label');
    label.innerHTML = `<input type="checkbox" class="download-item" value="${id}"> ${escapeHtml(base)}`;
    container.appendChild(label);
  });

  const selectAll = document.getElementById('selectAllDownloads');
  if (selectAll) {
    selectAll.checked = false;
    selectAll.onchange = () => {
      document.querySelectorAll('.download-item').forEach(cb => cb.checked = selectAll.checked);
    };
  }

  const toggle = document.getElementById('downloadToggle');
  const list = document.getElementById('downloadList');
  if (toggle && list) {
    toggle.onclick = () => list.style.display = (list.style.display === 'none') ? 'block' : 'none';
  }

  const dlBtn = document.getElementById('downloadSelected');
  if (dlBtn) dlBtn.onclick = downloadSelectedImages;
}

async function downloadSelectedImages() {
  const checked = Array.from(document.querySelectorAll('.download-item:checked')).map(i => i.value);
  if (!checked.length) return alert('Selecione ao menos uma base.');

  // Coloca cursor em modo loading
  document.body.style.cursor = 'wait';

  for (const id of checked) {
    const el = document.getElementById(id);
    if (!el) continue;
    
    // Força a tabela a expandir para a foto sair inteira
    const wrapper = el.querySelector('.data-table-wrapper');
    if(wrapper) {
      wrapper.classList.remove('collapsed');
      wrapper.style.maxHeight = 'none'; 
    }

    await html2canvas(el, { scale: 2, backgroundColor: '#f4f6f9' }).then(canvas => {
      const link = document.createElement('a');
      const baseName = (el.querySelector('.base-name-value') || { textContent: id }).textContent.trim();
      link.download = `Operacional_${sanitizeFilename(baseName)}.png`;
      link.href = canvas.toDataURL('image/png');
      link.click();
    }).catch(err => console.error('Erro gerando imagem', id, err));
    
    // Devolve o estilo da tabela
    if(wrapper) wrapper.style.maxHeight = ''; 
    await new Promise(r => setTimeout(r, 300));
  }
  
  document.body.style.cursor = 'default';
}

function downloadReportPNG(elementId, baseName) {
  const el = document.getElementById(elementId);
  if (!el) return;

  const wrapper = el.querySelector('.data-table-wrapper');
  if(wrapper) {
    wrapper.classList.remove('collapsed');
    wrapper.style.maxHeight = 'none'; 
  }

  html2canvas(el, { scale: 2, backgroundColor: '#f4f6f9' }).then(canvas => {
    const link = document.createElement('a');
    link.download = `Operacional_${sanitizeFilename(baseName)}.png`;
    link.href = canvas.toDataURL('image/png');
    link.click();
    if(wrapper) wrapper.style.maxHeight = ''; 
  });
}

function escapeHtml(str) { return String(str || '').replace(/[&<>"']/g, s => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[s])); }
function escapeJs(str) { return String(str || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/\r?\n/g, ' '); }
function sanitizeFilename(name) { return String(name || 'base').replace(/[^a-z0-9_\-]/gi, '_'); }

function attachExpandHandlers() {
  const buttons = document.querySelectorAll('.expand-btn');
  buttons.forEach(btn => {
    const targetId = btn.getAttribute('data-target');
    const container = document.getElementById(targetId);
    if (!container) return;
    const tableWrapper = container.querySelector('.data-table-wrapper');
    if (!tableWrapper) return;

    btn.onclick = () => {
      const isCollapsed = tableWrapper.classList.toggle('collapsed');
      btn.textContent = isCollapsed ? 'Expandir' : 'Recolher';
    };
  });
}

document.addEventListener('DOMContentLoaded', attachExpandHandlers);

