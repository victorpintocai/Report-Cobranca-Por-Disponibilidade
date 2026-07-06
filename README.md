<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard — Cobrança por Disponibilidade</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2"></script>
<script src="https://cdn.jsdelivr.net/npm/xlsx/dist/xlsx.full.min.js"></script>
<style>
  *, *::before, *::after { margin: 0; padding: 0; box-sizing: border-box; }
  body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: #eef2f7; color: #1a2e4a; padding: 20px; }

  .header {
    background: linear-gradient(135deg, #0b3060 0%, #1565c0 100%);
    color: #fff; padding: 18px 26px; border-radius: 12px; margin-bottom: 16px;
    display: flex; justify-content: space-between; align-items: center;
    box-shadow: 0 4px 18px rgba(11,48,96,.22);
  }
  .header h1 { font-size: 1.2rem; font-weight: 700; }
  .header span { font-size: 0.78rem; opacity: .78; margin-top: 4px; display: block; }
  .hbadge {
    background: rgba(255,255,255,.14); border: 1px solid rgba(255,255,255,.28);
    padding: 6px 14px; border-radius: 20px; font-size: 0.74rem; font-weight: 600; white-space: nowrap;
  }

  /* IMPORT BANNER */
  .import-bar {
    background: #fff; border: 1.5px dashed #90caf9; border-radius: 10px;
    padding: 14px 20px; margin-bottom: 16px; display: flex; align-items: center; gap: 14px; flex-wrap: wrap;
  }
  .import-bar label { font-size: .75rem; font-weight: 700; color: #1565c0; cursor: pointer; }
  .import-bar input[type=file] { display: none; }
  .import-btn {
    padding: 7px 18px; background: #1565c0; color: #fff; border: none;
    border-radius: 7px; font-size: .74rem; font-weight: 700; cursor: pointer; transition: background .15s;
  }
  .import-btn:hover { background: #0b3060; }
  .import-status { font-size: .72rem; color: #43a047; font-weight: 600; }
  .import-hint { font-size: .68rem; color: #8a9bb0; margin-left: auto; }

  .nav-tabs { display: flex; gap: 8px; margin-bottom: 20px; flex-wrap: wrap; }
  .tab-btn {
    padding: 9px 14px; border-radius: 8px; border: 2px solid transparent;
    background: #fff; color: #5a7184; font-size: .75rem; font-weight: 700;
    cursor: pointer; text-transform: uppercase; letter-spacing: .5px;
    box-shadow: 0 2px 6px rgba(0,0,0,.06); transition: all .18s ease;
    display: flex; align-items: center; gap: 7px;
  }
  .tab-btn:hover { background: #f0f5ff; border-color: #90caf9; color: #1565c0; }
  .tab-btn.active { background: #1565c0; color: #fff; border-color: #1565c0; box-shadow: 0 4px 12px rgba(21,101,192,.28); }

  .panel { display: none; }
  .panel.active { display: block; }

  .section-label {
    font-size: 0.68rem; font-weight: 700; text-transform: uppercase; letter-spacing: 1px;
    color: #1565c0; border-left: 3px solid #1565c0; padding-left: 8px; margin-bottom: 14px;
  }

  .grid-4   { display: grid; grid-template-columns: repeat(4,1fr); gap: 14px; margin-bottom: 18px; }
  .grid-3   { display: grid; grid-template-columns: repeat(3,1fr); gap: 14px; margin-bottom: 18px; }
  .grid-2-1 { display: grid; grid-template-columns: 1.5fr 1fr; gap: 14px; margin-bottom: 18px; }
  .grid-2   { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; margin-bottom: 18px; }

  .kpi {
    background: #fff; border-radius: 10px; padding: 18px 16px 14px;
    box-shadow: 0 2px 8px rgba(0,0,0,.07); border-top: 4px solid #1565c0;
    position: relative; overflow: hidden;
  }
  .kpi.green  { border-top-color: #00897b; }
  .kpi.red    { border-top-color: #e53935; }
  .kpi.brown  { border-top-color: #6d4c41; }
  .kpi.orange { border-top-color: #f57c00; }
  .kpi.purple { border-top-color: #6a1b9a; }
  .kpi.teal   { border-top-color: #00838f; }
  .kpi::after {
    content:''; position:absolute; top:-18px; right:-18px;
    width:70px; height:70px; background:rgba(21,101,192,.05); border-radius:50%;
  }
  .kpi-lbl { font-size:.68rem; font-weight:700; text-transform:uppercase; letter-spacing:.7px; color:#6b7c93; margin-bottom:8px; }
  .kpi-val { font-size:1.9rem; font-weight:800; color:#0b3060; line-height:1; margin-bottom:6px; }
  .kpi.green .kpi-val  { color:#00897b; }
  .kpi.red   .kpi-val  { color:#e53935; }
  .kpi.brown .kpi-val  { color:#6d4c41; }
  .kpi.orange .kpi-val { color:#f57c00; }
  .kpi.purple .kpi-val { color:#6a1b9a; }
  .kpi.teal  .kpi-val  { color:#00838f; }
  .kpi-sub { font-size:.72rem; color:#6b7c93; line-height:1.45; }
  .kpi-sub strong { color:#1a2e4a; }

  .pill { display:inline-block; font-size:.65rem; font-weight:700; padding:2px 8px; border-radius:10px; margin-top:6px; }
  .pill-green  { background:#e8f5e9; color:#2e7d32; border:1px solid #a5d6a7; }
  .pill-orange { background:#fff3e0; color:#e65100; border:1px solid #ffcc80; }

  .chart-card { background:#fff; border-radius:10px; padding:20px; box-shadow:0 2px 8px rgba(0,0,0,.07); }
  .chart-card h3 { font-size:.76rem; font-weight:700; text-transform:uppercase; letter-spacing:.6px; color:#0b3060; margin-bottom:3px; }
  .chart-card p  { font-size:.68rem; color:#8a9bb0; margin-bottom:14px; }
  .chart-wrap { position:relative; }

  .inad-wrap { display:flex; gap:20px; align-items:center; margin-top:8px; }
  .inad-donut { position:relative; width:160px; height:160px; flex-shrink:0; }
  .inad-legend { flex:1; }
  .inad-row { display:flex; align-items:center; gap:10px; margin-bottom:10px; }
  .inad-dot { width:12px; height:12px; border-radius:50%; flex-shrink:0; }
  .inad-info label { font-size:.68rem; color:#6b7c93; display:block; }
  .inad-info strong { font-size:.9rem; font-weight:800; }
  .inad-info span { font-size:.72rem; }

  .table-card { background:#fff; border-radius:10px; padding:20px; box-shadow:0 2px 8px rgba(0,0,0,.07); margin-bottom:18px; }
  .table-card h3 { font-size:.76rem; font-weight:700; text-transform:uppercase; letter-spacing:.6px; color:#0b3060; margin-bottom:3px; }
  .table-card p  { font-size:.68rem; color:#8a9bb0; margin-bottom:14px; }

  table { width:100%; border-collapse:collapse; font-size:.74rem; }
  thead tr { background:#0b3060; color:#fff; }
  thead th { padding:9px 11px; text-align:left; font-size:.67rem; text-transform:uppercase; letter-spacing:.4px; font-weight:600; cursor:pointer; user-select:none; }
  thead th:hover { background:#1a4a8a; }
  .sort-icon { opacity:.5; margin-left:4px; font-size:.6rem; }
  tbody tr { border-bottom:1px solid #edf2f7; transition:background .12s; }
  tbody tr:hover { background:#f5f9ff; }
  tbody td { padding:8px 11px; color:#2d3f52; }

  .badge { display:inline-block; padding:2px 8px; border-radius:10px; font-size:.64rem; font-weight:700; }
  .b-dilacao   { background:#e3f2fd; color:#0d47a1; }
  .b-bloqueio  { background:#fce4ec; color:#c62828; }
  .b-operac    { background:#fff8e1; color:#f57f17; }
  .b-cadastral { background:#f3e5f5; color:#6a1b9a; }
  .b-ok        { background:#e8f5e9; color:#2e7d32; }
  .b-pago      { background:#e8f5e9; color:#2e7d32; }
  .b-parcial   { background:#fff3e0; color:#e65100; }
  .indef       { color:#b0bec5; font-style:italic; }

  .chips { display:flex; flex-wrap:wrap; gap:8px; margin-top:14px; }
  .chip { font-size:.7rem; font-weight:700; padding:5px 10px; border-radius:6px; }
  .chip-green  { background:#e8f5e9; color:#2e7d32; border:1px solid #a5d6a7; }
  .chip-red    { background:#ffebee; color:#c62828; border:1px solid #ef9a9a; }
  .chip-orange { background:#fff3e0; color:#e65100; border:1px solid #ffcc80; }

  .footer { font-size:.64rem; color:#9aafc4; text-align:right; padding-top:8px; border-top:1px solid #dde7f2; margin-top:10px; }

  .d-legend { margin-top:12px; display:flex; flex-direction:column; gap:5px; }
  .d-item   { display:flex; align-items:center; gap:8px; font-size:.68rem; color:#3d5166; }
  .d-dot    { width:9px; height:9px; border-radius:50%; flex-shrink:0; }

  .soma-card {
    background: linear-gradient(135deg, #0b3060 0%, #1976d2 100%);
    border-radius:10px; padding:20px 22px; color:#fff; box-shadow:0 4px 14px rgba(11,48,96,.2);
  }
  .soma-card .sk { font-size:.68rem; font-weight:700; text-transform:uppercase; letter-spacing:.7px; opacity:.75; margin-bottom:6px; }
  .soma-card .sv { font-size:1.6rem; font-weight:800; }
  .soma-card .ss { font-size:.72rem; opacity:.8; margin-top:5px; }

  .filter-row { display:flex; gap:8px; flex-wrap:wrap; margin-bottom:14px; }
  .filter-btn { padding:5px 12px; border-radius:6px; border:1px solid #d0dce8; background:#fff; font-size:.7rem; font-weight:700; cursor:pointer; transition:all .15s; color:#5a7184; }
  .filter-btn:hover { border-color:#1565c0; color:#1565c0; }
  .filter-btn.active-filter { background:#1565c0; color:#fff; border-color:#1565c0; }

  .search-box { display:flex; align-items:center; gap:10px; margin-bottom:14px; }
  .search-box input, .search-box select { padding:7px 12px; border:1px solid #d0dce8; border-radius:7px; font-size:.75rem; outline:none; }
  .search-box input { width:220px; }
  .search-box select { min-width:300px; }
  .search-box input:focus, .search-box select:focus { border-color:#1565c0; }
  .search-box label { font-size:.72rem; color:#6b7c93; }

  .pb-wrap { margin-top:10px; }
  .pb-label { display:flex; justify-content:space-between; font-size:.68rem; color:#6b7c93; margin-bottom:4px; }
  .pb-track { background:#eef2f7; border-radius:6px; height:10px; overflow:hidden; }
  .pb-fill  { height:100%; border-radius:6px; }

  .detail-grid { display:grid; grid-template-columns:1.2fr 1.8fr; gap:14px; }

  /* REF FILTER */
  .ref-filter {
    display: flex; align-items: center; gap: 8px; margin-bottom: 16px; flex-wrap: wrap;
  }
  .ref-filter span { font-size: .72rem; font-weight: 700; color: #6b7c93; }
  .ref-btn {
    padding: 6px 16px; border-radius: 20px; border: 2px solid #d0dce8;
    background: #fff; color: #5a7184; font-size: .74rem; font-weight: 700;
    cursor: pointer; transition: all .15s;
  }
  .ref-btn:hover { border-color: #1565c0; color: #1565c0; }
  .ref-btn.active-ref { background: #1565c0; color: #fff; border-color: #1565c0; box-shadow: 0 2px 8px rgba(21,101,192,.22); }
  .ref-btn.ref-05 { }
  .ref-btn.ref-05.active-ref { background: #f57c00; border-color: #f57c00; box-shadow: 0 2px 8px rgba(245,124,0,.22); }
  .ref-btn.ref-cons.active-ref { background: #0b3060; border-color: #0b3060; }

  /* FILTRO DE REFERÊNCIA */
  .ref-filter-bar {
    display: flex; align-items: center; gap: 10px; flex-wrap: wrap;
    background: #fff; border-radius: 10px; padding: 12px 18px;
    margin-bottom: 16px; box-shadow: 0 2px 8px rgba(0,0,0,.06);
    border-left: 4px solid #1565c0;
  }
  .ref-filter-bar label { font-size: .72rem; font-weight: 700; color: #5a7184; white-space: nowrap; }
  .ref-btn {
    padding: 6px 14px; border-radius: 20px; border: 2px solid #d0dce8;
    background: #fff; color: #5a7184; font-size: .72rem; font-weight: 700;
    cursor: pointer; transition: all .15s; white-space: nowrap;
  }
  .ref-btn:hover { border-color: #1565c0; color: #1565c0; background: #f0f5ff; }
  .ref-btn.ref-active { background: #1565c0; color: #fff; border-color: #1565c0;
    box-shadow: 0 3px 10px rgba(21,101,192,.25); }

  @media(max-width:900px){
    .grid-4,.grid-3 { grid-template-columns:repeat(2,1fr); }
    .grid-2-1,.grid-2,.detail-grid { grid-template-columns:1fr; }
    .tab-btn { font-size:.68rem; padding:7px 10px; }
  }
</style>
</head>
<body>

<div class="header">
  <div>
    <h1>Cobrança por Disponibilidade — Dashboard Gerencial</h1>
    <span id="headerSubtitle">Referências 04/2026, 05/2026 consolidado | 06/2026 · em andamento</span>
  </div>
  <div class="hbadge" id="headerDate">Atualizado: 09 de Junho de 2026</div>
</div>

<!-- BARRA DE IMPORTAÇÃO -->
<div class="import-bar">
  <span style="font-size:.8rem;font-weight:700;color:#0b3060;">🔄 Atualizar dados:</span>
  <label for="xlsxInput" class="import-btn">📂 Selecionar planilha (.xlsx)</label>
  <input type="file" id="xlsxInput" accept=".xlsx,.xlsm" onchange="importarPlanilha(this)">
  <span class="import-status" id="importStatus"></span>
  <span class="import-hint">Aba utilizada: <strong>base consolidada</strong> · colunas conforme Report 5</span>
</div>

<div class="nav-tabs" id="navTabs">
  <button class="tab-btn active" onclick="showPanel('pa',this)">📊 Resultados Gerais</button>
  <button class="tab-btn"        onclick="showPanel('pb',this)">🎯 Orçado × Realizado</button>
  <button class="tab-btn"        onclick="showPanel('pc',this)">⚠️ Inadimplência</button>
  <!-- abas de ref injetadas dinamicamente pelo JS -->
  <button class="tab-btn"        onclick="showPanel('pe',this)">📋 Consolidado</button>
  <button class="tab-btn"        onclick="showPanel('pf',this)">🔍 Sem Faturamento</button>
  <button class="tab-btn"        onclick="showPanel('pg',this)">🧾 Busca por Cliente</button>
</div>

<!-- container dinâmico para painéis de ref (injetado pelo JS) -->
<div id="refPanelsContainer"></div>

<!-- PAINEL A -->
<div id="pa" class="panel active">
  <div class="ref-filter-bar" id="refFilterA"><label>📅 Referência:</label></div>
  <div class="section-label" id="paLabel">A — Resultados Gerais</div>
  <div class="grid-4" id="kpiGrid"></div>
  <div class="grid-2" style="margin-bottom:18px;">
    <div class="chart-card">
      <h3>Economias — Orçado × Realizado</h3>
      <p id="paEconSubtitle">Comparativo de unidades</p>
      <div class="chart-wrap" style="height:200px;"><canvas id="cEconComp"></canvas></div>
    </div>
    <div class="chart-card">
      <h3>Faturamento (R$) — Orçado × Realizado</h3>
      <p id="paFatSubtitle">Comparativo financeiro</p>
      <div class="chart-wrap" style="height:200px;"><canvas id="cFatComp"></canvas></div>
    </div>
  </div>
  <div class="chart-card" id="pbVisao"></div>
</div>

<!-- PAINEL B -->
<div id="pb" class="panel">
  <div class="ref-filter-bar" id="refFilterB"><label>📅 Referência:</label></div>
  <div class="section-label" id="pbLabel">B — Orçado × Realizado</div>
  <div class="grid-2">
    <div class="chart-card">
      <h3>Economias — Orçado × Realizado</h3>
      <p id="pbEconSubtitle">Unidades</p>
      <div class="chart-wrap" style="height:230px;"><canvas id="cEconBar"></canvas></div>
      <div class="chips" id="chipsEcon"></div>
    </div>
    <div class="chart-card">
      <h3>Faturamento (R$) — Orçado × Realizado</h3>
      <p id="pbFatSubtitle">Valores</p>
      <div class="chart-wrap" style="height:230px;"><canvas id="cFatBar"></canvas></div>
      <div class="chips" id="chipsFat"></div>
    </div>
  </div>
</div>

<!-- PAINEL C -->
<div id="pc" class="panel">
  <div class="ref-filter-bar" id="refFilterC"><label>📅 Referência:</label></div>
  <div class="section-label" id="pcLabel">C — Inadimplência</div>
  <div class="grid-2-1">
    <div class="chart-card">
      <h3 id="pcH3">Situação de Pagamentos</h3>
      <p id="pcSubtitle">Base: faturamento total</p>
      <div class="inad-wrap">
        <div class="inad-donut"><canvas id="cInadDonut"></canvas></div>
        <div class="inad-legend" id="inadLegend"></div>
      </div>
    </div>
    <div class="chart-card">
      <h3>Clientes com Pagamento Registrado</h3>
      <p id="pcPgtoSub">—</p>
      <table>
        <thead><tr><th>Cliente</th><th>Faturado</th><th>Pago</th><th>Status</th></tr></thead>
        <tbody id="tBodyPgto"></tbody>
      </table>
      <div style="margin-top:12px;padding:8px 10px;background:#f5f9ff;border-radius:6px;font-size:.68rem;color:#5a7184;" id="pcPgtoNote">
        Demais clientes sem registro de pagamento.
      </div>
    </div>
  </div>
</div>

<!-- PAINEL E -->
<div id="pe" class="panel">
  <div class="section-label" id="peLabel">E — Consolidado</div>
  <div class="grid-3" style="margin-bottom:18px;" id="peTop"></div>
  <div id="peBottom"></div>
</div>

<!-- PAINEL F -->
<div id="pf" class="panel">
  <div class="ref-filter-bar" id="refFilterF"><label>📅 Referência:</label></div>
  <div class="section-label" id="pfLabel">F — Clientes sem Faturamento</div>
  <div class="grid-2-1">
    <div class="chart-card">
      <h3>Motivos — Clientes sem Faturamento</h3>
      <p id="pfSubtitle">clientes · economias pendentes</p>
      <div class="chart-wrap" style="height:210px;"><canvas id="cMotivoDonut"></canvas></div>
      <div class="d-legend" id="pfLegend"></div>
    </div>
    <div class="chart-card">
      <h3>Expectativa de Receita Represada por Motivo</h3>
      <p id="pfSubtitle2">Total represado</p>
      <div class="chart-wrap" style="height:210px;"><canvas id="cRepresBar"></canvas></div>
    </div>
  </div>

  <div class="table-card">
    <h3>Detalhamento — Clientes sem Faturamento Ref. 04/2026</h3>
    <p>Clique no cabeçalho para ordenar · use os filtros abaixo</p>
    <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;margin-bottom:12px;">
      <div class="filter-row">
        <button class="filter-btn active-filter" onclick="filterTable('todos',this)">Todos</button>
        <button class="filter-btn" onclick="filterTable('dilacao',this)">Dilação</button>
        <button class="filter-btn" onclick="filterTable('bloqueio',this)">Bloqueio</button>
        <button class="filter-btn" onclick="filterTable('operac',this)">Operacional</button>
        <button class="filter-btn" onclick="filterTable('cadastral',this)">Cadastral</button>
        <button class="filter-btn" onclick="filterTable('aguarda',this)">Aguarda Fat.</button>
      </div>
      <div class="search-box">
        <label>Buscar:</label>
        <input type="text" id="searchInput" placeholder="Nome do cliente..." oninput="searchTable()">
      </div>
    </div>
    <table>
      <thead>
        <tr>
          <th onclick="sortTable(0)"># <span class="sort-icon">⇅</span></th>
          <th onclick="sortTable(1)">Cliente <span class="sort-icon">⇅</span></th>
          <th onclick="sortTable(2)">Economias <span class="sort-icon">⇅</span></th>
          <th onclick="sortTable(3)">Expectativa (R$) <span class="sort-icon">⇅</span></th>
          <th>Motivo / Situação</th>
          <th>OBS</th>
        </tr>
      </thead>
      <tbody id="tBody"></tbody>
    </table>
    <div class="footer">Fonte: Planilha de Cobrança por Disponibilidade · Ref. 04/2026</div>
  </div>
</div>

<!-- PAINEL G -->
<div id="pg" class="panel">
  <div class="section-label">G — Busca por Cliente</div>
  <div class="chart-card" style="margin-bottom:14px;">
    <div class="search-box" style="margin-bottom:0;">
      <label>Selecione o cliente:</label>
      <select id="clienteSelect" onchange="atualizarCliente()">
        <option value="">-- Escolha um cliente --</option>
      </select>
    </div>
  </div>
  <div id="clienteEmptyMsg" style="padding:30px;text-align:center;color:#8a9bb0;font-size:.8rem;">
    Selecione um cliente acima para visualizar os detalhes.
  </div>
  <div id="clienteDetalhe" style="display:none;">
    <div class="grid-4" style="margin-bottom:14px;">
      <div class="kpi">
        <div class="kpi-lbl">Econ. Totais</div>
        <div class="kpi-val" style="font-size:1.3rem;" id="dEconOrcKpi">–</div>
        <div class="kpi-sub">Expectativa:<br><strong id="dOrcado">–</strong></div>
      </div>
      <div class="kpi green">
        <div class="kpi-lbl">Econ. Faturadas 04</div>
        <div class="kpi-val" style="font-size:1.3rem;" id="dEconRealKpi">–</div>
        <div class="kpi-sub">Fat. realizado:<br><strong id="dRealizado">–</strong></div>
      </div>
      <div class="kpi teal">
        <div class="kpi-lbl">Valor Pago 04</div>
        <div class="kpi-val" style="font-size:1.3rem;color:#00838f;" id="dPago">–</div>
      </div>
      <div class="kpi red">
        <div class="kpi-lbl">Em Aberto 04</div>
        <div class="kpi-val" style="font-size:1.3rem;" id="dAberto">–</div>
      </div>
    </div>
    <div class="detail-grid">
      <div class="chart-card">
        <h3 id="dNome">Cliente</h3>
        <p id="dStatus">–</p>
        <table style="margin-top:8px;">
          <tbody>
            <tr><td style="color:#6b7c93;font-size:.68rem;padding:5px 8px;">Economias totais</td>     <td style="font-weight:700;padding:5px 8px;" id="dEconOrc">–</td></tr>
            <tr><td style="color:#6b7c93;font-size:.68rem;padding:5px 8px;">Econ. faturadas 04</td>  <td style="font-weight:700;padding:5px 8px;" id="dEconReal">–</td></tr>
            <tr><td style="color:#6b7c93;font-size:.68rem;padding:5px 8px;">Expectativa (R$)</td>    <td style="font-weight:700;padding:5px 8px;" id="dFatOrc">–</td></tr>
            <tr><td style="color:#6b7c93;font-size:.68rem;padding:5px 8px;">Fat. realizado 04/26</td><td style="font-weight:700;padding:5px 8px;" id="dFatReal">–</td></tr>
            <tr><td style="color:#6b7c93;font-size:.68rem;padding:5px 8px;">Fat. realizado 05/26</td><td style="font-weight:700;padding:5px 8px;" id="dFatReal05">–</td></tr>
            <tr><td style="color:#6b7c93;font-size:.68rem;padding:5px 8px;">Inadimplência 04</td>    <td style="font-weight:700;padding:5px 8px;" id="dInadPct">–</td></tr>
            <tr><td style="color:#6b7c93;font-size:.68rem;padding:5px 8px;">Situação</td>            <td style="font-weight:700;padding:5px 8px;" id="dMotivo">–</td></tr>
            <tr><td style="color:#6b7c93;font-size:.68rem;padding:5px 8px;">Obs</td>                 <td style="font-weight:700;padding:5px 8px;" id="dDilacao">–</td></tr>
          </tbody>
        </table>
      </div>
      <div class="chart-card">
        <h3>Faturamento 04 × 05/2026 (R$)</h3>
        <p>Comparativo por referência</p>
        <div class="chart-wrap" style="height:230px;"><canvas id="cClienteBar"></canvas></div>
      </div>
    </div>
  </div>
</div>

<script>
Chart.register(ChartDataLabels);
Chart.defaults.font.family = "'Segoe UI', Tahoma, Geneva, Verdana, sans-serif";
Chart.defaults.color = '#5a7184';

const CB='#1565c0', CG='#00897b', CR='#e53935', CO='#ffa726';
const brl  = v => 'R$ '+v.toLocaleString('pt-BR',{minimumFractionDigits:2});
const brl0 = v => 'R$ '+v.toLocaleString('pt-BR',{maximumFractionDigits:0});
const num  = v => v.toLocaleString('pt-BR');
const pct  = (v,t) => (v/t*100).toFixed(1)+'%';

function dlMoney(rot){ return { anchor:'end', align:'end', color:'#0b3060', font:{size:9,weight:'700'}, rotation:rot||0, formatter:v=>v>0?brl0(v):'' }; }
function dlNum(rot)  { return { anchor:'end', align:'end', color:'#0b3060', font:{size:9,weight:'700'}, rotation:rot||0, formatter:v=>v>0?num(v):'' }; }
function dlPctFn(total){ return { color:'#fff', font:{size:9,weight:'700'}, display:ctx=>ctx.raw/total>0.04, formatter:v=>pct(v,total) }; }
function dlNone(){ return {display:false}; }

/* ══ DADOS CARREGADOS DA PLANILHA ══ */
/* quantEcon = ligações nessa linha (col 2: QUANT. ECONOMIAS)
   totalEcon = total de economias do cliente (col 28: TOTAL ECONOMIAS)
   fat04/pgto04 = faturamento e pagamento ref 04/2026
   fat05/pgto05 = faturamento e pagamento ref 05/2026 */
let CLIENTES = [{"nome": "CONDOMINIO EDIFICIO SILVEIRA", "quantEcon": 70, "totalEcon": 70, "fatOrc": 3979.78, "econOrc": 70, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 4352.18, "pgto": 0.0, "ligacoes": 70, "econ": 70}, {"label": "05/2026", "fat": 4048.22, "pgto": 0.0, "ligacoes": 70, "econ": 70}], "fat04": 4352.18, "pgto04": 0.0, "fat05": 4048.22, "pgto05": 0.0}, {"nome": "CONDOMINIO DO ED CAROLINA", "quantEcon": 55, "totalEcon": 55, "fatOrc": 3126.97, "econOrc": 55, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 8598.82, "pgto": 0.0, "ligacoes": 55, "econ": 55}, {"label": "05/2026", "fat": 8000.89, "pgto": 8000.89, "ligacoes": 55, "econ": 55}], "fat04": 8598.82, "pgto04": 0.0, "fat05": 8000.89, "pgto05": 8000.89}, {"nome": "CONDOMINIO DO EDIFICIO DOM CASMURRO", "quantEcon": 0, "totalEcon": 5, "fatOrc": 454.82, "econOrc": 0, "situacao04": "CLIENTE NÃO POSSUI CNPJ PARA EMISSÃO, EM TENTATIVA DE COLETAR O CNPJ EM CAMPO", "motivo": "cadastral", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO EDIFICIO PROF ESTEVES", "quantEcon": 36, "totalEcon": 36, "fatOrc": 2046.74, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 2259.21, "pgto": 2259.21, "ligacoes": 36, "econ": 36}, {"label": "05/2026", "fat": 2103.31, "pgto": 0.0, "ligacoes": 36, "econ": 36}], "fat04": 2259.21, "pgto04": 2259.21, "fat05": 2103.31, "pgto05": 0.0}, {"nome": "CONDOMINIO VILLA MOLICA", "quantEcon": 6, "totalEcon": 6, "fatOrc": 341.12, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 759.44, "pgto": 759.44, "ligacoes": 6, "econ": 6}, {"label": "05/2026", "fat": 709.28, "pgto": 709.28, "ligacoes": 6, "econ": 6}], "fat04": 759.44, "pgto04": 759.44, "fat05": 709.28, "pgto05": 709.28}, {"nome": "CONDOMÍNIO PARQUE RES.MAJOR KOELLER", "quantEcon": 140, "totalEcon": 140, "fatOrc": 7959.56, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 8658.73, "pgto": 0.0, "ligacoes": 140, "econ": 140}, {"label": "05/2026", "fat": 8052.45, "pgto": 0.0, "ligacoes": 140, "econ": 140}], "fat04": 8658.73, "pgto04": 0.0, "fat05": 8052.45, "pgto05": 0.0}, {"nome": "CONDOMINIO PEDRO JOSE VOGEL", "quantEcon": 9, "totalEcon": 9, "fatOrc": 511.69, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 44.0, "pgto": 44.0, "ligacoes": 9, "econ": 9}, {"label": "05/2026", "fat": 559.73, "pgto": 0.0, "ligacoes": 9, "econ": 9}], "fat04": 44.0, "pgto04": 44.0, "fat05": 559.73, "pgto05": 0.0}, {"nome": "CONDOMINIO EDIFICIO UNIDOS", "quantEcon": 73, "totalEcon": 73, "fatOrc": 5685.0, "econOrc": 73, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 5079.13, "pgto": 0.0, "ligacoes": 73, "econ": 73}, {"label": "05/2026", "fat": 5766.14, "pgto": 0.0, "ligacoes": 73, "econ": 73}], "fat04": 5079.13, "pgto04": 0.0, "fat05": 5766.14, "pgto05": 0.0}, {"nome": "CONDOMINIO EDIFICIO STEFAN ZWEIG", "quantEcon": 87, "totalEcon": 87, "fatOrc": 5457.88, "econOrc": 87, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "aguarda", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 10846.32, "pgto": 0.0, "ligacoes": 87, "econ": 87}], "fat04": 0.0, "pgto04": 0.0, "fat05": 10846.32, "pgto05": 0.0}, {"nome": "CONDOMINIO DO EDIFICIO PORTUGAL", "quantEcon": 32, "totalEcon": 32, "fatOrc": 1819.33, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 2013.45, "pgto": 2013.45, "ligacoes": 32, "econ": 32}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 2013.45, "pgto04": 2013.45, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO EDIFICIO BLUMENAU", "quantEcon": 24, "totalEcon": 24, "fatOrc": 1364.5, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 1521.09, "pgto": 0.0, "ligacoes": 24, "econ": 24}, {"label": "05/2026", "fat": 1416.87, "pgto": 0.0, "ligacoes": 24, "econ": 24}], "fat04": 1521.09, "pgto04": 0.0, "fat05": 1416.87, "pgto05": 0.0}, {"nome": "CONDOMINIO PARQUE RESIDENCIAL VITORIA", "quantEcon": 16, "totalEcon": 16, "fatOrc": 909.66, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 1028.72, "pgto": 0.0, "ligacoes": 16, "econ": 16}, {"label": "05/2026", "fat": 959.25, "pgto": 0.0, "ligacoes": 16, "econ": 16}], "fat04": 1028.72, "pgto04": 0.0, "fat05": 959.25, "pgto05": 0.0}, {"nome": "CONDOMINIO PARQUE RES. BERNARDO PROENCA", "quantEcon": 240, "totalEcon": 240, "fatOrc": 13644.96, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 14812.11, "pgto": 0.0, "ligacoes": 240, "econ": 240}, {"label": "05/2026", "fat": 13772.78, "pgto": 0.0, "ligacoes": 240, "econ": 240}], "fat04": 14812.11, "pgto04": 0.0, "fat05": 13772.78, "pgto05": 0.0}, {"nome": "CONDOMINIO VILLAGE BOM CLIMA", "quantEcon": 21, "totalEcon": 21, "fatOrc": 1193.93, "econOrc": 0, "situacao04": "DILAÇÃO DE PRAZO (FATURAMENTO NA REF 10/25)", "motivo": "dilacao", "obs": "+180 DIAS DE PRAZO PARA FATURARMOS", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO SITIO DA PONTE", "quantEcon": 50, "totalEcon": 50, "fatOrc": 3076.69, "econOrc": 0, "situacao04": "ECONOMIAS ATUALIZADAS", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 5962.03, "pgto": 0.0, "ligacoes": 50, "econ": 50}, {"label": "05/2026", "fat": 5544.08, "pgto": 0.0, "ligacoes": 50, "econ": 50}], "fat04": 5962.03, "pgto04": 0.0, "fat05": 5544.08, "pgto05": 0.0}, {"nome": "CONDOMINIO RESIDENCIAL RETIRO DAS PEDRAS", "quantEcon": 72, "totalEcon": 72, "fatOrc": 4093.49, "econOrc": 72, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 4474.43, "pgto": 0.0, "ligacoes": 72, "econ": 72}, {"label": "05/2026", "fat": 4162.63, "pgto": 0.0, "ligacoes": 72, "econ": 72}], "fat04": 4474.43, "pgto04": 0.0, "fat05": 4162.63, "pgto05": 0.0}, {"nome": "CONDOMINIO BARAO DO RIO BRANCO", "quantEcon": 36, "totalEcon": 36, "fatOrc": 2046.74, "econOrc": 36, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 44.0, "pgto": 0.0, "ligacoes": 36, "econ": 36}, {"label": "05/2026", "fat": 2103.31, "pgto": 0.0, "ligacoes": 36, "econ": 36}], "fat04": 44.0, "pgto04": 0.0, "fat05": 2103.31, "pgto05": 0.0}, {"nome": "CONDOMINIO EDIFICIO DAS ROSAS", "quantEcon": 1, "totalEcon": 36, "fatOrc": 2046.74, "econOrc": 1, "situacao04": "OBRAS DE EXPANSÃO CONCLUÍDAS IRÁ FATURAR NA REF 05/26", "motivo": "aguarda", "obs": "EM NEGOCIAÇÃO COM O CLIENTE PARA EXTENSÃO DE REDE", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 8215.98, "pgto": 662.48, "ligacoes": 1, "econ": 36}], "fat04": 0.0, "pgto04": 0.0, "fat05": 8215.98, "pgto05": 662.48}, {"nome": "CONDOMINIO RESIDENCIAL VILLAGE IMPERIAL", "quantEcon": 40, "totalEcon": 40, "fatOrc": 2274.16, "econOrc": 40, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 2505.35, "pgto": 0.0, "ligacoes": 40, "econ": 40}, {"label": "05/2026", "fat": 2505.35, "pgto": 0.0, "ligacoes": 40, "econ": 40}], "fat04": 2505.35, "pgto04": 0.0, "fat05": 2505.35, "pgto05": 0.0}, {"nome": "CONJUNTO RESIDENCIAL BARAO DO PILAR", "quantEcon": 32, "totalEcon": 32, "fatOrc": 1819.33, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 2013.08, "pgto": 0.0, "ligacoes": 32, "econ": 32}, {"label": "05/2026", "fat": 2013.08, "pgto": 0.0, "ligacoes": 32, "econ": 32}], "fat04": 2013.08, "pgto04": 0.0, "fat05": 2013.08, "pgto05": 0.0}, {"nome": "EDIFICIO DALVA", "quantEcon": 7, "totalEcon": 7, "fatOrc": 397.98, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 474.73, "pgto": 474.73, "ligacoes": 7, "econ": 7}, {"label": "05/2026", "fat": 474.73, "pgto": 0.0, "ligacoes": 7, "econ": 7}], "fat04": 474.73, "pgto04": 474.73, "fat05": 474.73, "pgto05": 0.0}, {"nome": "CONDOMINIO JARDIM CARANGOLA", "quantEcon": 19, "totalEcon": 19, "fatOrc": 1080.23, "econOrc": 19, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 1213.14, "pgto": 0.0, "ligacoes": 19, "econ": 19}, {"label": "05/2026", "fat": 1213.14, "pgto": 0.0, "ligacoes": 19, "econ": 19}], "fat04": 1213.14, "pgto04": 0.0, "fat05": 1213.14, "pgto05": 0.0}, {"nome": "CONDOMINIO VALE DAS SAMAMBAIAS", "quantEcon": 100, "totalEcon": 100, "fatOrc": 5685.4, "econOrc": 0, "situacao04": "DILAÇÃO DE PRAZO (FATURAMENTO NA REF 10/25)", "motivo": "dilacao", "obs": "+180 DIAS DE PRAZO PARA FATURARMOS (TOP15 SUBSTITUÍDA PELO STEFAN ZWEIG E JARDIM CARANGOLA)", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO SHOPPING CENTER LAURA TERESA", "quantEcon": 30, "totalEcon": 30, "fatOrc": 6822.48, "econOrc": 30, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 3762.05, "pgto": 0.0, "ligacoes": 30, "econ": 30}, {"label": "05/2026", "fat": 7428.05, "pgto": 0.0, "ligacoes": 30, "econ": 30}], "fat04": 3762.05, "pgto04": 0.0, "fat05": 7428.05, "pgto05": 0.0}, {"nome": "CDM DO ED CENTRO COML AMINTHAS GOMES", "quantEcon": 22, "totalEcon": 22, "fatOrc": 5059.89, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 2954.3, "pgto": 0.0, "ligacoes": 22, "econ": 22}, {"label": "05/2026", "fat": 5520.5, "pgto": 0.0, "ligacoes": 22, "econ": 22}], "fat04": 2954.3, "pgto04": 0.0, "fat05": 5520.5, "pgto05": 0.0}, {"nome": "CENTRO COMERCIAL 615", "quantEcon": 20, "totalEcon": 20, "fatOrc": 4548.32, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "aguarda", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 2522.7, "pgto": 0.0, "ligacoes": 20, "econ": 20}], "fat04": 0.0, "pgto04": 0.0, "fat05": 2522.7, "pgto05": 0.0}, {"nome": "CONDOMINIO ALBERTO PEREIRA DIAS", "quantEcon": 68, "totalEcon": 68, "fatOrc": 15464.29, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 8471.59, "pgto": 0.0, "ligacoes": 68, "econ": 68}, {"label": "05/2026", "fat": 16781.19, "pgto": 0.0, "ligacoes": 68, "econ": 68}], "fat04": 8471.59, "pgto04": 0.0, "fat05": 16781.19, "pgto05": 0.0}, {"nome": "CONDOMINIO DO ED DONA JULIA", "quantEcon": 14, "totalEcon": 14, "fatOrc": 1648.72, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 1217.48, "pgto": 0.0, "ligacoes": 14, "econ": 14}, {"label": "05/2026", "fat": 1828.48, "pgto": 0.0, "ligacoes": 14, "econ": 14}], "fat04": 1217.48, "pgto04": 0.0, "fat05": 1828.48, "pgto05": 0.0}, {"nome": "CONDOMINIO GALERIA 92", "quantEcon": 9, "totalEcon": 9, "fatOrc": 2046.74, "econOrc": 0, "situacao04": "DILAÇÃO DE PRAZO (FATURAMENTO NA REF 07/25)", "motivo": "dilacao", "obs": "+ 90 DIAS DE PRAZO PARA FATURARMOS", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO IMPERIAL SHOPPING", "quantEcon": 1, "totalEcon": 22, "fatOrc": 5003.15, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 290.13, "pgto": 0.0, "ligacoes": 1, "econ": 22}, {"label": "05/2026", "fat": 290.13, "pgto": 0.0, "ligacoes": 1, "econ": 22}], "fat04": 290.13, "pgto04": 0.0, "fat05": 290.13, "pgto05": 0.0}, {"nome": "CONDOMINIO RESIDENCIAL PARQUE GRAO PARA", "quantEcon": 576, "totalEcon": 576, "fatOrc": 35443.47, "econOrc": 0, "situacao04": "ECONOMIAS ATUALIZADAS", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 68682.59, "pgto": 0.0, "ligacoes": 576, "econ": 576}, {"label": "05/2026", "fat": 68682.6, "pgto": 0.0, "ligacoes": 576, "econ": 576}], "fat04": 68682.59, "pgto04": 0.0, "fat05": 68682.6, "pgto05": 0.0}, {"nome": "CONDOMINIO SITIO QUELUZ", "quantEcon": 72, "totalEcon": 72, "fatOrc": 4093.49, "econOrc": 72, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 4168.27, "pgto": 0.0, "ligacoes": 72, "econ": 72}, {"label": "05/2026", "fat": 4474.43, "pgto": 0.0, "ligacoes": 72, "econ": 72}], "fat04": 4168.27, "pgto04": 0.0, "fat05": 4474.43, "pgto05": 0.0}, {"nome": "CONDOMINIO COUNTRY CLUB", "quantEcon": 1, "totalEcon": 140, "fatOrc": 7959.56, "econOrc": 1, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 101.28, "pgto": 0.0, "ligacoes": 1, "econ": 140}, {"label": "05/2026", "fat": 8658.73, "pgto": 0.0, "ligacoes": 1, "econ": 140}], "fat04": 101.28, "pgto04": 0.0, "fat05": 8658.73, "pgto05": 0.0}, {"nome": "CONDOMINIO GUARAREMA", "quantEcon": 215, "totalEcon": 215, "fatOrc": 12223.61, "econOrc": 215, "situacao04": "BLOQUEIO JUDICIAL", "motivo": "bloqueio", "obs": "CLIENTE POSSUI PROCESSO JUDICIAL A RESPEITO DA COBRANÇA POR DISPONIBILIDADE, TUTELA PARA NAO FATURAR", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO ALBERGO DEI PINI", "quantEcon": 54, "totalEcon": 54, "fatOrc": 3070.12, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 44.0, "pgto": 0.0, "ligacoes": 54, "econ": 54}, {"label": "05/2026", "fat": 3366.82, "pgto": 0.0, "ligacoes": 54, "econ": 54}], "fat04": 44.0, "pgto04": 0.0, "fat05": 3366.82, "pgto05": 0.0}, {"nome": "CONDOMINIO ED ALEXANDRE MAYWORM", "quantEcon": 32, "totalEcon": 32, "fatOrc": 1819.33, "econOrc": 0, "situacao04": "DILAÇÃO DE PRAZO (FATURAMENTO NA REF 06/25)", "motivo": "dilacao", "obs": "+ 60 DIAS DE PRAZO PARA FATURARMOS", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO LAGOS DE ITAIPAVA", "quantEcon": 28, "totalEcon": 28, "fatOrc": 1591.91, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 1647.88, "pgto": 0.0, "ligacoes": 28, "econ": 28}, {"label": "05/2026", "fat": 1766.94, "pgto": 0.0, "ligacoes": 28, "econ": 28}], "fat04": 1647.88, "pgto04": 0.0, "fat05": 1766.94, "pgto05": 0.0}, {"nome": "CONDOMINIO MIRANTE DO SOL NASCENTE", "quantEcon": 60, "totalEcon": 60, "fatOrc": 3411.24, "econOrc": 0, "situacao04": "DILAÇÃO DE PRAZO (FATURAMENTO NA REF 08/25)", "motivo": "dilacao", "obs": "+ 120 DIAS DE PRAZO PARA FATURARMOS", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO SHOPPING CENTER VILAREJO DE ITAIPAVA", "quantEcon": 95, "totalEcon": 95, "fatOrc": 21604.52, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 43.99, "pgto": 0.0, "ligacoes": 95, "econ": 95}, {"label": "05/2026", "fat": 23426.84, "pgto": 0.0, "ligacoes": 95, "econ": 95}], "fat04": 43.99, "pgto04": 0.0, "fat05": 23426.84, "pgto05": 0.0}, {"nome": "CONDOMINIO ST GERMAIN MINI SHOPPING", "quantEcon": 20, "totalEcon": 20, "fatOrc": 4548.32, "econOrc": 0, "situacao04": "O.S GERADA, AGUARDANDO BAIXA DE O.S - AGUARDANDO REDE SER INSERIDA EM CARGA", "motivo": "operac", "obs": "AGUARDANDO REDE SER INSERIDA EM CARGA PARA INSTALAÇÃO", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "SAISON RESORT E SPA", "quantEcon": 12, "totalEcon": 12, "fatOrc": 2728.99, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 2997.62, "pgto": 0.0, "ligacoes": 12, "econ": 12}, {"label": "05/2026", "fat": 2997.62, "pgto": 0.0, "ligacoes": 12, "econ": 12}], "fat04": 2997.62, "pgto04": 0.0, "fat05": 2997.62, "pgto05": 0.0}, {"nome": "VILA REAL HOTELARIA LTDA FUJIAMA MOTEL LTDA", "quantEcon": 10, "totalEcon": 10, "fatOrc": 2274.16, "econOrc": 0, "situacao04": "O.S GERADA, AGUARDANDO BAIXA DE O.S - LOCAL NÃO POSSUI REDE", "motivo": "operac", "obs": "SEM REDE NA TESTADA", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "VILLA ITAIPAVA RESORT CONVENTIONS (HOTEL VALE REAL)", "quantEcon": 0, "totalEcon": 30, "fatOrc": 6822.48, "econOrc": 0, "situacao04": "BLOQUEIO", "motivo": "bloqueio", "obs": "BLOQUEIO INSTITUCIONAL", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO DO SHOPPING 2000", "quantEcon": 30, "totalEcon": 30, "fatOrc": 7384.05, "econOrc": 0, "situacao04": "ECONOMIAS ATUALIZADAS", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 10015.26, "pgto": 0.0, "ligacoes": 30, "econ": 30}, {"label": "05/2026", "fat": 7204.86, "pgto": 0.0, "ligacoes": 30, "econ": 30}], "fat04": 10015.26, "pgto04": 0.0, "fat05": 7204.86, "pgto05": 0.0}, {"nome": "CONDOMINIO GRANJA SANTA LUCIA", "quantEcon": 44, "totalEcon": 44, "fatOrc": 2501.58, "econOrc": 0, "situacao04": "DILAÇÃO DE PRAZO (FATURAMENTO NA REF 08/25)", "motivo": "dilacao", "obs": "+ 120 DIAS DE PRAZO PARA FATURARMOS", "orcado": "não", "refs": [{"label": "04/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 0.0, "pgto04": 0.0, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO ASCB", "quantEcon": 340, "totalEcon": 340, "fatOrc": 19330.36, "econOrc": 340, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 19493.11, "pgto": 0.0, "ligacoes": 340, "econ": 340}, {"label": "05/2026", "fat": 40585.81, "pgto": 0.0, "ligacoes": 340, "econ": 340}], "fat04": 19493.11, "pgto04": 0.0, "fat05": 40585.81, "pgto05": 0.0}, {"nome": "CONDOMINIO SITIO DO REPOUSO", "quantEcon": 56, "totalEcon": 56, "fatOrc": 3183.82, "econOrc": 56, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 3627.95, "pgto": 2225.46, "ligacoes": 56, "econ": 56}, {"label": "05/2026", "fat": 0.0, "pgto": 0.0, "ligacoes": 0, "econ": 0}], "fat04": 3627.95, "pgto04": 2225.46, "fat05": 0.0, "pgto05": 0.0}, {"nome": "CONDOMINIO DO P. RES. ALBERTO SANTOS DUMONT", "quantEcon": 300, "totalEcon": 300, "fatOrc": 17056.2, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 17204.98, "pgto": 0.0, "ligacoes": 300, "econ": 300}, {"label": "05/2026", "fat": 18504.14, "pgto": 0.0, "ligacoes": 300, "econ": 300}], "fat04": 17204.98, "pgto04": 0.0, "fat05": 18504.14, "pgto05": 0.0}, {"nome": "CONDOMINIO ED RESIDENCIAL QUITANDINHA", "quantEcon": 33, "totalEcon": 33, "fatOrc": 1876.18, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 3659.08, "pgto": 0.0, "ligacoes": 33, "econ": 33}, {"label": "05/2026", "fat": 3934.93, "pgto": 0.0, "ligacoes": 33, "econ": 33}], "fat04": 3659.08, "pgto04": 0.0, "fat05": 3934.93, "pgto05": 0.0}, {"nome": "CONDOMINIO PARQUE RESIDENCIAL DR THOUZET", "quantEcon": 548, "totalEcon": 548, "fatOrc": 31155.99, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 31391.39, "pgto": 0.0, "ligacoes": 548, "econ": 548}, {"label": "05/2026", "fat": 65387.86, "pgto": 0.0, "ligacoes": 548, "econ": 548}], "fat04": 31391.39, "pgto04": 0.0, "fat05": 65387.86, "pgto05": 0.0}, {"nome": "CONDOMINIO PARQUE RESIDENCIAL ERNESTO BAUER", "quantEcon": 493, "totalEcon": 493, "fatOrc": 28029.02, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 28641.17, "pgto": 0.0, "ligacoes": 493, "econ": 493}, {"label": "05/2026", "fat": 58785.62, "pgto": 0.0, "ligacoes": 493, "econ": 493}], "fat04": 28641.17, "pgto04": 0.0, "fat05": 58785.62, "pgto05": 0.0}, {"nome": "CONDOMINIO PARQUE RESIDENCIAL SIMERIA", "quantEcon": 84, "totalEcon": 84, "fatOrc": 4775.74, "econOrc": 0, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "não", "refs": [{"label": "04/2026", "fat": 9358.05, "pgto": 0.0, "ligacoes": 84, "econ": 84}, {"label": "05/2026", "fat": 10060.21, "pgto": 0.0, "ligacoes": 84, "econ": 84}], "fat04": 9358.05, "pgto04": 0.0, "fat05": 10060.21, "pgto05": 0.0}, {"nome": "CASA DO SOL HOTELARIA E TURISMO LTDA", "quantEcon": 11, "totalEcon": 11, "fatOrc": 2501.58, "econOrc": 11, "situacao04": "O.S BAIXADA - SITUAÇÃO OK", "motivo": "ok", "obs": "", "orcado": "sim", "refs": [{"label": "04/2026", "fat": 1937.8, "pgto": 0.0, "ligacoes": 11, "econ": 11}, {"label": "05/2026", "fat": 2751.48, "pgto": 0.0, "ligacoes": 11, "econ": 11}], "fat04": 1937.8, "pgto04": 0.0, "fat05": 2751.48, "pgto05": 0.0}];

/* ══ ESTADO DO FILTRO DE REFERÊNCIA ══ */
let selectedRefIdx = { pa: 0, pb: 0, pc: 0, pf: 0 };  // índice da ref selecionada por painel

/* ══ LISTA DE REFS DISPONÍVEIS ══ */
function getRefs(){
  const seen = new Set();
  const out  = [];
  CLIENTES.forEach(c => (c.refs||[]).forEach(r => {
    if(r.label && !seen.has(r.label)){ seen.add(r.label); out.push(r.label); }
  }));
  return out.sort((a,b)=>{
    // Ordena por ano/mês: "04/2026" → 202604
    const key = s => { const [m,y]=s.split('/'); return parseInt(y)*100+parseInt(m); };
    return key(a)-key(b);
  });
}

/* ══ FUNÇÕES DE CÁLCULO (por ref) ══ */
function calcStats(refIdx){
  const ri = (refIdx !== undefined && refIdx !== null) ? refIdx : 0;
  const fat         = CLIENTES.reduce((s,c)=>s+((c.refs[ri]||{}).fat||0),0);
  const pgto        = CLIENTES.reduce((s,c)=>s+((c.refs[ri]||{}).pgto||0),0);
  const ligacoes    = CLIENTES.reduce((s,c)=>s+((c.refs[ri]||{}).ligacoes||0),0);
  const econ_real   = CLIENTES.reduce((s,c)=>s+((c.refs[ri]||{}).econ||0),0);
  const econ_orc    = CLIENTES.reduce((s,c)=>s+c.econOrc,0);
  const fat_orc     = CLIENTES.filter(c=>c.orcado==='sim').reduce((s,c)=>s+c.fatOrc,0);
  const total_econ  = CLIENTES.reduce((s,c)=>s+c.totalEcon,0);
  const total_lig   = CLIENTES.reduce((s,c)=>s+c.quantEcon,0);
  const sem_fat     = CLIENTES.filter(c=>((c.refs[ri]||{}).fat||0)===0 && c.totalEcon>0);
  const faturados   = CLIENTES.filter(c=>((c.refs[ri]||{}).fat||0)>0).length;
  return {
    fat, pgto, ligacoes, econ_real,
    econ_orc, fat_orc,
    total_econ, total_lig,
    sem_fat, faturados, total_clientes: CLIENTES.length,
    aberto: fat - pgto,
    econ_sem_fat:   sem_fat.reduce((s,c)=>s+c.totalEcon,0),
    expect_sem_fat: sem_fat.reduce((s,c)=>s+c.fatOrc,0),
    // aliases legados usados em outros painéis
    fat04: 0, pgto04: 0, fat05: 0, pgto05: 0,
    econ_real04: 0, faturados05: 0,
    total_fat: 0, pago_total: 0,
  };
}

/* ══ RENDERIZA BOTÕES DE REF ══ */
function renderRefFilter(containerId, panelId){
  const refs = getRefs();
  const el = document.getElementById(containerId);
  if(!el) return;
  const cur = selectedRefIdx[panelId] ?? 0;
  el.innerHTML = '<label>📅 Referência:</label>' + refs.map((r,i)=>
    `<button class="ref-btn${i===cur?' ref-active':''}" onclick="selectRef(${i},'${panelId}',this)">${r}</button>`
  ).join('');
}

function selectRef(idx, panelId, btn){
  selectedRefIdx[panelId] = idx;
  const container = panelId==='pa'?'refFilterA':'refFilterB';
  document.querySelectorAll(`#${container} .ref-btn`).forEach(b=>b.classList.remove('ref-active'));
  btn.classList.add('ref-active');
  // re-render o painel sem resetar tudo
  window._init[panelId] = false;
  buildPanel(panelId);
  window._init[panelId] = true;
}

/* ══ IMPORTAÇÃO DE XLSX ══ */
function importarPlanilha(input){
  const file = input.files[0];
  if(!file) return;
  const reader = new FileReader();
  reader.onload = function(e){
    try{
      const data = new Uint8Array(e.target.result);
      const wb = XLSX.read(data, {type:'array', cellDates:true});
      const ws = wb.Sheets['base consolidada'];
      if(!ws){ alert('Aba "base consolidada" não encontrada na planilha.'); return; }
      const rows = XLSX.utils.sheet_to_json(ws, {header:1, defval:''});
      if(rows.length < 2){ alert('Planilha vazia.'); return; }

      const header = rows[0].map(h => String(h||'').trim());

      const toFloat = v => { const n = parseFloat(String(v).replace(',','.')); return isNaN(n)?0:n; };
      const toInt   = v => { const n = parseInt(String(v)); return isNaN(n)?0:n; };
      const getMotivo = s => {
        const sl = s.toLowerCase();
        if(sl.includes('bloqueio')) return 'bloqueio';
        if(sl.includes('dilação')||sl.includes('dilacao')||sl.includes('prazo')) return 'dilacao';
        if(sl.includes('cnpj')||sl.includes('cadastral')) return 'cadastral';
        if(sl.includes('rede')||sl.includes('carga')||sl.includes('o.s gerada')) return 'operac';
        return 'aguarda';
      };

      // ── Detecta blocos de referência pelo padrão "REF MM/AAAA" + "Pgto ref MM/AA" ──
      const REF_RE  = /^REF\s+(\d{2}\/\d{4})$/i;
      const PGTO_RE = /^Pgto\s+ref\s+\d{2}\/\d{2}/i;
      const refBlocks = [];
      for(let ci=0; ci<header.length; ci++){
        const m = header[ci].match(REF_RE);
        if(m){
          const pgtoCol = (ci+1 < header.length && PGTO_RE.test(header[ci+1])) ? ci+1 : null;
          refBlocks.push({label: m[1], fatCol: ci, pgtoCol});
        }
      }
      if(refBlocks.length === 0){ alert('Nenhuma coluna REF MM/AAAA encontrada.'); return; }

      // ── Colunas fixas (detectadas por header) ──
      const findCol = (...terms) => header.findIndex(h => terms.some(t => h.toUpperCase().includes(t.toUpperCase())));
      const COL_NOME   = 1;
      const COL_QUANT  = findCol('QUANT. ECONOMIAS') >= 0 ? findCol('QUANT. ECONOMIAS') : 2;
      const COL_TOTAL  = findCol('TOTAL ECONOMIAS')  >= 0 ? findCol('TOTAL ECONOMIAS')  : 28;
      const COL_EXPECT = findCol('EXPECTATIVA DE FATURAMENTO') >= 0 ? findCol('EXPECTATIVA DE FATURAMENTO') : 29;
      const COL_SIT    = findCol('SITUAÇÃO FAT') >= 0 ? findCol('SITUAÇÃO FAT') : 17;
      const COL_OBS    = findCol('OBS') >= 0 ? findCol('OBS') : 41;
      const COL_ORC    = findCol('orçado','orcado') >= 0 ? findCol('orçado','orcado') : 42;

      const novos = [];
      for(let i=1; i<rows.length; i++){
        const r = rows[i];
        const nome = String(r[COL_NOME]||'').trim();
        if(!nome) continue;

        const quant  = toInt(r[COL_QUANT]);
        const total  = toInt(r[COL_TOTAL]);
        const expect = toFloat(r[COL_EXPECT]);
        const sit04  = String(r[COL_SIT]||'').trim();
        const obs    = String(r[COL_OBS]||'').trim();
        const orcado = String(r[COL_ORC]||'').trim().toLowerCase();

        const refs = refBlocks.map(b => {
          const fat  = toFloat(r[b.fatCol]);
          const pgto = b.pgtoCol !== null ? toFloat(r[b.pgtoCol]) : 0;
          return {label: b.label, fat: round2(fat), pgto: round2(pgto),
            ligacoes: fat>0 ? quant : 0,
            econ:     fat>0 ? total : 0};
        });

        const fat04  = refs[0]?.fat  ?? 0;
        const pgto04 = refs[0]?.pgto ?? 0;
        novos.push({
          nome, quantEcon: quant, totalEcon: total,
          fatOrc: round2(expect),
          econOrc: orcado==='sim' ? quant : 0,
          situacao04: sit04,
          motivo: fat04===0 ? getMotivo(sit04) : 'ok',
          obs, orcado, refs,
          fat04, pgto04,
          fat05: refs[1]?.fat  ?? 0,
          pgto05: refs[1]?.pgto ?? 0,
        });
      }

      CLIENTES = novos;
      selectedRefIdx = {pa:0, pb:0};
      resetarCharts();
      renderTudo(); // já chama salvarLS internamente
      const refLabels = refBlocks.map(b=>b.label).join(', ');
      document.getElementById('importStatus').textContent =
        `✅ ${novos.length} clientes · ${refBlocks.length} ref(s): ${refLabels} · de "${file.name}"`;
      document.getElementById('headerDate').textContent =
        'Atualizado: ' + new Date().toLocaleDateString('pt-BR',{day:'2-digit',month:'long',year:'numeric'});
    }catch(err){
      alert('Erro ao processar planilha: '+err.message);
      console.error(err);
    }
  };
  reader.readAsArrayBuffer(file);
}

function round2(v){ return Math.round(v*100)/100; }

/* ══ DESTRUIR CHARTS EXISTENTES ══ */
const chartInstances = {};
function destroyChart(id){
  if(chartInstances[id]){ chartInstances[id].destroy(); delete chartInstances[id]; }
}
function resetarCharts(){
  Object.keys(chartInstances).forEach(k=>{chartInstances[k].destroy(); delete chartInstances[k];});
  window._init = {};
}

/* ══ RENDERIZAR TUDO ══ */
function renderTudo(){
  renderRefFilter('refFilterA','pa');
  renderRefFilter('refFilterB','pb');
  const activePanel = document.querySelector('.panel.active');
  if(activePanel) buildPanel(activePanel.id);
  populateSelect();
}

/* ══ POPULA SELECT CLIENTES ══ */
function populateSelect(){
  const sel = document.getElementById('clienteSelect');
  const prev = sel.value;
  sel.innerHTML = '<option value="">-- Escolha um cliente --</option>';
  [...CLIENTES]
    .map((c,i) => ({nome:c.nome, i}))
    .sort((a,b) => a.nome.localeCompare(b.nome,'pt-BR'))
    .forEach(({nome, i}) => {
      const o = document.createElement('option');
      o.value = i;           // índice real no array CLIENTES
      o.textContent = nome;
      sel.appendChild(o);
    });
  if(prev) sel.value = prev;
}

window._init = {};

function showPanel(id, btn){
  document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  const el = document.getElementById(id);
  if(el) el.classList.add('active');
  if(btn) btn.classList.add('active');
  if(id==='pa'||id==='pb'||id==='pc'||id==='pf'){ window._init[id]=false; }
  if(!window._init[id]){ window._init[id] = true; buildPanel(id); }
}

function mkHBar(id,labels,data,bgArr,brdArr,isMoney){
  destroyChart(id);
  chartInstances[id] = new Chart(document.getElementById(id),{
    type:'bar',
    data:{labels,datasets:[{data,backgroundColor:bgArr,borderColor:brdArr,borderWidth:2,borderRadius:6}]},
    options:{
      indexAxis:'y',responsive:true,maintainAspectRatio:false,
      layout:{padding:{right:110}},
      plugins:{
        legend:{display:false},
        datalabels:isMoney?dlMoney():dlNum(),
        tooltip:{callbacks:{label:ctx=>isMoney?` ${brl(ctx.raw)}`:` ${num(ctx.raw)}`}}
      },
      scales:{
        x:{grid:{color:'#edf2f7'},ticks:{font:{size:9},callback:isMoney?v=>`R$ ${(v/1000).toFixed(0)}k`:undefined}},
        y:{grid:{display:false},ticks:{font:{size:10,weight:'600'}}}
      }
    }
  });
}

function mkGroupedBar(id,labels,datasets,isMoney){
  destroyChart(id);
  chartInstances[id] = new Chart(document.getElementById(id),{
    type:'bar',
    data:{labels,datasets},
    options:{
      responsive:true,maintainAspectRatio:false,
      layout:{padding:{top:28}},
      plugins:{
        legend:{position:'top',labels:{font:{size:9},boxWidth:10}},
        datalabels:isMoney?dlMoney(-45):dlNum(-45),
        tooltip:{callbacks:{label:ctx=>isMoney?` ${brl(ctx.raw)}`:` ${num(ctx.raw)}`}}
      },
      scales:{
        x:{grid:{display:false},ticks:{font:{size:9}}},
        y:{grid:{color:'#edf2f7'},ticks:{font:{size:9},callback:isMoney?v=>`R$ ${(v/1000).toFixed(0)}k`:undefined}}
      }
    }
  });
}

function buildPanel(id){
  const S0 = calcStats(0);
  const S1 = calcStats(1);
  // Aliases legados para painéis que ainda usam fat04/fat05 diretamente
  const S = {
    ...S0,
    fat04: S0.fat, pgto04: S0.pgto, aberto04: S0.aberto,
    econ_real04: S0.econ_real,
    fat05: S1.fat, pgto05: S1.pgto, aberto05: S1.aberto,
    faturados05: CLIENTES.filter(c=>((c.refs[1]||{}).fat||0)>0).length,
    total_fat: S0.fat+S1.fat, pago_total: S0.pgto+S1.pgto,
  };

  /* ── PAINEL A ── */
  if(id==='pa'){
    const ri = selectedRefIdx['pa'] ?? 0;
    const refs = getRefs();
    const refLabel = refs[ri] || '—';
    renderRefFilter('refFilterA','pa');
    document.getElementById('paLabel').textContent = `A — Resultados Gerais · Ref. ${refLabel}`;
    document.getElementById('paEconSubtitle').textContent = `Comparativo de unidades · Ref. ${refLabel}`;
    document.getElementById('paFatSubtitle').textContent  = `Comparativo financeiro · Ref. ${refLabel}`;

    const S = calcStats(ri);
    const pctEcon   = S.total_econ>0?(S.econ_real/S.total_econ*100).toFixed(1):'0.0';
    const pctFatVsOrc = S.fat_orc>0?((S.fat/S.fat_orc-1)*100).toFixed(1):'0.0';
    const pctRec    = S.fat>0?(S.pgto/S.fat*100).toFixed(1):'0.0';

    document.getElementById('kpiGrid').innerHTML = `
      <div class="kpi">
        <div class="kpi-lbl">Economias Orçadas</div>
        <div class="kpi-val">${num(S.econ_orc)}</div>
        <div class="kpi-sub">Expectativa de faturamento<br><strong>${brl(S.fat_orc)}</strong></div>
      </div>
      <div class="kpi green">
        <div class="kpi-lbl">Economias Realizadas</div>
        <div class="kpi-val">${num(S.econ_real)}</div>
        <div class="kpi-sub">Faturamento realizado<br><strong>${brl(S.fat)}</strong></div>
        <span class="pill pill-green">+${num(S.econ_real-S.econ_orc)} vs orçado</span>
      </div>
      <div class="kpi red">
        <div class="kpi-lbl">Clientes sem Faturamento</div>
        <div class="kpi-val">${S.sem_fat.length}</div>
        <div class="kpi-sub">Economias pendentes<br><strong>${num(S.econ_sem_fat)} economias</strong></div>
      </div>
      <div class="kpi brown">
        <div class="kpi-lbl">Potencial Total da Carteira</div>
        <div class="kpi-val">${num(S.total_econ)}</div>
        <div class="kpi-sub">Expectativa mensal estimada<br><strong>${brl(S.total_econ*56.854)}</strong></div>
      </div>`;

    mkGroupedBar('cEconComp',['Economias'],[
      {label:'Orçado',    data:[S.econ_orc], backgroundColor:'rgba(21,101,192,0.2)', borderColor:CB, borderWidth:2, borderRadius:5},
      {label:'Realizado', data:[S.econ_real], backgroundColor:'rgba(0,137,123,0.2)', borderColor:CG, borderWidth:2, borderRadius:5}
    ], false);
    mkGroupedBar('cFatComp',['Faturamento'],[
      {label:'Orçado',    data:[S.fat_orc], backgroundColor:'rgba(21,101,192,0.2)', borderColor:CB, borderWidth:2, borderRadius:5},
      {label:'Realizado', data:[S.fat], backgroundColor:'rgba(0,137,123,0.2)', borderColor:CG, borderWidth:2, borderRadius:5}
    ], true);

    const pctFatFill = Math.min(S.fat_orc>0?S.fat/S.fat_orc*100:0,200).toFixed(1);
    document.getElementById('pbVisao').innerHTML = `
      <h3>Visão Geral da Carteira · Ref. ${refLabel}</h3>
      <p>Indicadores de cobertura e recebimento</p>
      <div class="pb-wrap">
        <div class="pb-label"><span>Economias faturadas vs potencial (${num(S.econ_real)} / ${num(S.total_econ)})</span><span><strong>${pctEcon}%</strong></span></div>
        <div class="pb-track"><div class="pb-fill" style="width:${pctEcon}%;background:#00897b;"></div></div>
      </div><br>
      <div class="pb-wrap">
        <div class="pb-label"><span>Faturamento realizado vs orçado (${brl(S.fat)} / ${brl(S.fat_orc)})</span><span style="color:#1565c0;"><strong>${pctFatVsOrc}% acima ↑</strong></span></div>
        <div class="pb-track"><div class="pb-fill" style="width:${Math.min(parseFloat(pctFatFill),100)}%;background:#1565c0;"></div></div>
        <div style="font-size:.66rem;color:#6b7c93;margin-top:3px;">Realizado supera o orçado.</div>
      </div><br>
      <div class="pb-wrap">
        <div class="pb-label"><span>Recebido vs faturado (${brl(S.pgto)} / ${brl(S.fat)})</span><span style="color:#e53935;"><strong>${pctRec}%</strong></span></div>
        <div class="pb-track"><div class="pb-fill" style="width:${pctRec}%;background:#e53935;"></div></div>
      </div>`;
  }

  /* ── PAINEL B ── */
  if(id==='pb'){
    const ri = selectedRefIdx['pb'] ?? 0;
    const refs = getRefs();
    const refLabel = refs[ri] || '—';
    renderRefFilter('refFilterB','pb');
    document.getElementById('pbLabel').textContent = `B — Orçado × Realizado · Ref. ${refLabel}`;
    document.getElementById('pbEconSubtitle').textContent = `Unidades · Ref. ${refLabel}`;
    document.getElementById('pbFatSubtitle').textContent  = `Valores · Ref. ${refLabel}`;

    const S = calcStats(ri);
    mkHBar('cEconBar',['Orçado',`Realizado ${refLabel}`],[S.econ_orc, S.econ_real],
      ['rgba(21,101,192,0.2)','rgba(0,137,123,0.2)'],[CB, CG], false);
    mkHBar('cFatBar',['Orçado',`Realizado ${refLabel}`],[S.fat_orc, S.fat],
      ['rgba(21,101,192,0.2)','rgba(0,137,123,0.2)'],[CB, CG], true);
    const pctEconVsOrc = S.econ_orc>0?((S.econ_real/S.econ_orc-1)*100).toFixed(1):'—';
    const pctFatVsOrc  = S.fat_orc>0?((S.fat/S.fat_orc-1)*100).toFixed(1):'—';
    document.getElementById('chipsEcon').innerHTML = `
      <span class="chip chip-green">+${pctEconVsOrc}% vs orçado</span>
      <span class="chip chip-green">+${num(S.econ_real-S.econ_orc)} economias acima do orçado</span>`;
    document.getElementById('chipsFat').innerHTML = `
      <span class="chip chip-green">+${pctFatVsOrc}% vs orçado</span>
      <span class="chip chip-green">+${brl(S.fat-S.fat_orc)} acima do orçado</span>`;
  }

  /* ── PAINEL C ── */
  if(id==='pc'){
    const ri = selectedRefIdx['pc'] ?? 0;
    const refs = getRefs();
    const refLabel = refs[ri] || '—';
    renderRefFilter('refFilterC','pc');
    document.getElementById('pcLabel').textContent = `C — Inadimplência · Ref. ${refLabel}`;
    document.getElementById('pcH3').textContent    = `Situação de Pagamentos — Ref. ${refLabel}`;
    document.getElementById('pcPgtoSub').textContent = `Ref. ${refLabel}`;
    document.getElementById('pcPgtoNote').textContent = `Demais clientes sem registro de pagamento em Ref. ${refLabel}.`;

    const Sc = calcStats(ri);
    // pago_int / pago_par usando refs[ri]
    const pago_int = CLIENTES.filter(c=>{
      const r=c.refs[ri]||{}; return r.pgto>0 && r.fat>0 && r.pgto>=r.fat*0.98;
    });
    const pago_par = CLIENTES.filter(c=>{
      const r=c.refs[ri]||{}; return r.pgto>0 && r.fat>0 && r.pgto<r.fat*0.98;
    });
    const pago_int_sum = pago_int.reduce((s,c)=>s+(c.refs[ri]||{}).pgto,0);
    const pago_par_sum = pago_par.reduce((s,c)=>s+(c.refs[ri]||{}).pgto,0);
    const aberto_val   = Sc.fat - pago_int_sum - pago_par_sum;
    const pctRec = Sc.fat>0 ? (Sc.pgto/Sc.fat*100).toFixed(2) : '0.00';
    const pctAb  = (100-parseFloat(pctRec)).toFixed(2);

    document.getElementById('pcSubtitle').textContent = `Base: faturamento total de ${brl(Sc.fat)}`;
    destroyChart('cInadDonut');
    chartInstances['cInadDonut'] = new Chart(document.getElementById('cInadDonut'),{
      type:'doughnut',
      data:{
        labels:['Em Aberto','Pago Integral','Pago Parcial'],
        datasets:[{ data:[Math.max(aberto_val,0), pago_int_sum, pago_par_sum],
          backgroundColor:[CR,'#43a047',CO], borderColor:'#fff', borderWidth:3, hoverOffset:6 }]
      },
      options:{responsive:true, maintainAspectRatio:false, cutout:'66%',
        plugins:{ legend:{display:false}, datalabels:dlNone(),
          tooltip:{callbacks:{label:ctx=>` ${ctx.label}: ${brl(ctx.raw)}`}} }
      }
    });

    document.getElementById('inadLegend').innerHTML = `
      <div class="inad-row"><div class="inad-dot" style="background:#e53935;"></div>
        <div class="inad-info"><label>Em Aberto</label><strong style="color:#e53935;">${brl(Math.max(aberto_val,0))}</strong><span>${pctAb}%</span></div></div>
      <div class="inad-row"><div class="inad-dot" style="background:#43a047;"></div>
        <div class="inad-info"><label>Pago Integral</label><strong style="color:#43a047;">${brl(pago_int_sum)}</strong>
          <span>${pago_int.map(c=>c.nome.replace(/CONDOMIN[IO]{1,2}\s*/i,'')).join(', ')||'–'}</span></div></div>
      <div class="inad-row"><div class="inad-dot" style="background:#ffa726;"></div>
        <div class="inad-info"><label>Pago Parcial</label><strong style="color:#f57c00;">${brl(pago_par_sum)}</strong>
          <span>${pago_par.map(c=>c.nome.replace(/CONDOMIN[IO]{1,2}\s*/i,'')).join(', ')||'–'}</span></div></div>
      <div style="margin-top:10px;padding:10px 12px;background:#fff8f8;border-radius:8px;border-left:3px solid #e53935;">
        <div style="font-size:.68rem;color:#6b7c93;">Total Recebido</div>
        <div style="font-size:1.1rem;font-weight:800;color:#1a2e4a;">${brl(Sc.pgto)} <span style="font-size:.72rem;font-weight:400;color:#c62828;">(${pctRec}%)</span></div>
        <div style="font-size:.68rem;color:#c62828;margin-top:2px;">${pctAb}% ainda em aberto</div>
      </div>`;

    const allPgto = [
      ...pago_int.map(c=>{ const r=c.refs[ri]||{}; return [c.nome,r.fat,r.pgto,'Quitado','b-pago']; }),
      ...pago_par.map(c=>{ const r=c.refs[ri]||{}; return [c.nome,r.fat,r.pgto,'Parcial','b-parcial']; })
    ];
    document.getElementById('tBodyPgto').innerHTML = allPgto.map(([n,f,p,s,cls])=>
      `<tr><td>${n}</td><td>${brl(f)}</td><td>${brl(p)}</td><td><span class="badge ${cls}">${s}</span></td></tr>`
    ).join('') || '<tr><td colspan="4" style="color:#8a9bb0;font-style:italic;">Nenhum pagamento registrado.</td></tr>';
  }

  /* ── PAINÉIS DE REF (dinâmicos: pref_0, pref_1, pref_2, ...) ── */
  if(id.startsWith('pref_')){
    const ri = parseInt(id.replace('pref_',''));
    buildRefPanel(ri);
  }

  /* ── PAINEL E ── */
  if(id==='pe'){
    const refs = getRefs();
    document.getElementById('peLabel').textContent = `E — Consolidado · Refs. ${refs.join(' + ')}`;
    const refStats = refs.map((label, ri) => {
      const fat  = CLIENTES.reduce((s,c)=>s+((c.refs[ri]||{}).fat||0),0);
      const pgto = CLIENTES.reduce((s,c)=>s+((c.refs[ri]||{}).pgto||0),0);
      return {label, fat, pgto, aberto: fat-pgto};
    });
    const total    = refStats.reduce((s,r)=>s+r.fat,0);
    const pagoTot  = refStats.reduce((s,r)=>s+r.pgto,0);
    const abTot    = total - pagoTot;

    // Cores rotativas para cada referência
    const COLORS = [CB, CO, CG, '#8e24aa', '#00838f', '#e53935', '#fb8c00'];
    const bgFor  = i => COLORS[i % COLORS.length];
    const bgAlpha= i => bgFor(i).replace('#','rgba(').replace(/^rgba\(([0-9a-fA-F]{2})([0-9a-fA-F]{2})([0-9a-fA-F]{2})/,
      (_,r,g,b)=>`rgba(${parseInt(r,16)},${parseInt(g,16)},${parseInt(b,16)}`)+',0.2)';

    // Card soma
    const somaLines = refStats.map(r=>`<div class="ss">${r.label}: ${brl(r.fat)}</div>`).join('');
    const legendItems = refStats.map((r,i)=>
      `<div class="d-item"><div class="d-dot" style="background:${bgFor(i)};"></div>${r.label} (${total>0?(r.fat/total*100).toFixed(1):0}%)</div>`
    ).join('');

    document.getElementById('peTop').innerHTML = `
      <div class="soma-card">
        <div class="sk">Faturamento Total (todas as refs)</div>
        <div class="sv">${brl(total)}</div>
        ${somaLines}
      </div>
      <div class="chart-card" style="padding:16px 18px;">
        <h3>Faturamento por Referência</h3>
        <p>Comparativo entre refs</p>
        <div class="chart-wrap" style="height:150px;"><canvas id="cConsBar"></canvas></div>
      </div>
      <div class="chart-card" style="padding:16px 18px;">
        <h3>Participação no Consolidado</h3>
        <p>Distribuição por referência</p>
        <div class="chart-wrap" style="height:150px;"><canvas id="cConsPie"></canvas></div>
        <div class="d-legend" style="flex-direction:row;flex-wrap:wrap;gap:10px;margin-top:8px;">${legendItems}</div>
      </div>`;

    // Monta cards de arrecadação por ref + total
    const arrecCards = refStats.map((r,i)=>`
      <div class="chart-card">
        <h3>Arrecadação — Ref. ${r.label}</h3>
        <p>Faturado × Recebido × Em aberto</p>
        <div class="chart-wrap" style="height:160px;"><canvas id="cArrec_${i}"></canvas></div>
      </div>`).join('') + `
      <div class="chart-card">
        <h3>Arrecadação Consolidada</h3>
        <p>Total faturado vs recebido (todas as refs)</p>
        <div class="chart-wrap" style="height:160px;"><canvas id="cArrecTotal"></canvas></div>
      </div>`;

    // Grid dinâmico: até 3 colunas
    const nCols = Math.min(refStats.length + 1, 3);
    document.getElementById('peBottom').innerHTML =
      `<div style="display:grid;grid-template-columns:repeat(${nCols},1fr);gap:14px;">${arrecCards}</div>`;

    // Charts criados após o DOM renderizar
    setTimeout(() => {
      mkHBar('cConsBar',
        refStats.map(r=>r.label),
        refStats.map(r=>r.fat),
        refStats.map((_,i)=>bgAlpha(i)),
        refStats.map((_,i)=>bgFor(i)),
        true);

      destroyChart('cConsPie');
      chartInstances['cConsPie'] = new Chart(document.getElementById('cConsPie'),{
        type:'doughnut',
        data:{
          labels: refStats.map(r=>r.label),
          datasets:[{
            data: refStats.map(r=>r.fat),
            backgroundColor: refStats.map((_,i)=>bgFor(i)),
            borderColor:'#fff', borderWidth:3, hoverOffset:6
          }]
        },
        options:{responsive:true,maintainAspectRatio:false,cutout:'58%',
          plugins:{legend:{display:false},datalabels:dlPctFn(total),tooltip:{callbacks:{label:ctx=>` ${brl(ctx.raw)}`}}}
        }
      });

      function mkArrecBar(canvasId,f,p,a,bgF,bdF){
        const el = document.getElementById(canvasId);
        if(!el) return;
        destroyChart(canvasId);
        chartInstances[canvasId] = new Chart(el,{
          type:'bar',
          data:{labels:['Faturado','Recebido','Em Aberto'],datasets:[{
            data:[f,p,a],
            backgroundColor:[bgF,'rgba(0,137,123,0.2)','rgba(229,57,53,0.2)'],
            borderColor:[bdF,CG,CR],borderWidth:2,borderRadius:5
          }]},
          options:{responsive:true,maintainAspectRatio:false,layout:{padding:{top:28}},
            plugins:{legend:{display:false},datalabels:dlMoney(0),tooltip:{callbacks:{label:ctx=>` ${brl(ctx.raw)}`}}},
            scales:{x:{grid:{display:false},ticks:{font:{size:9}}},
                     y:{grid:{color:'#edf2f7'},ticks:{font:{size:9},callback:v=>`R$ ${(v/1000).toFixed(0)}k`}}}
          }
        });
      }

      refStats.forEach((r,i) => mkArrecBar(`cArrec_${i}`, r.fat, r.pgto, r.aberto, bgAlpha(i), bgFor(i)));
      mkArrecBar('cArrecTotal', total, pagoTot, abTot, 'rgba(21,101,192,0.2)', CB);
    }, 0);
  }

  /* ── PAINEL F ── */
  if(id==='pf'){
    const ri = selectedRefIdx['pf'] ?? 0;
    const refs = getRefs();
    const refLabel = refs[ri] || '—';
    renderRefFilter('refFilterF','pf');
    document.getElementById('pfLabel').textContent = `F — Clientes sem Faturamento · Ref. ${refLabel}`;

    const Sf  = calcStats(ri);
    const sem = Sf.sem_fat;

    const motCount = {}, motVal = {};
    sem.forEach(c=>{
      motCount[c.motivo]=(motCount[c.motivo]||0)+1;
      motVal[c.motivo]=(motVal[c.motivo]||0)+c.fatOrc;
    });
    const MOT_LABELS={dilacao:'Dilação',bloqueio:'Bloqueio',operac:'Operacional',cadastral:'Cadastral',aguarda:'Aguarda fat.'};
    const MOT_COLORS={dilacao:'#1565c0',bloqueio:'#e53935',operac:'#fb8c00',cadastral:'#8e24aa',aguarda:'#43a047'};
    const motKeys   = Object.keys(MOT_LABELS);
    const motCounts = motKeys.map(k=>motCount[k]||0);
    const motVals   = motKeys.map(k=>motVal[k]||0);
    const totalSem  = sem.length;

    document.getElementById('pfSubtitle').textContent  = `${totalSem} clientes · ${num(Sf.econ_sem_fat)} economias pendentes`;
    document.getElementById('pfSubtitle2').textContent = `Total: ${brl(Sf.expect_sem_fat)}`;

    const hexToRgba = (hex,a) => {
      const r=parseInt(hex.slice(1,3),16), g=parseInt(hex.slice(3,5),16), b=parseInt(hex.slice(5,7),16);
      return `rgba(${r},${g},${b},${a})`;
    };

    destroyChart('cMotivoDonut');
    chartInstances['cMotivoDonut'] = new Chart(document.getElementById('cMotivoDonut'),{
      type:'doughnut',
      data:{
        labels:motKeys.map(k=>`${MOT_LABELS[k]} (${motCount[k]||0})`),
        datasets:[{data:motCounts,backgroundColor:motKeys.map(k=>MOT_COLORS[k]),borderColor:'#fff',borderWidth:3,hoverOffset:7}]
      },
      options:{responsive:true,maintainAspectRatio:false,cutout:'60%',
        plugins:{legend:{display:false},datalabels:dlPctFn(totalSem),
          tooltip:{callbacks:{label:ctx=>` ${ctx.label}: ${ctx.raw} cliente(s)`}} }
      }
    });

    destroyChart('cRepresBar');
    chartInstances['cRepresBar'] = new Chart(document.getElementById('cRepresBar'),{
      type:'bar',
      data:{labels:motKeys.map(k=>MOT_LABELS[k]),datasets:[{
        data:motVals,
        backgroundColor:motKeys.map(k=>hexToRgba(MOT_COLORS[k],0.2)),
        borderColor:motKeys.map(k=>MOT_COLORS[k]),borderWidth:2,borderRadius:5
      }]},
      options:{responsive:true,maintainAspectRatio:false,layout:{padding:{top:28}},
        plugins:{legend:{display:false},datalabels:dlMoney(0),tooltip:{callbacks:{label:ctx=>` ${brl(ctx.raw)}`}}},
        scales:{x:{grid:{display:false},ticks:{font:{size:9}}},
                 y:{grid:{color:'#edf2f7'},ticks:{font:{size:9},callback:v=>`R$ ${(v/1000).toFixed(0)}k`}}}
      }
    });

    document.getElementById('pfLegend').innerHTML = motKeys.map(k=>
      `<div class="d-item"><div class="d-dot" style="background:${MOT_COLORS[k]};"></div>${MOT_LABELS[k]} — ${motCount[k]||0} cliente(s)</div>`
    ).join('');

    const tBody = document.getElementById('tBody');
    tBody.innerHTML = '';
    sem.forEach((c,i)=>{
      const badgeMap={dilacao:'b-dilacao',bloqueio:'b-bloqueio',operac:'b-operac',cadastral:'b-cadastral',aguarda:'b-ok'};
      const econ = c.totalEcon > 0 ? num(c.totalEcon) : (c.quantEcon > 0 ? num(c.quantEcon) : '–');
      const tr = document.createElement('tr');
      tr.dataset.motivo = c.motivo;
      tr.innerHTML = `<td>${i+1}</td><td>${c.nome}</td><td>${econ}</td><td>${brl(c.fatOrc)}</td>
        <td><span class="badge ${badgeMap[c.motivo]||'b-ok'}">${(c.situacao04||'').substring(0,55)}${(c.situacao04||'').length>55?'…':''}</span></td>
        <td style="font-size:.65rem;color:#6b7c93;">${c.obs||'–'}</td>`;
      tBody.appendChild(tr);
    });
  }

  /* ── PAINEL G ── */
  if(id==='pg'){
    const refs = getRefs();
    const initLabels = [...refs.map(r=>`Fat. ${r}`), ...refs.map(r=>`Pago ${r}`)];
    const initData   = new Array(initLabels.length).fill(0);
    const COLORS = [CB, CO, CG, '#8e24aa', '#00838f', '#e53935'];
    const initBg = [
      ...refs.map((_,i)=>COLORS[i%COLORS.length]+'33'),
      ...refs.map(()=>'rgba(0,137,123,0.2)')
    ];
    const initBorder = [...refs.map((_,i)=>COLORS[i%COLORS.length]), ...refs.map(()=>CG)];

    destroyChart('cClienteBar');
    chartInstances['cClienteBar'] = new Chart(document.getElementById('cClienteBar'),{
      type:'bar',
      data:{labels:initLabels, datasets:[{
        data: initData,
        backgroundColor: initBg,
        borderColor: initBorder,
        borderWidth:2, borderRadius:5
      }]},
      options:{responsive:true,maintainAspectRatio:false,layout:{padding:{top:30}},
        plugins:{legend:{display:false},
          datalabels:{anchor:'end',align:'end',color:'#0b3060',font:{size:10,weight:'700'},formatter:v=>v>0?brl(v):''},
          tooltip:{callbacks:{label:ctx=>ctx.raw>0?` ${brl(ctx.raw)}`:''}}},
        scales:{x:{grid:{display:false},ticks:{font:{size:10}}},
                 y:{grid:{color:'#edf2f7'},ticks:{font:{size:9},callback:v=>`R$ ${(v/1000).toFixed(0)}k`}}}
      }
    });

    // Atualiza labels da tabela de detalhe dinamicamente
    const refLabels = getRefs();
    const dFatReal05El = document.getElementById('dFatReal05');
    if(dFatReal05El){
      const row = dFatReal05El.closest('tr');
      if(row) row.cells[0].textContent = `Fat. realizado ${refLabels[1]||'05/2026'}`;
    }
  }
}

/* ══ PAINEL G — ATUALIZA CLIENTE ══ */
function atualizarCliente(){
  const idx = document.getElementById('clienteSelect').value;
  const empty = document.getElementById('clienteEmptyMsg');
  const det   = document.getElementById('clienteDetalhe');
  if(idx===''||!CLIENTES[idx]){ empty.style.display='block'; det.style.display='none'; return; }
  if(!window._init['pg']){ window._init['pg']=true; buildPanel('pg'); }

  const c = CLIENTES[parseInt(idx)];
  const refs = c.refs || [];

  // Sempre ref[0] = 04, ref[1] = 05 — mas usa refs[] para ser dinâmico
  const r0 = refs[0] || {fat:0, pgto:0, ligacoes:0, econ:0, label:'—'};
  const r1 = refs[1] || {fat:0, pgto:0, ligacoes:0, econ:0, label:'—'};

  const aberto0  = Math.max(r0.fat - r0.pgto, 0);
  const inadPct  = r0.fat > 0 ? ((aberto0/r0.fat)*100).toFixed(1)+'%' : 'N/A';

  empty.style.display = 'none';
  det.style.display   = 'block';

  document.getElementById('dNome').textContent   = c.nome;
  document.getElementById('dStatus').textContent = `Situação ref. ${r0.label}: ` + (r0.fat>0 ? c.situacao04 : 'Sem faturamento');

  // KPI cards topo
  document.getElementById('dEconOrcKpi').textContent = num(c.totalEcon) + ' econ.';
  document.getElementById('dOrcado').textContent     = brl(c.fatOrc);
  document.getElementById('dEconRealKpi').textContent= num(c.quantEcon) + ' lig.';
  document.getElementById('dRealizado').textContent  = r0.fat > 0 ? brl(r0.fat) : 'Não faturado';
  document.getElementById('dPago').textContent       = r0.pgto > 0 ? brl(r0.pgto) : 'R$ 0,00';
  document.getElementById('dAberto').textContent     = brl(aberto0);

  // Tabela detalhe
  document.getElementById('dEconOrc').textContent   = num(c.totalEcon) + ' economias';
  document.getElementById('dEconReal').textContent  = num(c.quantEcon) + ' ligações';
  document.getElementById('dFatOrc').textContent    = brl(c.fatOrc);
  document.getElementById('dFatReal').textContent   = r0.fat > 0 ? brl(r0.fat) : 'Não faturado';
  document.getElementById('dFatReal05').textContent = r1.fat > 0 ? brl(r1.fat) : 'Não faturado';
  document.getElementById('dInadPct').textContent   = inadPct;
  document.getElementById('dMotivo').textContent    = c.situacao04 || '–';
  document.getElementById('dDilacao').textContent   = c.obs || '–';

  // Gráfico — todas as refs disponíveis + pgtos
  const COLORS = [CB, CO, CG, '#8e24aa', '#00838f', '#e53935'];
  const fatLabels  = refs.map(r=>`Fat. ${r.label}`);
  const pgtoLabels = refs.map(r=>`Pago ${r.label}`);
  const allLabels  = [...fatLabels, ...pgtoLabels];
  const allData    = [...refs.map(r=>r.fat), ...refs.map(r=>r.pgto)];
  const allBg      = [
    ...refs.map((_,i)=>COLORS[i%COLORS.length].replace('#','').match(/../g).map(h=>parseInt(h,16)).reduce((s,v,i)=>s+(i===0?`rgba(${v},`:(i===1?`${v},`:`${v},0.2)`)),'rgba(')),
    ...refs.map((_,i)=>'rgba(0,137,123,0.2)')
  ];
  const allBorder = [
    ...refs.map((_,i)=>COLORS[i%COLORS.length]),
    ...refs.map(()=>CG)
  ];

  if(chartInstances['cClienteBar']){
    chartInstances['cClienteBar'].data.labels          = allLabels;
    chartInstances['cClienteBar'].data.datasets[0].data       = allData;
    chartInstances['cClienteBar'].data.datasets[0].backgroundColor = allBg;
    chartInstances['cClienteBar'].data.datasets[0].borderColor    = allBorder;
    chartInstances['cClienteBar'].update();
  }
}

/* ══ FILTROS ══ */
function filterTable(motivo,btn){
  document.querySelectorAll('.filter-btn').forEach(b=>b.classList.remove('active-filter'));
  btn.classList.add('active-filter');
  document.querySelectorAll('#tBody tr').forEach(row=>{
    row.style.display=(motivo==='todos'||row.dataset.motivo===motivo)?'':'none';
  });
}
function searchTable(){
  const val=document.getElementById('searchInput').value.toLowerCase();
  document.querySelectorAll('#tBody tr').forEach(row=>{
    row.style.display=row.cells[1].textContent.toLowerCase().includes(val)?'':'none';
  });
}
let sortDir={};
function sortTable(col){
  const tbody=document.getElementById('tBody');
  const rows=Array.from(tbody.querySelectorAll('tr'));
  sortDir[col]=!sortDir[col];
  rows.sort((a,b)=>{
    const va=a.cells[col].textContent.trim(), vb=b.cells[col].textContent.trim();
    const na=parseFloat(va.replace(/[R$. ]/g,'').replace(',','.')),
          nb=parseFloat(vb.replace(/[R$. ]/g,'').replace(',','.'));
    if(!isNaN(na)&&!isNaN(nb)) return sortDir[col]?na-nb:nb-na;
    return sortDir[col]?va.localeCompare(vb,'pt-BR'):vb.localeCompare(va,'pt-BR');
  });
  rows.forEach(r=>tbody.appendChild(r));
}

/* ══ PAINEL DE REF GENÉRICO ══ */
function buildRefPanel(ri){
  const refs   = getRefs();
  const label  = refs[ri] || '—';
  const panelId= `pref_${ri}`;
  const barId  = `cRefBar_${ri}`;
  const kpiId  = `kpiRef_${ri}`;
  const COLORS = [CB, CO, '#00838f', '#8e24aa', '#fb8c00', '#e53935'];
  const cor    = COLORS[ri % COLORS.length];
  const corAlpha = cor + '30';

  const Sr = calcStats(ri);
  const lista = CLIENTES
    .filter(c => (c.refs[ri]||{}).fat > 0)
    .map(c => ({nome: c.nome, fat: c.refs[ri].fat, pgto: c.refs[ri].pgto,
                lig: c.quantEcon, econ: c.totalEcon}))
    .sort((a,b) => b.fat - a.fat);

  // Injeta HTML no painel (já criado por renderRefTabs)
  const panel = document.getElementById(panelId);
  if(!panel) return;
  panel.innerHTML = `
    <div class="section-label">Ref. ${label} — Faturamento por Cliente</div>
    <div class="grid-2-1">
      <div class="chart-card">
        <h3>Faturamento por Cliente — Ref. ${label}</h3>
        <p>${lista.length} clientes faturados · do maior para o menor</p>
        <div class="chart-wrap" style="height:${Math.max(lista.length*28+60,200)}px;">
          <canvas id="${barId}"></canvas>
        </div>
      </div>
      <div style="display:flex;flex-direction:column;gap:14px;" id="${kpiId}"></div>
    </div>`;

  setTimeout(() => {
    destroyChart(barId);
    chartInstances[barId] = new Chart(document.getElementById(barId), {
      type:'bar',
      data:{labels:lista.map(d=>d.nome), datasets:[{
        data: lista.map(d=>d.fat),
        backgroundColor: corAlpha, borderColor: cor,
        borderWidth:2, borderRadius:5
      }]},
      options:{indexAxis:'y', responsive:true, maintainAspectRatio:false,
        layout:{padding:{right:110}},
        plugins:{legend:{display:false}, datalabels:dlMoney(),
          tooltip:{callbacks:{label:ctx=>{
            const d=lista[ctx.dataIndex];
            return [` ${brl(ctx.raw)}`,` ${num(d.lig)} lig. · ${num(d.econ)} econ.`];
          }}}},
        scales:{
          x:{grid:{color:'#edf2f7'}, ticks:{font:{size:9}, callback:v=>`R$ ${(v/1000).toFixed(0)}k`}},
          y:{grid:{display:false},   ticks:{font:{size:9, weight:'600'}}}
        }
      }
    });

    const pctVsOrc = Sr.fat_orc>0 ? ((Sr.fat/Sr.fat_orc-1)*100).toFixed(1) : '–';
    const naoFat   = Sr.total_clientes - Sr.faturados;
    document.getElementById(kpiId).innerHTML = `
      <div class="kpi" style="border-top-color:${cor};">
        <div class="kpi-lbl">Faturamento Total ${label}</div>
        <div class="kpi-val" style="font-size:1.4rem;color:${cor};">${brl(Sr.fat)}</div>
        <div class="kpi-sub">vs orçado ${brl(Sr.fat_orc)}</div>
        ${Sr.fat_orc>0?`<span class="pill pill-green">+${pctVsOrc}% vs orçado</span>`:''}
      </div>
      <div class="kpi">
        <div class="kpi-lbl">Ligações Faturadas</div>
        <div class="kpi-val" style="font-size:1.4rem;">${num(Sr.ligacoes)}</div>
        <div class="kpi-sub">Total carteira: <strong>${num(Sr.total_lig)}</strong> lig.</div>
      </div>
      <div class="kpi teal">
        <div class="kpi-lbl">Economias Faturadas</div>
        <div class="kpi-val" style="font-size:1.4rem;color:#00838f;">${num(Sr.econ_real)}</div>
        <div class="kpi-sub">Total carteira: <strong>${num(Sr.total_econ)}</strong> econ.</div>
      </div>
      <div class="kpi red">
        <div class="kpi-lbl">Clientes sem Faturamento</div>
        <div class="kpi-val" style="font-size:1.4rem;">${Sr.sem_fat.length}</div>
        <div class="kpi-sub">${num(Sr.econ_sem_fat)} econ. · <strong>${brl(Sr.expect_sem_fat)} represados</strong></div>
      </div>
      <div class="kpi purple">
        <div class="kpi-lbl">Clientes Faturados</div>
        <div class="kpi-val" style="font-size:1.4rem;color:#6a1b9a;">${Sr.faturados}</div>
        <div class="kpi-sub">${naoFat} ainda sem faturamento</div>
      </div>`;
  }, 0);
}

/* ══ CRIA ABAS E PAINÉIS DE REF DINAMICAMENTE ══ */
const REF_EMOJIS = ['4️⃣','5️⃣','6️⃣','7️⃣','8️⃣','9️⃣','🔟'];
function renderRefTabs(){
  const refs = getRefs();
  const navTabs = document.getElementById('navTabs');
  const container = document.getElementById('refPanelsContainer');

  // Remove abas de ref antigas
  navTabs.querySelectorAll('.ref-tab-btn').forEach(b => b.remove());
  container.innerHTML = '';

  // Referência de onde inserir (antes do botão Consolidado)
  const peBtn = [...navTabs.querySelectorAll('.tab-btn')]
    .find(b => b.getAttribute('onclick')?.includes("'pe'"));

  refs.forEach((label, ri) => {
    const panelId = `pref_${ri}`;
    const emoji   = REF_EMOJIS[ri] || '📅';

    // Cria aba
    const btn = document.createElement('button');
    btn.className = 'tab-btn ref-tab-btn';
    btn.textContent = `${emoji} Ref. ${label}`;
    btn.setAttribute('onclick', `showPanel('${panelId}',this)`);
    navTabs.insertBefore(btn, peBtn);

    // Cria painel vazio
    const div = document.createElement('div');
    div.id = panelId;
    div.className = 'panel';
    container.appendChild(div);
  });
}

/* ══ PERSISTÊNCIA COM LOCALSTORAGE ══ */
const LS_KEY = 'caiDisponibilidade_v3';

function salvarLS(){
  try{
    localStorage.setItem(LS_KEY, JSON.stringify({
      clientes: CLIENTES,
      data: new Date().toISOString()
    }));
  }catch(e){ console.warn('localStorage indisponível:', e); }
}

function carregarLS(){
  try{
    const raw = localStorage.getItem(LS_KEY);
    if(!raw) return false;
    const obj = JSON.parse(raw);
    if(!obj.clientes || !obj.clientes.length) return false;
    CLIENTES = obj.clientes;
    const dt = new Date(obj.data);
    document.getElementById('headerDate').textContent =
      'Atualizado: ' + dt.toLocaleDateString('pt-BR',{day:'2-digit',month:'long',year:'numeric'});
    document.getElementById('importStatus').textContent =
      `📦 Dados do cache · ${CLIENTES.length} clientes · importados em ${dt.toLocaleTimeString('pt-BR',{hour:'2-digit',minute:'2-digit'})}`;
    return true;
  }catch(e){ return false; }
}

/* ══ RENDERIZAR TUDO ══ */
function renderTudo(){
  renderRefTabs();
  renderRefFilter('refFilterA','pa');
  renderRefFilter('refFilterB','pb');
  renderRefFilter('refFilterC','pc');
  renderRefFilter('refFilterF','pf');
  window._init = {};
  populateSelect();
  salvarLS();
  const activePanel = document.querySelector('.panel.active');
  const activePanelId = activePanel ? activePanel.id : 'pa';
  document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
  const targetPanel = document.getElementById(activePanelId) || document.getElementById('pa');
  if(targetPanel) targetPanel.classList.add('active');
  window._init[activePanelId] = true;
  buildPanel(activePanelId);
}

/* ══ INIT ══ */
const _loaded = carregarLS();
renderRefTabs();
populateSelect();
renderRefFilter('refFilterA','pa');
renderRefFilter('refFilterB','pb');
renderRefFilter('refFilterC','pc');
renderRefFilter('refFilterF','pf');
window._init['pa'] = true;
buildPanel('pa');
</script>
</body>
</html>
