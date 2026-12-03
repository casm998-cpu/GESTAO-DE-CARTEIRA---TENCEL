[index (4).html](https://github.com/user-attachments/files/35841402/index.4.html)[Uploading <!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Gestão de carteira Tencel</title>
<script src="https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2"></script>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.4/dist/chart.umd.min.js"></script>
<style>
:root{--navy:#14283f;--blue:#2563a6;--cyan:#2c9caa;--bg:#f2f5f9;--ink:#1c2d40;--muted:#68788c;--line:#e1e7ef;--white:#fff;--red:#c94c4c;--amber:#c58a24;--green:#27845b}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",Arial,sans-serif}
header{background:linear-gradient(115deg,#14283f,#245d91);color:#fff;padding:23px max(20px,calc((100% - 1450px)/2));display:flex;justify-content:space-between;gap:20px;align-items:center}
h1{font-size:23px;margin:0 0 5px}.subtitle{opacity:.82;font-size:13px}.header-right{font-size:12px;text-align:right;opacity:.9}
.shell{max-width:1450px;margin:20px auto;padding:0 18px}.toolbar,.filters,.panel,.kpi{background:#fff;border:1px solid var(--line);border-radius:12px}
.toolbar{padding:13px 15px;display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:13px}
button,.upload{border:0;border-radius:8px;padding:10px 14px;background:var(--blue);color:#fff;font-weight:650;cursor:pointer;display:inline-flex;align-items:center;gap:7px}
button.secondary{background:#eaf0f6;color:#263d55}button.ghost{background:#fff;border:1px solid var(--line);color:#344b63}
.upload input{display:none}.filemeta{color:var(--muted);font-size:12px;flex:1;min-width:180px}.statusline{font-size:12px;color:var(--green);font-weight:600}
nav{display:flex;gap:5px;overflow:auto;margin:0 0 14px;padding:4px;background:#e7edf4;border-radius:10px}
nav button{background:transparent;color:#53667b;white-space:nowrap;padding:10px 14px}nav button[data-page="finalizing"].active{background:#2563a6;color:#fff;border-color:#1b4e80}nav button.active{background:#fff;color:var(--navy);box-shadow:0 1px 4px #14283f18}
.filters{padding:14px;display:grid;grid-template-columns:repeat(5,minmax(0,1fr));column-gap:12px;row-gap:12px;margin-bottom:14px}
label{display:block;font-size:10px;font-weight:750;color:var(--muted);letter-spacing:.045em;margin-bottom:5px} .filters>div{min-width:0} .filters select,.filters input{width:100%;min-width:0} select,input{width:100%;padding:9px 10px;border:1px solid #dce4ed;border-radius:7px;background:#fff;color:var(--ink);font:inherit;font-size:12px}
.kpis{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:11px;margin-bottom:14px}
.kpi{padding:14px 15px;min-height:94px}.kpi .name{font-size:11px;color:var(--muted);font-weight:650}.kpi .value{font-size:26px;font-weight:750;color:var(--navy);margin-top:5px}.kpi .detail{font-size:10px;color:var(--muted);margin-top:2px}
.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:13px;margin-bottom:14px}.panel{padding:16px;min-width:0}.panel h2,.panel h3{margin:0 0 13px;font-size:15px;color:#233950}.chartbox{height:255px;position:relative}
.page{display:none}.page.active{display:block}.tablepanel{padding:0;overflow:hidden}.tabletop{padding:14px 16px;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap}.tablewrap{overflow:auto;max-height:510px}table{width:100%;border-collapse:collapse;font-size:11px}th{position:sticky;top:0;background:#edf2f7;color:#42566d;text-align:left;z-index:1}td,th{padding:9px 11px;border-bottom:1px solid var(--line);white-space:nowrap;vertical-align:top}td.obs{white-space:normal;min-width:260px;max-width:430px}tbody tr:hover{background:#f7fafd}.tag{display:inline-block;padding:3px 8px;border-radius:20px;font-size:10px;font-weight:700;background:#edf1f5;color:#465a70}.tag.green{background:#e5f4ec;color:#24764f}.tag.red{background:#fdeaea;color:#a53e3e}.tag.amber{background:#fff3dc;color:#936415}.tag.blue{background:#e8f1fc;color:#245b94}
.metricrows{display:grid;grid-template-columns:repeat(2,1fr);gap:12px}.metric{padding:12px;border:1px solid var(--line);border-radius:9px}.metric strong{display:block;font-size:22px;color:var(--navy)}.metric span{color:var(--muted);font-size:11px}
.progress{height:8px;background:#e9eef4;border-radius:20px;overflow:hidden;margin-top:8px}.progress i{display:block;height:100%;background:var(--cyan)}
.notice{padding:11px 13px;background:#eef5fb;border-radius:8px;color:#35516e;font-size:12px;margin-bottom:13px}.empty{padding:45px;text-align:center;color:var(--muted)}.muted{color:var(--muted)}.small{font-size:11px}.two{display:grid;grid-template-columns:1fr 1fr;gap:13px}
@media(max-width:1050px){.kpis{grid-template-columns:repeat(3,1fr)}.filters{grid-template-columns:repeat(3,1fr)}}
@media(max-width:650px){header{display:block}.header-right{text-align:left;margin-top:8px}.kpis{grid-template-columns:repeat(2,1fr)}.filters{grid-template-columns:repeat(2,1fr)}.grid,.two{grid-template-columns:1fr}.shell{padding:0 10px}.kpi .value{font-size:23px}}

.editbar{display:flex;gap:8px;align-items:center;flex-wrap:wrap;padding:12px 16px;border-bottom:1px solid var(--line);background:#fbfcfe}
.editbar .hint{font-size:11px;color:var(--muted);flex:1;min-width:180px}
.editcell{min-width:115px;padding:6px 7px;font-size:11px;border:1px solid transparent;background:transparent;border-radius:5px}
.editcell:hover,.editcell:focus{border-color:#9bb9d8;background:#fff;outline:none}
.editcell.wide{min-width:210px}.editcell.date{min-width:130px}
.projects-table{min-width:1740px}.projects-table th:nth-child(2),.projects-table td:nth-child(2){width:105px;max-width:105px}.projects-table .project-compact{width:88px;min-width:88px;max-width:88px;padding-left:4px;padding-right:4px}.projects-table th:nth-child(3),.projects-table td:nth-child(3){width:75px;min-width:75px;max-width:75px}.projects-table .city-roomy{width:190px;min-width:190px}.projects-table th:nth-child(11),.projects-table th:nth-child(12){min-width:145px}.projects-table .money-input{width:135px;min-width:135px}
td.actions{position:sticky;right:0;background:#fff}
.type-maint{background:#fff0d9;color:#87570a}.type-works{background:#e5f0ff;color:#245b94}
.rowbtn{padding:6px 9px;font-size:10px}.row-delete{background:#fdeaea;color:#a53e3e}
.status-cell{font-weight:750;border-radius:5px;padding:6px 8px;min-width:165px}
.status-cancelado{background:#8b0000!important;color:#fff!important}
.status-suspenso{background:#f4a6a6!important;color:#651515!important}
.status-finalizar{background:#b9dcff!important;color:#123b63!important}
.status-viabilidade{background:#d9c2f0!important;color:#45206b!important}
.status-reprogramar{background:#222!important;color:#fff!important}
.status-pend-programacao{background:#123b70!important;color:#fff!important}
.status-programacao-parcial{background:#f4a340!important;color:#492600!important}
.status-executado{background:#176b3a!important;color:#fff!important}
.projects-table{min-width:2250px;table-layout:fixed}.projects-table th,.projects-table td{padding:10px 9px;vertical-align:middle;text-align:left}.projects-table th{white-space:normal;line-height:1.25}.projects-table td{white-space:normal}.projects-table th:last-child,.projects-table td:last-child{width:330px;min-width:330px}.projects-table th:last-child{padding-left:16px;padding-right:16px}.projects-table th:nth-child(17),.projects-table td:nth-child(17){width:360px!important;min-width:360px!important;max-width:360px!important}.projects-table th:nth-child(17){text-align:left;white-space:normal;overflow-wrap:anywhere}.projects-table .editcell{box-sizing:border-box;max-width:100%;min-width:0;width:100%;padding:7px 8px}.projects-table td.actions{white-space:nowrap;text-align:center}.projects-table td.computed{text-align:center}.projects-table th:nth-child(1),.projects-table td:nth-child(1){width:130px}.projects-table th:nth-child(2),.projects-table td:nth-child(2){width:145px}.projects-table th:nth-child(3),.projects-table td:nth-child(3){width:115px}.projects-table th:nth-child(4),.projects-table td:nth-child(4){width:70px}.projects-table th:nth-child(5),.projects-table td:nth-child(5){width:230px}.projects-table th:nth-child(6),.projects-table td:nth-child(6){width:140px}.projects-table th:nth-child(7),.projects-table td:nth-child(7){width:95px}.projects-table th:nth-child(8),.projects-table td:nth-child(8){width:190px}.projects-table th:nth-child(9),.projects-table td:nth-child(9){width:125px}.projects-table th:nth-child(10),.projects-table td:nth-child(10){width:90px}.projects-table th:nth-child(11),.projects-table td:nth-child(11){width:110px}.projects-table th:nth-child(12),.projects-table td:nth-child(12){width:75px}.projects-table th:nth-child(13),.projects-table td:nth-child(13){width:130px}.projects-table th:nth-child(14),.projects-table td:nth-child(14){width:115px}.projects-table th:nth-child(15),.projects-table td:nth-child(15){width:115px}.projects-table th:nth-child(16),.projects-table td:nth-child(16){width:145px}.projects-table th:nth-child(17),.projects-table td:nth-child(17){width:85px}
.projects-table th:nth-child(2),.projects-table td:nth-child(2){min-width:145px;width:145px}
.projects-table td:nth-child(2) .editcell{min-width:135px;width:135px}
.projects-table th,.projects-table td{vertical-align:middle}
.projects-table th:nth-child(4),.projects-table td:nth-child(4){min-width:340px;width:340px}
.projects-table .reference-roomy{min-width:325px;width:325px;max-width:325px}
.projects-table td:nth-child(3) .editcell{width:62px;min-width:62px;max-width:62px;padding-left:4px;padding-right:4px}
.projects-table .project-type-roomy{min-width:205px;width:205px}
.projects-table .year-cell{min-width:75px;text-align:center}
#page-projects .tablewrap{max-height:650px}
@media(max-width:650px){.editbar{align-items:stretch}.formgrid{grid-template-columns:repeat(2,minmax(0,1fr))}.formgrid .span4{grid-column:1/-1}}
.newproject{display:none;padding:16px;border-bottom:1px solid var(--line);background:#f8fafc}.newproject.open{display:block}.formgrid{display:grid;grid-template-columns:repeat(4,minmax(150px,1fr));gap:10px}.formgrid .span2{grid-column:span 2}.formgrid .span4{grid-column:1/-1}.form-actions{display:flex;gap:8px;flex-wrap:wrap;margin-top:12px}.bulkbox{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-top:12px;padding-top:12px;border-top:1px dashed var(--line)}.bulkbox input[type=file]{max-width:290px}.service-tabs{display:flex;gap:9px;margin:0 0 12px;flex-wrap:wrap}.service-tab{background:#e8edf3;color:#344b63;border:2px solid transparent;padding:11px 17px;border-radius:10px}.service-tab span{display:inline-flex;min-width:24px;justify-content:center;margin-left:7px;padding:2px 7px;border-radius:20px;background:#fff;font-size:11px}.service-tab.active{background:#fff;border-color:#2563a6;color:#14283f;box-shadow:0 2px 7px #14283f14}.service-tab.maintenance.active{border-color:#d39a37}.service-tab.works.active{border-color:#2563a6}
.money-input{min-width:125px;text-align:right}.final-kpis{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:11px;margin:12px 0}.final-table th{background:#2563a6!important;color:#fff!important;border-color:#1b4e80}.final-table tfoot td{background:#fff0c2;font-weight:800;border-top:2px solid #d7bd72}.final-table input{min-width:115px;padding:6px;font-size:11px}.final-table input.money-input{min-width:130px;text-align:right}@media(max-width:800px){.final-kpis{grid-template-columns:repeat(2,1fr)}}

/* Ajuste fino das colunas iniciais da tabela de projetos */
.projects-table th:nth-child(3),.projects-table td:nth-child(3){width:230px;min-width:230px;max-width:230px}
.projects-table td:nth-child(3) .editcell{width:215px;min-width:215px;max-width:215px;padding-left:7px;padding-right:7px}
.projects-table th:nth-child(4),.projects-table td:nth-child(4){width:78px;min-width:78px;max-width:78px}
.projects-table td:nth-child(4) .editcell{width:68px;min-width:68px;max-width:68px;padding-left:5px;padding-right:5px}
.projects-table th:nth-child(5),.projects-table td:nth-child(5){width:150px;min-width:150px;max-width:150px}
.projects-table td:nth-child(5) .money-input{width:135px;min-width:135px}
.projects-table th:nth-child(7),.projects-table td:nth-child(7){width:325px;min-width:325px;max-width:325px}

.brand-lockup{display:flex;align-items:center;gap:16px;min-width:0}.brand-logo{display:block;width:150px;height:auto;max-height:58px;object-fit:contain;background:#fff;border-radius:7px;padding:6px 8px;flex:0 0 auto}
@media(max-width:650px){.brand-lockup{align-items:flex-start;gap:11px}.brand-logo{width:118px;max-height:48px}.brand-lockup h1{font-size:19px}}

/* Alinhamento final das tabelas e filtros independentes */
.projects-table{min-width:2100px;table-layout:fixed}.projects-table th,.projects-table td{box-sizing:border-box;padding:10px 8px;vertical-align:middle}.projects-table th{white-space:normal;line-height:1.25;text-align:center}.projects-table td{white-space:normal}.projects-table .editcell{box-sizing:border-box;width:100%;min-width:0;max-width:100%;height:34px;padding:6px 7px}.projects-table textarea.editcell{height:54px;min-height:54px;resize:vertical;white-space:normal}.projects-table .obs-edit{min-width:190px}.table-observation,.cycle-issue{box-sizing:border-box;width:100%;min-width:190px;min-height:52px;padding:7px;border:1px solid var(--line);border-radius:6px;font:inherit;resize:vertical;background:#fff;color:inherit}.projects-table td.computed{text-align:center;white-space:nowrap}.projects-table td.actions{text-align:center;white-space:nowrap}.independent-filter{min-width:190px;padding:9px 11px;border:1px solid var(--line);border-radius:8px;background:#fff;color:var(--ink)}.finance-table{min-width:760px}.finance-table th,.finance-table td{text-align:right;vertical-align:middle;padding:11px 14px}.finance-table th:first-child,.finance-table td:first-child,.finance-table th:nth-child(2),.finance-table td:nth-child(2){text-align:left}.finance-table input.money-input{box-sizing:border-box;width:170px;min-width:150px;text-align:right}.final-table input.money-input{box-sizing:border-box;width:155px;min-width:135px;text-align:right}#finance-cycle-filter,#finalizing-cycle-filter{min-width:190px;padding:9px 11px;border:1px solid var(--line);border-radius:8px;background:#fff}

/* Ajustes finais solicitados: Referência mais ampla e PI compacto */
.projects-table th:nth-child(5),.projects-table td:nth-child(5){width:270px!important;min-width:270px!important;max-width:270px!important}
.projects-table td:nth-child(5) .editcell{width:100%!important;min-width:0!important;max-width:100%!important}
.projects-table th:nth-child(7),.projects-table td:nth-child(7){width:125px!important;min-width:125px!important;max-width:125px!important}
.projects-table td:nth-child(7) .editcell{width:100%!important;min-width:0!important;max-width:100%!important}
/* Controle financeiro: colunas proporcionais, alinhamento consistente e campos confortáveis */
.finance-table{width:100%;min-width:820px;table-layout:fixed}
.finance-table th,.finance-table td{padding:12px 18px;vertical-align:middle}
.finance-table th:nth-child(1),.finance-table td:nth-child(1){width:20%;text-align:center}
.finance-table th:nth-child(2),.finance-table td:nth-child(2){width:24%;text-align:left}
.finance-table th:nth-child(3),.finance-table td:nth-child(3),.finance-table th:nth-child(4),.finance-table td:nth-child(4){width:28%;text-align:right}
.finance-table input.money-input{width:100%;max-width:230px;min-width:160px;height:36px;padding:8px 12px;margin-left:auto;border:1px solid #dce4ed;border-radius:7px;background:#fff}
.finance-table tfoot td{font-weight:750;background:#f3f7fb}
.projects-table thead .column-filters th{top:38px;background:#f7f9fc;z-index:2;padding:5px 6px}
.projects-table .column-filters input,.projects-table .column-filters select{width:100%;min-width:0;box-sizing:border-box;padding:6px 5px;font-size:10px;height:30px}
.projects-table .column-filters .date-filter{display:flex;flex-direction:column;gap:4px;min-width:115px}
.projects-table .column-filters .date-filter select{font-size:9px}
</style>
<style>
/* Identificação visual dos projetos por situação */
.final-table tr.project-executed td{background:#e5f4e8!important;color:#185c2b}
.final-table tr.project-to-finalize td{background:#fff6d8!important;color:#76520b}
.final-table tr.project-executed:hover td{background:#d8eedf!important}
.final-table tr.project-to-finalize:hover td{background:#ffefbd!important}
.tag.green{background:#d4edda;color:#17612b;border:1px solid #b7dfc1}
</style>
</head><body>
<header><div class="brand-lockup"><img class="brand-logo" src="data:image/png;base64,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" alt="Logo Tencel Engenharia"><div><h1>Gestão de carteira Tencel</h1><div class="subtitle">Painel integrado de carteira, programação, pendências, execução e metas</div></div></div><div class="header-right"><div id="updated">Aguardando planilha Excel</div><div>Gestão operacional e gerencial</div></div></header>
<div id="cloudBar" style="max-width:1500px;margin:12px auto 0;padding:10px 16px;background:#fff;border:1px solid #dbe4ee;border-radius:10px;display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;font-size:13px">
 <span><strong id="cloudStatus">Conectando ao banco de dados...</strong><span id="cloudDetail" style="margin-left:8px;color:#68788c">Aguarde o carregamento da carteira.</span></span>
 <span style="display:flex;gap:8px"><button id="cloudLogin" class="secondary">Entrar como administrador</button><button id="cloudLogout" class="ghost" style="display:none">Sair</button></span>
</div>
<main class="shell">
<section class="toolbar">
<label class="upload">📁 Importar / atualizar Excel<input type="file" id="file" accept=".xlsx,.xls,.csv"></label>
<button class="secondary" id="clear">Limpar filtros</button><button class="ghost" id="resetPortfolio" title="Apaga projetos, metas e valores financeiros da carteira compartilhada">Zerar carteira</button><button class="ghost" id="export">⬇ Exportar visão filtrada (CSV)</button><button class="ghost" id="exportXlsx">⬇ Exportar Excel</button>
<div class="filemeta" id="filemeta">Importe sua planilha para adicionar projetos à carteira. Na aba Manutenção RD ou Obras RD, os registros serão classificados automaticamente; o total geral soma as duas carteiras.</div>
</section>
<div class="service-tabs" role="tablist" aria-label="Separação da carteira RD">
<button class="service-tab active" data-service="">Todas as carteiras <span id="count-all">0</span></button>
<button class="service-tab maintenance" data-service="Manutenção RD">Manutenção RD <span id="count-maint">0</span></button>
<button class="service-tab works" data-service="Obras RD">Obras RD <span id="count-works">0</span></button>
</div>
<nav>
<button class="active" data-page="overview">Visão geral</button><button data-page="programming">Programação</button><button data-page="pending">Pendências</button><button data-page="execution">Execução</button><button data-page="finalizing">Projetos por ciclo</button><button data-page="targets">Metas e prazos</button><button data-page="projects">Carteira de projetos</button><button data-page="finance">Controle financeiro</button>
</nav>
<section class="filters">
<div><label>PESQUISA LIVRE</label><input id="q" placeholder="Projeto, cidade ou observação"></div>
<div><label>TIPO DE SERVIÇO</label><select id="f-type"><option value="">Todos</option><option>Manutenção RD</option><option>Obras RD</option><option>Não classificado</option></select></div>
<div><label>CIDADE</label><select id="f-city"><option value="">Todas</option></select></div>
<div><label>SITUAÇÃO</label><select id="f-status"><option value="">Todas</option></select></div><div><label>STATUS SGO</label><select id="f-statusSGO"><option value="">Todos</option></select></div><div><label>DATA DE CONCLUSÃO</label><input id="f-doneDate" type="date" aria-label="Filtrar por data de conclusão"></div><div><label>TIPO DE PROJETO</label><select id="f-projectType"><option value="">Todos</option></select></div>
<div><label>REFERÊNCIA</label><select id="f-reference"><option value="">Todas</option></select></div>
<div><label>PI / PARCEIRA</label><select id="f-pi"><option value="">Todas</option></select></div>
<div><label>CICLO</label><select id="f-cycle"><option value="">Todos</option></select></div>
<div><label>FOTOS ANEXADAS</label><select id="f-photos"><option value="">Todas</option><option>SIM</option><option>NÃO</option></select></div>
</section>
<div id="noData" class="panel empty">Importe a planilha Excel para iniciar. O sistema lê a aba <b>RESUMO</b> e, quando disponível, procura informações complementares de metas nas demais abas.</div>
<div id="app" style="display:none">
<section class="page active" id="page-overview">
<div class="kpis">
<div class="kpi"><div class="name">TOTAL NA CARTEIRA</div><div class="value" id="k-total">0</div><div class="detail">Projetos após filtros</div></div>
<div class="kpi"><div class="name">EXECUTADOS</div><div class="value" id="k-done">0</div><div class="detail" id="k-done-pct">0% da carteira</div></div>
<div class="kpi"><div class="name">EM TRATATIVA</div><div class="value" id="k-open">0</div><div class="detail">Exclui executados e cancelados</div></div>
<div class="kpi"><div class="name">CANCELADOS</div><div class="value" id="k-cancel">0</div><div class="detail">Projetos cancelados</div></div>
<div class="kpi"><div class="name">PRAZOS VENCIDOS</div><div class="value" id="k-overdue">0</div><div class="detail">Não executados / não cancelados</div></div>
<div class="kpi"><div class="name">FOTOS ANEXADAS</div><div class="value" id="k-photos">0%</div><div class="detail">Registros com fotos = SIM</div></div>
</div>
<div class="grid"><div class="panel"><h3>Distribuição por situação</h3><div class="chartbox"><canvas id="c-status"></canvas></div></div><div class="panel"><h3>Carteira por ciclo</h3><div class="chartbox"><canvas id="c-cycle"></canvas></div></div><div class="panel"><h3>Projetos por PI / parceira</h3><div class="chartbox"><canvas id="c-pi"></canvas></div></div><div class="panel"><h3>Projetos por cidade – 12 maiores</h3><div class="chartbox"><canvas id="c-city"></canvas></div></div></div>
</section>
<section class="page" id="page-programming">
<div class="kpis">
<div class="kpi"><div class="name">FINALIZAR</div><div class="value" id="p-final">0</div></div><div class="kpi"><div class="name">REPROGRAMAR</div><div class="value" id="p-reprog">0</div></div><div class="kpi"><div class="name">SEM CICLO DEFINIDO</div><div class="value" id="p-nocycle">0</div></div><div class="kpi"><div class="name">COM CICLO DEFINIDO</div><div class="value" id="p-cycle">0</div></div>
</div>
<div class="notice">Visão indicativa baseada na coluna SITUAÇÃO e no preenchimento de CICLO. Confirme os critérios internos de aptidão antes de liberar uma programação.</div>

<div class="grid"><div class="panel"><h3>Projetos por situação de programação</h3><div class="chartbox"><canvas id="c-prog"></canvas></div></div><div class="panel"><h3>Projetos por ciclo e situação</h3><div class="chartbox"><canvas id="c-progcycle"></canvas></div></div></div>
<div class="panel tablepanel"><div class="tabletop" style="display:flex;align-items:end;justify-content:space-between;gap:12px;flex-wrap:wrap"><div><h3>Projetos a finalizar</h3><span class="small muted" id="progcount"></span></div><div><label for="programming-cycle-filter">CICLO</label><select id="programming-cycle-filter" class="independent-filter"><option value="">Todos os ciclos</option></select></div></div><div class="tablewrap"><table><thead><tr><th>Projeto</th><th>Cidade</th><th>PI</th><th>Ciclo</th><th>Situação</th><th>Data de conclusão</th><th>Observação</th></tr></thead><tbody id="progtable"></tbody></table></div></div>
</section>
<section class="page" id="page-pending">
<div class="kpis"><div class="kpi"><div class="name">TOTAL DE PENDÊNCIAS</div><div class="value" id="b-total">0</div></div><div class="kpi"><div class="name">INDIVIDUAIS</div><div class="value" id="b-individual">0</div></div><div class="kpi"><div class="name">MASSIVAS</div><div class="value" id="b-massive">0</div></div><div class="kpi"><div class="name">COM PROJETO / REFERÊNCIA</div><div class="value" id="b-linked">0</div></div></div>
<div class="grid"><div class="panel"><h3>Motivos / observações mais recorrentes</h3><div class="chartbox"><canvas id="c-reasons"></canvas></div></div><div class="panel"><h3>Pendências por PI / parceira</h3><div class="chartbox"><canvas id="c-pendingpi"></canvas></div></div></div>

<div class="panel" id="manual-pending-panel">
 <div class="tabletop"><h3>Controle de pendências avulsas</h3><span class="small muted">Registre pendências massivas ou individuais</span></div>
 <div class="filters" style="margin:0;box-shadow:none">
  <div><label>TIPO</label><select id="manual-pending-type"><option>Individual</option><option>Massiva</option></select></div>
  <div><label>PROJETO / REFERÊNCIA (OPCIONAL)</label><input id="manual-pending-project" placeholder="Número do projeto ou referência"></div>
  <div><label>RESPONSÁVEL / PI (OPCIONAL)</label><input id="manual-pending-owner" placeholder="PI ou responsável"></div>
  <div><label>DATA</label><input id="manual-pending-date" type="date"></div>
  <div style="grid-column:1/-1"><label>DESCRIÇÃO DA PENDÊNCIA</label><input id="manual-pending-description" placeholder="Descreva a pendência para acompanhamento"></div>
 </div>
 <div style="padding:0 14px 14px;display:flex;gap:8px;flex-wrap:wrap"><button id="add-manual-pending" type="button">+ Adicionar pendência</button><button id="clear-manual-pendings" class="ghost" type="button">Zerar todas as pendências</button></div>
 <div class="tablewrap"><table><thead><tr><th>Tipo</th><th>Projeto / referência</th><th>Responsável / PI</th><th>Data</th><th>Pendência</th><th>Ação</th></tr></thead><tbody id="manual-pending-table"></tbody></table></div>
</div>

</section>
<section class="page" id="page-execution">
<div class="kpis"><div class="kpi"><div class="name">EXECUTADOS</div><div class="value" id="e-done">0</div></div><div class="kpi"><div class="name">NÃO EXECUTADOS</div><div class="value" id="e-open">0</div></div><div class="kpi"><div class="name">EXECUTADOS COM FOTOS</div><div class="value" id="e-photo">0%</div></div><div class="kpi"><div class="name">EXECUTADOS SEM DATA</div><div class="value" id="e-nodate">0</div></div><div class="kpi"><div class="name">CANCELADOS</div><div class="value" id="e-cancel">0</div></div><div class="kpi"><div class="name">TAXA DE EXECUÇÃO*</div><div class="value" id="e-rate">0%</div><div class="detail">Executados / não cancelados</div></div></div>
<div class="grid"><div class="panel"><h3>Execução por PI / parceira</h3><div class="chartbox"><canvas id="c-execpi"></canvas></div></div><div class="panel"><h3>Execução por ciclo</h3><div class="chartbox"><canvas id="c-execcycle"></canvas></div></div></div>
<div class="panel tablepanel"><div class="tabletop"><h3>Projetos em execução</h3><span class="small muted" id="execcount"></span></div><div class="tablewrap"><table><thead><tr><th>Projeto</th><th>Cidade</th><th>PI</th><th>Situação</th><th>Data de conclusão</th><th>Ciclo</th><th>Fotos</th><th>Observação</th></tr></thead><tbody id="exectable"></tbody></table></div></div>
</section>
<section class="page" id="page-finalizing">
<div class="notice">Acompanhamento dos projetos por ciclo, incluindo projetos em andamento para finalização e projetos já finalizados. A lista é ordenada da data mais antiga para a mais recente. Os valores de orçamento e As Built podem ser editados diretamente na tabela.</div>
<div class="final-kpis">
 <div class="kpi"><div class="name">PROJETOS POR CICLO</div><div class="value" id="f-count">0</div><div class="detail">Conforme o ciclo selecionado</div></div>
 <div class="kpi"><div class="name">PROJETOS FINALIZADOS</div><div class="value" id="f-done">0</div><div class="detail">Status executado / concluído</div></div>
 <div class="kpi"><div class="name">PROJETOS A FINALIZAR</div><div class="value" id="f-tofinish">0</div><div class="detail">Em execução ou pendentes de finalização</div></div>
 <div class="kpi"><div class="name">VALOR ORÇAMENTÁRIO</div><div class="value" id="f-budget">R$ 0,00</div><div class="detail">Soma dos projetos listados</div></div>
 <div class="kpi"><div class="name">VALOR AS BUILT</div><div class="value" id="f-asbuilt">R$ 0,00</div><div class="detail">Valores informados na tabela</div></div>
 <div class="kpi"><div class="name">AS BUILT PENDENTE</div><div class="value" id="f-pending">0</div><div class="detail">Projetos sem valor de As Built</div></div>
</div>
<div class="panel tablepanel">
 <div class="tabletop"><h3>Projetos por ciclo</h3><div><label for="finalizing-cycle-filter">FILTRAR ESTA ABA POR CICLO</label><select id="finalizing-cycle-filter"><option value="">Todos os ciclos</option></select></div><span class="small muted" id="finalizing-count">0 projetos</span></div>
 <div class="editbar"><span class="hint">Edite o As Built e registre o imprevisto quando o projeto não for finalizado dentro do ciclo.</span><button class="secondary rowbtn" id="saveFinalizing">Salvar valores</button><button class="ghost rowbtn" id="exportFinalizing">Exportar esta aba para Excel</button></div>
 <div class="tablewrap"><table class="final-table"><thead><tr><th>PROJETOS</th><th>STATUS</th><th>TIPO</th><th>CICLO</th><th>DATA DE CONCLUSÃO</th><th>VALOR ORÇ.</th><th>VALOR AS BUILT</th><th>IMPREVISTO / MOTIVO DA NÃO FINALIZAÇÃO</th></tr></thead><tbody id="finalizingTable"></tbody><tfoot><tr><td id="ft-total-projects">Total: 0</td><td>—</td><td>—</td><td>—</td><td>—</td><td id="ft-budget">R$ 0,00</td><td id="ft-asbuilt">R$ 0,00</td><td>—</td></tr></tfoot></table></div>
</div>
</section>
<section class="page" id="page-targets">
<div class="notice">Os prazos são calculados a partir de DATA REGULATÓRIA em relação à data atual do computador. A meta é lida da aba de metas, se existir informação tabular reconhecível. Confira os valores importados antes de utilizá-los em reporte oficial.</div>
<div class="kpis"><div class="kpi"><div class="name">VENCIDOS</div><div class="value" id="t-overdue">0</div></div><div class="kpi"><div class="name">VENCEM EM ATÉ 15 DIAS</div><div class="value" id="t-15">0</div></div><div class="kpi"><div class="name">VENCEM EM 16 A 30 DIAS</div><div class="value" id="t-30">0</div></div><div class="kpi"><div class="name">ACIMA DE 30 DIAS</div><div class="value" id="t-30plus">0</div></div><div class="kpi"><div class="name">SEM DATA REGULATÓRIA</div><div class="value" id="t-nodate">0</div></div><div class="kpi"><div class="name">META IDENTIFICADA</div><div class="value" id="t-target">—</div><div class="detail" id="t-targetlabel">Aba de metas</div></div></div>
<div class="grid"><div class="panel"><h3>Faixas de prazo regulatório</h3><div class="chartbox"><canvas id="c-deadline"></canvas></div></div><div class="panel"><h3>Projetos por mês de ciclo</h3><div class="chartbox"><canvas id="c-month"></canvas></div></div></div>
<div class="panel"><h3>Leitura de metas da planilha</h3><div id="targetinfo" class="small muted">Nenhuma meta tabular identificada. A aba RESUMO continua sendo utilizada normalmente.</div></div>
</section>
<section class="page" id="page-projects">
<div class="panel tablepanel"><div class="tabletop"><h3>Carteira editável de projetos</h3><span class="small muted" id="allcount"></span></div>
<div class="editbar"><button id="addProject" class="rowbtn">＋ Inserir novo projeto</button><button id="saveLocal" class="secondary rowbtn">Salvar alterações</button><span class="hint" id="saveInfo">Edite diretamente na tabela ou cadastre projetos individualmente/em lote.</span></div>
<div class="newproject" id="newProjectPanel">
 <h3 style="margin:0 0 12px">Cadastro de projeto</h3>
 <div class="formgrid">
  <div><label>TIPO DE SERVIÇO *</label><select id="np-type" required><option value="">Selecione</option><option>Manutenção RD</option><option>Obras RD</option></select></div>
  <div><label>Nº / CÓDIGO DO PROJETO *</label><input id="np-project" required placeholder="Ex.: 430150000"></div>
  <div><label>PROJ</label><select id="np-proj"><option value="">Selecione</option><option value="V1">V1</option><option value="V2">V2</option></select></div>
  <div><label>STATUS SGO</label><input id="np-statusSGO" placeholder="Status no SGO"></div>
  <div class="span2"><label>REFERÊNCIA</label><input id="np-reference" placeholder="Referência do projeto"></div>
  <div><label>TIPO DE PROJETO</label><input id="np-projectType" placeholder="Ex.: EXTENSÃO DE REDE BT"></div>
  <div><label>CIDADE *</label><input id="np-city" required placeholder="Cidade"></div>
  <div><label>PI / PARCEIRA</label><input id="np-pi" placeholder="Parceira / PI"></div>
  <div><label>DATA REGULATÓRIA</label><input id="np-reg" type="date"></div>
  <div><label>PRAZO</label><input id="np-deadline" placeholder="Ex.: 30 dias / data"></div>
  <div><label>DATA DE CONCLUSÃO</label><input id="np-doneDate" type="date"></div>
  <div><label>CICLO</label><input id="np-cycle" placeholder="Ex.: JAN-2027"></div>
  <div><label>SITUAÇÃO *</label><select id="np-status" required><option>EM VIABILIDADE</option><option>PEND PROGRAMAÇÃO</option><option>PROGRAMAÇÃO PARCIAL</option><option>FINALIZAR</option><option>REPROGRAMAR</option><option>SUSPENSO</option><option>EXECUTADO</option><option>CANCELADO</option></select></div>
  <div><label>FOTOS ANEXADAS?</label><select id="np-photos"><option>NÃO</option><option>SIM</option></select></div>
  <div class="span2"><label>OBSERVAÇÃO / PENDÊNCIA</label><input id="np-obs" placeholder="Descreva informações relevantes"></div>
 </div>
 <div class="form-actions"><button id="saveNewProject">Adicionar à carteira</button><button id="cancelNewProject" class="secondary">Cancelar</button></div>
 <div class="bulkbox"><div><strong>Cadastro massivo</strong><div class="small muted">Importe Excel ou CSV com vários projetos de uma só vez. A carteira selecionada define o tipo de todos os registros importados.</div></div><input id="bulkFile" type="file" accept=".xlsx,.xls,.csv"><button id="bulkImport" class="secondary">Importar projetos em lote</button><button id="downloadTemplate" class="ghost">Baixar modelo Excel</button></div>
 <div id="bulkInfo" class="small muted" style="margin-top:8px"></div>
</div>
<div class="tablewrap"><table class="projects-table"><thead><tr><th>PROJETO</th><th>TIPO DE SERVIÇO</th><th>STATUS SGO</th><th>PROJ</th><th>REFERÊNCIA</th><th>CIDADE</th><th>PI</th><th>TIPO DE PROJETO</th><th>DATA REGULATÓRIA</th><th>DIAS RESTANTES</th><th>PRAZO</th><th>ANO</th><th>DATA DE CONCLUSÃO</th><th>CICLO</th><th>FOTOS ANEXADAS?</th><th>SITUAÇÃO</th><th>OBSERVAÇÃO</th></tr>
<tr class="column-filters">
<th><select multiple size="1" data-col-filter="project" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="type" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="statusSGO" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="proj" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="reference" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="city" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="pi" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="projectType" title="Selecione uma ou mais opções"></select></th>
<th><div class="date-filter"><select multiple size="1" data-col-filter="reg" title="Selecione uma ou mais datas"></select><select data-date-sort="reg"><option value="">Ordenar data</option><option value="asc">Mais antigo → mais novo</option><option value="desc">Mais novo → mais antigo</option></select></div></th>
<th><select multiple size="1" data-col-filter="days" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="deadline" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="year" title="Selecione uma ou mais opções"></select></th>
<th><div class="date-filter"><select multiple size="1" data-col-filter="doneDate" title="Selecione uma ou mais datas"></select><select data-date-sort="doneDate"><option value="">Ordenar data</option><option value="asc">Mais antigo → mais novo</option><option value="desc">Mais novo → mais antigo</option></select></div></th>
<th><select multiple size="1" data-col-filter="cycle" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="photos" title="Selecione uma ou mais opções"></select></th>
<th><select multiple size="1" data-col-filter="status" title="Selecione uma ou mais opções"></select></th><th></th></tr></thead><tbody id="alltable"></tbody></table></div></div>
</section>
<section class="page" id="page-finance">
 <div class="kpis">
  <div class="kpi"><div class="name">TOTAL VALOR ORÇADO</div><div class="value" id="finance-total-budget">R$ 0,00</div></div>
  <div class="kpi"><div class="name">TOTAL VALOR AS BUILT</div><div class="value" id="finance-total-asbuilt">R$ 0,00</div></div>
  <div class="kpi"><div class="name">PROJETOS COM VALORES</div><div class="value" id="finance-count">0</div></div>
 </div>
 <div class="panel tablepanel"><div class="tabletop"><h3>Controle financeiro por projeto</h3><span class="small muted" id="finance-count-label"></span></div>
 <div class="tabletop"><div><label for="finance-cycle-filter">FILTRAR GRÁFICO POR CICLO</label><select id="finance-cycle-filter"><option value="">Todos os ciclos</option></select></div></div>
 <div class="panel"><h3>Comparativo de valor orçado xindex (4).html…]()






