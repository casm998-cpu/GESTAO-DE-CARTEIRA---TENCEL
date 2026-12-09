[index_gestao_carteira_tencel_otimizado.html](https://github.com/user-attachments/files/36128671/index_gestao_carteira_tencel_otimizado.html)[Uploading index_gestao_carteira_tencel_otimizado.html…]<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Gestão de Carteira Tencel</title>\n<link rel="icon" type="image/svg+xml" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='14' fill='%23ed7416'/%3E%3Cpath d='M13 48h38' stroke='white' stroke-width='4' stroke-linecap='round'/%3E%3Crect x='16' y='32' width='7' height='12' rx='2' fill='white'/%3E%3Crect x='28' y='23' width='7' height='21' rx='2' fill='white'/%3E%3Crect x='40' y='14' width='7' height='30' rx='2' fill='white'/%3E%3Cpath d='m15 25 12-7 10 2 13-9' fill='none' stroke='%23171717' stroke-width='3.5' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E">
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
/* Pendências: observações multilinha com quebra automática, no padrão da carteira. */
#page-pending #pending-description{box-sizing:border-box;width:100%;min-height:58px;padding:8px;border:1px solid var(--line);border-radius:6px;font:inherit;font-size:12px;line-height:1.4;resize:vertical;white-space:pre-wrap;overflow-wrap:anywhere;word-break:break-word;background:#fff;color:inherit}
#page-pending .pending-obs{box-sizing:border-box;width:100%;min-width:270px;max-width:460px;min-height:58px;height:58px;padding:8px;border:1px solid var(--line);border-radius:6px;font:inherit;font-size:11px;line-height:1.4;resize:vertical;white-space:pre-wrap;overflow-wrap:anywhere;word-break:break-word;background:#fff;color:inherit}
#page-pending .obs-cell{min-width:285px;width:310px;max-width:460px;white-space:normal}
#page-pending .pending-kpis{grid-template-columns:repeat(4,minmax(0,1fr))}
#page-pending .pending-charts{grid-template-columns:repeat(2,minmax(0,1fr))}
@media(max-width:650px){#page-pending .pending-kpis{grid-template-columns:repeat(2,minmax(0,1fr))}#page-pending .pending-charts{grid-template-columns:1fr}}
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
.table-load-more{display:flex;justify-content:center;align-items:center;padding:10px;color:var(--muted);font-size:11px}.table-load-more button{padding:8px 14px;border:1px solid var(--line);border-radius:7px;background:#fff;color:var(--ink);font-weight:700;cursor:pointer}.table-load-more button:hover{border-color:#ed7416}

.health-grid{grid-template-columns:repeat(3,minmax(0,1fr))}
#page-health .kpi .value{overflow-wrap:anywhere}
#page-health a{color:#d96b12;font-weight:650}
@media(max-width:850px){.health-grid{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media(max-width:520px){.health-grid{grid-template-columns:1fr}}
</style>
<style>
/* Identificação visual dos projetos por situação */
.final-table tr.project-executed td{background:#e5f4e8!important;color:#185c2b}
.final-table tr.project-to-finalize td{background:#fff6d8!important;color:#76520b}
.final-table tr.project-executed:hover td{background:#d8eedf!important}
.final-table tr.project-to-finalize:hover td{background:#ffefbd!important}
.tag.green{background:#d4edda;color:#17612b;border:1px solid #b7dfc1}
</style>
<style>
/* Colunas alinhadas: cada campo possui largura própria e respiro entre valores e referência. */
.projects-table{min-width:2350px;table-layout:auto}
.projects-table th,.projects-table td{padding:10px 14px;vertical-align:middle}
.projects-table th:nth-child(1),.projects-table td:nth-child(1){min-width:125px}
.projects-table th:nth-child(2),.projects-table td:nth-child(2){min-width:155px;width:155px}
.projects-table th:nth-child(3),.projects-table td:nth-child(3){min-width:230px;width:230px;max-width:230px}
.projects-table td:nth-child(3) .editcell{min-width:215px;width:215px;max-width:215px}
.projects-table th:nth-child(4),.projects-table td:nth-child(4){min-width:82px;width:82px;max-width:82px}
.projects-table td:nth-child(4) .editcell{width:68px;min-width:68px;max-width:68px;padding-left:5px;padding-right:5px}
.projects-table th:nth-child(5),.projects-table td:nth-child(5),
.projects-table th:nth-child(6),.projects-table td:nth-child(6){min-width:175px;width:175px;max-width:175px}
.projects-table td:nth-child(5) .money-input,.projects-table td:nth-child(6) .money-input{min-width:150px;width:150px;box-sizing:border-box}
.projects-table th:nth-child(7),.projects-table td:nth-child(7){min-width:350px;width:350px;max-width:350px}
.projects-table td:nth-child(7) .editcell{min-width:325px;width:325px;max-width:325px}
.projects-table th:nth-child(8),.projects-table td:nth-child(8){min-width:190px}
.projects-table .proj-select{min-width:62px;width:62px}

/* Alinhamento final das tabelas e filtros independentes */
.projects-table{min-width:2100px;table-layout:fixed}.projects-table th,.projects-table td{box-sizing:border-box;padding:10px 8px;vertical-align:middle}.projects-table th{white-space:normal;line-height:1.25;text-align:center}.projects-table td{white-space:normal}.projects-table .editcell{box-sizing:border-box;width:100%;min-width:0;max-width:100%;height:34px;padding:6px 7px}.projects-table textarea.editcell{height:54px;min-height:54px;resize:vertical;white-space:normal}.projects-table .obs-edit{min-width:190px}.table-observation,.cycle-issue{box-sizing:border-box;width:100%;min-width:190px;min-height:52px;padding:7px;border:1px solid var(--line);border-radius:6px;font:inherit;resize:vertical;background:#fff;color:inherit}.projects-table td.computed{text-align:center;white-space:nowrap}.projects-table td.actions{text-align:center;white-space:nowrap}.finance-table{min-width:760px}.finance-table th,.finance-table td{text-align:right;vertical-align:middle;padding:11px 14px}.finance-table th:first-child,.finance-table td:first-child,.finance-table th:nth-child(2),.finance-table td:nth-child(2){text-align:left}.finance-table input.money-input{box-sizing:border-box;width:170px;min-width:150px;text-align:right}.final-table input.money-input{box-sizing:border-box;width:155px;min-width:135px;text-align:right}#finance-cycle-filter,#finalizing-cycle-filter{min-width:190px;padding:9px 11px;border:1px solid var(--line);border-radius:8px;background:#fff}
</style>
<style>
.projects-table .column-filters select[multiple]{width:100%;min-width:0;box-sizing:border-box;height:30px;padding:4px 3px;font-size:10px;background:#fff;border:1px solid #cfd8e3;border-radius:5px;cursor:pointer}
.projects-table .column-filters select[multiple]:focus{height:auto;min-height:110px;position:relative;z-index:20}
.projects-table .column-filters .date-filter select[multiple]:focus{min-height:110px}
</style>

<style>
/* Identidade visual solicitada: laranja e preto */
:root{--navy:#171717;--blue:#f07818;--cyan:#e87516;--bg:#f5f5f5;--ink:#202020;--muted:#666;--line:#dedede;--white:#fff;--red:#bd3838;--amber:#d98218;--green:#27845b}
header{background:linear-gradient(115deg,#111 0%,#242424 58%,#ef7617 100%)}
button,.upload{background:#ed7416;color:#fff}
button.secondary{background:#252525;color:#fff}
button.ghost{background:#fff;border:1px solid #333;color:#222}
nav{background:#e8e8e8}
nav button{color:#333}
nav button.active{background:#171717;color:#fff;box-shadow:0 1px 4px #0002}
nav button[data-page="finalizing"].active{background:#ed7416;color:#fff;border-color:#c85d08}
.service-tab.active{border-color:#ed7416;color:#171717}
.service-tab.maintenance.active{border-color:#ed7416}
.service-tab.works.active{border-color:#252525}
.kpi .value{color:#ed7416}
.progress i{background:#ed7416}
.final-table th{background:#222!important;border-color:#111}
.final-table tfoot td{background:#fff0df}
.projects-table thead .column-filters th{background:#fff7f0}
.independent-filter,.column-filter{min-width:0;width:100%;padding:6px 5px;font-size:10px}
.column-filter-wrap{display:flex;flex-direction:column;gap:4px;min-width:105px}
.column-filter-wrap select[multiple]{height:30px;padding:4px;font-size:10px}
.column-filter-wrap select[multiple]:focus{height:auto;min-height:105px;position:relative;z-index:20}
.column-filter-wrap .sort-select{height:27px;font-size:9px;padding:3px}
.type-pill{display:inline-block;padding:3px 7px;border-radius:5px;background:#fff0df;color:#8a4308;font-weight:700}
@media(max-width:650px){.column-filter-wrap{min-width:100px}}
</style>


<style>
/* Adequação de material e legendas dos indicadores */
#page-adequacao .adequacao-table{min-width:1250px}
#page-adequacao .adequacao-table th,#page-adequacao .adequacao-table td{vertical-align:middle}
#page-adequacao .adequacao-table input,#page-adequacao .adequacao-table select{min-width:115px;max-width:210px;padding:7px;border:1px solid var(--line);border-radius:6px;background:#fff;color:#222}
#page-adequacao .adequacao-table td.obs-cell input{min-width:220px;max-width:360px;width:100%}
#page-adequacao .adequacao-table .am-project-cell{display:flex;align-items:center;gap:6px}
#page-adequacao .adequacao-table .am-project-cell input{min-width:125px;flex:1}
#page-adequacao .adequacao-table .am-project-cell button{padding:6px 9px;white-space:nowrap}
body:not(.admin-mode) #adequacao-form,body:not(.admin-mode) #page-adequacao .adequacao-table [data-delete-adequacao]{display:none}
.chartbox .chart-legend,.chartjs-legend{color:#000}

.kpi .name,.kpi .value,.kpi .detail{color:#000!important}
.chartbox canvas{color:#000}
.chartbox{color:#000}
.summary-filters th{background:#fff7f0!important;padding:5px 6px!important}
.summary-filters select{width:100%;min-width:0;height:30px;padding:4px;font-size:10px}
.summary-filters select[multiple]:focus{height:auto;min-height:105px;position:relative;z-index:20}
/* Produção diária */
#page-production .production-controls{display:flex;gap:10px;align-items:end;flex-wrap:wrap;margin-bottom:14px}
#page-production .production-controls>div{min-width:190px;flex:1}
#page-production .production-table{min-width:1000px}
#page-production .production-table input,#page-production .production-table select{min-width:105px;padding:7px;border:1px solid var(--line);border-radius:6px}
#page-production .production-table .reason-input{min-width:220px;width:100%}
#page-production .production-table .production-input{width:120px}
#page-production .production-kpis{grid-template-columns:repeat(5,minmax(0,1fr))}
#page-health .usage-card{border:1px solid var(--line);border-radius:10px;padding:14px;background:#fff}
#page-health .usage-card strong{display:block;font-size:22px;color:#ed7416;margin:4px 0}
#page-health .usage-card .progress{height:10px}
#page-health .usage-card .progress i{width:0;transition:width .2s}
@media(max-width:650px){#page-production .production-kpis{grid-template-columns:repeat(2,1fr)}}
</style>


<style>
/* Produção diária: cabeçalho visível durante a rolagem e quantidade no padrão brasileiro. */
#page-production .tablewrap{max-height:calc(100vh - 285px);min-height:220px;overflow:auto;overscroll-behavior:contain}
#page-production .production-table thead th{position:sticky;top:0;z-index:4;background:#222;color:#fff}
#page-production .production-table .production-input{box-sizing:border-box;width:145px;min-width:145px;text-align:right;font-variant-numeric:tabular-nums}
#page-production .production-table tbody td{background:#fff}
#page-production .production-table tbody tr:hover td{background:#fff8f1}
@media(max-width:650px){#page-production .tablewrap{max-height:calc(100vh - 250px)}}
</style>

<style id="performance-tuning">
/* Ajustes de desempenho sem alterar dimensões, cores ou comportamento visual. */
.tablewrap{overscroll-behavior:contain;scrollbar-gutter:stable}
.page:not(.active) .chartbox{content-visibility:auto}
@media (prefers-reduced-motion:reduce){*,*::before,*::after{scroll-behavior:auto!important;animation-duration:.01ms!important;animation-iteration-count:1!important;transition-duration:.01ms!important}}
</style>
</head><body>
<header><div class="brand-lockup"><img class="brand-logo" src="data:image/png;base64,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" alt="Logo Tencel Engenharia"><div><h1>Gestão de Carteira Tencel</h1><div class="subtitle">Painel integrado de carteira, programação, pendências, execução e metas</div></div></div><div class="header-right"><div id="updated">Aguardando planilha Excel</div><div>Gestão operacional e gerencial</div></div></header>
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
<button class="active" data-page="overview">Visão geral</button><button data-page="programming">Programação</button><button data-page="pending">Pendências</button><button data-page="execution">Execução</button><button data-page="finalizing">Projetos por ciclo</button><button data-page="targets">Metas e prazos</button><button data-page="projects">Carteira de projetos</button><button data-page="finance">Controle financeiro</button><button data-page="adequacao">Adequação de material</button><button data-page="production">Produção diária</button><button data-page="health" id="healthNav" style="display:none">Saúde do sistema 🔒</button>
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
<div class="panel tablepanel"><div class="tabletop" style="display:flex;align-items:end;justify-content:space-between;gap:12px;flex-wrap:wrap"><div><h3>Projetos a finalizar</h3><span class="small muted" id="progcount"></span></div><div><label for="programming-cycle-filter">CICLO</label><select id="programming-cycle-filter" class="independent-filter"><option value="">Todos os ciclos</option></select></div></div><div class="tablewrap"><table class="operational-table"><thead><tr><th>Projeto</th><th>Tipo de obra</th><th>Tipo de projeto</th><th>Cidade</th><th>PI</th><th>Ciclo</th><th>Situação</th><th>Data de conclusão</th><th>Observação</th></tr><tr class="operational-filters" data-filter-table="progtable"><th></th><th></th><th></th><th></th><th></th><th></th><th></th><th></th><th></th></tr></thead><tbody id="progtable"></tbody></table></div></div>
</section>
<section class="page" id="page-pending">
 <div class="panel" id="pending-form">
  <div class="tabletop"><div><h3>Cadastrar pendência</h3><span class="small muted">Cadastro independente da carteira principal</span></div></div>
  <div class="formgrid" style="padding:0 14px 14px">
   <div><label>PROJETO *</label><input id="pending-project" placeholder="Número do projeto"></div>
   <div><label>TIPO DE OBRA *</label><select id="pending-type"><option value="">Selecione</option><option value="Obras">Obras</option><option value="Manutenção">Manutenção</option></select></div>
   <div><label>STATUS SGO</label><select id="pending-status-sgo"><option value="">Selecione</option><option value="-">-</option></select></div>
   <div><label>SITUAÇÃO</label><select id="pending-situation"><option value="">Selecione</option></select></div>
   <div><label>PI</label><input id="pending-pi" placeholder="PI / Parceira"></div>
   <div class="span2"><label>OBS</label><textarea id="pending-description" rows="2" placeholder="Descreva a pendência"></textarea></div>
  </div>
  <div style="padding:0 14px 14px"><button id="add-manual-pending" type="button">+ Inserir pendência</button></div>
 </div>
 <div class="kpis pending-kpis" style="margin-top:12px">
  <div class="kpi"><div class="name">TOTAL DE PENDÊNCIAS</div><div class="value" id="pending-kpi-total">0</div><div class="detail">Registros cadastrados</div></div>
  <div class="kpi"><div class="name">OBRAS</div><div class="value" id="pending-kpi-works">0</div><div class="detail">Pendências de obras</div></div>
  <div class="kpi"><div class="name">MANUTENÇÃO</div><div class="value" id="pending-kpi-maint">0</div><div class="detail">Pendências de manutenção</div></div>
  <div class="kpi"><div class="name">COM OBSERVAÇÃO</div><div class="value" id="pending-kpi-obs">0</div><div class="detail">Registros com descrição preenchida</div></div>
 </div>
 <div class="grid pending-charts">
  <div class="panel"><h3>Pendências por tipo de obra</h3><div class="chartbox"><canvas id="c-pending-type"></canvas></div></div>
  <div class="panel"><h3>Pendências por situação</h3><div class="chartbox"><canvas id="c-pending-situation"></canvas></div></div>
 </div>
 <div class="panel" style="margin-top:12px;padding:14px">
  <h3>Importação massiva de pendências</h3>
  <p class="small muted">Importe Excel (.xlsx, .xls) ou CSV. Cabeçalhos: PROJETO, TIPO DE OBRA, STATUS SGO, SITUAÇÃO, PI e OBS.</p>
  <div class="bulkbox"><input id="pending-bulk-file" type="file" accept=".xlsx,.xls,.csv"><button id="pending-bulk-import" type="button">Importar pendências do Excel</button><button id="pending-bulk-template" type="button" class="ghost">Baixar modelo Excel</button></div>
  <div id="pending-bulk-info" class="small muted" style="margin-top:8px"></div>
 </div>
 <div class="panel tablepanel" style="margin-top:12px">
  <div class="tabletop"><h3>Relação de pendências</h3><span class="small muted" id="pending-count"></span></div>
  <div class="tablewrap"><table class="adequacao-table"><thead><tr><th>PROJETO</th><th>TIPO DE OBRA</th><th>STATUS SGO</th><th>SITUAÇÃO</th><th>PI</th><th>OBS</th><th>AÇÕES</th></tr></thead><tbody id="pending-table-body"></tbody></table></div>
 </div>
</section>
<section class="page" id="page-execution">
<div class="kpis"><div class="kpi"><div class="name">EXECUTADOS</div><div class="value" id="e-done">0</div></div><div class="kpi"><div class="name">NÃO EXECUTADOS</div><div class="value" id="e-open">0</div></div><div class="kpi"><div class="name">EXECUTADOS COM FOTOS</div><div class="value" id="e-photo">0%</div></div><div class="kpi"><div class="name">EXECUTADOS SEM DATA</div><div class="value" id="e-nodate">0</div></div><div class="kpi"><div class="name">CANCELADOS</div><div class="value" id="e-cancel">0</div></div><div class="kpi"><div class="name">TAXA DE EXECUÇÃO*</div><div class="value" id="e-rate">0%</div><div class="detail">Executados / não cancelados</div></div></div>
<div class="grid"><div class="panel"><h3>Execução por PI / parceira</h3><div class="chartbox"><canvas id="c-execpi"></canvas></div></div><div class="panel"><h3>Execução por ciclo</h3><div class="chartbox"><canvas id="c-execcycle"></canvas></div></div></div>
<div class="panel tablepanel"><div class="tabletop"><h3>Projetos em execução</h3><span class="small muted" id="execcount"></span></div><div class="tablewrap"><table class="operational-table"><thead><tr><th>Projeto</th><th>Tipo de obra</th><th>Tipo de projeto</th><th>Cidade</th><th>PI</th><th>Situação</th><th>Data de conclusão</th><th>Ciclo</th><th>Fotos</th><th>Observação</th></tr><tr class="operational-filters" data-filter-table="exectable"><th></th><th></th><th></th><th></th><th></th><th></th><th></th><th></th><th></th><th></th></tr></thead><tbody id="exectable"></tbody></table></div></div>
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

  <div class="panel" id="asbuilt-bulk-panel" style="margin:12px 0">
   <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap">
    <div><h3 style="margin:0 0 5px">Importação em massa de valores As Built</h3><div class="small muted">Planilha com duas colunas: PROJETO e VALOR AS BUILT. A conferência não altera a carteira.</div></div>
    <span class="tag blue">Projetos por ciclo</span>
   </div>
   <div style="display:flex;gap:9px;align-items:end;flex-wrap:wrap;margin-top:12px">
    <div style="min-width:260px;flex:1"><label for="asbuiltBulkFile">PLANILHA EXCEL / CSV</label><input id="asbuiltBulkFile" type="file" accept=".xlsx,.xls,.csv"></div>
    <button type="button" class="secondary" id="asbuiltBulkCheck">Conferir planilha</button>
    <button type="button" id="asbuiltBulkApply" disabled>Atualizar valores As Built</button>
   </div>
   <div id="asbuiltBulkStatus" class="small muted" style="margin-top:10px">Selecione uma planilha para iniciar.</div>
   <div id="asbuiltBulkPreview" class="tablewrap" style="display:none;max-height:260px;margin-top:10px"></div>
  </div>

 <div class="tablewrap"><table class="final-table"><thead><tr><th>PROJETOS</th><th>STATUS</th><th>TIPO</th><th>CICLO</th><th>DATA DE CONCLUSÃO</th><th>VALOR ORÇ.</th><th>VALOR AS BUILT</th><th>IMPREVISTO / MOTIVO DA NÃO FINALIZAÇÃO</th></tr><tr class="summary-filters" data-summary-filter-row="finalizing"><th><select multiple size="1" data-summary-filter="project" data-summary-table="finalizing"></select></th><th><select multiple size="1" data-summary-filter="status" data-summary-table="finalizing"></select></th><th><select multiple size="1" data-summary-filter="type" data-summary-table="finalizing"></select></th><th><select multiple size="1" data-summary-filter="cycle" data-summary-table="finalizing"></select></th><th><select multiple size="1" data-summary-filter="doneDate" data-summary-table="finalizing"></select></th><th></th><th></th><th></th></tr></thead><tbody id="finalizingTable"></tbody><tfoot><tr><td id="ft-total-projects">Total: 0</td><td>—</td><td>—</td><td>—</td><td>—</td><td id="ft-budget">R$ 0,00</td><td id="ft-asbuilt">R$ 0,00</td><td>—</td></tr></tfoot></table></div>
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
  <div><label>STATUS SGO</label><select id="np-statusSGO"><option value="">Selecione</option></select></div>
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
 <div class="panel"><h3>Comparativo de valor orçado x As Built por ciclo/projeto</h3><div class="chartbox"><canvas id="finance-comparison-chart"></canvas></div></div>
 <div class="notice">Esta aba é preenchida automaticamente ao importar a aba RESUMO da planilha. Cada valor é lido exclusivamente de sua própria coluna. Você também pode corrigir os valores diretamente aqui.</div>
 <div class="tablewrap"><table class="finance-table"><thead><tr><th>CICLO</th><th>NÚMERO DO PROJETO</th><th>VALOR ORÇADO</th><th>VALOR AS BUILT</th></tr><tr class="summary-filters" data-summary-filter-row="finance"><th><select multiple size="1" data-summary-filter="cycle" data-summary-table="finance"></select></th><th><select multiple size="1" data-summary-filter="project" data-summary-table="finance"></select></th><th></th><th></th></tr></thead><tbody id="financeTable"></tbody><tfoot><tr><td colspan="2">TOTAL</td><td id="finance-foot-budget">R$ 0,00</td><td id="finance-foot-asbuilt">R$ 0,00</td></tr></tfoot></table></div></div>
</section>
<section class="page" id="page-adequacao">
 <div class="panel" id="adequacao-form">
  <div class="tabletop"><div><h3>Cadastrar projeto para adequação de material</h3><span class="small muted">Cadastro independente da carteira principal</span></div></div>
  <div class="formgrid" style="padding:0 14px 14px">
   <div><label>PROJETO</label><input id="am-project" placeholder="Número do projeto"></div>
   <div><label>TIPO DE OBRA</label><select id="am-type"><option value="">Selecione</option><option>Manutenção</option><option>Obras</option></select></div>
   <div><label>STATUS SGO</label><select id="am-status"><option value="">Selecione</option></select></div>
   <div><label>PI</label><input id="am-pi" placeholder="PI / parceira"></div>
   <div><label>DATA DE CONCLUSÃO</label><input id="am-done" type="date"></div>
   <div><label>ADEQUADO?</label><select id="am-done-adequate"><option value="">Selecione</option><option>Sim</option><option>Não</option></select></div>
    <div><label>RFI?</label><select id="am-rfi"><option value="">Selecione</option><option>Sim</option><option>Não</option></select></div>
   <div><label>DATA DE ADEQUAÇÃO</label><input id="am-date" type="date"></div>
   <div class="span2"><label>OBSERVAÇÕES</label><input id="am-obs" placeholder="Observações do projeto"></div>
  </div>
  <div style="padding:0 14px 14px"><button id="am-add" type="button">+ Inserir projeto</button></div>
 </div>
 <div class="panel" style="margin-top:12px;padding:14px">
  <h3>Importação massiva de projetos para adequação</h3>
  <p class="small muted">Selecione uma planilha Excel (.xlsx, .xls ou .csv). A primeira linha deve conter os cabeçalhos dos campos da adequação.</p>
  <div class="bulkbox">
   <input id="am-bulk-file" type="file" accept=".xlsx,.xls,.csv">
   <button id="am-bulk-import" type="button">Importar projetos do Excel</button>
   <button id="am-bulk-template" type="button" class="ghost">Baixar modelo Excel</button>
  </div>
  <div id="am-bulk-info" class="small muted" style="margin-top:8px"></div>
 </div>
 <div class="panel tablepanel">
  <div class="tabletop"><div><h3>Controle de adequação de material</h3><span class="small muted" id="am-count">0 projetos</span></div></div>
  <div class="tablewrap"><table class="adequacao-table"><thead><tr><th>Projeto</th><th>Tipo de obra</th><th>Status SGO</th><th>PI</th><th>Data de conclusão</th><th>Adequado?</th><th>RFI?</th><th>Data de adequação</th><th>Observações</th></tr></thead><tbody id="adequacao-table-body"></tbody></table></div>
 </div>
</section>
<section class="page" id="page-production">
 <div class="panel" style="margin-bottom:13px">
  <div class="tabletop" style="padding:0 0 12px"><div><h2 style="margin:0">Produção diária</h2><span class="small muted">Acompanhamento diário das equipes e registro de produção.</span></div><span class="tag blue" id="production-access">Consulta</span></div>
  <div class="production-controls">
   <div><label for="production-date">DATA DA PRODUÇÃO</label><input type="date" id="production-date"></div>
   <div><label>REFERÊNCIA</label><div class="small muted" style="padding:9px 0">Registros separados por equipe e data.</div></div>
   <div style="flex:0 0 auto"><button type="button" id="production-save">Salvar produção do dia</button></div>
  </div>
  <div class="small muted" id="production-save-info">As alterações serão compartilhadas com os demais usuários após confirmação do Supabase.</div>
 </div>
 <div class="kpis production-kpis">
  <div class="kpi"><div class="name">EQUIPES CADASTRADAS</div><div class="value" id="prod-total">8</div><div class="detail">Equipes acompanhadas</div></div>
  <div class="kpi"><div class="name">VÃO RODAR</div><div class="value" id="prod-running">0</div><div class="detail">Equipes previstas para operar</div></div>
  <div class="kpi"><div class="name">NÃO VÃO RODAR</div><div class="value" id="prod-stopped">0</div><div class="detail">Com motivo registrado</div></div>
  <div class="kpi"><div class="name">SEM CHECK-IN</div><div class="value" id="prod-pending">8</div><div class="detail">Aguardando confirmação</div></div>
  <div class="kpi"><div class="name">PRODUÇÃO INFORMADA</div><div class="value" id="prod-quantity">0</div><div class="detail">Soma das quantidades do dia</div></div>
 </div>
 <div class="panel" style="margin-bottom:13px"><h3>Resumo das equipes</h3><div id="production-summary" class="small muted">Selecione a data para visualizar os registros.</div><div class="progress" style="height:12px;margin-top:12px"><i id="production-running-bar" style="width:0%"></i></div></div>
 <div class="panel tablepanel">
  <div class="tabletop"><div><h3>Registro por equipe</h3><span class="small muted">Informe se a equipe irá rodar. Se marcar “Não”, o motivo será obrigatório.</span></div></div>
  <div class="tablewrap"><table class="production-table"><thead><tr><th>Equipe</th><th>Vai rodar?</th><th>Produção (quantidade)</th><th>Unidade</th><th>Motivo se não rodar</th><th>Observações</th></tr></thead><tbody id="production-table-body"></tbody></table></div>
 </div>
 <p class="small muted" style="margin-top:10px">A edição e o salvamento seguem a regra de acesso administrativo já aplicada ao restante da carteira. Usuários sem login podem consultar os registros.</p>
</section>
<section class="page" id="page-health">
 <div class="panel" style="padding:16px;margin-bottom:12px">
  <div class="tabletop" style="padding:0 0 12px"><div><h2 style="margin:0">Saúde do sistema</h2><span class="small muted">Painel administrativo restrito à conta administradora.</span></div><div style="display:flex;gap:8px;flex-wrap:wrap"><button id="healthRefresh" type="button" class="secondary">↻ Atualizar diagnóstico</button><button id="healthBackup" type="button">⬇ Gerar backup JSON</button></div></div>
  <div id="health-access-note" class="notice">Informações operacionais e diagnóstico da conexão.</div>
 </div>
 <div class="grid kpis health-grid">
  <div class="panel kpi"><div class="name">CONEXÃO COM SUPABASE</div><div class="value" id="health-connection">Verificando...</div><div class="detail" id="health-connection-detail">Teste de leitura do banco</div></div>
  <div class="panel kpi"><div class="name">PROJETOS NA CARTEIRA</div><div class="value" id="health-projects">—</div><div class="detail">Registros carregados nesta sessão</div></div>
  <div class="panel kpi"><div class="name">PENDÊNCIAS</div><div class="value" id="health-pendencias">—</div><div class="detail">Registros independentes</div></div>
  <div class="panel kpi"><div class="name">ADEQUAÇÃO DE MATERIAL</div><div class="value" id="health-adequacao">—</div><div class="detail">Registros na tabela independente</div></div>
  <div class="panel kpi"><div class="name">ÚLTIMA ATUALIZAÇÃO NA NUVEM</div><div class="value" id="health-last-sync" style="font-size:17px">—</div><div class="detail" id="health-last-sync-detail">Data registrada pelo Supabase</div></div>
  <div class="panel kpi"><div class="name">ÚLTIMO BACKUP NESTE NAVEGADOR</div><div class="value" id="health-last-backup" style="font-size:17px">Não registrado</div><div class="detail">O backup é baixado manualmente pelo administrador</div></div>
 </div>
 <div class="panel" style="padding:16px;margin-top:12px">
  <div class="tabletop" style="padding:0 0 12px"><div><h3 style="margin:0">Armazenamento e limites do plano</h3><span class="small muted">Consumo atual consultado no banco; limites de referência do plano Free.</span></div><button type="button" class="secondary" id="healthUsageRefresh">Atualizar armazenamento</button></div>
  <div class="grid" style="margin-bottom:0">
   <div class="usage-card"><span class="small muted">BANCO DE DADOS</span><strong id="health-db-used">Aguardando configuração</strong><span class="small muted" id="health-db-limit">Limite de referência: 500 MB</span><div class="progress"><i id="health-db-bar"></i></div><span class="small muted" id="health-db-pct">—</span></div>
   <div class="usage-card"><span class="small muted">ARMAZENAMENTO DE ARQUIVOS</span><strong id="health-storage-used">Aguardando configuração</strong><span class="small muted" id="health-storage-limit">Limite de referência: 1 GB</span><div class="progress"><i id="health-storage-bar"></i></div><span class="small muted" id="health-storage-pct">—</span></div>
  </div>
  <div class="metricrows" style="margin-top:12px">
   <div class="metric"><strong>5 GB</strong><span>Egress / transferência incluída no Free. O consumo mensal deve ser conferido no painel Usage.</span></div>
   <div class="metric"><strong>50.000</strong><span>Usuários ativos mensais incluídos no Free (MAU).</span></div>
  </div>
  <div class="notice" id="health-usage-note" style="margin:12px 0 0">Para habilitar os números reais de banco e arquivos, execute o SQL complementar fornecido com esta atualização. A função é restrita ao UID administrador.</div>
 </div>
 <div class="grid two" style="margin-top:12px">
  <div class="panel" style="padding:16px"><h3>Monitoramento dos serviços</h3><p class="small muted">O site está hospedado no GitHub Pages e os dados compartilhados ficam no Supabase.</p><div class="metricrows"><div class="metric"><strong>GitHub Pages</strong><span>Hospedagem da interface</span><p><a href="https://github.com/casm998-cpu/GESTAO-DE-CARTEIRA---TENCEL" target="_blank" rel="noopener">Abrir repositório</a></p></div><div class="metric"><strong>Supabase</strong><span>Banco de dados e sincronização</span><p><a href="https://supabase.com/dashboard/project/vwkobravgjcirpodeldt" target="_blank" rel="noopener">Abrir painel do projeto</a></p></div></div></div>
  <div class="panel" style="padding:16px"><h3>Limites do plano gratuito</h3><p class="small muted">Banco de dados e arquivos são consultados no painel acima. Egress, requisições de API, disponibilidade e status de pausa devem ser conferidos no painel Usage do Supabase.</p><ul class="small"><li>Database Size e Storage Usage.</li><li>Egress / transferência de dados.</li><li>API Requests e disponibilidade do projeto.</li><li>Alertas de limite e status de pausa.</li></ul><p class="small"><strong>Importante:</strong> tamanho do banco, tráfego e armazenamento não são estimados aqui para evitar apresentar números incorretos.</p></div>
 </div>
 <div class="panel" style="padding:16px;margin-top:12px"><h3>Rotina de proteção</h3><div class="metricrows"><div class="metric"><strong>Backup manual</strong><span>Use “Gerar backup JSON” semanalmente e guarde o arquivo fora do navegador.</span></div><div class="metric"><strong>Revisão mensal</strong><span>Confira o consumo do Supabase e o status do GitHub Pages.</span></div></div><div id="health-status-message" class="small muted" style="margin-top:12px">Aguardando diagnóstico.</div></div>
</section></div>
<p class="small muted" style="margin:13px 3px">Carteira compartilhada: os dados são carregados e armazenados no Supabase. As alterações feitas pelo administrador são sincronizadas para os demais usuários. Exporte uma cópia Excel periodicamente como backup.</p>
</main>
<script>
let data=[], metas=[], manualPendencias=[], adequacaoMateriais=[], producaoDiaria=[], chartRefs={}, pendingCharts={};
// Índice temporário por identidade: evita data.indexOf() repetido em cada linha renderizada.
let dataIndexMap=new Map();
const getDataIndex=row=>dataIndexMap.has(row)?dataIndexMap.get(row):data.indexOf(row);
const $=id=>document.getElementById(id);
const productionTeams=['APAU030M','APAU031M','APAU032M','APAU033M','APAU042M','APAU043M','APAV030M','APAV031M'];
const todayISO=()=>{const d=new Date();return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`};
function parseProductionQuantity(value){
 const raw=String(value??'').trim().replace(/\\s/g,'');
 if(!raw)return '';
 let normalized=raw;
 if(normalized.includes(',')&&normalized.includes('.')) normalized=normalized.replace(/\\./g,'').replace(',','.');
 else if(normalized.includes(',')) normalized=normalized.replace(',','.');
 else if(/^\\d{1,3}(?:\\.\\d{3})+$/.test(normalized)) normalized=normalized.replace(/\\./g,'');
 const number=Number(normalized);
 return Number.isFinite(number)&&number>=0?number:null;
}
function formatProductionQuantity(value){
 const number=parseProductionQuantity(value);
 return number===''?'':number===null?String(value??''):number.toLocaleString('pt-BR',{minimumFractionDigits:0,maximumFractionDigits:2});
}
document.addEventListener('focusout',e=>{
 const input=e.target;
 if(input?.matches?.('#page-production .production-input')) input.value=formatProductionQuantity(input.value);
});
function renderProductionDaily(){
 const dateEl=$('production-date');if(!dateEl)return;if(!dateEl.value)dateEl.value=todayISO();
 const day=dateEl.value,rows=productionTeams.map(team=>producaoDiaria.find(x=>x.team===team&&x.date===day)||{team,date:day,rodara:'',production:'',unit:'unid.',reason:'',obs:''});
 const admin=!!window.__tencelIsAdmin;$('production-access').textContent=admin?'Edição administrativa':'Somente consulta';$('production-save').style.display=admin?'':'none';
 const esc=v=>String(v??'').replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;');
 $('production-table-body').innerHTML=rows.map((r,i)=>`<tr data-production-row="${i}"><td><strong>${r.team}</strong></td><td><select data-prod-key="rodara" ${admin?'':'disabled'}><option value="">Selecione</option><option value="Sim" ${String(r.rodara)==='Sim'?'selected':''}>Sim</option><option value="Não" ${String(r.rodara)==='Não'?'selected':''}>Não</option></select></td><td><input class="production-input" type="text" inputmode="decimal" data-prod-key="production" placeholder="0,00" value="${esc(formatProductionQuantity(r.production))}" ${admin?'':'disabled'}></td><td><input type="text" data-prod-key="unit" value="${esc(r.unit||'unid.')}" ${admin?'':'disabled'}></td><td><input class="reason-input" type="text" data-prod-key="reason" placeholder="Obrigatório se não for rodar" value="${esc(r.reason)}" ${admin?'':'disabled'}></td><td><input class="reason-input" type="text" data-prod-key="obs" placeholder="Observações" value="${esc(r.obs)}" ${admin?'':'disabled'}></td></tr>`).join('');
 const running=rows.filter(r=>String(r.rodara)==='Sim').length,stopped=rows.filter(r=>String(r.rodara)==='Não').length,pending=rows.length-running-stopped,total=rows.reduce((a,r)=>a+(Number(r.production)||0),0);
 $('prod-total').textContent=String(rows.length);$('prod-running').textContent=String(running);$('prod-stopped').textContent=String(stopped);$('prod-pending').textContent=String(pending);$('prod-quantity').textContent=total.toLocaleString('pt-BR',{maximumFractionDigits:2});
 $('production-summary').textContent=`${running} equipe(s) com previsão de rodar · ${stopped} equipe(s) sem operação · ${pending} equipe(s) sem check-in.`;$('production-running-bar').style.width=(running/rows.length*100)+'%';
 $('production-save-info').textContent=rows.some(r=>r.updatedAt)?'Há registros salvos para esta data.':'Preencha as informações e clique em “Salvar produção do dia”.';
}
$('production-date')?.addEventListener('change',renderProductionDaily);
document.addEventListener('click',async e=>{if(e.target?.id!=='production-save')return;if(!window.__tencelIsAdmin){alert('Somente o administrador pode registrar a produção.');return;}const day=$('production-date').value||todayISO(),tbody=$('production-table-body'),rows=[];for(const tr of tbody.querySelectorAll('tr[data-production-row]')){const team=productionTeams[Number(tr.dataset.productionRow)],v={team,date:day};tr.querySelectorAll('[data-prod-key]').forEach(el=>v[el.dataset.prodKey]=el.value.trim());const parsedProduction=parseProductionQuantity(v.production);if(parsedProduction===null){alert('Informe uma quantidade válida para a equipe '+team+'.');tr.querySelector('[data-prod-key="production"]')?.focus();return;}v.production=parsedProduction===''?'':String(parsedProduction);if(!v.rodara){alert('Informe se a equipe '+team+' irá rodar ou não.');tr.querySelector('[data-prod-key="rodara"]')?.focus();return;}if(v.rodara==='Não'&&!v.reason){alert('Informe o motivo para a equipe '+team+' que não irá rodar.');tr.querySelector('[data-prod-key="reason"]')?.focus();return;}v.updatedAt=new Date().toISOString();rows.push(v);}const previous=[...producaoDiaria];producaoDiaria=producaoDiaria.filter(x=>x.date!==day).concat(rows);const btn=e.target;btn.disabled=true;btn.textContent='Salvando...';try{const ok=await persistLocal();if(!ok)throw new Error('O Supabase não confirmou a gravação.');renderProductionDaily();$('production-save-info').textContent='Produção de '+new Date(day+'T00:00:00').toLocaleDateString('pt-BR')+' salva e compartilhada.';}catch(err){producaoDiaria=previous;renderProductionDaily();alert('Não foi possível salvar a produção: '+(err.message||err));}finally{btn.disabled=false;btn.textContent='Salvar produção do dia';}});
// Renderização progressiva: mantém todos os registros e reduz a quantidade de linhas simultâneas no navegador.
const tablePageLimits={alltable:100,progtable:100,exectable:100,financeTable:100};
let filterOptionsDirty=true,operationalFilterOptionsDirty=true,cycleOptionsDirty=true,statusSGOOptionsDirty=true,operationalFilterOptions={},searchDebounceTimer=null;
function resetTablePageLimits(){tablePageLimits.alltable=100;tablePageLimits.progtable=100;tablePageLimits.exectable=100;tablePageLimits.financeTable=100;}
function addLoadMore(tbodyId,total,shown){const body=$(tbodyId),wrap=body?.closest('.tablewrap');if(!wrap)return;let bar=$(tbodyId+'-load-more');if(!bar){bar=document.createElement('div');bar.id=tbodyId+'-load-more';bar.className='table-load-more';wrap.insertAdjacentElement('afterend',bar);}bar.innerHTML=total>shown?`<button type="button" data-load-more="${tbodyId}">Mostrar mais 100 registros (${shown} de ${total})</button>`:`<span>${total?`Exibindo todos os ${total} registros`:''}</span>`;}
document.addEventListener('click',e=>{const b=e.target.closest('[data-load-more]');if(!b)return;const id=b.dataset.loadMore;tablePageLimits[id]=(tablePageLimits[id]||100)+100;if(id==='alltable')render();else if(id==='progtable')renderOperationalTable(id,lastProgrammingRows);else if(id==='exectable')renderOperationalTable(id,lastExecutionRows);else if(id==='financeTable')renderFinanceView(filtered());});
const cols={type:['TIPO','TIPO DE SERVIÇO','CLASSIFICAÇÃO','CLASSIFICACAO'],statusSGO:['STATUS SGO','SITUAÇÃO SGO','SITUACAO SGO','SGO'],project:['PROJETO','Nº PROJETO','NUMERO DO PROJETO'],proj:['PROJ','VERSAO PROJ','VERSÃO PROJ'],reference:['REFERÊNCIA','REFERENCIA'],projectType:['TIPO DE PROJETO'],city:['CIDADE','MUNICIPIO'],pi:['PI','PARCEIRA'],reg:['DATA REGULATÓRIA','DATA REGULATORIA'],days:['DIAS RESTANTES'],deadline:['PRAZO'],year:['ANO'],doneDate:['DATA DE CONCLUSÃO','DATA DE CONCLUSAO'],cycle:['CICLO'],photos:['FOTOS ANEXADAS?','FOTOS ANEXADAS'],status:['SITUAÇÃO','SITUACAO','STATUS'],obs:['OBS','OBSERVAÇÃO','OBSERVACAO'],budget:['VALOR ORÇ.','VALOR ORÇADO','VALOR ORÇADO R$','VALOR ORÇAMENTO','VALOR DO ORÇAMENTO','ORÇADO','VALOR ORCADO','VALOR ORCADO R$','VALOR ORCAMENTO','VALOR DO ORCAMENTO'],asbuilt:['VALOR ASBUILT','VALOR AS BUILT','VALOR AS BUILT R$','ASBUILT','VALOR ASBUILT','VALOR DO AS BUILT','VALOR AS BUILT (PONTO R$ 112,46)']};
const norm=x=>String(x??'').trim().toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'');
// Normalização específica de cabeçalhos: ignora espaços, pontos, parênteses, acentos e símbolos.
const headerNorm=x=>norm(x).replace(/[^A-Z0-9]/g,'');
function get(r,k){
 // Os campos financeiros têm prioridade nas chaves padronizadas gravadas após a importação.
 if(k==='budget'&&Object.prototype.hasOwnProperty.call(r,'VALOR ORÇ.'))return r['VALOR ORÇ.'];
 if(k==='asbuilt'&&Object.prototype.hasOwnProperty.call(r,'VALOR AS BUILT'))return r['VALOR AS BUILT'];
 let names=(cols[k]||[]).map(headerNorm),key=Object.keys(r).find(x=>names.includes(headerNorm(x)));return key===undefined?'':r[key]
}
function moneySourceValue(row,kind){
 // Leitura estrita: cada indicador só pode vir de seu próprio cabeçalho.
 const keys=Object.keys(row||{});
 const aliases=kind==='budget'
  ? ['VALOR ORÇADO','VALOR ORÇ.','VALOR ORÇADO R$','VALOR ORÇAMENTO','VALOR DO ORÇAMENTO','VALOR ORCADO','VALOR ORC.','VALOR ORCAMENTO','VALOR DO ORCAMENTO']
  : ['VALOR ASBUILT','VALOR AS BUILT','VALOR ASBUILT R$','VALOR AS BUILT R$','ASBUILT','AS BUILT','VALOR DO AS BUILT','VALOR DO ASBUILT'];
 const accepted=new Set(aliases.map(headerNorm));
 const key=keys.find(k=>accepted.has(headerNorm(k)));
 return key===undefined?'':row[key];
}
function str(v){if(v===null||v===undefined)return '';if(v instanceof Date&&!isNaN(v))return v.toLocaleDateString('pt-BR');if(typeof v==='number'&&v>20000&&v<80000)return new Date(Math.round((v-25569)*86400000)).toLocaleDateString('pt-BR');return String(v).trim()}
function normalizeEmptyDates(rows){(rows||[]).forEach(r=>{if(!str(get(r,'reg')))setField(r,'reg','-');if(!str(get(r,'doneDate')))setField(r,'doneDate','-')});return rows}
function dateVal(v){if(v instanceof Date&&!isNaN(v))return new Date(v.getFullYear(),v.getMonth(),v.getDate());if(typeof v==='number'&&v>20000&&v<80000)return new Date(Math.round((v-25569)*86400000));let s=String(v??'').trim();if(!s||s==='-')return null;let iso=s.match(/^(\d{4})-(\d{2})-(\d{2})$/);if(iso)return new Date(+iso[1],+iso[2]-1,+iso[3]);let m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);if(m)return new Date(+m[3],+m[2]-1,+m[1]);let d=new Date(s);return isNaN(d)?null:new Date(d.getFullYear(),d.getMonth(),d.getDate())}
function daysTo(r){let d=dateVal(get(r,'reg'));if(!d)return null;return Math.ceil((d-new Date(new Date().setHours(0,0,0,0)))/86400000)}
function daysRemainingFormula(r){const n=daysTo(r);return n===null?'':n}
function yearValue(r){const y=str(get(r,'year'));if(y)return y;const d=dateVal(get(r,'reg'));return d?String(d.getFullYear()):''}
function deadlineFormula(r){const n=daysTo(r);if(n===null)return '';if(n<0)return 'Vencido';if(n<=15)return 'Menos de 15 dias';if(n<=30)return 'Menos de 30 dias';return 'Acima de 30 dias'}
function done(r){return norm(str(get(r,'status')))==='EXECUTADO'}function cancel(r){return norm(str(get(r,'status')))==='CANCELADO'}
function isOpen(r){return !done(r)&&!cancel(r)}
function statusClass(v){
 const n=norm(v);
 if(n==='CANCELADO')return 'status-cancelado';
 if(n==='SUSPENSO')return 'status-suspenso';
 if(n==='FINALIZAR')return 'status-finalizar';
 if(n==='EM VIABILIDADE')return 'status-viabilidade';
 if(n==='REPROGRAMAR')return 'status-reprogramar';
 if(n==='PEND PROGRAMACAO')return 'status-pend-programacao';
 if(n==='PROGRAMACAO PARCIAL')return 'status-programacao-parcial';
 if(n==='EXECUTADO')return 'status-executado';
 return '';
}
function tag(v){let cl=statusClass(v);return `<span class="tag ${cl}">${esc(v||'—')}</span>`}
function esc(v){return String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
function uniq(k){return [...new Set(data.map(r=>str(get(r,k))).filter(v=>v&&v!=='-'))].sort((a,b)=>a.localeCompare(b,'pt-BR'))}
function fill(id,vals,all){let el=$(id),old=el.value;el.innerHTML=`<option value="">${all}</option>`+vals.map(v=>`<option value="${esc(v)}">${esc(v)}</option>`).join('');el.value=vals.includes(old)?old:''}
function serviceKey(r){const t=norm(str(get(r,'type')));if(t.includes('MANUTENCAO'))return 'MANUTENCAO RD';if(t.includes('OBRAS'))return 'OBRAS RD';return ''}
function filtered(){let q=norm($('q').value),doneDate=$('f-doneDate').value,chosen=norm($('f-type').value);return data.filter(r=>(!chosen||(chosen==='NAO CLASSIFICADO'?!serviceKey(r):serviceKey(r)===chosen))&&(!q||['project','city','obs','statusSGO','projectType'].some(k=>norm(str(get(r,k))).includes(q)))&&(!$('f-city').value||str(get(r,'city'))===$('f-city').value)&&(!$('f-status').value||str(get(r,'status'))===$('f-status').value)&&(!$('f-statusSGO').value||str(get(r,'statusSGO'))===$('f-statusSGO').value)&&(!doneDate||isoDate(get(r,'doneDate'))===doneDate)&&(!$('f-projectType').value||str(get(r,'projectType'))===$('f-projectType').value)&&(!$('f-pi').value||str(get(r,'pi'))===$('f-pi').value)&&(!$('f-reference').value||str(get(r,'reference'))===$('f-reference').value)&&(!$('f-cycle').value||str(get(r,'cycle'))===$('f-cycle').value)&&(!$('f-photos').value||norm(str(get(r,'photos')))===$('f-photos').value))}
function group(rows,k){let m={};rows.forEach(r=>{let x=str(get(r,k))||'Não informado';m[x]=(m[x]||0)+1});return Object.entries(m).sort((a,b)=>b[1]-a[1])}
function stableColor(label){
 const key=norm(label);
 const statusColors={'CANCELADO':'#8b0000','SUSPENSO':'#e5a0a0','FINALIZAR':'#69a9e8','EM VIABILIDADE':'#a986d1','REPROGRAMAR':'#333333','PEND PROGRAMACAO':'#123b70','PROGRAMACAO PARCIAL':'#f4a340','EXECUTADO':'#23834d','VIABILIZADO':'#2c9caa'};
 if(statusColors[key])return statusColors[key];
 const palette=['#2563a6','#2c9caa','#d39a37','#7d79b7','#ca6d62','#4d9b70','#8192a5','#bd83a7','#8da94a','#a88762','#4f7599','#b7a24a'];
 let hash=0;for(let i=0;i<key.length;i++)hash=(hash*31+key.charCodeAt(i))>>>0;
 return palette[hash%palette.length];
}
function chart(id,type,entries,horizontal=false){pendingCharts[id]={type,entries,horizontal};const el=$(id);if(!el)return;const page=el.closest('.page');if(page&&!page.classList.contains('active'))return;const labels=entries.map(x=>x[0]),values=entries.map(x=>x[1]),colors=entries.map(x=>stableColor(x[0]));if(chartRefs[id]){const c=chartRefs[id];c.data.labels=labels;c.data.datasets[0].data=values;c.data.datasets[0].backgroundColor=colors;c.update('none');return;}chartRefs[id]=new Chart(el,{type,data:{labels,datasets:[{label:'Projetos',data:values,backgroundColor:colors,borderWidth:0,borderRadius:4}]},options:{responsive:true,maintainAspectRatio:false,animation:false,indexAxis:horizontal?'y':'x',plugins:{legend:{display:type==='doughnut',position:'bottom',labels:{color:'#000'}}},scales:type==='doughnut'?{}:{x:{ticks:{autoSkip:true,maxRotation:0}},y:{beginAtZero:true,ticks:{precision:0}}}}});}
function refreshVisibleCharts(){Object.entries(pendingCharts).forEach(([id,p])=>{const el=$(id);if(el&&(!el.closest('.page')||el.closest('.page').classList.contains('active')))chart(id,p.type,p.entries,p.horizontal);});const finance=$('finance-comparison-chart');if(finance&&finance.closest('.page')?.classList.contains('active')&&pendingFinanceChart)drawFinanceChart(pendingFinanceChart);}
function table(id,rows,keys){$(id).innerHTML=rows.length?rows.slice(0,1500).map(r=>'<tr>'+keys.map(k=>{let v=str(get(r,k));if(k==='status')v=tag(v);else if(k==='reg'||k==='doneDate'){const d=dateVal(get(r,k));v=d?d.toLocaleDateString('pt-BR'):'-';}else v=esc(v)||'—';if(k==='obs'){const idx=getDataIndex(r);return `<td class="obs"><textarea class="table-observation" data-table-obs="${idx}" rows="2" aria-label="Editar observação">${esc(str(get(r,'obs')))}</textarea></td>`}return `<td class="${k==='obs'?'obs':''}">${v}</td>`}).join('')+'</tr>').join(''):'<tr><td colspan="'+keys.length+'" class="empty">Nenhum registro encontrado.</td></tr>'}
function set(id,v){$(id).textContent=v}

function pendingSelectOptions(values,current=''){
  const list=[...new Set((values||[]).map(v=>String(v??'').trim()).filter(Boolean))];
  if(current&&!list.some(v=>norm(v)===norm(current)))list.push(current);
  return '<option value="">Selecione</option>'+list.map(v=>`<option value="${esc(v)}" ${norm(v)===norm(current)?'selected':''}>${esc(v)}</option>`).join('');
}
function renderManualPendencias(){
  const body=$('pending-table-body');if(!body)return;
  const statusOptions=[...new Set(['-',...uniq('statusSGO')])],situationOptions=uniq('status');
  const val=(p,key,...legacy)=>{for(const k of [key,...legacy])if(p[k]!==undefined&&p[k]!==null&&String(p[k])!=='')return String(p[k]);return '';};
  $('pending-count').textContent=manualPendencias.length+' pendência(s) cadastrada(s)';
  const total=manualPendencias.length;
  const obras=manualPendencias.filter(p=>norm(p.tipoObra||p.tipoServico||p.tipo)==='OBRAS').length;
  const manut=manualPendencias.filter(p=>norm(p.tipoObra||p.tipoServico||p.tipo)==='MANUTENCAO').length;
  const comObs=manualPendencias.filter(p=>String(p.obs??p.descricao??'').trim()).length;
  [['pending-kpi-total',total],['pending-kpi-works',obras],['pending-kpi-maint',manut],['pending-kpi-obs',comObs]].forEach(([id,value])=>{if($(id))set(id,value);});
  const byType=[['Obras',obras],['Manutenção',manut]].filter(x=>x[1]>0);
  const bySituation=group(manualPendencias.map(p=>({status:p.situacao||p.situacaoPI||'Não informado'})),'status');
  chart('c-pending-type','doughnut',byType.length?byType:[['Sem registros',0]]);
  chart('c-pending-situation','bar',bySituation.length?bySituation:[['Sem registros',0]],true);
  body.innerHTML=manualPendencias.length?manualPendencias.map((p,i)=>`<tr>
   <td><input class="editcell" data-pending-index="${i}" data-pending-key="projeto" value="${esc(val(p,'projeto','project'))}" aria-label="Projeto"></td>
   <td><select class="editcell" data-pending-index="${i}" data-pending-key="tipoObra"><option value="Obras" ${norm(val(p,'tipoObra','tipoServico','tipo'))==='OBRAS'?'selected':''}>Obras</option><option value="Manutenção" ${norm(val(p,'tipoObra','tipoServico','tipo'))==='MANUTENCAO'?'selected':''}>Manutenção</option></select></td>
   <td><select class="editcell" data-pending-index="${i}" data-pending-key="statusSGO">${pendingSelectOptions(statusOptions,val(p,'statusSGO'))}</select></td>
   <td><select class="editcell" data-pending-index="${i}" data-pending-key="situacao">${pendingSelectOptions(situationOptions,val(p,'situacao','situacaoPI'))}</select></td>
   <td><input class="editcell" data-pending-index="${i}" data-pending-key="pi" value="${esc(val(p,'pi','responsavel'))}" aria-label="PI"></td>
   <td class="obs-cell"><textarea class="pending-obs" data-pending-index="${i}" data-pending-key="obs" rows="2" aria-label="Observação">${esc(val(p,'obs','descricao'))}</textarea></td>
   <td><button type="button" class="rowbtn row-delete" data-delete-manual-pending="${i}">Excluir</button></td>
  </tr>`).join(''):'<tr><td colspan="7" class="empty">Nenhuma pendência cadastrada.</td></tr>';
}
function renderPendingLedger(projectRows){
 const body=$('pendingtable');if(!body)return;
 const projectHtml=projectRows.map(r=>{
   const idx=getDataIndex(r);
   const due=dateVal(get(r,'deadline'));
   return `<tr><td>Projeto</td><td>${esc(str(get(r,'project'))||'—')}</td><td>${esc(str(get(r,'city'))||'—')}</td><td>${esc(str(get(r,'pi'))||'—')}</td><td>${tag(str(get(r,'status')))}</td><td>${due?due.toLocaleDateString('pt-BR'):'—'}</td><td style="white-space:normal;min-width:220px">${esc(str(get(r,'obs'))||'Projeto em acompanhamento')}</td><td>—</td></tr>`;
 }).join('');
 const manualHtml=manualPendencias.map((p,i)=>{
   const project=data.find(r=>str(get(r,'project'))===String(p.projeto||'').trim());
   return `<tr><td>Pendência ${esc(p.tipoObra||p.tipoServico||p.tipo||'Individual')}</td><td>${esc(p.projeto||'—')}</td><td>${esc(project?str(get(project,'city')):'—')}</td><td>${esc(p.pi||p.responsavel||(project?str(get(project,'pi')):'—'))}</td><td>${esc(p.situacao||p.situacaoPI||p.statusSGO||'—')}</td><td>—</td><td style="white-space:normal;min-width:220px">${esc(p.obs||p.descricao||'')}</td><td><button type="button" class="rowbtn row-delete" data-delete-ledger-pending="${i}">Excluir</button></td></tr>`;
 }).join('');
 const all=projectHtml+manualHtml;
 body.innerHTML=all||'<tr><td colspan="8" class="empty">Nenhuma pendência ou projeto em acompanhamento.</td></tr>';
}
const operationalFilterConfig={
 progtable:[['project','Projeto'],['type','Tipo de obra'],['projectType','Tipo de projeto'],['city','Cidade'],['pi','PI'],['cycle','Ciclo'],['status','Situação'],['doneDate','Data de conclusão'],['obs','Observação']],
 exectable:[['project','Projeto'],['type','Tipo de obra'],['projectType','Tipo de projeto'],['city','Cidade'],['pi','PI'],['status','Situação'],['doneDate','Data de conclusão'],['cycle','Ciclo'],['photos','Fotos'],['obs','Observação']]
};
function renderOperationalTable(id,rows){
 const cfg=operationalFilterConfig[id],body=$(id),filterRow=document.querySelector(`[data-filter-table="${id}"]`);if(!body||!cfg||!filterRow)return;
 const valuesFor=(r,k)=>k==='doneDate'?(isoDate(get(r,k))||''):str(get(r,k));
 const currentFilterValues={};cfg.forEach(([key])=>{currentFilterValues[key]=[...new Set(rows.map(r=>valuesFor(r,key)).filter(v=>v&&v!=='-'))].sort((a,b)=>key==='doneDate'?a.localeCompare(b):a.localeCompare(b,'pt-BR',{numeric:true,sensitivity:'base'}));});
 [...filterRow.children].forEach((th,i)=>{
  const [key,label]=cfg[i];if(!key)return;
  const previous=th.querySelector('select');const selected=previous?[...previous.selectedOptions].map(o=>o.value):[];
  const dateSort=th.querySelector('[data-op-sort]')?.value||'';
  const vals=currentFilterValues[key]||[];
  const options=vals.map(v=>`<option value="${esc(v)}" ${selected.includes(v)?'selected':''}>${esc(key==='doneDate'&&dateVal(v)?dateVal(v).toLocaleDateString('pt-BR'):v)}</option>`).join('');
  th.innerHTML=`<div class="column-filter-wrap"><select class="column-filter" multiple size="1" data-op-filter="${key}" data-op-table="${id}" aria-label="Filtrar ${label}" title="Selecione uma ou mais opções">${options}</select>${key==='doneDate'?`<select class="sort-select" data-op-sort="${id}" aria-label="Ordenar data"><option value="">Ordenar data</option><option value="asc" ${dateSort==='asc'?'selected':''}>Mais antigo → mais novo</option><option value="desc" ${dateSort==='desc'?'selected':''}>Mais novo → mais antigo</option></select>`:''}</div>`;
 });
 const active=[...filterRow.querySelectorAll('[data-op-filter]')].map(el=>[el.dataset.opFilter,[...el.selectedOptions].map(o=>norm(o.value))]).filter(([,v])=>v.length);
 let shown=rows.filter(r=>active.every(([k,vals])=>vals.includes(norm(valuesFor(r,k)))));
 const sort=filterRow.querySelector('[data-op-sort]');if(sort?.value){const dir=sort.value==='asc'?1:-1;shown=[...shown].sort((a,b)=>{const da=dateVal(get(a,'doneDate')),db=dateVal(get(b,'doneDate'));if(!da&&!db)return 0;if(!da)return 1;if(!db)return -1;return (da-db)*dir;});}
 const countId=id==='progtable'?'progcount':'execcount';if($(countId))set(countId,shown.length+' projetos'+(active.length?' · filtros de coluna aplicados':''));
 const limit=tablePageLimits[id]||100;const pageRows=shown.slice(0,limit);body.innerHTML=pageRows.length?pageRows.map(r=>'<tr>'+cfg.map(([k])=>{
  const value=str(get(r,k));
  if(k==='status')return `<td>${tag(value)}</td>`;
  if(k==='doneDate'){const d=dateVal(get(r,k));return `<td>${d?d.toLocaleDateString('pt-BR'):'-'}</td>`;}
  if(k==='obs'){const idx=getDataIndex(r);return `<td class="obs"><textarea class="table-observation" data-table-obs="${idx}" rows="2" aria-label="Editar observação">${esc(value)}</textarea></td>`;}
  if(k==='type'||k==='projectType')return `<td><span class="type-pill">${esc(value||'Não classificado')}</span></td>`;
  return `<td>${esc(value)||'—'}</td>`;
 }).join('')+'</tr>').join(''):`<tr><td colspan="${cfg.length}" class="empty">Nenhum registro encontrado.</td></tr>`;addLoadMore(id,shown.length,pageRows.length);
}
document.addEventListener('change',e=>{const f=e.target.closest('[data-op-filter],[data-op-sort]');if(!f)return;const id=f.dataset.opTable||f.dataset.opSort;tablePageLimits[id]=100;const rows=id==='progtable'?lastProgrammingRows:lastExecutionRows;renderOperationalTable(id,rows||[]);});
let lastProgrammingRows=[],lastExecutionRows=[];
function render(){dataIndexMap=new Map(data.map((row,index)=>[row,index]));updateServiceCounts();populateIndependentCycleFilters();populateStatusSGOOptions();populatePendingFormOptions();let d=filtered(),n=d.length,executed=d.filter(done),canceled=d.filter(cancel),open=d.filter(isOpen),photos=d.filter(r=>norm(str(get(r,'photos')))==='SIM');
set('k-total',n);set('k-done',executed.length);set('k-done-pct',(n?Math.round(executed.length/n*100):0)+'% da carteira');set('k-open',open.length);set('k-cancel',canceled.length);set('k-photos',(n?Math.round(photos.length/n*100):0)+'%');
let overdue=open.filter(r=>daysTo(r)!==null&&daysTo(r)<0);set('k-overdue',overdue.length);
chart('c-status','doughnut',group(d,'status'));chart('c-cycle','bar',group(d,'cycle'));chart('c-pi','bar',group(d,'pi'));
 // Controle financeiro e gráfico possuem filtro de ciclo independente da carteira geral.
 renderFinanceView(d);
chart('c-city','bar',group(d,'city').slice(0,12),true);
const activeService=selectedService();
const belongsToActiveService=r=>!activeService||serviceKey(r)===norm(activeService);
const programmingCycle=$('programming-cycle-filter')?.value||'';
const programBase=d.filter(r=>['FINALIZAR','REPROGRAMAR'].includes(norm(str(get(r,'status'))))&&(!programmingCycle||norm(str(get(r,'cycle')))==norm(programmingCycle)));
const final=programBase.filter(r=>norm(str(get(r,'status')))==='FINALIZAR');
const reprog=programBase.filter(r=>norm(str(get(r,'status')))==='REPROGRAMAR');
const noCycle=programBase.filter(r=>!str(get(r,'cycle'))||str(get(r,'cycle'))==='-');
[['p-final',final.length],['p-reprog',reprog.length],['p-nocycle',noCycle.length],['p-cycle',programBase.length-noCycle.length]].forEach(x=>set(x[0],x[1]));
chart('c-prog','doughnut',group(programBase,'status'));
chart('c-progcycle','bar',group(programBase,'cycle'));
const today=new Date();today.setHours(0,0,0,0);
const toFinalize=sortOldestFirst(final.filter(r=>{const due=dateVal(get(r,'doneDate'));return due&&due>=today;}));
set('progcount',toFinalize.length+' projetos a finalizar com data de conclusão a partir de hoje');
lastProgrammingRows=toFinalize;operationalFilterOptionsDirty=true;renderOperationalTable('progtable',lastProgrammingRows);
renderManualPendencias();
let noncancel=d.filter(r=>!cancel(r)),execPhoto=executed.filter(r=>norm(str(get(r,'photos')))==='SIM'),noDate=executed.filter(r=>!dateVal(get(r,'doneDate')));[['e-done',executed.length],['e-open',open.length],['e-photo',(executed.length?Math.round(execPhoto.length/executed.length*100):0)+'%'],['e-nodate',noDate.length],['e-cancel',canceled.length],['e-rate',(noncancel.length?Math.round(executed.length/noncancel.length*100):0)+'%']].forEach(x=>set(x[0],x[1]));
const executionStatuses=new Set(['EM VIABILIDADE','PEND PROGRAMACAO','FINALIZAR','PROGRAMACAO PARCIAL']);const executionRows=d.filter(r=>executionStatuses.has(norm(str(get(r,'status')))));chart('c-execpi','bar',group(executionRows,'pi'));chart('c-execcycle','bar',group(executionRows,'cycle'));set('execcount',executionRows.length+' projetos');lastExecutionRows=executionRows;operationalFilterOptionsDirty=true;renderOperationalTable('exectable',lastExecutionRows);
let buckets={'Vencidos':0,'Até 15 dias':0,'16 a 30 dias':0,'Acima de 30 dias':0,'Sem data':0};open.forEach(r=>{let x=daysTo(r);if(x===null)buckets['Sem data']++;else if(x<0)buckets.Vencidos++;else if(x<=15)buckets['Até 15 dias']++;else if(x<=30)buckets['16 a 30 dias']++;else buckets['Acima de 30 dias']++});
[['t-overdue',buckets.Vencidos],['t-15',buckets['Até 15 dias']],['t-30',buckets['16 a 30 dias']],['t-30plus',buckets['Acima de 30 dias']],['t-nodate',buckets['Sem data']]].forEach(x=>set(x[0],x[1]));chart('c-deadline','doughnut',Object.entries(buckets));chart('c-month','bar',group(d,'cycle'));
let metaText=metas.length?metas.join(' | '):'Nenhuma meta tabular identificada';set('targetinfo',metaText);set('t-target',metas.length?'Ver':'—');set('t-targetlabel',metas.length?'Meta localizada em outra aba':'Sem meta identificada');
let filteredMaintenance=0,filteredWorks=0;for(const row of d){const key=serviceKey(row);if(key==='MANUTENCAO RD')filteredMaintenance++;else if(key==='OBRAS RD')filteredWorks++;}set('allcount',d.length+' registros · '+filteredMaintenance+' Manutenção RD · '+filteredWorks+' Obras RD');filterOptionsDirty=true;renderEditableTable(d);renderFinalizing(d);
 renderAdequacao();
}
function readMeta(wb){metas=[];wb.SheetNames.filter(s=>norm(s)!=='RESUMO').forEach(name=>{let a=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,defval:''});let hits=[];a.forEach(row=>{let cells=row.map(str).filter(x=>x);if(cells.length>=2&&cells.some(x=>/\b(JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ)\s*-\s*\d{2,4}\b/i.test(x))){hits.push(cells.slice(0,6).join(' · '))}});if(hits.length)metas.push(name+': '+hits.slice(0,8).join(' / '))})}
$('file').addEventListener('change',async e=>{let f=e.target.files[0];if(!f)return;try{
 if(!window.XLSX)throw Error('Biblioteca Excel não carregada. Verifique sua conexão com a internet e recarregue a página.');
 let wb=XLSX.read(await f.arrayBuffer(),{type:'array',cellDates:true});
 let sheet=wb.SheetNames.find(s=>norm(s)==='RESUMO')||wb.SheetNames[0];
 let imported=XLSX.utils.sheet_to_json(wb.Sheets[sheet],{defval:''});
 if(!imported.length)throw Error('A aba principal não contém linhas de dados.');
 let required=['project','city','status'];
 let missing=required.filter(k=>!Object.keys(imported[0]).some(c=>cols[k].map(norm).includes(norm(c))));
 if(missing.length)throw Error('Colunas essenciais não encontradas: '+missing.join(', '));
 const forcedType=selectedService();
 imported.forEach(r=>{
  const sourceType=str(get(r,'type'));
  setField(r,'type',forcedType||sourceType||'Não classificado');
  // Grava os campos financeiros em chaves padronizadas, independentemente do título original no Excel.
  r['VALOR ORÇ.']=moneyNumber(moneySourceValue(r,'budget'));
  r['VALOR AS BUILT']=moneyNumber(moneySourceValue(r,'asbuilt'));
 });
 // A aba RESUMO é uma carteira completa: substitui registros já importados do mesmo projeto
 // em vez de anexá-los novamente e duplicar os totais do gráfico. Mantém cadastros locais ausentes no Excel.
 const importedKeys=new Set(imported.map(r=>headerNorm(r['PROJETO'])+'|'+headerNorm(r['TIPO'])));
 const localOnly=data.filter(r=>!importedKeys.has(headerNorm(r['PROJETO'])+'|'+headerNorm(r['TIPO'])));
 data=normalizeEmptyDates([...imported,...localOnly]);
 readMeta(wb);
 ['city','status','statusSGO','pi','cycle','projectType'].forEach(k=>fill('f-'+k,uniq(k),(k==='cycle'||k==='statusSGO'||k==='projectType')?'Todos':'Todas'));
 $('noData').style.display='none';$('app').style.display='block';
 const importedBudget=imported.reduce((s,r)=>s+moneyNumber(moneySourceValue(r,'budget')),0);
 const importedAsbuilt=imported.reduce((s,r)=>s+moneyNumber(moneySourceValue(r,'asbuilt')),0);
 $('filemeta').textContent=f.name+' · '+imported.length+' projetos lidos · '+data.length+' no total · Orçado: '+brl(importedBudget)+' · As Built: '+brl(importedAsbuilt)+' · aba '+sheet+(forcedType?' · classificados como '+forcedType:'');
 $('updated').textContent='Importado em '+new Date().toLocaleString('pt-BR');
 if(typeof refreshFilters==='function')refreshFilters();updateServiceCounts();render();const cloudSaved=await persistLocal();if(!cloudSaved){$('filemeta').textContent+=' · ATENÇÃO: a importação ficou apenas neste navegador; o Supabase não confirmou a gravação. Não atualize a página até corrigir a conexão.';return}try{localStorage.removeItem('centralGestaoObrasRD_reset_v1')}catch(e){}$('filemeta').textContent+=' · Gravação confirmada no Supabase.';
 }catch(err){alert('Falha ao importar: '+err.message)}finally{$('file').value=''}});
['q','f-type','f-city','f-status','f-statusSGO','f-doneDate','f-projectType','f-pi','f-reference','f-cycle','f-photos'].forEach(id=>$(id).addEventListener(id==='q'?'input':'change',()=>{const apply=()=>{resetTablePageLimits();document.querySelectorAll('.service-tab').forEach(x=>x.classList.toggle('active',x.dataset.service===$('f-type').value));render()};if(id==='q'){clearTimeout(searchDebounceTimer);searchDebounceTimer=setTimeout(apply,180)}else apply()}));
function updateServiceCounts(){let maintenance=0,works=0;for(const row of data){const key=serviceKey(row);if(key==='MANUTENCAO RD')maintenance++;else if(key==='OBRAS RD')works++;}set('count-all',data.length);set('count-maint',maintenance);set('count-works',works)}
document.querySelectorAll('.service-tab').forEach(b=>b.addEventListener('click',()=>{const v=b.dataset.service;$('f-type').value=v;document.querySelectorAll('.service-tab').forEach(x=>x.classList.toggle('active',x===b));render()}));
$('clear').onclick=()=>{clearTimeout(searchDebounceTimer);resetTablePageLimits();['q','f-type','f-city','f-status','f-statusSGO','f-doneDate','f-projectType','f-pi','f-reference','f-cycle','f-photos','programming-cycle-filter','finance-cycle-filter','finalizing-cycle-filter'].forEach(id=>{const el=$(id);if(el)el.value=''});document.querySelectorAll('.service-tab').forEach(x=>x.classList.toggle('active',x.dataset.service===''));document.querySelectorAll('[data-op-filter],[data-col-filter],[data-summary-filter]').forEach(el=>[...el.options].forEach(o=>o.selected=false));document.querySelectorAll('[data-op-sort],[data-date-sort]').forEach(el=>el.value='');render()};

function adequateStatusOptions(current=''){
 const values=[...new Set(['-',...uniq('statusSGO'),String(current||'').trim()].filter(Boolean))].sort((a,b)=>a==='-'?-1:b==='-'?1:a.localeCompare(b,'pt-BR',{sensitivity:'base'}));
 return '<option value="">Selecione</option>'+values.map(v=>`<option value="${esc(v)}" ${norm(v)===norm(current)?'selected':''}>${esc(v)}</option>`).join('');
}
function renderAdequacao(){
 const body=$('adequacao-table-body');if(!body)return;
 const statusSelect=$('am-status');if(statusSelect){const old=statusSelect.value;statusSelect.innerHTML=adequateStatusOptions(old);statusSelect.value=old;}
 const rows=adequacaoMateriais;
 $('am-count').textContent=rows.length+' projeto(s) cadastrado(s)';
 body.innerHTML=rows.length?rows.map((r,i)=>{
  const id=esc(r.id||String(i));
  return `<tr>
   <td><div class="am-project-cell"><input class="editcell" data-am-id="${id}" data-am-key="project" value="${esc(r.project||'')}" aria-label="Projeto"><button type="button" class="secondary" data-delete-adequacao="${id}" title="Excluir projeto">Excluir</button></div></td>
   <td><select class="editcell" data-am-id="${id}" data-am-key="type"><option value="Manutenção" ${r.type==='Manutenção'?'selected':''}>Manutenção</option><option value="Obras" ${r.type==='Obras'?'selected':''}>Obras</option></select></td>
   <td><select class="editcell" data-am-id="${id}" data-am-key="statusSGO">${adequateStatusOptions(r.statusSGO||'')}</select></td>
   <td><input class="editcell" data-am-id="${id}" data-am-key="pi" value="${esc(r.pi||'')}" aria-label="PI"></td>
   <td><input class="editcell" type="date" data-am-id="${id}" data-am-key="doneDate" value="${esc(r.doneDate||'')}"></td>
   <td><select class="editcell" data-am-id="${id}" data-am-key="adequate"><option value="">Selecione</option><option ${r.adequate==='Sim'?'selected':''}>Sim</option><option ${r.adequate==='Não'?'selected':''}>Não</option></select></td>
   <td><select class="editcell" data-am-id="${id}" data-am-key="rfi"><option value="">Selecione</option><option ${r.rfi==='Sim'?'selected':''}>Sim</option><option ${r.rfi==='Não'?'selected':''}>Não</option></select></td>
   <td><input class="editcell" type="date" data-am-id="${id}" data-am-key="adequacyDate" value="${esc(r.adequacyDate||'')}"></td>
   <td class="obs-cell"><input class="editcell" data-am-id="${id}" data-am-key="obs" value="${esc(r.obs||'')}" aria-label="Observações"></td>
  </tr>`;
 }).join(''):'<tr><td colspan="9" class="empty">Nenhum projeto cadastrado para adequação de material.</td></tr>';
}
$('am-add')?.addEventListener('click',async()=>{
 const button=$('am-add');
 const project=$('am-project').value.trim(),type=$('am-type').value;
 if(!project){alert('Informe o número do projeto.');$('am-project').focus();return;}
 if(!type){alert('Selecione o tipo de obra.');$('am-type').focus();return;}
 if(!window.__adequacaoApi?.isReady()){alert('A conexão com o Supabase ainda não foi iniciada. Aguarde o status Banco conectado e tente novamente.');return;}
 const entry={id:'am-'+Date.now()+'-'+Math.random().toString(36).slice(2,9),project,type,statusSGO:$('am-status').value,pi:$('am-pi').value.trim(),doneDate:$('am-done').value,adequate:$('am-done-adequate').value,rfi:$('am-rfi').value,adequacyDate:$('am-date').value,obs:$('am-obs').value.trim()};
 button.disabled=true;button.textContent='Salvando...';
 try{
  await window.__adequacaoApi.save(entry);
  adequacaoMateriais.push(entry);renderAdequacao();
  ['am-project','am-type','am-status','am-pi','am-done','am-done-adequate','am-rfi','am-date','am-obs'].forEach(id=>{const el=$(id);if(el)el.value='';});
  $('am-bulk-info').textContent='Projeto incluído e salvo.';
 }catch(err){console.error(err);alert('Não foi possível salvar o projeto de adequação: '+(err.message||err));}
 finally{button.disabled=false;button.textContent='+ Inserir projeto';}
});
$('adequacao-table-body')?.addEventListener('change',async e=>{
 const el=e.target.closest('[data-am-id][data-am-key]');if(!el)return;
 const row=adequacaoMateriais.find(x=>String(x.id)===el.dataset.amId);if(!row)return;
 const key=el.dataset.amKey,previous=row[key];row[key]=el.value;
 try{await window.__adequacaoApi.save(row);}
 catch(err){row[key]=previous;renderAdequacao();alert('Não foi possível salvar a alteração: '+(err.message||err));}
});
$('adequacao-table-body')?.addEventListener('click',async e=>{
 const btn=e.target.closest('[data-delete-adequacao]');if(!btn)return;
 if(!confirm('Deseja excluir este projeto do controle de adequação de material?'))return;
 const index=adequacaoMateriais.findIndex(x=>String(x.id)===btn.dataset.deleteAdequacao);if(index<0)return;
 const [removed]=adequacaoMateriais.splice(index,1);renderAdequacao();
 try{await window.__adequacaoApi.remove(removed.id);}
 catch(err){adequacaoMateriais.splice(index,0,removed);renderAdequacao();alert('Não foi possível excluir: '+(err.message||err));}
});

// Importação em lote: aceita cabeçalhos equivalentes aos exibidos no controle.
$('am-bulk-template')?.addEventListener('click',()=>{
 const rows=[['Projeto','Tipo de obra','Status SGO','PI','Data de conclusão','Adequado?','RFI?','Data de adequação','Observações'],
 ['430000000','Manutenção','LIB. ATEC','FIM','10/12/2026','Não','Não','','Exemplo']];
 const ws=XLSX.utils.aoa_to_sheet(rows),wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Adequacao');
 XLSX.writeFile(wb,'modelo_adequacao_material.xlsx');
});
$('am-bulk-import')?.addEventListener('click',async()=>{
 const file=$('am-bulk-file')?.files?.[0],info=$('am-bulk-info');
 if(!file){alert('Selecione uma planilha Excel ou CSV.');return;}
 if(!window.__adequacaoApi?.isReady()){alert('A conexão com o Supabase ainda não está disponível. Aguarde o status Banco conectado e tente novamente.');return;}
 const btn=$('am-bulk-import');btn.disabled=true;info.textContent='Lendo planilha...';
 try{
  const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});
  const sheet=wb.SheetNames[0],raw=XLSX.utils.sheet_to_json(wb.Sheets[sheet],{defval:''});
  if(!raw.length)throw Error('A planilha não possui linhas de dados.');
  const key=o=>headerNorm(o);
  const pick=(r,aliases)=>{const k=Object.keys(r).find(x=>aliases.some(a=>key(x)===key(a)));return k===undefined?'':r[k];};
  const date=(v)=>{if(!v)return null;if(v instanceof Date&&!isNaN(v))return v.toISOString().slice(0,10);if(typeof v==='number'&&v>20000&&v<80000)return new Date(Math.round((v-25569)*86400000)).toISOString().slice(0,10);const t=String(v).trim();let m=t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);if(m)return `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`;return /^\d{4}-\d{2}-\d{2}$/.test(t)?t:null;};
  const entries=raw.map((r,i)=>{
   const project=String(pick(r,['Projeto','Nº Projeto','Numero do projeto'])).trim();
   if(!project)throw Error(`Linha ${i+2}: informe o projeto.`);
   const type=String(pick(r,['Tipo de obra','Tipo de projeto'])).trim();
   if(!['Manutenção','Manutencao','Obras','Obra'].includes(type))throw Error(`Linha ${i+2}: Tipo de obra deve ser Manutenção ou Obras.`);
   return {id:'am-'+Date.now()+'-'+i+'-'+Math.random().toString(36).slice(2,6),project,type:/obra/i.test(type)?'Obras':'Manutenção',
    statusSGO:String(pick(r,['Status SGO','Status'])).trim(),pi:String(pick(r,['PI','Parceira'])).trim(),
    doneDate:date(pick(r,['Data de conclusão','Data de conclusao'])),adequate:String(pick(r,['Adequado?','Adequado'])).trim(),
    rfi:String(pick(r,['RFI?','RFI'])).trim(),adequacyDate:date(pick(r,['Data de adequação','Data de adequacao'])),
    obs:String(pick(r,['Observações','Observacoes','Obs'])).trim()};
  });
  const invalid=entries.find(x=>x.adequate&&!['Sim','Não','Nao'].includes(x.adequate)||x.rfi&&!['Sim','Não','Nao'].includes(x.rfi));
  if(invalid)throw Error('Os campos Adequado? e RFI? aceitam apenas Sim ou Não.');
  entries.forEach(x=>{if(x.adequate==='Nao')x.adequate='Não';if(x.rfi==='Nao')x.rfi='Não';});
  await window.__adequacaoApi.saveMany(entries);
  info.textContent=`Importação concluída: ${entries.length} projeto(s) gravado(s) no controle de adequação.`;
  $('am-bulk-file').value='';
 }catch(err){console.error(err);info.textContent='Falha na importação: '+(err.message||err);alert(info.textContent);}
 finally{btn.disabled=false;}
});

function populatePendingFormOptions(){
 const sgo=$('pending-status-sgo'),sit=$('pending-situation');
 if(sgo){const old=sgo.value,vals=[...new Set(['-',...uniq('statusSGO')])];sgo.innerHTML='<option value="">Selecione</option>'+vals.map(v=>`<option value="${esc(v)}">${esc(v)}</option>`).join('');sgo.value=vals.includes(old)?old:'';}
 if(sit){const old=sit.value,vals=uniq('status');sit.innerHTML='<option value="">Selecione</option>'+vals.map(v=>`<option value="${esc(v)}">${esc(v)}</option>`).join('');sit.value=vals.includes(old)?old:'';}
}
$('add-manual-pending')?.addEventListener('click',async()=>{
 const button=$('add-manual-pending');
 if(!window.__tencelIsAdmin){alert('Somente o administrador pode cadastrar pendências. Entre como administrador e tente novamente.');return;}
 const projeto=$('pending-project').value.trim(),tipoObra=$('pending-type').value,statusSGO=$('pending-status-sgo').value,
  situacao=$('pending-situation').value,pi=$('pending-pi').value.trim(),obs=$('pending-description').value.trim();
 if(!projeto){alert('Informe o número do projeto.');$('pending-project').focus();return;}
 if(!tipoObra){alert('Selecione o tipo de obra.');$('pending-type').focus();return;}
 if(!window.__adequacaoApi?.isReady()){alert('A conexão com o Supabase ainda não foi iniciada. Aguarde e tente novamente.');return;}
 const entry={id:'pend-'+Date.now()+'-'+Math.random().toString(36).slice(2,9),projeto,tipoObra,statusSGO,situacao,pi,obs};
 button.disabled=true;button.textContent='Salvando...';manualPendencias.push(entry);renderManualPendencias();
 try{
  const saved=await persistLocal();if(!saved)throw new Error('O Supabase não confirmou a gravação da pendência.');
  ['pending-project','pending-type','pending-status-sgo','pending-situation','pending-pi','pending-description'].forEach(id=>{const el=$(id);if(el)el.value='';});
  $('pending-bulk-info').textContent='Pendência incluída e salva.';populatePendingFormOptions();
 }catch(err){manualPendencias=manualPendencias.filter(p=>p.id!==entry.id);renderManualPendencias();alert('Não foi possível inserir/salvar a pendência: '+(err.message||err));}
 finally{button.disabled=false;button.textContent='+ Inserir pendência';}
});
$('pending-bulk-template')?.addEventListener('click',()=>{
 if(!window.XLSX){alert('Biblioteca Excel não carregada.');return;}
 const rows=[['PROJETO','TIPO DE OBRA','STATUS SGO','SITUAÇÃO','PI','OBS'],['430150000','Obras','-','EM VIABILIDADE','FIM','Descrever a pendência']];
 const wb=XLSX.utils.book_new(),ws=XLSX.utils.aoa_to_sheet(rows);XLSX.utils.book_append_sheet(wb,ws,'PENDENCIAS');XLSX.writeFile(wb,'modelo_importacao_pendencias.xlsx');
});
$('pending-bulk-import')?.addEventListener('click',async()=>{
 if(!window.__tencelIsAdmin){alert('Somente o administrador pode importar pendências.');return;}
 const file=$('pending-bulk-file').files?.[0];if(!file){$('pending-bulk-info').textContent='Selecione uma planilha Excel ou CSV.';return;}
 if(!window.XLSX){$('pending-bulk-info').textContent='Biblioteca Excel não carregada.';return;}
 const btn=$('pending-bulk-import');btn.disabled=true;
 try{
  const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true}),sheet=wb.Sheets[wb.SheetNames[0]],records=XLSX.utils.sheet_to_json(sheet,{defval:''});
  const aliases={projeto:['PROJETO','NUMERO DO PROJETO','N PROJETO'],tipoObra:['TIPO DE OBRA','TIPO DE SERVICO','TIPO DE SERVIÇO','TIPO'],statusSGO:['STATUS SGO','STATUS'],situacao:['SITUACAO','SITUAÇÃO','SITUACAO PI','SITUAÇÃO PI'],pi:['PI','PARCEIRA'],obs:['OBS','OBSERVACAO','OBSERVAÇÃO','DESCRICAO DA PENDENCIA','DESCRIÇÃO DA PENDÊNCIA','DESCRICAO','PENDENCIA','PENDÊNCIA']};
  const find=(row,key)=>{const wanted=aliases[key].map(headerNorm),col=Object.keys(row).find(k=>wanted.includes(headerNorm(k)));return col===undefined?'':String(row[col]??'').trim();};
  const entries=[];let skipped=0;
  records.forEach(row=>{const entry={id:'pend-'+Date.now()+'-'+Math.random().toString(36).slice(2,9),projeto:find(row,'projeto'),tipoObra:find(row,'tipoObra'),statusSGO:find(row,'statusSGO'),situacao:find(row,'situacao'),pi:find(row,'pi'),obs:find(row,'obs')};if(!entry.projeto||!entry.tipoObra){skipped++;return;}entries.push(entry);});
  if(!entries.length)throw new Error('Nenhuma linha válida. Informe pelo menos PROJETO e TIPO DE OBRA.');
  manualPendencias.push(...entries);renderManualPendencias();const saved=await persistLocal();
  if(!saved){manualPendencias=manualPendencias.filter(p=>!entries.some(x=>x.id===p.id));renderManualPendencias();throw new Error('O Supabase não confirmou a gravação; as inclusões foram desfeitas.');}
  $('pending-bulk-info').textContent=`Importação concluída: ${entries.length} pendência(s) incluída(s); ${skipped} linha(s) ignorada(s).`;$('pending-bulk-file').value='';
 }catch(err){$('pending-bulk-info').textContent='Falha na importação: '+(err.message||err);alert($('pending-bulk-info').textContent);}
 finally{btn.disabled=false;}
});
$('pending-table-body')?.addEventListener('change',async e=>{
 const el=e.target.closest('[data-pending-index][data-pending-key]');if(!el)return;
 if(!window.__tencelIsAdmin){alert('Somente o administrador pode editar pendências.');renderManualPendencias();return;}
 const index=Number(el.dataset.pendingIndex),row=manualPendencias[index];if(!row)return;
 const key=el.dataset.pendingKey,previous=row[key];row[key]=el.value;
 try{const saved=await persistLocal();if(!saved)throw new Error('O Supabase não confirmou a alteração.');}
 catch(err){row[key]=previous;renderManualPendencias();alert('Não foi possível salvar a alteração: '+(err.message||err));}
});
$('pendingtable')?.addEventListener('click',async e=>{
 const btn=e.target.closest('[data-delete-ledger-pending]');if(!btn)return;
 if(!window.__tencelIsAdmin){alert('Somente o administrador pode excluir pendências.');return;}
 const i=Number(btn.dataset.deleteLedgerPending);if(!Number.isInteger(i)||!manualPendencias[i])return;
 if(!confirm('Excluir esta pendência do controle?'))return;
 const previous=[...manualPendencias];manualPendencias.splice(i,1);render();
 const ok=await persistLocal();if(!ok){manualPendencias=previous;render();alert('Não foi possível confirmar a exclusão no Supabase. A pendência foi restaurada.');}
});
$('pending-table-body')?.addEventListener('click',async e=>{
 const btn=e.target.closest('[data-delete-manual-pending]');if(!btn)return;
 if(!window.__tencelIsAdmin){alert('Somente o administrador pode excluir pendências.');return;}
 const i=Number(btn.dataset.deleteManualPending);if(!Number.isInteger(i)||!manualPendencias[i])return;
 if(!confirm('Deseja excluir esta pendência?'))return;
 const previous=[...manualPendencias];manualPendencias.splice(i,1);renderManualPendencias();
 const ok=await persistLocal();if(!ok){manualPendencias=previous;renderManualPendencias();alert('A exclusão não foi confirmada no Supabase. A pendência foi restaurada.');}
});
document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>{if(b.dataset.page==='health'&&!window.__tencelIsAdmin){alert('A aba Saúde do sistema é restrita ao administrador.');return;}document.querySelectorAll('nav button').forEach(x=>x.classList.remove('active'));document.querySelectorAll('.page').forEach(x=>x.classList.remove('active'));b.classList.add('active');$('page-'+b.dataset.page).classList.add('active');if(b.dataset.page==='health')window.__tencelRenderHealth?.();if(b.dataset.page==='production')renderProductionDaily();requestAnimationFrame(refreshVisibleCharts)});
$('export').onclick=()=>{let d=filtered();if(!d.length){alert('Não há registros para exportar.');return}let keys=['project','city','pi','reg','days','deadline','doneDate','cycle','photos','status','budget','asbuilt','obs'];let labels=['PROJETO','CIDADE','PI','DATA REGULATÓRIA','DIAS RESTANTES','PRAZO','DATA DE CONCLUSÃO','CICLO','FOTOS ANEXADAS?','SITUAÇÃO','VALOR ORÇADO','VALOR AS BUILT','OBS'];let csv=[labels,...d.map(r=>keys.map(k=>k==='days'?daysRemainingFormula(r):k==='deadline'?deadlineFormula(r):str(get(r,k))))].map(row=>row.map(v=>'"'+String(v??'').replace(/"/g,'""')+'"').join(';')).join('\r');let blob=new Blob(['\ufeff'+csv],{type:'text/csv;charset=utf-8;'}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download='carteira_filtrada.csv';a.click();URL.revokeObjectURL(url)};

const fieldNames={type:'TIPO DE SERVIÇO',statusSGO:'STATUS SGO',project:'PROJETO',proj:'PROJ',reference:'REFERÊNCIA',city:'CIDADE',pi:'PI',reg:'DATA REGULATÓRIA',deadline:'PRAZO',doneDate:'DATA DE CONCLUSÃO',cycle:'CICLO',photos:'FOTOS ANEXADAS?',status:'SITUAÇÃO',obs:'OBSERVAÇÃO',budget:'VALOR ORÇ.',asbuilt:'VALOR AS BUILT'};
function setField(r,k,v){const aliases=(cols[k]||[]).map(norm);let key=Object.keys(r).find(x=>aliases.includes(norm(x)));if(!key)key=fieldNames[k]||k.toUpperCase();r[key]=v}
function isoDate(v){const d=dateVal(v);if(!d)return '';return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`}
function editableInput(r,k,idx){
 const val=k==='year'?yearValue(r):str(get(r,k));
 if(k==='type')return `<select class="editcell" data-row="${idx}" data-key="type"><option ${val==='Manutenção RD'?'selected':''}>Manutenção RD</option><option ${val==='Obras RD'?'selected':''}>Obras RD</option><option ${(!val||val==='Não classificado')?'selected':''}>Não classificado</option></select>`;
 if(k==='statusSGO'){
  const options=[...new Set(['-',...uniq('statusSGO'),val].filter(Boolean))].sort((a,b)=>a==='-'?-1:b==='-'?1:a.localeCompare(b,'pt-BR',{sensitivity:'base'}));
  return `<select class="editcell" data-row="${idx}" data-key="statusSGO"><option value="">Selecione</option>${options.map(x=>`<option value="${esc(x)}" ${norm(val)===norm(x)?'selected':''}>${esc(x)}</option>`).join('')}</select>`;
 }
 if(k==='proj'){
  const current=norm(val).replace(/[^A-Z0-9]/g,'');
  return `<select class="editcell proj-select" data-row="${idx}" data-key="proj"><option value="">-</option><option value="V1" ${current==='V1'?'selected':''}>V1</option><option value="V2" ${current==='V2'?'selected':''}>V2</option></select>`;
 }
 if(k==='photos')return `<select class="editcell" data-row="${idx}" data-key="photos"><option ${norm(val)==='SIM'?'selected':''}>SIM</option><option ${norm(val)==='NAO'?'selected':''}>NÃO</option><option ${!val?'selected':''} value="">—</option></select>`;
  if(k==='status'){
   const options=['CANCELADO','SUSPENSO','FINALIZAR','EM VIABILIDADE','REPROGRAMAR','PEND PROGRAMAÇÃO','PROGRAMAÇÃO PARCIAL','EXECUTADO'];
   const current=val||'';
   const optionStyles={'CANCELADO':'background:#8b0000;color:#fff','SUSPENSO':'background:#f4a6a6;color:#651515','FINALIZAR':'background:#b9dcff;color:#123b63','EM VIABILIDADE':'background:#d9c2f0;color:#45206b','REPROGRAMAR':'background:#222;color:#fff','PEND PROGRAMAÇÃO':'background:#123b70;color:#fff','PROGRAMAÇÃO PARCIAL':'background:#f4a340;color:#492600','EXECUTADO':'background:#176b3a;color:#fff'};
   return `<select class="editcell status-cell ${statusClass(current)}" data-row="${idx}" data-key="status"><option value="">Selecione</option>${options.map(x=>`<option style="${optionStyles[x]||''}" ${norm(current)===norm(x)?'selected':''}>${x}</option>`).join('')}${current&&!options.some(x=>norm(x)===norm(current))?`<option selected>${esc(current)}</option>`:''}</select>`;
  }
  if(k==='year')return `<input class="editcell year-cell" type="number" min="2000" max="2100" data-row="${idx}" data-key="year" value="${esc(val|| (dateVal(get(r,'reg'))?dateVal(get(r,'reg')).getFullYear():'') )}">`;
 if(k==='reg'||k==='doneDate'){
  const d=dateVal(val),formatted=d?d.toLocaleDateString('pt-BR') : '-';
  return `<input class="editcell date date-text" type="text" inputmode="numeric" maxlength="10" placeholder="01/12/2000" data-row="${idx}" data-key="${k}" value="${formatted}" aria-label="Data no formato DD/MM/AAAA">`;
 }
 if(k==='obs')return `<textarea class="editcell obs-edit" rows="2" data-row="${idx}" data-key="obs" title="Editar observação">${esc(val)}</textarea>`;
 if(k==='budget'||k==='asbuilt')return `<input class="editcell money-input" type="text" inputmode="decimal" data-row="${idx}" data-key="${k}" value="${val!==''?esc(brl(val)):''}" title="Editar ${fieldNames[k]}" placeholder="R$ 0,00" aria-label="${fieldNames[k]} em reais">`;
 const cls=k==='project'?'project-compact':k==='reference'?'reference-roomy':k==='city'?'city-roomy':k==='obs'?'wide':'';
 return `<input class="editcell ${cls}" type="text" data-row="${idx}" data-key="${k}" value="${esc(val)}" title="Editar ${fieldNames[k]}">`;
}
const summaryFilterConfig={
 finance:{project:r=>str(get(r,'project')),cycle:r=>str(get(r,'cycle'))},
 finalizing:{project:r=>str(get(r,'project')),status:r=>str(get(r,'status')),type:r=>str(get(r,'type')),cycle:r=>str(get(r,'cycle')),doneDate:r=>{const d=dateVal(get(r,'doneDate'));return d?d.toLocaleDateString('pt-BR'):'';}}
};
function applySummaryFilters(rows,tableId){
 const cfg=summaryFilterConfig[tableId]||{};
 Object.keys(cfg).forEach(key=>{
  const el=document.querySelector(`[data-summary-table="${tableId}"][data-summary-filter="${key}"]`);
  if(!el)return;
  const selected=[...el.selectedOptions].map(o=>o.value);
  const vals=[...new Set(rows.map(cfg[key]).filter(v=>v&&v!=='-'))].sort((a,b)=>a.localeCompare(b,'pt-BR',{numeric:true,sensitivity:'base'}));
  el.innerHTML=vals.map(v=>`<option value="${esc(v)}">${esc(v)}</option>`).join('');
  [...el.options].forEach(o=>o.selected=selected.includes(o.value));
 });
 const active=Object.keys(cfg).map(key=>[key,[...document.querySelector(`[data-summary-table="${tableId}"][data-summary-filter="${key}"]`)?.selectedOptions||[]].map(o=>norm(o.value))]).filter(([,v])=>v.length);
 return rows.filter(r=>active.every(([key,vals])=>vals.includes(norm(cfg[key](r)))));
}
document.addEventListener('change',e=>{
 const el=e.target.closest('[data-summary-filter]');if(!el)return;
 if(el.dataset.summaryTable==='finance')renderFinanceView(filtered());
 if(el.dataset.summaryTable==='finalizing')renderFinalizing(filtered());
});
function renderFinanceTable(financeRows,sourceRows){
 const body=$('financeTable'); if(!body)return;
 const totalBudget=financeRows.reduce((s,r)=>s+r.budget,0),totalAsbuilt=financeRows.reduce((s,r)=>s+r.asbuilt,0);
 const limit=tablePageLimits.financeTable||100;const pageRows=financeRows.slice(0,limit);
 body.innerHTML=pageRows.length?pageRows.map((r,i)=>{const idx=data.indexOf(sourceRows[i]);return `<tr><td>${esc(r.cycle||'—')}</td><td>${esc(r.project)}</td><td><input class="money-input" type="text" inputmode="decimal" data-finance-row="${idx}" data-finance-key="budget" value="${r.budget?esc(brl(r.budget)):''}" placeholder="R$ 0,00"></td><td><input class="money-input" type="text" inputmode="decimal" data-finance-row="${idx}" data-finance-key="asbuilt" value="${r.asbuilt?esc(brl(r.asbuilt)):''}" placeholder="R$ 0,00"></td></tr>`}).join(''):'<tr><td colspan="4" class="empty">Importe a planilha para preencher o controle financeiro.</td></tr>';
 addLoadMore('financeTable',financeRows.length,pageRows.length);
 set('finance-total-budget',brl(totalBudget));set('finance-total-asbuilt',brl(totalAsbuilt));set('finance-count',financeRows.length);set('finance-count-label',financeRows.length+' projetos');set('finance-foot-budget',brl(totalBudget));set('finance-foot-asbuilt',brl(totalAsbuilt));
}
function populateIndependentCycleFilters(){
 if(!cycleOptionsDirty)return;
 const cycles=[...new Set(data.map(r=>str(get(r,'cycle'))).filter(v=>v&&v!=='-'))].sort((a,b)=>a.localeCompare(b,'pt-BR'));
 ['finance-cycle-filter','finalizing-cycle-filter','programming-cycle-filter'].forEach(id=>{const el=$(id);if(!el)return;const old=el.value;el.innerHTML='<option value="">Todos os ciclos</option>'+cycles.map(v=>`<option value="${esc(v)}">${esc(v)}</option>`).join('');el.value=cycles.includes(old)?old:'';});cycleOptionsDirty=false;
}
let pendingFinanceChart=null;
function drawFinanceChart(rows){const canvas=$('finance-comparison-chart');if(!canvas)return;const labels=rows.map(x=>x.project),budgets=rows.map(x=>x.budget),asbuilts=rows.map(x=>x.asbuilt);if(chartRefs['finance-comparison-chart']){const c=chartRefs['finance-comparison-chart'];c.data.labels=labels;c.data.datasets[0].data=budgets;c.data.datasets[1].data=asbuilts;c.update('none');return;}chartRefs['finance-comparison-chart']=new Chart(canvas,{type:'bar',data:{labels,datasets:[{label:'Valor orçado',data:budgets,backgroundColor:'#2563a6',borderRadius:3},{label:'Valor As Built',data:asbuilts,backgroundColor:'#2c9caa',borderRadius:3}]},options:{responsive:true,maintainAspectRatio:false,animation:false,plugins:{legend:{display:true,position:'bottom',labels:{color:'#000'}},tooltip:{callbacks:{label:c=>c.dataset.label+': '+brl(c.raw)}}},scales:{x:{ticks:{autoSkip:true,maxRotation:60,minRotation:30}},y:{beginAtZero:true,ticks:{callback:v=>Number(v).toLocaleString('pt-BR',{notation:'compact',style:'currency',currency:'BRL'})}}}}});}
function renderFinanceView(sourceRows=data){const cycle=$('finance-cycle-filter')?.value||'';let rows=sourceRows.filter(r=>!cycle||str(get(r,'cycle'))===cycle);rows=applySummaryFilters(rows,'finance');const financeRows=rows.map(r=>({project:str(get(r,'project'))||'Sem número',cycle:str(get(r,'cycle')),budget:moneyNumber(get(r,'budget')),asbuilt:moneyNumber(get(r,'asbuilt'))}));renderFinanceTable(financeRows,rows);pendingFinanceChart=financeRows;const page=$('finance-comparison-chart')?.closest('.page');if(!page||page.classList.contains('active'))drawFinanceChart(financeRows);}
$('finance-cycle-filter')?.addEventListener('change',()=>renderFinanceView(filtered()));
$('programming-cycle-filter')?.addEventListener('change',()=>render());
$('financeTable')?.addEventListener('change',e=>{const el=e.target.closest('[data-finance-row]');if(!el)return;const r=data[Number(el.dataset.financeRow)];if(!r)return;setField(r,el.dataset.financeKey,moneyNumber(el.value));render();persistLocal()});
$('financeTable')?.addEventListener('focusin',e=>{const el=e.target.closest('[data-finance-row]');if(el)el.value=el.value?String(moneyNumber(el.value)).replace('.',','):''});
$('financeTable')?.addEventListener('focusout',e=>{const el=e.target.closest('[data-finance-row]');if(el&&el.value.trim())el.value=brl(moneyNumber(el.value))});
function renderEditableTable(rows){
 const body=$('alltable');
 const filterKeys=['project','type','statusSGO','proj','reference','city','pi','projectType','reg','days','deadline','year','doneDate','cycle','photos','status','obs'];
 const valueFor=(r,k)=>k==='reg'||k==='doneDate'?(isoDate(get(r,k))||''):k==='days'?String(daysRemainingFormula(r)):k==='deadline'?deadlineFormula(r):k==='year'?String(yearValue(r)??''):k==='proj'?(()=>{const v=norm(str(get(r,k))).replace(/[^A-Z0-9]/g,'');return v==='V1'?'V1':v==='V2'?'V2':''})():str(get(r,k));
 // Cada cabeçalho recebe a lista completa e atualizada de valores existentes naquele campo.
 if(filterOptionsDirty){filterKeys.forEach(k=>{const el=document.querySelector(`[data-col-filter="${k}"]`);if(!el)return;const selected=[...el.selectedOptions].map(o=>o.value);const values=k==='proj'?['V1','V2'].filter(v=>rows.some(r=>valueFor(r,k)===v)):[...new Set(rows.map(r=>valueFor(r,k)).filter(v=>v&&v!=='-'))].sort((a,b)=>((k==='reg'||k==='doneDate')?a.localeCompare(b):a.localeCompare(b,'pt-BR',{numeric:true,sensitivity:'base'})));el.innerHTML=values.map(v=>`<option value="${esc(v)}">${esc(v)}</option>`).join('');[...el.options].forEach(o=>o.selected=selected.includes(o.value));});filterOptionsDirty=false;}
 const activeFilters=[...document.querySelectorAll('[data-col-filter]')].map(el=>[el.dataset.colFilter,[...el.selectedOptions].map(o=>norm(o.value))]).filter(([,vals])=>vals.length);
 let visibleRows=rows.filter(r=>activeFilters.every(([k,vals])=>vals.includes(norm(valueFor(r,k)))));
 const sortControl=[...document.querySelectorAll('[data-date-sort]')].find(el=>el.value);
 if(sortControl){const key=sortControl.dataset.dateSort,dir=sortControl.value==='asc'?1:-1;visibleRows=[...visibleRows].sort((a,b)=>{const da=dateVal(get(a,key)),db=dateVal(get(b,key));if(!da&&!db)return 0;if(!da)return 1;if(!db)return -1;return (da-db)*dir;});}
 const limit=tablePageLimits.alltable||100;const pageRows=visibleRows.slice(0,limit);body.innerHTML=pageRows.length?pageRows.map(r=>{
  const idx=getDataIndex(r);
  return `<tr>
   <td>${editableInput(r,'project',idx)}</td>
   <td>${editableInput(r,'type',idx)}</td>
   <td>${editableInput(r,'statusSGO',idx)}</td>
   <td>${editableInput(r,'proj',idx)}</td>
   <td>${editableInput(r,'reference',idx)}</td>
   <td>${editableInput(r,'city',idx)}</td>
   <td>${editableInput(r,'pi',idx)}</td>
   <td>${editableInput(r,'projectType',idx)}</td>
   <td>${editableInput(r,'reg',idx)}</td>
   <td class="computed">${daysRemainingFormula(r)===''?'—':daysRemainingFormula(r)}</td>
   <td class="computed">${esc(deadlineFormula(r))||'—'}</td>
   <td>${editableInput(r,'year',idx)}</td>
   <td>${editableInput(r,'doneDate',idx)}</td>
   <td>${editableInput(r,'cycle',idx)}</td>
   <td>${editableInput(r,'photos',idx)}</td>
   <td>${editableInput(r,'status',idx)}</td>
   <td>${editableInput(r,'obs',idx)}</td>
  </tr>`;
 }).join(''):'<tr><td colspan="17" class="empty">Nenhum registro encontrado.</td></tr>';addLoadMore('alltable',visibleRows.length,pageRows.length);
}
function moneyNumber(v){if(typeof v==='number')return Number.isFinite(v)?v:0;if(v===null||v===undefined||v==='')return 0;let s=String(v).trim().replace(/R\$/gi,'').replace(/\s/g,'').replace(/[^0-9,().+-]/g,'');if(!s||s==='-')return 0;let negative=/^\(.*\)$/.test(s);s=s.replace(/[()]/g,'');if(s.includes(',')&&s.includes('.')){if(s.lastIndexOf(',')>s.lastIndexOf('.'))s=s.replace(/\./g,'').replace(',','.');else s=s.replace(/,/g,'')}else if(s.includes(','))s=s.replace(',','.');const n=Number(s);return Number.isFinite(n)?(negative?-Math.abs(n):n):0}
function brl(v){return moneyNumber(v).toLocaleString('pt-BR',{style:'currency',currency:'BRL'})}
function isToFinalize(r){return ['EXECUCAO','EM EXECUCAO','FINALIZAR','EXECUTADO','FINALIZADO','CONCLUIDO','CONCLUIDA'].includes(norm(str(get(r,'status'))))}
function finalizingDate(r){return dateVal(get(r,'doneDate'))||dateVal(get(r,'reg'))||null}
function sortOldestFirst(list){return [...list].sort((a,b)=>{const da=finalizingDate(a),db=finalizingDate(b);if(da&&db)return da-db;if(da)return -1;if(db)return 1;return str(get(a,'project')).localeCompare(str(get(b,'project')),'pt-BR',{numeric:true})})}
function renderFinalizing(rows){
 const cycle=$('finalizing-cycle-filter')?.value||'';let base=rows.filter(r=>isToFinalize(r)&&(!cycle||str(get(r,'cycle'))===cycle));base=applySummaryFilters(base,'finalizing');const list=sortOldestFirst(base),body=$('finalizingTable');
 let totalBudget=0,totalAsbuilt=0,pending=0;
 body.innerHTML=list.length?list.map(r=>{const i=getDataIndex(r),budget=moneyNumber(get(r,'budget')),asbuilt=moneyNumber(get(r,'asbuilt'));totalBudget+=budget;totalAsbuilt+=asbuilt;if(!str(get(r,'asbuilt'))||asbuilt===0)pending++;
 const typ=esc(str(get(r,'type'))||'Não classificado'),status=esc(str(get(r,'status'))||'—');
 const statusNorm=norm(str(get(r,'status')));const rowClass=statusNorm==='EXECUTADO'||statusNorm==='EXECUTADO'?'project-executed':'project-to-finalize';const tagClass=rowClass==='project-executed'?'green':'amber';return `<tr class="${rowClass}"><td>${esc(str(get(r,'project'))||'—')}</td><td><span class="tag ${tagClass}">${status}</span></td><td>${typ}</td><td>${esc(str(get(r,'cycle'))||'—')}</td><td>${dateVal(get(r,'doneDate'))?dateVal(get(r,'doneDate')).toLocaleDateString('pt-BR'):'-'}</td><td>${brl(budget)}</td><td><input class="money-input" type="text" inputmode="decimal" placeholder="R$ 0,00" value="${moneyNumber(get(r,'asbuilt'))?esc(brl(get(r,'asbuilt'))):''}" data-asbuilt-row="${i}" aria-label="Valor As Built do projeto ${esc(str(get(r,'project')))}"></td><td><textarea class="cycle-issue" rows="2" data-cycle-issue="${i}" placeholder="Descreva o imprevisto que impediu a finalização no ciclo">${esc(str(r['IMPREVISTO CICLO']||''))}</textarea></td></tr>`;
 }).join(''):'<tr><td colspan="8" class="empty">Nenhum projeto com status EXECUÇÃO ou FINALIZAR nos filtros selecionados.</td></tr>';
 set('f-count',list.length);set('f-done',list.filter(r=>done(r)||['FINALIZADO','CONCLUIDO','CONCLUIDA'].includes(norm(str(get(r,'status'))))).length);set('f-tofinish',list.filter(r=>!done(r)&&!['FINALIZADO','CONCLUIDO','CONCLUIDA'].includes(norm(str(get(r,'status'))))).length);set('f-budget',brl(totalBudget));set('f-asbuilt',brl(totalAsbuilt));set('f-pending',pending);set('finalizing-count',list.length+' projetos');set('ft-total-projects','Total: '+list.length);set('ft-budget',brl(totalBudget));set('ft-asbuilt',brl(totalAsbuilt));
}
document.addEventListener('change',e=>{const el=e.target.closest('[data-table-obs]');if(!el)return;const r=data[Number(el.dataset.tableObs)];if(!r)return;setField(r,'obs',el.value.trim());persistLocal()});
$('finalizingTable').addEventListener('focusin',e=>{const el=e.target.closest('[data-asbuilt-row]');if(el)el.value=el.value?String(moneyNumber(el.value)).replace('.',','):''});
$('finalizingTable').addEventListener('focusout',e=>{const el=e.target.closest('[data-asbuilt-row]');if(el&&el.value.trim())el.value=brl(moneyNumber(el.value))});
$('finalizingTable').addEventListener('change',e=>{const issue=e.target.closest('[data-cycle-issue]');if(!issue)return;const r=data[Number(issue.dataset.cycleIssue)];if(!r)return;r['IMPREVISTO CICLO']=issue.value.trim();persistLocal()});
$('finalizingTable').addEventListener('change',e=>{const el=e.target.closest('[data-asbuilt-row]');if(!el)return;const r=data[Number(el.dataset.asbuiltRow)];if(!r)return;setField(r,'asbuilt',moneyNumber(el.value));render();persistLocal()});
$('finalizing-cycle-filter')?.addEventListener('change',()=>renderFinalizing(filtered()));
$('saveFinalizing').onclick=persistLocal;
$('exportFinalizing').onclick=()=>{if(!window.XLSX){alert('Biblioteca Excel não carregada.');return}const cycle=$('finalizing-cycle-filter')?.value||'';const list=sortOldestFirst(data.filter(r=>isToFinalize(r)&&(!cycle||str(get(r,'cycle'))===cycle)));const rows=[['PROJETOS','STATUS','TIPO','CICLO','DATA DE CONCLUSÃO','VALOR ORÇ.','VALOR AS BUILT','IMPREVISTO / MOTIVO DA NÃO FINALIZAÇÃO'],...list.map(r=>[str(get(r,'project')),str(get(r,'status')),str(get(r,'type')),str(get(r,'cycle')),str(get(r,'doneDate')),moneyNumber(get(r,'budget')),moneyNumber(get(r,'asbuilt')),str(r['IMPREVISTO CICLO']||'')])];const wb=XLSX.utils.book_new(),ws=XLSX.utils.aoa_to_sheet(rows);XLSX.utils.book_append_sheet(wb,ws,'A FINALIZAR');XLSX.writeFile(wb,'projetos_a_finalizar_no_ciclo.xlsx')};
function persistLocal(){try{localStorage.setItem('centralGestaoObrasRD_v2',JSON.stringify(data));$('saveInfo').textContent='Salvo neste navegador às '+new Date().toLocaleTimeString('pt-BR');}catch(e){$('saveInfo').textContent='Não foi possível salvar localmente. Exporte uma cópia Excel/CSV.'}}
function populateStatusSGOOptions(){
 const el=$('np-statusSGO');if(!el||!statusSGOOptionsDirty)return;const old=el.value;
 const values=[...new Set(['-',...uniq('statusSGO')])];el.innerHTML='<option value="">Selecione</option>'+values.map(v=>`<option value="${esc(v)}">${esc(v)}</option>`).join('');
 if(values.includes(old))el.value=old;statusSGOOptionsDirty=false;
}
function refreshFilters(){filterOptionsDirty=true;operationalFilterOptionsDirty=true;cycleOptionsDirty=true;statusSGOOptionsDirty=true;['city','status','pi','cycle','reference'].forEach(k=>fill('f-'+k,uniq(k),k==='cycle'?'Todos':'Todas'))}
document.querySelectorAll('[data-col-filter]').forEach(el=>el.addEventListener(el.tagName==='INPUT'&&el.type!=='date'?'input':'change',()=>{tablePageLimits.alltable=100;renderEditableTable(filtered())}));
 document.querySelectorAll('[data-date-sort]').forEach(el=>el.addEventListener('change',()=>{tablePageLimits.alltable=100;if(el.value)document.querySelectorAll('[data-date-sort]').forEach(other=>{if(other!==el)other.value=''});renderEditableTable(filtered())}));
 $('alltable').addEventListener('focusin',e=>{
 const date=e.target.closest('.date-empty[data-row]');
 if(date){date.type='date';date.value='';date.classList.remove('date-empty');}
 const el=e.target.closest('.money-input[data-row]');if(el)el.value=el.value?String(moneyNumber(el.value)).replace('.',','):'';
});
$('alltable').addEventListener('focusout',e=>{
 const date=e.target.closest('input.date[data-row]');
 if(date&&date.type==='date'&&!date.value){date.type='text';date.value='-';date.classList.add('date-empty');}
});
$('alltable').addEventListener('focusout',e=>{const el=e.target.closest('.money-input[data-row]');if(el&&el.value.trim())el.value=brl(moneyNumber(el.value))});
$('alltable').addEventListener('change',e=>{
 const el=e.target.closest('[data-row][data-key]');if(!el)return;
 const r=data[Number(el.dataset.row)];if(!r)return;
 const key=el.dataset.key;let value=(key==='budget'||key==='asbuilt')?moneyNumber(el.value):el.value;if(key==='reg'||key==='doneDate'){const m=String(el.value).trim().match(/^(\d{2})\/(\d{2})\/(\d{4})$/);if(el.value.trim()&&!m){alert('Informe a data no formato DD/MM/AAAA, por exemplo 01/12/2000.');el.focus();return;}if(m){const d=new Date(+m[3],+m[2]-1,+m[1]);if(d.getFullYear()!==+m[3]||d.getMonth()!==+m[2]-1||d.getDate()!==+m[1]){alert('Data inválida. Use o formato DD/MM/AAAA.');el.focus();return;}value=`${m[3]}-${m[2]}-${m[1]}`;}else value='-';}setField(r,key,value);refreshFilters();render();persistLocal();
});
$('alltable').addEventListener('keydown',e=>{if(e.key==='Enter'&&e.target.matches('input'))e.target.blur()});

function selectedService(){return $('f-type').value||''}
function openNewProject(){
 const panel=$('newProjectPanel');panel.classList.add('open');
 $('np-type').value=selectedService()==='Manutenção RD'||selectedService()==='Obras RD'?selectedService():'';
 $('np-project').focus();
}
$('addProject').onclick=openNewProject;
$('cancelNewProject').onclick=()=>{$('newProjectPanel').classList.remove('open');$('bulkInfo').textContent=''};
$('saveNewProject').onclick=()=>{
 const type=$('np-type').value,project=$('np-project').value.trim(),city=$('np-city').value.trim();
 if(!type||!project||!city){alert('Preencha os campos obrigatórios: Tipo de serviço, Projeto e Cidade.');return}
 const r={TIPO:type,PROJETO:project,PROJ:$('np-proj').value.trim(),'STATUS SGO':$('np-statusSGO').value.trim(),REFERÊNCIA:$('np-reference').value.trim(),CIDADE:city,PI:$('np-pi').value.trim(),'TIPO DE PROJETO':$('np-projectType').value.trim(),'DATA REGULATÓRIA':$('np-reg').value||'-',PRAZO:$('np-deadline').value.trim(),ANO:$('np-reg').value?new Date($('np-reg').value+'T00:00:00').getFullYear():'','DATA DE CONCLUSÃO':$('np-doneDate').value||'-',CICLO:$('np-cycle').value.trim(),'FOTOS ANEXADAS?':$('np-photos').value,SITUAÇÃO:$('np-status').value,OBSERVAÇÃO:$('np-obs').value.trim()};
 data.unshift(r);$('f-type').value=type;document.querySelectorAll('.service-tab').forEach(x=>x.classList.toggle('active',x.dataset.service===type));
 ['np-project','np-proj','np-statusSGO','np-reference','np-projectType','np-city','np-pi','np-reg','np-deadline','np-doneDate','np-cycle','np-obs'].forEach(id=>$(id).value='');$('np-status').value='EM TRATATIVA';$('np-photos').value='NÃO';
 $('newProjectPanel').classList.remove('open');refreshFilters();updateServiceCounts();render();persistLocal();
};
$('downloadTemplate').onclick=()=>{
 if(!window.XLSX){alert('Biblioteca Excel não carregada.');return}
 const headers=['TIPO','PROJETO','PROJ','STATUS SGO','REFERÊNCIA','CIDADE','PI','TIPO DE PROJETO','DATA REGULATÓRIA','DIAS RESTANTES','PRAZO','ANO','DATA DE CONCLUSÃO','CICLO','FOTOS ANEXADAS?','SITUAÇÃO','OBSERVAÇÃO','VALOR ORÇ.','VALOR AS BUILT'];
 const sample=[['Obras RD','430150000','V1','','ETR-MT-OBRAS-RD-CE-TENCEL-0597','TRINDADE','UNI','EXTENSÃO DE REDE BT','2027-01-30','','Acima de 30 dias',2027,'','JAN-2027','NÃO','EM VIABILIDADE','','25000',0]];
 const wb=XLSX.utils.book_new(),ws=XLSX.utils.aoa_to_sheet([headers,...sample]);XLSX.utils.book_append_sheet(wb,ws,'NOVOS PROJETOS');XLSX.writeFile(wb,'modelo_importacao_projetos_RD.xlsx');
};
$('bulkImport').onclick=async()=>{
 const file=$('bulkFile').files[0];if(!file){alert('Selecione um arquivo Excel ou CSV.');return}
 if(!window.XLSX){alert('Biblioteca Excel não carregada.');return}
 try{
  const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true}),sheet=wb.Sheets[wb.SheetNames[0]],rows=XLSX.utils.sheet_to_json(sheet,{defval:''});
  if(!rows.length)throw Error('O arquivo não contém linhas de dados.');
  const aliases={type:['TIPO','TIPO DE SERVIÇO','CLASSIFICAÇÃO'],project:['PROJETO','Nº PROJETO','NUMERO DO PROJETO','CODIGO DO PROJETO'],proj:['PROJ'],statusSGO:['STATUS SGO','SITUAÇÃO SGO','SITUACAO SGO','SGO'],reference:['REFERÊNCIA','REFERENCIA'],projectType:['TIPO DE PROJETO'],city:['CIDADE','MUNICIPIO'],pi:['PI','PARCEIRA'],reg:['DATA REGULATÓRIA','DATA REGULATORIA'],deadline:['PRAZO'],year:['ANO'],doneDate:['DATA DE CONCLUSÃO','DATA DE CONCLUSAO'],cycle:['CICLO'],photos:['FOTOS ANEXADAS?','FOTOS ANEXADAS'],status:['SITUAÇÃO','SITUACAO','STATUS'],obs:['OBS','OBSERVAÇÃO','OBSERVACAO'],budget:['VALOR ORÇ.','VALOR ORÇADO','VALOR ORÇADO R$','VALOR ORÇAMENTO','VALOR DO ORÇAMENTO','ORÇADO','VALOR ORCADO','VALOR ORCADO R$','VALOR ORCAMENTO','VALOR DO ORCAMENTO'],asbuilt:['VALOR ASBUILT','VALOR AS BUILT','VALOR AS BUILT R$','ASBUILT','VALOR ASBUILT','VALOR DO AS BUILT','VALOR AS BUILT (PONTO R$ 112,46)']};
  const find=(r,k)=>{const names=aliases[k].map(headerNorm),key=Object.keys(r).find(x=>names.includes(headerNorm(x)));return key===undefined?'':r[key]};
  let added=0,skipped=0,errors=[];const forced=selectedService();
  rows.forEach((row,i)=>{
   const project=str(find(row,'project')),city=str(find(row,'city'));if(!project||!city){skipped++;errors.push(`Linha ${i+2}: projeto ou cidade não informado`);return}
   // Quando a importação é feita dentro de uma carteira específica, ela prevalece sobre a coluna TIPO do Excel.
   let type=forced||str(find(row,'type'));if(!['Manutenção RD','Obras RD'].includes(type)){skipped++;errors.push(`Linha ${i+2}: selecione Manutenção RD ou Obras RD antes de importar, ou informe TIPO no Excel`);return}
   const r={TIPO:type,PROJETO:project,PROJ:str(find(row,'proj')).toUpperCase().replace(/[^A-Z0-9]/g,''),'STATUS SGO':str(find(row,'statusSGO')),REFERÊNCIA:str(find(row,'reference')),CIDADE:city,PI:str(find(row,'pi')),'TIPO DE PROJETO':str(find(row,'projectType')),'DATA REGULATÓRIA':str(find(row,'reg')),PRAZO:str(find(row,'deadline')),ANO:str(find(row,'year'))||((dateVal(find(row,'reg'))||{}).getFullYear?.()??''),'DATA DE CONCLUSÃO':str(find(row,'doneDate')),CICLO:str(find(row,'cycle')),'FOTOS ANEXADAS?':str(find(row,'photos'))||'NÃO',SITUAÇÃO:str(find(row,'status'))||'EM VIABILIDADE',OBSERVAÇÃO:str(find(row,'obs')),'VALOR ORÇ.':moneyNumber(moneySourceValue(row,'budget')),'VALOR AS BUILT':moneyNumber(moneySourceValue(row,'asbuilt'))};
   data.push(r);added++;
  });
  if(added){refreshFilters();updateServiceCounts();render();const cloudSaved=await persistLocal();if(cloudSaved){try{localStorage.removeItem('centralGestaoObrasRD_reset_v1')}catch(e){}alert('Importação concluída e gravação confirmada no Supabase.')}else{alert('Os projetos foram carregados nesta tela, mas o Supabase não confirmou a gravação. Não atualize a página; confira o aviso de conexão antes de continuar.')}}
  $('bulkInfo').textContent=`Importação concluída: ${added} projeto(s) incluído(s), ${skipped} ignorado(s). ${errors.slice(0,5).join(' | ')}`;
  $('bulkFile').value='';
 }catch(err){alert('Falha na importação em lote: '+err.message)}
};
$('saveLocal').onclick=persistLocal;
$('exportXlsx').onclick=()=>{
 if(!data.length){alert('Não há registros para exportar.');return}
 if(!window.XLSX){alert('Biblioteca Excel não carregada.');return}
 const wb=XLSX.utils.book_new();XLSX.utils.json_to_sheet(data);const ws=XLSX.utils.json_to_sheet(data);
 XLSX.utils.book_append_sheet(wb,ws,'CARTEIRA');XLSX.writeFile(wb,'central_gestao_obras_RD.xlsx');
};

// Os dados agora são carregados do Supabase na inicialização.
</script>
<script>
(() => {
 const SUPABASE_URL = 'https://vwkobravgjcirpodeldt.supabase.co';
 const SUPABASE_ANON_KEY = 'sb_publishable_PoWnrx5JnovCmTO7MFhhig_8PG2dQq7';
 const ADMIN_UID = '85268fbe-36a9-4ff3-9144-bd92f897d39b';
 const statusEl = document.getElementById('cloudStatus');
 const detailEl = document.getElementById('cloudDetail');
 const loginBtn = document.getElementById('cloudLogin');
 const logoutBtn = document.getElementById('cloudLogout');
 let client, isAdmin = false, realtimeChannel = null, adequacaoRealtime = null, saveQueue = Promise.resolve();
 window.__tencelIsAdmin = false;
 // Adequação de material usa tabela própria no Supabase para permitir edição pública
 // sem conceder qualquer permissão de escrita na carteira principal.
 async function loadAdequacaoPublica(){
   if(!client) return;
   const {data:rows,error}=await client.from('adequacao_material').select('*').order('project',{ascending:true});
   if(error) throw error;
   adequacaoMateriais=(rows||[]).map(r=>({
     id:r.id,project:r.project||'',type:r.type||'',statusSGO:r.status_sgo||'',
     pi:r.pi||'',doneDate:r.done_date||'',adequate:r.adequate||'',rfi:r.rfi||'',
     adequacyDate:r.adequacy_date||'',obs:r.obs||''
   }));
   renderAdequacao();
 }
 function adequacaoToDb(r){
   return {id:String(r.id),project:String(r.project||''),type:String(r.type||''),
     status_sgo:String(r.statusSGO||''),pi:String(r.pi||''),done_date:r.doneDate||null,
     adequate:String(r.adequate||''),rfi:String(r.rfi||''),adequacy_date:r.adequacyDate||null,
     obs:String(r.obs||''),updated_at:new Date().toISOString()};
 }
 async function saveAdequacaoRow(r){
   const {error}=await client.from('adequacao_material').upsert(adequacaoToDb(r),{onConflict:'id'});
   if(error) throw error;
   return true;
 }
 async function deleteAdequacaoRow(id){
   const {error}=await client.from('adequacao_material').delete().eq('id',String(id));
   if(error) throw error;
   return true;
 }
 // Ponte explícita entre os scripts da aba Adequação e o cliente Supabase.
 window.__adequacaoApi = {
   isReady: () => !!client,
   save: saveAdequacaoRow,
   remove: deleteAdequacaoRow,
   async saveMany(rows){
     if(!client) throw new Error('A conexão com o Supabase ainda não está disponível.');
     const dbRows=(rows||[]).map(adequacaoToDb);
     const {error}=await client.from('adequacao_material').upsert(dbRows,{onConflict:'id'});
     if(error) throw error;
     await loadAdequacaoPublica();
     return true;
   },
   reload: loadAdequacaoPublica
 };
 const setStatus = (a,b) => { statusEl.textContent=a; detailEl.textContent=b||''; };
 const updateAccessUI = () => {
   // Expõe apenas o estado de autorização para os controles definidos no script principal.
   window.__tencelIsAdmin = isAdmin;
   loginBtn.style.display = isAdmin ? 'none' : '';
   logoutBtn.style.display = isAdmin ? '' : 'none';
   const healthNav=document.getElementById('healthNav');
   if(healthNav) healthNav.style.display=isAdmin?'':'none';
   if(!isAdmin && document.getElementById('page-health')?.classList.contains('active')){
     document.getElementById('page-health').classList.remove('active');
     document.getElementById('page-overview')?.classList.add('active');
     document.querySelector('nav button[data-page="health"]')?.classList.remove('active');
     document.querySelector('nav button[data-page="overview"]')?.classList.add('active');
   }
   document.body.classList.toggle('admin-mode',isAdmin);
   if(typeof renderProductionDaily==='function') renderProductionDaily();
   const hint=document.getElementById('saveInfo');
   if(hint && !isAdmin) hint.textContent='Modo consulta: somente o administrador autorizado pode editar a carteira.';
   if(hint && isAdmin) hint.textContent='Edição habilitada · salvamento automático no banco de dados.';
 };
 const healthEl=id=>document.getElementById(id);
 const showHealth=(id,value)=>{const el=healthEl(id);if(el)el.textContent=value;};
 const formatBytes=bytes=>{const n=Number(bytes)||0;if(n<1024)return n+' B';const u=['KB','MB','GB','TB'];let v=n/1024,i=0;while(v>=1024&&i<u.length-1){v/=1024;i++;}return v.toLocaleString('pt-BR',{maximumFractionDigits:2})+' '+u[i]};
 const setUsage=(prefix,used,limit)=>{const pct=limit>0?used/limit*100:0;showHealth('health-'+prefix+'-used',formatBytes(used));showHealth('health-'+prefix+'-limit','Limite de referência: '+formatBytes(limit));showHealth('health-'+prefix+'-pct',pct.toLocaleString('pt-BR',{maximumFractionDigits:1})+'% utilizado');const bar=healthEl('health-'+prefix+'-bar');if(bar)bar.style.width=Math.min(100,Math.max(0,pct))+'%';};
 const refreshStorageUsage=async()=>{if(!isAdmin||!client)return;showHealth('health-usage-note','Consultando consumo real no Supabase...');try{const {data:usage,error}=await client.rpc('tencel_admin_storage_usage');if(error)throw error;if(!usage||usage.database_bytes==null||usage.storage_bytes==null)throw new Error('A função retornou dados incompletos.');setUsage('db',Number(usage.database_bytes),500*1024*1024);setUsage('storage',Number(usage.storage_bytes),1024*1024*1024);showHealth('health-usage-note','Consumo real consultado em '+new Date().toLocaleString('pt-BR')+'. Limites de referência Free: banco 500 MB e arquivos 1 GB. Egress e demais métricas mensais são conferidos em Usage no painel Supabase. O Storage exibido é o uso instantâneo; a cobrança pode considerar a média do período.');}catch(err){showHealth('health-usage-note','Não foi possível consultar o consumo real. Execute o arquivo SQL complementar no SQL Editor do Supabase e tente novamente. Detalhe: '+(err?.message||String(err)));}};
 const renderSystemHealth=async()=>{
   if(!isAdmin){setStatus('Acesso negado','A aba Saúde do sistema é exclusiva do administrador.');return;}
   showHealth('health-connection','Verificando...');
   showHealth('health-status-message','Executando teste de leitura no Supabase...');
   showHealth('health-projects',String(Array.isArray(data)?data.length:0));
   showHealth('health-pendencias',String(Array.isArray(manualPendencias)?manualPendencias.length:0));
   showHealth('health-adequacao',String(Array.isArray(adequacaoMateriais)?adequacaoMateriais.length:0));
   const lastBackup=localStorage.getItem('tencel_health_last_backup');
   showHealth('health-last-backup',lastBackup?new Date(lastBackup).toLocaleString('pt-BR'):'Não registrado');
   try{
     if(!client)throw new Error('Cliente Supabase ainda não inicializado.');
     const {data:row,error}=await client.from('carteira_state').select('id,updated_at').eq('id',1).maybeSingle();
     if(error)throw error;
     const {count,error:countError}=await client.from('adequacao_material').select('id',{count:'exact',head:true});
     if(countError)throw countError;
     showHealth('health-connection','Conectado');
     showHealth('health-connection-detail','Leitura do banco confirmada agora');
     showHealth('health-adequacao',String(count??adequacaoMateriais.length));
     const stamp=row?.updated_at?new Date(row.updated_at):null;
     showHealth('health-last-sync',stamp&&!Number.isNaN(stamp.getTime())?stamp.toLocaleDateString('pt-BR'):'Sem registro');
     showHealth('health-last-sync-detail',stamp&&!Number.isNaN(stamp.getTime())?stamp.toLocaleTimeString('pt-BR'):'A linha principal ainda não possui atualização');
     showHealth('health-status-message','Diagnóstico concluído em '+new Date().toLocaleString('pt-BR')+'. Os dados foram consultados sem realizar alterações.');
     await refreshStorageUsage();
   }catch(err){
     showHealth('health-connection','Atenção');
     showHealth('health-connection-detail','Falha no teste de leitura');
     showHealth('health-status-message','Não foi possível concluir o diagnóstico: '+(err?.message||String(err)));
   }
 };
 window.__tencelRenderHealth=renderSystemHealth;
 const downloadSystemBackup=()=>{
   if(!isAdmin){alert('Somente o administrador pode gerar o backup.');return;}
   const payload={sistema:'Gestão de Carteira Tencel',geradoEm:new Date().toISOString(),data,metas,pendenciasManuais:manualPendencias,adequacaoMateriais,producaoDiaria};
   const blob=new Blob([JSON.stringify(payload,null,2)],{type:'application/json;charset=utf-8'});
   const url=URL.createObjectURL(blob);const a=document.createElement('a');
   a.href=url;a.download='backup_gestao_carteira_tencel_'+new Date().toISOString().slice(0,10)+'.json';
   document.body.appendChild(a);a.click();a.remove();URL.revokeObjectURL(url);
   const now=new Date().toISOString();try{localStorage.setItem('tencel_health_last_backup',now);}catch(e){}
   showHealth('health-last-backup',new Date(now).toLocaleString('pt-BR'));
   showHealth('health-status-message','Backup JSON gerado neste navegador. Confirme que o arquivo foi baixado e guarde-o em local seguro.');
 };
 document.getElementById('healthRefresh')?.addEventListener('click',renderSystemHealth);
 document.getElementById('healthUsageRefresh')?.addEventListener('click',refreshStorageUsage);
 document.getElementById('healthBackup')?.addEventListener('click',downloadSystemBackup);
 const guardSelector = '.editcell,[data-delete],[data-row][data-key],[data-finance-row],[data-asbuilt-row],#file,#bulkFile,#bulkImport,#asbuiltBulkApply,#addProject,#saveNewProject,#saveLocal,#saveFinalizing,#resetPortfolio,#am-add,[data-delete-adequacao]';
 const deny = e => {
   const target=e.target && e.target.closest ? e.target.closest(guardSelector) : null;
   if(!target) return;
   if(target.closest('#page-adequacao') || target.id==='am-add' || target.id==='am-bulk-import' || target.id==='am-bulk-template' || target.id==='am-bulk-file' || target.hasAttribute('data-delete-adequacao')) return;
   if(isAdmin) return;
   e.preventDefault(); e.stopImmediatePropagation();
   setStatus('Acesso somente para consulta','Entre com a conta administradora para realizar alterações.');
 };
 ['click','change','input','keydown','focusin'].forEach(type=>document.addEventListener(type,deny,true));
 const loadState = async () => {
   // Recupera sessões antigas antes da consulta. Se o refresh token também expirou,
   // limpa somente a sessão local inválida e tenta novamente como usuário público.
   let result=await client.from('carteira_state').select('payload,updated_at').eq('id',1).maybeSingle();
   if(result.error && /jwt expired|token is expired|invalid jwt/i.test(result.error.message||'')){
     const refreshed=await client.auth.refreshSession();
     if(refreshed.error || !refreshed.data?.session){
       try{await client.auth.signOut({scope:'local'});}catch(authCleanupError){console.warn('Limpeza da sessão expirada:',authCleanupError);}
       await refreshAuth(null);
       result=await client.from('carteira_state').select('payload,updated_at').eq('id',1).maybeSingle();
     }else{
       await refreshAuth(refreshed.data.session);
       result=await client.from('carteira_state').select('payload,updated_at').eq('id',1).maybeSingle();
     }
   }
   const {data:row,error}=result;
   if(error) throw error;
   // Busca a aba de adequação em tabela separada, com permissões públicas restritas a ela.
   await loadAdequacaoPublica();
   if(row && row.payload){
     const payload=row.payload;
     data=normalizeEmptyDates(Array.isArray(payload.data)?payload.data:[]);
     metas=Array.isArray(payload.metas)?payload.metas:[]; manualPendencias=Array.isArray(payload.pendenciasManuais)?payload.pendenciasManuais:[]; producaoDiaria=Array.isArray(payload.producaoDiaria)?payload.producaoDiaria:[];
     // Recupera a cópia antiga do navegador SOMENTE para o administrador quando a nuvem ainda está vazia.
     // Isso evita perder a carteira que já havia sido importada localmente antes da integração.
     if(isAdmin && data.length===0 && localStorage.getItem('centralGestaoObrasRD_reset_v1')!=='1'){
       try{
         const raw=localStorage.getItem('centralGestaoObrasRD_v2');
         const local=raw?JSON.parse(raw):null;
         const localData=Array.isArray(local)?local:(Array.isArray(local?.data)?local.data:[]);
         if(localData.length){
           data=normalizeEmptyDates(localData);
           if(local && !Array.isArray(local) && Array.isArray(local.metas)) metas=local.metas;
           if(typeof refreshFilters==='function') refreshFilters();
           if(typeof updateServiceCounts==='function') updateServiceCounts();
           if(typeof render==='function') render();
           setStatus('Carteira local recuperada','Encontramos '+data.length+' projetos neste navegador. Enviando a carteira para o Supabase...');
           const recovered=await persistLocal();
           if(!recovered) setStatus('Cópia local recuperada, mas não sincronizada','A gravação no Supabase falhou. Mantenha esta página aberta e confira a conexão antes de atualizar.');
           return;
         }
       }catch(recoveryError){ console.warn('Não foi possível recuperar a cópia local:',recoveryError); }
     }
     // A resposta da nuvem precisa também alternar os painéis da interface.
     // Sem isso, os contadores são atualizados, mas #app continua oculto e #noData permanece visível.
     const hasProjects = data.length > 0 || adequacaoMateriais.length > 0 || manualPendencias.length > 0 || producaoDiaria.length > 0;
     document.getElementById('noData').style.display = hasProjects ? 'none' : 'block';
     document.getElementById('app').style.display = 'block';
     if(typeof refreshFilters==='function') refreshFilters();
     if(typeof updateServiceCounts==='function') updateServiceCounts();
     if(typeof render==='function') render();
     renderProductionDaily();
     const when=row.updated_at?new Date(row.updated_at).toLocaleString('pt-BR'):'';
     if(hasProjects) document.getElementById('updated').textContent='Carteira atualizada em '+(when||new Date().toLocaleString('pt-BR'));
     setStatus(hasProjects?'Carteira sincronizada com o Supabase':'Banco conectado',hasProjects?(when?'Última atualização: '+when:'Dados carregados.'):'A carteira na nuvem está vazia. Entre como administrador e importe a planilha ou recupere os dados locais.');
   } else {
     data=[]; metas=[];
     const hasAdequacao=adequacaoMateriais.length>0 || manualPendencias.length>0;
     document.getElementById('noData').style.display=hasAdequacao?'none':'block';
     document.getElementById('app').style.display='block';
     if(typeof render==='function') render();
     if(typeof renderAdequacao==='function') renderAdequacao();
     setStatus('Banco conectado',hasAdequacao?'A aba de adequação está disponível para edição pública.':'A carteira está vazia. Importe a planilha usando a conta administradora.');
   }
 };
 // Persistência na nuvem: cria a linha singleton se ainda não existir e atualiza se já existir.
 // A confirmação só é exibida depois que o Supabase retorna a linha gravada.
 persistLocal = function(){
   if(!isAdmin){ setStatus('Modo consulta','Somente o administrador pode salvar alterações.'); return Promise.resolve(false); }
   if(!client){ setStatus('Aguardando conexão','O Supabase ainda não está disponível.'); return Promise.resolve(false); }
   // Serializa as gravações e monta o payload quando cada gravação chega à fila,
   // evitando que uma gravação antiga sobrescreva uma inclusão recente da aba Adequação.
   saveQueue=saveQueue.then(async()=>{
     const payload={data,metas,pendenciasManuais:manualPendencias,adequacaoMateriais,producaoDiaria};
     try{
       localStorage.setItem('centralGestaoObrasRD_v2',JSON.stringify(data));
       localStorage.setItem('centralGestaoObrasRD_cloud_backup_v1',JSON.stringify(payload));
     }catch(localError){ console.warn('Backup local indisponível:',localError); }
     let {data:saved,error}=await client.from('carteira_state')
       .update({payload,updated_at:new Date().toISOString(),updated_by:ADMIN_UID})
       .eq('id',1).select('id,updated_at').maybeSingle();
     if(error) throw error;
     if(!saved){
       const inserted=await client.from('carteira_state').insert({id:1,payload,updated_at:new Date().toISOString(),updated_by:ADMIN_UID}).select('id,updated_at').single();
       if(inserted.error) throw new Error('A linha id=1 não existe e o Supabase não permitiu criá-la. Confira a política INSERT do administrador: '+inserted.error.message);
       saved=inserted.data;
     }
     if(!saved || Number(saved.id)!==1) throw new Error('O Supabase não confirmou a gravação da carteira_state (id=1).');
     const info=document.getElementById('saveInfo');
     if(info) info.textContent='Salvo no Supabase às '+new Date(saved.updated_at||Date.now()).toLocaleTimeString('pt-BR');
     setStatus('Alterações salvas e compartilhadas','Gravação confirmada pelo Supabase. Os demais usuários receberão os dados.');
     return true;
   }).catch(err=>{
     console.error('Falha ao salvar carteira:',err);
     setStatus('Erro ao salvar no Supabase',err.message||'Verifique a conexão e as permissões UPDATE da tabela carteira_state.');
     alert('A cópia local foi preservada, mas o Supabase não confirmou a gravação: '+(err.message||err));
     return false;
   });
   return saveQueue;
 };
 // Zera integralmente a carteira compartilhada: projetos, metas e valores financeiros associados.
 document.getElementById('resetPortfolio')?.addEventListener('click',async()=>{
   if(!isAdmin){ setStatus('Acesso negado','Somente o administrador pode zerar a carteira.'); return; }
   if(!confirm('ATENÇÃO: esta ação apagará TODOS os projetos, metas e informações financeiras da carteira compartilhada para todos os usuários. Exporte um backup antes, se precisar conservar os dados. Deseja continuar?')) return;
   const confirmation=prompt('Para confirmar a exclusão total, digite ZERAR:');
   if(confirmation!=='ZERAR'){ alert('Operação cancelada. Nenhum dado foi alterado.'); return; }
   data=[]; metas=[];
   try{ localStorage.setItem('centralGestaoObrasRD_reset_v1','1'); }catch(e){ console.warn('Não foi possível registrar a limpeza local:',e); }
   if(typeof refreshFilters==='function') refreshFilters();
   if(typeof updateServiceCounts==='function') updateServiceCounts();
   if(typeof render==='function') render();
   const saved=await persistLocal();
   if(saved){
     try{ localStorage.removeItem('centralGestaoObrasRD_v2'); }catch(e){}
     setStatus('Carteira zerada','Projetos, metas e informações financeiras foram removidos do Supabase. Agora importe o novo pacote Excel.');
     alert('Carteira zerada com sucesso no Supabase. Todos os usuários verão a carteira vazia.');
   }
 });

 const refreshAuth = async session => {
   const user=session?.user;
   isAdmin=!!user && user.id===ADMIN_UID;
   updateAccessUI();
   if(isAdmin) setStatus('Administrador conectado','Edição e salvamento automático habilitados.');
   else setStatus('Acesso público para consulta','Entre como administrador para editar os dados.');
 };
 loginBtn.addEventListener('click',async()=>{
   const email=prompt('E-mail da conta administradora do Supabase:'); if(!email) return;
   const password=prompt('Senha dessa conta:'); if(!password) return;
   loginBtn.disabled=true;
   const {data:result,error}=await client.auth.signInWithPassword({email:email.trim(),password});
   loginBtn.disabled=false;
   if(error){alert('Não foi possível entrar: '+error.message);return;}
   await refreshAuth(result.session);
   await loadState();
 });
 logoutBtn.addEventListener('click',async()=>{const {error}=await client.auth.signOut();if(error)alert(error.message);});
 (async()=>{
   try{
     if(!window.supabase?.createClient) throw new Error('A biblioteca do Supabase não carregou. Verifique a internet e recarregue a página.');
     client=window.supabase.createClient(SUPABASE_URL,SUPABASE_ANON_KEY,{
       auth:{autoRefreshToken:true,persistSession:true,detectSessionInUrl:true}
     });
     const {data:sessionData,error:sessionError}=await client.auth.getSession();
     if(sessionError) console.warn('Não foi possível recuperar a sessão armazenada:',sessionError);
     let activeSession=sessionData?.session||null;
     if(activeSession){
       // Força a renovação no início da página, evitando enviar um access token vencido ao banco.
       const refreshed=await client.auth.refreshSession();
       if(refreshed.error || !refreshed.data?.session){
         console.warn('Sessão expirada; removendo sessão local e mantendo acesso público:',refreshed.error);
         try{await client.auth.signOut({scope:'local'});}catch(authCleanupError){console.warn(authCleanupError);}
         activeSession=null;
       }else activeSession=refreshed.data.session;
     }
     await refreshAuth(activeSession);
     await loadState();
     client.auth.onAuthStateChange((_event,session)=>{ refreshAuth(session); });
     realtimeChannel=client.channel('carteira-state-sync').on('postgres_changes',{event:'*',schema:'public',table:'carteira_state',filter:'id=eq.1'},async payload=>{
       if(isAdmin) return;
       const p=payload.new?.payload;
       if(!p) return;
       data=Array.isArray(p.data)?normalizeEmptyDates(p.data):[]; metas=Array.isArray(p.metas)?p.metas:[]; manualPendencias=Array.isArray(p.pendenciasManuais)?p.pendenciasManuais:[]; adequacaoMateriais=Array.isArray(p.adequacaoMateriais)?p.adequacaoMateriais:[]; producaoDiaria=Array.isArray(p.producaoDiaria)?p.producaoDiaria:[];
       if(document.getElementById('page-production')?.classList.contains('active'))renderProductionDaily();
       const hasProjects=data.length>0||adequacaoMateriais.length>0||manualPendencias.length>0||producaoDiaria.length>0;
       document.getElementById('noData').style.display=hasProjects?'none':'block';
       document.getElementById('app').style.display='block';
       if(typeof refreshFilters==='function') refreshFilters();
       if(typeof updateServiceCounts==='function') updateServiceCounts();
       if(typeof render==='function') render();
       if(typeof renderAdequacao==='function') renderAdequacao();
       renderProductionDaily();
       setStatus('Carteira atualizada em tempo real','As alterações mais recentes já estão disponíveis.');
     }).subscribe();
     adequacaoRealtime=client.channel('adequacao-material-sync').on('postgres_changes',{event:'*',schema:'public',table:'adequacao_material'},async()=>{try{await loadAdequacaoPublica();}catch(e){console.warn('Falha ao sincronizar adequação:',e);}});
     adequacaoRealtime.subscribe();
   }catch(err){
     console.error(err);
     setStatus('Não foi possível conectar ao banco',err.message||'Confira a configuração do Supabase.');
   }
 })();
})();
</script>
<style>
/* Interface de consulta: os controles de edição só aparecem para a sessão do administrador. */
body:not(.admin-mode) #resetPortfolio,
body:not(.admin-mode) #addProject,
body:not(.admin-mode) #saveLocal,
body:not(.admin-mode) #saveFinalizing,
body:not(.admin-mode) #file,
body:not(.admin-mode) #bulkFile,
body:not(.admin-mode) #bulkImport,
body:not(.admin-mode) #saveNewProject,
body:not(.admin-mode) .newproject,
body:not(.admin-mode) .bulkbox { display:none !important; }
body:not(.admin-mode) .editcell,
body:not(.admin-mode) [data-finance-row],
body:not(.admin-mode) [data-asbuilt-row] { pointer-events:none !important; opacity:.78; }
body:not(.admin-mode) .projects-table td.actions { display:none; }
</style>

<script>
/* Importação isolada em massa de As Built: rotina independente, sem alterar a importação principal. */
(() => {
 const fileEl=document.getElementById('asbuiltBulkFile');
 const checkBtn=document.getElementById('asbuiltBulkCheck');
 const applyBtn=document.getElementById('asbuiltBulkApply');
 const statusEl=document.getElementById('asbuiltBulkStatus');
 const previewEl=document.getElementById('asbuiltBulkPreview');
 if(!fileEl||!checkBtn||!applyBtn||!statusEl||!previewEl) return;
 let prepared=[];
 const clean=v=>String(v??'').replace(/\u00a0/g,' ').trim();
 const key=v=>clean(v).toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^A-Z0-9]/g,'');
 const isProjectHeader=h=>/^(PROJETO|PROJETOS|NUMEROPROJETO|NUMERODOPROJETO|NPROJETO|NDOPROJETO|CODIGOPROJETO|CODIGODOPROJETO|CODPROJETO|PROJ)$/.test(h)||h.includes('PROJETO');
 const isValueHeader=h=>h.includes('ASBUILT')||h.includes('ASBUILTREAL')||h.includes('VALORDOASBUILT');
 const projectKey=v=>clean(v).toUpperCase().replace(/\.0+$/,'').replace(/\s/g,'').replace(/[^A-Z0-9]/g,'');
 const parseMoney=v=>{
   if(typeof v==='number') return Number.isFinite(v)?v:NaN;
   let x=clean(v).replace(/R\$/gi,'').replace(/\s/g,'').replace(/[()]/g,'');
   if(!x) return NaN;
   // Aceita 1.234,56; 1,234.56; 1234,56 e 1234.56.
   const comma=x.lastIndexOf(','),dot=x.lastIndexOf('.');
   if(comma>=0&&dot>=0){if(comma>dot)x=x.replace(/\./g,'').replace(',','.');else x=x.replace(/,/g,'');}
   else if(comma>=0)x=x.replace(/\./g,'').replace(',','.');
   const n=Number(x);return Number.isFinite(n)?n:NaN;
 };
 const readFile=file=>new Promise((resolve,reject)=>{
   if(file.arrayBuffer){file.arrayBuffer().then(resolve,reject);return;}
   const reader=new FileReader();reader.onload=()=>resolve(reader.result);reader.onerror=()=>reject(reader.error||new Error('Falha ao abrir o arquivo.'));reader.readAsArrayBuffer(file);
 });
 const clearPreview=()=>{prepared=[];applyBtn.disabled=true;previewEl.style.display='none';previewEl.innerHTML='';};
 fileEl.addEventListener('change',()=>{clearPreview();statusEl.textContent=fileEl.files?.[0]?'Arquivo selecionado: '+fileEl.files[0].name+'. Clique em “Conferir planilha”.':'Selecione uma planilha para iniciar.';});
 checkBtn.addEventListener('click',async()=>{
   clearPreview();
   const file=fileEl.files&&fileEl.files[0];
   if(!file){statusEl.textContent='Selecione um arquivo Excel (.xlsx/.xls) ou CSV.';return;}
   checkBtn.disabled=true;statusEl.textContent='Lendo arquivo: '+file.name+'...';
   try{
     if(!window.XLSX||!window.XLSX.read) throw new Error('A biblioteca Excel (XLSX) não carregou. Verifique a conexão com a internet e recarregue a página.');
     const buffer=await readFile(file);
     const wb=window.XLSX.read(buffer,{type:'array',raw:false,cellDates:true,codepage:65001});
     if(!wb.SheetNames||!wb.SheetNames.length) throw new Error('O arquivo abriu, mas não contém abas legíveis.');
     let chosen=null;
     for(const sheetName of wb.SheetNames){
       const matrix=window.XLSX.utils.sheet_to_json(wb.Sheets[sheetName],{header:1,defval:'',raw:false,blankrows:false});
       // Alguns relatórios têm título/cabeçalho institucional antes da tabela: procura nas primeiras 50 linhas.
       const limit=Math.min(matrix.length,50);
       for(let ri=0;ri<limit;ri++){
         const normalized=(matrix[ri]||[]).map(key);
         const pc=normalized.findIndex(isProjectHeader),vc=normalized.findIndex(isValueHeader);
         if(pc>=0&&vc>=0){chosen={sheetName,matrix,headerIndex:ri,projectCol:pc,valueCol:vc};break;}
       }
       if(chosen)break;
     }
     if(!chosen){
       const examples=wb.SheetNames.map(n=>{const m=window.XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,defval:'',raw:false});return n+': '+(m.slice(0,8).map(r=>r.map(clean).filter(Boolean).join(' | ')).filter(Boolean).join(' / '));}).join(' || ');
       throw new Error('Não localizei os cabeçalhos do projeto e do As Built. A planilha precisa ter, na mesma linha, uma coluna “PROJETO” (ou “NÚMERO DO PROJETO”) e outra “VALOR AS BUILT”. Abas verificadas: '+examples.slice(0,900));
     }
     const {matrix,headerIndex,projectCol,valueCol,sheetName}=chosen;
     if(!Array.isArray(data)||!data.length) throw new Error('A carteira ainda não terminou de carregar. Aguarde os projetos aparecerem no site e tente novamente.');
     const byProject=new Map();
     data.forEach((r,index)=>{const k=projectKey(typeof get==='function'?get(r,'project'):(r.PROJETO??r.PROJETO));if(!k)return;if(!byProject.has(k))byProject.set(k,[]);byProject.get(k).push({r,index});});
     const seen=new Set(),updates=[];let blank=0,invalid=0,notFound=0,ambiguous=0,duplicate=0,readRows=0;
     for(let ri=headerIndex+1;ri<matrix.length;ri++){
       const row=matrix[ri]||[],pk=projectKey(row[projectCol]),raw=row[valueCol];
       if(!pk)continue;readRows++;
       if(seen.has(pk)){duplicate++;continue;}seen.add(pk);
       if(clean(raw)===''){blank++;continue;}
       const amount=parseMoney(raw);if(!Number.isFinite(amount)||amount<0){invalid++;continue;}
       const matches=byProject.get(pk)||[];if(!matches.length){notFound++;continue;}if(matches.length!==1){ambiguous++;continue;}
       updates.push({index:matches[0].index,project:clean(get(matches[0].r,'project'))||pk,value:amount,oldValue:get(matches[0].r,'asbuilt')});
     }
     if(!readRows)throw new Error('Encontrei os cabeçalhos na aba “'+sheetName+'”, mas não encontrei números de projetos nas linhas seguintes. Verifique se os dados estão abaixo dos títulos.');
     if(!updates.length){statusEl.textContent=`Aba “${sheetName}” lida (${readRows} linhas com projeto), mas nenhum valor pode ser atualizado. Não encontrados: ${notFound}; repetidos na carteira: ${ambiguous}; valores inválidos: ${invalid}; em branco: ${blank}; duplicados na planilha: ${duplicate}.`;return;}
     prepared=updates;
     const safe=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
     previewEl.innerHTML=`<table><thead><tr><th>Projeto</th><th>Valor As Built na planilha</th><th>Valor atual</th></tr></thead><tbody>${updates.slice(0,40).map(x=>`<tr><td>${safe(x.project)}</td><td>${x.value.toLocaleString('pt-BR',{style:'currency',currency:'BRL'})}</td><td>${(parseMoney(x.oldValue)||0).toLocaleString('pt-BR',{style:'currency',currency:'BRL'})}</td></tr>`).join('')}</tbody></table>${updates.length>40?`<div class="small muted" style="padding:8px">Exibindo 40 de ${updates.length} atualizações.</div>`:''}`;
     previewEl.style.display='block';applyBtn.disabled=false;
     statusEl.textContent=`Leitura concluída na aba “${sheetName}”: ${readRows} linhas com projeto; ${updates.length} valores prontos para atualizar; não encontrados: ${notFound}; duplicados na planilha: ${duplicate}; projetos repetidos na carteira: ${ambiguous}; valores inválidos: ${invalid}; valores em branco: ${blank}.`;
   }catch(err){clearPreview();statusEl.textContent='ERRO NA LEITURA: '+(err&&err.message?err.message:String(err));}
   finally{checkBtn.disabled=false;}
 });
 applyBtn.addEventListener('click',async()=>{
   if(!prepared.length)return;
   if(!document.body.classList.contains('admin-mode')){statusEl.textContent='Somente o administrador pode gravar os valores. Entre como administrador para continuar.';return;}
   const updates=prepared.slice();
   if(!confirm(`Confirma atualizar o As Built de ${updates.length} projeto(s)? Somente esse campo será alterado.`))return;
   const originals=updates.map(x=>({index:x.index,value:get(data[x.index],'asbuilt')}));
   applyBtn.disabled=true;checkBtn.disabled=true;
   try{
     updates.forEach(x=>setField(data[x.index],'asbuilt',x.value));render();
     const saved=await persistLocal();
     if(!saved){originals.forEach(x=>{if(data[x.index])setField(data[x.index],'asbuilt',x.value);});render();statusEl.textContent='O Supabase não confirmou a gravação. Os valores anteriores foram restaurados nesta tela.';return;}
     statusEl.textContent=`Concluído: ${updates.length} valores As Built atualizados e salvos no Supabase.`;clearPreview();fileEl.value='';
   }catch(err){originals.forEach(x=>{if(data[x.index])setField(data[x.index],'asbuilt',x.value);});render();statusEl.textContent='Falha ao atualizar: '+(err&&err.message?err.message:String(err));}
   finally{checkBtn.disabled=false;applyBtn.disabled=!prepared.length;}
 });
})();
</script>

<style>
/* A aba de adequação é a única área com edição pública; as demais continuam protegidas. */
body:not(.admin-mode) #page-adequacao #adequacao-form{display:block!important}
body:not(.admin-mode) #page-adequacao .bulkbox{display:flex!important}
body:not(.admin-mode) #page-adequacao .adequacao-table [data-delete-adequacao]{display:inline-flex!important}
body:not(.admin-mode) #page-adequacao .editcell{pointer-events:auto!important;opacity:1!important}
</style>
</body></html>












()












