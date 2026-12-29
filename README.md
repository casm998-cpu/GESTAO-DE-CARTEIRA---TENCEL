[index (3) (2).html](https://github.com/user-attachments/files/36987179/index.3.2.html)<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Gestão de Carteira Tencel</title>\n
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
.status-retorno-de-susp{background:#c45a00!important;color:#fff!important}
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

/* Ajustes solicitados: fachada sem faixa superior e cabeçalho fixo em Projetos por Ciclo */
html,body{margin:0;padding:0}body>header{display:flex;width:100%;max-width:none;margin:0;box-sizing:border-box}
#page-finalizing .tablepanel{overflow:visible}
#page-finalizing .tablewrap{overflow:visible;max-height:none}
#page-finalizing .final-table{width:100%;border-collapse:separate;border-spacing:0}
#page-finalizing .final-table thead th{position:sticky;top:0;z-index:8;background:#222!important;color:#fff!important;box-shadow:0 1px 0 #111}
#page-finalizing .final-table thead tr.summary-filters th{top:38px;z-index:7;background:#fff7f0!important;color:#42566d!important}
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
#page-production .production-table{min-width:850px}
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
#page-production .tablewrap{max-height:calc(100vh - 285px);min-height:220px;overflow:auto;overscroll-behavior:auto}
#page-production .production-table thead th{position:sticky;top:0;z-index:4;background:#222;color:#fff}
#page-production .production-table .production-input{box-sizing:border-box;width:145px;min-width:145px;text-align:right;font-variant-numeric:tabular-nums}
#page-production .production-table tbody td{background:#fff}
#page-production .production-table tbody tr:hover td{background:#fff8f1}
@media(max-width:650px){#page-production .tablewrap{max-height:calc(100vh - 250px)}}
</style>

<style id="adequacao-production-enhancements">
#page-adequacao .adequacao-table tr.adequado-sim td{background:#e4f3e8!important;color:#185c2b}
#page-adequacao .adequacao-table tr.adequado-nao td{background:#fde8e8!important;color:#8f2525}
#page-adequacao .adequacao-table tr.adequado-sim:hover td{background:#d5ebdc!important}
#page-adequacao .adequacao-table tr.adequado-nao:hover td{background:#f9dada!important}
#page-adequacao .adequacao-table tr.adequado-sim input,#page-adequacao .adequacao-table tr.adequado-sim select{background:#f4fbf5;color:#185c2b}
#page-adequacao .adequacao-table tr.adequado-nao input,#page-adequacao .adequacao-table tr.adequado-nao select{background:#fff5f5;color:#8f2525}
#page-adequacao .adequacao-table tr.adequado-sim>td{background:#dff2e3!important;color:#185c2b!important}
#page-adequacao .adequacao-table tr.adequado-nao>td{background:#fde2e2!important;color:#8f2525!important}
#page-adequacao .adequacao-table tr.adequado-sim>td input,#page-adequacao .adequacao-table tr.adequado-sim>td select{background:#f1faf3!important;color:#185c2b!important;border-color:#a9d5b3!important}
#page-adequacao .adequacao-table tr.adequado-nao>td input,#page-adequacao .adequacao-table tr.adequado-nao>td select{background:#fff3f3!important;color:#8f2525!important;border-color:#e9b5b5!important}
#page-adequacao .adequacao-filters th{background:#fff7f0!important;padding:5px 6px!important}
#page-adequacao .adequacao-filters select{width:100%;min-width:0;height:30px;padding:4px;font-size:10px}
#page-adequacao .adequacao-filters select[multiple]:focus{height:auto;min-height:105px;position:relative;z-index:20}
@media(max-width:800px){#adequacao-kpis{grid-template-columns:repeat(2,minmax(0,1fr))!important}}
</style>
<style id="performance-tuning">
/* Ajustes de desempenho sem alterar dimensões, cores ou comportamento visual. */
.tablewrap{overscroll-behavior:auto;scrollbar-gutter:stable}
.page:not(.active) .chartbox{content-visibility:auto}
@media (prefers-reduced-motion:reduce){*,*::before,*::after{scroll-behavior:auto!important;animation-duration:.01ms!important;animation-iteration-count:1!important;transition-duration:.01ms!important}}
</style>

<link rel="icon" type="image/png" sizes="256x256" href="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAA0QAAANECAYAAACQGe8uAAABCGlDQ1BJQ0MgUHJvZmlsZQAAeJxjYGA8wQAELAYMDLl5JUVB7k4KEZFRCuwPGBiBEAwSk4sLGHADoKpv1yBqL+viUYcLcKakFicD6Q9ArFIEtBxopAiQLZIOYWuA2EkQtg2IXV5SUAJkB4DYRSFBzkB2CpCtkY7ETkJiJxcUgdT3ANk2uTmlyQh3M/Ck5oUGA2kOIJZhKGYIYnBncAL5H6IkfxEDg8VXBgbmCQixpJkMDNtbGRgkbiHEVBYwMPC3MDBsO48QQ4RJQWJRIliIBYiZ0tIYGD4tZ2DgjWRgEL7AwMAVDQsIHG5TALvNnSEfCNMZchhSgSKeDHkMyQx6QJYRgwGDIYMZAKbWPz9HbOBQAAC5i0lEQVR42uz9eZRsXXrXd36fZ5+IyOHed6p6q1TzqIEqzSokCkklyWAEQriNLRowNt22MbCaBuw2q5e97LbpxmCbP1pus7rd0Mu43SyDR7AtDAIsQAIjgSQLzSqVpCrVPL3zvTczI85+nv7jnBgzMjNyujcz4/dZK98382ZGxIkTJ07s39l7P9vMLLmEnN3cuv+FLf3ez7yHOOP3zuXEJW/v2n5t/4xh2v/a/huz/UnV/tf2a/u1/Re6/7M/z05/fPMzmo95ye23M7bfztj+LGecP9tLbb/ZGc/P6uWe/xnbf+b9n3X7M/f/Dd/+M24fQJ5yiKymn8u+2/ogZNd2OhEREREREdn0UkCe8/p1c+k4tJKgk1yJQq5QJHeGmfaB3ByZ2gci8mQ+z+zSf/BkH//M86c94faAPeHbb9n2u04JIiIiIiKyvRcILjuHKLMfNWeYGVnVHyQiIiJyl5VSTp7ns8H8odyki/uUeUSnziHa9PEvsf22SReRXbBNvOn8q0ts/6Xu/6Zs/ynblyt9PqtzvlYfobmaHQbujpeCNYXiDc1gQHGnxlk7U5Mitf3afm2/tv8ij5+pografm2/tv9i9392g/70x/dLFlXwctak/3rG9vultj+zPSvyXXL/6fi/3u1fvn1Epdag1pa2rSSVjCRzs+exeSCadiQtzFJKA5pC0zQ0zYimDBgN9yllSFMGWBng5VjhOb2g2n5tv7Zf269ApONH26/tv8WB6LLbH2eNKLLr3f4zz59nVZlzBaKbFoiiBm2tRDtmcvSQOjnqwtHa3shYPZ42HDK3FIi6jUyc0b19SlMYDXdpyrDLWOl0xRScelZZ2LO64665bOOZznp8bb+2X9uv7X9C23/ZsrHa/9p+bf/2bv+ZPSzXfP45u2z16dvvlwxEcclA5ApENyoQLR06BNQj2smYdjJh0h5RJ+3sdp7Hj68TA9GsJ3Tl12lO8RHDnXvghdH+/TUb78ubetpBnarrICIiIiIiV8PdICqZLXUyxggePXgVi9qvoRXEQj45VxoJDLOG4c4ebTjNYA9oiNmX918bhiEREREREZErVNMIGtxHDIc7kM69/admQy1Xp/OcGIjClv84+oLgO3v7tAn379/Di3p3RERERETk5pjN9OnnDw2HQwD27j1FrIk/GyWaaTBKGrDC3s4+bQRlMNCiqyIiIiIiciMFDl5ohjuEOXv3njoeoM4qqpCZmBnNcIedvfuMhvt9bW8nDNLOKFR33ZMGRUREREREZrz/73wiT7EkaqWNIzIOOHj4KsPhkFrbDctuuzEY7jFodrteIs4qpS0iIiIiInIzwlHNwMqAxlqCwnA4nA2p26h7phnuUMqAtMK0nLZCkYiIiIiI3FTLBd+cSkIZUJrCYNAQUbuRcGfdURkMGAxGWBmAFyIhZrXjNYNIRERERERuhwzDfcSgSY6YUIBm/eqtU05mAW/wZkDNxN2xlfWGTn9UzRESEREREZHHJU7MJWEQrVNyyN5on8n40dmJppRC8UFft9tJc1JD5URERERE5LbJrjiclcFsCaEzh8w1TYMXx8whtQ9FREREROR2K6VgWTYLRO4+W9VVRERERETktvPieHSB6Mwhc2ZGUxoyA/eivSciIiIiIrdWRuLmeHGapqCKByIiIiIisrUUiEREREREZGs1m/zRbAaRBZbKUSIiIiIicjf4Rn+Sjif4rMpc0BWs08KsIiIiIiJyiwKQN4AzGu4yaEaX6epRGBIRERERkVsekLQLREREREREgUhERERERESBSERERERERIFIREREREREgUhERERERESBSERERERE5A5pNv3DMEgDcv4zzH8WERERERG56cLAzPBBQxkONushSlv+fvFnERERERGR2xaKpjRkTkREREREtpYCkYiIiIiIKBCJiIiIiIgoEImIiIiIiCgQiYiIiIiI3G0bld22XPO9Ks2JiIiIiMgtt3EPkWf3ddLPIiIiIiIidzYQiYiIiIiIKBCJiIiIiIgoEImIiIiIiCgQiYiIiIiI3BoZSW1bJpOJApGIiIiIiGwvBSIREREREVEgEhERERER2TbNpn8YBmlAzn+G+c8iIiIiIiK3zUY9RGnL3y/+LCIiIiIicqcDkYiIiIiIiAKRiIiIiIiIApGIiIiIiMjtY9ZFoPF4TEQoEImIiIiIyPZSIBIRERERka21UdltyzXfq9KciIiIiIjcchv3EHl2Xyf9LCIiIiIicvMTkJEZtBlMaqshcyIiIiIisl1iYbSbApGIiIiIiGwtBSIREREREVEgEhERERERuetqbWdrEUWmApGIiIiIiGwvBSIREREREVEgEhERERER2YoQlBcIRGHL5elWfxYREREREbnpihXMDapBu2EgSlv+PhWERERERETkDtCQORERERERUSASERERERFRIBIREREREVEgEhERERERUSASERERERG5k5pN/shyzfeqNCciIiIiIrdUVznbN+8h8lxZwGjlZxERERERkdsQhBInzInzBCIREREREZG7JExziEREREREZIspEImIiIiIiAKRiIiIiIiIApGIiIiIiIgCkYiIiIiIiAKRiIiIiIjInTBbVzWdc61DFNZ9nfSziIiIiIjITRcxgUjwgnmzWSBKW/4+FYREREREROQW8qWco4VZRUREREREAUlERERERGT7NNoFIiIiIiKyLdIN3Mg00k09RCIiIiIisr0UiEREREREZGskXbXsabG4jYbMzWp1L36vSnMiIiIiInJrk5FDnqPKnGf3ddLPIiIiIiIiN52lQzWawYhShhoyJyIiIiIi20uBSEREREREFIhERERERES2jdYhEhERERGRrZGZuBvuTtMU9RCJiIiIiMj2UiASEREREREFIhERERERka1x3nWIwrqvk34WERERERG58TnIoGa3DpE1G65DlLb8fSoIiYiIiIjILQ9G4BoyJyIiIiIi20uBSEREREREFIhERERERETuusjErF+HqGgdIhERERER2WIKRCIiIiIisrWaTf7Ics33qjQnIiIiIiK33MY9RJ7d10k/i4iIiIiI3HTFuwhUSoO5aciciIiIiIhsLwUiERERERFRIBIREREREVEgEhERERERuaNqBJmJu+GudYhERERERGSLKRCJiIiIiIgCkYiIiIiIyLZpNv3DMEgDcv4zzH8WERERERG5bTbqIUpb/n7xZxERERERkTsdiERERERERBSIREREREREFIhERERERERun+KOmRGRRFQFIhERERER2V4KRCIiIiIisrU2KrttueZ7VZoTEREREZFbbuMeIs/u66SfRUREREREbjozJ7ObP1RbzSESEREREZEtpkAkIiIiIiLbwwKI2fcKRCIiIiIisoW6UKRAJCIiIiIiW8XMqJOWrK0CkYiIiIiIbJ/MrkKcApGIiIiIiGxlGFIgEhERERGR7WNBZgtsuDArQBikATn/uYtX2p8iIiIiInJLREAEmcnR0cFmPURpy98v/iwiIiIiInLrcpHmEImIiIiIyLZTIBIRERERka2TmWRqYVYREREREdmqJOSQTns0hkgFIhERERER2dJslApEIiIiIiKyZczmMWijstuWa75XpTkREREREbmlMisQm69D5AmZEAs/w/xnERERERGRm+bYkDhzLFvISm0PNGRORERERES2z7SHSIFIRERERES2lgKRiIiIiIhsncxQlTkREREREdnGMJRkpAKRiIiIiIhscShSIBIRERERkW2mQCQiIiIiItvHgnOtQxQGaUDOf4b5zyIiIiIiIjdNrAlC7oXJ5Ahqu1kPUdry94s/i4iIiIiI3DY+DUfaFSIiIiIistXBSERERERERIFIRERERETkDusWZO1nFoWGzImIiIiIyBZTIBIRERERka21UdltyzXfq9KciIiIiIjcchv3EHl2Xyf9LCIiIiIicmtEYqkhcyIiIiIisoU8USASEREREZEtD0baBSIiIiIiokAkIiIiIiJyx2UkmV0xhMxUIBIRERERke2lQCQiIiIiIgpEIiIiIiIi2yOADRdmBQiDNCDnP8P8ZxERERERkZvOrFCahrZWMutmPURpy98v/iwiIiIiInJbaciciIiIiIgoEImIiIiIiCgQiYiIiIiIKBCJiIiIiIgoEImIiIiIiNxJG5XdtlzzvSrNiYiIiIjILbdxD5Fn93XSzyIiIiIiInc2EImIiIiIiCgQiYiIiIiIKBCJiIiIiIgoEImIiIiIiCgQiYiIiIiIKBCJiIiIiIgoEImIiIiIiNxczaZ/GAZpQM5/hvnPIiIiIiIiN54FMP3asIcobfn7xZ9FRERERERuKw2ZExERERERBSIREREREREFIhEREREREQUiERERERERBSIRERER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">
<link rel="shortcut icon" type="image/png" href="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAA0QAAANECAYAAACQGe8uAAABCGlDQ1BJQ0MgUHJvZmlsZQAAeJxjYGA8wQAELAYMDLl5JUVB7k4KEZFRCuwPGBiBEAwSk4sLGHADoKpv1yBqL+viUYcLcKakFicD6Q9ArFIEtBxopAiQLZIOYWuA2EkQtg2IXV5SUAJkB4DYRSFBzkB2CpCtkY7ETkJiJxcUgdT3ANk2uTmlyQh3M/Ck5oUGA2kOIJZhKGYIYnBncAL5H6IkfxEDg8VXBgbmCQixpJkMDNtbGRgkbiHEVBYwMPC3MDBsO48QQ4RJQWJRIliIBYiZ0tIYGD4tZ2DgjWRgEL7AwMAVDQsIHG5TALvNnSEfCNMZchhSgSKeDHkMyQx6QJYRgwGDIYMZAKbWPz9HbOBQAAC5i0lEQVR42uz9eZRsXXrXd36fZ5+IyOHed6p6q1TzqIEqzSokCkklyWAEQriNLRowNt22MbCaBuw2q5e97LbpxmCbP1pus7rd0Mu43SyDR7AtDAIsQAIjgSQLzSqVpCrVPL3zvTczI85+nv7jnBgzMjNyujcz4/dZK98382ZGxIkTJ07s39l7P9vMLLmEnN3cuv+FLf3ez7yHOOP3zuXEJW/v2n5t/4xh2v/a/huz/UnV/tf2a/u1/Re6/7M/z05/fPMzmo95ye23M7bfztj+LGecP9tLbb/ZGc/P6uWe/xnbf+b9n3X7M/f/Dd/+M24fQJ5yiKymn8u+2/ogZNd2OhEREREREdn0UkCe8/p1c+k4tJKgk1yJQq5QJHeGmfaB3ByZ2gci8mQ+z+zSf/BkH//M86c94faAPeHbb9n2u04JIiIiIiKyvRcILjuHKLMfNWeYGVnVHyQiIiJyl5VSTp7ns8H8odyki/uUeUSnziHa9PEvsf22SReRXbBNvOn8q0ts/6Xu/6Zs/ynblyt9PqtzvlYfobmaHQbujpeCNYXiDc1gQHGnxlk7U5Mitf3afm2/tv8ij5+pografm2/tv9i9392g/70x/dLFlXwctak/3rG9vultj+zPSvyXXL/6fi/3u1fvn1Epdag1pa2rSSVjCRzs+exeSCadiQtzFJKA5pC0zQ0zYimDBgN9yllSFMGWBng5VjhOb2g2n5tv7Zf269ApONH26/tv8WB6LLbH2eNKLLr3f4zz59nVZlzBaKbFoiiBm2tRDtmcvSQOjnqwtHa3shYPZ42HDK3FIi6jUyc0b19SlMYDXdpyrDLWOl0xRScelZZ2LO64665bOOZznp8bb+2X9uv7X9C23/ZsrHa/9p+bf/2bv+ZPSzXfP45u2z16dvvlwxEcclA5ApENyoQLR06BNQj2smYdjJh0h5RJ+3sdp7Hj68TA9GsJ3Tl12lO8RHDnXvghdH+/TUb78ubetpBnarrICIiIiIiV8PdICqZLXUyxggePXgVi9qvoRXEQj45VxoJDLOG4c4ebTjNYA9oiNmX918bhiEREREREZErVNMIGtxHDIc7kM69/admQy1Xp/OcGIjClv84+oLgO3v7tAn379/Di3p3RERERETk5pjN9OnnDw2HQwD27j1FrIk/GyWaaTBKGrDC3s4+bQRlMNCiqyIiIiIiciMFDl5ohjuEOXv3njoeoM4qqpCZmBnNcIedvfuMhvt9bW8nDNLOKFR33ZMGRUREREREZrz/73wiT7EkaqWNIzIOOHj4KsPhkFrbDctuuzEY7jFodrteIs4qpS0iIiIiInIzwlHNwMqAxlqCwnA4nA2p26h7phnuUMqAtMK0nLZCkYiIiIiI3FTLBd+cSkIZUJrCYNAQUbuRcGfdURkMGAxGWBmAFyIhZrXjNYNIRERERERuhwzDfcSgSY6YUIBm/eqtU05mAW/wZkDNxN2xlfWGTn9UzRESEREREZHHJU7MJWEQrVNyyN5on8n40dmJppRC8UFft9tJc1JD5URERERE5LbJrjiclcFsCaEzh8w1TYMXx8whtQ9FREREROR2K6VgWTYLRO4+W9VVRERERETktvPieHSB6Mwhc2ZGUxoyA/eivSciIiIiIrdWRuLmeHGapqCKByIiIiIisrUUiEREREREZGs1m/zRbAaRBZbKUSIiIiIicjf4Rn+Sjif4rMpc0BWs08KsIiIiIiJyiwKQN4AzGu4yaEaX6epRGBIRERERkVsekLQLREREREREgUhERERERESBSERERERERIFIREREREREgUhERERERESBSERERERE5A5pNv3DMEgDcv4zzH8WERERERG56cLAzPBBQxkONushSlv+fvFnERERERGR2xaKpjRkTkREREREtpYCkYiIiIiIKBCJiIiIiIgoEImIiIiIiCgQiYiIiIiI3G0bld22XPO9Ks2JiIiIiMgtt3EPkWf3ddLPIiIiIiIidzYQiYiIiIiIKBCJiIiIiIgoEImIiIiIiCgQiYiIiIiI3BoZSW1bJpOJApGIiIiIiGwvBSIREREREVEgEhERERER2TbNpn8YBmlAzn+G+c8iIiIiIiK3zUY9RGnL3y/+LCIiIiIicqcDkYiIiIiIiAKRiIiIiIiIApGIiIiIiMjtY9ZFoPF4TEQoEImIiIiIyPZSIBIRERERka21UdltyzXfq9KciIiIiIjcchv3EHl2Xyf9LCIiIiIicvMTkJEZtBlMaqshcyIiIiIisl1iYbSbApGIiIiIiGwtBSIREREREVEgEhERERERuetqbWdrEUWmApGIiIiIiGwvBSIREREREVEgEhERERER2YoQlBcIRGHL5elWfxYREREREbnpihXMDapBu2EgSlv+PhWERERERETkDtCQORERERERUSASERERERFRIBIREREREVEgEhERERERUSASERERERG5k5pN/shyzfeqNCciIiIiIrdUVznbN+8h8lxZwGjlZxERERERkdsQhBInzInzBCIREREREZG7JExziEREREREZIspEImIiIiIiAKRiIiIiIiIApGIiIiIiIgCkYiIiIiIiAKRiIiIiIjInTBbVzWdc61DFNZ9nfSziIiIiIjITRcxgUjwgnmzWSBKW/4+FYREREREROQW8qWco4VZRUREREREAUlERERERGT7NNoFIiIiIiKyLdIN3Mg00k09RCIiIiIisr0UiEREREREZGskXbXsabG4jYbMzWp1L36vSnMiIiIiInJrk5FDnqPKnGf3ddLPIiIiIiIiN52lQzWawYhShhoyJyIiIiIi20uBSEREREREFIhERERERES2jdYhEhERERGRrZGZuBvuTtMU9RCJiIiIiMj2UiASEREREREFIhERERERka1x3nWIwrqvk34WERERERG58TnIoGa3DpE1G65DlLb8fSoIiYiIiIjILQ9G4BoyJyIiIiIi20uBSEREREREFIhERERERETuusjErF+HqGgdIhERERER2WIKRCIiIiIisrWaTf7Ics33qjQnIiIiIiK33MY9RJ7d10k/i4iIiIiI3HTFuwhUSoO5aciciIiIiIhsLwUiERERERFRIBIREREREVEgEhERERERuaNqBJmJu+GudYhERERERGSLKRCJiIiIiIgCkYiIiIiIyLZpNv3DMEgDcv4zzH8WERERERG5bTbqIUpb/n7xZxERERERkTsdiERERERERBSIREREREREFIhERERERERun+KOmRGRRFQFIhERERER2V4KRCIiIiIisrU2KrttueZ7VZoTEREREZFbbuMeIs/u66SfRUREREREbjozJ7ObP1RbzSESEREREZEtpkAkIiIiIiLbwwKI2fcKRCIiIiIisoW6UKRAJCIiIiIiW8XMqJOWrK0CkYiIiIiIbJ/MrkKcApGIiIiIiGxlGFIgEhERERGR7WNBZgtsuDArQBikATn/uYtX2p8iIiIiInJLREAEmcnR0cFmPURpy98v/iwiIiIiInLrcpHmEImIiIiIyLZTIBIRERERka2TmWRqYVYREREREdmqJOSQTns0hkgFIhERERER2dJslApEIiIiIiKyZczmMWijstuWa75XpTkREREREbmlMisQm69D5AmZEAs/w/xnERERERGRm+bYkDhzLFvISm0PNGRORERERES2z7SHSIFIRERERES2lgKRiIiIiIhsncxQlTkREREREdnGMJRkpAKRiIiIiIhscShSIBIRERERkW2mQCQiIiIiItvHgnOtQxQGaUDOf4b5zyIiIiIiIjdNrAlC7oXJ5Ahqu1kPUdry94s/i4iIiIiI3DY+DUfaFSIiIiIistXBSERERERERIFIRERERETkDusWZO1nFoWGzImIiIiIyBZTIBIRERERka21UdltyzXfq9KciIiIiIjcchv3EHl2Xyf9LCIiIiIicmtEYqkhcyIiIiIisoU8USASEREREZEtD0baBSIiIiIiokAkIiIiIiJyx2UkmV0xhMxUIBIRERERke2lQCQiIiIiIgpEIiIiIiIi2yOADRdmBQiDNCDnP8P8ZxERERERkZvOrFCahrZWMutmPURpy98v/iwiIiIiInJbaciciIiIiIgoEImIiIiIiCgQiYiIiIiIKBCJiIiIiIgoEImIiIiIiNxJG5XdtlzzvSrNiYiIiIjILbdxD5Fn93XSzyIiIiIiInc2EImIiIiIiCgQiYiIiIiIKBCJiIiIiIgoEImIiIiIiCgQiYiIiIiIKBCJiIiIiIgoEImIiIiIiNxczaZ/GAZpQM5/hvnPIiIiIiIiN54FMP3asIcobfn7xZ9FRERERERuKw2ZExERERERBSIREREREREFIhEREREREQUiERERERERBSIRERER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">
<link rel="apple-touch-icon" href="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAA0QAAANECAYAAACQGe8uAAABCGlDQ1BJQ0MgUHJvZmlsZQAAeJxjYGA8wQAELAYMDLl5JUVB7k4KEZFRCuwPGBiBEAwSk4sLGHADoKpv1yBqL+viUYcLcKakFicD6Q9ArFIEtBxopAiQLZIOYWuA2EkQtg2IXV5SUAJkB4DYRSFBzkB2CpCtkY7ETkJiJxcUgdT3ANk2uTmlyQh3M/Ck5oUGA2kOIJZhKGYIYnBncAL5H6IkfxEDg8VXBgbmCQixpJkMDNtbGRgkbiHEVBYwMPC3MDBsO48QQ4RJQWJRIliIBYiZ0tIYGD4tZ2DgjWRgEL7AwMAVDQsIHG5TALvNnSEfCNMZchhSgSKeDHkMyQx6QJYRgwGDIYMZAKbWPz9HbOBQAAC5i0lEQVR42uz9eZRsXXrXd36fZ5+IyOHed6p6q1TzqIEqzSokCkklyWAEQriNLRowNt22MbCaBuw2q5e97LbpxmCbP1pus7rd0Mu43SyDR7AtDAIsQAIjgSQLzSqVpCrVPL3zvTczI85+nv7jnBgzMjNyujcz4/dZK98382ZGxIkTJ07s39l7P9vMLLmEnN3cuv+FLf3ez7yHOOP3zuXEJW/v2n5t/4xh2v/a/huz/UnV/tf2a/u1/Re6/7M/z05/fPMzmo95ye23M7bfztj+LGecP9tLbb/ZGc/P6uWe/xnbf+b9n3X7M/f/Dd/+M24fQJ5yiKymn8u+2/ogZNd2OhEREREREdn0UkCe8/p1c+k4tJKgk1yJQq5QJHeGmfaB3ByZ2gci8mQ+z+zSf/BkH//M86c94faAPeHbb9n2u04JIiIiIiKyvRcILjuHKLMfNWeYGVnVHyQiIiJyl5VSTp7ns8H8odyki/uUeUSnziHa9PEvsf22SReRXbBNvOn8q0ts/6Xu/6Zs/ynblyt9PqtzvlYfobmaHQbujpeCNYXiDc1gQHGnxlk7U5Mitf3afm2/tv8ij5+pografm2/tv9i9392g/70x/dLFlXwctak/3rG9vultj+zPSvyXXL/6fi/3u1fvn1Epdag1pa2rSSVjCRzs+exeSCadiQtzFJKA5pC0zQ0zYimDBgN9yllSFMGWBng5VjhOb2g2n5tv7Zf269ApONH26/tv8WB6LLbH2eNKLLr3f4zz59nVZlzBaKbFoiiBm2tRDtmcvSQOjnqwtHa3shYPZ42HDK3FIi6jUyc0b19SlMYDXdpyrDLWOl0xRScelZZ2LO64665bOOZznp8bb+2X9uv7X9C23/ZsrHa/9p+bf/2bv+ZPSzXfP45u2z16dvvlwxEcclA5ApENyoQLR06BNQj2smYdjJh0h5RJ+3sdp7Hj68TA9GsJ3Tl12lO8RHDnXvghdH+/TUb78ubetpBnarrICIiIiIiV8PdICqZLXUyxggePXgVi9qvoRXEQj45VxoJDLOG4c4ebTjNYA9oiNmX918bhiEREREREZErVNMIGtxHDIc7kM69/admQy1Xp/OcGIjClv84+oLgO3v7tAn379/Di3p3RERERETk5pjN9OnnDw2HQwD27j1FrIk/GyWaaTBKGrDC3s4+bQRlMNCiqyIiIiIiciMFDl5ohjuEOXv3njoeoM4qqpCZmBnNcIedvfuMhvt9bW8nDNLOKFR33ZMGRUREREREZrz/73wiT7EkaqWNIzIOOHj4KsPhkFrbDctuuzEY7jFodrteIs4qpS0iIiIiInIzwlHNwMqAxlqCwnA4nA2p26h7phnuUMqAtMK0nLZCkYiIiIiI3FTLBd+cSkIZUJrCYNAQUbuRcGfdURkMGAxGWBmAFyIhZrXjNYNIRERERERuhwzDfcSgSY6YUIBm/eqtU05mAW/wZkDNxN2xlfWGTn9UzRESEREREZHHJU7MJWEQrVNyyN5on8n40dmJppRC8UFft9tJc1JD5URERERE5LbJrjiclcFsCaEzh8w1TYMXx8whtQ9FREREROR2K6VgWTYLRO4+W9VVRERERETktvPieHSB6Mwhc2ZGUxoyA/eivSciIiIiIrdWRuLmeHGapqCKByIiIiIisrUUiEREREREZGs1m/zRbAaRBZbKUSIiIiIicjf4Rn+Sjif4rMpc0BWs08KsIiIiIiJyiwKQN4AzGu4yaEaX6epRGBIRERERkVsekLQLREREREREgUhERERERESBSERERERERIFIREREREREgUhERERERESBSERERERE5A5pNv3DMEgDcv4zzH8WERERERG56cLAzPBBQxkONushSlv+fvFnERERERGR2xaKpjRkTkREREREtpYCkYiIiIiIKBCJiIiIiIgoEImIiIiIiCgQiYiIiIiI3G0bld22XPO9Ks2JiIiIiMgtt3EPkWf3ddLPIiIiIiIidzYQiYiIiIiIKBCJiIiIiIgoEImIiIiIiCgQiYiIiIiI3BoZSW1bJpOJApGIiIiIiGwvBSIREREREVEgEhERERER2TbNpn8YBmlAzn+G+c8iIiIiIiK3zUY9RGnL3y/+LCIiIiIicqcDkYiIiIiIiAKRiIiIiIiIApGIiIiIiMjtY9ZFoPF4TEQoEImIiIiIyPZSIBIRERERka21UdltyzXfq9KciIiIiIjcchv3EHl2Xyf9LCIiIiIicvMTkJEZtBlMaqshcyIiIiIisl1iYbSbApGIiIiIiGwtBSIREREREVEgEhERERERuetqbWdrEUWmApGIiIiIiGwvBSIREREREVEgEhERERER2YoQlBcIRGHL5elWfxYREREREbnpihXMDapBu2EgSlv+PhWERERERETkDtCQORERERERUSASERERERFRIBIREREREVEgEhERERERUSASERERERG5k5pN/shyzfeqNCciIiIiIrdUVznbN+8h8lxZwGjlZxERERERkdsQhBInzInzBCIREREREZG7JExziEREREREZIspEImIiIiIiAKRiIiIiIiIApGIiIiIiIgCkYiIiIiIiAKRiIiIiIjInTBbVzWdc61DFNZ9nfSziIiIiIjITRcxgUjwgnmzWSBKW/4+FYREREREROQW8qWco4VZRUREREREAUlERERERGT7NNoFIiIiIiKyLdIN3Mg00k09RCIiIiIisr0UiEREREREZGskXbXsabG4jYbMzWp1L36vSnMiIiIiInJrk5FDnqPKnGf3ddLPIiIiIiIiN52lQzWawYhShhoyJyIiIiIi20uBSEREREREFIhERERERES2jdYhEhERERGRrZGZuBvuTtMU9RCJiIiIiMj2UiASEREREREFIhERERERka1x3nWIwrqvk34WERERERG58TnIoGa3DpE1G65DlLb8fSoIiYiIiIjILQ9G4BoyJyIiIiIi20uBSEREREREFIhERERERETuusjErF+HqGgdIhERERER2WIKRCIiIiIisrWaTf7Ics33qjQnIiIiIiK33MY9RJ7d10k/i4iIiIiI3HTFuwhUSoO5aciciIiIiIhsLwUiERERERFRIBIREREREVEgEhERERERuaNqBJmJu+GudYhERERERGSLKRCJiIiIiIgCkYiIiIiIyLZpNv3DMEgDcv4zzH8WERERERG5bTbqIUpb/n7xZxERERERkTsdiERERERERBSIREREREREFIhERERERERun+KOmRGRRFQFIhERERER2V4KRCIiIiIisrU2KrttueZ7VZoTEREREZFbbuMeIs/u66SfRUREREREbjozJ7ObP1RbzSESEREREZEtpkAkIiIiIiLbwwKI2fcKRCIiIiIisoW6UKRAJCIiIiIiW8XMqJOWrK0CkYiIiIiIbJ/MrkKcApGIiIiIiGxlGFIgEhERERGR7WNBZgtsuDArQBikATn/uYtX2p8iIiIiInJLREAEmcnR0cFmPURpy98v/iwiIiIiInLrcpHmEImIiIiIyLZTIBIRERERka2TmWRqYVYREREREdmqJOSQTns0hkgFIhERERER2dJslApEIiIiIiKyZczmMWijstuWa75XpTkREREREbmlMisQm69D5AmZEAs/w/xnERERERGRm+bYkDhzLFvISm0PNGRORERERES2z7SHSIFIRERERES2lgKRiIiIiIhsncxQlTkREREREdnGMJRkpAKRiIiIiIhscShSIBIRERERkW2mQCQiIiIiItvHgnOtQxQGaUDOf4b5zyIiIiIiIjdNrAlC7oXJ5Ahqu1kPUdry94s/i4iIiIiI3DY+DUfaFSIiIiIistXBSERERERERIFIRERERETkDusWZO1nFoWGzImIiIiIyBZTIBIRERERka21UdltyzXfq9KciIiIiIjcchv3EHl2Xyf9LCIiIiIicmtEYqkhcyIiIiIisoU8USASEREREZEtD0baBSIiIiIiokAkIiIiIiJyx2UkmV0xhMxUIBIRERERke2lQCQiIiIiIgpEIiIiIiIi2yOADRdmBQiDNCDnP8P8ZxERERERkZvOrFCahrZWMutmPURpy98v/iwiIiIiInJbaciciIiIiIgoEImIiIiIiCgQiYiIiIiIKBCJiIiIiIgoEImIiIiIiNxJG5XdtlzzvSrNiYiIiIjILbdxD5Fn93XSzyIiIiIiInc2EImIiIiIiCgQiYiIiIiIKBCJiIiIiIgoEImIiIiIiCgQiYiIiIiIKBCJiIiIiIgoEImIiIiIiNxczaZ/GAZpQM5/hvnPIiIiIiIiN54FMP3asIcobfn7xZ9FRERERERuKw2ZExERERERBSIREREREREFIhEREREREQUiERERERERBSIRERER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">

<style id="project-production-styles">
#page-project-production .production-controls{display:flex;gap:10px;align-items:end;flex-wrap:wrap;margin-bottom:12px}
#page-project-production .production-controls>div{min-width:190px}
#page-project-production .production-table{min-width:1250px}
#page-project-production .production-table thead th{position:sticky;top:0;z-index:4;background:#222;color:#fff}
#page-project-production .production-table thead .pp-filter-row th{top:38px;z-index:5;background:#303030;padding:5px}
#page-project-production .production-table thead .pp-filter-row input{width:100%;min-width:78px;box-sizing:border-box;padding:6px 7px;font-size:12px;background:#fff;color:#222;border:1px solid #aaa;border-radius:5px}
#page-project-production .production-table thead .pp-filter-row button{padding:6px 8px;font-size:11px;white-space:nowrap}

#page-project-production .production-table input{box-sizing:border-box;width:100%;min-width:90px;padding:7px;border:1px solid var(--line);border-radius:6px}
#page-project-production .production-table input[data-pp-key="project"]{min-width:125px}
#page-project-production .production-table input[data-pp-key="description"]{min-width:220px}
#page-project-production .production-table td{vertical-align:middle}
#page-project-production .production-table td.pp-money{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}
#page-project-production .production-table tfoot td{background:#fff0df;border-top:2px solid #ed7416}
#page-project-production .pp-delete{background:#fdeaea;color:#a53e3e;padding:6px 9px}
@media(max-width:700px){#page-project-production #pp-kpis{grid-template-columns:repeat(2,minmax(0,1fr))!important}}
</style>

<style id="outside-cycle-and-production-import-style">
#page-outside-cycle .outside-cycle-table{min-width:1120px;width:100%;table-layout:auto}
#page-outside-cycle .outside-cycle-table th{background:#222;color:#fff;position:sticky;top:0;z-index:3}
#page-outside-cycle .outside-cycle-table thead tr.summary-filters th{top:38px;background:#fff7f0;color:#42566d;padding:5px;z-index:2}
#page-outside-cycle .outside-cycle-table .independent-filter{min-width:90px;width:100%;font-size:10px;padding:6px}
#page-outside-cycle .outside-cycle-table td{vertical-align:middle;white-space:normal;min-width:115px}
#page-outside-cycle .outside-cycle-table td:nth-child(6){min-width:220px}
#page-outside-cycle .outside-cycle-table input,#page-outside-cycle .outside-cycle-table textarea{box-sizing:border-box;width:100%;min-width:95px;padding:7px;border:1px solid #dedede;border-radius:6px;font:inherit;font-size:11px;background:#fff;color:#202020}
#page-outside-cycle .outside-cycle-table textarea{min-width:210px;min-height:48px;resize:vertical;white-space:pre-wrap;overflow-wrap:anywhere}
#page-outside-cycle .outside-cycle-table .oc-delete{background:#fdeaea;color:#a53e3e;padding:6px 9px}
#page-production #production-bulk-file{display:none}
body:not(.admin-mode) #outside-cycle-add,body:not(.admin-mode) #oc-new-save,body:not(.admin-mode) #oc-new-cancel,body:not(.admin-mode) #production-bulk-file,body:not(.admin-mode) #production-bulk-template{display:none!important}
#page-production label.upload{font-size:12px;letter-spacing:0;cursor:pointer}
body:not(.admin-mode) #page-production label.upload{display:none!important}
@media(max-width:650px){#page-outside-cycle #outside-cycle-form{grid-template-columns:1fr 1fr}}
</style>

<style id="outside-cycle-dedicated-page-style">
#page-outside-cycle .outside-cycle-kpis{grid-template-columns:repeat(4,minmax(0,1fr));margin:12px 0}
#page-outside-cycle .outside-cycle-table{min-width:1120px;width:100%;table-layout:auto}
#page-outside-cycle .outside-cycle-table th{background:#222;color:#fff;position:sticky;top:0;z-index:3}
#page-outside-cycle .outside-cycle-table thead tr.summary-filters th{top:38px;background:#fff7f0;color:#42566d;padding:5px;z-index:2}
#page-outside-cycle .outside-cycle-table .independent-filter{min-width:90px;width:100%;font-size:10px;padding:6px}
#page-outside-cycle .outside-cycle-table td{vertical-align:middle;white-space:normal;min-width:115px}
#page-outside-cycle .outside-cycle-table td:nth-child(6){min-width:220px}
#page-outside-cycle .outside-cycle-table input,#page-outside-cycle .outside-cycle-table textarea{box-sizing:border-box;width:100%;min-width:95px;padding:7px;border:1px solid #dedede;border-radius:6px;font:inherit;font-size:11px;background:#fff;color:#202020}
#page-outside-cycle .outside-cycle-table textarea{min-width:210px;min-height:48px;resize:vertical;white-space:pre-wrap;overflow-wrap:anywhere}
#page-outside-cycle .outside-cycle-table .oc-delete{background:#fdeaea;color:#a53e3e;padding:6px 9px}
#page-outside-cycle #outside-cycle-panel{margin-top:0!important}
@media(max-width:850px){#page-outside-cycle .outside-cycle-kpis{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media(max-width:650px){#page-outside-cycle #outside-cycle-form{grid-template-columns:1fr 1fr}.outside-cycle-charts{grid-template-columns:1fr}}
</style>

<style id="welcome-screen-style">
  body:not(.system-entered)>header,
  body:not(.system-entered)>#cloudBar,
  body:not(.system-entered)>main.shell { display:none !important; }

  #tencelSessionTimer{
    position:fixed;bottom:12px;right:12px;z-index:99998;display:none;align-items:center;gap:9px;
    padding:8px 10px;border:1px solid rgba(237,116,22,.38);border-radius:9px;
    background:rgba(20,20,20,.88);color:#f4f4f4;box-shadow:0 3px 12px rgba(0,0,0,.16);
    font:600 11px/1.2 "Segoe UI",Arial,sans-serif;backdrop-filter:blur(8px);max-width:calc(100vw - 24px)
  }
  #tencelEndSession{padding:6px 9px;border-radius:6px;font-size:10px;white-space:nowrap;background:#ed7416;color:#fff}
  #tencelEndSession:hover{background:#c85d08}
  @media(max-width:600px){#tencelSessionTimer{bottom:8px;right:8px;padding:7px 8px;gap:6px;font-size:10px}#tencelSessionCountdown{font-size:12px}#tencelEndSession{padding:5px 7px;font-size:9px}}
  #tencelSessionTimer .timer-dot{width:8px;height:8px;flex:0 0 8px;border-radius:50%;background:#f07818;box-shadow:0 0 10px rgba(240,120,24,.65)}
  #tencelSessionTimer .timer-label{color:#c7c7c7;font-weight:500}
  #tencelSessionCountdown{color:#fff;font-variant-numeric:tabular-nums;font-size:14px;letter-spacing:.04em}
  @media(max-width:600px){#tencelSessionTimer{top:8px;right:8px;padding:8px 10px;gap:7px;font-size:11px}#tencelSessionCountdown{font-size:13px}}
  #welcomeScreen{
    position:fixed;inset:0;z-index:99999;display:flex;align-items:center;justify-content:center;
    overflow:hidden;padding:28px;background:
      radial-gradient(ellipse at 85% 18%,rgba(237,116,22,.22),transparent 34%),
      radial-gradient(ellipse at 12% 88%,rgba(237,116,22,.12),transparent 32%),
      linear-gradient(135deg,#101010 0%,#1d1d1d 58%,#292929 100%);
    color:#fff;font-family:"Segoe UI",Arial,sans-serif;
  }
  #welcomeScreen::before,#welcomeScreen::after{
    content:"";position:absolute;border:1px solid rgba(255,255,255,.07);border-radius:50%;
    width:540px;height:540px;pointer-events:none
  }
  #welcomeScreen::before{right:-230px;top:-260px}
  #welcomeScreen::after{left:-300px;bottom:-360px;width:680px;height:680px;border-color:rgba(237,116,22,.16)}
  .welcome-content{position:relative;z-index:1;width:min(760px,100%);text-align:center}
  .welcome-mark{
    width:76px;height:76px;margin:0 auto 25px;border-radius:22px;display:grid;place-items:center;
    background:linear-gradient(145deg,#f58a2c,#dc620b);box-shadow:0 14px 38px rgba(237,116,22,.25)
  }
  .welcome-mark svg{width:39px;height:39px;fill:none;stroke:#fff;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round}
  .welcome-eyebrow{margin:0 0 12px;color:#f28a35;font-size:12px;font-weight:800;letter-spacing:.22em;text-transform:uppercase}
  .welcome-title{margin:0;color:#fff;font-size:clamp(34px,6vw,58px);line-height:1.08;font-weight:800;letter-spacing:-.035em}
  .welcome-title span{color:#f07818}
  .welcome-description{max-width:560px;margin:20px auto 0;color:#c6c6c6;font-size:clamp(14px,2vw,17px);line-height:1.7}
  .welcome-divider{width:58px;height:3px;margin:29px auto;background:#ed7416;border-radius:9px}
  #welcomeAccess{
    min-width:220px;justify-content:center;margin-top:5px;padding:15px 28px;border:0;border-radius:9px;
    background:linear-gradient(110deg,#f1872b,#e66b10);color:#fff;font-size:14px;font-weight:800;
    letter-spacing:.08em;box-shadow:0 10px 28px rgba(237,116,22,.22);transition:transform .2s,box-shadow .2s
  }
  #welcomeAccess:hover{transform:translateY(-2px);box-shadow:0 14px 32px rgba(237,116,22,.32)}
  #welcomeAccess:focus-visible{outline:3px solid #fff;outline-offset:4px}
  .welcome-footer{margin-top:54px;color:#858585;font-size:11px;letter-spacing:.08em}
  .welcome-footer strong{color:#bdbdbd;font-weight:650}
  @media(max-width:600px){
    #welcomeScreen{padding:22px}.welcome-mark{width:66px;height:66px;border-radius:19px}
    .welcome-description{line-height:1.6}.welcome-footer{margin-top:40px}
  }
  @media(prefers-reduced-motion:reduce){#welcomeAccess{transition:none}}
</style>

</head><body>

<section id="welcomeScreen" aria-label="Tela de entrada do sistema">
  <div class="welcome-content">
    <div class="welcome-mark" aria-hidden="true">
      <svg viewBox="0 0 48 48">
        <rect x="5.5" y="14" width="37" height="27" rx="4"></rect>
        <path d="M17 14v-3.5A3.5 3.5 0 0 1 20.5 7h7a3.5 3.5 0 0 1 3.5 3.5V14M5.5 24h37M20 24v4h8v-4"></path>
      </svg>
    </div>
    <p class="welcome-eyebrow">Tencel Engenharia</p>
    <h1 class="welcome-title">Gestão de Carteira <span>Tencel</span></h1>
    <p class="welcome-description">Acompanhe projetos, programação, execução e indicadores em um único ambiente integrado de gestão.</p>
    <div class="welcome-divider"></div>
    <button id="welcomeAccess" type="button">ACESSAR SISTEMA <span aria-hidden="true">→</span></button>
    <div class="welcome-footer">PLATAFORMA DE GESTÃO OPERACIONAL <strong>•</strong> TENCEL</div>
  </div>
</section>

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
<button class="active" data-page="overview">Visão geral</button><button data-page="projects">Carteira de projetos</button><button data-page="programming">Programação</button><button data-page="execution">Execução</button><button data-page="finalizing">Projetos por ciclo</button><button data-page="outside-cycle">Projetos fora do ciclo</button><button data-page="finance">Controle financeiro</button><button data-page="targets">Metas e prazos</button><button data-page="pending">Pendências</button><button data-page="adequacao">Adequação de material</button><button data-page="production">Produção diária</button><button data-page="project-production">Produção de projeto</button><button data-page="health" id="healthNav" style="display:none">Saúde do sistema 🔒</button>
</nav>
<section class="filters">
<div><label>PESQUISA LIVRE</label><input id="q" placeholder="Projeto, cidade ou observação"></div>
<div><label>TIPO DE OBRA</label><select id="f-type"><option value="">Todos</option><option>Manutenção RD</option><option>Obras RD</option><option>Não classificado</option></select></div>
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
<section class="page" id="page-outside-cycle">
 <div class="notice">Cadastro independente dos projetos que não entraram no ciclo. Os registros desta aba não alteram a carteira principal nem a relação de projetos por ciclo.</div>
 <div class="final-kpis outside-cycle-kpis">
  <div class="kpi"><div class="name">TOTAL DE PROJETOS</div><div class="value" id="outside-cycle-total">0</div><div class="detail">Registros cadastrados após os filtros</div></div>
  <div class="kpi"><div class="name">VALOR ORÇADO FILTRADO</div><div class="value" id="outside-cycle-budget">R$ 0,00</div><div class="detail">Soma dos projetos exibidos</div></div>
  <div class="kpi"><div class="name">COM DATA DE CONCLUSÃO</div><div class="value" id="outside-cycle-with-date">0</div><div class="detail">Projetos com data informada</div></div>
  <div class="kpi"><div class="name">SEM CICLO DEFINIDO</div><div class="value" id="outside-cycle-no-cycle">0</div><div class="detail">Projetos sem ciclo preenchido</div></div>
 </div>
 <div class="grid outside-cycle-charts">
  <div class="panel"><h3>Projetos por situação</h3><div class="chartbox"><canvas id="outside-cycle-status-chart"></canvas></div></div>
  <div class="panel"><h3>Projetos por ciclo</h3><div class="chartbox"><canvas id="outside-cycle-cycle-chart"></canvas></div></div>
 </div>
 <div class="panel" id="outside-cycle-panel" style="margin-top:16px">
  <div class="tabletop" style="padding:0 0 12px"><div><h3 style="margin:0">Projetos que não entraram no ciclo</h3><span class="small muted">Cadastro independente da carteira principal e da relação de projetos por ciclo.</span></div><span class="tag blue" id="outside-cycle-count">0 projetos</span></div>
  <div class="editbar" style="padding:10px 0"><span class="hint">Inclua projetos que ficaram fora do ciclo. As alterações são salvas automaticamente no Supabase.</span><button type="button" id="outside-cycle-add" class="rowbtn">＋ Adicionar projeto</button><button type="button" id="outside-cycle-export" class="ghost rowbtn">Exportar Excel</button></div>
  <div id="outside-cycle-form" class="formgrid" style="display:none;padding:12px;background:#fbfcfe;border:1px solid var(--line);border-radius:8px;margin-bottom:12px">
   <div><label>PROJETO</label><input id="oc-new-project" placeholder="Número do projeto"></div>
   <div><label>SITUAÇÃO</label><input id="oc-new-status" placeholder="Situação"></div>
   <div><label>VALOR ORÇADO (R$)</label><input id="oc-new-budget" inputmode="decimal" placeholder="R$ 0,00"></div>
   <div><label>DATA DE CONCLUSÃO</label><input id="oc-new-date" type="date"></div>
   <div><label>CICLO</label><input id="oc-new-cycle" placeholder="Ciclo"></div>
   <div class="span2"><label>OBSERVAÇÕES</label><input id="oc-new-obs" placeholder="Observações"></div>
   <div class="span4" style="display:flex;gap:8px"><button type="button" id="oc-new-save">Incluir</button><button type="button" class="secondary" id="oc-new-cancel">Cancelar</button></div>
  </div>
  <div class="tablewrap" style="max-height:480px"><table class="outside-cycle-table"><thead><tr><th>PROJETO</th><th>SITUAÇÃO</th><th>VALOR ORÇADO</th><th>DATA DE CONCLUSÃO</th><th>CICLO</th><th>OBSERVAÇÕES</th><th>AÇÕES</th></tr><tr class="summary-filters"><th><input class="independent-filter" data-oc-filter="project" placeholder="Filtrar projeto"></th><th><input class="independent-filter" data-oc-filter="status" placeholder="Filtrar situação"></th><th><input class="independent-filter" data-oc-filter="budget" placeholder="Filtrar valor"></th><th><input class="independent-filter" data-oc-filter="doneDate" placeholder="Filtrar data"></th><th><input class="independent-filter" data-oc-filter="cycle" placeholder="Filtrar ciclo"></th><th><input class="independent-filter" data-oc-filter="obs" placeholder="Filtrar observações"></th><th></th></tr></thead><tbody id="outside-cycle-body"></tbody></table></div>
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
  <div><label>SITUAÇÃO *</label><select id="np-status" required><option>EM VIABILIDADE</option><option>PEND PROGRAMAÇÃO</option><option>PROGRAMAÇÃO PARCIAL</option><option>FINALIZAR</option><option>REPROGRAMAR</option><option>SUSPENSO</option><option>RETORNO DE SUSP</option><option>EXECUTADO</option><option>CANCELADO</option></select></div>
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
 <div class="kpis" id="adequacao-kpis" style="grid-template-columns:repeat(4,minmax(0,1fr));margin-top:12px">
  <div class="kpi"><div class="name">ADEQUADOS (SIM)</div><div class="value" id="am-kpi-adequate">0</div><div class="detail">Projetos com adequação concluída</div></div>
  <div class="kpi"><div class="name">RFI (SIM)</div><div class="value" id="am-kpi-rfi">0</div><div class="detail">Projetos com RFI</div></div>
  <div class="kpi"><div class="name">OBRAS</div><div class="value" id="am-kpi-works">0</div><div class="detail">Projetos do tipo Obras</div></div>
  <div class="kpi"><div class="name">MANUTENÇÃO</div><div class="value" id="am-kpi-maint">0</div><div class="detail">Projetos do tipo Manutenção</div></div>
 </div>
 <div class="panel tablepanel">
  <div class="tabletop">
   <div><h3>Controle de adequação de material</h3><span class="small muted" id="am-count">0 projetos</span></div>
   <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;min-width:min(100%,520px)">
    <button id="am-export" type="button" class="secondary">Exportar Excel</button>
   </div>
  </div>
  <div class="tablewrap"><table class="adequacao-table"><thead><tr><th>Projeto</th><th>Tipo de obra</th><th>Status SGO</th><th>PI</th><th>Data de conclusão</th><th>Adequado?</th><th>RFI?</th><th>Data de adequação</th><th>Observações</th></tr><tr class="summary-filters adequacao-filters"><th><select multiple size="1" data-am-filter="project" title="Filtrar projeto"></select></th><th><select multiple size="1" data-am-filter="type" title="Filtrar tipo de obra"></select></th><th><select multiple size="1" data-am-filter="statusSGO" title="Filtrar status SGO"></select></th><th><select multiple size="1" data-am-filter="pi" title="Filtrar PI"></select></th><th><select multiple size="1" data-am-filter="doneDate" title="Filtrar data de conclusão"></select></th><th><select multiple size="1" data-am-filter="adequate" title="Filtrar adequado"></select></th><th><select multiple size="1" data-am-filter="rfi" title="Filtrar RFI"></select></th><th><select multiple size="1" data-am-filter="adequacyDate" title="Filtrar data de adequação"></select></th><th><select multiple size="1" data-am-filter="obs" title="Filtrar observações"></select></th></tr></thead><tbody id="adequacao-table-body"></tbody></table></div>
 </div>
</section>
<section class="page" id="page-production">
 <div class="panel" style="margin-bottom:13px">
  <div class="tabletop" style="padding:0 0 12px"><div><h2 style="margin:0">Produção diária</h2><span class="small muted">Acompanhamento diário das equipes e registro de produção.</span></div><span class="tag blue" id="production-access">Consulta</span></div>
  <div class="production-controls">
   <div><label for="production-date">DATA DA PRODUÇÃO / EDIÇÃO</label><input type="date" id="production-date"></div>
   <div><label for="production-period-start">PERÍODO — DE</label><input type="date" id="production-period-start"></div>
   <div><label for="production-period-end">PERÍODO — ATÉ</label><input type="date" id="production-period-end"></div>
   <div style="flex:0 0 auto;display:flex;gap:8px;flex-wrap:wrap"><button type="button" id="production-export" class="secondary">Exportar período para Excel</button><label class="upload" for="production-bulk-file" style="margin:0">Importar produção em massa (Excel)<input id="production-bulk-file" type="file" accept=".xlsx,.xls,.csv"></label><button type="button" class="ghost" id="production-bulk-template">Baixar modelo</button><button type="button" id="production-save">Salvar produção do dia</button></div>
  </div>
  <div class="small muted" id="production-save-info">As alterações serão compartilhadas com os demais usuários após confirmação do Supabase.</div><div class="small muted" id="production-bulk-info" style="margin-top:6px">Importação em massa: planilha com as colunas DATA, EQUIPE e PRODUÇÃO (R$). A data pode ser omitida para usar a data selecionada acima.</div>
 </div>
 <div class="kpis production-kpis">
  <div class="kpi"><div class="name">EQUIPES CADASTRADAS</div><div class="value" id="prod-total">8</div><div class="detail">Equipes acompanhadas</div></div>
  <div class="kpi"><div class="name">VÃO RODAR</div><div class="value" id="prod-running">0</div><div class="detail">Equipes previstas para operar</div></div>
  <div class="kpi"><div class="name">NÃO VÃO RODAR</div><div class="value" id="prod-stopped">0</div><div class="detail">Com motivo registrado</div></div>
  <div class="kpi"><div class="name">SEM CHECK-IN</div><div class="value" id="prod-pending">8</div><div class="detail">Aguardando confirmação</div></div>
  <div class="kpi"><div class="name">PRODUÇÃO INFORMADA (R$)</div><div class="value" id="prod-quantity">0</div><div class="detail" id="prod-quantity-detail">Acumulado do período selecionado</div></div>
 </div>
 <div class="panel" style="margin-bottom:13px"><h3>Resumo das equipes</h3><div id="production-summary" class="small muted">Selecione a data para visualizar os registros.</div><div class="progress" style="height:12px;margin-top:12px"><i id="production-running-bar" style="width:0%"></i></div></div>
 <div class="panel tablepanel">
  <div class="tabletop"><div><h3>Registro por equipe</h3><span class="small muted">Informe se a equipe irá rodar. Se marcar “Não”, o motivo será obrigatório.</span></div></div>
  <div class="tablewrap"><table class="production-table"><thead><tr><th>Equipe</th><th>Vai rodar?</th><th>Produção (R$)</th><th>Motivo se não rodar</th><th>Observações</th></tr></thead><tbody id="production-table-body"></tbody></table></div>
 </div>
 <p class="small muted" style="margin-top:10px">A edição e o salvamento seguem a regra de acesso administrativo já aplicada ao restante da carteira. Usuários sem login podem consultar os registros.</p>
</section>

<section class="page" id="page-project-production">
 <div class="panel" style="margin-bottom:13px">
  <div class="tabletop" style="padding:0 0 12px">
   <div><h2 style="margin:0">Produção de projeto</h2><span class="small muted">Controle de quantidades orçadas e executadas por projeto e baremo.</span></div>
   <span class="tag blue" id="project-production-count">0 registros</span>
  </div>
  <div class="production-controls">
   <div style="flex:0 1 260px"><label>PROJETO</label><input id="pp-project" list="pp-project-options" placeholder="Informe ou selecione o projeto"><datalist id="pp-project-options"></datalist></div>
   <div style="flex:0 0 auto;display:flex;gap:8px;flex-wrap:wrap">
    <button type="button" id="pp-add">＋ Adicionar linha</button>
    <button type="button" id="pp-import" class="secondary">Importar Excel</button>
    <input type="file" id="pp-import-file" accept=".xlsx,.xls,.csv" hidden>
    <button type="button" id="pp-export" class="secondary">Exportar Excel</button>
    <button type="button" id="pp-template" class="ghost">Baixar modelo Excel</button>
   </div>
  </div>
  <div class="notice" style="margin:0">Importe sua planilha Excel usando o modelo disponibilizado. As colunas devem ser: Projeto, Baremo, Desc Baremo, Valor unitário, Quantidade Orçado e Quantidade Executado. Os registros importados serão adicionados à tabela e salvos no Supabase.</div>
 </div>
 <div class="kpis" style="grid-template-columns:repeat(4,minmax(0,1fr))" id="pp-kpis">
  <div class="kpi"><div class="name">PROJETOS COM PRODUÇÃO</div><div class="value" id="pp-k-projects">0</div><div class="detail">Projetos no filtro atual</div></div>
  <div class="kpi"><div class="name">VALOR TOTAL ORÇADO</div><div class="value" id="pp-k-budget">R$ 0,00</div><div class="detail">Soma de unitário × quantidade orçada</div></div>
  <div class="kpi"><div class="name">VALOR TOTAL EXECUTADO</div><div class="value" id="pp-k-executed">R$ 0,00</div><div class="detail">Soma de unitário × quantidade executada</div></div>
  <div class="kpi"><div class="name">SALDO A EXECUTAR</div><div class="value" id="pp-k-balance">R$ 0,00</div><div class="detail">Orçado menos executado</div></div>
 </div>
 <div class="grid">
  <div class="panel"><h3>Orçado × Executado (R$)</h3><div class="chartbox"><canvas id="pp-chart-values"></canvas></div></div>
  <div class="panel"><h3>Execução financeira (%)</h3><div class="chartbox"><canvas id="pp-chart-progress"></canvas></div></div>
 </div>
 <div class="panel tablepanel">
  <div class="tabletop"><div><h3>Composição da produção</h3><span class="small muted">Edite os campos diretamente na tabela. Os valores são atualizados automaticamente.</span></div><span class="small muted" id="pp-filter-note">Filtro geral aplicado</span></div>
  <div class="tablewrap" style="max-height:calc(100vh - 330px)">
   <table class="production-table" id="pp-table">
    <thead>
     <tr><th>Projeto</th><th>Baremo</th><th>Desc Baremo</th><th>Valor unitário</th><th>Quantidade Orçado</th><th>Quantidade Executado</th><th>Valor Orçado (R$)</th><th>Valor Executado (R$)</th><th>Ações</th></tr>
     <tr class="pp-filter-row">
      <th><input type="search" data-pp-filter="project" placeholder="Filtrar projeto" aria-label="Filtrar por projeto"></th>
      <th><input type="search" data-pp-filter="baremo" placeholder="Filtrar baremo" aria-label="Filtrar por baremo"></th>
      <th><input type="search" data-pp-filter="description" placeholder="Filtrar descrição" aria-label="Filtrar por descrição"></th>
      <th><input type="search" data-pp-filter="unit" placeholder="Filtrar valor" aria-label="Filtrar por valor unitário"></th>
      <th><input type="search" data-pp-filter="budgetQty" placeholder="Filtrar quantidade" aria-label="Filtrar quantidade orçada"></th>
      <th><input type="search" data-pp-filter="executedQty" placeholder="Filtrar quantidade" aria-label="Filtrar quantidade executada"></th>
      <th><input type="search" data-pp-filter="budgetValue" placeholder="Filtrar R$" aria-label="Filtrar valor orçado"></th>
      <th><input type="search" data-pp-filter="executedValue" placeholder="Filtrar R$" aria-label="Filtrar valor executado"></th>
      <th><button type="button" id="pp-clear-filters" class="ghost" title="Limpar filtros da tabela">Limpar</button></th>
     </tr>
    </thead>
    <tbody id="pp-body"></tbody>
    <tfoot><tr><td colspan="6" style="text-align:right;font-weight:800">TOTAIS</td><td id="pp-total-budget" style="font-weight:800">R$ 0,00</td><td id="pp-total-executed" style="font-weight:800">R$ 0,00</td><td></td></tr></tfoot>
   </table>
  </div>
 </div>
 <p class="small muted" style="margin-top:10px">Os registros são salvos no Supabase. Os filtros do cabeçalho são independentes entre si e não alteram os dados cadastrados.</p>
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
let data=[], metas=[], manualPendencias=[], adequacaoMateriais=[], producaoDiaria=[], projetosForaCiclo=[], chartRefs={}, pendingCharts={};
// Índice temporário por identidade: evita data.indexOf() repetido em cada linha renderizada.
let dataIndexMap=new Map();
const getDataIndex=row=>dataIndexMap.has(row)?dataIndexMap.get(row):data.indexOf(row);
const $=id=>document.getElementById(id);
const productionTeams=['APAU030M','APAU031M','APAU032M','APAU033M','APAU042M','APAU043M','APAV030M','APAV031M'];
const todayISO=()=>{const d=new Date();return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`};
function parseProductionQuantity(value){
 const raw=String(value??'').trim().replace(/R\$/gi,'').replace(/\s/g,'');
 if(!raw)return '';
 let normalized=raw;
 if(normalized.includes(',')&&normalized.includes('.')) normalized=normalized.replace(/\./g,'').replace(',','.');
 else if(normalized.includes(',')) normalized=normalized.replace(',','.');
 else if(/^\d{1,3}(?:\.\d{3})+$/.test(normalized)) normalized=normalized.replace(/\./g,'');
 const number=Number(normalized);
 return Number.isFinite(number)&&number>=0?number:null;
}
function formatProductionQuantity(value){
 const number=parseProductionQuantity(value);
 return number===''?'':number===null?String(value??''):number.toLocaleString('pt-BR',{style:'currency',currency:'BRL',minimumFractionDigits:2,maximumFractionDigits:2});
}
document.addEventListener('focusin',e=>{
 const input=e.target;
 if(input?.matches?.('#page-production .production-input')){const n=parseProductionQuantity(input.value);input.value=n===''?'':n===null?input.value:n.toLocaleString('pt-BR',{minimumFractionDigits:0,maximumFractionDigits:2});}
});
document.addEventListener('focusout',e=>{
 const input=e.target;
 if(input?.matches?.('#page-production .production-input')) input.value=formatProductionQuantity(input.value);
});
function renderProductionDaily(){
 const dateEl=$('production-date');if(!dateEl)return;if(!dateEl.value)dateEl.value=todayISO();
 const day=dateEl.value;
 const periodStart=$('production-period-start'),periodEnd=$('production-period-end');
 if(periodStart&&!periodStart.value)periodStart.value=day;
 if(periodEnd&&!periodEnd.value)periodEnd.value=day;
 const start=periodStart?.value||day,end=periodEnd?.value||day;
 const periodValid=start<=end;
 const periodRows=periodValid?producaoDiaria.filter(x=>x.date&&x.date>=start&&x.date<=end):[];
 const accumulated=periodRows.reduce((sum,r)=>sum+(parseProductionQuantity(r.production)||0),0);
 const rows=productionTeams.map(team=>producaoDiaria.find(x=>x.team===team&&x.date===day)||{team,date:day,rodara:'',production:'',reason:'',obs:''});
 const admin=!!window.__tencelIsAdmin;$('production-access').textContent=admin?'Edição administrativa':'Somente consulta';$('production-save').style.display=admin?'':'none';
 const esc=v=>String(v??'').replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;');
 $('production-table-body').innerHTML=rows.map((r,i)=>`<tr data-production-row="${i}"><td><strong>${r.team}</strong></td><td><select data-prod-key="rodara" ${admin?'':'disabled'}><option value="">Selecione</option><option value="Sim" ${String(r.rodara)==='Sim'?'selected':''}>Sim</option><option value="Não" ${String(r.rodara)==='Não'?'selected':''}>Não</option></select></td><td><input class="production-input" type="text" inputmode="decimal" data-prod-key="production" placeholder="R$ 0,00" value="${esc(formatProductionQuantity(r.production))}" ${admin?'':'disabled'}></td><td><input class="reason-input" type="text" data-prod-key="reason" placeholder="Obrigatório se não for rodar" value="${esc(r.reason)}" ${admin?'':'disabled'}></td><td><input class="reason-input" type="text" data-prod-key="obs" placeholder="Observações" value="${esc(r.obs)}" ${admin?'':'disabled'}></td></tr>`).join('');
 const running=rows.filter(r=>String(r.rodara)==='Sim').length,stopped=rows.filter(r=>String(r.rodara)==='Não').length,pending=rows.length-running-stopped,total=rows.reduce((a,r)=>a+(Number(r.production)||0),0);
 $('prod-total').textContent=String(rows.length);$('prod-running').textContent=String(running);$('prod-stopped').textContent=String(stopped);$('prod-pending').textContent=String(pending);$('prod-quantity').textContent=accumulated.toLocaleString('pt-BR',{style:'currency',currency:'BRL',minimumFractionDigits:2,maximumFractionDigits:2});
 $('prod-quantity-detail').textContent=periodValid?`Acumulado de ${new Date(start+'T00:00:00').toLocaleDateString('pt-BR')} a ${new Date(end+'T00:00:00').toLocaleDateString('pt-BR')} (${periodRows.length} registros)`:'Período inválido: ajuste as datas.';
 $('production-summary').textContent=`${running} equipe(s) com previsão de rodar · ${stopped} equipe(s) sem operação · ${pending} equipe(s) sem check-in. Acumulado do período: ${accumulated.toLocaleString('pt-BR',{style:'currency',currency:'BRL',minimumFractionDigits:2,maximumFractionDigits:2})}.`;$('production-running-bar').style.width=(running/rows.length*100)+'%';
 $('production-save-info').textContent=rows.some(r=>r.updatedAt)?'Há registros salvos para esta data.':'Preencha as informações e clique em “Salvar produção do dia”.';
}
$('production-export')?.addEventListener('click',()=>{
 if(typeof XLSX==='undefined'){alert('A biblioteca de Excel não está disponível.');return;}
 const start=$('production-period-start')?.value||$('production-date')?.value||todayISO();
 const end=$('production-period-end')?.value||$('production-date')?.value||todayISO();
 if(start>end){alert('A data inicial do período não pode ser posterior à data final.');return;}
 const selected=producaoDiaria.filter(r=>r.date&&r.date>=start&&r.date<=end).sort((a,b)=>a.date.localeCompare(b.date)||String(a.team).localeCompare(String(b.team),'pt-BR'));
 const data=selected.map(r=>({'Data da produção':r.date,'Equipe':r.team||'','Vai rodar?':r.rodara||'','Produção (R$)':parseProductionQuantity(r.production)||0,'Motivo se não rodar':r.reason||'','Observações':r.obs||''}));
 if(!data.length){alert('Não há registros salvos no período selecionado para exportar.');return;}
 const ws=XLSX.utils.json_to_sheet(data),wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Producao diaria');XLSX.writeFile(wb,`producao_diaria_${start}_a_${end}.xlsx`);
});
$('production-date')?.addEventListener('change',()=>{const day=$('production-date').value;if($('production-period-start')&&!$('production-period-start').value)$('production-period-start').value=day;if($('production-period-end')&&!$('production-period-end').value)$('production-period-end').value=day;renderProductionDaily();});
$('production-period-start')?.addEventListener('change',renderProductionDaily);$('production-period-end')?.addEventListener('change',renderProductionDaily);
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
 if(n==='RETORNO DE SUSP')return 'status-retorno-de-susp';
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
 const statusColors={'CANCELADO':'#8b0000','SUSPENSO':'#e5a0a0','RETORNO DE SUSP':'#c45a00','FINALIZAR':'#69a9e8','EM VIABILIDADE':'#a986d1','REPROGRAMAR':'#333333','PEND PROGRAMACAO':'#123b70','PROGRAMACAO PARCIAL':'#f4a340','EXECUTADO':'#23834d','VIABILIZADO':'#2c9caa'};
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
function render(){dataIndexMap=new Map(data.map((row,index)=>[row,index]));refreshFilters();updateServiceCounts();populateIndependentCycleFilters();populateStatusSGOOptions();populatePendingFormOptions();let d=filtered(),n=d.length,executed=d.filter(done),canceled=d.filter(cancel),open=d.filter(isOpen),photos=d.filter(r=>norm(str(get(r,'photos')))==='SIM');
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
function adequacaoFilteredRows(){
 const keys=['project','type','statusSGO','pi','doneDate','adequate','rfi','adequacyDate','obs'];
 return adequacaoMateriais.filter(r=>keys.every(k=>{const el=document.querySelector(`[data-am-filter="${k}"]`);const selected=el?[...el.selectedOptions].map(o=>norm(o.value)):[];return !selected.length||selected.includes(norm(r[k]));}));
}
function renderAdequacao(){
 const body=$('adequacao-table-body');if(!body)return;
 const statusSelect=$('am-status');if(statusSelect){const old=statusSelect.value;statusSelect.innerHTML=adequateStatusOptions(old);statusSelect.value=old;}
 const rows=adequacaoMateriais;
 const counts={adequate:rows.filter(r=>norm(r.adequate)==='SIM').length,rfi:rows.filter(r=>norm(r.rfi)==='SIM').length,works:rows.filter(r=>norm(r.type)==='OBRAS').length,maint:rows.filter(r=>['MANUTENCAO'].includes(norm(r.type))).length};
 $('am-kpi-adequate').textContent=counts.adequate;$('am-kpi-rfi').textContent=counts.rfi;$('am-kpi-works').textContent=counts.works;$('am-kpi-maint').textContent=counts.maint;
 const keys=['project','type','statusSGO','pi','doneDate','adequate','rfi','adequacyDate','obs'];
 keys.forEach(k=>{const el=document.querySelector(`[data-am-filter="${k}"]`);if(!el)return;const selected=[...el.selectedOptions].map(o=>o.value);const values=[...new Set(rows.map(r=>String(r[k]??'').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'pt-BR',{numeric:true,sensitivity:'base'}));el.innerHTML=values.map(v=>`<option value="${esc(v)}">${esc(v||'(vazio)')}</option>`).join('');[...el.options].forEach(o=>o.selected=selected.includes(o.value));});
 const visible=adequacaoFilteredRows();
 $('am-count').textContent=visible.length+' de '+rows.length+' projeto(s)';
 body.innerHTML=visible.length?visible.map(r=>{
  const id=esc(r.id||'');const st=norm(r.adequate);
  const rowClass=st==='SIM'?'adequado-sim':st==='NAO'?'adequado-nao':'';
  return `<tr class="${rowClass}">
   <td><div class="am-project-cell"><input class="editcell" data-am-id="${id}" data-am-key="project" value="${esc(r.project||'')}" aria-label="Projeto"><button type="button" class="secondary" data-delete-adequacao="${id}" title="Excluir projeto">Excluir</button></div></td>
   <td><select class="editcell" data-am-id="${id}" data-am-key="type"><option value="Manutenção" ${norm(r.type)==='MANUTENCAO'?'selected':''}>Manutenção</option><option value="Obras" ${norm(r.type)==='OBRAS'?'selected':''}>Obras</option></select></td>
   <td><select class="editcell" data-am-id="${id}" data-am-key="statusSGO">${adequateStatusOptions(r.statusSGO||'')}</select></td>
   <td><input class="editcell" data-am-id="${id}" data-am-key="pi" value="${esc(r.pi||'')}" aria-label="PI"></td>
   <td><input class="editcell" type="date" data-am-id="${id}" data-am-key="doneDate" value="${esc(r.doneDate||'')}"></td>
   <td><select class="editcell" data-am-id="${id}" data-am-key="adequate"><option value="">Selecione</option><option ${norm(r.adequate)==='SIM'?'selected':''}>Sim</option><option ${norm(r.adequate)==='NAO'?'selected':''}>Não</option></select></td>
   <td><select class="editcell" data-am-id="${id}" data-am-key="rfi"><option value="">Selecione</option><option ${norm(r.rfi)==='SIM'?'selected':''}>Sim</option><option ${norm(r.rfi)==='NAO'?'selected':''}>Não</option></select></td>
   <td><input class="editcell" type="date" data-am-id="${id}" data-am-key="adequacyDate" value="${esc(r.adequacyDate||'')}"></td>
   <td class="obs-cell"><input class="editcell" data-am-id="${id}" data-am-key="obs" value="${esc(r.obs||'')}" aria-label="Observações"></td>
  </tr>`;
 }).join(''):'<tr><td colspan="9" class="empty">Nenhum projeto corresponde aos filtros ou está cadastrado.</td></tr>';
}
document.querySelectorAll('[data-am-filter]').forEach(el=>el.addEventListener('change',renderAdequacao));
$('am-export')?.addEventListener('click',()=>{
 if(typeof XLSX==='undefined'){alert('A biblioteca de Excel não está disponível.');return;}
 const rows=adequacaoFilteredRows();
 const data=rows.map(r=>({'Projeto':r.project||'','Tipo de obra':r.type||'','Status SGO':r.statusSGO||'','PI':r.pi||'','Data de conclusão':r.doneDate||'','Adequado?':r.adequate||'','RFI?':r.rfi||'','Data de adequação':r.adequacyDate||'','Observações':r.obs||''}));
 const ws=XLSX.utils.json_to_sheet(data),wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Adequacao');XLSX.writeFile(wb,'controle_adequacao_material.xlsx');
});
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
function applyAdequacaoRowColor(tr,row){
 if(!tr||!row)return;
 tr.classList.remove('adequado-sim','adequado-nao');
 const status=norm(row.adequate);
 if(status==='SIM')tr.classList.add('adequado-sim');
 else if(status==='NAO')tr.classList.add('adequado-nao');
}
$('adequacao-table-body')?.addEventListener('change',async e=>{
 const el=e.target.closest('[data-am-id][data-am-key]');if(!el)return;
 const row=adequacaoMateriais.find(x=>String(x.id)===el.dataset.amId);if(!row)return;
 const key=el.dataset.amKey,previous=row[key],nextValue=el.value;
 if(!window.__adequacaoApi?.isReady()){
  el.value=previous||'';
  alert('Não foi possível salvar: o banco de dados ainda não está conectado. Aguarde o status “Banco conectado” e tente novamente.');
  return;
 }
 row[key]=nextValue;
 const tr=el.closest('tr');
 if(key==='adequate')applyAdequacaoRowColor(tr,row);
 el.disabled=true;
 try{
  await window.__adequacaoApi.save(row);
  // Atualiza os indicadores sem reconstruir a linha e perder a seleção recém-salva.
  const rows=adequacaoMateriais;
  $('am-kpi-adequate').textContent=rows.filter(r=>norm(r.adequate)==='SIM').length;
  $('am-kpi-rfi').textContent=rows.filter(r=>norm(r.rfi)==='SIM').length;
  $('am-kpi-works').textContent=rows.filter(r=>norm(r.type)==='OBRAS').length;
  $('am-kpi-maint').textContent=rows.filter(r=>norm(r.type)==='MANUTENCAO').length;
  $('am-bulk-info').textContent='Alteração salva com sucesso.';
  el.disabled=false;
 }catch(err){
  row[key]=previous;
  renderAdequacao();
  alert('Não foi possível salvar a alteração no banco de dados. A opção anterior foi restaurada. Detalhe: '+(err.message||err));
 }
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
   const options=['CANCELADO','SUSPENSO','RETORNO DE SUSP','FINALIZAR','EM VIABILIDADE','REPROGRAMAR','PEND PROGRAMAÇÃO','PROGRAMAÇÃO PARCIAL','EXECUTADO'];
   const current=val||'';
   const optionStyles={'CANCELADO':'background:#8b0000;color:#fff','SUSPENSO':'background:#f4a6a6;color:#651515','RETORNO DE SUSP':'background:#c45a00;color:#fff','FINALIZAR':'background:#b9dcff;color:#123b63','EM VIABILIDADE':'background:#d9c2f0;color:#45206b','REPROGRAMAR':'background:#222;color:#fff','PEND PROGRAMAÇÃO':'background:#123b70;color:#fff','PROGRAMAÇÃO PARCIAL':'background:#f4a340;color:#492600','EXECUTADO':'background:#176b3a;color:#fff'};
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
function refreshFilters(){
 filterOptionsDirty=true;operationalFilterOptionsDirty=true;cycleOptionsDirty=true;statusSGOOptionsDirty=true;
 ['city','status','pi','cycle','reference','projectType','statusSGO'].forEach(k=>fill('f-'+k,uniq(k),k==='cycle'?'Todos':'Todas'));
 const types=[...new Set(data.map(r=>serviceKey(r)).filter(Boolean))].map(v=>v==='MANUTENCAO RD'?'Manutenção RD':'Obras RD');
 if(data.some(r=>!serviceKey(r)))types.push('Não classificado');
 fill('f-type',types,'Todos');
}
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
   const payload={sistema:'Gestão de Carteira Tencel',geradoEm:new Date().toISOString(),data,metas,pendenciasManuais:manualPendencias,adequacaoMateriais,producaoDiaria,projetosForaCiclo};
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
 const guardSelector = '.editcell,[data-delete],[data-row][data-key],[data-finance-row],[data-asbuilt-row],#file,#bulkFile,#bulkImport,#asbuiltBulkApply,#addProject,#saveNewProject,#saveLocal,#saveFinalizing,#resetPortfolio,#am-add,[data-delete-adequacao],[data-oc-key],[data-oc-delete],#outside-cycle-add,#oc-new-save,#production-bulk-file';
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
     metas=Array.isArray(payload.metas)?payload.metas:[]; manualPendencias=Array.isArray(payload.pendenciasManuais)?payload.pendenciasManuais:[]; producaoDiaria=Array.isArray(payload.producaoDiaria)?payload.producaoDiaria:[]; projetosForaCiclo=Array.isArray(payload.projetosForaCiclo)?payload.projetosForaCiclo:[];
     window.__setProjectProductionRows?.(Array.isArray(payload.producaoProjeto)?payload.producaoProjeto:[]);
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
     const hasProjects = data.length > 0 || adequacaoMateriais.length > 0 || manualPendencias.length > 0 || producaoDiaria.length > 0 || projetosForaCiclo.length > 0 || (window.__getProjectProductionRows?.()||[]).length > 0;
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
     window.__setProjectProductionRows?.([]);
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
     const payload={data,metas,pendenciasManuais:manualPendencias,adequacaoMateriais,producaoDiaria,producaoProjeto:(window.__getProjectProductionRows?.()||[]),projetosForaCiclo};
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
   data=[]; metas=[]; projetosForaCiclo=[];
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
 window.__tencelLogoutAdmin=async()=>{
   if(!client)return;
   const {error}=await client.auth.signOut({scope:'local'});
   if(error)throw error;
   await refreshAuth(null);
 };
 logoutBtn.addEventListener('click',async()=>{
   try{await window.__tencelLogoutAdmin();}
   catch(error){alert('Não foi possível sair: '+(error?.message||error));}
 });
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
       data=Array.isArray(p.data)?normalizeEmptyDates(p.data):[]; metas=Array.isArray(p.metas)?p.metas:[]; manualPendencias=Array.isArray(p.pendenciasManuais)?p.pendenciasManuais:[]; adequacaoMateriais=Array.isArray(p.adequacaoMateriais)?p.adequacaoMateriais:[]; producaoDiaria=Array.isArray(p.producaoDiaria)?p.producaoDiaria:[]; projetosForaCiclo=Array.isArray(p.projetosForaCiclo)?p.projetosForaCiclo:[];
       window.__setProjectProductionRows?.(Array.isArray(p.producaoProjeto)?p.producaoProjeto:[]);
       if(document.getElementById('page-production')?.classList.contains('active'))renderProductionDaily();
       const hasProjects=data.length>0||adequacaoMateriais.length>0||manualPendencias.length>0||producaoDiaria.length>0||projetosForaCiclo.length>0||(window.__getProjectProductionRows?.()||[]).length>0;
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
body:not(.admin-mode) #page-project-production input[data-pp-key], body:not(.admin-mode) #page-project-production .pp-delete, body:not(.admin-mode) #page-project-production #pp-add { pointer-events:none !important; opacity:.72; }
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


<style id="layout-abas-laterais-alinhadas">
/* Ajuste visual: fachada ocupa toda a faixa superior; menu escuro começa abaixo dela. */
:root {
  --sidebar-width: 218px;
  --layout-gutter: 18px;
  --facade-height: 92px;
}
html, body {
  min-width: 320px;
  overflow-x: hidden;
}
body > header {
  position: sticky !important;
  top: 0 !important;
  left: 0 !important;
  z-index: 1200 !important;
  box-sizing: border-box !important;
  width: 100% !important;
  max-width: none !important;
  height: var(--facade-height) !important;
  min-height: var(--facade-height) !important;
  margin: 0 !important;
  padding-left: clamp(18px, 2.2vw, 34px) !important;
  padding-right: clamp(18px, 2.2vw, 34px) !important;
  align-items: center !important;
}
#cloudBar {
  width: calc(100% - var(--sidebar-width) - 2 * var(--layout-gutter)) !important;
  max-width: none !important;
  margin: 12px var(--layout-gutter) 0 calc(var(--sidebar-width) + var(--layout-gutter)) !important;
}
main.shell {
  width: calc(100% - var(--sidebar-width) - 2 * var(--layout-gutter)) !important;
  max-width: none !important;
  margin: 18px var(--layout-gutter) 24px calc(var(--sidebar-width) + var(--layout-gutter)) !important;
  padding: 0 !important;
}
main.shell > nav {
  position: fixed !important;
  z-index: 1100 !important;
  top: var(--facade-height) !important;
  bottom: 0 !important;
  left: 0 !important;
  width: var(--sidebar-width) !important;
  height: calc(100vh - var(--facade-height)) !important;
  max-height: calc(100vh - var(--facade-height)) !important;
  box-sizing: border-box !important;
  margin: 0 !important;
  padding: 22px 12px !important;
  border: 0 !important;
  border-right: 1px solid #292929 !important;
  border-radius: 0 !important;
  background: #090909 !important;
  color: #f5f5f5 !important;
  box-shadow: 2px 0 12px rgba(0,0,0,.18) !important;
  display: flex !important;
  flex-direction: column !important;
  align-items: stretch !important;
  justify-content: flex-start !important;
  gap: 7px !important;
  overflow-x: hidden !important;
  overflow-y: auto !important;
}
main.shell > nav button {
  width: 100% !important;
  min-height: 42px !important;
  flex: 0 0 auto !important;
  justify-content: flex-start !important;
  text-align: left !important;
  white-space: normal !important;
  padding: 10px 12px !important;
  margin: 0 !important;
  border: 1px solid transparent !important;
  border-radius: 8px !important;
  background: transparent !important;
  color: #f1f1f1 !important;
  line-height: 1.25 !important;
}
main.shell > nav button.active {
  background: #252525 !important;
  border-color: #3a3a3a !important;
  color: #fff !important;
  box-shadow: inset 3px 0 0 #e2a12b !important;
}
main.shell > nav button:not(.active):hover {
  background: #1d1d1d !important;
  color: #fff !important;
}
/* Mantém os componentes do conteúdo com alinhamento e largura consistentes. */
main.shell > .toolbar,
main.shell > .service-tabs,
main.shell > .filters,
main.shell > .page,
main.shell > section {
  min-width: 0;
}
main.shell .tablewrap {
  max-width: 100%;
}
@media (max-width: 760px) {
  body > header {
    width: 100% !important;
    height: auto !important;
    min-height: var(--facade-height) !important;
    margin: 0 !important;
  }
  /* Em telas menores, o menu também permanece fixo durante a rolagem,
     em formato horizontal logo abaixo da fachada. */
  #cloudBar {
    width: calc(100% - 24px) !important;
    margin: 68px 12px 0 !important;
  }
  main.shell {
    width: calc(100% - 24px) !important;
    margin: 14px 12px 24px !important;
  }
  main.shell > nav {
    position: fixed !important;
    z-index: 1300 !important;
    top: var(--facade-height) !important;
    bottom: auto !important;
    left: 0 !important;
    right: 0 !important;
    width: 100% !important;
    height: 48px !important;
    min-height: 48px !important;
    max-height: 48px !important;
    box-sizing: border-box !important;
    flex-direction: row !important;
    align-items: center !important;
    gap: 6px !important;
    padding: 5px 8px !important;
    margin: 0 !important;
    border: 0 !important;
    border-bottom: 1px solid #292929 !important;
    border-radius: 0 !important;
    background: #090909 !important;
    overflow-x: auto !important;
    overflow-y: hidden !important;
    white-space: nowrap !important;
    -webkit-overflow-scrolling: touch;
  }
  main.shell > nav button {
    flex: 0 0 auto !important;
    width: auto !important;
    min-width: max-content !important;
    min-height: 36px !important;
    padding: 7px 12px !important;
    white-space: nowrap !important;
  }
}
</style>


<style id="fix-menu-fixo-degrade-final">
/*
  Correção definitiva do layout:
  - fachada fixa no viewport;
  - navegação fixa abaixo da fachada, independente da rolagem da página;
  - menu com o mesmo degradê visual da fachada.
*/
:root {
  --facade-height: 92px !important;
  --sidebar-width: 218px !important;
}

/* A fachada sai do fluxo e fica presa ao topo da janela. */
html, body {
  min-height: 100%;
  overflow-x: hidden !important;
}
body {
  padding-top: var(--facade-height) !important;
}
body > header {
  position: fixed !important;
  inset: 0 0 auto 0 !important;
  width: 100% !important;
  height: var(--facade-height) !important;
  min-height: var(--facade-height) !important;
  max-height: var(--facade-height) !important;
  margin: 0 !important;
  box-sizing: border-box !important;
  z-index: 5000 !important;
  background: linear-gradient(115deg, #111111 0%, #242424 58%, #ef7617 100%) !important;
}

/* Menu lateral fixo em relação à janela, não ao conteúdo rolável. */
main.shell > nav {
  position: fixed !important;
  inset: var(--facade-height) auto 0 0 !important;
  width: var(--sidebar-width) !important;
  height: calc(100vh - var(--facade-height)) !important;
  min-height: 0 !important;
  max-height: none !important;
  margin: 0 !important;
  box-sizing: border-box !important;
  z-index: 4500 !important;
  display: flex !important;
  flex-direction: column !important;
  align-items: stretch !important;
  justify-content: flex-start !important;
  overflow-x: hidden !important;
  overflow-y: auto !important;
  overscroll-behavior: contain;
  border: 0 !important;
  border-right: 1px solid rgba(255,255,255,.12) !important;
  border-radius: 0 !important;
  padding: 22px 12px !important;
  background: linear-gradient(180deg, #111111 0%, #242424 58%, #ef7617 100%) !important;
  box-shadow: 3px 0 14px rgba(0,0,0,.22) !important;
}

/* Itens do menu preservam o contraste sobre o degradê. */
main.shell > nav button {
  flex: 0 0 auto !important;
  width: 100% !important;
  min-height: 42px !important;
  margin: 0 !important;
  color: #ffffff !important;
  background: transparent !important;
  border: 1px solid transparent !important;
  border-radius: 8px !important;
  text-align: left !important;
  justify-content: flex-start !important;
}
main.shell > nav button:hover {
  background: rgba(255,255,255,.12) !important;
}
main.shell > nav button.active {
  color: #ffffff !important;
  background: rgba(255,255,255,.19) !important;
  border-color: rgba(255,255,255,.22) !important;
  box-shadow: inset 3px 0 0 #ffb24a !important;
}

/* Mantém os painéis do sistema alinhados à direita do menu fixo. */
#cloudBar {
  margin-left: calc(var(--sidebar-width) + var(--layout-gutter)) !important;
  width: calc(100% - var(--sidebar-width) - 2 * var(--layout-gutter)) !important;
}
main.shell {
  margin-left: calc(var(--sidebar-width) + var(--layout-gutter)) !important;
  width: calc(100% - var(--sidebar-width) - 2 * var(--layout-gutter)) !important;
}

/* Em telas estreitas, a navegação vira uma faixa horizontal fixa abaixo da fachada. */
@media (max-width: 760px) {
  body {
    padding-top: var(--facade-height) !important;
  }
  body > header {
    height: var(--facade-height) !important;
    min-height: var(--facade-height) !important;
    max-height: var(--facade-height) !important;
  }
  #cloudBar {
    width: calc(100% - 24px) !important;
    margin: 12px 12px 0 !important;
  }
  main.shell {
    width: calc(100% - 24px) !important;
    margin: 14px 12px 24px !important;
  }
  main.shell > nav {
    inset: var(--facade-height) 0 auto 0 !important;
    width: 100% !important;
    height: 50px !important;
    min-height: 50px !important;
    max-height: 50px !important;
    padding: 5px 8px !important;
    flex-direction: row !important;
    align-items: center !important;
    gap: 6px !important;
    overflow-x: auto !important;
    overflow-y: hidden !important;
    white-space: nowrap !important;
    background: linear-gradient(90deg, #111111 0%, #242424 58%, #ef7617 100%) !important;
  }
  main.shell > nav button {
    width: auto !important;
    min-width: max-content !important;
    min-height: 36px !important;
    padding: 7px 12px !important;
    white-space: nowrap !important;
  }
}
</style>


<style id="projetos-por-ciclo-mesmo-padrao-carteira">
/* Projetos por Ciclo: mesmo comportamento de rolagem da tabela Carteira de Projetos.
   A rolagem fica dentro da tabela; cabeçalho e filtros permanecem visíveis. */
#page-finalizing .tablepanel {
  overflow: hidden !important;
}
#page-finalizing .tablewrap {
  display: block !important;
  width: 100% !important;
  max-width: 100% !important;
  max-height: 650px !important;
  overflow: auto !important;
  overscroll-behavior: auto;
  scrollbar-gutter: stable;
}
#page-finalizing .final-table {
  width: 100% !important;
  min-width: 1050px;
  border-collapse: separate !important;
  border-spacing: 0 !important;
}
#page-finalizing .final-table thead th {
  position: sticky !important;
  top: 0 !important;
  z-index: 5 !important;
  background: #222 !important;
  color: #fff !important;
  box-shadow: 0 1px 0 #111;
}
#page-finalizing .final-table thead tr.summary-filters th {
  position: sticky !important;
  top: 38px !important;
  z-index: 6 !important;
  background: #fff7f0 !important;
  color: #42566d !important;
  padding: 5px 6px !important;
}
#page-finalizing .final-table thead tr.summary-filters select {
  width: 100% !important;
  min-width: 0 !important;
  height: 30px !important;
  box-sizing: border-box !important;
  padding: 4px !important;
  font-size: 10px !important;
}
</style>





<script id="project-production-module">
(()=>{
 'use strict';
 let rows=[];
 let saveTimer=null, saveInProgress=Promise.resolve();
 const headerFilters={project:'',baremo:'',description:'',unit:'',budgetQty:'',executedQty:'',budgetValue:'',executedValue:''};
 const $=id=>document.getElementById(id);
 const esc=v=>String(v??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
 const num=v=>{let x=String(v??'').trim().replace(/R\$/gi,'').replace(/\s/g,'');if(!x)return 0;if(x.includes(',')&&x.includes('.'))x=x.replace(/\./g,'').replace(',','.');else if(x.includes(','))x=x.replace(',','.');const n=Number(x);return Number.isFinite(n)?n:0};
 const money=v=>(Number(v)||0).toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
 const persist=async()=>{
  if(!window.__tencelIsAdmin){alert('Somente o administrador pode alterar a Produção de projeto.');render();return false;}
  if(typeof window.persistLocal!=='function'){alert('A conexão com o Supabase ainda não está pronta. Tente novamente em instantes.');return false;}
  const ok=await window.persistLocal();
  if(!ok){alert('O Supabase não confirmou a gravação. A alteração será revertida para evitar dados apenas locais.');return false;}
  return true;
 };
 const scheduleSave=()=>{
  clearTimeout(saveTimer);
  saveTimer=setTimeout(async()=>{await persist()},500);
 };
 const currentFiltered=()=>{try{return typeof filtered==='function'?filtered():data||[]}catch(_){return data||[]}};
 const projectOptions=()=>{
  const vals=[...new Set((data||[]).map(r=>String(r.project??r.projeto??'').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'pt-BR',{numeric:true}));
  $('pp-project-options').innerHTML=vals.map(v=>`<option value="${esc(v)}"></option>`).join('');
 };
 const visibleRows=()=>{
  const selected=new Set(currentFiltered().map(r=>String(r.project??r.projeto??'').trim()).filter(Boolean));
  const hasGlobal=!!(['q','f-type','f-city','f-status','f-statusSGO','f-doneDate','f-projectType','f-pi','f-reference','f-cycle','f-photos'].some(id=>$(id)&&String($(id).value||'').trim()));
  return rows.map((r,i)=>({...r,_i:i})).filter(r=>{
   if(hasGlobal&&!selected.has(String(r.project||'').trim()))return false;
   const c=calc(r);
   const values={project:r.project,baremo:r.baremo,description:r.description,unit:r.unit,budgetQty:r.budgetQty,executedQty:r.executedQty,budgetValue:money(c.budget),executedValue:money(c.executed)};
   return Object.entries(headerFilters).every(([key,term])=>!String(term||'').trim()||String(values[key]??'').toLocaleLowerCase('pt-BR').includes(String(term).trim().toLocaleLowerCase('pt-BR')));
  });
 };
 const calc=r=>({budget:num(r.unit)*num(r.budgetQty),executed:num(r.unit)*num(r.executedQty)});
 let charts={};
 function drawChart(id,type,labels,datasets){
  if(!window.Chart)return;const el=$(id);if(!el)return;
  if(charts[id])charts[id].destroy();
  charts[id]=new Chart(el,{type,data:{labels,datasets},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom'}},scales:type==='bar'?{y:{beginAtZero:true}}:{}}});
 }
 function render(){
  if(!$('pp-body'))return;
  projectOptions();
  const shown=visibleRows(),budget=shown.reduce((a,r)=>a+calc(r).budget,0),executed=shown.reduce((a,r)=>a+calc(r).executed,0);
  const projects=new Set(shown.map(r=>String(r.project||'').trim()).filter(Boolean));
  $('project-production-count').textContent=shown.length+' registros';
  $('pp-k-projects').textContent=projects.size;
  $('pp-k-budget').textContent=money(budget);$('pp-k-executed').textContent=money(executed);$('pp-k-balance').textContent=money(budget-executed);
  $('pp-total-budget').textContent=money(budget);$('pp-total-executed').textContent=money(executed);
  $('pp-filter-note').textContent=shown.length===rows.length?'Exibindo todos os registros':'Exibindo '+shown.length+' de '+rows.length+' registros conforme filtro geral';
  $('pp-body').innerHTML=shown.length?shown.map(r=>{const c=calc(r);return `<tr data-pp-row="${r._i}">
   <td><input data-pp-key="project" data-original="${esc(r.project)}" value="${esc(r.project)}" placeholder="Projeto"></td>
   <td><input data-pp-key="baremo" data-original="${esc(r.baremo)}" value="${esc(r.baremo)}" placeholder="Baremo"></td>
   <td><input data-pp-key="description" data-original="${esc(r.description)}" value="${esc(r.description)}" placeholder="Descrição do baremo"></td>
   <td><input data-pp-key="unit" data-original="${esc(r.unit)}" inputmode="decimal" value="${esc(r.unit)}" placeholder="0,00"></td>
   <td><input type="number" min="0" step="any" data-pp-key="budgetQty" data-original="${esc(r.budgetQty)}" inputmode="decimal" value="${esc(r.budgetQty)}" placeholder="0" aria-label="Quantidade orçada"></td>
   <td><input type="number" min="0" step="any" data-pp-key="executedQty" data-original="${esc(r.executedQty)}" inputmode="decimal" value="${esc(r.executedQty)}" placeholder="0" aria-label="Quantidade executada"></td>
   <td class="pp-money">${money(c.budget)}</td><td class="pp-money">${money(c.executed)}</td>
   <td><button type="button" class="pp-delete" data-pp-delete="${r._i}">Excluir</button></td></tr>`}).join(''):'<tr><td colspan="9" class="empty">Nenhum registro para os filtros atuais. Adicione uma linha ou ajuste o filtro geral.</td></tr>';
  drawChart('pp-chart-values','bar',['Orçado','Executado'],[{label:'Valor total (R$)',data:[budget,executed],backgroundColor:['#171717','#ed7416'],borderColor:['#171717','#ed7416']}]);
  const pct=budget>0?Math.min(100,executed/budget*100):0;
  drawChart('pp-chart-progress','doughnut',['Executado','Saldo'],[{label:'Percentual',data:[Math.max(0,Math.min(executed,budget)),Math.max(0,budget-Math.max(0,Math.min(executed,budget)))],backgroundColor:['#ed7416','#171717'],borderColor:['#ed7416','#171717']}]);
 }
 async function addRow(project=''){
  const before=rows.map(r=>({...r}));
  rows.push({project,baremo:'',description:'',unit:'',budgetQty:'',executedQty:''});render();
  const ok=await persist();if(!ok){rows=before;render();return;}
  const last=$('pp-body')?.querySelector('tr:last-child input');last?.focus();
 }
 $('pp-add')?.addEventListener('click',()=>{if(!window.__tencelIsAdmin){alert('Somente o administrador pode cadastrar registros.');return;}addRow($('pp-project').value.trim());});
 $('pp-body')?.addEventListener('input',e=>{
  const input=e.target.closest('[data-pp-key]');if(!input)return;
  if(!window.__tencelIsAdmin){render();return;}
  const tr=input.closest('[data-pp-row]'),i=Number(tr.dataset.ppRow),key=input.dataset.ppKey;if(!rows[i])return;
  rows[i][key]=input.value;
  const c=calc(rows[i]);tr.children[6].textContent=money(c.budget);tr.children[7].textContent=money(c.executed);
  const shown=visibleRows(),b=shown.reduce((a,r)=>a+calc(r).budget,0),x=shown.reduce((a,r)=>a+calc(r).executed,0);
  $('pp-k-projects').textContent=new Set(shown.map(r=>r.project.trim()).filter(Boolean)).size;
  $('pp-k-budget').textContent=money(b);$('pp-k-executed').textContent=money(x);$('pp-k-balance').textContent=money(b-x);
  $('pp-total-budget').textContent=money(b);$('pp-total-executed').textContent=money(x);
  if(charts['pp-chart-values']){charts['pp-chart-values'].data.datasets[0].data=[b,x];charts['pp-chart-values'].data.datasets[0].backgroundColor=['#171717','#ed7416'];charts['pp-chart-values'].data.datasets[0].borderColor=['#171717','#ed7416'];charts['pp-chart-values'].update('none')}
  if(charts['pp-chart-progress']){charts['pp-chart-progress'].data.datasets[0].data=[Math.max(0,Math.min(x,b)),Math.max(0,b-Math.max(0,Math.min(x,b)))];charts['pp-chart-progress'].data.datasets[0].backgroundColor=['#ed7416','#171717'];charts['pp-chart-progress'].data.datasets[0].borderColor=['#ed7416','#171717'];charts['pp-chart-progress'].update('none')}
 });
 $('pp-body')?.addEventListener('focusin',e=>{
  if(e.target.matches('[data-pp-key]'))e.target.dataset.previousValue=e.target.value;
 });
 $('pp-body')?.addEventListener('change',async e=>{
  if(!e.target.matches('[data-pp-key]'))return;
  if(!window.__tencelIsAdmin){render();return;}
  const i=Number(e.target.closest('[data-pp-row]').dataset.ppRow),key=e.target.dataset.ppKey;
  if(!rows[i])return;
  const oldValue=e.target.dataset.previousValue ?? e.target.getAttribute('data-original') ?? '';
  rows[i][key]=e.target.value;
  const ok=await persist();
  if(!ok)rows[i][key]=oldValue;
  else rows[i][key]=e.target.value;
  render();
 });
 $('pp-body')?.addEventListener('click',async e=>{
  const b=e.target.closest('[data-pp-delete]');if(!b)return;
  if(!window.__tencelIsAdmin){alert('Somente o administrador pode excluir registros.');return;}
  const i=Number(b.dataset.ppDelete);if(!confirm('Excluir esta linha da produção do projeto?'))return;
  const before=rows.map(r=>({...r}));rows.splice(i,1);render();
  const ok=await persist();if(!ok){rows=before;render();}
 });
 function normalizeHeader(v){
  return String(v??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]/g,'');
 }
 function importExcelFile(file){
  if(!window.__tencelIsAdmin){alert('Somente o administrador pode importar registros.');return;}
  if(!window.XLSX){alert('A biblioteca de Excel não está disponível.');return;}
  if(!file)return;
  const reader=new FileReader();
  reader.onerror=()=>alert('Não foi possível ler o arquivo selecionado.');
  reader.onload=async ev=>{
   try{
    const wb=XLSX.read(ev.target.result,{type:'array',cellDates:false});
    const sheet=wb.Sheets[wb.SheetNames[0]];
    if(!sheet)throw new Error('A planilha está vazia.');
    const matrix=XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true});
    if(!matrix.length)throw new Error('A planilha não contém dados.');
    const aliases={
     project:['projeto','projetos','numero projeto','numeroprojeto'],
     baremo:['baremo','codigo baremo','codigobaremo'],
     description:['descbaremo','descricaobaremo','descricao','descricao do baremo'],
     unit:['valorunitario','valor unitario','preco unitario'],
     budgetQty:['quantidadeorcado','quantidadeorcada','qtdorcada','qtdorcado'],
     executedQty:['quantidadeexecutado','quantidadeexecutada','qtdexecutada','qtdexecutado']
    };
    const accepted=Object.fromEntries(Object.entries(aliases).map(([k,vals])=>[k,new Set(vals.map(normalizeHeader))]));
    let headerIndex=-1, map={};
    for(let i=0;i<Math.min(matrix.length,15);i++){
     const normalized=matrix[i].map(normalizeHeader);
     const candidate={};
     for(const [key,set] of Object.entries(accepted))candidate[key]=normalized.findIndex(h=>set.has(h));
     if(candidate.project>=0&&candidate.baremo>=0&&candidate.unit>=0&&candidate.budgetQty>=0&&candidate.executedQty>=0){
      headerIndex=i;map=candidate;break;
     }
    }
    if(headerIndex<0)throw new Error('Cabeçalho não reconhecido. Utilize o modelo com as seis colunas solicitadas.');
    const imported=[];
    for(let i=headerIndex+1;i<matrix.length;i++){
     const line=matrix[i];
     if(!line||line.every(v=>String(v??'').trim()===''))continue;
     const getCell=k=>map[k]>=0?line[map[k]]:'';
     const project=String(getCell('project')??'').trim();
     const baremo=String(getCell('baremo')??'').trim();
     const description=String(getCell('description')??'').trim();
     const unit=getCell('unit'),budgetQty=getCell('budgetQty'),executedQty=getCell('executedQty');
     if(!project&&!baremo&&!description&&unit===''&&budgetQty===''&&executedQty==='')continue;
     if(!project)continue;
     imported.push({
      project,baremo,description,
      unit:unit===''?'':String(unit),
      budgetQty:budgetQty===''?'':String(budgetQty),
      executedQty:executedQty===''?'':String(executedQty)
     });
    }
    if(!imported.length)throw new Error('Nenhuma linha válida foi encontrada. Verifique se a coluna Projeto está preenchida.');
    const before=rows.map(r=>({...r}));
    rows=rows.concat(imported);
    render();
    const ok=await persist();
    if(!ok){rows=before;render();return;}
    alert(imported.length+' registro(s) importado(s) e salvo(s) no Supabase.');
   }catch(err){alert('Falha na importação: '+(err?.message||err));}
   finally{$('pp-import-file').value='';}
  };
  reader.readAsArrayBuffer(file);
 }
 $('pp-import')?.addEventListener('click',()=>{
  if(!window.__tencelIsAdmin){alert('Somente o administrador pode importar registros.');return;}
  $('pp-import-file')?.click();
 });
 $('pp-import-file')?.addEventListener('change',e=>importExcelFile(e.target.files?.[0]));
 function exportExcel(template=false){
  if(!window.XLSX){alert('A biblioteca de Excel não está disponível.');return;}
  const headers=['Projeto','Baremo','Desc Baremo','Valor unitário','Quantidade Orçado','Quantidade Executado'];
  const list=template?[['430000000','Exemplo','Descrição do serviço',100,10,5]]:visibleRows().map(r=>[r.project,r.baremo,r.description,num(r.unit),num(r.budgetQty),num(r.executedQty)]);
  const ws=XLSX.utils.aoa_to_sheet([headers,...list]);ws['!cols']=[{wch:18},{wch:18},{wch:42},{wch:18},{wch:22},{wch:24}];
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Producao Projeto');
  XLSX.writeFile(wb,template?'modelo_producao_projeto.xlsx':'producao_projeto.xlsx');
 }
 $('pp-export')?.addEventListener('click',()=>exportExcel(false));
 $('pp-template')?.addEventListener('click',()=>exportExcel(true));
 document.querySelectorAll('#pp-table [data-pp-filter]').forEach(input=>{
  input.addEventListener('input',()=>{
   headerFilters[input.dataset.ppFilter]=input.value;
   const start=input.selectionStart,end=input.selectionEnd;
   render();
   const same=document.querySelector(`#pp-table [data-pp-filter="${input.dataset.ppFilter}"]`);
   if(same){same.focus();try{same.setSelectionRange(start,end)}catch(_){}}
  });
 });
 $('pp-clear-filters')?.addEventListener('click',()=>{
  Object.keys(headerFilters).forEach(k=>headerFilters[k]='');
  document.querySelectorAll('#pp-table [data-pp-filter]').forEach(input=>input.value='');
  render();
 });
 // A aba acompanha os filtros gerais, sem interferir nos demais módulos.
 ['q','f-type','f-city','f-status','f-statusSGO','f-doneDate','f-projectType','f-pi','f-reference','f-cycle','f-photos'].forEach(id=>{
  $(id)?.addEventListener('input',render);$(id)?.addEventListener('change',render);
 });
 document.querySelector('nav button[data-page="project-production"]')?.addEventListener('click',render);
 // Atualiza quando a carteira terminar de carregar ou for alterada.
 const originalRender=window.render;
 if(typeof originalRender==='function'){window.render=function(){const result=originalRender.apply(this,arguments);render();return result}}
 window.addEventListener('storage',e=>{if(e.key===KEY){try{rows=JSON.parse(e.newValue||'[]')}catch(_){rows=[]}render()}});
 window.__renderProjectProduction=render;
 window.__getProjectProductionRows=()=>rows.map(r=>({...r}));
 window.__setProjectProductionRows=next=>{
  const incoming=Array.isArray(next)?next:[];
  // Migração única da versão anterior, que guardava estes registros somente no navegador.
  if(!incoming.length && window.__tencelIsAdmin){
   try{
    const legacy=JSON.parse(localStorage.getItem('tencel_project_production_v1')||'[]');
    if(Array.isArray(legacy)&&legacy.length){
     rows=legacy.map(r=>({...r}));render();
     setTimeout(async()=>{if(typeof window.persistLocal==='function'&&await window.persistLocal()){try{localStorage.removeItem('tencel_project_production_v1')}catch(_){}}},300);
     return;
    }
   }catch(e){console.warn('Não foi possível recuperar os registros locais antigos da Produção de projeto:',e);}
  }
  rows=incoming.map(r=>({...r}));render();
 };
 document.addEventListener('DOMContentLoaded',render);
 setTimeout(render,0);
})();
</script>

<script id="outside-cycle-and-production-bulk-module">
(()=>{
 'use strict';
 const $=id=>document.getElementById(id);
 const esc=v=>String(v??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
 const money=v=>{if(typeof moneyNumber==='function')return moneyNumber(v);let x=String(v??'').replace(/R\$/gi,'').replace(/\s/g,'');if(x.includes(',')&&x.includes('.'))x=x.replace(/\./g,'').replace(',','.');else if(x.includes(','))x=x.replace(',','.');const n=Number(x);return Number.isFinite(n)?n:0};
 const brlLocal=v=>money(v).toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
 const filters={project:'',status:'',budget:'',doneDate:'',cycle:'',obs:''};
 let outsideStatusChart=null,outsideCycleChart=null;
 const keyOf=(r)=>String(r.id||'');
 function visibleOutsideRows(){return (projetosForaCiclo||[]).filter(r=>Object.entries(filters).every(([k,v])=>!v||String(r[k]??'').toLocaleLowerCase('pt-BR').includes(v.toLocaleLowerCase('pt-BR'))));}
 function renderOutsideCycle(){
  const body=$('outside-cycle-body');if(!body)return;
  const rows=visibleOutsideRows(),admin=!!window.__tencelIsAdmin;
  body.innerHTML=rows.length?rows.map(r=>`<tr data-oc-id="${esc(keyOf(r))}">
   <td><input data-oc-key="project" value="${esc(r.project)}" aria-label="Projeto" ${admin?'':'disabled'}></td>
   <td><input data-oc-key="status" value="${esc(r.status)}" aria-label="Situação" ${admin?'':'disabled'}></td>
   <td><input data-oc-key="budget" inputmode="decimal" value="${esc(r.budget===''?'':brlLocal(r.budget))}" aria-label="Valor orçado" ${admin?'':'disabled'}></td>
   <td><input data-oc-key="doneDate" type="date" value="${esc(r.doneDate)}" aria-label="Data de conclusão" ${admin?'':'disabled'}></td>
   <td><input data-oc-key="cycle" value="${esc(r.cycle)}" aria-label="Ciclo" ${admin?'':'disabled'}></td>
   <td><textarea data-oc-key="obs" aria-label="Observações" ${admin?'':'disabled'}>${esc(r.obs)}</textarea></td>
   <td>${admin?`<button type="button" class="rowbtn oc-delete" data-oc-delete="${esc(keyOf(r))}">Excluir</button>`:'—'}</td></tr>`).join(''):'<tr><td colspan="7" class="empty">Nenhum projeto cadastrado ou encontrado com os filtros selecionados.</td></tr>';
  const totalBudget=rows.reduce((sum,r)=>sum+money(r.budget),0);
  $('outside-cycle-budget').textContent=brlLocal(totalBudget);
  $('outside-cycle-count').textContent=rows.length+' de '+(projetosForaCiclo||[]).length+' projetos';
  $('outside-cycle-total').textContent=rows.length;
  $('outside-cycle-with-date').textContent=rows.filter(r=>String(r.doneDate||'').trim()).length;
  $('outside-cycle-no-cycle').textContent=rows.filter(r=>!String(r.cycle||'').trim()).length;
  if(window.Chart){
   const countBy=key=>{const out={};rows.forEach(r=>{const label=String(r[key]||'Não informado').trim()||'Não informado';out[label]=(out[label]||0)+1;});return out;};
   const draw=(id,old,values)=>{const canvas=$(id);if(!canvas)return old;if(old)old.destroy();return new Chart(canvas,{type:'bar',data:{labels:Object.keys(values),datasets:[{label:'Projetos',data:Object.values(values),backgroundColor:'#ed7416'}]},options:{responsive:true,maintainAspectRatio:false,indexAxis:'y',plugins:{legend:{display:false}},scales:{x:{beginAtZero:true,ticks:{precision:0}}}}});};
   outsideStatusChart=draw('outside-cycle-status-chart',outsideStatusChart,countBy('status'));
   outsideCycleChart=draw('outside-cycle-cycle-chart',outsideCycleChart,countBy('cycle'));
  }
 }
 async function persistOutside(previous){
  if(!window.__tencelIsAdmin){alert('Somente o administrador pode alterar esta tabela.');return false;}
  if(typeof window.persistLocal!=='function'||!await window.persistLocal()){
   projetosForaCiclo=previous;renderOutsideCycle();return false;
  }
  renderOutsideCycle();return true;
 }
 $('outside-cycle-add')?.addEventListener('click',()=>{
  if(!window.__tencelIsAdmin){alert('Somente o administrador pode incluir projetos.');return;}
  $('outside-cycle-form').style.display='grid';$('oc-new-project').focus();
 });
 $('oc-new-cancel')?.addEventListener('click',()=>{$('outside-cycle-form').style.display='none';['project','status','budget','date','cycle','obs'].forEach(k=>{const id=k==='date'?'oc-new-date':'oc-new-'+k;$(id).value='';});});
 $('oc-new-save')?.addEventListener('click',async()=>{
  const project=$('oc-new-project').value.trim();if(!project){alert('Informe o número ou identificação do projeto.');$('oc-new-project').focus();return;}
  const previous=JSON.parse(JSON.stringify(projetosForaCiclo||[]));
  const budgetRaw=$('oc-new-budget').value.trim();const row={id:'oc-'+Date.now()+'-'+Math.random().toString(36).slice(2,7),project,status:$('oc-new-status').value.trim(),budget:budgetRaw?money(budgetRaw):'',doneDate:$('oc-new-date').value,cycle:$('oc-new-cycle').value.trim(),obs:$('oc-new-obs').value.trim()};
  projetosForaCiclo=[...(projetosForaCiclo||[]),row];
  const ok=await persistOutside(previous);if(!ok)return;
  $('outside-cycle-form').style.display='none';['oc-new-project','oc-new-status','oc-new-budget','oc-new-date','oc-new-cycle','oc-new-obs'].forEach(id=>$(id).value='');
 });
 document.addEventListener('change',async e=>{
  const el=e.target.closest('[data-oc-key]');if(!el)return;
  if(!window.__tencelIsAdmin){alert('Somente o administrador pode editar.');renderOutsideCycle();return;}
  const tr=el.closest('[data-oc-id]'),id=tr?.dataset.ocId,row=(projetosForaCiclo||[]).find(x=>keyOf(x)===id);if(!row)return;
  const previous=JSON.parse(JSON.stringify(projetosForaCiclo));const k=el.dataset.ocKey;row[k]=k==='budget'?(el.value.trim()?money(el.value):''):el.value.trim();
  if(!await persistOutside(previous))return;
 });
 document.addEventListener('click',async e=>{
  const del=e.target.closest('[data-oc-delete]');if(!del)return;
  if(!window.__tencelIsAdmin){alert('Somente o administrador pode excluir projetos.');return;}
  const id=del.dataset.ocDelete,row=(projetosForaCiclo||[]).find(x=>keyOf(x)===id);if(!row)return;
  if(!confirm('Excluir o projeto '+row.project+' da relação de projetos que não entraram no ciclo?'))return;
  const previous=JSON.parse(JSON.stringify(projetosForaCiclo));projetosForaCiclo=projetosForaCiclo.filter(x=>keyOf(x)!==id);await persistOutside(previous);
 });
 document.querySelectorAll('[data-oc-filter]').forEach(el=>el.addEventListener('input',()=>{filters[el.dataset.ocFilter]=el.value.trim();renderOutsideCycle();}));
 $('outside-cycle-export')?.addEventListener('click',()=>{
  if(!window.XLSX){alert('Biblioteca Excel não carregada.');return;}
  const rows=visibleOutsideRows().map(r=>({Projeto:r.project,Situação:r.status,'Valor orçado (R$)':money(r.budget),'Data de conclusão':r.doneDate,Ciclo:r.cycle,Observações:r.obs}));
  const wb=XLSX.utils.book_new(),ws=XLSX.utils.json_to_sheet(rows);XLSX.utils.book_append_sheet(wb,ws,'Fora do ciclo');XLSX.writeFile(wb,'projetos_fora_do_ciclo.xlsx');
 });

 // Importação em massa: DATA, EQUIPE e PRODUÇÃO (R$). Cada linha atualiza um par data/equipe.
 const norm=v=>String(v??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().trim().replace(/\s+/g,' ');
 function dateFromCell(v){
  if(v instanceof Date&&!isNaN(v))return v.toISOString().slice(0,10);
  if(typeof v==='number'&&window.XLSX?.SSF){const d=XLSX.SSF.parse_date_code(v);if(d)return `${d.y}-${String(d.m).padStart(2,'0')}-${String(d.d).padStart(2,'0')}`;}
  const x=String(v??'').trim();if(!x)return '';
  if(/^\d{4}-\d{2}-\d{2}$/.test(x))return x;
  const m=x.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);if(m)return `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`;
  return '';
 }
 $('production-bulk-template')?.addEventListener('click',()=>{
  if(!window.XLSX){alert('Biblioteca Excel não carregada.');return;}
  const ws=XLSX.utils.aoa_to_sheet([['DATA','EQUIPE','PRODUÇÃO (R$)'],[ $('production-date')?.value||new Date().toISOString().slice(0,10),'APAU030M',1250.50],[ $('production-date')?.value||new Date().toISOString().slice(0,10),'APAU031M',980.00]]);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Producao diaria');XLSX.writeFile(wb,'modelo_importacao_producao_diaria.xlsx');
 });
 $('production-bulk-file')?.addEventListener('change',async e=>{
  const file=e.target.files?.[0];if(!file)return;
  const info=$('production-bulk-info');
  if(!window.__tencelIsAdmin){alert('Somente o administrador pode importar produção.');e.target.value='';return;}
  if(!window.XLSX){alert('Biblioteca de Excel não carregada.');e.target.value='';return;}
  const previous=JSON.parse(JSON.stringify(producaoDiaria||[]));
  try{
   info.textContent='Lendo e validando a planilha...';
   const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});const ws=wb.Sheets[wb.SheetNames[0]];const matrix=XLSX.utils.sheet_to_json(ws,{header:1,defval:''});
   if(matrix.length<2)throw new Error('A planilha não possui linhas de dados.');
   const headers=matrix[0].map(norm);const find=(names)=>headers.findIndex(h=>names.includes(h));
   const di=find(['DATA','DATA DA PRODUCAO','DATA PRODUCAO']),ti=find(['EQUIPE','TIME','TURMA']),pi=find(['PRODUCAO','PRODUCAO R$','VALOR PRODUCAO','VALOR DA PRODUCAO','PRODUCAO (R$)','VALOR (R$)']);
   if(ti<0||pi<0)throw new Error('Cabeçalhos obrigatórios não encontrados. Use EQUIPE e PRODUÇÃO (R$). DATA é opcional.');
   const defaultDate=$('production-date')?.value||new Date().toISOString().slice(0,10),validTeams=Array.isArray(productionTeams)?productionTeams:[];
   const updates=[],errors=[];
   matrix.slice(1).forEach((line,index)=>{
    if(!line.some(v=>String(v??'').trim()))return;
    const team=String(line[ti]??'').trim().toUpperCase(),date=di>=0?(dateFromCell(line[di])||defaultDate):defaultDate;
    const raw=line[pi],parsed=typeof parseProductionQuantity==='function'?parseProductionQuantity(raw):money(raw);
    if(!validTeams.includes(team)){errors.push(`Linha ${index+2}: equipe inválida (${team||'vazia'}).`);return;}
    if(!date){errors.push(`Linha ${index+2}: data inválida.`);return;}
    if(parsed===null||parsed===''){errors.push(`Linha ${index+2}: valor de produção inválido.`);return;}
    updates.push({team,date,production:String(Number(parsed))});
   });
   if(!updates.length)throw new Error('Nenhum registro válido foi encontrado.'+(errors.length?' '+errors.slice(0,4).join(' '):''));
   const byKey=new Map((producaoDiaria||[]).map(r=>[`${r.date}|${r.team}`,{...r}]));
   updates.forEach(u=>{const key=`${u.date}|${u.team}`,old=byKey.get(key)||{team:u.team,date:u.date,rodara:'',reason:'',obs:''};byKey.set(key,{...old,production:u.production,updatedAt:new Date().toISOString()});});
   producaoDiaria=[...byKey.values()];
   const ok=await window.persistLocal();if(!ok)throw new Error('O Supabase não confirmou a gravação. A importação foi revertida.');
   if(typeof renderProductionDaily==='function')renderProductionDaily();
   info.textContent=`Importação concluída: ${updates.length} valor(es) atualizado(s) e salvo(s) no Supabase.`+(errors.length?` Ignorados ${errors.length}: ${errors.slice(0,4).join(' | ')}`:'');
   alert(`${updates.length} valor(es) de produção importado(s) e salvo(s) no Supabase.`+(errors.length?`\n${errors.length} linha(s) ignorada(s). Consulte o aviso na tela.`:''));
  }catch(err){producaoDiaria=previous;if(typeof renderProductionDaily==='function')renderProductionDaily();info.textContent='Falha na importação: '+(err.message||err);alert('Não foi possível importar a produção: '+(err.message||err));}
  finally{e.target.value='';}
 });
 document.addEventListener('DOMContentLoaded',renderOutsideCycle);
 const oldRender=window.render;
 if(typeof oldRender==='function')window.render=function(...args){const result=oldRender.apply(this,args);renderOutsideCycle();return result;};
 setTimeout(renderOutsideCycle,0);
 // Re-render após login e sincronização, sem interferir na renderização das demais abas.
 const nav=document.querySelector('nav button[data-page="outside-cycle"]');nav?.addEventListener('click',renderOutsideCycle);
})();
</script>


<script id="welcome-screen-script">
(function(){
  const screen=document.getElementById('welcomeScreen');
  const access=document.getElementById('welcomeAccess');
  if(!screen||!access)return;

  // Acesso permanece válido por 5 horas, mesmo após atualizar ou fechar o navegador.
  const SESSION_KEY='tencel_welcome_access_expires_at';
  const FIVE_HOURS=5*60*60*1000;
  let expiryTimer=null;
  let countdownInterval=null;
  const timerBadge=document.createElement('div');
  timerBadge.id='tencelSessionTimer';
  timerBadge.setAttribute('role','timer');
  timerBadge.setAttribute('aria-live','off');
  timerBadge.innerHTML='<span class="timer-dot" aria-hidden="true"></span><span class="timer-label">Sessão expira em</span><strong id="tencelSessionCountdown">05:00:00</strong><button type="button" id="tencelEndSession">Encerrar sessão</button>';
  document.body.appendChild(timerBadge);
  const countdownLabel=timerBadge.querySelector('#tencelSessionCountdown');

  function updateCountdown(expiresAt){
    const remaining=Math.max(0,expiresAt-Date.now());
    const totalSeconds=Math.ceil(remaining/1000);
    const hours=String(Math.floor(totalSeconds/3600)).padStart(2,'0');
    const minutes=String(Math.floor((totalSeconds%3600)/60)).padStart(2,'0');
    const seconds=String(totalSeconds%60).padStart(2,'0');
    countdownLabel.textContent=hours+':'+minutes+':'+seconds;
    if(remaining<=0)expireAndRestart();
  }

  function startCountdown(expiresAt){
    if(countdownInterval)clearInterval(countdownInterval);
    timerBadge.style.display='flex';
    updateCountdown(expiresAt);
    countdownInterval=setInterval(()=>updateCountdown(expiresAt),1000);
  }

  function stopCountdown(){
    if(countdownInterval)clearInterval(countdownInterval);
    countdownInterval=null;
    timerBadge.style.display='none';
  }

  function showSystem(expiresAt){
    document.body.classList.add('system-entered');
    screen.style.display='none';
    if(expiresAt)startCountdown(expiresAt);
  }

  function showWelcome(){
    stopCountdown();
    document.body.classList.remove('system-entered');
    screen.style.display='flex';
  }

  function expireAndRestart(){
    try{localStorage.removeItem(SESSION_KEY);}catch(error){}
    // Reinicia a aplicação; ao carregar novamente, a tela de entrada será exibida.
    window.location.reload();
  }

  async function endSession(){
    if(expiryTimer)clearTimeout(expiryTimer);
    expiryTimer=null;
    stopCountdown();
    try{localStorage.removeItem(SESSION_KEY);}catch(error){}
    // Se houver administrador autenticado, encerra também a sessão do Supabase.
    if(window.__tencelIsAdmin && typeof window.__tencelLogoutAdmin==='function'){
      try{
        await window.__tencelLogoutAdmin();
      }catch(error){
        alert('Não foi possível sair da conta administradora: '+(error?.message||error));
        return;
      }
    }
    showWelcome();
  }

  function scheduleExpiry(expiresAt){
    if(expiryTimer)clearTimeout(expiryTimer);
    const remaining=expiresAt-Date.now();
    if(remaining<=0){expireAndRestart();return;}
    expiryTimer=setTimeout(expireAndRestart,remaining);
  }

  function restoreAccess(){
    let expiresAt=0;
    try{expiresAt=Number(localStorage.getItem(SESSION_KEY)||0);}catch(error){}
    if(expiresAt>Date.now()){
      showSystem(expiresAt);
      scheduleExpiry(expiresAt);
      return;
    }
    try{localStorage.removeItem(SESSION_KEY);}catch(error){}
    showWelcome();
  }

  access.addEventListener('click',function(){
    const expiresAt=Date.now()+FIVE_HOURS;
    try{localStorage.setItem(SESSION_KEY,String(expiresAt));}catch(error){}
    showSystem(expiresAt);
    scheduleExpiry(expiresAt);
    window.scrollTo({top:0,behavior:'instant'});
  });

  timerBadge.querySelector('#tencelEndSession').addEventListener('click',function(event){
    event.preventDefault();
    if(window.confirm('Deseja realmente encerrar esta sessão?'))endSession();
  });

  // Também verifica o prazo ao voltar para a aba ou restaurar uma página suspensa.
  window.addEventListener('pageshow',function(){
    let expiresAt=0;
    try{expiresAt=Number(localStorage.getItem(SESSION_KEY)||0);}catch(error){}
    if(expiresAt&&expiresAt<=Date.now())expireAndRestart();
  });
  document.addEventListener('visibilitychange',function(){
    if(document.visibilityState==='visible'){
      let expiresAt=0;
      try{expiresAt=Number(localStorage.getItem(SESSION_KEY)||0);}catch(error){}
      if(expiresAt&&expiresAt<=Date.now())expireAndRestart();
    }
  });

  restoreAccess();
})();
</script>

</body></html>






































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































































