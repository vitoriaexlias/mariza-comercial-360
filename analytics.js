// Commercial indicators use the loaded invoice history and explicitly imported inputs.
let analysisModule="overview", analysisConfig={financial:{},policy:{},goals:{}}, analysisPage=0, analysisRows=[], analysisHeaders=[], analysisGroup="customer", abcGroup="customer", analysisTable="", analysisCatalog=[], analysisCompany="Mariza", analysisReady=false, discountDetail=false;
let analysisAll=[], analysisPending=[], analysisClients=[],analysisLoadedScope=null,analysisLoading=false;
let clientStatus="",clientSort="days",latestInvoiceDate="",clientDetails=new Map();
let teamGroup="seller",teamStatus="",teamSort="sales",teamFocus="";
let sd2Data={periods:[],matched:{}},sd2Company="Mariza",sd2Notice="",sd2Importing=false;
const labelFor={customer:"Cliente",seller:"Vendedor",product:"Produto",category:"Categoria",supervisor_master:"Supervisor",manager_master:"Gerente",table:"Tabela do pedido"};
const finFields=["receita_liquida","cmv","frete","comissao","outras_despesas"];
const identityFields=["id","branch","order","invoice","date","sku","customer"];
const finKey=r=>identityFields.map(k=>String(r[k]||"").trim()).join("|");
const sum=(rows,key)=>rows.reduce((a,r)=>a+(Number(r[key])||0),0);
const ratio=(n,d)=>d>0?100*n/d:null;
const pct=v=>v==null?"—":Number(v).toLocaleString("pt-BR",{maximumFractionDigits:0})+"%";
const cash=v=>v==null?"—":money(v);
const optionList=(values,current)=>values.map(([v,l])=>'<option value="'+esc(v)+'" '+(v===current?"selected":"")+'>'+esc(l)+'</option>').join("");
const groupOptions=()=>optionList(Object.entries(labelFor),analysisGroup);
const dayDiff=(a,b)=>Math.floor((Date.parse(a)-Date.parse(b))/86400000);
const getA=id=>$(id).value;
function analysisFilter(r,dates=true,product=true){
 const isPending=r.type==="Pendente",scope=isPending?((["PR","SC","RS","SP","RJ","MG","ES"].includes(r.uf))?"Sul/Sudeste":"Outra região"):r.scope;
 return (!dates||((!getA("a-from")||r.date>=getA("a-from"))&&(!getA("a-to")||r.date<=getA("a-to"))))&&(!getA("a-scope")||scope===getA("a-scope"))&&(!getA("a-branch")||r.branch===getA("a-branch"))&&includes(r.customer,getA("a-client"))&&includes(r.seller,getA("a-seller"))&&includes(r.supervisor_master,getA("a-supervisor"))&&includes(r.manager_master,getA("a-manager"))&&(!product||((!getA("a-category")||r.category===getA("a-category"))&&includes(r.product+" "+r.sku,getA("a-product"))));
}
function groupRows(rows,key){const map=new Map();for(const r of rows){const v=r[key]||"A conferir";if(!map.has(v))map.set(v,[]);map.get(v).push(r)}return map}
function aCard(label,value,desc){return '<div class="card"><span>'+esc(label)+'</span><strong>'+esc(value)+'</strong><span>'+esc(desc)+'</span></div>'}
function actionCard(label,value,desc,action,selected=false){return '<button type="button" class="card '+(selected?'selected':'')+'" data-a-action="'+esc(action)+'"><span>'+esc(label)+'</span><strong>'+esc(value)+'</strong><span>'+esc(desc)+'</span></button>'}
function selectAnalysis(module){analysisModule=module;analysisPage=0;for(const b of $("a-tabs").querySelectorAll("button"))b.classList.toggle("active",b.dataset.module===module);renderAnalysis()}
const distinct=(rows,key)=>new Set(rows.map(r=>r[key]).filter(Boolean)).size;
function growth(current,prior){return prior>0?pct(ratio(current-prior,prior)):"—"}
function renderOverview(rows){
 const from=getA("a-from"),to=getA("a-to"),oldFrom=previousDate(from),oldTo=previousDate(to);
 const eligible=analysisAll.filter(r=>r.type==="Faturado"&&analysisFilter(r,false));
 const prior=eligible.filter(r=>(!oldFrom||r.date>=oldFrom)&&(!oldTo||r.date<=oldTo));
 const events=analysisAll.filter(r=>analysisFilter(r)),bonus=events.filter(r=>r.type==="Bonificação"),loss=events.filter(r=>r.type==="Ruptura"),returns=events.filter(r=>r.type==="Devolução");
 const current=sum(rows,"amount"),previous=sum(prior,"amount");
 $("a-cards").innerHTML=aCard("Faturamento",money(current),"Ano anterior "+(prior.length?money(previous):"sem registros"))+aCard("Crescimento anual",growth(current,previous),"Mesmo intervalo do ano anterior")+aCard("Volume faturado",qty(sum(rows,"quantity")),"Unidade comercial da origem")+actionCard("Clientes com compra",qty(distinct(rows,"customer")),"Ver clientes e oportunidades","clients:active")+actionCard("Bonificações",money(sum(bonus,"amount")),"Ver ocorrências comerciais","service")+actionCard("Rupturas",money(sum(loss,"amount")),"Ver cobertura e ocorrências","service")+aCard("Devoluções",qty(returns.length),"Itens com quantidade faturada zero");
 const months=new Set([...rows.map(r=>r.date.slice(0,7)),...prior.map(r=>(Number(r.date.slice(0,4))+1)+r.date.slice(4,7))]);
 const monthly=[...months].sort().map(month=>{
  const sales=rows.filter(r=>r.date.startsWith(month)),last=prior.filter(r=>r.date.startsWith((Number(month.slice(0,4))-1)+month.slice(4))),value=sum(sales,"amount"),priorValue=sum(last,"amount");
  return {month,value,priorValue,sales,last};
 });
 const max=Math.max(1,...monthly.flatMap(m=>[m.value,m.priorValue]));
 setControls('<h2>Evolução mensal</h2><p class="note">Clique em um mês para detalhar o intervalo faturado. Vermelho indica o período selecionado, cinza o mesmo mês do ano anterior.</p><div class="month-chart">'+monthly.map(m=>'<button class="month-row" data-a-month="'+m.month+'"><span>'+esc(m.month)+'</span><div class="month-bars"><div class="month-bar current" style="width:'+Math.max(0,m.value/max*100)+'%"></div><div class="month-bar prior" style="width:'+Math.max(0,m.priorValue/max*100)+'%"></div></div><strong>'+esc(money(m.value))+'</strong></button>').join("")+'</div>');
 $("a-controls").querySelectorAll("[data-a-month]").forEach(b=>b.onclick=()=>{const month=b.dataset.aMonth,[year,number]=month.split("-").map(Number),start=month+"-01",end=month+"-"+new Date(year,number,0).getDate();$("a-from").value=from&&from>start?from:start;$("a-to").value=to&&to<end?to:end;$("a-period").value="";analysisPage=0;renderAnalysis()});
 aTable(["Mês","Faturamento","Ano anterior","Crescimento","Qtd. faturada","Clientes","Vendedores"],monthly.map(m=>[m.month,money(m.value),m.last.length?money(m.priorValue):"—",growth(m.value,m.priorValue),qty(sum(m.sales,"quantity")),qty(distinct(m.sales,"customer")),qty(distinct(m.sales,"seller"))]),"Resultados por mês","Comparação pelo mesmo intervalo de dias do ano anterior. Bonificações e rupturas aparecem nos cartões como indicadores próprios.");
}
function renderTeam(rows){
 const from=getA("a-from"),to=getA("a-to"),oldFrom=previousDate(from),oldTo=previousDate(to),productSelected=Boolean(getA("a-category")||getA("a-product"));
 const scopeInvoices=analysisAll.filter(r=>r.type==="Faturado"&&analysisFilter(r,false,false));
 const currentFull=scopeInvoices.filter(r=>(!from||r.date>=from)&&(!to||r.date<=to));
 const previousFull=scopeInvoices.filter(r=>(!oldFrom||r.date>=oldFrom)&&(!oldTo||r.date<=oldTo));
 const previous=previousFull.filter(r=>analysisFilter(r,false,true));
 const events=analysisAll.filter(r=>(r.type==="Bonificação"||r.type==="Ruptura")&&analysisFilter(r));
 const currentMap=groupRows(rows,teamGroup),previousMap=groupRows(previous,teamGroup),fullMap=groupRows(currentFull,teamGroup),oldFullMap=groupRows(previousFull,teamGroup),eventMap=groupRows(events,teamGroup);
 const names=new Set([...fullMap.keys(),...oldFullMap.keys(),...currentMap.keys(),...previousMap.keys()]);
 const list=[...names].map(name=>{
  const now=currentMap.get(name)||[],old=previousMap.get(name)||[],full=fullMap.get(name)||[],history=eventMap.get(name)||[],positive=now.filter(r=>r.amount>0),activeFull=full.some(r=>r.amount>0);
  const sales=sum(now,"amount"),past=sum(old,"amount"),invoices=new Set(positive.filter(r=>r.invoice).map(r=>[r.branch,r.invoice,r.date,r.customer].join("|"))).size;
  const status=positive.length?"worked":activeFull&&productSelected?"mix":"inactive";
  return {name,sales,past,growth:past>0?ratio(sales-past,past):null,variation:sales-past,customers:distinct(positive,"customer"),priorCustomers:distinct(old.filter(r=>r.amount>0),"customer"),invoices,avgTicket:invoices?sales/invoices:null,sku:distinct(positive,"sku"),categories:distinct(positive,"category"),weight:sum(now,"weight"),bonus:sum(history.filter(r=>r.type==="Bonificação"),"amount"),rupture:sum(history.filter(r=>r.type==="Ruptura"),"amount"),status};
 });
 const matchStatus=r=>!teamStatus||r.status===teamStatus;
 if(teamFocus&&!list.some(r=>r.name===teamFocus&&matchStatus(r)))teamFocus="";
 const focused=list.filter(r=>matchStatus(r)&&(!teamFocus||r.name===teamFocus));
 const groupLabel=labelFor[teamGroup],people=groupLabel.toLowerCase(),total=sum(list,"sales"),past=sum(list,"past");
 $("a-cards").innerHTML=aCard("Faturamento",money(total),"Ano anterior "+money(past))+aCard("Variação no período",growth(total,past),"Mesmo intervalo de dias")+aCard("Clientes compradores",qty(distinct(rows.filter(r=>r.amount>0),"customer")),"No recorte selecionado")+actionCard("Com venda",qty(list.filter(r=>r.status==="worked").length),"Venderam no recorte","team:worked",teamStatus==="worked")+(productSelected?actionCard("Sem venda do mix",qty(list.filter(r=>r.status==="mix").length),"Venderam outros produtos","team:mix",teamStatus==="mix"):"")+actionCard("Sem venda no período",qty(list.filter(r=>r.status==="inactive").length),"Equipe do histórico comparável","team:inactive",teamStatus==="inactive");
 const ranking=list.filter(r=>matchStatus(r)&&r.sales>0).sort((a,b)=>b.sales-a.sales).slice(0,10),max=Math.max(1,...ranking.map(r=>r.sales));
 const grouping=[["seller","Vendedor"],["supervisor_master","Supervisor"],["manager_master","Gerente"]],sorts=[["sales","Maior faturamento"],["growth","Maior crescimento"],["loss","Maior queda em R$"],["customers","Clientes compradores"],["sku","SKUs vendidos"]];
 setControls('<div class="toolbar"><div class="field"><label>Agrupar por</label><select id="a-team-group">'+optionList(grouping,teamGroup)+'</select></div><div class="field"><label>Classificar por</label><select id="a-team-sort">'+optionList(sorts,teamSort)+'</select></div></div><div class="team-chart-heading"><h2>Ranking de '+esc(people.toLowerCase())+'</h2>'+(teamFocus?'<button id="a-team-clear-focus">Mostrar toda a equipe</button>':"")+'</div><div class="team-ranking">'+(ranking.length?ranking.map(r=>'<button class="team-rank-row '+(teamFocus===r.name?'active':'')+'" data-team-target="'+esc(r.name)+'" aria-pressed="'+(teamFocus===r.name)+'"><span class="team-rank-name" title="'+esc(r.name)+'">'+esc(r.name)+'</span><span class="team-rank-track"><span class="team-rank-fill" style="width:'+100*r.sales/max+'%"></span></span><strong>'+esc(money(r.sales))+'</strong></button>').join(""):'<p class="team-summary-note">Nenhum faturamento positivo no recorte.</p>')+'</div>');
 $("a-team-group").onchange=e=>{teamGroup=e.target.value;teamStatus="";teamFocus="";analysisPage=0;renderAnalysis()};$("a-team-sort").onchange=e=>{teamSort=e.target.value;analysisPage=0;renderAnalysis()};
 $("a-controls").querySelectorAll("[data-team-target]").forEach(b=>b.onclick=()=>{teamFocus=teamFocus===b.dataset.teamTarget?"":b.dataset.teamTarget;analysisPage=0;renderAnalysis()});const clear=$("a-team-clear-focus");if(clear)clear.onclick=()=>{teamFocus="";analysisPage=0;renderAnalysis()};
 const sortValue=r=>({sales:r.sales,growth:r.growth??-Infinity,loss:r.past-r.sales,customers:r.customers,sku:r.sku}[teamSort]);focused.sort((a,b)=>sortValue(b)-sortValue(a)||b.sales-a.sales||a.name.localeCompare(b.name));
 const statusLabels={worked:"Com venda no recorte",mix:"Sem venda do mix selecionado",inactive:"Sem venda no período"};
 aTable([groupLabel,"Situação","Faturamento","Ano anterior","Variação R$","Crescimento","Clientes compradores","Clientes ano anterior","NFs","Ticket médio","SKUs vendidos","Categorias","Peso faturado","Bonificações","Rupturas"],focused.map(r=>[r.name,statusLabels[r.status],money(r.sales),r.past>0?money(r.past):"—",money(r.variation),pct(r.growth),qty(r.customers),qty(r.priorCustomers),qty(r.invoices),cash(r.avgTicket),qty(r.sku),qty(r.categories),qty(r.weight),money(r.bonus),money(r.rupture)]),"Desempenho por "+people,"O universo inclui os responsáveis com faturamento no período atual ou no mesmo período anterior, inclusive aqueles que venderam outros produtos. Quando uma categoria ou SKU é selecionado, quem não trabalhou esse mix continua na lista. A quantidade de clientes compradores é apurada pelo histórico; a taxa de positivação da carteira depende do cadastro completo de clientes. Bonificações e rupturas refletem os respectivos espelhos importados.");
}
function aTable(headers,rows,title,note){analysisHeaders=headers;analysisRows=rows; $("a-title").textContent=title;$("a-note").textContent=note;renderAnalysisPage()}
function renderAnalysisPage(){const total=analysisRows.length,max=Math.max(0,Math.ceil(total/100)-1);analysisPage=Math.min(analysisPage,max);const start=analysisPage*100;$("a-head").innerHTML='<tr>'+analysisHeaders.map(h=>'<th>'+esc(h)+'</th>').join("")+'</tr>';$("a-rows").innerHTML=analysisRows.slice(start,start+100).map(r=>'<tr>'+r.map((c,i)=>'<td>'+(analysisModule==="clients"&&i===0?'<button class="client-detail" data-client="'+esc(c)+'">'+esc(c)+'</button>':esc(c))+'</td>').join("")+'</tr>').join("")||'<tr><td class="empty" colspan="'+analysisHeaders.length+'">Nenhum registro para os filtros selecionados.</td></tr>';$("a-count").textContent=total.toLocaleString("pt-BR")+" registros · "+(total?start+1:0)+"–"+Math.min(start+100,total);$("a-prev").disabled=analysisPage===0;$("a-next").disabled=analysisPage>=max}
function downloadCsv(headers,rows,filename){const cell=v=>'"'+String(v??"").replace(/"/g,'""')+'"',a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\uFEFF"+headers.map(cell).join(";")+"\n"+rows.map(r=>r.map(cell).join(";")).join("\n")],{type:"text/csv;charset=utf-8"}));a.download=filename;a.click();URL.revokeObjectURL(a.href)}
async function saveAnalysis(data){analysisConfig=await api("/api/analytics",data);renderAnalysis();return analysisConfig}
function controlGroup(){return '<div class="field"><label>Agrupar por</label><select id="a-group">'+groupOptions()+'</select></div>'}
function setControls(html){$("a-controls").innerHTML=html;const g=$("a-group");if(g)g.onchange=()=>{analysisGroup=g.value;analysisPage=0;renderAnalysis()}}
function financialTotals(rows){
 const valid=rows.map(r=>analysisConfig.financial[finKey(r)]).filter(Boolean);
 const contribution=valid.filter(r=>finFields.every(k=>r[k]!=null));
 const net=sum(valid,"receita_liquida"), cmv=sum(valid,"cmv"),gross=net-cmv, netContribution=sum(contribution,"receita_liquida");
 return {count:valid.length,full:contribution.length,net,cmv,gross,margin:valid.length?ratio(gross,net):null,contribution:contribution.length?netContribution-sum(contribution,"cmv")-sum(contribution,"frete")-sum(contribution,"comissao")-sum(contribution,"outras_despesas"):null,netContribution};
}
function renderMargin(rows){
 const t=financialTotals(rows);
 $("a-cards").innerHTML=aCard("Faturamento",money(sum(rows,"amount")),rows.length+" linhas")+aCard("Cobertura financeira",t.count+" / "+rows.length,"Linhas com receita líquida e CMV")+aCard("Margem bruta",t.count?pct(t.margin):"—",t.count?cash(t.gross)+" nos itens cobertos":"Aguardando custos do Protheus")+aCard("Margem de contribuição",t.full?pct(ratio(t.contribution,t.netContribution)):"—",t.full+" linhas com todos os gastos");
 setControls('<div class="toolbar">'+controlGroup()+'<div class="field"><label>Empresa do arquivo SD2</label><select id="a-sd2-company">'+optionList([["Mariza","Mariza"],["Fruta Sul","Fruta Sul"]],sd2Company)+'</select></div><button class="primary" id="a-sd2-import" '+(sd2Importing?'disabled':'')+'>Importar SD2 mensal</button><input type="file" id="a-sd2-file" accept=".csv" multiple class="hidden"><button id="a-fin-template">Baixar modelo financeiro</button><button id="a-fin-import">Importar modelo financeiro</button><input type="file" id="a-fin-file" accept=".csv" class="hidden"></div><p id="a-sd2-status" role="status">'+esc(sd2Notice)+'</p><details class="panel"><summary>SD2 por mês e filial · '+sd2Data.periods.reduce((s,r)=>s+r.count,0).toLocaleString("pt-BR")+' itens únicos</summary><div class="table"><table><thead><tr><th>Empresa</th><th>Filial</th><th>Mês</th><th>Itens SD2</th></tr></thead><tbody>'+sd2Data.periods.map(r=>'<tr>'+[r.company,r.branch,r.month,qty(r.count)].map(v=>'<td>'+esc(v)+'</td>').join("")+'</tr>').join("")+'</tbody></table></div></details><p class="note">Selecione a empresa e importe o CSV original do Protheus (ponto e vírgula). Arquivos repetidos atualizam a mesma chave fiscal. O CMV e os impostos aparecem nos itens conciliados ao. A margem bruta e a contribuição utilizam o modelo financeiro com receita líquida e despesas efetivamente apuradas.</p>');
 $("a-sd2-company").onchange=e=>sd2Company=e.target.value;
 $("a-sd2-import").onclick=()=>$("a-sd2-file").click();
 $("a-sd2-file").onchange=async e=>{
  const files=[...e.target.files],company=sd2Company;if(!files.length)return;
  sd2Importing=true;const messages=[];
  try{for(const file of files){
   sd2Notice="Importando "+file.name+"…";renderAnalysis();
   if(file.size>100*1024*1024)throw Error("Arquivo maior que 100 MB.");
   const bytes=new Uint8Array(await file.arrayBuffer());let binary="";
   for(let i=0;i<bytes.length;i+=16384)binary+=String.fromCharCode(...bytes.subarray(i,i+16384));
   sd2Data=await api("/api/sd2",{company,content:btoa(binary)});
   const c=sd2Data.counts;messages.push(file.name+" — "+qty(c.new)+" novos, "+qty(c.updated)+" atualizados, "+qty(c.unchanged)+" já importados");
  }}catch(err){messages.push("Erro: "+err.message)}finally{sd2Notice=messages.join(" | ");sd2Importing=false;renderAnalysis()}
 };
 $("a-fin-template").onclick=()=>downloadCsv([...identityFields,...finFields],rows.map(r=>[...identityFields.map(k=>r[k]),...finFields.map(k=>analysisConfig.financial[finKey(r)]?.[k]??"")]),"mariza-custos-protheus.csv");
 $("a-fin-import").onclick=()=>$("a-fin-file").click();
 $("a-fin-file").onchange=async e=>{try{await saveAnalysis({action:"financial",csv:await e.target.files[0].text()})}catch(err){alert(err.message)}};
 const result=[...groupRows(rows,analysisGroup)].map(([key,items])=>{const a=financialTotals(items),sd=items.map(r=>sd2Data.matched[finKey(r)]).filter(Boolean);return [key,cash(sum(items,"amount")),sd.length+" / "+items.length,sd.length?cash(sum(sd,"cmv")):"—",sd.length?cash(sum(sd,"icms")):"—",sd.length?cash(sum(sd,"pis")):"—",sd.length?cash(sum(sd,"cofins")):"—",a.count+" / "+items.length,a.count?cash(a.net):"—",a.count?cash(a.cmv):"—",a.count?cash(a.gross):"—",pct(a.margin),cash(a.contribution),pct(a.full?ratio(a.contribution,a.netContribution):null)]});
 aTable([labelFor[analysisGroup],"Faturamento","Linhas SD2 conciliadas","CMV SD2","ICMS SD2","PIS SD2","COFINS SD2","Linhas financeiras","Receita líquida","CMV","Lucro bruto","Margem bruta","Contribuição","Margem contrib."],result,"Rentabilidade por "+labelFor[analysisGroup].toLowerCase(),"Custos e impostos da SD2 vinculados por chave fiscal e quantidade. Margens calculadas nas linhas com receita líquida conferida.");
}
function renderDiscount(rows){
 const valid=rows.filter(r=>r.discount!=null&&Math.abs(r.discount)<=1),p=analysisConfig.policy||{},limit=r=>p[r.category]??p[""],violations=valid.filter(r=>limit(r)!=null&&r.discount*100>limit(r)+1e-8);
 const eligible=valid.filter(r=>r.discount<1&&r.amount>0),base=eligible.reduce((s,r)=>s+r.amount/(1-r.discount),0),net=sum(eligible,"amount");
 $("a-cards").innerHTML=aCard("Desconto ponderado",pct(ratio(base-net,base)),"Sobre referência estimada dos itens elegíveis")+aCard("Desconto estimado",money(base-net),"Preço de referência menos valor faturado")+aCard("Acima da política",violations.length,valid.filter(r=>limit(r)!=null).length+" linhas com limite definido")+aCard("Sem limite",valid.filter(r=>limit(r)==null).length,"Linhas aguardando política");
 const cats=[...new Set(analysisAll.map(r=>r.category).filter(Boolean))].sort();
 const tables=[...new Set(analysisCatalog.filter(r=>r.company===analysisCompany).map(r=>r.table))].sort();
 setControls('<div class="toolbar">'+controlGroup()+'<div class="field"><label>Regra por categoria</label><select id="a-policy-category">'+optionList([["","Regra geral"],...cats.map(c=>[c,c])],"")+'</select></div><div class="field"><label>Desconto máximo (%)</label><input id="a-policy-limit" type="number" min="0" max="100" step="0.01" value="'+esc(p[""]??"")+'"></div><button id="a-save-policy" class="primary">Salvar regra</button><div class="field"><label>Empresa (tabela atual)</label><select id="a-table-company">'+optionList([["Mariza","Mariza"],["Frutasul","Frutasul"]],analysisCompany)+'</select></div><div class="field"><label>Tabela atual para comparação</label><select id="a-price-table">'+optionList([["","Não comparar"],...tables.map(t=>[t,t])],analysisTable)+'</select></div></div><p class="note">Limites configuráveis aplicados à análise histórica. A comparação de tabela usa a lista vigente, sem presumir que era a tabela do pedido.</p>');
 $("a-policy-category").onchange=()=>{$("a-policy-limit").value=p[$("a-policy-category").value]??""};
 $("a-save-policy").onclick=async()=>{try{await saveAnalysis({action:"policy",category:$("a-policy-category").value,limit:$("a-policy-limit").value})}catch(e){alert(e.message)}};
 $("a-table-company").onchange=e=>{analysisCompany=e.target.value;analysisTable="";renderAnalysis()};$("a-price-table").onchange=e=>{analysisTable=e.target.value;renderAnalysis()};
 const detailButton=document.createElement("button");detailButton.textContent=discountDetail?"Voltar ao resumo":"Ver pedidos acima do limite";detailButton.onclick=()=>{discountDetail=!discountDetail;analysisPage=0;renderAnalysis()};$("a-controls").append(detailButton);
 if(discountDetail){
  aTable(["Pedido","NF","Data","Cliente","Vendedor","SKU / produto","Tabela do pedido","Desconto aplicado","Limite","Excesso (p.p.)","Valor registrado"],violations.map(r=>[r.order,r.invoice,r.date,r.customer,r.seller,r.product,r.table||"—",pct(r.discount*100),pct(limit(r)),qty(r.discount*100-limit(r)),money(r.amount)]),"Itens acima do limite de desconto","Regra da categoria prevalece sobre a regra geral. A aplicação da política ao histórico é indicativa, sem modificar pedidos do ERP.");
  return;
 }
 const comparisons=new Map();for(const r of analysisCatalog.filter(r=>r.company===analysisCompany&&r.table===analysisTable&&r.active==="ATIVO")){if(!comparisons.has(r.sku))comparisons.set(r.sku,[]);comparisons.get(r.sku).push(r)}
 const result=[...groupRows(rows,analysisGroup)].map(([key,items])=>{const good=items.filter(r=>r.discount!=null&&Math.abs(r.discount)<=1&&r.discount<1&&r.amount>0);const b=good.reduce((s,r)=>s+r.amount/(1-r.discount),0),n=sum(good,"amount");const matched=items.filter(r=>analysisTable&&r.quantity>0&&comparisons.get(r.sku)?.length===1);const difference=matched.reduce((s,r)=>s+r.amount-comparisons.get(r.sku)[0].price*r.quantity,0);return [key,money(sum(items,"amount")),pct(ratio(b-n,b)),money(b-n),items.filter(r=>r.discount!=null&&Math.abs(r.discount)<=1&&limit(r)!=null&&r.discount*100>limit(r)+1e-8).length,items.filter(r=>r.discount==null||Math.abs(r.discount)>1).length,matched.length,matched.length?money(difference):"—"]});
 aTable([labelFor[analysisGroup],"Faturamento","Desconto ponderado","Desconto estimado","Acima do limite","Desconto não validado","Itens com tabela","Diferença vs tabela atual*"],result,"Política e preço praticado","* Simulação com quantidade da origem e preço atual de SKU único na tabela selecionada; confirme a unidade comercial antes de usar na negociação.");
}
function collectClientOpportunities(previewLimit=Infinity){
 const from=getA("a-from"),until=getA("a-to"),priorFrom=previousDate(from),priorTo=previousDate(until);
 const scoped=analysisAll.filter(r=>r.type==="Faturado"&&r.amount>0&&r.date&&(!until||r.date<=until)&&(!getA("a-scope")||r.scope===getA("a-scope"))&&(!getA("a-branch")||r.branch===getA("a-branch"))&&r.customer);
 const inPeriod=r=>(!from||r.date>=from)&&(!until||r.date<=until);
 const productMatch=r=>(!getA("a-category")||r.category===getA("a-category"))&&includes(r.product+" "+r.sku,getA("a-product"));
 const activeSkus=new Set(analysisCatalog.filter(r=>normalize(r.active)==="ativo").map(r=>String(r.sku)));
 const peersByUF=new Map(),regionalPeers=new Map();
 function addPeer(map,r){
  if(!r.sku||!activeSkus.has(String(r.sku)))return;
  if(!map.has(r.sku))map.set(r.sku,{sku:r.sku,product:r.product,category:r.category||"A conferir",customers:new Set(),sales:0});
  const item=map.get(r.sku);item.customers.add(r.customer);item.sales+=r.amount;
 }
 for(const r of scoped.filter(inPeriod)){
  addPeer(regionalPeers,r);
  if(r.uf){if(!peersByUF.has(r.uf))peersByUF.set(r.uf,new Map());addPeer(peersByUF.get(r.uf),r)}
 }
 const result=[];
 for(const [customer,history] of groupRows(scoped,"customer")){
  if(!customer||customer==="A conferir")continue;
  const latest=history.reduce((a,b)=>a.date>=b.date?a:b);
  if(!analysisFilter(latest,false,false))continue;
  const all=history.filter(productMatch),bought=all.filter(inPeriod),before=all.filter(r=>!from||r.date<from);
  const activity=all.length?all:history;
  const dates=[...new Set(activity.map(r=>r.date))].sort(),last=dates.at(-1),first=bought.map(r=>r.date).sort()[0],lastBefore=before.map(r=>r.date).sort().at(-1);
  const gap=first&&lastBefore?dayDiff(first,lastBefore):null;
  const state=!bought.length?"Sem compra no período":!before.length?"Primeira compra observada":gap>=90?"Recuperado (90+ dias)":"Ativo";
  const prior=all.filter(r=>r.date>=priorFrom&&r.date<=priorTo),sales=sum(bought,"amount"),previousSales=sum(prior,"amount");
  const currentMix=new Set(bought.map(r=>r.category).filter(Boolean)),oldCategories=new Set(history.map(r=>r.category).filter(Boolean)),oldSkus=new Set(history.map(r=>String(r.sku))),currentSkus=new Set(bought.map(r=>String(r.sku)));
  const recoveredProducts=[...groupRows(before,"sku")].filter(([sku])=>activeSkus.has(String(sku))&&!currentSkus.has(String(sku))).map(([sku,items])=>({sku,product:items.at(-1).product,category:items.at(-1).category||"A conferir",last:items.map(r=>r.date).sort().at(-1),sales:sum(items.filter(r=>r.date>=priorFrom&&r.date<=priorTo),"amount")})).sort((a,b)=>b.sales-a.sales||b.last.localeCompare(a.last));
  const localPeers=peersByUF.get(latest.uf),peer=localPeers?.size?localPeers:regionalPeers,peerLabel=localPeers?.size?"UF "+latest.uf:"recorte regional";
  const offers=[...peer.values()].filter(p=>!oldSkus.has(String(p.sku))&&productMatch(p)&&p.customers.size>0).map(p=>({sku:p.sku,product:p.product,category:p.category,customers:p.customers.size,sales:p.sales,reason:oldCategories.has(p.category)?"Ampliar categoria já comprada":"Nova categoria"})).sort((a,b)=>b.customers-a.customers||b.sales-a.sales);
  if(!all.length&&!offers.length)continue;
  const categories=new Map();
  for(const p of offers.filter(p=>!oldCategories.has(p.category)&&p.category!=="A conferir")){if(!categories.has(p.category))categories.set(p.category,{name:p.category,products:0,customers:0});const c=categories.get(p.category);c.products++;c.customers=Math.max(c.customers,p.customers)}
  const missing=[...categories.values()].sort((a,b)=>b.customers-a.customers||b.products-a.products);
  result.push({customer,state,last,days:until?dayDiff(until,last):0,invoices:new Set(bought.map(r=>r.branch+"|"+r.invoice+"|"+r.date)).size,sales,previousSales,loss:Math.max(0,previousSales-sales),decline:previousSales>0&&sales<previousSales,avg:dates.length>1?dayDiff(last,dates[0])/(dates.length-1):null,mix:currentMix.size,missing,offers,recoveredProducts,seller:latest.seller||"A conferir",uf:latest.uf||"—",peerLabel});
  if(offers.length||recoveredProducts.length)previewLimit--;
  if(previewLimit<=0)break;
 }
 return result;
}
function renderClients(){
 const result=collectClientOpportunities();
 clientDetails=new Map(result.map(r=>[r.customer,r]));
 const isActive=r=>r.state!=="Sem compra no período", hasMix=r=>r.offers.length>0||r.recoveredProducts.length>0;
 const statusOptions=[["","Todos"],["active","Com compra"],["inactive","Sem compra"],["decline","Queda de faturamento"],["overdue","90+ dias sem compra"],["recovered","Recuperados"],["new","Primeira compra"],["mix","Com oportunidade de mix"]];
 const statusChecks={active:isActive,inactive:r=>!isActive(r),decline:r=>r.decline,overdue:r=>r.days>=90,recovered:r=>r.state.startsWith("Recuperado"),new:r=>r.state.startsWith("Primeira"),mix:hasMix};
 const cards=[["Com compra","active","No período"],["Sem compra","inactive","Clientes do histórico"],["Queda no faturamento","decline","Mesmo período do ano anterior"],["90+ dias sem compra","overdue","Desde a última compra"],["Oportunidades de venda","mix","Produtos ativos e categorias"],["Recuperados","recovered","Após 90 dias"],["Primeira compra","new","Histórico disponível"]];
 $("a-cards").innerHTML=cards.map(([label,key,desc])=>actionCard(label,qty(result.filter(statusChecks[key]).length),desc,"client:"+key,clientStatus===key)).join("");
 setControls('<div class="toolbar"><div class="field"><label>Situação comercial</label><select id="a-client-status">'+optionList(statusOptions,clientStatus)+'</select></div><div class="field"><label>Priorizar por</label><select id="a-client-sort">'+optionList([["days","Dias sem compra"],["loss","Perda de faturamento (R$)"],["previous","Faturamento no ano anterior"],["sales","Faturamento no período"],["mix","Oportunidades de mix"]],clientSort)+'</select></div></div><p class="note">Clique no cliente para ver produtos ativos a recuperar, novos SKUs e categorias sugeridas conforme compras de outros clientes da mesma UF no período. Sem histórico anterior comparável, a variação fica em branco.</p>');
 $("a-client-status").onchange=e=>{clientStatus=e.target.value;analysisPage=0;renderAnalysis()};$("a-client-sort").onchange=e=>{clientSort=e.target.value;analysisPage=0;renderAnalysis()};
 const filtered=result.filter(statusChecks[clientStatus]||(()=>true)),sortValue=r=>({days:r.days,loss:r.loss,previous:r.previousSales,sales:r.sales,mix:r.offers.length+r.recoveredProducts.length}[clientSort]||0);
 filtered.sort((a,b)=>sortValue(b)-sortValue(a)||b.previousSales-a.previousSales);
 aTable(["Cliente","Último vendedor","UF","Situação","Última compra","Dias sem compra","NFs no período","Intervalo médio (dias)","Faturamento","Ano anterior","Variação","Perda R$","Categorias compradas","Produtos a recuperar","Novos SKUs","Categorias a explorar"],filtered.map(r=>[r.customer,r.seller,r.uf,r.state,r.last,qty(r.days),qty(r.invoices),r.avg==null?"—":qty(r.avg),money(r.sales),r.previousSales>0?money(r.previousSales):"—",growth(r.sales,r.previousSales),money(r.loss),qty(r.mix),qty(r.recoveredProducts.length),qty(r.offers.length),r.missing.slice(0,5).map(c=>c.name).join(", ")||"—"]),"Clientes e oportunidades","Comparação do mesmo intervalo do ano anterior. Clientes identificados pelo histórico de faturamento positivo; inatividade comercial não equivale a cadastro inativo no ERP.");
}
function openClientOpportunity(customer){
 const r=clientDetails.get(customer);if(!r)return;
 const table=(headers,rows)=>'<div class="table"><table><thead><tr>'+headers.map(h=>'<th>'+esc(h)+'</th>').join("")+'</tr></thead><tbody>'+rows.map(row=>'<tr>'+row.map(v=>'<td>'+esc(v)+'</td>').join("")+'</tr>').join("")+'</tbody></table></div>';
 $("client-opportunity-title").textContent=r.customer;
 $("client-opportunity-body").innerHTML='<p>'+esc(r.seller+" · "+r.uf+" · "+r.state)+'</p><div class="cards">'+aCard("Dias sem compra",qty(r.days),"Última compra "+r.last)+aCard("Faturamento",money(r.sales),"Ano anterior "+money(r.previousSales))+aCard("Variação",growth(r.sales,r.previousSales),"Perda "+money(r.loss))+'</div><h2>Produtos para recuperar ('+r.recoveredProducts.length+')</h2>'+(r.recoveredProducts.length?table(["SKU","Produto","Categoria","Última compra","Ano anterior"],r.recoveredProducts.map(p=>[p.sku,p.product,p.category,p.last,money(p.sales)])):'<p>Nenhum produto ativo identificado para recompra.</p>')+'<h2>Produtos para oferecer ('+r.offers.length+')</h2><p class="note">Ordenados pelo número de clientes compradores em '+esc(r.peerLabel)+'.</p>'+(r.offers.length?table(["SKU","Produto","Categoria","Clientes compradores","Oportunidade"],r.offers.map(p=>[p.sku,p.product,p.category,qty(p.customers),p.reason])):'<p>Nenhum novo SKU ativo identificado no recorte.</p>')+'<h2>Categorias para explorar ('+r.missing.length+')</h2>'+(r.missing.length?table(["Categoria","SKUs sugeridos"],r.missing.map(c=>[c.name,qty(c.products)])):'<p>Nenhuma nova categoria identificada.</p>');
 $("client-opportunity-dialog").showModal();
}
$("a-rows").addEventListener("click",e=>{const b=e.target.closest("[data-client]");if(b)openClientOpportunity(b.dataset.client)});
$("client-opportunity-close").onclick=()=>$("client-opportunity-dialog").close();
function renderABC(rows){
 const entries=[...groupRows(rows,abcGroup)].map(([k,v])=>[k,sum(v,"amount")]).filter(r=>r[1]>0).sort((a,b)=>b[1]-a[1]),total=entries.reduce((s,r)=>s+r[1],0);let accum=0;const counts={A:0,B:0,C:0};
 const result=entries.map(([k,v])=>{const before=ratio(accum,total)||0;const cls=before<80?"A":before<95?"B":"C";accum+=v;counts[cls]++;return[k,money(v),pct(ratio(v,total)),pct(ratio(accum,total)),cls]});
 $("a-cards").innerHTML=aCard("Faturamento positivo",money(total),entries.length+" grupos")+aCard("Classe A",counts.A,"Até atingir 80%")+aCard("Classe B",counts.B,"Até atingir 95%")+aCard("Classe C",counts.C,"Saldo restante");
 setControls('<div class="field"><label>Curva ABC por</label><select id="a-abc-group">'+optionList([["customer","Cliente"],["product","Produto"],["category","Categoria"]],abcGroup)+'</select></div>');$("a-abc-group").onchange=e=>{abcGroup=e.target.value;analysisPage=0;renderAnalysis()};
 aTable([labelFor[abcGroup],"Faturamento","Participação","Acumulado","Classe"],result,"Curva ABC","Grupos ordenados por receita positiva. A classe que cruza o corte mantém a classe do início do intervalo. Grupos com receita não positiva ficam fora da curva.");
}
function goalProgress(){
 const from=getA("a-from").slice(0,7),to=getA("a-to").slice(0,7),region=getA("a-scope");
 const goals=Object.values(analysisConfig.goals||{}).filter(g=>g.month>=from&&g.month<=to);
 const key=(month,level,target)=>JSON.stringify([month,level,target]);
 const totals=new Map(goals.map(g=>[key(g.month,g.level,g.target),{actual:0,units:0}]));
 const levels=[...new Set(goals.map(g=>g.level))],months=new Set(goals.map(g=>g.month));
 if(goals.length)for(const row of analysisAll){
  const month=row.date?.slice(0,7);
  if(row.type!=="Faturado"||!months.has(month)||(region&&row.scope!==region))continue;
  for(const level of levels){
   const actual=totals.get(key(month,level,row[level]));
   if(actual){
    actual.actual+=Number(row.amount)||0;
    actual.units+=Number(row.quantity)||0;
   }
  }
 }
 return {goals,actuals:goals.map(g=>totals.get(key(g.month,g.level,g.target)))};
}
function renderGoals(rows){
 const progress=goalProgress(),{goals,actuals}=progress;
 const result=goals.map((g,i)=>{const {actual,units}=actuals[i];return[g.month,labelFor[g.level],g.target,money(g.value),money(actual),pct(ratio(actual,g.value)),g.units==null?"—":qty(g.units),qty(units),g.units==null?"—":pct(ratio(units,g.units))]});
 $("a-cards").innerHTML=aCard("Metas cadastradas",goals.length,"Mês e responsável")+aCard("Metas alcançadas",actuals.filter((a,i)=>a.actual>=goals[i].value).length,"Receita faturada")+aCard("Faturamento selecionado",money(sum(rows,"amount")),"Sem duplicar níveis de gestão");
 setControls('<div class="toolbar"><div class="field"><label>Mês</label><input type="month" id="a-goal-month" value="'+esc(getA("a-to").slice(0,7))+'"></div><div class="field"><label>Nível</label><select id="a-goal-level">'+optionList([["seller","Vendedor"],["supervisor_master","Supervisor"],["manager_master","Gerente"]],"seller")+'</select></div><div class="field wide"><label>Responsável</label><select id="a-goal-target"></select></div><div class="field"><label>Meta R$</label><input type="number" id="a-goal-value" min="0" step=".01"></div><div class="field"><label>Meta volume (opcional)</label><input type="number" id="a-goal-units" min="0" step=".001"></div><button class="primary" id="a-goal-save">Salvar meta</button></div><p class="note">Realizado de cada meta corresponde ao mês completo disponível, à região e ao responsável selecionado; não soma metas de níveis distintos.</p>');
 const targets=()=>options("a-goal-target",[...new Set(analysisAll.filter(r=>r.type==="Faturado").map(r=>r[$("a-goal-level").value]).filter(Boolean))],"Selecione");targets();$("a-goal-level").onchange=targets;
 $("a-goal-save").onclick=async()=>{try{await saveAnalysis({action:"goal",month:$("a-goal-month").value,level:$("a-goal-level").value,target:$("a-goal-target").value,value:$("a-goal-value").value,units:$("a-goal-units").value})}catch(e){alert(e.message)}};
 aTable(["Mês","Nível","Responsável","Meta R$","Realizado R$","Atingimento","Meta volume","Volume faturado","Atingimento volume"],result,"Metas versus realizado","Metas ainda não fornecidas devem ser cadastradas no formulário. O volume soma a unidade comercial informada na origem.");
 return progress;
}
function renderService(rows){
 const pend=analysisPending.filter(r=>analysisFilter(r,false)),history=analysisAll.filter(r=>r.type!=="Transferência"&&analysisFilter(r)),loss=history.filter(r=>r.type==="Ruptura"),bonus=history.filter(r=>r.type==="Bonificação"),known=pend.filter(r=>r.shortage!=null);
 $("a-cards").innerHTML=aCard("Carteira atual",money(sum(pend,"value")),pend.length+" itens")+aCard("Itens atendidos",pct(ratio(known.filter(r=>r.shortage===0).length,known.length)),known.length+" com saldo conhecido")+aCard("Ruptura",money(sum(loss,"amount")),loss.length+" linhas no período")+aCard("Bonificação",money(sum(bonus,"amount")),bonus.length+" linhas no período");
 setControls('<div class="toolbar">'+controlGroup()+'</div><p class="note">Carteira é a posição vigente; as datas selecionadas afetam apenas o histórico de ocorrências. Atendimento é a simulação de cobertura atual por item, não o indicador de entrega no prazo.</p>');
 const groups=new Set([...history,...pend].map(r=>r[analysisGroup]||"A conferir"));const hist=groupRows(history,analysisGroup),open=groupRows(pend,analysisGroup);
 const result=[...groups].map(k=>{const p=open.get(k)||[],h=hist.get(k)||[],known=p.filter(r=>r.shortage!=null),ok=known.filter(r=>r.shortage===0);return[k,money(sum(p,"value")),p.length,ok.length,known.length-ok.length,p.length-known.length,p.filter(r=>r.transfer>0).length,money(sum(h.filter(r=>r.type==="Ruptura"),"amount")),money(sum(h.filter(r=>r.type==="Bonificação"),"amount"))]});
 aTable([labelFor[analysisGroup],"Carteira R$","Itens pendentes","Atendidos","Com falta","A conferir","Transf. sugerida (itens)","Ruptura R$","Bonificação R$"],result,"Nível de atendimento e ocorrências","Não agrega unidades de produtos diferentes. A previsão de transferências está disponível na carteira e no painel logístico.");
}
let managementPreview={key:null,history:null,catalog:null,customers:[]};
let linkedOpportunity=null;
function applyLinkedOpportunity(){
 if(!linkedOpportunity)return;
 const {category,product}=linkedOpportunity;
 linkedOpportunity=null;
 $("a-category").value=category;
 $("a-product").value=product;
 clientStatus="mix";
 selectAnalysis("clients");
}
$("c-find-opportunities").onclick=()=>{
 linkedOpportunity={category:$("c-category").value,product:$("c-product").value};
 document.querySelector('[data-tab="analytics"]').click();
 if(analysisReady&&analysisLoadedScope===getA("a-scope"))applyLinkedOpportunity();
 window.scrollTo({top:0});
};
function renderManagementVisuals(progress){
 const panel=$("management-visuals");
 panel.hidden=!["overview","clients","goals"].includes(analysisModule);
 if(panel.hidden)return;
 const key=JSON.stringify(["a-from","a-to","a-scope","a-branch","a-client","a-seller","a-supervisor","a-manager","a-category","a-product"].map(getA));
 let customers;
 if(analysisModule==="clients"){
  customers=[...clientDetails.values()];
 }else{
  if(managementPreview.key!==key||managementPreview.history!==analysisAll||managementPreview.catalog!==analysisCatalog){
   managementPreview={key,history:analysisAll,catalog:analysisCatalog,customers:collectClientOpportunities(12)};
  }
  customers=managementPreview.customers;
  clientDetails=new Map(customers.map(customer=>[customer.customer,customer]));
 }
 const cards=customers.flatMap(customer=>{
  const offer=customer.offers[0],recovery=customer.recoveredProducts[0];
  if(offer)return [{customer,item:offer,detail:offer.reason,score:offer.customers}];
  return recovery?[{customer,item:recovery,detail:"Produto para recuperar",score:0}]:[];
 }).sort((a,b)=>b.score-a.score).slice(0,3);
 $("a-opportunity-visual").innerHTML=cards.map(({customer,item,detail})=>
  '<button type="button" class="opportunity-card" data-opportunity-client="'+esc(customer.customer)+'"><strong>'+esc(item.category)+'</strong><span>'+esc(item.product)+'</span><small>'+esc(customer.customer+' · '+customer.seller)+'</small><small>'+esc(detail)+'</small></button>'
 ).join("")||'<p class="note">Nenhuma oportunidade identificada para os filtros atuais.</p>';
 const {goals,actuals}=progress||goalProgress();
 const latest=[...goals.map((goal,i)=>({goal,actual:actuals[i].actual}))].sort((a,b)=>b.goal.month.localeCompare(a.goal.month));
 $("a-goal-visual").innerHTML=latest.slice(0,5).map(({goal,actual})=>{
  const share=goal.value>0?100*actual/goal.value:0,gap=Math.max(0,goal.value-actual);
  const completion=goal.value>0?pct(ratio(actual,goal.value)):"Sem meta de faturamento";
  return '<div class="goal-visual-row"><div><strong>'+esc(goal.target)+'</strong><span>'+esc(completion)+'</span></div><div class="commercial-rank-track" aria-hidden="true"><span style="--bar:'+Math.min(100,Math.max(0,share))+'%"></span></div><small>'+esc(goal.month+' · '+money(actual)+' de '+money(goal.value)+(gap?' · faltam '+money(gap):""))+'</small></div>';
 }).join("")||'<p class="note">Nenhuma meta cadastrada no período selecionado.</p>';
}
$("a-opportunity-visual").onclick=event=>{
 const card=event.target.closest("[data-opportunity-client]");
 if(card)openClientOpportunity(card.dataset.opportunityClient);
};
function renderAnalysis(){
 if(!analysisReady)return;const rows=analysisAll.filter(r=>r.type==="Faturado"&&analysisFilter(r));
 const progress=({overview:renderOverview,team:renderTeam,margin:renderMargin,discount:renderDiscount,clients:renderClients,abc:renderABC,goals:renderGoals,service:renderService}[analysisModule])(rows);
 renderManagementVisuals(progress);
}
async function loadAnalytics(){
 if(analysisLoading)return;analysisLoading=true;const requestedScope=getA("a-scope");let retry=false;
 try{
 setMetaStatus("a-status","Carregando dados…","loading");
 const [history,config,pendingData,catalog]=await Promise.all([readCommercial(requestedScope),api("/api/analytics"),api("/api/data"),document.body.classList.contains("public-view")?[]:api("/api/catalog")]);
 if(getA("a-scope")!==requestedScope){retry=true;return}analysisLoadedScope=requestedScope;analysisAll=history.rows;analysisConfig=config;analysisCatalog=catalog;analysisPending=pendingData.rows.map(r=>({...r,type:"Pendente"}));
 const dates=analysisAll.filter(r=>r.type==="Faturado"&&r.date).map(r=>r.date).sort();
 latestInvoiceDate=dates.at(-1)||"";
 if(!$("a-to").value&&latestInvoiceDate){$("a-to").value=latestInvoiceDate;$("a-from").value=latestInvoiceDate.slice(0,4)+"-01-01";$("a-period").value="year"}
 options("a-category",analysisAll.map(r=>r.category),"Todas");options("a-branch",analysisAll.map(r=>r.branch),"Todas");analysisReady=true;setMetaStatus("a-status","Faturamento disponível até "+latestInvoiceDate.split("-").reverse().join("/"));if(linkedOpportunity)applyLinkedOpportunity();else renderAnalysis();
 }catch(e){setMetaStatus("a-status",e.message,"warning","Análise a conferir")}finally{analysisLoading=false;if(retry)loadAnalytics()}
}
$("a-tabs").onclick=e=>{const b=e.target.closest("[data-module]");if(b)selectAnalysis(b.dataset.module)};
$("a-cards").onclick=e=>{const b=e.target.closest("[data-a-action]");if(!b)return;const [module,status]=b.dataset.aAction.split(":");if(module==="client"){clientStatus=clientStatus===status?"":status;analysisPage=0;renderAnalysis()}else if(module==="team"){teamStatus=teamStatus===status?"":status;teamFocus="";analysisPage=0;renderAnalysis()}else{if(module==="clients")clientStatus=status||"";selectAnalysis(module)}};
for(const id of ["a-from","a-to","a-scope","a-branch","a-client","a-seller","a-supervisor","a-manager","a-category","a-product"])$(id).oninput=()=>{if(id==="a-from"||id==="a-to")$("a-period").value="";teamFocus="";if((id==="a-category"||id==="a-product")&&!getA("a-category")&&!getA("a-product")&&teamStatus==="mix")teamStatus="";analysisPage=0;if(id==="a-scope"&&analysisLoadedScope!==getA("a-scope"))loadAnalytics();else renderAnalysis()};
$("a-period").onchange=e=>{if(!latestInvoiceDate||!e.target.value)return;const [year,month]=latestInvoiceDate.split("-").map(Number),start=e.target.value==="year"?new Date(year,0,1):new Date(year,month-(e.target.value==="quarter"?3:1),1);$("a-from").value=start.getFullYear()+"-"+String(start.getMonth()+1).padStart(2,"0")+"-01";$("a-to").value=latestInvoiceDate;analysisPage=0;renderAnalysis()};
$("a-clear").onclick=()=>{for(const id of ["a-branch","a-client","a-seller","a-supervisor","a-manager","a-category","a-product"])$(id).value="";$("a-scope").value="Sul/Sudeste";clientStatus="";teamStatus="";teamFocus="";analysisPage=0;if(analysisLoadedScope!==getA("a-scope"))loadAnalytics();else renderAnalysis()};
$("a-prev").onclick=()=>{analysisPage--;renderAnalysisPage()};$("a-next").onclick=()=>{analysisPage++;renderAnalysisPage()};$("a-export").onclick=()=>downloadCsv(analysisHeaders,analysisRows,"mariza-"+analysisModule+".csv");
