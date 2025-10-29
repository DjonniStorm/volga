(function(){
function t(s){return (s||"").toString().trim();}
function n(v){var s=t(v); if(!s) return NaN; s=s.replace(/[^0-9.-]/g,""); return s===""?NaN:Number(s);}
function dToDDMMYYYY(d){ if(!d) return ""; var m=d.match(/(\d{2})-(\d{2})-(\d{4})/); return m?m+"."+m+"."+m:""; }​
function p(s){var t=(t(s)||""); t=t.replace(/\s+/g," "); if(!t) return ""; return t.charAt(0).toUpperCase()+t.slice(1).toLowerCase();}
function rCSV(p,del=";",head=true,enc="utf-8"){ throw new Error("rCSV не реализована в данном шаблоне"); }

function cleanSales(rows){
return rows.map(r=>({order_id:t(r["ID заказа"]), date:dToDDMMYYYY(r["Дата"]), product:t(r["Продукт"]), quantity:n(r["Количество"]), type:p(r["Тип покупки"]), payment:p(r["Способ оплаты"])})).filter(r=>r.order_id&&r.date);
}
function cleanManagers(rows){
return rows.map(r=>({order_id:t(r["ID заказа"]), manager:p(r["Менеджер"]), city:p(r["Город"])})).filter(r=>r.order_id&&r.manager);
}
function cleanPrices(rows){
return rows.map(r=>({product:p(r["Продукт"]), price:n(r["Цена"])})).filter(r=>r.product&&!isNaN(r.price));
}
function priceDict(rows){
var m=new Map(); rows.forEach(x=>m.set(x.product,x.price)); return m;
}
function enrich(sales,managers,dict){
return sales.map(s=>{
var m=managers.find(x=>x.order_id===s.order_id)||{manager:"Неизвестно",city:""};
var pr=dict.get(s.product) ?? 0;
var amt=(isNaN(s.quantity)?0:s.quantity)*pr;
return {order_id:s.order_id,date:s.date,manager:m.manager,city:m.city,product:s.product,quantity:isNaN(s.quantity)?0:s.quantity,amount:amt};
});
}
function runETL(){
var s0=rCSV("База_Аналитика продаж.csv",";",true,"utf-8");
var m0=rCSV("Менеджеры.csv",";",true,"utf-8");
var p0=rCSV("Цена_справочник.csv",";",true,"utf-8");
var s=cleanSales(s0), m=cleanManagers(m0), pr=cleanPrices(p0);
var dict=priceDict(pr);
var sales=enrich(s,m,dict);
Api.Worksheet.setSheetData("Продажи",sales);
Api.Worksheet.setSheetData("Товары",pr);
Api.Worksheet.setSheetData("Менеджеры",m);
return {sales,pr,m};
}

function fmtMoney(v){
if(isNaN(v)) return "0";
return v.toLocaleString(undefined,{style:"currency",currency:"RUB",minimumFractionDigits:2});
}
function agg(s){
var totalRev=s.reduce((a,x)=>a+x.amount,0);
var totalUnits=s.reduce((a,x)=>a+x.quantity,0);
var orders=[...new Set(s.map(x=>x.order_id))].length;
var avgCheck=orders>0? totalRev/orders:0;
var activeManagers=new Set(s.map(x=>x.manager)).size;
return {totalRev,totalUnits,avgCheck,activeManagers,orders};
}
function monthLabel(d){ return d.substring(3,5)+"."+d.substring(6,10); }
function byMonth(s){
var map=new Map(); s.forEach(r=>{ var k=monthLabel(r.date); map.set(k,(map.get(k)||0)+r.amount); });
return Array.from(map.entries()).sort((a,b)=>a.localeCompare(b));
}
function productShare(s){
var m=new Map(); s.forEach(r=>m.set(r.product,(m.get(r.product)||0)+r.amount));
return Array.from(m.entries()).map(([name,value])=>({name,value}));
}
function topManagers(s){
var m=new Map(); s.forEach(r=>m.set(r.manager,(m.get(r.manager)||0)+r.amount));
return Array.from(m.entries()).sort((a,b)=>b-a).slice(0,3);​
}

// Заглушки для Api.* — заменить на реальные вызовы
Api = Api || {};
Api.Worksheet = Api.Worksheet || { setSheetData:function(n,d){} , getSheetData:function(n){return [];} };
Api.Render = Api.Render || {};
Api.Chart = Api.Chart || {
createCard:function(){},
createChart:function(){},
};
Api.Table = Api.Table || { create:function(n,cols,data){ } };
Api.UI = Api.UI || {
createButton:function(l,cb){},
createDropdown:function(n,opts){},
showMessage:function(m){},
showInfo:function(m){},
showError:function(m){}
};

// Панель управления
Api.UI.createButton("Загрузить данные", function(){ try{ runETL(); Api.UI.showMessage("Данные загружены"); } catch(e){ Api.UI.showError(e.message); } });
Api.UI.createButton("Построить отчет", function(){ var s=Api.Worksheet.getSheetData("Продажи")||[]; renderDashboard(s); });
Api.UI.createButton("Сбросить фильтры", function(){ /* сброс */ Api.UI.showInfo("Фильтры сброшены"); });
Api.UI.createButton("Обновить", function(){ var s=Api.Worksheet.getSheetData("Продажи")||[]; renderDashboard(s); });

function renderDashboard(sales){
var ag=agg(sales);
Api.Chart.createCard({label:"Общая выручка",value:fmtMoney(ag.totalRev)});
Api.Chart.createCard({label:"Количество проданных единиц",value:""+ag.totalUnits});
Api.Chart.createCard({label:"Средний чек",value:fmtMoney(ag.avgCheck)});
Api.Chart.createCard({label:"Активные менеджеры",value:""+ag.activeManagers});
Api.Chart.createChart("line", byMonth(sales).map(([k,v])=>({label:k,value:v})), {title:"Динамика продаж по месяцам"});
Api.Chart.createChart("pie", productShare(sales), {title:"Структура продаж по товарам"});
Api.Chart.createChart("bar", topManagers(sales).map(([name,value])=>({name,value})), {title:"Топ-3 менеджеров по продажам"});
Api.Table.create("Детализированные продажи", ["Дата","Менеджер","Товар","Кол-во","Сумма"], sales);
Api.UI.createDropdown("Менеджер", ["Все"].concat([...new Set(sales.map(x=>x.manager))]));
Api.UI.createDropdown("Период", ["Все"].concat([...new Set(sales.map(x=>x.date.substring(3,5)+"."+x.date.substring(6,10))])));
}

// Инициализация
(function init(){
// Начальная загрузка и построение можно вызывать по кнопкам
})();
})();
