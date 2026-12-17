
import { cloudSave, syncLabel } from './cloud.js';
/* ============================================================
   Basics
   ============================================================ */
const LS_KEY = 'scz-costeo-v3';
const uid = () => Math.random().toString(36).slice(2,9) + Date.now().toString(36).slice(-3);
const num = v => { if(v===null||v===undefined) return 0; const n = parseFloat(String(v).replace(',','.')); return isFinite(n) ? n : 0; };
const has = v => v !== null && v !== undefined && v !== '';
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const clamp = (v,a,b) => Math.min(b, Math.max(a, v));
const near = (a,b) => Math.abs(a-b) < 0.0005;
const today = () => new Date().toISOString().slice(0,10);
const ZERO_W = {mat:0, fx:0, labor:0, energy:0, price:0};

const MAT_GROUPS = ['Resina','Copolímero','Masterbatch','Carga','Reciclado','PVC','Aditivo','Otro'];
const ORIGINS = {local:'Local (Bs)', import:'Imported (US$)', produced:'Produced in-house'};
const PRICE_TYPES = ['Lista','Tienda','Crédito','Mayorista','Cantidad','Cliente'];
const CAT = {
  mat:{l:'Raw materials', c:'#0f7b5a'}, labor:{l:'Labor', c:'#d08a1e'}, energy:{l:'Electricity', c:'#3b82c4'},
  dep:{l:'Machine depreciation', c:'#8b5cf6'}, maint:{l:'Machine maintenance', c:'#b45fd6'}, overhead:{l:'Overhead (gas, rent…)', c:'#e0567a'},
  mold:{l:'Mold changes', c:'#c2410c'}, other:{l:'Other part costs', c:'#64748b'}, insumos:{l:'Supplies & packaging', c:'#14a3a3'},
  fixed:{l:'Parts at typed cost', c:'#94a3a0'}
};
const CAT_KEYS = Object.keys(CAT);

/* ============================================================
   Seed data — from "Costos Productos.xlsx" + your answers
   ============================================================ */
function seed(){
  const settings = {
    fxOfficial:6.96, fxMarket:12, fxUse:'market', fxDate:today(),
    ivaPct:13, itPct:3, creditFiscal:false, sellWithFactura:false, displayCur:'BOB', csvDecimal:'dot',
    hoursPerDay:9, daysPerMonth:22, overtimeMult:2, overtimeHoursDay:2.75, machineUsePct:80,
    payroll:90000, people:22,
    elecBill:43000, elecCompanyPct:70, elecMachinesPct:90,
    scrapPct:1, scrapRecoveryPct:99, moldLarge:4000, moldSmall:1500
  };
  const OH = (name, amount, note) => ({id:uid(), name, amount, note:note||''});
  const overhead = [
    OH('Gas', 0, 'Fill in: monthly gas (garrafas or natural gas).'),
    OH('Water', 0), OH('Rent / anticrético', 0),
    OH('Maintenance & spare parts (all machines)', 0, 'Fill in: average per month.'),
    OH('Fuel & transport', 0), OH('Phone & internet', 0), OH('Security', 0),
    OH('Depreciation: chiller', 216.05, 'From "depreciacion" tab: Bs 70,000 ÷ 51,840 h × 160 h.'),
    OH('Depreciation: mixer', 24.69, 'From "depreciacion" tab: Bs 4,000 ÷ 25,920 h × 160 h.'),
    OH('Other', 0)
  ];
  const MC = (id,name,o={}) => ({id,name,tons:o.tons??null,powerWeight:1,value:o.value??null,lifeHours:o.life??25920,depManual:o.dep??null,maintPerHour:0,note:o.note||''});
  const machines = [
    MC('mc_cin','Cincinnati 850 T',{tons:850,value:232057.37,life:51840}),
    MC('mc_440','Inyectora 440 T',{tons:440,value:130710.01,life:25920}),
    MC('mc_int','INT-1000',{dep:5.04,note:'Value unknown: depreciation 5.04 Bs/h taken from the Asia tab.'}),
    MC('mc_nis','Nissei',{value:15000,life:25920}),
    ...[5,6,7,8,9,10,11].map(n => MC('mc_'+n,'Injection machine '+n,{note:'Rename and fill in.'}))
  ];
  const PU = (origin, o) => Object.assign({id:uid(), date:'', supplier:'', origin, priceBs:0, usdPerTon:0, tons:27, internUsd:0, gaPct:0, otherBs:0, fxPaid:null, scrapBs:0, processBs:0, qtyKg:null, note:''}, o);
  const M = (id,name,group,purchases,o={}) => ({id,name,group,unit:'kg',inclIva:false,basis:o.basis||'latest',selectedId:null,purchases,note:o.note||'',needsPrice:!!o.needs});
  const materials = [
    M('m_pp','Polipropileno (PP)','Resina',[PU('import',{supplier:'PETROCUYO (Rio tab)',usdPerTon:1640,tons:27,internUsd:500,note:'Container 27 t. Paid at today\'s rate unless you enter the rate paid.'})],{needs:true}),
    M('m_cp141','Copolímero CP141','Copolímero',[PU('local',{priceBs:20.04,supplier:'Resumen tab'})],{needs:true}),
    M('m_dael','Copolímero Daelympoly','Copolímero',[PU('local',{priceBs:26.7,supplier:'Balde tab'})],{needs:true}),
    M('m_yung','Copolímero Yungsox','Copolímero',[PU('local',{priceBs:21,supplier:'Tupper tab'})],{needs:true}),
    M('m_adit','Aditivo copolímero','Aditivo',[PU('local',{priceBs:65,supplier:'Hawaii tab'})],{needs:true}),
    M('m_vmx','Vistamaxx','Aditivo',[PU('local',{priceBs:100,date:today(),note:'From you.'})]),
    M('m_mb','Masterbatch (average color)','Masterbatch',[PU('local',{priceBs:50,supplier:'Most tabs'})],{needs:true,note:'Price changes by color; colors barely change product cost, so one average price is used.'}),
    M('m_caco','Carga CaCo (carbonato)','Carga',[PU('local',{priceBs:9.34,supplier:'Resumen tab (2021)'})],{needs:true}),
    M('m_pel','Pelletizado (recycled)','Reciclado',[
      PU('produced',{supplier:'Own: bought scrap + pelletizing',scrapBs:5,processBs:4,note:'Bañador tab: scrap Bs 5 + labor Bs 4.'}),
      PU('local',{supplier:'Bought pelletizado',priceBs:10})],{basis:'average',needs:true}),
    M('m_mol','Molido','Reciclado',[PU('local',{priceBs:11.5})],{needs:true}),
    M('m_pvc','PVC (gomas)','PVC',[PU('local',{priceBs:20})],{needs:true}),
    M('m_pe','Polietileno (PE)','Resina',[PU('local',{priceBs:25})],{needs:true})
  ];
  const R = (mid,kg) => ({id:uid(), materialId:mid, kgPerPrep:kg, priceOverride:null});
  const P = (id,name,o,recipe,notes,checks) => ({id,name,code:o.code||'',machineId:o.mc,weightKg:o.w,cycleSec:o.cyc||0,cavities:o.cav||1,
    injHoursManual:o.injH??null,injPeople:o.ip??1,mixPeople:o.mp??1,mixHours:o.mh??0,preps:o.preps,moldType:o.mold||'small',unitsPerSetup:o.ups||10000,
    recipe,extraCosts:[],notes:notes||'',checks:checks||[]});
  const EST = 'Units per mold setup is an estimate: how many pieces do you make between mold changes?';
  const parts = [
    P('pt_rio','Silla Rio · body',{code:'140037',mc:'mc_cin',w:2.34,cyc:86,preps:10,ip:1,mp:2,mh:4,mold:'large',ups:12000},
      [R('m_pp',50),R('m_pel',8),R('m_mb',1.3),R('m_caco',14)]),
    P('pt_goma_rio','Goma PVC Silla Rio',{code:'140033',mc:'mc_nis',w:0.003,injH:8,preps:1,ip:1,mp:1,mh:0.5,mold:'small',ups:50000},[R('m_pvc',25)],'',
      ['Cycle time and cavities missing: 8 h per run is used.',EST]),
    P('pt_asia','Sillón Asia · body',{mc:'mc_int',w:2.58,cyc:84,preps:10,ip:2,mp:2,mh:2,mold:'large',ups:10000},
      [R('m_pp',50),R('m_pel',6),R('m_mb',1.4),R('m_caco',15)]),
    P('pt_goma_asia','Goma PVC Sillón Asia',{code:'1430002',mc:'mc_nis',w:0.006,injH:8,preps:1,ip:1,mp:1,mh:0.5,mold:'small',ups:50000},[R('m_pvc',25)],'',
      ['Cycle time and cavities missing: 8 h per run is used.',EST]),
    P('pt_fiesta','Silla Fiesta · body',{code:'140037',mc:'mc_int',w:2.18,cyc:85,preps:9,ip:2,mp:2,mh:4,mold:'large',ups:6000},
      [R('m_pp',50),R('m_pel',12),R('m_mb',1.4),R('m_caco',15)]),
    P('pt_goma_fiesta','Goma PVC Silla Fiesta',{code:'140033',mc:'mc_nis',w:0.004,injH:8,preps:1,ip:1,mp:1,mh:0.5,mold:'small',ups:50000},[R('m_pvc',25)],'',
      ['Cycle time and cavities missing: 8 h per run is used.',EST]),
    P('pt_haw','Cesta Hawaii · body',{mc:'mc_cin',w:1.0,cyc:60,preps:11,ip:2,mp:2,mh:5,mold:'large',ups:10000},
      [R('m_pp',50),R('m_mb',0.9),R('m_adit',1)],'Weight 0.970–1.0 kg; 1.0 kg is used to stay on the safe side.',[EST]),
    P('pt_haw_tapa','Cesta Hawaii · lid',{mc:'mc_440',w:0.2,cyc:50,preps:2.5,ip:1,mp:1,mh:1,mold:'small',ups:10000},[R('m_pp',50),R('m_mb',0.8)],'',[EST]),
    P('pt_haw_mango','Cesta Hawaii · handle',{mc:'mc_nis',w:0.05,cyc:50,cav:2,preps:1,ip:1,mp:1,mh:0.5,mold:'small',ups:20000},[R('m_pp',50),R('m_mb',1)],'',
      ['Cavities = 2 is inferred: 1,020 handles in 8 h at 50 s needs a 2-cavity mold. Confirm.',EST]),
    P('pt_tup','Tupper 1.2 L · body',{mc:'mc_440',w:0.053,cyc:32,cav:2,preps:2,ip:1,mold:'small',ups:10000},[R('m_pp',25),R('m_mb',0.9),R('m_yung',30)],'',
      ['Cavities = 2 is inferred from your sheet hours (2,109 bodies in 10.5 h at 32 s). Confirm.','Machine assumed: 440 T. Confirm.',EST]),
    P('pt_tup_tapa','Tupper 1.2 L · lid',{mc:'mc_440',w:0.032,cyc:25,preps:1,ip:1,mold:'small',ups:10000},[R('m_pp',50),R('m_mb',0.8)],'',['Machine assumed: 440 T. Confirm.',EST]),
    P('pt_tup_mango','Tupper 1.2 L · handle',{mc:'mc_nis',w:0.005,cyc:25,cav:4,preps:1.3,ip:1,mold:'small',ups:20000},[R('m_pp',20),R('m_mb',0.4)],'',
      ['Cavities = 4 is inferred from your sheet hours (5,304 handles in 10.5 h at 25 s). Confirm.',EST]),
    P('pt_balde','Balde 18 L · body',{mc:'mc_440',w:1.0,cyc:95,preps:8,ip:2,mp:2,mh:1,mold:'large',ups:10000},
      [R('m_dael',25),R('m_mb',1),R('m_cp141',25),R('m_vmx',1)]),
    P('pt_balde_tapa','Balde 18 L · lid',{mc:'mc_440',w:0.2,cyc:40,preps:2.5,ip:1,mp:1,mh:0.5,mold:'small',ups:10000},
      [R('m_pp',25),R('m_cp141',15),R('m_vmx',1),R('m_pel',40),R('m_mb',1.5)],'Recipe from the "Pedido baldes" block in the Balde tab.',
      ['Cycle time 40 s is a guess. Enter the real one.',EST]),
    P('pt_conc','Balde concretero · body',{mc:'mc_440',w:0.45,cyc:95,preps:6,ip:2,mp:2,mh:1,mold:'large',ups:10000},[R('m_mb',0.5),R('m_pel',50)],'',[EST]),
    P('pt_ban','Bañador · body',{mc:'mc_440',w:0.315,cyc:60,preps:5,ip:1,mp:2,mh:1,mold:'small',ups:10000},[R('m_mb',0.3),R('m_pel',50)],'',[EST]),
    P('pt_mt','Multi-Tool (7 g piece)',{mc:'mc_nis',w:0.007,cyc:33,preps:2,ip:1,mp:2,mh:1,mold:'small',ups:20000},[R('m_pp',4),R('m_mb',0.15)],'"Hoja2" tab.',['Machine assumed: Nissei. Confirm.',EST])
  ];
  parts.find(p => p.id === 'pt_fiesta').extraCosts.push({id:uid(), name:'Mold maintenance (from your sheet)', basis:'run', cost:4});
  const C = (partId,qty) => ({id:uid(), partId, qty, costOverride:null});
  const X = (name,qty,cost) => ({id:uid(), name, qtyPerUnit:qty, unitCost:cost});
  const W = (name,people,hours) => ({id:uid(), name, basis:'run', people, hours, overtime:false, unitCost:0});
  const WU = (name,cost) => ({id:uid(), name, basis:'unit', people:1, hours:0, overtime:false, unitCost:cost});
  const PR = (type,label,price,o={}) => ({id:uid(), type, label, minQty:o.q??null, price, main:!!o.main});
  const D = (id,name,o) => Object.assign({id,name,sku:'',components:[],extras:[],labor:[],runUnits:null,pricingMode:'list',targetMargin:30,
    prices:[],fixedMonthly:0,orderUnits:1000,sheetCost:null,notes:''}, o);
  const products = [
    D('pr_rio','Silla Rio',{sku:'150002', sheetCost:62.8199, components:[C('pt_rio',1),C('pt_goma_rio',4)],
      extras:[X('Label Rio',1,0.3),X('Warranty label',0,0.2),X('Plastic film',1,0.7)], labor:[W('Assembly & packing',2,7)],
      prices:[PR('Lista','Precio venta',82,{main:1}),PR('Lista','Promedio',79),PR('Cantidad','',68,{q:1000}),PR('Cantidad','',66,{q:5000}),PR('Cantidad','',64,{q:10000})]}),
    D('pr_asia','Sillón Asia',{sku:'1510002', sheetCost:54.1847, components:[C('pt_asia',1),C('pt_goma_asia',4)],
      extras:[X('Plastic film',1,0.7),X('Label sillón',1,0.3)], labor:[W('Pelletizer operator',1,8),W('Assembly & packing',3,8)],
      prices:[PR('Lista','Precio venta',84,{main:1}),PR('Cantidad','',83,{q:100}),PR('Cantidad','',82,{q:250}),PR('Cantidad','',75,{q:4000})]}),
    D('pr_fiesta','Silla Fiesta',{sku:'150002', sheetCost:49.3323, components:[C('pt_fiesta',1),C('pt_goma_fiesta',4)],
      extras:[X('Label Fiesta',1,0.25),X('Warranty label',1,0.09),X('Plastic film',1,0.3)], labor:[W('Assembly, packing, pelletizer',3,9)],
      prices:[PR('Crédito','',75,{main:1}),PR('Tienda','',90),PR('Cantidad','',74,{q:3000}),PR('Cantidad','',73,{q:5000}),PR('Cantidad','',72,{q:7000})]}),
    D('pr_haw','Cesta Hawaii (with lid)',{sku:'1510002', sheetCost:41.6852, components:[C('pt_haw',1),C('pt_haw_tapa',1),C('pt_haw_mango',2)],
      extras:[X('Plastic film',2,0.5)], labor:[W('Assembly & packing',2,8)], prices:[PR('Lista','Precio venta (Resumen)',40,{main:1})]}),
    D('pr_tup','Tupper 1.2 L',{sheetCost:2.7303, components:[C('pt_tup',1),C('pt_tup_tapa',1),C('pt_tup_mango',1)],
      extras:[X('Packaging',1,0.03),X('Label',1,0.07)], labor:[W('Assembly & packing',3,10.5)],
      notes:'The sheet\'s "Gas, energía, depreciación" Bs 0.15 per unit was removed: electricity and depreciation now come from the machine rates, and gas from overhead.'}),
    D('pr_balde','Balde 18 L with lid',{sheetCost:27.7814, components:[C('pt_balde',1),C('pt_balde_tapa',1)],
      extras:[X('Handle (agarrador)',1,0.1),X('Wire',1,0),X('Plastic bag (1 per 20)',0.05,1)],
      labor:[WU('Wire & packing (per unit)',2.5),W('Assembly',1,8)],
      prices:[PR('Lista','Con tapa',40,{main:1}),PR('Lista','33',33),PR('Lista','42',42),PR('Lista','44',44),PR('Lista','46',46)],
      notes:'Lid added (0.2 kg). In your sheet the lid was not costed.'}),
    D('pr_balde_pico','Balde 18 L with spout lid',{components:[C('pt_balde',1),C('pt_balde_tapa',1)],
      extras:[X('Spout (imported attachment)',1,3.5),X('Handle (agarrador)',1,0.1),X('Wire',1,0),X('Plastic bag (1 per 20)',0.05,1)],
      labor:[WU('Wire & packing (per unit)',2.5),W('Assembly',1,8)],
      prices:[PR('Lista','Con pico',49,{main:1})], notes:'Same lid with an imported spout (Bs 3–4 per unit; 3.5 used).'}),
    D('pr_conc','Balde concretero',{sheetCost:8.5079, components:[C('pt_conc',1)],
      extras:[X('Handle (agarrador)',1,0.1),X('Plastic bag (1 per 20)',0.05,0)], labor:[WU('Wire & packing (per unit)',2),W('Assembly',1,8)],
      prices:[PR('Lista','Precio venta',11.5,{main:1})]}),
    D('pr_ban','Bañador',{sheetCost:5.0186, components:[C('pt_ban',1)], labor:[WU('Load, arrange, fuel (per unit)',1)], prices:[PR('Lista','Precio venta',6.5,{main:1})]}),
    D('pr_mt','Multi-Tool',{sheetCost:0.3721, components:[C('pt_mt',1)]}),
    D('pr_banco','Banco María',{prices:[PR('Lista','Precio venta (Resumen)',15,{main:1})], notes:'Tab deleted in the sheet: add its parts.'}),
    D('pr_multi','Multicanasta',{prices:[PR('Lista','Precio venta (Resumen)',40,{main:1})], notes:'Tab deleted in the sheet: add its parts.'}),
    D('pr_florida','Mesa Florida',{prices:[PR('Lista','Precio venta (Resumen)',120,{main:1})], notes:'Tab deleted in the sheet: add the top and legs as parts.'}),
    D('pr_pollo','Canasto de pollo',{prices:[PR('Lista','Precio venta (Resumen)',51,{main:1})], notes:'Tab deleted in the sheet: add its parts.'}),
    D('pr_multibox','Multibox / cestas (mini juego)',{prices:[PR('Lista','Precio venta (Resumen)',5,{main:1})], notes:'Tab deleted in the sheet: add its parts.'})
  ];
  return upgrade({version:3, settings, overhead, machines, materials, parts, products, todo:[], activeProduct:'pr_rio', activePart:'pt_rio', view:'resumen'});
}

/* ============================================================
   State
   ============================================================ */
/* Data update 4 (2026-12-15): real machine list, new purchases, pending list. Also upgrades saved data. */
const newPU = (o={}) => Object.assign({id:uid(), date:today(), supplier:'', origin:'local', priceBs:0, usdPerTon:0, tons:27, internUsd:0, gaPct:0, otherBs:0, fxPaid:null, scrapBs:0, processBs:0, qtyKg:null, factura:false, note:''}, o);
/* Update 12: costing uses the BCB official rate (now floating, updated automatically) */
function update12(s){
  if(s.version >= 12) return s;
  s.settings.fxUse = 'official'; if(num(s.settings.fxOfficial) < 7) s.settings.fxOfficial = num(s.settings.fxMarket) || 12;
  s.version = 12; return s;
}
const upgrade = s => [update5, update6, update7, update8, update9, update10, update11, update12].reduce((x, f) => f(x), update4(s));
/* Update 11: Concretero wire + film */
function update11(s){
  if(s.version >= 11) return s;
  const p = s.products.find(x => x.id === 'pr_conc');
  if(p){ p.extras = p.extras.filter(x => !/^(Wire|Plastic bag)/.test(x.name));
    p.extras.push({id:uid(), name:'Plastic film', qtyPerUnit:1, unitCost:0.05});
    p.extras.push({id:uid(), name:'Alambre asa (espiral 50 kg, Bs 1,130 ÷ 710 asas)', qtyPerUnit:1/710, unitCost:1130}); }
  s.version = 11; return s;
}
/* Update 10: Balde packaging roll and handle wire */
function update10(s){
  if(s.version >= 10) return s;
  s.products.filter(p => ['pr_balde','pr_balde_pico','pr_balde_rec'].includes(p.id)).forEach(p => {
    p.extras = p.extras.filter(x => !/^(Wire|Plastic bag)/.test(x.name));
    p.extras.push({id:uid(), name:'Bobina plástica embalaje (Bs 465 ÷ 800 baldes)', qtyPerUnit:1/800, unitCost:465});
    p.extras.push({id:uid(), name:'Alambre asa (espiral 50 kg, Bs 1,130 ÷ 710 asas)', qtyPerUnit:1/710, unitCost:1130});
  });
  s.version = 10; return s;
}
/* Update 9: pelletizado, PVC, Yungsox prices (2026-12-15) */
function update9(s){
  if(s.version >= 9) return s;
  const M = id => s.materials.find(m => m.id === id);
  const pel = M('m_pel');
  if(pel){ pel.needsPrice = false;
    pel.purchases.forEach(p => {
      if(p.origin === 'produced'){ p.scrapBs = 7; p.processBs = 3.5; p.date = '2026-12-15'; p.note = 'Scrap Bs 7 + processing Bs 3.50'; }
      else if(p.origin === 'local'){ p.priceBs = 13; p.date = '2026-12-15'; } }); }
  const pvc = M('m_pvc'); if(pvc){ pvc.purchases.push(newPU({date:'2026-12-15', priceBs:25})); pvc.basis = 'latest'; pvc.needsPrice = false; }
  const y = M('m_yung'); if(y){ y.purchases.push(newPU({date:'2026-12-15', origin:'import', supplier:'Yungsox', usdPerTon:1450, tons:27, internUsd:0, note:'Final cost per ton'})); y.basis = 'latest'; y.needsPrice = false; }
  s.version = 9; return s;
}
function update8(s){
  if(s.version >= 8) return s;
  const k = s.materials.find(m => m.id === 'm_k3008');
  if(k){ k.note = 'US$ 1,400/t is the final landed cost (freight prorated with other equipment).'; k.purchases.forEach(p => { if(p.supplier === 'SINOPEC') p.note = 'Final cost, freight prorated'; }); }
  s.version = 8; return s;
}
/* Update 7: K-8003 name and price, recycled Balde price */
function update7(s){
  if(s.version >= 7) return s;
  const k = s.materials.find(m => m.id === 'm_k3008');
  if(k){ k.name = 'PP SINOPEC K-8003'; k.needsPrice = false; k.note = 'Price in US$ per ton: follows the dollar rate. Add freight/internación if any.';
    k.purchases = k.purchases.filter(p => !/^Placeholder/.test(p.supplier));
    k.purchases.push(newPU({date:'2026-12-15', origin:'import', supplier:'SINOPEC', usdPerTon:1400, tons:27, internUsd:0})); }
  const b = s.parts.find(p => p.id === 'pt_balde'); if(b) b.notes = (b.notes||'').replace(/K-3008/g, 'K-8003');
  const r = s.products.find(p => p.id === 'pr_balde_rec');
  if(r && !r.prices.length) r.prices.push({id:uid(), type:'Lista', label:'Precio venta', minQty:null, price:35, main:true});
  (s.todo||[]).forEach(t => { if(/K-3008|Balde 18 L recycled/.test(t.text)) t.done = true; t.text = t.text.replace('K-3008','K-8003'); });
  s.version = 7; return s;
}
/* Update 6: Hawaii average price, Balde body virgin + recycled recipes, PP SINOPEC K-3008 */
function update6(s){
  if(s.version >= 6) return s;
  const haw = s.products.find(p => p.id === 'pr_haw');
  if(haw){ haw.prices.forEach(x => x.main = false); haw.prices.unshift({id:uid(), type:'Lista', label:'Average', minQty:null, price:47, main:true}); haw.pricingMode = 'list'; }
  const pp = s.materials.find(m => m.id === 'm_pp'); if(pp) pp.name = 'PP H117 homopolímero (Braskem)';
  if(!s.materials.some(m => m.id === 'm_k3008')){
    const i = s.materials.findIndex(m => m.id === 'm_pp');
    s.materials.splice(i + 1, 0, {id:'m_k3008', name:'PP SINOPEC K-3008', group:'Resina', unit:'kg', inclIva:false, basis:'latest', selectedId:null, needsPrice:true,
      note:'Price unknown: using the H117 price (Bs 26.70) as a placeholder.', purchases:[newPU({date:'', supplier:'Placeholder: enter the real price', priceBs:26.70})]});
  }
  const R = (mid, kg) => ({id:uid(), materialId:mid, kgPerPrep:kg, priceOverride:null});
  const b = s.parts.find(p => p.id === 'pt_balde');
  if(b){
    b.recipe = [R('m_k3008',25), R('m_cp141',20), R('m_pp',15), R('m_mb',1)];
    b.variants = (b.variants||[]).concat([{id:'v_balde_rec', name:'Recycled', recipe:[R('m_k3008',25), R('m_pel',30), R('m_pp',5), R('m_mb',1)]}]);
    b.notes = 'Standard = VIRGIN recipe. "Recycled" version: 25 kg K-3008, 30 kg pelletizado, 5 kg H117. Masterbatch 1 kg kept for color; Vistamaxx and Daelympoly removed.';
    const src = s.products.find(p => p.id === 'pr_balde');
    if(src && !s.products.some(p => p.id === 'pr_balde_rec')){
      const c = JSON.parse(JSON.stringify(src)); c.id = 'pr_balde_rec'; c.name = 'Balde 18 L with lid (recycled)'; c.sheetCost = null; c.prices = [];
      ['components','extras','labor'].forEach(k => c[k].forEach(x => x.id = uid()));
      c.components.forEach(k => { if(k.partId === 'pt_balde') k.variantId = 'v_balde_rec'; });
      c.notes = 'Body uses the Recycled recipe. Add its selling price.';
      s.products.splice(s.products.indexOf(src) + 1, 0, c);
    }
  }
  s.todo = (s.todo||[]).concat([{id:uid(), text:'Price of PP SINOPEC K-3008 (placeholder Bs 26.70 now)', done:false}, {id:uid(), text:'Selling price of Balde 18 L recycled', done:false}]);
  s.version = 6; return s;
}
/* Update 5: mold changes only cost money on the 3 big machines */
function update5(s){
  if(s.version >= 5) return s;
  const big = ['mc_cin','mc_int','mc_yiz'];
  s.machines.forEach(m => { if(m.moldChangeBs === undefined) m.moldChangeBs = big.includes(m.id) ? 4000 : 0; });
  (s.todo||[]).forEach(t => { if(/^Pieces per mold setup/.test(t.text)) t.text = 'Pieces per mold setup for parts on Cincinnati 850, INTERTECH and YIZUMI (10,000 used)'; });
  s.version = 5; return s;
}
function update4(s){
  if(s.version >= 4) return s;
  const old = id => s.machines.find(m => m.id === id) || {};
  const MC = (id,name,o) => Object.assign({id,name,tons:null,powerWeight:1,value:null,lifeHours:25920,depManual:null,maintPerHour:0,noOvertime:false,note:''}, old(id), {name}, o);
  s.machines = [
    MC('mc_cin','Cincinnati 850 T',{tons:850,powerWeight:74.6,noOvertime:true,note:'100 HP, 1990s. Stops at 17:30: high power use.'}),
    MC('mc_int','INTERTECH 1000 T',{tons:1000,powerWeight:45,note:'Servo, 2016. kW is an estimate: enter the real one.'}),
    MC('mc_yiz','YIZUMI UN800SM',{tons:800,powerWeight:37,note:'Servo, 2017. kW is an estimate: enter the real one.'}),
    MC('mc_440','Cincinnati 440 T',{tons:440,powerWeight:44.8,note:'60 HP, 1990s.'}),
    MC('mc_chen','Chen Song 220 T',{tons:220,powerWeight:29.8,note:'40 HP, 2022.'}),
    MC('mc_sum190','Sumitomo 190 T',{tons:190,powerWeight:29.8,note:'40 HP, 1990s.'}),
    MC('mc_sum180','Sumitomo 180 T',{tons:180,powerWeight:29.8,note:'40 HP, 1990s.'}),
    MC('mc_nig','Niigata 55 T',{tons:55,powerWeight:22.4,note:'30 HP, 2000s.'}),
    MC('mc_cin55','Cincinnati 55 T',{tons:55,powerWeight:22.4,note:'30 HP, 2000s.'}),
    MC('mc_nis','Nissei 40 T #1',{tons:40,powerWeight:22.4,note:'30 HP. Only PVC anti-slip feet.'}),
    MC('mc_nis2','Nissei 40 T #2',{tons:40,powerWeight:22.4,value:15000,note:'30 HP. Only PVC anti-slip feet.'})
  ];
  const ids = new Set(s.machines.map(m => m.id));
  const drop = /^(Cavities|Cycle time 40|Units per mold setup|Machine assumed: Nissei)/;
  s.parts.forEach(p => {
    p.checks = (p.checks||[]).filter(t => !drop.test(t));
    if(p.id === 'pt_mt' && p.machineId === 'mc_nis'){ p.machineId = 'mc_nig'; p.checks.push('Machine assumed: Niigata 55 T. Confirm.'); }
    if(p.id === 'pt_haw_mango' && p.machineId === 'mc_nis'){ p.machineId = 'mc_cin55'; p.checks.push('Machine assumed: Cincinnati 55 T (Nissei is only for PVC). Confirm.'); }
    if(!ids.has(p.machineId)) p.machineId = '';
  });
  const buy = (mid, o) => { const m = s.materials.find(x => x.id === mid); if(!m) return; m.purchases.push(newPU(Object.assign({date:'2026-12-15'}, o))); m.basis = 'latest'; m.needsPrice = false; };
  buy('m_pp', {supplier:'SIKER SRL', priceBs:26.70, factura:true, note:'PP-H117 Homo, Braskem'});
  buy('m_cp141', {supplier:'SIKER SRL', priceBs:27.90, factura:true, note:'CP141 copolymer, Braskem'});
  buy('m_caco', {supplier:'VERINFO', priceBs:16.40});
  s.overhead.forEach(o => { if(!num(o.amount)) o.amount = null; });
  const later = ['pr_banco','pr_multi','pr_florida','pr_pollo','pr_multibox'];
  s.products = s.products.filter(p => !(later.includes(p.id) && !p.components.length));
  if(!s.products.some(p => p.id === s.activeProduct)) s.activeProduct = s.products[0]?.id;
  s.todo = (s.todo||[]).concat([
    'Overhead amounts when known: gas, water, rent, maintenance, transport…',
    'Real kW of INTERTECH 1000 T and YIZUMI UN800SM (servo; estimated now)',
    'Pieces per mold setup for each part (depends on mold and demand; 10,000 used)',
    'Confirm the machine for the Tupper parts (Cincinnati 440 T assumed)',
    'Payroll by role, for a labor rate per role',
    'Add products: Banco María, Multicanasta, Mesa Florida, Canasto de pollo, Multibox'
  ].map(text => ({id:uid(), text, done:false})));
  s.version = 4; return s;
}
export let state = null;
export function setState(s){ state = s ? upgrade(s) : seed(); }
export const localData = () => { try{ const raw = localStorage.getItem(LS_KEY); return raw ? JSON.parse(raw) : null; }catch(e){ return null; } };
let whatIf = {...ZERO_W};
const ui = {search:'', sort:'name', openMat:null, ptab:'summary', parttab:'recipe'};
function load(){
  try{ const raw = localStorage.getItem(LS_KEY); if(raw){ const s = JSON.parse(raw); if(s && s.version>=3){ s.settings = Object.assign(seed().settings, s.settings); return upgrade(s); } } }catch(e){}
  return seed();
}
let saveT; function save(){ clearTimeout(saveT); saveT = setTimeout(()=>{ if(window.__demo) return; try{ localStorage.setItem(LS_KEY, JSON.stringify(state)); }catch(e){} cloudSave(state); }, 600); }
const S = () => state.settings;
const baseFx = () => S().fxUse === 'official' ? num(S().fxOfficial) : num(S().fxMarket);
const byId = (arr,id) => arr.find(x => x.id === id);

/* ============================================================
   Plant-level standard rates
   ============================================================ */
function plant(w = ZERO_W){
  const s = S();
  const hoursMonth = num(s.hoursPerDay)*num(s.daysPerMonth);
  const laborRate = num(s.people) > 0 && hoursMonth > 0 ? num(s.payroll)/num(s.people)/hoursMonth : 0;
  const nM = state.machines.length;
  const mHours = m => (num(s.hoursPerDay) + (m.noOvertime ? 0 : num(s.overtimeHoursDay)))*num(s.daysPerMonth)*num(s.machineUsePct)/100;
  const totalMachHours = state.machines.reduce((a,m)=>a+mHours(m),0);
  const machHours = nM ? totalMachHours/nM : 0;                     // average productive h per machine per month
  const elecCompany = num(s.elecBill)*num(s.elecCompanyPct)/100;
  const elecMachines = elecCompany*num(s.elecMachinesPct)/100;
  const elecRest = elecCompany - elecMachines;                    // lights, mixers, compressors → overhead
  const ohItems = state.overhead.reduce((a,o)=>a+num(o.amount),0);
  const ohTotal = ohItems + elecRest;
  const ohRate = totalMachHours > 0 ? ohTotal/totalMachHours : 0;
  const kwHours = state.machines.reduce((a,m)=>a+Math.max(0,num(m.powerWeight))*mHours(m),0);
  const perKw = kwHours > 0 ? elecMachines/kwHours : 0;          // Bs per rated-kW per hour
  const lf = 1 + w.labor/100, ef = 1 + w.energy/100;
  const mach = {};
  state.machines.forEach(m => {
    const energy = Math.max(0,num(m.powerWeight))*perKw;
    const dep = has(m.depManual) ? num(m.depManual) : (num(m.value) > 0 && num(m.lifeHours) > 0 ? num(m.value)/num(m.lifeHours) : 0);
    mach[m.id] = {energy: energy*ef, dep, maint: num(m.maintPerHour), mold: num(m.moldChangeBs), overhead: ohRate, total: energy*ef + dep + num(m.maintPerHour) + ohRate, hours: mHours(m)};
  });
  return {hoursMonth, laborRate: laborRate*lf, otRate: laborRate*lf*num(s.overtimeMult), machHours, totalMachHours, elecCompany, elecMachines, elecRest, ohItems, ohTotal, ohRate, mach,
    lossFactor: 1 - num(s.scrapPct)/100*(1 - num(s.scrapRecoveryPct)/100)};
}

/* ============================================================
   Material prices (purchase history)
   ============================================================ */
function purchaseBs(p, fx, w = ZERO_W){
  if(p.origin === 'import'){
    const t = num(p.tons); if(t <= 0) return 0;
    const rate = (has(p.fxPaid) ? num(p.fxPaid) : fx)*(1 + w.fx/100);
    return ((num(p.usdPerTon)*t + num(p.internUsd))*rate*(1 + num(p.gaPct)/100) + num(p.otherBs))/(t*1000);
  }
  if(p.origin === 'produced') return num(p.scrapBs) + num(p.processBs);
  return num(p.priceBs)*(p.factura && S().creditFiscal ? 1 - num(S().ivaPct)/100 : 1);
}
function matPrice(m, ctx){
  if(!m || !m.purchases || !m.purchases.length) return 0;
  const vals = m.purchases.map(p => ({p, v: purchaseBs(p, ctx.fx0, ctx.w)}));
  let price;
  if(m.basis === 'average'){
    const withQ = vals.filter(x => num(x.p.qtyKg) > 0);
    price = withQ.length === vals.length ? withQ.reduce((a,x)=>a+x.v*num(x.p.qtyKg),0)/withQ.reduce((a,x)=>a+num(x.p.qtyKg),0)
      : vals.reduce((a,x)=>a+x.v,0)/vals.length;
  } else if(m.basis === 'selected' && m.selectedId && vals.find(x=>x.p.id===m.selectedId)) price = vals.find(x=>x.p.id===m.selectedId).v;
  else price = vals[vals.length-1].v;
  return price*(1 + ctx.w.mat/100);
}

/* ============================================================
   Part & product calculations
   ============================================================ */
function makeCtx(w = ZERO_W, noOv = false){
  return {w, noOv, fx0: baseFx(), pl: plant(w), mats:Object.fromEntries(state.materials.map(m=>[m.id,m])), parts:Object.fromEntries(state.parts.map(p=>[p.id,p])), cache:new Map()};
}
const getVar = (part, vid) => vid ? (part.variants||[]).find(v => v.id === vid) || null : null;
function partCalc(part, ctx, vid = null){
  if(!part) return null;
  const variant = getVar(part, vid); const key = part.id + '|' + (variant ? variant.id : '');
  if(ctx.cache.has(key)) return ctx.cache.get(key);
  const s = S(), pl = ctx.pl, preps = num(part.preps);
  const cats = {mat:0, labor:0, energy:0, dep:0, maint:0, overhead:0, mold:0, other:0};
  const rec = ((variant ? variant.recipe : part.recipe)||[]).map(r => {
    const m = ctx.mats[r.materialId]; const lib = matPrice(m, ctx);
    const useOv = has(r.priceOverride) && !ctx.noOv;
    const price = useOv ? num(r.priceOverride)*(1+ctx.w.mat/100) : lib;
    const kgRun = num(r.kgPerPrep)*preps, cost = kgRun*price; cats.mat += cost;
    return {r, m, lib, price, kgRun, cost, isOv: has(r.priceOverride)};
  });
  const batchKg = rec.reduce((a,x)=>a+x.kgRun,0);
  const pieces = num(part.weightKg) > 0 ? batchKg*pl.lossFactor/num(part.weightKg) : 0;
  const pph = num(part.cycleSec) > 0 ? 3600/num(part.cycleSec)*Math.max(1, num(part.cavities)||1) : 0;
  const injHours = pph > 0 ? pieces/pph : num(part.injHoursManual);
  const mr = pl.mach[part.machineId] || {energy:0, dep:0, maint:0, overhead:pl.ohRate};
  const moldCost = num(mr.mold);
  const steps = [
    {k:'labor', name:'Mixing labor', f:`${nf(num(part.mixPeople),0)} people × ${nf(num(part.mixHours),2)} h × Bs ${nf(pl.laborRate,2)}`, v:num(part.mixPeople)*num(part.mixHours)*pl.laborRate},
    {k:'labor', name:'Injection labor', f:`${nf(num(part.injPeople),0)} people × ${nf(injHours,2)} h × Bs ${nf(pl.laborRate,2)}`, v:num(part.injPeople)*injHours*pl.laborRate},
    {k:'energy', name:'Electricity', f:`${nf(injHours,2)} h × Bs ${nf(mr.energy,2)}/h`, v:injHours*mr.energy},
    {k:'dep', name:'Machine depreciation', f:`${nf(injHours,2)} h × Bs ${nf(mr.dep,2)}/h`, v:injHours*mr.dep},
    {k:'maint', name:'Machine maintenance', f:`${nf(injHours,2)} h × Bs ${nf(mr.maint,2)}/h`, v:injHours*mr.maint},
    {k:'overhead', name:'Overhead (gas, rent, aux. power…)', f:`${nf(injHours,2)} h × Bs ${nf(mr.overhead,2)}/h`, v:injHours*mr.overhead},
    {k:'mold', name:'Mold change', f:moldCost ? `Bs ${nf(moldCost,0)} ÷ ${nf(num(part.unitsPerSetup),0)} pcs × ${nf(pieces,0)} pcs` : 'no change cost on this machine', v: moldCost && num(part.unitsPerSetup) > 0 ? moldCost/num(part.unitsPerSetup)*pieces : 0}
  ];
  (part.extraCosts||[]).forEach(x => steps.push({k:'other', name:x.name||'Other', f: x.basis==='pc' ? `Bs ${nf(num(x.cost),4)} × ${nf(pieces,0)} pcs` : x.basis==='h' ? `${nf(injHours,2)} h × Bs ${nf(num(x.cost),2)}` : 'per run', v: x.basis==='pc' ? num(x.cost)*pieces : x.basis==='h' ? num(x.cost)*injHours : num(x.cost), x}));
  steps.forEach(st => cats[st.k] += st.v);
  const total = cats.mat + steps.reduce((a,x)=>a+x.v,0);
  const perPiece = pieces > 0 ? total/pieces : 0;
  const catPer = Object.fromEntries(Object.entries(cats).map(([k,v]) => [k, pieces>0 ? v/pieces : 0]));
  const res = {part, variant, vname: variant ? variant.name : 'Standard', rec, steps, batchKg, pieces, pph, injHours, mr, total, perPiece, cats, catPer,
    kgCost: batchKg>0 ? cats.mat/batchKg : 0, prepsPerPiece: pieces>0 ? preps/pieces : 0, machine: byId(state.machines, part.machineId)};
  ctx.cache.set(key, res); return res;
}
function productCalc(prod, ctx, fixedGross = null){
  const s = S(), pl = ctx.pl;
  const cats = Object.fromEntries(CAT_KEYS.map(k=>[k,0]));
  const comps = (prod.components||[]).map(c => {
    const part = ctx.parts[c.partId]; const pc = partCalc(part, ctx, c.variantId);
    const useOv = has(c.costOverride) && !ctx.noOv;
    const unit = useOv ? num(c.costOverride) : (pc ? pc.perPiece : 0);
    const sub = unit*num(c.qty);
    if(useOv) cats.fixed += sub; else if(pc) for(const k in pc.catPer) cats[k] += pc.catPer[k]*num(c.qty);
    return {c, part, pc, unit, sub, isOv: has(c.costOverride)};
  });
  const first = comps.find(x => x.pc && x.pc.pieces > 0 && num(x.c.qty) > 0);
  const autoRun = first ? first.pc.pieces/num(first.c.qty) : 0;
  const run = num(prod.runUnits) > 0 ? num(prod.runUnits) : (autoRun || 1);
  const extras = (prod.extras||[]).map(x => { const sub = num(x.qtyPerUnit)*num(x.unitCost); cats.insumos += sub; return {x, sub}; });
  const labor = (prod.labor||[]).map(l => {
    const rate = l.overtime ? pl.otRate : pl.laborRate;
    const perUnit = l.basis === 'unit' ? num(l.unitCost)*(1+ctx.w.labor/100) : num(l.people)*num(l.hours)*rate/run;
    cats.labor += perUnit; return {l, rate, perUnit};
  });
  const compCost = comps.reduce((a,x)=>a+x.sub,0), extraCost = extras.reduce((a,x)=>a+x.sub,0), laborCost = labor.reduce((a,x)=>a+x.perUnit,0);
  const unitCost = compCost + extraCost + laborCost;
  const netFactor = s.sellWithFactura ? 1 - num(s.ivaPct)/100 - num(s.itPct)/100 : 1;
  const m = clamp(num(prod.targetMargin), -500, 99)/100;
  const suggested = netFactor > 0 ? unitCost/(1-m)/netFactor : 0;
  const mainP = (prod.prices||[]).find(p => p.main) || (prod.prices||[])[0];
  const useList = prod.pricingMode === 'list' && !!mainP;
  let gross = fixedGross !== null ? fixedGross : (useList ? num(mainP.price) : suggested);
  gross *= 1 + ctx.w.price/100;
  const net = gross*netFactor, profit = net - unitCost;
  const margin = net > 0 ? profit/net : 0, markup = unitCost > 0 ? profit/unitCost : 0;
  const fixed = num(prod.fixedMonthly);
  const breakEven = fixed > 0 ? (profit > 0 ? Math.ceil(fixed/profit) : Infinity) : null;
  const priceRows = (prod.prices||[]).map(p => { const n = num(p.price)*netFactor; const pr = n - unitCost; return {p, net:n, profit:pr, margin: n>0 ? pr/n : 0}; });
  return {prod, comps, extras, labor, run, autoRun, compCost, extraCost, laborCost, unitCost, cats, gross, net, netFactor, profit, margin, markup,
    suggested, useList, mainP, breakEven, fixed, priceRows};
}
const whatIfOn = () => Object.values(whatIf).some(v => v !== 0);
function scenario(prod){
  const base = productCalc(prod, makeCtx());
  if(!whatIfOn()) return {base, cur:base};
  return {base, cur: productCalc(prod, makeCtx(whatIf), base.gross)};
}

/* Data checks */
function partIssues(part, pc){
  const out = [];
  (part.checks||[]).forEach(t => out.push({lvl:'o', t, check:true}));
  if(!part.machineId || !pc.machine) out.push({lvl:'r', t:'No machine selected'});
  if(!num(part.cycleSec) && !num(part.injHoursManual)) out.push({lvl:'r', t:'No cycle time: injection time cannot be calculated'});
  pc.rec.filter(x => num(x.r.kgPerPrep)>0 && x.price===0).forEach(x => out.push({lvl:'r', t:`${x.m ? x.m.name : 'A recipe line'} has no price`}));
  const ov = pc.rec.filter(x=>x.isOv).length; if(ov) out.push({lvl:'i', t:`${ov} recipe price${ov>1?'s are':' is'} typed in instead of using the materials list`});
  if(!num(part.weightKg) || !pc.batchKg) out.push({lvl:'r', t:'Missing weight or recipe'});
  return out;
}
function productIssues(prod, c){
  const out = [];
  if(!prod.components.length) out.push({lvl:'r', t:'No parts yet'});
  c.comps.forEach(x => {
    if(!x.part) out.push({lvl:'r', t:'A part line has no part selected'});
    else if(x.isOv) out.push({lvl:'i', t:`${x.part.name}: typed cost instead of the calculated one`});
    else if(x.pc) partIssues(x.part, x.pc).forEach(i => out.push({...i, t:`${x.part.name}: ${i.t}`, partId:x.part.id}));
  });
  if(!(prod.prices||[]).length) out.push({lvl:'i', t:'No selling price yet'});
  if(c.unitCost>0 && c.useList && c.profit<0) out.push({lvl:'r', t:`Sold at a loss: price ${mny(c.gross)} vs cost ${mny(c.unitCost)}`});
  return out;
}
function globalTodo(){
  const pl = plant(); const out = [];
  if(state.machines.every(m => num(m.powerWeight) === 1)) out.push({t:'Electricity is split equally across the 11 machines. Enter each machine\'s power (kW) so big machines carry more.', go:'machines'});
  const unnamed = state.machines.filter(m => /^Injection machine \d+$/.test(m.name)).length;
  if(unnamed) out.push({t:`${unnamed} machines still have placeholder names and no value or depreciation.`, go:'machines'});
  const needs = state.materials.filter(m => m.needsPrice).length;
  if(needs) out.push({t:`${needs} raw material prices come from the old sheet. Update them with today's prices.`, go:'materials'});
  return out;
}

/* ============================================================
   Formatting & inputs
   ============================================================ */
const nf = (n, d=2) => (isFinite(n) ? n : 0).toLocaleString('en-US', {minimumFractionDigits:d, maximumFractionDigits:d});
function money(bs, d=2){ if(!isFinite(bs)) return '—'; if(S().displayCur === 'USD') return 'US$ ' + nf(bs/(baseFx()||1), d); return 'Bs ' + nf(bs, d); }
const mny = v => money(v, Math.abs(v) > 0 && Math.abs(v) < 1 ? 4 : 2);
const pct = (x, d=1) => isFinite(x) ? nf(x*100, d) + '%' : '—';
const fmtIn = v => (v===null || v===undefined || v==='') ? '' : (typeof v === 'number' ? String(+v.toFixed(6)) : String(v));
function delta(a, b, kind='money', invert=false){
  const d = b - a; if(Math.abs(d) < 1e-9) return '';
  const cls = (d > 0) !== invert ? 'up' : 'down';
  const txt = kind==='pct' ? (d>0?'+':'−') + nf(Math.abs(d)*100,1) + ' pp' : (d>0?'+':'−') + mny(Math.abs(d)).replace(/^(Bs|US\$) /,'');
  return `<span class="delta ${cls}">${txt}</span>`;
}
const mClass = m => m < 0 ? 'down' : m < 0.15 ? 'wrn' : 'up';
const I = (path, v, o={}) => `<input class="${o.cls||''}${o.t&&o.t!=='s'?' n':''}" data-b="${path}" data-t="${o.t||'s'}" ${o.t&&o.t!=='s'?'inputmode="decimal"':''} ${o.type?`type="${o.type}"`:''} value="${esc(fmtIn(v))}" placeholder="${esc(o.ph??'')}" ${o.title?`title="${esc(o.title)}"`:''}>`;
const SEL = (path, v, opts, o={}) => `<select data-b="${path}" data-t="${o.t||'s'}">${opts.map(([val,l]) => `<option value="${esc(val)}" ${String(val)===String(v??'')?'selected':''}>${esc(l)}</option>`).join('')}</select>`;
const CB = (path, v, title='') => `<input type="checkbox" data-b="${path}" data-t="b" ${v?'checked':''} ${title?`title="${esc(title)}"`:''}>`;
const F = (label, inner, style='') => `<div class="field" ${style?`style="${style}"`:''}><label>${label}</label>${inner}</div>`;
const issueHtml = (i, extra='') => `<div class="issue ${i.lvl==='r'?'r':i.lvl==='i'?'i':''}"><span>${esc(i.t)}</span>${extra}</div>`;

/* ============================================================
   Render
   ============================================================ */
function render(){
  const a = document.activeElement; let key=null, val, ss, se;
  if(a && a.dataset && a.dataset.b){ key = a.dataset.b; val = a.value; try{ ss = a.selectionStart; se = a.selectionEnd; }catch(e){} }
  document.getElementById('side').innerHTML = sideHtml();
  document.getElementById('main').innerHTML = mainHtml();
  if(key){
    const el = document.querySelector(`[data-b="${CSS.escape(key)}"]`);
    if(el){ if(el.tagName==='INPUT' && !['checkbox','radio','range','date'].includes(el.type)) el.value = val; el.focus(); try{ if(ss!=null) el.setSelectionRange(ss, se); }catch(e){} }
  }
}
/* ---------- Shell: icons, header, tabs ---------- */
const ICONS = {
  resumen:'<path d="M3 13h8V3H3zM13 21h8V11h-8zM3 21h8v-6H3zM13 3v6h8V3z"/>',
  products:'<path d="M21 8l-9-5-9 5 9 5 9-5zM3 8v8l9 5 9-5V8M12 13v8"/>',
  parts:'<path d="M12 2v4M12 18v4M4.9 4.9l2.8 2.8M16.3 16.3l2.8 2.8M2 12h4M18 12h4M4.9 19.1l2.8-2.8M16.3 7.7l2.8-2.8"/><circle cx="12" cy="12" r="3.5"/>',
  materials:'<path d="M4 7c0-1.7 3.6-3 8-3s8 1.3 8 3-3.6 3-8 3-8-1.3-8-3zM4 7v10c0 1.7 3.6 3 8 3s8-1.3 8-3V7M4 12c0 1.7 3.6 3 8 3s8-1.3 8-3"/>',
  machines:'<path d="M3 21V9l6 4V9l6 4V5l6-2v18z"/>',
  overhead:'<path d="M12 2v20M17 6H9.5a3.5 3.5 0 000 7h5a3.5 3.5 0 010 7H6"/>',
  settings:'<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 00.3 1.8l.1.1a2 2 0 11-2.8 2.8l-.1-.1a1.7 1.7 0 00-1.8-.3 1.7 1.7 0 00-1 1.5V21a2 2 0 11-4 0v-.1a1.7 1.7 0 00-1.1-1.5 1.7 1.7 0 00-1.8.3l-.1.1a2 2 0 11-2.8-2.8l.1-.1a1.7 1.7 0 00.3-1.8 1.7 1.7 0 00-1.5-1H3a2 2 0 110-4h.1a1.7 1.7 0 001.5-1.1 1.7 1.7 0 00-.3-1.8l-.1-.1a2 2 0 112.8-2.8l.1.1a1.7 1.7 0 001.8.3H9a1.7 1.7 0 001-1.5V3a2 2 0 114 0v.1a1.7 1.7 0 001 1.5 1.7 1.7 0 001.8-.3l.1-.1a2 2 0 112.8 2.8l-.1.1a1.7 1.7 0 00-.3 1.8V9a1.7 1.7 0 001.5 1H21a2 2 0 110 4h-.1a1.7 1.7 0 00-1.5 1z"/>'
};
const ico = k => `<svg class="ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${ICONS[k]||''}</svg>`;
const NAV = [['resumen','Overview'],['products','Products'],['parts','Parts'],['materials','Raw materials'],['machines','Machines'],['overhead','Overhead'],['settings','Settings']];
function sideHtml(){
  const v = state.view; const q = ui.search.trim().toLowerCase();
  const counts = {products:state.products.length, parts:state.parts.length, materials:state.materials.length, machines:state.machines.length};
  let list = '<div style="flex:1"></div>';
  if(v === 'products' || v === 'parts'){
    const ctx = makeCtx(); const isP = v === 'products';
    const items = (isP ? state.products : state.parts).filter(p => !q || (p.name+' '+(p.sku||p.code||'')).toLowerCase().includes(q));
    list = `<div class="side-h">${isP?'Products':'Parts'}<button class="side-add" data-act="${isP?'newProduct':'newPart'}" title="New ${isP?'product':'part'}">+ New</button></div>
    <input class="search" data-b="ui.search" data-t="s" value="${esc(ui.search)}" placeholder="Search…">
    <div class="plist">${items.map(p => {
      if(isP){ const c = productCalc(p, ctx); const m = c.useList && c.unitCost;
        return `<button class="pitem ${p.id===state.activeProduct?'active':''}" data-act="openProduct" data-id="${p.id}"><div class="n">${esc(p.name)||'<i>Untitled</i>'}</div>
        <div class="m"><span>${c.unitCost?mny(c.unitCost):'—'}</span>${m?`<span class="mchip ${mClass(c.margin)}">${pct(c.margin,0)}</span>`:''}</div></button>`; }
      const c = partCalc(p, ctx); const used = state.products.filter(x=>x.components.some(k=>k.partId===p.id)).length;
      return `<button class="pitem ${p.id===state.activePart?'active':''}" data-act="openPart" data-id="${p.id}"><div class="n">${esc(p.name)||'<i>Untitled</i>'}</div>
      <div class="m"><span>${mny(c.perPiece)} / pc</span><span>${used ? 'in '+used : '<span class="wrn">unused</span>'}</span></div></button>`; }).join('') || '<div class="empty">No matches</div>'}</div>`;
  }
  return `<div class="brand"><div class="logo">Bs</div><div><b>Costeo &amp; Precios</b><small>Santa Cruz · Bolivia</small></div></div>
  <nav class="nav">${NAV.map(([k,l]) => `<button class="${v===k?'on':''}" data-act="view" data-v="${k}">${ico(k)}<span>${l}</span>${counts[k]!==undefined?`<span class="cnt">${counts[k]}</span>`:''}</button>`).join('')}</nav>
  ${list}<div class="side-foot"><button class="sbtn" data-act="backup" title="Download a backup">⬇ Backup</button><button class="sbtn" data-act="importJson" title="Import a backup">⬆ Import</button><button class="sbtn" data-act="logout" title="Sign out">Sign out</button></div><div class="sync" id="sync">${syncLabel()}</div>`;
}
function fxPill(){
  const s = S();
  if(s.fxUse === 'official') return `<div class="fx" title="${esc(s.fxSource||'ExchangeRate-API')} · ${esc(s.fxOfficialDate||'')}"><span class="fx-k">US$ 1</span><b>Bs ${nf(num(s.fxOfficial),2)}</b><span class="fx-s">auto · ${s.fxOfficialDate===today()?'today':esc(s.fxOfficialDate||'—')}</span><button class="fx-b" data-act="fxMode" data-v="market">Use my rate</button></div>`;
  return `<div class="fx mine"><span class="fx-k">US$ 1 = Bs</span>${I('settings.fxMarket', s.fxMarket, {t:'n', title:'Your rate', cls:'fx-in'})}<span class="fx-s">your rate · auto ${nf(num(s.fxOfficial),2)}</span><button class="fx-b" data-act="fxMode" data-v="official">Use auto</button></div>`;
}
/** Page header: crumb, title (plain text or editable input), sub line, actions. */
function header({crumb='', title='', titleInput='', sub='', actions=''}){
  return `<header class="ph"><div class="ph-l">${crumb?`<div class="crumb">${crumb}</div>`:''}${titleInput || `<h1>${title}</h1>`}${sub?`<div class="ph-sub">${sub}</div>`:''}</div>
    <div class="ph-r">${fxPill()}${actions?`<div class="actions">${actions}</div>`:''}</div></header>`;
}
const tabs = (key, items) => `<div class="tabs">${items.map(([v,l,n]) => `<button class="${ui[key]===v?'on':''}" data-act="tab" data-k="${key}" data-v="${v}">${l}${n?`<span class="tn">${n}</span>`:''}</button>`).join('')}</div>`;
function mainHtml(){
  switch(state.view){
    case 'products': return productView();
    case 'parts': return partView();
    case 'materials': return header({title:'Raw materials', sub:'One price per material, used by every recipe. Change it here and every product updates.', actions:'<button class="btn primary" data-act="addMaterial">+ Add material</button>'}) + materialsView();
    case 'machines': return header({title:'Machines', sub:'Cost per working hour of each injection machine.', actions:'<button class="btn primary" data-act="addMachine">+ Add machine</button>'}) + machinesView();
    case 'overhead': return header({title:'Overhead · Gastos generales', sub:'Monthly costs spread over all machine hours.', actions:'<button class="btn primary" data-act="addOverhead">+ Add item</button>'}) + overheadView();
    case 'settings': return header({title:'Settings', sub:'The standard values every cost is built from.'}) + settingsView();
    default: return header({title:'Overview', sub:'Change a material, the dollar or a rate once and every product updates.', actions:'<button class="btn" data-act="exportSummary">⬇ CSV</button><button class="btn primary" data-act="newProduct">+ New product</button>'}) + resumenView();
  }
}

/* ---------- Overview ---------- */
function resumenView(){
  const ctx = makeCtx(); const pl = ctx.pl;
  let rows = state.products.map(p => { const c = productCalc(p, ctx); return {p, c, iss: productIssues(p, c)}; });
  const sorters = {name:(a,b)=>a.p.name.localeCompare(b.p.name), margin:(a,b)=>(a.c.useList?a.c.margin:9)-(b.c.useList?b.c.margin:9), cost:(a,b)=>b.c.unitCost-a.c.unitCost, issues:(a,b)=>b.iss.length-a.iss.length};
  rows.sort(sorters[ui.sort] || sorters.name);
  const priced = rows.filter(r => r.c.useList && r.c.gross > 0 && r.c.unitCost > 0);
  const avgM = priced.length ? priced.reduce((a,r)=>a+r.c.margin,0)/priced.length : 0;
  const loss = priced.filter(r => r.c.profit < 0).length, low = priced.filter(r => r.c.margin >= 0 && r.c.margin < 0.15).length;
  const todo = globalTodo(); const open = (state.todo||[]).filter(t=>!t.done).length;
  const allIss = rows.flatMap(r => r.iss.map(i => ({...i, p:r.p})));
  const maxM = Math.max(0.4, ...priced.map(r => r.c.margin));
  return `
  <div class="cards">
    <div class="card"><div class="k">Products</div><div class="v">${state.products.length}</div><div class="s">${state.parts.length} parts · ${state.materials.length} raw materials</div></div>
    <div class="card hl"><div class="k">Average margin</div><div class="v">${pct(avgM)}</div><div class="s">across ${priced.length} priced products</div></div>
    <div class="card ${loss?'badm':''}"><div class="k">Sold at a loss</div><div class="v">${loss}</div><div class="s">price below unit cost</div></div>
    <div class="card ${low?'warnm':''}"><div class="k">Margin under 15%</div><div class="v">${low}</div><div class="s">worth a price review</div></div>
  </div>
  <div class="tw"><div class="th"><div><h3>Products</h3><small>Click a row to open it.</small></div>
    <div class="actions"><span class="tiny">Sort by</span>${SEL('ui.sort', ui.sort, [['name','Name'],['margin','Margin (low first)'],['cost','Unit cost (high first)'],['issues','Alerts']])}</div></div>
  <div class="scroll"><table class="t big" style="min-width:860px"><thead><tr><th>Product</th><th class="num">Unit cost</th><th class="num">Main price</th><th style="width:220px">Margin</th><th class="num">Profit / unit</th><th class="num">Cost in old sheet</th><th>Status</th></tr></thead><tbody>
  ${rows.map(({p,c,iss}) => { const has_m = c.useList && c.unitCost; const w = has_m ? clamp(c.margin/maxM, 0, 1)*100 : 0;
    return `<tr class="click" data-act="openProduct" data-id="${p.id}">
    <td class="lnk">${esc(p.name)}<span class="tiny">${p.components.length} part${p.components.length===1?'':'s'}${p.sku?' · '+esc(p.sku):''}</span></td>
    <td class="num"><b>${c.unitCost?mny(c.unitCost):'—'}</b></td>
    <td class="num">${c.useList?mny(c.gross):'<span class="tiny" style="display:inline">no price</span>'}</td>
    <td>${has_m?`<div class="mbar"><div class="mfill ${mClass(c.margin)}" style="width:${c.margin<0?100:w}%"></div><span class="${mClass(c.margin)}">${pct(c.margin)}</span></div>`:'<span class="tiny">—</span>'}</td>
    <td class="num">${has_m?mny(c.profit):'—'}</td>
    <td class="num tiny-cell">${has(p.sheetCost)?mny(num(p.sheetCost)):'—'}</td>
    <td>${iss.some(i=>i.lvl==='r')?`<span class="tag r">${iss.length} to fix</span>`:iss.length?`<span class="tag o">${iss.length} to check</span>`:'<span class="tag g">OK</span>'}</td></tr>`; }).join('')}
  </tbody></table></div></div>
  <div class="grid2">
    <div class="panel"><h3>Pending list <small>${open} open</small><button class="btn sm primary" data-act="addTodo">+ Add</button></h3>
      <table class="t"><tbody>${(state.todo||[]).map(t => `<tr class="${t.done?'done':''}"><td style="width:30px">${CB(`todo.${t.id}.done`, t.done, 'Done')}</td><td>${I(`todo.${t.id}.text`, t.text)}</td><td style="width:30px"><button class="iconbtn del" data-act="delTodo" data-id="${t.id}">✕</button></td></tr>`).join('') || '<tr><td class="tiny">Nothing pending</td></tr>'}</tbody></table></div>
    <div class="panel"><h3>Plant rates <small>used by every product</small><button class="btn sm ghost" data-act="view" data-v="settings">Edit →</button></h3>
      <div class="kv"><span>Labor (average)</span><span>Bs ${nf(pl.laborRate,2)} / h</span></div>
      <div class="kv"><span>Electricity (average)</span><span>Bs ${nf(pl.totalMachHours?pl.elecMachines/pl.totalMachHours:0,2)} / machine-h</span></div>
      <div class="kv"><span>Overhead</span><span>Bs ${nf(pl.ohRate,2)} / machine-h</span></div>
      <div class="kv"><span>Machine hours / month</span><span>${nf(pl.totalMachHours,0)} h</span></div>
      <div class="kv"><span>Material lost as scrap</span><span>${pct(1-pl.lossFactor,2)}</span></div>
      ${todo.length?`<div class="issues" style="margin-top:10px">${todo.map(t => issueHtml({lvl:'o', t:t.t}, `<button class="btn sm go" data-act="view" data-v="${t.go}">Open</button>`)).join('')}</div>`:''}
    </div>
  </div>
  <details class="panel"${allIss.length<=6?' open':''}><summary><h3 style="display:inline">Alerts by product <small>${allIss.length}</small></h3></summary>
    <div class="issues" style="margin-top:10px">${allIss.map(i => issueHtml({...i, t:`${i.p.name}: ${i.t}`}, `<button class="btn sm go" data-act="${i.partId?'openPart':'openProduct'}" data-id="${i.partId||i.p.id}">Open</button>`)).join('') || '<div class="empty">No alerts</div>'}</div></details>`;
}

/* ---------- Product ---------- */
const SLIDERS = [
  {k:'mat', label:'Raw material prices', min:-50, max:100},
  {k:'fx', label:'Dollar (imports)', min:-30, max:100},
  {k:'labor', label:'Labor cost', min:-30, max:100},
  {k:'energy', label:'Electricity', min:-30, max:150},
  {k:'price', label:'Selling price', min:-50, max:50}
];
function breakdownHtml(cur){
  const tot = cur.unitCost || 1;
  return `<div class="bar">${CAT_KEYS.filter(k=>cur.cats[k]>0).map(k=>`<div title="${CAT[k].l}: ${mny(cur.cats[k])}" style="width:${cur.cats[k]/tot*100}%;background:${CAT[k].c}"></div>`).join('')}</div>
    <div class="legend">${CAT_KEYS.filter(k=>cur.cats[k]>0.00001).map(k=>`<div class="li"><span class="dot" style="background:${CAT[k].c}"></span><span class="lbl">${CAT[k].l}</span><span>${mny(cur.cats[k])}</span><span class="pc">${pct(cur.cats[k]/tot,0)}</span></div>`).join('') || '<div class="tiny">No costs yet</div>'}</div>`;
}
function productView(){
  const prod = byId(state.products, state.activeProduct) || state.products[0];
  if(!prod) return header({title:'Products'}) + `<div class="empty"><h2>No products yet</h2><button class="btn primary" data-act="newProduct">+ New product</button></div>`;
  state.activeProduct = prod.id;
  const s = S(); const {base, cur} = scenario(prod); const wa = whatIfOn(); const pl = plant();
  const pid = `products.${prod.id}`;
  const partOpts = [['','— choose a part —'], ...state.parts.map(p => [p.id, p.name])];
  const iss = productIssues(prod, base);
  const tot = cur.unitCost || 1;
  const mCls = cur.margin < 0 ? 'badm' : cur.margin < 0.15 ? 'warnm' : '';
  const tab = ui.ptab;
  const head = header({crumb:`<a data-act="view" data-v="resumen">Overview</a> / Products`,
    titleInput:`<input class="pname" data-b="${pid}.name" data-t="s" value="${esc(prod.name)}" placeholder="Product name" title="Click to rename">`,
    sub:`${prod.components.length} part${prod.components.length===1?'':'s'} · run of ${nf(base.run,0)} units${prod.sku?' · code '+esc(prod.sku):''}`,
    actions:`<div class="seg"><button class="${s.displayCur==='BOB'?'on':''}" data-act="cur" data-v="BOB">Bs</button><button class="${s.displayCur==='USD'?'on':''}" data-act="cur" data-v="USD">US$</button></div>
      <div class="menu"><button class="btn">More ▾</button><div class="menu-p"><button data-act="dupProduct">⧉ Duplicate product</button><button data-act="exportCsv">⬇ Export CSV</button><button data-act="exportJson">⬇ Export JSON</button><button class="danger" data-act="delProduct">Delete product</button></div></div>`});
  const cards = `<div class="cards">
    <div class="card"><div class="k">Unit cost</div><div class="v">${mny(cur.unitCost)}${wa?delta(base.unitCost,cur.unitCost,'money',true):''}</div><div class="s">parts ${mny(cur.compCost)} · supplies ${mny(cur.extraCost)} · labor ${mny(cur.laborCost)}</div></div>
    <div class="card hl"><div class="k">${cur.useList ? esc(cur.mainP.type + (cur.mainP.label?' · '+cur.mainP.label:'')) : 'Suggested price'}</div><div class="v">${mny(cur.gross)}${wa?delta(base.gross,cur.gross):''}</div><div class="s">${s.sellWithFactura?`con factura · net ${mny(cur.net)}`:`${nf(prod.targetMargin,0)}% target → ${mny(cur.suggested)}`}</div></div>
    <div class="card ${mCls}"><div class="k">Gross margin</div><div class="v">${cur.gross?pct(cur.margin):'—'}${wa?delta(base.margin,cur.margin,'pct'):''}</div><div class="s">markup ${pct(cur.markup)} on cost</div></div>
    <div class="card ${cur.profit<0?'badm':''}"><div class="k">Profit per unit</div><div class="v">${mny(cur.profit)}${wa?delta(base.profit,cur.profit):''}</div><div class="s">per run ${money(cur.profit*cur.run,0)}</div></div>
  </div>`;
  const nIss = iss.length;
  const tabBar = tabs('ptab', [['summary','Summary'],['build','Parts & costs'],['prices','Prices',(prod.prices||[]).length||''],['whatif','What-if'],['order','Plan an order']]);
  let body = '';
  if(tab === 'build'){
    body = `<div class="panel" style="margin-bottom:14px"><div class="fgrid">
        ${F('Code / SKU', I(`${pid}.sku`, prod.sku))}
        ${F('Units per run', I(`${pid}.runUnits`, prod.runUnits, {t:'nn', ph:'auto '+nf(base.autoRun,0)}))}
        ${F('Fixed costs / month (Bs)', I(`${pid}.fixedMonthly`, prod.fixedMonthly, {t:'n'}))}
        <div class="kv" style="align-self:end;border:none"><span>Unit cost</span><b>${mny(cur.unitCost)}</b></div></div>
      <div class="hint">Units per run spreads assembly labor over the run. Leave it on auto to use the pieces the main part makes per run.</div></div>
    <div class="tw"><div class="th"><div><h3><span class="step">1</span>Parts</h3><small>Each part's cost comes from its recipe, machine and cycle. Open a part with ↗ to change those.</small></div>
      <div class="actions"><button class="btn sm" data-act="newPartFor">+ New part</button><button class="btn primary sm" data-act="addComp">+ Add existing part</button></div></div>
      <div class="scroll"><table class="t" style="min-width:780px"><thead><tr><th>Part</th><th style="width:150px">Recipe / color</th><th class="num" style="width:90px">Qty / unit</th><th class="num">Cost / piece</th><th class="num" style="width:120px" title="Only for a part you buy finished">Bought price</th><th class="num">Subtotal</th><th class="num">%</th><th style="width:70px"></th></tr></thead><tbody>
      ${cur.comps.map(x => `<tr><td>${SEL(`${pid}.components.${x.c.id}.partId`, x.c.partId, partOpts)}</td>
        <td>${x.part ? SEL(`${pid}.components.${x.c.id}.variantId`, x.c.variantId||'', [['','Standard'], ...(x.part.variants||[]).map(v => [v.id, v.name||'Untitled'])]) : ''}</td>
        <td>${I(`${pid}.components.${x.c.id}.qty`, x.c.qty, {t:'n'})}</td>
        <td class="num c">${x.pc?mny(x.pc.perPiece):'—'}<small>${x.pc?nf(x.pc.pieces,0)+' pcs / run · '+(x.pc.machine?esc(x.pc.machine.name):'no machine'):''}</small></td>
        <td>${I(`${pid}.components.${x.c.id}.costOverride`, x.c.costOverride, {t:'nn', ph:'—', cls:x.isOv?'ov':'', title:'Only for a part you buy finished. Leave empty to use the calculated cost.'})}</td>
        <td class="num"><b>${mny(x.sub)}</b></td><td class="num">${pct(x.sub/tot,1)}</td>
        <td class="c">${x.part?`<button class="iconbtn" title="Open part" data-act="openPart" data-id="${x.part.id}" data-var="${x.c.variantId||''}">↗</button>`:''}<button class="iconbtn del" title="Remove" data-act="delRow" data-coll="components" data-id="${x.c.id}">✕</button></td></tr>`).join('') || `<tr><td colspan="8"><div class="empty">No parts yet.</div></td></tr>`}
      </tbody><tfoot><tr><td colspan="5">Parts total</td><td class="num">${mny(cur.compCost)}</td><td class="num">${pct(cur.compCost/tot,0)}</td><td></td></tr></tfoot></table></div></div>
    <div class="grid2" style="grid-template-columns:1fr 1.2fr">
      <div class="tw" style="margin:0"><div class="th"><div><h3><span class="step">2</span>Supplies & packaging</h3><small>Labels, film, bags, wire, bought attachments…</small></div><button class="btn sm primary" data-act="addExtra">+ Add</button></div>
        <table class="t"><thead><tr><th>Item</th><th class="num" style="width:84px">Qty / unit</th><th class="num" style="width:90px">Cost Bs</th><th class="num">/ unit</th><th style="width:60px"></th></tr></thead><tbody>
        ${cur.extras.map(e => `<tr><td>${I(`${pid}.extras.${e.x.id}.name`, e.x.name)}</td><td>${I(`${pid}.extras.${e.x.id}.qtyPerUnit`, e.x.qtyPerUnit, {t:'n'})}</td><td>${I(`${pid}.extras.${e.x.id}.unitCost`, e.x.unitCost, {t:'n'})}</td>
          <td class="num">${mny(e.sub)}</td><td class="c"><button class="iconbtn" title="Duplicate" data-act="dupRow" data-coll="extras" data-id="${e.x.id}">⧉</button><button class="iconbtn del" title="Remove" data-act="delRow" data-coll="extras" data-id="${e.x.id}">✕</button></td></tr>`).join('') || '<tr><td colspan="5" class="tiny" style="padding:10px">None</td></tr>'}
        </tbody><tfoot><tr><td colspan="3">Supplies</td><td class="num">${mny(cur.extraCost)}</td><td></td></tr></tfoot></table>
        <div class="hint" style="padding:0 14px 12px">Bought by the roll or spiral? Qty = 1 ÷ units it covers (e.g. 1/800), cost = what you pay for it.</div></div>
      <div class="tw" style="margin:0"><div class="th"><div><h3><span class="step">3</span>Assembly & packing labor</h3><small>People × hours per run at Bs ${nf(pl.laborRate,2)}/h (overtime Bs ${nf(pl.otRate,2)}), or Bs per unit</small></div><button class="btn sm primary" data-act="addLabor">+ Add</button></div>
        <div class="scroll"><table class="t" style="min-width:560px"><thead><tr><th>Task</th><th style="width:118px">Basis</th><th class="num" style="width:64px">People</th><th class="num" style="width:64px">Hours</th><th style="width:46px" title="Paid as overtime">O/T</th><th class="num" style="width:76px">Bs / unit</th><th class="num">/ unit</th><th style="width:30px"></th></tr></thead><tbody>
        ${cur.labor.map(l => `<tr><td>${I(`${pid}.labor.${l.l.id}.name`, l.l.name)}</td><td>${SEL(`${pid}.labor.${l.l.id}.basis`, l.l.basis, [['run','people × hours'],['unit','Bs per unit']])}</td>
          ${l.l.basis==='unit' ? `<td></td><td></td><td></td><td>${I(`${pid}.labor.${l.l.id}.unitCost`, l.l.unitCost, {t:'n'})}</td>`
            : `<td>${I(`${pid}.labor.${l.l.id}.people`, l.l.people, {t:'n'})}</td><td>${I(`${pid}.labor.${l.l.id}.hours`, l.l.hours, {t:'n'})}</td><td style="text-align:center">${CB(`${pid}.labor.${l.l.id}.overtime`, l.l.overtime, 'Overtime')}</td><td></td>`}
          <td class="num">${mny(l.perUnit)}</td><td><button class="iconbtn del" title="Remove" data-act="delRow" data-coll="labor" data-id="${l.l.id}">✕</button></td></tr>`).join('') || '<tr><td colspan="8" class="tiny" style="padding:10px">None</td></tr>'}
        </tbody><tfoot><tr><td colspan="6">Labor</td><td class="num">${mny(cur.laborCost)}</td><td></td></tr></tfoot></table></div></div>
    </div>`;
  } else if(tab === 'prices'){
    body = `<div class="panel">
      <h3>Price list <small>${s.sellWithFactura?'prices include IVA + IT':'before taxes (no factura)'}</small></h3>
      <div class="row" style="margin-bottom:12px;align-items:center">
        <div class="seg"><button class="${prod.pricingMode==='list'?'on':''}" data-act="pmode" data-v="list">Use main price ★</button><button class="${prod.pricingMode==='margin'?'on':''}" data-act="pmode" data-v="margin">Use target margin</button></div>
        ${F('Target margin %', I(`${pid}.targetMargin`, prod.targetMargin, {t:'n'}), 'max-width:130px')}
        <div class="sugg">Suggested at ${nf(prod.targetMargin,0)}%: <b>${mny(base.suggested)}</b></div>
      </div>
      <div class="scroll"><table class="t" style="min-width:620px"><thead><tr><th style="width:34px" title="Main price">★</th><th style="width:120px">Type</th><th>Name / customer</th><th class="num" style="width:90px">Min. qty</th><th class="num" style="width:100px">Price Bs</th><th style="width:200px">Margin</th><th class="num">Profit / unit</th><th style="width:30px"></th></tr></thead><tbody>
      ${base.priceRows.map(r => `<tr class="${r.p.main?'mainrow':''}"><td><input type="radio" name="mainp" data-act="mainPrice" data-id="${r.p.id}" ${r.p.main?'checked':''} title="Make this the main price"></td>
        <td>${SEL(`${pid}.prices.${r.p.id}.type`, r.p.type, PRICE_TYPES.map(t=>[t,t]))}</td><td>${I(`${pid}.prices.${r.p.id}.label`, r.p.label, {ph: r.p.type==='Cliente'?'Customer name':''})}</td>
        <td>${I(`${pid}.prices.${r.p.id}.minQty`, r.p.minQty, {t:'nn'})}</td><td>${I(`${pid}.prices.${r.p.id}.price`, r.p.price, {t:'n'})}</td>
        <td><div class="mbar"><div class="mfill ${mClass(r.margin)}" style="width:${r.margin<0?100:clamp(r.margin/0.5,0,1)*100}%"></div><span class="${mClass(r.margin)}">${pct(r.margin)}</span></div></td><td class="num">${mny(r.profit)}</td>
        <td><button class="iconbtn del" title="Remove" data-act="delRow" data-coll="prices" data-id="${r.p.id}">✕</button></td></tr>`).join('') || `<tr><td colspan="8"><div class="empty">No prices yet. Add one, or add the suggested price.</div></td></tr>`}
      </tbody></table></div>
      <div class="actions" style="margin-top:10px"><button class="btn sm primary" data-act="addPrice">+ Add price</button><button class="btn sm" data-act="addSuggested">+ Add suggested price</button><button class="btn sm" data-act="addTiers">+ Add standard price types</button></div>
      <div class="hint">★ marks the main price, used in the cards and the Overview.</div>
    </div>`;
  } else if(tab === 'whatif'){
    body = `<div class="grid2" style="grid-template-columns:1fr 1fr">
      <div class="panel"><h3>Move the sliders <button class="btn sm ghost" data-act="resetWhatIf">Reset</button></h3>
        ${SLIDERS.map(sl => `<div class="slider"><div class="top"><span>${sl.label}</span><b>${whatIf[sl.k]>0?'+':''}${whatIf[sl.k]}%${sl.k==='fx'?` → Bs ${nf(baseFx()*(1+whatIf.fx/100),2)}`:''}</b></div><input type="range" min="${sl.min}" max="${sl.max}" step="1" value="${whatIf[sl.k]}" data-w="${sl.k}"></div>`).join('')}
        <div class="hint">Nothing is saved: this only shows what would happen. Your price stays fixed so you see the effect on margin.</div></div>
      <div class="panel"><h3>Result</h3>
        <table class="cmp"><tr><th></th><th>Today</th><th>What-if</th></tr>
          <tr><td>Unit cost</td><td>${mny(base.unitCost)}</td><td>${mny(cur.unitCost)}</td></tr>
          <tr><td>Price</td><td>${mny(base.gross)}</td><td>${mny(cur.gross)}</td></tr>
          <tr><td>Margin</td><td>${pct(base.margin)}</td><td class="${mClass(cur.margin)}"><b>${pct(cur.margin)}</b></td></tr>
          <tr><td>Profit / unit</td><td>${mny(base.profit)}</td><td>${mny(cur.profit)}</td></tr></table>
        <div class="hint">To keep ${nf(prod.targetMargin,1)}% margin in this scenario, charge <b>${mny(cur.suggested)}</b>.</div>
        <h3 style="margin-top:16px">Cost per unit</h3>${breakdownHtml(cur)}</div></div>`;
  } else if(tab === 'order'){
    const U = num(prod.orderUnits); const matNeed = {}; let injH = 0;
    const partPlan = base.comps.filter(x => x.pc && x.pc.pieces > 0).map(x => {
      const pcs = U*num(x.c.qty); const preps = pcs*x.pc.prepsPerPiece; const hrs = x.pc.pieces ? x.pc.injHours*pcs/x.pc.pieces : 0; injH += hrs;
      x.pc.rec.forEach(r => { const kg = num(r.r.kgPerPrep)*preps; const k = r.r.materialId; matNeed[k] = matNeed[k] || {kg:0, cost:0, m:r.m}; matNeed[k].kg += kg; matNeed[k].cost += kg*r.price; });
      return {x, pcs, preps, hrs};
    });
    const matTot = Object.values(matNeed).reduce((a,m)=>a+m.cost,0);
    body = `<div class="panel" style="margin-bottom:14px"><div class="row" style="align-items:center">${F('Units to produce', I(`${pid}.orderUnits`, prod.orderUnits, {t:'n'}), 'max-width:180px')}
        <div class="sugg">Total cost <b>${money(U*base.unitCost,0)}</b></div><div class="sugg">Raw materials <b>${money(matTot,0)}</b></div><div class="sugg">Machine time <b>${nf(injH,1)} h</b> ≈ ${nf(injH/num(s.hoursPerDay||9),1)} days</div></div></div>
      ${partPlan.length ? `<div class="grid2"><div class="tw" style="margin:0"><div class="th"><h3>Parts to make</h3></div><table class="t"><thead><tr><th>Part</th><th class="num">Pieces</th><th class="num">Mixes</th><th class="num">Machine h</th></tr></thead><tbody>
        ${partPlan.map(p=>`<tr><td>${esc(p.x.part.name)}</td><td class="num">${nf(p.pcs,0)}</td><td class="num">${nf(p.preps,1)}</td><td class="num">${nf(p.hrs,1)}</td></tr>`).join('')}</tbody></table></div>
        <div class="tw" style="margin:0"><div class="th"><h3>Raw materials to buy</h3></div><table class="t"><thead><tr><th>Material</th><th class="num">kg</th><th class="num">25 kg bags</th><th class="num">Cost</th></tr></thead><tbody>
        ${Object.values(matNeed).map(m=>`<tr><td>${esc(m.m?m.m.name:'?')}</td><td class="num">${nf(m.kg,1)}</td><td class="num">${nf(m.kg/25,1)}</td><td class="num">${money(m.cost,0)}</td></tr>`).join('')}</tbody>
        <tfoot><tr><td colspan="3">Total</td><td class="num">${money(matTot,0)}</td></tr></tfoot></table></div></div>` : '<div class="empty">Add parts to plan an order.</div>'}`;
  } else {
    body = `<div class="grid2" style="grid-template-columns:1.1fr 1fr">
      <div class="panel"><h3>Where the cost goes <small>per unit</small></h3>${breakdownHtml(cur)}</div>
      <div class="panel"><h3>Parts <button class="btn sm ghost" data-act="tab" data-k="ptab" data-v="build">Edit →</button></h3>
        ${cur.comps.map(x => `<div class="kv"><span>${x.part?`<a data-act="openPart" data-id="${x.part.id}" data-var="${x.c.variantId||''}">${esc(x.part.name)}</a>`:'—'} ${num(x.c.qty)!==1?`× ${nf(num(x.c.qty),num(x.c.qty)%1?2:0)}`:''}${x.pc&&x.pc.variant?` <span class="tag">${esc(x.pc.vname)}</span>`:''}</span><span>${mny(x.sub)}</span></div>`).join('') || '<div class="tiny">No parts yet</div>'}
        <div class="kv"><span>Supplies & packaging</span><span>${mny(cur.extraCost)}</span></div>
        <div class="kv"><span>Assembly & packing labor</span><span>${mny(cur.laborCost)}</span></div>
        <div class="kv total"><span>Unit cost</span><span>${mny(cur.unitCost)}</span></div>
        <h3 style="margin-top:16px">Prices <button class="btn sm ghost" data-act="tab" data-k="ptab" data-v="prices">Edit →</button></h3>
        ${base.priceRows.slice(0,6).map(r => `<div class="kv"><span>${r.p.main?'★ ':''}${esc(r.p.type)}${r.p.label?' · '+esc(r.p.label):''}${has(r.p.minQty)?` (${nf(num(r.p.minQty),0)}+)`:''}</span><span>${mny(num(r.p.price))} <span class="mchip ${mClass(r.margin)}">${pct(r.margin,0)}</span></span></div>`).join('') || `<div class="tiny">No prices yet. Suggested at ${nf(prod.targetMargin,0)}%: ${mny(base.suggested)}</div>`}
      </div></div>
    ${nIss ? `<div class="panel" style="margin-bottom:14px"><h3>To check <small>${nIss}</small></h3><div class="issues">${iss.map(i=>issueHtml(i, i.partId?`<button class="btn sm go" data-act="openPart" data-id="${i.partId}">Open part</button>`:'')).join('')}</div></div>` : ''}
    <div class="panel"><h3>Notes</h3><textarea class="notes" data-b="${pid}.notes" data-t="s" placeholder="Customer, colors, notes…">${esc(prod.notes)}</textarea>
      <div class="hint">Break-even: ${cur.breakEven===null?'set fixed costs / month in Parts & costs':cur.breakEven===Infinity?'never at this price':nf(cur.breakEven,0)+' units per month'} · machine time per unit ${nf(base.comps.reduce((a,x)=>a+(x.pc&&x.pc.pieces?x.pc.injHours/x.pc.pieces*num(x.c.qty):0),0)*3600,1)} s${has(prod.sheetCost)?` · cost in old sheet ${mny(num(prod.sheetCost))}`:''}</div></div>`;
  }
  return head + (wa ? `<div class="banner info"><span>🧪</span><span><b>What-if scenario on.</b> Figures compare with today.</span><span class="sp"></span><button class="btn sm" data-act="resetWhatIf">Reset</button></div>` : '') + cards + tabBar + body;
}

/* ---------- Part ---------- */
function partView(){
  const part = byId(state.parts, state.activePart) || state.parts[0];
  if(!part) return header({title:'Parts'}) + `<div class="empty"><h2>No parts yet</h2><button class="btn primary" data-act="newPart">+ New part</button></div>`;
  state.activePart = part.id;
  const ctx = makeCtx(); if(ui.recipeVar && !getVar(part, ui.recipeVar)) ui.recipeVar = null;
  const c = partCalc(part, ctx, ui.recipeVar); const pp = `parts.${part.id}`; const rp = c.variant ? `${pp}.variants.${c.variant.id}` : pp;
  const usedIn = state.products.filter(p => p.components.some(k => k.partId === part.id));
  const matOpts = [['','— choose —'], ...state.materials.map(m => [m.id, m.name])];
  const mcOpts = [['','— choose machine —'], ...state.machines.map(m => [m.id, m.name])];
  const iss = partIssues(part, c);
  const kgPrep = c.rec.map(x=>x.r).reduce((a,r)=>a+num(r.kgPerPrep),0);
  const tab = ui.parttab;
  const head = header({crumb:`<a data-act="view" data-v="resumen">Overview</a> / Parts`,
    titleInput:`<input class="pname" data-b="${pp}.name" data-t="s" value="${esc(part.name)}" placeholder="Part name" title="Click to rename">`,
    sub:`Used in: ${usedIn.map(p=>{ const vs = [...new Set(p.components.filter(k=>k.partId===part.id).map(k=>getVar(part,k.variantId)?.name||'Standard'))];
      return `<a data-act="openProduct" data-id="${p.id}">${esc(p.name)}</a>${vs.length===1&&vs[0]==='Standard'?'':` <span class="tiny" style="display:inline">(${esc(vs.join(', '))})</span>`}`; }).join(', ') || '<span class="wrn">no product yet</span>'}`,
    actions:`<div class="menu"><button class="btn">More ▾</button><div class="menu-p"><button data-act="dupPart">⧉ Duplicate part</button><button class="danger" data-act="delPart">Delete part</button></div></div>`});
  const cards = `<div class="cards">
    <div class="card hl"><div class="k">Cost per piece${c.variant?' · '+esc(c.vname):''}</div><div class="v">${mny(c.perPiece)}</div><div class="s">run total ${money(c.total)}</div></div>
    <div class="card"><div class="k">Pieces per run</div><div class="v">${nf(c.pieces,0)}</div><div class="s">${nf(c.batchKg,1)} kg ÷ ${nf(num(part.weightKg),3)} kg each</div></div>
    <div class="card"><div class="k">Material per kg</div><div class="v">${mny(c.kgCost)}</div><div class="s">${nf(kgPrep,2)} kg per mix × ${nf(num(part.preps),2)} mixes</div></div>
    <div class="card"><div class="k">Machine output</div><div class="v">${c.pph?nf(c.pph,0)+' / h':'—'}</div><div class="s">${nf(c.injHours,1)} h per run${c.machine?' on '+esc(c.machine.name):''}</div></div>
  </div>`;
  const tabBar = tabs('parttab', [['recipe','Recipe',(part.variants||[]).length?`${(part.variants||[]).length+1} versions`:''],['setup','Machine & process'],['costs','Cost per run']]);
  let body = '';
  if(tab === 'setup'){
    body = `<div class="grid2">
      <div class="panel"><h3><span class="step">A</span>Machine & molding</h3><div class="fgrid f2">
        ${F('Machine', SEL(`${pp}.machineId`, part.machineId, mcOpts))}${F('Code', I(`${pp}.code`, part.code))}
        ${F('Weight per piece (kg)', I(`${pp}.weightKg`, part.weightKg, {t:'n'}))}${F('Cycle time (seconds)', I(`${pp}.cycleSec`, part.cycleSec, {t:'n'}))}
        ${F('Cavities in the mold', I(`${pp}.cavities`, part.cavities, {t:'n'}))}${!num(part.cycleSec) ? F('Injection hours per run', I(`${pp}.injHoursManual`, part.injHoursManual, {t:'nn'})) : '<div></div>'}
      </div></div>
      <div class="panel"><h3><span class="step">B</span>Mixing & people</h3><div class="fgrid f2">
        ${F('Mixes (preparadas) per run', I(`${pp}.preps`, part.preps, {t:'n'}))}${F('People at the machine', I(`${pp}.injPeople`, part.injPeople, {t:'n'}))}
        ${F('People mixing', I(`${pp}.mixPeople`, part.mixPeople, {t:'n'}))}${F('Mixing hours per run', I(`${pp}.mixHours`, part.mixHours, {t:'n'}))}
        ${num(c.mr.mold) ? F(`Pieces per mold setup (change costs Bs ${nf(num(c.mr.mold),0)})`, I(`${pp}.unitsPerSetup`, part.unitsPerSetup, {t:'n'})) : '<div class="hint" style="align-self:end">No mold-change cost on this machine.</div>'}
      </div></div></div>
    <div class="panel"><h3>Notes</h3><textarea class="notes" data-b="${pp}.notes" data-t="s">${esc(part.notes)}</textarea></div>`;
  } else if(tab === 'costs'){
    body = `<div class="tw"><div class="th"><div><h3>Cost per run</h3><small>Calculated from the standard rates (Settings, Machines, Overhead). Add an extra cost only if this part has something special.</small></div><button class="btn sm" data-act="addPartExtra">+ Extra cost</button></div>
      <div class="scroll"><table class="t" style="min-width:720px"><thead><tr><th>Cost</th><th>How it's calculated</th><th class="num">Per run</th><th class="num">Per piece</th><th style="width:30px"></th></tr></thead><tbody>
      <tr><td>Raw materials</td><td class="formula">${nf(c.batchKg,1)} kg, ${pct(1-ctx.pl.lossFactor,2)} lost as scrap</td><td class="num">${money(c.cats.mat)}</td><td class="num">${mny(c.pieces?c.cats.mat/c.pieces:0)}</td><td></td></tr>
      ${c.steps.map(st => st.x ? `<tr class="sub"><td>${I(`${pp}.extraCosts.${st.x.id}.name`, st.x.name)}</td><td><div class="row" style="gap:6px;flex-wrap:nowrap">${SEL(`${pp}.extraCosts.${st.x.id}.basis`, st.x.basis, [['run','Bs per run'],['pc','Bs per piece'],['h','Bs per machine-h']])}${I(`${pp}.extraCosts.${st.x.id}.cost`, st.x.cost, {t:'n'})}</div></td>
          <td class="num">${money(st.v)}</td><td class="num">${mny(c.pieces?st.v/c.pieces:0)}</td><td><button class="iconbtn del" data-act="delRow" data-coll="extraCosts" data-id="${st.x.id}">✕</button></td></tr>`
        : `<tr><td>${st.name}</td><td class="formula">${st.f}</td><td class="num">${money(st.v)}</td><td class="num">${mny(c.pieces?st.v/c.pieces:0)}</td><td></td></tr>`).join('')}
      </tbody><tfoot><tr><td colspan="2">Run total ÷ ${nf(c.pieces,1)} pieces</td><td class="num">${money(c.total)}</td><td class="num">${mny(c.perPiece)}</td><td></td></tr></tfoot></table></div></div>`;
  } else {
    body = `<div class="tw"><div class="th"><div><h3>Recipe for one mix (preparada)</h3><small>Prices come from Raw materials. Make a version for each color or alternative mix; each product chooses its version.</small></div><button class="btn sm primary" data-act="addRecipe">+ Add material</button></div>
      <div class="vbar">
        <div class="seg"><button class="${!c.variant?'on':''}" data-act="recipeVar" data-id="">Standard</button>${(part.variants||[]).map(v => `<button class="${c.variant&&c.variant.id===v.id?'on':''}" data-act="recipeVar" data-id="${v.id}">${esc(v.name)||'Untitled'}</button>`).join('')}</div>
        <button class="btn sm" data-act="newVariant">+ New version</button>
        ${c.variant ? `<span class="field" style="width:190px">${I(`${rp}.name`, c.variant.name, {ph:'Version name, e.g. Azul'})}</span><button class="btn sm danger" data-act="delVariant">Delete version</button>
          <span class="tiny" style="display:inline">${mny(c.perPiece)} / piece vs standard ${mny(partCalc(part, ctx).perPiece)}</span>` : ''}
      </div>
      <div class="scroll"><table class="t" style="min-width:760px"><thead><tr><th>Raw material</th><th class="num" style="width:96px">kg / mix</th><th style="width:150px">Share</th><th class="num">kg / run</th><th class="num">Bs / kg</th><th class="num" style="width:110px" title="Only for a one-off price">Special Bs/kg</th><th class="num">Cost / run</th><th style="width:60px"></th></tr></thead><tbody>
      ${c.rec.map(x => { const sh = kgPrep ? num(x.r.kgPerPrep)/kgPrep : 0; return `<tr><td>${SEL(`${rp}.recipe.${x.r.id}.materialId`, x.r.materialId, matOpts)}</td><td>${I(`${rp}.recipe.${x.r.id}.kgPerPrep`, x.r.kgPerPrep, {t:'n'})}</td>
        <td><div class="mbar"><div class="mfill up" style="width:${sh*100}%"></div><span>${pct(sh,1)}</span></div></td><td class="num">${nf(x.kgRun,2)}</td><td class="num">${mny(x.lib)}</td>
        <td>${I(`${rp}.recipe.${x.r.id}.priceOverride`, x.r.priceOverride, {t:'nn', ph:'—', cls:x.isOv?'ov':''})}</td><td class="num"><b>${money(x.cost)}</b></td>
        <td class="c"><button class="iconbtn" title="Duplicate" data-act="dupRow" data-coll="recipe" data-id="${x.r.id}">⧉</button><button class="iconbtn del" title="Remove" data-act="delRow" data-coll="recipe" data-id="${x.r.id}">✕</button></td></tr>`; }).join('') || '<tr><td colspan="8" class="tiny" style="padding:10px">No materials yet</td></tr>'}
      </tbody><tfoot><tr><td>Per mix</td><td class="num">${nf(kgPrep,2)} kg</td><td></td><td class="num">${nf(c.batchKg,1)} kg</td><td colspan="2"></td><td class="num">${money(c.cats.mat)}</td><td></td></tr></tfoot></table></div></div>`;
  }
  const notes = part.notes && tab !== 'setup' ? `<div class="banner info"><span>ℹ</span><span>${esc(part.notes)}</span></div>` : '';
  return head + cards + (iss.length ? `<div class="issues" style="margin-bottom:14px">${iss.map(i=>issueHtml(i, i.check?`<button class="btn sm go" data-act="okCheck" data-t="${esc(i.t)}">Confirmed</button>`:'')).join('')}</div>` : '') + notes + tabBar + body;
}

/* ---------- Materials ---------- */
function materialsView(){
  const ctx = makeCtx();
  const uses = id => state.parts.filter(p => (p.recipe||[]).concat(...(p.variants||[]).map(v=>v.recipe)).some(r => r.materialId===id)).length;
  return `<div class="tw"><div class="th"><div><h3>Materials</h3><small>Click a row's ▸ to see or add purchases.</small></div><button class="btn primary" data-act="addMaterial">+ Add material</button></div>
  <div class="scroll"><table class="t" style="min-width:1000px"><thead><tr><th style="width:28px"></th><th>Material</th><th style="width:120px">Group</th><th style="width:170px">Price to use</th><th class="num">Bs / kg</th><th class="num">Purchases</th><th class="num">Used in</th><th>Note</th><th style="width:30px"></th></tr></thead><tbody>
  ${state.materials.map(m => { const mp = `materials.${m.id}`; const p = matPrice(m, ctx); const open = ui.openMat === m.id;
    return `<tr><td><button class="iconbtn" data-act="toggleMat" data-id="${m.id}">${open?'▾':'▸'}</button></td><td>${I(`${mp}.name`, m.name)}</td><td>${SEL(`${mp}.group`, m.group, MAT_GROUPS.map(g=>[g,g]))}</td>
      <td>${SEL(`${mp}.basis`, m.basis, [['latest','Latest purchase'],['average','Average of purchases'],['selected','Chosen purchase']])}</td>
      <td class="num"><b class="${p===0?'down':''}">${mny(p)}</b>${m.needsPrice?'<span class="tiny wrn">from old sheet</span>':''}</td><td class="num">${m.purchases.length}</td><td class="num">${uses(m.id)} parts</td>
      <td>${I(`${mp}.note`, m.note)}</td><td><button class="iconbtn del" data-act="delMaterial" data-id="${m.id}">✕</button></td></tr>
      ${open ? `<tr><td></td><td colspan="8" style="background:#fafcfb;padding:8px 8px 12px">
        <table class="t"><thead><tr>${m.basis==='selected'?'<th style="width:28px">Use</th>':''}<th style="width:130px">Date</th><th>Supplier / origin</th><th style="width:150px">Type</th><th>Price details</th><th style="width:60px" title="Bought con factura">Factura</th><th class="num" style="width:90px">Qty kg</th><th class="num">Bs / kg</th><th style="width:30px"></th></tr></thead><tbody>
        ${m.purchases.map(pu => { const pp = `${mp}.purchases.${pu.id}`; const v = purchaseBs(pu, baseFx());
          const det = pu.origin==='import' ? `<div class="row" style="gap:6px;flex-wrap:nowrap">${F('US$/ton', I(`${pp}.usdPerTon`, pu.usdPerTon, {t:'n'}))}${F('Tons', I(`${pp}.tons`, pu.tons, {t:'n'}))}${F('Freight/intern. US$', I(`${pp}.internUsd`, pu.internUsd, {t:'n'}))}${F('GA %', I(`${pp}.gaPct`, pu.gaPct, {t:'n'}))}${F('Other Bs', I(`${pp}.otherBs`, pu.otherBs, {t:'n'}))}${F('Rate paid', I(`${pp}.fxPaid`, pu.fxPaid, {t:'nn', ph:'today'}))}</div>`
            : pu.origin==='produced' ? `<div class="row" style="gap:6px;flex-wrap:nowrap">${F('Scrap Bs/kg', I(`${pp}.scrapBs`, pu.scrapBs, {t:'n'}))}${F('Processing Bs/kg', I(`${pp}.processBs`, pu.processBs, {t:'n'}))}</div>`
            : `<div class="row" style="gap:6px;flex-wrap:nowrap">${F('Price Bs/kg', I(`${pp}.priceBs`, pu.priceBs, {t:'n'}))}</div>`;
          return `<tr>${m.basis==='selected'?`<td><input type="radio" name="sel_${m.id}" data-act="selPurchase" data-mid="${m.id}" data-id="${pu.id}" ${m.selectedId===pu.id?'checked':''}></td>`:''}
            <td>${I(`${pp}.date`, pu.date, {type:'date'})}</td><td>${I(`${pp}.supplier`, pu.supplier, {ph:'Supplier A, Argentina, Brasil…'})}</td>
            <td>${SEL(`${pp}.origin`, pu.origin, Object.entries(ORIGINS))}</td><td>${det}</td><td style="text-align:center">${CB(`${pp}.factura`, pu.factura)}</td><td>${I(`${pp}.qtyKg`, pu.qtyKg, {t:'nn'})}</td>
            <td class="num"><b>${mny(v)}</b></td><td><button class="iconbtn del" data-act="delPurchase" data-mid="${m.id}" data-id="${pu.id}">✕</button></td></tr>`; }).join('')}
        </tbody></table>
        <div class="actions" style="margin-top:8px"><button class="btn sm primary" data-act="addPurchase" data-mid="${m.id}" data-o="local">+ Local purchase</button><button class="btn sm" data-act="addPurchase" data-mid="${m.id}" data-o="import">+ Import</button><button class="btn sm" data-act="addPurchase" data-mid="${m.id}" data-o="produced">+ Produced in-house</button>
        <span class="tiny" style="margin-left:8px">"Latest" = the last row. "Average" weighs by kg when every row has a quantity.</span></div></td></tr>` : ''}`; }).join('')}
  </tbody></table></div></div>`;
}

/* ---------- Machines ---------- */
function machinesView(){
  const pl = plant();
  const uses = id => state.parts.filter(p => p.machineId === id).length;
  return `<div class="banner info"><span>⚡</span><span>Electricity for machines: Bs ${nf(pl.elecMachines,0)} / month (bill Bs ${nf(num(S().elecBill),0)} × ${nf(num(S().elecCompanyPct),0)}% yours × ${nf(num(S().elecMachinesPct),0)}% machines), split by kW × hours each machine works (${nf(num(S().hoursPerDay),0)} h + ${nf(num(S().overtimeHoursDay),2)} h overtime a day, at ${nf(num(S().machineUsePct),0)}% use).</span></div>
  <div class="tw"><div class="th"><div><h3>Injection machines</h3><small>Depreciation = value ÷ useful life hours, or type Bs/h directly.</small></div><button class="btn primary" data-act="addMachine">+ Add machine</button></div>
  <div class="scroll"><table class="t" style="min-width:1280px"><thead><tr><th>Machine</th><th class="num" style="width:70px">Tons</th><th class="num" style="width:80px" title="Motor kW (HP × 0.746)">Power kW</th><th style="width:70px" title="Does not work the overtime shift (17:45–20:30)">Stops 17:30</th><th class="num">h / month</th><th class="num" style="width:100px">Value Bs</th><th class="num" style="width:90px">Life h</th><th class="num" style="width:85px">Deprec. Bs/h</th><th class="num" style="width:85px">Maint. Bs/h</th><th class="num" style="width:95px" title="Cost of one mold change on this machine">Mold change Bs</th><th class="num">Electricity</th><th class="num">Overhead</th><th class="num">Total / h</th><th class="num">Parts</th><th>Note</th><th style="width:30px"></th></tr></thead><tbody>
  ${state.machines.map(m => { const r = pl.mach[m.id]; const mp = `machines.${m.id}`; const calcDep = num(m.value)>0&&num(m.lifeHours)>0 ? num(m.value)/num(m.lifeHours) : 0;
    return `<tr><td>${I(`${mp}.name`, m.name)}</td><td>${I(`${mp}.tons`, m.tons, {t:'nn'})}</td><td>${I(`${mp}.powerWeight`, m.powerWeight, {t:'n'})}</td><td style="text-align:center">${CB(`${mp}.noOvertime`, m.noOvertime, 'No overtime shift')}</td><td class="num">${nf(r.hours,0)}</td>
      <td>${I(`${mp}.value`, m.value, {t:'nn'})}</td><td>${I(`${mp}.lifeHours`, m.lifeHours, {t:'n'})}</td>
      <td>${I(`${mp}.depManual`, m.depManual, {t:'nn', ph:nf(calcDep,2)})}</td><td>${I(`${mp}.maintPerHour`, m.maintPerHour, {t:'n'})}</td><td>${I(`${mp}.moldChangeBs`, m.moldChangeBs, {t:'n'})}</td>
      <td class="num">${nf(r.energy,2)}</td><td class="num">${nf(r.overhead,2)}</td><td class="num"><b>Bs ${nf(r.total,2)}</b></td><td class="num">${uses(m.id)}</td>
      <td>${I(`${mp}.note`, m.note)}</td><td><button class="iconbtn del" data-act="delMachine" data-id="${m.id}">✕</button></td></tr>`; }).join('')}
  </tbody></table></div></div>
  <div class="hint">Labor isn't in this table: it's charged per person-hour (Bs ${nf(pl.laborRate,2)}/h) using the people you set on each part.</div>`;
}

/* ---------- Overhead ---------- */
function overheadView(){
  const pl = plant();
  return `<div class="cards">
    <div class="card"><div class="k">Overhead per month</div><div class="v">${money(pl.ohTotal,0)}</div><div class="s">${state.overhead.filter(o=>has(o.amount)).length} of ${state.overhead.length} items known · blank = not counted</div></div>
    <div class="card"><div class="k">Machine hours / month</div><div class="v">${nf(pl.totalMachHours,0)}</div><div class="s">${state.machines.length} machines × ${nf(pl.machHours,0)} h</div></div>
    <div class="card hl"><div class="k">Overhead per machine-hour</div><div class="v">Bs ${nf(pl.ohRate,2)}</div><div class="s">added to every part</div></div>
    <div class="card"><div class="k">Payroll (in labor rate)</div><div class="v">${money(num(S().payroll),0)}</div><div class="s">not repeated here</div></div>
  </div>
  <div class="tw"><div class="th"><h3>Monthly items</h3><button class="btn primary" data-act="addOverhead">+ Add item</button></div>
  <table class="t"><thead><tr><th>Item</th><th class="num" style="width:140px">Bs / month</th><th>Note</th><th style="width:30px"></th></tr></thead><tbody>
  ${state.overhead.map(o => `<tr><td>${I(`overhead.${o.id}.name`, o.name)}</td><td>${I(`overhead.${o.id}.amount`, o.amount, {t:'nn', ph:'unknown'})}</td><td>${I(`overhead.${o.id}.note`, o.note)}</td><td><button class="iconbtn del" data-act="delOverhead" data-id="${o.id}">✕</button></td></tr>`).join('')}
  <tr><td>Electricity not used by machines (lights, mixers, compressors)</td><td class="num">${nf(pl.elecRest,2)}</td><td class="tiny">Automatic, from Settings → Electricity</td><td></td></tr>
  </tbody><tfoot><tr><td>Total</td><td class="num">${money(pl.ohTotal,2)}</td><td></td><td></td></tr></tfoot></table></div>
  <div class="hint">Empty items are highlighted. Salaries are already in the labor rate; only add staff here if they are NOT part of the Bs ${nf(num(S().payroll),0)} payroll.</div>`;
}

/* ---------- Settings ---------- */
function settingsView(){
  const s = S(); const pl = plant();
  return `<div class="panel" style="margin-bottom:14px"><h3>Dollar <small>imports are paid in US$, local purchases in Bs</small></h3>
    <div class="fgrid">${F('Market Bs / US$', I('settings.fxMarket', s.fxMarket, {t:'n'}))}${F('Rate date', I('settings.fxDate', s.fxDate, {type:'date'}))}${F(`Automatic (${esc(s.fxOfficialDate||'—')})`, `<input value="${nf(num(s.fxOfficial),2)}" disabled title="${esc(s.fxSource||'')}">`)}${F('Use for costing', SEL('settings.fxUse', s.fxUse, [['official','Automatic rate'],['market','My own rate']]))}</div>
    <div class="hint">The automatic rate comes from ExchangeRate-API and updates each time you open the app. Import purchases without a "rate paid" follow it every day.</div></div>
  <div class="panel" style="margin-bottom:14px"><h3>Labor <small>= Bs ${nf(pl.laborRate,2)} per person-hour</small></h3>
    <div class="fgrid">${F('Total payroll / month Bs', I('settings.payroll', s.payroll, {t:'n'}))}${F('People', I('settings.people', s.people, {t:'n'}))}${F('Hours per day', I('settings.hoursPerDay', s.hoursPerDay, {t:'n'}))}${F('Working days / month', I('settings.daysPerMonth', s.daysPerMonth, {t:'n'}))}</div>
    <div class="fgrid" style="margin-top:10px">${F('Overtime pay ×', I('settings.overtimeMult', s.overtimeMult, {t:'n'}))}${F('Machine overtime h / day', I('settings.overtimeHoursDay', s.overtimeHoursDay, {t:'n'}))}<div></div><div></div></div>
    <div class="hint">Bs ${nf(num(s.payroll),0)} ÷ ${nf(num(s.people),0)} people ÷ ${nf(pl.hoursMonth,0)} h (8:00–17:45 minus 45 min lunch = 9 h × ${nf(num(s.daysPerMonth),0)} days). Overtime (17:45–20:30, Saturdays) is paid double by law: Bs ${nf(pl.otRate,2)}/h.</div></div>
  <div class="panel" style="margin-bottom:14px"><h3>Machines & electricity</h3>
    <div class="fgrid">${F('Electricity bill / month Bs', I('settings.elecBill', s.elecBill, {t:'n'}))}${F('Your share of the bill %', I('settings.elecCompanyPct', s.elecCompanyPct, {t:'n'}))}${F('Used by injection machines %', I('settings.elecMachinesPct', s.elecMachinesPct, {t:'n'}))}${F('Machines working % of time', I('settings.machineUsePct', s.machineUsePct, {t:'n'}))}</div>
    <div class="hint">Your sheet split the bill 70% ISS / 30% Formetal. The rest of your share (lights, mixers, compressors) goes to overhead.</div></div>
  <div class="panel" style="margin-bottom:14px"><h3>Scrap</h3>
    <div class="fgrid">${F('Scrap %', I('settings.scrapPct', s.scrapPct, {t:'n'}))}${F('Scrap recovered %', I('settings.scrapRecoveryPct', s.scrapRecoveryPct, {t:'n'}))}<div></div><div></div></div></div>
  <div class="panel" style="margin-bottom:14px"><h3>Taxes</h3>
    <div class="fgrid" style="margin-bottom:10px">${F('IVA %', I('settings.ivaPct', s.ivaPct, {t:'n'}))}${F('IT %', I('settings.itPct', s.itPct, {t:'n'}))}<div></div><div></div></div>
    <div class="grid2" style="margin:0">
      <label class="check">${CB('settings.sellWithFactura', s.sellWithFactura)}<span><b>I sell with factura</b><small>Off: you mostly sell without factura. On: prices include IVA 13% + IT 3% (net = 84%).</small></span></label>
      <label class="check">${CB('settings.creditFiscal', s.creditFiscal)}<span><b>I recover crédito fiscal IVA</b><small>Materials marked as bought with factura are counted net of 13%.</small></span></label>
    </div></div>
  <div class="panel" style="margin-bottom:14px"><h3>Display & export</h3>
    <div class="fgrid">${F('Show money in', SEL('settings.displayCur', s.displayCur, [['BOB','Bolivianos (Bs)'],['USD','US dollars']]))}${F('CSV number format', SEL('settings.csvDecimal', s.csvDecimal, [['dot','1234.56 · comma-separated'],['comma','1234,56 · semicolon-separated']]))}<div></div><div></div></div></div>
  <div class="panel"><h3>Data</h3><p class="hint" style="margin-top:0">Saved automatically in this browser. Download a backup now and then, or to use another computer.</p>
    <div class="actions"><button class="btn" data-act="backup">⬇ Download backup</button><button class="btn" data-act="importJson">⬆ Import backup or product</button><button class="btn danger" data-act="resetData">Reload original data</button></div></div>`;
}

/* ============================================================
   Export / import
   ============================================================ */
function download(name, text, type){
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([text], {type})); a.download = name;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(()=>URL.revokeObjectURL(a.href), 1000);
}
const slug = s => String(s||'item').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/[^a-z0-9]+/g,'-').replace(/^-|-$/g,'');
function csvOut(rows){
  const comma = S().csvDecimal === 'comma', sep = comma ? ';' : ',';
  const cell = v => { if(typeof v === 'number'){ const t = (isFinite(v)?v:0).toFixed(4).replace(/\.?0+$/,''); return comma ? t.replace('.',',') : t; }
    const t = String(v ?? ''); return /[",;\n]/.test(t) ? '"' + t.replace(/"/g,'""') + '"' : t; };
  return '﻿' + rows.map(r => r.map(cell).join(sep)).join('\r\n');
}
function exportCsv(){
  const prod = byId(state.products, state.activeProduct); const c = productCalc(prod, makeCtx());
  const rows = [['Product', prod.name], ['Code', prod.sku], ['Units per run', c.run], ['Dollar Bs/US$', baseFx()], [], ['PARTS'], ['Part','Qty per unit','Cost per piece Bs','Subtotal Bs']];
  c.comps.forEach(x => rows.push([x.part?.name||'', num(x.c.qty), x.unit, x.sub]));
  c.comps.forEach(x => { if(!x.pc) return; const pc = x.pc;
    rows.push([], ['PART: ' + x.part.name + (pc.variant ? ' · ' + pc.vname : ''), 'Machine', pc.machine?.name||'', 'Weight kg', num(x.part.weightKg), 'Pieces per run', pc.pieces, 'Cost per piece', pc.perPiece], ['Raw material','kg per mix','kg per run','Bs/kg','Cost per run']);
    pc.rec.forEach(r => rows.push([r.m?.name||'', num(r.r.kgPerPrep), r.kgRun, r.price, r.cost]));
    rows.push(['Process cost','Calculation','Per run Bs']); pc.steps.forEach(st => rows.push([st.name, st.f, st.v]));
  });
  rows.push([], ['SUPPLIES'], ['Item','Qty per unit','Cost Bs','Per unit Bs']); c.extras.forEach(e => rows.push([e.x.name, num(e.x.qtyPerUnit), num(e.x.unitCost), e.sub]));
  rows.push([], ['LABOR'], ['Task','Basis','People','Hours','Per unit Bs']); c.labor.forEach(l => rows.push([l.l.name, l.l.basis, num(l.l.people), num(l.l.hours), l.perUnit]));
  rows.push([], ['SUMMARY (Bs)'], ['Parts', c.compCost], ['Supplies', c.extraCost], ['Labor', c.laborCost], ['Unit cost', c.unitCost], ['Main price', c.gross], ['Unit profit', c.profit], ['Margin %', c.margin*100],
    [], ['PRICES'], ['Type','Name / customer','Min qty','Price','Margin %','Profit']);
  c.priceRows.forEach(r => rows.push([r.p.type, r.p.label, has(r.p.minQty)?num(r.p.minQty):'', num(r.p.price), r.margin*100, r.profit]));
  download(slug(prod.name) + '-costeo.csv', csvOut(rows), 'text/csv;charset=utf-8'); toast('CSV downloaded');
}
function exportSummary(){
  const ctx = makeCtx();
  const rows = [['Product','Code','Parts','Unit cost Bs','Cost in sheet Bs','Main price Bs','Margin %','Profit per unit Bs']];
  state.products.forEach(p => { const c = productCalc(p, ctx); rows.push([p.name, p.sku, p.components.length, c.unitCost, has(p.sheetCost)?num(p.sheetCost):'', c.useList?c.gross:'', c.useList?c.margin*100:'', c.useList?c.profit:'']); });
  download('resumen-costos.csv', csvOut(rows), 'text/csv;charset=utf-8'); toast('CSV downloaded');
}
function exportJson(){
  const prod = byId(state.products, state.activeProduct);
  const parts = state.parts.filter(p => prod.components.some(c => c.partId === p.id));
  const matIds = new Set(parts.flatMap(p => p.recipe.map(r => r.materialId))), mcIds = new Set(parts.map(p => p.machineId));
  download(slug(prod.name) + '-costeo.json', JSON.stringify({type:'scz-costeo-product', version:4, product:prod, parts,
    materials:state.materials.filter(m=>matIds.has(m.id)), machines:state.machines.filter(m=>mcIds.has(m.id))}, null, 2), 'application/json');
  toast('JSON downloaded');
}
function backup(){ download('costeo-backup-' + today() + '.json', JSON.stringify(state, null, 2), 'application/json'); toast('Backup downloaded'); }
function importJson(file){
  const r = new FileReader();
  r.onload = () => { try{
    const d = JSON.parse(r.result);
    if(d.version >= 3 && Array.isArray(d.products) && Array.isArray(d.parts)){
      if(!confirm(`Replace all current data with this backup (${d.products.length} products, ${d.parts.length} parts)?`)) return;
      d.settings = Object.assign(seed().settings, d.settings); state = upgrade(d);
    } else if(d.type === 'scz-costeo-product' && d.version >= 3){
      const add = (coll, list) => (list||[]).forEach(x => { if(!byId(state[coll], x.id)) state[coll].push(x); });
      add('materials', d.materials); add('machines', d.machines); add('parts', d.parts);
      const p = JSON.parse(JSON.stringify(d.product)); p.id = uid(); state.products.push(p); state.activeProduct = p.id; state.view = 'products';
    } else throw new Error('This file is not a backup or product export from this version of the app.');
    save(); render(); toast('Imported');
  }catch(e){ alert('Could not import: ' + e.message); } };
  r.readAsText(file);
}

/* ============================================================
   Templates & events
   ============================================================ */
function toast(msg){ const t = document.getElementById('toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(t._h); t._h = setTimeout(()=>t.classList.remove('show'), 1800); }
function setPath(path, value){
  const tk = path.split('.'); let o = tk[0] === 'ui' ? ui : state;
  for(let i = tk[0] === 'ui' ? 1 : 0; i < tk.length - 1; i++){ o = Array.isArray(o) ? o.find(x => x.id === tk[i]) : o[tk[i]]; if(o == null) return; }
  o[tk[tk.length-1]] = value;
}
function coerce(el){ const t = el.dataset.t; if(t === 'b') return el.checked; if(t === 'n') return num(el.value); if(t === 'nn') return el.value.trim() === '' ? null : num(el.value); return el.value; }
const curProd = () => byId(state.products, state.activeProduct);
const curPart = () => byId(state.parts, state.activePart);
const go = () => { save(); render(); };
function partTemplate(name){
  return {id:uid(), name, code:'', machineId:state.machines[0]?.id||'', weightKg:0.5, cycleSec:60, cavities:1, injHoursManual:null, injPeople:1, mixPeople:1, mixHours:1, preps:2,
    moldType:'small', unitsPerSetup:10000, extraCosts:[], notes:'',
    recipe:[{id:uid(), materialId:'m_pp', kgPerPrep:50, priceOverride:null},{id:uid(), materialId:'m_mb', kgPerPrep:1, priceOverride:null},{id:uid(), materialId:'m_caco', kgPerPrep:0, priceOverride:null},{id:uid(), materialId:'m_pel', kgPerPrep:0, priceOverride:null}],
    checks:['New part: set machine, weight, cycle time, cavities, recipe and pieces per mold setup.']};
}
const stdPrices = () => [['Tienda'],['Crédito'],['Mayorista'],['Cantidad',1000]].map(([t,q],i) => ({id:uid(), type:t, label:'', minQty:q??null, price:0, main:i===0}));
const curRecipeOwner = () => { const p = curPart(); return getVar(p, ui.recipeVar) || p; };
const PARENT = {recipe:curRecipeOwner, extraCosts:curPart, components:curProd, extras:curProd, labor:curProd, prices:curProd};
const ACT = {
  view: el => { state.view = el.dataset.v; ui.search = ''; window.scrollTo(0,0); go(); },
  openProduct: el => { state.activeProduct = el.dataset.id; state.view = 'products'; window.scrollTo(0,0); go(); },
  openPart: el => { state.activePart = el.dataset.id; ui.recipeVar = el.dataset.var || null; state.view = 'parts'; window.scrollTo(0,0); go(); },
  cur: el => { S().displayCur = el.dataset.v; go(); },
  pmode: el => { curProd().pricingMode = el.dataset.v; go(); },
  resetWhatIf: () => { whatIf = {...ZERO_W}; render(); },
  newProduct: () => {
    const part = partTemplate('New product · body'); state.parts.unshift(part);
    const p = {id:uid(), name:'New product', sku:'', components:[{id:uid(), partId:part.id, qty:1, costOverride:null}],
      extras:[{id:uid(), name:'Label', qtyPerUnit:1, unitCost:0},{id:uid(), name:'Plastic film', qtyPerUnit:1, unitCost:0},{id:uid(), name:'Bag (1 per 20)', qtyPerUnit:0.05, unitCost:0}],
      labor:[{id:uid(), name:'Assembly & packing', basis:'run', people:1, hours:8, overtime:false, unitCost:0}],
      runUnits:null, pricingMode:'list', targetMargin:30, prices:stdPrices(), fixedMonthly:0, orderUnits:1000, sheetCost:null,
      notes:'Template: 1) open the body part (↗) and fill machine, weight, cycle, recipe; 2) add more parts (lid, handles…); 3) fill supplies and prices.'};
    state.products.unshift(p); state.activeProduct = p.id; state.view = 'products'; go();
    setTimeout(()=>{ const i = document.querySelector('.pname'); i && (i.focus(), i.select()); }); },
  newPartFor: () => { const prod = curProd(); const part = partTemplate(prod.name + ' · new part'); state.parts.unshift(part);
    prod.components.push({id:uid(), partId:part.id, qty:1, costOverride:null}); go(); toast('Part created: open it with ↗ to fill it in'); },
  dupProduct: () => { const src = curProd(); const p = JSON.parse(JSON.stringify(src)); p.id = uid(); p.name += ' (copy)'; p.sheetCost = null;
    ['components','extras','labor','prices'].forEach(k => p[k].forEach(x => x.id = uid()));
    state.products.splice(state.products.indexOf(src)+1, 0, p); state.activeProduct = p.id; go(); toast('Product duplicated (parts are shared)'); },
  delProduct: () => { const p = curProd(); if(!confirm(`Delete the product "${p.name}"? Its parts stay in the Parts list. This cannot be undone.`)) return;
    state.products = state.products.filter(x => x !== p); state.activeProduct = state.products[0]?.id; go(); toast('Product deleted'); },
  newPart: () => { const p = partTemplate('New part'); state.parts.unshift(p); state.activePart = p.id; state.view = 'parts'; go(); },
  dupPart: () => { const src = curPart(); const p = JSON.parse(JSON.stringify(src)); p.id = uid(); p.name += ' (copy)';
    p.recipe.forEach(x => x.id = uid()); p.extraCosts.forEach(x => x.id = uid()); state.parts.splice(state.parts.indexOf(src)+1, 0, p); state.activePart = p.id; go(); toast('Part duplicated'); },
  delPart: () => { const p = curPart(); const used = state.products.filter(x => x.components.some(c => c.partId === p.id));
    if(!confirm(`Delete the part "${p.name}"?${used.length ? `\nIt is used in: ${used.map(x=>x.name).join(', ')}. Those products will lose this part.` : ''}\nThis cannot be undone.`)) return;
    used.forEach(x => x.components = x.components.filter(c => c.partId !== p.id)); state.parts = state.parts.filter(x => x !== p); state.activePart = state.parts[0]?.id; go(); toast('Part deleted'); },
  okCheck: el => { const p = curPart(); p.checks = (p.checks||[]).filter(t => t !== el.dataset.t); go(); },
  addComp: () => { curProd().components.push({id:uid(), partId:'', qty:1, costOverride:null}); go(); },
  addExtra: () => { curProd().extras.push({id:uid(), name:'', qtyPerUnit:1, unitCost:0}); go(); },
  addLabor: () => { curProd().labor.push({id:uid(), name:'Assembly', basis:'run', people:1, hours:8, overtime:false, unitCost:0}); go(); },
  addPrice: () => { const p = curProd(); p.prices.push({id:uid(), type:'Lista', label:'', minQty:null, price:0, main:!p.prices.length}); go(); },
  addTiers: () => { const p = curProd(); const s = stdPrices(); if(p.prices.length) s.forEach(x => x.main = false); p.prices.push(...s); go(); },
  addSuggested: () => { const p = curProd(); const c = productCalc(p, makeCtx()); p.prices.push({id:uid(), type:'Lista', label:`Suggested ${nf(p.targetMargin,0)}%`, minQty:null, price:Math.round(c.suggested*100)/100, main:!p.prices.length}); go(); },
  mainPrice: el => { curProd().prices.forEach(x => x.main = x.id === el.dataset.id); curProd().pricingMode = 'list'; go(); },
  recipeVar: el => { ui.recipeVar = el.dataset.id || null; render(); },
  newVariant: () => { const p = curPart(); const src = curRecipeOwner(); p.variants = p.variants || [];
    const v = {id:uid(), name:'Version ' + (p.variants.length + 2), recipe: src.recipe.map(r => ({...r, id:uid()}))};
    p.variants.push(v); ui.recipeVar = v.id; go(); toast('New version: rename it and change the materials'); },
  delVariant: () => { const p = curPart(); const v = getVar(p, ui.recipeVar); if(!v) return;
    const used = state.products.filter(x => x.components.some(k => k.partId === p.id && k.variantId === v.id));
    if(!confirm(`Delete the recipe version "${v.name}"?${used.length ? `\n${used.map(x=>x.name).join(', ')} will go back to the Standard recipe.` : ''}`)) return;
    used.forEach(x => x.components.forEach(k => { if(k.partId === p.id && k.variantId === v.id) k.variantId = null; }));
    p.variants = p.variants.filter(x => x !== v); ui.recipeVar = null; go(); },
  addRecipe: () => { curRecipeOwner().recipe.push({id:uid(), materialId:'', kgPerPrep:0, priceOverride:null}); go(); },
  addPartExtra: () => { curPart().extraCosts.push({id:uid(), name:'Extra cost', basis:'run', cost:0}); go(); },
  delRow: el => { const owner = PARENT[el.dataset.coll](); owner[el.dataset.coll] = owner[el.dataset.coll].filter(x => x.id !== el.dataset.id);
    if(el.dataset.coll === 'prices' && owner.prices.length && !owner.prices.some(x=>x.main)) owner.prices[0].main = true; go(); },
  dupRow: el => { const owner = PARENT[el.dataset.coll](); const arr = owner[el.dataset.coll]; const i = arr.findIndex(x => x.id === el.dataset.id); if(i < 0) return; arr.splice(i+1, 0, {...arr[i], id:uid(), main:false}); go(); },
  toggleMat: el => { ui.openMat = ui.openMat === el.dataset.id ? null : el.dataset.id; render(); },
  addMaterial: () => { const m = {id:uid(), name:'New material', group:'Otro', unit:'kg', inclIva:false, basis:'latest', selectedId:null, needsPrice:false, note:'',
    purchases:[newPU()]};
    state.materials.push(m); ui.openMat = m.id; go(); },
  delMaterial: el => { const n = state.parts.filter(p => p.recipe.some(r => r.materialId === el.dataset.id)).length;
    if(!confirm(n ? `This material is used in ${n} parts; those recipe lines will lose their price. Delete anyway?` : 'Delete this material?')) return;
    state.materials = state.materials.filter(m => m.id !== el.dataset.id); go(); },
  addPurchase: el => { const m = byId(state.materials, el.dataset.mid);
    m.purchases.push({id:uid(), date:today(), supplier:'', origin:el.dataset.o, priceBs:0, usdPerTon:0, tons:27, internUsd:0, gaPct:0, otherBs:0, fxPaid:null, scrapBs:0, processBs:0, qtyKg:null, note:''});
    m.needsPrice = false; go(); },
  delPurchase: el => { const m = byId(state.materials, el.dataset.mid); if(m.purchases.length <= 1 && !confirm('Remove the only purchase? The material will have no price.')) return;
    m.purchases = m.purchases.filter(p => p.id !== el.dataset.id); go(); },
  selPurchase: el => { byId(state.materials, el.dataset.mid).selectedId = el.dataset.id; go(); },
  addMachine: () => { state.machines.push({id:uid(), name:'New machine', tons:null, powerWeight:1, value:null, lifeHours:25920, depManual:null, maintPerHour:0, moldChangeBs:0, noOvertime:false, note:''}); go(); },
  delMachine: el => { const n = state.parts.filter(p => p.machineId === el.dataset.id).length;
    if(!confirm(n ? `${n} parts run on this machine and will have no machine costs. Delete anyway?` : 'Delete this machine?')) return;
    state.machines = state.machines.filter(m => m.id !== el.dataset.id); go(); },
  addOverhead: () => { state.overhead.push({id:uid(), name:'', amount:null, note:''}); go(); },
  addTodo: () => { (state.todo = state.todo||[]).push({id:uid(), text:'', done:false}); go(); setTimeout(()=>{ const i = document.querySelectorAll('[data-b^="todo."][data-t="s"]'); i.length && i[i.length-1].focus(); }); },
  delTodo: el => { state.todo = state.todo.filter(t => t.id !== el.dataset.id); go(); },
  delOverhead: el => { state.overhead = state.overhead.filter(o => o.id !== el.dataset.id); go(); },
  resetData: () => { if(!confirm('Replace ALL current data with the original data? Your changes will be lost.')) return; state = seed(); whatIf = {...ZERO_W}; go(); toast('Data reloaded'); },
  tab: el => { ui[el.dataset.k] = el.dataset.v; window.scrollTo(0,0); render(); },
  fxMode: el => { S().fxUse = el.dataset.v; go(); },
  logout: () => window.dispatchEvent(new Event('app-logout')),
  exportCsv, exportJson, exportSummary, backup,
  importJson: () => document.getElementById('fileIn').click()
};
document.addEventListener('click', e => {
  const el = e.target.closest('[data-act]'); if(!el) return;
  if(el.tagName === 'TR' && e.target.closest('button,input,select,a')) return;
  const fn = ACT[el.dataset.act]; if(fn){ if(el.type !== 'radio') e.preventDefault(); fn(el); }
});
function markPrice(path){ // editing a purchase means the price was updated
  const m = path.match(/^materials\.([^.]+)\.purchases\./); if(m){ const mat = byId(state.materials, m[1]); if(mat) mat.needsPrice = false; }
}
document.addEventListener('input', e => {
  const t = e.target;
  if(t.dataset.w){ whatIf[t.dataset.w] = num(t.value); render(); return; }
  if(t.dataset.b && t.tagName !== 'SELECT' && !['checkbox','date'].includes(t.type)){
    setPath(t.dataset.b, coerce(t)); markPrice(t.dataset.b);
    if(t.dataset.b === 'settings.fxMarket') S().fxDate = today();
    if(!t.dataset.b.startsWith('ui.')) save(); render();
  }
});
document.addEventListener('change', e => {
  const t = e.target;
  if(t.dataset.b && (t.tagName === 'SELECT' || t.type === 'checkbox' || t.type === 'date')){
    setPath(t.dataset.b, coerce(t)); markPrice(t.dataset.b);
    if(!t.dataset.b.startsWith('ui.')) save(); render();
  }
});
document.getElementById('fileIn').addEventListener('change', e => { const f = e.target.files[0]; if(f) importJson(f); e.target.value = ''; });
/** Set the official rate read from the BCB; saves only when it changed. */
export function applyOfficialFx(rate, date, source, sourceUrl){
  if(!state || !(rate > 3 && rate < 100)) return;
  const s = S(); if(near(num(s.fxOfficial), rate) && s.fxOfficialDate === date && s.fxSource === source) return;
  s.fxSource = source || ''; s.fxSourceUrl = sourceUrl || '';
  const changed = !near(num(s.fxOfficial), rate);
  s.fxOfficial = rate; s.fxOfficialDate = date || today(); save(); render();
  if(changed && s.fxUse === 'official') toast(`Dollar updated: Bs ${nf(rate,2)} (${source})`);
}
export { render, seed, upgrade, toast };
