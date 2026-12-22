"""Invented data for the "תובנות" checks: three closed months and part of December."""
INS_DEMO = r"""
D = blank(); D.cfg.start='2026-09-01'; D.cfg.people=['שי','שיראל']; D.cfg.me='שי'; D.cfg.pays=['מזומן','אשראי שי כאל'];
D.cfg.groups=[{id:'g1',name:'שוטף'},{id:'g2',name:'הכנסות'},{id:'g3',name:'דיור'},{id:'g4',name:'פנאי'}];
D.cfg.cats=[['c1','סופר','g1'],['c3','מסעדות','g4'],['c5','דלק ורכב','g1'],['c6','ביטוחים ותקשורת','g3'],['c7','ציוד לבית','g3'],['c4','משכנתא','g3','fixed'],['c2','משכורת','g2','income',14000],['c8','הכנסות נוספות','g2','income']]
  .map(([id,name,group,kind,budget])=>({id,name,group,kind:kind||'variable',budget:budget||0}));
D.fixed=[{id:'f1',name:'משכנתא',cat:'c4',amount:4000,day:10,freq:'m',from:'2026-12'},
  {id:'f2',xkey:'k2',xtype:'הוראת קבע',xlast:'2026-11',name:'סלקום אינטרנט',cat:'c6',amount:119,day:25,freq:'m',from:'2026-12'},
  {id:'f3',xkey:'k3',xtype:'עמלה',xlast:'2026-11',name:'דמי כרטיס כאל',cat:'c6',amount:19.9,day:2,freq:'m',from:'2026-12'},
  {id:'f4',xkey:'k4',xtype:'מנוי',xlast:'2026-11',name:'נטפליקס',cat:'c6',amount:69.9,day:27,freq:'m',from:'2026-12'},
  {id:'f5',xkey:'k5',xtype:'מנוי',xlast:'2026-11',name:'ספוטיפיי',cat:'c6',amount:33.9,day:28,freq:'m',from:'2026-12'}];
D.closed={}; D.closedDet={};
const M = {
 '2026-09': {rest:[120,90,110,80,100,100], sup:[400,450,380,420,350,500], fuel:[300,280], net:99, home:[['מקרר',3200]]},
 '2026-10': {rest:[150,200,180,220,150,200,150,150], sup:[420,460,400,410,390,420], fuel:[310,300], net:99, home:[]},
 '2026-11': {rest:[200,220,180,210,190,200,150,130,160,160], sup:[600,650,620,580,600,550], fuel:[290,310], net:119, home:[['מדף',180]]}};
for (const m in M) { const x = M[m], mo = m.slice(5), L = [], p = (c,a,n) => L.push({c,a,n});
  p('c2',14000,`09/${mo} משכורת (מהבנק)`); p('c4',4000,`10/${mo} משכנתא (מהבנק)`); p('c6',x.net,`25/${mo} סלקום אינטרנט (מפירוט האשראי)`);
  p('c6',19.9,`02/${mo} דמי כרטיס כאל (מפירוט האשראי)`); p('c6',69.9,`27/${mo} נטפליקס (מפירוט האשראי)`); p('c6',33.9,`28/${mo} ספוטיפיי (מפירוט האשראי)`);
  p('c6',210,`15/${mo} ביטוח חיים (מהבנק)`);
  x.rest.forEach((a,i)=>p('c3',a,`${pad(i*2+3)}/${mo} מסעדה ${i%3?'(שי)':'(מפירוט האשראי)'}`)); x.sup.forEach((a,i)=>p('c1',a,`${pad(i*4+3)}/${mo} שופרסל (שיראל)`));
  x.fuel.forEach((a,i)=>p('c5',a,`${pad(i*12+4)}/${mo} פז (מפירוט האשראי)`)); x.home.forEach(([n,a])=>p('c7',a,`12/${mo} ${n} (שי)`));
  for (let i=0;i<9;i++) p('c3',18+i,`${pad(i*3+2)}/${mo} קפה (שי)`);
  D.closedDet[m]=L; D.closed[m]={}; for (const l of L) D.closed[m][l.c]=r2((D.closed[m][l.c]||0)+l.a); }
D.chat=[['2026-12-03',620,'שופרסל','c1'],['2026-12-07',640,'שופרסל','c1'],['2026-12-11',610,'שופרסל','c1'],['2026-12-15',650,'שופרסל','c1'],['2026-12-05',2600,'מסעדה יום הולדת','c3'],['2026-12-09',300,'פז','c5'],['2026-12-18',210,'מסעדה','c3']]
  .map(([date,amount,desc,cat],i)=>({id:'q'+i,date,time:'10:00',sender:'שי',person:'שי',text:amount+' '+desc,desc,amount,cat,pay:''}));
D.meta.lastImport={at:Date.parse('2026-12-18T20:00'),until:'2026-12-18 19:00',file:'x'}; D.meta.excelSync=Date.now(); D.meta.guideSeen=true;
S.month='2026-12'; S.view='home'; save(false); render();
"""
