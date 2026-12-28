// Rellena las plantillas originales de Corbella escribiendo en sus celdas
const Excel=(()=>{
const p2=n=>String(n).padStart(2,'0'),MESES='enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre'.split(' ')
const DIAS='Domingo Lunes Martes Miércoles Jueves Viernes Sábado'.split(' '),may=x=>x[0].toUpperCase()+x.slice(1)
const serie=x=>{const[y,m,d]=x.split('-').map(Number);return Date.UTC(y,m-1,d)/864e5+25569}
const xe=x=>String(x).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]))
// calc: la celda conserva su fórmula y se le pone el resultado
function pon(x,ref,v,calc){
 return x.replace(new RegExp(`<c r="${ref}"( s="\\d+")?[^>]*?(?:/>|>(.*?)</c>)`),(_,st='',dentro='')=>{
  const fo=calc?(dentro.match(/<f>.*?<\/f>/)||[''])[0]:''
  if(v===null||v===undefined||v==='')return`<c r="${ref}"${st}>${fo}</c>`
  if(typeof v==='number')return`<c r="${ref}"${st}>${fo}<v>${v}</v></c>`
  return calc?`<c r="${ref}"${st} t="str">${fo}<v>${xe(v)}</v></c>`:`<c r="${ref}"${st} t="inlineStr"><is><t>${xe(v)}</t></is></c>`})}
const sinCalculo=x=>x.replace(/(<c r="[A-Z]+\d+"(?: s="\d+")?)[^>]*>(<f>.*?<\/f>)<v>.*?<\/v><\/c>/g,'$1>$2</c>')
const cargaZip=()=>window.JSZip?Promise.resolve():new Promise((ok,no)=>{const s=document.createElement('script');s.src='jszip.min.js';s.onload=ok;s.onerror=no;document.head.append(s)})
async function abre(blob,hojas){await cargaZip();const z=await JSZip.loadAsync(blob),h={};for(const n of hojas)h[n]=await z.file(`xl/worksheets/sheet${n}.xml`).async('string');return[z,h]}
const cierra=(z,h)=>{for(const n in h)z.file(`xl/worksheets/sheet${n}.xml`,h[n]);return z.generateAsync({type:'blob',compression:'DEFLATE',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
// d: {empresa,persona,mes,hoy,turnos,notas(turnos),ausencia(dia),laborable(dia),festivos,jornada,cierre,min(momento),hm(momento)}
async function jornada(blob,d){
 const[Y,M]=d.mes.split('-').map(Number),n=M+3,[z,h]=await abre(blob,[1,2,n]);let D=h[2],x=h[n]
 for(const[c,v]of[['C8',d.empresa.nombre],['C9',d.empresa.cif],['C10',d.empresa.centro],['C11',d.persona.nombre],['C12',Y],['C13',d.jornada],['C14','']])D=pon(D,c,v)
 const fe=d.festivos.filter(f=>f.fecha.startsWith(Y+'-')).slice(0,20)
 for(let i=0;i<20;i++){D=pon(D,'B'+(18+i),fe[i]?fe[i].nombre:'');D=pon(D,'C'+(18+i),fe[i]?serie(fe[i].fecha):'')}
 let ti=0,tj=0,tk=0,ex=0
 for(let i=1;i<=31;i++){const r=i+10;if(i>new Date(Y,M,0).getDate()){for(const c of'BCIJK')x=pon(x,c+r,'',1);continue}
  const dia=`${d.mes}-${p2(i)}`,del=d.turnos.filter(t=>t.dia===dia),au=d.laborable(dia)&&d.ausencia(dia),peso=t=>t.min||(t.e&&t.z?0:1)
  const dos=[...del].sort((a,b)=>peso(b)-peso(a)).slice(0,2).sort((a,b)=>(a.e||a.z).t-(b.e||b.z).t)
  const ob=[...d.notas(del),...del.filter(t=>!t.e||!t.z).map(t=>t.abierto?'Turno sin terminar':t.e?'Falta la salida':'Falta la entrada'),...del.filter(t=>!dos.includes(t)).map(t=>`Otro turno, no sumado: ${t.e?d.hm(t.e.t):'?'}-${t.z?d.hm(t.z.t):'?'}`)]
  if(au)x=pon(x,'D'+r,au)
  dos.forEach((t,j)=>{const[a,b]=j?['G','H']:['E','F'];if(t.e)x=pon(x,a+r,d.min(t.e.t)/1440);if(t.z)x=pon(x,b+r,d.min(t.z.t)/1440)})
  if(ob.length)x=pon(x,'L'+r,ob.join('. '))
  const I=dos.reduce((n,t)=>n+t.min,0)/1440,J=d.laborable(dia)&&!au?d.jornada/24:0,K=Math.round((I-J)*2400)/100
  ti+=I;tj+=J;tk+=K;ex+=Math.max(0,K)
  for(const[c,v]of[['B',serie(dia)],['C',fe.some(f=>f.fecha===dia)?'Festivo':DIAS[new Date(Y,M-1,i).getDay()]],['I',I],['J',J],['K',K]])x=pon(x,c+r,v,1)}
 for(const[c,v]of[['I42',ti],['J42',tj],['K42',Math.round(tk*100)/100],['K43',Math.round(ex*100)/100],['C6',d.empresa.nombre],['C7',d.empresa.cif],['C8',d.empresa.centro],['I6',d.persona.nombre],['I7',''],['I8',`${may(MESES[M-1])} ${Y}`]])x=pon(x,c,v,1)
 if(d.cierre)x=pon(x,'L42','Horas confirmadas por la empresa el '+d.cierre)
 h[2]=D;h[1]=h[1].replace(/ tabSelected="(1|true)"/,'');h[n]=x.replace(/<sheetView ([^>]*?) ?tabSelected="\w+"/,'<sheetView $1').replace(/<sheetView /,'<sheetView tabSelected="1" ')
 const wb=await z.file('xl/workbook.xml').async('string');z.file('xl/workbook.xml',wb.replace('activeTab="0"',`activeTab="${n-1}"`))
 return cierra(z,h)}
// d: {anio,festivos,gente:[{nombre,puesto,alta,vac,usados,asuntos}],ausencias:[{nombre,tipo,codigo,nota,desde,hasta,nat,lab}]}
async function vacaciones(blob,d){
 const[z,h]=await abre(blob,[2,3,4,5]);h[2]=pon(pon(h[2],'C6',+d.anio),'C7','Naturales');h[3]=sinCalculo(h[3]);h[4]=sinCalculo(h[4]);h[5]=sinCalculo(h[5])
 const fe=d.festivos.filter(f=>f.fecha.startsWith(d.anio+'-')).slice(0,30);for(let i=0;i<30;i++){h[2]=pon(h[2],'C'+(11+i),fe[i]?serie(fe[i].fecha):'');h[2]=pon(h[2],'D'+(11+i),fe[i]?fe[i].nombre:'')}
 for(let i=0;i<Math.max(3,d.gente.length)&&i<50;i++){const g=d.gente[i],r=9+i
  for(const[c,v]of g?[['B',g.nombre],['C',g.puesto],['D',g.alta?serie(g.alta):''],['F',g.vac]]:[...'BCDF'].map(c=>[c,'']))h[3]=pon(h[3],c+r,v)
  if(g&&!(g.alta>`${d.anio}-01-01`))for(const[c,v]of[['G',g.vac],['H',g.usados],['I',g.vac-g.usados],['J',g.asuntos]])h[3]=pon(h[3],c+r,v,1)}
 for(let i=0;i<Math.max(5,d.ausencias.length)&&i<500;i++){const v=d.ausencias[i],r=7+i
  for(const[c,w]of v?[['B',v.nombre],['C',v.tipo],['D',serie(v.desde)],['E',serie(v.hasta)],['I',v.nota]]:[...'BCDEI'].map(c=>[c,'']))h[4]=pon(h[4],c+r,w)
  if(v)for(const[c,w]of[['F',v.nat],['G',v.lab],['H',v.codigo]])h[4]=pon(h[4],c+r,w,1)}
 if(d.ausencias[0])h[5]=pon(h[5],'C6',+d.ausencias[0].desde.slice(5,7))
 return cierra(z,h)}
return{jornada,vacaciones}})()
