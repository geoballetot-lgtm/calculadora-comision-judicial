/* Read only the Gestiones worksheet. No workbook data leaves the browser. */
async function readGestiones(bytes){
  const view=new DataView(bytes), u16=i=>view.getUint16(i,true), u32=i=>view.getUint32(i,true);
  const decoder=new TextDecoder(), entries=new Map();
  let end=bytes.byteLength-22;
  while(end>=0 && end>=bytes.byteLength-65557 && u32(end)!==0x06054b50)end--;
  if(end<0 || u32(end)!==0x06054b50)throw Error('Se requiere un archivo .xlsx sin contraseña.');
  let pos=u32(end+16);
  for(let i=0;i<u16(end+10);i++){
    if(u32(pos)!==0x02014b50)throw Error('Archivo Excel dañado.');
    const name=decoder.decode(new Uint8Array(bytes,pos+46,u16(pos+28)));
    entries.set(name,pos);
    pos+=46+u16(pos+28)+u16(pos+30)+u16(pos+32);
  }
  async function part(name){
    const p=entries.get(name);
    if(p===undefined)throw Error('Falta una parte del Excel: '+name);
    const local=u32(p+42), start=local+30+u16(local+26)+u16(local+28);
    const size=u32(p+24), method=u16(p+10);
    if(size>64000000 || ![0,8].includes(method))throw Error('Hoja demasiado grande o compresión incompatible.');
    let stream=new Blob([new Uint8Array(bytes,start,u32(p+20))]).stream();
    if(method===8)stream=stream.pipeThrough(new DecompressionStream('deflate-raw'));
    const reader=stream.getReader();
    let total=0, text='';
    for(;;){
      const {value,done}=await reader.read();
      if(done)break;
      if((total+=value.length)>size){await reader.cancel();throw Error('Tamaño de hoja inválido.');}
      text+=decoder.decode(value,{stream:true});
    }
    const doc=new DOMParser().parseFromString(text+decoder.decode(),'application/xml');
    if(doc.querySelector('parsererror') || total!==size)throw Error('No se pudo leer la hoja Excel.');
    return doc;
  }
  const book=await part('xl/workbook.xml');
  const sheet=Array.from(book.querySelectorAll('sheet')).find(s=>norm(s.getAttribute('name'))==='GESTIONES');
  if(!sheet)throw Error('Falta la hoja Gestiones.');
  const links=await part('xl/_rels/workbook.xml.rels');
  const link=Array.from(links.querySelectorAll('Relationship')).find(r=>r.getAttribute('Id')===sheet.getAttribute('r:id'));
  const path=link?.getAttribute('Target')||'';
  const shared=entries.has('xl/sharedStrings.xml')?Array.from((await part('xl/sharedStrings.xml')).querySelectorAll('si'),s=>s.textContent):[];
  const doc=await part(path.startsWith('/')?path.slice(1):'xl/'+path);
  const epoch=/^(1|true)$/.test(book.querySelector('workbookPr')?.getAttribute('date1904'))?24107:25569;
  const columns=new Map(), records=[], seen=new Set();
  const aliases={
    'FECHA COMPROMISO':'GSTFECHACOMPROMISO','MONTO COMPROMISO':'MONTO',
    'ASESOR':'GESTOR','ID DE CLIENTE':'IDDEUDOR','OPERACION O EXPEDIENTE':'IDDEUDA',
    'CODIGO':'GSTCODIGO'
  };
  let incomplete=0;
  for(const row of doc.querySelectorAll('sheetData > row')){
    const data={};
    for(const cell of row.children){
      const col=cell.getAttribute('r')?.match(/^[A-Z]+/)?.[0];
      const type=cell.getAttribute('t');
      const raw=cell.querySelector('v')?.textContent??'';
      const value=type==='inlineStr'?cell.querySelector('is')?.textContent:type==='s'?shared[Number(raw)]:raw;
      data[col]=String(value??'').trim();
    }
    if(!columns.size){
      if(!Object.values(data).some(v=>['FECHA COMPROMISO','GSTFECHACOMPROMISO'].includes(norm(v))))continue;
      for(const [col,title] of Object.entries(data))columns.set(norm(title),col);
      for(const [name,alias] of Object.entries(aliases)){
        if(!columns.has(name)&&columns.has(alias))columns.set(name,columns.get(alias));
      }
      if(!columns.has('MONTO COMPROMISO')||!columns.has('ASESOR'))throw Error('Se requiere Monto compromiso o Monto y Asesor o Gestor.');
      continue;
    }
    const field=name=>data[columns.get(name)]||'';
    if(columns.has('GSTCODIGO')&&norm(field('GSTCODIGO'))!=='COMPROMISO')continue;
    const rawDate=field('FECHA COMPROMISO'), rawAmount=field('MONTO COMPROMISO');
    if(!rawDate&&!rawAmount&&norm(field('CODIGO'))!=='COMPROMISO')continue;
    const state=norm(field('ESTADO COMPROMISO')||field('ESTADO DEL COMPROMISO'));
    if(state&&!['ACTIVO','VIGENTE','PENDIENTE'].includes(state))continue;
    const due=commitmentDay(rawDate,epoch);
    const currency=norm(field('MONEDA')||'PEN');
    const value=rawAmount.replace(/^(?:S\/\.?|US\$|\$|USD|PEN)\s*/i,'');
    const number=/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(value)?value.replace(/,/g,''):value.replace(',','.');
    const usd=['USD','US$','$','DOLAR','DOLARES'].includes(currency);
    if(!due||!/^\d+(\.\d+)?$/.test(number)||!(Number(number)>0)||(!usd&&!['PEN','S/','S/.','SOL','SOLES'].includes(currency))){
      incomplete++;continue;
    }
    const uid=field('ID DE GESTION');
    if(uid&&seen.has(uid))continue;
    if(uid)seen.add(uid);
    records.push({due,FECHAPAGO:due,IDDEUDOR:field('ID DE CLIENTE'),documento:field('DOCUMENTO'),
      IDDEUDA:field('OPERACION O EXPEDIENTE'),GESTORGEST:field('ASESOR'),
      TOTALENSOLES:paymentInSoles({MONTO:number,MONEDA:usd?'USD':'PEN'}),NROCUOTA:field('NROCUOTA')});
  }
  if(!columns.size)throw Error('Falta Fecha compromiso o GstFechaCompromiso en Gestiones.');
  return {records,incomplete};
}

function commitmentDay(value,epoch){
  if(/^\d{5}(\.\d+)?$/.test(value))return new Date((Math.floor(Number(value))-epoch)*86400000).toISOString().slice(0,10);
  const parts=value.split(/[ T]/)[0].split(/[./-]/);
  if(parts.length!==3)return '';
  if(parts[0].length!==4)parts.reverse();
  const [year,month,day]=parts.map(Number);
  if(!(year>=1900&&year<=9999&&month>=1&&month<=12&&day>=1&&day<=31))return '';
  const d=new Date(Date.UTC(year,month-1,day));
  return d.getUTCMonth()===month-1?d.toISOString().slice(0,10):'';
}
function limaDay(){
  return new Intl.DateTimeFormat('sv-SE',{timeZone:'America/Lima',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());
}
function gestionesMatrix(matrix){
  const index=new Map();
  for(const row of matrix){
    const doc=id(get(row,'IDECLI')).replace(/^0+/,'');
    if(!doc)continue;
    for(const op of ['',id(get(row,'OPER ORIGINAL')),id(get(row,'OPER FINAL'))]){
      const k=doc+'|'+op;
      const prior=index.get(k);
      if(prior===undefined)index.set(k,row);
      else if(prior&&get(prior,'ID')!==get(row,'ID'))index.set(k,null);
    }
  }
  return row=>{
    const doc=row.documento.replace(/^0+/,'');
    return index.get(doc+'|'+row.IDDEUDA)||index.get(doc+'|');
  };
}
