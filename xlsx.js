// Minimal .xlsx writer and reader (uncompressed zip), so the app works offline with no libraries.
const enc=new TextEncoder(), dec=new TextDecoder();
const CRC=Array.from({length:256},(_,n)=>{for(let k=0;k<8;k++)n=n&1?0xedb88320^(n>>>1):n>>>1;return n>>>0});
const crc32=b=>{let c=-1;for(const x of b)c=CRC[(c^x)&255]^(c>>>8);return(c^-1)>>>0};
function zip(files){
  const out=[],central=[];let off=0;
  const le=(...p)=>{const a=[];for(const[v,n]of p)for(let i=0;i<n;i++)a.push((v>>>(8*i))&255);return new Uint8Array(a)};
  for(const[name,text]of files){
    const n=enc.encode(name),d=enc.encode(text),c=crc32(d);
    const local=le([0x04034b50,4],[20,2],[0,2],[0,2],[0,2],[33,2],[c,4],[d.length,4],[d.length,4],[n.length,2],[0,2]);
    out.push(local,n,d);
    central.push(le([0x02014b50,4],[20,2],[20,2],[0,2],[0,2],[0,2],[33,2],[c,4],[d.length,4],[d.length,4],[n.length,2],[0,2],[0,2],[0,2],[0,2],[0,4],[off,4]),n);
    off+=local.length+n.length+d.length;
  }
  const size=central.reduce((s,a)=>s+a.length,0);
  return new Blob([...out,...central,le([0x06054b50,4],[0,2],[0,2],[files.length,2],[files.length,2],[size,4],[off,4],[0,2])]);
}
const esc=s=>String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const EPOCH=Date.UTC(1899,11,30);
function makeXlsx(jobs){
  const text=(r,v,s=0)=>`<c r="${r}" t="inlineStr" s="${s}"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
  let rows='<row r="1">'+['Job number','Date','From','To','Price'].map((h,i)=>text('ABCDE'[i]+1,h,1)).join('')+'</row>';
  jobs.forEach((j,i)=>{const r=i+2;
    rows+=`<row r="${r}">${text('A'+r,j.num)}<c r="B${r}" s="2"><v>${(Date.parse(j.date)-EPOCH)/864e5}</v></c>${text('C'+r,j.from)}${text('D'+r,j.to)}<c r="E${r}" s="3"><v>${j.price}</v></c></row>`});
  const x='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const m='http://schemas.openxmlformats.org/spreadsheetml/2006/main', o='http://schemas.openxmlformats.org/officeDocument/2006/relationships', p='http://schemas.openxmlformats.org/package/2006/relationships', t='application/vnd.openxmlformats-officedocument.spreadsheetml.';
  return zip([
    ['[Content_Types].xml',`${x}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${t}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${t}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${t}styles+xml"/></Types>`],
    ['_rels/.rels',`${x}<Relationships xmlns="${p}"><Relationship Id="rId1" Type="${o}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml',`${x}<workbook xmlns="${m}" xmlns:r="${o}"><sheets><sheet name="Jobs" sheetId="1" r:id="rId1"/></sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels',`${x}<Relationships xmlns="${p}"><Relationship Id="rId1" Type="${o}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${o}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml',`${x}<styleSheet xmlns="${m}"><numFmts count="2"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="&quot;£&quot;#,##0.00"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf/><xf fontId="1" applyFont="1"/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="165" applyNumberFormat="1"/></cellXfs></styleSheet>`],
    ['xl/worksheets/sheet1.xml',`${x}<worksheet xmlns="${m}"><cols><col min="1" max="2" width="14" customWidth="1"/><col min="3" max="4" width="30" customWidth="1"/><col min="5" max="5" width="12" customWidth="1"/></cols><sheetData>${rows}</sheetData></worksheet>`]
  ]);
}
function readXlsx(b){
  const v=new DataView(b.buffer);let off=0;
  while(off+30<b.length&&v.getUint32(off,true)===0x04034b50){
    const method=v.getUint16(off+8,true),size=v.getUint32(off+18,true),nl=v.getUint16(off+26,true),el=v.getUint16(off+28,true);
    const name=dec.decode(b.subarray(off+30,off+30+nl)),start=off+30+nl+el;
    if(name==='xl/worksheets/sheet1.xml'){
      if(method!==0)break;
      const doc=new DOMParser().parseFromString(dec.decode(b.subarray(start,start+size)),'application/xml');
      return [...doc.getElementsByTagName('row')].slice(1).map((row,i)=>{
        const c=[...row.getElementsByTagName('c')].map(x=>x.textContent);
        if(c.length!==5)throw Error('bad row');
        return{id:Date.now()+i,num:c[0],date:new Date(EPOCH+c[1]*864e5).toISOString().slice(0,10),from:c[2],to:c[3],price:Number(c[4])};
      });
    }
    off=start+size;
  }
  throw Error('not an app file');
}
