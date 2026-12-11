// Minimal offline OOXML workbook writer, using uncompressed ZIP entries.
function makeWorkbook(){
 const enc=new TextEncoder(), files=[], ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main', rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships', pkg='http://schemas.openxmlformats.org/package/2006/relationships';
 const xml=x=>String(x??'').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]));
 const put=(n,v)=>files.push([enc.encode(n),enc.encode('<?xml version="1.0" encoding="UTF-8"?>'+v)]);
 const ts=['users','vehicles','stations','chargers','reservations','payments','charging_sessions','notifications'];
 put('[Content_Types].xml',`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${ts.map((t,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`);
 put('_rels/.rels',`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
 put('xl/workbook.xml',`<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets>${ts.map((t,i)=>`<sheet name="${t}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets></workbook>`);
 put('xl/_rels/workbook.xml.rels',`<Relationships xmlns="${pkg}">${ts.map((t,i)=>`<Relationship Id="rId${i+1}" Type="${rel}/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}</Relationships>`);
 const col=i=>{let s='';for(i++;i;i=Math.floor((i-1)/26))s=String.fromCharCode(65+(i-1)%26)+s;return s};
 ts.forEach((t,i)=>{const rows=cleanRows(t),cols=dbColumns(t,rows),data=[cols,...rows.map(r=>cols.map(c=>r[c]))];put(`xl/worksheets/sheet${i+1}.xml`,`<worksheet xmlns="${ns}"><sheetData>${data.map((r,j)=>`<row r="${j+1}">${r.map((v,k)=>{let ref=col(k)+(j+1);return typeof v==='number'&&Number.isFinite(v)?`<c r="${ref}"><v>${v}</v></c>`:`<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xml(v)}</t></is></c>`}).join('')}</row>`).join('')}</sheetData></worksheet>`)});
 const crc=b=>{let c=-1;for(let x of b){c^=x;for(let i=0;i<8;i++)c=(c>>>1)^((c&1)?0xedb88320:0)}return (c^-1)>>>0};
 const header=(n,fields)=>{let b=new Uint8Array(n),v=new DataView(b.buffer);for(let [o,x,w] of fields)w===2?v.setUint16(o,x,true):v.setUint32(o,x,true);return b};let chunks=[],central=[],offset=0;
 for(let [n,b] of files){let c=crc(b),h=header(30,[[0,0x04034b50],[4,20,2],[14,c],[18,b.length],[22,b.length],[26,n.length,2]]);chunks.push(h,n,b);central.push(header(46,[[0,0x02014b50],[4,20,2],[6,20,2],[16,c],[20,b.length],[24,b.length],[28,n.length,2],[42,offset]]),n);offset+=h.length+n.length+b.length;}
 let size=central.reduce((a,b)=>a+b.length,0);return new Blob([...chunks,...central,header(22,[[0,0x06054b50],[8,files.length,2],[10,files.length,2],[12,size],[16,offset]])]);
}
