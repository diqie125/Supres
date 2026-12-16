/* Maya Office Tools API v1 - browser/WebView module */
import {Document,Packer,Paragraph,TextRun,HeadingLevel} from 'https://esm.sh/docx@9.5.1?bundle';
import ExcelJS from 'https://esm.sh/exceljs@4.4.0?bundle';
import {jsPDF} from 'https://esm.sh/jspdf@3.0.3?bundle';
import {PDFDocument} from 'https://esm.sh/pdf-lib@1.17.1?bundle';
import JSZip from 'https://esm.sh/jszip@3.10.1?bundle';

const result=(blob,filename)=>({blob,filename,mime:blob.type,size:blob.size});
export async function createWord({filename='Dokumen.docx',title='Dokumen',paragraphs=[]}={}){
 const doc=new Document({sections:[{children:[new Paragraph({text:title,heading:HeadingLevel.TITLE}),...paragraphs.map(p=>new Paragraph({children:[new TextRun(String(p))]}))]}]});
 return result(await Packer.toBlob(doc),filename);
}
export async function createPdf({filename='Dokumen.pdf',title='Dokumen',text=''}={}){
 const p=new jsPDF({unit:'mm',format:'a4'});p.setFont('helvetica','bold');p.setFontSize(18);p.text(title,20,25);p.setFont('helvetica','normal');p.setFontSize(11);let y=38;
 for(const line of p.splitTextToSize(String(text),170)){if(y>280){p.addPage();y=20;}p.text(line,20,y);y+=6;}
 return result(p.output('blob'),filename);
}
export async function createExcel({filename='Data.xlsx',sheetName='Data',rows=[]}={}){
 const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet(sheetName.slice(0,31));ws.addRows(rows);ws.views=[{state:'frozen',ySplit:1}];
 if(rows.length){ws.getRow(1).font={bold:true,color:{argb:'FFFFFFFF'}};ws.getRow(1).eachCell(c=>c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF596DE5'}});}
 const b=await wb.xlsx.writeBuffer();return result(new Blob([b],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),filename);
}
export async function inspectFile(file){
 const ext=file.name.split('.').pop().toLowerCase();
 if(ext==='xlsx'){const w=new ExcelJS.Workbook();await w.xlsx.load(await file.arrayBuffer());return{type:ext,sheets:w.worksheets.map(s=>({name:s.name,rows:s.rowCount,columns:s.columnCount}))};}
 if(ext==='pdf'){const p=await PDFDocument.load(await file.arrayBuffer());return{type:ext,pages:p.getPageCount()};}
 if(ext==='docx'){const z=await JSZip.loadAsync(await file.arrayBuffer()),x=await z.file('word/document.xml')?.async('string');return{type:ext,paragraphs:(x?.match(/<w:p[ >]/g)||[]).length};}
 throw Error('Format tidak didukung');
}
export async function updateExcelCell(file,{sheet=0,cell,value}={}){
 const w=new ExcelJS.Workbook();await w.xlsx.load(await file.arrayBuffer());const s=w.worksheets[sheet];if(!s)throw Error('Worksheet tidak ditemukan');s.getCell(cell).value=value;
 const b=await w.xlsx.writeBuffer();return result(new Blob([b],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),'edited-'+file.name);
}
export async function mergePdfs(files,filename='Gabungan.pdf'){
 const out=await PDFDocument.create();for(const f of files){const p=await PDFDocument.load(await f.arrayBuffer());(await out.copyPages(p,p.getPageIndices())).forEach(x=>out.addPage(x));}
 return result(new Blob([await out.save()],{type:'application/pdf'}),filename);
}
export async function splitPdf(file,groups){
 const src=await PDFDocument.load(await file.arrayBuffer()),arr=[];for(let i=0;i<groups.length;i++){const out=await PDFDocument.create();(await out.copyPages(src,groups[i].map(n=>n-1))).forEach(p=>out.addPage(p));arr.push(result(new Blob([await out.save()],{type:'application/pdf'}),`bagian-${i+1}.pdf`));}return arr;
}
export async function replaceDocxText(file,replacements={}){
 const z=await JSZip.loadAsync(await file.arrayBuffer()),entry=z.file('word/document.xml');if(!entry)throw Error('DOCX tidak valid');let xml=await entry.async('string');
 for(const [a,b] of Object.entries(replacements)){if(!a)throw Error('Teks pencarian kosong');xml=xml.split(a).join(String(b));}
 z.file('word/document.xml',xml);return result(await z.generateAsync({type:'blob'}),'edited-'+file.name);
}
export function download(r){const u=URL.createObjectURL(r.blob),a=document.createElement('a');a.href=u;a.download=r.filename;a.click();setTimeout(()=>URL.revokeObjectURL(u),1500);}
export const capabilities={create:['docx','pdf','xlsx'],edit:['xlsx-cell','docx-text-replacement','pdf-merge','pdf-split'],localProcessing:true};
