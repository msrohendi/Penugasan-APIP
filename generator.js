// Dipindahkan dari 800 Usulan_Penugasan.html; data & template tidak disertakan
(()=>{let D;const BL='Januari Februari Maret April Mei Juni Juli Agustus September Oktober November Desember'.split(' ');
const date=s=>new Date(s+'T00:00:00Z');
const tgl=s=>s?`${date(s).getUTCDate()} ${BL[date(s).getUTCMonth()]} ${date(s).getUTCFullYear()}`:'....................';
const dmy=s=>s.split('-').reverse().join('-');
function hariKerja(a,b,libur){let n=0;for(let d=date(a);d<=date(b);d.setUTCDate(d.getUTCDate()+1)){if(d.getUTCDay()%6&&!libur.includes(d.toISOString().slice(0,10)))n++}return n}
const bil=n=>{const s=['','Satu','Dua','Tiga','Empat','Lima','Enam','Tujuh','Delapan','Sembilan','Sepuluh','Sebelas'];return n<12?s[n]:n<20?s[n-10]+' Belas':s[n/10|0]+' Puluh'+(n%10?' '+s[n%10]:'')};
const x=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
function run(t,b){return `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>${b?'<w:b/>':''}<w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">${x(t)}</w:t></w:r>`}
const P=(t='',o={})=>`<w:p><w:pPr><w:spacing w:after="40"/>${o.c?'<w:jc w:val="center"/>':''}</w:pPr>${String(t).split('\n').map(run=>run).map((l,i)=>(i?'<w:r><w:br/></w:r>':'')+runB(l,o.b)).join('')}</w:p>`;
const runB=run;
function T(rows,w,border=true){const e=['top','left','bottom','right','insideH','insideV'].map(s=>`<w:${s} w:val="${border?'single':'nil'}" w:sz="4"/>`).join('');
return `<w:tbl><w:tblPr><w:tblW w:w="${w.reduce((a,b)=>a+b)}" w:type="dxa"/><w:tblBorders>${e}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${w.map(i=>`<w:gridCol w:w="${i}"/>`).join('')}</w:tblGrid>${rows.map(r=>`<w:tr>${r.map((c,i)=>`<w:tc><w:tcPr><w:tcW w:w="${w[i]}" w:type="dxa"/></w:tcPr>${P(c)}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`}
const BR='<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const kop=()=>P('PEMERINTAH DAERAH KABUPATEN SUMEDANG\nINSPEKTORAT DAERAH',{c:1,b:1})+P('Jl. Prabu Gajah Agung No. 9 Pusat Pemerintahan Sumedang 45323\nTelp & Fax: (0261) 211 207  E-mail: inspektorat.kab.sumedang@gmail.com',{c:1});
const ttd=(jab,p,pangkat)=>T([['',`${jab}\n\n\n\n${p[1]}\n${pangkat?p[2]+'\n':''}NIP. ${p[3]}`]],[4800,4800],false);
async function docx(body){const z=new JSZip();
z.file('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
z.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
z.file('word/document.xml',`<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="12189" w:h="18709"/><w:pgMar w:top="850" w:right="1134" w:bottom="850" w:left="1134"/></w:sectPr></w:body></w:document>`);
return z.generateAsync({type:'uint8array'})}
function set(xml,ref,v){return xml.replace(new RegExp(`<c r="${ref}"([^>]*?)(/>|>[\\s\\S]*?</c>)`),(m,a)=>{const s=(a.match(/ s="\d+"/)||[''])[0];return typeof v==='number'?`<c r="${ref}"${s}><v>${v}</v></c>`:`<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${x(v)}</t></is></c>`})}
async function excel(d){const z=await JSZip.loadAsync(D.x,{base64:true});
const edit=async(n,map)=>{const f=`xl/worksheets/sheet${n}.xml`;let s=await z.file(f).async('string');for(const k in map)s=set(s,k,map[k]);z.file(f,s.replace(/(<\/f>|<f [^>]*\/>)<v>[^<]*<\/v>/g,'$1'))};
const t=d.tim,n=r=>t[r][1],nip=r=>'NIP. '+t[r][3],jadwal=`Tanggal ${dmy(d.mulai)} s/d ${dmy(d.selesai)}`;
const k={F11:d.nama,F12:d.terakhir,F13:d.alamat,F15:d.jenis,F16:n('pj'),F17:nip('pj'),F18:n('pm'),F19:nip('pm'),F20:n('pt'),F21:nip('pt'),F22:n('kt'),F23:nip('kt'),F32:jadwal,F33:`${d.hari} (${bil(d.hari)}) hari kerja`,F35:jadwal,C40:d.irban,C45:n('pm'),C46:nip('pm'),F45:n('pj'),F46:nip('pj')};
[0,1,2,3].forEach(i=>{const p=d.anggota[i],r=24+i*2;k['F'+r]=p?i+1:'';k['G'+r]=p?p[1]:'';k['G'+(r+1)]=p?'NIP. '+p[3]:''});
await edit(3,k);await atur(z,d);
await edit(4,{C6:d.anggota.length,D2:d.hpj,D3:d.hari,D4:d.hari,D5:d.hari,D6:d.hari,E2:d.tarif,E3:d.tarif,E4:d.tarif,E5:d.tarif,E6:d.tarif});
await edit(5,{F9:'Sumedang, '+tgl(d.tsurat),E24:d.irban,E29:n('pm'),E30:nip('pm')});
let w=await z.file('xl/workbook.xml').async('string');z.file('xl/workbook.xml',w.replace(/<calcPr /,'<calcPr fullCalcOnLoad="1" '));
return z.generateAsync({type:'uint8array'})}
const R=(t,o={})=>`<w:r><w:rPr><w:rFonts w:ascii="${o.f||'Bookman Old Style'}" w:hAnsi="${o.f||'Bookman Old Style'}"/>${o.b?'<w:b/>':''}${o.i?'<w:i/>':''}<w:sz w:val="${o.s||21}"/></w:rPr><w:t xml:space="preserve">${x(t)}</w:t></w:r>`;
const Q=(t,o={})=>`<w:p><w:pPr>${o.line?'<w:pBdr><w:bottom w:val="single" w:sz="24" w:space="1" w:color="000000"/></w:pBdr>':''}<w:spacing w:after="${o.a??0}"/>${o.ind?`<w:ind w:firstLine="${o.ind}"/>`:''}<w:jc w:val="${o.j||'left'}"/></w:pPr>${R(t,o)}</w:p>`;
function G(rows,w){return `<w:tbl><w:tblPr><w:tblW w:w="${w.reduce((p,q)=>p+q)}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${w.map(v=>`<w:gridCol w:w="${v}"/>`).join('')}</w:tblGrid>${rows.map(r=>`<w:tr>${r.map((c,k)=>`<w:tc><w:tcPr><w:tcW w:w="${w[k]}" w:type="dxa"/></w:tcPr>${c.startsWith('<w:p>')?c:Q(c,{j:k==r.length-1?'both':'left'})}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`}
const logo='<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="972000" cy="1000000"/><wp:docPr id="1" name="logo"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="img"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="972000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
async function sp(d){const c={j:'center'};
const kepala=Q('PEMERINTAH DAERAH KABUPATEN SUMEDANG',{...c,s:28})+Q('INSPEKTORAT DAERAH',{...c,b:1,s:36})+Q('Alamat : Jl. Prabu Gajah Agung No. 9 Pusat Pemerintahan Sumedang- 45323',{...c,s:18})+Q('Telp & Fax : (0261) 211 207   E-mail : inspektorat.kab.sumedang@gmail.com',{...c,s:18});
const orang=[];d.semua.forEach((m,i)=>[['Nama',m.p[1]],['Pangkat/Golongan',m.p[2]],['NIP',m.p[3]],['Jabatan',m.j],['Hari Penugasan',(m.j=='Penanggungjawab'?d.hpj:d.hari)+' Hari']].forEach((v,k)=>orang.push([!i&&!k?'Kepada':'',!i&&!k?':':'',k?'':i+1+'.',v[0],':',v[1]])));
const body=G([[logo,kepala]],[1700,8500])+Q('',{line:1,a:120,s:4})+Q('SURAT PERINTAH',{...c,b:1,f:'Arial'})+Q('Nomor : '+(d.nomor||'..................'),{...c,f:'Arial',a:200})+G([['Dasar',':',d.dasar]],[1300,300,8600])+Q('MEMERINTAHKAN :',{...c,b:1,f:'Arial',a:200})+G(orang,[1100,300,500,2300,300,5700])+Q('')+
G([['Untuk',':','1. '+d.uraian],['','',`2. Melaporkan hasil ${d.jenis} yang telah dilakukan.`],['Lamanya',':',`mulai tanggal ${tgl(d.mulai)} s.d. ${tgl(d.selesai)}.`],['Catatan',':','Dalam rangka penegakan integritas, untuk tidak menerima gratifikasi dan jika dalam keadaan tidak bisa menolak, maka harap segera melaporkan kepada Unit Pengendalian Gratifikasi (UPG).']],[1300,300,8600])+Q('')+
Q(`Segala biaya yang berhubungan dengan kegiatan tersebut menjadi beban DPA Inspektorat Daerah Kabupaten Sumedang Tahun Anggaran ${d.mulai.slice(0,4)}.`,{j:'both',ind:720,a:80})+Q('Demikian Surat Perintah ini, agar dilaksanakan sebagaimana mestinya dengan penuh tanggung jawab.',{j:'both',ind:720,a:240})+
G([['',Q('Dikeluarkan di Sumedang')+Q('Pada tanggal '+tgl(d.tsp),{a:1200})+Q(d.tim.pj[1],{b:1})+Q('NIP. '+d.tim.pj[3].replace(/ /g,''))+Q('Inspektur Daerah')]],[5200,5000]);
const z=new JSZip(),ns='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships',rs=s=>`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${s}</Relationships>`;
z.file('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>');
z.file('_rels/.rels',rs(`<Relationship Id="r1" Type="${rel}/officeDocument" Target="word/document.xml"/>`));
z.file('word/_rels/document.xml.rels',rs(`<Relationship Id="img" Type="${rel}/image" Target="media/logo.png"/><Relationship Id="ft" Type="${rel}/footer" Target="footer1.xml"/>`));
z.file('word/media/logo.png',D.t.logo,{base64:true});
const f={f:'Arial',s:14};z.file('word/footer1.xml',`<w:ftr ${ns}>${Q('Catatan :',{...f,b:1})}${Q('• UU ITE No 11 Tahun 2008 Pasal 5 ayat 1: “Informasi Elektronik dan/atau Dokumen Elektronik dan/atau hasil cetaknya merupakan alat bukti hukum yang sah.”',f)}${Q('• Dokumen ini akan ditandatangani secara elektronik menggunakan sertifikat elektronik yang diterbitkan BSrE.',f)}</w:ftr>`);
z.file('word/document.xml',`<w:document ${ns}><w:body>${body}<w:sectPr><w:footerReference w:type="default" r:id="ft"/><w:pgSz w:w="12240" w:h="18720"/><w:pgMar w:top="567" w:right="1000" w:bottom="900" w:left="1000" w:footer="400"/></w:sectPr></w:body></w:document>`);
return z.generateAsync({type:'uint8array'})}
async function isi(t,list){const z=await JSZip.loadAsync(D.t[t],{base64:true});let s=await z.file('word/document.xml').async('string'),id=100;
const a=s.indexOf('<w:body>')+8,e=s.lastIndexOf('<w:sectPr'),inti=s.slice(a,e);
const semua=list.map(v=>inti.replace(/\{\{(\w+)\}\}/g,(m,k)=>x(v[k]??''))).join('<w:p><w:r><w:br w:type="page"/></w:r></w:p>').replace(/(<wp:docPr [^>]*?\bid=")\d+"/g,(m,p)=>p+(id++)+'"');
z.file('word/document.xml',s.slice(0,a)+semua+s.slice(e));return z.generateAsync({type:'uint8array'})}
async function buat(d){const z=new JSZip(),k=d.tim.kpa;
const umum={KPA:k[1],KPAPG:k[2],KPANIP:k[3],TUJUAN:d.tujuan,MULAI:tgl(d.mulai),SELESAI:tgl(d.selesai),TSP:tgl(d.tsp),ANGKUTAN:d.angkutan,MAKSUD:d.uraian,AKUN:d.akun,LAMA:`${d.lama} (${bil(d.lama).toLowerCase()}) hari`};
z.file('1_Kartu_Penugasan_dan_Surat_Pengantar.xlsx',await excel(d));
z.file('2_Surat_Perintah.docx',await sp(d));
z.file('3_SPPD_Depan.docx',await isi('depan',d.semua.map(m=>({...umum,ORANG:`${m.p[1]} / ${m.p[3]}`,PANGKAT:m.p[2],JAB:m.p[4]||m.j}))));
z.file('4_SPPD_Belakang.docx',await isi('belakang',[umum]));
const obyek=d.mode=='per'&&d.opds.length>1?d.opds.map(o=>/Kabupaten Sumedang|Perseroda/.test(o)?o:o+' Kabupaten Sumedang'):[d.nama];
for(const [f,r] of [['5_Review_Sheet_Inspektur_Kuning','pj'],['6_Review_Sheet_Pengendali_Mutu_Putih','pm'],['7_Review_Sheet_Dalnis_Hijau','pt']])
z.file(f+'.docx',await isi(r,obyek.map(o=>({NAMA:d.tim[r][1],NIP:d.tim[r][3],OBYEK:o,SASARAN:`${d.jenis} ${d.periode}`.trim()}))));
const tj=await JSZip.loadAsync(D.t.tj,{base64:true});let s=await tj.file('word/document.xml').async('string');
const baris=s.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g).find(r=>r.includes('{{NAMA}}')),ganti=(t,v)=>t.replace(/\{\{(\w+)\}\}/g,(m,k)=>k in v?x(v[k]):m);
s=s.replace(baris,()=>d.semua.filter(m=>m.j!='Penanggungjawab').map((m,i)=>ganti(baris,{NO:i+1,NAMA:m.p[1],PANGKAT:m.p[2],NIP:m.p[3]})).join(''));
tj.file('word/document.xml',ganti(s,umum));z.file('8_SPTJMB.docx',await tj.generateAsync({type:'uint8array'}));
return z.generateAsync({type:'blob',compression:'DEFLATE'})}
async function atur(z,d){const f='xl/worksheets/sheet3.xml';let s=await z.file(f).async('string');
const n=d.anggota.length,add=Math.max(0,n-4)*2,geser=r=>+r>=32?+r+add:+r;
const attr=(r,t)=>s=s.replace(new RegExp(`<row r="${r}"([^>]*?)(/?)>`),(m,a,e)=>`<row r="${r}"${a.replace(/ (ht|customHeight|hidden)="[^"]*"/g,'')}${t}${e}>`);
if(d.opds.length>1)attr(11,` ht="${Math.min(400,d.opds.length*32)}" customHeight="1"`);
for(let i=n;i<4;i++){attr(24+i*2,' hidden="1"');attr(25+i*2,' hidden="1"')}
if(add){const baris=r=>s.match(new RegExp(`<row r="${r}"[^>]*?(?:/>|>[\\s\\S]*?</row>)`))[0],t=[baris(30),baris(31)];
const gabung=[...s.matchAll(/<mergeCell ref="([A-Z]+)(30|31):([A-Z]+)(30|31)"\/>/g)];
s=s.replace(/(<row r="|<c r="[A-Z]+)(\d+)"/g,(m,a,r)=>a+geser(r)+'"')
.replace(/<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/g,(m,a,b,c,e)=>`<mergeCell ref="${a}${geser(b)}:${c}${geser(e)}"`)
.replace(/<f>([^<]*)<\/f>/g,(m,v)=>'<f>'+v.replace(/(?<![!A-Z])([A-Z]+)(\d+)/g,(q,c,r)=>c+geser(r))+'</f>');
let baru='',m='';for(let i=4;i<n;i++){const o=(i-3)*2;t.forEach((row,k)=>baru+=row.replace(/(<row r="|<c r="[A-Z]+)(\d+)"/g,(q,a,r)=>a+(30+k+o)+'"'));
gabung.forEach(g=>m+=`<mergeCell ref="${g[1]}${+g[2]+o}:${g[3]}${+g[4]+o}"/>`)}
const akhir=baris(31);s=s.replace(akhir,()=>akhir+baru).replace('</mergeCells>',m+'</mergeCells>').replace(/(<mergeCells count=")\d+/,(q,a)=>a+(s.match(/<mergeCell /g).length+gabung.length*(n-4)));
for(let i=4;i<n;i++){const r=24+i*2,p=d.anggota[i];s=set(set(set(s,'F'+r,i+1),'G'+r,p[1]),'G'+(r+1),'NIP. '+p[3])}
let w=await z.file('xl/workbook.xml').async('string');z.file('xl/workbook.xml',w.replace("$C$3:$H$48","$C$3:$H$"+(48+add)));
z.remove('xl/calcChain.xml');for(const g of ['[Content_Types].xml','xl/_rels/workbook.xml.rels']){const c=await z.file(g).async('string');z.file(g,c.replace(/<(Override|Relationship)\b[^>]*calcChain[^>]*\/>/,''))}}
z.file(f,s)}

function susun(t,peg,opd){const R={'Penanggungjawab':'pj','Pengendali Mutu':'pm','Pengendali Teknis':'pt','Ketua Tim':'kt','Kuasa Pengguna Anggaran':'kpa'};
const d={...JSON.parse(t.rinci||'{}'),uraian:t.uraian,periode:t.periode,mulai:t.mulai,selesai:t.selesai,nomor:t.nomor_sp,tsp:t.tanggal_sp,dasar:t.dasar_sp,tim:{},semua:[],anggota:[]};
for(const m of JSON.parse(t.tim||'[]')){const q=peg.find(p=>p.id===m.id),p=[q.nama,q.nama,q.pangkat,q.nip,q.jabatan];
 if(R[m.peran]){if(d.tim[R[m.peran]])throw Error('Peran ganda: '+m.peran);d.tim[R[m.peran]]=p}else d.anggota.push(p);
 if(m.peran!=='Kuasa Pengguna Anggaran')d.semua.push({p,j:R[m.peran]?m.peran:'Anggota Tim'})}
for(const [j,k] of Object.entries(R))if(!d.tim[k])throw Error('Peran belum diisi: '+j);
const urut=Object.keys(R);d.semua.sort((x,y)=>(urut.indexOf(x.j)+1||9)-(urut.indexOf(y.j)+1||9));
d.hari=d.lama=+t.hari_kerja;if(d.hari<1||d.hari>99)throw Error('Hari kerja harus 1 sampai 99');
d.hpj=+d.hpj;d.tarif=+d.tarif;d.terakhir=+d.terakhir||'-';
d.opds=d.auditi?d.auditi.split(';').map(v=>v.trim()).filter(Boolean):JSON.parse(t.opd||'[]').map(i=>opd.find(o=>o.id===i).nama);
if(!d.opds.length)throw Error('Pilih minimal satu OPD');
const full=v=>/Kabupaten Sumedang|Perseroda/.test(v)?v:v+' Kabupaten Sumedang',n=d.opds.length;
d.nama=full(n<2?d.opds[0]:d.opds.slice(0,-1).join('; ')+(n>2?'; dan ':' dan ')+d.opds[n-1]);d.tujuan=d.tujuan||d.nama;
d.jenis=d.uraian.replace(/^Melaksanakan\s+/i,'').split(/\s+(?:atas|pada)\s+/i)[0].replace(/\.$/,'');return d}
globalThis.GEN=(tpl,t,peg,opd)=>{D=tpl;return buat(susun(t,peg,opd))}})();
