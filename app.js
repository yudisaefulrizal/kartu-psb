const $ = id => document.getElementById(id);
const MM = 72 / 25.4;
// Design coordinates: 10 units = 1 mm. Main card stays standard-sized after cutting.
const MAIN_W = 856, STUB_W = 300, W = MAIN_W + STUB_W, H = 540;
const PRINT = { width: 297, height: 210, columns: 2, rows: 3, gap: 6 };
const PER_PAGE = PRINT.columns * PRINT.rows;
let participants = [], selected = 0, background, fonts, fontBytes;
let activeWorkbook = null, activeFileName = '', activeSheet = '';
const colors = { ink:'#183c5c', label:'#5b6f80' };

function cleanCell(value) { return String(value ?? '').replace(/\s+/g, ' ').trim(); }
function headerKey(value) { return cleanCell(value).toLocaleLowerCase('id').replace(/[\s._-]/g, ''); }

function readParticipants(workbook, sheetName) {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet || !sheet['!ref']) throw new Error(`Lembar “${sheetName}” kosong.`);
  const firstRow = XLSX.utils.decode_range(sheet['!ref']).s.r;
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: '', blankrows: true });
  const nameHeaders = ['namapeserta', 'namasantri', 'namalengkap', 'nama'];
  const numberHeaders = ['nomorpendaftaran', 'nopendaftaran', 'nomorregistrasi', 'noregistrasi', 'nomorpeserta', 'nopeserta'];
  const headerIndex = rows.findIndex(row => {
    const keys = row.map(headerKey);
    return keys.some(key => nameHeaders.includes(key)) && keys.some(key => numberHeaders.includes(key));
  });
  if (headerIndex < 0) throw new Error(`Lembar “${sheetName}” harus memiliki kolom Nama Peserta dan Nomor Pendaftaran.`);
  const keys = rows[headerIndex].map(headerKey);
  const nameColumns = keys.map((key,i) => nameHeaders.includes(key) ? i : -1).filter(i => i >= 0);
  const numberColumns = keys.map((key,i) => numberHeaders.includes(key) ? i : -1).filter(i => i >= 0);
  if (nameColumns.length !== 1 || numberColumns.length !== 1) throw new Error('Ada lebih dari satu kolom nama atau nomor pendaftaran. Gunakan satu kolom untuk masing-masing.');
  const result = [], numbers = new Map();
  for (let i = headerIndex + 1; i < rows.length; i++) {
    const name = cleanCell(rows[i][nameColumns[0]]), number = cleanCell(rows[i][numberColumns[0]]);
    if (!name && !number) continue;
    const rowNumber = firstRow + i + 1;
    if (!name || !number) throw new Error(`Baris ${rowNumber}: ${!name ? 'nama peserta' : 'nomor pendaftaran'} belum diisi.`);
    const key = number.toLocaleLowerCase('id');
    if (numbers.has(key)) throw new Error(`Nomor pendaftaran “${number}” duplikat pada baris ${numbers.get(key)} dan ${rowNumber}.`);
    numbers.set(key, rowNumber);
    const person = { name, number };
    cardText(person); // Validate all text before replacing the currently usable dataset.
    result.push(person);
  }
  if (!result.length) throw new Error(`Lembar “${sheetName}” belum berisi peserta.`);
  return result;
}

function applyParticipants(data, source) {
  participants = data; selected = 0;
  $('search').value = '';
  $('count').textContent = data.length;
  $('pages').textContent = Math.ceil(data.length / PER_PAGE);
  $('data-source').textContent = `Sumber aktif: ${source}`;
  renderRows(); preview(0);
}

function setBusy(busy) {
  for (const id of ['export', 'choose-file', 'excel-file', 'sheet', 'template']) $(id).disabled = busy;
}

async function importExcel(file) {
  if (!file) return;
  setBusy(true); $('status').textContent = `Membaca ${file.name}…`;
  try {
    if (!/\.(xlsx|xls)$/i.test(file.name)) throw new Error('Pilih file Excel berformat .xlsx atau .xls.');
    let workbook;
    try { workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellFormula: false, cellHTML: false }); }
    catch { throw new Error('File Excel tidak dapat dibaca. Pastikan file tidak rusak atau dilindungi kata sandi.'); }
    let data, sheetName, firstError;
    for (const candidate of workbook.SheetNames) {
      try { data = readParticipants(workbook, candidate); sheetName = candidate; break; }
      catch (error) { firstError ??= error; }
    }
    if (!data) throw firstError || new Error('File Excel tidak memiliki lembar data.');
    activeWorkbook = workbook; activeFileName = file.name; activeSheet = sheetName;
    $('sheet').replaceChildren(...workbook.SheetNames.map(name => new Option(name, name)));
    $('sheet').value = sheetName; $('sheet-picker').hidden = workbook.SheetNames.length < 2;
    applyParticipants(data, `${file.name} · ${sheetName}`);
    $('status').textContent = `${data.length} peserta dari file pilihan siap diekspor (${Math.ceil(data.length / PER_PAGE)} halaman A4).`;
  } catch (error) {
    $('status').textContent = `Impor gagal: ${error.message} Data aktif sebelumnya tetap digunakan.`;
  } finally { setBusy(false); $('excel-file').value = ''; }
}

function changeSheet() {
  try {
    const name = $('sheet').value, data = readParticipants(activeWorkbook, name);
    activeSheet = name;
    applyParticipants(data, `${activeFileName} · ${name}`);
    $('status').textContent = `${data.length} peserta dari lembar “${name}” siap diekspor.`;
  } catch (error) {
    $('sheet').value = activeSheet;
    $('status').textContent = `${error.message} Data aktif sebelumnya tetap digunakan.`;
  }
}

function downloadTemplate() {
  const workbook = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([['Nomor Pendaftaran', 'Nama Peserta'], ['MD-2728-G1-001', 'Nama Peserta Contoh']]);
  sheet['!cols'] = [{ wch: 25 }, { wch: 40 }];
  XLSX.utils.book_append_sheet(workbook, sheet, 'Peserta');
  XLSX.writeFile(workbook, 'template-peserta-al-yusro.xlsx');
}

async function bytes(url) {
  const response = await fetch(url);
  if (!response.ok) throw new Error(`Tidak dapat memuat ${url}`);
  return new Uint8Array(await response.arrayBuffer());
}

function makeBackground(logo) {
  const canvas = document.createElement('canvas');
  canvas.width = W * 2; canvas.height = H * 2;
  const c = canvas.getContext('2d'); c.scale(2, 2);
  c.fillStyle = '#ffffff'; c.fillRect(0,0,W,H);
  c.drawImage(logo, 30, 12, 330, 185);
  // Gradients live only on ornament strokes; the paper and writing box stay white.
  function ornamentGradient(x1,y1,x2,y2,gold=false) {
    const gradient=c.createLinearGradient(x1,y1,x2,y2);
    const stops=gold
      ? [[0,'#7d612e'],[.35,'#bb9344'],[.57,'#eed59b'],[.78,'#bd984d'],[1,'#856731']]
      : [[0,'#173d62'],[.32,'#317fa6'],[.6,'#86b5c7'],[.8,'#b99c62'],[1,'#264c6b']];
    for(const [position,color] of stops)gradient.addColorStop(position,color);
    return gradient;
  }
  const blueStroke=ornamentGradient(686,250,850,548);
  const goldStroke=ornamentGradient(684,310,857,541,true);
  const topBlue=ornamentGradient(747,0,856,119);
  const topGold=ornamentGradient(747,0,856,119,true);
  const couponGold=ornamentGradient(MAIN_W,0,W,28,true);
  // Eight-point geometric ornaments, drawn locally at print resolution.
  function rosette(cx,cy,r,stroke,weight=3.6) {
    c.strokeStyle=stroke;c.lineJoin='miter';
    for(const inset of [1,.88]){
      c.lineWidth=inset===1?weight:weight*.45;
      c.beginPath();
      for(let i=0;i<16;i++){
        const a=i*Math.PI/8-Math.PI/2;
        const radius=(i%2?r*.7654:r)*inset;
        const x=cx+Math.cos(a)*radius,y=cy+Math.sin(a)*radius;
        i?c.lineTo(x,y):c.moveTo(x,y);
      }c.closePath();c.stroke();
    }
  }
  function diamond(x,y,size,color) {
    c.fillStyle=color;c.beginPath();c.moveTo(x,y-size);c.lineTo(x+size,y);c.lineTo(x,y+size);c.lineTo(x-size,y);c.closePath();c.fill();
  }
  // A broad, airy corner ornament with linked stars and a quiet center for data.
  c.save();c.beginPath();c.rect(0,206,MAIN_W,H-206);c.clip();
  rosette(900,450,194,blueStroke,4.2);
  rosette(900,450,142,goldStroke,4.6);
  rosette(900,450,79,blueStroke,3.4);
  rosette(653,533,70,ornamentGradient(583,463,723,540,true),2.6);
  rosette(837,224,48,ornamentGradient(789,176,856,272),2.4);
  c.strokeStyle=goldStroke;c.lineWidth=1.6;
  for(let i=0;i<8;i++){
    const a=i*Math.PI/4;
    c.beginPath();c.moveTo(900+Math.cos(a)*79,450+Math.sin(a)*79);
    c.lineTo(900+Math.cos(a)*142,450+Math.sin(a)*142);c.stroke();
    diamond(900+Math.cos(a)*164,450+Math.sin(a)*164,4.5,goldStroke);
  }
  c.restore();
  c.save();c.beginPath();c.rect(742,0,114,172);c.clip();
  rosette(854,13,108,topGold,3.6);rosette(854,13,67,topBlue,2.8);c.restore();
  // Fine inner frame and small stepped corner details keep the white field open.
  c.strokeStyle='#a9bccb';c.lineWidth=1.2;c.strokeRect(17,17,MAIN_W-34,H-34);
  for(const [x,y,sx,sy] of [[17,17,1,1],[MAIN_W-17,17,-1,1],[17,H-17,1,-1],[MAIN_W-17,H-17,-1,-1]]){
    c.save();c.translate(x,y);c.scale(sx,sy);c.strokeStyle=ornamentGradient(0,0,39,39,true);c.lineWidth=3.2;
    c.beginPath();c.moveTo(0,39);c.lineTo(0,0);c.lineTo(39,0);c.stroke();
    c.lineWidth=1.3;c.beginPath();c.moveTo(8,27);c.lineTo(8,8);c.lineTo(27,8);c.stroke();c.restore();
  }
  c.fillStyle='#e5ebef';c.fillRect(42,196,MAIN_W-84,1);
  c.fillStyle='#b79a52';c.fillRect(42,195,100,3);
  diamond(151,196,4,'#b79a52');
  c.fillStyle='#e5ebef';c.fillRect(42,507,MAIN_W-84,1);
  // Light detachable coupon: untextured writing area suitable for a ballpoint pen.
  c.fillStyle='#fcfcfa';c.fillRect(MAIN_W,0,STUB_W,H);
  c.save();c.beginPath();c.rect(MAIN_W,0,STUB_W,24);c.clip();
  for(let x=MAIN_W+30;x<W;x+=60)rosette(x,-6,27,couponGold,2.4);
  c.restore();
  c.fillStyle=couponGold;c.fillRect(MAIN_W+36,100,STUB_W-72,2);
  c.fillStyle='#fcfcfa';c.fillRect(MAIN_W+STUB_W/2-10,94,20,14);
  diamond(MAIN_W+STUB_W/2,101,4,'#b79a52');
  c.fillStyle='#ffffff';c.fillRect(MAIN_W+35,183,STUB_W-70,120);
  c.strokeStyle='#aab5bd';c.lineWidth=1;c.strokeRect(MAIN_W+35,183,STUB_W-70,120);
  c.fillStyle='#ffffff';c.fillRect(MAIN_W-3,0,6,H);
  return canvas;
}

function centeredStubText(text, y, size, font='regular', color='#234660') {
  const maxWidth=STUB_W-60;
  while(size>17 && fonts[font].widthOfTextAtSize(text,size)>maxWidth)size--;
  if(fonts[font].widthOfTextAtSize(text,size)>maxWidth) {
    // Long registration numbers wrap on the coupon, preserving every character.
    const lines=[];let line='';
    for(const char of text) {
      if(fonts[font].widthOfTextAtSize(line+char,size)>maxWidth){lines.push(line);line='';}
      line+=char;
    }
    if(line)lines.push(line);
    if(lines.length>3)throw new Error(`Nomor pendaftaran terlalu panjang untuk kupon: ${text}`);
    return lines.map((part,i)=>({text:part,x:MAIN_W+(STUB_W-fonts[font].widthOfTextAtSize(part,size))/2,y:y+i*24,size,font,color}));
  }
  return [{text,x:MAIN_W+(STUB_W-fonts[font].widthOfTextAtSize(text,size))/2,y,size,font,color}];
}

function drawCutLine(c) {
  c.save();c.strokeStyle='#7f8e9b';c.lineWidth=1.3;c.setLineDash([8,6]);
  c.beginPath();c.moveTo(MAIN_W,0);c.lineTo(MAIN_W,H);c.stroke();c.restore();
}

function nameLines(name) {
  const maxWidth=710;
  for (let size=36;size>=29;size--) {
    if(fonts.serif.widthOfTextAtSize(name,size)<=maxWidth) return [{text:name,x:42,y:318,size,font:'serif',color:colors.ink}];
  }
  for(let size=32;size>=18;size--){
    const lines=[''];
    for(const word of name.split(/\s+/)) {
      const last=lines.length-1, next=lines[last]?`${lines[last]} ${word}`:word;
      if(fonts.serif.widthOfTextAtSize(next,size)>maxWidth && lines[last]) lines.push(word); else lines[last]=next;
    }
    if(lines.length<=2 && lines.every(line=>fonts.serif.widthOfTextAtSize(line,size)<=maxWidth))
      return lines.map((text,i)=>({text,x:42,y:311+i*43,size,font:'serif',color:colors.ink}));
  }
  throw new Error(`Nama terlalu panjang untuk kartu: ${name}`);
}

function cardText(person) {
  let numberSize = 30;
  while (numberSize > 18 && fonts.semi.widthOfTextAtSize(person.number, numberSize) > 550) numberSize--;
  if (fonts.semi.widthOfTextAtSize(person.number, numberSize) > 550) throw new Error(`Nomor pendaftaran terlalu panjang: ${person.number}`);
  return [
    {text:'KARTU PESERTA',x:472,y:95,size:27,font:'semi',color:'#183c5c'},
    {text:'TES SELEKSI',x:473,y:125,size:19,font:'regular',color:'#536c80'},
    {text:'Nama peserta',x:42,y:263,size:21,font:'regular',color:colors.label},
    ...nameLines(person.name),
    {text:'Nomor pendaftaran',x:42,y:422,size:21,font:'regular',color:colors.label},
    {text:person.number,x:42,y:469,size:numberSize,font:'semi',color:colors.ink},
    ...centeredStubText('No. Antrian',50,24,'semi'),
    ...centeredStubText('Wawancara Wali Santri',80,22,'semi'),
    ...centeredStubText('Diisi panitia saat datang',333,19,'regular','#647583'),
    ...centeredStubText('Nomor pendaftaran',391,19,'regular','#647583'),
    ...centeredStubText(person.number,424,23,'semi'),
    ...centeredStubText('Gunting pada garis putus-putus',515,18,'regular','#647583')
  ];
}

function preview(index) {
  selected = (index + participants.length) % participants.length;
  const person=participants[selected], c=$('preview').getContext('2d');
  c.setTransform(2,0,0,2,0,0);c.clearRect(0,0,W,H);c.drawImage(background,0,0,W,H);
  drawCutLine(c);
  for(const t of cardText(person)) {
    c.font=`${t.font==='regular'?400:t.font==='serif'?700:600} ${t.size}px ${t.font==='serif'?'Libre':'Source'}`;
    c.fillStyle=t.color;c.fillText(t.text,t.x,t.y);
  }
  $('preview').setAttribute('aria-label',`Kartu ${person.name}, nomor pendaftaran ${person.number}, dengan kupon antrean yang dapat digunting di sisi kanan`);
  $('current').textContent=`Peserta ${selected+1} dari ${participants.length}`;
  document.querySelectorAll('tr[data-index]').forEach(row=>row.classList.toggle('selected',Number(row.dataset.index)===selected));
}

function renderRows() {
  const query=$('search').value.trim().toLocaleLowerCase('id');
  const fragment=document.createDocumentFragment();let found=0;
  participants.forEach((p,i)=>{
    if(!`${p.name} ${p.number}`.toLocaleLowerCase('id').includes(query))return;
    found++;
    const row=document.createElement('tr');row.dataset.index=i;row.classList.toggle('selected',i===selected);
    for(const value of [i+1,p.name,p.number]){const cell=document.createElement('td');cell.textContent=value;row.append(cell);}
    const cell=document.createElement('td'),button=document.createElement('button');button.textContent='Lihat';button.setAttribute('aria-label',`Lihat kartu ${p.name}`);button.onclick=()=>preview(i);cell.append(button);row.append(cell);fragment.append(row);
  });
  $('rows').replaceChildren(fragment);$('empty').hidden=found>0;
}

function pdfColor(hex) {return PDFLib.rgb(...hex.match(/[a-f\d]{2}/gi).map(v=>parseInt(v,16)/255));}

async function exportPDF() {
  setBusy(true);$('export').textContent='Menyiapkan PDF…';
  try{
    const pdf=await PDFLib.PDFDocument.create();pdf.registerFontkit(fontkit);
    pdf.setTitle("Kartu Peserta Tes Seleksi — Ma'had Tahfizh Al Yusro");pdf.setAuthor("Ma'had Tahfizh Al Yusro");
    const embedded={};
    for(const key of Object.keys(fontBytes))embedded[key]=await pdf.embedFont(fontBytes[key],{subset:true});
    const bg=await pdf.embedPng(background.toDataURL('image/png'));
    const scale=MM/10,cw=W*scale,ch=H*scale,gap=PRINT.gap*MM;
    const pageWidth=PRINT.width*MM,pageHeight=PRINT.height*MM;
    const left=(pageWidth-cw*PRINT.columns-gap*(PRINT.columns-1))/2;
    const top=(pageHeight-ch*PRINT.rows-gap*(PRINT.rows-1))/2;
    const showCropMarks=$('crop').checked;
    let page;
    for(let i=0;i<participants.length;i++) {
      if(i%PER_PAGE===0){page=pdf.addPage([pageWidth,pageHeight]);$('status').textContent=`Menyusun halaman ${Math.floor(i/PER_PAGE)+1} dari ${Math.ceil(participants.length/PER_PAGE)}…`;await new Promise(resolve=>requestAnimationFrame(resolve));}
      const slot=i%PER_PAGE,x=left+(slot%PRINT.columns)*(cw+gap),y=pageHeight-top-Math.floor(slot/PRINT.columns)*(ch+gap)-ch;
      page.drawImage(bg,{x,y,width:cw,height:ch});
      // Always print the internal cut line, even when outer crop marks are hidden.
      page.drawLine({start:{x:x+MAIN_W*scale,y},end:{x:x+MAIN_W*scale,y:y+ch},thickness:.4,color:pdfColor('#7f8e9b'),dashArray:[2.2,1.7]});
      for(const t of cardText(participants[i]))page.drawText(t.text,{x:x+t.x*scale,y:y+(H-t.y)*scale,size:t.size*scale,font:embedded[t.font],color:pdfColor(t.color)});
      if(showCropMarks) {
        const ink=PDFLib.rgb(.5,.55,.6),offset=.35*MM,len=.85*MM;
        for(const cx of [x,x+cw])for(const cy of [y,y+ch]) {
          const dx=cx===x?-1:1,dy=cy===y?-1:1;
          page.drawLine({start:{x:cx+dx*offset,y:cy},end:{x:cx+dx*(offset+len),y:cy},thickness:.25,color:ink});
          page.drawLine({start:{x:cx,y:cy+dy*offset},end:{x:cx,y:cy+dy*(offset+len)},thickness:.25,color:ink});
        }
      }
    }
    const output=await pdf.save(),url=URL.createObjectURL(new Blob([output],{type:'application/pdf'}));
    const link=document.createElement('a');link.href=url;link.download='kartu-peserta-al-yusro-A4.pdf';document.body.append(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);
    $('status').textContent=`PDF siap: ${participants.length} kartu dalam ${pdf.getPageCount()} halaman A4. Cetak pada skala 100%.`;
  }catch(error){console.error(error);$('status').textContent=`Ekspor gagal: ${error.message}. Silakan coba lagi.`;}
  finally{setBusy(false);$('export').innerHTML='<span aria-hidden="true">↓</span> Ekspor PDF A4';}
}

async function init() {
  try {
    const [data,regular,semi,serif]=await Promise.all([fetch('assets/participants.json').then(r=>{if(!r.ok)throw new Error('Data peserta tidak tersedia');return r.json();}),bytes('assets/source-sans-regular.ttf'),bytes('assets/source-sans-semibold.ttf'),bytes('assets/libre-baskerville-bold.ttf')]);
    participants=data;if(!participants.length)throw new Error('Data peserta kosong');
    fontBytes={regular,semi,serif};
    const metrics=await PDFLib.PDFDocument.create();metrics.registerFontkit(fontkit);fonts={};
    for(const key of Object.keys(fontBytes))fonts[key]=await metrics.embedFont(fontBytes[key]);
    await Promise.all([document.fonts.load('400 20px Source'),document.fonts.load('600 20px Source'),document.fonts.load('700 20px Libre')]);
    const logo=new Image();logo.src='assets/logo.png';await logo.decode();background=makeBackground(logo);
    $('preview').width=W*2;$('preview').height=H*2;
    // Validate that every real name fits before enabling export.
    participants.forEach(cardText);
    applyParticipants(participants, 'data bawaan · data_santri_20260926_085522.xlsx');
    $('search').addEventListener('input',renderRows);$('prev').onclick=()=>preview(selected-1);$('next').onclick=()=>preview(selected+1);$('export').onclick=exportPDF;
    for(const id of ['prev','next','export'])$(id).disabled=false;
    $('choose-file').onclick=()=>$('excel-file').click();
    $('excel-file').onchange=event=>importExcel(event.target.files[0]);
    $('sheet').onchange=changeSheet;
    $('template').onclick=downloadTemplate;
    setBusy(false);
    $('status').textContent=`${participants.length} peserta siap diekspor.`;
  }catch(error){console.error(error);$('status').textContent=`Gagal menyiapkan kartu: ${error.message}. Muat ulang halaman untuk mencoba kembali.`;}
}
init();
