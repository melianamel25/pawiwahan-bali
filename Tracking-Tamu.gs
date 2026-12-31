// Pasang pada Google Sheet kosong. Jalankan siapkan sekali, lalu gunakan menu Undangan.
const COLS=['Nama tamu','Tautan pribadi','Pesan WhatsApp','Sudah dikirim','Pertama dibuka','Terakhir dibuka','Buka (sesi)','RSVP terakhir','Jumlah orang','Ucapan','Waktu RSVP','Nama pengisi','Kode pribadi']
function onOpen(){
 SpreadsheetApp.getUi().createMenu('Undangan').addItem('Buat / perbarui tautan','buatTautan').addItem('Ganti kode baris terpilih','gantiKode').addToUi()
}
function siapkan(){
 const ss=SpreadsheetApp.getActiveSpreadsheet()
 const props=PropertiesService.getScriptProperties()
 if(props.getProperty('BUKU')===ss.getId()){onOpen();ss.toast('Sudah disiapkan. Gunakan menu Undangan.');return}
 if(['Tamu','Pengaturan','Ringkasan','Riwayat'].some(n=>ss.getSheetByName(n)))throw Error('Gunakan spreadsheet kosong agar tidak menimpa data.')
 ss.setSpreadsheetTimeZone('Asia/Makassar')
 const make=(name,header)=>{
  const s=ss.insertSheet(name);s.getRange(1,1,1,header.length).setValues([header]).setBackground('#344532').setFontColor('#fff5db').setFontWeight('bold')
  s.setFrozenRows(1);s.setRowHeight(1,38);s.setTabColor('#a77d3b');s.setColumnWidths(1,header.length,165);s.setColumnWidth(1,235);return s
 }
 const a=make('Pengaturan',['Pengaturan','Isi di sini'])
 a.setColumnWidth(2,570);a.getRange('A2:B4').setValues([['URL GitHub Pages',''],['Nama pasangan','Pebriyantika & Arip'],['Catatan','Tempel URL situs yang sudah terbit di B2, termasuk nama repositori.']])
 a.getRange('B2:B3').setBackground('#fff1ce')
 const t=make('Tamu',COLS)
 t.setFrozenColumns(1);t.setColumnWidths(2,2,260);t.setColumnWidth(10,280);t.getRange('A2:A').setNumberFormat('@').setBackground('#fcf3dc')
 t.getRange('B2:C').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)
 t.getRange('E2:F').setNumberFormat('dd mmm yyyy hh:mm:ss');t.getRange('K2:K').setNumberFormat('dd mmm yyyy hh:mm:ss');t.hideColumns(13)
 const h=make('Riwayat',['Waktu WITA','Nama undangan','Peristiwa','RSVP','Orang','Ucapan','Pengisi','Kode pribadi','ID peristiwa'])
 h.getRange('A2:A').setNumberFormat('dd mmm yyyy hh:mm:ss');h.hideColumns(8,2)
 const r=make('Ringkasan',['Pebriyantika & Arip','Total'])
 r.getRange('A2:B10').setValues([['Tautan dibuat','=COUNTA(Tamu!M2:M)'],['Ditandai terkirim','=SUMPRODUCT(--(Tamu!D2:D=TRUE))'],['Pernah dibuka','=COUNT(Tamu!E2:E)'],['Belum dibuka','=B2-B4'],['Hadir (undangan)','=SUMPRODUCT(--(Tamu!H2:H="Hadir"))'],['Berhalangan','=SUMPRODUCT(--(Tamu!H2:H="Berhalangan hadir"))'],['Belum pasti','=SUMPRODUCT(--(Tamu!H2:H="Belum dapat memastikan"))'],['Belum menjawab','=B2-SUM(B6:B8)'],['Orang yang akan hadir','=SUM(Tamu!I2:I)']])
 r.getRange('B2:B10').setBackground('#eff3e6').setFontWeight('bold').setFontSize(14);r.setRowHeights(2,9,34)
 props.setProperty('BUKU',ss.getId());ss.setActiveSheet(a);onOpen();ss.toast('Isi Pengaturan B2 setelah situs terbit.')
}
function aman(x){const s=String(x||'').trim();return /^[=+@-]/.test(s)?"'"+s:s}
function buatTautan(){kelola(0)}
function gantiKode(){
 const ss=SpreadsheetApp.getActiveSpreadsheet(),r=ss.getActiveRange(),ui=SpreadsheetApp.getUi()
 if(r.getSheet().getName()!=='Tamu'||r.getRow()<2||r.getNumRows()!==1)throw Error('Pilih satu baris tamu.')
 if(ui.alert('Ganti kode?', 'Tautan lama berhenti mencatat. Status baris direset dan riwayat lama tetap ada.',ui.ButtonSet.YES_NO)===ui.Button.YES)kelola(r.getRow())
}
function kelola(reset){
 const ss=SpreadsheetApp.getActiveSpreadsheet(),t=ss.getSheetByName('Tamu'),a=ss.getSheetByName('Pengaturan')
 const url=a.getRange('B2').getDisplayValue().trim(),nama=a.getRange('B3').getDisplayValue()
 if(!/^https:\/\/[^\s?#]+$/i.test(url))throw Error('Isi Pengaturan B2 dengan URL HTTPS situs tanpa ? atau #.')
 const lock=LockService.getScriptLock();lock.waitLock(15000)
 try{
 const n=t.getLastRow()-1
 if(n<1)throw Error('Isi kolom A pada Tamu mulai A2.')
 const rows=t.getRange(2,1,n,13).getValues(),used=new Set()
 const data=rows.map((r,i)=>{
  const who=String(r[0]).trim()
  if(!who&&r[12])throw Error('Nama kosong di baris '+(i+2)+'. Hapus seluruh baris untuk membatalkan tautan.')
  if(!who)return ['','','']
  if(who.length>100)throw Error('Maksimal 100 karakter pada baris '+(i+2))
  const id=reset===i+2||!r[12]?Utilities.getUuid():String(r[12])
  if(used.has(id))throw Error('Kode ganda. Salin hanya kolom nama ke baris baru.')
  used.add(id)
  const link=url+'#to='+encodeURIComponent(who)+'&t='+id
  return [link,'https://wa.me/?text='+encodeURIComponent('Yth. '+who+',\n\nDengan penuh sukacita, kami mengundang Anda ke pawiwahan '+nama+' pada Jumat, 26 Maret 2027 dan resepsi pada Senin, 29 Maret 2027 pukul 15.00 WITA. Mohon buka tautan berikut untuk melihat undangan dan mengonfirmasi kehadiran.\n\n'+link+'\n\nMatur suksma.'),id]
 })
 if(reset)t.getRange(reset,4,1,9).clearContent()
 t.getRange(2,2,n,2).setValues(data.map(x=>x.slice(0,2)))
 t.getRange(2,13,n,1).setValues(data.map(x=>[x[2]]))
 t.getRange(2,4,n,1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build())
 ss.toast(used.size+' tautan siap di kolom B.')
 }finally{SpreadsheetApp.flush();lock.releaseLock()}
}
function hasil(ok){return ContentService.createTextOutput(JSON.stringify({ok:ok})).setMimeType(ContentService.MimeType.JSON)}
function doGet(){return hasil(true)}
function doPost(e){
 const lock=LockService.getScriptLock()
 try{
 const raw=e.postData.contents;if(raw.length>6000)return hasil(false)
 const d=JSON.parse(raw),reply=d.action==='rsvp'
 if(!/^[0-9a-f-]{36}$/i.test(d.token)||!/^evt[0-9a-z]{8,60}$/.test(d.id)||(!reply&&d.action!=='open'))return hasil(false)
 if(reply&&(!['Hadir','Berhalangan hadir','Belum dapat memastikan'].includes(d.hadir)||typeof d.nama!=='string'||!d.nama.trim()||d.nama.length>100||typeof d.doa!=='string'||d.doa.length>1000||!Number.isInteger(d.qty)||d.qty<0||d.qty>999||(d.hadir==='Hadir'?d.qty<1:d.qty!==0)))return hasil(false)
 lock.waitLock(12000)
 const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('BUKU')),s=ss.getSheetByName('Tamu'),h=ss.getSheetByName('Riwayat')
 const cell=s.getRange('M2:M').createTextFinder(d.token).matchEntireCell(true).matchCase(true).findNext()
 if(!cell)return hasil(false)
 const row=cell.getRow(),v=s.getRange(row,1,1,13).getValues()[0],now=new Date()
 if(!v[0])return hasil(false)
 if(h.getRange('I2:I').createTextFinder(d.id).matchEntireCell(true).findNext())return hasil(true)
 if(reply)s.getRange(row,8,1,5).setValues([[d.hadir,d.qty,aman(d.doa),now,aman(d.nama)]])
 else s.getRange(row,5,1,3).setValues([[v[4]||now,now,(Number(v[6])||0)+1]])
 h.appendRow([now,aman(v[0]),reply?'RSVP':'Buka',reply?d.hadir:'',reply?d.qty:'',reply?aman(d.doa):'',reply?aman(d.nama):'',d.token,d.id])
 SpreadsheetApp.flush();return hasil(true)
 }catch(err){return hasil(false)}finally{if(lock.hasLock())lock.releaseLock()}
}
