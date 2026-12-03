import fs from 'node:fs/promises';
import path from 'node:path';
import { Presentation, PresentationFile } from '@oai/artifact-tool';

const root = '/Users/mfarhannabil/Documents/ChatGPT/Machine Learning/wine-quality-pca';
const buildDir = path.join(root, '.pptx-build');
const outDir = path.join(root, 'output');
const C = { bg:'#F7F4EC', ink:'#17323A', muted:'#52656A', teal:'#197C78', wine:'#913B4B', gold:'#D28B42', pale:'#E6E1D6', white:'#FFFFFF', gray:'#8B9696', blue:'#567C9A', green:'#5D947B', purple:'#8876A8', pink:'#C16D79', orange:'#C66E3F' };
const FONT = 'Verdana';
const p = Presentation.create({slideSize:{width:1280,height:720}});
function addText(slide, text, x,y,w,h, opts={}) {
  const s=slide.shapes.add({geometry:'textbox',name:opts.name,position:{left:x,top:y,width:w,height:h},fill:'none',line:{style:'solid',fill:'none',width:0}});
  s.text=text;
  s.text.style={typeface:opts.font||FONT,fontSize:opts.size||'20pt',bold:!!opts.bold,color:opts.color||C.ink,alignment:opts.align||'left',verticalAlignment:opts.valign||'top',wrap:'square',autoFit:'shrinkText',insets:opts.insets??0,lineSpacing:opts.lineSpacing||1.06};
  return s;
}
function rect(slide,x,y,w,h,fill,line='none',radius=0){return slide.shapes.add({geometry:radius?'roundRect':'rect',position:{left:x,top:y,width:w,height:h},fill,line:{style:'solid',fill:line,width:line==='none'?0:1},...(radius?{borderRadius:radius}:{})});}
function line(slide,x,y,w,h,color=C.pale,width=1){return slide.shapes.add({geometry:'line',position:{left:x,top:y,width:w,height:h},fill:'none',line:{style:'solid',fill:color,width}});}
function base(title,n,subtitle=''){
  const s=p.slides.add();s.background.fill=C.bg;
  addText(s,title,64,38,1120,58,{size:'32pt',bold:true});
  if(subtitle)addText(s,subtitle,66,98,1100,36,{size:'15pt',color:C.muted});
  line(s,64,672,1152,0,C.pale,1);
  addText(s,'PCA · WINE QUALITY',66,681,400,20,{size:'9pt',bold:true,color:C.muted});
  addText(s,String(n).padStart(2,'0'),1150,678,64,24,{size:'10pt',color:C.muted,align:'right'});
  return s;
}
function note(s,text){s.speakerNotes.text=text;}
function label(s,text,x,y,w,color=C.teal){addText(s,text.toUpperCase(),x,y,w,22,{size:'10pt',bold:true,color});}
function arrow(slide,x,y,w,h,color=C.teal){return slide.shapes.add({geometry:'rightArrow',position:{left:x,top:y,width:w,height:h},fill:color,line:{style:'solid',fill:color,width:1}});}

// 1. Cover
{
 const s=p.slides.add();s.background.fill=C.ink;
 rect(s,0,0,16,720,C.teal);
 addText(s,'UNSUPERVISED LEARNING',74,94,740,30,{size:'14pt',bold:true,color:'#9DD0C6'});
 addText(s,'PCA pada\nWine Quality',74,163,760,190,{size:'48pt',bold:true,color:C.bg,lineSpacing:0.98});
 addText(s,'Merangkum 11 pengukuran kimia menjadi dua komponen untuk melihat pola data',78,390,720,92,{size:'22pt',color:'#D7E1DD'});
 line(s,78,526,470,0,'#567077',2);
 addText(s,'Principal Component Analysis',78,548,560,34,{size:'16pt',color:'#B9C7C3'});
 addText(s,'Kelompok 03 · Dataset UCI Wine Quality',78,623,600,25,{size:'12pt',color:'#B9C7C3'});
 note(s,'Pembuka: “Kami membahas PCA sebagai metode unsupervised learning untuk merangkum fitur kimia wine dan memvisualisasikan pola datanya.”');
}
// 2. Question and supervised contrast
{
 const s=base('Pertanyaan yang dijawab PCA',2,'PCA membantu melihat pola pada data tanpa memakai label jawaban.');
 addText(s,'Apa pola perbedaan wine jika 11 pengukuran kimia dilihat bersama?',70,170,1080,82,{size:'27pt',bold:true});
 line(s,70,283,1080,0,C.pale,2);
 addText(s,'SUPERVISED · DECISION TREE',72,318,480,28,{size:'13pt',bold:true,color:C.wine});
 addText(s,'Fitur kimia  →  prediksi skor kualitas',72,362,500,58,{size:'20pt'});
 addText(s,'UNSUPERVISED · PCA',660,318,470,28,{size:'13pt',bold:true,color:C.teal});
 addText(s,'Fitur kimia  →  ringkasan pola (PC1, PC2)',660,362,500,58,{size:'20pt'});
 addText(s,'PCA tidak memprediksi kualitas dan tidak memberi skor akurasi atau recall.',72,500,1080,42,{size:'18pt',bold:true,color:C.ink});
 note(s,'Jelaskan perbedaan proyek sebelumnya: Decision Tree memakai quality sebagai target untuk diprediksi. PCA hanya membaca fitur kimia dan mencari ringkasan variasi. Quality akan dipakai nanti hanya untuk mewarnai titik.');
}
// 3. Dataset
{
 const s=base('Dataset dan fitur yang digunakan',3,'Sampel wine merah dan putih dari Portugal · sumber UCI Wine Quality');
 const cards=[['6.497','baris pada data awal'],['1.177','duplikat identik dihapus'],['5.320','baris tersisa untuk eksplorasi'],['11','pengukuran kimia sebagai fitur']];
 const xs=[70,360,650,940];
 cards.forEach((a,i)=>{addText(s,a[0],xs[i],210,250,70,{size:'34pt',bold:true,color:i===2?C.teal:C.ink});addText(s,a[1],xs[i],284,248,55,{size:'15pt',color:C.muted});});
 line(s,70,377,1080,0,C.pale,2);
 addText(s,'Yang masuk ke PCA',72,411,450,26,{size:'13pt',bold:true,color:C.teal});
 addText(s,'Keasaman · gula · klorida · sulfur dioksida · densitas · pH · sulfat · alkohol · dan fitur kimia lain',72,452,1080,64,{size:'19pt'});
 addText(s,'quality dan wine_type disimpan di luar PCA untuk membantu membaca warna pada grafik.',72,562,1070,54,{size:'17pt',color:C.muted});
 note(s,'Sumber dataset: UCI Wine Quality, https://archive.ics.uci.edu/dataset/186/wine+quality. Data awal 6.497 baris, setelah drop_duplicates tersisa 5.320. Perlu tekankan deduplikasi dilakukan agar baris identik tidak mendapat bobot berulang; tidak berarti seluruh duplikat pasti salah.');
}
// 4. Conceptual pipeline
{
 const s=base('Cara kerja PCA',4,'Dari banyak pengukuran menjadi koordinat ringkas untuk setiap sampel.');
 const boxes=[
  {x:72,w:218,title:'11 fitur kimia',desc:'Satu baris = satu wine',color:C.ink},
  {x:350,w:218,title:'Standardisasi',desc:'Samakan skala fitur',color:C.teal},
  {x:628,w:218,title:'Cari arah utama',desc:'Variasi terbesar dahulu',color:C.wine},
  {x:906,w:250,title:'Proyeksi',desc:'Skor PC1 dan PC2',color:C.gold}
 ];
 boxes.forEach(b=>{rect(s,b.x,228,b.w,188,C.white,C.pale,10);rect(s,b.x,228,b.w,8,b.color);addText(s,b.title,b.x+18,270,b.w-36,42,{size:'19pt',bold:true});addText(s,b.desc,b.x+18,324,b.w-36,56,{size:'15pt',color:C.muted});});
 arrow(s,299,292,38,52,'#B6C7C2');arrow(s,577,292,38,52,'#B6C7C2');arrow(s,855,292,38,52,'#B6C7C2');
 addText(s,'PC1 menangkap variasi paling besar. PC2 menangkap variasi berikutnya dan tegak lurus PC1.',88,488,1080,64,{size:'20pt',bold:true});
 addText(s,'Setiap titik di plot adalah satu wine yang ditempatkan menurut skor PC1 dan PC2.',88,580,1080,42,{size:'16pt',color:C.muted});
 note(s,'Analogi: 11 angka tiap wine diringkas menjadi dua koordinat. PCA memilih sumbu baru berdasarkan variasi fitur, bukan label quality. Standardisasi penting karena nilai fitur berada pada skala yang berbeda.');
}
// 5. Math
{
 const s=base('Dasar matematis',5,'Intuisi rumus: samakan skala, cari arah variasi, lalu proyeksikan data.');
 const steps=[
  ['1','Standarkan fitur','z = (x − rata-rata) / simpangan baku'],
  ['2','Hitung kovarians','C = ZᵀZ / (n − 1)'],
  ['3','Cari arah utama','C v = λ v'],
  ['4','Proyeksikan data','T = Z V']
 ];
 steps.forEach((a,i)=>{let y=166+i*105;addText(s,a[0],78,y,50,48,{size:'25pt',bold:true,color:C.teal});addText(s,a[1],150,y,330,34,{size:'19pt',bold:true});addText(s,a[2],510,y,590,45,{size:'20pt',color:C.wine});if(i<3)line(s,150,y+70,960,0,C.pale,1);});
 addText(s,'Explained variance ratio = eigenvalue komponen ÷ total seluruh eigenvalue',150,600,980,36,{size:'17pt',bold:true,color:C.ink});
 note(s,'Terangkan simbol tanpa membaca rumus panjang. Z adalah data setelah standardisasi; v adalah arah baru; lambda menunjukkan banyak variasi pada arah tersebut. Skor baru muncul dari proyeksi data ke arah komponen.');
}
// 6. Manual example
{
 const s=base('Contoh hitung manual sederhana',6,'Data ilustrasi dua fitur: (1, 2), (2, 4), (3, 6)');
 addText(s,'Pusatkan data pada rata-rata (2, 4)',72,164,500,34,{size:'18pt',bold:true});
 addText(s,'(−1, −2)   (0, 0)   (1, 2)',72,210,500,44,{size:'21pt',color:C.teal});
 addText(s,'Setelah standardisasi, kovariansnya',654,164,500,34,{size:'18pt',bold:true});
 addText(s,'[ 1.5   1.5 ]\n[ 1.5   1.5 ]',654,205,430,88,{size:'22pt',color:C.wine});
 line(s,72,323,1080,0,C.pale,2);
 addText(s,'Eigenvalue',72,360,210,24,{size:'12pt',bold:true,color:C.muted});
 addText(s,'λ₁ = 3',72,400,250,46,{size:'25pt',bold:true});
 addText(s,'λ₂ = 0',72,453,250,46,{size:'25pt',bold:true});
 addText(s,'Arah komponen',410,360,240,24,{size:'12pt',bold:true,color:C.muted});
 addText(s,'PC1 = (1, 1) / √2',410,400,410,46,{size:'23pt',bold:true,color:C.teal});
 addText(s,'PC2 = (−1, 1) / √2',410,453,500,46,{size:'23pt',bold:true,color:C.wine});
 rect(s,940,376,206,128,'#E2F0EA','none',10);
 addText(s,'PC1 menangkap\n100% variasi',960,399,166,82,{size:'18pt',bold:true,color:C.teal,align:'center',valign:'middle'});
 addText(s,'Contoh buatan untuk memahami hitungan; bukan data wine asli.',72,574,1080,32,{size:'14pt',color:C.muted});
 note(s,'Langkah manual: titik-titik berbaris sempurna, sehingga satu arah saja (PC1) cukup menjelaskan semuanya. Eigenvalue kedua nol. Ini contoh sederhana untuk menjelaskan prosedur, bukan hasil dataset wine. StandardScaler menggunakan pembagi populasi dan kovarians memakai n−1; rasio variasi tidak berubah oleh faktor skala global itu.');
}
// 7. Implementation
{
 const s=base('Implementasi Python',7,'StandardScaler dan PCA dari scikit-learn');
 rect(s,72,168,738,385,'#17323A','none',10);
 const snippet='fitur = [c for c in df.columns if c not in ["quality", "wine_type"]]\nX = df[fitur]\n\nscaler = StandardScaler()\nZ = scaler.fit_transform(X)\n\npca = PCA()\nT = pca.fit_transform(Z)\n\nexplained = pca.explained_variance_ratio_';
 addText(s,snippet,100,196,684,330,{size:'17pt',font:'Menlo',color:'#F7F4EC',lineSpacing:1.18});
 addText(s,'Yang terjadi',865,190,300,30,{size:'14pt',bold:true,color:C.teal});
 addText(s,'1  Pilih 11 fitur kimia\n\n2  Ubah skala fitur\n\n3  Hitung skor komponen\n\n4  Baca variasi yang dijelaskan',865,240,320,260,{size:'17pt'});
 addText(s,'quality dan wine_type tidak menjadi input PCA.',865,538,320,48,{size:'14pt',bold:true,color:C.wine});
 note(s,'Terangkan bahwa df adalah tabel data. Kolom quality dan wine_type dikecualikan secara eksplisit. StandardScaler menyetarakan skala, sedangkan fit_transform PCA menghitung komponen sekaligus memberi koordinat tiap wine.');
}
// 8. Explained variance native editable charts
{
 const s=base('Hasil: berapa banyak variasi yang tertangkap?',8,'PC1 + PC2 = 49,67% variasi pada 11 fitur kimia');
 const rows=(await fs.readFile(path.join(root,'variasi_wine_pca.csv'),'utf8')).trim().split(/\r?\n/).slice(1).map(x=>x.split(','));
 const cats=rows.map(r=>r[0]);const evr=rows.map(r=>Math.round(Number(r[2])*10000)/10000);const cum=rows.map(r=>Math.round(Number(r[3])*10000)/10000);
 const common={chartFill:'none',chartLine:{style:'solid',fill:'none',width:0},plotAreaFill:'none',plotAreaLine:{style:'solid',fill:'none',width:0},hasLegend:false,xAxis:{textStyle:{typeface:FONT,fontSize:'10pt',fill:C.muted},line:{style:'solid',fill:C.pale,width:1},majorGridlines:null},yAxis:{min:0,max:100,majorUnit:20,textStyle:{typeface:FONT,fontSize:'10pt',fill:C.muted},majorGridlines:{style:'solid',fill:C.pale,width:1},title:{text:'Persen'}}};
 s.charts.add('bar',{...common,position:{left:58,top:158,width:554,height:382},categories:cats,series:[{name:'Variansi per komponen',values:evr,fill:C.teal}],barOptions:{direction:'column',grouping:'clustered',gapWidth:45},dataLabels:{showValue:true,position:'outEnd',numberFormatCode:'0.0',textStyle:{typeface:FONT,fontSize:'9pt',fill:C.ink}}});
 s.charts.add('line',{...common,position:{left:660,top:158,width:554,height:382},categories:cats,series:[{name:'Kumulatif',values:cum,fill:C.wine,line:{style:'solid',fill:C.wine,width:3},marker:{symbol:'circle',size:6,fill:C.wine}}],lineOptions:{smooth:false},dataLabels:{showValue:true,position:'top',numberFormatCode:'0.0',textStyle:{typeface:FONT,fontSize:'8pt',fill:C.ink}}});
 addText(s,'PC1  27,17%',82,578,305,38,{size:'19pt',bold:true,color:C.teal});
 addText(s,'PC2  22,50%',444,578,305,38,{size:'19pt',bold:true,color:C.wine});
 addText(s,'≥90% variasi tercapai dengan 8 komponen.',812,578,390,38,{size:'17pt',bold:true});
 note(s,'Jelaskan grafik kiri sebagai kontribusi tiap komponen, grafik kanan sebagai akumulasi. PC1 27,17%; PC2 22,50%; gabungan 49,67%. Data menunjukkan perlu 8 komponen untuk melampaui 90%. Sumber perhitungan: notebook PCA kelompok pada dataset UCI Wine Quality.');
}
// 9. Native scatter charts from actual PCA scores
{
 const s=base('Hasil: posisi sampel pada PC1 dan PC2',9,'Setiap titik adalah satu wine · label ditambahkan setelah PCA');
 const raw=(await fs.readFile(path.join(root,'proyeksi_wine_pca.csv'),'utf8')).trim().split(/\r?\n/);
 const head=raw[0].split(',');const ix=head.indexOf('PC1'),iy=head.indexOf('PC2'),iq=head.indexOf('quality'),it=head.indexOf('wine_type');
 const groupsQ=new Map(), groupsT=new Map();let minX=Infinity,maxX=-Infinity,minY=Infinity,maxY=-Infinity;
 for(const row of raw.slice(1)){const a=row.split(',');const x=Math.round(+a[ix]*1e6)/1e6,y=Math.round(+a[iy]*1e6)/1e6,q=a[iq],t=a[it];minX=Math.min(minX,x);maxX=Math.max(maxX,x);minY=Math.min(minY,y);maxY=Math.max(maxY,y);if(!groupsQ.has(q))groupsQ.set(q,{x:[],y:[]});groupsQ.get(q).x.push(x);groupsQ.get(q).y.push(y);if(!groupsT.has(t))groupsT.set(t,{x:[],y:[]});groupsT.get(t).x.push(x);groupsT.get(t).y.push(y);}
 const colors=['#3D6380','#5D947B','#D28B42','#913B4B','#8876A8','#C16D79','#2C9090'];
 const makeSeries=(map, keys, names, cols)=>keys.map((k,i)=>({name:names[i],xValues:map.get(k).x,values:map.get(k).y,fill:cols[i],marker:{symbol:'circle',size:3,fill:cols[i]}}));
 const axes={xAxis:{min:Math.floor(minX)-1,max:Math.ceil(maxX)+1,title:{text:'PC1 (27,17%)',textStyle:{typeface:FONT,fontSize:'10pt',fill:C.ink}},textStyle:{typeface:FONT,fontSize:'9pt',fill:C.muted},majorGridlines:{style:'solid',fill:C.pale,width:1}},yAxis:{min:Math.floor(minY)-1,max:Math.ceil(maxY)+1,title:{text:'PC2 (22,50%)',textStyle:{typeface:FONT,fontSize:'10pt',fill:C.ink}},textStyle:{typeface:FONT,fontSize:'9pt',fill:C.muted},majorGridlines:{style:'solid',fill:C.pale,width:1}}};
 const common={scatterOptions:{style:'marker'},chartFill:'none',chartLine:{style:'solid',fill:'none',width:0},plotAreaFill:'none',plotAreaLine:{style:'solid',fill:'none',width:0},hasLegend:true,legend:{position:'bottom',overlay:false,textStyle:{typeface:FONT,fontSize:'9pt',fill:C.ink}}};
 const qs=[...groupsQ.keys()].sort((a,b)=>+a- +b);
 s.charts.add('scatter',{...common,...axes,position:{left:62,top:168,width:560,height:408},title:'Warna menurut quality',titleTextStyle:{typeface:FONT,fontSize:'13pt',bold:true,fill:C.ink},series:makeSeries(groupsQ,qs,qs.map(q=>`Skor ${q}`),colors)});
 const ts=['red','white'];
 s.charts.add('scatter',{...common,...axes,position:{left:660,top:168,width:560,height:408},title:'Warna menurut jenis wine',titleTextStyle:{typeface:FONT,fontSize:'13pt',bold:true,fill:C.ink},series:makeSeries(groupsT,ts,['Merah','Putih'],[C.wine,C.gold])});
 addText(s,'Pola jenis wine lebih terlihat; skor kualitas masih banyak bertumpang tindih.',78,602,1110,36,{size:'16pt',bold:true});
 note(s,'Cara membaca: sumbu adalah skor PC1 dan PC2; setiap titik satu sampel. Plot kualitas menunjukkan warna bercampur. Plot jenis wine menunjukkan kecenderungan perbedaan posisi, tetapi ini hanya visualisasi dua komponen. Label warna tidak digunakan saat PCA dihitung. Jangan menyebutnya klasifikasi atau clustering. Dataset UCI Wine Quality.');
}
// 10. Loadings
{
 const s=base('Apa yang membentuk PC1 dan PC2?',10,'Koefisien terbesar membantu memberi konteks pada arah komponen.');
 addText(s,'PC1 · tiga koefisien absolut terbesar',72,164,520,34,{size:'17pt',bold:true,color:C.teal});
 addText(s,'Total sulfur dioxide',72,222,300,26,{size:'16pt'});rect(s,390,226,192,18,C.teal);addText(s,'+0,476',596,217,110,32,{size:'16pt',bold:true});
 addText(s,'Free sulfur dioxide',72,286,300,26,{size:'16pt'});rect(s,390,290,172,18,C.teal);addText(s,'+0,426',596,281,110,32,{size:'16pt',bold:true});
 addText(s,'Volatile acidity',72,350,300,26,{size:'16pt'});rect(s,390,354,157,18,C.wine);addText(s,'−0,390',596,345,110,32,{size:'16pt',bold:true});
 line(s,640,160,0,340,C.pale,2);
 addText(s,'PC2 · tiga koefisien absolut terbesar',690,164,530,34,{size:'17pt',bold:true,color:C.wine});
 addText(s,'Density',690,222,230,26,{size:'16pt'});rect(s,950,226,228,18,C.wine);addText(s,'+0,565',1182,217,80,32,{size:'16pt',bold:true});
 addText(s,'Alcohol',690,286,230,26,{size:'16pt'});rect(s,950,290,188,18,C.teal);addText(s,'−0,465',1145,281,95,32,{size:'16pt',bold:true});
 addText(s,'Residual sugar',690,350,230,26,{size:'16pt'});rect(s,950,354,149,18,C.wine);addText(s,'+0,368',1105,345,95,32,{size:'16pt',bold:true});
 addText(s,'Koefisien menunjukkan arah dan bobot pada kombinasi fitur; bukan sebab-akibat.',72,468,1120,50,{size:'17pt',bold:true});
 addText(s,'Tanda seluruh arah komponen dapat terbalik tanpa mengubah PCA.',72,539,1090,34,{size:'15pt',color:C.muted});
 note(s,'Angka dibaca sebagai loading/koefisien arah komponen; besar absolut lebih tinggi berarti fitur lebih kuat berkontribusi ke arah tersebut. Tanda adalah arah relatif. Eigenvector boleh dikalikan −1 sehingga interpretasi tanda tidak mutlak. Angka dari hasil notebook yang sama.');
}
// 11. conclusion & caveats
{
 const s=base('Kesimpulan dan batas interpretasi',11,'PCA berguna untuk eksplorasi; dua komponen bukan seluruh cerita.');
 addText(s,'49,67%',72,170,380,88,{size:'42pt',bold:true,color:C.teal});
 addText(s,'variasi ditampilkan oleh PC1 + PC2',74,260,420,54,{size:'19pt',bold:true});
 line(s,560,170,0,390,C.pale,2);
 addText(s,'Yang bisa kita simpulkan',620,174,520,30,{size:'15pt',bold:true,color:C.teal});
 addText(s,'• Dua komponen merangkum hampir setengah variasi fitur.\n\n• Jenis wine menunjukkan pola posisi pada proyeksi.\n\n• Skor kualitas masih bercampur pada plot.',620,222,555,230,{size:'19pt'});
 addText(s,'Batasan',72,394,300,28,{size:'15pt',bold:true,color:C.wine});
 addText(s,'Dua sumbu menghilangkan sebagian variasi. PCA sensitif terhadap skala dan pencilan, dan hanya merangkum pola linear.',72,438,430,116,{size:'17pt'});
 addText(s,'PCA tidak mengelompokkan atau memprediksi kualitas.',620,516,560,52,{size:'17pt',bold:true,color:C.wine});
 note(s,'Penutup: angka 49,67% menjelaskan cakupan variasi yang divisualisasikan, bukan akurasi. PCA memproyeksikan data ke dua sumbu; informasi sisanya ada di komponen berikutnya. Kita tidak menjalankan clustering atau klasifikasi dalam proyek unsupervised ini.');
}
// 12. References
{
 const s=base('Referensi',12,'Sumber data dan dokumentasi metode');
 addText(s,'DATASET',72,176,250,28,{size:'13pt',bold:true,color:C.teal});
 addText(s,'Cortez, P. et al. (2009). Wine Quality. UCI Machine Learning Repository.\nhttps://doi.org/10.24432/C56S3T\nLisensi dataset: Creative Commons Attribution 4.0 (CC BY 4.0).',72,221,1060,105,{size:'17pt'});
 line(s,72,355,1080,0,C.pale,2);
 addText(s,'METODE DAN IMPLEMENTASI',72,391,480,28,{size:'13pt',bold:true,color:C.wine});
 addText(s,'Scikit-learn, PCA documentation\nhttps://scikit-learn.org/stable/modules/generated/sklearn.decomposition.PCA.html\n\nScikit-learn, StandardScaler documentation\nhttps://scikit-learn.org/stable/modules/generated/sklearn.preprocessing.StandardScaler.html',72,435,1090,140,{size:'16pt'});
 addText(s,'Pengolahan: gabungkan wine merah dan putih, hapus baris duplikat, standardisasi 11 fitur kimia.',72,602,1090,36,{size:'14pt',color:C.muted});
 note(s,'Dataset: Cortez et al. UCI Wine Quality; lisensi CC BY 4.0. Implementasi menggunakan dokumentasi PCA dan StandardScaler scikit-learn. Dataset merah/putih digabung, duplicate rows dihapus, kemudian 11 fitur numerik distandardisasi.');
}

// Render previews and draft PPTX.
for (const [i,slide] of p.slides.items.entries()) {
  const png=await p.export({slide,format:'png',scale:1});
  await fs.writeFile(path.join(buildDir,`slide-${String(i+1).padStart(2,'0')}.png`),new Uint8Array(await png.arrayBuffer()));
}
const pptx=await PresentationFile.exportPptx(p);
await pptx.save(path.join(buildDir,'candidate.pptx'));
console.log(`Slides: ${p.slides.items.length}`);
