import fs from 'node:fs/promises';
import { FileBlob, PresentationFile } from '@oai/artifact-tool';
const source='/Users/mfarhannabil/Downloads/Wine_Quality_PCA_ML.pptx';
const out='/Users/mfarhannabil/Documents/ChatGPT/Machine Learning/wine-quality-pca/.pptx-build/candidate-revised.pptx';
const build='/Users/mfarhannabil/Documents/ChatGPT/Machine Learning/wine-quality-pca/.pptx-build/revised';
const p=await PresentationFile.importPptx(await FileBlob.load(source));
function change(slideNo, oldPart, replacement){
 const slide=p.slides.items[slideNo-1];
 const shape=slide.shapes.items.find(x=>String(x.text??'').includes(oldPart));
 if(!shape)throw new Error(`Missing text on slide ${slideNo}: ${oldPart}`);
 shape.text=replacement;
 shape.text.autoFit='shrinkText';
 return shape;
}
change(3,'PC1 menangkap variasi terbesar','Arah Variasi Terbesar\nPC1 adalah skor ringkasan tiap wine pada arah yang menangkap variasi terbesar dari 11 fitur. PC2 adalah skor pada arah kedua yang tegak lurus PC1. Keduanya sumbu baru, bukan fitur atau label kualitas.');
change(5,'z = (x - mean) / s','zᵢⱼ = (xᵢⱼ − μⱼ) / σⱼ     → standarkan fitur\nC = ZᵀZ / (n − 1)             → hitung kovarians\nC vₖ = λₖvₖ                   → cari arah komponen\nT = ZVₖ                          → hitung skor PC\nEVRₖ = λₖ / ∑ⱼλⱼ             → bagian variasi tiap PC');
change(5,'Tanda eigenvector bisa terbalik tanpa mengubah makna PCA','μ = rata-rata; σ = simpangan baku; λ = variasi pada komponen. Tanda arah eigenvector boleh terbalik tanpa mengubah hasil PCA.');
change(6,'Titik (1,2), (2,4), (3,6). Rata-rata (2,4). Setelah standardisasi, kovarians [[1,5; 1,5], [1,5; 1,5]]','Data dan kovarians\nTitik: (1,2), (2,4), (3,6)\nRata-rata: (2,4)\nSetelah dipusatkan: (−1,−2), (0,0), (1,2)\nSetelah standardisasi, tiap kolom: (−√1,5; 0; √1,5)\nKovarians sampel: C = [[1,5, 1,5], [1,5, 1,5]]');
change(6,'Eigenvalue 3 dan 0. PC1 searah (1,1)/akar 2 dan menjelaskan 100% variasi. Contoh ini sengaja sederhana, bukan data wine','Arah dan arti hasil\nEigenvalue: λ₁ = 3, λ₂ = 0\nPC1 = (1,1)/√2; PC2 = (−1,1)/√2\nSkor proyeksi: PC1 = (−√3, 0, √3); PC2 = (0,0,0)\nEVR₁ = 3/(3+0) = 100%\nKarena titik segaris, satu arah cukup menjelaskan seluruh variasi. Ini contoh buatan, bukan data wine.');
change(10,'Pewarnaan dilakukan setelah PCA. Warna yang tumpang tindih menunjukkan batas tampilan 2D.','Pada proyeksi ini, wine merah dan putih tampak lebih berbeda; skor kualitas banyak bertumpang tindih. Ini pola pada tampilan 2D, bukan prediksi kualitas.');
change(11,'total sulfur dioxide (+0,476), free sulfur dioxide (+0,426), volatile acidity (-0,390)','PC1\nKoefisien terbesar: total sulfur dioxide (+0,476), free sulfur dioxide (+0,426), volatile acidity (−0,390). Skor PC1 yang lebih tinggi cenderung searah dengan sulfur dioksida lebih tinggi dan volatile acidity lebih rendah.');
change(11,'density (+0,565), alcohol (-0,465), residual sugar (+0,368)','PC2\nKoefisien terbesar: density (+0,565), alcohol (−0,465), residual sugar (+0,368). Skor PC2 yang lebih tinggi cenderung searah dengan density dan gula residu lebih tinggi serta alcohol lebih rendah. Ini hubungan pada komponen, bukan sebab-akibat.');
change(12,'Ini galat rekonstruksi pada data yang sama, bukan akurasi klasifikasi. Dengan semua komponen, data kembali seperti semula.','MSE 0,5033 adalah rata-rata kuadrat selisih pada fitur yang sudah distandardisasi, bukan pada satuan kimia asli. Angka ini menunjukkan bahwa rekonstruksi dari dua komponen masih menyisakan perbedaan pada data. Ini bukan akurasi prediksi; dengan 11 komponen, data standar dapat direkonstruksi kembali.')
change(13,'5.320 wine diringkas dari 11 fitur menjadi dua komponen. PC1 27,17% dan PC2 22,50%; total 49,67%. Untuk 90% variasi dibutuhkan 8 komponen.','Dua sumbu pertama memampatkan 11 pengukuran menjadi peta 2D yang mudah dilihat, tetapi peta ini hanya membawa 49,67% variasi. Jadi, sekitar separuh pola kimia lain tidak terlihat di grafik tersebut. Delapan komponen dibutuhkan untuk merangkum 90% variasi.');
change(13,'PCA sensitif terhadap skala dan pencilan, hanya menangkap struktur linear, dan tidak menjamin pemisahan kualitas. Sumbu bukan skor kualitas.','PCA perlu standardisasi karena skala fitur berbeda dan sensitif terhadap pencilan. Di grafik, jenis wine terlihat lebih berbeda daripada skor kualitas. Ini menunjukkan pola kimia terkait jenis wine lebih tampak dalam dua sumbu tersebut; PCA tidak membuktikan sebab-akibat dan tidak memprediksi kualitas.');
await fs.mkdir(build,{recursive:true});
for(const [i,s] of p.slides.items.entries()){
 const png=await p.export({slide:s,format:'png',scale:1});
 await fs.writeFile(`${build}/slide-${String(i+1).padStart(2,'0')}.png`,new Uint8Array(await png.arrayBuffer()));
}
const pptx=await PresentationFile.exportPptx(p);await pptx.save(out);
console.log(JSON.stringify({slides:p.slides.items.length,out}));
