import fs from 'node:fs/promises';
import path from 'node:path';
import { FileBlob, PresentationFile } from '@oai/artifact-tool';
const src='/Users/mfarhannabil/Downloads/Wine_Quality_PCA_ML.pptx';
const out='/Users/mfarhannabil/Documents/ChatGPT/Machine Learning/wine-quality-pca/.pptx-build/friend';
await fs.mkdir(out,{recursive:true});
const p=await PresentationFile.importPptx(await FileBlob.load(src));
for(const [i,s] of p.slides.items.entries()){
 const png=await p.export({slide:s,format:'png',scale:.6});
 await fs.writeFile(path.join(out,`slide-${String(i+1).padStart(2,'0')}.png`),new Uint8Array(await png.arrayBuffer()));
}
console.log(p.slides.items.length);
