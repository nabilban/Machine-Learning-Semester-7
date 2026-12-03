import { FileBlob, PresentationFile } from '@oai/artifact-tool';
const p=await PresentationFile.importPptx(await FileBlob.load('/Users/mfarhannabil/Downloads/Wine_Quality_PCA_ML.pptx'));
for(const sn of [2,3,4,5,6,8,9,10,11,12,13]){
 const s=p.slides.items[sn-1];
 console.log('\nSLIDE',sn,'size',s.size,'elements',s.shapes.items.length);
 for(const sh of s.shapes.items){ console.log(JSON.stringify({id:sh.id,text:typeof sh.text==='string'?sh.text:sh.text?.toString?.(),pos:sh.position,fontSize:sh.text?.style?.fontSize,color:sh.text?.style?.color,font:sh.text?.style?.typeface})); }
}
