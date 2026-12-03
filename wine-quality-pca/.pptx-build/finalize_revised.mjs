import path from 'node:path';import {pathToFileURL} from 'node:url';
const skillDir='/Users/mfarhannabil/.codex/plugins/cache/openai-primary-runtime/presentations/26.1123.11515/skills/presentations';
const workspaceDir='/Users/mfarhannabil/Documents/ChatGPT/Machine Learning/wine-quality-pca';
const candidatePath=path.join(workspaceDir,'.pptx-build','candidate-revised.pptx');
const finalPath=path.join(workspaceDir,'output','Wine_Quality_PCA_ML_Enhanced.pptx');
const {finalizePresentation}=await import(pathToFileURL(path.join(skillDir,'container_tools/artifact_tool_utils.mjs')).href);
const result=await finalizePresentation({workspaceDir,candidatePath,finalPath,
 pythonExecutable:'/Users/mfarhannabil/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3',
 integrityValidatorPath:path.join(skillDir,'container_tools/inspect_presentation_package_integrity.py'),
 layoutValidatorPath:path.join(skillDir,'container_tools/inspect_presentation_layout_geometry.py'),
 layoutArgs:['--expected-slide-size-emu','9144000,5143500','--validate-bullet-geometry','--validate-heading-fit'],
 requiredNativeChartOwnerSlides:[],requiredNativeTableOwnerSlides:[],
 fontPolicy:{basis:'reference',families:['Arial','Courier New'],referencePath:'/Users/mfarhannabil/Downloads/Wine_Quality_PCA_ML.pptx',referenceSha256:'64a5431e9ce6d703410cc476e2049a85a542cc08a28b30356438bc92d7dc8631'},
 verifyArtifactToolImport:true,receiptPath:path.join(workspaceDir,'.pptx-build','Enhanced.validation.json')});
console.log(JSON.stringify({finalPath:result.finalPath,slides:result.packageIntegrity?.slide_count,checks:{package:result.packageIntegrity?.status,layout:result.presentationLayout?.finding_count,import:result.firstPartyImport?.passed}},null,2));
