import path from 'node:path';
import { pathToFileURL } from 'node:url';
const skillDir='/Users/mfarhannabil/.codex/plugins/cache/openai-primary-runtime/presentations/26.1123.11515/skills/presentations';
const workspaceDir='/Users/mfarhannabil/Documents/ChatGPT/Machine Learning/wine-quality-pca';
const candidatePath=path.join(workspaceDir,'.pptx-build','candidate.pptx');
const finalPath=path.join(workspaceDir,'output','PCA_Wine_Quality.pptx');
const {finalizePresentation}=await import(pathToFileURL(path.join(skillDir,'container_tools/artifact_tool_utils.mjs')).href);
const result=await finalizePresentation({
 workspaceDir,candidatePath,finalPath,
 pythonExecutable:'/Users/mfarhannabil/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3',
 integrityValidatorPath:path.join(skillDir,'container_tools/inspect_presentation_package_integrity.py'),
 layoutValidatorPath:path.join(skillDir,'container_tools/inspect_presentation_layout_geometry.py'),
 layoutArgs:['--expected-slide-size-emu','12192000,6858000','--validate-bullet-geometry','--validate-heading-fit'],
 requiredNativeChartOwnerSlides:[8,9],requiredNativeTableOwnerSlides:[],materializeLiteralChartWorkbooks:true,
 fontPolicy:{basis:'design',families:['Verdana','Menlo','Arial']},
 verifyArtifactToolImport:true,
 receiptPath:path.join(workspaceDir,'.pptx-build','PCA_Wine_Quality.validation.json')
});
console.log(JSON.stringify(result,null,2));
