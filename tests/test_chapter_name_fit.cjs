const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict');
const html=fs.readFileSync(require('node:path').join(__dirname,'../排版工具.html'),'utf8');
const context=vm.createContext({});
vm.runInContext(html.slice(html.indexOf('function chapterNameFitSize('),html.indexOf('async function collectChapterTitleFitPlan(')),context);
assert.equal(context.chapterNameFitSize(21,240,s=>s*2),21);
for(const width of [130,240,400]){
  const size=context.chapterNameFitSize(21.5,width,s=>s*30);
  assert(size<=21.5);assert(size*30<=width*.96);
}
console.log('Chapter titles shrink to one line without enlarging short titles');
