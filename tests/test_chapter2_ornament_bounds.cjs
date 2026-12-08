const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm'),assert=require('node:assert/strict');
const source=fs.readFileSync(path.join(__dirname,'../排版工具.html'),'utf8');
const fn=source.slice(source.indexOf('function chap2OrnamentSVG('),source.indexOf('function addChap2Frame('));
for(const [pageW,pageH,inset] of [[140,200,13],[92,126,13],[148,210,0]]){
  const context=vm.createContext({P:{pageW,pageH},printInset:()=>inset});vm.runInContext(fn,context);
  const svg=context.chap2OrnamentSVG();
  const rect=/<svg x="([\d.]+)" y="([\d.]+)" width="([\d.]+)" height="([\d.]+)" viewBox="[^"]+" overflow="hidden">/.exec(svg);
  assert(rect);const [x,y,w,h]=rect.slice(1).map(Number);
  assert.equal(x,inset+2);assert.equal(y,inset+2);
  assert.equal(x+w,inset+pageW-2);assert.equal(y+h,inset+pageH-2);
  assert.equal((svg.match(/<path /g)||[]).length,21);
  const wordSvg=context.chap2OrnamentSVG(true);
  assert(wordSvg.includes(`viewBox="${inset+2} ${inset+2} ${pageW-4} ${pageH-4}"`));
  const overlaySource=source.slice(source.indexOf('function addChap2Ornament('),source.indexOf('function addHeader('));
  context.document={createElement:()=>({style:{}})};
  vm.runInContext(overlaySource,context);
  let overlay;
  context.addChap2Ornament({appendChild:el=>{overlay=el;}});
  assert(overlay.style.cssText.includes(`left:${inset+2}mm;top:${inset+2}mm;width:${pageW-4}mm;height:${pageH-4}mm;`));
  assert(overlay.style.cssText.includes('overflow:hidden;contain:paint;'));
  assert.equal(overlay.innerHTML,wordSvg);
}
console.log('Chapter two ornament stays within trim with 2 mm safety space');
