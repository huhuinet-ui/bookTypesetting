const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(path.join(__dirname,'../排版工具.html'),'utf8');let style=1;
const context=vm.createContext({P:{pad:2,chapterTocSize:14,chapterTocBold:true,tocEntrySize:10},esc:String,
  isIllustratedToc:()=>style===3,isReferenceToc:()=>style===2,isVerticalToc:()=>style===4,
  renderTocEntry:(label,key,size,bold,indent)=>`<div class="toc-entry" data-key="${key}" data-size="${size}" data-indent="${indent}">${label}</div>`});
vm.runInContext(source.slice(source.indexOf('function endmatterEntries('),source.indexOf('function renderVerticalToc(')),context);
for(style=1;style<=4;style++){
  const html=context.renderAfterwordToc({chapters:[{}],appendices:[{title:'附录：计划',text:'内容',articles:[]}]});
  assert(html.includes('data-toc-level="chapter"'));
  if(style===1){assert(html.includes('data-size="14"'));assert(html.includes('data-indent="0"'));}
  if(style===2)assert(html.includes('toc-section-title'));
  if(style===3)assert(html.includes('toc-illustrated-chapter'));
  if(style===4)assert(html.includes('toc-vertical-label'));
}
console.log('Appendices appear at chapter level in all four preview TOC styles');
