const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
(async()=>{
  const elements=new Map(),requests=[],errors=[];
  const document={querySelectorAll:()=>[],getElementById:id=>{
    if(!elements.has(id))elements.set(id,{disabled:false,textContent:'',style:{},addEventListener(){}});
    return elements.get(id);
  }};
  const source=new Blob(['#### 文章\n正文']);
  let downloaded=false;
  const context=vm.createContext({document,Blob,Map,Set,JSON,Error,TypeError,
    parsedData:{chapters:[]},exportingPDF:false,location:{protocol:'http:',hostname:'127.0.0.1'},
    P:{chapterStyle:'版式一'},markdownRelPath:'书稿.md',markdownSnapshot:source,folderFiles:new Map([['书稿.md',source]]),
    BOOK_NAME:'书稿',readForm(){},applyZoom(){},collectImgPaths:()=>[],crypto:{randomUUID:()=> 'test-upload-session'},
    alert:message=>errors.push(message),
    fetch:async(url,options)=>{
      requests.push({url,options});
      if(url==='/api/session')return {ok:true,json:async()=>({token:'token',wordBinaryExport:true})};
      return {ok:true,blob:async()=>new Blob(['word bytes'])};
    }
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../word-export.js'),'utf8'),context);
  context.didDownload=()=>{downloaded=true;};
  vm.runInContext('downloadWordBlob=()=>didDownload();',context);
  // No prepareTitleFit, titleFitEntries or renderBook exists in this page.
  await context.exportNativeWord();
  assert.deepEqual(errors,[]);
  assert.equal(downloaded,true);
  const payload=JSON.parse(requests.find(request=>request.url==='/api/export-word').options.body);
  assert.equal(payload.source,'书稿.md');assert.equal(payload.files.length,1);
  assert.equal(elements.get('exportWord').disabled,false);
  const fitted=[{kind:'chapter',text:'长章节标题',size:9.5,enabled:true}];
  context.collectChapterTitleFitPlan=async()=>fitted;
  vm.runInContext('cachedWord=null;',context);
  await context.exportNativeWord();
  const secondPayload=JSON.parse(requests.filter(request=>request.url==='/api/export-word').at(-1).options.body);
  assert.deepEqual(secondPayload.titleFitPlan,fitted);
  assert.deepEqual(errors,[]);
  console.log('Word export succeeds without obsolete title-fit globals');
})().catch(error=>{console.error(error);process.exitCode=1;});
