"use strict";
// Shared by the browser and the format regression tests.
(function(root){
  const FORMAT="book-typesetting-project", VERSION=1;
  function normalize(data,groups){
    if(!data || data.format!==FORMAT)throw new Error("这不是图书排版工程文件。");
    if(data.version!==VERSION)throw new Error("不支持此工程版本，请使用兼容版本的排版工具。");
    if(!data.settings || typeof data.settings!=="object" || Array.isArray(data.settings))throw new Error("工程缺少排版设置。");
    const settings={};
    for(const group of groups)for(const item of group.items){
      let value=Object.hasOwn(data.settings,item.k)?data.settings[item.k]:item.d;
      if(item.k==='chapterTextColor' && !Object.hasOwn(data.settings,item.k)){
        const legacy=/纸飞机|指纹树/.test(data.settings.chapterStyle||'')?'chapter5TitleColor':'chapter4TitleColor';
        value=data.settings[legacy]||item.d;
      }
      if(item.k==='tocStyle'){
        const legacy={'版式一：简洁目录':'版式一：分章序号+作者页码','版式二：分章序号+作者页码':'版式一：分章序号+作者页码','版式三：年轮枝叶+右侧层级目录':'版式二：年轮枝叶+右侧层级目录','版式四：竖排章节+标题页码':'版式三：竖排章节+标题页码'};
        if(Object.hasOwn(legacy,value))value=legacy[value];
      }
      if(item.k==='poemStyle' && value==='版式二：左对齐·13磅·四行一节'){
        value='版式二：左对齐·20磅·四行一节';
      }
      if((item.k==='toc1ChapterBefore'||item.k==='toc1ChapterAfter') && !Object.hasOwn(data.settings,item.k)){
        const number=(key,fallback)=>typeof data.settings[key]==='number' && Number.isFinite(data.settings[key])?data.settings[key]:fallback;
        const scale=(number('pageW',140)+2*(number('bleed',3)+number('printMargin',10)))/(484.724*25.4/72);
        value=Math.round((item.k==='toc1ChapterBefore'?20:17)*scale*10)/10;
      }
      let valid=false;
      if(item.t==="num")valid=typeof value==="number" && Number.isFinite(value) && (item.min==null||value>=item.min) && (item.max==null||value<=item.max);
      else if(item.t==="bool")valid=typeof value==="boolean";
      else if(item.t==="select")valid=item.opts.includes(value);
      else if(item.t==="color")valid=typeof value==="string" && /^#[\da-f]{6}$/i.test(value);
      else valid=typeof value==="string";
      if(!valid)throw new Error("工程参数无效："+item.l);
      settings[item.k]=value;
    }
    const source=data.source && typeof data.source==="object"?data.source:{};
    return {settings,source:{markdownName:typeof source.markdownName==="string"?source.markdownName:""},pdfQuality:data.pdfQuality==="print"?"print":"fast"};
  }
  const api={FORMAT,VERSION,normalize};
  if(typeof module!=="undefined" && module.exports)module.exports=api;
  else root.BookProjectFormat=api;
})(globalThis);
