"use strict";
(function(root){
  const ratios=[.8,.6,.4,.2,0];
  const sparse=counts=>counts.length>1 && counts.some(lines=>lines<3);
  async function plan(measure){
    const initial=await measure(1);
    if(!sparse(initial))return {ratio:1,initial,final:initial};
    for(const ratio of ratios){
      const counts=await measure(ratio);
      if(counts.length && !sparse(counts))return {ratio,initial,final:counts};
    }
    return {ratio:1,initial,final:initial};
  }
  function apply(toc,params,ratio){
    for(const heading of toc.querySelectorAll('.toc-section-title')){
      heading.style.marginTop=`${params.toc1ChapterBefore*ratio}pt`;
      heading.style.marginBottom=`${params.toc1ChapterAfter*ratio}pt`;
    }
  }
  function countPages(pages,view){
    return [...pages.querySelectorAll('.pagedjs_page')].filter(page=>page.querySelector('.toc-reference')).map(page=>{
      let lines=0;
      for(const row of page.querySelectorAll('.toc-section-title,.toc-reference-row,.toc-volume-title')){
        const height=row.getBoundingClientRect().height,lineHeight=parseFloat(view.getComputedStyle(row).lineHeight);
        if(height>0 && lineHeight>0)lines+=Math.max(1,Math.round(height/lineHeight));
      }
      return lines;
    });
  }
  // Shared, isolated trial pagination. Never consume the real source or styles.
  async function measure(sourceNode,css,engineSource,inspect=countPages){
      const frame=document.createElement('iframe');
      frame.setAttribute('aria-hidden','true');frame.tabIndex=-1;
      frame.style.cssText='position:absolute;left:-100000px;top:0;width:1200px;height:1000px;visibility:hidden;border:0;';
      document.body.appendChild(frame);
      let timer;
      try{
        const doc=frame.contentDocument,view=frame.contentWindow;
        doc.open();doc.write('<!doctype html><html><head><meta charset="utf-8"></head><body></body></html>');doc.close();
        view.PagedConfig={auto:false};
        const script=doc.createElement('script');script.textContent=engineSource;doc.head.appendChild(script);
        const source=doc.createDocumentFragment(),clone=doc.importNode(sourceNode,true);
        clone.classList.remove('break-page');source.appendChild(clone);
        const output=doc.createElement('div');doc.body.appendChild(output);
        await Promise.race([
          new view.Paged.Previewer().preview(source,[{'toc-preflight.css':css}],output),
          new Promise((_,reject)=>{timer=setTimeout(()=>reject(new Error('分页试排超时')),30000);})
        ]);
        return inspect(output,view);
      }finally{clearTimeout(timer);frame.remove();}
  }
  async function prepare(fragment,params,css,engineSource){
    params={...params};
    const toc=fragment.querySelector('.toc-reference-wrap');
    if(!toc || params.toc1AutoCompact===false || !(params.toc1ChapterBefore+params.toc1ChapterAfter>0) || !toc.querySelector('.toc-section-title'))return null;
    const result=await plan(ratio=>{
      const clone=toc.cloneNode(true);apply(clone,params,ratio);
      return measure(clone,css,engineSource);
    });
    if(result.ratio<1)apply(toc,params,result.ratio);
    return result;
  }
  const api={plan,sparse,apply,countPages,measure,prepare};
  if(typeof module!=='undefined'&&module.exports)module.exports=api;
  else root.TocPagination=api;
})(globalThis);
