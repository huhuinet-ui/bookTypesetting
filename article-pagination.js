"use strict";
(function(root){
  const reductions=[.5,1,1.5,2];
  function reducedGap(original,points){return Math.max(0,original-Math.min(points,original*.2));}
  async function plan(measure){
    const initial=await measure(0);
    if(initial.pages<2 || !initial.proseOnly || initial.lines<1 || initial.lines>3)return null;
    for(const reduction of reductions){
      const next=await measure(reduction);
      if(next.pages<initial.pages)return {reduction};
    }
    return {protect:true};
  }
  function inspect(output,view){
    const pages=[...output.querySelectorAll('.pagedjs_page')].filter(p=>p.querySelector('.article'));
    const last=pages[pages.length-1],article=last?.querySelector('.article');
    if(!article)return {pages:0,lines:0,proseOnly:false};
    let lines=0;
    for(const p of article.querySelectorAll('.para')){
      lines+=Math.max(1,Math.round(p.getBoundingClientRect().height/parseFloat(view.getComputedStyle(p).lineHeight)));
    }
    const other=[...article.children].some(n=>!n.matches('.para') && (n.textContent.trim() || n.querySelector('img,table')));
    return {pages:pages.length,lines,proseOnly:!other};
  }
  function compress(article,params,points){
    const paragraphs=[...article.querySelectorAll(':scope > .para')].slice(-12);
    for(const p of paragraphs)p.style.marginBottom=`${reducedGap(params.bodyAfter,points)}pt`;
  }
  function protectEnding(source,params){
    const last=source.lastElementChild,prior=last.previousElementSibling;
    const stage=document.createElement('div');stage.className='article';
    stage.style.cssText=`position:absolute;left:-100000px;top:0;visibility:hidden;width:${params.pageW-params.mLeft-params.mRight}mm;`;
    const clone=last.cloneNode(true);stage.appendChild(clone);document.body.appendChild(stage);
    let bind=false;
    try{
      const height=(params.pageH-params.mTop-params.mBot)*96/25.4;
      const lastHeight=clone.getBoundingClientRect().height;
      if(lastHeight>height)return false;
      const lines=Math.round(lastHeight/parseFloat(getComputedStyle(clone).lineHeight));
      if(lines<=2 && prior?.matches('.para')){
        const previous=prior.cloneNode(true);clone.before(previous);
        bind=previous.getBoundingClientRect().height+(parseFloat(getComputedStyle(previous).marginBottom)||0)+lastHeight<=height;
      }
    }finally{stage.remove();}
    if(bind){
      const group=document.createElement('div');group.className='article-ending-group';group.style.breakInside='avoid';
      prior.before(group);group.append(prior,last);
    }else{last.style.breakInside='avoid';last.style.pageBreakInside='avoid';}
    return true;
  }
  async function prepare(fragment,params,css,engineSource,progress=()=>{}){
    params={...params};
    if(params.widowControl===false)return {adjusted:0,failed:0};
    const articles=[...fragment.querySelectorAll('.article:not(.appendix-article)')];
    let adjusted=0,failed=0;
    for(let i=0;i<articles.length;i++){
      const source=articles[i],last=source.lastElementChild;
      if(!last?.matches('.para') || source.querySelector('.poem-line'))continue;
      progress(i+1,articles.length);
      let result;
      try{
        result=await plan(async reduction=>{
          const wrapper=document.createElement('div');wrapper.className='body';
          const clone=source.cloneNode(true);wrapper.appendChild(clone);
          if(reduction)compress(clone,params,reduction);
          return TocPagination.measure(wrapper,css,engineSource,inspect);
        });
      }catch(error){console.warn('文章篇末试排未完成，保留原排版',error);failed++;continue;}
      if(!result)continue;
      if(result.reduction)compress(source,params,result.reduction);
      else{
        if(!protectEnding(source,params))continue;
      }
      adjusted++;
    }
    return {adjusted,failed};
  }
  const api={reducedGap,plan,inspect,compress,protectEnding,prepare};
  if(typeof module!=='undefined'&&module.exports)module.exports=api;
  else root.ArticlePagination=api;
})(globalThis);
