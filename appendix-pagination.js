"use strict";
(function(root){
  // A bounded, source-only preflight. Paged.js still owns all actual pagination.
  function layout(blocks,height,reduction=0){
    let page=0,used=0;const pages=[{lines:0,first:0}];
    const next=i=>{page++;used=0;pages.push({lines:0,first:i});};
    blocks.forEach((b,i)=>{
      const gap=Math.max(0,b.after-(b.prose?Math.min(2*96/72,b.after*.2)*reduction:0));
      let lines=b.lines||0,remaining=b.height;
      if(b.keep && remaining<=height && used+remaining>height)next(i);
      while(used+remaining>height && remaining>0){
        if(!lines||b.keep){if(used)next(i);break;}
        const fit=Math.floor((height-used)/b.lineHeight);
        // Three lines on either side when a paragraph must split.
        let take=Math.min(fit,lines-3);
        if(take<3){if(used){next(i);continue;}take=Math.max(1,fit);}
        used+=take*b.lineHeight;remaining-=take*b.lineHeight;lines-=take;
        pages[page].lines+=take;next(i);
      }
      used+=remaining;pages[page].lines+=lines;
      used+=gap;
    });
    return pages;
  }
  function plan(blocks,height){
    const initial=layout(blocks,height),tail=initial[initial.length-1];
    if(initial.length<2||tail.lines>4||tail.lines<1)return null;
    for(const reduction of [.25,.5,.75,1]){
      if(layout(blocks,height,reduction).length<initial.length)return {reduction};
    }
    // Bind the preceding paragraph and the complete tail, never arbitrary DOM
    // siblings or a whole article. Cap the group at a full text page.
    const from=Math.max(0,tail.first-1);
    if(blocks.slice(from).every(b=>b.prose) && blocks.slice(from).reduce((n,b)=>n+b.height+b.after,0)<height)
      return {bindFrom:from};
    return null;
  }
  function prepare(fragment,params){
    const stage=document.createElement('div');
    stage.style.cssText=`position:absolute;left:-100000px;top:0;visibility:hidden;width:${params.pageW-params.mLeft-params.mRight}mm;`;
    document.body.appendChild(stage);
    let adjusted=0;
    try{
      for(const source of fragment.querySelectorAll('.article.appendix-article')){
        for(const p of source.querySelectorAll('.para'))bindEnding(p);
        if(source.querySelector('.poem-line,.img-unit,.manuscript-table,.number-list-row,.body-list,.manuscript-quote'))continue;
        const article=source.cloneNode(true);stage.replaceChildren(article);
        const children=[...article.children];
        const blocks=children.map(node=>{
          const style=getComputedStyle(node),prose=node.classList.contains('para');
          const lineHeight=parseFloat(style.lineHeight)||params.bodyLine*96/72;
          const height=node.getBoundingClientRect().height;
          const lines=prose?Math.max(1,Math.round(height/lineHeight)):0;
          return {height:height+(parseFloat(style.marginTop)||0),after:parseFloat(style.marginBottom)||0,lineHeight,lines,prose,keep:!prose||lines<=6};
        });
        const result=plan(blocks,(params.pageH-params.mTop-params.mBot)*96/25.4);
        const originals=[...source.children];
        // Static protection is scoped to appendix prose, and never modifies P.
        blocks.forEach((b,i)=>{if(b.prose&&b.keep)originals[i].style.breakInside='avoid';});
        if(!result)continue;
        if(result.reduction){
          blocks.forEach((b,i)=>{if(b.prose)originals[i].style.marginBottom=Math.max(0,b.after-Math.min(2,b.after*.2*72/96)*96/72*result.reduction)+'px';});
        }else{
          const group=document.createElement('div');group.className='appendix-ending-group';group.style.breakInside='avoid';
          originals[result.bindFrom].before(group);
          originals.slice(result.bindFrom).forEach(node=>group.appendChild(node));
        }
        adjusted++;
      }
    }finally{stage.remove();}
    return adjusted;
  }
  function bindEnding(paragraph){
    const text=paragraph.textContent,chars=[...text];
    const letters=chars.map((c,i)=>/[\p{L}\p{N}]/u.test(c)?i:-1).filter(i=>i>=0);
    if(letters.length<2)return;
    const index=letters[letters.length-2];
    if(chars.length-index>12)return;
    const offset=chars.slice(0,index).join('').length;
    const walker=document.createTreeWalker(paragraph,NodeFilter.SHOW_TEXT);
    let node,seen=0;
    while((node=walker.nextNode())){
      if(seen+node.length>offset){
        const range=document.createRange();range.setStart(node,offset-seen);range.setEnd(paragraph,paragraph.childNodes.length);
        const span=document.createElement('span');span.className='appendix-ending-text';span.style.whiteSpace='nowrap';
        span.appendChild(range.extractContents());range.insertNode(span);break;
      }
      seen+=node.length;
    }
  }
  const api={layout,plan,prepare};
  if(typeof module!=='undefined'&&module.exports)module.exports=api;
  else root.AppendixPagination=api;
})(globalThis);
