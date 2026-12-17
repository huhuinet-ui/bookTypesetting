const {test}=require('node:test'),assert=require('node:assert/strict');
const toc=require('../toc-pagination.js');

test('only multi-page directories with fewer than three lines need adjustment',()=>{
  for(const pages of [[],[1],[2],[3],[3,3],[4,7]])assert.equal(toc.sparse(pages),false);
  for(const pages of [[4,2],[1,8],[5,0]])assert.equal(toc.sparse(pages),true);
});
test('choose the first successful reduction, without paginating the whole book',async()=>{
  const tries=[];
  const fit=await toc.plan(async ratio=>{tries.push(ratio);return ratio>.6?[4,2]:[6];});
  assert.deepEqual(tries,[1,.8,.6]);assert.equal(fit.ratio,.6);
});
test('leave normal, single-page and impossible layouts unchanged',async()=>{
  for(const counts of [[1],[4,3],[5,1]]){
    const tries=[];const fit=await toc.plan(async ratio=>{tries.push(ratio);return counts;});
    assert.equal(fit.ratio,1);
    assert.equal(tries.length,toc.sparse(counts)?6:1);
  }
});
test('source spacing honors zero and does not modify saved settings',()=>{
  const styles=[{},{}],source={querySelectorAll:()=>styles.map(style=>({style}))};
  const params={toc1ChapterBefore:19.4,toc1ChapterAfter:16.4};
  toc.apply(source,params,0);assert.deepEqual(styles,[{marginTop:'0pt',marginBottom:'0pt'},{marginTop:'0pt',marginBottom:'0pt'}]);
  assert.equal(params.toc1ChapterBefore,19.4);assert.equal(params.toc1ChapterAfter,16.4);
});
test('measure wrapped rows as lines and omit the directory display title',()=>{
  const pages={querySelectorAll:()=>[{querySelector:()=>true,querySelectorAll:()=>[20,40].map(height=>({getBoundingClientRect:()=>({height})}))}]};
  assert.deepEqual(toc.countPages(pages,{getComputedStyle:()=>({lineHeight:'20px'})}),[3]);
});
