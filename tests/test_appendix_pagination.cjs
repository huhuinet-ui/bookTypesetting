const assert=require('node:assert/strict');
const {layout,plan}=require('../appendix-pagination.js');
const prose=(height=90,after=15)=>({height,after,lines:4,lineHeight:height/4,prose:true,keep:true});
{
  const blocks=Array.from({length:4},()=>prose());
  assert.equal(layout(blocks,400).length,2);
  const adjustment=plan(blocks,400);
  assert(adjustment.reduction>0&&adjustment.reduction<=1);
  assert.equal(layout(blocks,400,adjustment.reduction).length,1);
  assert.deepEqual(blocks,Array.from({length:4},()=>prose()),'planner must not mutate manuscript metrics');
}
{
  const blocks=Array.from({length:5},()=>prose(80,20));
  assert.deepEqual(plan(blocks,400),{bindFrom:3},'restore spacing and bind the preceding paragraph if shrinking fails');
}
assert.equal(plan([prose()],400),null,'single-page articles are unchanged');
assert.equal(plan(Array.from({length:6},()=>prose(80,20)),400),null,'substantial final pages are unchanged');
{
  const pages=layout([{height:240,after:0,lines:0,keep:true},
    {height:210,after:0,lines:7,lineHeight:30,prose:true,keep:false}],400);
  assert.deepEqual(pages.map(p=>p.lines),[4,3],'split prose preserves at least three lines on both pages');
}
console.log('Appendix planner: bounded compression, fallback, scope and 3-line splits passed');
