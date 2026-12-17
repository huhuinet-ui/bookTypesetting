const {test}=require('node:test'),assert=require('node:assert/strict');
const article=require('../article-pagination.js');

test('only sparse prose endings are changed',async()=>{
  for(const state of [{pages:1,lines:1,proseOnly:true},{pages:3,lines:4,proseOnly:true},{pages:2,lines:1,proseOnly:false}]){
    let calls=0;assert.equal(await article.plan(async()=>{calls++;return state;}),null);assert.equal(calls,1);
  }
});
test('use the smallest successful bounded reduction',async()=>{
  const attempts=[];
  const fit=await article.plan(async points=>{attempts.push(points);return {pages:points>=1?2:3,lines:1,proseOnly:true};});
  assert.deepEqual(attempts,[0,.5,1]);assert.deepEqual(fit,{reduction:1});
});
test('failed shrinking requests paragraph protection, not compressed spacing',async()=>{
  const attempts=[];
  const fit=await article.plan(async points=>{attempts.push(points);return {pages:3,lines:2,proseOnly:true};});
  assert.deepEqual(attempts,[0,.5,1,1.5,2]);assert.deepEqual(fit,{protect:true});
});
test('shrink no more than two points or 20 percent, with zero preserved',()=>{
  assert.equal(article.reducedGap(17.5,2),15.5);
  assert.equal(article.reducedGap(4,2),3.2);
  assert.equal(article.reducedGap(0,2),0);
  const rows=Array.from({length:15},()=>({style:{}}));
  article.compress({querySelectorAll:()=>rows},{bodyAfter:17.5},1);
  assert.deepEqual(rows.slice(0,3).map(r=>r.style),[{},{},{}]);
  assert.ok(rows.slice(3).every(r=>r.style.marginBottom==='16.5pt'));
});
test('explicitly disabling widow control skips preflight',async()=>{
  const result=await article.prepare({querySelectorAll:()=>{throw Error('must not inspect');}},{widowControl:false});
  assert.deepEqual(result,{adjusted:0,failed:0});
});
