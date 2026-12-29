const test=require('node:test'),assert=require('node:assert/strict');
const {prepare}=require('../fulfillment-check-routes.js');
const F=require('../fulfillment-core.js');
const first='海外事业一部',us=first+'*美洲部',multi=first+'*多渠道部',eu=first+'*欧洲部';
function demand(row,fields={}){
 return {id:'fulfillment:徐英:'+row,sheet:'徐英',row,kind:'fulfillment',qty:10,code:'001',ids:[],rawSupplier:'甲',rawDivision:first,rawChannel:'',owner:'运营甲',...fields};
}
function po(id,org='主体甲',fields={}){
 return {kind:'po',ids:[id],rawDivision:first,purchaseOrg:org,documentStatus:'已审核',...fields};
}
function run(f,p=[],inputs={}){
 const rowsByOrder=new Map();
 for(const line of p)for(const id of line.ids){
  if(!rowsByOrder.has(id))rowsByOrder.set(id,[]);
  rowsByOrder.get(id).push(line);
 }
 return prepare({p,f,rowsByOrder,...inputs});
}
function directory(...routes){
 return {byName:new Map([['运营甲',routes.map(v=>({values:[v]}))]])};
}

test('双方保留原表一级归属及有效渠道，英国和欧盟组均按欧洲部核对',()=>{
 const p=[po('A','主体甲',{rawDivision:eu+'*亚马逊英国组',owner:'王鑫',division:'国内事业部',channel:'国内事业部'})];
 const f=[demand(2,{rawChannel:eu+'*亚马逊欧盟组',owner:'李佳艳',orderDate:'2026-10-01',channel:multi}),
  demand(3,{rawDivision:'国内事业部',owner:'王志豪',division:first,channel:multi}),
  demand(4,{rawDivision:'海外事业二部'}),demand(5,{rawDivision:'DME BU',rawChannel:'DME BU'}),
  demand(6,{rawDivision:'全球招商事业部',rawChannel:'全球招商事业部*业务一部'}),
  demand(7,{owner:'王志豪',division:'国内事业部',channel:'国内事业部'})];
 assert.deepEqual(run(f,p).channelChoices,[]);
 assert.deepEqual(p.map(r=>[r.division,r.channel]),[[first,eu]]);
 assert.deepEqual(f.map(r=>r.channel),[eu,'国内事业部','海外事业二部','全球招商事业部','全球招商事业部*业务一部',multi]);
 assert.equal(f[0].rawChannel,eu+'*亚马逊欧盟组');
 assert.equal(f[1].division,'国内事业部');
 assert.equal(f[5].division,first);
});
test('同一运营只有三级组别不同可自动补齐，二级渠道冲突由用户逐行补齐',()=>{
 const f=[demand(3,{rawChannel:'/'}),demand(4,{qty:0})];
 assert.deepEqual(run(f,[],{channelsDim:directory(eu+'*英国组',eu+'*欧盟组')}).channelChoices,[]);
 assert.equal(run([demand(5,{rawDivision:''})],[]).channelChoices.length,1);
 assert.equal(f[0].channel,eu);
 const channelsDim=directory(eu+'*英国组',multi);
 const choices=run(f,[],{channelsDim}).channelChoices;
 assert.equal(choices.length,1);
 assert.deepEqual([choices[0].sheet,choices[0].row],['徐英',3]);
 assert.ok(choices[0].options.includes(eu)&&choices[0].options.includes(multi));
 for(const decision of ['国内事业部',first,'/','其他事业部*销售部']){
  assert.equal(run(f,[],{channelsDim,channelDecisions:{[f[0].id]:decision}}).channelChoices.length,1);
 }
 assert.equal(run(f,[],{channelsDim,channelDecisions:{[f[0].id]:'欧洲部'}}).channelChoices.length,0);
 assert.equal(f[0].channel,eu);
 assert.equal(f[0].rawChannel,'/');
 assert.match(f[0].ownerBasis,/人工确认/);
});
test('李佳艳使用双方订单日期分界，9 月只到月份或时间无效不能推定',()=>{
 const september=F.dateCell({v:'2026-09-07'},false,2026).v;
 const p=['2026-09-06','2026-09-07'].map((purchaseDate,i)=>po('M'+i,'乙',{owner:'李佳艳',purchaseDate}));
 const f=[
  {orderDate:'2026/9/6'},{orderDate:'2026年9月7日'},{orderMonth:'2026-08'},{orderMonth:'2026-10'},
  {orderMonth:'2026-09'},{orderMonth:september,monthFormat:'yyyy-mm'},{orderMonth:'/'},{orderDate:'无效'},
  {orderDate:september-1462,date1904:true},{orderMonth:september,monthFormat:'yyyy/m/d'},
  {orderDate:'2026-09-10',rawChannel:us},{orderDate:september,dateFormat:'yyyy-mm'}
 ].map((date,i)=>demand(i+2,{owner:'李佳艳',...date}));
 const choices=run(f,p).channelChoices;
 assert.deepEqual(choices.map(r=>r.row),[6,7,8,9,13]);
 assert.deepEqual(choices[0].options,[us,multi]);
 assert.equal(choices[1].date,'2026年9月');
 assert.deepEqual(p.map(r=>r.channel),[us,multi]);
 assert.deepEqual(f.map(r=>r.channel),[us,multi,us,multi,'','','','',multi,multi,us,'']);
});
test('主体历史统计按原事业部及已审核单去重，含已关闭，排除冲突和空白',()=>{
 const p=[po('A'),po('A'),po('A'),po('B','主体乙',{rawDivision:eu,closed:'已关闭'}),po('C','主体乙',{division:'国内事业部'}),
  po('D','主体乙',{documentStatus:'暂存'}),po('E'),po('E','冲突'),po('F',''),po('G'),po('G','主体甲',{rawDivision:'国内事业部'}),
  po(''),po('H','主体甲',{rawDivision:'',division:first}),po('I','主体甲',{rawDivision:'全球招商部'})];
 const f=[[],['A'],['B','C'],['D'],['A','B'],['E'],['F'],['I','未知']].map((ids,i)=>demand(i+2,{rawChannel:us,ids}));
 f.push(demand(20,{qty:0}),demand(21,{rawDivision:'海外事业二部'}),demand(22,{rawDivision:'DME BU'}));
 const {subjectHints}=run(f,p);
 const [one,two,global]=subjectHints;
 assert.equal(one.total,3);
 assert.deepEqual(one.orders,[{org:'主体乙',count:2},{org:'主体甲',count:1}]);
 assert.deepEqual(one.rows.map(r=>r.row),[2,6,7,8,9]);
 assert.equal(two.total,0);
 assert.deepEqual(global.orders,[{org:'主体甲',count:1}]);
 assert.equal(f[0].purchaseOrg,undefined);
});
test('主体并列时均列出，不从合同或历史猜测当前采购主体',()=>{
 const f=[demand(2,{rawChannel:us})];
 const {subjectHints:[hint]}=run(f,[po('A'),po('B','主体乙')]);
 assert.equal(hint.total,2);
 assert.deepEqual(hint.orders.map(o=>o.count),[1,1]);
 assert.deepEqual(f[0].ids,[]);
 assert.equal(f[0].purchaseOrg,undefined);
});
