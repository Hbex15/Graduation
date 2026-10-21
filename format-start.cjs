const fs=require('fs'),vm=require('vm'),assert=require('assert'),Module=require('module'),path=require('path');
const source=fs.readFileSync(__dirname+'/../Code.gs','utf8');
function fixture(){
 const c={console:{log(){},error(){},warn(){}}},map=new Map([['DNA_T3_OWNER','owner'],['DNA_T3_FORMAT_JOB',JSON.stringify({id:'job',incremental:true,mode:'inPlace',state:'building',next:0,total:2,message:'queued'})]]),p={getProperty:k=>map.get(k)||null,getProperties:()=>Object.fromEntries(map),setProperty:(k,v)=>map.set(k,v),setProperties:v=>Object.entries(v).forEach(([k,x])=>map.set(k,x)),deleteProperty:k=>map.delete(k)};
 vm.createContext(c);vm.runInContext(source,c);c.PropertiesService={getDocumentProperties:()=>p};c.assertSetupOwner_=()=>{};c.effective_=()=> 'owner';
 const lock={tryLock:()=>true,releaseLock(){}};c.LockService={getUserLock:()=>lock,getDocumentLock:()=>lock,getScriptLock:()=>lock};c.ensureFormatWorker_=()=>{};c.flushAudit_=()=>{};c.audit_=()=>{};c.protectLidCells_=()=>{};c.finishQueuedOrder_=()=>{};c.sheet_=()=>({});c.SpreadsheetApp={getActiveSpreadsheet:()=>({toast(){}})};
 return{c,map,p};
}
{
 const f=fixture();let initialized=0,ran=0;f.c.startFormatUpdate=()=>{initialized++};
 f.c.processSyncQueue=(lid,opts)=>{assert.equal(lid,null);assert.equal(opts.maxOperations,1);assert.equal(opts.formatOnly,true);assert.equal(initialized,1);ran++;const job=JSON.parse(f.map.get('DNA_T3_FORMAT_JOB'));job.next=1;job.message='sample committed';f.map.set('DNA_T3_FORMAT_JOB',JSON.stringify(job));return{state:'processed',formatOperations:1}};
 const result=f.c.applyNewFormat();assert.equal(ran,1);assert.equal(result.done,1);assert.equal(result.worker.state,'processed');
}
{
 const f=fixture();f.c.LockService.getUserLock=()=>({tryLock:()=>false});const status=f.c.runFormatStep_();assert.equal(status.worker.reason,'worker_busy');assert(status.message.includes('giữ khóa'));assert.equal(status.done,0);
}
{
 const f=fixture();f.c.pendingInformationSaves_=()=>true;const status=f.c.runFormatStep_();assert.equal(status.worker.reason,'saving');assert(status.message.includes('chờ lưu'));
}
{
 const f=fixture();f.c.processSyncQueue=()=>{throw Error('Actual Slides access denied')};const status=f.c.runFormatStep_();assert(status.kickoffError);assert.equal(status.worker.state,'error');assert(status.message.includes('Actual Slides access denied'));assert.equal(JSON.parse(f.map.get('DNA_T3_FORMAT_JOB')).state,'building');
}
{
 const f=fixture();f.map.set('DNA_T3_QUEUE_OTHER','{"lid":"OTHER","token":"keep"}');f.map.set('DNA_T3_RESTORE_OTHER','{"lid":"OTHER"}');
 f.c.findSampleRows_=()=>{throw Error('Must not process a different sample')};let count=0;f.c.processFormatJob_=()=>{count++;return true};
 const result=f.c.processSyncQueue(null,{maxOperations:1,formatOnly:true});assert.equal(count,1);assert.equal(result.formatOperations,1);assert(f.map.has('DNA_T3_QUEUE_OTHER'));assert(f.map.has('DNA_T3_RESTORE_OTHER'));
}
{
 const f=fixture(),sh=require('./helpers/sheet-mock.cjs')('Mau_Template',39);sh.getRange(1,1,1,35).setValues([f.c.physicalHeaders_()]);sh.getRange(2,1,1,2).setValues([[1,'LID01']]);f.c.sheet_=()=>sh;f.c.dataRange_(sh,2,21).setValue(true);
 f.c.ScriptApp={getProjectTriggers:()=>[]};const before=JSON.stringify(Array.from(f.map));const report=f.c.diagnoseFormatExecution();assert.equal(report.workerTriggers,0);assert(report.workerLockFree&&report.documentLockFree);assert.equal(report.readySamples,1);assert.equal(report.missingItems,2);assert.equal(JSON.stringify(Array.from(f.map)),before,'diagnostic must not mutate configuration');
}
{
 const hp=path.join(__dirname,'helpers/ui-harness.cjs');let h=fs.readFileSync(hp,'utf8').split('const first=session')[0].replace("'getFormatStatus'","'getFormatStatus','continueFormatUpdate'").replace('this.children.push(...e);','e.forEach(child=>child.parentElement=this);this.children.push(...e);')+'\nmodule.exports={session};';
 const m=new Module(hp,module);m.filename=hp;m.paths=Module._nodeModulePaths(__dirname);const normal=m.require.bind(m);m.require=n=>n==='fs'?{...fs,readFileSync(file,...a){return String(file).endsWith('/Code.gs')?source:fs.readFileSync(file,...a)}}:normal(n);m._compile(h,hp);
 const ui=m.exports.session(Array(12).fill(false)),status={canApply:true,state:'building',total:2,done:1,message:'sample committed',template:'template',output:'report'};
 ui.els.get('applyFormat').onclick();assert.equal(ui.rpc[0].name,'applyNewFormat');assert(!ui.eval('busy'));assert(ui.eval('formatStartPending'));ui.els.get('applyFormat').onclick();assert.equal(ui.rpc.length,1);
 // Navigating/editing while the first step runs does not get overwritten.
 ui.eval("ctx.lid='OTHER';formDirty=true;busy=true");ui.rpc.shift().ok(status);assert(ui.eval('busy'));assert(ui.eval('formDirty'));assert.equal(ui.eval('ctx.lid'),'OTHER');assert(!ui.eval('formatStartPending'));assert.equal(ui.rpc.length,0,'no redundant second kickoff RPC');
 ui.eval('busy=false;formDirty=false');ui.els.get('formatRefresh').onclick();assert.equal(ui.rpc[0].name,'getFormatStatus');ui.rpc.shift().ok(status);assert.equal(ui.rpc[0].name,'continueFormatUpdate');ui.rpc.shift().fail({message:'Worker denied'});assert(ui.els.get('formatStatus').textContent.includes('Worker denied'));
}
console.log('PASS R36: apply immediately executes one Format sample in same RPC; actual busy/save/error reasons returned; other queue/restore jobs cannot preempt kickoff; real UI remains navigable, preserves another operation busy/drafts, avoids duplicate kick and supports explicit retry.');
