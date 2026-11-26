import fs from 'node:fs';
import vm from 'node:vm';
import assert from 'node:assert/strict';
const source=fs.readFileSync(new URL('../apps-script/RenewalResponses.js',import.meta.url),'utf8');
function fixture({owner=true,test=false,mailError=false,writeError=false,readError=false}={}){
 let record=['batch','2026-12','December 2026','','','',test?'PREVIEW_ONLY':'','OPEN','','',''];
 const items=[{unit:'Example A',owner:'Owner',end:'2026-12-31',base:['','','','']},{unit:'Example B',owner:'Owner',end:'2026-12-31',base:['','','','']}];
 const rows=items.map(r=>{const a=Array(25).fill('');a[1]=r.unit;a[7]=r.end;return a;});
 const mails=[];let writes=0,fail=writeError,flushes=0;
 const sheet={getRange(row,col,n,w){return {setValues(values){if(fail&&++writes===2){fail=false;throw Error('interrupted');} for(let i=0;i<n;i++)for(let j=0;j<w;j++)rows[row-2+i][col-1+j]=values[i][j];}};}};
 const batchSheet={getRange(row,col,n=1,w=1){return {setValues(v){record=v[0].slice();},setValue(v){record[col-1]=v;}};}};
 const c=vm.createContext({console:{error(){}},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},SpreadsheetApp:{flush(){flushes++;}},GmailApp:{sendEmail(...args){if(mailError)throw Error('mail denied');mails.push(args);}},RENEWAL_TO:['jacob@westmarq.com','tzipora@westmarq.com'],TAB:{tracker:'Lease Tracker'},C:{unit:1,oldEnd:7,owner:20,status:0},Date,JSON});
 vm.runInContext(source,c);
 c.findRenewalReview_=()=>({record:record.slice(),rows:items,sheet:batchSheet,index:2});
 c.renewalSS_=()=>({getSheetByName:()=>sheet});c.renewalCandidates_=()=>items;
 c.renewalLeaseKey_=r=>r.unit+'|'+r.end;c.renewalTrackerMatches_=(rs,r)=>rs.flatMap((x,i)=>x[1]===r.unit&&x[7]===r.end?[i]:[]);
 c.trackerRows_=()=>{const copy=rows.map(r=>r.slice());if(readError&&flushes>0)copy[0][21]='';return copy;};
 c.isDate_=v=>v instanceof Date;c.renewalOwnerReady_=()=>owner;c.renewalResponseSummary_=()=>({subject:'Summary',body:'Details',html:'<p>Details</p>'});
 const params={token:'scoped-token',decision_0:'Yes',rent_0:'1250',decision_1:'No'};
 return {c,params,rows,mails,record:()=>record};
}
let x=fixture();let receipt=x.c.saveRenewalReview(x.params);
assert.equal(receipt.saved,true);assert.equal(receipt.summaryState,'QUEUED');assert.equal(x.rows[0][22],1250);assert.equal(x.rows[1][21],'No');assert.equal(x.record()[7],'SUBMITTED');assert.equal(x.mails.length,0);
assert.equal(x.c.saveRenewalReview(x.params).saved,true);assert.equal(x.mails.length,0);
x=fixture({owner:false});receipt=x.c.saveRenewalReview(x.params);assert.equal(receipt.summaryState,'SENT');assert.equal(x.mails.length,1);assert.match(x.mails[0][0],/tzipora@westmarq.com/);x.c.saveRenewalReview(x.params);assert.equal(x.mails.length,1);
x=fixture({owner:false,mailError:true});assert.equal(x.c.saveRenewalReview(x.params).summaryState,'NEEDS REVIEW');assert.equal(x.rows[0][21],'Yes');
x=fixture({test:true});assert.equal(x.c.saveRenewalReview(x.params).saved,false);assert.equal(x.record()[7],'OPEN');assert.equal(x.rows[0][21],'');assert.equal(x.mails.length,0);
x=fixture();assert.throws(()=>x.c.saveRenewalReview({...x.params,rent_0:''}),/valid monthly rent/);assert.equal(x.record()[7],'OPEN');assert.equal(x.rows[0][21],'');
x=fixture();x.rows[0][21]='No';assert.throws(()=>x.c.saveRenewalReview(x.params),/decision changed/);assert.equal(x.rows[1][21],'');
x=fixture({writeError:true});assert.throws(()=>x.c.saveRenewalReview(x.params),/interrupted/);assert.equal(x.record()[7],'SAVING');assert.throws(()=>x.c.saveRenewalReview({...x.params,rent_0:'1300'}),/original answers/);assert.equal(x.c.saveRenewalReview(x.params).saved,true);assert.equal(x.rows[1][21],'No');
x=fixture({readError:true});assert.throws(()=>x.c.saveRenewalReview(x.params),/could not be verified/);assert.equal(x.record()[7],'SAVING');assert.equal(x.mails.length,0);
x=fixture();x.c.findRenewalReview_=()=>{throw Error('invalid link');};assert.throws(()=>x.c.saveRenewalReview(x.params),/invalid link/);assert.equal(x.rows[0][21],'');
console.log('Renewal save regression cases passed: verified writes, replay, direct/queued summary, mail failure, test isolation, validation, conflicts, interrupted recovery, readback failure, invalid token.');
// Exercise the real client handler without navigating or touching live records.
class Element {
 constructor(tag){this.tag=tag;this.children=[];this.listeners={};this.attrs={};this.classList={add:()=>{}};}
 append(...nodes){this.children.push(...nodes);}
 setAttribute(k,v){this.attrs[k]=v;} removeAttribute(k){delete this.attrs[k];}
 addEventListener(k,v){this.listeners[k]=v;} focus(){}
 querySelectorAll(tag){return this.children.flatMap(n=>[...(n.tag===tag?[n]:[]),...n.querySelectorAll(tag)]);}
}
const html=fs.readFileSync(new URL('../apps-script/RenewalReview.html',import.meta.url),'utf8');
const script=html.match(/<script>([\s\S]*?)<\/script>/)[1];
const root=new Element('main');let success,failure,submitted;
const runner={withSuccessHandler(f){success=f;return this;},withFailureHandler(f){failure=f;return this;},saveRenewalReview(p){submitted=p;}};
const ui=vm.createContext({document:{getElementById:()=>root,createElement:tag=>new Element(tag)},FormData:class {constructor(form){this.form=form;}entries(){return this.form.querySelectorAll('input').filter(i=>i.name&&!i.disabled&&(i.type!=='radio'||i.checked)).map(i=>[i.name,i.value]);}},google:{script:{run:runner}},setTimeout:()=>1,clearTimeout(){},console});
vm.runInContext(script.replace('__RENEWAL_BOOTSTRAP__',JSON.stringify({label:'December 2026',token:'test-token',rows:[{unit:'Example',owner:'Owner',end:'Dec 31, 2026',decision:'Yes',amount:1250}]})),ui);
const form=root.querySelectorAll('form')[0],button=form.querySelectorAll('button')[0],rent=form.querySelectorAll('input').find(i=>i.name==='rent_0');
let prevented=false;form.listeners.submit({preventDefault(){prevented=true;}});assert.equal(prevented,true);assert.equal(form.inert,true);assert.equal(submitted.rent_0,1250);assert.equal(button.disabled,true);
failure({message:'Connection failed'});assert.equal(rent.value,1250);assert.equal(button.disabled,false);assert.equal(form.inert,false);
form.listeners.submit({preventDefault(){}});success({saved:true,summaryState:'QUEUED',message:'Decisions saved; summary queued.'});assert.equal(button.textContent,'Decisions saved');assert.equal(rent.disabled,true);assert.equal(button.disabled,true);
console.log('Review client regression passed: no navigation, retained inputs on failure, explicit server confirmation.');
const workerSource=fs.readFileSync(new URL('../apps-script/RenewalOwner.js',import.meta.url),'utf8');
x=fixture();x.c.saveRenewalReview(x.params);vm.runInContext(workerSource,x.c);let ownerRun=true;const health={};
x.c.renewalRequireBound_=()=>{};x.c.renewalOwnerReady_=()=>true;x.c.renewalEffectiveEmail_=()=>ownerRun?'tzipora@westmarq.com':'other@westmarq.com';x.c.claimOwnerRenewalRequest_=()=>null;
x.c.claimOwnerRenewalSummary_=()=>x.record()[10]==='QUEUED'?{sheet:x.c.findRenewalReview_().sheet,row:2,label:'December 2026',answers:JSON.parse(x.record()[9])}:null;
x.c.PropertiesService={getScriptProperties:()=>({setProperty:(k,v)=>health[k]=v})};
x.c.processOwnerRenewalMail();assert.equal(x.record()[10],'SENT');assert.equal(x.mails.length,1);assert.match(x.mails[0][0],/tzipora@westmarq.com/);assert.equal(x.mails[0][3].replyTo,'tzipora@westmarq.com');assert.ok(health.RENEWAL_OWNER_LAST_RUN);
x.c.processOwnerRenewalMail();assert.equal(x.mails.length,1);ownerRun=false;x.c.processOwnerRenewalMail();assert.equal(x.mails.length,1);
console.log('Owner worker regression passed: queued summary sent to Tzipora, correct sender identity, no duplicate.');
