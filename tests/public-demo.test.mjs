import assert from 'node:assert/strict';
import {test} from 'node:test';
import {createRequire} from 'node:module';
import {makeSnapshot,makeEntries,donorTypes} from '../scripts/demo-fixture.mjs';
const {runner}=createRequire(import.meta.url)('../scripts/demo-adapter.js');
test('synthetic ledger uses production aggregation and reconciles',async()=>{
 const snapshot=await makeSnapshot(new Date('2026-12-13T00:00:00Z'));
 const rows=makeEntries(new Date('2026-12-13T00:00:00Z'));
 assert.equal(snapshot.entries.length,48);
 assert.equal(snapshot.monthly.length,6);
 assert.equal(snapshot.byType.length,donorTypes.length);
 assert.equal(snapshot.summary.totalCount,48);
 assert.equal(snapshot.summary.totalFunds,snapshot.summary.totalCash+snapshot.summary.totalBank);
 assert.equal(snapshot.summary.totalFunds,rows.reduce((s,e)=>s+e.total,0));
 assert.equal(snapshot.monthly.at(-1).cumulative,snapshot.summary.totalFunds);
 assert.equal(snapshot.byType.reduce((s,t)=>s+t.total,0),snapshot.summary.totalFunds);
 assert.ok(snapshot.entries.every(e=>/^Sample donor \d+$/.test(e.donorName)&&e.date<='2026-12-13'&&e.total===e.cash+e.bank));
});
test('only read method allowed; no mutation or server export',async()=>{
 const snapshot=await makeSnapshot();
 const call=(key,...args)=>new Promise((resolve,reject)=>runner(()=>snapshot).withSuccessHandler(resolve).withFailureHandler(reject)[key](...args));
 const got=await call('getAppData');assert.deepEqual(got,snapshot);
 got.entries.length=0;assert.equal((await call('getAppData')).entries.length,48);
 for(const name of ['addDonation','updateDonation','deleteDonation','exportDonationViewPdf','unknown'])await assert.rejects(call(name,{}),/Public demo/);
});
