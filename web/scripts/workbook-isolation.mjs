// Called only from the two disposable, encrypted loopback services. Each
// workbook gets a separate roster. Never log cell data or account details.
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { randomUUID } from "node:crypto";
import { once } from "node:events";
import { join } from "node:path";
import { setTimeout as sleep } from "node:timers/promises";

const sheetId = "sheet-1";
function stats(values) {
  const sorted = values.slice().sort((a,b)=>a-b);
  const at = p => Math.round(sorted[Math.ceil(p*sorted.length)-1]);
  return {samples:sorted.length,p50:at(.5),p95:at(.95),max:at(1)};
}

export async function verifyWorkbooks({data,request,edit,receipt,owner,assignments}) {
  const rounds = Number(process.env.OO_TEST_BOOK_ROUNDS ?? 0);
  assert.ok(Number.isInteger(rounds) && rounds >= 0 && rounds <= 100);
  const create = async (roster, seed=false) => {
    const result = await request(0,owner,"","POST",{kind:"spreadsheet",title:"工作簿独立写入"},{},null);
    assert.equal(result.status,201);
    const id = result.body.id;
    assert.match(id,/^[a-f0-9-]{36}$/);
    const send = (i,user,path,method,body,headers) => request(i,user,path,method,body,headers,id);
    let revision = 1;
    if (seed) for (let block=0;block<10;block++) {
      const cells = Array.from({length:10000},(_,n)=>({
        rowOffset: Math.floor(n/10),columnOffset:n%10,value:"历史-"+(block*10000+n),
      }));
      const transactionId=randomUUID();
      const response = await send(0,owner,"/transactions","POST",{
        protocolVersion:1,transactionId,intentId:randomUUID(),actorId:owner,artifactId:id,
        baseRevision:revision,origin:"local",commands:[{
          commandId:randomUUID(),typeId:"spreadsheet.pasteRange",payload:{type:"pasteRange",sheetId,
            startRow:roster.length+block*1000,startColumn:0,rowCount:1000,columnCount:10,cells,mode:"all"},
        }],
      },{"if-match":'"'+revision+'"',"x-transaction-id":transactionId});
      assert.equal(response.status,200);
      assert.equal(response.body.revision,++revision);
    }
    for (const {row,userId} of roster) {
      const reply = await send(row%2,owner,"/collaborators/"+userId,"PUT",{role:"editor"});
      assert.equal(reply.status,204);
    }
    const rule = await send(1,owner,"/spreadsheet-protections","PATCH",{
      sheetId,column:0,wholeRow:true,enabled:true,expectedVersion:0,expectedRevision:revision,assignments:roster,
    });
    assert.equal(rule.status,200);
    const tx = (row,value,version=1) => edit(row,revision,value,version,roster[row].userId,id);
    async function check(i,user,expected,history=false) {
      const res = await send(i,user,"/snapshot");
      assert.equal(res.status,200);
      const {artifact} = res.body;
      assert.equal(artifact.revision,revision);
      const cells = artifact.payload.data.sheets[0].cells;
      assert.equal(cells.length,expected.length+(history ? 100000 : 0));
      const active = [], seen = new Set();
      for (const c of cells) {
        if (c.row < roster.length) active.push([c.row,c.column,c.value]);
        else {
          const index = (c.row-roster.length)*10+c.column;
          assert.ok(history && index<100000 && c.column<10 && c.value==="历史-"+index);
          seen.add(index);
        }
      }
      if (history) assert.equal(seen.size,100000);
      assert.deepEqual(active.sort((a,b)=>a[0]-b[0]),expected);
    }
    function commit(receipts) {
      assert.deepEqual([...receipts].sort((a,b)=>a-b),receipts.map((_,i)=>revision+i+1));
      revision+=receipts.length;
    }
    return {id,send,tx,commit,check};
  };
  // Five books exceed the per-process limit. Rotate row ownership so that
  // the same user never receives the same row from two different books.
  const concurrent = Number(process.env.OO_TEST_PARALLEL_ROUNDS ?? 0);
  assert.ok(Number.isInteger(concurrent) && concurrent>=0 && concurrent<=100);
  if (concurrent) {
    const books=[];
    for (let b=0;b<5;b++) {
      const roster = assignments.map(({row})=>({row,userId:assignments[(row+b)%assignments.length].userId}));
      books.push({book:await create(roster),roster});
    }
    let writes=0, replays=0;
    for(let r=0;r<concurrent;r++) {
      await Promise.all(books.map(async ({book,roster},b)=>{
        // Alternate a single process with split traffic on the two ports.
        const port = i => r%2 ? (i+b)%2 : (r/2)%2;
        const rows = roster.map(({row})=>[row,0,"book-"+b+"-round-"+r+"-row-"+row]);
        const txs = rows.map(([row,,value])=>book.tx(row,value));
        const revisions = await Promise.all(txs.map(async (tx,i)=>receipt(tx,await tx.send(port(i)))));
        book.commit(revisions);
        writes+=revisions.length;
        assert.equal(receipt(txs[0],await txs[0].send(1-port(0))),revisions[0]);
        replays++;
        await book.check(1-port(0),owner,rows);
        await Promise.all(roster.map(({row,userId})=>book.check(1-port(row),userId,[rows[row]])));
      }));
    }
    console.log("PARALLEL_METRICS "+JSON.stringify({rounds:concurrent,books:books.length,writes,replays}));
  }
  if (!rounds && process.env.OO_TEST_BOOK_LOCK!=="1") return;
  const small = i => create([{row:0,userId:assignments[i].userId}]);
  const peers = [await small(0),await small(1)];
  if (process.env.OO_TEST_BOOK_LOCK === "1") {
    const held = await create(assignments.slice(0,2));
    const holder = spawn("python3",["-c",[
      "import fcntl,os,sys",
      "directory=os.open(sys.argv[1],os.O_RDONLY)",
      "fcntl.flock(directory,fcntl.LOCK_EX|fcntl.LOCK_NB)",
      "print('ready',flush=True)",
      "sys.stdin.read()",
    ].join("\n"),join(data,"blobs",held.id,"artifacts")],{stdio:["pipe","pipe","inherit"]});
    const exited = once(holder,"exit");
    const txs = [held.tx(0,"revoked"),held.tx(1,"kept")];
    let pending;
    try {
      const ready = await Promise.race([once(holder.stdout,"data"),exited]);
      assert.equal(String(ready[0]).trim(),"ready");
      let finished = 0;
      pending = Promise.all(txs.map((t,i)=>t.send(i).finally(()=>finished++)));
      await sleep(100);
      for (const [i,peer] of peers.entries()) {
        const tx = peer.tx(0,"unrelated");
        peer.commit([receipt(tx,await tx.send(i))]);
        await peer.check(1-i,owner,[[0,0,"unrelated"]]);
      }
      assert.equal(finished,0);
      const revoked = await held.send(1,owner,"/collaborators/"+assignments[0].userId,"DELETE");
      assert.equal(revoked.status,204);
      await held.check(0,owner,[]);
      assert.equal(finished,0);
    } finally {
      holder.stdin.end();
      await exited;
    }
    const [denied,stale] = await pending;
    assert.equal(denied.status,403);
    // Removing an assignee bumps the protection version, even for peers
    // whose own row did not move. Their old write must also be rejected.
    assert.equal(stale.status,409);
    assert.equal(stale.body.code,"version_conflict");
    await held.check(0,owner,[]);
    const policy = await held.send(0,assignments[1].userId,"/spreadsheet-protections");
    assert.equal(policy.status,200);
    assert.equal(policy.body.version,2);
    const fresh = held.tx(1,"kept",policy.body.version);
    held.commit([receipt(fresh,await fresh.send(0))]);
    await held.check(0,owner,[[1,0,"kept"]]);
    assert.equal((await held.send(1,assignments[0].userId,"/snapshot")).status,403);
    console.log("受阻工作簿等待期间两个入口均可保存其他表，撤权后仅有权成员写入");
  }
  if (!rounds) return;
  const large = await create(assignments,true);
  const bigTimes=[], peerTimes=[[],[]], completedBeforeEnd=[0,0];
  for (let round=0;round<rounds;round++) {
    const service = round%2;
    const inputs = assignments.map(({row})=>[row,0,"R"+round+"-"+row]);
    const txs = inputs.map(([row,,value])=>large.tx(row,value));
    const start = performance.now();
    const writes = txs.map(async tx=>{
      const revision = receipt(tx,await tx.send(service));
      return {revision,at:performance.now()};
    });
    // Submit a small edit on each service once the first large commit is
    // acknowledged. Both have to finish and survive a read on the other port.
    const first = await Promise.race(writes);
    const otherWrites = peers.map(async (peer,i)=>{
      const tx = peer.tx(0,"P"+i+"-"+round);
      const started = performance.now();
      const version = receipt(tx,await tx.send((service+i)%2));
      const at = performance.now();
      peerTimes[i].push(at-started);
      peer.commit([version]);
      return at;
    });
    const [results,other] = await Promise.all([Promise.all(writes),Promise.all(otherWrites)]);
    const end = Math.max(...results.map(r=>r.at));
    assert.ok(first.at<=end);
    bigTimes.push(end-start);
    other.forEach((at,i)=>{ if (at<end) completedBeforeEnd[i]++; });
    large.commit(results.map(r=>r.revision));
    await large.check(1-service,owner,inputs,true);
    await Promise.all(assignments.map(({row,userId})=>large.check(1-service,userId,[inputs[row]])));
    for (const [i,peer] of peers.entries()) {
      await peer.check(1-((service+i)%2),assignments[i].userId,[[0,0,"P"+i+"-"+round]]);
      assert.equal((await peer.send(service,assignments[1-i].userId,"/snapshot")).status,403);
    }
  }
  console.log("BOOK_METRICS "+JSON.stringify({rounds,writes:rounds*(assignments.length+2),
    largeRoundMs:stats(bigTimes),sameProcessMs:stats(peerTimes[0]),otherProcessMs:stats(peerTimes[1]),completedBeforeEnd}));
}
