const { chromium } = require('playwright'); const http=require('http'),fs=require('fs'),path=require('path');
const ROOT=require('path').resolve(__dirname,'..'); let pass=0,fail=0; const ok=(c,m)=>{c?pass++:fail++;console.log((c?'✓ ':'✗ ')+m)};
const srv=http.createServer((q,r)=>{const f=path.join(ROOT,decodeURIComponent(q.url.split('?')[0]));fs.readFile(f,(e,d)=>{if(e){r.writeHead(404);r.end();return;}r.writeHead(200,{'Content-Type':f.endsWith('.json')?'application/json':'text/html; charset=utf-8'});r.end(d)})}).listen(8765);
(async()=>{
 const wk = fs.readdirSync(ROOT+'/data').filter(f=>/^h1-\d+\.json$/.test(f)).map(f=>+f.match(/\d+/)[0]).sort((a,b)=>a-b)[0];
 const b=await chromium.launch(); 
 async function open(qs){ const p=await b.newPage(); const log={status:0,submit:[]};
  await p.route('**/script.google.com/**',rt=>{ if(rt.request().url().includes('vocaStatus')){log.status++; return rt.fulfill({contentType:'application/json',body:JSON.stringify({result:'success',open:true,week:wk})});} rt.fulfill({body:''})});
  await p.route('**/rpc/voca_submit',rt=>{log.submit.push(JSON.parse(rt.request().postData()||'{}'));rt.fulfill({contentType:'application/json',body:'{"ok":true}'})});
  await p.route('**/me-back.js',rt=>rt.fulfill({body:''}));
  await p.goto('http://localhost:8765/test.html?g=h1&w='+wk+qs); await p.waitForSelector('#app:not(.hidden)'); 
  if(await p.isVisible('#tab-test')) await p.click('#tab-test'); return {p,log}; }
 // 카드 진입: 접힘
 let {p,log}=await open('&name=박보검&school=슈국고&p4=0000');
 ok(await p.isVisible('#si-sum'),'정보 한 줄 요약 보임');
 ok(!(await p.isVisible('#si-name')),'입력칸 접힘');
 ok((await p.textContent('#si-sum-txt')).includes('박보검 · 슈국고'),'요약 글');
 // 빈 문항 확인 → 취소
 let msgs=[]; p.on('dialog',d=>{msgs.push(d.message()); d.message().includes('비어')&&msgs.length===1?d.dismiss():d.accept();});
 await p.click('#submit-btn'); await p.waitForTimeout(300);
 ok(msgs[0]&&/\d+문항이 비어/.test(msgs[0]),'빈 문항 확인 창: '+(msgs[0]||'').split('\n')[0]);
 ok(log.submit.length===0,'취소하면 제출 안 됨');
 const statusBefore=log.status;
 await p.click('#submit-btn'); await p.waitForTimeout(800);
 ok(log.submit.length===1,'확인하면 바로 제출(voca_submit 1번)');
 ok(log.status===statusBefore,'제출 때 앱스스크립트 주차 확인 안 함');
 ok(log.submit[0].p.name==='박보검'&&log.submit[0].p.phone4==='0000','넘어온 정보로 기록');
 ok((await p.textContent('#send-status')).includes('전송되었어요'),'전송 완료 표시');
 // 수정 버튼
 ({p,log}=await open('&name=박보검&school=슈국고&p4=0000')); await p.click('#si-edit'); ok(await p.isVisible('#si-name'),'[수정]으로 펼침');
 // 직접 진입: 펼침
 ({p,log}=await open('')); ok(await p.isVisible('#si-name')&&!(await p.isVisible('#si-sum')),'주소로 직접 오면 입력칸 펼침');
 await b.close(); srv.close(); console.log(`\n${pass} 통과 / ${fail} 실패`); process.exit(fail?1:0);
})();
