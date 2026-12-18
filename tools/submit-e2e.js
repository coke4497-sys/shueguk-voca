const { chromium } = require('playwright'); const http=require('http'),fs=require('fs'),path=require('path');
const ROOT=require('path').resolve(__dirname,'..'); let pass=0,fail=0; const ok=(c,m)=>{c?pass++:fail++;console.log((c?'✓ ':'✗ ')+m)};
const srv=http.createServer((q,r)=>{const f=path.join(ROOT,decodeURIComponent(q.url.split('?')[0]));fs.readFile(f,(e,d)=>{if(e){r.writeHead(404);r.end();return;}r.writeHead(200,{'Content-Type':f.endsWith('.json')?'application/json':'text/html; charset=utf-8'});r.end(d)})}).listen(8765);
(async()=>{
 const wk = fs.readdirSync(ROOT+'/data').filter(f=>/^h1-\d+\.json$/.test(f)).map(f=>+f.match(/\d+/)[0]).sort((a,b)=>a-b)[0];
 const b=await chromium.launch(); 
 async function open(qs,opt){ opt=opt||{}; const p=opt.page||await b.newPage(); const log={status:0,submit:[]};
  await p.route('**/script.google.com/**',rt=>{ if(rt.request().url().includes('vocaStatus')){log.status++; return rt.fulfill({contentType:'application/json',body:JSON.stringify({result:'success',open:true,week:wk})});} rt.fulfill({body:''})});
  await p.route('**/rpc/voca_submit',rt=>{log.submit.push(JSON.parse(rt.request().postData()||'{}'));rt.fulfill({contentType:'application/json',body:opt.dup?JSON.stringify({ok:true,dup:true,first:{score:'3 / 20',ts:'2026-12-17 10:00'}}):'{"ok":true}'})});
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
 // 5 이어 풀기
 ({p,log}=await open('&name=박보검&school=슈국고&p4=0000'));
 const f1=await p.$('.answer-input'); const ox=await p.$('.ox-label, .opt-label');
 if(f1) await f1.fill('연습답'); if(ox) await ox.click();
 await p.reload(); await p.waitForSelector('#app:not(.hidden)'); if(await p.isVisible('#tab-test')) await p.click('#tab-test');
 ok(await p.isVisible('#draft-note'),'다시 열면 이어 풀기 안내: '+(await p.textContent('#draft-txt')));
 if(f1) ok((await p.inputValue('.answer-input'))==='연습답','입력한 답 되살림');
 if(ox) ok((await p.$$('.ox-label.active, .opt-label.active')).length===1,'고른 답 되살림');
 // 제출하면 지움
 p.on('dialog',d=>d.accept()); await p.click('#submit-btn'); await p.waitForTimeout(800);
 ok(await p.evaluate(()=>Object.keys(localStorage).filter(k=>k.startsWith('voca_draft')).length)===0,'제출하면 임시 답 지움');
 // 6 틀린 문항 다시 풀기
 const nWrong=await p.$$eval('#questions .q-card.wrong',x=>x.length);
 ok(await p.isVisible('#rt-start'),'[틀린 n문항 다시 풀기] 버튼 ('+nWrong+')');
 const before=log.submit.length;
 await p.click('#rt-start'); ok((await p.$$('#rt-box .q-card')).length===nWrong,'틀린 문항만 다시 나옴');
 await p.click('#rt-check'); await p.waitForTimeout(200);
 ok((await p.$$('#rt-box .q-card.wrong')).length===nWrong,'빈 답은 다시 틀림');
 ok((await p.textContent('#rt-check')).includes('아직 틀린'),'아직 틀린 문항 다시 풀기 버튼');
 ok(log.submit.length===before,'다시 풀기는 서버에 보내지 않음');
 // 정답 맞혀 보기: 첫 문항 정답 입력
 await p.click('#rt-check'); 
 const qd = JSON.parse(fs.readFileSync(ROOT+'/data/h1-'+wk+'.json','utf8')).questions;
 const first = await p.$eval('#rt-box .q-card',e=>+e.id.replace('rt-card-',''));
 const q=qd[first];
 if(q.type==='ox'||q.type==='choice') await p.click(`#rt-card-${first} [data-v="${q.answer}"]`); else await p.fill('#rt-in-'+first, String(q.answer));
 await p.click('#rt-check'); await p.waitForTimeout(200);
 ok(await p.$eval('#rt-card-'+first,e=>e.classList.contains('correct')),'정답을 쓰면 정답 표시');
 // 3 이미 낸 주차
 ({p,log}=await open('&name=박보검&school=슈국고&p4=0000',{dup:true}));
 p.on('dialog',d=>d.accept()); await p.click('#submit-btn'); await p.waitForTimeout(800);
 const st=await p.textContent('#send-status');
 ok(st.includes('이미 제출한 주차')&&st.includes('3 / 20'),'이미 낸 주차 안내: '+st.trim());
 await b.close(); srv.close(); console.log(`\n${pass} 통과 / ${fail} 실패`); process.exit(fail?1:0);
})();
