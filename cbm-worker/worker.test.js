import test from 'node:test';
import assert from 'node:assert/strict';
import {timingSafeEqual} from 'node:crypto';
import worker from './worker.js';

const mapping={name:'A',code:'B',sets:'C',carton:'D',L:'E',W:'F',H:'G',po:'',fac:'',kg:''};
const env={TEAM_TOKEN:'test-only',GROQ_API_KEY:'test-only'};
function suggest(token=env.TEAM_TOKEN) {
  const columns=Array.from('ABCDEFG',column=>({column,label:'',types:'N',ignored:'private'}));
  const req=new Request('https://example.invalid/api/suggest',{
    method:'POST',headers:{Authorization:'Bearer '+token,'Content-Type':'application/json'},
    body:JSON.stringify({columns,ignored:'private'})
  });
  return worker.fetch(req,env);
}

test('Worker authorization, limited Groq payload, invalid replies and rate limits',async t=>{
  // Cloudflare adds this Web Crypto method to the runtime.
  const subtle=crypto.subtle;
  subtle.timingSafeEqual=timingSafeEqual;
  t.after(()=>{delete subtle.timingSafeEqual;});
  let answer=mapping;
  const upstream=t.mock.method(globalThis,'fetch',async (url,init)=>{
    assert.equal(url,'https://api.groq.com/openai/v1/chat/completions');
    assert.ok(!init.body.includes('private'));
    return Response.json({choices:[{message:{content:JSON.stringify(answer)}}]});
  });
  assert.equal((await suggest('invalid')).status,401);
  assert.equal(upstream.mock.callCount(),0);
  assert.deepEqual(await (await suggest()).json(),{map:mapping});
  answer={...mapping,name:'B'};
  assert.equal((await suggest()).status,422);
  answer={...mapping,carton:'Z'};
  assert.equal((await suggest()).status,422);
  upstream.mock.mockImplementation(async()=>new Response('',{status:429}));
  assert.equal((await suggest()).status,429);
});
