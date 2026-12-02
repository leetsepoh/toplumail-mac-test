// jxa_test.js'yi Linux'ta sahte JXA ile calistirir (CI oncesi on kontrol)
const fs=require('fs'),cp=require('child_process'),vm=require('vm');
const [RES,FIX,HOME]=process.argv.slice(2);
const app={includeStandardAdditions:true,activate(){},
 doShellScript(c){ if(c.startsWith('/usr/bin/open')||c.startsWith('/usr/bin/defaults')) return ''; return cp.execSync(c,{encoding:'utf8',shell:'/bin/sh'}); },
 displayDialog(m,o){ return {buttonReturned:'',textReturned:'',gaveUp:true}; }, chooseFromList(){return false;}, displayNotification(){} };
const $=s=>({writeToFileAtomicallyEncodingError(p){fs.writeFileSync(p,s);return true;},dataUsingEncoding(){return{buf:Buffer.from(s)}}});
$.NSUTF8StringEncoding=4; $.NSProcessInfo={processInfo:{environment:{objectForKey:k=>process.env[k]||null}}}; $.NSHomeDirectory=()=>HOME;
$.NSString={stringWithContentsOfFileEncodingError(p){ if(!fs.existsSync(p)) return null; try{return new TextDecoder('utf-8',{fatal:true}).decode(fs.readFileSync(p));}catch(e){return null;} }};
$.NSFileManager={defaultManager:{fileExistsAtPath:p=>fs.existsSync(p)}};
$.NSData={dataWithContentsOfFile(p){const b=fs.readFileSync(p);return{isNil:()=>false,base64EncodedStringWithOptions:()=>b.toString('base64')}}};
const ctx={ObjC:{import(){},unwrap:x=>x},$,Application:Object.assign(()=>({running:()=>true}),{currentApplication:()=>app}),Path:p=>({toString:()=>p}),delay(s){cp.execSync('sleep '+s)},console};
ctx.globalThis=ctx; vm.createContext(ctx);
vm.runInContext(fs.readFileSync(__dirname+'/jxa_test.js','utf8'),ctx,{filename:'jxa_test.js'});
console.log(ctx.run([RES,FIX]));
