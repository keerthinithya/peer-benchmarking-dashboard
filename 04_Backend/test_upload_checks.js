// Runs the dashboard's JavaScript in Node with a stub page, uploads the quarter files, prints what the checks flagged.
const vm=require("vm"),fs=require("fs"),path=require("path");
const W=process.argv[2];   // the _work folder passed in by step4
const el=()=>({innerHTML:"",textContent:"",classList:{toggle(){}},set onchange(f){},set onclick(f){}});
const ctx={document:{querySelector:()=>el(),querySelectorAll:()=>[]},location:{hash:""},addEventListener(){},window:{},console};
ctx.window=ctx;vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(W,"dash.js"),"utf8"),ctx);
const run=c=>vm.runInContext(c,ctx);
ctx.rows1=JSON.parse(fs.readFileSync(path.join(W,"TEST_Dec26_Peer_Data.json")));
ctx.rows2=JSON.parse(fs.readFileSync(path.join(W,"TEST_Dec26_FAULTY_Peer_Data.json")));
ctx.rows3=JSON.parse(fs.readFileSync(path.join(W,"Sep26_Peer_Data.json")));
run('ingest("Sep26.xlsx",rows3)');
console.log("after Sep26 upload: quarters",run("qs()"),"issues",run("S.iss.length"),"missing",run("miss().length"));
run('ingest("TEST_Dec26.xlsx",rows1)');run('S.cur="Dec\'26"');
console.log("after clean Dec26: quarters",run("qs()"),"issues",run("S.iss.length"),"missing Dec26",run("miss().length"));
run('reset()');run('ingest("Sep26.xlsx",rows3)');run('ingest("FAULTY.xlsx",rows2)');
console.log("faulty issues:",JSON.stringify(run("S.iss")));
console.log("TCS EBITDA% in Dec26:",run('get("TCS",mi("EBITDA %"),"Dec\'26")'),"Tier I avg Sep26 EBITDA%:",run('avg(inTier("Tier I"),mi("EBITDA %"))').v.toFixed(4));
for(const v of ["benchmark","tiersView","trends","quality","glossary"]){run(v+"()");}
console.log("views rendered without error");
