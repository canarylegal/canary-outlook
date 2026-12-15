const {execFileSync}=require('node:child_process');const path=require('node:path'),fs=require('node:fs');
fs.mkdirSync(path.resolve(__dirname,'../../dist/regression'),{recursive:true});
for(const name of ['auth38','office36','draft36','diagnostic','browser-normal','browser-fallback','browser-unsupported','read36'])execFileSync(process.execPath,[path.join(__dirname,name+'.cjs')],{stdio:'inherit'});
