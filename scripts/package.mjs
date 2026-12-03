import {packager} from '@electron/packager';
import {mkdirSync,cpSync,writeFileSync,readFileSync} from 'node:fs';
import {resolve} from 'node:path';
const pkg=JSON.parse(readFileSync('package.json','utf8'));
const stage=resolve('.packaging/app');mkdirSync(stage,{recursive:true});
cpSync('dist',`${stage}/dist`,{recursive:true});cpSync('dist-main',`${stage}/dist-main`,{recursive:true});

writeFileSync(`${stage}/package.json`,JSON.stringify({name:pkg.name,version:pkg.version,productName:'AI Office',type:'module',main:pkg.main}));
const outputs=await packager({dir:stage,name:'AI-Office',platform:'win32',arch:'x64',electronVersion:pkg.devDependencies.electron,out:resolve(process.env.AI_OFFICE_RELEASE_DIR || 'release'),overwrite:true,asar:true,download:{mirrorOptions:{mirror:process.env.ELECTRON_MIRROR??'https://npmmirror.com/mirrors/electron/'}}});
for(const output of outputs) cpSync('samples',`${output}/samples`,{recursive:true});
console.log(outputs.join('\n'));

