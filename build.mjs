import {build,context} from 'esbuild';
import {builtinModules} from 'node:module';
import {mkdir,copyFile,readFile,writeFile} from 'node:fs/promises';
import {deflateRawSync} from 'node:zlib';
const options={entryPoints:['main.ts'],outfile:'main.js',bundle:true,format:'cjs',platform:'browser',target:'es2022',external:['obsidian','electron','@codemirror/*','@lezer/*',...builtinModules]};
// Minimal ZIP writer (deflate) so the build does not depend on a system `zip` binary,
// which is absent in clean CI/review environments.
const crcTable=(()=>{const t=[];for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return t})();
function crc32(buf){let c=0xFFFFFFFF;for(let i=0;i<buf.length;i++)c=crcTable[(c^buf[i])&0xFF]^(c>>>8);return (c^0xFFFFFFFF)>>>0}
async function makeZip(zipPath,names,cwd){
 const chunks=[];const central=[];let offset=0;
 for(const name of names){
  const data=await readFile(cwd+'/'+name);
  const compressed=deflateRawSync(data,{level:9});
  const crc=crc32(data);const nameBuf=Buffer.from(name,'utf8');
  const local=Buffer.alloc(30);
  local.writeUInt32LE(0x04034b50,0);local.writeUInt16LE(20,4);local.writeUInt16LE(0x0800,6);local.writeUInt16LE(8,8);
  local.writeUInt32LE(crc,14);local.writeUInt32LE(compressed.length,18);local.writeUInt32LE(data.length,22);local.writeUInt16LE(nameBuf.length,26);
  const cen=Buffer.alloc(46);
  cen.writeUInt32LE(0x02014b50,0);cen.writeUInt16LE(20,4);cen.writeUInt16LE(20,6);cen.writeUInt16LE(0x0800,8);cen.writeUInt16LE(8,10);
  cen.writeUInt32LE(crc,16);cen.writeUInt32LE(compressed.length,20);cen.writeUInt32LE(data.length,24);cen.writeUInt16LE(nameBuf.length,28);cen.writeUInt32LE(offset,42);
  chunks.push(local,nameBuf,compressed);central.push(cen,nameBuf);
  offset+=local.length+nameBuf.length+compressed.length;
 }
 const centralBuf=Buffer.concat(central);const end=Buffer.alloc(22);
 end.writeUInt32LE(0x06054b50,0);end.writeUInt16LE(names.length,8);end.writeUInt16LE(names.length,10);
 end.writeUInt32LE(centralBuf.length,12);end.writeUInt32LE(offset,16);
 await writeFile(zipPath,Buffer.concat([...chunks,centralBuf,end]));
}
if(process.argv.includes('--watch')){const ctx=await context(options);await ctx.watch()}else{
 await build(options);
 const dir='release/one-click-vault-export';
 await mkdir(dir,{recursive:true});
 for(const name of ['main.js','manifest.json','styles.css']) await copyFile(name,dir+'/'+name);
 await makeZip(dir+'/../one-click-vault-export.zip',['main.js','manifest.json','styles.css'],dir);
}
