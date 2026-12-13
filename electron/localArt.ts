export const tree=[
 {shape:'box',x:0,y:0,w:.45,h:2,d:.45,color:'#926548'},
 ...[1,2,3].map(y=>({shape:'cone',x:0,y,w:4-y,h:2,d:4-y,color:['','#227662','#369574','#67bc88'][y]}))
]
export const badge=[{shape:'rect',x:36,y:164,w:440,h:176,color:'#235a51'},{shape:'text',x:256,y:270,h:48,text:'开始游戏',color:'#ffffff'}]
export function build(kind:string,parts:any[]){
 if(!Array.isArray(parts)||!parts.length||parts.length>300)throw Error('请提供 1–300 个部件')
 const mesh=kind==='本地模型'||kind==='本地角色'
 if(!mesh&&kind!=='本地图形')throw Error('未知资源类型')
 const faces:{points:number[][],color:string}[]=[]
 let svg='',obj='',count=0
 for(const p of parts){
  const {shape,x=0,y=0,z=0,w=1,h=1,d=w,color='#78bda8'}=p
  if(![x,y,z,w,h,d].every(n=>Number.isFinite(n)&&Math.abs(n)<=10000)||Math.min(w,h,d)<=0||typeof color!=='string'||!/^#[0-9a-f]{6}$/i.test(color))throw Error('检查尺寸、坐标和六位色值')
  if(!mesh){
   if(shape==='rect')svg+='<rect x="'+x+'" y="'+y+'" width="'+w+'" height="'+h+'" rx="12" fill="'+color+'"/>'
   else if(shape==='ellipse')svg+='<ellipse cx="'+x+'" cy="'+y+'" rx="'+w/2+'" ry="'+h/2+'" fill="'+color+'"/>'
   else if(shape==='text')svg+='<text text-anchor="middle" x="'+x+'" y="'+y+'" font-size="'+h+'" fill="'+color+'">'+String(p.text??'').slice(0,200).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')+'</text>'
   else throw Error('图形支持 rect、ellipse、text')
   continue
  }
  if(!['box','cone','cylinder'].includes(shape))throw Error('模型支持 box、cone、cylinder')
  const n=shape==='box'?4:12
  const bottom=Array.from({length:n},(_,i)=>{
   const a=2*Math.PI*i/n+(n===4?Math.PI/4:0),r=n===4?Math.SQRT1_2:.5
   return [x+w*r*Math.cos(a),y-h/2,z+d*r*Math.sin(a)]
  })
  const top=shape==='cone'?[[x,y+h/2,z]]:bottom.map(([a,b,c])=>[a,b+h,c])
  const vertices=bottom.concat(top)
  const rgb=color.slice(1).match(/../g)!.map((v:string)=>parseInt(v,16)/255)
  for(const v of vertices)obj+='v '+v.concat(rgb).join(' ')+'\n'
  function face(ids:number[]){
   faces.push({points:ids.map(i=>vertices[i]),color})
   obj+='f '+ids.map(i=>count+i+1).join(' ')+'\n'
  }
  face(bottom.map((_,i)=>i))
  if(top.length>1)face(top.map((_,i)=>n+i).reverse())
  for(let i=0;i<n;i++){const j=(i+1)%n;face(top.length===1?[i,n,j]:[i,i+n,j+n,j])}
  count+=vertices.length
 }
 return {faces,ext:mesh?'obj':'svg',file:mesh?obj:'<svg xmlns="http://www.w3.org/2000/svg" width="512" height="512">'+svg+'</svg>'}
}

export const terrainDefaults={seed:7,size:20,height:3,resolution:32}
export function terrainMesh(input:unknown){
 const options=input as typeof terrainDefaults
 if(!options)throw Error('缺少地形参数')
 const {seed,size,height,resolution}=options
 if(!Number.isSafeInteger(seed)||!Number.isFinite(size)||size<1||size>200||!Number.isFinite(height)||height<0||height>100||!Number.isInteger(resolution)||resolution<8||resolution>96)throw Error('请检查地形参数范围')
 const vertices:number[][]=[],indices:number[][]=[]
 for(let y=0;y<=resolution;y++)for(let x=0;x<=resolution;x++){
  const u=x/resolution,v=y/resolution,phase=(seed%997)*.23
  const elevation=height*(.48+.24*Math.sin(u*9+phase)*Math.cos(v*8-phase)+.15*Math.sin(u*17+v*11+phase)+.09*Math.cos(v*24-u*13))
  vertices.push([(u-.5)*size,elevation,(v-.5)*size])
 }
 for(let y=0;y<resolution;y++)for(let x=0;x<resolution;x++){
  const i=y*(resolution+1)+x,j=i+resolution+1
  indices.push([i,j,j+1,i+1])
 }
 return {vertices,indices}
}
