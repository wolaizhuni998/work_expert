import {execFile} from 'node:child_process'
import {promisify} from 'node:util'
import {mkdtemp,readFile,rm,writeFile} from 'node:fs/promises'
import {tmpdir} from 'node:os'
import {join} from 'node:path'
import {terrainMesh} from './localArt.js'

const blender='H:\\SteamLibrary\\steamapps\\common\\Blender\\blender.exe'
const execute=promisify(execFile)
export async function blenderVersion(){
 const {stdout}=await execute(blender,['--version'],{timeout:15000,windowsHide:true})
 return stdout.split(/\r?\n/)[0]
}
const script=`
import bpy, json
from pathlib import Path
root = Path.cwd()
data = json.loads((root / "terrain.json").read_text())
bpy.ops.object.select_all(action="SELECT")
bpy.ops.object.delete(use_global=False)
mesh = bpy.data.meshes.new("Terrain")
mesh.from_pydata([(x,-z,y) for x,y,z in data["vertices"]], [], data["indices"])
mesh.update()
terrain = bpy.data.objects.new("Terrain", mesh)
bpy.context.collection.objects.link(terrain)
bpy.context.view_layer.objects.active = terrain
terrain.select_set(True)
material = bpy.data.materials.new("Grass")
material.diffuse_color = (0.24, 0.42, 0.19, 1)
mesh.materials.append(material)
bpy.ops.wm.save_as_mainfile(filepath=str(root / "terrain.blend"))
bpy.ops.export_scene.gltf(filepath=str(root / "terrain.glb"), export_format="GLB")
`
export async function exportTerrain(options:unknown,signal?:AbortSignal){
 const data=terrainMesh(options)
 const directory=await mkdtemp(join(tmpdir(),'ai-office-terrain-'))
 try{
  await writeFile(join(directory,'terrain.json'),JSON.stringify(data))
  await execute(blender,['--background','--factory-startup','--disable-autoexec','--python-exit-code','1','--python-expr',script],{cwd:directory,signal,timeout:120000,windowsHide:true})
  const [blend,glb]=await Promise.all(['terrain.blend','terrain.glb'].map(name=>readFile(join(directory,name),'base64')))
  return {blend,glb}
 }finally{
  await rm(directory,{recursive:true,force:true})
 }
}

export const productionKinds=['本地序列帧','本地特效','本地音频','本地视频','本地动作','本地绑定','本地贴图','本地场景']
const productionScript=String.raw`
import bpy, json, math, wave, numpy as np, struct, zlib
from pathlib import Path
root=Path.cwd()
job=json.loads((root/'job.json').read_text())
kind=job['kind']
duration=job['duration']
color=bytes.fromhex(job['color'][1:])
rate=job['rate']
scene=bpy.context.scene
bpy.ops.object.select_all(action='SELECT')
bpy.ops.object.delete(use_global=False)

def png(path, pixels):
    def chunk(tag, data):
        return struct.pack('>I',len(data))+tag+data+struct.pack('>I',zlib.crc32(tag+data))
    h,w=pixels.shape[:2]
    scan=b''.join(bytes(1)+row.tobytes() for row in pixels)
    path.write_bytes(bytes.fromhex('89504e470d0a1a0a')+chunk(b'IHDR',struct.pack('>IIBBBBB',w,h,8,6,0,0,0))+chunk(b'IDAT',zlib.compress(scan))+chunk(b'IEND',b''))

def spark(t):
    y,x=np.mgrid[-1:1:192j,-1:1:192j]
    a=np.arctan2(y,x)
    r=np.hypot(x,y)
    ring=np.exp(-((r-.78*t)/.045)**2)
    rays=np.maximum(0,np.cos(12*a+rate*t))**12*np.exp(-((r-.6*t)/.19)**2)
    alpha=np.clip((ring+rays+np.exp(-r*6))*(1-t)**.55,0,1)
    image=np.empty((192,192,4),dtype=np.uint8)
    image[:,:,:3]=list(color)
    if kind=='本地序列帧':
        alpha=np.clip((.25-np.hypot(x+0.7-1.4*t,y-.45+.9*math.sin(math.pi*t)))*80,0,1)
    image[:,:,3]=alpha*255
    return image

if kind=='本地音频':
    t=np.arange(44100*duration)/44100
    phase=2*np.pi*rate*55*(t+.14*(1-np.exp(-8*t)))
    sound=(np.sin(phase)+.24*np.sin(phase*2))*np.exp(-5*t/duration)*np.minimum(t*200,1)*np.minimum((duration-t)*100,1)
    with wave.open(str(root/'asset.wav'),'wb') as out:
        out.setparams((1,2,44100,0,'NONE','NONE'))
        out.writeframes((sound*23000).astype('<i2').tobytes())
elif kind=='本地贴图':
    y,x=np.mgrid[:512,:512]*2*np.pi/512
    f=.68+.22*np.sin(rate*x+np.sin(3*y))+.1*np.cos(rate*y)
    image=np.full((512,512,4),255,dtype=np.uint8)
    image[:,:,:3]=f[:,:,None]*list(color)
    png(root/'asset.png',image)
elif kind in ('本地序列帧','本地特效','本地视频'):
    count=duration*12
    frames=[spark(i/count) for i in range(count)]
    sheet=np.vstack([np.hstack(frames[i:i+6]) for i in range(0,count,6)])
    png(root/'asset.png',sheet)
    if kind=='本地视频':
        for i,frame in enumerate(frames):
            png(root/('%03d.png'%i),frame)
        editor=scene.sequence_editor_create()
        strip=editor.strips.new_image('Burst',str(root/'000.png'),1,1)
        for i in range(1,count):
            strip.elements.append('%03d.png'%i)
        strip.frame_final_duration=count
        scene.frame_end=count
        render=scene.render
        render.resolution_x=render.resolution_y=192
        render.resolution_percentage=100
        render.fps=12
        render.image_settings.media_type='VIDEO'
        render.image_settings.file_format='FFMPEG'
        render.ffmpeg.format='WEBM'
        render.ffmpeg.codec='WEBM'
        render.filepath=str(root/'asset.webm')
        render.use_file_extension=False
        bpy.ops.render.render(animation=True)
else:
    rigged=kind!='本地场景'
    objects=[]
    for i,p in enumerate(job['parts']):
        pos=(p.get('x',0),-p.get('z',0),p.get('y',0))
        if p['shape']=='cone':
            bpy.ops.mesh.primitive_cone_add(vertices=16,location=pos)
        elif p['shape']=='cylinder':
            bpy.ops.mesh.primitive_cylinder_add(vertices=16,location=pos)
        else:
            bpy.ops.mesh.primitive_cube_add(location=pos)
        obj=bpy.context.object
        obj.dimensions=(p.get('w',1),p.get('d',p.get('w',1)),p.get('h',1))
        mat=bpy.data.materials.new('Surface')
        mat.diffuse_color=tuple((v/255)**2.2 for v in bytes.fromhex(p.get('color',job['color'])[1:]))+(1,)
        obj.data.materials.append(mat)
        objects.append(obj)
    if rigged:
        bpy.ops.object.armature_add(enter_editmode=True)
        arm=bpy.context.object
        base=arm.data.edit_bones[0]
        base.name='Root'
        for i,obj in enumerate(objects):
            bone=arm.data.edit_bones.new('Part'+str(i))
            bone.head=obj.location
            bone.head.z+=obj.dimensions.z*.5
            bone.tail=obj.location
            bone.parent=base
        bpy.ops.object.mode_set(mode='OBJECT')
        bpy.context.view_layer.update()
        for i,obj in enumerate(objects):
            matrix=obj.matrix_world.copy()
            obj.parent=arm
            obj.parent_type='BONE'
            obj.parent_bone='Part'+str(i)
            obj.matrix_world=matrix
        if kind=='本地动作':
            scene.render.fps=24
            scene.frame_end=duration*24
            for frame in range(1,scene.frame_end+2,3):
                phase=2*math.pi*rate*(frame-1)/scene.frame_end
                for i in range(len(objects)):
                    bone=arm.pose.bones['Part'+str(i)]
                    bone.rotation_mode='XYZ'
                    bone.rotation_euler.x=math.sin(phase)*[0,0,.48,-.48,-.48,.48][i%6]
                    bone.keyframe_insert(data_path='rotation_euler',frame=frame)
                rootbone=arm.pose.bones['Root']
                rootbone.location.y=.07*(1-math.cos(phase*2))
                rootbone.keyframe_insert(data_path='location',frame=frame)
    scene.frame_set(1)
    bpy.ops.wm.save_as_mainfile(filepath=str(root/'asset.blend'))
    bpy.ops.export_scene.gltf(filepath=str(root/'asset.glb'),export_format='GLB',export_animations=True)
`
export async function produce(kind:string,settings:any,signal?:AbortSignal){
 const {duration=2,rate=2,color='#ffac42',parts=[]}=settings
 if(!productionKinds.includes(kind)||!Number.isInteger(duration)||duration<1||duration>5||!Number.isInteger(rate)||rate<1||rate>12||typeof color!=='string'||!/^#[0-9a-f]{6}$/i.test(color))throw Error('请检查制作参数')
 const extensions:Record<string,string[]>={'本地音频':['wav'],'本地视频':['webm','png'],'本地序列帧':['png'],'本地特效':['png'],'本地贴图':['png']}
 const formats=extensions[kind]??['blend','glb']
 if(formats.includes('blend')){
  const {build}=await import('./localArt.js')
  build('本地模型',parts)
 }
 const directory=await mkdtemp(join(tmpdir(),'office-art-'))
 try{
  await writeFile(join(directory,'job.json'),JSON.stringify({kind,duration,rate,color,parts}))
  await writeFile(join(directory,'make.py'),productionScript)
  await execute(blender,['--background','--factory-startup','--disable-autoexec','--python-exit-code','1','--python','make.py'],{cwd:directory,signal,windowsHide:true,timeout:150000,maxBuffer:8000000})
  const files:Record<string,string>={}
  for(const ext of formats)files[ext]=await readFile(join(directory,'asset.'+ext),'base64')
  return files
 }finally{
  await rm(directory,{recursive:true,force:true})
 }
}

const inspectScript=String.raw`
import bpy, json, math
from pathlib import Path
from mathutils import Vector
root=Path.cwd()
bpy.ops.wm.read_factory_settings(use_empty=True)
bpy.ops.import_scene.gltf(filepath=str(root/'result.glb'))
scene=bpy.context.scene
meshes=[o for o in scene.objects if o.type=='MESH' and len(o.data.polygons)]
if not meshes:
    raise ValueError('empty mesh')
corners=[o.matrix_world @ Vector(p) for o in meshes for p in o.bound_box]
size=[max(p[i] for p in corners)-min(p[i] for p in corners) for i in (0,2,1)]
if not all(math.isfinite(n) for n in size):
    raise ValueError('invalid bounds')
report=dict(meshes=len(meshes),size=size,bones=sum(len(o.data.bones) for o in scene.objects if o.type=='ARMATURE'),actions=len(bpy.data.actions))
(root/'report.json').write_text(json.dumps(report))
`

export async function inspectGlb(glb:string,kind:string,expected:number[]|undefined,signal?:AbortSignal){
 const directory=await mkdtemp(join(tmpdir(),'office-inspect-'))
 try{
  await writeFile(join(directory,'result.glb'),Buffer.from(glb,'base64'))
  await execute(blender,['--background','--factory-startup','--disable-autoexec','--python-exit-code','1','--python-expr',inspectScript],{cwd:directory,signal,timeout:60000,windowsHide:true})
  const report=JSON.parse(await readFile(join(directory,'report.json'),'utf8'))
  const dimensions=report.size.map((v:number)=>Number(v.toFixed(3))).join(' × ')
  const issues:string[]=[]
  if(expected?.some((n,i)=>n>0&&Math.abs(report.size[i]-n)>n*.01))issues.push('尺寸误差超过 1%')
  if(kind==='本地动作'&&!report.actions)issues.push('缺少动画轨道')
  if(['本地绑定','本地动作'].includes(kind)&&!report.bones)issues.push('缺少骨骼')
  return {ok:!issues.length,detail:[report.meshes+' 个网格',dimensions+' m（宽高深）',report.bones+' 根骨骼',report.actions+' 个动作',...issues].join(' · ')}
 }catch(error){
  signal?.throwIfAborted()
  return {ok:false,detail:'Blender 回读失败，请检查模型或 Blender 安装'}
 }finally{
  await rm(directory,{recursive:true,force:true})
 }
}
export function sceneSize(parts:Record<string,number>[]){
 return ['x','y','z'].map((axis,i)=>{
  const radius=(part:Record<string,number>)=>(part[['w','h','d'][i]]??(i===2?part.w:1)??1)/2
  const high=Math.max(...parts.map(part=>(part[axis]??0)+radius(part)))
  const low=Math.min(...parts.map(part=>(part[axis]??0)-radius(part)))
  return high-low
 })
}
