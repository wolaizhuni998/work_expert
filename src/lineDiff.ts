type DiffRow = {kind:'same'|'removed'|'added';text:string};

export function lineDiff(before:string|null,after:string):DiffRow[]|null{
 const oldLines=before===null?[]:before.split('\n');
 const newLines=after.split('\n');
 if(oldLines.length*newLines.length>300000||oldLines.length+newLines.length>2000)return null;
 const width=newLines.length+1;
 const lengths=new Uint16Array((oldLines.length+1)*width);
 for(let i=oldLines.length-1;i>=0;i--){
  for(let j=newLines.length-1;j>=0;j--){
   lengths[i*width+j]=oldLines[i]===newLines[j]?1+lengths[(i+1)*width+j+1]:Math.max(lengths[(i+1)*width+j],lengths[i*width+j+1]);
  }
 }
 const rows:DiffRow[]=[];
 let i=0,j=0;
 while(i<oldLines.length||j<newLines.length){
  if(i<oldLines.length&&j<newLines.length&&oldLines[i]===newLines[j])rows.push({kind:'same',text:oldLines[i++]}),j++;
  else if(i<oldLines.length&&(j===newLines.length||lengths[(i+1)*width+j]>=lengths[i*width+j+1]))rows.push({kind:'removed',text:oldLines[i++]});
  else rows.push({kind:'added',text:newLines[j++]});
 }
 return rows;
}
