/* 壓浮水印＋做縮圖。平常在背景執行緒跑，不卡取景畫面；背景開不起來時由主畫面直接呼叫同一個函式。 */
async function stampPhoto(raw,lines){
  const src=await createImageBitmap(raw,{imageOrientation:'from-image'});
  const W=src.width,H=src.height,c=new OffscreenCanvas(W,H),x=c.getContext('2d');x.drawImage(src,0,0);
  if(lines){
    const fs=Math.round(Math.min(W,H)*0.045),lh=Math.round(fs*1.25),m=Math.round(fs*0.6);
    x.font='700 '+fs+'px system-ui,"Noto Sans TC",sans-serif';x.textBaseline='bottom';
    const bw=Math.max(...lines.map(l=>x.measureText(l).width))+m*2,bh=lh*lines.length+m*1.2;
    x.fillStyle='rgba(0,0,0,.55)';x.fillRect(m,H-m-bh,bw,bh);
    x.fillStyle='#fff';lines.forEach((l,i)=>x.fillText(l,m*2,H-m-m*0.6-(lines.length-1-i)*lh));
  }
  const k=Math.min(1,1280/Math.max(W,H)),t=new OffscreenCanvas(Math.round(W*k),Math.round(H*k));
  t.getContext('2d').drawImage(src,0,0,t.width,t.height);src.close();
  const full=await c.convertToBlob({type:'image/jpeg',quality:0.92}),thumb=await t.convertToBlob({type:'image/jpeg',quality:0.75});
  return {full,thumb};
}
if(typeof document==='undefined')self.onmessage=async e=>{
  try{self.postMessage(Object.assign({id:e.data.id},await stampPhoto(e.data.raw,e.data.lines)))}
  catch(err){self.postMessage({id:e.data.id,error:String(err&&err.message||err)})}
};
