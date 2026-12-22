/* Local SPPB PDF annotation. Original file is never uploaded. */
(() => {
  const el = id => document.getElementById(id);
  const days = ["Minggu","Senin","Selasa","Rabu","Kamis","Jumat","Sabtu"];
  const today = () => new Intl.DateTimeFormat("en-CA",{timeZone:"Asia/Jakarta",year:"numeric",month:"2-digit",day:"2-digit"}).formatToParts(new Date()).reduce((a,p)=>(a[p.type]=p.value,a),{});
  const t = today(), date = t.year+"-"+t.month+"-"+t.day;
  const dayOf = s => { if(!/^\d{4}-\d{2}-\d{2}$/.test(s)) return ""; const d=new Date(s+"T12:00:00Z"); return isNaN(d)? "":days[d.getUTCDay()]; };
  const dateText = s => s ? s.split("-").reverse().join("-") : "";
  const timeOK = s => !s || /^(0[1-9]|1[0-9]|2[0-3]):[0-5][0-9]$/.test(s) || s==="24:00";
  const type=el("sppbType");
  const updateType=()=>{
    const titles=type.value==="40"?["GATE IN","SELESAI BONGKAR"]:["SELESAI STUFFING","GATE OUT"];
    el("sppbTitleStuff").textContent=titles[0];
    el("sppbTitleGate").textContent=titles[1];
    el("sppbBlankStuff").textContent="Kosongkan hari dan tanggal "+titles[0];
    el("sppbBlankGate").textContent="Kosongkan hari dan tanggal "+titles[1];
  };
  type.addEventListener("change",updateType); updateType();
  for(const prefix of ["stuff","gate"]) {
    el(prefix+"Blank").addEventListener("change",()=>{
      const blank=el(prefix+"Blank").checked;
      el(prefix+"Day").disabled=blank;
      el(prefix+"Date").disabled=blank;
    });
    el(prefix+"Date").value=date;
    el(prefix+"Day").value=dayOf(date);
    el(prefix+"Date").addEventListener("change",()=>{el(prefix+"Day").value=dayOf(el(prefix+"Date").value);});
  }
  const status = s => {el("sppbStatus").textContent=s;};
  el("sppbGenerate").addEventListener("click",async()=>{
    const file=el("sppbFile").files[0];
    if(!file) return status("Pilih PDF SPPB terlebih dahulu.");
    const values=[];
    for(const prefix of ["stuff","gate"]) {
      const d=el(prefix+"Date").value, h=el(prefix+"Day").value, jam=el(prefix+"Time").value.trim();
      
      if(!timeOK(jam)) return status("Format jam harus 01:00–23:59 atau 24:00, atau kosong.");
      values.push(el(prefix+"Blank").checked ? ["","",jam] : [h,dateText(d),jam]);
    }
    const btn=el("sppbGenerate"); btn.disabled=true;
    try {
      if(!window.PDFLib) throw Error("Pustaka PDF belum tersedia. Periksa koneksi internet dan muat ulang.");
      const {PDFDocument,StandardFonts,rgb}=window.PDFLib;
      const pdf=await PDFDocument.load(await file.arrayBuffer());
      if(pdf.getPageCount()!==1) throw Error("Gunakan SPPB satu halaman agar posisi tidak salah.");
      const page=pdf.getPage(0), {width:w,height:h}=page.getSize();
      if(page.getRotation().angle!==0) throw Error("PDF berotasi belum didukung.");
      const font=await pdf.embedFont(StandardFonts.Helvetica), bold=await pdf.embedFont(StandardFonts.HelveticaBold);
      // Coordinates proportional to the supplied 595 x 842 pt SPPB template.
      const inbound=type.value==="40";
      const sx=w/595, sy=h/842, x=350*sx, top=(inbound?540:416)*sy, bw=200*sx, bh=80*sy;
      const Y = y => h-y;
      const black=rgb(0,0,0), white=rgb(1,1,1);
      const line=(x1,y1,x2,y2)=>page.drawLine({start:{x:x1,y:Y(y1)},end:{x:x2,y:Y(y2)},thickness:0.9*Math.min(sx,sy),color:black});
      page.drawRectangle({x,y:Y(top+bh),width:bw,height:bh,color:white,borderColor:black,borderWidth:1*Math.min(sx,sy)});
      line(x+bw/2,top,x+bw/2,top+bh); line(x,top+17*sy,x+bw,top+17*sy);
      const txt=(s,xx,yy,size,f=font)=>page.drawText(s,{x:xx,y:Y(yy),size:size*Math.min(sx,sy),font:f,color:black});
      (inbound?["GATE IN","SELESAI BONGKAR"]:["SELESAI STUFFING","GATE OUT"]).forEach((s,i)=>{
        const cx=x+i*bw/2, size=8*Math.min(sx,sy), tw=bold.widthOfTextAtSize(s,size);
        txt(s,cx+(bw/2-tw)/2,top+13*sy,8,bold);
        ["Hari","Tanggal","Jam"].forEach((label,j)=>{
          const yy=top+(31+j*17)*sy;
          txt(label,cx+5*sx,yy,8); txt(":",cx+39*sx,yy,8);
          if(values[i][j]) txt(values[i][j],cx+45*sx,yy,8);
        });
      });
      const bytes=await pdf.save(), blob=new Blob([bytes],{type:"application/pdf"}), url=URL.createObjectURL(blob);
      const a=document.createElement("a"); a.href=url; a.download=file.name.replace(/\.pdf$/i,"")+"-edited.pdf"; document.body.appendChild(a); a.click(); a.remove(); setTimeout(()=>URL.revokeObjectURL(url),60000);
      status("PDF hasil edit berhasil dibuat. Periksa posisi kotak sebelum digunakan.");
    } catch(e){status("Gagal: "+(e.message||e));} finally{btn.disabled=false;}
  });
})();
