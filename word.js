/* Genera la ficha en Microsoft Word (.docx) en el navegador del experto. */
(function(){
const cargar=()=>window.docx?Promise.resolve():new Promise((ok,err)=>{const s=document.createElement("script");s.src="docx.js";s.onload=ok;s.onerror=()=>err(new Error("No se pudo cargar el generador de Word"));document.head.appendChild(s)});
const leer=async f=>{try{const r=await fetch(f);if(!r.ok)return null;return new Uint8Array(await r.arrayBuffer())}catch(e){return null}};
window.crearWord=async function(o,info){
 await cargar();
 const D=window.docx;
 const {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,ShadingType,AlignmentType,ImageRun,BorderStyle,VerticalAlign,TableLayoutType}=D;
 const FONT="Times New Roman",W=8504,GRAY="D9D9D9",LIGHT="F2F2F2";
 const bd={style:BorderStyle.SINGLE,size:4,color:"000000"},borders={top:bd,bottom:bd,left:bd,right:bd};
 const nb={style:BorderStyle.NONE,size:0,color:"FFFFFF"},none={top:nb,bottom:nb,left:nb,right:nb};
 const r=(t,x={})=>new TextRun({text:String(t??""),font:FONT,size:x.size||22,bold:x.bold,italics:x.italics});
 const lines=(t,x={})=>String(t??"").split(/\r?\n/).map(l=>new Paragraph({children:[r(l,x)],spacing:{after:0}}));
 const p=(runs,x={})=>new Paragraph({children:Array.isArray(runs)?runs:[runs],alignment:x.align,spacing:{before:x.before||0,after:x.after??60},keepNext:x.keepNext});
 const cell=(ch,w,x={})=>new TableCell({children:Array.isArray(ch)?ch:[ch],width:{size:w,type:WidthType.DXA},columnSpan:x.span,borders:x.borders||borders,verticalAlign:x.v||VerticalAlign.CENTER,shading:x.fill?{fill:x.fill,type:ShadingType.CLEAR,color:"auto"}:undefined,margins:{top:60,bottom:60,left:100,right:100}});
 const table=(cols,rows)=>new Table({width:{size:W,type:WidthType.DXA},columnWidths:cols,layout:TableLayoutType.FIXED,rows});
 const v=x=>(x===undefined||x===null||String(x).trim()==="")?"—":String(x);
 const ug=await leer("logo-ug.png"),fau=await leer("logo-fau-color.png");
 const img=(d,w,h,alt)=>d?p(new ImageRun({type:"png",data:d,transformation:{width:w,height:h},altText:{title:alt,description:alt,name:alt}}),{align:AlignmentType.CENTER,after:0}):p(r(""));
 const header=table([1500,5504,1500],[new TableRow({children:[
  cell(img(ug,86,67,"Logo Universidad de Guayaquil"),1500,{borders:none}),
  cell([p(r("UNIVERSIDAD DE GUAYAQUIL",{bold:true,size:26}),{align:AlignmentType.CENTER,after:40}),p(r("FACULTAD DE ARQUITECTURA Y URBANISMO"),{align:AlignmentType.CENTER,after:0})],5504,{borders:none}),
  cell(img(fau,75,67,"Logo Facultad de Arquitectura y Urbanismo"),1500,{borders:none})]})]);
 const kvRow=(k,val,span)=>[cell(p(r(k,{bold:true})),1900,{fill:LIGHT}),cell(lines(val),span?6604:2352,{span:span?3:undefined})];
 const infoRows=[new TableRow({children:[cell(p(r("FICHA DE ENTREVISTA A PROFESIONALES",{bold:true}),{align:AlignmentType.CENTER,after:0}),W,{span:2,fill:GRAY})]}),
  ...[["Proyecto:",info.proyecto],["Objetivo general:",info.og]].map(([k,t])=>new TableRow({children:[cell(p(r(k,{bold:true})),1900,{fill:LIGHT}),cell(p(r(t)),6604)]})),
  new TableRow({children:[cell(p(r("Objetivos específicos:",{bold:true})),1900,{fill:LIGHT}),cell(info.oe.map((t,i)=>p(r(`${i+1}. ${t}`))),6604)]}),
  ...[["Dirigida a:","Arquitectos y especialistas en arquitectura, sostenibilidad y construcción."],["Autoras:","Dayana Katherine Vera Naranjo · Gabriela Nathaly Guamán Orrala"],["Tutor:","Arq. César Andrés Aguirre Cornejo"]].map(([k,t])=>new TableRow({children:[cell(p(r(k,{bold:true})),1900,{fill:LIGHT}),cell(p(r(t)),6604)]}))];
 const info2=table([1900,6604],infoRows);
 const kv=(a,b,c,d)=>new TableRow({children:[cell(p(r(a,{bold:true})),1900,{fill:LIGHT}),cell(lines(v(b)),2352),cell(p(r(c,{bold:true})),1900,{fill:LIGHT}),cell(lines(v(d)),2352)]});
 const datRows=[new TableRow({children:[cell(p(r("DATOS DEL ENTREVISTADO",{bold:true}),{after:0}),W,{span:4,fill:GRAY})]}),
  kv("Nombre:",o.nombre,"Profesión / cargo:",o.cargo),kv("Institución:",o.institucion,"Años de experiencia:",o.experiencia),
  kv("Fecha:",o.fecha,"Correo:",o.correo),kv("Modalidad:",o.modalidad,"Área de especialidad:",info.areas)];
 if(o.modalidad!=="Cuestionario"){datRows.push(kv("Fecha propuesta:",o.rfecha,"Hora propuesta:",o.rhora));if(o.modalidad==="Presencial")datRows.push(new TableRow({children:kvRow("Lugar propuesto:",v(o.rlugar),true)}))}
 datRows.push(new TableRow({children:kvRow("Enviado:",new Date().toLocaleString("es-EC"),true)}));
 const datos=table([1900,2352,1900,2352],datRows);
 let n=0;const qRows=[new TableRow({tableHeader:true,children:[cell(p(r("N.º",{bold:true}),{align:AlignmentType.CENTER,after:0}),600,{fill:GRAY}),cell(p(r("Pregunta",{bold:true}),{after:0}),3700,{fill:GRAY}),cell(p(r("Respuesta",{bold:true}),{after:0}),4204,{fill:GRAY})]})];
 for(const b of info.bloques){qRows.push(new TableRow({cantSplit:true,children:[cell(p(r(b.t.toUpperCase(),{bold:true}),{after:0}),W,{span:3,fill:LIGHT})]}));
  for(const q of b.q){const i=n++;let a;
   if(o.modalidad!=="Cuestionario")a=`(Se responderá durante la entrevista ${o.modalidad==="Virtual"?"virtual":"presencial"})`;
   else if(!info.aplica[i])a="(No corresponde a su área de especialidad)";else a=o.respuestas[i]||"Sin respuesta";
   const it=a.startsWith("(");
   qRows.push(new TableRow({children:[cell(p(r(String(i+1),{bold:true}),{align:AlignmentType.CENTER,after:0}),600,{v:VerticalAlign.TOP}),cell(p(r(q),{after:0}),3700,{v:VerticalAlign.TOP}),cell(lines(a,{italics:it}),4204,{v:VerticalAlign.TOP})]}))}}
 const preguntas=table([600,3700,4204],qRows);
 const firma=t=>cell([p(r("")),p(r("")),p(r("______________________________"),{align:AlignmentType.CENTER,after:0}),p(r(t),{align:AlignmentType.CENTER})],4252,{borders:none});
 const cierre=table([4252,4252],[new TableRow({children:[cell([p(r("Observaciones del entrevistador:",{bold:true})),p(r("")),p(r(""))],W,{span:2,v:VerticalAlign.TOP})]}),
  new TableRow({children:[cell(p(r(`El entrevistado autoriza el uso de la información con fines académicos: ${v(o.autoriza)}`)),W,{span:2})]}),
  new TableRow({children:[firma("Firma del entrevistado"),firma("Firma del entrevistador")]})]);
 const sp=()=>p(r(""),{after:120});
 const doc=new Document({styles:{default:{document:{run:{font:FONT,size:22}}}},sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:1135,right:1701,bottom:1417,left:1701}}},children:[header,sp(),info2,sp(),datos,sp(),preguntas,sp(),cierre]}]});
 return Packer.toBlob(doc);
};
})();
