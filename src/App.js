// Este archivo reemplaza el contenido de src/App.js
// Supabase ya está integrado - los datos se guardan en la nube
/* eslint-disable no-restricted-globals */
/* eslint-disable no-unused-vars */
/* eslint-disable no-useless-escape */

import { useState, useEffect, useRef } from "react";
import React from "react";
import * as XLSX from "xlsx";
import { createClient } from "@supabase/supabase-js";
import { AreaChart, Area, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, PieChart, Pie, Cell, Legend } from "recharts";
import { initDB, saveToLocal, getFromLocal, updateLocal, agregarACola } from "./db";
import { sincronizarCola } from "./sync";

// ── SUPABASE CONFIG ───────────────────────────────────────────────────────────
const SUPABASE_URL = process.env.REACT_APP_SUPABASE_URL;
const SUPABASE_KEY = process.env.REACT_APP_SUPABASE_KEY;
const sb = createClient(SUPABASE_URL, SUPABASE_KEY);

const LIGHT={bg:"#EEF4F9",card:"#ffffff",sidebar:"#0B1F2E",sidebarText:"#9FB6C4",text:"#0B1F2E",sub:"#5C6E7A",border:"#DCE7F0",accent:"#2F7DC0",onAccent:"#ffffff",accent2:"#10b981",danger:"#ef4444",warning:"#f59e0b",purple:"#8b5cf6",input:"#ffffff",inputBorder:"#C5D5E2",gold:"#F6B40E"};
const DARK={bg:"#0B1F2E",card:"#14344B",sidebar:"#081824",sidebarText:"#9FB6C4",text:"#EAF3FB",sub:"#9FB6C4",border:"#1D4560",accent:"#74ACDF",onAccent:"#0B1F2E",accent2:"#10b981",danger:"#ef4444",warning:"#f59e0b",purple:"#8b5cf6",input:"#0F2A3F",inputBorder:"#27536F",gold:"#F6B40E"};
const CELESTE="#4A93D8";
if(typeof document!=="undefined"&&!document.getElementById("cc-font")){
  const l=document.createElement("link");l.id="cc-font";l.rel="stylesheet";
  l.href="https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;600;700;800&display=swap";
  document.head.appendChild(l);
  document.body.style.fontFamily="'Manrope','Segoe UI',system-ui,sans-serif";
}

const EVOL=[{mes:"Ene",cobros:0,mora:0,prestamos:0},{mes:"Feb",cobros:0,mora:0,prestamos:0},{mes:"Mar",cobros:0,mora:0,prestamos:0},{mes:"Abr",cobros:0,mora:0,prestamos:0},{mes:"May",cobros:0,mora:0,prestamos:0},{mes:"Jun",cobros:0,mora:0,prestamos:0}];
const FRECUENCIAS=["Semanal","Quincenal","Mensual"];
const fmt=(n)=>new Intl.NumberFormat("es-AR",{style:"currency",currency:"ARS",maximumFractionDigits:0}).format(n||0);
const fmtFecha=(iso)=>{if(!iso)return"—";const[y,m,d]=iso.split("-");return`${d}/${m}/${y}`;};
const generarFechasCuotas=(fechaOtorg,frecuencia,cantCuotas)=>{
  if(!fechaOtorg||!cantCuotas)return[];
  return Array.from({length:cantCuotas},(_,i)=>{
    const d=new Date(fechaOtorg);
    if(frecuencia==="Mensual"){
      // Mismo día del mes siguiente — respeta el día exacto
      const diaOrigen=d.getDate();
      d.setMonth(d.getMonth()+(i+1));
      // Si el mes no tiene ese día (ej: 31 en febrero) usa el último día del mes
      const ultimoDia=new Date(d.getFullYear(),d.getMonth()+1,0).getDate();
      d.setDate(Math.min(diaOrigen,ultimoDia));
    } else {
      const dias=frecuencia==="Semanal"?7:14;
      d.setDate(d.getDate()+dias*(i+1));
    }
    return d.toISOString().slice(0,10);
  });
};
const crearDetalleCuotas=(fechaOtorg,frecuencia,cantCuotas,valorCuota)=>{const fechas=generarFechasCuotas(fechaOtorg,frecuencia,cantCuotas);return fechas.map((fecha,i)=>({num:i+1,fechaVenc:fecha,montoPagado:0,estado:"Pendiente",fechaPago:null}));};

// Genera las fechas arrancando EXACTAMENTE en la fecha del primer cobro elegida
const generarFechasDesdePrimerPago=(primerPago,frecuencia,cantCuotas)=>{
  if(!primerPago||!cantCuotas)return[];
  return Array.from({length:cantCuotas},(_,i)=>{
    const d=new Date(primerPago);
    if(frecuencia==="Mensual"){
      const diaOrigen=d.getDate();
      d.setMonth(d.getMonth()+i);
      const ultimoDia=new Date(d.getFullYear(),d.getMonth()+1,0).getDate();
      d.setDate(Math.min(diaOrigen,ultimoDia));
    } else {
      const dias=frecuencia==="Semanal"?7:14;
      d.setDate(d.getDate()+dias*i);
    }
    return d.toISOString().slice(0,10);
  });
};
const crearDetalleCuotasDesde=(primerPago,frecuencia,cantCuotas)=>{
  const fechas=generarFechasDesdePrimerPago(primerPago,frecuencia,cantCuotas);
  return fechas.map((fecha,i)=>({num:i+1,fechaVenc:fecha,montoPagado:0,estado:"Pendiente",fechaPago:null}));
};

// Helpers para convertir entre snake_case (Supabase) y camelCase (App)
const clientFromDB=(r)=>({id:r.id,nombre:r.nombre,apellido:r.apellido,dni:r.dni||"",email:r.email||"",tel:r.tel||"",ciudad:r.ciudad||"",provincia:r.provincia||"",estado:r.estado||"Al día",score:r.score||75,sueldo:r.sueldo||"",ocupacion:r.ocupacion||"",empresa:r.empresa||"",estadoCivil:r.estado_civil||"",nacimiento:r.nacimiento||"",notas:r.notas||"",usuarioId:r.usuario_id||0,dniFrenteUrl:r.dni_frente||"",dniDorsoUrl:r.dni_dorso||"",direccion:r.direccion||"",mapsLink:r.maps_link||"",porTrabajar:r.por_trabajar||null});
const creditoFromDB=(r)=>({id:r.id,clienteId:r.cliente_id,clienteNombre:r.cliente_nombre,monto:r.monto,totalCobrar:r.total_cobrar,ganancia:r.ganancia,cuotas:r.cuotas,cuotasPagadas:r.cuotas_pagadas||0,valorCuota:r.valor_cuota,saldoCobrado:r.saldo_cobrado||0,saldoPendiente:r.saldo_pendiente,frecuencia:r.frecuencia,fechaOtorg:r.fecha_otorg,proximoPago:r.proximo_pago,estado:r.estado,comentarios:r.comentarios||"",historial:r.historial||[],detalleCuotas:r.detalle_cuotas||[],usuarioId:r.usuario_id||0,pagareUrl:r.pagare_url||""});
const productoFromDB=(r)=>({id:r.id,clienteId:r.cliente_id,clienteNombre:r.cliente_nombre,producto:r.producto,inversion:r.inversion,precioFinanciado:r.precio_financiado,ganancia:r.ganancia,cuotas:r.cuotas,cuotasPagadas:r.cuotas_pagadas||0,saldoCobrado:r.saldo_cobrado||0,saldoPendiente:r.saldo_pendiente||r.precio_financiado||0,valorCuota:r.valor_cuota||Math.round((r.precio_financiado||0)/(r.cuotas||1)),estado:r.estado,frecuencia:r.frecuencia,usuarioId:r.usuario_id||0,detalleCuotas:r.detalle_cuotas||[],fechaOtorg:r.fecha_otorg||"",proximoPago:r.proximo_pago||"",entrega:r.entrega||0,comentarios:r.comentarios||"",historial:r.historial||[]});

// ── LOGO (círculo dividido) ──────────────────────────────────────────────────
const LogoCC=({size=32,a="#4A93D8",b="#FFFFFF",c="#0B1F2E",d="#E3B65B"})=>(
  <svg width={size} height={size} viewBox="0 0 48 48" role="img" aria-label="Logo de ControlCredit" style={{flexShrink:0,display:"block"}}>
    <circle cx="24" cy="24" r="20" fill={a}/>
    <path d="M24 4a20 20 0 0 0 0 40z" fill={b}/>
    <circle cx="24" cy="24" r="8" fill={c}/>
    <circle cx="24" cy="24" r="3" fill={d}/>
  </svg>
);

// ── BIENVENIDA MÓVIL: personita abriendo la bóveda ──────────────────────────
const BovedaBienvenida=({nombre,saludo,onSkip})=>{
  const [esc2,setEsc2]=useState(()=>Math.min(1.6,(window.innerWidth||360)/268,(window.innerHeight||700)/488));
  useEffect(()=>{
    const f=()=>setEsc2(Math.min(1.6,window.innerWidth/268,window.innerHeight/488));
    window.addEventListener("resize",f);return()=>window.removeEventListener("resize",f);
  },[]);
  const nom=String(nombre||"").trim().split(" ")[0];
  const nomShow=nom?nom.charAt(0).toUpperCase()+nom.slice(1):"";
  return(
    <div onClick={onSkip} style={{minHeight:"100vh",background:"linear-gradient(180deg,#0B1F2E 0%,#0d2740 70%,#0a1b2b 100%)",display:"flex",alignItems:"center",justifyContent:"center",overflow:"hidden",position:"relative",fontFamily:"'Manrope','Segoe UI',system-ui,sans-serif",perspective:"1100px"}}>
      <div style={{position:"absolute",left:0,right:0,bottom:0,height:"13%",background:"#081827"}}/>
      <div className="bv-run" style={{width:268,height:488,position:"relative",transform:`scale(${esc2})`,transformOrigin:"center center",perspective:900}}>
        <div className="bv-light"/>
        <div className="bv-hello"><b>{saludo}, {nomShow}</b><span>Tu caja está lista</span></div>
        <div className="bv-wall"/>
        <div className="bv-door">
          <svg viewBox="0 0 176 176" style={{width:"100%",height:"100%",display:"block"}}>
            <defs><radialGradient id="bvmg" cx="40%" cy="35%"><stop offset="0" stopColor="#3a6d9c"/><stop offset="1" stopColor="#16324b"/></radialGradient></defs>
            <circle cx="88" cy="88" r="88" fill="url(#bvmg)"/>
            <circle cx="88" cy="88" r="79" fill="none" stroke="#7DB8F0" strokeOpacity=".5" strokeWidth="2"/>
            <rect className="bv-bolt" x="82" y="3" width="12" height="14" rx="3" fill="#E3B65B" style={{"--bx":"0px","--by":"10px"}}/>
            <rect className="bv-bolt" x="82" y="159" width="12" height="14" rx="3" fill="#E3B65B" style={{"--bx":"0px","--by":"-10px"}}/>
            <rect className="bv-bolt" x="3" y="82" width="14" height="12" rx="3" fill="#E3B65B" style={{"--bx":"10px","--by":"0px"}}/>
            <rect className="bv-bolt" x="159" y="82" width="14" height="12" rx="3" fill="#E3B65B" style={{"--bx":"-10px","--by":"0px"}}/>
            <circle cx="88" cy="88" r="46" fill="#0e2840" stroke="#4A93D8" strokeWidth="3"/>
            <circle cx="88" cy="88" r="14" fill="#4A93D8"/><path d="M88 74a14 14 0 0 0 0 28z" fill="#fff"/><circle cx="88" cy="88" r="6" fill="#0B1F2E"/><circle cx="88" cy="88" r="2.4" fill="#E3B65B"/>
            <circle cx="100" cy="126" r="12" fill="#0a1b2b" stroke="#E3B65B" strokeWidth="2"/>
            <g className="bv-lever"><rect x="100" y="122" width="22" height="8" rx="4" fill="#E3B65B"/></g>
          </svg>
        </div>
        <svg className="bv-person" viewBox="0 0 120 300">
          <g className="bv-armR"><path d="M92 74 L110 132" stroke="#fff" strokeWidth="13" strokeLinecap="round"/><circle cx="110" cy="134" r="8" fill="#fff"/></g>
          <rect x="36" y="150" width="20" height="112" rx="9" fill="#dce8f4"/><rect x="64" y="150" width="20" height="112" rx="9" fill="#dce8f4"/>
          <rect x="30" y="258" width="30" height="12" rx="6" fill="#4A93D8"/><rect x="60" y="258" width="30" height="12" rx="6" fill="#4A93D8"/>
          <rect x="24" y="58" width="72" height="104" rx="16" fill="#fff"/>
          <rect x="24" y="58" width="72" height="14" rx="7" fill="#4A93D8"/>
          <circle cx="60" cy="86" r="9" fill="#4A93D8"/><path d="M60 77a9 9 0 0 0 0 18z" fill="#fff" stroke="#4A93D8" strokeWidth=".8"/><circle cx="60" cy="86" r="3.6" fill="#0B1F2E"/><circle cx="60" cy="86" r="1.3" fill="#E3B65B"/>
          <text x="60" y="112" textAnchor="middle" fontFamily="Arial,sans-serif" fontSize="10" fontWeight="800" fill="#0B1F2E">Control<tspan fill="#4A93D8">Credit</tspan></text>
          <text x="60" y="130" textAnchor="middle" fontFamily="Arial,sans-serif" fontSize={nomShow.length>9?8.5:11} fontWeight="600" fill="#2F6FB5">{nomShow.slice(0,14)}</text>
          <rect x="53" y="46" width="14" height="14" rx="6" fill="#fff"/>
          <circle cx="60" cy="30" r="22" fill="#fff"/>
          <circle cx="52" cy="29" r="2.3" fill="#0B1F2E"/><circle cx="68" cy="29" r="2.3" fill="#0B1F2E"/><path d="M52 38q8 6 16 0" fill="none" stroke="#0B1F2E" strokeWidth="2.2" strokeLinecap="round"/>
          <g className="bv-armL"><path d="M28 74 L8 134" stroke="#fff" strokeWidth="13" strokeLinecap="round"/><circle cx="7" cy="136" r="8" fill="#fff"/></g>
        </svg>
      </div>
      <div style={{position:"absolute",bottom:18,left:0,right:0,textAlign:"center",fontSize:11,color:"#5f7f98"}}>Tocá para entrar</div>
      <style>{`
        .bv-light{position:absolute;left:88px;top:155px;width:60px;height:60px;margin:-30px 0 0 -30px;border-radius:50%;background:radial-gradient(circle,#BFE0FF 0%,#4A93D8 40%,rgba(74,147,216,0) 70%);opacity:0;transform:scale(.4)}
        .bv-hello{position:absolute;left:0;right:0;top:0;text-align:center;color:#EAF3FB;opacity:0}
        .bv-hello b{display:block;font-size:22px;font-weight:700;letter-spacing:-.3px}
        .bv-hello span{font-size:13px;color:#9FB6C4}
        .bv-wall{position:absolute;left:-12px;top:55px;width:200px;height:200px;border-radius:50%;background:#10283d;box-shadow:inset 0 0 0 9px #0a1b2b,inset 0 0 0 11px #1b3f5e}
        .bv-door{position:absolute;left:0;top:67px;width:176px;height:176px;transform-origin:0% 50%}
        .bv-person{position:absolute;left:133px;top:104px;width:120px;height:300px;overflow:visible}
        .bv-armL{transform-origin:28px 74px}.bv-armR{transform-origin:92px 74px}.bv-lever{transform-origin:100px 126px}
        .bv-run .bv-person{animation:bvEnter .5s ease .05s both}
        .bv-run .bv-armL{animation:bvGrab 1.5s ease .5s both}
        .bv-run .bv-lever{animation:bvPull .4s ease .9s both}
        .bv-run .bv-bolt{animation:bvBolt .25s ease 1.25s both}
        .bv-run .bv-door{animation:bvOpen 1s cubic-bezier(.6,0,.25,1) 1.45s both}
        .bv-run .bv-light{animation:bvGlow 1.1s ease 1.5s both}
        .bv-run .bv-armR{animation:bvWave 1s ease 2s both}
        .bv-run .bv-hello{animation:bvHi .5s ease 2s both}
        @keyframes bvEnter{from{opacity:0;transform:translateX(50px)}to{opacity:1;transform:translateX(0)}}
        @keyframes bvGrab{0%{transform:rotate(0)}25%{transform:rotate(62deg)}75%{transform:rotate(62deg)}100%{transform:rotate(0)}}
        @keyframes bvPull{from{transform:rotate(0)}to{transform:rotate(75deg)}}
        @keyframes bvBolt{to{transform:translate(var(--bx),var(--by))}}
        @keyframes bvOpen{0%{transform:rotateY(0)}100%{transform:rotateY(-112deg)}}
        @keyframes bvGlow{0%{opacity:0;transform:scale(.4)}60%{opacity:1}100%{opacity:1;transform:scale(4.2)}}
        @keyframes bvWave{0%{transform:rotate(0)}30%{transform:rotate(-150deg)}50%{transform:rotate(-125deg)}70%{transform:rotate(-155deg)}100%{transform:rotate(-140deg)}}
        @keyframes bvHi{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:translateY(0)}}
      `}</style>
    </div>
  );
};

// ── PDF ENGINE ────────────────────────────────────────────────────────────────
const abrirPDF=(html,nombre)=>{
  const estiloImpresion=`<style>@media print{@page{margin:10mm;size:A4}body{-webkit-print-color-adjust:exact;print-color-adjust:exact;padding-top:20px !important}.cc-toolbar{display:none !important}}</style>`;
  // Barra superior con botones Volver e Imprimir (visible solo en pantalla, se oculta al imprimir)
  const toolbar=`<div class="cc-toolbar" style="position:fixed;top:0;left:0;right:0;background:#0f172a;padding:10px 14px;display:flex;gap:10px;align-items:center;justify-content:space-between;z-index:99999;box-shadow:0 2px 12px rgba(0,0,0,0.3)">
    <button onclick="history.length>1?history.back():window.close()" style="background:#334155;color:#fff;border:none;border-radius:8px;padding:10px 16px;font-size:15px;font-weight:700;cursor:pointer;font-family:Arial,sans-serif">← Volver</button>
    <span class="cc-tit" style="color:#94a3b8;font-size:13px;font-weight:600;font-family:Arial,sans-serif">ControlCredit — PDF</span>
    <span style="display:flex;gap:8px">
      <button id="cc-share" onclick="ccCompartir(this)" style="background:#10b981;color:#fff;border:none;border-radius:8px;padding:10px 14px;font-size:15px;font-weight:700;cursor:pointer;font-family:Arial,sans-serif">📤 Compartir PDF</button>
      <button onclick="ccImprimir()" style="background:#3b82f6;color:#fff;border:none;border-radius:8px;padding:10px 14px;font-size:15px;font-weight:700;cursor:pointer;font-family:Arial,sans-serif">🖨 Imprimir</button>
    </span>
  </div>`;
  const scriptPDF=`<script src="https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.1/html2pdf.bundle.min.js"></script><script>
var CC_NOMBRE=${JSON.stringify(String(nombre||"documento").normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^\w\-]+/g,"_"))};
function ccImprimir(){try{window.print();}catch(e){alert("Este dispositivo no permite imprimir desde acá. Usá 📤 Compartir PDF.");}}
async function ccCompartir(btn){
  var txt=btn.textContent;
  if(typeof html2pdf==="undefined"){alert("No se pudo cargar el generador de PDF. Revisá tu conexión e intentá de nuevo.");return;}
  btn.textContent="Generando…";btn.disabled=true;
  try{
    var orig=document.getElementById("cc-contenido");
    window.scrollTo(0,0);
    var holder=document.createElement("div");
    holder.style.cssText="position:absolute;left:-12000px;top:0;width:740px;background:#fff";
    var el=orig.cloneNode(true);
    el.removeAttribute("id");
    el.style.cssText="width:740px;max-width:740px;margin:0;padding:0;background:#fff;font-family:Arial,sans-serif;font-size:12px;color:#1a1a2e";
    holder.appendChild(el);document.body.appendChild(holder);
    var opt={margin:[8,8,8,8],filename:CC_NOMBRE+".pdf",image:{type:"jpeg",quality:0.95},html2canvas:{scale:2,useCORS:true,windowWidth:740,width:740,scrollX:0,scrollY:0,x:0,y:0},jsPDF:{unit:"mm",format:"a4",orientation:"portrait"},pagebreak:{mode:["css","legacy"],avoid:["tr",".seccion"]}};
    var blob;
    try{blob=await html2pdf().set(opt).from(el).outputPdf("blob");}finally{holder.remove();}
    var file=new File([blob],CC_NOMBRE+".pdf",{type:"application/pdf"});
    if(navigator.canShare&&navigator.canShare({files:[file]})){
      await navigator.share({files:[file],title:CC_NOMBRE});
    }else{
      var a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=CC_NOMBRE+".pdf";document.body.appendChild(a);a.click();a.remove();
    }
  }catch(e){
    if(!(e&&e.name==="AbortError"))alert("No se pudo generar el PDF. Probá de nuevo.");
  }
  btn.textContent=txt;btn.disabled=false;
}
</script>`;
  const fullHtml=`<!DOCTYPE html><html><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">${estiloImpresion}<style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:Arial,sans-serif;font-size:12px;color:#1a1a2e;background:#fff;padding:20px;padding-top:70px}.header{background:linear-gradient(135deg,#1e3a8a,#3b82f6);color:#fff;padding:24px 28px;border-radius:10px;margin-bottom:20px;display:flex;justify-content:space-between;align-items:center}.logo{font-size:26px;font-weight:900;letter-spacing:-1px}.logo span{opacity:0.7}.subtitulo{font-size:11px;opacity:0.8;margin-top:3px}.seccion{margin-bottom:18px;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden}.seccion-titulo{background:#f8fafc;padding:10px 16px;font-weight:700;font-size:11px;color:#475569;text-transform:uppercase;letter-spacing:0.05em;border-bottom:1px solid #e2e8f0}.seccion-body{padding:14px 16px}table{width:100%;border-collapse:collapse}td,th{padding:7px 8px;border-bottom:1px solid #f1f5f9;font-size:10px;text-align:left;white-space:nowrap}th{font-weight:700;color:#64748b;text-transform:uppercase;font-size:9px;letter-spacing:0.02em}tr:last-child td{border-bottom:none}.total-row td{background:#1e3a8a;color:#fff;font-weight:700;border:none;padding:9px 8px}.metrica{display:inline-block;background:#f0f9ff;border:1px solid #bfdbfe;border-radius:8px;padding:10px 16px;margin:4px;min-width:120px;text-align:center}.metrica-label{font-size:9px;color:#64748b;text-transform:uppercase;font-weight:700;margin-bottom:3px}.metrica-valor{font-size:16px;font-weight:900;color:#1e40af}.badge{display:inline-block;padding:2px 8px;border-radius:20px;font-size:9px;font-weight:700;white-space:nowrap}.badge-verde{background:#d1fae5;color:#065f46}.badge-rojo{background:#fee2e2;color:#991b1b}.badge-amarillo{background:#fef3c7;color:#92400e}.footer{text-align:center;margin-top:20px;padding-top:14px;border-top:1px solid #e2e8f0;font-size:10px;color:#94a3b8}@media(max-width:520px){.cc-toolbar span.cc-tit{display:none}}@media screen and (max-width:700px){body{padding:10px !important;padding-top:64px !important}.cc-toolbar{padding:8px 10px !important;gap:6px !important}.cc-toolbar button{padding:9px 10px !important;font-size:13px !important;white-space:nowrap}.header{flex-wrap:wrap;gap:8px;padding:16px 16px !important}.logo{font-size:22px !important}.seccion-body{padding:10px 10px !important}table{table-layout:auto}td,th{white-space:normal !important;word-break:break-word;padding:6px 3px !important;font-size:10px !important}th{font-size:8px !important}table:not(:has(th)) td{display:block;border-bottom:none;padding:3px 0 !important;font-size:12px !important}.metrica{min-width:0 !important;flex:1 1 40%;margin:3px !important;padding:8px 8px !important}.badge{white-space:normal !important}}</style></head><body>${toolbar}<div id="cc-contenido">${html}</div>${scriptPDF}</body></html>`;
  const win=window.open("","_blank");
  if(win){win.document.write(fullHtml);win.document.close();}
};

// PDF de crédito individual
const generatePDF=(credito)=>{
  const fecha=new Date().toLocaleDateString("es-AR");
  const filas=(credito.detalleCuotas||[]).map(d=>{
    const vc=d.valorCuotaEditado||credito.valorCuota||0;
    const saldoCuota=Math.max(0,vc-d.montoPagado);
    const badgeClass=d.estado==="Pagada"?"badge-verde":d.estado==="Parcial"?"badge-amarillo":"badge-rojo";
    const fechaPagoCol=d.fechaPago?`<span style="color:#10b981;font-size:10px">✓ ${d.fechaPago}</span>`:`<span style="color:#94a3b8;font-size:10px">—</span>`;
    return`<tr>
      <td style="font-weight:700">${d.num}</td>
      <td>${fmtFecha(d.fechaVenc)}</td>
      <td>${fechaPagoCol}</td>
      <td>${fmt(vc)}${d.valorCuotaEditado&&d.valorCuotaEditado!==credito.valorCuota?(d.valorCuotaEditado>credito.valorCuota?'<span style="font-size:9px;color:#f59e0b;margin-left:3px">+mora</span>':'<span style="font-size:9px;color:#8b5cf6;margin-left:3px">desc.</span>'):''}</td>
      <td style="color:#10b981;font-weight:600">${fmt(d.montoPagado)}</td>
      <td style="color:#ef4444;font-weight:600">${fmt(saldoCuota)}</td>
      <td><span class="badge ${badgeClass}">${d.estado}</span></td>
    </tr>`;
  }).join("");
  const pct=Math.round((credito.cuotasPagadas/credito.cuotas)*100);
  const esRefi=(credito.historial||[]).some(h=>h.tipo==="refinanciacion");
  const html=`
    <div class="header">
      <div><div class="logo"><svg width="34" height="34" viewBox="0 0 48 48" style="vertical-align:middle;margin-right:10px"><circle cx="24" cy="24" r="20" fill="#93c5fd"/><path d="M24 4a20 20 0 0 0 0 40z" fill="#fff"/><circle cx="24" cy="24" r="8" fill="#1e3a8a"/><circle cx="24" cy="24" r="3" fill="#E3B65B"/></svg>Control<span>Credit</span></div><div class="subtitulo">Sistema de Gestión Financiera</div></div>
      <div style="text-align:right"><div style="font-size:13px;font-weight:700">${esRefi?"Refinanciación":"Estado de Deuda"}</div><div style="font-size:11px;opacity:0.8">Generado: ${fecha}</div></div>
    </div>
    ${esRefi?`<div style="background:#ede9fe;border-left:4px solid #8b5cf6;padding:12px 16px;border-radius:0 8px 8px 0;margin-bottom:18px;font-size:12px;color:#5b21b6"><strong>🔄 Crédito refinanciado.</strong> Este crédito surge de la refinanciación de una deuda anterior con nuevas condiciones acordadas.</div>`:""}
    <div class="seccion">
      <div class="seccion-titulo">Datos del cliente</div>
      <div class="seccion-body">
        <table><tr>
          <td><strong>Cliente:</strong> ${credito.clienteNombre}</td>
          <td><strong>Estado actual:</strong> ${(()=>{
            const hoy=new Date();hoy.setHours(0,0,0,0);
            const det=credito.detalleCuotas||[];
            const vencidas=det.filter(d=>(d.estado==="Pendiente"||d.estado==="Parcial")&&d.fechaVenc&&new Date(d.fechaVenc)<hoy);
            const diasMax=vencidas.length>0?Math.round((hoy-new Date(vencidas[0].fechaVenc))/(1000*60*60*24)):0;
            let estadoReal=credito.estado;
            if(credito.estado!=="Finalizado"){
              if(diasMax>15)estadoReal="Moroso";
              else if(diasMax>3)estadoReal="Atrasado";
              else if(vencidas.length===0&&credito.estado!=="Moroso"&&credito.estado!=="Atrasado")estadoReal="Al día";
            }
            const badgeColor=estadoReal==="Al día"?"badge-verde":estadoReal==="Moroso"?"badge-rojo":"badge-amarillo";
            const diasMsg=diasMax>0?` (${diasMax} día${diasMax!==1?"s":""} de atraso)`:"";
            return`<span class="badge ${badgeColor}">${estadoReal}</span><span style="font-size:10px;color:#64748b">${diasMsg}</span>`;
          })()}</td>
          <td><strong>Frecuencia:</strong> ${credito.frecuencia}</td>
          <td><strong>Fecha otorgamiento:</strong> ${fmtFecha(credito.fechaOtorg)}</td>
        </tr></table>
      </div>
    </div>
    <div class="seccion">
      <div class="seccion-titulo">Resumen financiero</div>
      <div class="seccion-body" style="text-align:center">
        <div class="metrica"><div class="metrica-label">Valor de cuota</div><div class="metrica-valor">${fmt(credito.valorCuota)}</div></div>
        ${credito.entrega>0?`<div class="metrica"><div class="metrica-label" style="color:#10b981">✓ Entrega / Adelanto</div><div class="metrica-valor" style="color:#10b981">${fmt(credito.entrega)}</div></div>`:""}
        <div class="metrica"><div class="metrica-label">Cuotas pagadas</div><div class="metrica-valor">${credito.cuotasPagadas}/${credito.cuotas}</div></div>
        <div class="metrica"><div class="metrica-label">Progreso</div><div class="metrica-valor">${pct}%</div></div>
      </div>
    </div>
    ${filas?`<div class="seccion"><div class="seccion-titulo">Detalle de cuotas</div><div class="seccion-body"><table><tr><th>#</th><th>Vencimiento</th><th>Fecha pago</th><th>Valor</th><th>Pagado</th><th>Saldo</th><th>Estado</th></tr>${filas}</table></div></div>`:""}
    <div style="background:#f0f9ff;border-left:4px solid #3b82f6;padding:12px 16px;font-size:11px;color:#1e40af;border-radius:0 8px 8px 0;margin-bottom:16px">
      ⚠️ Documento informativo. No implica reconocimiento de deuda. Los montos pueden estar sujetos a actualizaciones.
    </div>
    <div class="footer">ControlCredit &copy; ${new Date().getFullYear()} — Documento generado automáticamente — No válido como recibo de pago</div>
  `;
  abrirPDF(html,`Credito_${credito.clienteNombre.replace(/ /g,"_")}`);
};

// PDF de reporte mensual
const generateReporteMensual=(creditos,clientes,productos,mes,anio,ventasContado=[])=>{
  const fecha=new Date().toLocaleDateString("es-AR");
  const nombreMes=["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"][mes-1];
  const fechaDesde=`${anio}-${String(mes).padStart(2,"0")}-01`;
  const fechaHasta=`${anio}-${String(mes).padStart(2,"0")}-${new Date(anio,mes,0).getDate()}`;
  const ultimoDia=new Date(anio,mes,0).getDate();

  // ── FILTRAR POR MES ──
  const creditosMes=creditos.filter(c=>c.fechaOtorg>=fechaDesde&&c.fechaOtorg<=fechaHasta);
  const productosMes=productos.filter(p=>p.fechaOtorg&&p.fechaOtorg>=fechaDesde&&p.fechaOtorg<=fechaHasta);
  const ventasContadoMes=ventasContado.filter(v=>v.fecha&&v.fecha>=fechaDesde&&v.fecha<=fechaHasta);

  // Cobros recibidos en el mes (cuotas pagadas ese mes)
  const pagosCreditosMes=creditos.flatMap(c=>(c.historial||[]).filter(h=>
    (h.tipo==="pago_cuota"||h.tipo==="pago_completo")&&h.fecha&&(()=>{
      const p=h.fecha.split("/");if(p.length<3)return false;
      const fh=`${p[2]}-${p[1].padStart(2,"0")}-${p[0].padStart(2,"0")}`;
      return fh>=fechaDesde&&fh<=fechaHasta;
    })()
  ));
  const cobradoCreditosMes=pagosCreditosMes.reduce((s,h)=>s+(h.monto||0),0);
  const cobradoVentasContadoMes=ventasContadoMes.reduce((s,v)=>s+v.precio_venta,0);
  const totalCobradoMes=cobradoCreditosMes+cobradoVentasContadoMes;

  // ── MÉTRICAS GENERALES (estado actual) ──
  const creditosActivos=creditos.filter(c=>c.estado!=="Finalizado");
  const productosActivos=productos.filter(p=>p.estado!=="Finalizado");
  const totalEnLaCalle=creditosActivos.reduce((s,c)=>s+(c.monto-c.monto*(c.cuotasPagadas/c.cuotas)),0)
    +productosActivos.reduce((s,p)=>s+(p.inversion-(p.inversion*(p.cuotasPagadas/p.cuotas))),0);
  const totalPorCobrar=creditosActivos.reduce((s,c)=>s+c.saldoPendiente,0)
    +productosActivos.reduce((s,p)=>s+(p.saldoPendiente||0),0);
  const totalInvertido=creditos.reduce((s,c)=>s+c.monto,0)+productos.reduce((s,p)=>s+p.inversion,0);
  const gananciaEsperada=creditos.reduce((s,c)=>s+c.ganancia,0)+productos.reduce((s,p)=>s+p.ganancia,0);
  const gananciaRealizada=creditos.reduce((s,c)=>s+(c.ganancia/c.cuotas)*c.cuotasPagadas,0)
    +productos.reduce((s,p)=>s+(p.ganancia/p.cuotas)*p.cuotasPagadas,0)
    +ventasContado.reduce((s,v)=>s+v.ganancia,0);
  const moraTotal=creditos.filter(c=>c.estado==="Moroso"||c.estado==="Atrasado").reduce((s,c)=>s+c.saldoPendiente,0);
  const rendimiento=totalInvertido>0?((gananciaEsperada/totalInvertido)*100).toFixed(1):0;
  const morosos=clientes.filter(c=>c.estado==="Moroso");

  // ── MÉTRICAS DEL MES ──
  const capitalMes=creditosMes.reduce((s,c)=>s+c.monto,0);
  const inversionProdMes=productosMes.reduce((s,p)=>s+p.inversion,0);
  const gananciaMes=creditosMes.reduce((s,c)=>s+c.ganancia,0)+productosMes.reduce((s,p)=>s+p.ganancia,0)+ventasContadoMes.reduce((s,v)=>s+v.ganancia,0);

  // ── FILAS ──
  const filasCredMes=creditosMes.map(c=>`<tr>
    <td>${c.clienteNombre}</td><td>${fmt(c.monto)}</td><td>${fmt(c.totalCobrar)}</td>
    <td style="color:#10b981;font-weight:700">${fmt(c.ganancia)}</td><td>${c.frecuencia}</td>
    <td><span class="badge ${c.estado==="Al día"?"badge-verde":c.estado==="Moroso"?"badge-rojo":"badge-amarillo"}">${c.estado}</span></td>
  </tr>`).join("");

  const filasProdMes=productosMes.map(p=>`<tr>
    <td>${p.clienteNombre}</td><td>${p.producto}</td><td>${fmt(p.inversion)}</td>
    <td>${fmt(p.precioFinanciado)}</td><td style="color:#10b981;font-weight:700">${fmt(p.ganancia)}</td>
    <td>${p.frecuencia}</td><td><span class="badge badge-verde">${p.estado}</span></td>
  </tr>`).join("");

  const filasVentasMes=ventasContadoMes.map(v=>`<tr>
    <td>${v.producto}</td><td>${v.cliente_nombre||"—"}</td><td>${fmt(v.costo)}</td>
    <td>${fmt(v.precio_venta)}</td><td style="color:#10b981;font-weight:700">${fmt(v.ganancia)}</td>
    <td>${fmtFecha(v.fecha)}</td>
  </tr>`).join("");

  const filasMorosos=morosos.map(m=>{
    const deuda=creditos.filter(c=>c.clienteId===m.id&&c.estado!=="Finalizado").reduce((s,c)=>s+c.saldoPendiente,0);
    return`<tr><td>${m.nombre} ${m.apellido}</td><td>${m.tel||"—"}</td><td style="color:#ef4444;font-weight:700">${fmt(deuda)}</td></tr>`;
  }).join("");

  const html=`
    <div class="header">
      <div><div class="logo"><svg width="34" height="34" viewBox="0 0 48 48" style="vertical-align:middle;margin-right:10px"><circle cx="24" cy="24" r="20" fill="#93c5fd"/><path d="M24 4a20 20 0 0 0 0 40z" fill="#fff"/><circle cx="24" cy="24" r="8" fill="#1e3a8a"/><circle cx="24" cy="24" r="3" fill="#E3B65B"/></svg>Control<span>Credit</span></div><div class="subtitulo">Reporte Mensual — ${nombreMes} ${anio}</div></div>
      <div style="text-align:right"><div style="font-size:13px;font-weight:700">Período del mes</div><div style="font-size:11px;opacity:0.8">01/${String(mes).padStart(2,"0")}/${anio} al ${ultimoDia}/${String(mes).padStart(2,"0")}/${anio}</div><div style="font-size:10px;opacity:0.7;margin-top:4px">Generado: ${fecha}</div></div>
    </div>

    <div class="seccion">
      <div class="seccion-titulo">📊 Estado general del negocio</div>
      <div class="seccion-body" style="text-align:center">
        <div class="metrica"><div class="metrica-label">Plata en la calle</div><div class="metrica-valor">${fmt(totalEnLaCalle)}</div></div>
        <div class="metrica"><div class="metrica-label">Por cobrar total</div><div class="metrica-valor">${fmt(totalPorCobrar)}</div></div>
        <div class="metrica"><div class="metrica-label">Total invertido</div><div class="metrica-valor">${fmt(totalInvertido)}</div></div>
        <div class="metrica"><div class="metrica-label">Ganancia esperada</div><div class="metrica-valor" style="color:#8b5cf6">${fmt(gananciaEsperada)}</div></div>
        <div class="metrica"><div class="metrica-label">Ganancia realizada</div><div class="metrica-valor" style="color:#10b981">${fmt(gananciaRealizada)}</div></div>
        <div class="metrica"><div class="metrica-label">Rendimiento</div><div class="metrica-valor" style="color:#8b5cf6">${rendimiento}%</div></div>
        <div class="metrica"><div class="metrica-label">Mora total</div><div class="metrica-valor" style="color:#ef4444">${fmt(moraTotal)}</div></div>
        <div class="metrica"><div class="metrica-label">Clientes totales</div><div class="metrica-valor">${clientes.length}</div></div>
      </div>
    </div>

    <div class="seccion">
      <div class="seccion-titulo">📅 Actividad de ${nombreMes} ${anio}</div>
      <div class="seccion-body" style="text-align:center">
        <div class="metrica"><div class="metrica-label">Créditos otorgados</div><div class="metrica-valor">${creditosMes.length}</div></div>
        <div class="metrica"><div class="metrica-label">Capital prestado</div><div class="metrica-valor">${fmt(capitalMes)}</div></div>
        <div class="metrica"><div class="metrica-label">Ventas financiadas</div><div class="metrica-valor">${productosMes.length}</div></div>
        <div class="metrica"><div class="metrica-label">Inversión en productos</div><div class="metrica-valor">${fmt(inversionProdMes)}</div></div>
        <div class="metrica"><div class="metrica-label">Ventas de contado</div><div class="metrica-valor">${ventasContadoMes.length}</div></div>
        <div class="metrica"><div class="metrica-label">Cobrado en el mes</div><div class="metrica-valor" style="color:#10b981">${fmt(totalCobradoMes)}</div></div>
        <div class="metrica"><div class="metrica-label">Ganancia del mes</div><div class="metrica-valor" style="color:#10b981">${fmt(gananciaMes)}</div></div>
        <div class="metrica"><div class="metrica-label">Morosos</div><div class="metrica-valor" style="color:#ef4444">${morosos.length}</div></div>
      </div>
    </div>

    ${creditosMes.length>0?`<div class="seccion"><div class="seccion-titulo">💳 Créditos otorgados en ${nombreMes} ${anio} (${creditosMes.length})</div><div class="seccion-body"><table><tr><th>Cliente</th><th>Capital</th><th>Total cobrar</th><th>Ganancia</th><th>Frecuencia</th><th>Estado</th></tr>${filasCredMes}</table></div></div>`:""}

    ${productosMes.length>0?`<div class="seccion"><div class="seccion-titulo">🛒 Ventas financiadas en ${nombreMes} ${anio} (${productosMes.length})</div><div class="seccion-body"><table><tr><th>Cliente</th><th>Producto</th><th>Inversión</th><th>Financiado</th><th>Ganancia</th><th>Frecuencia</th><th>Estado</th></tr>${filasProdMes}</table></div></div>`:""}

    ${ventasContadoMes.length>0?`<div class="seccion"><div class="seccion-titulo">💵 Ventas de contado en ${nombreMes} ${anio} (${ventasContadoMes.length})</div><div class="seccion-body"><table><tr><th>Producto</th><th>Cliente</th><th>Costo</th><th>Precio venta</th><th>Ganancia</th><th>Fecha</th></tr>${filasVentasMes}</table></div></div>`:""}

    ${morosos.length>0?`<div class="seccion"><div class="seccion-titulo">⚠️ Clientes morosos al cierre del mes (${morosos.length})</div><div class="seccion-body"><table><tr><th>Cliente</th><th>Teléfono</th><th>Deuda total</th></tr>${filasMorosos}</table></div></div>`:""}

    <div style="background:#f0f9ff;border-left:4px solid #3b82f6;padding:12px 16px;font-size:11px;color:#1e40af;border-radius:0 8px 8px 0;margin-bottom:16px">
      Reporte generado automáticamente por ControlCredit. Documento confidencial — uso interno.
    </div>
    <div class="footer">ControlCredit &copy; ${new Date().getFullYear()} — Reporte ${nombreMes} ${anio} — Confidencial</div>
  `;
  abrirPDF(html,`Reporte_${nombreMes}_${anio}`);
};

// PDF de perfil de cliente
const generatePDFCliente=(cliente,creditos,productos)=>{
  const fecha=new Date().toLocaleDateString("es-AR");
  const credC=creditos.filter(c=>c.clienteId===cliente.id);
  const prodC=productos.filter(p=>p.clienteId===cliente.id);
  const deudaTotal=credC.filter(c=>c.estado!=="Finalizado").reduce((s,c)=>s+c.saldoPendiente,0);
  const totalPrestado=credC.reduce((s,c)=>s+c.monto,0);
  const totalCobrado=credC.reduce((s,c)=>s+c.saldoCobrado,0);
  const gananciaReal=credC.reduce((s,c)=>s+(c.ganancia/c.cuotas)*c.cuotasPagadas,0);

  const filasCreditos=credC.map(c=>{
    const pct=Math.round((c.cuotasPagadas/c.cuotas)*100);
    const badgeClass=c.estado==="Al día"?"badge-verde":c.estado==="Moroso"?"badge-rojo":"badge-amarillo";
    return`<tr>
      <td>${fmtFecha(c.fechaOtorg)}</td>
      <td>${fmt(c.monto)}</td>
      <td>${fmt(c.valorCuota)}</td>
      <td>${c.cuotasPagadas}/${c.cuotas} (${pct}%)</td>
      <td style="color:#10b981;font-weight:700">${fmt(c.saldoCobrado)}</td>
      <td style="color:#ef4444;font-weight:700">${fmt(c.saldoPendiente)}</td>
      <td>${c.frecuencia}</td>
      <td><span class="badge ${badgeClass}">${c.estado}</span></td>
    </tr>`;
  }).join("");

  const filasCuotasPorCredito=credC.map(c=>{
    const det=c.detalleCuotas||[];
    if(det.length===0)return"";
    const filasDetalle=det.map(d=>{
      const vc=d.valorCuotaEditado||c.valorCuota;
      const saldo=Math.max(0,vc-d.montoPagado);
      const badgeClass=d.estado==="Pagada"?"badge-verde":d.estado==="Parcial"?"badge-amarillo":"badge-rojo";
      return`<tr><td>${d.num}</td><td>${fmtFecha(d.fechaVenc)}</td><td>${fmt(vc)}${d.valorCuotaEditado&&d.valorCuotaEditado!==c.valorCuota?(d.valorCuotaEditado>c.valorCuota?' <span class="badge badge-amarillo">+mora</span>':' <span class="badge" style="background:#ede9fe;color:#8b5cf6">desc.</span>'):''}</td><td style="color:#10b981">${fmt(d.montoPagado)}</td><td style="color:#ef4444">${fmt(saldo)}</td><td><span class="badge ${badgeClass}">${d.estado}</span></td></tr>`;
    }).join("");
    return`<div class="seccion" style="margin-bottom:12px">
      <div class="seccion-titulo">Crédito otorgado ${fmtFecha(c.fechaOtorg)} — ${c.frecuencia} — ${c.estado}</div>
      <div class="seccion-body">
        <table><tr><th>#</th><th>Vencimiento</th><th>Valor cuota</th><th>Pagado</th><th>Saldo</th><th>Estado</th></tr>${filasDetalle}</table>
      </div>
    </div>`;
  }).join("");

  const filasProd=prodC.map(p=>{
    const pct=Math.round((p.cuotasPagadas/p.cuotas)*100);
    return`<tr><td>${p.producto}</td><td>${fmt(p.inversion)}</td><td>${fmt(p.precioFinanciado)}</td><td>${p.cuotasPagadas}/${p.cuotas} (${pct}%)</td><td style="color:#10b981;font-weight:700">${fmt(p.ganancia)}</td><td>${p.frecuencia}</td><td><span class="badge ${p.estado==="Activo"?"badge-verde":"badge-rojo"}">${p.estado}</span></td></tr>`;
  }).join("");

  const scoreColor=cliente.score>70?"#10b981":cliente.score>40?"#f59e0b":"#ef4444";
  const estadoBadge=cliente.estado==="Al día"||cliente.estado==="Premium"?"badge-verde":cliente.estado==="Moroso"?"badge-rojo":"badge-amarillo";

  const html=`
    <div class="header">
      <div><div class="logo"><svg width="34" height="34" viewBox="0 0 48 48" style="vertical-align:middle;margin-right:10px"><circle cx="24" cy="24" r="20" fill="#93c5fd"/><path d="M24 4a20 20 0 0 0 0 40z" fill="#fff"/><circle cx="24" cy="24" r="8" fill="#1e3a8a"/><circle cx="24" cy="24" r="3" fill="#E3B65B"/></svg>Control<span>Credit</span></div><div class="subtitulo">Resumen de Cliente</div></div>
      <div style="text-align:right"><div style="font-size:13px;font-weight:700">${cliente.nombre} ${cliente.apellido}</div><div style="font-size:11px;opacity:0.8">Generado: ${fecha}</div></div>
    </div>

    <div class="seccion">
      <div class="seccion-titulo">📋 Datos personales</div>
      <div class="seccion-body">
        <table>
          <tr><td><strong>Nombre:</strong> ${cliente.nombre} ${cliente.apellido}</td><td><strong>DNI:</strong> ${cliente.dni||"—"}</td><td><strong>Estado:</strong> <span class="badge ${estadoBadge}">${cliente.estado}</span></td><td><strong>Score:</strong> <span style="color:${scoreColor};font-weight:700">${cliente.score||75}/100</span></td></tr>
          <tr><td><strong>Email:</strong> ${cliente.email||"—"}</td><td><strong>Teléfono:</strong> ${cliente.tel||"—"}</td><td><strong>Ciudad:</strong> ${cliente.ciudad||"—"}</td><td><strong>Provincia:</strong> ${cliente.provincia||"—"}</td></tr>
          <tr><td><strong>Ocupación:</strong> ${cliente.ocupacion||"—"}</td><td><strong>Empresa:</strong> ${cliente.empresa||"—"}</td><td><strong>Sueldo aprox.:</strong> ${cliente.sueldo?fmt(cliente.sueldo):"—"}</td><td><strong>Estado civil:</strong> ${cliente.estadoCivil||"—"}</td></tr>
          ${cliente.notas?`<tr><td colspan="4"><strong>Notas:</strong> ${cliente.notas}</td></tr>`:""}
        </table>
      </div>
    </div>

    <div class="seccion">
      <div class="seccion-titulo">💰 Resumen financiero del cliente</div>
      <div class="seccion-body" style="text-align:center">
        <div class="metrica"><div class="metrica-label">Total prestado</div><div class="metrica-valor">${fmt(totalPrestado)}</div></div>
        <div class="metrica"><div class="metrica-label">Ya cobrado</div><div class="metrica-valor" style="color:#10b981">${fmt(totalCobrado)}</div></div>
        <div class="metrica"><div class="metrica-label">Deuda activa</div><div class="metrica-valor" style="color:#ef4444">${fmt(deudaTotal)}</div></div>
        <div class="metrica"><div class="metrica-label">Ganancia generada</div><div class="metrica-valor" style="color:#8b5cf6">${fmt(gananciaReal)}</div></div>
        <div class="metrica"><div class="metrica-label">Créditos totales</div><div class="metrica-valor">${credC.length}</div></div>
        <div class="metrica"><div class="metrica-label">Ventas financiadas</div><div class="metrica-valor">${prodC.length}</div></div>
      </div>
    </div>

    ${credC.length>0?`<div class="seccion">
      <div class="seccion-titulo">💳 Historial de créditos (${credC.length})</div>
      <div class="seccion-body">
        <table><tr><th>Fecha</th><th>Capital</th><th>Cuota</th><th>Progreso</th><th>Cobrado</th><th>Pendiente</th><th>Frecuencia</th><th>Estado</th></tr>${filasCreditos}</table>
      </div>
    </div>`:""}

    ${filasCuotasPorCredito?`<div style="margin-bottom:4px"><strong style="font-size:12px;color:#475569;text-transform:uppercase;letter-spacing:0.05em">Detalle de cuotas por crédito</strong></div>${filasCuotasPorCredito}`:""}

    ${prodC.length>0?`<div class="seccion">
      <div class="seccion-titulo">🛒 Ventas financiadas (${prodC.length})</div>
      <div class="seccion-body">
        <table><tr><th>Producto</th><th>Inversión</th><th>Financiado</th><th>Cuotas</th><th>Ganancia</th><th>Frecuencia</th><th>Estado</th></tr>${filasProd}</table>
      </div>
    </div>`:""}

    <div style="background:#f0f9ff;border-left:4px solid #3b82f6;padding:12px 16px;font-size:11px;color:#1e40af;border-radius:0 8px 8px 0;margin-bottom:16px">
      Documento generado automáticamente por ControlCredit. Información confidencial — uso interno.
    </div>
    <div class="footer">ControlCredit &copy; ${new Date().getFullYear()} — ${fecha} — Documento confidencial</div>
  `;
  abrirPDF(html,`Cliente_${cliente.nombre}_${cliente.apellido}`);
};

// ── SUBIR ARCHIVOS A SUPABASE STORAGE ────────────────────────────────────────
const subirArchivo=async(file,carpeta)=>{
  const ext=file.name.split('.').pop();
  const nombre=`${carpeta}/${Date.now()}_${Math.random().toString(36).slice(2)}.${ext}`;
  const {data,error}=await sb.storage.from('documentos').upload(nombre,file,{cacheControl:'3600',upsert:false});
  if(error)throw error;
  const {data:urlData}=sb.storage.from('documentos').getPublicUrl(nombre);
  // Si el bucket es privado usamos signed URL
  const {data:signed}=await sb.storage.from('documentos').createSignedUrl(nombre,60*60*24*365);
  return signed?.signedUrl||urlData?.publicUrl||nombre;
};

// Componente de subida de foto/documento
const UploadBtn=({label,url,onUpload,accept,t,color=CELESTE})=>{
  const [loading,setLoading]=useState(false);
  const ref=React.useRef();
  const handleFile=async(e)=>{
    const file=e.target.files[0];
    if(!file)return;
    setLoading(true);
    try{
      const fileUrl=await subirArchivo(file,'documentos');
      onUpload(fileUrl);
    }catch(err){
      alert('Error al subir archivo: '+err.message);
    }
    setLoading(false);
    e.target.value='';
  };
  return(
    <div style={{display:"flex",flexDirection:"column",gap:6}}>
      <button onClick={()=>ref.current.click()} disabled={loading}
        style={{display:"flex",alignItems:"center",gap:6,background:`${color}15`,border:`1px solid ${color}40`,borderRadius:8,padding:"7px 12px",cursor:"pointer",color,fontSize:12,fontWeight:600,whiteSpace:"nowrap"}}>
        {loading?'⏳ Subiendo...':`📎 ${label}`}
      </button>
      <input ref={ref} type="file" accept={accept||"image/*,.pdf"} onChange={handleFile} style={{display:"none"}}/>
      {url&&(
        <a href={url} target="_blank" rel="noopener noreferrer"
          style={{fontSize:11,color,textDecoration:"none",display:"flex",alignItems:"center",gap:4,background:`${color}10`,padding:"4px 8px",borderRadius:6,border:`1px solid ${color}20`}}>
          👁 Ver documento
        </a>
      )}
    </div>
  );
};
const exportarExcelCreditos=(creditos,clients)=>{
  const activos=creditos.filter(c=>c.estado!=="Finalizado");
  let csv="CLIENTE,DNI,TELÉFONO,ESTADO,CAPITAL,TOTAL A COBRAR,YA COBRADO,SALDO PENDIENTE,CUOTAS,CUOTAS PAGADAS,CUOTAS RESTANTES,VALOR CUOTA,FRECUENCIA,PRÓX. VENCIMIENTO,OBSERVACIONES\n";
  activos.forEach(c=>{
    const cliente=clients.find(cl=>cl.id===c.clienteId);
    const restantes=c.cuotas-c.cuotasPagadas;
    csv+=`"${c.clienteNombre}","${cliente?.dni||""}","${cliente?.tel||""}","${c.estado}","${c.monto}","${c.totalCobrar}","${c.saldoCobrado}","${c.saldoPendiente}","${c.cuotas}","${c.cuotasPagadas}","${restantes}","${c.valorCuota}","${c.frecuencia}","${fmtFecha(c.proximoPago)}","${c.comentarios||""}"\n`;
    if(c.detalleCuotas?.length>0){
      csv+=`"  Cuota #","Vencimiento","Valor","Pagado","Saldo","Estado",,,,,,,,\n`;
      c.detalleCuotas.forEach(d=>{
        const vc=d.valorCuotaEditado||c.valorCuota;
        csv+=`"  ${d.num}","${fmtFecha(d.fechaVenc)}","${vc}","${d.montoPagado}","${Math.max(0,vc-d.montoPagado)}","${d.estado}",,,,,,,,\n`;
      });
      csv+=`"","","","","","","","","","","","","","",""\n`;
    }
  });
  const blob=new Blob(["\uFEFF"+csv],{type:"text/csv;charset=utf-8"});
  const url=URL.createObjectURL(blob);
  const a=document.createElement("a");
  a.href=url;a.download=`ControlCredit_Creditos_${new Date().toLocaleDateString("es-AR").replace(/\//g,"-")}.csv`;
  document.body.appendChild(a);a.click();document.body.removeChild(a);
  setTimeout(()=>URL.revokeObjectURL(url),2000);
};

const exportarExcelProductos=(productos,ventasContado=[])=>{
  const activos=productos.filter(p=>p.estado!=="Finalizado");
  let csv="TIPO,CLIENTE,PRODUCTO,INVERSIÓN,PRECIO,GANANCIA,CUOTAS,CUOTAS PAGADAS,CUOTAS RESTANTES,VALOR CUOTA,SALDO PENDIENTE,FRECUENCIA,ESTADO\n";
  activos.forEach(p=>{
    const vc=p.valorCuota||Math.round(p.precioFinanciado/p.cuotas);
    const restantes=p.cuotas-p.cuotasPagadas;
    csv+=`"Financiado","${p.clienteNombre}","${p.producto}","${p.inversion}","${p.precioFinanciado}","${p.ganancia}","${p.cuotas}","${p.cuotasPagadas}","${restantes}","${vc}","${restantes*vc}","${p.frecuencia}","${p.estado}"\n`;
  });
  if(ventasContado.length>0){
    csv+=`\nTIPO,CLIENTE,PRODUCTO,COSTO,PRECIO VENTA,GANANCIA,FECHA,,,,,,\n`;
    ventasContado.forEach(v=>{
      csv+=`"Contado","${v.cliente_nombre||"—"}","${v.producto}","${v.costo}","${v.precio_venta}","${v.ganancia}","${fmtFecha(v.fecha)}",,,,,,\n`;
    });
  }
  const blob=new Blob(["\uFEFF"+csv],{type:"text/csv;charset=utf-8"});
  const url=URL.createObjectURL(blob);
  const a=document.createElement("a");
  a.href=url;a.download=`ControlCredit_Productos_${new Date().toLocaleDateString("es-AR").replace(/\//g,"-")}.csv`;
  document.body.appendChild(a);a.click();document.body.removeChild(a);
  setTimeout(()=>URL.revokeObjectURL(url),2000);
};

// ── BACKUP COMPLETO POR EMAIL ─────────────────────────────────────────────────
const backupPorEmail=(creditos,clientes,productos,ventasContado,emailDestino)=>{
  const fecha=new Date().toLocaleDateString("es-AR");
  const activos=creditos.filter(c=>c.estado!=="Finalizado");
  const prodActivos=productos.filter(p=>p.estado!=="Finalizado");
  const morosos=clientes.filter(c=>c.estado==="Moroso");

  const wb=XLSX.utils.book_new();

  // ── HOJA 1: CRÉDITOS ACTIVOS ──
  const filasCreditos=[
    ["CLIENTE","DNI","TELÉFONO","DIRECCIÓN","ESTADO","FECHA CRÉDITO","CAPITAL","TOTAL A COBRAR","CUOTAS TOTALES","CUOTAS PAGADAS","CUOTAS RESTANTES","VALOR CUOTA","SALDO COBRADO","SALDO PENDIENTE","FRECUENCIA","PRÓX. VENCIMIENTO"],
    ...activos.map(c=>{
      const cl=clientes.find(x=>x.id===c.clienteId);
      return[c.clienteNombre,cl?.dni||"",cl?.tel||"",cl?.direccion||"",c.estado,fmtFecha(c.fechaOtorg),c.monto,c.totalCobrar,c.cuotas,c.cuotasPagadas,c.cuotas-c.cuotasPagadas,c.valorCuota,c.saldoCobrado,c.saldoPendiente,c.frecuencia,fmtFecha(c.proximoPago)];
    })
  ];
  const ws1=XLSX.utils.aoa_to_sheet(filasCreditos);
  ws1["!cols"]=[{wch:25},{wch:12},{wch:14},{wch:30},{wch:12},{wch:14},{wch:12},{wch:14},{wch:8},{wch:8},{wch:8},{wch:12},{wch:12},{wch:14},{wch:12},{wch:14}];
  XLSX.utils.book_append_sheet(wb,ws1,"Créditos activos");

  // ── HOJA 2: DETALLE CUOTAS ──
  const filasCuotas=[["CLIENTE","CUOTA #","VENCIMIENTO","FECHA PAGO","VALOR","PAGADO","SALDO","ESTADO"]];
  activos.forEach(c=>{
    (c.detalleCuotas||[]).forEach(d=>{
      const vc=d.valorCuotaEditado||c.valorCuota;
      filasCuotas.push([c.clienteNombre,d.num,fmtFecha(d.fechaVenc),d.fechaPago||"—",vc,d.montoPagado,Math.max(0,vc-d.montoPagado),d.estado]);
    });
  });
  const ws2=XLSX.utils.aoa_to_sheet(filasCuotas);
  ws2["!cols"]=[{wch:25},{wch:8},{wch:14},{wch:14},{wch:12},{wch:12},{wch:12},{wch:12}];
  XLSX.utils.book_append_sheet(wb,ws2,"Detalle cuotas");

  // ── HOJA 3: VENTAS FINANCIADAS ──
  if(prodActivos.length>0){
    const filasVentas=[["CLIENTE","PRODUCTO","INVERSIÓN","PRECIO FINANCIADO","GANANCIA","CUOTAS TOTALES","CUOTAS PAGADAS","CUOTAS RESTANTES","VALOR CUOTA","SALDO PENDIENTE","FRECUENCIA","ESTADO","FECHA"],
      ...prodActivos.map(p=>{
        const vc=p.valorCuota||Math.round(p.precioFinanciado/p.cuotas);
        return[p.clienteNombre,p.producto,p.inversion,p.precioFinanciado,p.ganancia,p.cuotas,p.cuotasPagadas,p.cuotas-p.cuotasPagadas,vc,p.saldoPendiente||((p.cuotas-p.cuotasPagadas)*vc),p.frecuencia,p.estado,fmtFecha(p.fechaOtorg)];
      })
    ];
    const ws3=XLSX.utils.aoa_to_sheet(filasVentas);
    ws3["!cols"]=[{wch:25},{wch:20},{wch:12},{wch:16},{wch:12},{wch:8},{wch:8},{wch:8},{wch:12},{wch:14},{wch:12},{wch:12},{wch:14}];
    XLSX.utils.book_append_sheet(wb,ws3,"Ventas financiadas");
  }

  // ── HOJA 4: VENTAS CONTADO ──
  if(ventasContado.length>0){
    const filasContado=[["PRODUCTO","CLIENTE","COSTO","PRECIO VENTA","GANANCIA","FECHA"],
      ...ventasContado.map(v=>[v.producto,v.cliente_nombre||"—",v.costo,v.precio_venta,v.ganancia,fmtFecha(v.fecha)])
    ];
    const ws4=XLSX.utils.aoa_to_sheet(filasContado);
    ws4["!cols"]=[{wch:25},{wch:25},{wch:12},{wch:14},{wch:12},{wch:14}];
    XLSX.utils.book_append_sheet(wb,ws4,"Ventas contado");
  }

  // ── HOJA 5: CLIENTES MOROSOS ──
  if(morosos.length>0){
    const filasMorosos=[["NOMBRE","DNI","TELÉFONO","DIRECCIÓN","DEUDA TOTAL"],
      ...morosos.map(m=>{
        const deuda=creditos.filter(c=>c.clienteId===m.id&&c.estado!=="Finalizado").reduce((s,c)=>s+c.saldoPendiente,0);
        return[`${m.nombre} ${m.apellido}`,m.dni||"",m.tel||"",m.direccion||"",deuda];
      })
    ];
    const ws5=XLSX.utils.aoa_to_sheet(filasMorosos);
    ws5["!cols"]=[{wch:25},{wch:12},{wch:14},{wch:30},{wch:14}];
    XLSX.utils.book_append_sheet(wb,ws5,"Morosos");
  }

  // ── HOJA 6: RESUMEN ── (mismo cálculo que el Dashboard: créditos + ventas financiadas)
  const totalPendienteCred=activos.reduce((s,c)=>s+c.saldoPendiente,0);
  const totalPendienteProd=prodActivos.reduce((s,p)=>s+(p.saldoPendiente||0),0);
  const totalPendiente=totalPendienteCred+totalPendienteProd;
  // Ganancia realizada = de créditos + de ventas financiadas
  const gananciaRealCred=creditos.reduce((s,c)=>s+(c.ganancia/c.cuotas)*c.cuotasPagadas,0);
  const gananciaRealProd=productos.reduce((s,p)=>s+((p.ganancia||0)/(p.cuotas||1))*(p.cuotasPagadas||0),0);
  const gananciaReal=gananciaRealCred+gananciaRealProd;
  const wsResumen=XLSX.utils.aoa_to_sheet([
    ["RESUMEN CONTROLCREDIT",`Backup ${fecha}`],
    [""],
    ["MÉTRICA","VALOR"],
    ["Créditos activos",activos.length],
    ["Clientes morosos",morosos.length],
    ["Saldo total pendiente (créditos + ventas)",totalPendiente],
    ["  · Solo créditos",totalPendienteCred],
    ["  · Solo ventas financiadas",totalPendienteProd],
    ["Ganancia realizada",gananciaReal],
    ["Ventas financiadas activas",prodActivos.length],
    ["Ventas de contado",ventasContado.length],
  ]);
  wsResumen["!cols"]=[{wch:38},{wch:20}];
  XLSX.utils.book_append_sheet(wb,wsResumen,"Resumen");

  // Descargar el Excel
  const nombreArchivo=`ControlCredit_Backup_${fecha.replace(/\//g,"-")}.xlsx`;
  XLSX.writeFile(wb,nombreArchivo);

  // Abrir Gmail
  const asunto=encodeURIComponent(`ControlCredit — Backup ${fecha}`);
  const cuerpo=encodeURIComponent(`Backup ControlCredit — ${fecha}\n\nCréditos activos: ${activos.length}\nMorosos: ${morosos.length}\nSaldo pendiente: ${fmt(totalPendiente)}\nGanancia realizada: ${fmt(gananciaReal)}\n\nAdjuntá el archivo ${nombreArchivo} descargado.\n\n— ControlCredit`);
  setTimeout(()=>window.open(`https://mail.google.com/mail/?view=cm&to=${encodeURIComponent(emailDestino)}&su=${asunto}&body=${cuerpo}`,"_blank"),1000);
};

// ── BUSCADOR DE CLIENTE ───────────────────────────────────────────────────────
const ClienteBuscador=({clients,onSelect,t})=>{
  const [busq,setBusq]=useState("");
  const [seleccionado,setSeleccionado]=useState(null);
  const filtrados=busq.length>=2?clients.filter(c=>{
    const q=busq.toLowerCase();
    return c.nombre.toLowerCase().includes(q)||c.apellido.toLowerCase().includes(q)||(c.dni||"").includes(q);
  }).slice(0,8):[];
  const elegir=(c)=>{setSeleccionado(c);setBusq(`${c.nombre} ${c.apellido}`);onSelect(c);};
  return(
    <div style={{marginBottom:14,position:"relative"}}>
      <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:4,textTransform:"uppercase",letterSpacing:"0.05em"}}>Buscar cliente *</label>
      <div style={{position:"relative"}}>
        <input value={busq} onChange={e=>{setBusq(e.target.value);setSeleccionado(null);onSelect(null);}}
          placeholder="Escribí nombre o DNI..."
          style={{width:"100%",padding:"9px 14px 9px 38px",borderRadius:8,border:`1px solid ${seleccionado?t.accent2:t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
        <span style={{position:"absolute",left:12,top:"50%",transform:"translateY(-50%)",color:t.sub}}>🔍</span>
        {seleccionado&&<span style={{position:"absolute",right:10,top:"50%",transform:"translateY(-50%)",color:t.accent2,fontSize:16}}>✓</span>}
      </div>
      {filtrados.length>0&&!seleccionado&&(
        <div style={{position:"absolute",top:"100%",left:0,right:0,background:t.card,border:`1px solid ${t.border}`,borderRadius:8,boxShadow:"0 8px 24px rgba(0,0,0,0.2)",zIndex:100,maxHeight:220,overflowY:"auto"}}>
          {filtrados.map(c=>(
            <div key={c.id} onClick={()=>elegir(c)}
              style={{padding:"10px 14px",cursor:"pointer",borderBottom:`1px solid ${t.border}`,display:"flex",justifyContent:"space-between",alignItems:"center"}}
              onMouseEnter={e=>e.currentTarget.style.background=t.bg}
              onMouseLeave={e=>e.currentTarget.style.background="transparent"}>
              <div>
                <div style={{fontWeight:600,color:t.text,fontSize:13}}>{c.nombre} {c.apellido}</div>
                <div style={{fontSize:11,color:t.sub}}>DNI: {c.dni||"—"} · {c.tel||"sin tel"}</div>
              </div>
              <span style={{fontSize:10,background:c.estado==="Al día"?"#d1fae5":c.estado==="Moroso"?"#fee2e2":"#fef3c7",color:c.estado==="Al día"?"#065f46":c.estado==="Moroso"?"#991b1b":"#92400e",padding:"2px 7px",borderRadius:20,fontWeight:600}}>{c.estado}</span>
            </div>
          ))}
        </div>
      )}
      {busq.length>=2&&filtrados.length===0&&!seleccionado&&(
        <div style={{background:t.bg,borderRadius:8,padding:"10px 14px",marginTop:4,fontSize:12,color:t.sub}}>No se encontraron clientes</div>
      )}
    </div>
  );
};

const Icon=({name,size=18})=>{
  const i={
    dashboard:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/></svg>,
    users:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87M16 3.13a4 4 0 0 1 0 7.75"/></svg>,
    creditos:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><rect x="1" y="4" width="22" height="16" rx="2"/><line x1="1" y1="10" x2="23" y2="10"/></svg>,
    productos:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><path d="M6 2 3 6v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V6l-3-4z"/><line x1="3" y1="6" x2="21" y2="6"/><path d="M16 10a4 4 0 0 1-8 0"/></svg>,
    cartera:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><line x1="12" y1="1" x2="12" y2="23"/><path d="M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/></svg>,
    alert:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><path d="M10.29 3.86 1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>,
    logout:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/></svg>,
    sun:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><circle cx="12" cy="12" r="5"/><line x1="12" y1="1" x2="12" y2="3"/><line x1="12" y1="21" x2="12" y2="23"/><line x1="4.22" y1="4.22" x2="5.64" y2="5.64"/><line x1="18.36" y1="18.36" x2="19.78" y2="19.78"/><line x1="1" y1="12" x2="3" y2="12"/><line x1="21" y1="12" x2="23" y2="12"/><line x1="4.22" y1="19.78" x2="5.64" y2="18.36"/><line x1="18.36" y1="5.64" x2="19.78" y2="4.22"/></svg>,
    moon:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg>,
    plus:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>,
    search:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>,
    edit:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>,
    trash:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6M14 11v6M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg>,
    close:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>,
    pdf:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/></svg>,
    check:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><polyline points="20 6 9 17 4 12"/></svg>,
    menu:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><line x1="3" y1="6" x2="21" y2="6"/><line x1="3" y1="12" x2="21" y2="12"/><line x1="3" y1="18" x2="21" y2="18"/></svg>,
    coin:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><path d="M12 6v12M9 9h4.5a2.5 2.5 0 0 1 0 5H9"/></svg>,
    calendar:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>,
    whatsapp:<svg width={size} height={size} fill="currentColor" viewBox="0 0 24 24"><path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347m-5.421 7.403h-.004a9.87 9.87 0 0 1-5.031-1.378l-.361-.214-3.741.982.998-3.648-.235-.374a9.86 9.86 0 0 1-1.51-5.26c.001-5.45 4.436-9.884 9.888-9.884 2.64 0 5.122 1.03 6.988 2.898a9.825 9.825 0 0 1 2.893 6.994c-.003 5.45-4.437 9.884-9.885 9.884m8.413-18.297A11.815 11.815 0 0 0 12.05 0C5.495 0 .16 5.335.157 11.892c0 2.096.547 4.142 1.588 5.945L.057 24l6.305-1.654a11.882 11.882 0 0 0 5.683 1.448h.005c6.554 0 11.89-5.335 11.893-11.893a11.821 11.821 0 0 0-3.48-8.413z"/></svg>,
    back:<svg width={size} height={size} fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><polyline points="15 18 9 12 15 6"/></svg>,
  };
  return i[name]||null;
};

const Badge=({status})=>{
  const c={"Al día":{bg:"#d1fae5",color:"#065f46"},"Moroso":{bg:"#fee2e2",color:"#991b1b"},"Atrasado":{bg:"#fef3c7",color:"#92400e"},"Restringido":{bg:"#fce7f3",color:"#831843"},"Premium":{bg:"#ede9fe",color:"#4c1d95"},"Activo":{bg:"#dbeafe",color:"#1e40af"},"Finalizado":{bg:"#f1f5f9",color:"#475569"},"Pendiente":{bg:"#fef3c7",color:"#92400e"},"Refinanciado":{bg:"#ede9fe",color:"#4c1d95"}}[status]||{bg:"#f1f5f9",color:"#475569"};
  return <span style={{background:c.bg,color:c.color,padding:"2px 10px",borderRadius:20,fontSize:12,fontWeight:600,whiteSpace:"nowrap"}}>{status}</span>;
};

const Modal=({open,onClose,title,children,t,wide})=>{
  if(!open)return null;
  return(
    <div style={{position:"fixed",inset:0,zIndex:1000,display:"flex",alignItems:"center",justifyContent:"center",background:"rgba(0,0,0,0.6)",backdropFilter:"blur(4px)"}}>
      <div className="cc-modal" style={{background:t.card,borderRadius:16,padding:"28px 32px",minWidth:400,maxWidth:wide?800:660,width:"94%",maxHeight:"90vh",overflowY:"auto",boxShadow:"0 24px 64px rgba(0,0,0,0.35)",border:`1px solid ${t.border}`}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:22}}>
          <h2 style={{margin:0,fontSize:18,fontWeight:700,color:t.text}}>{title}</h2>
          <button onClick={onClose} style={{background:"none",border:"none",cursor:"pointer",color:t.sub,padding:4}}><Icon name="close" size={20}/></button>
        </div>
        {children}
      </div>
    </div>
  );
};

const Field=({label,value,onChange,type="text",options,t,placeholder})=>(
  <div style={{marginBottom:14}}>
    <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:4,textTransform:"uppercase",letterSpacing:"0.05em"}}>{label}</label>
    {options?(
      <select value={value} onChange={e=>onChange(e.target.value)} style={{width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none"}}>
        {options.map(o=><option key={o.value??o} value={o.value??o}>{o.label??o}</option>)}
      </select>
    ):(
      <input type={type} value={value} onChange={e=>onChange(e.target.value)} placeholder={placeholder||""} style={{width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
    )}
  </div>
);

const RingCobro=({cobrado,pendiente,calle,ganancia,t})=>{
  const total=cobrado+pendiente;
  const pct=total>0?Math.round((cobrado/total)*100):0;
  const R=40,C=2*Math.PI*R;
  return(
    <div style={{background:t.card,borderRadius:24,padding:"18px 20px",marginBottom:16,border:bordeSuave(t)}}>
      <div style={{display:"flex",alignItems:"center",gap:16,flexWrap:"wrap"}}>
        <svg width="112" height="112" viewBox="0 0 104 104" role="img" aria-label={`${pct} por ciento cobrado`} style={{flexShrink:0}}>
          <circle cx="52" cy="52" r={R} fill="none" stroke={total>0?t.gold:t.border} strokeWidth="12"/>
          {pct>0&&<circle cx="52" cy="52" r={R} fill="none" stroke={t.accent} strokeWidth="12" strokeLinecap={pct>=100?"butt":"round"} strokeDasharray={`${C*Math.min(pct,100)/100} ${C}`} transform="rotate(-90 52 52)"/>}
          <text x="52" y="54" textAnchor="middle" fontSize="21" fontWeight="800" fill={t.text}>{pct}%</text>
          <text x="52" y="70" textAnchor="middle" fontSize="10" fill={t.sub}>cobrado</text>
        </svg>
        <div style={{flex:1,minWidth:140}}>
          <div style={{display:"flex",alignItems:"center",gap:7}}><span style={{width:10,height:10,borderRadius:"50%",background:t.accent,display:"inline-block"}}/><span style={{fontSize:12,color:t.sub,fontWeight:700}}>Cobrado</span></div>
          <div style={{fontSize:22,fontWeight:800,color:t.text,margin:"1px 0 10px",letterSpacing:"-0.5px"}}>{fmt(cobrado)}</div>
          <div style={{display:"flex",alignItems:"center",gap:7}}><span style={{width:10,height:10,borderRadius:"50%",background:t.gold,display:"inline-block"}}/><span style={{fontSize:12,color:t.sub,fontWeight:700}}>Por cobrar</span></div>
          <div style={{fontSize:22,fontWeight:800,color:t.text,marginTop:1,letterSpacing:"-0.5px"}}>{fmt(pendiente)}</div>
        </div>
      </div>
      <div style={{display:"flex",gap:10,marginTop:14,flexWrap:"wrap"}}>
        <div style={{flex:1,minWidth:130,background:t.bg,borderRadius:16,padding:"10px 14px"}}><div style={{fontSize:11,color:t.sub,fontWeight:700}}>En la calle</div><div style={{fontSize:16,fontWeight:800,color:t.text}}>{fmt(calle)}</div></div>
        <div style={{flex:1,minWidth:130,background:t.bg,borderRadius:16,padding:"10px 14px"}}><div style={{fontSize:11,color:t.sub,fontWeight:700}}>Ganancia realizada</div><div style={{fontSize:16,fontWeight:800,color:t.gold}}>{fmt(ganancia)}</div></div>
      </div>
    </div>
  );
};

const MetricCard=({label,value,icon,color,sub,t})=>(
  <div style={{position:"relative",background:t.card,borderRadius:20,padding:"18px 18px 16px",border:bordeSuave(t),display:"flex",flexDirection:"column",gap:10,overflow:"hidden",transition:"transform 0.2s,box-shadow 0.2s"}}
    onMouseEnter={e=>{e.currentTarget.style.transform="translateY(-2px)";e.currentTarget.style.boxShadow=`0 8px 24px ${color}22`;}}
    onMouseLeave={e=>{e.currentTarget.style.transform="translateY(0)";e.currentTarget.style.boxShadow="none";}}>
    {/* Acento de color superior */}
    {/* Resplandor sutil detrás del ícono */}
    <div style={{position:"absolute",top:-20,right:-20,width:80,height:80,borderRadius:"50%",background:`${color}0d`,pointerEvents:"none"}}/>
    <div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}>
      <span style={{fontSize:10.5,color:t.sub,fontWeight:800,textTransform:"uppercase",letterSpacing:"0.08em"}}>{label}</span>
      <span style={{width:38,height:38,borderRadius:11,background:`${color}1a`,display:"flex",alignItems:"center",justifyContent:"center",color,flexShrink:0,border:bordeSuave(t,true)}}><Icon name={icon} size={18}/></span>
    </div>
    <div style={{fontSize:23,fontWeight:900,color:t.text,letterSpacing:"-0.5px",lineHeight:1.1}}>{value}</div>
    {sub&&<div style={{fontSize:11,color:t.sub,fontWeight:500}}>{sub}</div>}
  </div>
);

// ── TABLA DE CUOTAS ───────────────────────────────────────────────────────────
const TablaCuotas=({credito,onActualizar,t})=>{
  const [editIdx,setEditIdx]=useState(null);
  const [editFecha,setEditFecha]=useState("");
  const [editMonto,setEditMonto]=useState("");
  const [editValorCuota,setEditValorCuota]=useState("");
  const [editFechaPago,setEditFechaPago]=useState("");
  const [modo,setModo]=useState("fecha"); // "fecha" | "pago" | "valor" | "fechapago"
  const detalles=credito.detalleCuotas||[];

  const abrirEditFecha=(i)=>{setEditIdx(i);setEditFecha(detalles[i]?.fechaVenc||"");setModo("fecha");};
  const abrirEditPago=(i)=>{setEditIdx(i);setEditMonto(detalles[i]?.montoPagado?.toString()||"0");setModo("pago");};
  const abrirEditValor=(i)=>{setEditIdx(i);setEditValorCuota((detalles[i]?.valorCuotaEditado||credito.valorCuota)?.toString()||"");setModo("valor");};
  const abrirEditFechaPago=(i)=>{
    // Convertir fecha de pago de formato dd/mm/yyyy a yyyy-mm-dd para el input date
    const fp=detalles[i]?.fechaPago||"";
    let fechaInput="";
    if(fp){
      const partes=fp.split("/");
      if(partes.length===3)fechaInput=`${partes[2]}-${partes[1].padStart(2,"0")}-${partes[0].padStart(2,"0")}`;
    }
    if(!fechaInput)fechaInput=new Date().toISOString().slice(0,10);
    setEditIdx(i);setEditFechaPago(fechaInput);setModo("fechapago");
  };

  const guardarFechaPago=()=>{
    if(editIdx===null)return;
    const nuevos=[...detalles];
    // Convertir yyyy-mm-dd a dd/mm/yyyy
    const [y,m,d]=editFechaPago.split("-");
    const fechaFormateada=`${d}/${m}/${y}`;
    nuevos[editIdx]={...nuevos[editIdx],fechaPago:fechaFormateada};
    onActualizar({...credito,detalleCuotas:nuevos});
    setEditIdx(null);
  };

  const guardarFecha=()=>{
    if(editIdx===null)return;
    const nuevos=[...detalles];
    nuevos[editIdx]={...nuevos[editIdx],fechaVenc:editFecha};
    const proxPendiente=nuevos.find(d=>d.estado!=="Pagada");
    onActualizar({...credito,detalleCuotas:nuevos,proximoPago:proxPendiente?.fechaVenc||credito.proximoPago});
    setEditIdx(null);
  };

  const guardarValorCuota=()=>{
    // Editar el valor de la cuota (ej: por mora o interés extra)
    if(editIdx===null)return;
    const nuevoValor=+editValorCuota||0;
    const nuevos=[...detalles];
    const valorAnterior=nuevos[editIdx].valorCuotaEditado||credito.valorCuota;
    const diferencia=nuevoValor-valorAnterior;
    nuevos[editIdx]={...nuevos[editIdx],valorCuotaEditado:nuevoValor};
    // Recalcular total cobrar y pendiente
    const nuevoTotal=credito.totalCobrar+diferencia;
    const totalCobrado=nuevos.reduce((s,d)=>s+d.montoPagado,0);
    const totalPendiente=nuevos.reduce((sp,dp)=>sp+Math.max(0,(dp.valorCuotaEditado||credito.valorCuota)-dp.montoPagado),0);
    onActualizar({...credito,detalleCuotas:nuevos,totalCobrar:nuevoTotal,saldoPendiente:totalPendiente,
      historial:[...credito.historial,{tipo:"edicion_valor_cuota",cuota:editIdx+1,valorAnterior,nuevoValor,fecha:new Date().toLocaleDateString("es-AR")}]});
    setEditIdx(null);
  };

  const guardarPago=()=>{
    if(editIdx===null)return;
    const p=+editMonto||0;
    const nuevos=[...detalles];
    const vc=nuevos[editIdx].valorCuotaEditado||credito.valorCuota;
    nuevos[editIdx]={...nuevos[editIdx],montoPagado:p,estado:p<=0?"Pendiente":p>=vc?"Pagada":"Parcial",fechaPago:p>0?new Date().toLocaleDateString("es-AR"):null};
    const totalCobrado=nuevos.reduce((s,d)=>s+d.montoPagado,0);
    const nuevoTotal=nuevos.reduce((s,d)=>s+(d.valorCuotaEditado||credito.valorCuota),0);
    const totalPendiente=nuevos.reduce((sp,dp)=>sp+Math.max(0,(dp.valorCuotaEditado||credito.valorCuota)-dp.montoPagado),0);
    const cuotasPagadas=nuevos.filter(d=>d.estado==="Pagada").length;
    const proxPendiente=nuevos.find(d=>d.estado!=="Pagada");
    const nuevoEstado=totalPendiente<=0?"Finalizado":credito.estado==="Moroso"&&p>0?"Atrasado":credito.estado;
    onActualizar({...credito,detalleCuotas:nuevos,saldoCobrado:totalCobrado,saldoPendiente:totalPendiente,
      totalCobrar:nuevoTotal,cuotasPagadas,proximoPago:proxPendiente?.fechaVenc||credito.proximoPago,estado:nuevoEstado,
      historial:[...credito.historial,{tipo:"pago_cuota",cuota:editIdx+1,monto:p,fecha:new Date().toLocaleDateString("es-AR")}]});
    setEditIdx(null);
  };

  if(detalles.length===0)return<div style={{padding:"12px",background:t.bg,borderRadius:8,fontSize:12,color:t.sub,textAlign:"center"}}>Sin cuotas registradas</div>;

  return(
    <div>
      <div style={{overflowX:"auto"}}>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
          <thead><tr style={{background:t.bg}}>{["#","Vencimiento","Valor cuota","Pagado","Saldo","Estado","Acciones"].map(h=><th key={h} style={{padding:"8px 10px",textAlign:"left",fontSize:10,fontWeight:700,color:t.sub,textTransform:"uppercase",whiteSpace:"nowrap"}}>{h}</th>)}</tr></thead>
          <tbody>
            {detalles.map((d,i)=>{
              const valorReal=d.valorCuotaEditado||credito.valorCuota;
              const saldoCuota=Math.max(0,valorReal-d.montoPagado);
              const editandoEsta=editIdx===i;
              const estadoColor=d.estado==="Pagada"?"#10b981":d.estado==="Parcial"?"#f59e0b":"#64748b";
              const tieneEdicion=!!d.valorCuotaEditado&&d.valorCuotaEditado!==credito.valorCuota;
              return(
                <tr key={i} style={{borderTop:`1px solid ${t.border}`,background:editandoEsta?`${t.accent}08`:tieneEdicion?"#fef3c720":"transparent"}}>
                  <td style={{padding:"8px 10px",fontWeight:700,color:t.text}}>{d.num}</td>
                  {/* FECHA */}
                  <td style={{padding:"8px 10px"}}>
                    {editandoEsta&&modo==="fecha"?(
                      <div style={{display:"flex",gap:4,alignItems:"center"}}>
                        <input type="date" value={editFecha} onChange={e=>setEditFecha(e.target.value)} style={{padding:"4px 8px",borderRadius:6,border:`1px solid ${t.accent}`,background:t.input,color:t.text,fontSize:12,outline:"none"}}/>
                        <button onClick={guardarFecha} style={{background:t.accent,border:"none",borderRadius:6,padding:"4px 8px",color:t.onAccent,cursor:"pointer",fontSize:11,fontWeight:700}}>OK</button>
                        <button onClick={()=>setEditIdx(null)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"4px 6px",color:t.sub,cursor:"pointer"}}><Icon name="close" size={12}/></button>
                      </div>
                    ):(
                      <div style={{display:"flex",alignItems:"center",gap:4}}>
                        <span style={{color:t.text,fontWeight:600}}>{fmtFecha(d.fechaVenc)}</span>
                        <button onClick={()=>abrirEditFecha(i)} style={{background:"none",border:"none",cursor:"pointer",color:t.sub,padding:2,display:"flex",alignItems:"center"}}><Icon name="edit" size={11}/></button>
                      </div>
                    )}
                  </td>
                  {/* VALOR CUOTA EDITABLE */}
                  <td style={{padding:"8px 10px"}}>
                    {editandoEsta&&modo==="valor"?(
                      <div style={{display:"flex",gap:4,alignItems:"center"}}>
                        <input type="number" value={editValorCuota} onChange={e=>setEditValorCuota(e.target.value)} style={{width:100,padding:"4px 8px",borderRadius:6,border:`1px solid #f59e0b`,background:t.input,color:t.text,fontSize:12,outline:"none"}}/>
                        <button onClick={guardarValorCuota} style={{background:"#f59e0b",border:"none",borderRadius:6,padding:"4px 8px",color:"#fff",cursor:"pointer",fontSize:11,fontWeight:700}}>OK</button>
                        <button onClick={()=>setEditIdx(null)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"4px 6px",color:t.sub,cursor:"pointer"}}><Icon name="close" size={12}/></button>
                      </div>
                    ):(
                      <div style={{display:"flex",alignItems:"center",gap:4}}>
                        <span style={{color:tieneEdicion?(valorReal>credito.valorCuota?"#f59e0b":"#8b5cf6"):t.text,fontWeight:tieneEdicion?700:600}}>{fmt(valorReal)}</span>
                        {tieneEdicion&&(valorReal>credito.valorCuota
                          ?<span style={{fontSize:9,color:"#f59e0b",fontWeight:700,background:"#fef3c7",padding:"1px 5px",borderRadius:4}}>+mora</span>
                          :<span style={{fontSize:9,color:"#8b5cf6",fontWeight:700,background:"#ede9fe",padding:"1px 5px",borderRadius:4}}>desc.</span>)}
                        <button onClick={()=>abrirEditValor(i)} style={{background:"none",border:"none",cursor:"pointer",color:tieneEdicion&&valorReal<credito.valorCuota?"#8b5cf6":"#f59e0b",padding:2,display:"flex",alignItems:"center"}} title="Editar valor por mora/descuento"><Icon name="edit" size={11}/></button>
                      </div>
                    )}
                  </td>
                  {/* MONTO PAGADO */}
                  <td style={{padding:"8px 10px"}}>
                    {editandoEsta&&modo==="pago"?(
                      <div style={{display:"flex",gap:4,alignItems:"center"}}>
                        <input type="number" value={editMonto} onChange={e=>setEditMonto(e.target.value)} style={{width:90,padding:"4px 8px",borderRadius:6,border:`1px solid ${t.accent2}`,background:t.input,color:t.text,fontSize:12,outline:"none"}}/>
                        <button onClick={guardarPago} style={{background:t.accent2,border:"none",borderRadius:6,padding:"4px 8px",color:t.onAccent,cursor:"pointer",fontSize:11,fontWeight:700}}>OK</button>
                        <button onClick={()=>setEditIdx(null)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"4px 6px",color:t.sub,cursor:"pointer"}}><Icon name="close" size={12}/></button>
                      </div>
                    ):(
                      <div style={{display:"flex",alignItems:"center",gap:4}}>
                        <span style={{color:d.montoPagado>0?t.accent2:t.sub,fontWeight:d.montoPagado>0?700:400}}>{fmt(d.montoPagado)}</span>
                        <button onClick={()=>abrirEditPago(i)} style={{background:"none",border:"none",cursor:"pointer",color:t.sub,padding:2,display:"flex",alignItems:"center"}}><Icon name="edit" size={11}/></button>
                      </div>
                    )}
                  </td>
                  <td style={{padding:"8px 10px",color:saldoCuota>0?"#ef4444":t.accent2,fontWeight:700}}>{fmt(saldoCuota)}</td>
                  <td style={{padding:"8px 10px"}}>
                    <span style={{color:estadoColor,fontWeight:600,fontSize:11}}>{d.estado}</span>
                    {d.fechaPago&&(
                      <div style={{display:"flex",alignItems:"center",gap:3,marginTop:2}}>
                        {editandoEsta&&modo==="fechapago"?(
                          <div style={{display:"flex",gap:3,alignItems:"center"}}>
                            <input type="date" value={editFechaPago} onChange={e=>setEditFechaPago(e.target.value)}
                              style={{padding:"3px 6px",borderRadius:5,border:`1px solid #10b981`,background:t.input,color:t.text,fontSize:11,outline:"none"}}/>
                            <button onClick={guardarFechaPago} style={{background:"#10b981",border:"none",borderRadius:5,padding:"3px 6px",color:"#fff",cursor:"pointer",fontSize:10,fontWeight:700}}>OK</button>
                            <button onClick={()=>setEditIdx(null)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:5,padding:"3px 5px",color:t.sub,cursor:"pointer"}}><Icon name="close" size={10}/></button>
                          </div>
                        ):(
                          <div style={{display:"flex",alignItems:"center",gap:3}}>
                            <span style={{fontSize:10,color:"#10b981"}}>{d.fechaPago}</span>
                            <button onClick={()=>abrirEditFechaPago(i)} style={{background:"none",border:"none",cursor:"pointer",color:"#10b981",padding:1,display:"flex",alignItems:"center"}} title="Editar fecha de pago"><Icon name="edit" size={10}/></button>
                          </div>
                        )}
                      </div>
                    )}
                  </td>
                  <td style={{padding:"8px 10px"}}>
                    <div style={{display:"flex",gap:4,flexWrap:"wrap"}}>
                      <button onClick={()=>abrirEditFecha(i)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"4px 7px",cursor:"pointer",color:t.sub,fontSize:10,display:"flex",alignItems:"center",gap:2}} title="Editar fecha"><Icon name="calendar" size={11}/></button>
                      <button onClick={()=>abrirEditValor(i)} style={{background:"none",border:"1px solid #f59e0b",borderRadius:6,padding:"4px 7px",cursor:"pointer",color:"#f59e0b",fontSize:10,fontWeight:700}} title="Editar valor por mora">$+</button>
                      <button onClick={()=>abrirEditPago(i)} style={{background:"none",border:`1px solid ${t.accent2}`,borderRadius:6,padding:"4px 7px",cursor:"pointer",color:t.accent2,fontSize:10,display:"flex",alignItems:"center",gap:2}} title="Editar pago parcial"><Icon name="edit" size={11}/></button>
                      {d.estado!=="Pagada"&&<button onClick={()=>{
                        const vc=d.valorCuotaEditado||credito.valorCuota;
                        const nuevos=[...detalles];
                        nuevos[i]={...nuevos[i],montoPagado:vc,estado:"Pagada",fechaPago:new Date().toLocaleDateString("es-AR")};
                        const totalCobrado=nuevos.reduce((s,x)=>s+x.montoPagado,0);
                        const nuevoTotal=nuevos.reduce((s,x)=>s+(x.valorCuotaEditado||credito.valorCuota),0);
                        const totalPendiente=nuevos.reduce((sp,dp)=>sp+Math.max(0,(dp.valorCuotaEditado||credito.valorCuota)-dp.montoPagado),0);
                        const cuotasPagadas=nuevos.filter(x=>x.estado==="Pagada").length;
                        const proxPendiente=nuevos.find(x=>x.estado!=="Pagada");
                        const nuevoEstado=totalPendiente<=0?"Finalizado":credito.estado==="Moroso"?"Atrasado":credito.estado;
                        onActualizar({...credito,detalleCuotas:nuevos,saldoCobrado:totalCobrado,saldoPendiente:totalPendiente,totalCobrar:nuevoTotal,cuotasPagadas,proximoPago:proxPendiente?.fecheVenc||credito.proximoPago,estado:nuevoEstado,historial:[...credito.historial,{tipo:"pago_completo",cuota:i+1,monto:vc,fecha:new Date().toLocaleDateString("es-AR")}]});
                      }} style={{background:"#10b981",border:"none",borderRadius:6,padding:"4px 8px",cursor:"pointer",color:"#fff",fontSize:10,fontWeight:700}} title="Marcar cuota como pagada completa">✓ Pagada</button>}
                      {/* PAGO ANTICIPADO CON DESCUENTO */}
                      {d.estado!=="Pagada"&&(()=>{
                        const vc=d.valorCuotaEditado||credito.valorCuota;
                        const gananciaCuota=credito.ganancia/credito.cuotas;
                        const capitalCuota=credito.monto/credito.cuotas;
                        const esAnticipada=d.fechaVenc&&new Date(d.fechaVenc)>new Date();
                        if(!esAnticipada)return null;
                        return(
                          <button
                            onClick={()=>{
                              const pctInput=window.prompt(
                                `🎁 Pago anticipado — Cuota ${d.num}\n\nValor original: ${fmt(vc)}\nCapital de esta cuota: ${fmt(capitalCuota)}\nGanancia de esta cuota: ${fmt(gananciaCuota)}\n\n¿Qué % de la GANANCIA querés descontarle al cliente?\nEj: 50 = le descontás la mitad de tu ganancia\n\n(El capital de ${fmt(capitalCuota)} siempre se cobra completo)`
                              );
                              if(!pctInput)return;
                              const pctDesc=Math.min(100,Math.max(0,+pctInput||0));
                              const descuento=Math.round(gananciaCuota*(pctDesc/100));
                              const montoFinal=Math.round(vc-descuento);
                              const ok=window.confirm(
                                `Confirmar descuento\n\nValor original: ${fmt(vc)}\nDescuento (${pctDesc}% de ganancia): -${fmt(descuento)}\nEl cliente paga: ${fmt(montoFinal)}\n\n¿Confirmar pago anticipado?`
                              );
                              if(!ok)return;
                              const nuevos=[...detalles];
                              nuevos[i]={...nuevos[i],montoPagado:montoFinal,estado:"Pagada",fechaPago:new Date().toLocaleDateString("es-AR"),valorCuotaEditado:montoFinal};
                              const totalCobrado=nuevos.reduce((s,x)=>s+x.montoPagado,0);
                              const nuevoTotal=nuevos.reduce((s,x)=>s+(x.valorCuotaEditado||credito.valorCuota),0);
                              const totalPendiente=nuevos.reduce((sp,dp)=>sp+Math.max(0,(dp.valorCuotaEditado||credito.valorCuota)-dp.montoPagado),0);
                              const cuotasPagadas=nuevos.filter(x=>x.estado==="Pagada").length;
                              const proxPendiente=nuevos.find(x=>x.estado!=="Pagada");
                              const nuevoEstado=totalPendiente<=0?"Finalizado":credito.estado;
                              onActualizar({...credito,detalleCuotas:nuevos,saldoCobrado:totalCobrado,saldoPendiente:totalPendiente,totalCobrar:nuevoTotal,cuotasPagadas,proximoPago:proxPendiente?.fechaVenc||credito.proximoPago,estado:nuevoEstado,
                                historial:[...credito.historial,{tipo:"pago_anticipado",cuota:i+1,descuento:`${pctDesc}% de ganancia`,montoOriginal:vc,montoPagado:montoFinal,ahorro:descuento,fecha:new Date().toLocaleDateString("es-AR")}]});
                            }}
                            style={{background:"none",border:"1px solid #8b5cf6",borderRadius:6,padding:"4px 7px",cursor:"pointer",color:"#8b5cf6",fontSize:10,fontWeight:700}}
                            title="Pago anticipado con descuento sobre la ganancia">
                            🎁 Desc.
                          </button>
                        );
                      })()}
                      {d.estado==="Pagada"&&<button onClick={()=>{
                        if(!window.confirm("¿Restablecer esta cuota a pendiente?"))return;
                        const nuevos=[...detalles];
                        nuevos[i]={...nuevos[i],montoPagado:0,estado:"Pendiente",fechaPago:null};
                        const totalCobrado=Math.max(0,nuevos.reduce((s,x)=>s+x.montoPagado,0));
                        const nuevoTotal=nuevos.reduce((s,x)=>s+(x.valorCuotaEditado||credito.valorCuota),0);
                        const totalPendiente=nuevos.reduce((sp,dp)=>sp+Math.max(0,(dp.valorCuotaEditado||credito.valorCuota)-dp.montoPagado),0);
                        const cuotasPagadas=nuevos.filter(x=>x.estado==="Pagada").length;
                        const proxPendiente=nuevos.find(x=>x.estado!=="Pagada");
                        onActualizar({...credito,detalleCuotas:nuevos,saldoCobrado:totalCobrado,saldoPendiente:totalPendiente,totalCobrar:nuevoTotal,cuotasPagadas,proximoPago:proxPendiente?.fechaVenc||credito.proximoPago,estado:"Al día",historial:[...credito.historial,{tipo:"restablecer_cuota",cuota:i+1,fecha:new Date().toLocaleDateString("es-AR")}]});
                      }} style={{background:"none",border:"1px solid #f59e0b",borderRadius:6,padding:"4px 7px",cursor:"pointer",color:"#f59e0b",fontSize:10,fontWeight:700}} title="Restablecer cuota a pendiente">↩ Reset</button>}
                    </div>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <div style={{display:"flex",gap:16,marginTop:8,fontSize:11,color:t.sub,flexWrap:"wrap"}}>
        <span>🟢 Pagada</span><span>🟡 Parcial</span><span>⚫ Pendiente</span>
        <span style={{color:"#f59e0b"}}>🟠 $+ = editar valor (mora sube / descuento baja)</span>
        <span style={{color:"#8b5cf6"}}>🎁 Desc. = pago anticipado con descuento</span>
      </div>
    </div>
  );
};

// ── PERFIL CLIENTE ────────────────────────────────────────────────────────────
// ── PERFIL / CALIFICACIÓN DE CLIENTES ────────────────────────────────────────
const parseFechaFlex=(f)=>{
  if(!f)return null;
  if(String(f).includes("/")){const [d,m,y]=String(f).split("/").map(Number);return new Date(y,(m||1)-1,d||1);}
  const [y,m,d]=String(f).slice(0,10).split("-").map(Number);
  return new Date(y,(m||1)-1,d||1);
};
const PERFIL_COLORES={excelente:"#10b981",medio:"#f59e0b",riesgo:"#ef4444",nuevo:"#64748b"};
const PERFIL_ETIQ={excelente:"Excelente",medio:"Medio",riesgo:"Riesgo",nuevo:"Nuevo"};
const PERFIL_ICONO={excelente:"🟢",medio:"🟡",riesgo:"🔴",nuevo:"⚪"};

// Puntual = cuota pagada con hasta 2 días de tolerancia. Se evalúan cuotas pagadas
// y cuotas vencidas sin pagar de operaciones activas.
const calcPerfilCliente=(cid,creditos=[],productos=[])=>{
  const hoy=new Date();hoy.setHours(0,0,0,0);
  const ops=[
    ...creditos.filter(c=>c.clienteId===cid).map(o=>({o,monto:o.monto||0})),
    ...productos.filter(p=>p.clienteId===cid).map(o=>({o,monto:o.inversion||0})),
  ];
  let evaluadas=0,puntuales=0,tardes=0,vencidasAct=0,maxDiasAtraso=0,maxDiasActual=0;
  let montoMax=0,opsFin=0,opsAct=0,opsConAtraso=0;
  ops.forEach(({o,monto})=>{
    montoMax=Math.max(montoMax,monto);
    const fin=o.estado==="Finalizado";
    if(fin)opsFin++;else opsAct++;
    let atraso=false;
    (o.detalleCuotas||[]).forEach(d=>{
      const venc=parseFechaFlex(d.fechaVenc);
      if(!venc)return;
      if(d.estado==="Pagada"){
        evaluadas++;
        const pago=parseFechaFlex(d.fechaPago);
        let dias=pago?Math.round((pago-venc)/864e5):0;
        if(!pago&&d.valorCuotaEditado&&d.valorCuotaEditado>(o.valorCuota||0))dias=3;
        if(dias<=2)puntuales++;
        else{tardes++;atraso=true;maxDiasAtraso=Math.max(maxDiasAtraso,dias);}
      }else if(!fin&&venc<hoy){
        evaluadas++;tardes++;vencidasAct++;atraso=true;
        const dias=Math.round((hoy-venc)/864e5);
        maxDiasActual=Math.max(maxDiasActual,dias);
        maxDiasAtraso=Math.max(maxDiasAtraso,dias);
      }
    });
    if(atraso)opsConAtraso++;
  });
  const pct=evaluadas>0?Math.round((puntuales/evaluadas)*100):null;
  let nivel;
  if(evaluadas<3)nivel="nuevo";
  else if(pct>=90&&vencidasAct===0)nivel="excelente";
  else if(pct>=70&&maxDiasActual<=15)nivel="medio";
  else nivel="riesgo";
  const redondeo=(n)=>Math.max(0,Math.round(n/5000)*5000);
  const sug={
    excelente:{txt:"Podés subirle el monto",ref:montoMax>0?redondeo(montoMax*1.25):0,refTxt:"hasta"},
    medio:{txt:"Mantené el monto",ref:montoMax>0?redondeo(montoMax):0,refTxt:"hasta"},
    riesgo:{txt:"Bajale el monto o pedí entrega",ref:montoMax>0?redondeo(montoMax*0.5):0,refTxt:"máx."},
    nuevo:{txt:"Empezá con un monto bajo",ref:montoMax>0?redondeo(montoMax):0,refTxt:"hasta"},
  }[nivel];
  return{nivel,pct,evaluadas,puntuales,tardes,vencidasAct,maxDiasAtraso,maxDiasActual,montoMax,opsFin,opsAct,opsConAtraso,sug};
};

const BadgePerfil=({nivel,small})=>(
  <span style={{fontSize:small?10:11,background:`${PERFIL_COLORES[nivel]}20`,color:PERFIL_COLORES[nivel],border:`1px solid ${PERFIL_COLORES[nivel]}50`,borderRadius:20,padding:small?"1px 8px":"2px 10px",fontWeight:800,whiteSpace:"nowrap"}}>
    {PERFIL_ICONO[nivel]} {PERFIL_ETIQ[nivel]}
  </span>
);

const PerfilMini=({clienteId,creditos,productos,t,margen})=>{
  if(!clienteId)return null;
  const p=calcPerfilCliente(+clienteId,creditos,productos);
  const col=PERFIL_COLORES[p.nivel];
  return(
    <div style={{background:`${col}10`,border:`1px solid ${col}35`,borderRadius:10,padding:"11px 14px",marginTop:margen??0,marginBottom:14}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",flexWrap:"wrap",gap:8}}>
        <div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
          <span style={{fontSize:11,color:t.sub,fontWeight:700}}>Perfil del cliente</span>
          <BadgePerfil nivel={p.nivel}/>
          {p.pct!==null&&<span style={{fontSize:11,color:t.sub}}>{p.pct}% de cuotas puntuales ({p.puntuales}/{p.evaluadas})</span>}
        </div>
        <div style={{textAlign:"right"}}>
          <div style={{fontSize:12,fontWeight:800,color:col}}>{p.sug.txt}</div>
          {p.sug.ref>0&&<div style={{fontSize:10,color:t.sub}}>Referencia {p.sug.refTxt} {fmt(p.sug.ref)} (orientativo)</div>}
        </div>
      </div>
      {(p.vencidasAct>0||p.maxDiasAtraso>2)&&(
        <div style={{fontSize:11,color:t.sub,marginTop:6}}>
          {p.vencidasAct>0&&<span>{p.vencidasAct} cuota{p.vencidasAct!==1?"s":""} vencida{p.vencidasAct!==1?"s":""} hoy · </span>}
          {p.maxDiasAtraso>2&&<span>mayor atraso: {p.maxDiasAtraso} días · </span>}
          <span>{p.opsConAtraso} de {p.opsFin+p.opsAct} operaciones con atrasos</span>
        </div>
      )}
    </div>
  );
};

const PanelPerfiles=({clients,creditos,productos,t})=>{
  const [filtro,setFiltro]=useState("todos");
  const [busq,setBusq]=useState("");
  const filas=clients.map(c=>({c,p:calcPerfilCliente(c.id,creditos,productos)}));
  const orden={riesgo:0,medio:1,excelente:2,nuevo:3};
  const cuenta=(n)=>filas.filter(f=>f.p.nivel===n).length;
  const vis=filas
    .filter(f=>filtro==="todos"||f.p.nivel===filtro)
    .filter(f=>!busq||`${f.c.nombre} ${f.c.apellido}`.toLowerCase().includes(busq.toLowerCase())||String(f.c.dni||"").includes(busq))
    .sort((a,b)=>orden[a.p.nivel]-orden[b.p.nivel]||(a.p.pct??101)-(b.p.pct??101));
  const tabs=[["todos","Todos",filas.length,t.accent],["excelente","🟢 Excelentes",cuenta("excelente"),PERFIL_COLORES.excelente],["medio","🟡 Medios",cuenta("medio"),PERFIL_COLORES.medio],["riesgo","🔴 Riesgo",cuenta("riesgo"),PERFIL_COLORES.riesgo],["nuevo","⚪ Nuevos",cuenta("nuevo"),PERFIL_COLORES.nuevo]];
  return(
    <div>
      <div style={{marginBottom:18}}>
        <h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 4px"}}>⭐ Calificación de clientes</h1>
        <p style={{color:t.sub,margin:0,fontSize:13}}>Según puntualidad real de pagos. Cuota puntual = pagada hasta 2 días después del vencimiento.</p>
      </div>
      <div style={{display:"flex",gap:8,flexWrap:"wrap",marginBottom:14}}>
        {tabs.map(([id,lab,n,col])=>(
          <button key={id} onClick={()=>setFiltro(id)} style={{background:filtro===id?col:t.card,color:filtro===id?"#fff":t.text,border:`1px solid ${filtro===id?col:t.border}`,borderRadius:20,padding:"8px 14px",fontSize:12,fontWeight:700,cursor:"pointer",minHeight:36}}>{lab} · {n}</button>
        ))}
      </div>
      <div style={{position:"relative",marginBottom:16,maxWidth:420}}>
        <input value={busq} onChange={e=>setBusq(e.target.value)} placeholder="Buscar cliente o DNI..." style={{width:"100%",padding:"10px 14px 10px 40px",borderRadius:10,border:`1px solid ${t.border}`,background:t.card,color:t.text,fontSize:16,outline:"none",boxSizing:"border-box"}}/>
        <span style={{position:"absolute",left:13,top:"50%",transform:"translateY(-50%)",color:t.sub}}><Icon name="search" size={16}/></span>
      </div>
      {vis.length===0?(
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"40px 20px",textAlign:"center",color:t.sub,fontSize:13}}>Sin clientes para mostrar</div>
      ):(
        <div style={{display:"grid",gap:10}}>
          {vis.map(({c,p})=>{
            const col=PERFIL_COLORES[p.nivel];
            return(
              <div key={c.id} style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,borderLeft:`4px solid ${col}`,padding:"14px 16px"}}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",gap:8,flexWrap:"wrap",marginBottom:6}}>
                  <div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
                    <span style={{fontSize:15,fontWeight:700,color:t.text}}>{c.nombre} {c.apellido}</span>
                    <BadgePerfil nivel={p.nivel} small/>
                  </div>
                  {c.tel&&<a href={`https://wa.me/54${c.tel.replace(/\D/g,"")}`} target="_blank" rel="noopener noreferrer" style={{background:"#25D366",color:"#fff",borderRadius:8,padding:"6px 10px",fontSize:11,fontWeight:700,textDecoration:"none"}}>WA</a>}
                </div>
                <div style={{display:"flex",gap:14,flexWrap:"wrap",fontSize:11,color:t.sub,marginBottom:8}}>
                  <span>Puntualidad: <strong style={{color:col}}>{p.pct===null?"sin datos":`${p.pct}%`}</strong>{p.evaluadas>0&&` (${p.puntuales}/${p.evaluadas})`}</span>
                  <span>Activas: <strong style={{color:t.text}}>{p.opsAct}</strong></span>
                  <span>Finalizadas: <strong style={{color:t.text}}>{p.opsFin}</strong></span>
                  {p.maxDiasAtraso>2&&<span>Mayor atraso: <strong style={{color:"#ef4444"}}>{p.maxDiasAtraso} días</strong></span>}
                  {p.vencidasAct>0&&<span style={{color:"#ef4444",fontWeight:700}}>{p.vencidasAct} vencida{p.vencidasAct!==1?"s":""} hoy</span>}
                </div>
                <div style={{background:`${col}12`,borderRadius:8,padding:"7px 10px",fontSize:12,fontWeight:700,color:col}}>
                  {p.sug.txt}{p.sug.ref>0&&<span style={{color:t.sub,fontWeight:600}}> · {p.sug.refTxt} {fmt(p.sug.ref)} (orientativo)</span>}
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};

const PerfilCliente=({client,creditos,productos,setCreditos,setClients,onClose,onEdit,t})=>{
  const [expandidoCred,setExpandidoCred]=useState(null);
  const credC=creditos.filter(c=>c.clienteId===client.id);
  const prodC=productos.filter(p=>p.clienteId===client.id);
  const deudaActiva=credC.filter(c=>c.estado!=="Finalizado").reduce((s,c)=>s+c.saldoPendiente,0);
  const totalPrestado=credC.reduce((s,c)=>s+c.monto,0);
  const totalCobrado=credC.reduce((s,c)=>s+c.saldoCobrado,0);
  const gananciaReal=credC.reduce((s,c)=>s+(c.ganancia/c.cuotas)*c.cuotasPagadas,0);
  const activos=credC.filter(c=>c.estado!=="Finalizado").length;
  const finalizados=credC.filter(c=>c.estado==="Finalizado").length;
  const av=`hsl(${(client.id*67)%360},55%,55%)`;
  const wa=`https://wa.me/54${(client.tel||"").replace(/\D/g,"")}`;
  const actualizarCredito=async(cred)=>{
    await sb.from("creditos").update({cuotas_pagadas:cred.cuotasPagadas,saldo_cobrado:cred.saldoCobrado,saldo_pendiente:cred.saldoPendiente,proximo_pago:cred.proximoPago,estado:cred.estado,historial:cred.historial,detalle_cuotas:cred.detalleCuotas}).eq("id",cred.id);
    setCreditos(cs=>cs.map(c=>c.id===cred.id?cred:c));
  };
  return(
    <div style={{background:t.bg,minHeight:"100%"}}>
      <div style={{background:t.card,borderBottom:`1px solid ${t.border}`,padding:"14px 20px",display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:50}}>
        <div style={{display:"flex",alignItems:"center",gap:10}}>
          <span style={{color:t.text,fontSize:14,fontWeight:700}}>{client.nombre} {client.apellido}</span>
          <Badge status={client.estado}/>
        </div>
        <button onClick={onClose} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:8,padding:"6px 12px",cursor:"pointer",color:t.sub,display:"flex",alignItems:"center",gap:5,fontSize:13,fontWeight:600}}><Icon name="close" size={15}/>Cerrar</button>
      </div>
      <div style={{padding:"20px"}}>
        <div style={{background:t.card,borderRadius:16,border:`1px solid ${t.border}`,padding:"22px 26px",marginBottom:14}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",flexWrap:"wrap",gap:14}}>
            <div style={{display:"flex",alignItems:"center",gap:14}}>
              <div style={{width:56,height:56,borderRadius:"50%",background:av,display:"flex",alignItems:"center",justifyContent:"center",color:"#fff",fontWeight:800,fontSize:20,flexShrink:0}}>{client.nombre[0]}{client.apellido[0]}</div>
              <div>
                <h2 style={{margin:"0 0 6px",fontSize:20,fontWeight:800,color:t.text}}>{client.nombre} {client.apellido}</h2>
                <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
                  <span style={{fontSize:12,color:t.sub}}>DNI: <strong style={{color:t.text}}>{client.dni}</strong></span>
                  {client.tel&&<span style={{fontSize:12,color:t.sub}}>Tel: <strong style={{color:t.text}}>{client.tel}</strong></span>}
                  {client.ciudad&&<span style={{fontSize:12,color:t.sub}}>{client.ciudad}</span>}
                </div>
              </div>
            </div>
            <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
              {client.tel&&<a href={wa} target="_blank" rel="noopener noreferrer" style={{display:"flex",alignItems:"center",gap:7,background:"#25D366",color:"#fff",borderRadius:10,padding:"9px 14px",fontWeight:700,fontSize:13,textDecoration:"none"}}><Icon name="whatsapp" size={16}/>WhatsApp</a>}
              <button onClick={()=>generatePDFCliente(client,creditos,productos)} style={{display:"flex",alignItems:"center",gap:6,background:CELESTE,color:"#0B1F2E",border:"none",borderRadius:10,padding:"9px 14px",fontWeight:700,fontSize:13,cursor:"pointer"}}><Icon name="pdf" size={14}/>Exportar PDF</button>
              <button onClick={()=>onEdit(client)} style={{display:"flex",alignItems:"center",gap:6,background:"none",border:`1px solid ${t.border}`,borderRadius:10,padding:"9px 14px",fontWeight:600,fontSize:13,color:t.sub,cursor:"pointer"}}><Icon name="edit" size={14}/>Editar</button>
            </div>
          </div>
          <PerfilMini clienteId={client.id} creditos={creditos} productos={productos} t={t} margen={16}/>
          <div style={{marginTop:16,maxWidth:380}}>
            <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}><span style={{fontSize:12,color:t.sub}}>Score</span><span style={{fontSize:12,fontWeight:800,color:client.score>70?t.accent2:client.score>40?"#f59e0b":"#ef4444"}}>{client.score||75}/100</span></div>
            <div style={{height:7,borderRadius:4,background:t.border,overflow:"hidden"}}><div style={{width:`${client.score||75}%`,height:"100%",background:client.score>70?t.accent2:client.score>40?"#f59e0b":"#ef4444",borderRadius:4}}/></div>
          </div>
        </div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(140px,1fr))",gap:10,marginBottom:14}}>
          <MetricCard label="Deuda activa" value={fmt(deudaActiva)} icon="alert" color="#ef4444" t={t}/>
          <MetricCard label="Total prestado" value={fmt(totalPrestado)} icon="coin" color={CELESTE} t={t}/>
          <MetricCard label="Cobrado" value={fmt(totalCobrado)} icon="check" color="#10b981" t={t}/>
          <MetricCard label="Ganancia" value={fmt(gananciaReal)} icon="cartera" color="#8b5cf6" t={t}/>
          <MetricCard label="Activos" value={activos} icon="creditos" color="#f59e0b" t={t}/>
          <MetricCard label="Finalizados" value={finalizados} icon="check" color="#64748b" t={t}/>
        </div>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12,marginBottom:14}}>
          <div style={{background:t.card,borderRadius:12,border:`1px solid ${t.border}`,padding:"16px 18px"}}>
            <h3 style={{margin:"0 0 10px",fontSize:13,fontWeight:700,color:t.text}}>📋 Datos personales</h3>
            {[["Email",client.email],["Teléfono",client.tel],["Nacimiento",client.nacimiento],["Estado civil",client.estadoCivil],["Ciudad",client.ciudad],["Provincia",client.provincia],["Dirección",client.direccion]].map(([k,v])=>v?(<div key={k} style={{display:"flex",justifyContent:"space-between",padding:"5px 0",borderBottom:`1px solid ${t.border}`}}><span style={{fontSize:11,color:t.sub}}>{k}</span><span style={{fontSize:11,fontWeight:600,color:t.text}}>{v}</span></div>):null)}
            {client.mapsLink&&<a href={client.mapsLink} target="_blank" rel="noopener noreferrer" style={{display:"flex",alignItems:"center",gap:5,fontSize:11,color:t.accent,marginTop:6,textDecoration:"none"}}>🗺 Ver domicilio en Google Maps</a>}
          </div>
          <div style={{background:t.card,borderRadius:12,border:`1px solid ${t.border}`,padding:"16px 18px"}}>
            <h3 style={{margin:"0 0 10px",fontSize:13,fontWeight:700,color:t.text}}>💼 Trabajo</h3>
            {[["Ocupación",client.ocupacion],["Empresa",client.empresa],["Sueldo",client.sueldo?fmt(client.sueldo):null]].map(([k,v])=>v?(<div key={k} style={{display:"flex",justifyContent:"space-between",padding:"5px 0",borderBottom:`1px solid ${t.border}`}}><span style={{fontSize:11,color:t.sub}}>{k}</span><span style={{fontSize:11,fontWeight:600,color:t.text}}>{v}</span></div>):null)}
          </div>
        </div>
        {/* DOCUMENTOS DNI */}
        <div style={{background:t.card,borderRadius:12,border:`1px solid ${t.border}`,padding:"16px 18px",marginBottom:14}}>
          <h3 style={{margin:"0 0 12px",fontSize:13,fontWeight:700,color:t.text}}>🪪 Documentos del cliente</h3>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12}}>
            <div>
              <div style={{fontSize:11,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:8}}>DNI — Frente</div>
              {client.dniFrenteUrl&&<img src={client.dniFrenteUrl} alt="DNI frente" style={{width:"100%",borderRadius:8,marginBottom:6,border:`1px solid ${t.border}`,maxHeight:120,objectFit:"cover"}} onError={e=>e.target.style.display='none'}/>}
              <UploadBtn label="Subir DNI frente" url={client.dniFrenteUrl} accept="image/*" color={CELESTE} t={t}
                onUpload={async(url)=>{
                  await sb.from("clientes").update({dni_frente:url}).eq("id",client.id);
                  client.dniFrenteUrl=url;
                }}/>
            </div>
            <div>
              <div style={{fontSize:11,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:8}}>DNI — Dorso</div>
              {client.dniDorsoUrl&&<img src={client.dniDorsoUrl} alt="DNI dorso" style={{width:"100%",borderRadius:8,marginBottom:6,border:`1px solid ${t.border}`,maxHeight:120,objectFit:"cover"}} onError={e=>e.target.style.display='none'}/>}
              <UploadBtn label="Subir DNI dorso" url={client.dniDorsoUrl} accept="image/*" color="#8b5cf6" t={t}
                onUpload={async(url)=>{
                  await sb.from("clientes").update({dni_dorso:url}).eq("id",client.id);
                  client.dniDorsoUrl=url;
                }}/>
            </div>
          </div>
        </div>
        <div style={{background:t.card,borderRadius:12,border:`1px solid ${t.border}`,padding:"18px 20px",marginBottom:12}}>
          <h3 style={{margin:"0 0 14px",fontSize:14,fontWeight:700,color:t.text}}>💳 Créditos ({credC.length})</h3>
          {credC.length===0?<div style={{textAlign:"center",padding:"20px",color:t.sub,fontSize:13}}>Sin créditos registrados</div>:(
            <div style={{display:"grid",gap:10}}>
              {credC.map(c=>{
                const pct=Math.round((c.cuotasPagadas/c.cuotas)*100);
                const abierto=expandidoCred===c.id;
                return(
                  <div key={c.id} style={{borderRadius:10,border:`1px solid ${c.estado==="Moroso"?"#fca5a5":c.estado==="Atrasado"?"#fcd34d":t.border}`,overflow:"hidden"}}>
                    <div style={{padding:"12px 16px",background:t.bg}}>
                      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",flexWrap:"wrap",gap:8}}>
                        <div>
                          <div style={{display:"flex",gap:8,alignItems:"center",marginBottom:5}}>
                            <span style={{fontSize:13,fontWeight:700,color:t.text}}>Otorgado: {fmtFecha(c.fechaOtorg)}</span>
                            <Badge status={c.estado}/>
                            <span style={{fontSize:11,color:t.accent,fontWeight:600,background:t.card,padding:"2px 7px",borderRadius:6,border:`1px solid ${t.border}`}}>{c.frecuencia}</span>
                          </div>
                          <div style={{display:"flex",gap:14,flexWrap:"wrap",fontSize:11}}>
                            <span style={{color:t.sub}}>Capital: <strong style={{color:t.text}}>{fmt(c.monto)}</strong></span>
                            <span style={{color:t.sub}}>Cobrado: <strong style={{color:t.accent2}}>{fmt(c.saldoCobrado)}</strong></span>
                            <span style={{color:t.sub}}>Pendiente: <strong style={{color:"#ef4444"}}>{fmt(c.saldoPendiente)}</strong></span>
                            <span style={{color:t.sub}}>Cuota: <strong style={{color:t.text}}>{fmt(c.valorCuota)}</strong></span>
                          </div>
                        </div>
                        <button onClick={()=>setExpandidoCred(abierto?null:c.id)} style={{background:abierto?t.accent:"none",border:`1px solid ${t.accent}`,color:abierto?"#fff":t.accent,borderRadius:8,padding:"6px 12px",fontSize:11,fontWeight:700,cursor:"pointer",display:"flex",alignItems:"center",gap:4,whiteSpace:"nowrap"}}>
                          <Icon name="calendar" size={12}/>{abierto?"Ocultar":"Ver cuotas"}
                        </button>
                      </div>
                      <div style={{marginTop:10}}>
                        <div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}><span style={{fontSize:10,color:t.sub}}>{c.cuotasPagadas}/{c.cuotas} cuotas</span><span style={{fontSize:10,fontWeight:700,color:t.text}}>{pct}%</span></div>
                        <div style={{height:6,borderRadius:3,background:t.border,overflow:"hidden"}}><div style={{width:`${pct}%`,height:"100%",background:pct>=100?t.accent2:pct>50?t.accent:"#f59e0b",borderRadius:3}}/></div>
                      </div>
                    </div>
                    {abierto&&<div style={{borderTop:`1px solid ${t.border}`,padding:"12px 16px",background:t.card}}><TablaCuotas credito={c} onActualizar={actualizarCredito} t={t}/></div>}
                  </div>
                );
              })}
            </div>
          )}
        </div>
        {prodC.length>0&&(
          <div style={{background:t.card,borderRadius:12,border:`1px solid ${t.border}`,padding:"18px 20px"}}>
            <h3 style={{margin:"0 0 12px",fontSize:14,fontWeight:700,color:t.text}}>🛒 Ventas financiadas ({prodC.length})</h3>
            {prodC.map(p=>{
              const pct=Math.round((p.cuotasPagadas/p.cuotas)*100);
              const vc=p.valorCuota||Math.round(p.precioFinanciado/p.cuotas);
              return(
                <div key={p.id} style={{padding:"12px 14px",background:t.bg,borderRadius:9,border:`1px solid ${t.border}`,marginBottom:8}}>
                  <div style={{display:"flex",justifyContent:"space-between",marginBottom:6}}><div style={{display:"flex",gap:8,alignItems:"center"}}><span style={{fontWeight:700,color:t.text,fontSize:13}}>{p.producto}</span><Badge status={p.estado}/></div></div>
                  <div style={{display:"flex",gap:14,flexWrap:"wrap",fontSize:11,marginBottom:6}}>
                    <span style={{color:t.sub}}>Inversión: <strong style={{color:t.text}}>{fmt(p.inversion)}</strong></span>
                    <span style={{color:t.sub}}>Financiado: <strong style={{color:t.text}}>{fmt(p.precioFinanciado)}</strong></span>
                    <span style={{color:t.sub}}>Ganancia: <strong style={{color:t.accent2}}>{fmt(p.ganancia)}</strong></span>
                  </div>
                  <div style={{height:5,borderRadius:3,background:t.border,overflow:"hidden"}}><div style={{width:`${pct}%`,height:"100%",background:pct>=100?t.accent2:t.accent,borderRadius:3}}/></div>
                  <div style={{fontSize:10,color:t.sub,marginTop:3}}>{p.cuotasPagadas}/{p.cuotas} · {pct}%</div>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
};

// ── USUARIOS (hardcoded, admin puede agregar) ─────────────────────────────────
// Los usuarios se guardan en Supabase tabla "usuarios"
const usuarioFromDB=(r)=>({id:r.id,nombre:r.nombre,user:r.user_name,rol:r.rol||"empleado",activo:r.activo!==false,plan:r.plan||"trial",estadoSuscripcion:r.estado_suscripcion||"prueba",fechaVencimiento:r.fecha_vencimiento||null});

// ── PANEL ADMIN USUARIOS ──────────────────────────────────────────────────────
const ROLES=[
  {value:"empresario",label:"Empresario",desc:"Puede crear, editar y eliminar todo",color:"#10b981",bg:"#d1fae5"},
  {value:"administrador",label:"Administrador",desc:"Solo puede ver, no edita ni elimina",color:CELESTE,bg:"#dbeafe"},
  {value:"admin",label:"Admin total",desc:"Acceso completo incluyendo usuarios",color:"#8b5cf6",bg:"#ede9fe"},
];

const getRolInfo=(rol)=>ROLES.find(r=>r.value===rol)||{value:rol,label:rol,color:"#64748b",bg:"#f1f5f9"};

const AdminUsuarios=({t,allClients,allCreditos,allProductos,allVentasContado})=>{
  const [usuarios,setUsuarios]=useState([]);
  const [modal,setModal]=useState(false);
  const [editModal,setEditModal]=useState(false);
  const [usuarioEditando,setUsuarioEditando]=useState(null);
  const [verEmpleado,setVerEmpleado]=useState(null);
  const [form,setForm]=useState({nombre:"",user_name:"",password:"",rol:"empresario"});
  const [formEdit,setFormEdit]=useState({nombre:"",user_name:"",password:"",rol:"empresario"});
  const [loading,setLoading]=useState(false);

  useEffect(()=>{
    sb.from("usuarios").select("*").then(({data})=>{if(data)setUsuarios(data.map(usuarioFromDB));});
  },[]);

  const save=async()=>{
    if(!form.nombre||!form.user_name||!form.password)return;
    setLoading(true);
    const {data}=await sb.from("usuarios").insert({nombre:form.nombre,user_name:form.user_name,password:form.password,rol:form.rol,activo:true}).select().single();
    if(data)setUsuarios(us=>[...us,usuarioFromDB(data)]);
    setLoading(false);setModal(false);setForm({nombre:"",user_name:"",password:"",rol:"empresario"});
  };

  const abrirEdicion=(u)=>{
    setUsuarioEditando(u);
    setFormEdit({nombre:u.nombre,user_name:u.user,password:"",rol:u.rol});
    setEditModal(true);
  };

  const guardarEdicion=async()=>{
    if(!formEdit.nombre||!formEdit.user_name)return;
    setLoading(true);
    const data={nombre:formEdit.nombre,user_name:formEdit.user_name,rol:formEdit.rol};
    if(formEdit.password)data.password=formEdit.password;
    await sb.from("usuarios").update(data).eq("id",usuarioEditando.id);
    setUsuarios(us=>us.map(u=>u.id===usuarioEditando.id?{...u,nombre:formEdit.nombre,user:formEdit.user_name,rol:formEdit.rol}:u));
    setLoading(false);setEditModal(false);setUsuarioEditando(null);
  };

  const toggleActivo=async(u)=>{
    await sb.from("usuarios").update({activo:!u.activo}).eq("id",u.id);
    setUsuarios(us=>us.map(x=>x.id===u.id?{...x,activo:!x.activo}:x));
  };

  const del=async(id)=>{
    if(window.confirm("¿Eliminar usuario?")){ await sb.from("usuarios").delete().eq("id",id); setUsuarios(us=>us.filter(u=>u.id!==id)); }
  };

  const getMetricas=(uid)=>{
    const cls=(allClients||[]).filter(c=>c.usuarioId===uid);
    const crs=(allCreditos||[]).filter(c=>c.usuarioId===uid);
    const activos=crs.filter(c=>c.estado!=="Finalizado");
    const ganReal=crs.reduce((s,c)=>s+(c.ganancia/c.cuotas)*c.cuotasPagadas,0)+((allVentasContado||[]).filter(v=>v.usuario_id===uid)).reduce((s,v)=>s+v.ganancia,0);
    const morosos=cls.filter(c=>c.estado==="Moroso").length;
    return{clientes:cls.length,activos:activos.length,ganReal,morosos,crs};
  };

  const SelectorRol=({value,onChange})=>(
    <div style={{marginBottom:14}}>
      <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:8,textTransform:"uppercase"}}>Rol del usuario</label>
      <div style={{display:"grid",gap:8}}>
        {ROLES.map(r=>(
          <div key={r.value} onClick={()=>onChange(r.value)}
            style={{display:"flex",alignItems:"center",gap:12,padding:"12px 14px",borderRadius:10,border:`2px solid ${value===r.value?r.color:t.border}`,background:value===r.value?r.bg:"transparent",cursor:"pointer",transition:"all 0.15s"}}>
            <div style={{width:18,height:18,borderRadius:"50%",border:`2px solid ${r.color}`,background:value===r.value?r.color:"transparent",flexShrink:0,display:"flex",alignItems:"center",justifyContent:"center"}}>
              {value===r.value&&<div style={{width:8,height:8,borderRadius:"50%",background:"#fff"}}/>}
            </div>
            <div>
              <div style={{fontWeight:700,color:value===r.value?r.color:t.text,fontSize:13}}>{r.label}</div>
              <div style={{fontSize:11,color:t.sub}}>{r.desc}</div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );

  return(
    <div>
      {/* MODAL EDITAR USUARIO */}
      <Modal open={editModal} onClose={()=>setEditModal(false)} title={`Editar usuario — ${usuarioEditando?.nombre}`} t={t}>
        {usuarioEditando&&(
          <div>
            <Field label="Nombre completo" value={formEdit.nombre} onChange={v=>setFormEdit(f=>({...f,nombre:v}))} t={t}/>
            <Field label="Nombre de usuario" value={formEdit.user_name} onChange={v=>setFormEdit(f=>({...f,user_name:v}))} t={t}/>
            <div style={{marginBottom:14}}>
              <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:4,textTransform:"uppercase"}}>Nueva contraseña (dejá vacío para no cambiar)</label>
              <input type="password" value={formEdit.password} onChange={e=>setFormEdit(f=>({...f,password:e.target.value}))} placeholder="Nueva contraseña..."
                style={{width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
            </div>
            <SelectorRol value={formEdit.rol} onChange={v=>setFormEdit(f=>({...f,rol:v}))}/>
            <div style={{display:"flex",gap:10,justifyContent:"flex-end",marginTop:8}}>
              <button onClick={()=>setEditModal(false)} style={{padding:"9px 18px",borderRadius:8,border:`1px solid ${t.border}`,background:"none",color:t.sub,cursor:"pointer",fontWeight:600}}>Cancelar</button>
              <button onClick={guardarEdicion} disabled={loading} style={{padding:"9px 18px",borderRadius:8,border:"none",background:t.accent,color:t.onAccent,cursor:"pointer",fontWeight:700,opacity:loading?0.7:1}}>{loading?"Guardando...":"Guardar cambios"}</button>
            </div>
          </div>
        )}
      </Modal>
      {verEmpleado&&(
        <div style={{position:"fixed",inset:0,zIndex:500,display:"flex",alignItems:"stretch"}}>
          <div onClick={()=>setVerEmpleado(null)} style={{flex:1,background:"rgba(0,0,0,0.5)",backdropFilter:"blur(3px)",cursor:"pointer"}}/>
          <div style={{width:"min(580px,95vw)",background:t.bg,overflowY:"auto",boxShadow:"-8px 0 40px rgba(0,0,0,0.35)"}}>
            <div style={{background:t.card,borderBottom:`1px solid ${t.border}`,padding:"16px 20px",display:"flex",justifyContent:"space-between",alignItems:"center",position:"sticky",top:0,zIndex:10}}>
              <div><div style={{fontSize:16,fontWeight:800,color:t.text}}>{verEmpleado.nombre}</div><div style={{fontSize:12,color:t.sub}}>@{verEmpleado.user} · <span style={{color:CELESTE,fontWeight:600}}>{verEmpleado.rol}</span></div></div>
              <button onClick={()=>setVerEmpleado(null)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:8,padding:"6px 12px",cursor:"pointer",color:t.sub,fontSize:13,fontWeight:600}}>✕ Cerrar</button>
            </div>
            <div style={{padding:"20px"}}>
              {(()=>{
                const m=getMetricas(verEmpleado.id);
                return(
                  <div>
                    <h3 style={{margin:"0 0 14px",fontSize:14,fontWeight:700,color:t.text}}>📊 Métricas de {verEmpleado.nombre}</h3>
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:18}}>
                      {[{label:"Clientes",value:m.clientes,color:"#f59e0b"},{label:"Créditos activos",value:m.activos,color:CELESTE},{label:"Ganancia realizada",value:fmt(m.ganReal),color:"#8b5cf6"},{label:"Morosos",value:m.morosos,color:"#ef4444"}].map(({label,value,color})=>(
                        <div key={label} style={{background:t.card,borderRadius:10,padding:"12px 16px",border:`1px solid ${t.border}`}}>
                          <div style={{fontSize:10,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:3}}>{label}</div>
                          <div style={{fontSize:18,fontWeight:800,color}}>{value}</div>
                        </div>
                      ))}
                    </div>
                    {m.crs.length>0?(
                      <div style={{background:t.card,borderRadius:12,border:`1px solid ${t.border}`,overflow:"hidden"}}>
                        <div style={{padding:"10px 16px",background:t.bg,fontSize:12,fontWeight:700,color:t.text}}>💳 Créditos activos</div>
                        <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                          <thead><tr style={{background:t.bg}}>{["Cliente","Capital","Saldo","Estado"].map(h=><th key={h} style={{padding:"7px 12px",textAlign:"left",fontSize:10,fontWeight:700,color:t.sub,textTransform:"uppercase"}}>{h}</th>)}</tr></thead>
                          <tbody>{m.crs.filter(c=>c.estado!=="Finalizado").map(c=>(
                            <tr key={c.id} style={{borderTop:`1px solid ${t.border}`}}>
                              <td style={{padding:"8px 12px",fontWeight:600,color:t.text}}>{c.clienteNombre}</td>
                              <td style={{padding:"8px 12px",color:t.text}}>{fmt(c.monto)}</td>
                              <td style={{padding:"8px 12px",color:"#ef4444",fontWeight:700}}>{fmt(c.saldoPendiente)}</td>
                              <td style={{padding:"8px 12px"}}><span style={{fontSize:11,fontWeight:600,color:c.estado==="Al día"?"#10b981":c.estado==="Moroso"?"#ef4444":"#f59e0b"}}>{c.estado}</span></td>
                            </tr>
                          ))}</tbody>
                        </table>
                      </div>
                    ):<div style={{textAlign:"center",padding:"30px",color:t.sub,fontSize:13}}>Este empleado aún no tiene datos cargados.</div>}
                  </div>
                );
              })()}
            </div>
          </div>
        </div>
      )}
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:22}}>
        <div><h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 2px"}}>👥 Panel de Usuarios</h1><p style={{color:t.sub,margin:0,fontSize:13}}>Tocá "Ver datos" para ver las métricas de cada empleado</p></div>
        <button onClick={()=>setModal(true)} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:10,padding:"10px 18px",fontWeight:700,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}><Icon name="plus" size={15}/>Nuevo usuario</button>
      </div>
      <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,overflow:"hidden"}}>
        <table style={{width:"100%",borderCollapse:"collapse"}}>
          <thead><tr style={{background:t.bg}}>{["Nombre","Usuario","Rol","Estado","Resumen","Acciones"].map(h=><th key={h} style={{padding:"11px 15px",textAlign:"left",fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase"}}>{h}</th>)}</tr></thead>
          <tbody>
            {usuarios.map(u=>{
              const m=getMetricas(u.id);
              const rolInfo=getRolInfo(u.rol);
              return(
                <tr key={u.id} style={{borderTop:`1px solid ${t.border}`}}>
                  <td style={{padding:"12px 15px",fontWeight:600,color:t.text}}>{u.nombre}</td>
                  <td style={{padding:"12px 15px",color:t.sub,fontSize:13}}>@{u.user}</td>
                  <td style={{padding:"12px 15px"}}>
                    <div>
                      <span style={{background:rolInfo.bg,color:rolInfo.color,padding:"2px 10px",borderRadius:20,fontSize:12,fontWeight:700}}>{rolInfo.label}</span>
                      <div style={{fontSize:10,color:t.sub,marginTop:3}}>{rolInfo.desc}</div>
                    </div>
                  </td>
                  <td style={{padding:"12px 15px"}}><span style={{background:u.activo?"#d1fae5":"#fee2e2",color:u.activo?"#065f46":"#991b1b",padding:"2px 10px",borderRadius:20,fontSize:12,fontWeight:600}}>{u.activo?"Activo":"Inactivo"}</span></td>
                  <td style={{padding:"12px 15px",fontSize:12,color:t.sub}}><span style={{color:CELESTE,fontWeight:600}}>{m.clientes} clientes</span> · <span style={{color:"#8b5cf6",fontWeight:600}}>{fmt(m.ganReal)}</span></td>
                  <td style={{padding:"12px 15px"}}>
                    <div style={{display:"flex",gap:6}}>
                      <button onClick={()=>setVerEmpleado(u)} style={{background:"none",border:`1px solid ${t.accent}`,borderRadius:6,padding:"5px 10px",cursor:"pointer",color:t.accent,fontSize:11,fontWeight:700}}>Ver datos</button>
                      <button onClick={()=>abrirEdicion(u)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"5px 8px",cursor:"pointer",color:t.sub}} title="Editar usuario"><Icon name="edit" size={13}/></button>
                      <button onClick={()=>toggleActivo(u)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"5px 10px",cursor:"pointer",color:t.sub,fontSize:11,fontWeight:600}}>{u.activo?"Pausar":"Activar"}</button>
                      <button onClick={()=>del(u.id)} style={{background:"none",border:"1px solid #fca5a5",borderRadius:6,padding:"5px 8px",cursor:"pointer",color:"#ef4444"}}><Icon name="trash" size={13}/></button>
                    </div>
                  </td>
                </tr>
              );
            })}
            {usuarios.length===0&&<tr><td colSpan={6} style={{padding:"30px",textAlign:"center",color:t.sub}}>No hay usuarios creados</td></tr>}
          </tbody>
        </table>
      </div>
      <Modal open={modal} onClose={()=>setModal(false)} title="Nuevo usuario" t={t}>
        <Field label="Nombre completo *" value={form.nombre} onChange={v=>setForm(f=>({...f,nombre:v}))} t={t}/>
        <Field label="Nombre de usuario *" value={form.user_name} onChange={v=>setForm(f=>({...f,user_name:v}))} t={t} placeholder="Ej: maria123"/>
        <Field label="Contraseña *" value={form.password} onChange={v=>setForm(f=>({...f,password:v}))} t={t}/>
        <SelectorRol value={form.rol} onChange={v=>setForm(f=>({...f,rol:v}))}/>
        <div style={{display:"flex",gap:10,justifyContent:"flex-end"}}>
          <button onClick={()=>setModal(false)} style={{padding:"9px 18px",borderRadius:8,border:`1px solid ${t.border}`,background:"none",color:t.sub,cursor:"pointer",fontWeight:600}}>Cancelar</button>
          <button onClick={save} disabled={loading} style={{padding:"9px 18px",borderRadius:8,border:"none",background:t.accent,color:t.onAccent,cursor:"pointer",fontWeight:700,opacity:loading?0.7:1}}>{loading?"Guardando...":"Crear usuario"}</button>
        </div>
      </Modal>
    </div>
  );
};
// ── REPROGRAMAR COBRO (fecha y/o monto de la próxima cuota + nota) ───────────
const isoLocal=(d)=>`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;

// Chip que recuerda en la fila/tarjeta que esa cuota fue ajustada
const ChipCobroAjustado=({cuota,valorBase,t})=>{
  if(!cuota)return null;
  const v=cuota.valorCuotaEditado;
  const tieneMonto=!!v&&v!==valorBase;
  if(!cuota.reprogramada&&!tieneMonto&&!cuota.notaCobro)return null;
  const dif=tieneMonto?v-valorBase:0;
  return(
    <div style={{marginTop:5,display:"flex",gap:6,alignItems:"center",flexWrap:"wrap"}}>
      {cuota.reprogramada&&<span style={{fontSize:10,background:"#4A93D820",color:CELESTE,borderRadius:20,padding:"1px 8px",fontWeight:700}}>📅 Reprogramada{cuota.fechaOriginal?` (era ${fmtFecha(cuota.fechaOriginal)})`:""}{cuota.vecesReprog>1?` · ${cuota.vecesReprog} veces`:""}</span>}
      {tieneMonto&&<span style={{fontSize:10,background:dif>0?"#f59e0b20":"#8b5cf620",color:dif>0?"#f59e0b":"#8b5cf6",borderRadius:20,padding:"1px 8px",fontWeight:700}}>{dif>0?"Cobrar +":"Descuento −"}{fmt(Math.abs(dif))}</span>}
      {cuota.notaCobro&&<span style={{fontSize:11,color:t.sub,fontStyle:"italic"}}>“{cuota.notaCobro.length>70?cuota.notaCobro.slice(0,70)+"…":cuota.notaCobro}”</span>}
    </div>
  );
};

const ModalReprogramar=({item,onClose,setCreditos,setProductos,t})=>{
  const [fecha,setFecha]=React.useState("");
  const [monto,setMonto]=React.useState("");
  const [nota,setNota]=React.useState("");
  const [saving,setSaving]=React.useState(false);
  React.useEffect(()=>{
    if(!item)return;
    const det=item.detalleCuotas||[];
    const c=det.find(d=>d===item.proxCuota)||det.find(d=>d.num===item.proxCuota?.num);
    setFecha(c?.fechaVenc||"");
    setMonto(String(c?.valorCuotaEditado||item.valorCuota||""));
    setNota(c?.notaCobro||"");
  },[item]);
  if(!item)return null;

  const det0=item.detalleCuotas||[];
  const idx=Math.max(0,det0.findIndex(d=>d===item.proxCuota||d.num===item.proxCuota?.num));
  const cuota=det0[idx];
  if(!cuota)return null;
  const valorBase=item.valorCuota||0;
  const valorActual=cuota.valorCuotaEditado||valorBase;
  const nv=+monto||0;
  const difMonto=nv-valorActual;
  const sumarDias=(n,mes)=>{
    const d=parseFechaFlex(cuota.fechaVenc)||new Date();
    if(mes)d.setMonth(d.getMonth()+n);else d.setDate(d.getDate()+n);
    setFecha(isoLocal(d));
  };

  const guardar=async()=>{
    if(!fecha){alert("Elegí una fecha");return;}
    if(!(nv>0)){alert("El monto tiene que ser mayor a 0");return;}
    if(nv<(cuota.montoPagado||0)){alert(`Esa cuota ya tiene ${fmt(cuota.montoPagado)} pagados; el monto no puede ser menor.`);return;}
    const cambioF=fecha!==cuota.fechaVenc;
    const cambioM=nv!==valorActual;
    const textoNota=nota.trim();
    if(!cambioF&&!cambioM&&textoNota===(cuota.notaCobro||"")){onClose();return;}
    setSaving(true);
    const hoyTxt=new Date().toLocaleDateString("es-AR");
    const det=[...det0];
    det[idx]={
      ...cuota,fechaVenc:fecha,
      ...(cambioM?{valorCuotaEditado:nv}:{}),
      ...(cambioF?{fechaOriginal:cuota.fechaOriginal||cuota.fechaVenc,reprogramada:true,vecesReprog:(cuota.vecesReprog||0)+1}:{}),
      ...(textoNota?{notaCobro:textoNota}:{}),
    };
    const base=item.valorCuota;
    const totalCobrado=det.reduce((s,d)=>s+(d.montoPagado||0),0);
    const nuevoTotal=det.reduce((s,d)=>s+(d.valorCuotaEditado||base),0);
    const pendiente=det.reduce((sp,dp)=>sp+Math.max(0,(dp.valorCuotaEditado||base)-(dp.montoPagado||0)),0);
    const prox=det.filter(d=>d.estado!=="Pagada").sort((a,b)=>new Date(a.fechaVenc)-new Date(b.fechaVenc))[0];
    // Nota automática en la bitácora (se ve en Notas y en Cobros del día)
    const partes=[`📅 Cuota ${cuota.num||idx+1}:`];
    if(cambioF)partes.push(`fecha ${fmtFecha(cuota.fechaVenc)} → ${fmtFecha(fecha)}`);
    if(cambioM)partes.push(`monto ${fmt(valorActual)} → ${fmt(nv)} (${difMonto>0?"+":"−"}${fmt(Math.abs(difMonto))})`);
    let texto=partes.join(" ");
    if(textoNota)texto+=`\n${textoNota}`;
    const ahora=new Date();
    const fechaNota=ahora.toLocaleDateString("es-AR")+" "+ahora.toLocaleTimeString("es-AR",{hour:"2-digit",minute:"2-digit"});
    const notas=[{id:Date.now(),texto,fecha:fechaNota},...parseNotasOp(item.comentarios)];
    const comentarios=JSON.stringify(notas);
    const esProd=item._tipo==="producto";
    const tabla=esProd?"productos":"creditos";
    const upd={detalle_cuotas:det,saldo_pendiente:pendiente,proximo_pago:prox?.fechaVenc||"",comentarios};
    let historial;
    if(!esProd){
      upd.total_cobrar=nuevoTotal;
      historial=[...(item.historial||[]),{tipo:"reprogramacion_cobro",cuota:cuota.num||idx+1,fechaAnterior:cuota.fechaVenc,fechaNueva:fecha,valorAnterior:valorActual,valorNuevo:nv,fecha:hoyTxt}];
      upd.historial=historial;
    }
    try{
      if(navigator.onLine)await sb.from(tabla).update(upd).eq("id",item.id);
      else await agregarACola({tipo:`update_${tabla.slice(0,-1)}`,id_registro:item.id,datos:upd});
    }catch(e){}
    const patch={detalleCuotas:det,saldoCobrado:totalCobrado,saldoPendiente:pendiente,proximoPago:prox?.fechaVenc||"",comentarios,...(esProd?{}:{totalCobrar:nuevoTotal,historial})};
    if(esProd)setProductos(ps=>ps.map(x=>x.id===item.id?{...x,...patch}:x));
    else setCreditos(cs=>cs.map(x=>x.id===item.id?{...x,...patch}:x));
    setSaving(false);
    onClose();
  };

  const inp={width:"100%",padding:"10px 12px",borderRadius:8,border:`1px solid ${t.inputBorder||t.border}`,background:t.input||t.bg,color:t.text,fontSize:16,outline:"none",boxSizing:"border-box",fontFamily:"inherit"};
  const chip={background:"none",border:`1px solid ${t.border}`,color:t.sub,borderRadius:20,padding:"4px 10px",fontSize:11,fontWeight:600,cursor:"pointer"};
  return(
    <div onClick={onClose} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.55)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1000,padding:16}}>
      <div onClick={e=>e.stopPropagation()} className="cc-modal" style={{background:t.card,borderRadius:16,padding:"22px 24px",width:"94%",maxWidth:440,maxHeight:"90vh",overflowY:"auto",boxShadow:"0 24px 64px rgba(0,0,0,0.35)",border:`1px solid ${t.border}`}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:14}}>
          <div>
            <h3 style={{margin:"0 0 2px",fontSize:16,fontWeight:800,color:t.text}}>📅 Modificar cobro</h3>
            <p style={{margin:0,fontSize:12,color:t.sub}}>{item.clienteNombre}{item.producto?` · ${item.producto}`:""} · cuota {cuota.num||idx+1}</p>
          </div>
          <button onClick={onClose} style={{background:"none",border:"none",cursor:"pointer",color:t.sub,padding:4}}><Icon name="close" size={18}/></button>
        </div>

        <label style={{fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase"}}>Nueva fecha de cobro</label>
        <input type="date" value={fecha} onChange={e=>setFecha(e.target.value)} style={{...inp,margin:"5px 0 7px"}}/>
        <div style={{display:"flex",gap:6,flexWrap:"wrap",marginBottom:14}}>
          <button style={chip} onClick={()=>sumarDias(1)}>+1 día</button>
          <button style={chip} onClick={()=>sumarDias(7)}>+1 semana</button>
          <button style={chip} onClick={()=>sumarDias(15)}>+15 días</button>
          <button style={chip} onClick={()=>sumarDias(1,true)}>+1 mes</button>
        </div>

        <label style={{fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase"}}>Monto a cobrar ese día</label>
        <input type="number" inputMode="decimal" value={monto} onChange={e=>setMonto(e.target.value)} style={{...inp,margin:"5px 0 6px"}}/>
        <div style={{fontSize:12,marginBottom:14,minHeight:18,color:difMonto>0?"#f59e0b":difMonto<0?"#8b5cf6":t.sub,fontWeight:700}}>
          {difMonto===0?`Cuota actual: ${fmt(valorActual)} (sin cambios)`:difMonto>0?`+${fmt(difMonto)} de más (interés / mora)`:`−${fmt(Math.abs(difMonto))} de descuento`}
        </div>

        <label style={{fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase"}}>Nota (opcional)</label>
        <textarea value={nota} onChange={e=>setNota(e.target.value)} rows={3} placeholder="Ej: Cobrar el 20 con $5.000 extra por el atraso" style={{...inp,margin:"5px 0 16px",resize:"vertical"}}/>

        <div style={{display:"flex",gap:10,justifyContent:"flex-end"}}>
          <button onClick={onClose} style={{padding:"10px 16px",borderRadius:8,border:`1px solid ${t.border}`,background:"none",color:t.sub,cursor:"pointer",fontSize:13,fontWeight:600}}>Cancelar</button>
          <button onClick={guardar} disabled={saving} style={{padding:"10px 20px",borderRadius:8,border:"none",background:t.accent,color:t.onAccent,cursor:"pointer",fontSize:13,fontWeight:700}}>{saving?"Guardando...":"Guardar"}</button>
        </div>
        <p style={{margin:"10px 0 0",fontSize:11,color:t.sub}}>Se guarda también como nota del crédito, así el monto y la fecha te aparecen en Cobros y en Notas.</p>
      </div>
    </div>
  );
};

const Dashboard=({clients,creditos,setCreditos,productos,setProductos,ventasContado=[],idsPT=null,nPT=0,deudaPT=0,onVerPT,onDerivar,onRestablecer,t})=>{
  const [busqPagos,setBusqPagos]=useState("");
  const hoy=new Date();hoy.setHours(0,0,0,0);
  const [mesPDF,setMesPDF]=useState(hoy.getMonth()+1);
  const [anioPDF,setAnioPDF]=useState(hoy.getFullYear());
  const [tabPagos,setTabPagos]=useState("aldia");
  const [mesProy,setMesProy]=useState(null);
  const [ordenRank,setOrdenRank]=useState("ganEsp");
  const [clienteExpandido,setClienteExpandido]=useState(null);
  const [mesSel,setMesSel]=useState(hoy.getMonth()); // mes seleccionado para el panel mensual (0-11)
  const [emailBackup,setEmailBackup]=useState("");
  const [showEmailInput,setShowEmailInput]=useState(false);
  const [showWaResumen,setShowWaResumen]=useState(false);
  const [modifCobro,setModifCobro]=useState(null); // ítem cuya próxima cuota se está reprogramando
  const [waResumenTel,setWaResumenTel]=useState(()=>{try{return localStorage.getItem("cc_wa_resumen")||"";}catch{return "";}});

  const activos=creditos.filter(c=>c.estado!=="Finalizado");
  const productosActivos=productos.filter(p=>p.estado!=="Finalizado");
  // Capital en la calle = créditos + inversión en productos activos
  const plata=activos.reduce((s,c)=>s+(c.monto-c.monto*(c.cuotasPagadas/c.cuotas)),0)
    +productosActivos.reduce((s,p)=>s+(p.inversion-(p.inversion*(p.cuotasPagadas/p.cuotas))),0);
  // Por cobrar = saldo pendiente créditos + saldo pendiente productos
  const porCobrar=activos.reduce((s,c)=>s+c.saldoPendiente,0)
    +productosActivos.reduce((s,p)=>s+(p.saldoPendiente||0),0);
  // Ganancia esperada = total a cobrar - capital prestado (incluye moras editadas).
  // Las operaciones FINALIZADAS (incluye las refinanciadas) ya no esperan nada más:
  // su ganancia es lo que realmente se cobró, así no queda ganancia "fantasma" pendiente.
  const ganEsp=creditos.reduce((s,c)=>{
    if(c.estado==="Finalizado")return s+(c.saldoCobrado-(c.monto/(c.cuotas||1))*c.cuotasPagadas);
    const totalReal=(c.detalleCuotas&&c.detalleCuotas.length>0)
      ?c.detalleCuotas.reduce((ss,d)=>ss+(d.valorCuotaEditado||c.valorCuota),0)
      :c.totalCobrar;
    return s+(totalReal-c.monto);
  },0)+productos.reduce((s,p)=>{
    if(p.estado==="Finalizado")return s+(p.saldoCobrado-(p.inversion/(p.cuotas||1))*p.cuotasPagadas);
    return s+p.ganancia+(p.detalleCuotas||[]).reduce((ss,d)=>ss+(d.valorCuotaEditado?d.valorCuotaEditado-(p.valorCuota||0):0),0);
  },0);

  // Ganancia realizada = lo efectivamente cobrado - capital recuperado
  // Así si cobraste $120 en vez de $100 (mora), impacta +$20 extra
  // Si cobraste $80 en vez de $100 (descuento), impacta -$20
  const ganReal=creditos.reduce((s,c)=>{
    const capitalPorCuota=c.monto/c.cuotas;
    const capitalRecuperado=capitalPorCuota*c.cuotasPagadas;
    const gananciaReal=c.saldoCobrado-capitalRecuperado;
    return s+gananciaReal;
  },0)
    +productos.reduce((s,p)=>{
      const capitalPorCuota=p.inversion/p.cuotas;
      const capitalRecuperado=capitalPorCuota*p.cuotasPagadas;
      return s+p.saldoCobrado-capitalRecuperado;
    },0)
    +(ventasContado||[]).reduce((s,v)=>s+v.ganancia,0);
  const nMorosos=clients.filter(c=>c.estado==="Moroso").length;
  const nAlDia=clients.filter(c=>c.estado==="Al día"||c.estado==="Premium").length;
  const alertas=creditos.filter(c=>c.estado==="Moroso"||c.estado==="Atrasado");
  const COLORS=[CELESTE,"#ef4444","#f59e0b","#8b5cf6"];
  const pie=[{name:"Al día",value:nAlDia},{name:"Morosos",value:nMorosos},{name:"Atrasados",value:clients.filter(c=>c.estado==="Atrasado").length}].filter(d=>d.value>0);

  // Flujo de efectivo — usa valores reales incluyendo moras y descuentos
  const totalCobradoReal=creditos.reduce((s,c)=>s+c.saldoCobrado,0)
    +productos.reduce((s,p)=>s+p.saldoCobrado,0)
    +(ventasContado||[]).reduce((s,v)=>s+v.precio_venta,0);
  // Pendiente = saldo de operaciones ACTIVAS (cada cuota con su valor real, incluyendo moras y descuentos).
  // Las operaciones finalizadas/refinanciadas ya no cuentan, así no se duplica lo refinanciado.
  const totalPendienteReal=porCobrar;
  const flujoTotal=totalCobradoReal+totalPendienteReal;
  const capitalRecuperadoTotal=creditos.reduce((s,c)=>s+(c.monto/c.cuotas)*c.cuotasPagadas,0);
  const capitalRecuperadoProd=productos.reduce((s,p)=>s+(p.inversion/(p.cuotas||1))*p.cuotasPagadas,0);
  const interesesCobrados=Math.max(0,creditos.reduce((s,c)=>s+c.saldoCobrado,0)-capitalRecuperadoTotal)
    +Math.max(0,productos.reduce((s,p)=>s+p.saldoCobrado,0)-capitalRecuperadoProd);
  // Ajustes de cuotas (créditos + ventas financiadas):
  // moras cobradas / por cobrar (monto de más), descuentos otorgados y cobros reprogramados
  let morasCobradas=0,morasPorCobrar=0,descuentosOtorgados=0,cuotasConExtra=0,cobrosReprogramados=0;
  [...creditos,...productos].forEach(o=>{
    const act=o.estado!=="Finalizado";
    const base=o.valorCuota||0;
    (o.detalleCuotas||[]).forEach(d=>{
      if(act&&d.reprogramada&&d.estado!=="Pagada")cobrosReprogramados++;
      if(!d.valorCuotaEditado)return;
      const dif=d.valorCuotaEditado-base;
      if(dif>0){
        if(d.estado==="Pagada")morasCobradas+=dif;
        else if(act){morasPorCobrar+=dif;cuotasConExtra++;}
      }else if(dif<0&&(d.estado==="Pagada"||act))descuentosOtorgados+=-dif;
    });
  });

  // ── PAGOS: nueva lógica ──
  // Al día: vence hoy o hasta 3 días después (período de gracia)
  // Vencido: entre 4 y 15 días sin pagar
  // Moroso: más de 15 días sin pagar
  // Un cliente aparece UNA SOLA VEZ aunque tenga varias cuotas vencidas
  // Si ya pagó todas las cuotas del período → no aparece
  const [mensajeEditando,setMensajeEditando]=useState(null);
  const [showCobros,setShowCobros]=useState(false); // clienteId del que está editando
  const [mensajeTexto,setMensajeTexto]=useState({});
  const getMensaje=(c,clienteInfo)=>{
    const nombre=clienteInfo?.nombre||c.clienteNombre?.split(" ")[0]||"cliente";
    if(mensajeTexto[c.clienteId]!==undefined)return mensajeTexto[c.clienteId];
    return `Hola ${nombre}, ¿cómo estás? Te escribía el día de hoy por el pago pactado.`;
  };
  const abrirMensaje=(c,clienteInfo,e)=>{
    e.stopPropagation();
    if(mensajeEditando===c.clienteId){setMensajeEditando(null);return;}
    if(mensajeTexto[c.clienteId]===undefined){
      const nombre=clienteInfo?.nombre||c.clienteNombre?.split(" ")[0]||"cliente";
      setMensajeTexto(m=>({...m,[c.clienteId]:`Hola ${nombre}, ¿cómo estás? Te escribía el día de hoy por el pago pactado.`}));
    }
    setMensajeEditando(c.clienteId);
  };
  const enviarWA=(tel,mensaje,e)=>{
    e.stopPropagation();
    const num=`54${tel.replace(/\D/g,"")}`;
    const txt=encodeURIComponent(mensaje);
    window.open(`https://wa.me/${num}?text=${txt}`,"_blank");
    setMensajeEditando(null);
  };

  // Unificar créditos y ventas financiadas activas para la sección de Pagos
  const itemsFuentePagos=[
    ...activos.map(c=>({...c,_tipo:"credito"})),
    ...productosActivos.map(p=>({...p,monto:p.inversion,totalCobrar:p.precioFinanciado,ganancia:p.ganancia,historial:[],_tipo:"producto",_etiqueta:p.producto})),
  ];

  const itemsPagosRaw=itemsFuentePagos.map(c=>{
    const det=c.detalleCuotas||[];
    const pendientes=det.filter(d=>d.estado==="Pendiente"||d.estado==="Parcial").sort((a,b)=>new Date(a.fechaVenc)-new Date(b.fechaVenc));
    if(pendientes.length===0)return null;
    const proxCuota=pendientes[0];
    const proxFecha=proxCuota.fechaVenc?new Date(proxCuota.fechaVenc):c.proximoPago?new Date(c.proximoPago):null;
    if(proxFecha)proxFecha.setHours(0,0,0,0);
    const diffDias=proxFecha?Math.round((proxFecha-hoy)/(1000*60*60*24)):null;
    if(diffDias===null)return null;
    let cat=null;
    if(diffDias>=0&&diffDias<=3)cat="aldia";
    else if(diffDias<0&&diffDias>=-15)cat="vencido";
    else if(diffDias<-15)cat="moroso";
    else return null;
    const cuotasVencidas=det.filter(d=>(d.estado==="Pendiente"||d.estado==="Parcial")&&d.fechaVenc&&new Date(d.fechaVenc)<hoy);
    return{...c,proxFecha,diffDias,cat,proxCuota,pendientes,cuotasVencidas};
  }).filter(Boolean);

  // Cada ítem aparece por separado (crédito y venta del mismo cliente no se pisan)
  const catPrioridad={moroso:3,vencido:2,aldia:1};
  const itemsPagos=itemsPagosRaw.sort((a,b)=>catPrioridad[b.cat]-catPrioridad[a.cat]);
  const enPT=(i)=>!!(idsPT&&idsPT.has(i.clienteId));
  const qPagos=normTxt(busqPagos).trim();
  const okBusq=(i)=>!qPagos||normTxt(`${i.clienteNombre||""} ${i.producto||""}`).includes(qPagos);
  const itemsVis=itemsPagos.filter(i=>!enPT(i));
  const pagosAlDia=itemsVis.filter(i=>i.cat==="aldia"&&okBusq(i));
  const pagosPorVencer=itemsVis.filter(i=>i.cat==="vencido"&&okBusq(i));
  const pagosMorosos=itemsVis.filter(i=>i.cat==="moroso"&&okBusq(i));
  const hoyTsD=new Date();hoyTsD.setHours(0,0,0,0);
  const cobradosHoyD=[];
  [["credito",creditos],["producto",productos]].forEach(([tp,arr])=>arr.forEach(o=>(o.detalleCuotas||[]).forEach((d,i)=>{if((d.montoPagado||0)>0&&d.fechaPago){const fp=parseFechaFlex(d.fechaPago);if(fp&&fp.getTime()===hoyTsD.getTime())cobradosHoyD.push({_tipo:tp,o,idx:i,d});}})));
  const cobradosVis=cobradosHoyD.filter(x=>!qPagos||normTxt(`${x.o.clienteNombre||""} ${x.o.producto||""}`).includes(qPagos));
  const montoCobradoD=cobradosHoyD.reduce((a,x)=>a+(x.d.montoPagado||0),0);
  const faltaD=itemsVis.filter(i=>i.diffDias<=0).reduce((a,i)=>a+(i.proxCuota?.valorCuotaEditado||i.valorCuota||0),0);
  const pctD=montoCobradoD+faltaD>0?Math.round(montoCobradoD/(montoCobradoD+faltaD)*100):0;
  const tabsConfig=[
    {id:"aldia",label:"Al día",count:pagosAlDia.length,color:"#10b981",bg:"#d1fae510",border:"#10b98130"},
    {id:"vencido",label:"Vencidos",count:pagosPorVencer.length,color:"#f59e0b",bg:"#fef3c710",border:"#f59e0b30"},
    {id:"moroso",label:"Morosos",count:pagosMorosos.length,color:"#ef4444",bg:"#fee2e210",border:"#ef444430"},
    {id:"cobrados",label:"Cobrados hoy",count:cobradosHoyD.length,color:CELESTE,bg:"#0ea5e910",border:"#0ea5e930"},
  ];
  const listaActiva=tabPagos==="aldia"?pagosAlDia:tabPagos==="vencido"?pagosPorVencer:tabPagos==="cobrados"?[]:pagosMorosos;
  const tabActiva=tabsConfig.find(tab=>tab.id===tabPagos)||tabsConfig[0];

  return(
    <div>
      <div style={{marginBottom:22,display:"flex",justifyContent:"space-between",alignItems:"flex-start",flexWrap:"wrap",gap:12}}>
        <div><h1 style={{fontSize:24,fontWeight:900,color:t.text,margin:"0 0 4px",letterSpacing:"-0.5px"}}>Dashboard</h1><p style={{color:t.sub,margin:0,fontSize:14,textTransform:"capitalize"}}>{new Date().toLocaleDateString("es-AR",{weekday:"long",day:"numeric",month:"long"})}</p></div>
        <div style={{display:"flex",gap:8,flexWrap:"wrap",alignItems:"center"}}>
          {/* BACKUP EMAIL */}
          <div style={{display:"flex",gap:6,alignItems:"center",background:t.card,padding:"8px 12px",borderRadius:10,border:`1px solid ${t.border}`}}>
            {showEmailInput?(
              <>
                <input value={emailBackup} onChange={e=>setEmailBackup(e.target.value)} placeholder="tucorreo@gmail.com" type="email"
                  style={{padding:"5px 10px",borderRadius:6,border:`1px solid ${t.border}`,background:t.input,color:t.text,fontSize:12,outline:"none",width:200}}/>
                <button onClick={()=>{if(!emailBackup){alert("Ingresá tu email");return;}backupPorEmail(creditos,clients,productos,ventasContado,emailBackup);setShowEmailInput(false);}}
                  style={{background:CELESTE,color:"#0B1F2E",border:"none",borderRadius:6,padding:"5px 12px",fontSize:12,fontWeight:700,cursor:"pointer"}}>
                  💾 Enviar
                </button>
                <button onClick={()=>setShowEmailInput(false)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"5px 8px",fontSize:11,cursor:"pointer",color:t.sub}}>✕</button>
              </>
            ):(
              <button onClick={()=>setShowEmailInput(true)}
                style={{background:"none",border:"none",cursor:"pointer",color:CELESTE,fontSize:12,fontWeight:700,display:"flex",alignItems:"center",gap:5}}>
                💾 Backup por email
              </button>
            )}
          </div>
          {/* REPORTE PDF */}
          <div style={{display:"flex",gap:8,alignItems:"center",background:t.card,padding:"10px 14px",borderRadius:12,border:`1px solid ${t.border}`}}>
            <span style={{fontSize:12,color:t.sub,fontWeight:600}}>Reporte:</span>
            <select value={mesPDF} onChange={e=>setMesPDF(+e.target.value)} style={{padding:"5px 8px",borderRadius:6,border:`1px solid ${t.border}`,background:t.input,color:t.text,fontSize:12,outline:"none"}}>
              {["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"].map((m,i)=><option key={i} value={i+1}>{m}</option>)}
            </select>
            <select value={anioPDF} onChange={e=>setAnioPDF(+e.target.value)} style={{padding:"5px 8px",borderRadius:6,border:`1px solid ${t.border}`,background:t.input,color:t.text,fontSize:12,outline:"none"}}>
              {[2024,2025,2026,2027].map(a=><option key={a} value={a}>{a}</option>)}
            </select>
            <button onClick={()=>generateReporteMensual(creditos,clients,productos,mesPDF,anioPDF,ventasContado)} style={{background:"#ef4444",color:"#fff",border:"none",borderRadius:8,padding:"7px 14px",fontWeight:700,fontSize:12,cursor:"pointer",display:"flex",alignItems:"center",gap:5}}>
              <Icon name="pdf" size={14}/>Generar PDF
            </button>
          </div>
        </div>
      </div>

      {alertas.length>0&&<div style={{background:"#fef3c7",border:"1px solid #fcd34d",borderRadius:12,padding:"12px 18px",marginBottom:20,display:"flex",gap:10,alignItems:"center"}}><Icon name="alert" size={18}/><span style={{color:"#92400e",fontSize:13,fontWeight:600}}>{alertas.length} crédito(s) requieren atención.</span></div>}
      {clients.length===0&&<div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"40px",textAlign:"center",marginBottom:20}}><div style={{fontSize:36,marginBottom:12}}>🚀</div><div style={{fontSize:16,fontWeight:700,color:t.text,marginBottom:6}}>¡Bienvenido a ControlCredit!</div><div style={{fontSize:13,color:t.sub}}>Empezá agregando tu primer cliente.</div></div>}

      <RingCobro cobrado={totalCobradoReal} pendiente={totalPendienteReal} calle={plata} ganancia={ganReal} t={t}/>
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(190px,1fr))",gap:14,marginBottom:20}}>
        <MetricCard label="Plata en la calle" value={fmt(plata)} icon="coin" color={CELESTE} sub="Capital no recuperado" t={t}/>
        <MetricCard label="Por cobrar" value={fmt(porCobrar)} icon="cartera" color="#10b981" t={t}/>
        <MetricCard label="Ganancia esperada" value={fmt(ganEsp-ganReal)} icon="creditos" color="#8b5cf6" sub="Ganancia pendiente" t={t}/>
        <MetricCard label="Ganancia realizada" value={fmt(ganReal)} icon="check" color="#10b981" t={t}/>
        <MetricCard label="Total clientes" value={clients.length} icon="users" color="#f59e0b" t={t}/>
        <MetricCard label="Morosos" value={nMorosos} icon="alert" color="#ef4444" t={t}/>
        <MetricCard label="Créditos activos" value={activos.length} icon="creditos" color={CELESTE} t={t}/>
        <MetricCard label="Prod. activos" value={productosActivos.length} icon="productos" color="#10b981" t={t}/>
      </div>

      {/* ── PANEL MENSUAL ── */}
      {(()=>{
        const MESES=["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"];
        const MESES_CORTO=["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"];
        const anioSel=hoy.getFullYear();
        const desde=`${anioSel}-${String(mesSel+1).padStart(2,"0")}-01`;
        const ultimoDiaMes=new Date(anioSel,mesSel+1,0).getDate();
        const hasta=`${anioSel}-${String(mesSel+1).padStart(2,"0")}-${String(ultimoDiaMes).padStart(2,"0")}`;
        // convierte fechaPago "dd/mm/yyyy" a ISO para comparar
        const pagoEnMes=(fp)=>{
          if(!fp)return false;
          const p=fp.split("/");
          if(p.length<3)return false;
          const iso=`${p[2]}-${p[1].padStart(2,"0")}-${p[0].padStart(2,"0")}`;
          return iso>=desde&&iso<=hasta;
        };

        // ── RECAUDADO EN EL MES (cuotas efectivamente pagadas ese mes) ──
        let recaudadoMes=0, capitalRecuperadoMes=0, gananciaMes=0, morasMes=0, descuentosMes=0, cuotasCobradas=0;
        [...creditos,...productos].forEach(o=>{
          const esProd=o.inversion!==undefined;
          const capitalTotal=esProd?o.inversion:o.monto;
          const capitalPorCuota=capitalTotal/(o.cuotas||1);
          const valorCuotaBase=o.valorCuota||0;
          (o.detalleCuotas||[]).forEach(d=>{
            if(d.estado==="Pagada"&&pagoEnMes(d.fechaPago)){
              recaudadoMes+=d.montoPagado||0;
              capitalRecuperadoMes+=capitalPorCuota;
              gananciaMes+=(d.montoPagado||0)-capitalPorCuota;
              const extra=(d.valorCuotaEditado||valorCuotaBase)-valorCuotaBase;
              if(extra>0)morasMes+=Math.min(extra,d.montoPagado||0);
              else if(extra<0)descuentosMes+=-extra;
              cuotasCobradas++;
            }
          });
        });
        // ventas de contado del mes
        const ventasMesContado=(ventasContado||[]).filter(v=>v.fecha>=desde&&v.fecha<=hasta);
        const recaudadoContado=ventasMesContado.reduce((s,v)=>s+(v.precio_venta||0),0);
        const gananciaContado=ventasMesContado.reduce((s,v)=>s+(v.ganancia||0),0);
        recaudadoMes+=recaudadoContado;
        gananciaMes+=gananciaContado;

        // ── COLOCADO EN EL MES (créditos/ventas otorgados ese mes) ──
        const credsMes=creditos.filter(c=>c.fechaOtorg>=desde&&c.fechaOtorg<=hasta);
        const prodsMes=productos.filter(p=>p.fechaOtorg&&p.fechaOtorg>=desde&&p.fechaOtorg<=hasta);
        const capitalColocado=credsMes.reduce((s,c)=>s+c.monto,0)+prodsMes.reduce((s,p)=>s+p.inversion,0);
        const clientesNuevosMes=clients.filter(c=>{
          // si el cliente tiene su primer crédito/producto en este mes cuenta como nuevo
          const suPrimera=[...creditos,...productos].filter(o=>o.clienteId===c.id).map(o=>o.fechaOtorg).filter(Boolean).sort()[0];
          return suPrimera&&suPrimera>=desde&&suPrimera<=hasta;
        }).length;
        const nuevasOps=credsMes.length+prodsMes.length+ventasMesContado.length;

        // ── STOCK: capital todavía en la calle de lo colocado este mes ──
        const capitalEnStockMes=credsMes.reduce((s,c)=>s+(c.monto-(c.monto*(c.cuotasPagadas/c.cuotas))),0)
          +prodsMes.reduce((s,p)=>s+(p.inversion-(p.inversion*(p.cuotasPagadas/p.cuotas))),0);

        const esMesActual=mesSel===hoy.getMonth();

        return(
          <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"20px 24px",marginBottom:20}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16,flexWrap:"wrap",gap:10}}>
              <div>
                <h3 style={{margin:"0 0 3px",fontSize:16,fontWeight:800,color:t.text}}>📅 Resumen mensual — {MESES[mesSel]} {anioSel}</h3>
                <p style={{margin:0,fontSize:12,color:t.sub}}>Movimientos que pasaron solo en este mes {esMesActual&&<span style={{color:t.accent,fontWeight:700}}>· mes actual</span>}</p>
              </div>
            </div>

            {/* Selector de 12 meses */}
            <div style={{display:"flex",gap:6,flexWrap:"wrap",marginBottom:18}}>
              {MESES_CORTO.map((m,i)=>(
                <button key={i} onClick={()=>setMesSel(i)}
                  style={{padding:"7px 12px",borderRadius:8,border:`1px solid ${mesSel===i?t.accent:t.border}`,background:mesSel===i?t.accent:"transparent",color:mesSel===i?"#fff":t.sub,fontWeight:mesSel===i?700:500,fontSize:12,cursor:"pointer",transition:"all 0.15s",minWidth:44}}>
                  {m}{i===hoy.getMonth()&&<span style={{fontSize:8,marginLeft:2}}>•</span>}
                </button>
              ))}
            </div>

            {/* Métricas del mes */}
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(180px,1fr))",gap:12}}>
              <div style={{background:"#10b98115",borderRadius:12,padding:"14px 18px",border:"1px solid #10b98130"}}>
                <div style={{fontSize:10,color:"#10b981",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>💰 Recaudado en el mes</div>
                <div style={{fontSize:20,fontWeight:900,color:"#10b981"}}>{fmt(recaudadoMes)}</div>
                <div style={{fontSize:11,color:t.sub,marginTop:2}}>{cuotasCobradas} cuota{cuotasCobradas!==1?"s":""} cobrada{cuotasCobradas!==1?"s":""}{recaudadoContado>0?` + contado`:""}</div>
              </div>

              <div style={{background:"#8b5cf615",borderRadius:12,padding:"14px 18px",border:"1px solid #8b5cf630"}}>
                <div style={{fontSize:10,color:"#8b5cf6",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>📈 Ganancia del mes</div>
                <div style={{fontSize:20,fontWeight:900,color:"#8b5cf6"}}>{fmt(gananciaMes)}</div>
                <div style={{fontSize:11,color:t.sub,marginTop:2}}>Intereses ya realizados</div>
              </div>

              <div style={{background:"#4A93D815",borderRadius:12,padding:"14px 18px",border:"1px solid #4A93D830"}}>
                <div style={{fontSize:10,color:CELESTE,fontWeight:700,textTransform:"uppercase",marginBottom:4}}>🏦 Capital recuperado</div>
                <div style={{fontSize:20,fontWeight:900,color:t.text}}>{fmt(capitalRecuperadoMes)}</div>
                <div style={{fontSize:11,color:t.sub,marginTop:2}}>Tu plata que volvió</div>
              </div>

              <div style={{background:"#f59e0b15",borderRadius:12,padding:"14px 18px",border:"1px solid #f59e0b30"}}>
                <div style={{fontSize:10,color:"#f59e0b",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>📤 Capital colocado</div>
                <div style={{fontSize:20,fontWeight:900,color:t.text}}>{fmt(capitalColocado)}</div>
                <div style={{fontSize:11,color:t.sub,marginTop:2}}>{nuevasOps} operación{nuevasOps!==1?"es":""} nueva{nuevasOps!==1?"s":""}</div>
              </div>

              <div style={{background:"#ef444415",borderRadius:12,padding:"14px 18px",border:"1px solid #ef444430"}}>
                <div style={{fontSize:10,color:"#ef4444",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>📦 Capital en stock del mes</div>
                <div style={{fontSize:20,fontWeight:900,color:t.text}}>{fmt(capitalEnStockMes)}</div>
                <div style={{fontSize:11,color:t.sub,marginTop:2}}>De lo colocado en {MESES_CORTO[mesSel]}, sin volver</div>
              </div>

              {morasMes>0&&(
                <div style={{background:"#f59e0b15",borderRadius:12,padding:"14px 18px",border:"1px solid #f59e0b30"}}>
                  <div style={{fontSize:10,color:"#f59e0b",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>⚠️ Moras cobradas</div>
                  <div style={{fontSize:20,fontWeight:900,color:"#f59e0b"}}>{fmt(morasMes)}</div>
                  <div style={{fontSize:11,color:t.sub,marginTop:2}}>Extra por atrasos</div>
                </div>
              )}

              {descuentosMes>0&&(
                <div style={{background:"#8b5cf615",borderRadius:12,padding:"14px 18px",border:"1px solid #8b5cf630"}}>
                  <div style={{fontSize:10,color:"#8b5cf6",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>🏷 Descuentos del mes</div>
                  <div style={{fontSize:20,fontWeight:900,color:"#8b5cf6"}}>{fmt(descuentosMes)}</div>
                  <div style={{fontSize:11,color:t.sub,marginTop:2}}>Cuotas cobradas por menos</div>
                </div>
              )}

              <div style={{background:t.bg,borderRadius:12,padding:"14px 18px",border:`1px solid ${t.border}`}}>
                <div style={{fontSize:10,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:4}}>👥 Clientes nuevos</div>
                <div style={{fontSize:20,fontWeight:900,color:t.text}}>{clientesNuevosMes}</div>
                <div style={{fontSize:11,color:t.sub,marginTop:2}}>Primera operación en el mes</div>
              </div>
            </div>

            {recaudadoMes===0&&capitalColocado===0&&(
              <div style={{textAlign:"center",padding:"14px 0 4px",color:t.sub,fontSize:12}}>Sin movimientos registrados en {MESES[mesSel]} {anioSel}</div>
            )}
          </div>
        );
      })()}

      {/* FLUJO DE EFECTIVO */}
      {creditos.length>0&&(
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"20px 24px",marginBottom:20}}>
          <h3 style={{margin:"0 0 14px",fontSize:16,fontWeight:800,color:t.text}}>💵 Flujo de Efectivo</h3>
          <p style={{margin:"0 0 16px",fontSize:12,color:t.sub}}>Capital + intereses que circulan en tu negocio</p>
          <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(180px,1fr))",gap:12,marginBottom:16}}>
            <div style={{background:"#4A93D818",borderRadius:12,padding:"14px 18px",border:"1px solid #4A93D830"}}>
              <div style={{fontSize:10,color:CELESTE,fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Total flujo proyectado</div>
              <div style={{fontSize:20,fontWeight:900,color:t.text}}>{fmt(flujoTotal)}</div>
              <div style={{fontSize:11,color:t.sub,marginTop:2}}>Capital + intereses totales</div>
            </div>
            <div onClick={()=>setShowCobros(true)} style={{background:"#10b98118",borderRadius:12,padding:"14px 18px",border:"1px solid #10b98130",cursor:"pointer",transition:"all 0.15s"}}
              onMouseEnter={e=>e.currentTarget.style.background="#10b98128"}
              onMouseLeave={e=>e.currentTarget.style.background="#10b98118"}>
              <div style={{fontSize:10,color:"#10b981",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Ya cobrado 👆</div>
              <div style={{fontSize:20,fontWeight:900,color:"#10b981"}}>{fmt(totalCobradoReal)}</div>
              <div style={{fontSize:11,color:t.sub,marginTop:2}}>Tocá para ver historial</div>
            </div>
            <div style={{background:"#ef444418",borderRadius:12,padding:"14px 18px",border:"1px solid #ef444430"}}>
              <div style={{fontSize:10,color:"#ef4444",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Pendiente de cobrar</div>
              <div style={{fontSize:20,fontWeight:900,color:"#ef4444"}}>{fmt(totalPendienteReal)}</div>
              <div style={{fontSize:11,color:t.sub,marginTop:2}}>Falta recibir</div>
            </div>
            <div style={{background:"#8b5cf618",borderRadius:12,padding:"14px 18px",border:"1px solid #8b5cf630"}}>
              <div style={{fontSize:10,color:"#8b5cf6",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Intereses cobrados</div>
              <div style={{fontSize:20,fontWeight:900,color:"#8b5cf6"}}>{fmt(interesesCobrados)}</div>
              <div style={{fontSize:11,color:t.sub,marginTop:2}}>Ganancia ya realizada</div>
            </div>
            {morasCobradas>0&&<div style={{background:"#f59e0b18",borderRadius:12,padding:"14px 18px",border:"1px solid #f59e0b30"}}>
              <div style={{fontSize:10,color:"#f59e0b",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Moras cobradas</div>
              <div style={{fontSize:20,fontWeight:900,color:"#f59e0b"}}>{fmt(morasCobradas)}</div>
              <div style={{fontSize:11,color:t.sub,marginTop:2}}>Intereses por atrasos</div>
            </div>}
            {morasPorCobrar>0&&<div style={{background:"#f9731618",borderRadius:12,padding:"14px 18px",border:"1px solid #f9731630"}}>
              <div style={{fontSize:10,color:"#f97316",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Extras por cobrar</div>
              <div style={{fontSize:20,fontWeight:900,color:"#f97316"}}>{fmt(morasPorCobrar)}</div>
              <div style={{fontSize:11,color:t.sub,marginTop:2}}>{cuotasConExtra} cuota{cuotasConExtra!==1?"s":""} con monto aumentado</div>
            </div>}
            {descuentosOtorgados>0&&<div style={{background:"#8b5cf618",borderRadius:12,padding:"14px 18px",border:"1px solid #8b5cf630"}}>
              <div style={{fontSize:10,color:"#8b5cf6",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Descuentos otorgados</div>
              <div style={{fontSize:20,fontWeight:900,color:"#8b5cf6"}}>{fmt(descuentosOtorgados)}</div>
              <div style={{fontSize:11,color:t.sub,marginTop:2}}>Plata que dejaste de cobrar</div>
            </div>}
            {cobrosReprogramados>0&&<div style={{background:"#4A93D818",borderRadius:12,padding:"14px 18px",border:"1px solid #4A93D830"}}>
              <div style={{fontSize:10,color:CELESTE,fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Cobros reprogramados</div>
              <div style={{fontSize:20,fontWeight:900,color:CELESTE}}>{cobrosReprogramados}</div>
              <div style={{fontSize:11,color:t.sub,marginTop:2}}>Con fecha modificada, pendientes</div>
            </div>}
          </div>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:5}}><span style={{fontSize:12,color:t.sub,fontWeight:600}}>Progreso de cobro</span><span style={{fontSize:13,fontWeight:800,color:t.text}}>{flujoTotal>0?Math.round((totalCobradoReal/flujoTotal)*100):0}%</span></div>
          <div style={{height:10,borderRadius:5,background:t.border,overflow:"hidden"}}><div style={{width:`${flujoTotal>0?(totalCobradoReal/flujoTotal)*100:0}%`,height:"100%",background:"linear-gradient(90deg,#4A93D8,#10b981)",borderRadius:5}}/></div>
          <div style={{display:"flex",justifyContent:"space-between",marginTop:4,fontSize:11,color:t.sub}}><span>Cobrado: {fmt(totalCobradoReal)}</span><span>Pendiente: {fmt(totalPendienteReal)}</span></div>
        </div>
      )}

      <ModalReprogramar item={modifCobro} onClose={()=>setModifCobro(null)} setCreditos={setCreditos} setProductos={setProductos} t={t}/>

      {/* PANEL HISTORIAL DE COBROS */}
      {showCobros&&(
        <div style={{position:"fixed",inset:0,zIndex:500,display:"flex",alignItems:"stretch"}}>
          <div onClick={()=>setShowCobros(false)} style={{flex:1,background:"rgba(0,0,0,0.5)",backdropFilter:"blur(3px)",cursor:"pointer"}}/>
          <div style={{width:"min(580px,95vw)",background:t.bg,overflowY:"auto",boxShadow:"-8px 0 40px rgba(0,0,0,0.35)",display:"flex",flexDirection:"column"}}>
            {/* Header */}
            <div style={{background:t.card,borderBottom:`1px solid ${t.border}`,padding:"18px 22px",display:"flex",justifyContent:"space-between",alignItems:"center",position:"sticky",top:0,zIndex:10}}>
              <div>
                <div style={{fontSize:17,fontWeight:800,color:t.text}}>💰 Historial de cobros</div>
                <div style={{fontSize:12,color:t.sub,marginTop:2}}>Total cobrado: <strong style={{color:"#10b981"}}>{fmt(totalCobradoReal)}</strong></div>
              </div>
              <button onClick={()=>setShowCobros(false)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:8,padding:"6px 14px",cursor:"pointer",color:t.sub,fontSize:13,fontWeight:600}}>✕ Cerrar</button>
            </div>
            <div style={{padding:"18px",flex:1}}>
              {(()=>{
                // Recopilar todos los pagos de todos los créditos
                const pagos=[];
                creditos.forEach(c=>{
                  (c.detalleCuotas||[]).forEach(d=>{
                    if(d.estado==="Pagada"&&d.montoPagado>0){
                      pagos.push({
                        cliente:c.clienteNombre,
                        tipo:"Crédito",
                        cuota:d.num,
                        monto:d.montoPagado,
                        fechaPago:d.fechaPago||"—",
                        fechaVenc:d.fechaVenc,
                        anticipo:d.valorCuotaEditado&&d.montoPagado<(d.valorCuotaEditado||c.valorCuota),
                        mora:d.valorCuotaEditado&&d.montoPagado>(c.valorCuota),
                      });
                    }
                  });
                });
                productos.forEach(p=>{
                  (p.detalleCuotas||[]).forEach(d=>{
                    if(d.estado==="Pagada"&&d.montoPagado>0){
                      pagos.push({
                        cliente:p.clienteNombre,
                        tipo:"Venta",
                        cuota:d.num,
                        monto:d.montoPagado,
                        fechaPago:d.fechaPago||"—",
                        fechaVenc:d.fechaVenc,
                        anticipo:false,mora:false,
                      });
                    }
                  });
                });
                ventasContado.forEach(v=>{
                  pagos.push({
                    cliente:v.cliente_nombre||"—",
                    tipo:"Contado",
                    cuota:null,
                    monto:v.precio_venta,
                    fechaPago:fmtFecha(v.fecha),
                    fechaVenc:null,
                    anticipo:false,mora:false,
                    producto:v.producto,
                  });
                });

                // Ordenar por fecha de pago más reciente
                pagos.sort((a,b)=>{
                  const fa=a.fechaPago&&a.fechaPago!=="—"?a.fechaPago.split("/").reverse().join("-"):"";
                  const fb=b.fechaPago&&b.fechaPago!=="—"?b.fechaPago.split("/").reverse().join("-"):"";
                  return fb.localeCompare(fa);
                });

                if(pagos.length===0)return(
                  <div style={{textAlign:"center",padding:"60px 0",color:t.sub}}>
                    <div style={{fontSize:40,marginBottom:12}}>💸</div>
                    <div style={{fontSize:14}}>No hay cobros registrados todavía</div>
                  </div>
                );

                // Agrupar por fecha
                const porFecha={};
                pagos.forEach(p=>{
                  const key=p.fechaPago||"Sin fecha";
                  if(!porFecha[key])porFecha[key]=[];
                  porFecha[key].push(p);
                });

                return Object.entries(porFecha).map(([fecha,ps])=>(
                  <div key={fecha} style={{marginBottom:20}}>
                    <div style={{fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:8,display:"flex",justifyContent:"space-between",alignItems:"center"}}>
                      <span>📅 {fecha}</span>
                      <span style={{color:"#10b981",fontWeight:800}}>{fmt(ps.reduce((s,p)=>s+p.monto,0))}</span>
                    </div>
                    <div style={{display:"grid",gap:8}}>
                      {ps.map((p,i)=>(
                        <div key={i} style={{background:t.card,borderRadius:10,padding:"12px 16px",border:`1px solid ${t.border}`,display:"flex",justifyContent:"space-between",alignItems:"center"}}>
                          <div>
                            <div style={{fontWeight:700,color:t.text,fontSize:13}}>{p.cliente}</div>
                            <div style={{fontSize:11,color:t.sub,marginTop:2,display:"flex",gap:8,flexWrap:"wrap"}}>
                              <span style={{background:p.tipo==="Crédito"?"#dbeafe":p.tipo==="Venta"?"#d1fae5":"#fef3c7",color:p.tipo==="Crédito"?"#1e40af":p.tipo==="Venta"?"#065f46":"#92400e",padding:"1px 7px",borderRadius:20,fontWeight:600,fontSize:10}}>{p.tipo}</span>
                              {p.cuota&&<span>Cuota {p.cuota}</span>}
                              {p.producto&&<span>{p.producto}</span>}
                              {p.anticipo&&<span style={{color:"#8b5cf6",fontWeight:600}}>🎁 Con descuento</span>}
                              {p.mora&&<span style={{color:"#f59e0b",fontWeight:600}}>⚠️ Con mora</span>}
                            </div>
                          </div>
                          <div style={{textAlign:"right"}}>
                            <div style={{fontSize:16,fontWeight:900,color:"#10b981"}}>{fmt(p.monto)}</div>
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                ));
              })()}
            </div>
          </div>
        </div>
      )}
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,marginBottom:20,overflow:"hidden"}}>
          <div style={{padding:"18px 22px 0"}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",flexWrap:"wrap",gap:10,marginBottom:14}}>
              <h3 style={{margin:0,fontSize:16,fontWeight:800,color:t.text}}>💳 Pagos</h3>
              {/* Botón enviar resumen por WhatsApp */}
              <div style={{display:"flex",gap:6,alignItems:"center"}}>
                {showWaResumen?(
                  <>
                    <input value={waResumenTel} onChange={e=>setWaResumenTel(e.target.value)} placeholder="Ej: 5492211234567" type="tel"
                      style={{padding:"7px 10px",borderRadius:8,border:`1px solid ${t.border}`,background:t.input,color:t.text,fontSize:13,outline:"none",width:170}}/>
                    <button onClick={()=>{
                      if(!waResumenTel.trim()){alert("Ingresá un número de WhatsApp");return;}
                      try{localStorage.setItem("cc_wa_resumen",waResumenTel.trim());}catch(e){}
                      // Armar el mensaje con la lista activa
                      const nombreTab=tabPagos==="aldia"?"AL DÍA (próximos 3 días)":tabPagos==="vencido"?"VENCIDOS":"MOROSOS";
                      const emoji=tabPagos==="aldia"?"🟢":tabPagos==="vencido"?"🟡":"🔴";
                      let msg=`${emoji} *ESTADO DE CUENTAS — ${nombreTab}*\n📅 ${new Date().toLocaleDateString("es-AR")}\n\n`;
                      if(listaActiva.length===0){msg+="Sin clientes en esta categoría.";}
                      else{
                        listaActiva.forEach((c,i)=>{
                          const cuota=c.proxCuota?.valorCuotaEditado||c.valorCuota;
                          const dias=c.diffDias===0?"vence hoy":c.diffDias>0?`en ${c.diffDias} día(s)`:`venció hace ${Math.abs(c.diffDias)} día(s)`;
                          const tel=clients.find(cl=>cl.id===c.clienteId)?.tel||"";
                          msg+=`${i+1}. *${c.clienteNombre}*\n   💵 Cuota: ${fmt(cuota)} · Saldo: ${fmt(c.saldoPendiente)}\n   📆 ${c.frecuencia} · ${dias}${tel?`\n   📱 ${tel}`:""}\n\n`;
                        });
                        const totalSaldo=listaActiva.reduce((s,c)=>s+(c.saldoPendiente||0),0);
                        const totalCuotas=listaActiva.reduce((s,c)=>s+(c.proxCuota?.valorCuotaEditado||c.valorCuota||0),0);
                        msg+=`━━━━━━━━━━━━\n📊 *TOTALES*\n👥 ${listaActiva.length} cliente(s)\n💰 A cobrar: ${fmt(totalCuotas)}\n📌 Saldo total: ${fmt(totalSaldo)}`;
                      }
                      const num=waResumenTel.replace(/\D/g,"");
                      window.open(`https://wa.me/${num}?text=${encodeURIComponent(msg)}`,"_blank");
                      setShowWaResumen(false);
                    }} style={{background:"#25D366",color:"#fff",border:"none",borderRadius:8,padding:"7px 12px",fontSize:12,fontWeight:700,cursor:"pointer",whiteSpace:"nowrap"}}>Enviar</button>
                    <button onClick={()=>setShowWaResumen(false)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:8,padding:"7px 9px",fontSize:12,cursor:"pointer",color:t.sub}}>✕</button>
                  </>
                ):(
                  <button onClick={()=>setShowWaResumen(true)}
                    style={{display:"flex",alignItems:"center",gap:6,background:"#25D366",color:"#fff",border:"none",borderRadius:8,padding:"8px 14px",fontSize:12,fontWeight:700,cursor:"pointer"}}>
                    <Icon name="whatsapp" size={15}/>Enviar resumen
                  </button>
                )}
              </div>
            </div>
            {nPT>0&&(
              <button onClick={()=>onVerPT&&onVerPT()} style={{width:"100%",display:"flex",alignItems:"center",gap:10,background:"#f59e0b1f",border:"1px solid #f59e0b66",borderRadius:12,padding:"9px 14px",marginBottom:12,cursor:"pointer",textAlign:"left",color:t.text}}>
                <span style={{fontSize:16}}>🚩</span>
                <span style={{flex:1,fontSize:13}}><b>{nPT} cliente{nPT!==1?"s":""} en Por trabajar</b> <span style={{color:t.sub,fontSize:12}}>· {fmt(deudaPT)} vencidos · clic para verlos</span></span>
                <span style={{color:t.sub}}>›</span>
              </button>
            )}
            <div style={{display:"flex",gap:14,alignItems:"center",flexWrap:"wrap",marginBottom:12}}>
              <div style={{flex:"1 1 260px",minWidth:220}}>
                <div style={{display:"flex",justifyContent:"space-between",fontSize:12,color:t.sub,marginBottom:4}}><span>Cobrado hoy <b style={{color:"#10b981",fontSize:15}}>{fmt(montoCobradoD)}</b></span><span>{pctD}% · falta {fmt(faltaD)}</span></div>
                <div style={{height:8,background:t.bg,borderRadius:8,overflow:"hidden"}}><div style={{width:`${pctD}%`,height:"100%",background:"#10b981",borderRadius:8}}/></div>
              </div>
              <input value={busqPagos} onChange={e=>setBusqPagos(e.target.value)} placeholder="🔎 Buscar cliente" style={{flex:"0 1 220px",padding:"8px 12px",borderRadius:10,border:`1px solid ${t.border}`,background:t.input,color:t.text,fontSize:13,outline:"none"}}/>
            </div>
            <div style={{display:"flex",gap:0,borderBottom:`1px solid ${t.border}`}}>
              {tabsConfig.map(tab=>(
                <button key={tab.id} onClick={()=>setTabPagos(tab.id)}
                  style={{display:"flex",alignItems:"center",gap:7,padding:"10px 20px",border:"none",borderBottom:tabPagos===tab.id?`3px solid ${tab.color}`:"3px solid transparent",background:"transparent",cursor:"pointer",fontWeight:tabPagos===tab.id?700:500,fontSize:13,color:tabPagos===tab.id?tab.color:t.sub,transition:"all 0.15s"}}>
                  <span style={{width:22,height:22,borderRadius:"50%",background:tabPagos===tab.id?tab.color:`${tab.color}40`,color:tabPagos===tab.id?"#fff":tab.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:11,fontWeight:900}}>{tab.count}</span>
                  {tab.label}
                </button>
              ))}
            </div>
          </div>
          <div style={{padding:"16px 22px",maxHeight:400,overflowY:"auto"}}>
            {tabPagos==="cobrados"?(
              cobradosVis.length===0?(
                <div style={{textAlign:"center",padding:"28px 0",color:t.sub,fontSize:13}}>Todavía no se cobró nada hoy</div>
              ):(
                <div style={{display:"grid",gap:8}}>
                  {cobradosVis.map(x=>(
                    <div key={`${x._tipo}-${x.o.id}-${x.idx}`} style={{display:"flex",alignItems:"center",gap:12,flexWrap:"wrap",padding:"12px 16px",borderRadius:10,border:"1px solid #10b98130",background:"#d1fae510"}}>
                      <div style={{flex:1,minWidth:160}}>
                        <div style={{fontWeight:700,color:t.text,fontSize:14}}>{x.o.clienteNombre} <span style={{fontSize:10,background:x._tipo==="producto"?"#8b5cf6":CELESTE,color:x._tipo==="producto"?"#fff":"#0B1F2E",borderRadius:20,padding:"1px 7px",fontWeight:700}}>{x._tipo==="producto"?`🛒 ${x.o.producto||"Venta"}`:"💳 Crédito"}</span></div>
                        <div style={{fontSize:11,color:t.sub,marginTop:2}}>Cuota {x.d.num||x.idx+1} de {x.o.cuotas}{x.d.estado==="Parcial"?" · pago parcial":""} · pagó hoy</div>
                      </div>
                      <span style={{fontSize:16,fontWeight:900,color:"#10b981"}}>{fmt(x.d.montoPagado)}</span>
                      <button onClick={()=>{if(window.confirm(`¿Restablecer la cuota ${x.d.num||x.idx+1} de ${x.o.clienteNombre}? Vuelve a Pendiente.`)&&onRestablecer)onRestablecer(x);}} style={{background:"none",border:"1px solid #f59e0b",color:"#f59e0b",borderRadius:8,padding:"6px 12px",fontWeight:700,fontSize:12,cursor:"pointer"}}>↩ Restablecer</button>
                    </div>
                  ))}
                </div>
              )
            ):listaActiva.length===0?(
              <div style={{textAlign:"center",padding:"28px 0",color:t.sub}}>
                <div style={{fontSize:32,marginBottom:8}}>{tabPagos==="aldia"?"✅":tabPagos==="vencido"?"⏰":"🎉"}</div>
                <div style={{fontSize:13,fontWeight:600,color:t.text}}>
                  {tabPagos==="aldia"?"Ningún cliente paga hoy ni en los próximos 3 días":tabPagos==="vencido"?"No hay pagos vencidos":"No hay clientes morosos"}
                </div>
              </div>
            ):(
              <div style={{display:"grid",gap:8}}>
                {listaActiva.map(c=>{
                  const clienteInfo=clients.find(cl=>cl.id===c.clienteId);
                  const abierto=clienteExpandido===c.clienteId;
                  const diffLabel=c.diffDias===0?"Vence HOY":c.diffDias>0?`Vence en ${c.diffDias} día${c.diffDias!==1?"s":""}`:c.diffDias===-1?"Venció ayer":`Venció hace ${Math.abs(c.diffDias)} días`;
                  const nVencidas=c.cuotasVencidas?.length||0;
                  return(
                    <div key={`${c._tipo||"credito"}-${c.id}`} style={{borderRadius:10,border:`1px solid ${tabActiva.border}`,overflow:"hidden"}}>
                      <div onClick={()=>setClienteExpandido(abierto?null:c.clienteId)}
                        style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"12px 16px",background:tabActiva.bg,cursor:"pointer",flexWrap:"wrap",gap:10}}>
                        <div style={{display:"flex",alignItems:"center",gap:12}}>
                          <div style={{width:40,height:40,borderRadius:"50%",background:tabActiva.color,display:"flex",alignItems:"center",justifyContent:"center",color:"#fff",fontWeight:800,fontSize:15,flexShrink:0}}>
                            {(c.clienteNombre||"?")[0].toUpperCase()}
                          </div>
                          <div>
                            <div style={{fontWeight:700,color:t.text,fontSize:14,display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
                              {c.clienteNombre}
                              {c._tipo==="producto"
                                ?<span style={{fontSize:10,background:"#8b5cf6",color:"#fff",borderRadius:20,padding:"1px 7px",fontWeight:700}}>🛒 {c._etiqueta||"Venta"}</span>
                                :<span style={{fontSize:10,background:CELESTE,color:"#0B1F2E",borderRadius:20,padding:"1px 7px",fontWeight:700}}>💳 Crédito</span>}
                              {nVencidas>0&&<span style={{fontSize:10,background:tabActiva.color,color:"#fff",borderRadius:20,padding:"1px 7px",fontWeight:700}}>{nVencidas} vencida{nVencidas!==1?"s":""}</span>}
                            </div>
                            <div style={{fontSize:11,color:t.sub,display:"flex",gap:12,flexWrap:"wrap",marginTop:2}}>
                              <span>Próx. cuota: <strong style={{color:t.text}}>{fmt(c.proxCuota?.valorCuotaEditado||c.valorCuota)}</strong></span>
                              <span>Saldo: <strong style={{color:tabActiva.color}}>{fmt(c.saldoPendiente)}</strong></span>
                              <span>{c.frecuencia}</span>
                              <span style={{fontWeight:700,color:tabActiva.color}}>{diffLabel}</span>
                            </div>
                            <ChipCobroAjustado cuota={c.proxCuota} valorBase={c.valorCuota} t={t}/>
                          </div>
                        </div>
                        <div style={{display:"flex",gap:8,alignItems:"center"}}>
                          {/* BOTÓN COBRADO — funciona para créditos Y productos */}
                          <button onClick={async e=>{
                            e.stopPropagation();
                            if(!window.confirm(`¿Marcar cuota de ${fmt(c.proxCuota?.valorCuotaEditado||c.valorCuota)} como pagada?`))return;
                            const det=[...(c.detalleCuotas||[])];
                            let idx=det.indexOf(c.proxCuota);
                            if(idx===-1)idx=det.findIndex(d=>d.estado==="Pendiente"||d.estado==="Parcial");
                            if(idx===-1)return;
                            const vc=det[idx].valorCuotaEditado||c.valorCuota;
                            det[idx]={...det[idx],montoPagado:vc,estado:"Pagada",fechaPago:new Date().toLocaleDateString("es-AR")};
                            const totalCobrado=det.reduce((s,d)=>s+d.montoPagado,0);
                            const nuevoTotal=det.reduce((s,d)=>s+(d.valorCuotaEditado||c.valorCuota),0);
                            const pendiente=det.reduce((sp,dp)=>sp+Math.max(0,(dp.valorCuotaEditado||c.valorCuota)-dp.montoPagado),0);
                            const pagadas=det.filter(d=>d.estado==="Pagada").length;
                            const prox=det.find(d=>d.estado!=="Pagada");
                            const nuevoEstado=pendiente<=0?"Finalizado":"Al día";
                            const tabla=c._tipo==="producto"?"productos":"creditos";
                            const updateData={cuotas_pagadas:pagadas,saldo_cobrado:totalCobrado,saldo_pendiente:pendiente,proximo_pago:prox?.fechaVenc||"",estado:nuevoEstado,detalle_cuotas:det};
                            if(c._tipo!=="producto")updateData.historial=[...(c.historial||[]),{tipo:"pago_completo",cuota:idx+1,monto:vc,fecha:new Date().toLocaleDateString("es-AR")}];
                            await sb.from(tabla).update(updateData).eq("id",c.id);
                            if(c._tipo==="producto"){
                              setProductos(ps=>ps.map(x=>x.id===c.id?{...x,cuotasPagadas:pagadas,saldoCobrado:totalCobrado,saldoPendiente:pendiente,proximoPago:prox?.fechaVenc||"",estado:nuevoEstado,detalleCuotas:det}:x));
                            } else {
                              setCreditos(cs=>cs.map(x=>x.id===c.id?{...x,cuotasPagadas:pagadas,saldoCobrado:totalCobrado,saldoPendiente:pendiente,proximoPago:prox?.fechaVenc||"",estado:nuevoEstado,detalleCuotas:det}:x));
                            }
                          }} style={{background:"#10b981",color:"#fff",border:"none",borderRadius:6,padding:"4px 9px",fontSize:11,fontWeight:700,cursor:"pointer",display:"flex",alignItems:"center",gap:4,minHeight:0}}>
                            ✓ Cobrado
                          </button>
                          <button title="Modificar fecha / monto de cobro" onClick={e=>{e.stopPropagation();setModifCobro(c);}}
                            style={{background:(c.proxCuota?.reprogramada||c.proxCuota?.notaCobro)?CELESTE:"none",color:(c.proxCuota?.reprogramada||c.proxCuota?.notaCobro)?"#fff":t.sub,border:`1px solid ${(c.proxCuota?.reprogramada||c.proxCuota?.notaCobro)?CELESTE:t.border}`,borderRadius:6,padding:"4px 8px",fontSize:12,fontWeight:700,cursor:"pointer",minHeight:0}}>
                            📅
                          </button>
                          {onDerivar&&<button title="Pasar a Por trabajar" onClick={e=>{e.stopPropagation();onDerivar(c.clienteId);}} style={{background:"none",color:"#f59e0b",border:"1px solid #f59e0b",borderRadius:6,padding:"4px 8px",fontSize:11,fontWeight:700,cursor:"pointer"}}>🚩</button>}
                          {clienteInfo?.tel&&(
                            <button onClick={e=>abrirMensaje(c,clienteInfo,e)}
                              style={{display:"flex",alignItems:"center",gap:4,background:"#25D366",color:"#fff",borderRadius:6,padding:"4px 8px",fontSize:11,fontWeight:700,border:"none",cursor:"pointer",minHeight:0}}>
                              <Icon name="whatsapp" size={12}/>{mensajeEditando===c.clienteId?"Cerrar":"WA"}
                            </button>
                          )}
                          <div style={{color:t.sub,fontSize:11,textAlign:"right"}}>
                            <div>{c.cuotasPagadas}/{c.cuotas} cuotas</div>
                            <div style={{color:tabActiva.color}}>{abierto?"▲ Ocultar":"▼ Ver cuotas"}</div>
                          </div>
                        </div>
                      </div>
                      {/* Panel de mensaje editable */}
                      {mensajeEditando===c.clienteId&&clienteInfo?.tel&&(
                        <div onClick={e=>e.stopPropagation()} style={{background:t.card,borderTop:`2px solid #25D366`,padding:"14px 16px"}}>
                          <div style={{fontSize:11,fontWeight:700,color:"#25D366",textTransform:"uppercase",marginBottom:8}}>✏️ Editá el mensaje antes de enviar</div>
                          <textarea
                            value={getMensaje(c,clienteInfo)}
                            onChange={e=>setMensajeTexto(m=>({...m,[c.clienteId]:e.target.value}))}
                            rows={4}
                            style={{width:"100%",padding:"10px 12px",borderRadius:8,border:`1px solid #25D36640`,background:t.bg,color:t.text,fontSize:13,outline:"none",boxSizing:"border-box",resize:"vertical",lineHeight:1.5}}
                          />
                          <div style={{display:"flex",gap:8,marginTop:10,justifyContent:"space-between",alignItems:"center"}}>
                            <button onClick={e=>{e.stopPropagation();const nombre=clienteInfo?.nombre||c.clienteNombre?.split(" ")[0]||"cliente";setMensajeTexto(m=>({...m,[c.clienteId]:`Hola ${nombre}, ¿cómo estás? Te escribía el día de hoy por el pago pactado.`}));}}
                              style={{fontSize:11,color:t.sub,background:"none",border:"none",cursor:"pointer",textDecoration:"underline"}}>
                              Restablecer mensaje
                            </button>
                            <div style={{display:"flex",gap:8}}>
                              <button onClick={e=>{e.stopPropagation();setMensajeEditando(null);}} style={{padding:"8px 14px",borderRadius:8,border:`1px solid ${t.border}`,background:"none",color:t.sub,cursor:"pointer",fontSize:12,fontWeight:600}}>Cancelar</button>
                              <button onClick={e=>enviarWA(clienteInfo.tel,getMensaje(c,clienteInfo),e)}
                                style={{display:"flex",alignItems:"center",gap:6,padding:"8px 16px",borderRadius:8,border:"none",background:"#25D366",color:"#fff",cursor:"pointer",fontSize:12,fontWeight:700}}>
                                <Icon name="whatsapp" size={14}/>Abrir WhatsApp
                              </button>
                            </div>
                          </div>
                        </div>
                      )}
                      {abierto&&(
                        <div style={{background:t.card,borderTop:`1px solid ${tabActiva.border}`,padding:"14px 16px"}}>
                          <div style={{fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase",marginBottom:10}}>Cuotas del crédito</div>
                          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                            <thead><tr style={{background:t.bg}}>{["#","Vencimiento","Valor","Pagado","Saldo","Estado"].map(h=><th key={h} style={{padding:"6px 10px",textAlign:"left",fontSize:10,fontWeight:700,color:t.sub,textTransform:"uppercase"}}>{h}</th>)}</tr></thead>
                            <tbody>
                              {(c.detalleCuotas||[]).map((d,i)=>{
                                const vc=d.valorCuotaEditado||c.valorCuota;
                                const saldo=Math.max(0,vc-d.montoPagado);
                                const estaVencida=d.fechaVenc&&new Date(d.fechaVenc)<hoy&&d.estado!=="Pagada";
                                const colEst=d.estado==="Pagada"?"#10b981":d.estado==="Parcial"?"#f59e0b":estaVencida?"#ef4444":"#64748b";
                                return(
                                  <tr key={i} style={{borderTop:`1px solid ${t.border}`,background:estaVencida?"#fee2e215":"transparent"}}>
                                    <td style={{padding:"7px 10px",fontWeight:700,color:t.text}}>{d.num}</td>
                                    <td style={{padding:"7px 10px",color:estaVencida?"#ef4444":t.text,fontWeight:estaVencida?700:400}}>{fmtFecha(d.fechaVenc)}{estaVencida&&<span style={{fontSize:9,marginLeft:4,color:"#ef4444",fontWeight:700}}>VENCIDA</span>}</td>
                                    <td style={{padding:"7px 10px",color:t.text}}>{fmt(vc)}{d.valorCuotaEditado&&d.valorCuotaEditado!==c.valorCuota&&(d.valorCuotaEditado>c.valorCuota?<span style={{fontSize:9,color:"#f59e0b",marginLeft:3}}>+mora</span>:<span style={{fontSize:9,color:"#8b5cf6",marginLeft:3}}>desc.</span>)}</td>
                                    <td style={{padding:"7px 10px",color:d.montoPagado>0?"#10b981":t.sub,fontWeight:d.montoPagado>0?700:400}}>{fmt(d.montoPagado)}</td>
                                    <td style={{padding:"7px 10px",color:saldo>0?"#ef4444":"#10b981",fontWeight:700}}>{fmt(saldo)}</td>
                                    <td style={{padding:"7px 10px"}}><span style={{color:colEst,fontWeight:600,fontSize:11}}>{d.estado}</span>{d.fechaPago&&<div style={{fontSize:9,color:t.sub}}>{d.fechaPago}</div>}</td>
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            )}

          </div>
        </div>

      {/* ── PROYECCIÓN FUTURA 6 MESES ── */}
      {(creditos.length>0||productos.length>0)&&(()=>{
        const hoyP=new Date();
        const meses=Array.from({length:6},(_,i)=>{
          const d=new Date(hoyP.getFullYear(),hoyP.getMonth()+i,1);
          return{label:["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"][d.getMonth()]+" "+(d.getFullYear()+"").slice(2),desde:`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-01`,hasta:`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${new Date(d.getFullYear(),d.getMonth()+1,0).getDate()}`};
        });
        const dataProy=meses.map(m=>{
          let proyCred=0;
          creditos.filter(c=>c.estado!=="Finalizado").forEach(c=>{(c.detalleCuotas||[]).filter(d=>d.estado!=="Pagada"&&d.fechaVenc>=m.desde&&d.fechaVenc<=m.hasta).forEach(d=>{proyCred+=d.valorCuotaEditado||c.valorCuota||0;});});
          let proyProd=0;
          productosActivos.forEach(p=>{(p.detalleCuotas||[]).filter(d=>d.estado!=="Pagada"&&d.fechaVenc>=m.desde&&d.fechaVenc<=m.hasta).forEach(d=>{proyProd+=d.valorCuotaEditado||p.valorCuota||0;});});
          return{name:m.label,creditos:proyCred,productos:proyProd,total:proyCred+proyProd};
        });
        const maxVal=Math.max(...dataProy.map(d=>d.total),1);
        const totalProy6=dataProy.reduce((s,d)=>s+d.total,0);
        let filasMes=[];
        if(mesProy!=null&&meses[mesProy]){
          const m=meses[mesProy];
          const enMes=(o)=>(o.detalleCuotas||[]).filter(d=>d.estado!=="Pagada"&&d.fechaVenc>=m.desde&&d.fechaVenc<=m.hasta);
          creditos.filter(c=>c.estado!=="Finalizado").forEach(c=>{const cs=enMes(c);if(cs.length)filasMes.push({id:"c"+c.id,nombre:c.clienteNombre,tipo:"Crédito",prod:false,cs,monto:cs.reduce((a,d)=>a+(d.valorCuotaEditado||c.valorCuota||0),0)});});
          productosActivos.forEach(p=>{const cs=enMes(p);if(cs.length)filasMes.push({id:"p"+p.id,nombre:p.clienteNombre,tipo:p.producto,prod:true,cs,monto:cs.reduce((a,d)=>a+(d.valorCuotaEditado||p.valorCuota||0),0)});});
          filasMes.sort((a,b)=>b.monto-a.monto);
        }
        return(
          <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"20px 24px",marginBottom:18}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:16,flexWrap:"wrap",gap:8}}>
              <div><h3 style={{margin:"0 0 3px",fontSize:16,fontWeight:800,color:t.text}}>📈 Proyección de cobros — próximos 6 meses</h3><p style={{margin:0,fontSize:12,color:t.sub}}>Basado en cuotas pendientes en el cronograma</p></div>
              <div style={{textAlign:"right"}}><div style={{fontSize:20,fontWeight:900,color:t.accent}}>{fmt(totalProy6)}</div><div style={{fontSize:11,color:t.sub}}>total proyectado 6 meses</div></div>
            </div>
            <div style={{display:"flex",gap:6,alignItems:"flex-end",height:160,marginBottom:12}}>
              {dataProy.map((d,i)=>{
                const esActual=i===0;
                return(
                  <div key={d.name} role="button" tabIndex={0} aria-label={`Ver detalle de ${d.name}`} onClick={()=>setMesProy(mesProy===i?null:i)} onKeyDown={e=>{if(e.key==="Enter"||e.key===" ")setMesProy(mesProy===i?null:i);}} style={{flex:1,display:"flex",flexDirection:"column",alignItems:"center",gap:4,height:"100%",justifyContent:"flex-end",cursor:"pointer",opacity:mesProy==null||mesProy===i?1:0.4,transition:"opacity .2s"}}>
                    <div style={{fontSize:10,color:t.text,fontWeight:700,marginBottom:2}}>{d.total>0?fmt(d.total).replace(/\.000$/,"k"):""}</div>
                    <div style={{width:"100%",display:"flex",flexDirection:"column",gap:1,borderRadius:"4px 4px 0 0",overflow:"hidden"}}>
                      {d.productos>0&&<div style={{height:`${(d.productos/maxVal)*130}px`,background:"#10b981",minHeight:d.productos>0?4:0}}/>}
                      {d.creditos>0&&<div style={{height:`${(d.creditos/maxVal)*130}px`,background:esActual?"#f59e0b":CELESTE,minHeight:d.creditos>0?4:0}}/>}
                    </div>
                    <div style={{fontSize:11,color:esActual?t.accent:t.sub,fontWeight:esActual?700:400,whiteSpace:"nowrap"}}>{d.name}</div>
                  </div>
                );
              })}
            </div>
            <div style={{display:"flex",gap:16,fontSize:11,color:t.sub,justifyContent:"center"}}>
              <span style={{display:"flex",alignItems:"center",gap:4}}><span style={{width:10,height:10,borderRadius:2,background:CELESTE,display:"inline-block"}}/> Créditos</span>
              <span style={{display:"flex",alignItems:"center",gap:4}}><span style={{width:10,height:10,borderRadius:2,background:"#10b981",display:"inline-block"}}/> Ventas financiadas</span>
              <span style={{display:"flex",alignItems:"center",gap:4}}><span style={{width:10,height:10,borderRadius:2,background:"#f59e0b",display:"inline-block"}}/> Mes actual</span>
            </div>
            {mesProy==null&&<div style={{textAlign:"center",fontSize:11,color:t.sub,marginTop:10}}>Tocá una barra para ver qué clientes vencen ese mes</div>}
            {mesProy!=null&&(
              <div style={{marginTop:14,borderTop:`1px solid ${t.border}`,paddingTop:12}}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:8,gap:8}}>
                  <div><div style={{fontSize:14,fontWeight:800,color:t.text}}>Vencen en {meses[mesProy].label}</div><div style={{fontSize:11,color:t.sub}}>{filasMes.length} cliente{filasMes.length!==1?"s":""} · {fmt(dataProy[mesProy].total)}</div></div>
                  <button onClick={()=>setMesProy(null)} aria-label="Cerrar detalle" style={{background:"none",border:`1px solid ${t.border}`,color:t.sub,borderRadius:10,width:32,height:32,cursor:"pointer",fontSize:15}}>✕</button>
                </div>
                {filasMes.length===0&&<div style={{fontSize:13,color:t.sub,padding:"8px 0"}}>No hay cuotas pendientes ese mes.</div>}
                <div style={{display:"flex",flexDirection:"column",gap:6,maxHeight:340,overflowY:"auto"}}>
                  {filasMes.map(f=>(
                    <div key={f.id} style={{display:"flex",alignItems:"center",gap:10,background:t.bg,borderRadius:14,padding:"10px 12px"}}>
                      <div style={{flex:1,minWidth:0}}>
                        <div style={{display:"flex",alignItems:"center",gap:6,flexWrap:"wrap"}}>
                          <span style={{fontSize:13,fontWeight:800,color:t.text}}>{f.nombre}</span>
                          <span style={{fontSize:10,fontWeight:700,borderRadius:20,padding:"1px 8px",background:f.prod?"#10b98122":CELESTE+"26",color:f.prod?"#10b981":CELESTE}}>{f.tipo}</span>
                        </div>
                        <div style={{fontSize:11,color:t.sub,marginTop:2}}>{f.cs.length} cuota{f.cs.length!==1?"s":""} · {f.cs.map(d=>fmtFecha(d.fechaVenc).slice(0,5)).join(", ")}</div>
                      </div>
                      <div style={{fontSize:14,fontWeight:900,color:t.text,flexShrink:0}}>{fmt(f.monto)}</div>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        );
      })()}

      {/* ── RANKING RENTABILIDAD POR CLIENTE ── */}
      {clients.length>0&&(()=>{
        const ranking=clients.map(cl=>{
          const crs=creditos.filter(c=>c.clienteId===cl.id);
          const prds=productos.filter(p=>p.clienteId===cl.id);
          const ganReal=crs.reduce((s,c)=>s+c.saldoCobrado-(c.monto/c.cuotas*c.cuotasPagadas),0)+prds.reduce((s,p)=>s+p.saldoCobrado-(p.inversion/p.cuotas*p.cuotasPagadas),0);
          const ganEsp=crs.reduce((s,c)=>s+c.ganancia,0)+prds.reduce((s,p)=>s+p.ganancia,0);
          const totalPrestado=crs.reduce((s,c)=>s+c.monto,0)+prds.reduce((s,p)=>s+p.inversion,0);
          const rentPct=totalPrestado>0?Math.round((ganEsp/totalPrestado)*100):0;
          const deudaActiva=crs.filter(c=>c.estado!=="Finalizado").reduce((s,c)=>s+c.saldoPendiente,0)+prds.filter(p=>p.estado!=="Finalizado").reduce((s,p)=>s+p.saldoPendiente,0);
          return{...cl,ganReal,ganEsp,totalPrestado,rentPct,deudaActiva,nOps:crs.length+prds.length};
        }).filter(cl=>cl.nOps>0);
        if(ranking.length===0)return null;
        const rankOrdenado=[...ranking].sort((a,b)=>{
          if(ordenRank==="ganEsp")return b.ganEsp-a.ganEsp;
          if(ordenRank==="ganReal")return b.ganReal-a.ganReal;
          if(ordenRank==="rentPct")return b.rentPct-a.rentPct;
          if(ordenRank==="totalPrestado")return b.totalPrestado-a.totalPrestado;
          return 0;
        }).slice(0,10);
        const maxGan=Math.max(...rankOrdenado.map(r=>r.ganEsp),1);
        return(
          <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"20px 24px",marginBottom:18}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:16,flexWrap:"wrap",gap:10}}>
              <div><h3 style={{margin:"0 0 3px",fontSize:16,fontWeight:800,color:t.text}}>🏆 Ranking de clientes por rentabilidad</h3><p style={{margin:0,fontSize:12,color:t.sub}}>Top 10 clientes que más ganancia te generan</p></div>
              <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
                {[{id:"ganEsp",label:"Gan. esperada"},{id:"ganReal",label:"Gan. realizada"},{id:"rentPct",label:"Rentab. %"},{id:"totalPrestado",label:"Capital"}].map(op=>(
                  <button key={op.id} onClick={()=>setOrdenRank(op.id)} style={{padding:"5px 10px",borderRadius:7,border:`1px solid ${ordenRank===op.id?t.accent:t.border}`,background:ordenRank===op.id?`${t.accent}20`:"transparent",color:ordenRank===op.id?t.accent:t.sub,fontWeight:ordenRank===op.id?700:400,fontSize:11,cursor:"pointer"}}>{op.label}</button>
                ))}
              </div>
            </div>
            <div style={{display:"flex",flexDirection:"column",gap:8}}>
              {rankOrdenado.map((cl,i)=>{
                const barW=maxGan>0?Math.round((cl.ganEsp/maxGan)*100):0;
                const av=`hsl(${(cl.id*67)%360},55%,55%)`;
                const medalla=i===0?"🥇":i===1?"🥈":i===2?"🥉":`${i+1}.`;
                return(
                  <div key={cl.id} style={{display:"flex",alignItems:"center",gap:12,padding:"10px 14px",background:t.bg,borderRadius:10,border:`1px solid ${i===0?"#f59e0b30":t.border}`}}>
                    <div style={{fontSize:i<3?18:13,fontWeight:700,color:i===0?"#f59e0b":i===1?"#94a3b8":i===2?"#cd7c2f":t.sub,minWidth:24,textAlign:"center"}}>{medalla}</div>
                    <div style={{width:34,height:34,borderRadius:"50%",background:av,display:"flex",alignItems:"center",justifyContent:"center",color:"#fff",fontWeight:800,fontSize:13,flexShrink:0}}>{cl.nombre[0]}{cl.apellido[0]}</div>
                    <div style={{flex:1,minWidth:0}}>
                      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:4,flexWrap:"wrap",gap:4}}>
                        <span style={{fontWeight:700,color:t.text,fontSize:13}}>{cl.nombre} {cl.apellido}</span>
                        <div style={{display:"flex",gap:12,fontSize:11,flexShrink:0}}>
                          <span style={{color:"#8b5cf6",fontWeight:700}}>Esp: {fmt(cl.ganEsp)}</span>
                          <span style={{color:"#10b981",fontWeight:700}}>Real: {fmt(cl.ganReal)}</span>
                          <span style={{color:"#f59e0b",fontWeight:700}}>{cl.rentPct}%</span>
                        </div>
                      </div>
                      <div style={{height:6,borderRadius:3,background:t.border,overflow:"hidden"}}><div style={{width:`${barW}%`,height:"100%",background:i===0?"linear-gradient(90deg,#f59e0b,#10b981)":i<3?"linear-gradient(90deg,#8b5cf6,#4A93D8)":CELESTE,borderRadius:3}}/></div>
                      <div style={{fontSize:10,color:t.sub,marginTop:3,display:"flex",gap:10,flexWrap:"wrap"}}>
                        <span>Capital: {fmt(cl.totalPrestado)}</span><span>{cl.nOps} op{cl.nOps!==1?"s":""}</span>
                        {cl.deudaActiva>0&&<span style={{color:"#ef4444"}}>Deuda: {fmt(cl.deudaActiva)}</span>}
                        {cl.estado==="Moroso"&&<span style={{color:"#ef4444",fontWeight:700}}>⚠️ Moroso</span>}
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        );
      })()}

      {(creditos.length>0||clients.length>0)&&(()=>{
        // ── EVOLUCIÓN MENSUAL REAL (últimos 6 meses) ──
        const hoyEv=new Date();
        const fpISOev=(fp)=>{if(!fp)return null;const p=fp.split("/");if(p.length<3)return null;return `${p[2]}-${p[1].padStart(2,"0")}-${p[0].padStart(2,"0")}`;};
        const nombresM=["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"];
        const evolData=Array.from({length:6},(_,i)=>{
          const d=new Date(hoyEv.getFullYear(),hoyEv.getMonth()-(5-i),1);
          const desde=`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-01`;
          const hasta=`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${new Date(d.getFullYear(),d.getMonth()+1,0).getDate()}`;
          let cobros=0;
          creditos.forEach(c=>{
            (c.detalleCuotas||[]).forEach(dc=>{
              const fp=fpISOev(dc.fechaPago);
              if(dc.estado==="Pagada"&&fp&&fp>=desde&&fp<=hasta)cobros+=dc.montoPagado||0;
            });
          });
          productos.forEach(p=>{
            (p.detalleCuotas||[]).forEach(dc=>{
              const fp=fpISOev(dc.fechaPago);
              if(dc.estado==="Pagada"&&fp&&fp>=desde&&fp<=hasta)cobros+=dc.montoPagado||0;
            });
          });
          return{mes:nombresM[d.getMonth()],cobros};
        });
        return(
        <div style={{marginBottom:18}}>
          <div style={{background:t.card,borderRadius:20,padding:"20px 22px",border:`1px solid ${t.border}`}}>
            <h3 style={{margin:"0 0 16px",fontSize:15,fontWeight:700,color:t.text}}>Evolución mensual — cobros</h3>
            <ResponsiveContainer width="100%" height={220}>
              <AreaChart data={evolData}><defs><linearGradient id="g1" x1="0" y1="0" x2="0" y2="1"><stop offset="5%" stopColor={CELESTE} stopOpacity={0.3}/><stop offset="95%" stopColor={CELESTE} stopOpacity={0}/></linearGradient></defs><CartesianGrid strokeDasharray="3 3" stroke={t.border}/><XAxis dataKey="mes" tick={{fill:t.sub,fontSize:12}}/><YAxis tick={{fill:t.sub,fontSize:11}} tickFormatter={v=>`$${(v/1000).toFixed(0)}k`}/><Tooltip formatter={v=>fmt(v)} contentStyle={{background:t.card,border:`1px solid ${t.border}`,borderRadius:8,color:t.text}}/><Area type="monotone" dataKey="cobros" stroke={CELESTE} fill="url(#g1)" name="Cobros"/></AreaChart>
            </ResponsiveContainer>
          </div>
        </div>
        );
      })()}
    </div>
  );
};

const Clientes=({clients,setClients,creditos,setCreditos,productos,usuarioActual,soloVer=false,prefill=null,onPrefillUsado,t})=>{
  const [search,setSearch]=useState("");
  const [filtro,setFiltro]=useState("Todos");
  const [modal,setModal]=useState(false);
  const [perfil,setPerfil]=useState(null);
  const [sel,setSel]=useState(null);
  const [loading,setLoading]=useState(false);
  const [scanLoading,setScanLoading]=useState(false);
  const dniRef=useRef();
  const EF={nombre:"",apellido:"",dni:"",email:"",tel:"",ciudad:"",provincia:"",estado:"Al día",sueldo:"",ocupacion:"",empresa:"",estadoCivil:"Soltero/a",nacimiento:"",score:75,notas:"",direccion:"",mapsLink:""};
  const [form,setForm]=useState(EF);
  // Si viene de una solicitud aprobada: abre "Nuevo cliente" con los datos cargados
  useEffect(()=>{
    if(prefill){
      setSel(null);
      setForm({...EF,...prefill});
      setModal(true);
      if(onPrefillUsado)onPrefillUsado();
    }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  },[prefill]);
  const filtered=clients.filter(c=>{const q=search.toLowerCase();return(c.nombre.toLowerCase().includes(q)||c.apellido.toLowerCase().includes(q)||(c.dni||"").includes(q))&&(filtro==="Todos"||c.estado===filtro);});
  const openEdit=(c,e)=>{if(e)e.stopPropagation();setSel(c);setForm({...EF,...c});setModal(true);};

  // Escanear DNI con Claude Vision
  const escanearDNI=async(file)=>{
    setScanLoading(true);
    try{
      const toBase64=f=>new Promise((res,rej)=>{const r=new FileReader();r.onload=()=>res(r.result.split(",")[1]);r.onerror=rej;r.readAsDataURL(f);});
      const b64=await toBase64(file);
      const resp=await fetch("https://api.anthropic.com/v1/messages",{
        method:"POST",
        headers:{"Content-Type":"application/json"},
        body:JSON.stringify({
          model:"claude-sonnet-4-20250514",
          max_tokens:500,
          messages:[{role:"user",content:[
            {type:"image",source:{type:"base64",media_type:file.type||"image/jpeg",data:b64}},
            {type:"text",text:`Analizá esta imagen de un DNI argentino y extraé los datos. Respondé SOLO con un JSON sin texto extra ni backticks con estos campos exactos:
{"nombre":"","apellido":"","dni":"","nacimiento":"YYYY-MM-DD","sexo":""}
Si no encontrás algún dato dejalo vacío. El DNI son solo los números sin puntos.`}
          ]}]
        })
      });
      const data=await resp.json();
      const txt=data.content?.[0]?.text||"{}";
      const clean=txt.replace(/```json|```/g,"").trim();
      const parsed=JSON.parse(clean);
      setForm(f=>({
        ...f,
        nombre:parsed.nombre||f.nombre,
        apellido:parsed.apellido||f.apellido,
        dni:parsed.dni||f.dni,
        nacimiento:parsed.nacimiento||f.nacimiento,
        estadoCivil:parsed.sexo==="F"?"Soltero/a":parsed.sexo==="M"?"Soltero/a":f.estadoCivil,
      }));
      alert("✅ Datos del DNI cargados. Revisalos antes de guardar.");
    }catch(err){
      alert("No se pudo leer el DNI automáticamente. Cargá los datos manualmente.");
    }
    setScanLoading(false);
  };

  const save=async()=>{
    if(!form.nombre)return;
    setLoading(true);
    const data={nombre:form.nombre,apellido:form.apellido,dni:form.dni,email:form.email,tel:form.tel,ciudad:form.ciudad,provincia:form.provincia,estado:form.estado,score:+form.score||75,sueldo:+form.sueldo||null,ocupacion:form.ocupacion,empresa:form.empresa,estado_civil:form.estadoCivil,nacimiento:form.nacimiento,notas:form.notas,usuario_id:usuarioActual?.id||0,direccion:form.direccion||"",maps_link:form.mapsLink||""};
    if(sel){
      const {data:updated}=await sb.from("clientes").update(data).eq("id",sel.id).select().single();
      if(updated)setClients(cs=>cs.map(c=>c.id===sel.id?clientFromDB(updated):c));
    } else {
      const {data:created}=await sb.from("clientes").insert(data).select().single();
      if(created){
        setClients(cs=>[...cs,clientFromDB(created)]);
        if(form._solId){try{await sb.from("solicitudes").update({estado:"Aprobada"}).eq("id",form._solId);}catch(e){}}
      }
    }
    setLoading(false);setModal(false);
  };

  const del=async(id,e)=>{
    e.stopPropagation();
    if(window.confirm("¿Eliminar cliente?")) {
      await sb.from("clientes").delete().eq("id",id);
      setClients(cs=>cs.filter(c=>c.id!==id));
    }
  };

  return(
    <div>
      {perfil&&(
        <div style={{position:"fixed",inset:0,zIndex:500,display:"flex",alignItems:"stretch"}}>
          <div onClick={()=>setPerfil(null)} style={{flex:1,background:"rgba(0,0,0,0.5)",backdropFilter:"blur(3px)",cursor:"pointer"}}/>
          <div style={{width:"min(680px,95vw)",background:t.bg,overflowY:"auto",boxShadow:"-8px 0 40px rgba(0,0,0,0.35)"}}>
            <PerfilCliente client={perfil} creditos={creditos} productos={productos} setCreditos={setCreditos} setClients={setClients} onClose={()=>setPerfil(null)} onEdit={c=>{setSel(c);setForm({...EF,...c});setPerfil(null);setModal(true);}} t={t}/>
          </div>
        </div>
      )}
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:22}}>
        <div><h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 2px"}}>Clientes</h1><p style={{color:t.sub,margin:0,fontSize:13}}>{clients.length} registrados</p></div>
        {!soloVer&&<button onClick={()=>{setSel(null);setForm(EF);setModal(true);}} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:10,padding:"10px 18px",fontWeight:700,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}><Icon name="plus" size={15}/>Nuevo cliente</button>}
        {soloVer&&<span style={{background:"#fef3c7",color:"#92400e",padding:"6px 14px",borderRadius:8,fontSize:12,fontWeight:600}}>👁 Solo lectura</span>}
      </div>
      <div style={{display:"flex",gap:10,marginBottom:18,flexWrap:"wrap"}}>
        <div style={{flex:1,minWidth:200,position:"relative"}}><input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Buscar por nombre, apellido o DNI..." style={{width:"100%",padding:"10px 14px 10px 40px",borderRadius:10,border:`1px solid ${t.border}`,background:t.card,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/><span style={{position:"absolute",left:13,top:"50%",transform:"translateY(-50%)",color:t.sub}}><Icon name="search" size={16}/></span></div>
        {["Todos","Al día","Moroso","Atrasado","Premium","Restringido"].map(f=><button key={f} onClick={()=>setFiltro(f)} style={{padding:"8px 14px",borderRadius:8,border:`1px solid ${filtro===f?t.accent:t.border}`,background:filtro===f?t.accent:"transparent",color:filtro===f?"#fff":t.sub,fontWeight:600,fontSize:12,cursor:"pointer"}}>{f}</button>)}
      </div>
      {clients.length===0?(
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"60px",textAlign:"center"}}>
          <div style={{fontSize:40,marginBottom:12}}>👥</div>
          <div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:6}}>No hay clientes todavía</div>
          <div style={{fontSize:13,color:t.sub,marginBottom:20}}>Agregá tu primer cliente para empezar</div>
          <button onClick={()=>{setSel(null);setForm(EF);setModal(true);}} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:10,padding:"10px 20px",fontWeight:700,cursor:"pointer"}}>+ Agregar cliente</button>
        </div>
      ):(
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,overflow:"hidden"}}>
          <table style={{width:"100%",borderCollapse:"collapse"}}>
            <thead><tr style={{background:t.bg}}>{["Cliente","DNI","Teléfono","Ciudad","Score","Estado","Acciones"].map(h=><th key={h} style={{padding:"11px 15px",textAlign:"left",fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase",letterSpacing:"0.06em"}}>{h}</th>)}</tr></thead>
            <tbody>{filtered.map(c=>(
              <tr key={c.id} style={{borderTop:`1px solid ${t.border}`,cursor:"pointer",transition:"background 0.15s"}} onClick={()=>setPerfil(c)} onMouseEnter={e=>e.currentTarget.style.background=t.bg} onMouseLeave={e=>e.currentTarget.style.background="transparent"}>
                <td style={{padding:"12px 15px"}}><div style={{display:"flex",alignItems:"center",gap:10}}><div style={{width:36,height:36,borderRadius:"50%",background:`hsl(${(c.id*67)%360},55%,55%)`,display:"flex",alignItems:"center",justifyContent:"center",color:"#fff",fontWeight:700,fontSize:13,flexShrink:0}}>{(c.nombre||"?")[0]}{(c.apellido||"?")[0]}</div><div><div style={{fontWeight:600,color:t.text,fontSize:14}}>{c.nombre} {c.apellido}</div><div style={{fontSize:11,color:t.sub}}>{c.email}</div></div></div></td>
                <td style={{padding:"12px 15px",color:t.sub,fontSize:13}}>{c.dni}</td>
                <td style={{padding:"12px 15px"}}><div style={{display:"flex",alignItems:"center",gap:5}}><span style={{color:t.sub,fontSize:13}}>{c.tel}</span>{c.tel&&<a href={`https://wa.me/54${c.tel.replace(/\D/g,"")}`} target="_blank" rel="noopener noreferrer" onClick={e=>e.stopPropagation()} style={{color:"#25D366",display:"flex"}}><Icon name="whatsapp" size={15}/></a>}</div></td>
                <td style={{padding:"12px 15px",color:t.sub,fontSize:13}}>{c.ciudad}</td>
                <td style={{padding:"12px 15px"}}><div style={{display:"flex",alignItems:"center",gap:6}}><div style={{width:50,height:6,borderRadius:3,background:t.border,overflow:"hidden"}}><div style={{width:`${c.score||75}%`,height:"100%",background:c.score>70?"#10b981":c.score>40?"#f59e0b":"#ef4444",borderRadius:3}}/></div><span style={{fontSize:12,fontWeight:700,color:t.text}}>{c.score||75}</span></div></td>
                <td style={{padding:"12px 15px"}}><Badge status={c.estado}/></td>
                <td style={{padding:"12px 15px"}}><div style={{display:"flex",gap:6}}>
                    {!soloVer&&<button onClick={e=>openEdit(c,e)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"5px 8px",cursor:"pointer",color:t.sub}}><Icon name="edit" size={14}/></button>}
                    {!soloVer&&<button onClick={e=>{e.stopPropagation();generatePDFCliente(c,creditos,productos);}} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"5px 8px",cursor:"pointer",color:CELESTE}} title="Exportar PDF del cliente"><Icon name="pdf" size={14}/></button>}
                    {soloVer&&<button onClick={e=>{e.stopPropagation();generatePDFCliente(c,creditos,productos);}} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"5px 8px",cursor:"pointer",color:CELESTE}}><Icon name="pdf" size={14}/></button>}
                    {!soloVer&&<button onClick={e=>del(c.id,e)} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:6,padding:"5px 8px",cursor:"pointer",color:"#ef4444"}}><Icon name="trash" size={14}/></button>}
                  </div></td>
              </tr>
            ))}</tbody>
          </table>
          {filtered.length===0&&<div style={{padding:"40px",textAlign:"center",color:t.sub}}>No se encontraron clientes</div>}
        </div>
      )}
      <Modal open={modal} onClose={()=>setModal(false)} title={sel?"Editar cliente":"Nuevo cliente"} t={t} wide>
        {/* BOTÓN ESCANEAR DNI */}
        {!sel&&(
          <div style={{background:`${t.accent}10`,border:`1px dashed ${t.accent}40`,borderRadius:10,padding:"14px 16px",marginBottom:18,display:"flex",alignItems:"center",justifyContent:"space-between",gap:12,flexWrap:"wrap"}}>
            <div>
              <div style={{fontSize:13,fontWeight:700,color:t.accent,marginBottom:2}}>📷 Escanear DNI automáticamente</div>
              <div style={{fontSize:11,color:t.sub}}>Sacá una foto del DNI frente y se completan los datos solos</div>
            </div>
            <div style={{display:"flex",gap:8}}>
              <input ref={dniRef} type="file" accept="image/*" capture="environment" onChange={e=>e.target.files[0]&&escanearDNI(e.target.files[0])} style={{display:"none"}}/>
              <button onClick={()=>dniRef.current.click()} disabled={scanLoading}
                style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:8,padding:"9px 16px",fontWeight:700,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}>
                {scanLoading?"⏳ Leyendo DNI...":"📷 Foto DNI"}
              </button>
              <button onClick={()=>{const inp=document.createElement("input");inp.type="file";inp.accept="image/*";inp.onchange=e=>e.target.files[0]&&escanearDNI(e.target.files[0]);inp.click();}} disabled={scanLoading}
                style={{background:"none",border:`1px solid ${t.accent}`,color:t.accent,borderRadius:8,padding:"9px 14px",fontWeight:600,fontSize:12,cursor:"pointer"}}>
                🖼 Galería
              </button>
            </div>
          </div>
        )}
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"0 16px"}}>
          <Field label="Nombre *" value={form.nombre} onChange={v=>setForm(f=>({...f,nombre:v}))} t={t}/>
          <Field label="Apellido *" value={form.apellido} onChange={v=>setForm(f=>({...f,apellido:v}))} t={t}/>
          <Field label="DNI (opcional)" value={form.dni} onChange={v=>setForm(f=>({...f,dni:v}))} t={t}/>
          <Field label="Teléfono (sin 0 ni 15)" value={form.tel} onChange={v=>setForm(f=>({...f,tel:v}))} placeholder="Ej: 3511234567" t={t}/>
          <Field label="Email" value={form.email} onChange={v=>setForm(f=>({...f,email:v}))} type="email" t={t}/>
          <Field label="Nacimiento" value={form.nacimiento} onChange={v=>setForm(f=>({...f,nacimiento:v}))} type="date" t={t}/>
          <Field label="Ciudad" value={form.ciudad} onChange={v=>setForm(f=>({...f,ciudad:v}))} t={t}/>
          <Field label="Provincia" value={form.provincia} onChange={v=>setForm(f=>({...f,provincia:v}))} t={t}/>
          <Field label="Ocupación" value={form.ocupacion} onChange={v=>setForm(f=>({...f,ocupacion:v}))} t={t}/>
          <Field label="Empresa" value={form.empresa} onChange={v=>setForm(f=>({...f,empresa:v}))} t={t}/>
          <Field label="Sueldo ($)" value={form.sueldo} onChange={v=>setForm(f=>({...f,sueldo:v}))} type="number" t={t}/>
          <Field label="Estado civil" value={form.estadoCivil} onChange={v=>setForm(f=>({...f,estadoCivil:v}))} options={["Soltero/a","Casado/a","Divorciado/a","Viudo/a"]} t={t}/>
          <Field label="Estado" value={form.estado} onChange={v=>setForm(f=>({...f,estado:v}))} options={["Al día","Moroso","Atrasado","Premium","Restringido"]} t={t}/>
          <div style={{marginBottom:14}}><label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:4,textTransform:"uppercase"}}>Score ({form.score})</label><input type="range" min={0} max={100} value={form.score} onChange={e=>setForm(f=>({...f,score:+e.target.value}))} style={{width:"100%"}}/></div>
          <div style={{gridColumn:"1/-1",marginBottom:14}}><label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:4,textTransform:"uppercase"}}>Notas internas</label><textarea value={form.notas} onChange={e=>setForm(f=>({...f,notas:e.target.value}))} rows={3} style={{width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box",resize:"vertical"}}/></div>
          <div style={{gridColumn:"1/-1"}}><Field label="Dirección del domicilio" value={form.direccion||""} onChange={v=>setForm(f=>({...f,direccion:v}))} t={t} placeholder="Ej: San Martín 1234, Piso 2"/></div>
          <div style={{gridColumn:"1/-1",marginBottom:14}}>
            <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:4,textTransform:"uppercase"}}>Link Google Maps (opcional)</label>
            <input value={form.mapsLink||""} onChange={e=>setForm(f=>({...f,mapsLink:e.target.value}))} placeholder="Pegá el link de Google Maps del domicilio" style={{width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
            {form.mapsLink&&<a href={form.mapsLink} target="_blank" rel="noopener noreferrer" style={{fontSize:11,color:t.accent,marginTop:4,display:"inline-block"}}>🗺 Ver en Maps</a>}
          </div>
        </div>
        <div style={{display:"flex",gap:10,justifyContent:"flex-end"}}>
          <button onClick={()=>setModal(false)} style={{padding:"9px 18px",borderRadius:8,border:`1px solid ${t.border}`,background:"none",color:t.sub,cursor:"pointer",fontWeight:600}}>Cancelar</button>
          <button onClick={save} disabled={loading} style={{padding:"9px 18px",borderRadius:8,border:"none",background:t.accent,color:t.onAccent,cursor:"pointer",fontWeight:700,opacity:loading?0.7:1}}>{loading?"Guardando...":"Guardar"}</button>
        </div>
      </Modal>
    </div>
  );
};

// ── CRÉDITOS ──────────────────────────────────────────────────────────────────
// ── RESUMEN DEL CLIENTE SELECCIONADO (se muestra al elegirlo en el buscador) ──
const ResumenClienteSelBase=({clienteId,creditos=[],productos=[],t})=>{
  if(!clienteId)return null;
  const cid=+clienteId;
  const credAct=creditos.filter(c=>c.clienteId===cid&&c.estado!=="Finalizado");
  const prodAct=productos.filter(p=>p.clienteId===cid&&p.estado!=="Finalizado");
  const credFinArr=creditos.filter(c=>c.clienteId===cid&&c.estado==="Finalizado");
  const prodFinArr=productos.filter(p=>p.clienteId===cid&&p.estado==="Finalizado");
  const credFin=credFinArr.length;
  const prodFin=prodFinArr.length;

  // Detecta si una operación finalizada tuvo algún atraso en su momento:
  // cuota pagada después de su vencimiento, o mora aplicada en alguna cuota.
  const tuvoAtraso=(op)=>{
    const cuotas=op.detalleCuotas||[];
    const pagoTarde=cuotas.some(d=>d.fechaPago&&d.fechaVenc&&parseFechaFlex(d.fechaPago)>parseFechaFlex(d.fechaVenc));
    const tuvoMora=cuotas.some(d=>d.valorCuotaEditado&&d.valorCuotaEditado>(op.valorCuota||0));
    const flagHist=(op.historial||[]).some(h=>h.tipo==="atraso"||h.tipo==="moroso");
    return pagoTarde||tuvoMora||flagHist;
  };

  // Sin operaciones activas → revisar historial finalizado antes de decir "limpio"
  if(credAct.length===0&&prodAct.length===0){
    const finalizadas=[...credFinArr,...prodFinArr];
    const atrasadas=finalizadas.filter(tuvoAtraso).length;
    const totalFin=credFin+prodFin;
    if(atrasadas>0){
      return(
        <div style={{background:"#f59e0b12",border:"1px solid #f59e0b35",borderRadius:10,padding:"11px 14px",marginBottom:14,display:"flex",alignItems:"center",gap:10}}>
          <span style={{fontSize:18}}>⚠️</span>
          <div>
            <div style={{fontSize:12,fontWeight:700,color:"#f59e0b"}}>Sin deudas activas, pero con antecedentes de atraso</div>
            <div style={{fontSize:11,color:t.sub,marginTop:1}}>
              {totalFin} crédito{totalFin!==1?"s":""} finalizado{totalFin!==1?"s":""} · {atrasadas} se atrasó{atrasadas!==1?"ron":""} en su momento
            </div>
          </div>
        </div>
      );
    }
    return(
      <div style={{background:"#10b98112",border:"1px solid #10b98130",borderRadius:10,padding:"11px 14px",marginBottom:14,display:"flex",alignItems:"center",gap:10}}>
        <span style={{fontSize:18}}>✅</span>
        <div>
          <div style={{fontSize:12,fontWeight:700,color:"#10b981"}}>Cliente sin deudas activas</div>
          <div style={{fontSize:11,color:t.sub,marginTop:1}}>
            {totalFin>0?`Historial: ${totalFin} operación${totalFin!==1?"es":""} finalizada${totalFin!==1?"s":""}, todas al día ✓`:"Primera operación con este cliente"}
          </div>
        </div>
      </div>
    );
  }

  const hoyR=new Date();hoyR.setHours(0,0,0,0);
  const deudaTotal=credAct.reduce((s,c)=>s+(c.saldoPendiente||0),0)+prodAct.reduce((s,p)=>s+(p.saldoPendiente||0),0);
  // Cuotas vencidas sin pagar en todas las operaciones activas
  const vencidas=[...credAct,...prodAct].reduce((s,o)=>{
    return s+(o.detalleCuotas||[]).filter(d=>d.estado!=="Pagada"&&d.fechaVenc&&new Date(d.fechaVenc)<hoyR).length;
  },0);
  const hayMora=[...credAct,...prodAct].some(o=>o.estado==="Moroso"||o.estado==="Atrasado")||vencidas>0;
  const col=hayMora?"#ef4444":"#f59e0b";

  return(
    <div style={{background:`${col}10`,border:`1px solid ${col}35`,borderRadius:10,padding:"12px 14px",marginBottom:14}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:9,flexWrap:"wrap",gap:6}}>
        <div style={{display:"flex",alignItems:"center",gap:7}}>
          <span style={{fontSize:15}}>{hayMora?"⚠️":"ℹ️"}</span>
          <span style={{fontSize:12,fontWeight:800,color:col}}>
            Ya tiene {credAct.length+prodAct.length} operación{credAct.length+prodAct.length!==1?"es":""} activa{credAct.length+prodAct.length!==1?"s":""}
          </span>
          {vencidas>0&&<span style={{fontSize:10,background:"#ef4444",color:"#fff",borderRadius:20,padding:"1px 7px",fontWeight:700}}>{vencidas} cuota{vencidas!==1?"s":""} vencida{vencidas!==1?"s":""}</span>}
        </div>
        <div style={{textAlign:"right"}}>
          <div style={{fontSize:9,color:t.sub,fontWeight:700,textTransform:"uppercase"}}>Debe</div>
          <div style={{fontSize:14,fontWeight:900,color:col}}>{fmt(deudaTotal)}</div>
        </div>
      </div>
      <div style={{display:"flex",flexDirection:"column",gap:5,maxHeight:150,overflowY:"auto"}}>
        {credAct.map(c=>{
          const vEs=(c.detalleCuotas||[]).filter(d=>d.estado!=="Pagada"&&d.fechaVenc&&new Date(d.fechaVenc)<hoyR).length;
          return(
            <div key={"c"+c.id} style={{display:"flex",justifyContent:"space-between",alignItems:"center",gap:8,background:t.card,borderRadius:7,padding:"6px 10px"}}>
              <div style={{display:"flex",alignItems:"center",gap:6,minWidth:0}}>
                <span style={{fontSize:9,background:CELESTE,color:"#0B1F2E",borderRadius:20,padding:"1px 6px",fontWeight:700,flexShrink:0}}>💳 Crédito</span>
                <span style={{fontSize:11,color:t.sub,whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{c.cuotasPagadas}/{c.cuotas} · {c.frecuencia} · Próx: {fmtFecha(c.proximoPago)}</span>
              </div>
              <div style={{display:"flex",alignItems:"center",gap:6,flexShrink:0}}>
                {vEs>0&&<span style={{fontSize:9,color:"#ef4444",fontWeight:700}}>{vEs} venc.</span>}
                <span style={{fontSize:11,fontWeight:800,color:t.text}}>{fmt(c.saldoPendiente)}</span>
              </div>
            </div>
          );
        })}
        {prodAct.map(p=>{
          const vEs=(p.detalleCuotas||[]).filter(d=>d.estado!=="Pagada"&&d.fechaVenc&&new Date(d.fechaVenc)<hoyR).length;
          return(
            <div key={"p"+p.id} style={{display:"flex",justifyContent:"space-between",alignItems:"center",gap:8,background:t.card,borderRadius:7,padding:"6px 10px"}}>
              <div style={{display:"flex",alignItems:"center",gap:6,minWidth:0}}>
                <span style={{fontSize:9,background:"#8b5cf6",color:"#fff",borderRadius:20,padding:"1px 6px",fontWeight:700,flexShrink:0}}>🛒 {p.producto}</span>
                <span style={{fontSize:11,color:t.sub,whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{p.cuotasPagadas}/{p.cuotas} · {p.frecuencia}</span>
              </div>
              <div style={{display:"flex",alignItems:"center",gap:6,flexShrink:0}}>
                {vEs>0&&<span style={{fontSize:9,color:"#ef4444",fontWeight:700}}>{vEs} venc.</span>}
                <span style={{fontSize:11,fontWeight:800,color:t.text}}>{fmt(p.saldoPendiente)}</span>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
};

const ResumenClienteSel=({clienteId,creditos=[],productos=[],t})=>(
  <>
    <ResumenClienteSelBase clienteId={clienteId} creditos={creditos} productos={productos} t={t}/>
    <PerfilMini clienteId={clienteId} creditos={creditos} productos={productos} t={t}/>
  </>
);

// ── NOTAS RÁPIDAS DE UN CRÉDITO/VENTA ─────────────────────────────────────────
// Guarda una bitácora con fecha en el campo `comentarios` (JSON). Sirve para
// anotar "va a pagar el 5, no está trabajando", etc. Se usa en Créditos y en Pagos.
const parseNotasOp=(raw)=>{
  if(!raw)return [];
  try{const arr=JSON.parse(raw);return Array.isArray(arr)?arr:(raw.trim()?[{id:1,texto:raw,fecha:""}]:[]);}
  catch{return raw.trim()?[{id:1,texto:raw,fecha:""}]:[];}
};

const ModalNotas=({open,onClose,item,tabla,onSaved,t})=>{
  const [lista,setLista]=React.useState([]);
  const [nueva,setNueva]=React.useState("");
  const [saving,setSaving]=React.useState(false);
  React.useEffect(()=>{if(open&&item)setLista(parseNotasOp(item.comentarios));},[open,item]);
  if(!open||!item)return null;

  const persistir=async(nuevaLista)=>{
    const json=JSON.stringify(nuevaLista);
    setLista(nuevaLista);
    try{
      await sb.from(tabla).update({comentarios:json}).eq("id",item.id);
      if(onSaved)onSaved(item.id,json);
    }catch(e){}
  };
  const agregar=async()=>{
    if(!nueva.trim())return;
    setSaving(true);
    const ahora=new Date();
    const fecha=ahora.toLocaleDateString("es-AR")+" "+ahora.toLocaleTimeString("es-AR",{hour:"2-digit",minute:"2-digit"});
    await persistir([{id:Date.now(),texto:nueva.trim(),fecha},...lista]);
    setNueva("");setSaving(false);
  };
  const borrar=async(id)=>{
    if(!window.confirm("¿Borrar esta nota?"))return;
    await persistir(lista.filter(n=>n.id!==id));
  };

  return(
    <div onClick={onClose} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.55)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1000,padding:16}}>
      <div onClick={e=>e.stopPropagation()} className="cc-modal" style={{background:t.card,borderRadius:16,padding:"22px 24px",width:"94%",maxWidth:480,maxHeight:"85vh",overflowY:"auto",boxShadow:"0 24px 64px rgba(0,0,0,0.35)",border:`1px solid ${t.border}`}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:4}}>
          <div>
            <h3 style={{margin:"0 0 2px",fontSize:16,fontWeight:800,color:t.text}}>📝 Notas</h3>
            <p style={{margin:0,fontSize:12,color:t.sub}}>{item.clienteNombre}{item.producto?` · ${item.producto}`:""}</p>
          </div>
          <button onClick={onClose} style={{background:"none",border:"none",cursor:"pointer",color:t.sub,padding:4}}><Icon name="close" size={18}/></button>
        </div>

        <div style={{display:"flex",gap:8,margin:"14px 0",alignItems:"stretch"}}>
          <textarea value={nueva} onChange={e=>setNueva(e.target.value)} rows={2} autoFocus
            placeholder="Ej: Va a pagar el 5, no está trabajando..."
            onKeyDown={e=>{if(e.key==="Enter"&&(e.ctrlKey||e.metaKey)){e.preventDefault();agregar();}}}
            style={{flex:1,padding:"10px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box",resize:"vertical",fontFamily:"inherit"}}/>
          <button onClick={agregar} disabled={!nueva.trim()||saving}
            style={{background:nueva.trim()?t.accent:t.border,color:nueva.trim()?t.onAccent:t.sub,border:"none",borderRadius:8,padding:"0 16px",fontWeight:700,fontSize:13,cursor:nueva.trim()?"pointer":"default",whiteSpace:"nowrap"}}>
            {saving?"...":"+ Agregar"}
          </button>
        </div>

        {lista.length===0?(
          <div style={{textAlign:"center",padding:"24px 0",color:t.sub}}>
            <div style={{fontSize:26,marginBottom:6}}>📋</div>
            <div style={{fontSize:12}}>Sin notas todavía</div>
          </div>
        ):(
          <div style={{display:"flex",flexDirection:"column",gap:8}}>
            {lista.map(n=>(
              <div key={n.id} style={{background:t.bg,borderRadius:9,padding:"10px 12px",borderLeft:`3px solid ${t.accent}`}}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",gap:8}}>
                  <div style={{fontSize:13,color:t.text,lineHeight:1.4,whiteSpace:"pre-wrap",flex:1}}>{n.texto}</div>
                  <button onClick={()=>borrar(n.id)} style={{background:"none",border:"none",cursor:"pointer",color:t.sub,padding:2,flexShrink:0}}><Icon name="trash" size={13}/></button>
                </div>
                {n.fecha&&<div style={{fontSize:10,color:t.sub,marginTop:5,fontWeight:600}}>🕐 {n.fecha}</div>}
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
};

// ── DOCUMENTOS CON FIRMA ELECTRÓNICA (pagaré / contrato de mutuo) ────────────
const esc=(v)=>String(v==null?"":v).replace(/[&<>"']/g,m=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[m]));
const numALetras=(num)=>{
  const n=Math.floor(Math.abs(num||0));
  if(n===0)return "cero";
  const U=["","uno","dos","tres","cuatro","cinco","seis","siete","ocho","nueve","diez","once","doce","trece","catorce","quince","dieciséis","diecisiete","dieciocho","diecinueve","veinte","veintiuno","veintidós","veintitrés","veinticuatro","veinticinco","veintiséis","veintisiete","veintiocho","veintinueve"];
  const D=["","","","treinta","cuarenta","cincuenta","sesenta","setenta","ochenta","noventa"];
  const C=["","ciento","doscientos","trescientos","cuatrocientos","quinientos","seiscientos","setecientos","ochocientos","novecientos"];
  const menos1000=(x)=>{
    if(x===0)return "";
    if(x===100)return "cien";
    let r="";
    const c=Math.floor(x/100),resto=x%100;
    if(c)r+=C[c]+(resto?" ":"");
    if(resto<30)r+=U[resto];
    else{const d=Math.floor(resto/10),u=resto%10;r+=D[d]+(u?" y "+U[u]:"");}
    return r;
  };
  const miles=(x)=>{
    if(x<1000)return menos1000(x);
    const m=Math.floor(x/1000),r=x%1000;
    return (m===1?"mil":menos1000(m).replace(/uno$/,"un")+" mil")+(r?" "+menos1000(r):"");
  };
  if(n<1000000)return miles(n);
  const mm=Math.floor(n/1000000),r=n%1000000;
  return (mm===1?"un millón":miles(mm).replace(/uno$/,"un")+" millones")+(r?" "+miles(r):"");
};
const fechaLarga=(d)=>d.toLocaleDateString("es-AR",{day:"numeric",month:"long",year:"numeric"});
const leerAcreedor=()=>{try{return JSON.parse(localStorage.getItem("cc_acreedor")||"{}");}catch{return {};}};
const armarDocumento=(tipo,c,cli,ac)=>{
  const det=c.detalleCuotas||[];
  const ven=det.map(d=>d.fechaVenc).filter(Boolean).sort();
  const primera=ven[0]?fmtFecha(ven[0]):"—";
  const ultima=ven.length?fmtFecha(ven[ven.length-1]):"—";
  const total=c.totalCobrar||Math.round((c.valorCuota||0)*(c.cuotas||1));
  const hoy=fechaLarga(new Date());
  const ciudad=esc(ac.ciudad||"");
  const acre=`${esc(ac.nombre||"__________")}${ac.dni?`, DNI ${esc(ac.dni)}`:""}${ac.domicilio?`, con domicilio en ${esc(ac.domicilio)}`:""}`;
  const deudor=`${esc(c.clienteNombre)}${cli?.dni?`, DNI ${esc(cli.dni)}`:""}`;
  const frec=String(c.frecuencia||"mensual").toLowerCase();
  const plan=`${c.cuotas} cuota${c.cuotas!==1?"s":""} ${frec}${c.cuotas!==1?"es":""} de $ ${fmt(c.valorCuota).replace(/^\$\s?/,"")}, venciendo la primera el ${primera} y la última el ${ultima}`;
  const p="margin:0 0 10px;text-align:justify;line-height:1.6";
  if(tipo==="pagare"){
    return{titulo:"Pagaré",html:`<div style="font-family:Arial,sans-serif;font-size:13px;color:#1a1a2e;padding:6px 2px">
<div style="text-align:center;font-size:20px;font-weight:700;letter-spacing:2px;margin-bottom:4px">PAGARÉ</div>
<div style="text-align:center;font-size:16px;font-weight:700;margin-bottom:16px">Por $ ${fmt(total).replace(/^\$\s?/,"")}</div>
<p style="${p}">En ${ciudad||"__________"}, a ${hoy}.</p>
<p style="${p}">Debo y pagaré <b>sin protesto</b> (art. 50 del Decreto-Ley 5965/63) a ${acre}, o a su orden, la suma de <b>PESOS ${esc(numALetras(total).toUpperCase())} ($ ${fmt(total).replace(/^\$\s?/,"")})</b>, pagadera en ${plan}.</p>
<p style="${p}">Valor recibido en efectivo a mi entera satisfacción. El pago deberá efectuarse en el domicilio del acreedor o donde éste indique. La mora se producirá de pleno derecho por el solo vencimiento de los plazos, sin necesidad de interpelación alguna.</p>
<p style="${p}">Para todos los efectos legales de este pagaré me someto a los tribunales ordinarios de ${ciudad||"la ciudad del acreedor"}.</p>
<p style="${p}">Deudor: <b>${deudor}</b></p>
</div>`};
  }
  return{titulo:"Contrato de mutuo",html:`<div style="font-family:Arial,sans-serif;font-size:13px;color:#1a1a2e;padding:6px 2px">
<div style="text-align:center;font-size:20px;font-weight:700;letter-spacing:1px;margin-bottom:16px">CONTRATO DE MUTUO</div>
<p style="${p}">En ${ciudad||"__________"}, a ${hoy}, entre ${acre} (en adelante, el <b>ACREEDOR</b>) y ${deudor} (en adelante, el <b>DEUDOR</b>), se celebra el presente contrato de mutuo, sujeto a las siguientes cláusulas:</p>
<p style="${p}"><b>PRIMERA – Objeto.</b> El ACREEDOR entrega en este acto al DEUDOR, en calidad de mutuo, la suma de <b>PESOS ${esc(numALetras(c.monto).toUpperCase())} ($ ${fmt(c.monto).replace(/^\$\s?/,"")})</b>, que el DEUDOR declara recibir en efectivo a su entera satisfacción, sirviendo la firma del presente de formal recibo.</p>
<p style="${p}"><b>SEGUNDA – Devolución.</b> El DEUDOR se obliga a devolver el capital con más los intereses y gastos convenidos, lo que totaliza <b>PESOS ${esc(numALetras(total).toUpperCase())} ($ ${fmt(total).replace(/^\$\s?/,"")})</b>, en ${plan}.</p>
<p style="${p}"><b>TERCERA – Mora.</b> La mora se producirá de pleno derecho por el solo vencimiento de cualquiera de los plazos pactados, sin necesidad de interpelación judicial o extrajudicial. Producida la mora, el ACREEDOR podrá exigir la totalidad de lo adeudado.</p>
<p style="${p}"><b>CUARTA – Imputación de pagos.</b> Los pagos parciales se imputarán primero a gastos, luego a intereses y por último a capital.</p>
<p style="${p}"><b>QUINTA – Pagaré.</b> En garantía de lo adeudado, el DEUDOR suscribe un pagaré a favor del ACREEDOR por el total indicado en la cláusula segunda.</p>
<p style="${p}"><b>SEXTA – Firma electrónica.</b> Las partes reconocen la validez de la firma electrónica del DEUDOR realizada en forma remota, conforme a la Ley 25.506, y acuerdan que los datos de fecha, hora y dispositivo registrados al firmar forman parte de la constancia de su consentimiento.</p>
<p style="${p}"><b>SÉPTIMA – Domicilio y jurisdicción.</b> Las partes constituyen domicilio en los indicados en el encabezado y se someten a los tribunales ordinarios de ${ciudad||"la ciudad del ACREEDOR"}.</p>
<p style="${p}">En prueba de conformidad, el DEUDOR firma electrónicamente el presente.</p>
</div>`};
};
const htmlFirmado=(f)=>{
  const fd=f.firmado_at?new Date(f.firmado_at).toLocaleString("es-AR"):"";
  return `${f.contenido||""}
<div style="margin-top:22px;padding-top:12px;border-top:1px solid #cbd5e1;font-family:Arial,sans-serif;font-size:12px;color:#1a1a2e">
<img src="${esc(f.firma_img||"")}" alt="Firma" style="height:90px;max-width:260px;object-fit:contain;display:block"/>
<div style="border-top:1px solid #64748b;width:260px;padding-top:3px;font-size:11px;color:#475569">Firma del deudor</div>
<div style="margin-top:10px"><b>${esc(f.firmante_nombre)}</b> · DNI ${esc(f.firmante_dni)}<br>Domicilio: ${esc(f.firmante_domicilio)}</div>
<div style="margin-top:10px;background:#f1f5f9;border-radius:8px;padding:8px 10px;font-size:10px;color:#475569;line-height:1.5">Constancia de firma electrónica — Firmado el ${esc(fd)}<br>Dispositivo: ${esc((f.user_agent||"").slice(0,120))}<br>Huella digital (SHA-256): ${esc(f.hash||"")}</div>
</div>`;
};
const sqlFirmas=`create table if not exists firmas (
  id uuid primary key default gen_random_uuid(),
  token text unique not null,
  usuario_id bigint,
  credito_id bigint,
  tipo text,
  titulo text,
  contenido text,
  estado text default 'pendiente',
  firma_img text,
  firmante_nombre text,
  firmante_dni text,
  firmante_domicilio text,
  firmado_at timestamptz,
  user_agent text,
  hash text,
  created_at timestamptz default now()
);
alter table firmas enable row level security;
create policy "firmas_todo" on firmas for all using (true) with check (true);`;

const DocsCredito=({c,cli,usuarioId,onClose,onChange,t})=>{
  const [lista,setLista]=useState(null);
  const [err,setErr]=useState("");
  const [ac,setAc]=useState(leerAcreedor());
  const [editAc,setEditAc]=useState(()=>{const a=leerAcreedor();return !(a.nombre&&a.ciudad);});
  const [busy,setBusy]=useState("");
  const cargar=async()=>{
    const {data,error}=await sb.from("firmas").select("*").eq("credito_id",c.id).order("created_at",{ascending:false});
    if(error){setErr("tabla");setLista([]);return;}
    setLista(data||[]);if(onChange)onChange();
  };
  useEffect(()=>{cargar();},[]); // eslint-disable-line react-hooks/exhaustive-deps
  const acOk=!!(ac.nombre&&ac.ciudad);
  const guardarAc=()=>{try{localStorage.setItem("cc_acreedor",JSON.stringify(ac));}catch(e){}setEditAc(false);};
  const crear=async(tipo)=>{
    if(!acOk){setEditAc(true);return;}
    setBusy(tipo);
    const doc=armarDocumento(tipo,c,cli,ac);
    const token=Array.from(crypto.getRandomValues(new Uint8Array(18))).map(b=>b.toString(36).padStart(2,"0")).join("").slice(0,28);
    const {error}=await sb.from("firmas").insert({token,usuario_id:usuarioId||0,credito_id:c.id,tipo,titulo:doc.titulo,contenido:doc.html,estado:"pendiente"});
    setBusy("");
    if(error){alert("No se pudo crear: "+error.message);return;}
    await cargar();
  };
  const borrar=async(f,firmado)=>{
    if(!window.confirm(firmado?"¿Borrar este documento firmado? Se pierde la firma y el cliente tendrá que firmar de nuevo.":"¿Descartar este link? El cliente ya no va a poder firmarlo."))return;
    await sb.from("firmas").delete().eq("id",f.id);await cargar();
  };
  const linkDe=(f)=>`${window.location.origin}/?firmar=${f.token}`;
  const copiar=async(f)=>{try{await navigator.clipboard.writeText(linkDe(f));alert("Link copiado");}catch(e){window.prompt("Copiá el link:",linkDe(f));}};
  const wa=(f)=>{
    const num=(cli?.tel||"").replace(/\D/g,"");
    const msg=`Hola ${cli?.nombre||""}, te paso el ${f.titulo.toLowerCase()} de tu crédito para firmar desde el celular: ${linkDe(f)}`;
    window.open(`https://wa.me/${num?("54"+num):""}?text=${encodeURIComponent(msg)}`,"_blank");
  };
  const inp={width:"100%",boxSizing:"border-box",background:t.input,border:`1px solid ${t.inputBorder}`,color:t.text,borderRadius:10,padding:"9px 11px",fontSize:13,outline:"none",marginBottom:8};
  const ultimo=(tipo)=>(lista||[]).find(f=>f.tipo===tipo);
  return(
    <div onClick={onClose} style={{position:"fixed",inset:0,zIndex:440,background:"rgba(4,12,20,0.6)",display:"flex",alignItems:"center",justifyContent:"center",padding:14}}>
      <div onClick={e=>e.stopPropagation()} style={{background:t.card,borderRadius:22,border:`1px solid ${t.border}`,padding:18,width:"100%",maxWidth:460,maxHeight:"92vh",overflowY:"auto"}}>
        <div style={{display:"flex",alignItems:"center",marginBottom:2}}>
          <div style={{flex:1,fontSize:16,fontWeight:800,color:t.text}}>📝 Documentos para firmar</div>
          <button onClick={onClose} style={{background:"none",border:"none",color:t.sub,fontSize:22,cursor:"pointer"}}>✕</button>
        </div>
        <div style={{fontSize:12,color:t.sub,marginBottom:12}}>{c.clienteNombre} · {fmt(c.monto)} · {c.cuotas} cuotas</div>

        {err==="tabla"&&(
          <div style={{background:"#f59e0b1f",border:"1px solid #f59e0b66",borderRadius:12,padding:12,fontSize:12,color:t.text,marginBottom:12}}>
            Falta crear la tabla de firmas en Supabase. Copiá esto en SQL Editor y tocá Run:
            <textarea readOnly value={sqlFirmas} rows={6} onFocus={e=>e.target.select()} style={{...inp,marginTop:8,fontFamily:"monospace",fontSize:11}}/>
          </div>
        )}

        <div style={{background:t.bg,borderRadius:12,padding:10,marginBottom:12}}>
          <div style={{display:"flex",alignItems:"center"}}>
            <span style={{flex:1,fontSize:12,fontWeight:700,color:t.text}}>Tus datos (aparecen en los documentos)</span>
            {!editAc&&<button onClick={()=>setEditAc(true)} style={{background:"none",border:"none",color:t.accent,fontSize:12,fontWeight:700,cursor:"pointer"}}>Editar</button>}
          </div>
          {editAc?(
            <div style={{marginTop:8}}>
              <input style={inp} placeholder="Nombre (o nombre del negocio, ej: Créditos AR)" value={ac.nombre||""} onChange={e=>setAc({...ac,nombre:e.target.value})}/>
              <input style={inp} placeholder="DNI (opcional)" inputMode="numeric" value={ac.dni||""} onChange={e=>setAc({...ac,dni:e.target.value})}/>
              <input style={inp} placeholder="Domicilio (opcional)" value={ac.domicilio||""} onChange={e=>setAc({...ac,domicilio:e.target.value})}/>
              <input style={inp} placeholder="Ciudad, provincia" value={ac.ciudad||""} onChange={e=>setAc({...ac,ciudad:e.target.value})}/>
              <button onClick={guardarAc} disabled={!acOk} style={{width:"100%",background:acOk?CELESTE:t.border,color:"#0B1F2E",border:"none",borderRadius:10,padding:"10px",fontWeight:800,fontSize:13,cursor:"pointer"}}>Guardar mis datos</button>
            </div>
          ):(
            <div style={{fontSize:12,color:t.sub,marginTop:4}}>{[ac.nombre,ac.dni&&`DNI ${ac.dni}`,ac.domicilio,ac.ciudad].filter(Boolean).join(" · ")}</div>
          )}
        </div>

        {lista===null&&<div style={{color:t.sub,fontSize:13,padding:10}}>Cargando…</div>}
        {lista!==null&&["pagare","mutuo"].map(tipo=>{
          const f=ultimo(tipo);
          const nombre=tipo==="pagare"?"Pagaré":"Contrato de mutuo";
          const estado=!f?"Sin generar":f.estado==="firmado"?"Firmado":"Esperando firma";
          const col=!f?t.sub:f.estado==="firmado"?"#10b981":"#f59e0b";
          return(
            <div key={tipo} style={{border:`1px solid ${t.border}`,borderRadius:14,padding:12,marginBottom:10}}>
              <div style={{display:"flex",alignItems:"center",gap:8}}>
                <span style={{flex:1,fontSize:14,fontWeight:800,color:t.text}}>{nombre}</span>
                <span style={{fontSize:11,fontWeight:800,color:col,background:`${col}22`,borderRadius:20,padding:"3px 10px"}}>{estado}</span>
              </div>
              {!f&&<button disabled={busy===tipo} onClick={()=>crear(tipo)} style={{width:"100%",marginTop:10,background:CELESTE,color:"#0B1F2E",border:"none",borderRadius:10,padding:"11px",fontWeight:800,fontSize:13,cursor:"pointer"}}>{busy===tipo?"Creando…":"Crear link para firmar"}</button>}
              {f&&f.estado!=="firmado"&&(
                <div style={{marginTop:10}}>
                  <input readOnly value={linkDe(f)} onFocus={e=>e.target.select()} style={{...inp,fontSize:11}}/>
                  <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
                    <button onClick={()=>wa(f)} style={{flex:1,background:"#25D366",color:"#fff",border:"none",borderRadius:10,padding:"10px",fontWeight:800,fontSize:12,cursor:"pointer"}}>Enviar por WhatsApp</button>
                    <button onClick={()=>copiar(f)} style={{background:t.bg,color:t.text,border:`1px solid ${t.border}`,borderRadius:10,padding:"10px 12px",fontWeight:700,fontSize:12,cursor:"pointer"}}>Copiar link</button>
                    <button onClick={()=>borrar(f)} style={{background:"none",color:"#ef4444",border:"1px solid #fca5a5",borderRadius:10,padding:"10px 12px",fontWeight:700,fontSize:12,cursor:"pointer"}}>Descartar</button>
                  </div>
                  <div style={{fontSize:11,color:t.sub,marginTop:6}}>Esta pantalla no se actualiza sola: cerrala y volvela a abrir para ver si ya firmó.</div>
                </div>
              )}
              {f&&f.estado==="firmado"&&(
                <div style={{marginTop:8}}>
                  <div style={{fontSize:12,color:t.sub}}>Firmó {f.firmante_nombre} (DNI {f.firmante_dni}) el {new Date(f.firmado_at).toLocaleString("es-AR")}</div>
                  <button onClick={()=>abrirPDF(htmlFirmado(f),`${f.titulo}_${c.clienteNombre.replace(/ /g,"_")}`)} style={{width:"100%",marginTop:8,background:"#10b981",color:"#fff",border:"none",borderRadius:10,padding:"11px",fontWeight:800,fontSize:13,cursor:"pointer"}}>Ver / descargar PDF firmado</button>
                  <button onClick={()=>borrar(f,true)} style={{width:"100%",marginTop:8,background:"none",color:"#ef4444",border:"1px solid #fca5a5",borderRadius:10,padding:"10px",fontWeight:700,fontSize:12,cursor:"pointer"}}>Borrar y volver a pedir la firma</button>
                </div>
              )}
            </div>
          );
        })}
        <div style={{fontSize:10.5,color:t.sub,lineHeight:1.5,marginTop:6}}>Los modelos son generales. Conviene que un abogado o escribano los revise una vez. La firma electrónica tiene validez entre las partes, pero si hay conflicto, hay que probar que el firmante es quien dice ser.</div>
      </div>
    </div>
  );
};

// ── PÁGINA PÚBLICA PARA QUE EL CLIENTE FIRME (link con ?firmar=TOKEN) ────────
const FirmarPublico=({token})=>{
  const [f,setF]=useState(undefined);
  const [nombre,setNombre]=useState("");
  const [dni,setDni]=useState("");
  const [dom,setDom]=useState("");
  const [ok,setOk]=useState(false);
  const [trazo,setTrazo]=useState(false);
  const [env,setEnv]=useState(false);
  const [msg,setMsg]=useState("");
  const cv=useRef(null);
  const dib=useRef(false);
  useEffect(()=>{
    (async()=>{
      const {data}=await sb.from("firmas").select("*").eq("token",token).maybeSingle();
      setF(data||null);
    })();
  },[token]);
  useEffect(()=>{
    const c=cv.current;if(!c)return;
    const ctx=c.getContext("2d");ctx.lineWidth=3;ctx.lineCap="round";ctx.lineJoin="round";ctx.strokeStyle="#0b1220";
  },[f]);
  const pos=(e)=>{const c=cv.current,r=c.getBoundingClientRect();return{x:(e.clientX-r.left)*c.width/r.width,y:(e.clientY-r.top)*c.height/r.height};};
  const ini=(e)=>{e.preventDefault();dib.current=true;const p=pos(e),ctx=cv.current.getContext("2d");ctx.beginPath();ctx.moveTo(p.x,p.y);try{cv.current.setPointerCapture(e.pointerId);}catch(x){}};
  const mov=(e)=>{if(!dib.current)return;e.preventDefault();const p=pos(e),ctx=cv.current.getContext("2d");ctx.lineTo(p.x,p.y);ctx.stroke();setTrazo(true);};
  const fin=()=>{dib.current=false;};
  const limpiar=()=>{const c=cv.current;c.getContext("2d").clearRect(0,0,c.width,c.height);setTrazo(false);};
  const firmar=async()=>{
    setMsg("");
    if(nombre.trim().length<5)return setMsg("Escribí tu nombre y apellido completos.");
    if(dni.replace(/\D/g,"").length<7)return setMsg("Revisá tu DNI.");
    if(dom.trim().length<5)return setMsg("Escribí tu domicilio.");
    if(!trazo)return setMsg("Dibujá tu firma en el recuadro.");
    if(!ok)return setMsg("Tenés que aceptar para firmar.");
    setEnv(true);
    try{
      const img=cv.current.toDataURL("image/png");
      const ahora=new Date().toISOString();
      const buf=await crypto.subtle.digest("SHA-256",new TextEncoder().encode(`${f.contenido}|${nombre.trim()}|${dni.trim()}|${dom.trim()}|${ahora}|${img.length}`));
      const hash=Array.from(new Uint8Array(buf)).map(b=>b.toString(16).padStart(2,"0")).join("");
      const {error}=await sb.from("firmas").update({estado:"firmado",firma_img:img,firmante_nombre:nombre.trim(),firmante_dni:dni.trim(),firmante_domicilio:dom.trim(),firmado_at:ahora,user_agent:navigator.userAgent,hash}).eq("token",token).eq("estado","pendiente");
      if(error)throw error;
      setF({...f,estado:"firmado"});
    }catch(e){setMsg("No se pudo guardar tu firma. Revisá tu conexión e intentá de nuevo.");}
    setEnv(false);
  };
  const wrap={minHeight:"100vh",background:"#eef3f9",padding:"16px 12px",fontFamily:"Arial,sans-serif",color:"#1a1a2e",boxSizing:"border-box"};
  const box={maxWidth:560,margin:"0 auto",background:"#fff",borderRadius:16,padding:"18px 18px",boxShadow:"0 2px 14px rgba(0,0,0,0.08)"};
  const inp={width:"100%",boxSizing:"border-box",border:"1px solid #cbd5e1",borderRadius:10,padding:"11px 12px",fontSize:15,marginBottom:10,outline:"none"};
  if(f===undefined)return <div style={wrap}><div style={box}>Cargando…</div></div>;
  if(f===null)return <div style={wrap}><div style={box}><b>Este link no existe o fue descartado.</b><p style={{color:"#64748b"}}>Pedile uno nuevo a quien te lo envió.</p></div></div>;
  if(f.estado==="firmado")return <div style={wrap}><div style={{...box,textAlign:"center"}}><div style={{fontSize:42}}>✅</div><div style={{fontSize:18,fontWeight:700,margin:"6px 0"}}>Documento firmado</div><p style={{color:"#64748b",fontSize:14}}>Ya quedó registrada tu firma del {f.titulo?.toLowerCase()}. Podés cerrar esta página.</p></div></div>;
  return(
    <div style={wrap}>
      <div style={box}>
        <div style={{fontSize:12,color:"#64748b",marginBottom:8}}>Leé el documento completo y firmá al final.</div>
        <div style={{border:"1px solid #e2e8f0",borderRadius:12,padding:"10px 12px",marginBottom:16}} dangerouslySetInnerHTML={{__html:f.contenido}}/>
        <div style={{fontWeight:700,marginBottom:8}}>Tus datos</div>
        <input style={inp} placeholder="Nombre y apellido completos" value={nombre} onChange={e=>setNombre(e.target.value)}/>
        <input style={inp} placeholder="DNI" inputMode="numeric" value={dni} onChange={e=>setDni(e.target.value)}/>
        <input style={inp} placeholder="Domicilio (calle, número, ciudad)" value={dom} onChange={e=>setDom(e.target.value)}/>
        <div style={{display:"flex",alignItems:"center",marginBottom:6}}>
          <span style={{flex:1,fontWeight:700}}>Firma con el dedo</span>
          <button onClick={limpiar} style={{background:"none",border:"none",color:"#2563eb",fontSize:13,fontWeight:700,cursor:"pointer"}}>Borrar</button>
        </div>
        <canvas ref={cv} width={640} height={240} onPointerDown={ini} onPointerMove={mov} onPointerUp={fin} onPointerLeave={fin} onPointerCancel={fin}
          style={{width:"100%",height:160,border:"1.5px dashed #94a3b8",borderRadius:12,background:"#fafcff",touchAction:"none",display:"block",marginBottom:12}}/>
        <label style={{display:"flex",gap:10,alignItems:"flex-start",fontSize:13,lineHeight:1.45,marginBottom:12}}>
          <input type="checkbox" checked={ok} onChange={e=>setOk(e.target.checked)} style={{marginTop:3,width:18,height:18}}/>
          <span>Leí y acepto este documento. Reconozco que mi firma electrónica tiene el mismo valor que mi firma a mano entre las partes.</span>
        </label>
        {msg&&<div style={{background:"#fee2e2",color:"#b91c1c",borderRadius:10,padding:"9px 12px",fontSize:13,marginBottom:10}}>{msg}</div>}
        <div style={{display:"flex",gap:8}}>
          <button onClick={limpiar} disabled={env} style={{flex:"0 0 auto",background:"#fff",color:"#b91c1c",border:"1.5px solid #fca5a5",borderRadius:12,padding:"14px 18px",fontSize:15,fontWeight:700,cursor:"pointer"}}>Borrar</button>
          <button onClick={firmar} disabled={env} style={{flex:1,background:"#2563eb",color:"#fff",border:"none",borderRadius:12,padding:"14px",fontSize:16,fontWeight:700,cursor:"pointer"}}>{env?"Guardando…":"Firmar documento"}</button>
        </div>
        <div style={{fontSize:11,color:"#94a3b8",textAlign:"center",marginTop:10}}>Se guarda la fecha, la hora y el dispositivo desde el que firmás.</div>
      </div>
    </div>
  );
};

const Creditos=({creditos,setCreditos,clients,productos=[],usuarioActual,soloVer=false,abrirNuevo=null,onNuevoUsado,abrirRefi=null,onRefiUsado,t})=>{
  const [search,setSearch]=useState("");
  const [filtroEst,setFiltroEst]=useState("Todos");
  const [modal,setModal]=useState(false);
  const [editModal,setEditModal]=useState(false);
  const [creditoEditando,setCreditoEditando]=useState(null);
  const [expandido,setExpandido]=useState(null);
  const [notasItem,setNotasItem]=useState(null);
  const [docsItem,setDocsItem]=useState(null);
  const [firmasMap,setFirmasMap]=useState({});
  const cargarFirmasMap=async()=>{
    try{
      const ids=creditos.map(x=>x.id);if(!ids.length)return;
      const {data,error}=await sb.from("firmas").select("credito_id,tipo,estado").in("credito_id",ids);
      if(error||!data)return;
      const m={};data.forEach(r=>{const k=r.credito_id;m[k]=m[k]||{};if(m[k][r.tipo]!=="firmado")m[k][r.tipo]=r.estado;});
      setFirmasMap(m);
    }catch(e){}
  };
  useEffect(()=>{cargarFirmasMap();},[creditos.length]); // eslint-disable-line react-hooks/exhaustive-deps
  const [loading,setLoading]=useState(false);
  const [refiItem,setRefiItem]=useState(null);
  const [refiForm,setRefiForm]=useState({interes:"25",cuotas:"4",frecuencia:"Mensual",primerPago:""});
  const EF={clienteId:"",monto:"",totalCobrar:"",cuotas:"",frecuencia:"Mensual",fechaOtorg:new Date().toISOString().slice(0,10),primerPago:"",estado:"Al día",comentarios:""};
  const [form,setForm]=useState(EF);
  // Abre "Nuevo crédito" cuando se lo pide el botón + del menú del celular
  useEffect(()=>{
    if(abrirNuevo==="credito"){setForm(EF);setModal(true);if(onNuevoUsado)onNuevoUsado();}
  // eslint-disable-next-line react-hooks/exhaustive-deps
  },[abrirNuevo]);
  const [formEdit,setFormEdit]=useState({monto:"",totalCobrar:"",cuotas:"",frecuencia:"Mensual",estado:"Al día",comentarios:""});
  const filtered=creditos.filter(c=>{const q=search.toLowerCase();return(c.clienteNombre.toLowerCase().includes(q)||c.estado.toLowerCase().includes(q))&&(filtroEst==="Todos"||c.estado===filtroEst);});
  const vc=form.cuotas&&form.totalCobrar?Math.round(+form.totalCobrar/+form.cuotas):0;
  const gan=form.monto&&form.totalCobrar?+form.totalCobrar-+form.monto:0;
  // Fecha sugerida del 1° cobro según otorgamiento + frecuencia
  const primerPagoAuto=generarFechasCuotas(form.fechaOtorg,form.frecuencia,1)[0]||"";
  // Si el usuario la editó a mano usa esa, si no la automática
  const primerPagoReal=form.primerPago||primerPagoAuto;
  const primerPagoEditado=!!form.primerPago&&form.primerPago!==primerPagoAuto;
  const prox=primerPagoReal;

  const abrirEdicion=(c)=>{
    setCreditoEditando(c);
    setFormEdit({monto:c.monto,totalCobrar:c.totalCobrar,cuotas:c.cuotas,frecuencia:c.frecuencia,estado:c.estado,comentarios:c.comentarios||""});
    setEditModal(true);
  };

  // ── REFINANCIACIÓN ──
  const abrirRefinanciar=(c)=>{
    const hoyISO=new Date().toISOString().slice(0,10);
    setRefiItem(c);
    setRefiForm({interes:"25",cuotas:"4",frecuencia:c.frecuencia||"Mensual",primerPago:generarFechasCuotas(hoyISO,c.frecuencia||"Mensual",1)[0]||""});
  };
  useEffect(()=>{
    if(abrirRefi&&abrirRefi.tipo==="credito"){const it=creditos.find(x=>x.id===abrirRefi.id);if(it)abrirRefinanciar(it);if(onRefiUsado)onRefiUsado();}
  // eslint-disable-next-line react-hooks/exhaustive-deps
  },[abrirRefi]);

  const confirmarRefinanciar=async()=>{
    if(!refiItem)return;
    const saldo=refiItem.saldoPendiente||0;
    const interesN=+refiForm.interes||0;
    const cuotasN=+refiForm.cuotas||1;
    const nuevoTotal=Math.round(saldo+saldo*(interesN/100));
    const nuevoVC=Math.round(nuevoTotal/cuotasN);
    // Capital REAL original: si el crédito viejo ya era una refinanciación, arrastramos su capital original.
    // Si no, el capital real es lo que se prestó originalmente (su monto).
    const refiPrevia=(refiItem.historial||[]).find(h=>h.tipo==="refinanciacion");
    const capitalReal=refiPrevia?.capitalOriginal||refiItem.monto||saldo;
    // Ganancia total = todo lo que se va a cobrar menos el capital que realmente se prestó
    const gananciaTotal=nuevoTotal-capitalReal;
    const hoyISO=new Date().toISOString().slice(0,10);
    const primerPago=refiForm.primerPago||generarFechasCuotas(hoyISO,refiForm.frecuencia,1)[0];
    const det=crearDetalleCuotasDesde(primerPago,refiForm.frecuencia,cuotasN);
    if(!window.confirm(`Refinanciar deuda de ${refiItem.clienteNombre}:\n\nSaldo actual: ${fmt(saldo)}\nNuevo total (${interesN}%): ${fmt(nuevoTotal)}\n${cuotasN} cuotas de ${fmt(nuevoVC)}\n\nCapital real prestado: ${fmt(capitalReal)}\nTu ganancia total: ${fmt(gananciaTotal)}\n\nEl crédito anterior quedará marcado como REFINANCIADO.`))return;
    setLoading(true);

    // 1) Marcar el crédito viejo como Finalizado + flag refinanciado
    const histViejo=[...(refiItem.historial||[]),{tipo:"refinanciado",fecha:new Date().toLocaleDateString("es-AR"),saldoRefinanciado:saldo}];
    await sb.from("creditos").update({estado:"Finalizado",historial:histViejo}).eq("id",refiItem.id);

    // 2) Crear el crédito nuevo (refinanciación)
    // monto = capital real ($200.000), total_cobrar = nuevo total, ganancia = todo lo ganado
    const nuevoCredito={
      cliente_id:refiItem.clienteId,cliente_nombre:refiItem.clienteNombre,
      monto:capitalReal,total_cobrar:nuevoTotal,ganancia:gananciaTotal,cuotas:cuotasN,cuotas_pagadas:0,
      valor_cuota:nuevoVC,saldo_cobrado:0,saldo_pendiente:nuevoTotal,frecuencia:refiForm.frecuencia,
      fecha_otorg:hoyISO,proximo_pago:det[0]?.fechaVenc||"",estado:"Al día",
      comentarios:`Refinanciación · saldo refinanciado ${fmt(saldo)} · capital original ${fmt(capitalReal)}`,
      historial:[{tipo:"refinanciacion",fecha:new Date().toLocaleDateString("es-AR"),creditoOrigen:refiItem.id,capitalOriginal:capitalReal,saldoRefinanciado:saldo}],
      detalle_cuotas:det,usuario_id:usuarioActual?.id||0,
    };
    const {data:creado}=await sb.from("creditos").insert(nuevoCredito).select().single();

    // 3) Actualizar estado local
    setCreditos(cs=>{
      const actualizados=cs.map(x=>x.id===refiItem.id?{...x,estado:"Finalizado",historial:histViejo}:x);
      if(creado)return [...actualizados,creditoFromDB(creado)];
      return actualizados;
    });
    setLoading(false);
    setRefiItem(null);
    alert(`✅ Crédito refinanciado. Nuevo crédito de ${fmt(nuevoTotal)} en ${cuotasN} cuotas.`);
  };

  const guardarEdicion=async()=>{
    if(!creditoEditando)return;
    setLoading(true);
    const nuevoVC=Math.round(+formEdit.totalCobrar/+formEdit.cuotas);
    const nuevaGanancia=+formEdit.totalCobrar-+formEdit.monto;
    // Recalcular saldo pendiente manteniendo lo ya cobrado
    const nuevoPendiente=Math.max(0,+formEdit.totalCobrar-creditoEditando.saldoCobrado);
    // Regenerar cuotas si cambiaron cantidad o frecuencia
    const cambioEstructura=+formEdit.cuotas!==creditoEditando.cuotas||formEdit.frecuencia!==creditoEditando.frecuencia;
    let nuevasDet=creditoEditando.detalleCuotas||[];
    if(cambioEstructura){
      nuevasDet=crearDetalleCuotas(creditoEditando.fechaOtorg,formEdit.frecuencia,+formEdit.cuotas,nuevoVC);
      // Marcar cuotas ya pagadas
      for(let i=0;i<Math.min(creditoEditando.cuotasPagadas,nuevasDet.length);i++){
        nuevasDet[i]={...nuevasDet[i],estado:"Pagada",montoPagado:nuevoVC,fechaPago:new Date().toLocaleDateString("es-AR")};
      }
    } else {
      // Solo actualizar valor cuota en las pendientes
      nuevasDet=nuevasDet.map(d=>d.estado==="Pendiente"?{...d,valorCuotaEditado:undefined}:d);
    }
    const proxPendiente=nuevasDet.find(d=>d.estado!=="Pagada");
    const data={
      monto:+formEdit.monto,total_cobrar:+formEdit.totalCobrar,ganancia:nuevaGanancia,
      cuotas:+formEdit.cuotas,valor_cuota:nuevoVC,saldo_pendiente:nuevoPendiente,
      frecuencia:formEdit.frecuencia,estado:formEdit.estado,comentarios:formEdit.comentarios,
      proximo_pago:proxPendiente?.fechaVenc||creditoEditando.proximoPago,
      detalle_cuotas:nuevasDet,
      historial:[...creditoEditando.historial,{tipo:"edicion_credito",fecha:new Date().toLocaleDateString("es-AR"),cambios:`Monto: ${fmt(+formEdit.monto)}, Total: ${fmt(+formEdit.totalCobrar)}, Cuotas: ${formEdit.cuotas}`}]
    };
    await sb.from("creditos").update(data).eq("id",creditoEditando.id);
    setCreditos(cs=>cs.map(c=>c.id===creditoEditando.id?{...c,...creditoFromDB({...c,...{id:c.id,cliente_id:c.clienteId,cliente_nombre:c.clienteNombre,monto:+formEdit.monto,total_cobrar:+formEdit.totalCobrar,ganancia:nuevaGanancia,cuotas:+formEdit.cuotas,cuotas_pagadas:c.cuotasPagadas,valor_cuota:nuevoVC,saldo_cobrado:c.saldoCobrado,saldo_pendiente:nuevoPendiente,frecuencia:formEdit.frecuencia,fecha_otorg:c.fechaOtorg,proximo_pago:proxPendiente?.fechaVenc||c.proximoPago,estado:formEdit.estado,comentarios:formEdit.comentarios,historial:data.historial,detalle_cuotas:nuevasDet}})}:c));
    setLoading(false);setEditModal(false);setCreditoEditando(null);
  };

  const save=async()=>{
    if(!form.clienteId||!form.monto||!form.totalCobrar||!form.cuotas)return;
    const client=clients.find(c=>c.id===+form.clienteId);if(!client)return;
    setLoading(true);
    const v=Math.round(+form.totalCobrar/+form.cuotas);
    // Arranca el cronograma en la fecha de primer cobro (editable por el usuario)
    const det=crearDetalleCuotasDesde(primerPagoReal,form.frecuencia,+form.cuotas);
    const data={cliente_id:+form.clienteId,cliente_nombre:`${client.nombre} ${client.apellido}`,monto:+form.monto,total_cobrar:+form.totalCobrar,ganancia:+form.totalCobrar-+form.monto,cuotas:+form.cuotas,cuotas_pagadas:0,valor_cuota:v,saldo_cobrado:0,saldo_pendiente:+form.totalCobrar,frecuencia:form.frecuencia,fecha_otorg:form.fechaOtorg,proximo_pago:det[0]?.fechaVenc||"",estado:form.estado,comentarios:form.comentarios,historial:[],detalle_cuotas:det,usuario_id:usuarioActual?.id||0};
    const {data:created}=await sb.from("creditos").insert(data).select().single();
    if(created)setCreditos(cs=>[...cs,creditoFromDB(created)]);
    setLoading(false);setModal(false);
  };

  const actualizarCredito=async(cred)=>{
    await sb.from("creditos").update({cuotas_pagadas:cred.cuotasPagadas,saldo_cobrado:cred.saldoCobrado,saldo_pendiente:cred.saldoPendiente,proximo_pago:cred.proximoPago,estado:cred.estado,historial:cred.historial,detalle_cuotas:cred.detalleCuotas}).eq("id",cred.id);
    setCreditos(cs=>cs.map(c=>c.id===cred.id?cred:c));
  };

  const eliminar=async(id)=>{
    if(window.confirm("¿Eliminar este crédito? Se guardará en la papelera por 24 horas.")){
      const credito=creditos.find(c=>c.id===id);
      if(credito){
        // Guardar en papelera antes de eliminar
        await sb.from("papelera").insert({tipo:"credito",datos:credito,eliminado_por:usuarioActual?.nombre||"admin"});
      }
      await sb.from("creditos").delete().eq("id",id);
      setCreditos(cs=>cs.filter(c=>c.id!==id));
    }
  };



  return(
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:22}}>
        <div><h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 2px"}}>Créditos & Préstamos</h1><p style={{color:t.sub,margin:0,fontSize:13}}>{creditos.filter(c=>c.estado!=="Finalizado").length} activos · {creditos.length} totales</p></div>
        <div style={{display:"flex",gap:8}}>
          <button onClick={()=>exportarExcelCreditos(creditos,clients)} style={{background:"#10b981",color:"#fff",border:"none",borderRadius:10,padding:"10px 16px",fontWeight:700,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}>📊 Exportar Excel</button>
          {!soloVer&&<button onClick={()=>{setForm(EF);setModal(true);}} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:10,padding:"10px 18px",fontWeight:700,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}><Icon name="plus" size={15}/>Nuevo crédito</button>}
          {soloVer&&<span style={{background:"#fef3c7",color:"#92400e",padding:"6px 14px",borderRadius:8,fontSize:12,fontWeight:600,display:"flex",alignItems:"center"}}>👁 Solo lectura</span>}
        </div>
      </div>
      <div style={{display:"flex",gap:10,marginBottom:18,flexWrap:"wrap"}}>
        <div style={{flex:1,minWidth:200,position:"relative"}}><input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Buscar..." style={{width:"100%",padding:"10px 14px 10px 40px",borderRadius:10,border:`1px solid ${t.border}`,background:t.card,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/><span style={{position:"absolute",left:13,top:"50%",transform:"translateY(-50%)",color:t.sub}}><Icon name="search" size={16}/></span></div>
        {["Todos","Al día","Atrasado","Moroso","Finalizado"].map(f=><button key={f} onClick={()=>setFiltroEst(f)} style={{padding:"8px 13px",borderRadius:8,border:`1px solid ${filtroEst===f?t.accent:t.border}`,background:filtroEst===f?t.accent:"transparent",color:filtroEst===f?"#fff":t.sub,fontWeight:600,fontSize:12,cursor:"pointer"}}>{f}</button>)}
      </div>
      {creditos.length===0?<div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"60px",textAlign:"center"}}><div style={{fontSize:40,marginBottom:12}}>💳</div><div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:6}}>No hay créditos todavía</div><button onClick={()=>{setForm(EF);setModal(true);}} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:10,padding:"10px 20px",fontWeight:700,cursor:"pointer",marginTop:10}}>+ Nuevo crédito</button></div>:(
        <div style={{display:"grid",gap:14}}>
          {filtered.map(c=>{
            const pct=Math.round((c.cuotasPagadas/c.cuotas)*100);
            const exp=expandido===c.id;
            return(
              <div key={c.id} style={{background:t.card,borderRadius:20,border:`1px solid ${c.estado==="Moroso"?"#fca5a5":c.estado==="Atrasado"?"#fcd34d":t.border}`,overflow:"hidden"}}>
                <div style={{padding:"18px 22px"}}>
                  <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",flexWrap:"wrap",gap:12}}>
                    <div style={{flex:1,minWidth:200}}>
                      <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:6,flexWrap:"wrap"}}>
                        <span style={{fontSize:15,fontWeight:700,color:t.text}}>{c.clienteNombre}</span>
                        <Badge status={c.estado}/>
                        {(c.historial||[]).some(h=>h.tipo==="refinanciado")&&<span style={{fontSize:10,background:"#8b5cf6",color:"#fff",borderRadius:20,padding:"2px 9px",fontWeight:700}}>🔄 Refinanciado</span>}
                        {(c.historial||[]).some(h=>h.tipo==="refinanciacion")&&<span style={{fontSize:10,background:"#10b981",color:"#fff",borderRadius:20,padding:"2px 9px",fontWeight:700}}>✨ Refinanciación</span>}
                        <span style={{fontSize:11,color:t.sub,background:t.bg,padding:"2px 8px",borderRadius:6,fontWeight:600}}>{c.frecuencia}</span>
                      </div>
                      <div style={{display:"flex",gap:18,flexWrap:"wrap"}}>
                        <span style={{fontSize:12,color:t.sub}}>Capital: <strong style={{color:t.text}}>{fmt(c.monto)}</strong></span>
                        <span style={{fontSize:12,color:t.sub}}>Cobrado: <strong style={{color:t.accent2}}>{fmt(c.saldoCobrado)}</strong></span>
                        <span style={{fontSize:12,color:t.sub}}>Pendiente: <strong style={{color:"#ef4444"}}>{fmt(c.saldoPendiente)}</strong></span>
                        <span style={{fontSize:12,color:t.sub}}>Cuota: <strong style={{color:t.text}}>{fmt(c.valorCuota)}</strong></span>
                        <span style={{fontSize:12,color:t.sub}}>Próx.: <strong style={{color:t.text}}>{fmtFecha(c.proximoPago)}</strong></span>
                      </div>
                    </div>
                    <div style={{display:"flex",gap:7,flexWrap:"wrap",alignItems:"center"}}>
                      <button onClick={()=>setExpandido(exp?null:c.id)} style={{background:exp?t.accent:"none",border:`1px solid ${t.accent}`,color:exp?"#fff":t.accent,borderRadius:8,padding:"7px 12px",fontSize:12,fontWeight:700,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}><Icon name="calendar" size={13}/>{exp?"Ocultar":"Ver cuotas"}</button>
                      {(()=>{const nN=parseNotasOp(c.comentarios).length;return(
                        <button onClick={()=>setNotasItem(c)} style={{background:nN>0?"#f59e0b":"none",border:`1px solid ${nN>0?"#f59e0b":t.border}`,color:nN>0?"#fff":t.sub,borderRadius:8,padding:"7px 12px",fontSize:12,fontWeight:700,cursor:"pointer",display:"flex",alignItems:"center",gap:5}} title="Notas del cliente">📝 Notas{nN>0&&<span style={{background:"#fff",color:"#f59e0b",borderRadius:20,padding:"0 6px",fontSize:10,fontWeight:800}}>{nN}</span>}</button>
                      );})()}
                      {!soloVer&&<button onClick={()=>abrirEdicion(c)} style={{background:"none",border:`1px solid ${t.border}`,color:t.sub,borderRadius:8,padding:"7px 10px",fontSize:12,cursor:"pointer",display:"flex",alignItems:"center",gap:3}} title="Editar crédito"><Icon name="edit" size={13}/></button>}
                      {!soloVer&&c.estado!=="Finalizado"&&c.saldoPendiente>0&&<button onClick={()=>abrirRefinanciar(c)} style={{background:"none",border:"1px solid #8b5cf6",color:"#8b5cf6",borderRadius:8,padding:"7px 12px",fontSize:12,fontWeight:700,cursor:"pointer",display:"flex",alignItems:"center",gap:5}} title="Refinanciar deuda">🔄 Refinanciar</button>}
                      <button onClick={()=>generatePDF(c)} style={{background:"none",border:`1px solid ${t.border}`,color:t.sub,borderRadius:8,padding:"7px 10px",fontSize:12,cursor:"pointer",display:"flex",alignItems:"center",gap:3}}><Icon name="pdf" size={13}/></button>
                      {!soloVer&&(()=>{const fm=firmasMap[c.id]||{};const nF=["pagare","mutuo"].filter(k=>fm[k]==="firmado").length;const nP=["pagare","mutuo"].filter(k=>fm[k]==="pendiente").length;const col=nF===2?"#10b981":(nF+nP>0?"#f59e0b":t.sub);return(
                        <button onClick={()=>setDocsItem(c)} style={{background:nF===2?"#10b981":"none",border:`1px solid ${col}`,color:nF===2?"#fff":col,borderRadius:8,padding:"7px 12px",fontSize:12,fontWeight:700,cursor:"pointer"}} title="Pagaré y contrato de mutuo con firma electrónica">✍ {nF===2?"Firmado":nF+nP>0?`Firma ${nF}/2`:"Documentos"}</button>
                      );})()}
                      {!soloVer&&<UploadBtn label={c.pagareUrl?"📄 Pagaré ✓":"📄 Pagaré"} url={c.pagareUrl} accept="image/*,.pdf" color={c.pagareUrl?"#10b981":"#f59e0b"} t={t} onUpload={async(url)=>{await sb.from("creditos").update({pagare_url:url}).eq("id",c.id);setCreditos(cs=>cs.map(x=>x.id===c.id?{...x,pagareUrl:url}:x));}}/>}
                      {!soloVer&&<button onClick={()=>eliminar(c.id)} style={{background:"none",border:"1px solid #fca5a5",color:"#ef4444",borderRadius:8,padding:"7px 10px",fontSize:12,cursor:"pointer",display:"flex",alignItems:"center"}}><Icon name="trash" size={13}/></button>}
                    </div>
                  </div>
                  <div style={{marginTop:14}}>
                    <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}><span style={{fontSize:11,color:t.sub}}>{c.cuotasPagadas}/{c.cuotas} cuotas</span><span style={{fontSize:11,fontWeight:700,color:t.text}}>{pct}%</span></div>
                    <div style={{height:7,borderRadius:4,background:t.border,overflow:"hidden"}}><div style={{width:`${pct}%`,height:"100%",background:pct>=100?t.accent2:pct>50?t.accent:"#f59e0b",borderRadius:4,transition:"width 0.5s"}}/></div>
                  </div>
                </div>
                {exp&&<div style={{borderTop:`1px solid ${t.border}`,padding:"16px 22px",background:t.bg}}>
                  <div style={{fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase",marginBottom:10}}>Cronograma — click en ✏️ para editar fecha o pago</div>
                  {(!c.detalleCuotas||c.detalleCuotas.length===0)?(
                    <div style={{textAlign:"center",padding:"20px"}}>
                      <div style={{fontSize:13,color:t.sub,marginBottom:12}}>Este crédito no tiene cuotas generadas todavía.</div>
                      <button onClick={async()=>{
                        const det=crearDetalleCuotas(c.fechaOtorg,c.frecuencia,c.cuotas,c.valorCuota);
                        await sb.from("creditos").update({detalle_cuotas:det}).eq("id",c.id);
                        actualizarCredito({...c,detalleCuotas:det});
                      }} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:8,padding:"9px 18px",fontWeight:700,fontSize:13,cursor:"pointer"}}>
                        ✨ Generar cuotas automáticamente
                      </button>
                    </div>
                  ):(
                    <TablaCuotas credito={c} onActualizar={actualizarCredito} t={t}/>
                  )}
                </div>}
              </div>
            );
          })}
        </div>
      )}
      {docsItem&&<DocsCredito c={docsItem} cli={clients.find(x=>x.id===docsItem.clienteId)} usuarioId={usuarioActual?.id||0} onClose={()=>{setDocsItem(null);cargarFirmasMap();}} onChange={cargarFirmasMap} t={t}/>}
      <ModalNotas open={!!notasItem} onClose={()=>setNotasItem(null)} item={notasItem} tabla="creditos" onSaved={(id,json)=>setCreditos(cs=>cs.map(x=>x.id===id?{...x,comentarios:json}:x))} t={t}/>

      {/* MODAL REFINANCIACIÓN */}
      {refiItem&&(()=>{
        const saldo=refiItem.saldoPendiente||0;
        const interesN=+refiForm.interes||0;
        const cuotasN=+refiForm.cuotas||1;
        const nuevoTotal=Math.round(saldo+saldo*(interesN/100));
        const nuevoVC=Math.round(nuevoTotal/cuotasN);
        const refiPrevia=(refiItem.historial||[]).find(h=>h.tipo==="refinanciacion");
        const capitalReal=refiPrevia?.capitalOriginal||refiItem.monto||saldo;
        const gananciaTotal=nuevoTotal-capitalReal;
        return(
        <div onClick={()=>setRefiItem(null)} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.6)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1000,padding:16}}>
          <div onClick={e=>e.stopPropagation()} className="cc-modal" style={{background:t.card,borderRadius:16,padding:"24px 26px",width:"94%",maxWidth:460,maxHeight:"88vh",overflowY:"auto",border:`1px solid ${t.border}`,boxShadow:"0 24px 64px rgba(0,0,0,0.4)"}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:16}}>
              <div>
                <h3 style={{margin:"0 0 3px",fontSize:18,fontWeight:800,color:t.text}}>🔄 Refinanciar deuda</h3>
                <p style={{margin:0,fontSize:13,color:t.sub}}>{refiItem.clienteNombre}</p>
              </div>
              <button onClick={()=>setRefiItem(null)} style={{background:"none",border:"none",cursor:"pointer",color:t.sub,padding:4}}><Icon name="close" size={18}/></button>
            </div>

            <div style={{background:"#8b5cf610",border:"1px solid #8b5cf630",borderRadius:10,padding:"12px 14px",marginBottom:16}}>
              <div style={{fontSize:11,color:"#8b5cf6",fontWeight:700,textTransform:"uppercase",marginBottom:3}}>Saldo actual a refinanciar</div>
              <div style={{fontSize:24,fontWeight:900,color:t.text}}>{fmt(saldo)}</div>
            </div>

            <div style={{marginBottom:14}}>
              <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"}}>Nuevo interés (%)</label>
              <div style={{display:"flex",gap:6,flexWrap:"wrap",marginBottom:8}}>
                {["10","15","20","25","30","40"].map(p=>(
                  <button key={p} onClick={()=>setRefiForm(f=>({...f,interes:p}))} style={{padding:"6px 12px",borderRadius:7,border:`1px solid ${refiForm.interes===p?"#8b5cf6":t.border}`,background:refiForm.interes===p?"#8b5cf6":"transparent",color:refiForm.interes===p?"#fff":t.sub,fontWeight:600,fontSize:12,cursor:"pointer"}}>{p}%</button>
                ))}
              </div>
              <input type="number" value={refiForm.interes} onChange={e=>setRefiForm(f=>({...f,interes:e.target.value}))} style={{width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
            </div>

            <div style={{marginBottom:14}}>
              <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"}}>Cantidad de cuotas</label>
              <div style={{display:"flex",gap:6,flexWrap:"wrap",marginBottom:8}}>
                {["1","2","3","4","6","8","12"].map(cu=>(
                  <button key={cu} onClick={()=>setRefiForm(f=>({...f,cuotas:cu}))} style={{padding:"6px 12px",borderRadius:7,border:`1px solid ${refiForm.cuotas===cu?"#8b5cf6":t.border}`,background:refiForm.cuotas===cu?"#8b5cf6":"transparent",color:refiForm.cuotas===cu?"#fff":t.sub,fontWeight:600,fontSize:12,cursor:"pointer"}}>{cu}</button>
                ))}
              </div>
              <input type="number" value={refiForm.cuotas} onChange={e=>setRefiForm(f=>({...f,cuotas:e.target.value}))} style={{width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
            </div>

            <div style={{marginBottom:14}}>
              <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"}}>Frecuencia</label>
              <div style={{display:"flex",gap:8}}>
                {["Semanal","Quincenal","Mensual"].map(f=>(
                  <button key={f} onClick={()=>setRefiForm(x=>({...x,frecuencia:f,primerPago:generarFechasCuotas(new Date().toISOString().slice(0,10),f,1)[0]||""}))} style={{flex:1,padding:"9px 6px",borderRadius:8,border:`1px solid ${refiForm.frecuencia===f?"#8b5cf6":t.border}`,background:refiForm.frecuencia===f?"#8b5cf615":"transparent",color:refiForm.frecuencia===f?"#8b5cf6":t.sub,fontWeight:refiForm.frecuencia===f?700:500,fontSize:12,cursor:"pointer"}}>{f}</button>
                ))}
              </div>
            </div>

            <div style={{marginBottom:16}}>
              <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"}}>Fecha 1° cobro</label>
              <input type="date" value={refiForm.primerPago} onChange={e=>setRefiForm(f=>({...f,primerPago:e.target.value}))} style={{width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
            </div>

            {/* Resumen del nuevo crédito */}
            <div style={{background:t.bg,borderRadius:10,padding:"14px 16px",marginBottom:16,border:`1px solid ${t.border}`}}>
              <div style={{fontSize:11,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:8}}>Nuevo crédito refinanciado</div>
              <div style={{display:"flex",justifyContent:"space-between",marginBottom:5}}><span style={{fontSize:13,color:t.sub}}>Capital real prestado</span><span style={{fontSize:14,fontWeight:700,color:t.text}}>{fmt(capitalReal)}</span></div>
              <div style={{display:"flex",justifyContent:"space-between",marginBottom:5}}><span style={{fontSize:13,color:t.sub}}>Total a cobrar</span><span style={{fontSize:15,fontWeight:800,color:t.text}}>{fmt(nuevoTotal)}</span></div>
              <div style={{display:"flex",justifyContent:"space-between",marginBottom:5}}><span style={{fontSize:13,color:t.sub}}>Valor por cuota</span><span style={{fontSize:15,fontWeight:800,color:"#10b981"}}>{fmt(nuevoVC)}</span></div>
              <div style={{display:"flex",justifyContent:"space-between",paddingTop:6,borderTop:`1px solid ${t.border}`}}><span style={{fontSize:13,color:t.sub,fontWeight:700}}>Tu ganancia total</span><span style={{fontSize:16,fontWeight:900,color:"#8b5cf6"}}>{fmt(gananciaTotal)}</span></div>
            </div>

            <div style={{background:"#fef3c7",borderRadius:8,padding:"10px 12px",fontSize:11,color:"#92400e",marginBottom:16}}>
              ⚠️ El crédito anterior quedará marcado como <strong>Refinanciado</strong> y no contará en las métricas. El nuevo crédito arranca limpio.
            </div>

            <div style={{display:"flex",gap:10}}>
              <button onClick={()=>setRefiItem(null)} style={{flex:1,background:"none",border:`1px solid ${t.border}`,color:t.sub,borderRadius:10,padding:"12px",fontWeight:700,fontSize:14,cursor:"pointer"}}>Cancelar</button>
              <button onClick={confirmarRefinanciar} disabled={loading} style={{flex:2,background:"#8b5cf6",color:"#fff",border:"none",borderRadius:10,padding:"12px",fontWeight:800,fontSize:14,cursor:"pointer"}}>{loading?"Procesando...":"🔄 Confirmar refinanciación"}</button>
            </div>
          </div>
        </div>
        );
      })()}

      <Modal open={modal} onClose={()=>setModal(false)} title="Nuevo crédito" t={t}>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"0 16px"}}>
          <div style={{gridColumn:"1/-1"}}><ClienteBuscador clients={clients} t={t} onSelect={c=>setForm(f=>({...f,clienteId:c?c.id:""}))}/></div>
          {/* Aviso de operaciones activas del cliente elegido */}
          <div style={{gridColumn:"1/-1"}}><ResumenClienteSel clienteId={form.clienteId} creditos={creditos} productos={productos} t={t}/></div>
          <Field label="Monto prestado ($) *" value={form.monto} onChange={v=>setForm(f=>({...f,monto:v}))} type="number" t={t}/>
          <Field label="Total a cobrar ($) *" value={form.totalCobrar} onChange={v=>setForm(f=>({...f,totalCobrar:v}))} type="number" t={t}/>
          <Field label="Cantidad de cuotas *" value={form.cuotas} onChange={v=>setForm(f=>({...f,cuotas:v}))} type="number" t={t}/>
          <Field label="Frecuencia" value={form.frecuencia} onChange={v=>setForm(f=>({...f,frecuencia:v}))} options={FRECUENCIAS} t={t}/>
          <Field label="Fecha otorgamiento" value={form.fechaOtorg} onChange={v=>setForm(f=>({...f,fechaOtorg:v,primerPago:""}))} type="date" t={t}/>
          {/* Fecha del 1° cobro — editable */}
          <div style={{marginBottom:14}}>
            <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:4,textTransform:"uppercase",letterSpacing:"0.05em"}}>
              Fecha 1° cobro {primerPagoEditado&&<span style={{color:"#f59e0b",fontWeight:800}}>· editada</span>}
            </label>
            <input type="date" value={primerPagoReal} onChange={e=>setForm(f=>({...f,primerPago:e.target.value}))}
              style={{width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${primerPagoEditado?"#f59e0b":t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginTop:3,gap:6}}>
              <span style={{fontSize:10,color:t.sub}}>Las demás cuotas salen de acá</span>
              {primerPagoEditado&&<button onClick={()=>setForm(f=>({...f,primerPago:""}))} style={{background:"none",border:"none",color:t.accent,fontSize:10,fontWeight:700,cursor:"pointer",textDecoration:"underline",padding:0}}>Restablecer</button>}
            </div>
          </div>
          <Field label="Estado" value={form.estado} onChange={v=>setForm(f=>({...f,estado:v}))} options={["Al día","Pendiente","Atrasado","Moroso"]} t={t}/>
        </div>
        {form.monto&&form.totalCobrar&&form.cuotas&&<div style={{background:t.bg,borderRadius:10,padding:"14px 16px",marginBottom:14,display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:10}}>
          <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Valor cuota</div><div style={{fontSize:16,fontWeight:800,color:t.accent}}>{fmt(vc)}</div></div>
          <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Ganancia</div><div style={{fontSize:16,fontWeight:800,color:t.accent2}}>{fmt(gan)}</div></div>
          <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>1° vencimiento</div><div style={{fontSize:13,fontWeight:700,color:t.text}}>{fmtFecha(prox)}</div></div>
        </div>}
        <Field label="Comentarios" value={form.comentarios} onChange={v=>setForm(f=>({...f,comentarios:v}))} t={t}/>
        <div style={{display:"flex",gap:10,justifyContent:"flex-end"}}>
          <button onClick={()=>setModal(false)} style={{padding:"9px 18px",borderRadius:8,border:`1px solid ${t.border}`,background:"none",color:t.sub,cursor:"pointer",fontWeight:600}}>Cancelar</button>
          <button onClick={save} disabled={loading} style={{padding:"9px 18px",borderRadius:8,border:"none",background:t.accent,color:t.onAccent,cursor:"pointer",fontWeight:700,opacity:loading?0.7:1}}>{loading?"Guardando...":"Crear crédito"}</button>
        </div>
      </Modal>

      {/* MODAL EDITAR CRÉDITO */}
      <Modal open={editModal} onClose={()=>setEditModal(false)} title={`Editar crédito — ${creditoEditando?.clienteNombre}`} t={t}>
        {creditoEditando&&(
          <div>
            <div style={{background:t.bg,borderRadius:10,padding:"12px 16px",marginBottom:16,fontSize:12,color:t.sub}}>
              Ya cobrado: <strong style={{color:t.accent2}}>{fmt(creditoEditando.saldoCobrado)}</strong> — 
              Cuotas pagadas: <strong style={{color:t.text}}>{creditoEditando.cuotasPagadas}/{creditoEditando.cuotas}</strong>
            </div>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"0 16px"}}>
              <Field label="Monto prestado ($)" value={formEdit.monto} onChange={v=>setFormEdit(f=>({...f,monto:v}))} type="number" t={t}/>
              <Field label="Total a cobrar ($)" value={formEdit.totalCobrar} onChange={v=>setFormEdit(f=>({...f,totalCobrar:v}))} type="number" t={t}/>
              <Field label="Cantidad de cuotas" value={formEdit.cuotas} onChange={v=>setFormEdit(f=>({...f,cuotas:v}))} type="number" t={t}/>
              <Field label="Frecuencia" value={formEdit.frecuencia} onChange={v=>setFormEdit(f=>({...f,frecuencia:v}))} options={FRECUENCIAS} t={t}/>
              <Field label="Estado" value={formEdit.estado} onChange={v=>setFormEdit(f=>({...f,estado:v}))} options={["Al día","Pendiente","Atrasado","Moroso","Refinanciado","Finalizado"]} t={t}/>
            </div>
            {formEdit.monto&&formEdit.totalCobrar&&formEdit.cuotas&&(
              <div style={{background:t.bg,borderRadius:10,padding:"12px 16px",marginBottom:14,display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:10}}>
                <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Nueva cuota</div><div style={{fontSize:16,fontWeight:800,color:t.accent}}>{fmt(Math.round(+formEdit.totalCobrar/+formEdit.cuotas))}</div></div>
                <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Nueva ganancia</div><div style={{fontSize:16,fontWeight:800,color:t.accent2}}>{fmt(+formEdit.totalCobrar-+formEdit.monto)}</div></div>
                <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Nuevo pendiente</div><div style={{fontSize:16,fontWeight:800,color:"#ef4444"}}>{fmt(Math.max(0,+formEdit.totalCobrar-creditoEditando.saldoCobrado))}</div></div>
              </div>
            )}
            {+formEdit.cuotas!==creditoEditando.cuotas&&<div style={{background:"#fef3c7",borderRadius:8,padding:"10px 14px",marginBottom:14,fontSize:12,color:"#92400e",fontWeight:600}}>⚠️ Al cambiar la cantidad de cuotas se va a regenerar el cronograma manteniendo las cuotas ya pagadas.</div>}
            <Field label="Comentarios" value={formEdit.comentarios} onChange={v=>setFormEdit(f=>({...f,comentarios:v}))} t={t}/>
            <div style={{display:"flex",gap:10,justifyContent:"flex-end"}}>
              <button onClick={()=>setEditModal(false)} style={{padding:"9px 18px",borderRadius:8,border:`1px solid ${t.border}`,background:"none",color:t.sub,cursor:"pointer",fontWeight:600}}>Cancelar</button>
              <button onClick={guardarEdicion} disabled={loading} style={{padding:"9px 18px",borderRadius:8,border:"none",background:t.accent,color:t.onAccent,cursor:"pointer",fontWeight:700,opacity:loading?0.7:1}}>{loading?"Guardando...":"Guardar cambios"}</button>
            </div>
          </div>
        )}
      </Modal>
    </div>
  );
};
// ── REFINANCIAR VENTA (productos) — misma lógica que en Créditos ──────────────
const refiCalcProducto=(item,f)=>{
  const saldo=item.saldoPendiente||0;
  const interesN=+f.interes||0;
  const cuotasN=+f.cuotas||1;
  const nuevoTotal=Math.round(saldo+saldo*(interesN/100));
  const nuevoVC=Math.round(nuevoTotal/cuotasN);
  const refiPrevia=(item.historial||[]).find(h=>h.tipo==="refinanciacion");
  const capitalReal=refiPrevia?.capitalOriginal||item.inversion||saldo;
  return{saldo,interesN,cuotasN,nuevoTotal,nuevoVC,capitalReal,gananciaTotal:nuevoTotal-capitalReal};
};
const ModalRefinanciarProducto=({item,loading,onClose,onConfirm,t})=>{
  const hoyISO=new Date().toISOString().slice(0,10);
  const [f,setF]=useState({interes:"25",cuotas:"4",frecuencia:item.frecuencia||"Mensual",primerPago:generarFechasCuotas(hoyISO,item.frecuencia||"Mensual",1)[0]||""});
  const r=refiCalcProducto(item,f);
  const lab={display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"};
  const inp={width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"};
  const chip=(on)=>({padding:"6px 12px",borderRadius:7,border:`1px solid ${on?"#8b5cf6":t.border}`,background:on?"#8b5cf6":"transparent",color:on?"#fff":t.sub,fontWeight:600,fontSize:12,cursor:"pointer"});
  return(
    <div onClick={onClose} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.6)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1000,padding:16}}>
      <div onClick={e=>e.stopPropagation()} className="cc-modal" style={{background:t.card,borderRadius:16,padding:"24px 26px",width:"94%",maxWidth:460,maxHeight:"88vh",overflowY:"auto",border:`1px solid ${t.border}`,boxShadow:"0 24px 64px rgba(0,0,0,0.4)"}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:16}}>
          <div>
            <h3 style={{margin:"0 0 3px",fontSize:18,fontWeight:800,color:t.text}}>🔄 Refinanciar deuda</h3>
            <p style={{margin:0,fontSize:13,color:t.sub}}>{item.clienteNombre} · {item.producto}</p>
          </div>
          <button onClick={onClose} style={{background:"none",border:"none",cursor:"pointer",color:t.sub,padding:4}}><Icon name="close" size={18}/></button>
        </div>
        <div style={{background:"#8b5cf610",border:"1px solid #8b5cf630",borderRadius:10,padding:"12px 14px",marginBottom:16}}>
          <div style={{fontSize:11,color:"#8b5cf6",fontWeight:700,textTransform:"uppercase",marginBottom:3}}>Saldo actual a refinanciar</div>
          <div style={{fontSize:24,fontWeight:900,color:t.text}}>{fmt(r.saldo)}</div>
        </div>
        <div style={{marginBottom:14}}>
          <label style={lab}>Nuevo interés (%)</label>
          <div style={{display:"flex",gap:6,flexWrap:"wrap",marginBottom:8}}>
            {["10","15","20","25","30","40"].map(p=><button key={p} onClick={()=>setF(x=>({...x,interes:p}))} style={chip(f.interes===p)}>{p}%</button>)}
          </div>
          <input type="number" value={f.interes} onChange={e=>setF(x=>({...x,interes:e.target.value}))} style={inp}/>
        </div>
        <div style={{marginBottom:14}}>
          <label style={lab}>Cantidad de cuotas</label>
          <div style={{display:"flex",gap:6,flexWrap:"wrap",marginBottom:8}}>
            {["1","2","3","4","6","8","12"].map(cu=><button key={cu} onClick={()=>setF(x=>({...x,cuotas:cu}))} style={chip(f.cuotas===cu)}>{cu}</button>)}
          </div>
          <input type="number" value={f.cuotas} onChange={e=>setF(x=>({...x,cuotas:e.target.value}))} style={inp}/>
        </div>
        <div style={{marginBottom:14}}>
          <label style={lab}>Frecuencia</label>
          <div style={{display:"flex",gap:8}}>
            {["Semanal","Quincenal","Mensual"].map(fr=>(
              <button key={fr} onClick={()=>setF(x=>({...x,frecuencia:fr,primerPago:generarFechasCuotas(hoyISO,fr,1)[0]||""}))} style={{flex:1,padding:"9px 6px",borderRadius:8,border:`1px solid ${f.frecuencia===fr?"#8b5cf6":t.border}`,background:f.frecuencia===fr?"#8b5cf615":"transparent",color:f.frecuencia===fr?"#8b5cf6":t.sub,fontWeight:f.frecuencia===fr?700:500,fontSize:12,cursor:"pointer"}}>{fr}</button>
            ))}
          </div>
        </div>
        <div style={{marginBottom:16}}>
          <label style={lab}>Fecha 1° cobro</label>
          <input type="date" value={f.primerPago} onChange={e=>setF(x=>({...x,primerPago:e.target.value}))} style={inp}/>
        </div>
        <div style={{background:t.bg,borderRadius:10,padding:"14px 16px",marginBottom:16,border:`1px solid ${t.border}`}}>
          <div style={{fontSize:11,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:8}}>Nueva venta refinanciada</div>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:5}}><span style={{fontSize:13,color:t.sub}}>Inversión real</span><span style={{fontSize:14,fontWeight:700,color:t.text}}>{fmt(r.capitalReal)}</span></div>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:5}}><span style={{fontSize:13,color:t.sub}}>Total a cobrar</span><span style={{fontSize:15,fontWeight:800,color:t.text}}>{fmt(r.nuevoTotal)}</span></div>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:5}}><span style={{fontSize:13,color:t.sub}}>Valor por cuota</span><span style={{fontSize:15,fontWeight:800,color:"#10b981"}}>{fmt(r.nuevoVC)}</span></div>
          <div style={{display:"flex",justifyContent:"space-between",paddingTop:6,borderTop:`1px solid ${t.border}`}}><span style={{fontSize:13,color:t.sub,fontWeight:700}}>Tu ganancia total</span><span style={{fontSize:16,fontWeight:900,color:"#8b5cf6"}}>{fmt(r.gananciaTotal)}</span></div>
        </div>
        <div style={{background:"#fef3c7",borderRadius:8,padding:"10px 12px",fontSize:11,color:"#92400e",marginBottom:16}}>
          ⚠️ La venta anterior quedará marcada como <strong>Refinanciada</strong> y no contará en las métricas. La nueva arranca limpia.
        </div>
        <div style={{display:"flex",gap:10}}>
          <button onClick={onClose} style={{flex:1,background:"none",border:`1px solid ${t.border}`,color:t.sub,borderRadius:10,padding:"12px",fontWeight:700,fontSize:14,cursor:"pointer"}}>Cancelar</button>
          <button onClick={()=>onConfirm(f)} disabled={loading} style={{flex:2,background:"#8b5cf6",color:"#fff",border:"none",borderRadius:10,padding:"12px",fontWeight:800,fontSize:14,cursor:"pointer"}}>{loading?"Procesando...":"🔄 Confirmar refinanciación"}</button>
        </div>
      </div>
    </div>
  );
};

const Productos=({productos,setProductos,ventasContado,setVentasContado,clients,creditos=[],usuarioActual,soloVer=false,abrirNuevo=null,onNuevoUsado,abrirRefi=null,onRefiUsado,t})=>{
  const [modal,setModal]=useState(false);
  const [modalContado,setModalContado]=useState(false);
  const [editModal,setEditModal]=useState(false);
  const [productoEditando,setProductoEditando]=useState(null);
  const [tabActiva,setTabActiva]=useState("financiado");
  const [expandido,setExpandido]=useState(null);
  const [notasItem,setNotasItem]=useState(null);
  const [loading,setLoading]=useState(false);
  const [searchProd,setSearchProd]=useState("");
  const [filtroEstProd,setFiltroEstProd]=useState("Todos");
  const [refiItem,setRefiItem]=useState(null);
  useEffect(()=>{
    if(abrirRefi&&abrirRefi.tipo==="producto"){const it=productos.find(x=>x.id===abrirRefi.id);if(it)setRefiItem(it);if(onRefiUsado)onRefiUsado();}
  // eslint-disable-next-line react-hooks/exhaustive-deps
  },[abrirRefi]);
  const EF={clienteId:"",producto:"",inversion:"",precioFinanciado:"",cuotas:"",frecuencia:"Mensual",estado:"Activo",fechaOtorg:new Date().toISOString().slice(0,10),primerPago:"",entrega:""};
  const [form,setForm]=useState(EF);
  // Fecha sugerida del 1° cobro y la real (editable)
  const primerPagoAutoP=generarFechasCuotas(form.fechaOtorg,form.frecuencia,1)[0]||"";
  const primerPagoRealP=form.primerPago||primerPagoAutoP;
  const primerPagoEditadoP=!!form.primerPago&&form.primerPago!==primerPagoAutoP;
  const EFC={producto:"",clienteNombre:"",costo:"",precioVenta:"",fecha:new Date().toISOString().slice(0,10),notas:""};
  const [formC,setFormC]=useState(EFC);
  // Abre "Nueva venta" o "Venta de contado" cuando se lo pide el botón + del celular
  useEffect(()=>{
    if(abrirNuevo==="venta"){setTabActiva("financiado");setForm(EF);setModal(true);if(onNuevoUsado)onNuevoUsado();}
    if(abrirNuevo==="contado"){setTabActiva("contado");setFormC(EFC);setModalContado(true);if(onNuevoUsado)onNuevoUsado();}
  // eslint-disable-next-line react-hooks/exhaustive-deps
  },[abrirNuevo]);
  const [formEdit,setFormEdit]=useState({inversion:"",precioFinanciado:"",cuotas:"",frecuencia:"Mensual",estado:"Activo"});

  const saveContado=async()=>{
    if(!formC.producto||!formC.costo||!formC.precioVenta)return;
    setLoading(true);
    const ganancia=+formC.precioVenta-+formC.costo;
    const data={producto:formC.producto,cliente_nombre:formC.clienteNombre,costo:+formC.costo,precio_venta:+formC.precioVenta,ganancia,fecha:formC.fecha,notas:formC.notas,usuario_id:usuarioActual?.id||0};
    const {data:created}=await sb.from("ventas_contado").insert(data).select().single();
    if(created)setVentasContado(vs=>[...vs,created]);
    setLoading(false);setModalContado(false);setFormC(EFC);
  };

  const delContado=async(id)=>{
    if(window.confirm("¿Eliminar esta venta?")){ await sb.from("ventas_contado").delete().eq("id",id); setVentasContado(vs=>vs.filter(v=>v.id!==id)); }
  };

  const save=async()=>{
    if(!form.clienteId||!form.producto||!form.inversion||!form.cuotas)return;
    const client=clients.find(c=>c.id===+form.clienteId);
    if(!client)return;
    setLoading(true);
    const vc=Math.round(+form.precioFinanciado/+form.cuotas);
    const det=crearDetalleCuotas(form.fechaOtorg,form.frecuencia,+form.cuotas,vc);
    const entregaN=+form.entrega||0;const vc2=Math.round(+form.precioFinanciado/+form.cuotas);const det2=crearDetalleCuotasDesde(primerPagoRealP,form.frecuencia,+form.cuotas);const data={cliente_id:+form.clienteId,cliente_nombre:`${client.nombre} ${client.apellido}`,producto:form.producto,inversion:+form.inversion,precio_financiado:+form.precioFinanciado,ganancia:+form.precioFinanciado-+form.inversion,cuotas:+form.cuotas,cuotas_pagadas:0,saldo_cobrado:0,saldo_pendiente:+form.precioFinanciado,valor_cuota:vc2,estado:form.estado,frecuencia:form.frecuencia,usuario_id:usuarioActual?.id||0,detalle_cuotas:det2,fecha_otorg:form.fechaOtorg,proximo_pago:det2[0]?.fechaVenc||"",entrega:entregaN};
    const {data:created}=await sb.from("productos").insert(data).select().single();
    if(created)setProductos(ps=>[...ps,productoFromDB(created)]);
    setLoading(false);setModal(false);setForm(EF);
  };

  // ── REFINANCIACIÓN de una venta (igual que en Créditos) ──
  const confirmarRefiProducto=async(f)=>{
    const item=refiItem;
    if(!item)return;
    const r=refiCalcProducto(item,f);
    const hoyISO=new Date().toISOString().slice(0,10);
    const primerPago=f.primerPago||generarFechasCuotas(hoyISO,f.frecuencia,1)[0];
    const det=crearDetalleCuotasDesde(primerPago,f.frecuencia,r.cuotasN);
    if(!window.confirm(`Refinanciar deuda de ${item.clienteNombre} (${item.producto}):\n\nSaldo actual: ${fmt(r.saldo)}\nNuevo total (${r.interesN}%): ${fmt(r.nuevoTotal)}\n${r.cuotasN} cuotas de ${fmt(r.nuevoVC)}\n\nInversión real: ${fmt(r.capitalReal)}\nTu ganancia total: ${fmt(r.gananciaTotal)}\n\nLa venta anterior quedará marcada como REFINANCIADA.`))return;
    setLoading(true);
    const hoy=new Date().toLocaleDateString("es-AR");
    const nuevo={
      cliente_id:item.clienteId,cliente_nombre:item.clienteNombre,producto:item.producto,
      inversion:r.capitalReal,precio_financiado:r.nuevoTotal,ganancia:r.gananciaTotal,cuotas:r.cuotasN,cuotas_pagadas:0,
      saldo_cobrado:0,saldo_pendiente:r.nuevoTotal,valor_cuota:r.nuevoVC,estado:"Activo",frecuencia:f.frecuencia,
      usuario_id:usuarioActual?.id||0,detalle_cuotas:det,fecha_otorg:hoyISO,proximo_pago:det[0]?.fechaVenc||"",entrega:0,
      comentarios:`Refinanciación · saldo refinanciado ${fmt(r.saldo)} · inversión original ${fmt(r.capitalReal)}`,
      historial:[{tipo:"refinanciacion",fecha:hoy,productoOrigen:item.id,capitalOriginal:r.capitalReal,saldoRefinanciado:r.saldo}],
    };
    // 1) Primero se crea la venta nueva; si falla no se toca la anterior
    const {data:creado,error:errNuevo}=await sb.from("productos").insert(nuevo).select().single();
    if(errNuevo||!creado){
      setLoading(false);
      alert("No se pudo refinanciar. Si es la primera vez, falta crear la columna 'historial' en Supabase (SQL Editor): alter table productos add column if not exists historial jsonb default '[]'::jsonb;");
      return;
    }
    // 2) Marcar la venta vieja como Finalizada + refinanciada
    const histViejo=[...(item.historial||[]),{tipo:"refinanciado",fecha:hoy,saldoRefinanciado:r.saldo}];
    const {error:errViejo}=await sb.from("productos").update({estado:"Finalizado",historial:histViejo}).eq("id",item.id);
    if(errViejo)alert("La venta nueva se creó, pero no se pudo marcar la anterior como refinanciada. Revisá tu conexión y marcala como Finalizada a mano.");
    // 3) Estado local
    setProductos(ps=>[...ps.map(x=>x.id===item.id?{...x,estado:"Finalizado",historial:histViejo}:x),productoFromDB(creado)]);
    setLoading(false);
    setRefiItem(null);
    alert(`✅ Venta refinanciada. Nueva venta de ${fmt(r.nuevoTotal)} en ${r.cuotasN} cuotas.`);
  };

  const del=async(id)=>{
    if(window.confirm("¿Eliminar esta venta? Se guardará en la papelera por 24 horas.")){
      const producto=productos.find(p=>p.id===id);
      if(producto) await sb.from("papelera").insert({tipo:"producto",datos:producto,eliminado_por:usuarioActual?.nombre||"admin"});
      await sb.from("productos").delete().eq("id",id);
      setProductos(ps=>ps.filter(p=>p.id!==id));
    }
  };

  const abrirEdicion=(p)=>{
    setProductoEditando(p);
    setFormEdit({inversion:p.inversion,precioFinanciado:p.precioFinanciado,cuotas:p.cuotas,frecuencia:p.frecuencia,estado:p.estado});
    setEditModal(true);
  };

  const guardarEdicion=async()=>{
    if(!productoEditando)return;
    setLoading(true);
    const nuevoVC=Math.round(+formEdit.precioFinanciado/+formEdit.cuotas);
    const nuevaGan=+formEdit.precioFinanciado-+formEdit.inversion;
    const cobrado=productoEditando.saldoCobrado||0;
    const pendiente=Math.max(0,+formEdit.precioFinanciado-cobrado);
    const cambioEst=+formEdit.cuotas!==productoEditando.cuotas||formEdit.frecuencia!==productoEditando.frecuencia;
    let det=productoEditando.detalleCuotas||[];
    if(cambioEst){
      det=crearDetalleCuotas(productoEditando.fechaOtorg||new Date().toISOString().slice(0,10),formEdit.frecuencia,+formEdit.cuotas,nuevoVC);
      for(let i=0;i<Math.min(productoEditando.cuotasPagadas,det.length);i++){
        det[i]={...det[i],estado:"Pagada",montoPagado:nuevoVC,fechaPago:new Date().toLocaleDateString("es-AR")};
      }
    }
    const prox=det.find(d=>d.estado!=="Pagada");
    await sb.from("productos").update({inversion:+formEdit.inversion,precio_financiado:+formEdit.precioFinanciado,ganancia:nuevaGan,cuotas:+formEdit.cuotas,valor_cuota:nuevoVC,saldo_pendiente:pendiente,frecuencia:formEdit.frecuencia,estado:formEdit.estado,detalle_cuotas:det,proximo_pago:prox?.fechaVenc||""}).eq("id",productoEditando.id);
    setProductos(ps=>ps.map(p=>p.id===productoEditando.id?{...p,inversion:+formEdit.inversion,precioFinanciado:+formEdit.precioFinanciado,ganancia:nuevaGan,cuotas:+formEdit.cuotas,valorCuota:nuevoVC,saldoPendiente:pendiente,frecuencia:formEdit.frecuencia,estado:formEdit.estado,detalleCuotas:det,proximoPago:prox?.fechaVenc||""}:p));
    setLoading(false);setEditModal(false);setProductoEditando(null);
  };

  const actualizarProducto=async(prod)=>{
    await sb.from("productos").update({cuotas_pagadas:prod.cuotasPagadas,saldo_cobrado:prod.saldoCobrado,saldo_pendiente:prod.saldoPendiente,proximo_pago:prod.proximoPago,estado:prod.estado,detalle_cuotas:prod.detalleCuotas}).eq("id",prod.id);
    setProductos(ps=>ps.map(p=>p.id===prod.id?prod:p));
  };

  const gananciaContado=ventasContado.reduce((s,v)=>s+v.ganancia,0);

  return(
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:18}}>
        <div><h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 2px"}}>Productos</h1><p style={{color:t.sub,margin:0,fontSize:13}}>{productos.filter(p=>p.estado!=="Finalizado").length} financiados activos · {ventasContado.length} contado</p></div>
        <div style={{display:"flex",gap:8}}>
          <button onClick={()=>exportarExcelProductos(productos,ventasContado)} style={{background:"#10b981",color:"#fff",border:"none",borderRadius:10,padding:"10px 16px",fontWeight:700,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}>📊 Exportar Excel</button>
          {tabActiva==="financiado"?<button onClick={()=>{setForm(EF);setModal(true);}} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:10,padding:"10px 18px",fontWeight:700,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}><Icon name="plus" size={15}/>Nueva venta financiada</button>
          :<button onClick={()=>{setFormC(EFC);setModalContado(true);}} style={{background:"#10b981",color:"#fff",border:"none",borderRadius:10,padding:"10px 18px",fontWeight:700,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}><Icon name="plus" size={15}/>Nueva venta contado</button>}
        </div>
      </div>

      <div style={{display:"flex",gap:0,borderBottom:`1px solid ${t.border}`,marginBottom:20}}>
        {[{id:"financiado",label:"💳 Venta Financiada",color:CELESTE},{id:"contado",label:"💵 Venta de Contado",color:"#10b981"}].map(tab=>(
          <button key={tab.id} onClick={()=>setTabActiva(tab.id)}
            style={{padding:"10px 22px",border:"none",borderBottom:tabActiva===tab.id?`3px solid ${tab.color}`:"3px solid transparent",background:"transparent",cursor:"pointer",fontWeight:tabActiva===tab.id?700:500,fontSize:13,color:tabActiva===tab.id?tab.color:t.sub,transition:"all 0.15s"}}>
            {tab.label}
          </button>
        ))}
      </div>

      {/* VENTA FINANCIADA — con buscador igual a créditos */}
      {tabActiva==="financiado"&&(
        <div>
          <div style={{display:"flex",gap:10,marginBottom:18,flexWrap:"wrap"}}>
            <div style={{flex:1,minWidth:200,position:"relative"}}>
              <input value={searchProd} onChange={e=>setSearchProd(e.target.value)} placeholder="Buscar por cliente o producto..." style={{width:"100%",padding:"10px 14px 10px 40px",borderRadius:10,border:`1px solid ${t.border}`,background:t.card,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
              <span style={{position:"absolute",left:13,top:"50%",transform:"translateY(-50%)",color:t.sub}}><Icon name="search" size={16}/></span>
            </div>
            {["Todos","Activo","Atrasado","Moroso","Finalizado"].map(f=><button key={f} onClick={()=>setFiltroEstProd(f)} style={{padding:"8px 13px",borderRadius:8,border:`1px solid ${filtroEstProd===f?t.accent:t.border}`,background:filtroEstProd===f?t.accent:"transparent",color:filtroEstProd===f?"#fff":t.sub,fontWeight:600,fontSize:12,cursor:"pointer"}}>{f}</button>)}
          </div>
          {(()=>{
            const filtrados=productos.filter(p=>{
              const q=searchProd.toLowerCase();
              return(p.clienteNombre.toLowerCase().includes(q)||p.producto.toLowerCase().includes(q))&&(filtroEstProd==="Todos"||p.estado===filtroEstProd);
            });
            if(productos.length===0)return<div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"60px",textAlign:"center"}}><div style={{fontSize:40,marginBottom:12}}>🛒</div><div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:6}}>No hay ventas financiadas</div><button onClick={()=>{setForm(EF);setModal(true);}} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:10,padding:"10px 20px",fontWeight:700,cursor:"pointer",marginTop:10}}>+ Nueva venta</button></div>;
            if(filtrados.length===0)return<div style={{padding:"40px",textAlign:"center",color:t.sub}}>No se encontraron ventas</div>;
            return(
          <div style={{display:"grid",gap:14}}>
            {filtrados.map(p=>{
              const pct=Math.round((p.cuotasPagadas/p.cuotas)*100);
              const exp=expandido===p.id;
              return(
                <div key={p.id} style={{background:t.card,borderRadius:20,border:`1px solid ${p.estado==="Moroso"?"#fca5a5":p.estado==="Atrasado"?"#fcd34d":t.border}`,overflow:"hidden"}}>
                  <div style={{padding:"18px 22px"}}>
                    <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",flexWrap:"wrap",gap:12}}>
                      <div style={{flex:1,minWidth:200}}>
                        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:6}}>
                          <span style={{fontSize:15,fontWeight:700,color:t.text}}>{p.producto}</span>
                          <Badge status={p.estado}/>
                          {(p.historial||[]).some(h=>h.tipo==="refinanciado")&&<span style={{fontSize:10,background:"#8b5cf6",color:"#fff",borderRadius:20,padding:"2px 9px",fontWeight:700}}>🔄 Refinanciada</span>}
                          {(p.historial||[]).some(h=>h.tipo==="refinanciacion")&&<span style={{fontSize:10,background:"#10b981",color:"#fff",borderRadius:20,padding:"2px 9px",fontWeight:700}}>✨ Refinanciación</span>}
                          <span style={{fontSize:11,color:t.sub,background:t.bg,padding:"2px 8px",borderRadius:6,fontWeight:600}}>{p.frecuencia}</span>
                        </div>
                        <div style={{fontSize:12,color:t.sub,marginBottom:4}}>{p.clienteNombre}</div>
                        <div style={{display:"flex",gap:18,flexWrap:"wrap"}}>
                          <span style={{fontSize:12,color:t.sub}}>Inversión: <strong style={{color:t.text}}>{fmt(p.inversion)}</strong></span>
                          <span style={{fontSize:12,color:t.sub}}>Financiado: <strong style={{color:t.text}}>{fmt(p.precioFinanciado)}</strong></span>
                          <span style={{fontSize:12,color:t.sub}}>Cobrado: <strong style={{color:t.accent2}}>{fmt(p.saldoCobrado)}</strong></span>
                          <span style={{fontSize:12,color:t.sub}}>Pendiente: <strong style={{color:"#ef4444"}}>{fmt(p.saldoPendiente)}</strong></span>
                          <span style={{fontSize:12,color:t.sub}}>Cuota: <strong style={{color:t.text}}>{fmt(p.valorCuota)}</strong></span>
                        </div>
                      </div>
                      <div style={{display:"flex",gap:7,flexWrap:"wrap",alignItems:"center"}}>
                        <button onClick={()=>setExpandido(exp?null:p.id)} style={{background:exp?t.accent:"none",border:`1px solid ${t.accent}`,color:exp?"#fff":t.accent,borderRadius:8,padding:"7px 12px",fontSize:12,fontWeight:700,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}><Icon name="calendar" size={13}/>{exp?"Ocultar":"Ver cuotas"}</button>
                        {(()=>{const nN=parseNotasOp(p.comentarios).length;return(
                          <button onClick={()=>setNotasItem(p)} style={{background:nN>0?"#f59e0b":"none",border:`1px solid ${nN>0?"#f59e0b":t.border}`,color:nN>0?"#fff":t.sub,borderRadius:8,padding:"7px 12px",fontSize:12,fontWeight:700,cursor:"pointer",display:"flex",alignItems:"center",gap:5}} title="Notas del cliente">📝 Notas{nN>0&&<span style={{background:"#fff",color:"#f59e0b",borderRadius:20,padding:"0 6px",fontSize:10,fontWeight:800}}>{nN}</span>}</button>
                        );})()}
                        <button onClick={()=>abrirEdicion(p)} style={{background:"none",border:`1px solid ${t.border}`,color:t.sub,borderRadius:8,padding:"7px 10px",fontSize:12,cursor:"pointer",display:"flex",alignItems:"center",gap:3}} title="Editar"><Icon name="edit" size={13}/></button>
                        {!soloVer&&p.estado!=="Finalizado"&&p.saldoPendiente>0&&<button onClick={()=>setRefiItem(p)} style={{background:"none",border:"1px solid #8b5cf6",color:"#8b5cf6",borderRadius:8,padding:"7px 12px",fontSize:12,fontWeight:700,cursor:"pointer",display:"flex",alignItems:"center",gap:5}} title="Refinanciar deuda">🔄 Refinanciar</button>}
                        <button onClick={()=>generatePDF({...p,clienteNombre:p.clienteNombre,monto:p.inversion,totalCobrar:p.precioFinanciado,valorCuota:p.valorCuota,saldoCobrado:p.saldoCobrado,saldoPendiente:p.saldoPendiente,cuotasPagadas:p.cuotasPagadas,cuotas:p.cuotas,fechaOtorg:p.fechaOtorg,proximoPago:p.proximoPago,frecuencia:p.frecuencia,estado:p.estado,detalleCuotas:p.detalleCuotas||[]})} style={{background:"none",border:`1px solid ${t.border}`,color:t.sub,borderRadius:8,padding:"7px 10px",fontSize:12,cursor:"pointer",display:"flex",alignItems:"center",gap:3}}><Icon name="pdf" size={13}/></button>
                        <button onClick={()=>del(p.id)} style={{background:"none",border:"1px solid #fca5a5",color:"#ef4444",borderRadius:8,padding:"7px 10px",fontSize:12,cursor:"pointer",display:"flex",alignItems:"center"}}><Icon name="trash" size={13}/></button>
                      </div>
                    </div>
                    <div style={{marginTop:14}}>
                      <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}><span style={{fontSize:11,color:t.sub}}>{p.cuotasPagadas}/{p.cuotas} cuotas</span><span style={{fontSize:11,fontWeight:700,color:t.text}}>{pct}%</span></div>
                      <div style={{height:7,borderRadius:4,background:t.border,overflow:"hidden"}}><div style={{width:`${pct}%`,height:"100%",background:pct>=100?t.accent2:pct>50?t.accent:"#f59e0b",borderRadius:4,transition:"width 0.5s"}}/></div>
                    </div>
                  </div>
                  {exp&&<div style={{borderTop:`1px solid ${t.border}`,padding:"16px 22px",background:t.bg}}>
                    <div style={{fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase",marginBottom:10}}>Cronograma de cuotas</div>
                    {(!p.detalleCuotas||p.detalleCuotas.length===0)?(
                      <div style={{textAlign:"center",padding:"16px"}}>
                        <div style={{fontSize:13,color:t.sub,marginBottom:10}}>Sin cuotas generadas</div>
                        <button onClick={async()=>{
                          const vc=p.valorCuota||Math.round(p.precioFinanciado/p.cuotas);
                          const det=crearDetalleCuotas(p.fechaOtorg||new Date().toISOString().slice(0,10),p.frecuencia,p.cuotas,vc);
                          await sb.from("productos").update({detalle_cuotas:det}).eq("id",p.id);
                          actualizarProducto({...p,detalleCuotas:det});
                        }} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:8,padding:"9px 18px",fontWeight:700,fontSize:13,cursor:"pointer"}}>✨ Generar cuotas</button>
                      </div>
                    ):(
                      <TablaCuotas credito={{...p,monto:p.inversion,totalCobrar:p.precioFinanciado,valorCuota:p.valorCuota,historial:[]}} onActualizar={actualizarProducto} t={t}/>
                    )}
                  </div>}
                </div>
              );
            })}
          </div>
            );
          })()}
        </div>
      )}

      {/* VENTA DE CONTADO */}
      {tabActiva==="contado"&&(
        <div>
          {ventasContado.length>0&&(
            <div style={{background:"#10b98115",border:"1px solid #10b98130",borderRadius:12,padding:"14px 18px",marginBottom:16,display:"flex",gap:24,alignItems:"center"}}>
              <div><div style={{fontSize:10,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:2}}>Total ventas</div><div style={{fontSize:18,fontWeight:800,color:t.text}}>{ventasContado.length}</div></div>
              <div><div style={{fontSize:10,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:2}}>Ganancia total</div><div style={{fontSize:18,fontWeight:800,color:"#10b981"}}>{fmt(gananciaContado)}</div></div>
              <div><div style={{fontSize:10,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:2}}>Inversión total</div><div style={{fontSize:18,fontWeight:800,color:t.text}}>{fmt(ventasContado.reduce((s,v)=>s+v.costo,0))}</div></div>
            </div>
          )}
          {ventasContado.length===0?<div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"60px",textAlign:"center"}}><div style={{fontSize:40,marginBottom:12}}>💵</div><div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:6}}>No hay ventas de contado</div><button onClick={()=>{setFormC(EFC);setModalContado(true);}} style={{background:"#10b981",color:"#fff",border:"none",borderRadius:10,padding:"10px 20px",fontWeight:700,cursor:"pointer",marginTop:10}}>+ Nueva venta contado</button></div>:(
            <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,overflow:"hidden"}}>
              <table style={{width:"100%",borderCollapse:"collapse"}}>
                <thead><tr style={{background:t.bg}}>{["Producto","Cliente","Costo","Precio venta","Ganancia","Rentab.","Fecha",""].map(h=><th key={h} style={{padding:"11px 15px",textAlign:"left",fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase"}}>{h}</th>)}</tr></thead>
                <tbody>
                  {ventasContado.map(v=>{
                    const rent=v.costo>0?Math.round((v.ganancia/v.costo)*100):0;
                    return(
                      <tr key={v.id} style={{borderTop:`1px solid ${t.border}`}}>
                        <td style={{padding:"12px 15px",fontWeight:700,color:t.text}}>{v.producto}</td>
                        <td style={{padding:"12px 15px",color:t.sub,fontSize:13}}>{v.cliente_nombre||"—"}</td>
                        <td style={{padding:"12px 15px",color:t.text,fontSize:13}}>{fmt(v.costo)}</td>
                        <td style={{padding:"12px 15px",color:t.text,fontSize:13,fontWeight:700}}>{fmt(v.precio_venta)}</td>
                        <td style={{padding:"12px 15px",color:"#10b981",fontSize:13,fontWeight:800}}>{fmt(v.ganancia)}</td>
                        <td style={{padding:"12px 15px"}}><span style={{background:"#8b5cf620",color:"#8b5cf6",padding:"2px 8px",borderRadius:20,fontSize:12,fontWeight:700}}>{rent}%</span></td>
                        <td style={{padding:"12px 15px",color:t.sub,fontSize:12}}>{fmtFecha(v.fecha)}</td>
                        <td style={{padding:"12px 15px"}}><button onClick={()=>delContado(v.id)} style={{background:"none",border:"1px solid #fca5a5",borderRadius:6,padding:"5px 8px",cursor:"pointer",color:"#ef4444"}}><Icon name="trash" size={13}/></button></td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      {/* MODAL NUEVA VENTA FINANCIADA */}
      {refiItem&&<ModalRefinanciarProducto key={refiItem.id} item={refiItem} loading={loading} onClose={()=>setRefiItem(null)} onConfirm={confirmarRefiProducto} t={t}/>}
      <ModalNotas open={!!notasItem} onClose={()=>setNotasItem(null)} item={notasItem} tabla="productos" onSaved={(id,json)=>setProductos(ps=>ps.map(x=>x.id===id?{...x,comentarios:json}:x))} t={t}/>

      <Modal open={modal} onClose={()=>setModal(false)} title="Nueva venta financiada" t={t}>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"0 16px"}}>
          <div style={{gridColumn:"1/-1"}}><ClienteBuscador clients={clients} t={t} onSelect={c=>setForm(f=>({...f,clienteId:c?c.id:""}))}/></div>
          {/* Aviso de operaciones activas del cliente elegido */}
          <div style={{gridColumn:"1/-1"}}><ResumenClienteSel clienteId={form.clienteId} creditos={creditos} productos={productos} t={t}/></div>
          <div style={{gridColumn:"1/-1"}}><Field label="Producto *" value={form.producto} onChange={v=>setForm(f=>({...f,producto:v}))} t={t} placeholder="Ej: iPhone 15, Heladera..."/></div>
          <Field label="Tu inversión ($) *" value={form.inversion} onChange={v=>setForm(f=>({...f,inversion:v}))} type="number" t={t}/>
          <Field label="Precio financiado ($)" value={form.precioFinanciado} onChange={v=>setForm(f=>({...f,precioFinanciado:v}))} type="number" t={t}/>
          <Field label="Cuotas *" value={form.cuotas} onChange={v=>setForm(f=>({...f,cuotas:v}))} type="number" t={t}/>
          <Field label="Frecuencia" value={form.frecuencia} onChange={v=>setForm(f=>({...f,frecuencia:v}))} options={FRECUENCIAS} t={t}/>
          <Field label="Fecha otorgamiento" value={form.fechaOtorg} onChange={v=>setForm(f=>({...f,fechaOtorg:v,primerPago:""}))} type="date" t={t}/>
          {/* Fecha del 1° cobro — editable */}
          <div style={{marginBottom:14}}>
            <label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:4,textTransform:"uppercase",letterSpacing:"0.05em"}}>
              Fecha 1° cobro {primerPagoEditadoP&&<span style={{color:"#f59e0b",fontWeight:800}}>· editada</span>}
            </label>
            <input type="date" value={primerPagoRealP} onChange={e=>setForm(f=>({...f,primerPago:e.target.value}))}
              style={{width:"100%",padding:"9px 12px",borderRadius:8,border:`1px solid ${primerPagoEditadoP?"#f59e0b":t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginTop:3,gap:6}}>
              <span style={{fontSize:10,color:t.sub}}>Las demás cuotas salen de acá</span>
              {primerPagoEditadoP&&<button onClick={()=>setForm(f=>({...f,primerPago:""}))} style={{background:"none",border:"none",color:t.accent,fontSize:10,fontWeight:700,cursor:"pointer",textDecoration:"underline",padding:0}}>Restablecer</button>}
            </div>
          </div>
          <Field label="Entrega / Adelanto ($)" value={form.entrega} onChange={v=>setForm(f=>({...f,entrega:v}))} type="number" t={t} placeholder="0 si no hay adelanto"/>
          <Field label="Estado" value={form.estado} onChange={v=>setForm(f=>({...f,estado:v}))} options={["Activo","Atrasado","Moroso"]} t={t}/>
        </div>
        {form.inversion&&form.precioFinanciado&&form.cuotas&&<div style={{background:t.bg,borderRadius:10,padding:"12px 16px",marginBottom:14,display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:10}}>
          <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Cuota</div><div style={{fontSize:16,fontWeight:800,color:t.accent}}>{fmt(Math.round(+form.precioFinanciado/+form.cuotas))}</div></div>
          <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Ganancia</div><div style={{fontSize:16,fontWeight:800,color:t.accent2}}>{fmt(+form.precioFinanciado-+form.inversion)}</div></div>
          <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Rentab.</div><div style={{fontSize:16,fontWeight:800,color:"#8b5cf6"}}>{Math.round(((+form.precioFinanciado-+form.inversion)/(+form.inversion||1))*100)}%</div></div>
          {+form.entrega>0&&<div style={{gridColumn:"1/-1",textAlign:"center",background:"#10b98115",borderRadius:8,padding:"8px",fontSize:12,color:"#10b981",fontWeight:600}}>
            ✓ Entrega registrada: {fmt(+form.entrega)} (solo informativo — no afecta las cuotas)
          </div>}
        </div>}
        <div style={{display:"flex",gap:10,justifyContent:"flex-end"}}>
          <button onClick={()=>setModal(false)} style={{padding:"9px 18px",borderRadius:8,border:`1px solid ${t.border}`,background:"none",color:t.sub,cursor:"pointer",fontWeight:600}}>Cancelar</button>
          <button onClick={save} disabled={loading} style={{padding:"9px 18px",borderRadius:8,border:"none",background:t.accent,color:t.onAccent,cursor:"pointer",fontWeight:700,opacity:loading?0.7:1}}>{loading?"Guardando...":"Crear venta"}</button>
        </div>
      </Modal>

      {/* MODAL EDITAR VENTA */}
      <Modal open={editModal} onClose={()=>setEditModal(false)} title={`Editar — ${productoEditando?.producto}`} t={t}>
        {productoEditando&&(
          <div>
            <div style={{background:t.bg,borderRadius:10,padding:"12px 16px",marginBottom:16,fontSize:12,color:t.sub}}>
              Ya cobrado: <strong style={{color:t.accent2}}>{fmt(productoEditando.saldoCobrado)}</strong> · Cuotas pagadas: <strong>{productoEditando.cuotasPagadas}/{productoEditando.cuotas}</strong>
            </div>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"0 16px"}}>
              <Field label="Inversión ($)" value={formEdit.inversion} onChange={v=>setFormEdit(f=>({...f,inversion:v}))} type="number" t={t}/>
              <Field label="Precio financiado ($)" value={formEdit.precioFinanciado} onChange={v=>setFormEdit(f=>({...f,precioFinanciado:v}))} type="number" t={t}/>
              <Field label="Cuotas" value={formEdit.cuotas} onChange={v=>setFormEdit(f=>({...f,cuotas:v}))} type="number" t={t}/>
              <Field label="Frecuencia" value={formEdit.frecuencia} onChange={v=>setFormEdit(f=>({...f,frecuencia:v}))} options={FRECUENCIAS} t={t}/>
              <Field label="Estado" value={formEdit.estado} onChange={v=>setFormEdit(f=>({...f,estado:v}))} options={["Activo","Atrasado","Moroso","Finalizado"]} t={t}/>
            </div>
            {formEdit.precioFinanciado&&formEdit.cuotas&&<div style={{background:t.bg,borderRadius:10,padding:"12px 16px",marginBottom:14,display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:10}}>
              <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Nueva cuota</div><div style={{fontSize:16,fontWeight:800,color:t.accent}}>{fmt(Math.round(+formEdit.precioFinanciado/+formEdit.cuotas))}</div></div>
              <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Nueva ganancia</div><div style={{fontSize:16,fontWeight:800,color:t.accent2}}>{fmt(+formEdit.precioFinanciado-+formEdit.inversion)}</div></div>
              <div style={{textAlign:"center"}}><div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:700,marginBottom:2}}>Nuevo pendiente</div><div style={{fontSize:16,fontWeight:800,color:"#ef4444"}}>{fmt(Math.max(0,+formEdit.precioFinanciado-productoEditando.saldoCobrado))}</div></div>
            </div>}
            <div style={{display:"flex",gap:10,justifyContent:"flex-end"}}>
              <button onClick={()=>setEditModal(false)} style={{padding:"9px 18px",borderRadius:8,border:`1px solid ${t.border}`,background:"none",color:t.sub,cursor:"pointer",fontWeight:600}}>Cancelar</button>
              <button onClick={guardarEdicion} disabled={loading} style={{padding:"9px 18px",borderRadius:8,border:"none",background:t.accent,color:t.onAccent,cursor:"pointer",fontWeight:700,opacity:loading?0.7:1}}>{loading?"Guardando...":"Guardar"}</button>
            </div>
          </div>
        )}
      </Modal>

      {/* MODAL NUEVA VENTA CONTADO */}
      <Modal open={modalContado} onClose={()=>setModalContado(false)} title="Nueva venta de contado" t={t}>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"0 16px"}}>
          <div style={{gridColumn:"1/-1"}}><Field label="Producto *" value={formC.producto} onChange={v=>setFormC(f=>({...f,producto:v}))} t={t} placeholder="Ej: iPhone 14..."/></div>
          <div style={{gridColumn:"1/-1"}}><Field label="Nombre del cliente (opcional)" value={formC.clienteNombre} onChange={v=>setFormC(f=>({...f,clienteNombre:v}))} t={t}/></div>
          <Field label="Costo ($) *" value={formC.costo} onChange={v=>setFormC(f=>({...f,costo:v}))} type="number" t={t}/>
          <Field label="Precio de venta ($) *" value={formC.precioVenta} onChange={v=>setFormC(f=>({...f,precioVenta:v}))} type="number" t={t}/>
          <Field label="Fecha" value={formC.fecha} onChange={v=>setFormC(f=>({...f,fecha:v}))} type="date" t={t}/>
        </div>
        {formC.costo&&formC.precioVenta&&<div style={{background:t.bg,borderRadius:10,padding:"12px 16px",marginBottom:14,fontSize:12,display:"flex",gap:20}}>
          <span>Ganancia: <strong style={{color:"#10b981",fontSize:15}}>{fmt(+formC.precioVenta-+formC.costo)}</strong></span>
          <span>Rentabilidad: <strong style={{color:"#8b5cf6"}}>{Math.round(((+formC.precioVenta-+formC.costo)/(+formC.costo||1))*100)}%</strong></span>
        </div>}
        <Field label="Notas" value={formC.notas} onChange={v=>setFormC(f=>({...f,notas:v}))} t={t}/>
        <div style={{display:"flex",gap:10,justifyContent:"flex-end"}}>
          <button onClick={()=>setModalContado(false)} style={{padding:"9px 18px",borderRadius:8,border:`1px solid ${t.border}`,background:"none",color:t.sub,cursor:"pointer",fontWeight:600}}>Cancelar</button>
          <button onClick={saveContado} disabled={loading} style={{padding:"9px 18px",borderRadius:8,border:"none",background:"#10b981",color:"#fff",cursor:"pointer",fontWeight:700,opacity:loading?0.7:1}}>{loading?"Guardando...":"Registrar"}</button>
        </div>
      </Modal>
    </div>
  );
};


// ── HISTORIAL DE TRANSACCIONES ────────────────────────────────────────────────
const Historial=({creditos,productos,ventasContado=[],clients,t})=>{
  const hoy=new Date();
  const [fechaSel,setFechaSel]=useState(hoy.toISOString().slice(0,10));
  const [tipoFiltro,setTipoFiltro]=useState("todos"); // todos|otorgados|cobros

  const fpISO=(fp)=>{if(!fp)return null;const p=fp.split("/");if(p.length<3)return null;return `${p[2]}-${p[1].padStart(2,"0")}-${p[0].padStart(2,"0")}`;};
  const nombreCli=(id)=>{const c=clients.find(x=>x.id===id);return c?`${c.nombre} ${c.apellido}`:"—";};

  // ── Recolectar TODAS las transacciones del día seleccionado ──
  const transacciones=[];

  // Créditos otorgados ese día
  creditos.forEach(c=>{
    if(c.fechaOtorg===fechaSel){
      transacciones.push({tipo:"credito_otorgado",cliente:c.clienteNombre,monto:c.monto,detalle:`Crédito otorgado · ${c.cuotas} cuotas ${c.frecuencia?.toLowerCase()}`,color:CELESTE,icon:"💳",signo:"-"});
    }
    // Cobros de cuotas ese día
    (c.detalleCuotas||[]).forEach(d=>{
      if(d.estado==="Pagada"&&fpISO(d.fechaPago)===fechaSel){
        transacciones.push({tipo:"cobro_credito",cliente:c.clienteNombre,monto:d.montoPagado,detalle:`Cobro cuota ${d.num} de crédito`,color:"#10b981",icon:"💵",signo:"+"});
      }
    });
  });

  // Ventas financiadas otorgadas ese día
  productos.forEach(p=>{
    if(p.fechaOtorg===fechaSel){
      transacciones.push({tipo:"venta_otorgada",cliente:p.clienteNombre,monto:p.inversion,detalle:`Venta financiada · ${p.producto}`,color:"#8b5cf6",icon:"🛒",signo:"-"});
    }
    (p.detalleCuotas||[]).forEach(d=>{
      if(d.estado==="Pagada"&&fpISO(d.fechaPago)===fechaSel){
        transacciones.push({tipo:"cobro_venta",cliente:p.clienteNombre,monto:d.montoPagado,detalle:`Cobro cuota ${d.num} · ${p.producto}`,color:"#10b981",icon:"💵",signo:"+"});
      }
    });
  });

  // Ventas de contado ese día
  ventasContado.forEach(v=>{
    if(v.fecha===fechaSel){
      transacciones.push({tipo:"venta_contado",cliente:v.cliente_nombre||nombreCli(v.cliente_id),monto:v.precio_venta,detalle:`Venta contado · ${v.producto||"Producto"}`,color:"#10b981",icon:"💰",signo:"+"});
    }
  });

  const filtradas=transacciones.filter(tr=>{
    if(tipoFiltro==="otorgados")return tr.signo==="-";
    if(tipoFiltro==="cobros")return tr.signo==="+";
    return true;
  });

  const totalCobrado=transacciones.filter(t=>t.signo==="+").reduce((s,t)=>s+t.monto,0);
  const totalPrestado=transacciones.filter(t=>t.signo==="-").reduce((s,t)=>s+t.monto,0);

  // Formatear fecha en español bonito
  const fechaBonita=(()=>{
    const d=new Date(fechaSel+"T12:00:00");
    return d.toLocaleDateString("es-AR",{weekday:"long",day:"numeric",month:"long",year:"numeric"});
  })();

  const cambiarDia=(dias)=>{
    const d=new Date(fechaSel+"T12:00:00");
    d.setDate(d.getDate()+dias);
    setFechaSel(d.toISOString().slice(0,10));
  };
  const esHoy=fechaSel===hoy.toISOString().slice(0,10);

  return(
    <div>
      <div style={{marginBottom:22}}>
        <h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 4px"}}>📅 Historial de transacciones</h1>
        <p style={{color:t.sub,margin:0,fontSize:13}}>Mirá qué créditos diste y qué cobraste en cualquier fecha</p>
      </div>

      {/* Navegador de fecha */}
      <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"18px 22px",marginBottom:18}}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",gap:12,flexWrap:"wrap"}}>
          <button onClick={()=>cambiarDia(-1)} style={{background:t.bg,border:`1px solid ${t.border}`,borderRadius:10,padding:"10px 16px",cursor:"pointer",color:t.text,fontWeight:700,fontSize:14,display:"flex",alignItems:"center",gap:6}}>← Día anterior</button>
          <div style={{textAlign:"center",flex:1,minWidth:200}}>
            <input type="date" value={fechaSel} onChange={e=>setFechaSel(e.target.value)} max={hoy.toISOString().slice(0,10)}
              style={{padding:"8px 12px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",fontWeight:700,textAlign:"center"}}/>
            <div style={{fontSize:13,color:t.sub,marginTop:6,textTransform:"capitalize"}}>{fechaBonita}{esHoy?" · HOY":""}</div>
          </div>
          <button onClick={()=>cambiarDia(1)} disabled={esHoy} style={{background:esHoy?t.border:t.bg,border:`1px solid ${t.border}`,borderRadius:10,padding:"10px 16px",cursor:esHoy?"default":"pointer",color:esHoy?t.sub:t.text,fontWeight:700,fontSize:14,opacity:esHoy?0.5:1,display:"flex",alignItems:"center",gap:6}}>Día siguiente →</button>
        </div>
      </div>

      {/* Resumen del día */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(200px,1fr))",gap:12,marginBottom:18}}>
        <div style={{background:"#10b98112",border:"1px solid #10b98130",borderRadius:12,padding:"16px 18px"}}>
          <div style={{fontSize:11,color:"#10b981",fontWeight:700,textTransform:"uppercase",marginBottom:4}}>💵 Recaudado ese día</div>
          <div style={{fontSize:24,fontWeight:900,color:"#10b981"}}>{fmt(totalCobrado)}</div>
        </div>
        <div style={{background:"#4A93D812",border:"1px solid #4A93D830",borderRadius:12,padding:"16px 18px"}}>
          <div style={{fontSize:11,color:CELESTE,fontWeight:700,textTransform:"uppercase",marginBottom:4}}>📤 Prestado/invertido</div>
          <div style={{fontSize:24,fontWeight:900,color:CELESTE}}>{fmt(totalPrestado)}</div>
        </div>
        <div style={{background:t.card,border:`1px solid ${t.border}`,borderRadius:12,padding:"16px 18px"}}>
          <div style={{fontSize:11,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:4}}>📊 Movimientos</div>
          <div style={{fontSize:24,fontWeight:900,color:t.text}}>{transacciones.length}</div>
        </div>
      </div>

      {/* Filtros */}
      <div style={{display:"flex",gap:8,marginBottom:16,flexWrap:"wrap"}}>
        {[{id:"todos",label:"Todos"},{id:"cobros",label:"💵 Cobros"},{id:"otorgados",label:"📤 Otorgados"}].map(f=>(
          <button key={f.id} onClick={()=>setTipoFiltro(f.id)}
            style={{padding:"8px 14px",borderRadius:8,border:`1px solid ${tipoFiltro===f.id?t.accent:t.border}`,background:tipoFiltro===f.id?t.accent:"transparent",color:tipoFiltro===f.id?"#fff":t.sub,fontWeight:600,fontSize:13,cursor:"pointer"}}>
            {f.label}
          </button>
        ))}
      </div>

      {/* Lista de transacciones */}
      {filtradas.length===0?(
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"50px 20px",textAlign:"center"}}>
          <div style={{fontSize:44,marginBottom:12}}>📭</div>
          <div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:4}}>Sin movimientos este día</div>
          <div style={{fontSize:13,color:t.sub}}>No hubo créditos otorgados ni cobros el {fechaBonita}</div>
        </div>
      ):(
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,overflow:"hidden"}}>
          {filtradas.map((tr,i)=>(
            <div key={i} style={{display:"flex",alignItems:"center",gap:14,padding:"14px 18px",borderBottom:i<filtradas.length-1?`1px solid ${t.border}`:"none"}}>
              <div style={{width:40,height:40,borderRadius:10,background:`${tr.color}18`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:18,flexShrink:0}}>{tr.icon}</div>
              <div style={{flex:1,minWidth:0}}>
                <div style={{fontSize:14,fontWeight:700,color:t.text,marginBottom:2}}>{tr.cliente}</div>
                <div style={{fontSize:12,color:t.sub}}>{tr.detalle}</div>
              </div>
              <div style={{textAlign:"right",flexShrink:0}}>
                <div style={{fontSize:16,fontWeight:900,color:tr.signo==="+"?"#10b981":CELESTE}}>{tr.signo==="+"?"+":"−"}{fmt(tr.monto)}</div>
                <div style={{fontSize:10,color:t.sub,textTransform:"uppercase",fontWeight:600}}>{tr.signo==="+"?"Ingreso":"Egreso"}</div>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};

// ── PANEL DE NOTAS — solo créditos/ventas activos con notas ──────────────────
// ── SEGUIMIENTO: clientes que reagendaron su pago ───────────────────────────
// ── SOLICITUDES (pedidos que llegan desde la página web) ─────────────────────
const SOL_ESTADOS=[["Nueva","🆕 Nuevas",CELESTE],["En contacto","💬 En contacto","#f59e0b"],["Aprobada","✅ Aprobadas","#10b981"],["Rechazada","❌ Rechazadas","#ef4444"],["todas","Todas","#64748b"]];
const solTelWA=(tel)=>{let d=String(tel||"").replace(/\D/g,"").replace(/^0+/,"");if(!d)return"";if(d.startsWith("54"))return d;return"549"+d;};
const solFrecTxt=(f)=>f==="mensual"?"mensuales":f==="semanal"?"semanales":f==="quincenal"?"quincenales":(f||"");
const solHace=(iso)=>{
  if(!iso)return"";
  const ms=Date.now()-new Date(iso).getTime();
  const min=Math.floor(ms/60000);
  if(min<1)return"recién";
  if(min<60)return`hace ${min} min`;
  const h=Math.floor(min/60);
  if(h<24)return`hace ${h} h`;
  const d=Math.floor(h/24);
  return d===1?"ayer":`hace ${d} días`;
};
const PanelSolicitudes=({clients,setClients,usuarioActual,setScreen,onCambio,onAprobar,t})=>{
  const [lista,setLista]=useState([]);
  const [cargando,setCargando]=useState(true);
  const [error,setError]=useState("");
  const [filtro,setFiltro]=useState("Nueva");
  const [busq,setBusq]=useState("");
    const [creado,setCreado]=useState(null);

  const cargar=async()=>{
    setCargando(true);setError("");
    try{
      const {data,error:e}=await sb.from("solicitudes").select("*").order("id",{ascending:false});
      if(e)throw e;
      setLista(data||[]);
    }catch(e){setError("No se pudieron cargar las solicitudes. Revisá tu conexión e intentá de nuevo.");}
    setCargando(false);
  };
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(()=>{cargar();},[]);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(()=>{if(onCambio)onCambio(lista.filter(s=>(s.estado||"Nueva")==="Nueva").length);},[lista]);

  const estadoDe=(s)=>s.estado||"Nueva";
  const cambiarEstado=async(s,estado)=>{
    try{
      const {error:e}=await sb.from("solicitudes").update({estado}).eq("id",s.id);
      if(e)throw e;
      setLista(l=>l.map(x=>x.id===s.id?{...x,estado}:x));
      return true;
    }catch(e){alert("No se pudo guardar el cambio. Revisá tu conexión.");return false;}
  };

  const abrirWA=(s)=>{
    const n=solTelWA(s.telefono);
    if(!n){alert("Esta solicitud no tiene un teléfono válido.");return;}
    const primer=(s.nombre||"").trim().split(/\s+/)[0]||"";
    const msg=`Hola ${primer}, te escribo de Créditos AR por tu solicitud de ${fmt(s.monto)} en ${s.cuotas} cuotas ${solFrecTxt(s.frecuencia)}. ¿Podemos hablar un momento para completar unos datos?`;
    window.open(`https://wa.me/${n}?text=${encodeURIComponent(msg)}`,"_blank");
    if(estadoDe(s)==="Nueva")cambiarEstado(s,"En contacto");
  };

  const aprobar=async(s)=>{
    const dni=String(s.dni||"").replace(/\D/g,"");
    const ya=dni?clients.find(c=>String(c.dni||"").replace(/\D/g,"")===dni):null;
    if(ya){
      if(!window.confirm(`Ya existe un cliente con ese DNI: ${ya.nombre} ${ya.apellido}.\n\n¿Marcar la solicitud como aprobada sin crear otro cliente?`))return;
      if(await cambiarEstado(s,"Aprobada"))setCreado({nombre:`${ya.nombre} ${ya.apellido}`,existente:true});
      return;
    }
    const partes=String(s.nombre||"").trim().split(/\s+/);
    const apellido=partes.length>1?partes.pop():"";
    const nombre=partes.join(" ");
    const nota=`Solicitud web: ${fmt(s.monto)} en ${s.cuotas} cuotas ${solFrecTxt(s.frecuencia)}${s.cuota_estimada?` de ${fmt(s.cuota_estimada)}`:""}.${s.mensaje?` "${s.mensaje}"`:""}`;
    // Abre la ficha de "Nuevo cliente" con los datos cargados, para revisarlos y editarlos antes de guardar
    onAprobar({_solId:s.id,nombre,apellido,dni,tel:s.telefono||"",ciudad:s.localidad||"",ocupacion:s.ocupacion||"",notas:nota});
  };

  const rechazar=async(s)=>{
    if(!window.confirm(`¿Marcar la solicitud de ${s.nombre} como rechazada?`))return;
    await cambiarEstado(s,"Rechazada");
  };

  const cuenta=(k)=>k==="todas"?lista.length:lista.filter(s=>estadoDe(s)===k).length;
  const q=busq.trim().toLowerCase();
  const qDigits=q.replace(/\D/g,"");
  const vis=lista.filter(s=>(filtro==="todas"||estadoDe(s)===filtro)&&(!q||(s.nombre||"").toLowerCase().includes(q)||(qDigits&&(String(s.dni||"").includes(qDigits)||String(s.telefono||"").replace(/\D/g,"").includes(qDigits)))||(s.localidad||"").toLowerCase().includes(q)));
  const colorEstado=(e)=>(SOL_ESTADOS.find(x=>x[0]===e)||[0,0,"#64748b"])[2];
  const inpBase={padding:"9px 12px",borderRadius:8,border:`1px solid ${t.border}`,background:t.card,color:t.text,fontSize:16,outline:"none",boxSizing:"border-box",fontFamily:"inherit"};
  const dato=(lab,val)=>val?<div style={{minWidth:110}}><div style={{fontSize:10,color:t.sub,fontWeight:700,textTransform:"uppercase"}}>{lab}</div><div style={{fontSize:13,color:t.text,fontWeight:600,wordBreak:"break-word"}}>{val}</div></div>:null;

  return(
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",gap:12,flexWrap:"wrap",marginBottom:16}}>
        <div>
          <h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 4px"}}>📥 Solicitudes</h1>
          <p style={{color:t.sub,margin:0,fontSize:13}}>Pedidos de crédito que llegan desde tu página web. Escribile por WhatsApp y, si lo aprobás, se abre su ficha de cliente con los datos cargados para que los revises.</p>
        </div>
        <button onClick={cargar} disabled={cargando} style={{background:t.card,color:t.text,border:`1px solid ${t.border}`,borderRadius:10,padding:"10px 16px",fontSize:13,fontWeight:700,cursor:"pointer",minHeight:40}}>{cargando?"Cargando…":"↻ Actualizar"}</button>
      </div>

      {creado&&(
        <div style={{background:"#10b98118",border:"1px solid #10b98150",borderRadius:12,padding:"14px 16px",marginBottom:14,display:"flex",gap:12,alignItems:"center",flexWrap:"wrap"}}>
          <div style={{flex:1,minWidth:200,fontSize:14,color:t.text}}>✅ <strong>{creado.nombre}</strong> {creado.existente?"ya era cliente. Solicitud aprobada.":"ya es cliente y quedó guardado en Clientes."}</div>
          <button onClick={()=>setScreen("creditos")} style={{background:"#10b981",color:"#fff",border:"none",borderRadius:8,padding:"9px 14px",fontSize:13,fontWeight:700,cursor:"pointer",minHeight:38}}>Crear su crédito</button>
          <button onClick={()=>setScreen("clientes")} style={{background:t.card,color:t.text,border:`1px solid ${t.border}`,borderRadius:8,padding:"9px 14px",fontSize:13,fontWeight:700,cursor:"pointer",minHeight:38}}>Ver clientes</button>
          <button onClick={()=>setCreado(null)} aria-label="Cerrar" style={{background:"none",border:"none",color:t.sub,fontSize:20,cursor:"pointer"}}>×</button>
        </div>
      )}

      <div style={{display:"flex",gap:8,flexWrap:"wrap",marginBottom:14}}>
        {SOL_ESTADOS.map(([id,lab,col])=>(
          <button key={id} onClick={()=>setFiltro(id)} style={{background:filtro===id?col:t.card,color:filtro===id?"#fff":t.text,border:`1px solid ${filtro===id?col:t.border}`,borderRadius:20,padding:"8px 14px",fontSize:12,fontWeight:700,cursor:"pointer",minHeight:36}}>{lab} · {cuenta(id)}</button>
        ))}
      </div>

      <div style={{position:"relative",marginBottom:16,maxWidth:420}}>
        <input value={busq} onChange={e=>setBusq(e.target.value)} placeholder="Buscar por nombre, DNI o teléfono..." style={{...inpBase,width:"100%",paddingLeft:40}}/>
        <span style={{position:"absolute",left:13,top:"50%",transform:"translateY(-50%)",color:t.sub}}><Icon name="search" size={16}/></span>
      </div>

      {error&&<div style={{background:"#ef444418",border:"1px solid #ef444450",color:t.text,borderRadius:12,padding:"12px 16px",marginBottom:14,fontSize:13}}>{error}</div>}

      {!error&&vis.length===0?(
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"44px 20px",textAlign:"center"}}>
          <div style={{fontSize:42,marginBottom:10}}>📭</div>
          <div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:4}}>{cargando?"Cargando solicitudes…":lista.length===0?"Todavía no llegaron solicitudes":"Sin resultados"}</div>
          <div style={{fontSize:13,color:t.sub,maxWidth:380,margin:"0 auto"}}>{lista.length===0?"Cuando alguien complete el formulario de tu página web, aparece acá.":"Probá con otro filtro o búsqueda."}</div>
        </div>
      ):<div style={{display:"grid",gap:12}}>
        {vis.map(s=>{
          const est=estadoDe(s);const col=colorEstado(est);
          const cerrada=est==="Aprobada"||est==="Rechazada";
          return(
            <div key={s.id} style={{background:t.card,border:`1px solid ${t.border}`,borderLeft:`4px solid ${col}`,borderRadius:20,padding:"14px 16px"}}>
              <div style={{display:"flex",justifyContent:"space-between",gap:10,alignItems:"flex-start",flexWrap:"wrap"}}>
                <div>
                  <div style={{fontSize:16,fontWeight:800,color:t.text}}>{s.nombre}</div>
                  <div style={{fontSize:12,color:t.sub}}>{solHace(s.created_at)}</div>
                </div>
                <span style={{background:col+"22",color:col,borderRadius:20,padding:"4px 12px",fontSize:12,fontWeight:700}}>{est}</span>
              </div>
              <div style={{display:"flex",gap:"10px 18px",flexWrap:"wrap",margin:"12px 0"}}>
                {dato("Pide",fmt(s.monto))}
                {dato("Plan",`${s.cuotas} cuotas ${solFrecTxt(s.frecuencia)}`)}
                {dato("Cuota estimada",s.cuota_estimada?fmt(s.cuota_estimada):"")}
                {dato("DNI",s.dni)}
                {dato("WhatsApp",s.telefono)}
                {dato("Localidad",s.localidad)}
                {dato("Ocupación",s.ocupacion)}
              </div>
              {s.mensaje&&<div style={{fontSize:13,color:t.text,background:t.bg,borderRadius:8,padding:"8px 12px",marginBottom:12}}>💬 {s.mensaje}</div>}
              <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
                <button onClick={()=>abrirWA(s)} style={{background:"#25D366",color:"#053d1c",border:"none",borderRadius:8,padding:"9px 14px",fontSize:13,fontWeight:700,cursor:"pointer",minHeight:38}}>💬 WhatsApp</button>
                {!cerrada&&<button onClick={()=>aprobar(s)} style={{background:"#10b981",color:"#fff",border:"none",borderRadius:8,padding:"9px 14px",fontSize:13,fontWeight:700,cursor:"pointer",minHeight:38}}>✅ Aprobar y completar ficha</button>}
                {!cerrada&&<button onClick={()=>rechazar(s)} style={{background:t.card,color:"#ef4444",border:"1px solid #ef444460",borderRadius:8,padding:"9px 14px",fontSize:13,fontWeight:700,cursor:"pointer",minHeight:38}}>❌ Rechazar</button>}
                {est==="Rechazada"&&<button onClick={()=>cambiarEstado(s,"Nueva")} style={{background:t.card,color:t.text,border:`1px solid ${t.border}`,borderRadius:8,padding:"9px 14px",fontSize:13,fontWeight:700,cursor:"pointer",minHeight:38}}>↩ Reabrir</button>}
              </div>
            </div>
          );
        })}
      </div>}
    </div>
  );
};

// ── BUSCADOR UNIVERSAL (hoja del +) ─────────────────────────────────────────
const normTxt=(x)=>(x||"").toString().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
const opsDeCliente=(c,creditos,productos,ventasContado)=>{
  const nom=normTxt(`${c.nombre} ${c.apellido||""}`).trim();
  return {
    creditos:creditos.filter(x=>x.clienteId===c.id),
    productos:productos.filter(x=>x.clienteId===c.id),
    contado:(ventasContado||[]).filter(v=>normTxt(v.cliente_nombre).trim()===nom&&nom!==""),
  };
};
const BuscadorUniversal=({clients,creditos,productos,ventasContado,onAbrir,t})=>{
  const [q,setQ]=useState("");
  const qn=normTxt(q).trim();
  const qd=q.replace(/\D/g,"");
  const res=qn.length<2?[]:clients.filter(c=>{
    const nom=normTxt(`${c.nombre} ${c.apellido||""}`);
    return nom.includes(qn)||(qd.length>=3&&((c.dni||"").replace(/\D/g,"").includes(qd)||(c.tel||"").replace(/\D/g,"").includes(qd)));
  }).slice(0,8);
  return(
    <div style={{marginBottom:14}}>
      <div style={{display:"flex",alignItems:"center",gap:8,background:t.bg,borderRadius:16,padding:"0 14px",border:`1px solid ${t.border}`}}>
        <span style={{fontSize:16}}>🔍</span>
        <input value={q} onChange={e=>setQ(e.target.value)} placeholder="Buscar cliente por nombre, DNI o teléfono" style={{flex:1,background:"transparent",border:"none",outline:"none",color:t.text,fontSize:15,padding:"13px 0",minWidth:0}}/>
        {q&&<button onClick={()=>setQ("")} aria-label="Borrar" style={{background:"none",border:"none",color:t.sub,fontSize:18,cursor:"pointer",padding:4}}>✕</button>}
      </div>
      {qn.length>=2&&(
        <div style={{marginTop:8,display:"flex",flexDirection:"column",gap:6}}>
          {res.length===0&&<div style={{padding:"12px 6px",color:t.sub,fontSize:13}}>No encontré ningún cliente con “{q}”.</div>}
          {res.map(c=>{
            const o=opsDeCliente(c,creditos,productos,ventasContado);
            const act=o.creditos.filter(x=>x.estado!=="Finalizado").length+o.productos.filter(x=>x.estado!=="Finalizado").length;
            const tags=[o.creditos.length&&`${o.creditos.length} crédito${o.creditos.length>1?"s":""}`,o.productos.length&&`${o.productos.length} venta${o.productos.length>1?"s":""} fin.`,o.contado.length&&`${o.contado.length} de contado`].filter(Boolean).join(" · ")||"Sin operaciones";
            return(
              <button key={c.id} onClick={()=>onAbrir(c.id)} style={{display:"flex",alignItems:"center",gap:12,background:t.bg,border:"none",borderRadius:16,padding:"10px 12px",cursor:"pointer",textAlign:"left",color:t.text}}>
                <span style={{width:38,height:38,borderRadius:"50%",background:t.accent+"2a",color:t.accent,display:"flex",alignItems:"center",justifyContent:"center",fontWeight:800,flexShrink:0}}>{(c.nombre||"?")[0].toUpperCase()}</span>
                <span style={{flex:1,minWidth:0}}>
                  <span style={{display:"block",fontWeight:800,fontSize:14,whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{c.nombre} {c.apellido}</span>
                  <span style={{display:"block",fontSize:12,color:t.sub}}>{tags}</span>
                </span>
                {act>0&&<span style={{fontSize:11,fontWeight:800,color:t.accent,background:t.accent+"22",borderRadius:20,padding:"3px 9px",flexShrink:0}}>{act} activo{act>1?"s":""}</span>}
              </button>
            );
          })}
        </div>
      )}
    </div>
  );
};

const FichaCliente=({cliente:c,creditos,productos,ventasContado,onClose,onIr,onDerivar,t})=>{
  if(!c)return null;
  const o=opsDeCliente(c,creditos,productos,ventasContado);
  const num=(c.tel||"").replace(/\D/g,"");
  const Dato=({l,v})=>v?(<div style={{display:"flex",justifyContent:"space-between",gap:12,padding:"7px 0",borderBottom:`1px solid ${t.border}`,fontSize:13}}><span style={{color:t.sub}}>{l}</span><span style={{color:t.text,fontWeight:600,textAlign:"right"}}>{v}</span></div>):null;
  const estCol=(e)=>e==="Finalizado"?t.sub:(e==="Moroso"||e==="Atrasado"||e==="Vencido")?"#ef4444":t.accent;
  const Item=({tit,sub,est,saldo,onClick})=>(
    <button onClick={onClick} style={{display:"flex",alignItems:"center",gap:10,width:"100%",background:t.card,border:`1px solid ${t.border}`,borderRadius:16,padding:"11px 14px",cursor:"pointer",textAlign:"left",color:t.text,marginBottom:8}}>
      <span style={{flex:1,minWidth:0}}>
        <span style={{display:"block",fontWeight:800,fontSize:14}}>{tit}</span>
        <span style={{display:"block",fontSize:12,color:t.sub,marginTop:2}}>{sub}</span>
      </span>
      <span style={{textAlign:"right",flexShrink:0}}>
        <span style={{display:"block",fontSize:11,fontWeight:800,color:estCol(est)}}>{est||"—"}</span>
        {saldo!==null&&<span style={{display:"block",fontSize:13,fontWeight:800}}>{fmt(saldo)}</span>}
      </span>
    </button>
  );
  const Sec=({tit,n,children})=>n>0?(<div style={{marginTop:16}}><div style={{fontSize:11,fontWeight:800,color:t.sub,textTransform:"uppercase",letterSpacing:"0.08em",marginBottom:8}}>{tit} ({n})</div>{children}</div>):null;
  return(
    <div style={{position:"fixed",inset:0,zIndex:400,background:t.bg,overflowY:"auto",WebkitOverflowScrolling:"touch"}}>
      <div style={{position:"sticky",top:0,zIndex:2,background:t.bg,display:"flex",alignItems:"center",gap:10,padding:"14px 16px",borderBottom:`1px solid ${t.border}`}}>
        <button onClick={onClose} aria-label="Cerrar" style={{background:t.card,border:`1px solid ${t.border}`,color:t.text,borderRadius:12,width:40,height:40,fontSize:18,cursor:"pointer"}}>←</button>
        <div style={{flex:1,minWidth:0}}><div style={{fontWeight:800,fontSize:17,color:t.text,whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{c.nombre} {c.apellido}</div><div style={{fontSize:12,color:t.sub}}>Ficha del cliente</div></div>
      </div>
      <div style={{padding:"16px 16px 120px"}}>
        {onDerivar&&<button onClick={()=>onDerivar(c.id)} style={{width:"100%",marginBottom:12,background:c.porTrabajar?"#f59e0b22":t.card,color:c.porTrabajar?"#f59e0b":t.text,border:`1px solid ${c.porTrabajar?"#f59e0b":t.border}`,borderRadius:14,padding:"12px",fontWeight:800,fontSize:13,cursor:"pointer"}}>🚩 {c.porTrabajar?`En Por trabajar: ${c.porTrabajar.motivo||"Sin motivo"} (editar)`:"Pasar a Por trabajar"}</button>}
        {num&&(
          <div style={{display:"flex",gap:10,marginBottom:14}}>
            <a href={`https://wa.me/54${num}`} target="_blank" rel="noopener noreferrer" style={{flex:1,background:"#25D366",color:"#fff",borderRadius:14,padding:"12px",textAlign:"center",fontWeight:800,fontSize:14,textDecoration:"none"}}>WhatsApp</a>
            <a href={`tel:${num}`} style={{flex:1,background:t.card,color:t.text,border:`1px solid ${t.border}`,borderRadius:14,padding:"12px",textAlign:"center",fontWeight:800,fontSize:14,textDecoration:"none"}}>Llamar</a>
          </div>
        )}
        <div style={{background:t.card,borderRadius:20,padding:"6px 16px",border:`1px solid ${t.border}`}}>
          <Dato l="DNI" v={c.dni}/><Dato l="Teléfono" v={c.tel}/><Dato l="Email" v={c.email}/>
          <Dato l="Ciudad" v={[c.ciudad,c.provincia].filter(Boolean).join(", ")}/><Dato l="Dirección" v={c.direccion}/>
          <Dato l="Ocupación" v={[c.ocupacion,c.empresa].filter(Boolean).join(" · ")}/><Dato l="Estado" v={c.estado}/>
          {c.mapsLink&&<div style={{padding:"9px 0"}}><a href={c.mapsLink} target="_blank" rel="noopener noreferrer" style={{color:t.accent,fontWeight:700,fontSize:13,textDecoration:"none"}}>📍 Ver ubicación en el mapa</a></div>}
        </div>
        {c.notas&&<div style={{marginTop:12,background:t.card,borderRadius:16,padding:"12px 14px",fontSize:13,color:t.sub,border:`1px solid ${t.border}`}}>📝 {c.notas}</div>}
        <Sec tit="Créditos" n={o.creditos.length}>
          {o.creditos.map(x=><Item key={x.id} tit={`${fmt(x.monto)} · ${x.cuotasPagadas||0}/${x.cuotas} cuotas`} sub={`${x.frecuencia||""} · cuota ${fmt(x.valorCuota)}${x.proximoPago?` · próx. ${x.proximoPago}`:""}`} est={x.estado} saldo={x.saldoPendiente??0} onClick={()=>onIr("creditos")}/>)}
        </Sec>
        <Sec tit="Ventas financiadas" n={o.productos.length}>
          {o.productos.map(x=><Item key={x.id} tit={x.producto} sub={`${x.cuotasPagadas||0}/${x.cuotas} cuotas · cuota ${fmt(x.valorCuota)}${x.proximoPago?` · próx. ${x.proximoPago}`:""}`} est={x.estado} saldo={x.saldoPendiente??0} onClick={()=>onIr("productos")}/>)}
        </Sec>
        <Sec tit="Ventas de contado" n={o.contado.length}>
          {o.contado.map(x=><Item key={x.id} tit={x.producto} sub={x.fecha||""} est="Pagada" saldo={x.precio_venta} onClick={()=>onIr("productos")}/>)}
        </Sec>
        {o.creditos.length+o.productos.length+o.contado.length===0&&<div style={{marginTop:20,textAlign:"center",color:t.sub,fontSize:14}}>Este cliente todavía no tiene créditos ni ventas.</div>}
      </div>
    </div>
  );
};

// ── FICHA DE UN COBRO (al tocar la tarjeta en Cobros del día) ───────────────
const FichaCobro=({c,clients,onClose,onCobrar,onReprogramar,onNotas,onFicha,onDerivar,t})=>{
  if(!c)return null;
  const cli=clients.find(x=>x.id===c.clienteId);
  const num=(cli?.tel||"").replace(/\D/g,"");
  const esProd=c._tipo==="producto";
  const valor=c.proxCuota?.valorCuotaEditado||c.valorCuota||0;
  const diffLabel=c.diff===0?"Vence hoy":c.diff===-1?"Venció ayer":c.diff>0?`Vence en ${c.diff} días`:`Hace ${Math.abs(c.diff)} días`;
  const colDiff=c.diff===0?"#10b981":c.diff>0?CELESTE:"#ef4444";
  const det=c.detalleCuotas||[];
  const hoy=new Date();hoy.setHours(0,0,0,0);
  const pct=c.cuotas>0?Math.round(((c.cuotasPagadas||0)/c.cuotas)*100):0;
  const hist=(c.historial||[]).filter(h=>h.tipo==="refinanciacion");
  const notas=parseNotasOp(c.comentarios);
  const capital=esProd?c.inversion:c.monto;
  const total=esProd?c.precioFinanciado:c.totalCobrar;
  const Dato=({l,v})=>(v||v===0)?(<div style={{display:"flex",justifyContent:"space-between",gap:12,padding:"6px 0",fontSize:13}}><span style={{color:t.sub}}>{l}</span><span style={{color:t.text,fontWeight:700,textAlign:"right"}}>{v}</span></div>):null;
  const Tit=({children})=><div style={{fontSize:11,fontWeight:800,color:t.sub,textTransform:"uppercase",letterSpacing:"0.08em",margin:"18px 2px 8px"}}>{children}</div>;
  return(
    <div style={{position:"fixed",inset:0,zIndex:400,background:t.bg,overflowY:"auto",WebkitOverflowScrolling:"touch"}}>
      <div style={{position:"sticky",top:0,zIndex:2,background:t.bg,display:"flex",alignItems:"center",gap:10,padding:"14px 16px",borderBottom:`1px solid ${t.border}`}}>
        <button onClick={onClose} aria-label="Cerrar" style={{background:t.card,border:`1px solid ${t.border}`,color:t.text,borderRadius:12,width:40,height:40,fontSize:18,cursor:"pointer"}}>←</button>
        <div style={{flex:1,minWidth:0}}><div style={{fontWeight:800,fontSize:16,color:t.text,whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{c.clienteNombre}</div><div style={{fontSize:12,color:t.sub}}>Detalle del cobro</div></div>
      </div>
      <div style={{padding:"14px 16px 130px"}}>
        <div style={{display:"flex",gap:8}}>
          {num&&<a href={`https://wa.me/54${num}?text=${encodeURIComponent(`Hola ${cli?.nombre||""}, te escribo por el pago de hoy.`)}`} target="_blank" rel="noopener noreferrer" style={{flex:1,background:"#25D366",color:"#fff",borderRadius:14,padding:"12px 4px",textAlign:"center",fontWeight:800,fontSize:13,textDecoration:"none"}}>WhatsApp</a>}
          {num&&<a href={`tel:${num}`} style={{flex:1,background:t.card,color:t.text,border:`1px solid ${t.border}`,borderRadius:14,padding:"12px 4px",textAlign:"center",fontWeight:800,fontSize:13,textDecoration:"none"}}>Llamar</a>}
          {cli&&<button onClick={()=>onFicha(cli.id)} style={{flex:1,background:t.card,color:t.text,border:`1px solid ${t.border}`,borderRadius:14,padding:"12px 4px",fontWeight:800,fontSize:13,cursor:"pointer"}}>Ficha</button>}
        </div>

        <div style={{background:t.card,border:`2px solid ${colDiff}`,borderRadius:22,padding:"14px 16px",marginTop:12}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",gap:8}}>
            <span style={{fontSize:11,fontWeight:800,borderRadius:20,padding:"3px 10px",background:esProd?"#8b5cf6":CELESTE,color:esProd?"#fff":"#0B1F2E"}}>{esProd?`🛒 ${c._etiqueta||"Venta"}`:"💳 Crédito"}</span>
            <span style={{fontSize:12,fontWeight:800,color:colDiff,background:colDiff+"1f",borderRadius:20,padding:"3px 10px"}}>{diffLabel}</span>
          </div>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-end",marginTop:10}}>
            <div><div style={{fontSize:11,color:t.sub,fontWeight:700}}>Cuota a cobrar</div><div style={{fontSize:28,fontWeight:900,color:t.text,letterSpacing:"-0.5px"}}>{fmt(valor)}</div></div>
            <div style={{textAlign:"right"}}><div style={{fontSize:11,color:t.sub,fontWeight:700}}>Cuotas pagadas</div><div style={{fontSize:18,fontWeight:800,color:t.text}}>{c.cuotasPagadas||0} de {c.cuotas}</div></div>
          </div>
          <div style={{height:7,borderRadius:7,background:t.bg,marginTop:10}}><div style={{width:`${Math.max(pct,2)}%`,height:7,borderRadius:7,background:"#10b981"}}/></div>
        </div>

        <Tit>{hist.length>0?"De dónde viene este crédito":"Datos"}</Tit>
        <div style={{background:t.card,borderRadius:18,padding:"10px 16px",border:`1px solid ${t.border}`,borderLeft:hist.length>0?"4px solid #f59e0b":`1px solid ${t.border}`}}>
          {hist.map((h,i)=>(<div key={i} style={{paddingBottom:6,marginBottom:6,borderBottom:`1px solid ${t.border}`}}><div style={{fontSize:13,fontWeight:800,color:t.text}}>Refinanciación de {esProd?"venta":"crédito"} anterior</div><div style={{fontSize:12,color:t.sub,marginTop:2}}>Se refinanció un saldo de {fmt(h.saldoRefinanciado)}{h.fecha?` el ${h.fecha}`:""}</div></div>))}
          <Dato l={hist.length>0?"Capital real":(esProd?"Costo":"Capital")} v={capital!=null?fmt(capital):null}/>
          <Dato l="Total a cobrar" v={total!=null?fmt(total):null}/>
          <Dato l="Ya cobrado" v={c.saldoCobrado!=null?fmt(c.saldoCobrado):null}/>
          <Dato l="Saldo pendiente" v={c.saldoPendiente!=null?fmt(c.saldoPendiente):null}/>
          <Dato l="Frecuencia" v={c.frecuencia}/>
          <Dato l="Otorgado" v={c.fechaOtorg?fmtFecha(String(c.fechaOtorg).slice(0,10)):null}/>
        </div>

        {det.length>0&&<><Tit>Cuotas</Tit>
        <div style={{background:t.card,borderRadius:18,padding:"4px 16px",border:`1px solid ${t.border}`}}>
          {det.map((d,i)=>{
            const f=parseFechaFlex(d.fechaVenc);
            const venc=d.estado!=="Pagada"&&f&&f<hoy;
            const col=d.estado==="Pagada"?"#10b981":d.estado==="Parcial"?"#f59e0b":venc?"#ef4444":t.sub;
            const ic=d.estado==="Pagada"?"✓":d.estado==="Parcial"?"◐":venc?"!":"•";
            const v=d.valorCuotaEditado||c.valorCuota||0;
            return(
              <div key={i} style={{display:"flex",alignItems:"center",gap:10,padding:"9px 0",borderBottom:i<det.length-1?`1px solid ${t.border}`:"none",fontSize:13}}>
                <span style={{width:22,height:22,borderRadius:"50%",background:col+"26",color:col,display:"flex",alignItems:"center",justifyContent:"center",fontWeight:800,fontSize:12,flexShrink:0}}>{ic}</span>
                <span style={{flex:1,color:t.text,fontWeight:700}}>Cuota {d.num||i+1}</span>
                <span style={{fontSize:11,color:t.sub}}>{d.estado==="Pagada"?`pagada ${d.fechaPago||""}`:(f?f.toLocaleDateString("es-AR",{day:"2-digit",month:"2-digit"}):"")}</span>
                <span style={{fontWeight:800,color:d.estado==="Pagada"?"#10b981":t.text,minWidth:70,textAlign:"right"}}>{fmt(d.estado==="Pagada"?(d.montoPagado||v):v)}</span>
              </div>
            );
          })}
        </div></>}

        <Tit>Historial y notas</Tit>
        <div style={{background:t.card,borderRadius:18,padding:"10px 16px",border:`1px solid ${t.border}`}}>
          {notas.length===0&&<div style={{fontSize:13,color:t.sub,padding:"4px 0"}}>Todavía no hay notas.</div>}
          {notas.map((n,i)=>(<div key={i} style={{padding:"7px 0",borderBottom:i<notas.length-1?`1px solid ${t.border}`:"none"}}><div style={{fontSize:13,color:t.text}}>{n.texto}</div>{n.fecha&&<div style={{fontSize:10,color:t.sub,marginTop:2}}>{n.fecha}</div>}</div>))}
          <button onClick={()=>onNotas(c)} style={{marginTop:8,background:"none",border:`1px solid ${t.border}`,color:t.accent,borderRadius:10,padding:"8px 12px",fontSize:12,fontWeight:800,cursor:"pointer"}}>📝 Agregar nota</button>
        </div>
      </div>
      <div style={{position:"fixed",left:0,right:0,bottom:0,padding:"12px 16px 18px",background:t.bg,borderTop:`1px solid ${t.border}`,display:"flex",gap:8}}>
        <button onClick={()=>onCobrar(c)} style={{flex:2,background:"#10b981",color:"#fff",border:"none",borderRadius:14,padding:"14px",fontWeight:800,fontSize:15,cursor:"pointer"}}>✓ Marcar cobrado</button>
        <button onClick={()=>onReprogramar(c)} style={{flex:1,background:t.card,color:t.text,border:`1px solid ${t.border}`,borderRadius:14,padding:"14px 6px",fontWeight:800,fontSize:13,cursor:"pointer"}}>📅 Reprogramar</button>
        {onDerivar&&cli&&<button onClick={()=>onDerivar(cli.id)} style={{flex:1,background:"#f59e0b22",color:"#f59e0b",border:"1px solid #f59e0b",borderRadius:14,padding:"14px 6px",fontWeight:800,fontSize:13,cursor:"pointer"}}>🚩 Por trabajar</button>}
      </div>
    </div>
  );
};

// ── PALETAS DE COLORES ──────────────────────────────────────────────────────
const PALETAS=[
  {id:"celeste",name:"Celeste AR",dark:{},light:{}},
  {id:"esmeralda",name:"Esmeralda",
    dark:{bg:"#0A1F1A",card:"#123329",sidebar:"#071612",sidebarText:"#9DBFB2",text:"#E9F7F1",sub:"#9DBFB2",border:"#1B4A3A",accent:"#34D399",onAccent:"#062A1E",input:"#0E2A22",inputBorder:"#25584A"},
    light:{bg:"#EDF7F2",sidebar:"#0A1F1A",sidebarText:"#9DBFB2",text:"#0A1F1A",sub:"#58716A",border:"#D5E8DF",accent:"#059669",onAccent:"#ffffff",inputBorder:"#BCD8CB"}},
  {id:"violeta",name:"Violeta",
    dark:{bg:"#17122B",card:"#251C46",sidebar:"#100C20",sidebarText:"#B2A9D6",text:"#F1EEFC",sub:"#B2A9D6",border:"#3A2E6B",accent:"#A78BFA",onAccent:"#1B1238",input:"#1E1738",inputBorder:"#473A80"},
    light:{bg:"#F3F0FB",sidebar:"#17122B",sidebarText:"#B2A9D6",text:"#17122B",sub:"#6A6485",border:"#E2DCF3",accent:"#7C3AED",onAccent:"#ffffff",inputBorder:"#D0C7EC"}},
  {id:"dorado",name:"Dorado",
    dark:{bg:"#1F1708",card:"#33260E",sidebar:"#161006",sidebarText:"#C9B88F",text:"#FBF3E0",sub:"#C9B88F",border:"#4D3B14",accent:"#F6B40E",onAccent:"#231800",input:"#2A1F0B",inputBorder:"#5C4818"},
    light:{bg:"#FBF5E6",sidebar:"#1F1708",sidebarText:"#C9B88F",text:"#1F1708",sub:"#7A6A45",border:"#EFE2BF",accent:"#B7791F",onAccent:"#ffffff",inputBorder:"#E3D1A0"}},
  {id:"rosa",name:"Rosa",
    dark:{bg:"#2A0F1C",card:"#421A2D",sidebar:"#1E0A14",sidebarText:"#D9AEC1",text:"#FDEEF4",sub:"#D9AEC1",border:"#62293F",accent:"#F472B6",onAccent:"#2E0A1B",input:"#36132A",inputBorder:"#7A3350"},
    light:{bg:"#FDF0F5",sidebar:"#2A0F1C",sidebarText:"#D9AEC1",text:"#2A0F1C",sub:"#86596B",border:"#F3D6E2",accent:"#DB2777",onAccent:"#ffffff",inputBorder:"#EBC2D4"}},
  {id:"grafito",name:"Grafito",
    dark:{bg:"#121212",card:"#1E1E1E",sidebar:"#0B0B0B",sidebarText:"#A3A3A3",text:"#F2F2F2",sub:"#A3A3A3",border:"#333333",accent:"#D4D4D4",onAccent:"#121212",input:"#181818",inputBorder:"#3D3D3D"},
    light:{bg:"#F2F2F2",sidebar:"#121212",sidebarText:"#A3A3A3",text:"#171717",sub:"#6B6B6B",border:"#E0E0E0",accent:"#404040",onAccent:"#ffffff",inputBorder:"#CFCFCF"}},
];
const colorLum=(hex)=>{const h=(hex||"#000000").replace("#","");const n=parseInt(h.length===3?h.split("").map(c=>c+c).join(""):h,16)||0;const r=(n>>16)&255,g=(n>>8)&255,b=n&255;return (0.299*r+0.587*g+0.114*b)/255;};
const armarTema=(dark,paletaId,acento)=>{
  const base=dark?DARK:LIGHT;
  const p=PALETAS.find(x=>x.id===paletaId)||PALETAS[0];
  let th={...base,...(dark?p.dark:p.light)};
  if(acento&&/^#[0-9a-fA-F]{6}$/.test(acento))th={...th,accent:acento,onAccent:colorLum(acento)>0.55?"#0B1F2E":"#ffffff"};
  return th;
};
const bordeSuave=(t,fuerte)=>colorLum(t.bg)<0.5?`1px solid ${fuerte?"#ffffff88":"#ffffff55"}`:`1px solid ${t.border}`;
const PanelColores=({dark,setDark,paletaId,setPaletaId,acento,setAcento,t})=>(
  <div>
    <div style={{fontSize:11,fontWeight:800,color:t.sub,textTransform:"uppercase",letterSpacing:"0.08em",margin:"0 4px 8px"}}>Modo</div>
    <div style={{display:"flex",gap:8,marginBottom:16}}>
      {[{v:true,l:"🌙 Oscuro"},{v:false,l:"☀️ Claro"}].map(o=>(
        <button key={String(o.v)} onClick={()=>setDark(o.v)} style={{flex:1,padding:"12px",borderRadius:14,border:dark===o.v?`2px solid ${t.accent}`:`1px solid ${t.border}`,background:dark===o.v?t.accent+"22":t.bg,color:t.text,fontWeight:800,fontSize:14,cursor:"pointer"}}>{o.l}</button>
      ))}
    </div>
    <div style={{fontSize:11,fontWeight:800,color:t.sub,textTransform:"uppercase",letterSpacing:"0.08em",margin:"0 4px 8px"}}>Paleta</div>
    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:16}}>
      {PALETAS.map(p=>{const c=armarTema(dark,p.id,"");const on=paletaId===p.id&&!acento;return(
        <button key={p.id} onClick={()=>{setPaletaId(p.id);setAcento("");}} style={{background:c.bg,border:on?`2px solid ${c.accent}`:`1px solid ${t.border}`,borderRadius:16,padding:"10px 12px",cursor:"pointer",textAlign:"left"}}>
          <div style={{display:"flex",gap:5,marginBottom:8}}>
            <span style={{width:22,height:22,borderRadius:"50%",background:c.accent}}/><span style={{width:22,height:22,borderRadius:"50%",background:c.card,border:`1px solid ${c.border}`}}/><span style={{width:22,height:22,borderRadius:"50%",background:c.sidebar,border:`1px solid ${c.border}`}}/>
          </div>
          <div style={{fontSize:13,fontWeight:800,color:c.text}}>{p.name}{on?" ✓":""}</div>
        </button>);})}
    </div>
    <div style={{fontSize:11,fontWeight:800,color:t.sub,textTransform:"uppercase",letterSpacing:"0.08em",margin:"0 4px 8px"}}>Color propio</div>
    <div style={{display:"flex",alignItems:"center",gap:10,background:t.bg,borderRadius:16,padding:"10px 12px"}}>
      <input type="color" value={acento||t.accent} onChange={e=>setAcento(e.target.value)} aria-label="Elegir color" style={{width:48,height:40,border:"none",background:"none",padding:0,cursor:"pointer"}}/>
      <div style={{flex:1,fontSize:12,color:t.sub,lineHeight:1.4}}>Elegí cualquier color para los botones y detalles.</div>
      {acento&&<button onClick={()=>setAcento("")} style={{background:"none",border:`1px solid ${t.border}`,color:t.text,borderRadius:10,padding:"8px 10px",fontSize:12,fontWeight:700,cursor:"pointer"}}>Quitar</button>}
    </div>
  </div>
);

// ── POR TRABAJAR ─────────────────────────────────────────────────────────────
const MOTIVOS_PT=["No contesta","Promete y no paga","Se atrasa seguido","Problemas para pagar","Otro"];
const ModalDerivar=({cliente,onClose,onSave,t})=>{
  const [motivo,setMotivo]=useState(cliente?.porTrabajar?.motivo||"");
  const [nota,setNota]=useState(cliente?.porTrabajar?.nota||"");
  const [guardando,setGuardando]=useState(false);
  if(!cliente)return null;
  const yaEsta=!!cliente.porTrabajar;
  return(
    <div onClick={onClose} style={{position:"fixed",inset:0,zIndex:460,background:"rgba(4,12,20,0.6)",display:"flex",alignItems:"center",justifyContent:"center",padding:20}}>
      <div onClick={e=>e.stopPropagation()} style={{background:t.card,borderRadius:22,border:`1px solid ${t.border}`,padding:18,width:"100%",maxWidth:400,maxHeight:"90vh",overflowY:"auto"}}>
        <div style={{fontSize:16,fontWeight:800,color:t.text}}>{yaEsta?"Editar seguimiento":"Pasar a \"Por trabajar\""}</div>
        <div style={{fontSize:12,color:t.sub,margin:"2px 0 12px"}}>{cliente.nombre} {cliente.apellido}</div>
        <div style={{display:"flex",flexWrap:"wrap",gap:6,marginBottom:10}}>
          {MOTIVOS_PT.map(m=>(
            <button key={m} onClick={()=>setMotivo(m)} style={{padding:"7px 12px",borderRadius:20,border:"none",fontSize:12,fontWeight:700,cursor:"pointer",background:motivo===m?"#f59e0b":t.bg,color:motivo===m?"#0B1F2E":t.sub}}>{m}</button>
          ))}
        </div>
        <textarea value={nota} onChange={e=>setNota(e.target.value)} placeholder="Nota opcional: qué pasó o qué hay que hacer" rows={3} style={{width:"100%",boxSizing:"border-box",background:t.input,border:`1px solid ${t.inputBorder}`,color:t.text,borderRadius:12,padding:"10px 12px",fontSize:13,outline:"none",resize:"vertical",fontFamily:"inherit"}}/>
        <div style={{display:"flex",gap:8,marginTop:12}}>
          <button onClick={onClose} style={{flex:1,background:t.bg,color:t.text,border:"none",borderRadius:12,padding:"12px",fontWeight:700,fontSize:14,cursor:"pointer"}}>Cancelar</button>
          <button disabled={guardando} onClick={async()=>{setGuardando(true);const ok=await onSave({motivo:motivo||"Sin motivo",nota:nota.trim()});setGuardando(false);if(ok)onClose();}} style={{flex:1.5,background:"#f59e0b",color:"#0B1F2E",border:"none",borderRadius:12,padding:"12px",fontWeight:800,fontSize:14,cursor:"pointer"}}>{guardando?"Guardando...":(yaEsta?"Guardar":"Derivar")}</button>
        </div>
      </div>
    </div>
  );
};
const PanelPorTrabajar=({clients,cobrosPT,vencidasDe,deuda,hoy,onCobrar,onReprogramar,onNotas,onAbrir,onEditar,onDevolver,onFicha,onRefinanciar,t})=>{
  const lista=clients.filter(c=>c.porTrabajar).map(c=>{
    const ops=cobrosPT.filter(x=>x.clienteId===c.id);
    const v=ops.reduce((a,x)=>{const r=vencidasDe(x);return{n:a.n+r.n,m:a.m+r.m};},{n:0,m:0});
    return{c,ops,v};
  }).sort((a,b)=>b.v.m-a.v.m);
  const dias=(iso)=>{if(!iso)return null;const f=parseFechaFlex(iso);return f?Math.max(0,Math.round((hoy-f)/86400000)):null;};
  return(
    <div style={{maxWidth:640}}>
      <h1 style={{fontSize:20,fontWeight:900,color:t.text,margin:"0 0 2px"}}>🚩 Por trabajar</h1>
      <p style={{color:t.sub,margin:"0 0 12px",fontSize:12}}>Clientes que necesitan seguimiento</p>
      <div style={{display:"flex",gap:10,marginBottom:14}}>
        <div style={{flex:1,background:t.card,borderRadius:18,padding:"10px 14px",border:bordeSuave(t)}}><div style={{fontSize:11,color:t.sub,fontWeight:700}}>Clientes</div><div style={{fontSize:22,fontWeight:900,color:t.text}}>{lista.length}</div></div>
        <div style={{flex:2,background:t.card,borderRadius:18,padding:"10px 14px",border:bordeSuave(t)}}><div style={{fontSize:11,color:t.sub,fontWeight:700}}>Deuda vencida</div><div style={{fontSize:22,fontWeight:900,color:"#f87171"}}>{fmt(deuda)}</div></div>
      </div>
      {lista.length===0&&(
        <div style={{textAlign:"center",padding:"40px 10px",color:t.sub}}>
          <div style={{fontSize:40,marginBottom:8}}>🙌</div>
          <div style={{fontSize:15,fontWeight:700,color:t.text}}>No hay clientes en seguimiento</div>
          <div style={{fontSize:13,marginTop:6}}>Desde la ficha de un cobro podés pasar un cliente a Por trabajar.</div>
        </div>
      )}
      {lista.map(({c,ops,v})=>{
        const d=dias(c.porTrabajar.fecha);
        const num=(c.tel||"").replace(/\D/g,"");
        return(
          <div key={c.id} style={{background:t.card,border:"2px solid #f59e0b",borderRadius:22,padding:"14px 14px 12px",marginBottom:14}}>
            <div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
              <span style={{fontWeight:800,color:t.text,fontSize:15,flex:1}}>{c.nombre} {c.apellido}</span>
              <span style={{fontSize:11,fontWeight:800,color:"#f59e0b",background:"#f59e0b26",borderRadius:20,padding:"3px 10px"}}>{c.porTrabajar.motivo||"Sin motivo"}</span>
            </div>
            <div style={{fontSize:11,color:t.sub,margin:"4px 0 6px"}}>En seguimiento{d!=null?` hace ${d} día${d!==1?"s":""}`:""} · {v.n} cuota{v.n!==1?"s":""} vencida{v.n!==1?"s":""}</div>
            <div style={{fontSize:20,fontWeight:900,color:v.m>0?"#f87171":t.text}}>{fmt(v.m)}</div>
            {c.porTrabajar.nota&&<div style={{background:t.bg,borderLeft:"3px solid #f59e0b",borderRadius:8,padding:"7px 10px",fontSize:12,color:t.text,margin:"8px 0",lineHeight:1.4}}>{c.porTrabajar.nota}</div>}
            <div style={{display:"flex",gap:6,margin:"8px 0 10px",flexWrap:"wrap"}}>
              {num&&<a href={`https://wa.me/54${num}`} target="_blank" rel="noopener noreferrer" style={{background:"#25D366",color:"#fff",borderRadius:10,padding:"8px 12px",fontSize:12,fontWeight:800,textDecoration:"none"}}>WhatsApp</a>}
              <button onClick={()=>onFicha(c.id)} style={{background:t.bg,color:t.text,border:`1px solid ${t.border}`,borderRadius:10,padding:"8px 12px",fontSize:12,fontWeight:800,cursor:"pointer"}}>Ficha</button>
              <button onClick={()=>onEditar(c)} style={{background:t.bg,color:t.text,border:`1px solid ${t.border}`,borderRadius:10,padding:"8px 12px",fontSize:12,fontWeight:800,cursor:"pointer"}}>Editar motivo</button>
            </div>
            {ops.length===0&&<div style={{fontSize:12,color:t.sub,padding:"6px 0"}}>No tiene cuotas pendientes. Podés devolverlo a Cobros del día.</div>}
            {ops.map(x=>(
              <div key={`${x._tipo}-${x.id}`}>
                <TarjetaCobro c={x} colorBorde={x.diff<0?"#ef4444":x.diff===0?"#10b981":CELESTE} clients={clients} t={t} onCobrar={onCobrar} onNotas={onNotas} onReprogramar={onReprogramar} onAbrir={onAbrir}/>
                {x.saldoPendiente>0&&<button onClick={()=>onRefinanciar(x)} style={{width:"100%",marginTop:-2,marginBottom:10,background:"none",border:`1px dashed ${t.border}`,color:t.accent,borderRadius:12,padding:"9px",fontSize:12,fontWeight:800,cursor:"pointer"}}>🔄 Refinanciar {x._tipo==="producto"?"esta venta":"este crédito"}</button>}
              </div>
            ))}
            <div style={{textAlign:"right",marginTop:4}}>
              <button onClick={()=>onDevolver(c)} style={{background:"none",border:"none",color:t.sub,fontSize:12,textDecoration:"underline",cursor:"pointer"}}>Devolver a Cobros del día</button>
            </div>
          </div>
        );
      })}
    </div>
  );
};

const PanelSeguimiento=({creditos,productos,clients,setCreditos,setProductos,t})=>{
  const [filtro,setFiltro]=useState("todos");
  const [busq,setBusq]=useState("");
  const [modif,setModif]=useState(null);       // ModalReprogramar
  const [notasItem,setNotasItem]=useState(null); // ModalNotas completo
  const [picker,setPicker]=useState(false);
  const [busqPick,setBusqPick]=useState("");
  const [drafts,setDrafts]=useState({});       // texto de "qué dijo" por operación
  const [guardando,setGuardando]=useState(null);

  const hoy=new Date();hoy.setHours(0,0,0,0);
  const pend=(d)=>d.estado==="Pendiente"||d.estado==="Parcial";
  const activos=[
    ...creditos.filter(c=>c.estado!=="Finalizado").map(c=>({...c,_tipo:"credito"})),
    ...productos.filter(p=>p.estado!=="Finalizado").map(p=>({...p,_tipo:"producto"})),
  ];

  // Operaciones con una cuota reagendada que todavía no se cobró
  const items=activos.map(c=>{
    const det=c.detalleCuotas||[];
    const rep=det.filter(d=>d.reprogramada&&pend(d)).sort((a,b)=>new Date(a.fechaVenc)-new Date(b.fechaVenc));
    if(rep.length===0)return null;
    const proxCuota=rep[0];
    const f=parseFechaFlex(proxCuota.fechaVenc);
    if(!f)return null;
    const dias=Math.round((f-hoy)/864e5);
    const cat=dias<0?"pasada":dias===0?"hoy":"prox";
    const notas=parseNotasOp(c.comentarios);
    return{...c,proxCuota,dias,cat,notas,fechaAg:f};
  }).filter(Boolean).sort((a,b)=>a.fechaAg-b.fechaAg);

  const cuenta=(k)=>items.filter(i=>i.cat===k).length;
  const totalMonto=items.reduce((s,i)=>s+(i.proxCuota.valorCuotaEditado||i.valorCuota||0),0);
  const q=busq.trim().toLowerCase();
  const vis=items
    .filter(i=>filtro==="todos"||i.cat===filtro)
    .filter(i=>!q||(i.clienteNombre||"").toLowerCase().includes(q)||i.notas.some(n=>(n.texto||"").toLowerCase().includes(q))||(i.proxCuota.notaCobro||"").toLowerCase().includes(q));

  const setPatch=(it,patch)=>{
    if(it._tipo==="producto")setProductos(ps=>ps.map(x=>x.id===it.id?{...x,...patch}:x));
    else setCreditos(cs=>cs.map(x=>x.id===it.id?{...x,...patch}:x));
  };
  const keyOf=(it)=>`${it._tipo}-${it.id}`;

  const guardarNota=async(it,texto)=>{
    const tx=(texto||"").trim();
    if(!tx)return;
    setGuardando(keyOf(it));
    const ahora=new Date();
    const fecha=ahora.toLocaleDateString("es-AR")+" "+ahora.toLocaleTimeString("es-AR",{hour:"2-digit",minute:"2-digit"});
    const json=JSON.stringify([{id:Date.now(),texto:`💬 ${tx}`,fecha},...parseNotasOp(it.comentarios)]);
    try{await sb.from(it._tipo==="producto"?"productos":"creditos").update({comentarios:json}).eq("id",it.id);}catch(e){}
    setPatch(it,{comentarios:json});
    setDrafts(d=>({...d,[keyOf(it)]:""}));
    setGuardando(null);
  };

  const cobrar=async(it)=>{
    const det=[...(it.detalleCuotas||[])];
    const idx=det.indexOf(it.proxCuota);
    if(idx===-1)return;
    const vc=det[idx].valorCuotaEditado||it.valorCuota;
    if(!window.confirm(`¿Registrar el cobro de ${fmt(vc)} a ${it.clienteNombre}?`))return;
    det[idx]={...det[idx],montoPagado:vc,estado:"Pagada",fechaPago:new Date().toLocaleDateString("es-AR")};
    const base=it.valorCuota;
    const totalCobrado=det.reduce((s,d)=>s+(d.montoPagado||0),0);
    const pendiente=det.reduce((sp,dp)=>sp+Math.max(0,(dp.valorCuotaEditado||base)-(dp.montoPagado||0)),0);
    const pagadas=det.filter(d=>d.estado==="Pagada").length;
    const prox=det.filter(d=>d.estado!=="Pagada").sort((a,b)=>new Date(a.fechaVenc)-new Date(b.fechaVenc))[0];
    const nuevoEstado=pendiente<=0?"Finalizado":"Al día";
    const upd={cuotas_pagadas:pagadas,saldo_cobrado:totalCobrado,saldo_pendiente:pendiente,proximo_pago:prox?.fechaVenc||"",estado:nuevoEstado,detalle_cuotas:det};
    if(it._tipo!=="producto")upd.historial=[...(it.historial||[]),{tipo:"pago_completo",cuota:idx+1,monto:vc,fecha:new Date().toLocaleDateString("es-AR")}];
    try{await sb.from(it._tipo==="producto"?"productos":"creditos").update(upd).eq("id",it.id);}catch(e){alert("No se pudo guardar el cobro. Revisá tu conexión.");return;}
    setPatch(it,{cuotasPagadas:pagadas,saldoCobrado:totalCobrado,saldoPendiente:pendiente,proximoPago:prox?.fechaVenc||"",estado:nuevoEstado,detalleCuotas:det});
  };

  const GRUPOS=[
    {k:"pasada",titulo:"🔴 Se pasó la fecha que prometieron",color:"#ef4444"},
    {k:"hoy",titulo:"🟡 Les toca hoy",color:"#f59e0b"},
    {k:"prox",titulo:"🔵 Próximos",color:CELESTE},
  ];
  const DIAS=["dom","lun","mar","mié","jue","vie","sáb"];
  const etiquetaDias=(d)=>d===0?"Hoy":d===1?"Mañana":d>1?`En ${d} días`:d===-1?"Ayer":`Hace ${Math.abs(d)} días`;
  const CHIPS_NOTA=["Dijo que paga el día acordado","No contesta","No está trabajando","Pidió más tiempo","Va a pagar parte"];

  // Operaciones elegibles para agregar a seguimiento a mano
  const candidatos=activos.map(c=>{
    const p=(c.detalleCuotas||[]).filter(pend).sort((a,b)=>new Date(a.fechaVenc)-new Date(b.fechaVenc))[0];
    return p?{...c,proxCuota:p}:null;
  }).filter(Boolean).filter(c=>{
    const qq=busqPick.trim().toLowerCase();
    return !qq||(c.clienteNombre||"").toLowerCase().includes(qq);
  }).slice(0,40);

  const inpBase={padding:"9px 12px",borderRadius:8,border:`1px solid ${t.inputBorder||t.border}`,background:t.input||t.bg,color:t.text,fontSize:16,outline:"none",boxSizing:"border-box",fontFamily:"inherit"};

  return(
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",gap:12,flexWrap:"wrap",marginBottom:16}}>
        <div>
          <h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 4px"}}>🔔 Seguimiento</h1>
          <p style={{color:t.sub,margin:0,fontSize:13}}>Clientes que reagendaron su pago: qué dijeron, para cuándo y cuánto cobrar.</p>
        </div>
        <button onClick={()=>setPicker(true)} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:10,padding:"10px 16px",fontSize:13,fontWeight:700,cursor:"pointer",minHeight:40}}>+ Reagendar un cliente</button>
      </div>

      <div style={{display:"flex",gap:8,flexWrap:"wrap",marginBottom:14}}>
        {[["todos","Todos",items.length,t.accent],["pasada","🔴 Se pasó",cuenta("pasada"),"#ef4444"],["hoy","🟡 Hoy",cuenta("hoy"),"#f59e0b"],["prox","🔵 Próximos",cuenta("prox"),CELESTE]].map(([id,lab,n,col])=>(
          <button key={id} onClick={()=>setFiltro(id)} style={{background:filtro===id?col:t.card,color:filtro===id?"#fff":t.text,border:`1px solid ${filtro===id?col:t.border}`,borderRadius:20,padding:"8px 14px",fontSize:12,fontWeight:700,cursor:"pointer",minHeight:36}}>{lab} · {n}</button>
        ))}
        {items.length>0&&<span style={{alignSelf:"center",fontSize:12,color:t.sub,marginLeft:4}}>Total prometido: <strong style={{color:t.text}}>{fmt(totalMonto)}</strong></span>}
      </div>

      <div style={{position:"relative",marginBottom:16,maxWidth:420}}>
        <input value={busq} onChange={e=>setBusq(e.target.value)} placeholder="Buscar cliente o lo que dijo..." style={{...inpBase,width:"100%",paddingLeft:40,background:t.card,border:`1px solid ${t.border}`}}/>
        <span style={{position:"absolute",left:13,top:"50%",transform:"translateY(-50%)",color:t.sub}}><Icon name="search" size={16}/></span>
      </div>

      {vis.length===0?(
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"44px 20px",textAlign:"center"}}>
          <div style={{fontSize:42,marginBottom:10}}>🗓️</div>
          <div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:4}}>{items.length===0?"Nadie en seguimiento":"Sin resultados"}</div>
          <div style={{fontSize:13,color:t.sub,maxWidth:380,margin:"0 auto"}}>{items.length===0?"Cuando reagendes la fecha de un cobro (botón 📅 en Pagos) el cliente aparece acá automáticamente. También podés agregarlo con “+ Reagendar un cliente”.":"Probá con otro filtro o búsqueda."}</div>
        </div>
      ):GRUPOS.map(g=>{
        const lista=vis.filter(i=>i.cat===g.k);
        if(lista.length===0)return null;
        return(
          <div key={g.k} style={{marginBottom:18}}>
            <div style={{fontSize:12,fontWeight:800,color:g.color,textTransform:"uppercase",letterSpacing:0.4,margin:"4px 0 8px"}}>{g.titulo} · {lista.length}</div>
            <div style={{display:"grid",gap:10}}>
              {lista.map(it=>{
                const k=keyOf(it);
                const cl=clients.find(c=>c.id===it.clienteId);
                const cu=it.proxCuota;
                const valor=cu.valorCuotaEditado||it.valorCuota;
                const extra=valor-(it.valorCuota||0);
                const veces=cu.vecesReprog||1;
                const ultimas=it.notas.slice(0,2);
                const draft=drafts[k]||"";
                return(
                  <div key={k} style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,borderLeft:`4px solid ${g.color}`,padding:"14px 16px"}}>
                    <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",gap:10,flexWrap:"wrap"}}>
                      <div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
                        <span style={{fontSize:15,fontWeight:700,color:t.text}}>{it.clienteNombre}</span>
                        {it._tipo==="producto"
                          ?<span style={{fontSize:10,background:"#8b5cf6",color:"#fff",borderRadius:20,padding:"2px 8px",fontWeight:700}}>🛒 {it.producto}</span>
                          :<span style={{fontSize:10,background:CELESTE,color:"#0B1F2E",borderRadius:20,padding:"2px 8px",fontWeight:700}}>💳 Crédito</span>}
                        {veces>1&&<span style={{fontSize:10,background:"#ef444420",color:"#ef4444",border:"1px solid #ef444450",borderRadius:20,padding:"1px 8px",fontWeight:800}}>Reagendó {veces} veces</span>}
                      </div>
                      <div style={{textAlign:"right"}}>
                        <div style={{fontSize:14,fontWeight:800,color:g.color}}>📅 {DIAS[it.fechaAg.getDay()]} {fmtFecha(cu.fechaVenc)}</div>
                        <div style={{fontSize:11,color:t.sub,fontWeight:600}}>{etiquetaDias(it.dias)}</div>
                      </div>
                    </div>

                    <div style={{display:"flex",gap:14,flexWrap:"wrap",fontSize:12,color:t.sub,margin:"8px 0"}}>
                      {cu.fechaOriginal&&<span>Antes: <strong style={{color:t.text}}>{fmtFecha(cu.fechaOriginal)}</strong></span>}
                      <span>Cobrar: <strong style={{color:t.text,fontSize:14}}>{fmt(valor)}</strong>{extra!==0&&<span style={{color:extra>0?"#f59e0b":"#8b5cf6",fontWeight:700}}> ({extra>0?"+":"−"}{fmt(Math.abs(extra))})</span>}</span>
                      <span>Cuota {cu.num||"?"} de {it.cuotas}</span>
                      <span>Saldo total: {fmt(it.saldoPendiente)}</span>
                    </div>

                    {(cu.notaCobro||ultimas.length>0)&&(
                      <div style={{background:`${g.color}10`,borderRadius:8,padding:"8px 11px",marginBottom:9}}>
                        {cu.notaCobro&&<div style={{fontSize:13,color:t.text,lineHeight:1.4,fontStyle:"italic"}}>“{cu.notaCobro}”</div>}
                        {ultimas.filter(n=>!(n.texto||"").startsWith("📅")).slice(0,2).map(n=>(
                          <div key={n.id} style={{fontSize:12,color:t.text,marginTop:cu.notaCobro?5:0,lineHeight:1.4}}>
                            {n.texto}{n.fecha&&<span style={{color:t.sub,fontSize:10,marginLeft:6}}>🕐 {n.fecha}</span>}
                          </div>
                        ))}
                      </div>
                    )}

                    <div style={{display:"flex",gap:6,marginBottom:6,flexWrap:"wrap"}}>
                      <input value={draft} onChange={e=>setDrafts(d=>({...d,[k]:e.target.value}))}
                        onKeyDown={e=>{if(e.key==="Enter"){e.preventDefault();guardarNota(it,draft);}}}
                        placeholder="¿Qué dijo? Escribí y tocá Guardar..." style={{...inpBase,flex:"1 1 220px",minWidth:0}}/>
                      <button onClick={()=>guardarNota(it,draft)} disabled={!draft.trim()||guardando===k}
                        style={{background:draft.trim()?t.accent:t.border,color:draft.trim()?t.onAccent:t.sub,border:"none",borderRadius:8,padding:"0 16px",fontWeight:700,fontSize:13,cursor:draft.trim()?"pointer":"default",minHeight:40}}>
                        {guardando===k?"...":"Guardar"}
                      </button>
                    </div>
                    <div style={{display:"flex",gap:6,flexWrap:"wrap",marginBottom:10}}>
                      {CHIPS_NOTA.map(c=>(
                        <button key={c} onClick={()=>setDrafts(d=>({...d,[k]:c}))}
                          style={{background:"none",border:`1px solid ${t.border}`,color:t.sub,borderRadius:20,padding:"3px 10px",fontSize:11,fontWeight:600,cursor:"pointer"}}>{c}</button>
                      ))}
                    </div>

                    <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
                      <button onClick={()=>cobrar(it)} style={{background:"#10b981",color:"#fff",border:"none",borderRadius:8,padding:"8px 14px",fontSize:12,fontWeight:700,cursor:"pointer",minHeight:38}}>✓ Cobrado</button>
                      <button onClick={()=>setModif(it)} style={{background:CELESTE,color:"#0B1F2E",border:"none",borderRadius:8,padding:"8px 14px",fontSize:12,fontWeight:700,cursor:"pointer",minHeight:38}}>📅 Reagendar</button>
                      <button onClick={()=>setNotasItem(it)} style={{background:"none",color:t.text,border:`1px solid ${t.border}`,borderRadius:8,padding:"8px 14px",fontSize:12,fontWeight:700,cursor:"pointer",minHeight:38}}>📝 Historial ({it.notas.length})</button>
                      {cl?.tel&&<a href={`https://wa.me/54${cl.tel.replace(/\D/g,"")}?text=${encodeURIComponent(`Hola ${cl.nombre||""}! Te escribo por tu cuota agendada para el ${fmtFecha(cu.fechaVenc)} (${fmt(valor)}). Gracias!`)}`} target="_blank" rel="noopener noreferrer"
                        style={{display:"flex",alignItems:"center",gap:5,background:"#25D366",color:"#fff",borderRadius:8,padding:"8px 14px",fontSize:12,fontWeight:700,textDecoration:"none",minHeight:38,boxSizing:"border-box"}}><Icon name="whatsapp" size={13}/>WA</a>}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        );
      })}

      {/* Elegir a quién reagendar */}
      {picker&&(
        <div onClick={()=>{setPicker(false);setBusqPick("");}} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.55)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1000,padding:16}}>
          <div onClick={e=>e.stopPropagation()} style={{background:t.card,borderRadius:16,padding:"20px 22px",width:"94%",maxWidth:460,maxHeight:"85vh",display:"flex",flexDirection:"column",border:`1px solid ${t.border}`,boxShadow:"0 24px 64px rgba(0,0,0,0.35)"}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:10}}>
              <h3 style={{margin:0,fontSize:16,fontWeight:800,color:t.text}}>¿A quién reagendás?</h3>
              <button onClick={()=>{setPicker(false);setBusqPick("");}} style={{background:"none",border:"none",cursor:"pointer",color:t.sub}}><Icon name="close" size={18}/></button>
            </div>
            <input autoFocus value={busqPick} onChange={e=>setBusqPick(e.target.value)} placeholder="Buscar cliente..." style={{...inpBase,width:"100%",marginBottom:10}}/>
            <div style={{overflowY:"auto",display:"grid",gap:6}}>
              {candidatos.length===0&&<div style={{textAlign:"center",color:t.sub,fontSize:13,padding:"20px 0"}}>Sin resultados</div>}
              {candidatos.map(c=>(
                <button key={`${c._tipo}-${c.id}`} onClick={()=>{setPicker(false);setBusqPick("");setModif(c);}}
                  style={{textAlign:"left",background:t.bg,border:`1px solid ${t.border}`,borderRadius:10,padding:"10px 12px",cursor:"pointer",color:t.text}}>
                  <div style={{fontSize:13,fontWeight:700}}>{c.clienteNombre} <span style={{fontSize:10,color:t.sub,fontWeight:600}}>{c._tipo==="producto"?`· 🛒 ${c.producto||""}`:"· 💳 Crédito"}</span></div>
                  <div style={{fontSize:11,color:t.sub,marginTop:2}}>Próxima cuota: {fmtFecha(c.proxCuota.fechaVenc)} · {fmt(c.proxCuota.valorCuotaEditado||c.valorCuota)}{c.proxCuota.reprogramada?" · ya reagendada":""}</div>
                </button>
              ))}
            </div>
          </div>
        </div>
      )}

      <ModalReprogramar item={modif} onClose={()=>setModif(null)} setCreditos={setCreditos} setProductos={setProductos} t={t}/>
      <ModalNotas open={!!notasItem} onClose={()=>setNotasItem(null)} item={notasItem} tabla={notasItem?._tipo==="producto"?"productos":"creditos"}
        onSaved={(id,json)=>{if(notasItem)setPatch(notasItem,{comentarios:json});}} t={t}/>
    </div>
  );
};

const PanelNotas=({creditos,productos,clients,setCreditos,setProductos,t})=>{
  const [busq,setBusq]=useState("");
  const [notasItem,setNotasItem]=useState(null);

  // Recolectar créditos y ventas ACTIVOS que tengan al menos 1 nota
  const itemsConNotas=[];
  creditos.filter(c=>c.estado!=="Finalizado").forEach(c=>{
    const notas=parseNotasOp(c.comentarios);
    if(notas.length>0)itemsConNotas.push({...c,_tipo:"credito",_notas:notas,_ultimaNota:notas[0]});
  });
  productos.filter(p=>p.estado!=="Finalizado").forEach(p=>{
    const notas=parseNotasOp(p.comentarios);
    if(notas.length>0)itemsConNotas.push({...p,_tipo:"producto",_notas:notas,_ultimaNota:notas[0]});
  });

  // Ordenar por nota más reciente primero
  const parseFechaNota=(f)=>{
    if(!f)return 0;
    const [dp,hp]=f.split(" ");
    if(!dp)return 0;
    const [d,m,a]=dp.split("/");
    return new Date(`${a}-${m}-${d}T${hp||"00:00"}`).getTime()||0;
  };
  itemsConNotas.sort((a,b)=>parseFechaNota(b._ultimaNota?.fecha)-parseFechaNota(a._ultimaNota?.fecha));

  const filtrados=itemsConNotas.filter(it=>{
    const q=busq.toLowerCase();
    if(!q)return true;
    return it.clienteNombre.toLowerCase().includes(q)||it._notas.some(n=>n.texto.toLowerCase().includes(q));
  });

  const tabla=notasItem?._tipo==="producto"?"productos":"creditos";
  const onSaved=(id,json)=>{
    if(notasItem?._tipo==="producto")setProductos(ps=>ps.map(x=>x.id===id?{...x,comentarios:json}:x));
    else setCreditos(cs=>cs.map(x=>x.id===id?{...x,comentarios:json}:x));
  };

  return(
    <div>
      <div style={{marginBottom:22}}>
        <h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 4px"}}>📝 Notas</h1>
        <p style={{color:t.sub,margin:0,fontSize:13}}>Créditos y ventas activos con notas · {itemsConNotas.length} en total</p>
      </div>

      <div style={{position:"relative",marginBottom:18,maxWidth:420}}>
        <input value={busq} onChange={e=>setBusq(e.target.value)} placeholder="Buscar por cliente o texto de la nota..."
          style={{width:"100%",padding:"10px 14px 10px 40px",borderRadius:10,border:`1px solid ${t.border}`,background:t.card,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/>
        <span style={{position:"absolute",left:13,top:"50%",transform:"translateY(-50%)",color:t.sub}}><Icon name="search" size={16}/></span>
      </div>

      {filtrados.length===0?(
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"50px 20px",textAlign:"center"}}>
          <div style={{fontSize:44,marginBottom:12}}>📋</div>
          <div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:4}}>{busq?"Sin resultados":"Sin notas todavía"}</div>
          <div style={{fontSize:13,color:t.sub}}>{busq?"Probá con otra búsqueda":"Las notas que dejes en créditos o ventas activas van a aparecer acá"}</div>
        </div>
      ):(
        <div style={{display:"grid",gap:10}}>
          {filtrados.map(it=>{
            const clienteInfo=clients.find(cl=>cl.id===it.clienteId);
            return(
              <div key={`${it._tipo}-${it.id}`} onClick={()=>setNotasItem(it)}
                style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"16px 18px",cursor:"pointer",transition:"border-color 0.15s"}}
                onMouseEnter={e=>e.currentTarget.style.borderColor=t.accent}
                onMouseLeave={e=>e.currentTarget.style.borderColor=t.border}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",gap:10,marginBottom:8,flexWrap:"wrap"}}>
                  <div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
                    <span style={{fontSize:15,fontWeight:700,color:t.text}}>{it.clienteNombre}</span>
                    {it._tipo==="producto"
                      ?<span style={{fontSize:10,background:"#8b5cf6",color:"#fff",borderRadius:20,padding:"2px 8px",fontWeight:700}}>🛒 {it.producto}</span>
                      :<span style={{fontSize:10,background:CELESTE,color:"#0B1F2E",borderRadius:20,padding:"2px 8px",fontWeight:700}}>💳 Crédito</span>}
                    <span style={{fontSize:10,background:"#f59e0b",color:"#fff",borderRadius:20,padding:"2px 8px",fontWeight:700}}>{it._notas.length} nota{it._notas.length!==1?"s":""}</span>
                  </div>
                  {clienteInfo?.tel&&(
                    <a href={`https://wa.me/54${clienteInfo.tel.replace(/\D/g,"")}`} target="_blank" rel="noopener noreferrer" onClick={e=>e.stopPropagation()}
                      style={{display:"flex",alignItems:"center",gap:5,background:"#25D366",color:"#fff",borderRadius:8,padding:"5px 10px",fontSize:11,fontWeight:700,textDecoration:"none",flexShrink:0}}>
                      <Icon name="whatsapp" size={12}/>WA
                    </a>
                  )}
                </div>
                <div style={{background:"#f59e0b12",borderLeft:"3px solid #f59e0b",borderRadius:6,padding:"9px 12px",marginBottom:8}}>
                  <div style={{fontSize:13,color:t.text,lineHeight:1.4}}>{it._ultimaNota.texto}</div>
                  {it._ultimaNota.fecha&&<div style={{fontSize:10,color:t.sub,marginTop:4,fontWeight:600}}>🕐 {it._ultimaNota.fecha}</div>}
                </div>
                <div style={{display:"flex",gap:14,flexWrap:"wrap",fontSize:11,color:t.sub}}>
                  <span>Saldo: <strong style={{color:t.text}}>{fmt(it.saldoPendiente)}</strong></span>
                  <span>{it.cuotasPagadas}/{it.cuotas} cuotas</span>
                  <span>{it.frecuencia}</span>
                  <span style={{color:t.accent,fontWeight:700}}>Ver todas las notas →</span>
                </div>
              </div>
            );
          })}
        </div>
      )}

      <ModalNotas open={!!notasItem} onClose={()=>setNotasItem(null)} item={notasItem} tabla={tabla} onSaved={onSaved} t={t}/>
    </div>
  );
};

const Cartera=({creditos,productos,clients,t})=>{
  const creditosActivos=creditos.filter(c=>c.estado!=="Finalizado");
  const plata=creditosActivos.reduce((s,c)=>s+(c.monto-c.monto*(c.cuotasPagadas/c.cuotas)),0);
  const totalCobrar=creditosActivos.reduce((s,c)=>s+c.saldoPendiente,0);
  const ganEsp=creditos.reduce((s,c)=>s+c.ganancia,0);
  const ganReal=creditos.reduce((s,c)=>s+(c.ganancia/c.cuotas)*c.cuotasPagadas,0);
  const moraTotal=creditos.filter(c=>c.estado==="Moroso"||c.estado==="Atrasado").reduce((s,c)=>s+c.saldoPendiente,0);
  const totalInv=creditos.reduce((s,c)=>s+c.monto,0)+productos.reduce((s,p)=>s+p.inversion,0);
  const rend=totalInv>0?((ganEsp/totalInv)*100).toFixed(1):0;
  const morosos=clients.filter(c=>c.estado==="Moroso");
  return(
    <div>
      <div style={{marginBottom:22}}><h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 2px"}}>Panel de Cartera</h1></div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(200px,1fr))",gap:14,marginBottom:24}}>
        <MetricCard label="Plata en la calle" value={fmt(plata)} icon="coin" color={CELESTE} sub="Capital no recuperado" t={t}/>
        <MetricCard label="Por cobrar" value={fmt(totalCobrar)} icon="cartera" color="#10b981" t={t}/>
        <MetricCard label="Total invertido" value={fmt(totalInv)} icon="check" color="#8b5cf6" t={t}/>
        <MetricCard label="Ganancia esperada" value={fmt(ganEsp)} icon="creditos" color="#f59e0b" t={t}/>
        <MetricCard label="Ganancia realizada" value={fmt(ganReal)} icon="check" color="#10b981" t={t}/>
        <MetricCard label="Mora total" value={fmt(moraTotal)} icon="alert" color="#ef4444" t={t}/>
        <MetricCard label="Rendimiento" value={`${rend}%`} icon="coin" color="#8b5cf6" sub="Sobre capital" t={t}/>
      </div>
      {morosos.length>0&&<div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"20px 22px",marginBottom:18}}>
        <h3 style={{margin:"0 0 14px",fontSize:14,fontWeight:700,color:"#ef4444"}}>Clientes morosos</h3>
        {morosos.map(m=>{
          const deuda=creditos.filter(c=>c.clienteId===m.id&&c.estado!=="Finalizado").reduce((s,c)=>s+c.saldoPendiente,0);
          return(<div key={m.id} style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"12px 16px",background:t.bg,borderRadius:10,border:"1px solid #fca5a5",marginBottom:8}}>
            <div style={{display:"flex",alignItems:"center",gap:10}}>
              <div style={{width:34,height:34,borderRadius:"50%",background:"#fee2e2",display:"flex",alignItems:"center",justifyContent:"center",color:"#ef4444",fontWeight:700}}>{m.nombre[0]}{m.apellido[0]}</div>
              <div><div style={{fontWeight:600,color:t.text}}>{m.nombre} {m.apellido}</div>
                <a href={`https://wa.me/54${(m.tel||"").replace(/\D/g,"")}`} target="_blank" rel="noopener noreferrer" style={{fontSize:12,color:"#25D366",display:"flex",alignItems:"center",gap:4,textDecoration:"none"}}><Icon name="whatsapp" size={13}/>WhatsApp</a>
              </div>
            </div>
            <div style={{textAlign:"right"}}><div style={{fontWeight:800,color:"#ef4444",fontSize:15}}>{fmt(deuda)}</div><div style={{fontSize:11,color:t.sub}}>adeudo</div></div>
          </div>);
        })}
      </div>}
      <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"20px 22px"}}>
        <h3 style={{margin:"0 0 14px",fontSize:14,fontWeight:700,color:t.text}}>Todos los créditos</h3>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
            <thead><tr style={{background:t.bg}}>{["Cliente","Capital","Cobrado","Pendiente","Cuotas","Frecuencia","Estado"].map(h=><th key={h} style={{padding:"10px 14px",textAlign:"left",fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase"}}>{h}</th>)}</tr></thead>
            <tbody>{creditos.map(c=>(<tr key={c.id} style={{borderTop:`1px solid ${t.border}`}}>
              <td style={{padding:"10px 14px",color:t.text,fontWeight:600}}>{c.clienteNombre}</td>
              <td style={{padding:"10px 14px",color:t.text}}>{fmt(c.monto)}</td>
              <td style={{padding:"10px 14px",color:t.accent2,fontWeight:700}}>{fmt(c.saldoCobrado)}</td>
              <td style={{padding:"10px 14px",color:"#ef4444",fontWeight:700}}>{fmt(c.saldoPendiente)}</td>
              <td style={{padding:"10px 14px",color:t.sub}}>{c.cuotasPagadas}/{c.cuotas}</td>
              <td style={{padding:"10px 14px",color:t.sub}}>{c.frecuencia}</td>
              <td style={{padding:"10px 14px"}}><Badge status={c.estado}/></td>
            </tr>))}</tbody>
          </table>
        </div>
      </div>
    </div>
  );
};

// ── ALERTAS ───────────────────────────────────────────────────────────────────
const Alertas=({creditos,clients,t})=>{
  const morosos=creditos.filter(c=>c.estado==="Moroso");
  const atrasados=creditos.filter(c=>c.estado==="Atrasado");
  const alDia=creditos.filter(c=>c.estado==="Al día"&&c.cuotasPagadas<c.cuotas);
  const getTel=(nombre)=>{const c=clients.find(cl=>`${cl.nombre} ${cl.apellido}`===nombre);return c?.tel||"";};
  const Item=({color,icon,titulo,l1,l2,tel})=>(
    <div style={{display:"flex",gap:14,padding:"14px 18px",borderRadius:12,border:`1px solid ${color}30`,background:`${color}08`,marginBottom:10}}>
      <div style={{width:38,height:38,borderRadius:10,background:`${color}20`,display:"flex",alignItems:"center",justifyContent:"center",color,flexShrink:0}}><Icon name={icon} size={18}/></div>
      <div style={{flex:1}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
          <div style={{fontWeight:700,color:t.text,fontSize:14}}>{titulo}</div>
          {tel&&<a href={`https://wa.me/54${tel.replace(/\D/g,"")}`} target="_blank" rel="noopener noreferrer" style={{display:"flex",alignItems:"center",gap:6,background:"#25D366",color:"#fff",borderRadius:8,padding:"5px 10px",fontSize:11,fontWeight:700,textDecoration:"none"}}><Icon name="whatsapp" size={13}/>WhatsApp</a>}
        </div>
        <div style={{fontSize:12,color:t.sub}}>{l1}</div>
        {l2&&<div style={{fontSize:12,color,fontWeight:600,marginTop:2}}>{l2}</div>}
      </div>
    </div>
  );
  return(
    <div>
      <div style={{marginBottom:22}}><h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 2px"}}>Alertas</h1><p style={{color:t.sub,margin:0,fontSize:13}}>{morosos.length+atrasados.length} alertas críticas</p></div>
      {morosos.length>0&&<div style={{marginBottom:20}}><h3 style={{fontSize:13,fontWeight:700,color:"#ef4444",marginBottom:10}}>MOROSOS ({morosos.length})</h3>{morosos.map(c=><Item key={c.id} color="#ef4444" icon="alert" titulo={c.clienteNombre} l1={`${c.frecuencia} · Próx.: ${fmtFecha(c.proximoPago)}`} l2={`Saldo: ${fmt(c.saldoPendiente)}`} tel={getTel(c.clienteNombre)}/>)}</div>}
      {atrasados.length>0&&<div style={{marginBottom:20}}><h3 style={{fontSize:13,fontWeight:700,color:"#f59e0b",marginBottom:10}}>ATRASADOS ({atrasados.length})</h3>{atrasados.map(c=><Item key={c.id} color="#f59e0b" icon="alert" titulo={c.clienteNombre} l1={`${c.frecuencia} · Próx.: ${fmtFecha(c.proximoPago)}`} l2={`Saldo: ${fmt(c.saldoPendiente)}`} tel={getTel(c.clienteNombre)}/>)}</div>}
      {alDia.length>0&&<div><h3 style={{fontSize:13,fontWeight:700,color:CELESTE,marginBottom:10}}>PRÓXIMOS VENCIMIENTOS ({alDia.length})</h3>{alDia.map(c=><Item key={c.id} color={CELESTE} icon="calendar" titulo={c.clienteNombre} l1={`${c.frecuencia} · Próx.: ${fmtFecha(c.proximoPago)}`} l2={`Cuota: ${fmt(c.valorCuota)}`} tel={getTel(c.clienteNombre)}/>)}</div>}
      {morosos.length===0&&atrasados.length===0&&creditos.length===0&&<div style={{textAlign:"center",padding:"60px 0",color:t.sub}}><div style={{fontSize:48,marginBottom:12}}>✅</div><div style={{fontSize:16,fontWeight:700,color:t.text}}>Sin alertas</div></div>}
    </div>
  );
};

// ── PRESUPUESTO ───────────────────────────────────────────────────────────────
const Presupuesto=({t})=>{
  const [monto,setMonto]=useState("");
  const [porcentaje,setPorcentaje]=useState("25");
  const [cuotas,setCuotas]=useState("4");
  const [frecuencia,setFrecuencia]=useState("Semanal");
  const [tipo,setTipo]=useState("Crédito");
  const [tablaFrancesa,setTablaFrancesa]=useState(false);
  const [guardados,setGuardados]=useState(()=>{try{return JSON.parse(localStorage.getItem("cc_presupuestos")||"[]");}catch{return[];}});
  const [nombreGuardar,setNombreGuardar]=useState("");
  const [guardandoNombre,setGuardandoNombre]=useState(false);
  const montoN=+monto||0;const pctN=+porcentaje||0;const cuotasN=+cuotas||1;
  const interes=montoN*(pctN/100);const totalCobrar=montoN+interes;const valorCuota=totalCobrar/cuotasN;
  const calcularTablaFrancesa=()=>{
    if(!montoN||!pctN||!cuotasN)return[];
    const hoy=new Date();const dias=frecuencia==="Semanal"?7:frecuencia==="Quincenal"?14:30;
    const tasaPeriodo=pctN/100/cuotasN;
    const cuotaFija=tasaPeriodo>0?montoN*tasaPeriodo/(1-Math.pow(1+tasaPeriodo,-cuotasN)):montoN/cuotasN;
    let saldo=montoN;
    return Array.from({length:cuotasN},(_,i)=>{
      const interesPeriodo=saldo*tasaPeriodo;const capitalPeriodo=cuotaFija-interesPeriodo;saldo=Math.max(0,saldo-capitalPeriodo);
      const d=new Date(hoy);d.setDate(hoy.getDate()+dias*(i+1));
      return{num:i+1,fecha:d.toLocaleDateString("es-AR"),cuota:cuotaFija,capital:capitalPeriodo,intereses:interesPeriodo,saldoRestante:saldo};
    });
  };
  const fechasCuotas=()=>{
    if(!montoN)return[];const hoy=new Date();const dias=frecuencia==="Semanal"?7:frecuencia==="Quincenal"?14:30;
    return Array.from({length:cuotasN},(_,i)=>{const d=new Date(hoy);d.setDate(hoy.getDate()+dias*(i+1));return{num:i+1,fecha:d.toLocaleDateString("es-AR"),valor:valorCuota};});
  };
  const cuotasDetalle=fechasCuotas();const cuotasFrancesas=calcularTablaFrancesa();const cuotaFrancesaFija=cuotasFrancesas[0]?.cuota||0;
  const generarPDF=()=>{
    if(!montoN||!pctN){alert("Ingresá el monto y el porcentaje");return;}
    const filas=tablaFrancesa
      ?cuotasFrancesas.map(c=>`<tr><td style="text-align:center;font-weight:700">${c.num}</td><td style="text-align:center">${c.fecha}</td><td style="text-align:center;font-weight:800;color:#1e40af">${fmt(c.cuota)}</td></tr>`).join("")
      :cuotasDetalle.map(c=>`<tr><td style="text-align:center;font-weight:700">${c.num}</td><td style="text-align:center">${c.fecha}</td><td style="text-align:center;font-weight:800;color:#1e40af">${fmt(c.valor)}</td></tr>`).join("");
    const html=`
      <div class="header"><div><div class="logo"><svg width="34" height="34" viewBox="0 0 48 48" style="vertical-align:middle;margin-right:10px"><circle cx="24" cy="24" r="20" fill="#93c5fd"/><path d="M24 4a20 20 0 0 0 0 40z" fill="#fff"/><circle cx="24" cy="24" r="8" fill="#1e3a8a"/><circle cx="24" cy="24" r="3" fill="#E3B65B"/></svg>Control<span>Credit</span></div><div class="subtitulo">Presupuesto de ${tipo} — ${tablaFrancesa?"Tabla Francesa":"Cuotas Fijas"}</div></div><div style="text-align:right"><div style="font-size:13px;font-weight:700">PRESUPUESTO</div><div style="font-size:11px;opacity:0.8">Fecha: ${new Date().toLocaleDateString("es-AR")}</div><div style="font-size:10px;opacity:0.7;margin-top:2px">Válido por 7 días</div></div></div>
      <div class="seccion"><div class="seccion-titulo">💰 Detalle del ${tipo}</div><div class="seccion-body" style="text-align:center"><div class="metrica"><div class="metrica-label">Cuotas</div><div class="metrica-valor">${cuotasN} cuota${cuotasN!==1?"s":""} ${frecuencia.toLowerCase()}${cuotasN!==1?"es":""}</div></div><div class="metrica"><div class="metrica-label">Valor por cuota</div><div class="metrica-valor" style="color:#10b981">${fmt(tablaFrancesa?cuotaFrancesaFija:valorCuota)}</div></div></div></div>
      <div class="seccion"><div class="seccion-titulo">📅 Cronograma de pagos</div><div class="seccion-body"><table><thead><tr style="background:#f8fafc"><th style="text-align:center;padding:10px">Cuota #</th><th style="text-align:center;padding:10px">Fecha de pago</th><th style="text-align:center;padding:10px">Monto</th></tr></thead><tbody>${filas}</tbody></table></div></div>
      <div style="background:#f0f9ff;border-left:4px solid #3b82f6;padding:14px 16px;font-size:12px;color:#1e40af;border-radius:0 8px 8px 0;margin-bottom:16px;line-height:1.6">📌 <strong>Condiciones:</strong> Este presupuesto es válido por 7 días desde la fecha de emisión. Los montos están expresados en pesos argentinos. El otorgamiento está sujeto a aprobación crediticia.</div>
      <div class="footer">ControlCredit &copy; ${new Date().getFullYear()} — Documento no válido como recibo de pago — Solo informativo</div>`;
    abrirPDF(html,"Presupuesto");
  };
  return(
    <div>
      <div style={{marginBottom:22}}><h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 4px"}}>🧮 Calculadora de Presupuesto</h1><p style={{color:t.sub,margin:0,fontSize:13}}>Calculá cuotas y generá el PDF para enviar al cliente</p></div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(300px,1fr))",gap:20}}>
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"24px"}}>
          <h3 style={{margin:"0 0 18px",fontSize:15,fontWeight:700,color:t.text}}>Configurar presupuesto</h3>
          <div style={{marginBottom:16}}><label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"}}>Tipo</label><div style={{display:"flex",gap:8}}>{["Crédito","Venta"].map(op=>(<button key={op} onClick={()=>setTipo(op)} style={{flex:1,padding:"9px",borderRadius:8,border:`1px solid ${tipo===op?t.accent:t.border}`,background:tipo===op?`${t.accent}15`:"transparent",color:tipo===op?t.accent:t.sub,fontWeight:tipo===op?700:500,fontSize:13,cursor:"pointer"}}>{op==="Crédito"?"💳 Crédito":"🛒 Venta"}</button>))}</div></div>
          <div style={{marginBottom:16}}><label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"}}>Sistema de cuotas</label><div style={{display:"flex",gap:8}}><button onClick={()=>setTablaFrancesa(false)} style={{flex:1,padding:"10px 8px",borderRadius:8,border:`2px solid ${!tablaFrancesa?t.accent:t.border}`,background:!tablaFrancesa?`${t.accent}15`:"transparent",color:!tablaFrancesa?t.accent:t.sub,fontWeight:!tablaFrancesa?700:500,fontSize:12,cursor:"pointer",textAlign:"center"}}><div style={{fontSize:16,marginBottom:2}}>📋</div><div>Cuotas fijas</div><div style={{fontSize:10,opacity:0.7,marginTop:2}}>Todas iguales</div></button><button onClick={()=>setTablaFrancesa(true)} style={{flex:1,padding:"10px 8px",borderRadius:8,border:`2px solid ${tablaFrancesa?"#8b5cf6":t.border}`,background:tablaFrancesa?"#8b5cf615":"transparent",color:tablaFrancesa?"#8b5cf6":t.sub,fontWeight:tablaFrancesa?700:500,fontSize:12,cursor:"pointer",textAlign:"center"}}><div style={{fontSize:16,marginBottom:2}}>🏦</div><div>Tabla francesa</div><div style={{fontSize:10,opacity:0.7,marginTop:2}}>Capital + interés</div></button></div></div>
          <div style={{marginBottom:16}}><label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"}}>Monto ($)</label><input type="number" value={monto} onChange={e=>setMonto(e.target.value)} placeholder="Ej: 100000" style={{width:"100%",padding:"10px 14px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:15,outline:"none",boxSizing:"border-box",fontWeight:600}}/></div>
          <div style={{marginBottom:16}}><label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"}}>Interés / Porcentaje (%)</label><div style={{display:"flex",gap:8,marginBottom:8,flexWrap:"wrap"}}>{["10","15","20","25","30","40","50"].map(p=>(<button key={p} onClick={()=>setPorcentaje(p)} style={{padding:"6px 10px",borderRadius:7,border:`1px solid ${porcentaje===p?t.accent:t.border}`,background:porcentaje===p?t.accent:"transparent",color:porcentaje===p?"#fff":t.sub,fontWeight:600,fontSize:12,cursor:"pointer"}}>{p}%</button>))}</div><input type="number" value={porcentaje} onChange={e=>setPorcentaje(e.target.value)} placeholder="Ej: 25" style={{width:"100%",padding:"9px 14px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/></div>
          <div style={{marginBottom:16}}><label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"}}>Frecuencia de pago</label><div style={{display:"flex",gap:8}}>{["Semanal","Quincenal","Mensual"].map(f=>(<button key={f} onClick={()=>setFrecuencia(f)} style={{flex:1,padding:"9px 6px",borderRadius:8,border:`1px solid ${frecuencia===f?t.accent:t.border}`,background:frecuencia===f?`${t.accent}15`:"transparent",color:frecuencia===f?t.accent:t.sub,fontWeight:frecuencia===f?700:500,fontSize:12,cursor:"pointer"}}>{f}</button>))}</div></div>
          <div style={{marginBottom:20}}><label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:6,textTransform:"uppercase"}}>Cantidad de cuotas</label><div style={{display:"flex",gap:8,marginBottom:8,flexWrap:"wrap"}}>{["1","2","3","4","6","8","12"].map(c=>(<button key={c} onClick={()=>setCuotas(c)} style={{padding:"6px 10px",borderRadius:7,border:`1px solid ${cuotas===c?t.accent:t.border}`,background:cuotas===c?t.accent:"transparent",color:cuotas===c?"#fff":t.sub,fontWeight:600,fontSize:12,cursor:"pointer"}}>{c}</button>))}</div><input type="number" value={cuotas} onChange={e=>setCuotas(e.target.value)} placeholder="Ej: 4" style={{width:"100%",padding:"9px 14px",borderRadius:8,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}}/></div>
          <button onClick={generarPDF} style={{width:"100%",padding:"13px",borderRadius:10,border:"none",background:"#ef4444",color:"#fff",fontWeight:800,fontSize:15,cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",gap:8}}><Icon name="pdf" size={18}/>Generar PDF del presupuesto</button>
          {montoN>0&&(<div style={{marginTop:12}}>{guardandoNombre?(<div style={{display:"flex",gap:8,alignItems:"center"}}><input value={nombreGuardar} onChange={e=>setNombreGuardar(e.target.value)} placeholder="Ej: Crédito 100k al 30%" autoFocus onKeyDown={e=>{if(e.key==="Enter"&&nombreGuardar.trim()){const nuevo={id:Date.now(),nombre:nombreGuardar.trim(),monto,porcentaje,cuotas,frecuencia,tipo,tablaFrancesa,fecha:new Date().toLocaleDateString("es-AR")};const nuevos=[nuevo,...guardados];setGuardados(nuevos);localStorage.setItem("cc_presupuestos",JSON.stringify(nuevos));setNombreGuardar("");setGuardandoNombre(false);}}} style={{flex:1,padding:"9px 12px",borderRadius:8,border:`1px solid ${t.accent}`,background:t.input,color:t.text,fontSize:13,outline:"none"}}/><button onClick={()=>{if(!nombreGuardar.trim())return;const nuevo={id:Date.now(),nombre:nombreGuardar.trim(),monto,porcentaje,cuotas,frecuencia,tipo,tablaFrancesa,fecha:new Date().toLocaleDateString("es-AR")};const nuevos=[nuevo,...guardados];setGuardados(nuevos);localStorage.setItem("cc_presupuestos",JSON.stringify(nuevos));setNombreGuardar("");setGuardandoNombre(false);}} style={{background:t.accent,color:t.onAccent,border:"none",borderRadius:8,padding:"9px 14px",fontWeight:700,fontSize:13,cursor:"pointer"}}>Guardar</button><button onClick={()=>{setGuardandoNombre(false);setNombreGuardar("");}} style={{background:"none",border:`1px solid ${t.border}`,borderRadius:8,padding:"9px 10px",cursor:"pointer",color:t.sub}}><Icon name="close" size={14}/></button></div>):(<button onClick={()=>setGuardandoNombre(true)} style={{width:"100%",padding:"10px",borderRadius:10,border:`1px solid ${t.accent}`,background:"transparent",color:t.accent,fontWeight:700,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",gap:6}}>💾 Guardar este presupuesto</button>)}</div>)}
        </div>
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"24px"}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:18}}><h3 style={{margin:0,fontSize:15,fontWeight:700,color:t.text}}>Vista previa</h3>{tablaFrancesa&&<span style={{background:"#8b5cf615",color:"#8b5cf6",padding:"3px 10px",borderRadius:20,fontSize:11,fontWeight:700}}>🏦 Tabla francesa</span>}</div>
          {!montoN?(<div style={{textAlign:"center",padding:"40px 0",color:t.sub}}><div style={{fontSize:40,marginBottom:12}}>🧮</div><div style={{fontSize:13}}>Ingresá el monto y el porcentaje para ver el presupuesto</div></div>):(<>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:16}}>
              <div style={{background:t.bg,borderRadius:10,padding:"12px 14px",border:`1px solid ${t.border}`}}><div style={{fontSize:10,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:3}}>Monto</div><div style={{fontSize:17,fontWeight:900,color:t.text}}>{fmt(montoN)}</div></div>
              <div style={{background:t.bg,borderRadius:10,padding:"12px 14px",border:`1px solid ${t.border}`}}><div style={{fontSize:10,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:3}}>Valor cuota</div><div style={{fontSize:17,fontWeight:900,color:"#10b981"}}>{fmt(tablaFrancesa?cuotaFrancesaFija:valorCuota)}</div></div>
            </div>
            {!tablaFrancesa&&(<div style={{background:t.bg,borderRadius:10,overflow:"hidden",border:`1px solid ${t.border}`}}><div style={{padding:"10px 14px",background:`${t.accent}15`,fontSize:12,fontWeight:700,color:t.accent}}>📅 {cuotasN} cuota{cuotasN!==1?"s":""} {frecuencia.toLowerCase()}{cuotasN!==1?"s":""}</div><table style={{width:"100%",borderCollapse:"collapse"}}><thead><tr style={{background:t.bg}}>{["#","Fecha","Monto"].map(h=><th key={h} style={{padding:"8px 12px",textAlign:"center",fontSize:10,fontWeight:700,color:t.sub,textTransform:"uppercase"}}>{h}</th>)}</tr></thead><tbody>{cuotasDetalle.map(c=>(<tr key={c.num} style={{borderTop:`1px solid ${t.border}`}}><td style={{padding:"9px 12px",textAlign:"center",fontWeight:700,color:t.text}}>{c.num}</td><td style={{padding:"9px 12px",textAlign:"center",color:t.sub}}>{c.fecha}</td><td style={{padding:"9px 12px",textAlign:"center",fontWeight:800,color:"#10b981",fontSize:14}}>{fmt(c.valor)}</td></tr>))}</tbody></table></div>)}
            {tablaFrancesa&&cuotasFrancesas.length>0&&(<div><div style={{background:"#8b5cf610",border:"1px solid #8b5cf630",borderRadius:8,padding:"10px 14px",marginBottom:10,fontSize:11,color:"#8b5cf6",fontWeight:600}}>🏦 Vista interna — El PDF del cliente solo muestra el monto de cada cuota, sin el desglose.</div><div style={{background:t.bg,borderRadius:10,overflow:"hidden",border:`1px solid #8b5cf630`}}><div style={{padding:"10px 14px",background:"#8b5cf615",fontSize:12,fontWeight:700,color:"#8b5cf6"}}>🏦 Tabla francesa — desglose capital + interés</div><div style={{overflowX:"auto"}}><table style={{width:"100%",borderCollapse:"collapse"}}><thead><tr style={{background:t.bg}}>{["#","Fecha","Cuota","Capital","Interés","Saldo"].map(h=>(<th key={h} style={{padding:"7px 10px",textAlign:"center",fontSize:10,fontWeight:700,color:t.sub,textTransform:"uppercase",whiteSpace:"nowrap"}}>{h}</th>))}</tr></thead><tbody>{cuotasFrancesas.map(c=>(<tr key={c.num} style={{borderTop:`1px solid ${t.border}`}}><td style={{padding:"8px 10px",textAlign:"center",fontWeight:700,color:t.text,fontSize:12}}>{c.num}</td><td style={{padding:"8px 10px",textAlign:"center",color:t.sub,fontSize:11}}>{c.fecha}</td><td style={{padding:"8px 10px",textAlign:"center",fontWeight:800,color:"#8b5cf6",fontSize:12}}>{fmt(c.cuota)}</td><td style={{padding:"8px 10px",textAlign:"center",color:CELESTE,fontWeight:600,fontSize:12}}>{fmt(c.capital)}</td><td style={{padding:"8px 10px",textAlign:"center",color:"#f59e0b",fontWeight:600,fontSize:12}}>{fmt(c.intereses)}</td><td style={{padding:"8px 10px",textAlign:"center",color:t.sub,fontSize:11}}>{fmt(c.saldoRestante)}</td></tr>))}</tbody><tfoot><tr style={{borderTop:`2px solid ${t.border}`,background:t.bg}}><td colSpan={2} style={{padding:"8px 10px",fontWeight:700,color:t.text,fontSize:11}}>TOTALES</td><td style={{padding:"8px 10px",textAlign:"center",fontWeight:800,color:"#8b5cf6",fontSize:12}}>{fmt(cuotasFrancesas.reduce((s,c)=>s+c.cuota,0))}</td><td style={{padding:"8px 10px",textAlign:"center",fontWeight:800,color:CELESTE,fontSize:12}}>{fmt(montoN)}</td><td style={{padding:"8px 10px",textAlign:"center",fontWeight:800,color:"#f59e0b",fontSize:12}}>{fmt(cuotasFrancesas.reduce((s,c)=>s+c.intereses,0))}</td><td></td></tr></tfoot></table></div></div></div>)}
          </>)}
        </div>
      </div>
      {guardados.length>0&&(<div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"22px 24px",marginTop:20}}><div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16}}><div><h3 style={{margin:"0 0 3px",fontSize:16,fontWeight:800,color:t.text}}>💾 Presupuestos guardados</h3><p style={{margin:0,fontSize:12,color:t.sub}}>Tocá uno para cargarlo y generar el PDF al toque</p></div><span style={{background:`${t.accent}15`,color:t.accent,padding:"3px 10px",borderRadius:20,fontSize:12,fontWeight:700}}>{guardados.length} guardado{guardados.length!==1?"s":""}</span></div><div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(260px,1fr))",gap:10}}>{guardados.map(g=>{const gMontoN=+g.monto||0;const gTotal=gMontoN+(gMontoN*(+g.porcentaje/100));const gCuota=gTotal/(+g.cuotas||1);return(<div key={g.id} style={{background:t.bg,borderRadius:10,border:`1px solid ${t.border}`,padding:"14px 16px",display:"flex",flexDirection:"column",gap:10}}><div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}><div><div style={{fontWeight:700,color:t.text,fontSize:14,marginBottom:3}}>{g.nombre}</div><div style={{fontSize:10,color:t.sub,display:"flex",gap:6,alignItems:"center"}}><span>{g.tipo} · {g.fecha}</span>{g.tablaFrancesa&&<span style={{background:"#8b5cf615",color:"#8b5cf6",padding:"1px 6px",borderRadius:10,fontWeight:700}}>🏦 Francesa</span>}</div></div><button onClick={()=>{if(window.confirm(`¿Eliminar "${g.nombre}"?`)){const nuevos=guardados.filter(x=>x.id!==g.id);setGuardados(nuevos);localStorage.setItem("cc_presupuestos",JSON.stringify(nuevos));}}} style={{background:"none",border:"none",cursor:"pointer",color:t.sub,padding:2}}><Icon name="trash" size={13}/></button></div><div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:6}}>{[{label:"Monto",value:fmt(gMontoN),color:t.text},{label:"Interés",value:`${g.porcentaje}%`,color:t.accent},{label:"Cuota",value:fmt(gCuota),color:"#10b981"}].map(({label,value,color})=>(<div key={label} style={{background:t.card,borderRadius:6,padding:"6px 8px",textAlign:"center"}}><div style={{color:t.sub,fontSize:9,textTransform:"uppercase",marginBottom:2}}>{label}</div><div style={{fontWeight:800,color,fontSize:12}}>{value}</div></div>))}</div><div style={{fontSize:11,color:t.sub,textAlign:"center"}}>{g.cuotas} cuota{+g.cuotas!==1?"s":""} {g.frecuencia.toLowerCase()}{+g.cuotas!==1?"s":""} · Total: {fmt(gTotal)}</div><div style={{display:"flex",gap:8}}><button onClick={()=>{setMonto(g.monto);setPorcentaje(g.porcentaje);setCuotas(g.cuotas);setFrecuencia(g.frecuencia);setTipo(g.tipo);setTablaFrancesa(g.tablaFrancesa||false);}} style={{flex:1,background:`${t.accent}15`,color:t.accent,border:`1px solid ${t.accent}30`,borderRadius:8,padding:"8px",fontWeight:700,fontSize:12,cursor:"pointer"}}>📥 Cargar</button><button onClick={()=>{setMonto(g.monto);setPorcentaje(g.porcentaje);setCuotas(g.cuotas);setFrecuencia(g.frecuencia);setTipo(g.tipo);setTablaFrancesa(g.tablaFrancesa||false);setTimeout(()=>generarPDF(),150);}} style={{flex:1,background:"#ef4444",color:"#fff",border:"none",borderRadius:8,padding:"8px",fontWeight:700,fontSize:12,cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",gap:4}}><Icon name="pdf" size={12}/>PDF directo</button></div></div>);})}</div></div>)}
    </div>
  );
};
const Papelera=({setCreditos,setProductos,t})=>{
  const [items,setItems]=useState([]);
  const [loading,setLoading]=useState(true);

  const cargarPapelera=async()=>{
    setLoading(true);
    const {data}=await sb.from("papelera").select("*").order("created_at",{ascending:false});
    if(data){
      const hace24hs=new Date(Date.now()-24*60*60*1000);
      setItems(data.filter(i=>new Date(i.created_at)>hace24hs));
    }
    setLoading(false);
  };

  useEffect(()=>{cargarPapelera();},[]);

  const restaurar=async(item)=>{
    const d=item.datos;
    if(item.tipo==="credito"){
      const data={cliente_id:d.clienteId,cliente_nombre:d.clienteNombre,monto:d.monto,total_cobrar:d.totalCobrar,ganancia:d.ganancia,cuotas:d.cuotas,cuotas_pagadas:d.cuotasPagadas,valor_cuota:d.valorCuota,saldo_cobrado:d.saldoCobrado,saldo_pendiente:d.saldoPendiente,frecuencia:d.frecuencia,fecha_otorg:d.fechaOtorg,proximo_pago:d.proximoPago,estado:d.estado,comentarios:d.comentarios||"",historial:d.historial||[],detalle_cuotas:d.detalleCuotas||[],usuario_id:d.usuarioId||0};
      const {data:cr}=await sb.from("creditos").insert(data).select().single();
      if(cr)setCreditos(cs=>[...cs,creditoFromDB(cr)]);
    } else if(item.tipo==="producto"){
      const data={cliente_id:d.clienteId,cliente_nombre:d.clienteNombre,producto:d.producto,inversion:d.inversion,precio_financiado:d.precioFinanciado,ganancia:d.ganancia,cuotas:d.cuotas,cuotas_pagadas:d.cuotasPagadas,saldo_cobrado:d.saldoCobrado,valor_cuota:d.valorCuota,estado:d.estado,frecuencia:d.frecuencia,usuario_id:d.usuarioId||0};
      const {data:pr}=await sb.from("productos").insert(data).select().single();
      if(pr)setProductos(ps=>[...ps,productoFromDB(pr)]);
    }
    await sb.from("papelera").delete().eq("id",item.id);
    setItems(is=>is.filter(i=>i.id!==item.id));
    alert("Restaurado correctamente");
  };

  const eliminarDef=async(id)=>{
    if(window.confirm("Eliminar definitivamente?")){ await sb.from("papelera").delete().eq("id",id); setItems(is=>is.filter(i=>i.id!==id)); }
  };

  const tiempoRestante=(createdAt)=>{
    const diff=new Date(new Date(createdAt).getTime()+24*60*60*1000)-new Date();
    if(diff<=0)return"Expirado";
    const hs=Math.floor(diff/3600000);const min=Math.floor((diff%3600000)/60000);
    return`${hs}h ${min}m`;
  };

  return(
    <div>
      <div style={{marginBottom:22}}><h1 style={{fontSize:22,fontWeight:800,color:t.text,margin:"0 0 4px"}}>🗑 Papelera</h1><p style={{color:t.sub,margin:0,fontSize:13}}>Los elementos eliminados se guardan 24 horas.</p></div>
      {loading?<div style={{textAlign:"center",padding:"40px",color:t.sub}}>Cargando...</div>:items.length===0?(
        <div style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"60px",textAlign:"center"}}><div style={{fontSize:40,marginBottom:12}}>🗑</div><div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:6}}>La papelera está vacía</div><div style={{fontSize:13,color:t.sub}}>Los créditos y ventas que elimines aparecerán acá por 24 horas</div></div>
      ):(
        <div style={{display:"grid",gap:12}}>
          {items.map(item=>{
            const d=item.datos;const esC=item.tipo==="credito";
            return(
              <div key={item.id} style={{background:t.card,borderRadius:20,border:`1px solid ${t.border}`,padding:"18px 22px"}}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",flexWrap:"wrap",gap:12}}>
                  <div>
                    <div style={{display:"flex",gap:8,alignItems:"center",marginBottom:6}}>
                      <span style={{fontSize:15,fontWeight:700,color:t.text}}>{esC?d.clienteNombre:d.producto}</span>
                      <span style={{background:esC?"#dbeafe":"#d1fae5",color:esC?"#1e40af":"#065f46",padding:"2px 8px",borderRadius:20,fontSize:11,fontWeight:700}}>{esC?"Crédito":"Producto"}</span>
                    </div>
                    <div style={{fontSize:12,color:t.sub,display:"flex",gap:14,flexWrap:"wrap"}}>
                      {esC&&<><span>Capital: <strong>{fmt(d.monto)}</strong></span><span>Saldo: <strong style={{color:"#ef4444"}}>{fmt(d.saldoPendiente)}</strong></span></>}
                      {!esC&&<><span>Inversión: <strong>{fmt(d.inversion)}</strong></span></>}
                      <span>Eliminado por: <strong>{item.eliminado_por}</strong></span>
                    </div>
                  </div>
                  <div style={{display:"flex",gap:8,alignItems:"center"}}>
                    <span style={{fontSize:11,color:"#f59e0b",fontWeight:600,background:"#fef3c7",padding:"3px 8px",borderRadius:8}}>⏱ {tiempoRestante(item.created_at)}</span>
                    <button onClick={()=>restaurar(item)} style={{background:"#10b981",color:"#fff",border:"none",borderRadius:8,padding:"7px 14px",fontSize:12,fontWeight:700,cursor:"pointer"}}>↩ Restaurar</button>
                    <button onClick={()=>eliminarDef(item.id)} style={{background:"none",border:"1px solid #fca5a5",borderRadius:8,padding:"7px 10px",fontSize:12,cursor:"pointer",color:"#ef4444",display:"flex",alignItems:"center"}}><Icon name="trash" size={13}/></button>
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};

// ── APP ROOT ──────────────────────────────────────────────────────────────────
// ── APP ROOT ──────────────────────────────────────────────────────────────────
// ── TARJETA COBRO MÓVIL ───────────────────────────────────────────────────────
const TarjetaCobro=({c,colorBorde,clients,t,onCobrar,onNotas,onReprogramar,onAbrir})=>{
  const clienteInfo=clients.find(cl=>cl.id===c.clienteId);
  const diffLabel=c.diff===0?"HOY":c.diff===-1?"Ayer":c.diff>0?`En ${c.diff}d`:`Hace ${Math.abs(c.diff)}d`;
  const colDiff=c.diff===0?"#10b981":c.diff>0?CELESTE:"#ef4444";
  const nNotas=parseNotasOp(c.comentarios).length;
  return(
    <div style={{background:t.card,borderRadius:20,border:`2px solid ${colorBorde}`,padding:"14px 16px",marginBottom:10}}>
      <div style={{marginBottom:10,cursor:onAbrir?"pointer":"default"}} onClick={()=>onAbrir&&onAbrir(c)}>
        <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:4,flexWrap:"wrap"}}>
          <span style={{fontWeight:800,color:t.text,fontSize:15}}>{c.clienteNombre}</span>
          {c._tipo==="producto"
            ?<span style={{fontSize:10,background:"#8b5cf6",color:"#fff",borderRadius:20,padding:"2px 8px",fontWeight:700}}>🛒 {c._etiqueta}</span>
            :<span style={{fontSize:10,background:CELESTE,color:"#0B1F2E",borderRadius:20,padding:"2px 8px",fontWeight:700}}>💳 Crédito</span>}
        </div>
        <div style={{display:"flex",gap:10,alignItems:"center",flexWrap:"wrap"}}>
          <span style={{fontSize:13,fontWeight:900,color:t.text}}>{fmt(c.proxCuota?.valorCuotaEditado||c.valorCuota)}</span>
          <span style={{fontSize:12,fontWeight:700,color:colDiff,background:`${colDiff}15`,padding:"2px 8px",borderRadius:20}}>{diffLabel}</span>
          <span style={{fontSize:11,color:t.sub}}>{c.cuotasPagadas}/{c.cuotas} cuotas</span>
        </div>
        <ChipCobroAjustado cuota={c.proxCuota} valorBase={c.valorCuota} t={t}/>
        {/* Última nota visible en la tarjeta */}
        {nNotas>0&&(()=>{const ult=parseNotasOp(c.comentarios)[0];return(
          <div style={{marginTop:8,background:"#f59e0b12",borderLeft:"3px solid #f59e0b",borderRadius:6,padding:"7px 10px"}}>
            <div style={{fontSize:12,color:t.text,lineHeight:1.3}}>📝 {ult.texto}</div>
            {ult.fecha&&<div style={{fontSize:9,color:t.sub,marginTop:2}}>{ult.fecha}{nNotas>1?` · +${nNotas-1} más`:""}</div>}
          </div>
        );})()}
      </div>
      <div style={{display:"flex",gap:8}}>
        <button onClick={()=>onCobrar(c)}
          style={{flex:1,background:"#10b981",color:"#fff",border:"none",borderRadius:10,padding:"12px",fontWeight:800,fontSize:14,cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",gap:6}}>
          ✓ Cobrado
        </button>
        <button onClick={()=>onReprogramar&&onReprogramar(c)} title="Modificar fecha / monto"
          style={{background:(c.proxCuota?.reprogramada||c.proxCuota?.notaCobro)?CELESTE:t.bg,color:(c.proxCuota?.reprogramada||c.proxCuota?.notaCobro)?"#fff":t.sub,border:`1px solid ${(c.proxCuota?.reprogramada||c.proxCuota?.notaCobro)?CELESTE:t.border}`,borderRadius:10,padding:"12px 14px",fontWeight:700,fontSize:14,cursor:"pointer"}}>
          📅
        </button>
        <button onClick={()=>onNotas(c)}
          style={{background:nNotas>0?"#f59e0b":t.bg,color:nNotas>0?"#fff":t.sub,border:`1px solid ${nNotas>0?"#f59e0b":t.border}`,borderRadius:10,padding:"12px 14px",fontWeight:700,fontSize:14,cursor:"pointer",display:"flex",alignItems:"center",gap:5}}>
          📝{nNotas>0&&<span style={{background:"#fff",color:"#f59e0b",borderRadius:20,padding:"0 5px",fontSize:10,fontWeight:800}}>{nNotas}</span>}
        </button>
        {clienteInfo?.tel&&(
          <a href={`https://wa.me/54${clienteInfo.tel.replace(/\D/g,"")}?text=${encodeURIComponent(`Hola ${clienteInfo.nombre}, te escribo por el pago de hoy.`)}`}
            target="_blank" rel="noopener noreferrer"
            style={{background:"#25D366",color:"#fff",borderRadius:10,padding:"12px 16px",fontWeight:700,fontSize:14,textDecoration:"none",display:"flex",alignItems:"center",gap:5}}>
            <Icon name="whatsapp" size={18}/>
          </a>
        )}
      </div>
    </div>
  );
};

function AppPrincipal(){
  const [dark,setDark]=useState(()=>{try{return localStorage.getItem("cc_dark")!=="0";}catch{return true;}});
  const [paletaId,setPaletaId]=useState(()=>{try{return localStorage.getItem("cc_paleta")||"celeste";}catch{return "celeste";}});
  const [acento,setAcento]=useState(()=>{try{return localStorage.getItem("cc_acento")||"";}catch{return "";}});
  const [colorModal,setColorModal]=useState(false);
  const [restablecerItem,setRestablecerItem]=useState(null);
  useEffect(()=>{try{localStorage.setItem("cc_dark",dark?"1":"0");localStorage.setItem("cc_paleta",paletaId);localStorage.setItem("cc_acento",acento||"");}catch(e){}},[dark,paletaId,acento]);
  const [screen,setScreen]=useState("dashboard");
  const [fabOpen,setFabOpen]=useState(false);
  const [fabModo,setFabModo]=useState("menu");
  const [abrirNuevo,setAbrirNuevo]=useState(null);
  const [fichaId,setFichaId]=useState(null);
  const [fabModal,setFabModal]=useState(null);
  const [busqCobros,setBusqCobros]=useState("");
  const [cobroAbierto,setCobroAbierto]=useState(null);
  const [derivarId,setDerivarId]=useState(null);
  const [abrirRefi,setAbrirRefi]=useState(null);
  const [filtroCobros,setFiltroCobros]=useState("todos"); // todos|vencidos|hoy|proximos
  const [modifCobroMob,setModifCobroMob]=useState(null);
  const [notasCobro,setNotasCobro]=useState(null); // ítem cuyas notas se están viendo en Cobros del día
  const [mostrarBienvenida,setMostrarBienvenida]=useState(false);
  const [allClients,setAllClients]=useState([]);
  const [allCreditos,setAllCreditos]=useState([]);
  const [allProductos,setAllProductos]=useState([]);
  const [allVentasContado,setAllVentasContado]=useState([]);
  const [sideOpen,setSideOpen]=useState(true);
  const [loggedIn,setLoggedIn]=useState(false);
  const [usuarioActual,setUsuarioActual]=useState(null);
  const [loginForm,setLoginForm]=useState({user:"",pass:""});
  const [loginErr,setLoginErr]=useState("");
  const [showRecuperar,setShowRecuperar]=useState(false);
  const [loadingData,setLoadingData]=useState(false);
  const [offline,setOffline]=useState(!navigator.onLine);
  const [colaPendiente,setColaPendiente]=useState(0);
  const [sincronizando,setSincronizando]=useState(false);
  const [mostrarBannerSync,setMostrarBannerSync]=useState(false);
  const [solNuevas,setSolNuevas]=useState(0);
  const [prefillCliente,setPrefillCliente]=useState(null);
  // Detección automática de celular + toggle manual
  const [mobile,setMobile]=useState(()=>{
    if(typeof window==="undefined")return false;
    const esCelular=/Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent);
    return esCelular||window.innerWidth<768;
  });
  const t=armarTema(dark,paletaId,acento);

  // Mostrar bienvenida al loguearse en móvil
  useEffect(()=>{
    if(loggedIn&&mobile&&usuarioActual){
      setMostrarBienvenida(true);
      const timer=setTimeout(()=>setMostrarBienvenida(false),3600);
      return()=>clearTimeout(timer);
    }
  },[loggedIn,mobile,usuarioActual]);

  // Contador de solicitudes nuevas de la página web (solo admin)
  useEffect(()=>{
    const esAdm=usuarioActual?.rol==="admin"||usuarioActual?.user==="andres";
    if(!loggedIn||!esAdm)return;
    let vivo=true;
    const contar=async()=>{
      if(!navigator.onLine)return;
      try{
        const {count}=await sb.from("solicitudes").select("id",{count:"exact",head:true}).or("estado.eq.Nueva,estado.is.null");
        if(vivo&&typeof count==="number")setSolNuevas(count);
      }catch(e){}
    };
    contar();
    const iv=setInterval(contar,120000);
    return()=>{vivo=false;clearInterval(iv);};
  },[loggedIn,usuarioActual]);

  // Registrar Service Worker
  useEffect(()=>{
    if("serviceWorker" in navigator){
      navigator.serviceWorker.register("/sw.js").catch(()=>{});
    }
  },[]);

  // Detectar online/offline
  useEffect(()=>{
    const goOffline=()=>{setOffline(true);};
    const goOnline=async()=>{
      setOffline(false);
      // Al volver online, sincronizar cola automáticamente
      if(loggedIn){
        setSincronizando(true);
        setMostrarBannerSync(true);
        try{
          const {sincronizados,errores}=await sincronizarCola(sb);
          if(sincronizados>0){
            // Recargar datos frescos de Supabase
            await cargarDatos(usuarioActual);
          }
          setColaPendiente(0);
        }catch(e){}
        setSincronizando(false);
        setTimeout(()=>setMostrarBannerSync(false),3000);
      }
    };
    window.addEventListener("offline",goOffline);
    window.addEventListener("online",goOnline);
    return()=>{window.removeEventListener("offline",goOffline);window.removeEventListener("online",goOnline);};
  // eslint-disable-next-line react-hooks/exhaustive-deps
  },[loggedIn,usuarioActual]);

  const esAdmin=usuarioActual?.rol==="admin"||usuarioActual?.user==="andres";
  const soloVer=usuarioActual?.rol==="administrador"; // Solo puede ver, no editar
  // Todos ven solo sus propios datos — admin NO ve todo automáticamente
  const uid=usuarioActual?.id||0;
  const clients=allClients.filter(c=>c.usuarioId===uid);
  const creditos=allCreditos.filter(c=>c.usuarioId===uid);
  const productos=allProductos.filter(p=>p.usuarioId===uid);
  const ventasContado=allVentasContado.filter(v=>v.usuario_id===uid);
  const setClients=(fn)=>setAllClients(fn);
  const setCreditos=async(fn)=>{
    setAllCreditos(prev=>{
      const nuevo=typeof fn==="function"?fn(prev):fn;
      // Guardar en local siempre
      const uid2=usuarioActual?.id||0;
      const soloMios=nuevo.filter(c=>c.usuarioId===uid2);
      saveToLocal("creditos",soloMios.map(c=>({id:c.id,cliente_id:c.clienteId,cliente_nombre:c.clienteNombre,monto:c.monto,total_cobrar:c.totalCobrar,ganancia:c.ganancia,cuotas:c.cuotas,cuotas_pagadas:c.cuotasPagadas,valor_cuota:c.valorCuota,saldo_cobrado:c.saldoCobrado,saldo_pendiente:c.saldoPendiente,frecuencia:c.frecuencia,fecha_otorg:c.fechaOtorg,proximo_pago:c.proximoPago,estado:c.estado,comentarios:c.comentarios,historial:c.historial,detalle_cuotas:c.detalleCuotas,usuario_id:c.usuarioId}))).catch(()=>{});
      return nuevo;
    });
  };
  const setProductos=async(fn)=>{
    setAllProductos(prev=>{
      const nuevo=typeof fn==="function"?fn(prev):fn;
      const uid2=usuarioActual?.id||0;
      const soloMios=nuevo.filter(p=>p.usuarioId===uid2);
      saveToLocal("productos",soloMios.map(p=>({id:p.id,cliente_id:p.clienteId,cliente_nombre:p.clienteNombre,producto:p.producto,inversion:p.inversion,precio_financiado:p.precioFinanciado,ganancia:p.ganancia,cuotas:p.cuotas,cuotas_pagadas:p.cuotasPagadas,saldo_cobrado:p.saldoCobrado,saldo_pendiente:p.saldoPendiente,valor_cuota:p.valorCuota,estado:p.estado,frecuencia:p.frecuencia,usuario_id:p.usuarioId,detalle_cuotas:p.detalleCuotas,fecha_otorg:p.fechaOtorg,proximo_pago:p.proximoPago}))).catch(()=>{});
      return nuevo;
    });
  };
  const setVentasContado=(fn)=>setAllVentasContado(fn);

  const cargarDatos=async(usuario)=>{
    setLoadingData(true);
    if(navigator.onLine){
      // Online: cargar de Supabase y guardar en local
      try{
        const [{data:cls},{data:crs},{data:prds},{data:vcs}]=await Promise.all([
          sb.from("clientes").select("*").order("id"),
          sb.from("creditos").select("*").order("id"),
          sb.from("productos").select("*").order("id"),
          sb.from("ventas_contado").select("*").order("id"),
        ]);
        if(cls){setAllClients(cls.map(clientFromDB));await saveToLocal("clientes",cls);}
        if(crs){setAllCreditos(crs.map(creditoFromDB));await saveToLocal("creditos",crs);}
        if(prds){setAllProductos(prds.map(productoFromDB));await saveToLocal("productos",prds);}
        if(vcs){setAllVentasContado(vcs);await saveToLocal("ventas_contado",vcs);}
      }catch(e){
        // Si falla, cargar de local
        await cargarDatosLocal();
      }
    } else {
      // Offline: cargar de IndexedDB
      await cargarDatosLocal();
    }
    setLoadingData(false);
  };

  const cargarDatosLocal=async()=>{
    try{
      await initDB();
      const [cls,crs,prds,vcs]=await Promise.all([
        getFromLocal("clientes"),
        getFromLocal("creditos"),
        getFromLocal("productos"),
        getFromLocal("ventas_contado"),
      ]);
      if(cls.length)setAllClients(cls.map(clientFromDB));
      if(crs.length)setAllCreditos(crs.map(creditoFromDB));
      if(prds.length)setAllProductos(prds.map(productoFromDB));
      if(vcs.length)setAllVentasContado(vcs);
    }catch(e){console.error("Error cargando datos locales",e);}
  };

  const doLogin=async()=>{
    if(!loginForm.user||!loginForm.pass){setLoginErr("Completá usuario y contraseña");return;}
    if(loginForm.user==="andres"&&loginForm.pass==="Laliga2215"){
      const u={id:0,nombre:"Andres",user:"andres",rol:"admin"};
      setUsuarioActual(u);setLoggedIn(true);setLoginErr("");
      cargarDatos(u);return;
    }
    const {data}=await sb.from("usuarios").select("*").eq("user_name",loginForm.user).eq("password",loginForm.pass).eq("activo",true).single();
    if(data){
      const u=usuarioFromDB(data);
      setUsuarioActual(u);setLoggedIn(true);setLoginErr("");
      cargarDatos(u);
    } else setLoginErr("Usuario o contraseña incorrectos");
  };

  if(!loggedIn)return(
    <div style={{minHeight:"100vh",background:t.bg,display:"flex",alignItems:"center",justifyContent:"center",fontFamily:"'Manrope',system-ui,sans-serif"}}>
      <div style={{background:t.card,borderRadius:20,padding:"40px 44px",width:360,boxShadow:"0 32px 80px rgba(0,0,0,0.3)",border:`1px solid ${t.border}`}}>
        <div style={{textAlign:"center",marginBottom:32}}><div style={{display:"flex",justifyContent:"center",marginBottom:10}}><LogoCC size={64} a={t.accent} b={t.text} c={t.bg} d="#E3B65B"/></div><div style={{fontSize:30,fontWeight:900,color:t.accent,letterSpacing:"-2px",marginBottom:4}}>Control<span style={{color:t.text}}>Credit</span></div><div style={{fontSize:13,color:t.sub}}>Sistema de Gestión Financiera</div></div>
        <div style={{marginBottom:14}}><label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:4,textTransform:"uppercase"}}>Usuario</label><input value={loginForm.user} onChange={e=>setLoginForm(f=>({...f,user:e.target.value}))} placeholder="Tu usuario" style={{width:"100%",padding:"10px 14px",borderRadius:10,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}} onKeyDown={e=>e.key==="Enter"&&doLogin()}/></div>
        <div style={{marginBottom:20}}><label style={{display:"block",fontSize:11,fontWeight:700,color:t.sub,marginBottom:4,textTransform:"uppercase"}}>Contraseña</label><input type="password" value={loginForm.pass} onChange={e=>setLoginForm(f=>({...f,pass:e.target.value}))} placeholder="Tu contraseña" style={{width:"100%",padding:"10px 14px",borderRadius:10,border:`1px solid ${t.inputBorder}`,background:t.input,color:t.text,fontSize:14,outline:"none",boxSizing:"border-box"}} onKeyDown={e=>e.key==="Enter"&&doLogin()}/></div>
        {loginErr&&<div style={{color:"#ef4444",fontSize:12,marginBottom:12,textAlign:"center"}}>{loginErr}</div>}
        <button onClick={doLogin} style={{width:"100%",padding:"12px",borderRadius:10,border:"none",background:t.accent,color:t.onAccent,fontWeight:700,fontSize:15,cursor:"pointer"}}>Ingresar</button>
        <button onClick={()=>setShowRecuperar(true)} style={{width:"100%",background:"none",border:"none",color:t.sub,fontSize:12,cursor:"pointer",marginTop:14,textDecoration:"underline"}}>¿Olvidaste tu usuario o contraseña?</button>

        {/* Modal recuperar cuenta */}
        {showRecuperar&&(
          <div onClick={()=>setShowRecuperar(false)} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.6)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1000,padding:16}}>
            <div onClick={e=>e.stopPropagation()} style={{background:t.card,borderRadius:16,padding:"28px 30px",width:"94%",maxWidth:400,border:`1px solid ${t.border}`,boxShadow:"0 24px 64px rgba(0,0,0,0.4)"}}>
              <div style={{textAlign:"center",marginBottom:16}}>
                <div style={{fontSize:40,marginBottom:8}}>🔑</div>
                <h3 style={{margin:"0 0 6px",fontSize:18,fontWeight:800,color:t.text}}>Recuperar acceso</h3>
                <p style={{margin:0,fontSize:13,color:t.sub,lineHeight:1.5}}>Si olvidaste tu usuario o contraseña, escribinos y te ayudamos a recuperar tu cuenta.</p>
              </div>
              <a href="https://wa.me/5491100000000?text=Hola,%20olvid%C3%A9%20mi%20usuario%20o%20contrase%C3%B1a%20de%20ControlCredit%20y%20necesito%20recuperar%20mi%20cuenta."
                target="_blank" rel="noopener noreferrer"
                style={{display:"flex",alignItems:"center",justifyContent:"center",gap:8,width:"100%",padding:"13px",borderRadius:10,background:"#25D366",color:"#fff",fontWeight:700,fontSize:15,textDecoration:"none",boxSizing:"border-box",marginBottom:10}}>
                <Icon name="whatsapp" size={18}/>Escribir por WhatsApp
              </a>
              <a href="mailto:soporte@controlcredit.com?subject=Recuperar%20cuenta%20ControlCredit&body=Hola,%20olvid%C3%A9%20mi%20acceso%20y%20necesito%20recuperar%20mi%20cuenta."
                style={{display:"flex",alignItems:"center",justifyContent:"center",gap:8,width:"100%",padding:"13px",borderRadius:10,background:"transparent",color:t.accent,fontWeight:700,fontSize:14,textDecoration:"none",boxSizing:"border-box",border:`1px solid ${t.accent}`,marginBottom:14}}>
                ✉️ Enviar un email
              </a>
              <div style={{background:t.bg,borderRadius:10,padding:"12px 14px",fontSize:12,color:t.sub,lineHeight:1.5,marginBottom:14}}>
                💡 <strong style={{color:t.text}}>Consejo:</strong> Anotá tu usuario y contraseña en un lugar seguro para no volver a olvidarlos.
              </div>
              <button onClick={()=>setShowRecuperar(false)} style={{width:"100%",background:"none",border:`1px solid ${t.border}`,color:t.sub,borderRadius:10,padding:"10px",fontSize:13,fontWeight:600,cursor:"pointer"}}>Cerrar</button>
            </div>
          </div>
        )}
      </div>
    </div>
  );

  // ── BIENVENIDA MÓVIL — tiene prioridad sobre la pantalla de carga ──
  if(mobile&&mostrarBienvenida){
    const hora=new Date().getHours();
    const saludo=hora<12?"Buen día":hora<19?"Buenas tardes":"Buenas noches";
    return <BovedaBienvenida nombre={usuarioActual?.nombre||usuarioActual?.user} saludo={saludo} onSkip={()=>setMostrarBienvenida(false)}/>;
  }

  if(loadingData)return(
    <div style={{minHeight:"100vh",background:t.bg,display:"flex",alignItems:"center",justifyContent:"center"}}>
      <div style={{textAlign:"center",color:t.sub}}><div style={{fontSize:36,marginBottom:12}}>⏳</div><div style={{fontSize:15,fontWeight:700,color:t.text}}>Cargando datos...</div></div>
    </div>
  );

  // ── VERIFICACIÓN DE SUSCRIPCIÓN ──
  const esAndres=usuarioActual?.user==="andres";
  const suscripcionVencida=(()=>{
    if(esAndres)return false; // el admin dueño nunca se bloquea
    if(!usuarioActual?.fechaVencimiento)return false;
    return new Date(usuarioActual.fechaVencimiento)<new Date();
  })();
  const diasRestantes=(()=>{
    if(!usuarioActual?.fechaVencimiento)return null;
    const diff=new Date(usuarioActual.fechaVencimiento)-new Date();
    return Math.ceil(diff/(1000*60*60*24));
  })();

  if(suscripcionVencida){
    return(
      <div style={{minHeight:"100vh",background:t.bg,display:"flex",alignItems:"center",justifyContent:"center",fontFamily:"'Manrope','Segoe UI',system-ui,sans-serif",padding:20}}>
        <div style={{background:t.card,borderRadius:20,padding:"40px 36px",maxWidth:420,width:"100%",boxShadow:"0 24px 64px rgba(0,0,0,0.3)",border:`1px solid ${t.border}`,textAlign:"center"}}>
          <div style={{fontSize:52,marginBottom:16}}>🔒</div>
          <h1 style={{fontSize:22,fontWeight:900,color:t.text,margin:"0 0 8px"}}>Tu suscripción venció</h1>
          <p style={{fontSize:14,color:t.sub,margin:"0 0 24px",lineHeight:1.5}}>
            Hola {usuarioActual?.nombre}, tu período de acceso a ControlCredit finalizó. Renová tu suscripción para seguir usando la app con todos tus datos.
          </p>
          <div style={{background:`${t.accent}12`,border:`1px solid ${t.accent}30`,borderRadius:12,padding:"16px",marginBottom:20}}>
            <div style={{fontSize:11,color:t.sub,fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Plan Pro</div>
            <div style={{fontSize:28,fontWeight:900,color:t.text}}>$X.XXX<span style={{fontSize:14,color:t.sub,fontWeight:600}}>/mes</span></div>
            <div style={{fontSize:12,color:t.sub,marginTop:4}}>Acceso completo · Todos tus datos guardados</div>
          </div>
          <button onClick={()=>alert("Acá irá el link de pago de Mercado Pago")}
            style={{width:"100%",padding:"14px",borderRadius:12,border:"none",background:t.accent,color:t.onAccent,fontWeight:800,fontSize:16,cursor:"pointer",marginBottom:12}}>
            💳 Renovar suscripción
          </button>
          <p style={{fontSize:12,color:t.sub,margin:"0 0 16px"}}>
            Tus datos están guardados y seguros. Al renovar, todo vuelve exactamente como estaba.
          </p>
          <button onClick={()=>{setLoggedIn(false);setUsuarioActual(null);}}
            style={{background:"none",border:"none",color:t.sub,fontSize:13,cursor:"pointer",textDecoration:"underline"}}>
            Cerrar sesión
          </button>
        </div>
      </div>
    );
  }

  const nPTnav=clients.filter(c=>c.porTrabajar).length;
  const NAV=[
    {id:"dashboard",label:"Dashboard",icon:"dashboard"},
    {id:"clientes",label:"Clientes",icon:"users"},
    {id:"creditos",label:"Créditos",icon:"creditos"},
    {id:"productos",label:"Productos",icon:"productos"},
    {id:"cartera",label:"Cartera",icon:"cartera"},
    {id:"historial",label:"Historial",icon:"calendar"},
    {id:"seguimiento",label:"Seguimiento",icon:"alert"},
    ...(esAdmin?[{id:"solicitudes",label:solNuevas>0?`Solicitudes (${solNuevas})`:"Solicitudes",icon:"users"}]:[]),
    {id:"notas",label:"Notas",icon:"edit"},
    {id:"perfiles",label:"Calificación",icon:"users"},
    {id:"alertas",label:"Alertas",icon:"alert"},
    {id:"presupuesto",label:"Presupuesto",icon:"coin"},
    {id:"portrabajar",label:nPTnav>0?`Por trabajar (${nPTnav})`:"Por trabajar",icon:"alert"},
    ...(esAdmin?[{id:"usuarios",label:"Usuarios",icon:"users"}]:[]),
    {id:"papelera",label:"Papelera",icon:"trash"},
  ];
  const alertCount=creditos.filter(c=>c.estado==="Moroso"||c.estado==="Atrasado").length;

  // ── MODO MÓVIL ────────────────────────────────────────────────────────────────
    // ── PANTALLA COBROS DEL DÍA ──
    const hoyMob=new Date();hoyMob.setHours(0,0,0,0);
    const fuentePagosMob=[
      ...creditos.filter(c=>c.estado!=="Finalizado").map(c=>({...c,_tipo:"credito"})),
      ...productos.filter(p=>p.estado!=="Finalizado").map(p=>({...p,monto:p.inversion,totalCobrar:p.precioFinanciado,historial:[],_tipo:"producto",_etiqueta:p.producto})),
    ];
    const idsPT=new Set(clients.filter(c=>c.porTrabajar).map(c=>c.id));
    const armarCobro=(c)=>{
      const det=c.detalleCuotas||[];
      const pendientes=det.filter(d=>d.estado==="Pendiente"||d.estado==="Parcial").sort((a,b)=>new Date(a.fechaVenc)-new Date(b.fechaVenc));
      if(!pendientes.length)return null;
      const prox=pendientes[0];
      const proxFecha=prox.fechaVenc?new Date(prox.fechaVenc):null;
      if(proxFecha)proxFecha.setHours(0,0,0,0);
      const diff=proxFecha?Math.round((proxFecha-hoyMob)/(1000*60*60*24)):null;
      if(diff===null)return null;
      const cat=diff<-15?"moroso":diff<0?"vencido":"aldia";
      return{...c,proxCuota:prox,diff,cat,pendientesCount:pendientes.length};
    };
    const todosCobros=fuentePagosMob.map(armarCobro).filter(Boolean).sort((a,b)=>a.diff-b.diff);
    const cobrosDia=todosCobros.filter(c=>c.diff<=3&&!idsPT.has(c.clienteId));
    const cobrosPT=todosCobros.filter(c=>idsPT.has(c.clienteId));
    const nPT=idsPT.size;
    const vencidasDe=(c)=>{let n=0,m=0;(c.detalleCuotas||[]).forEach(d=>{if(d.estado==="Pagada")return;const f=parseFechaFlex(d.fechaVenc);if(f&&f<hoyMob){n++;m+=Math.max(0,(d.valorCuotaEditado||c.valorCuota||0)-(d.montoPagado||0));}});return{n,m};};
    const deudaPT=cobrosPT.reduce((a,c)=>a+vencidasDe(c).m,0);
    const guardarPT=async(id,valor)=>{
      if(!navigator.onLine){alert("Necesitás conexión a internet para hacer esto.");return false;}
      const {error}=await sb.from("clientes").update({por_trabajar:valor}).eq("id",id);
      if(error){alert("No se pudo guardar. Falta crear la columna en Supabase.\n\nCorré esta línea en el SQL Editor:\n\nalter table clientes add column if not exists por_trabajar jsonb;");return false;}
      setClients(cs=>cs.map(c=>c.id===id?{...c,porTrabajar:valor}:c));
      return true;
    };

    const cobrosHoy=cobrosDia.filter(c=>c.diff===0);
    const cobrosVencidos=cobrosDia.filter(c=>c.diff<0);
    const cobrosMañana=cobrosDia.filter(c=>c.diff>0&&c.diff<=3);
    const totalHoy=cobrosHoy.reduce((s,c)=>s+(c.proxCuota?.valorCuotaEditado||c.valorCuota||0),0);

    const marcarCobradoMob=async(c)=>{
      if(!window.confirm(`¿Marcar cuota de ${fmt(c.proxCuota?.valorCuotaEditado||c.valorCuota)} como pagada?`))return;
      const det=[...(c.detalleCuotas||[])];
      let idx=det.indexOf(c.proxCuota);
      if(idx===-1)idx=det.findIndex(d=>d.estado==="Pendiente"||d.estado==="Parcial");
      if(idx===-1)return;
      const vc=det[idx].valorCuotaEditado||c.valorCuota;
      det[idx]={...det[idx],montoPagado:vc,estado:"Pagada",fechaPago:new Date().toLocaleDateString("es-AR")};
      const totalCobrado=det.reduce((s,d)=>s+d.montoPagado,0);
      const nuevoTotal=det.reduce((s,d)=>s+(d.valorCuotaEditado||c.valorCuota),0);
      const pendiente=det.reduce((sp,dp)=>sp+Math.max(0,(dp.valorCuotaEditado||c.valorCuota)-dp.montoPagado),0);
      const pagadas=det.filter(d=>d.estado==="Pagada").length;
      const proxPend=det.find(d=>d.estado!=="Pagada");
      const nuevoEstado=pendiente<=0?"Finalizado":"Al día";
      const tabla=c._tipo==="producto"?"productos":"creditos";
      const updateData={cuotas_pagadas:pagadas,saldo_cobrado:totalCobrado,saldo_pendiente:pendiente,proximo_pago:proxPend?.fechaVenc||"",estado:nuevoEstado,detalle_cuotas:det};
      if(c._tipo!=="producto")updateData.historial=[...(c.historial||[]),{tipo:"pago_completo",cuota:idx+1,monto:vc,fecha:new Date().toLocaleDateString("es-AR")}];

      if(navigator.onLine){
        await sb.from(tabla).update(updateData).eq("id",c.id);
      } else {
        // Offline: guardar en cola para sincronizar después
        await agregarACola({tipo:`update_${tabla.slice(0,-1)}`,id_registro:c.id,datos:updateData});
        setColaPendiente(p=>p+1);
      }

      if(c._tipo==="producto")setProductos(ps=>ps.map(x=>x.id===c.id?{...x,cuotasPagadas:pagadas,saldoCobrado:totalCobrado,saldoPendiente:pendiente,proximoPago:proxPend?.fechaVenc||"",estado:nuevoEstado,detalleCuotas:det}:x));
      else setCreditos(cs=>cs.map(x=>x.id===c.id?{...x,cuotasPagadas:pagadas,saldoCobrado:totalCobrado,saldoPendiente:pendiente,proximoPago:proxPend?.fechaVenc||"",estado:nuevoEstado,detalleCuotas:det}:x));
    };

    const restablecerCobro=async(x)=>{
      const o=x.o;
      const det=[...(o.detalleCuotas||[])];
      det[x.idx]={...det[x.idx],montoPagado:0,estado:"Pendiente",fechaPago:null};
      const totalCobrado=det.reduce((a,d)=>a+(d.montoPagado||0),0);
      const pendiente=det.reduce((sp,dp)=>sp+Math.max(0,(dp.valorCuotaEditado||o.valorCuota)-(dp.montoPagado||0)),0);
      const pagadas=det.filter(d=>d.estado==="Pagada").length;
      const proxPend=det.find(d=>d.estado!=="Pagada");
      const nuevoEstado=o.estado==="Finalizado"?"Al día":o.estado;
      const hoyTxt=new Date().toLocaleDateString("es-AR");
      let hist=o.historial||[];
      if(x._tipo!=="producto"){
        const k=[...hist].map((h,i)=>({h,i})).reverse().find(({h})=>(h.tipo==="pago_completo"||h.tipo==="pago_cuota")&&h.cuota===x.idx+1&&h.fecha===hoyTxt);
        if(k)hist=hist.filter((_,i)=>i!==k.i);
      }
      const tabla=x._tipo==="producto"?"productos":"creditos";
      const updateData={cuotas_pagadas:pagadas,saldo_cobrado:totalCobrado,saldo_pendiente:pendiente,proximo_pago:proxPend?.fechaVenc||"",estado:nuevoEstado,detalle_cuotas:det};
      if(x._tipo!=="producto")updateData.historial=hist;
      if(navigator.onLine){await sb.from(tabla).update(updateData).eq("id",o.id);}
      else{await agregarACola({tipo:`update_${tabla.slice(0,-1)}`,id_registro:o.id,datos:updateData});setColaPendiente(p=>p+1);}
      const patch={cuotasPagadas:pagadas,saldoCobrado:totalCobrado,saldoPendiente:pendiente,proximoPago:proxPend?.fechaVenc||"",estado:nuevoEstado,detalleCuotas:det};
      if(x._tipo==="producto")setProductos(ps=>ps.map(p=>p.id===o.id?{...p,...patch}:p));
      else setCreditos(cs=>cs.map(c=>c.id===o.id?{...c,...patch,historial:hist}:c));
      setRestablecerItem(null);
    };

  if(mobile){

    return(
      <div style={{display:"flex",flexDirection:"column",minHeight:"100vh",fontFamily:"'Manrope','Segoe UI',system-ui,sans-serif",background:t.bg,color:t.text}}>

        {/* Header móvil */}
        <header style={{background:t.sidebar,padding:"12px 16px",display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:100,boxShadow:"0 2px 12px rgba(0,0,0,0.3)"}}>
          <div style={{display:"flex",alignItems:"center",gap:8}}>
            <LogoCC size={30} a={t.accent} b="#FFFFFF" c={t.sidebar} d="#E3B65B"/>
            <span style={{fontSize:14,fontWeight:900,color:"#fff"}}>Control<span style={{color:t.accent}}>Credit</span></span>
          </div>
          <div style={{display:"flex",alignItems:"center",gap:8}}>
            {alertCount>0&&<div style={{background:"#ef4444",color:"#fff",borderRadius:20,padding:"2px 8px",fontSize:11,fontWeight:700}}>{alertCount}</div>}
            <button onClick={()=>setMobile(false)} style={{background:"none",border:"1px solid #ffffff20",borderRadius:6,padding:"4px 8px",cursor:"pointer",color:"#94a3b8",fontSize:10,fontWeight:600}}>🖥 PC</button>
            <button onClick={()=>setDark(d=>!d)} style={{background:"none",border:"none",cursor:"pointer",color:"#94a3b8",padding:4}}><Icon name={dark?"sun":"moon"} size={16}/></button>
            <div style={{width:28,height:28,borderRadius:"50%",background:t.accent,display:"flex",alignItems:"center",justifyContent:"center",color:t.onAccent,fontWeight:700,fontSize:12}}>{(usuarioActual?.nombre||"A")[0].toUpperCase()}</div>
          </div>
        </header>

        {/* Banner offline / sincronizando */}
        {(offline||mostrarBannerSync)&&(
          <div style={{background:offline?"#ef4444":sincronizando?"#f59e0b":"#10b981",color:"#fff",padding:"8px 16px",fontSize:12,fontWeight:700,textAlign:"center",display:"flex",alignItems:"center",justifyContent:"center",gap:8}}>
            {offline&&<>📵 Sin internet — los cambios se guardan y sincronizan al volver</>}
            {!offline&&sincronizando&&<>⏳ Sincronizando cambios offline...</>}
            {!offline&&!sincronizando&&mostrarBannerSync&&<>✅ Todo sincronizado con la nube</>}
          </div>
        )}
        {colaPendiente>0&&!offline&&(
          <div style={{background:"#f59e0b",color:"#fff",padding:"6px 16px",fontSize:11,fontWeight:600,textAlign:"center"}}>
            {colaPendiente} cambio{colaPendiente!==1?"s":""} pendiente{colaPendiente!==1?"s":""} de sincronizar
          </div>
        )}

        {/* Contenido móvil */}
        <main style={{flex:1,padding:"14px 14px 110px",overflowY:"auto"}}>

          {/* ── PANTALLA COBROS DEL DÍA ── */}
          {screen==="cobros"&&(()=>{
            const totalVencidosMonto=cobrosVencidos.reduce((s,c)=>s+(c.proxCuota?.valorCuotaEditado||c.valorCuota||0),0);
            const totalProximosMonto=cobrosMañana.reduce((s,c)=>s+(c.proxCuota?.valorCuotaEditado||c.valorCuota||0),0);
            const totalTodos=cobrosDia.length;
            const pieData=[
              {name:"Vencidos",value:cobrosVencidos.length,monto:totalVencidosMonto,color:"#ef4444",id:"vencidos"},
              {name:"Hoy",value:cobrosHoy.length,monto:totalHoy,color:"#10b981",id:"hoy"},
              {name:"Próximos",value:cobrosMañana.length,monto:totalProximosMonto,color:CELESTE,id:"proximos"},
            ].filter(d=>d.value>0);
            const cobradosHoy=[];
            const hoyTs=hoyMob.getTime();
            creditos.forEach(o=>(o.detalleCuotas||[]).forEach((d,i)=>{if((d.montoPagado||0)>0&&d.fechaPago){const fp=parseFechaFlex(d.fechaPago);if(fp&&fp.getTime()===hoyTs)cobradosHoy.push({_tipo:"credito",o,idx:i,d});}}));
            productos.forEach(o=>(o.detalleCuotas||[]).forEach((d,i)=>{if((d.montoPagado||0)>0&&d.fechaPago){const fp=parseFechaFlex(d.fechaPago);if(fp&&fp.getTime()===hoyTs)cobradosHoy.push({_tipo:"producto",o,idx:i,d});}}));
            const filtroInfo={
              todos:{label:"Todos",color:t.accent,count:totalTodos,monto:totalVencidosMonto+totalHoy+totalProximosMonto},
              vencidos:{label:"Vencidos",color:"#ef4444",count:cobrosVencidos.length,monto:totalVencidosMonto},
              hoy:{label:"Vencen hoy",color:"#10b981",count:cobrosHoy.length,monto:totalHoy},
              proximos:{label:"Próximos 1-3 días",color:CELESTE,count:cobrosMañana.length,monto:totalProximosMonto},
              cobrados:{label:"Cobrados",color:"#10b981",count:cobradosHoy.length,monto:cobradosHoy.reduce((a,x)=>a+(x.d.montoPagado||0),0)},
            }[filtroCobros];
            const qn=normTxt(busqCobros).trim();
            const filt=(arr)=>qn?arr.filter(c=>normTxt(`${c.clienteNombre||""} ${c._etiqueta||""}`).includes(qn)):arr;
            const vF=filt(cobrosVencidos),hF=filt(cobrosHoy),pF=filt(cobrosMañana);
            const cobradosF=qn?cobradosHoy.filter(x=>normTxt(`${x.o.clienteNombre||""} ${x.o.producto||""}`).includes(qn)):cobradosHoy;
            const cobradoHoy=cobradosHoy.reduce((a,x)=>a+(x.d.montoPagado||0),0);
            const faltaCobrar=totalVencidosMonto+totalHoy+totalProximosMonto;
            const pctHoy=(cobradoHoy+faltaCobrar)>0?Math.round(cobradoHoy/(cobradoHoy+faltaCobrar)*100):0;
            return(
            <div>
              <div style={{marginBottom:14}}>
                <h1 style={{fontSize:20,fontWeight:900,color:t.text,margin:"0 0 2px"}}>☀️ Cobros del día</h1>
                <p style={{color:t.sub,margin:0,fontSize:12}}>{new Date().toLocaleDateString("es-AR",{weekday:"long",day:"numeric",month:"long"})}</p>
              </div>

              {nPT>0&&(
                <button onClick={()=>setScreen("portrabajar")} style={{width:"100%",display:"flex",alignItems:"center",gap:10,background:"#f59e0b1f",border:"1px solid #f59e0b66",borderRadius:16,padding:"10px 14px",marginBottom:12,cursor:"pointer",textAlign:"left",color:t.text}}>
                  <span style={{fontSize:18}}>🚩</span>
                  <span style={{flex:1}}><span style={{display:"block",fontSize:13,fontWeight:800}}>{nPT} cliente{nPT!==1?"s":""} en Por trabajar</span><span style={{display:"block",fontSize:11,color:t.sub}}>{fmt(deudaPT)} vencidos · tocá para verlos</span></span>
                  <span style={{color:t.sub}}>›</span>
                </button>
              )}
              {/* ── BUSCADOR + ARCO DEL DÍA ── */}
              <div style={{display:"flex",alignItems:"center",gap:8,background:t.card,borderRadius:16,padding:"0 14px",border:`1px solid ${t.border}`,marginBottom:12}}>
                <span style={{fontSize:16}}>🔍</span>
                <input value={busqCobros} onChange={e=>setBusqCobros(e.target.value)} placeholder="Buscar cliente en los cobros" style={{flex:1,background:"transparent",border:"none",outline:"none",color:t.text,fontSize:15,padding:"13px 0",minWidth:0}}/>
                {busqCobros&&<button onClick={()=>setBusqCobros("")} aria-label="Borrar búsqueda" style={{background:"none",border:"none",color:t.sub,fontSize:18,cursor:"pointer",padding:4}}>✕</button>}
              </div>
              {(cobrosDia.length>0||cobradoHoy>0)&&(
                <div style={{background:t.card,borderRadius:24,border:`1px solid ${t.border}`,padding:"16px 16px 14px",marginBottom:12,textAlign:"center"}}>
                  <svg width="230" height="126" viewBox="0 0 220 122" role="img" aria-label={`Cobrado hoy ${pctHoy} por ciento`} style={{maxWidth:"100%"}}>
                    <path d="M20 110 A90 90 0 0 1 200 110" fill="none" stroke={t.border} strokeWidth="16" strokeLinecap="round"/>
                    {pctHoy>0&&<path d="M20 110 A90 90 0 0 1 200 110" fill="none" stroke="#10b981" strokeWidth="16" strokeLinecap="round" strokeDasharray={`${Math.max(pctHoy*2.827,1)} 283`}/>}
                    <text x="110" y="88" textAnchor="middle" fontSize="27" fontWeight="800" fill={t.text}>{pctHoy}%</text>
                    <text x="110" y="106" textAnchor="middle" fontSize="11" fill={t.sub}>cobrado hoy</text>
                  </svg>
                  <div style={{display:"flex",justifyContent:"space-between",gap:10,marginTop:2}}>
                    <div style={{textAlign:"left"}}><div style={{fontSize:11,color:t.sub,fontWeight:700}}>Cobrado</div><div style={{fontSize:17,fontWeight:800,color:"#10b981"}}>{fmt(cobradoHoy)}</div></div>
                    <div style={{textAlign:"right"}}><div style={{fontSize:11,color:t.sub,fontWeight:700}}>Falta cobrar</div><div style={{fontSize:17,fontWeight:800,color:t.text}}>{fmt(faltaCobrar)}</div></div>
                  </div>
                </div>
              )}
              {(cobrosDia.length>0||cobradosHoy.length>0)&&(
                <div style={{display:"flex",gap:6,marginBottom:16,overflowX:"auto",scrollbarWidth:"none"}}>
                  {[
                    {id:"todos",label:"Todos",count:vF.length+hF.length+pF.length,color:t.accent},
                    {id:"vencidos",label:"Vencidos",count:vF.length,color:"#ef4444"},
                    {id:"hoy",label:"Hoy",count:hF.length,color:"#10b981"},
                    {id:"proximos",label:"Próx.",count:pF.length,color:CELESTE},
                    {id:"cobrados",label:"Cobrados",count:cobradosHoy.length,color:"#10b981"},
                  ].map(f=>{const on=filtroCobros===f.id;return(
                    <button key={f.id} onClick={()=>setFiltroCobros(f.id==="todos"?"todos":(filtroCobros===f.id?"todos":f.id))}
                      style={{flexShrink:0,padding:"8px 14px",borderRadius:20,border:on?"none":`1px solid ${t.border}`,background:on?f.color:t.card,color:on?(f.id==="todos"?t.onAccent:"#fff"):(f.count>0?f.color:t.sub),fontWeight:800,fontSize:13,cursor:"pointer",opacity:f.count===0&&!on?0.55:1}}>
                      {f.label} {f.count}
                    </button>);})}
                </div>
              )}

              {cobrosDia.length===0&&(
                <div style={{textAlign:"center",padding:"50px 0",color:t.sub}}>
                  <div style={{fontSize:48,marginBottom:12}}>🎉</div>
                  <div style={{fontSize:16,fontWeight:700,color:t.text}}>Sin cobros pendientes hoy</div>
                  <div style={{fontSize:13,marginTop:6}}>Todos al día por los próximos 3 días</div>
                </div>
              )}

              {filtroCobros==="cobrados"&&cobradosF.length>0&&(
                <div style={{marginBottom:18}}>
                  <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:6}}>
                    <span style={{fontSize:11,fontWeight:700,color:"#10b981",textTransform:"uppercase",letterSpacing:"0.05em"}}>● COBRADOS HOY — {cobradosF.length}</span>
                    <b style={{color:"#10b981",fontSize:15}}>{fmt(cobradosF.reduce((a,x)=>a+(x.d.montoPagado||0),0))}</b>
                  </div>
                  {cobradosF.map(x=>(
                    <div key={`${x._tipo}-${x.o.id}-${x.idx}`} style={{background:t.card,border:"2px solid #10b981",borderRadius:20,padding:"12px 14px",marginBottom:10}}>
                      <div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
                        <span style={{fontWeight:800,color:t.text,fontSize:14,flex:1}}>{x.o.clienteNombre}</span>
                        {x._tipo==="producto"
                          ?<span style={{fontSize:10,background:"#8b5cf6",color:"#fff",borderRadius:20,padding:"2px 8px",fontWeight:700}}>🛒 {x.o.producto}</span>
                          :<span style={{fontSize:10,background:CELESTE,color:"#0B1F2E",borderRadius:20,padding:"2px 8px",fontWeight:700}}>💳 Crédito</span>}
                      </div>
                      <div style={{display:"flex",alignItems:"center",gap:10,marginTop:6,flexWrap:"wrap"}}>
                        <span style={{fontSize:17,fontWeight:900,color:"#10b981"}}>{fmt(x.d.montoPagado)}</span>
                        <span style={{fontSize:11,color:t.sub}}>Cuota {x.d.num||x.idx+1} de {x.o.cuotas}{x.d.estado==="Parcial"?" · pago parcial":""} · pagó hoy</span>
                      </div>
                      <div style={{display:"flex",justifyContent:"flex-end",marginTop:8}}>
                        <button onClick={()=>setRestablecerItem(x)} style={{background:"none",border:"1px solid #f59e0b",color:"#f59e0b",borderRadius:10,padding:"8px 14px",fontWeight:800,fontSize:12,cursor:"pointer"}}>↩ Restablecer</button>
                      </div>
                    </div>
                  ))}
                </div>
              )}

              {(filtroCobros==="todos"||filtroCobros==="vencidos")&&vF.length>0&&(
                <div style={{marginBottom:18}}>
                  <div style={{fontSize:11,fontWeight:700,color:"#ef4444",textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:10,display:"flex",alignItems:"center",gap:6}}>
                    <span style={{width:8,height:8,borderRadius:"50%",background:"#ef4444",display:"inline-block"}}/>
                    VENCIDOS — {vF.length}
                  </div>
                  {vF.map(c=><TarjetaCobro key={`${c._tipo}-${c.id}`} c={c} clients={clients} t={t} onCobrar={marcarCobradoMob} onNotas={setNotasCobro} onReprogramar={setModifCobroMob} onAbrir={(x)=>setCobroAbierto({tipo:x._tipo,id:x.id})} colorBorde="#ef4444"/>)}
                </div>
              )}

              {(filtroCobros==="todos"||filtroCobros==="hoy")&&hF.length>0&&(
                <div style={{marginBottom:18}}>
                  <div style={{fontSize:11,fontWeight:700,color:"#10b981",textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:10,display:"flex",alignItems:"center",gap:6}}>
                    <span style={{width:8,height:8,borderRadius:"50%",background:"#10b981",display:"inline-block"}}/>
                    VENCEN HOY — {hF.length}
                  </div>
                  {hF.map(c=><TarjetaCobro key={`${c._tipo}-${c.id}`} c={c} clients={clients} t={t} onCobrar={marcarCobradoMob} onNotas={setNotasCobro} onReprogramar={setModifCobroMob} onAbrir={(x)=>setCobroAbierto({tipo:x._tipo,id:x.id})} colorBorde="#10b981"/>)}
                </div>
              )}

              {(filtroCobros==="todos"||filtroCobros==="proximos")&&pF.length>0&&(
                <div style={{marginBottom:18}}>
                  <div style={{fontSize:11,fontWeight:700,color:CELESTE,textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:10,display:"flex",alignItems:"center",gap:6}}>
                    <span style={{width:8,height:8,borderRadius:"50%",background:CELESTE,display:"inline-block"}}/>
                    PRÓXIMOS (1-3 DÍAS) — {pF.length}
                  </div>
                  {pF.map(c=><TarjetaCobro key={`${c._tipo}-${c.id}`} c={c} clients={clients} t={t} onCobrar={marcarCobradoMob} onNotas={setNotasCobro} onReprogramar={setModifCobroMob} onAbrir={(x)=>setCobroAbierto({tipo:x._tipo,id:x.id})} colorBorde={CELESTE}/>)}
                </div>
              )}

              {qn&&cobrosDia.length>0&&vF.length+hF.length+pF.length===0&&(
                <div style={{textAlign:"center",padding:"30px 0",color:t.sub,fontSize:14}}>No encontré cobros de “{busqCobros}”.</div>
              )}

              {/* Mensaje cuando el filtro no tiene resultados */}
              {filtroCobros!=="todos"&&filtroInfo.count===0&&(
                <div style={{textAlign:"center",padding:"30px 0",color:t.sub}}>
                  <div style={{fontSize:32,marginBottom:8}}>✅</div>
                  <div style={{fontSize:14,fontWeight:600,color:t.text}}>No hay {filtroInfo.label.toLowerCase()}</div>
                  <button onClick={()=>setFiltroCobros("todos")} style={{marginTop:10,background:"none",border:`1px solid ${t.accent}`,color:t.accent,borderRadius:8,padding:"6px 14px",fontSize:12,fontWeight:700,cursor:"pointer"}}>Ver todos</button>
                </div>
              )}
            </div>
            );
          })()}

          {screen==="dashboard"&&<Dashboard clients={clients} creditos={creditos} setCreditos={setCreditos} productos={productos} setProductos={setProductos} ventasContado={ventasContado} idsPT={idsPT} nPT={nPT} deudaPT={deudaPT} onVerPT={()=>setScreen("portrabajar")} onDerivar={(id)=>setDerivarId(id)} onRestablecer={restablecerCobro} t={t}/>}
          {screen==="clientes"&&<Clientes clients={clients} setClients={setClients} creditos={creditos} setCreditos={setCreditos} productos={productos} usuarioActual={usuarioActual} soloVer={soloVer} prefill={prefillCliente} onPrefillUsado={()=>setPrefillCliente(null)} t={t}/>}
          {screen==="creditos"&&<Creditos creditos={creditos} setCreditos={setCreditos} clients={clients} productos={productos} usuarioActual={usuarioActual} soloVer={soloVer} abrirNuevo={abrirNuevo} onNuevoUsado={()=>setAbrirNuevo(null)} abrirRefi={abrirRefi} onRefiUsado={()=>setAbrirRefi(null)} t={t}/>}
          {screen==="productos"&&<Productos productos={productos} setProductos={setProductos} ventasContado={ventasContado} setVentasContado={setVentasContado} clients={clients} creditos={creditos} usuarioActual={usuarioActual} soloVer={soloVer} abrirNuevo={abrirNuevo} onNuevoUsado={()=>setAbrirNuevo(null)} abrirRefi={abrirRefi} onRefiUsado={()=>setAbrirRefi(null)} t={t}/>}
          {screen==="cartera"&&<Cartera creditos={creditos} productos={productos} clients={clients} t={t}/>}
          {screen==="historial"&&<Historial creditos={creditos} productos={productos} ventasContado={ventasContado} clients={clients} t={t}/>}
          {screen==="portrabajar"&&<PanelPorTrabajar clients={clients} cobrosPT={cobrosPT} vencidasDe={vencidasDe} deuda={deudaPT} hoy={hoyMob} onCobrar={marcarCobradoMob} onReprogramar={setModifCobroMob} onNotas={setNotasCobro} onAbrir={(x)=>setCobroAbierto({tipo:x._tipo,id:x.id})} onEditar={(c)=>setDerivarId(c.id)} onDevolver={async(c)=>{if(window.confirm(`¿Devolver a ${c.nombre} a Cobros del día?`))await guardarPT(c.id,null);}} onFicha={(id)=>setFichaId(id)} onRefinanciar={(x)=>{setAbrirRefi({tipo:x._tipo,id:x.id});setScreen(x._tipo==="producto"?"productos":"creditos");}} t={t}/>}
          {screen==="solicitudes"&&esAdmin&&<PanelSolicitudes clients={clients} setClients={setClients} usuarioActual={usuarioActual} setScreen={setScreen} onCambio={setSolNuevas} onAprobar={(f)=>{setPrefillCliente(f);setScreen("clientes");}} t={t}/>}
          {screen==="seguimiento"&&<PanelSeguimiento creditos={creditos} productos={productos} clients={clients} setCreditos={setCreditos} setProductos={setProductos} t={t}/>}
          {screen==="notas"&&<PanelNotas creditos={creditos} productos={productos} clients={clients} setCreditos={setCreditos} setProductos={setProductos} t={t}/>}
          {screen==="perfiles"&&<PanelPerfiles clients={clients} creditos={creditos} productos={productos} t={t}/>}
          {screen==="alertas"&&<Alertas creditos={creditos} clients={clients} t={t}/>}
          {screen==="usuarios"&&esAdmin&&<AdminUsuarios t={t} allClients={allClients} allCreditos={allCreditos} allProductos={allProductos} allVentasContado={allVentasContado}/>}
          {screen==="presupuesto"&&<Presupuesto t={t}/>}
          {screen==="papelera"&&<Papelera setCreditos={setCreditos} setProductos={setProductos} t={t}/>}
        </main>

        {/* ── BARRA FLOTANTE INFERIOR (con botón + central) ── */}
        <nav style={{position:"fixed",left:14,right:14,bottom:14,zIndex:200,background:t.card,borderRadius:32,display:"flex",alignItems:"center",padding:"8px 8px",boxShadow:"0 12px 32px rgba(0,0,0,0.38)",border:`1px solid ${t.border}`}}>
          {[
            {id:"cobros",label:"Cobros",icon:"coin"},
            {id:"clientes",label:"Clientes",icon:"users"},
          ].map(n=>(
            <button key={n.id} onClick={()=>{setScreen(n.id);setFabOpen(false);}}
              style={{display:"flex",flexDirection:"column",alignItems:"center",gap:2,padding:"4px 2px",background:"none",border:"none",cursor:"pointer",color:screen===n.id?t.accent:t.sub,flex:1,position:"relative"}}>
              {n.id==="cobros"&&cobrosHoy.length>0&&screen!=="cobros"
                ?<div style={{position:"relative"}}><Icon name={n.icon} size={21}/><span style={{position:"absolute",top:-5,right:-8,background:"#10b981",color:"#fff",borderRadius:10,padding:"0 4px",fontSize:9,fontWeight:700}}>{cobrosHoy.length}</span></div>
                :<Icon name={n.icon} size={21}/>}
              <span style={{fontSize:10,fontWeight:screen===n.id?800:500,whiteSpace:"nowrap"}}>{n.label}</span>
            </button>
          ))}
          <div style={{flex:1,display:"flex",justifyContent:"center"}}>
            <button aria-label="Crear nuevo" onClick={()=>{if(fabOpen&&fabModo==="nuevo")setFabOpen(false);else{setFabModo("nuevo");setFabOpen(true);}}}
              style={{width:56,height:56,minHeight:56,borderRadius:"50%",background:t.accent,color:t.onAccent,border:`4px solid ${t.bg}`,marginTop:-30,cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",fontSize:30,fontWeight:400,lineHeight:1,padding:0,boxShadow:"0 6px 18px rgba(0,0,0,0.35)",transform:fabOpen&&fabModo==="nuevo"?"rotate(45deg)":"none",transition:"transform 0.2s"}}>
              +
            </button>
          </div>
          <button onClick={()=>{setScreen("creditos");setFabOpen(false);}}
            style={{display:"flex",flexDirection:"column",alignItems:"center",gap:2,padding:"4px 2px",background:"none",border:"none",cursor:"pointer",color:screen==="creditos"?t.accent:t.sub,flex:1}}>
            <Icon name="creditos" size={21}/>
            <span style={{fontSize:10,fontWeight:screen==="creditos"?800:500,whiteSpace:"nowrap"}}>Créditos</span>
          </button>
          <button onClick={()=>{if(fabOpen&&fabModo==="menu")setFabOpen(false);else{setFabModo("menu");setFabOpen(true);}}}
            style={{display:"flex",flexDirection:"column",alignItems:"center",gap:2,padding:"4px 2px",background:"none",border:"none",cursor:"pointer",color:fabOpen&&fabModo==="menu"?t.accent:t.sub,flex:1,position:"relative"}}>
            <Icon name="menu" size={21}/>
            <span style={{fontSize:10,fontWeight:500,whiteSpace:"nowrap"}}>Más</span>
            {(alertCount+(esAdmin?solNuevas:0))>0&&<span style={{position:"absolute",top:0,right:"18%",background:"#ef4444",color:"#fff",borderRadius:10,padding:"0 4px",fontSize:9,fontWeight:700}}>{alertCount+(esAdmin?solNuevas:0)}</span>}
          </button>
        </nav>

        {/* ── HOJA: crear nuevo / menú completo ── */}
        {fabOpen&&(
          <>
            <div onClick={()=>setFabOpen(false)} style={{position:"fixed",inset:0,zIndex:290,background:"rgba(4,12,20,0.55)",backdropFilter:"blur(3px)"}}/>
            <div style={{position:"fixed",left:14,right:14,bottom:92,zIndex:300,background:t.card,borderRadius:28,padding:"16px 14px",border:`1px solid ${t.border}`,boxShadow:"0 18px 44px rgba(0,0,0,0.45)",maxHeight:"72vh",overflowY:"auto",animation:"fadeSlideUp 0.18s ease both"}}>
              {fabModo==="nuevo"?(
                <>
                  <BuscadorUniversal clients={clients} creditos={creditos} productos={productos} ventasContado={ventasContado} onAbrir={(id)=>{setFichaId(id);setFabOpen(false);}} t={t}/>
                  <div style={{fontSize:13,fontWeight:800,color:t.sub,margin:"0 4px 10px"}}>¿Qué querés crear?</div>
                  <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10}}>
                    {[
                      {label:"Nuevo cliente",icon:"👤",color:"#10b981",action:()=>{setPrefillCliente({});setScreen("clientes");}},
                      {label:"Nuevo crédito",icon:"💳",color:CELESTE,action:()=>{setAbrirNuevo("credito");setScreen("creditos");}},
                      {label:"Venta financiada",icon:"🛒",color:"#8b5cf6",action:()=>{setAbrirNuevo("venta");setScreen("productos");}},
                      {label:"Venta de contado",icon:"💵",color:"#f59e0b",action:()=>{setAbrirNuevo("contado");setScreen("productos");}},
                    ].map((op,i)=>(
                      <button key={i} onClick={()=>{op.action();setFabOpen(false);}}
                        style={{background:t.bg,border:"none",borderRadius:20,padding:"16px 10px",cursor:"pointer",display:"flex",flexDirection:"column",alignItems:"center",gap:8,color:t.text,fontWeight:700,fontSize:13,minHeight:92}}>
                        <span style={{width:44,height:44,borderRadius:"50%",background:op.color+"28",display:"flex",alignItems:"center",justifyContent:"center",fontSize:22}}>{op.icon}</span>
                        {op.label}
                      </button>
                    ))}
                  </div>
                  <button onClick={()=>setFabModo("colores")} style={{width:"100%",marginTop:12,background:t.bg,border:"none",borderRadius:18,padding:"13px 14px",cursor:"pointer",display:"flex",alignItems:"center",gap:12,color:t.text,fontWeight:700,fontSize:14,textAlign:"left"}}>
                    <span style={{display:"flex",gap:4}}><span style={{width:16,height:16,borderRadius:"50%",background:t.accent}}/><span style={{width:16,height:16,borderRadius:"50%",background:t.card,border:`1px solid ${t.border}`}}/></span>
                    <span style={{flex:1}}>Colores y modo oscuro</span><span style={{color:t.sub}}>›</span>
                  </button>
                </>
              ):fabModo==="colores"?(
                <>
                  <div style={{display:"flex",alignItems:"center",gap:8,margin:"0 4px 12px"}}>
                    <button onClick={()=>setFabModo("nuevo")} aria-label="Volver" style={{background:t.bg,border:"none",color:t.text,borderRadius:10,width:34,height:34,fontSize:16,cursor:"pointer"}}>←</button>
                    <div style={{fontSize:15,fontWeight:800,color:t.text}}>Colores</div>
                  </div>
                  <PanelColores dark={dark} setDark={setDark} paletaId={paletaId} setPaletaId={setPaletaId} acento={acento} setAcento={setAcento} t={t}/>
                </>
              ):(
                <>
                  <div style={{fontSize:13,fontWeight:800,color:t.sub,margin:"0 4px 10px"}}>Todas las secciones</div>
                  <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:8}}>
                    {[
                      {label:"Dashboard",icon:"📊",id:"dashboard"},
                      {label:"Alertas",icon:"🚨",id:"alertas",badge:alertCount},
                      {label:"Ventas",icon:"🛒",id:"productos"},
                      {label:"Historial",icon:"📅",id:"historial"},
                      {label:"Seguimiento",icon:"🔔",id:"seguimiento"},
                      ...(esAdmin?[{label:"Solicitudes",icon:"📥",id:"solicitudes",badge:solNuevas}]:[]),
                      {label:"Notas",icon:"📝",id:"notas"},
                      {label:"Calificación",icon:"⭐",id:"perfiles"},
                      {label:"Presupuesto",icon:"🧮",id:"presupuesto"},
                      {label:"Cartera",icon:"💼",id:"cartera"},
                      {label:"Papelera",icon:"🗑",id:"papelera"},
                      {label:"Por trabajar",icon:"🚩",id:"portrabajar",badge:nPT},
                      ...(esAdmin?[{label:"Usuarios",icon:"👥",id:"usuarios"}]:[]),
                    ].map(op=>(
                      <button key={op.id} onClick={()=>{setScreen(op.id);setFabOpen(false);}}
                        style={{position:"relative",background:screen===op.id?t.accent+"26":t.bg,border:screen===op.id?`1px solid ${t.accent}`:"1px solid transparent",borderRadius:18,padding:"12px 4px",cursor:"pointer",display:"flex",flexDirection:"column",alignItems:"center",gap:5,color:t.text,fontWeight:700,fontSize:11,minHeight:78}}>
                        <span style={{fontSize:22}}>{op.icon}</span>
                        {op.label}
                        {op.badge>0&&<span style={{position:"absolute",top:6,right:8,background:"#ef4444",color:"#fff",borderRadius:10,padding:"0 5px",fontSize:10,fontWeight:700}}>{op.badge}</span>}
                      </button>
                    ))}
                    <button onClick={()=>{setFabOpen(false);setLoggedIn(false);setUsuarioActual(null);setAllClients([]);setAllCreditos([]);setAllProductos([]);}}
                      style={{background:"#ef444418",border:"1px solid transparent",borderRadius:18,padding:"12px 4px",cursor:"pointer",display:"flex",flexDirection:"column",alignItems:"center",gap:5,color:"#ef4444",fontWeight:700,fontSize:11,minHeight:78}}>
                      <span style={{fontSize:22}}>🚪</span>Cerrar sesión
                    </button>
                  </div>
                </>
              )}
            </div>
          </>
        )}

        {restablecerItem&&(
          <div onClick={()=>setRestablecerItem(null)} style={{position:"fixed",inset:0,zIndex:450,background:"rgba(4,12,20,0.6)",display:"flex",alignItems:"center",justifyContent:"center",padding:20}}>
            <div onClick={e=>e.stopPropagation()} style={{background:t.card,borderRadius:22,border:`1px solid ${t.border}`,padding:18,width:"100%",maxWidth:380}}>
              <div style={{fontSize:16,fontWeight:800,color:t.text}}>¿Restablecer esta cuota?</div>
              <div style={{fontSize:13,color:t.sub,margin:"8px 0 14px",lineHeight:1.5}}>La cuota {restablecerItem.d.num||restablecerItem.idx+1} de {restablecerItem.o.clienteNombre} ({fmt(restablecerItem.d.montoPagado)}) vuelve a quedar pendiente, como si no se hubiera cobrado. El arco del día se actualiza.</div>
              <div style={{display:"flex",gap:8}}>
                <button onClick={()=>setRestablecerItem(null)} style={{flex:1,background:t.bg,color:t.text,border:"none",borderRadius:12,padding:"12px",fontWeight:700,fontSize:14,cursor:"pointer"}}>Cancelar</button>
                <button onClick={()=>restablecerCobro(restablecerItem)} style={{flex:1,background:"#f59e0b",color:"#0B1F2E",border:"none",borderRadius:12,padding:"12px",fontWeight:800,fontSize:14,cursor:"pointer"}}>Sí, restablecer</button>
              </div>
            </div>
          </div>
        )}
        <FichaCobro c={cobroAbierto?cobrosDia.concat(cobrosPT).find(x=>x._tipo===cobroAbierto.tipo&&x.id===cobroAbierto.id):null} clients={clients} onClose={()=>setCobroAbierto(null)}
          onCobrar={async(x)=>{await marcarCobradoMob(x);setCobroAbierto(null);}} onDerivar={(id)=>{setCobroAbierto(null);setDerivarId(id);}} onReprogramar={(x)=>{setCobroAbierto(null);setModifCobroMob(x);}}
          onNotas={(x)=>{setCobroAbierto(null);setNotasCobro(x);}} onFicha={(id)=>{setCobroAbierto(null);setFichaId(id);}} t={t}/>
        <FichaCliente cliente={fichaId!=null?clients.find(c=>c.id===fichaId):null} creditos={creditos} productos={productos} ventasContado={ventasContado} onClose={()=>setFichaId(null)} onDerivar={(id)=>{setFichaId(null);setDerivarId(id);}} onIr={(sc)=>{setFichaId(null);setScreen(sc);}} t={t}/>

        <ModalDerivar key={derivarId} cliente={derivarId!=null?clients.find(c=>c.id===derivarId):null} onClose={()=>setDerivarId(null)} onSave={async(v)=>guardarPT(derivarId,{...v,fecha:(clients.find(c=>c.id===derivarId)?.porTrabajar?.fecha)||new Date().toISOString().slice(0,10)})} t={t}/>
        {/* Modal de notas desde Cobros del día */}
        <ModalReprogramar item={modifCobroMob} onClose={()=>setModifCobroMob(null)} setCreditos={setCreditos} setProductos={setProductos} t={t}/>
        <ModalNotas open={!!notasCobro} onClose={()=>setNotasCobro(null)} item={notasCobro} tabla={notasCobro?._tipo==="producto"?"productos":"creditos"}
          onSaved={(id,json)=>{
            if(notasCobro?._tipo==="producto")setProductos(ps=>ps.map(x=>x.id===id?{...x,comentarios:json}:x));
            else setCreditos(cs=>cs.map(x=>x.id===id?{...x,comentarios:json}:x));
          }} t={t}/>

        <style>{`
          @keyframes fadeSlideUp{from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:translateY(0)}}

          /* ══ MEJORAS TÁCTILES MÓVIL ══ */
          /* Inputs a 16px: elimina el auto-zoom molesto de Safari en iPhone */
          input,select,textarea{font-size:16px !important;}
          input,select{min-height:46px !important;box-sizing:border-box;}
          textarea{min-height:72px !important;}

          /* Todo botón alcanza área táctil cómoda (guía Apple: 44px) */
          button{min-height:44px !important;touch-action:manipulation;}
          a{touch-action:manipulation;}
          *{-webkit-tap-highlight-color:rgba(59,130,246,0.18);}

          /* Botones dentro de tablas: un poco menores pero igual tocables */
          table button{min-height:38px !important;min-width:38px !important;}
          table td,table th{padding-top:11px !important;padding-bottom:11px !important;}

          /* Modales: que no desborden en pantallas angostas (iPhone = 375-390px) */
          .cc-modal{min-width:unset !important;width:96% !important;max-width:96vw !important;padding:20px 16px !important;border-radius:14px !important;}

          /* Selectores y fechas nativas más cómodos */
          input[type="date"]{-webkit-appearance:none;appearance:none;}

          /* Scroll suave en paneles internos */
          *{-webkit-overflow-scrolling:touch;}
        `}</style>
      </div>
    );
  }

  // ── MODO ESCRITORIO ───────────────────────────────────────────────────────────
  return(
    <div style={{display:"flex",minHeight:"100vh",fontFamily:"'Manrope','Segoe UI',system-ui,sans-serif",background:t.bg,color:t.text}}>
      <ModalDerivar key={derivarId} cliente={derivarId!=null?clients.find(c=>c.id===derivarId):null} onClose={()=>setDerivarId(null)} onSave={async(v)=>guardarPT(derivarId,{...v,fecha:(clients.find(c=>c.id===derivarId)?.porTrabajar?.fecha)||new Date().toISOString().slice(0,10)})} t={t}/>
      <ModalReprogramar item={modifCobroMob} onClose={()=>setModifCobroMob(null)} setCreditos={setCreditos} setProductos={setProductos} t={t}/>
      <ModalNotas open={!!notasCobro} onClose={()=>setNotasCobro(null)} item={notasCobro} tabla={notasCobro?._tipo==="producto"?"productos":"creditos"}
        onSaved={(id,json)=>{
          if(notasCobro?._tipo==="producto")setProductos(ps=>ps.map(x=>x.id===id?{...x,comentarios:json}:x));
          else setCreditos(cs=>cs.map(x=>x.id===id?{...x,comentarios:json}:x));
        }} t={t}/>
      <FichaCobro c={cobroAbierto?cobrosDia.concat(cobrosPT).find(x=>x._tipo===cobroAbierto.tipo&&x.id===cobroAbierto.id):null} clients={clients} onClose={()=>setCobroAbierto(null)}
        onCobrar={async(x)=>{await marcarCobradoMob(x);setCobroAbierto(null);}} onDerivar={(id)=>{setCobroAbierto(null);setDerivarId(id);}} onReprogramar={(x)=>{setCobroAbierto(null);setModifCobroMob(x);}}
        onNotas={(x)=>{setCobroAbierto(null);setNotasCobro(x);}} onFicha={(id)=>{setCobroAbierto(null);setFichaId(id);}} t={t}/>
      <FichaCliente cliente={fichaId!=null?clients.find(c=>c.id===fichaId):null} creditos={creditos} productos={productos} ventasContado={ventasContado} onClose={()=>setFichaId(null)} onDerivar={(id)=>{setFichaId(null);setDerivarId(id);}} onIr={(sc)=>{setFichaId(null);setScreen(sc);}} t={t}/>
      {colorModal&&(
        <div onClick={()=>setColorModal(false)} style={{position:"fixed",inset:0,zIndex:500,background:"rgba(4,12,20,0.6)",display:"flex",alignItems:"center",justifyContent:"center",padding:20}}>
          <div onClick={e=>e.stopPropagation()} style={{background:t.card,borderRadius:24,border:`1px solid ${t.border}`,padding:"20px 22px",width:"100%",maxWidth:460,maxHeight:"88vh",overflowY:"auto"}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:14}}><div style={{fontSize:17,fontWeight:800,color:t.text}}>🎨 Colores</div><button onClick={()=>setColorModal(false)} aria-label="Cerrar" style={{background:"none",border:"none",color:t.sub,fontSize:20,cursor:"pointer"}}>✕</button></div>
            <PanelColores dark={dark} setDark={setDark} paletaId={paletaId} setPaletaId={setPaletaId} acento={acento} setAcento={setAcento} t={t}/>
          </div>
        </div>
      )}
      <div style={{width:sideOpen?220:64,background:t.sidebar,display:"flex",flexDirection:"column",transition:"width 0.2s",flexShrink:0,position:"sticky",top:0,height:"100vh",overflow:"hidden"}}>
        <div style={{padding:"20px 16px",display:"flex",alignItems:"center",gap:10,borderBottom:"1px solid #ffffff10"}}>
          <LogoCC size={36} a={t.accent} b="#FFFFFF" c={t.sidebar} d="#E3B65B"/>
          {sideOpen&&<div style={{fontSize:15,fontWeight:900,color:"#fff",whiteSpace:"nowrap"}}>Control<span style={{color:t.accent}}>Credit</span></div>}
        </div>
        {sideOpen&&usuarioActual&&<div style={{padding:"10px 16px 0",borderBottom:"1px solid #ffffff10"}}>
          <div style={{fontSize:11,color:"#64748b",marginBottom:2}}>Conectado como</div>
          <div style={{fontSize:13,fontWeight:700,color:"#fff",marginBottom:6}}>{usuarioActual.nombre}</div>
          <div style={{fontSize:10,background:esAdmin?"#4c1d95":"#1e3a8a",color:"#fff",padding:"2px 8px",borderRadius:20,display:"inline-block",marginBottom:10,fontWeight:600}}>{esAdmin?"ADMIN":"EMPLEADO"}</div>
        </div>}
        <nav style={{flex:1,padding:"12px 8px"}}>
          {NAV.map(n=>(
            <button key={n.id} onClick={()=>setScreen(n.id)} style={{width:"100%",display:"flex",alignItems:"center",gap:10,padding:"10px 12px",borderRadius:10,border:"none",cursor:"pointer",marginBottom:2,background:screen===n.id?`${t.accent}25`:"transparent",color:screen===n.id?t.accent:t.sidebarText,fontWeight:screen===n.id?700:500,fontSize:13,textAlign:"left",transition:"all 0.15s"}}
              onMouseEnter={e=>{if(screen!==n.id)e.currentTarget.style.background=`${t.accent}12`}}
              onMouseLeave={e=>{if(screen!==n.id)e.currentTarget.style.background="transparent"}}>
              <span style={{flexShrink:0}}><Icon name={n.icon} size={18}/></span>
              {sideOpen&&<span style={{whiteSpace:"nowrap"}}>{n.label}</span>}
              {n.id==="alertas"&&alertCount>0&&<span style={{marginLeft:"auto",background:"#ef4444",color:"#fff",borderRadius:10,padding:"1px 7px",fontSize:10,fontWeight:700}}>{alertCount}</span>}
            </button>
          ))}
        </nav>
        <div style={{padding:"12px 8px",borderTop:"1px solid #ffffff10"}}>
          <button onClick={()=>setMobile(true)} style={{width:"100%",display:"flex",alignItems:"center",gap:10,padding:"10px 12px",borderRadius:10,border:"none",cursor:"pointer",background:"transparent",color:t.sidebarText,fontSize:13,marginBottom:4}}><span style={{fontSize:16}}>📱</span>{sideOpen&&<span>Modo celular</span>}</button>
          <button onClick={()=>setDark(d=>!d)} style={{width:"100%",display:"flex",alignItems:"center",gap:10,padding:"10px 12px",borderRadius:10,border:"none",cursor:"pointer",background:"transparent",color:t.sidebarText,fontSize:13,marginBottom:4}}><Icon name={dark?"sun":"moon"} size={18}/>{sideOpen&&<span>{dark?"Modo claro":"Modo oscuro"}</span>}</button>
          <button onClick={()=>setColorModal(true)} style={{width:"100%",display:"flex",alignItems:"center",gap:10,padding:"10px 12px",borderRadius:10,border:"none",cursor:"pointer",background:"transparent",color:t.sidebarText,fontSize:13,marginBottom:4}}><span style={{fontSize:16,width:18,textAlign:"center"}}>🎨</span>{sideOpen&&<span>Colores</span>}</button>
          <button onClick={()=>{setLoggedIn(false);setUsuarioActual(null);setAllClients([]);setAllCreditos([]);setAllProductos([]);}} style={{width:"100%",display:"flex",alignItems:"center",gap:10,padding:"10px 12px",borderRadius:10,border:"none",cursor:"pointer",background:"transparent",color:"#ef4444",fontSize:13}}><Icon name="logout" size={18}/>{sideOpen&&<span>Cerrar sesión</span>}</button>
        </div>
      </div>
      <div style={{flex:1,display:"flex",flexDirection:"column",minWidth:0}}>
        <header style={{background:t.card,padding:"12px 24px",display:"flex",alignItems:"center",justifyContent:"space-between",borderBottom:`1px solid ${t.border}`,position:"sticky",top:0,zIndex:100}}>
          <button onClick={()=>setSideOpen(o=>!o)} style={{background:"none",border:"none",cursor:"pointer",color:t.sub,padding:4,borderRadius:6}}><Icon name="menu" size={20}/></button>
          <div style={{display:"flex",alignItems:"center",gap:12}}>
            {offline&&<div style={{background:"#ef4444",color:"#fff",borderRadius:8,padding:"4px 12px",fontSize:12,fontWeight:700,display:"flex",alignItems:"center",gap:5}}>📵 Sin internet</div>}
            {sincronizando&&<div style={{background:"#f59e0b",color:"#fff",borderRadius:8,padding:"4px 12px",fontSize:12,fontWeight:700}}>⏳ Sincronizando...</div>}
            {mostrarBannerSync&&!sincronizando&&<div style={{background:"#10b981",color:"#fff",borderRadius:8,padding:"4px 12px",fontSize:12,fontWeight:700}}>✅ Sincronizado</div>}
            {!esAndres&&diasRestantes!==null&&diasRestantes<=5&&diasRestantes>0&&<div style={{display:"flex",alignItems:"center",gap:6,background:"#fef3c7",color:"#92400e",borderRadius:8,padding:"4px 10px",fontSize:12,fontWeight:700}}>⏰ Tu suscripción vence en {diasRestantes} día{diasRestantes!==1?"s":""}</div>}
            {alertCount>0&&<div style={{display:"flex",alignItems:"center",gap:6,background:"#fef3c7",color:"#92400e",borderRadius:8,padding:"4px 10px",fontSize:12,fontWeight:600}}><Icon name="alert" size={14}/>{alertCount} alertas</div>}
            <div style={{display:"flex",alignItems:"center",gap:8}}>
              <div style={{width:32,height:32,borderRadius:"50%",background:t.accent,display:"flex",alignItems:"center",justifyContent:"center",color:t.onAccent,fontWeight:700,fontSize:13}}>{(usuarioActual?.nombre||"A")[0].toUpperCase()}</div>
              {sideOpen&&<span style={{fontSize:12,color:t.sub}}>{usuarioActual?.nombre}</span>}
            </div>
          </div>
        </header>
        <main style={{flex:1,padding:"26px",overflowY:"auto"}}>
          {screen==="dashboard"&&<Dashboard clients={clients} creditos={creditos} setCreditos={setCreditos} productos={productos} setProductos={setProductos} ventasContado={ventasContado} idsPT={idsPT} nPT={nPT} deudaPT={deudaPT} onVerPT={()=>setScreen("portrabajar")} onDerivar={(id)=>setDerivarId(id)} onRestablecer={restablecerCobro} t={t}/>}
          {screen==="clientes"&&<Clientes clients={clients} setClients={setClients} creditos={creditos} setCreditos={setCreditos} productos={productos} usuarioActual={usuarioActual} soloVer={soloVer} prefill={prefillCliente} onPrefillUsado={()=>setPrefillCliente(null)} t={t}/>}
          {screen==="creditos"&&<Creditos creditos={creditos} setCreditos={setCreditos} clients={clients} productos={productos} usuarioActual={usuarioActual} soloVer={soloVer} abrirNuevo={abrirNuevo} onNuevoUsado={()=>setAbrirNuevo(null)} abrirRefi={abrirRefi} onRefiUsado={()=>setAbrirRefi(null)} t={t}/>}
          {screen==="productos"&&<Productos productos={productos} setProductos={setProductos} ventasContado={ventasContado} setVentasContado={setVentasContado} clients={clients} creditos={creditos} usuarioActual={usuarioActual} soloVer={soloVer} abrirNuevo={abrirNuevo} onNuevoUsado={()=>setAbrirNuevo(null)} abrirRefi={abrirRefi} onRefiUsado={()=>setAbrirRefi(null)} t={t}/>}
          {screen==="cartera"&&<Cartera creditos={creditos} productos={productos} clients={clients} t={t}/>}
          {screen==="historial"&&<Historial creditos={creditos} productos={productos} ventasContado={ventasContado} clients={clients} t={t}/>}
          {screen==="portrabajar"&&<PanelPorTrabajar clients={clients} cobrosPT={cobrosPT} vencidasDe={vencidasDe} deuda={deudaPT} hoy={hoyMob} onCobrar={marcarCobradoMob} onReprogramar={setModifCobroMob} onNotas={setNotasCobro} onAbrir={(x)=>setCobroAbierto({tipo:x._tipo,id:x.id})} onEditar={(c)=>setDerivarId(c.id)} onDevolver={async(c)=>{if(window.confirm(`¿Devolver a ${c.nombre} a Cobros del día?`))await guardarPT(c.id,null);}} onFicha={(id)=>setFichaId(id)} onRefinanciar={(x)=>{setAbrirRefi({tipo:x._tipo,id:x.id});setScreen(x._tipo==="producto"?"productos":"creditos");}} t={t}/>}
          {screen==="solicitudes"&&esAdmin&&<PanelSolicitudes clients={clients} setClients={setClients} usuarioActual={usuarioActual} setScreen={setScreen} onCambio={setSolNuevas} onAprobar={(f)=>{setPrefillCliente(f);setScreen("clientes");}} t={t}/>}
          {screen==="seguimiento"&&<PanelSeguimiento creditos={creditos} productos={productos} clients={clients} setCreditos={setCreditos} setProductos={setProductos} t={t}/>}
          {screen==="notas"&&<PanelNotas creditos={creditos} productos={productos} clients={clients} setCreditos={setCreditos} setProductos={setProductos} t={t}/>}
          {screen==="perfiles"&&<PanelPerfiles clients={clients} creditos={creditos} productos={productos} t={t}/>}
          {screen==="alertas"&&<Alertas creditos={creditos} clients={clients} t={t}/>}
          {screen==="usuarios"&&esAdmin&&<AdminUsuarios t={t} allClients={allClients} allCreditos={allCreditos} allProductos={allProductos} allVentasContado={allVentasContado}/>}
          {screen==="presupuesto"&&<Presupuesto t={t}/>}
          {screen==="papelera"&&<Papelera setCreditos={setCreditos} setProductos={setProductos} t={t}/>}
        </main>
      </div>
    </div>
  );
}

export default function App(){
  let tk=null;
  try{tk=new URLSearchParams(window.location.search).get("firmar");}catch(e){}
  return tk?<FirmarPublico token={tk}/>:<AppPrincipal/>;
}
