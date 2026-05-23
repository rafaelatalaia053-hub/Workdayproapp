import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

/* ══════════════════════════════════════
   localStorage — persiste tudo
══════════════════════════════════════ */
const LS = "workday_v1";
function save(data) { try { localStorage.setItem(LS, JSON.stringify(data)); } catch(e) {} }
function load() { try { const r = localStorage.getItem(LS); return r ? JSON.parse(r) : null; } catch(e) { return null; } }

/* ══════════════════════════════════════
   Utilitários
══════════════════════════════════════ */
const pad = n => String(n).padStart(2,"0");
const hhmmss = d => `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
const hhmm   = d => `${pad(d.getHours())}:${pad(d.getMinutes())}`;
const dateKey = d => d.toISOString().slice(0,10);
const WORK_GOAL_MS = 8*3600000;
const OBRA_COUNT = 15;
const COLORS = ["#4D96FF","#6BCB77","#FFD93D","#FF6B6B","#C77DFF","#FF9F45","#00C9B1"];

function msDiff(a,b) { if(!a||!b) return 0; return Math.max(0,new Date(`1970-01-01T${b}:00`)-new Date(`1970-01-01T${a}:00`)); }
function diffLabel(ms) { if(!ms||ms<=0) return "0m"; const h=Math.floor(ms/3600000),m=Math.floor((ms%3600000)/60000); return h>0?`${h}h ${pad(m)}m`:`${m}m`; }
function formatDatePT(d) { return d.toLocaleDateString("pt-PT",{weekday:"long",day:"numeric",month:"long",year:"numeric"}); }
function getWeekDays() {
  const t=new Date(), day=t.getDay(), mon=new Date(t);
  mon.setDate(t.getDate()-((day+6)%7));
  return Array.from({length:7},(_,i)=>{ const d=new Date(mon); d.setDate(mon.getDate()+i); return dateKey(d); });
}
function makeRow(i) { return {id:i,numObra:"",nome:"",tipo:"estrutura",running:false,startedAt:null,elapsed:0,startTime:null}; }

const today0 = new Date().toISOString().slice(0,10);

const INIT_TASKS = [
  {id:1,text:"Reunião de equipa",data:today0,inicio:"09:00",fim:"10:00",done:false,color:"#4D96FF",note:"",alarmSet:true},
  {id:2,text:"Almoço com cliente",data:today0,inicio:"12:30",fim:"13:30",done:false,color:"#6BCB77",note:"Restaurante Varanda",alarmSet:true},
  {id:3,text:"Relatório mensal",data:today0,inicio:"16:00",fim:"17:00",done:false,color:"#FFD93D",note:"",alarmSet:false},
];

/* ══════════════════════════════════════
   APP
══════════════════════════════════════ */
export default function App() {
  const stored = load();

  /* state — inicializado do localStorage */
  const [now,      setNow]      = useState(new Date());
  const [tab,      setTab]      = useState("ponto");
  const [tasks,    setTasks]    = useState(() => stored?.tasks || INIT_TASKS);
  const [history,  setHistory]  = useState(() => (stored?.history||[]).map(h=>({
    ...h,
    entrada: h.entrada ? new Date(h.entrada) : null,
    saida:   h.saida   ? new Date(h.saida)   : null,
    pausas:  (h.pausas||[]).map(p=>({...p,inicio:p.inicio?new Date(p.inicio):null})),
  })));
  const [obraLog,  setObraLog]  = useState(() => stored?.obraLog  || []);
  const [obraRows, setObraRows] = useState(() => (stored?.obraRows||Array.from({length:OBRA_COUNT},(_,i)=>makeRow(i))).map(r=>({...r,running:false,startedAt:null})));
  const [scheduleSettings, setScheduleSettings] = useState(() => stored?.scheduleSettings || {entradaHH:"07",entradaMM:"00",saidaHH:"17",saidaMM:"30",enabled:true});

  const [punch,      setPunch]      = useState({entrada:null,saida:null,pausas:[]});
  const [paused,     setPaused]     = useState(false);
  const [pauseStart, setPauseStart] = useState(null);

  const [showAdd,     setShowAdd]     = useState(false);
  const [newTask,     setNewTask]     = useState({text:"",data:new Date().toISOString().slice(0,10),inicio:"",fim:"",color:COLORS[0]});
  const [filter,      setFilter]      = useState("all");
  const [recording,   setRecording]   = useState(null);
  const [transcript,  setTranscript]  = useState("");
  const [activeAlarm, setActiveAlarm] = useState(null);
  const [pontoReminder,setPontoReminder] = useState(null);
  const [showSchedule, setShowSchedule] = useState(false);
  const [showClear,    setShowClear]    = useState(false);
  const [saved,        setSaved]        = useState(false);

  const recognitionRef = useRef(null);
  const audioCtxRef    = useRef(null);
  const saveTimerRef   = useRef(null);
  const pontoFiredRef  = useRef({entrada:[],saida:[]});
  const obraIntervalRef= useRef(null);

  /* ── relógio ── */
  useEffect(() => { const t=setInterval(()=>setNow(new Date()),1000); return ()=>clearInterval(t); },[]);

  /* ── obra tick ── */
  useEffect(() => {
    obraIntervalRef.current = setInterval(()=>{
      setObraRows(rows=>rows.map(r=>r.running?{...r,elapsed:Date.now()-r.startedAt}:r));
    },1000);
    return ()=>clearInterval(obraIntervalRef.current);
  },[]);

  /* ── AUTO-SAVE — sempre que dados mudam ── */
  useEffect(()=>{
    clearTimeout(saveTimerRef.current);
    saveTimerRef.current = setTimeout(()=>{
      save({
        tasks,
        history: history.map(h=>({
          ...h,
          entrada: h.entrada?h.entrada.toISOString():null,
          saida:   h.saida  ?h.saida.toISOString()  :null,
          pausas:  (h.pausas||[]).map(p=>({...p,inicio:p.inicio?p.inicio.toISOString():null})),
        })),
        obraLog,
        obraRows: obraRows.map(r=>({...r,running:false,startedAt:null})),
        scheduleSettings,
      });
      setSaved(true);
      setTimeout(()=>setSaved(false),1500);
    },800);
  },[tasks,history,obraLog,obraRows,scheduleSettings]); // eslint-disable-line

  /* ── AVISO DE FECHO — beforeunload ── */
  useEffect(()=>{
    // Refs para aceder ao estado mais recente dentro do event listener
    const stateRef = { tasks, history, obraLog, obraRows, scheduleSettings };
    window.__workdayState = stateRef;
  },[tasks,history,obraLog,obraRows,scheduleSettings]); // eslint-disable-line

  useEffect(()=>{
    const handleBeforeUnload = (e) => {
      // Guardar tudo imediatamente antes de fechar
      const s = window.__workdayState;
      if(s) {
        save({
          tasks: s.tasks,
          history: s.history.map(h=>({
            ...h,
            entrada: h.entrada?h.entrada.toISOString():null,
            saida:   h.saida  ?h.saida.toISOString()  :null,
            pausas:  (h.pausas||[]).map(p=>({...p,inicio:p.inicio?p.inicio.toISOString():null})),
          })),
          obraLog: s.obraLog,
          obraRows: s.obraRows.map(r=>({...r,running:false,startedAt:null})),
          scheduleSettings: s.scheduleSettings,
        });
      }
      // Verifica se há obras a correr ou ponto aberto
      const hasRunningObras = s?.obraRows?.some(r=>r.running);
      const hasPontoAberto  = s?.tasks && window.__punchState?.entrada && !window.__punchState?.saida;
      if(hasRunningObras || hasPontoAberto) {
        const msg = "⚠️ Tem trabalho em curso. Os dados foram guardados automaticamente. Deseja mesmo sair?";
        e.preventDefault();
        e.returnValue = msg;
        return msg;
      }
    };
    window.addEventListener("beforeunload", handleBeforeUnload);
    return () => window.removeEventListener("beforeunload", handleBeforeUnload);
  },[]); // eslint-disable-line

  /* ── Expor punch state para o beforeunload ── */
  useEffect(()=>{ window.__punchState = punch; },[punch]);

  /* ── alarme de tarefas ── */
  useEffect(()=>{
    const t=setInterval(()=>{
      const hm=hhmm(new Date());
      tasks.forEach(task=>{ if(task.alarmSet&&!task.done&&task.inicio===hm){setActiveAlarm(task);playAlarm();} });
    },15000);
    return ()=>clearInterval(t);
  },[tasks]);

  /* ── lembretes de ponto ── */
  useEffect(()=>{
    if(!scheduleSettings.enabled) return;
    const t=setInterval(()=>{
      const n=new Date(), nm=n.getHours()*60+n.getMinutes();
      const em=parseInt(scheduleSettings.entradaHH)*60+parseInt(scheduleSettings.entradaMM);
      const sm=parseInt(scheduleSettings.saidaHH)*60+parseInt(scheduleSettings.saidaMM);
      if(!punch.entrada){
        const diff=nm-em;
        if(diff>=0&&diff<=60&&diff%10===0){
          const key=`entrada_${diff}`;
          if(!pontoFiredRef.current.entrada.includes(key)){
            pontoFiredRef.current.entrada.push(key);
            setPontoReminder({type:"entrada",count:diff/10,maxCount:6,diffMins:diff});
            playPontoReminder(diff===0?"neutral":"warn");
          }
        }
      }
      if(punch.entrada&&!punch.saida){
        const diff=nm-sm;
        if(diff>=0&&diff<=60&&diff%10===0){
          const key=`saida_${diff}`;
          if(!pontoFiredRef.current.saida.includes(key)){
            pontoFiredRef.current.saida.push(key);
            setPontoReminder({type:"saida",count:diff/10,maxCount:6,diffMins:diff});
            playPontoReminder(diff===0?"neutral":"warn");
          }
        }
      }
      if(n.getHours()===0&&n.getMinutes()===0) pontoFiredRef.current={entrada:[],saida:[]};
    },30000);
    return ()=>clearInterval(t);
  },[scheduleSettings,punch]);

  /* ── sons ── */
  function playAlarm(){
    try{
      const ctx=new(window.AudioContext||window.webkitAudioContext)();
      audioCtxRef.current=ctx;
      [0,0.3,0.6,0.9,1.2].forEach(t=>{
        const o=ctx.createOscillator(),g=ctx.createGain();
        o.connect(g);g.connect(ctx.destination);
        o.frequency.value=880;o.type="sine";
        g.gain.setValueAtTime(0.3,ctx.currentTime+t);
        g.gain.exponentialRampToValueAtTime(0.001,ctx.currentTime+t+0.25);
        o.start(ctx.currentTime+t);o.stop(ctx.currentTime+t+0.25);
      });
    }catch{}
  }
  function playPontoReminder(tone){
    try{
      const ctx=new(window.AudioContext||window.webkitAudioContext)();
      const freqs=tone==="warn"?[660,440]:[523,659,784];
      freqs.forEach((freq,i)=>{
        const o=ctx.createOscillator(),g=ctx.createGain();
        o.connect(g);g.connect(ctx.destination);
        o.frequency.value=freq;o.type="sine";
        const t0=ctx.currentTime+i*0.18;
        g.gain.setValueAtTime(0.25,t0);
        g.gain.exponentialRampToValueAtTime(0.001,t0+0.15);
        o.start(t0);o.stop(t0+0.15);
      });
    }catch{}
  }

  /* ── ponto ── */
  function picaEntrada(){if(punch.entrada)return;setPunch({entrada:new Date(),saida:null,pausas:[]});setPaused(false);}
  function picaSaida(){
    if(!punch.entrada||punch.saida)return;
    flushObraRows();
    const saida=new Date();
    const today=dateKey(new Date());
    setHistory(h=>{
      const entry={date:today,entrada:punch.entrada,saida,pausas:punch.pausas,tasks:tasks.map(t=>({text:t.text,inicio:t.inicio,fim:t.fim,done:t.done,color:t.color,note:t.note||""}))};
      const exists=h.find(x=>x.date===today);
      return exists?h.map(x=>x.date===today?entry:x):[...h,entry];
    });
    setPunch(p=>({...p,saida}));
  }
  function togglePausa(){
    if(!punch.entrada||punch.saida)return;
    if(!paused){setPaused(true);setPauseStart(new Date());}
    else{const dur=new Date()-pauseStart;setPunch(p=>({...p,pausas:[...p.pausas,{inicio:pauseStart,dur}]}));setPaused(false);setPauseStart(null);}
  }
  function resetPonto(){setPunch({entrada:null,saida:null,pausas:[]});setPaused(false);setPauseStart(null);}

  /* ── obras ── */
  function flushObraRows(){
    const endTime=hhmm(new Date()),today=dateKey(new Date());
    setObraRows(rows=>{
      const entries=rows.filter(r=>r.running&&r.elapsed>0).map(r=>({id:Date.now()+r.id,date:today,numObra:r.numObra,nome:r.nome,tipo:r.tipo,startTime:r.startTime,endTime,durationMs:r.elapsed}));
      if(entries.length)setObraLog(l=>[...entries,...l]);
      return rows.map(r=>r.running?{...r,running:false,startedAt:null,elapsed:0,startTime:null}:r);
    });
  }
  function obraToggle(id){
    setObraRows(rows=>rows.map(r=>{
      if(r.id!==id)return r;
      if(r.running){
        const endTime=hhmm(new Date());
        const entry={id:Date.now()+id,date:dateKey(new Date()),numObra:r.numObra,nome:r.nome,tipo:r.tipo,startTime:r.startTime,endTime,durationMs:r.elapsed};
        setObraLog(l=>[entry,...l]);
        return{...r,running:false,startedAt:null,elapsed:0,startTime:null};
      }
      return{...r,running:true,startedAt:Date.now()-r.elapsed,startTime:hhmm(new Date())};
    }));
  }
  function obraReset(id){setObraRows(rows=>rows.map(r=>r.id===id?{...makeRow(id),numObra:r.numObra,nome:r.nome,tipo:r.tipo}:r));}
  function obraField(id,field,val){setObraRows(rows=>rows.map(r=>r.id===id?{...r,[field]:val}:r));}
  function deleteObraLog(eid){setObraLog(l=>l.filter(e=>e.id!==eid));}

  /* ── tarefas ── */
  function addTask(){
    if(!newTask.text.trim())return;
    setTasks(p=>[...p,{id:Date.now(),text:newTask.text,data:newTask.data||new Date().toISOString().slice(0,10),inicio:newTask.inicio,fim:newTask.fim,done:false,color:newTask.color,note:"",alarmSet:true}]);
    setNewTask({text:"",data:new Date().toISOString().slice(0,10),inicio:"",fim:"",color:COLORS[0]});setShowAdd(false);
  }
  const toggleDone =(id)=>setTasks(p=>p.map(t=>t.id===id?{...t,done:!t.done}:t));
  const toggleAlarm=(id)=>setTasks(p=>p.map(t=>t.id===id?{...t,alarmSet:!t.alarmSet}:t));
  const deleteTask =(id)=>setTasks(p=>p.filter(t=>t.id!==id));
  const updateNote =(id,note)=>setTasks(p=>p.map(t=>t.id===id?{...t,note}:t));
  const updateTask =(id,f,v)=>setTasks(p=>p.map(t=>t.id===id?{...t,[f]:v}:t));

  /* ── voz ── */
  function startVoice(taskId){
    const SR=window.SpeechRecognition||window.webkitSpeechRecognition;
    if(!SR){alert("Browser não suporta voz.");return;}
    const r=new SR();r.lang="pt-PT";r.continuous=false;r.interimResults=true;
    r.onstart=()=>{setRecording(taskId);setTranscript("");};
    r.onresult=e=>{
      const t=Array.from(e.results).map(x=>x[0].transcript).join("");
      setTranscript(t);
      if(e.results[e.results.length-1].isFinal){updateNote(taskId,t);setRecording(null);setTranscript("");}
    };
    r.onerror=r.onend=()=>setRecording(null);
    recognitionRef.current=r;r.start();
  }
  function stopVoice(){recognitionRef.current?.stop();}

  /* ── limpar tudo ── */
  function clearAll(){
    localStorage.removeItem(LS);
    setTasks(INIT_TASKS);setHistory([]);setObraLog([]);
    setObraRows(Array.from({length:OBRA_COUNT},(_,i)=>makeRow(i)));
    setPunch({entrada:null,saida:null,pausas:[]});setPaused(false);setPauseStart(null);
    setShowClear(false);
  }

  /* ── Excel ── */
  function exportExcel(){
    const wb=XLSX.utils.book_new();
    const weekDays=getWeekDays();

    /* Sheet 1 — Horas */
    const horasRows=[["RELATÓRIO SEMANAL – HORAS TRABALHADAS"],["Gerado em:",new Date().toLocaleString("pt-PT")],[],["Data","Entrada","Saída","Pausa Total","Horas Trabalhadas","Meta (8h)","% Meta"]];
    let totalWorkedMs=0;
    weekDays.forEach(dk=>{
      const day=history.find(h=>h.date===dk);
      if(day){
        const pausaMs=(day.pausas||[]).reduce((a,p)=>a+(p.dur||0),0);
        const worked=Math.max(0,(day.saida?day.saida-day.entrada:0)-pausaMs);
        totalWorkedMs+=worked;
        horasRows.push([dk,day.entrada?hhmm(day.entrada):"—",day.saida?hhmm(day.saida):"—",pausaMs>0?diffLabel(pausaMs):"—",diffLabel(worked),"8h 00m",`${Math.round((worked/WORK_GOAL_MS)*100)}%`]);
      }else{
        const isWeekend=[0,6].includes(new Date(dk).getDay());
        horasRows.push([dk,isWeekend?"—":"Sem registo","","","","8h 00m",isWeekend?"—":"0%"]);
      }
    });
    const totalH=Math.floor(totalWorkedMs/3600000),totalM=Math.floor((totalWorkedMs%3600000)/60000);
    horasRows.push([],["TOTAL SEMANAL","","","",`${totalH}h ${pad(totalM)}m`,"40h 00m",`${Math.round((totalWorkedMs/(WORK_GOAL_MS*5))*100)}%`]);
    const ws1=XLSX.utils.aoa_to_sheet(horasRows);
    ws1["!cols"]=[{wch:14},{wch:10},{wch:10},{wch:14},{wch:18},{wch:10},{wch:8}];
    XLSX.utils.book_append_sheet(wb,ws1,"Horas Trabalhadas");

    /* Sheet 2 — Tarefas Concluídas */
    const doneRows=[["TAREFAS CONCLUÍDAS"],[],["Data Tarefa","Tarefa","Início","Fim","Duração","Nota"]];
    const today=dateKey(new Date());
    const todayHist=history.find(h=>h.date===today);
    const doneTasks=todayHist?todayHist.tasks.filter(t=>t.done):tasks.filter(t=>t.done);
    doneTasks.forEach(t=>{const dur=t.inicio&&t.fim?msDiff(t.inicio,t.fim):0;doneRows.push([t.data||today,t.text,t.inicio||"—",t.fim||"—",dur>0?diffLabel(dur):"—",t.note||""]);});
    history.filter(h=>h.date!==today&&weekDays.includes(h.date)).forEach(h=>{
      (h.tasks||[]).filter(t=>t.done).forEach(t=>{const dur=t.inicio&&t.fim?msDiff(t.inicio,t.fim):0;doneRows.push([t.data||h.date,t.text,t.inicio||"—",t.fim||"—",dur>0?diffLabel(dur):"—",t.note||""]);});
    });
    if(doneRows.length===3)doneRows.push(["","Nenhuma tarefa concluída",""]);
    const ws2=XLSX.utils.aoa_to_sheet(doneRows);
    ws2["!cols"]=[{wch:12},{wch:30},{wch:8},{wch:8},{wch:10},{wch:30}];
    XLSX.utils.book_append_sheet(wb,ws2,"Tarefas Concluídas");

    /* Sheet 3 — Tarefas Pendentes */
    const pendRows=[["TAREFAS PENDENTES"],[],["Data Tarefa","Tarefa","Início","Fim","Duração Estimada","Nota"]];
    tasks.filter(t=>!t.done).forEach(t=>{const dur=t.inicio&&t.fim?msDiff(t.inicio,t.fim):0;pendRows.push([t.data||"—",t.text,t.inicio||"—",t.fim||"—",dur>0?diffLabel(dur):"—",t.note||""]);});
    if(pendRows.length===3)pendRows.push(["","Todas as tarefas concluídas! 🎉"]);
    const ws3=XLSX.utils.aoa_to_sheet(pendRows);
    ws3["!cols"]=[{wch:12},{wch:30},{wch:8},{wch:8},{wch:18},{wch:30}];
    XLSX.utils.book_append_sheet(wb,ws3,"Tarefas Pendentes");

    /* Sheet 4 — Obras */
    const weekObraEntries=obraLog.filter(e=>weekDays.includes(e.date));
    const obraRows2=[["CRONÓMETRO – REGISTO DE OBRAS"],["Gerado em:",new Date().toLocaleString("pt-PT")],[],["Data","Nº Obra","Nome","Tipo","Início","Fim","Duração"]];
    if(weekObraEntries.length===0){obraRows2.push(["","Sem registos esta semana"]);}
    else{
      weekObraEntries.forEach(e=>obraRows2.push([e.date,e.numObra||"—",e.nome||"—",e.tipo==="estrutura"?"Estrutura Principal":"Revestimentos",e.startTime||"—",e.endTime||"—",diffLabel(e.durationMs)]));
      const estMs=weekObraEntries.filter(e=>e.tipo==="estrutura").reduce((a,e)=>a+e.durationMs,0);
      const revMs=weekObraEntries.filter(e=>e.tipo==="revestimentos").reduce((a,e)=>a+e.durationMs,0);
      obraRows2.push([],["Estrutura Principal","","","","","",diffLabel(estMs)],["Revestimentos","","","","","",diffLabel(revMs)],["TOTAL","","","","","",diffLabel(estMs+revMs)]);
    }
    const ws4=XLSX.utils.aoa_to_sheet(obraRows2);
    ws4["!cols"]=[{wch:12},{wch:12},{wch:28},{wch:22},{wch:8},{wch:8},{wch:12}];
    XLSX.utils.book_append_sheet(wb,ws4,"Cronómetro Obras");

    /* Sheet 5 — Resumo */
    const totalDone=tasks.filter(t=>t.done).length;
    const totalPend=tasks.filter(t=>!t.done).length;
    const daysOk=history.filter(h=>weekDays.includes(h.date)).length;
    const resumo=[["RESUMO SEMANAL"],[],["Métrica","Valor"],
      ["Semana de",`${weekDays[0]} a ${weekDays[6]}`],
      ["Dias com ponto registado",daysOk],
      ["Total horas trabalhadas",`${totalH}h ${pad(totalM)}m`],
      ["Meta semanal (5×8h)","40h 00m"],
      ["Cumprimento da meta",`${Math.round((totalWorkedMs/(WORK_GOAL_MS*5))*100)}%`],
      [],["Tarefas concluídas",totalDone],["Tarefas pendentes",totalPend],
      ["Taxa de conclusão",totalDone+totalPend>0?`${Math.round((totalDone/(totalDone+totalPend))*100)}%`:"—"],
    ];
    const ws5=XLSX.utils.aoa_to_sheet(resumo);
    ws5["!cols"]=[{wch:28},{wch:20}];
    XLSX.utils.book_append_sheet(wb,ws5,"Resumo");

    const week=weekDays[0].slice(0,7).replace(/-/g,"");
    XLSX.writeFile(wb,`relatorio_semanal_${week}.xlsx`);
  }

  /* ── derivados ── */
  const totalPausaMs=punch.pausas.reduce((a,p)=>a+(p.dur||0),0)+(paused&&pauseStart?now-pauseStart:0);
  const workedMs=punch.entrada?(punch.saida?punch.saida-punch.entrada:now-punch.entrada)-totalPausaMs:0;
  const progressPct=Math.min(100,(workedMs/WORK_GOAL_MS)*100);
  const statusColor=!punch.entrada?"#555":paused?"#FFD93D":punch.saida?"#6BCB77":"#4D96FF";
  const statusLabel=!punch.entrada?"Sem registo":paused?"Em pausa":punch.saida?"Saída registada":"Em serviço";
  const donePct=tasks.length?Math.round((tasks.filter(t=>t.done).length/tasks.length)*100):0;
  const filtered=tasks.filter(t=>filter==="all"?true:filter==="done"?t.done:!t.done).sort((a,b)=>{
    const dateA=(a.data||"")+(a.inicio||""), dateB=(b.data||"")+(b.inicio||"");
    return dateA.localeCompare(dateB);
  });

  /* ══════════════════════════════════════
     RENDER
  ══════════════════════════════════════ */
  return (
    <div style={{minHeight:"100vh",background:"#09090E",fontFamily:"'IBM Plex Mono','Courier New',monospace",color:"#DEDDD5"}}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@300;400;500;600&display=swap');
        *{box-sizing:border-box;margin:0;padding:0}
        ::-webkit-scrollbar{width:4px}::-webkit-scrollbar-thumb{background:#222;border-radius:4px}
        @keyframes blink{0%,100%{opacity:1}50%{opacity:.3}}
        @keyframes fadeIn{from{opacity:0;transform:translateY(6px)}to{opacity:1;transform:translateY(0)}}
        @keyframes alarmPulse{0%,100%{box-shadow:0 0 0 0 rgba(255,107,107,.5)}50%{box-shadow:0 0 0 24px rgba(255,107,107,0)}}
        input[type=time]::-webkit-calendar-picker-indicator{filter:invert(.5)}
        select{appearance:none}
      `}</style>

      {/* TOP BAR */}
      <div style={{background:"#0C0C12",borderBottom:"1px solid #181820",position:"sticky",top:0,zIndex:20}}>
        <div style={{maxWidth:580,margin:"0 auto",padding:"0 16px"}}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",height:52}}>
            <div>
              <span style={{fontSize:10,color:"#333",letterSpacing:3}}>WORKDAY PRO</span>
              <span style={{marginLeft:8,fontSize:10,color:statusColor}}>● {statusLabel}</span>
              {saved&&<span style={{marginLeft:8,fontSize:9,color:"#6BCB77"}}>✓ guardado</span>}
            </div>
            <div style={{display:"flex",alignItems:"center",gap:6}}>
              <span style={{fontSize:14,fontWeight:600,letterSpacing:-1,color:"#fff"}}>{hhmmss(now)}</span>
              <Btn onClick={()=>setShowSchedule(true)} color={scheduleSettings.enabled?"#4D96FF":"#444"} bg={scheduleSettings.enabled?"#1A2A3A":"#1A1A1A"} border={scheduleSettings.enabled?"#2A5A8A":"#2A2A2A"}>{scheduleSettings.enabled?"🔔":"🔕"}</Btn>
              <Btn onClick={exportExcel} color="#6BCB77" bg="#1A3A1A" border="#2A6A2A">⬇ XLS</Btn>
              <Btn onClick={()=>setShowClear(true)} color="#FF6B6B" bg="#2A1A1A" border="#5A2A2A">🗑</Btn>
            </div>
          </div>
          {/* TABS */}
          <div style={{display:"flex",borderTop:"1px solid #181820"}}>
            {[["ponto","⏱ Ponto"],["tarefas","✅ Tarefas"],["crono","⏲ Obras"],["historico","📊 Histórico"]].map(([k,l])=>(
              <button key={k} onClick={()=>setTab(k)} style={{flex:1,background:"none",border:"none",cursor:"pointer",padding:"9px 0",fontSize:10,color:tab===k?"#fff":"#3A3A4A",borderBottom:`2px solid ${tab===k?"#4D96FF":"transparent"}`,fontFamily:"inherit",transition:"all .15s",letterSpacing:.5}}>{l}</button>
            ))}
          </div>
        </div>
      </div>

      {/* CONTENT */}
      <div style={{maxWidth:580,margin:"0 auto",padding:"22px 16px 100px",animation:"fadeIn .3s ease"}}>

        {tab==="ponto"&&<PontoTab now={now} punch={punch} paused={paused} workedMs={workedMs} progressPct={progressPct} totalPausaMs={totalPausaMs} statusColor={statusColor} tasks={tasks} donePct={donePct} onEntrada={picaEntrada} onSaida={picaSaida} onPausa={togglePausa} onReset={resetPonto} onToggleTask={toggleDone}/>}

        {tab==="tarefas"&&<>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:18}}>
            <div>
              <div style={{fontSize:10,color:"#333",letterSpacing:3,textTransform:"uppercase"}}>Tarefas</div>
              <div style={{fontSize:20,fontWeight:600,color:"#fff",marginTop:2}}>{donePct}% concluído</div>
            </div>
            {punch.entrada&&!punch.saida&&<div style={{textAlign:"right"}}><div style={{fontSize:10,color:"#4D96FF",letterSpacing:1}}>EM SERVIÇO</div><div style={{fontSize:15,color:"#fff",fontWeight:600}}>{diffLabel(workedMs)}</div></div>}
          </div>
          <div style={{display:"flex",gap:6,marginBottom:14}}>
            {[["all","Todas"],["pending","Pendentes"],["done","Concluídas"]].map(([v,l])=>(
              <button key={v} onClick={()=>setFilter(v)} style={{background:filter===v?"#161622":"transparent",border:`1px solid ${filter===v?"#2A2A3A":"#161620"}`,color:filter===v?"#fff":"#3A3A4A",padding:"5px 13px",borderRadius:20,fontSize:10,cursor:"pointer",fontFamily:"inherit",letterSpacing:1,transition:"all .15s"}}>{l}</button>
            ))}
          </div>
          <div style={{display:"flex",flexDirection:"column",gap:10}}>
            {filtered.length===0&&<div style={{color:"#2A2A3A",fontSize:12,padding:"30px 0",textAlign:"center"}}>Nenhuma tarefa</div>}
            {filtered.map(task=>(
              <TaskCard key={task.id} task={task} isRecording={recording===task.id} liveTranscript={recording===task.id?transcript:null}
                onToggleDone={()=>toggleDone(task.id)} onToggleAlarm={()=>toggleAlarm(task.id)} onDelete={()=>deleteTask(task.id)}
                onVoiceStart={()=>startVoice(task.id)} onVoiceStop={stopVoice}
                onNoteChange={v=>updateNote(task.id,v)} onFieldChange={(f,v)=>updateTask(task.id,f,v)}/>
            ))}
          </div>
          <button onClick={()=>setShowAdd(true)} style={{position:"fixed",bottom:28,right:28,width:50,height:50,borderRadius:"50%",background:"linear-gradient(135deg,#4D96FF,#6BCB77)",border:"none",cursor:"pointer",fontSize:24,color:"#fff",boxShadow:"0 6px 20px rgba(77,150,255,.35)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:10}}>+</button>
        </>}

        {tab==="crono"&&<ObraTab obraRows={obraRows} obraLog={obraLog} onToggle={obraToggle} onReset={obraReset} onField={obraField} onDeleteLog={deleteObraLog}/>}

        {tab==="historico"&&<HistoricoTab history={history} getWeekDays={getWeekDays} onExport={exportExcel} onClear={()=>setShowClear(true)}/>}
      </div>

      {/* MODAIS */}

      {/* Adicionar tarefa */}
      {showAdd&&(
        <Overlay onClose={()=>setShowAdd(false)}>
          <div style={{fontSize:10,color:"#3A3A4A",letterSpacing:3,marginBottom:16}}>NOVA TAREFA</div>
          <input autoFocus placeholder="Nome da tarefa…" value={newTask.text} onChange={e=>setNewTask(p=>({...p,text:e.target.value}))} onKeyDown={e=>e.key==="Enter"&&addTask()} style={IS}/>
          <div style={{marginTop:10}}>
            <div style={{fontSize:9,color:"#3A3A4A",marginBottom:4,letterSpacing:1}}>DATA</div>
            <input type="date" value={newTask.data} onChange={e=>setNewTask(p=>({...p,data:e.target.value}))} style={{...IS,colorScheme:"dark"}}/>
          </div>
          <div style={{display:"flex",gap:8,marginTop:10}}>
            <div style={{flex:1}}><div style={{fontSize:9,color:"#3A3A4A",marginBottom:4,letterSpacing:1}}>INÍCIO</div><input type="time" value={newTask.inicio} onChange={e=>setNewTask(p=>({...p,inicio:e.target.value}))} style={IS}/></div>
            <div style={{flex:1}}><div style={{fontSize:9,color:"#3A3A4A",marginBottom:4,letterSpacing:1}}>FIM</div><input type="time" value={newTask.fim} onChange={e=>setNewTask(p=>({...p,fim:e.target.value}))} style={IS}/></div>
          </div>
          <div style={{display:"flex",gap:7,marginTop:14}}>{COLORS.map(c=><div key={c} onClick={()=>setNewTask(p=>({...p,color:c}))} style={{width:22,height:22,borderRadius:"50%",background:c,cursor:"pointer",border:`3px solid ${newTask.color===c?"#fff":"transparent"}`,transition:"border .15s"}}/>)}</div>
          <button onClick={addTask} style={{marginTop:18,width:"100%",padding:11,background:"linear-gradient(90deg,#4D96FF,#6BCB77)",border:"none",borderRadius:10,color:"#fff",fontSize:12,fontFamily:"inherit",cursor:"pointer",fontWeight:600,letterSpacing:1}}>ADICIONAR</button>
        </Overlay>
      )}

      {/* Horários */}
      {showSchedule&&(
        <Overlay onClose={()=>setShowSchedule(false)}>
          <div style={{fontSize:10,color:"#3A3A4A",letterSpacing:3,marginBottom:16}}>HORÁRIOS DE PONTO</div>
          <div style={{fontSize:11,color:"#555",marginBottom:16,lineHeight:1.6}}>Avisos de <span style={{color:"#4D96FF"}}>10 em 10 min</span>, até 1h após cada horário.</div>
          <div style={{display:"flex",gap:10,marginBottom:14}}>
            {[["entradaHH","entradaMM","🏢 ENTRADA"],["saidaHH","saidaMM","🏠 SAÍDA"]].map(([hf,mf,lbl])=>(
              <div key={hf} style={{flex:1}}>
                <div style={{fontSize:9,color:"#3A3A4A",letterSpacing:2,marginBottom:6}}>{lbl}</div>
                <div style={{display:"flex",gap:6,alignItems:"center"}}>
                  <select value={scheduleSettings[hf]} onChange={e=>setScheduleSettings(p=>({...p,[hf]:e.target.value}))} style={{...IS,flex:1,padding:"8px"}}>
                    {Array.from({length:24},(_,i)=>pad(i)).map(h=><option key={h}>{h}</option>)}
                  </select>
                  <span style={{color:"#444"}}>:</span>
                  <select value={scheduleSettings[mf]} onChange={e=>setScheduleSettings(p=>({...p,[mf]:e.target.value}))} style={{...IS,flex:1,padding:"8px"}}>
                    {["00","10","15","20","30","45"].map(m=><option key={m}>{m}</option>)}
                  </select>
                </div>
              </div>
            ))}
          </div>
          <div style={{display:"flex",gap:8}}>
            <button onClick={()=>setScheduleSettings(p=>({...p,enabled:!p.enabled}))} style={{flex:1,background:scheduleSettings.enabled?"#1A1A22":"#1A2A3A",border:`1px solid ${scheduleSettings.enabled?"#2A2A3A":"#2A5A8A"}`,borderRadius:10,padding:"10px 0",cursor:"pointer",fontFamily:"inherit",color:scheduleSettings.enabled?"#555":"#4D96FF",fontSize:11,letterSpacing:1}}>
              {scheduleSettings.enabled?"🔕 DESATIVAR":"🔔 ATIVAR"}
            </button>
            <button onClick={()=>setShowSchedule(false)} style={{flex:1,background:"linear-gradient(90deg,#4D96FF,#6BCB77)",border:"none",borderRadius:10,padding:"10px 0",color:"#fff",fontSize:11,fontFamily:"inherit",cursor:"pointer",fontWeight:600,letterSpacing:1}}>GUARDAR</button>
          </div>
        </Overlay>
      )}

      {/* Limpar histórico */}
      {showClear&&(
        <Overlay onClose={()=>setShowClear(false)}>
          <div style={{textAlign:"center"}}>
            <div style={{fontSize:36,marginBottom:12}}>🗑</div>
            <div style={{fontSize:13,fontWeight:600,color:"#fff",marginBottom:8}}>Limpar todo o histórico?</div>
            <div style={{fontSize:11,color:"#555",marginBottom:24,lineHeight:1.6}}>Apaga permanentemente todo o histórico de ponto, tarefas e obras.<br/><span style={{color:"#FF6B6B"}}>Não pode ser desfeito.</span></div>
            <div style={{display:"flex",gap:10}}>
              <button onClick={()=>setShowClear(false)} style={{flex:1,padding:"11px 0",background:"#161620",border:"1px solid #2A2A3A",borderRadius:10,color:"#888",fontFamily:"inherit",fontSize:12,cursor:"pointer"}}>Cancelar</button>
              <button onClick={clearAll} style={{flex:1,padding:"11px 0",background:"#FF6B6B22",border:"1px solid #FF6B6B",borderRadius:10,color:"#FF6B6B",fontFamily:"inherit",fontSize:12,cursor:"pointer",fontWeight:600}}>LIMPAR TUDO</button>
            </div>
          </div>
        </Overlay>
      )}

      {/* Lembrete ponto */}
      {pontoReminder&&(
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,.85)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:90}}>
          <div style={{background:"#0D0D14",border:`1px solid ${pontoReminder.type==="entrada"?"#4D96FF55":"#6BCB7755"}`,borderRadius:20,padding:"28px 24px",maxWidth:300,width:"90%",textAlign:"center",animation:"alarmPulse 1.2s infinite"}}>
            <div style={{fontSize:36,marginBottom:8}}>{pontoReminder.type==="entrada"?"🏢":"🏠"}</div>
            <div style={{fontSize:9,color:"#444",letterSpacing:4,marginBottom:6}}>{pontoReminder.type==="entrada"?"LEMBRETE DE ENTRADA":"LEMBRETE DE SAÍDA"}</div>
            <div style={{fontSize:22,fontWeight:600,color:"#fff",marginBottom:6}}>{pontoReminder.type==="entrada"?`${scheduleSettings.entradaHH}:${scheduleSettings.entradaMM}`:`${scheduleSettings.saidaHH}:${scheduleSettings.saidaMM}`}</div>
            <div style={{fontSize:13,color:pontoReminder.diffMins===0?"#4D96FF":"#FF6B6B",marginBottom:16}}>{pontoReminder.diffMins===0?(pontoReminder.type==="entrada"?"Hora de entrar!":"Hora de sair!"):`${pontoReminder.diffMins} min de atraso · aviso ${pontoReminder.count}/${pontoReminder.maxCount}`}</div>
            <div style={{display:"flex",gap:8}}>
              <button onClick={()=>{setPontoReminder(null);pontoReminder.type==="entrada"?picaEntrada():picaSaida();}} style={{flex:1,background:pontoReminder.type==="entrada"?"#4D96FF22":"#6BCB7722",border:`1px solid ${pontoReminder.type==="entrada"?"#4D96FF":"#6BCB77"}`,borderRadius:10,padding:"10px 0",color:pontoReminder.type==="entrada"?"#4D96FF":"#6BCB77",fontSize:11,fontFamily:"inherit",cursor:"pointer",fontWeight:600}}>
                {pontoReminder.type==="entrada"?"▶ PICAR ENTRADA":"⏹ PICAR SAÍDA"}
              </button>
              <button onClick={()=>setPontoReminder(null)} style={{background:"#161620",border:"1px solid #2A2A3A",borderRadius:10,padding:"10px 14px",color:"#444",fontSize:11,fontFamily:"inherit",cursor:"pointer"}}>Ignorar</button>
            </div>
          </div>
        </div>
      )}

      {/* Alarme tarefa */}
      {activeAlarm&&(
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,.9)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:100}}>
          <div style={{background:"#0F0F16",border:"1px solid #FF6B6B44",borderRadius:20,padding:32,maxWidth:280,width:"90%",textAlign:"center",animation:"alarmPulse 1s infinite"}}>
            <div style={{fontSize:36,marginBottom:6}}>⏰</div>
            <div style={{fontSize:9,color:"#555",letterSpacing:4,marginBottom:6}}>ALARME</div>
            <div style={{fontSize:28,fontWeight:600,color:"#fff",marginBottom:4}}>{activeAlarm.inicio}</div>
            <div style={{fontSize:14,color:"#888",marginBottom:20}}>{activeAlarm.text}</div>
            <button onClick={()=>{setActiveAlarm(null);audioCtxRef.current?.close();}} style={{background:activeAlarm.color,border:"none",borderRadius:10,padding:"10px 28px",color:"#fff",fontSize:12,fontFamily:"inherit",cursor:"pointer",fontWeight:600,letterSpacing:1}}>DISPENSAR</button>
          </div>
        </div>
      )}
    </div>
  );
}

/* ════ PONTO TAB ════ */
function PontoTab({now,punch,paused,workedMs,progressPct,totalPausaMs,statusColor,tasks,donePct,onEntrada,onSaida,onPausa,onReset,onToggleTask}){
  return(
    <div>
      <div style={{fontSize:10,color:"#2A2A3A",letterSpacing:3,textTransform:"uppercase",marginBottom:20}}>{formatDatePT(now)}</div>
      <div style={{background:"#0D0D14",border:"1px solid #1C1C26",borderRadius:18,padding:"28px 24px",marginBottom:16}}>
        <div style={{display:"flex",alignItems:"center",gap:20,marginBottom:24}}>
          <div style={{position:"relative",width:80,height:80,flexShrink:0}}>
            <svg width="80" height="80" style={{transform:"rotate(-90deg)"}}>
              <circle cx="40" cy="40" r="34" fill="none" stroke="#1A1A22" strokeWidth="5"/>
              <circle cx="40" cy="40" r="34" fill="none" stroke={statusColor} strokeWidth="5" strokeDasharray={`${2*Math.PI*34}`} strokeDashoffset={`${2*Math.PI*34*(1-progressPct/100)}`} strokeLinecap="round" style={{transition:"stroke-dashoffset .5s ease"}}/>
            </svg>
            <div style={{position:"absolute",inset:0,display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center"}}>
              <div style={{fontSize:14,fontWeight:600,color:statusColor}}>{Math.round(progressPct)}%</div>
              <div style={{fontSize:8,color:"#333"}}>meta</div>
            </div>
          </div>
          <div>
            <div style={{fontSize:34,fontWeight:600,letterSpacing:-2,color:"#fff",lineHeight:1}}>{diffLabel(workedMs)}</div>
            <div style={{fontSize:10,color:"#3A3A4A",marginTop:4}}>trabalhado hoje</div>
            {totalPausaMs>0&&<div style={{fontSize:10,color:"#FFD93D",marginTop:2}}>⏸ pausa: {diffLabel(totalPausaMs)}</div>}
          </div>
        </div>
        {/* Timeline */}
        <div style={{display:"flex",gap:8,alignItems:"center",marginBottom:22}}>
          <TLItem label="Entrada" time={punch.entrada?`${String(punch.entrada.getHours()).padStart(2,"0")}:${String(punch.entrada.getMinutes()).padStart(2,"0")}`:"--:--"} color="#4D96FF" active={!!punch.entrada}/>
          <div style={{flex:1,height:2,background:punch.entrada&&!punch.saida?"#4D96FF44":"#181820",position:"relative"}}>
            {punch.entrada&&!punch.saida&&!paused&&<div style={{position:"absolute",right:0,top:-3,width:8,height:8,borderRadius:"50%",background:"#4D96FF",animation:"blink 1s infinite"}}/>}
          </div>
          <TLItem label="Saída" time={punch.saida?`${String(punch.saida.getHours()).padStart(2,"0")}:${String(punch.saida.getMinutes()).padStart(2,"0")}`:"--:--"} color="#6BCB77" active={!!punch.saida}/>
        </div>
        {/* Buttons */}
        <div style={{display:"flex",gap:8}}>
          {!punch.entrada&&<PBtn onClick={onEntrada} color="#4D96FF" label="PICAR ENTRADA" icon="▶"/>}
          {punch.entrada&&!punch.saida&&<><PBtn onClick={onPausa} color={paused?"#6BCB77":"#FFD93D"} label={paused?"RETOMAR":"PAUSA"} icon={paused?"▶":"⏸"}/><PBtn onClick={onSaida} color="#FF6B6B" label="PICAR SAÍDA" icon="⏹"/></>}
          {punch.saida&&<div style={{width:"100%",textAlign:"center"}}><div style={{color:"#6BCB77",fontSize:13,marginBottom:10}}>✓ Dia encerrado — {diffLabel(workedMs)}</div><button onClick={onReset} style={{background:"none",border:"1px solid #2A2A3A",borderRadius:8,color:"#3A3A4A",padding:"7px 18px",cursor:"pointer",fontSize:11,fontFamily:"inherit"}}>Novo dia</button></div>}
        </div>
      </div>
      {/* Tarefas do dia */}
      <div style={{background:"#0D0D14",border:"1px solid #1C1C26",borderRadius:14,padding:"16px 18px"}}>
        <div style={{fontSize:10,color:"#3A3A4A",letterSpacing:3,marginBottom:12}}>TAREFAS DE HOJE</div>
        {tasks.map(t=>(
          <div key={t.id} style={{display:"flex",alignItems:"center",gap:10,marginBottom:9,cursor:"pointer"}} onClick={()=>onToggleTask(t.id)}>
            <div style={{width:16,height:16,borderRadius:"50%",flexShrink:0,border:`2px solid ${t.done?t.color:"#2A2A3A"}`,background:t.done?t.color:"transparent",display:"flex",alignItems:"center",justifyContent:"center"}}>{t.done&&<span style={{fontSize:9,color:"#fff"}}>✓</span>}</div>
            <div style={{flex:1}}><span style={{fontSize:12,color:t.done?"#3A3A4A":"#aaa",textDecoration:t.done?"line-through":"none"}}>{t.text}</span></div>
            <div style={{fontSize:10,color:t.color,opacity:.7}}>{t.inicio}{t.fim?`→${t.fim}`:""}</div>
          </div>
        ))}
        <div style={{marginTop:12,height:2,background:"#181820",borderRadius:99}}><div style={{height:"100%",width:`${donePct}%`,background:"linear-gradient(90deg,#4D96FF,#6BCB77)",borderRadius:99,transition:"width .4s"}}/></div>
        <div style={{marginTop:5,fontSize:10,color:"#3A3A4A"}}>{tasks.filter(t=>t.done).length}/{tasks.length} concluídas</div>
      </div>
    </div>
  );
}

/* ════ HISTORICO TAB ════ */
function HistoricoTab({history,getWeekDays,onExport,onClear}){
  const weekDays=getWeekDays();
  const totalMs=history.filter(h=>weekDays.includes(h.date)).reduce((a,d)=>{
    const pm=(d.pausas||[]).reduce((x,p)=>x+(p.dur||0),0);
    return a+Math.max(0,(d.saida&&d.entrada?d.saida-d.entrada:0)-pm);
  },0);
  return(
    <div>
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:20}}>
        <div style={{fontSize:10,color:"#2A2A3A",letterSpacing:3,textTransform:"uppercase"}}>Histórico</div>
        <div style={{display:"flex",gap:8}}>
          <button onClick={onClear} style={{background:"#2A1A1A",border:"1px solid #5A2A2A",borderRadius:8,color:"#FF6B6B",fontSize:11,padding:"7px 12px",cursor:"pointer",fontFamily:"inherit"}}>🗑 Limpar</button>
          <button onClick={onExport} style={{background:"#1A3A1A",border:"1px solid #2A6A2A",borderRadius:8,color:"#6BCB77",fontSize:11,padding:"7px 12px",cursor:"pointer",fontFamily:"inherit"}}>⬇ Excel</button>
        </div>
      </div>
      {/* Semana resumo */}
      <div style={{background:"#0D0D14",border:"1px solid #1C1C26",borderRadius:14,padding:"18px 20px",marginBottom:18}}>
        <div style={{fontSize:10,color:"#3A3A4A",letterSpacing:3,marginBottom:14}}>ESTA SEMANA</div>
        <div style={{display:"flex",gap:24,marginBottom:16}}>
          <div><div style={{fontSize:26,fontWeight:600,color:"#4D96FF"}}>{diffLabel(totalMs)}</div><div style={{fontSize:10,color:"#3A3A4A"}}>total trabalhado</div></div>
          <div><div style={{fontSize:26,fontWeight:600,color:"#6BCB77"}}>{history.filter(h=>weekDays.includes(h.date)).length}d</div><div style={{fontSize:10,color:"#3A3A4A"}}>dias registados</div></div>
          <div><div style={{fontSize:26,fontWeight:600,color:"#FFD93D"}}>{Math.round((totalMs/(WORK_GOAL_MS*5))*100)}%</div><div style={{fontSize:10,color:"#3A3A4A"}}>meta semanal</div></div>
        </div>
        <div style={{display:"flex",gap:4}}>
          {weekDays.map(dk=>{
            const d=history.find(h=>h.date===dk);
            const pm=d?(d.pausas||[]).reduce((a,p)=>a+(p.dur||0),0):0;
            const pct=d?Math.min(100,(Math.max(0,(d.saida&&d.entrada?d.saida-d.entrada:0)-pm)/WORK_GOAL_MS)*100):0;
            const isToday=dk===dateKey(new Date());
            return(
              <div key={dk} style={{flex:1,display:"flex",flexDirection:"column",alignItems:"center",gap:4}}>
                <div style={{width:"100%",height:40,background:"#181820",borderRadius:4,overflow:"hidden",position:"relative"}}>
                  <div style={{position:"absolute",bottom:0,left:0,right:0,height:`${pct}%`,background:pct>=100?"#6BCB77":"#4D96FF",opacity:.8,transition:"height .4s"}}/>
                </div>
                <div style={{fontSize:8,color:isToday?"#4D96FF":"#2A2A3A"}}>{new Date(dk+"T12:00:00").toLocaleDateString("pt-PT",{weekday:"narrow"})}</div>
              </div>
            );
          })}
        </div>
      </div>
      {history.length===0&&<div style={{color:"#2A2A3A",fontSize:12,padding:"40px 0",textAlign:"center"}}>Ainda sem registos.<br/><span style={{color:"#1A1A24"}}>Pique o ponto no separador ⏱</span></div>}
      {[...history].reverse().map((day,i)=>{
        const pm=(day.pausas||[]).reduce((a,p)=>a+(p.dur||0),0);
        const worked=Math.max(0,(day.saida&&day.entrada?day.saida-day.entrada:0)-pm);
        const pct=Math.min(100,(worked/WORK_GOAL_MS)*100);
        const done=(day.tasks||[]).filter(t=>t.done);
        const pend=(day.tasks||[]).filter(t=>!t.done);
        const hhmm2=d=>d?`${String(new Date(d).getHours()).padStart(2,"0")}:${String(new Date(d).getMinutes()).padStart(2,"0")}`:"—";
        return(
          <div key={i} style={{background:"#0D0D14",border:"1px solid #1C1C26",borderRadius:12,padding:"14px 18px",marginBottom:10,animation:"fadeIn .3s ease"}}>
            <div style={{display:"flex",justifyContent:"space-between",marginBottom:10}}>
              <div><div style={{fontSize:12,color:"#fff",fontWeight:500}}>{day.date}</div><div style={{fontSize:10,color:"#3A3A4A",marginTop:2}}>{hhmm2(day.entrada)} → {hhmm2(day.saida)}{(day.pausas||[]).length>0&&<span style={{color:"#FFD93D"}}> · {day.pausas.length} pausa(s)</span>}</div></div>
              <div style={{textAlign:"right"}}><div style={{fontSize:18,fontWeight:600,color:pct>=100?"#6BCB77":"#4D96FF"}}>{diffLabel(worked)}</div><div style={{fontSize:9,color:"#3A3A4A"}}>{Math.round(pct)}% da meta</div></div>
            </div>
            <div style={{height:2,background:"#181820",borderRadius:99,marginBottom:10}}><div style={{height:"100%",width:`${pct}%`,background:pct>=100?"#6BCB77":"#4D96FF",borderRadius:99}}/></div>
            {(done.length>0||pend.length>0)&&(
              <div style={{display:"flex",gap:16}}>
                {done.length>0&&<div><div style={{fontSize:9,color:"#6BCB77",letterSpacing:2,marginBottom:5}}>CONCLUÍDAS</div>{done.map((t,j)=><div key={j} style={{fontSize:10,color:"#6BCB77",opacity:.7,marginBottom:2}}>✓ {t.text}</div>)}</div>}
                {pend.length>0&&<div><div style={{fontSize:9,color:"#FF6B6B",letterSpacing:2,marginBottom:5}}>PENDENTES</div>{pend.map((t,j)=><div key={j} style={{fontSize:10,color:"#FF6B6B",opacity:.7,marginBottom:2}}>✗ {t.text}</div>)}</div>}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

/* ════ OBRA TAB ════ */
function ObraTab({obraRows,obraLog,onToggle,onReset,onField,onDeleteLog}){
  const todayKey=dateKey(new Date());
  const todayLog=obraLog.filter(e=>e.date===todayKey);
  const pastLog=obraLog.filter(e=>e.date!==todayKey);
  const runningCount=obraRows.filter(r=>r.running).length;
  const msToHHMMSS=(ms)=>{if(!ms||ms<=0)return"00:00:00";const h=Math.floor(ms/3600000),m=Math.floor((ms%3600000)/60000),s=Math.floor((ms%60000)/1000);return`${pad(h)}:${pad(m)}:${pad(s)}`;};
  return(
    <div>
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:16}}>
        <div>
          <div style={{fontSize:10,color:"#2A2A3A",letterSpacing:3,textTransform:"uppercase"}}>Cronómetro de Obras</div>
          <div style={{fontSize:11,color:runningCount>0?"#C77DFF":"#555",marginTop:3}}>{runningCount>0?`● ${runningCount} obra${runningCount>1?"s":""} em curso`:"15 linhas disponíveis"}</div>
        </div>
      </div>
      <div style={{background:"#0D0D14",border:"1px solid #1C1C26",borderRadius:14,overflow:"hidden",marginBottom:20}}>
        <div style={{display:"grid",gridTemplateColumns:"28px 80px 1fr 130px 80px 52px",background:"#111118",borderBottom:"1px solid #1C1C26",padding:"8px 10px"}}>
          {["#","Nº Obra","Nome","Tipo","Tempo",""].map((h,i)=><div key={i} style={{fontSize:9,color:"#3A3A4A",letterSpacing:2,textAlign:i>=4?"center":"left"}}>{h}</div>)}
        </div>
        {obraRows.map((row,idx)=>{
          const tipoColor=row.tipo==="estrutura"?"#4D96FF":"#FF9F45";
          return(
            <div key={row.id} style={{display:"grid",gridTemplateColumns:"28px 80px 1fr 130px 80px 52px",background:row.running?`${tipoColor}0A`:idx%2===0?"#0D0D14":"#0B0B11",borderBottom:"1px solid #131318",padding:"7px 10px",alignItems:"center",transition:"background .2s"}}>
              <div style={{fontSize:10,color:"#2A2A3A",textAlign:"center"}}>{idx+1}</div>
              <input value={row.numObra} onChange={e=>onField(row.id,"numObra",e.target.value)} placeholder="000" style={{background:"transparent",border:"none",borderBottom:`1px solid ${row.numObra?"#2A2A3A":"#161620"}`,color:"#DEDDD5",fontSize:11,fontFamily:"inherit",outline:"none",width:"100%",padding:"2px 4px"}}/>
              <input value={row.nome} onChange={e=>onField(row.id,"nome",e.target.value)} placeholder="Nome da obra…" style={{background:"transparent",border:"none",borderBottom:`1px solid ${row.nome?"#2A2A3A":"#161620"}`,color:"#DEDDD5",fontSize:11,fontFamily:"inherit",outline:"none",width:"100%",padding:"2px 6px"}}/>
              <div style={{display:"flex",gap:4}}>
                {[["estrutura","Estrutura"],["revestimentos","Revestim."]].map(([val,lbl])=>(
                  <button key={val} onClick={()=>onField(row.id,"tipo",val)} style={{flex:1,fontSize:9,padding:"4px 2px",background:row.tipo===val?`${val==="estrutura"?"#4D96FF":"#FF9F45"}22`:"transparent",border:`1px solid ${row.tipo===val?(val==="estrutura"?"#4D96FF":"#FF9F45"):"#1E1E2A"}`,borderRadius:5,color:row.tipo===val?(val==="estrutura"?"#4D96FF":"#FF9F45"):"#2A2A3A",cursor:"pointer",fontFamily:"inherit",transition:"all .15s"}}>{lbl}</button>
                ))}
              </div>
              <div style={{fontSize:12,fontWeight:600,textAlign:"center",color:row.running?tipoColor:row.elapsed>0?"#FFD93D":"#2A2A3A",fontVariantNumeric:"tabular-nums",animation:row.running?"blink 2s infinite":"none"}}>{msToHHMMSS(row.elapsed)}</div>
              <div style={{display:"flex",gap:3,justifyContent:"center"}}>
                <button onClick={()=>onToggle(row.id)} style={{width:24,height:24,borderRadius:5,border:"none",cursor:"pointer",background:row.running?"#FF6B6B22":"#6BCB7722",color:row.running?"#FF6B6B":"#6BCB77",fontSize:12,display:"flex",alignItems:"center",justifyContent:"center"}}>{row.running?"⏹":"▶"}</button>
                {row.elapsed>0&&!row.running&&<button onClick={()=>onReset(row.id)} style={{width:24,height:24,borderRadius:5,border:"none",cursor:"pointer",background:"#1C1C26",color:"#444",fontSize:11,display:"flex",alignItems:"center",justifyContent:"center"}}>↺</button>}
              </div>
            </div>
          );
        })}
      </div>
      {todayLog.length>0&&(
        <div style={{background:"#0D0D14",border:"1px solid #1C1C26",borderRadius:14,padding:"14px 16px",marginBottom:16}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:10}}>
            <div style={{fontSize:10,color:"#3A3A4A",letterSpacing:3}}>HOJE</div>
            <div style={{fontSize:12,color:"#C77DFF",fontWeight:600}}>{diffLabel(todayLog.reduce((a,e)=>a+e.durationMs,0))}</div>
          </div>
          {todayLog.map(e=><ObraLogEntry key={e.id} entry={e} onDelete={()=>onDeleteLog(e.id)}/>)}
        </div>
      )}
      {pastLog.length>0&&(
        <div>
          <div style={{fontSize:10,color:"#2A2A3A",letterSpacing:3,marginBottom:8}}>ANTERIORES</div>
          {pastLog.map(e=><ObraLogEntry key={e.id} entry={e} onDelete={()=>onDeleteLog(e.id)}/>)}
        </div>
      )}
    </div>
  );
}

function ObraLogEntry({entry,onDelete}){
  const tipoColor=entry.tipo==="estrutura"?"#4D96FF":"#FF9F45";
  return(
    <div style={{display:"flex",alignItems:"center",gap:10,background:"#090910",border:"1px solid #1C1C26",borderLeft:`3px solid ${tipoColor}`,borderRadius:8,padding:"8px 12px",marginBottom:6,animation:"fadeIn .2s ease"}}>
      <div style={{flex:"0 0 60px",fontSize:11,color:tipoColor,fontWeight:600}}>{entry.numObra||"—"}</div>
      <div style={{flex:1,minWidth:0}}>
        <div style={{fontSize:11,color:"#DEDDD5",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{entry.nome||"Sem nome"}</div>
        <div style={{fontSize:9,color:"#3A3A4A",marginTop:2}}>{entry.date} · {entry.startTime||"—"}→{entry.endTime||"—"} · {entry.tipo==="estrutura"?"Estrutura":"Revestimentos"}</div>
      </div>
      <div style={{fontSize:12,color:tipoColor,fontWeight:600,flexShrink:0}}>{diffLabel(entry.durationMs)}</div>
      <button onClick={onDelete} style={{background:"none",border:"none",cursor:"pointer",fontSize:14,padding:"3px 4px",borderRadius:5,flexShrink:0}}>🗑</button>
    </div>
  );
}

/* ════ TASK CARD ════ */
function TaskCard({task,isRecording,liveTranscript,onToggleDone,onToggleAlarm,onDelete,onVoiceStart,onVoiceStop,onNoteChange,onFieldChange}){
  const [expanded,setExpanded]=useState(false);
  const [editNote,setEditNote]=useState(false);
  const [noteVal,setNoteVal]=useState(task.note);
  const dur=task.inicio&&task.fim?msDiff(task.inicio,task.fim):0;
  return(
    <div style={{background:task.done?"#0B0B10":"#0D0D14",border:`1px solid ${task.done?"#161620":"#1C1C26"}`,borderLeft:`3px solid ${task.done?"#1E1E26":task.color}`,borderRadius:12,padding:"13px 15px",opacity:task.done?.55:1,transition:"all .2s"}}>
      <div style={{display:"flex",alignItems:"center",gap:9}}>
        <div onClick={onToggleDone} style={{width:19,height:19,borderRadius:"50%",flexShrink:0,border:`2px solid ${task.done?task.color:"#2A2A3A"}`,background:task.done?task.color:"transparent",cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",transition:"all .15s"}}>{task.done&&<span style={{color:"#fff",fontSize:10}}>✓</span>}</div>
        <div style={{flex:1,minWidth:0}}>
          <div style={{fontSize:13,color:task.done?"#3A3A4A":"#DEDDD5",textDecoration:task.done?"line-through":"none",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{task.text}</div>
          <div style={{fontSize:10,color:task.color,opacity:.7,marginTop:2}}>
            {task.data&&<span style={{marginRight:6}}>{new Date(task.data+"T12:00:00").toLocaleDateString("pt-PT",{day:"2-digit",month:"2-digit",year:"numeric"})}</span>}
            {task.inicio||"—"}{task.fim?` → ${task.fim}`:""}{dur>0?` · ${diffLabel(dur)}`:""}{task.note?" · 📝":""}
          </div>
        </div>
        <div style={{display:"flex",gap:2}}>
          <IBtn onClick={onToggleAlarm}>{task.alarmSet?"🔔":"🔕"}</IBtn>
          <IBtn onClick={()=>setExpanded(e=>!e)}>✏️</IBtn>
          <IBtn onClick={onDelete}>🗑</IBtn>
        </div>
      </div>
      {expanded&&(
        <div style={{marginTop:12,paddingTop:12,borderTop:"1px solid #181820",animation:"fadeIn .2s ease"}}>
          <div style={{marginBottom:10}}>
            <div style={{fontSize:9,color:"#3A3A4A",letterSpacing:2,marginBottom:4}}>DATA</div>
            <input type="date" value={task.data||""} onChange={e=>onFieldChange("data",e.target.value)} style={{...IS,fontSize:12,padding:"7px 10px",colorScheme:"dark"}}/>
          </div>
          <div style={{display:"flex",gap:8,marginBottom:10}}>
            <div style={{flex:1}}><div style={{fontSize:9,color:"#3A3A4A",letterSpacing:2,marginBottom:4}}>INÍCIO</div><input type="time" value={task.inicio} onChange={e=>onFieldChange("inicio",e.target.value)} style={{...IS,fontSize:12,padding:"7px 10px"}}/></div>
            <div style={{flex:1}}><div style={{fontSize:9,color:"#3A3A4A",letterSpacing:2,marginBottom:4}}>FIM</div><input type="time" value={task.fim} onChange={e=>onFieldChange("fim",e.target.value)} style={{...IS,fontSize:12,padding:"7px 10px"}}/></div>
            {dur>0&&<div style={{display:"flex",flexDirection:"column",justifyContent:"flex-end",paddingBottom:2}}><div style={{fontSize:9,color:"#3A3A4A",letterSpacing:2,marginBottom:4}}>DURAÇÃO</div><div style={{padding:"7px 12px",background:"#111118",borderRadius:8,border:"1px solid #1C1C26",fontSize:12,color:task.color}}>{diffLabel(dur)}</div></div>}
          </div>
          {editNote?(<div><textarea autoFocus value={noteVal} onChange={e=>setNoteVal(e.target.value)} rows={3} style={{...IS,resize:"none",width:"100%",fontSize:11}}/><button onClick={()=>{onNoteChange(noteVal);setEditNote(false);}} style={{marginTop:5,padding:"5px 13px",background:task.color,border:"none",borderRadius:7,color:"#fff",cursor:"pointer",fontFamily:"inherit",fontSize:10}}>Guardar</button></div>
          ):(<div onClick={()=>{setNoteVal(task.note);setEditNote(true);}} style={{background:"#090910",borderRadius:7,padding:"7px 10px",fontSize:11,color:task.note?"#888":"#2A2A3A",cursor:"text",border:"1px solid #181820",minHeight:32}}>{liveTranscript?<span style={{color:task.color}}>{liveTranscript}…</span>:(task.note||"Clique para nota…")}</div>)}
          <div style={{display:"flex",alignItems:"center",gap:7,marginTop:8}}>
            <button onClick={isRecording?onVoiceStop:onVoiceStart} style={{display:"flex",alignItems:"center",gap:5,background:isRecording?"#FF6B6B18":"#161620",border:`1px solid ${isRecording?"#FF6B6B":"#2A2A3A"}`,borderRadius:20,padding:"5px 13px",cursor:"pointer",color:isRecording?"#FF6B6B":"#444",fontSize:10,fontFamily:"inherit"}}>
              <span style={{width:6,height:6,borderRadius:"50%",background:isRecording?"#FF6B6B":"#3A3A4A",display:"inline-block",animation:isRecording?"blink .8s infinite":"none"}}/>
              {isRecording?"Parar":"Nota por voz"}
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

/* ════ HELPERS ════ */
function TLItem({label,time,color,active}){return(<div style={{textAlign:"center",minWidth:50}}><div style={{width:9,height:9,borderRadius:"50%",margin:"0 auto 3px",background:active?color:"#181820",border:`2px solid ${active?color:"#2A2A3A"}`,boxShadow:active?`0 0 7px ${color}88`:"none"}}/><div style={{fontSize:8,color:"#3A3A4A",letterSpacing:1}}>{label}</div><div style={{fontSize:11,color:active?color:"#2A2A3A",fontWeight:500}}>{time}</div></div>);}
function PBtn({onClick,color,label,icon}){return(<button onClick={onClick} style={{flex:1,padding:"11px 8px",background:`${color}15`,border:`1px solid ${color}44`,borderRadius:10,cursor:"pointer",color,fontFamily:"inherit",fontSize:11,fontWeight:600,letterSpacing:1,display:"flex",alignItems:"center",justifyContent:"center",gap:6,transition:"all .15s"}} onMouseEnter={e=>e.currentTarget.style.background=`${color}25`} onMouseLeave={e=>e.currentTarget.style.background=`${color}15`}><span style={{fontSize:14}}>{icon}</span>{label}</button>);}
function IBtn({onClick,children}){return(<button onClick={onClick} style={{background:"none",border:"none",cursor:"pointer",fontSize:14,padding:"3px 4px",borderRadius:5}} onMouseEnter={e=>e.currentTarget.style.background="#161620"} onMouseLeave={e=>e.currentTarget.style.background="none"}>{children}</button>);}
function Btn({onClick,color,bg,border,children}){return(<button onClick={onClick} style={{background:bg||"#1A1A22",border:`1px solid ${border||"#2A2A3A"}`,borderRadius:7,color,fontSize:11,padding:"5px 9px",cursor:"pointer",fontFamily:"inherit"}}>{children}</button>);}
function Overlay({onClose,children}){return(<div onClick={onClose} style={{position:"fixed",inset:0,background:"rgba(0,0,0,.75)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:50}}><div onClick={e=>e.stopPropagation()} style={{background:"#0D0D14",border:"1px solid #1C1C26",borderRadius:18,padding:26,width:"90%",maxWidth:340}}>{children}</div></div>);}

const IS={width:"100%",background:"#090910",border:"1px solid #1C1C26",borderRadius:9,padding:"9px 12px",color:"#DEDDD5",fontSize:13,fontFamily:"inherit",outline:"none"};
