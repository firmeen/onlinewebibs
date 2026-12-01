import { createCliRenderer } from "@opentui/core";
import { createRoot, useKeyboard, useTerminalDimensions } from "@opentui/react";
import React, { useEffect, useId, useRef, useState, createContext, useContext } from "react";
import type { ReactNode } from "react";

type Mode = "main" | "query" | "job";
type RecordValue = Record<string, unknown>;
type Config = {workers: string; years_per_request: string; members_per_request: string; timeout: string; delay: string; scope: string[]};
type Field = {id:string;caption:string;type:string;group:string;folder:string;status:string;source:string;mapping_key:string;mdx?:string;mapping_reason?:string;selectable:boolean};
type Cube = {key:string;category:string;category_label:string;year_type:string;year_label:string;availability:string;catalog_ready:boolean;fields: {total:number;verified:number;mapped:number;unverified:number;unsupported:number;selectable:number}|null;inventory:{hierarchies_total:number|null;hierarchies_complete:number|null;members_saved:number|null;members_expected:number|null}};
type QueryConfig = {code:string;cube_type:string;workers:number;x_chunk:number;y_chunk:number;selection_ids?:{x:string[];y:string[];measures:string[]}};
type Job = {id:string;job_id:string;status:string;live_status:string;config:Config;preparation_id:string|null;error?:string};
type SavedQuery = {id:string;config:QueryConfig};
type Lists = {queries:SavedQuery[];jobs:Job[];query_revision:string;job_revision:string};
type Overview = {cubes:Cube[];inventory_error?:string};
type Auth = {jwt:{status:string;issued:string;expires:string;lifetime:string;expires_at:number|null;issued_at:number|null;refresh_count:number;last_refresh_at:number|null};cookie:{status:string;configured:boolean;last_check_at:number|null};auth:{state:string;relogin_count:number;attempts:number;failures:number;last_login_at:number|null;next_retry_at:number|null;last_failure:string};credentials_revision:string;output_dir:string};
type Progress = {state?:string;job_id?:string;cube?:string;message?:string;cells_covered?:number;cells_planned?:number;workers?:number;requests_running?:number;speed?:number;eta?:number|null;jobs_done?:number;jobs_total?:number;failed?:number;splits?:number;current?:number;total?:number;export?:{status:string;rows?:number;files?:number}};
type Operation = {id:string|null;kind:string;busy:boolean;progress:Progress;last_result?:{state:string;error?:string;errors?:string[]};can_force_stop:boolean};
type Snapshot = Lists & {auth:Auth;overview:Overview;operation:Operation};
type Draft = {category:string;year_type:string;catalog_revision:string;rows:string[];columns:string[];measures:string[];workers:string;x_chunk:string;y_chunk:string};
type FieldPage = {cube:string;catalog_revision:string;fields:Field[];next_cursor:number|null;year_hierarchy?:string;availability:string;summary:NonNullable<Cube["fields"]>};
type JobInitial = {defaults:Config;initial_config:Config;original_job:Job|null;scope_locked:boolean;revision:string;available_cubes:Cube[];adoptable_plans:{preparation_id:string;config:Config;job_id?:string}[]};
type Message = {version:number;type:"response"|"event";id?:string;name:string;payload:unknown;sequence?:number};
type Failure = {code:string;message:string;details?:{confirmation?:string}};
class BackendError extends Error { constructor(public failure:Failure){super(failure.message)} }
const palette = {bg:"#0c1219",surface:"#16212c",line:"#30414f",text:"#dce5e9",muted:"#91a4b5",accent:"#8cc7e1",primary:"#287f73",selected:"#28577a",danger:"#813e46",warning:"#dfba77",good:"#75cca5",secondary:"#263d50"};
const statusLabels:Record<string,string>={AVAILABLE:"พร้อมใช้งาน",NOT_AVAILABLE:"ไม่มีข้อมูล",UNKNOWN:"ยังไม่ทราบ",VERIFIED:"ตรวจสอบแล้ว",MAPPED:"จับคู่แล้ว",UNVERIFIED:"ยังไม่ตรวจสอบ",UNSUPPORTED:"ไม่รองรับ",READY:"พร้อม",PENDING:"รอเตรียม",RUNNING:"กำลังทำงาน",COMPLETED:"สำเร็จ",PARTIAL:"สำเร็จบางส่วน",FAILED:"ไม่สำเร็จ",STOPPING:"กำลังหยุด",STOPPED:"หยุดแล้ว",WAITING_AUTH:"รอยืนยันตัวตน",VALID:"ใช้งานได้",EXPIRED:"หมดอายุ",MISSING:"ไม่มีค่า",IDLE:"พร้อม",STARTING:"กำลังเริ่ม",EXPORTING:"ส่งออก",ERROR:"ผิดพลาด"};
const label=(v:unknown)=>statusLabels[String(v)]??String(v??"—");
const count=(v:unknown)=>v===null||v===undefined?"—":typeof v==="number"?v.toLocaleString("en-US"):String(v);
const fraction=(a:unknown,b:unknown)=>count(a)+"/"+count(b);
const duration=(n:number|null|undefined)=>n===null||n===undefined||!Number.isFinite(n)?"—":[Math.floor(Math.max(0,n)/3600),Math.floor(Math.max(0,n)%3600/60),Math.floor(Math.max(0,n)%60)].map(v=>String(v).padStart(2,"0")).join(":");
const stamp=(n:number|null|undefined)=>n?new Date(n*1000).toLocaleString("th-TH"):"—";
const years=["FY","UY","AY"];
const yearLabels:Record<string,string>={FY:"ปีบัญชี",UY:"ปีรับประกัน",AY:"ปีอุบัติเหตุ"};
const strConfig=(c:Config):Config=>({...c,workers:String(c.workers),years_per_request:String(c.years_per_request),members_per_request:String(c.members_per_request),timeout:String(c.timeout),delay:String(c.delay),scope:[...c.scope]});
const opts:Record<string,string>={};
for(let i=2;i<process.argv.length;i+=2)opts[process.argv[i].replace(/^--/,"")]=process.argv[i+1]??"";
const mode=(opts.mode||"main") as Mode;
const MAX_LINE=16*1024*1024;
class PythonBridge {
  private child:ReturnType<typeof Bun.spawn>|null=null;
  private pending=new Map<string,{resolve:(v:unknown)=>void;reject:(e:Error)=>void;timer:ReturnType<typeof setTimeout>}>();
  private listeners=new Set<(m:Message)=>void>();
  private ready=false;
  private closing=false;
  private sequence=0;
  private failure:string|null=null;
  private writer:import("bun").FileSink|null=null;
  subscribe(fn:(m:Message)=>void){this.listeners.add(fn);return()=>{this.listeners.delete(fn)}}
  private emit(m:Message){for(const fn of this.listeners)fn(m)}
  async start(){
    const root=opts["project-root"];
    const args=[opts.python,root+"/oic_collector.py","--ui-backend","--selection-file",opts["selection-file"],"--jobs-file",opts["jobs-file"],"--category",opts.category||"MV"];
    if(mode==="query")args.push("--designer");
    if(mode==="job")args.push("--job-designer");
    if(opts["edit-job"])args.push("--edit-job",opts["edit-job"]);
    const p=Bun.spawn(args,{cwd:root,stdin:"pipe",stdout:"pipe",stderr:"ignore",env:{...process.env,PYTHONUTF8:"1",PYTHONUNBUFFERED:"1"}});
    this.child=p;
    this.writer=p.stdin;
    void this.consume(p.stdout);
    void p.exited.then(code=>{if(!this.closing)this.fail("Python backend exited ("+code+")")});
    const deadline=Date.now()+30000;
    while(!this.ready&&!this.failure&&Date.now()<deadline)await Bun.sleep(25);
    if(!this.ready)throw new Error(this.failure||"Backend handshake timed out");
  }
  private fail(message:string){
    this.failure=message;
    this.ready=false;
    for(const x of this.pending.values()){clearTimeout(x.timer);x.reject(new Error(message))}
    this.pending.clear();
    this.emit({version:1,type:"event",name:"system.error",payload:{message}});
    // EOF asks Python to stop its owned operation safely.
    try{this.writer?.end()}catch{}
  }
  private async consume(stream:ReadableStream<Uint8Array>){
    const reader=stream.getReader(), decoder=new TextDecoder("utf-8",{fatal:true});let buf="";
    try{
      while(true){
        const {done,value}=await reader.read();
        if(done)break;
        buf+=decoder.decode(value,{stream:true});
        let i:number;
        while((i=buf.indexOf("\n"))>=0){
          const line=buf.slice(0,i);buf=buf.slice(i+1);
          if(Buffer.byteLength(line)>MAX_LINE)throw new Error("Oversized backend message");
          const m=JSON.parse(line) as Message;
          if(m.version!==1)throw new Error("Protocol mismatch");
          if(m.type==="response"){
            const pending=this.pending.get(m.id??"");if(!pending)continue;
            this.pending.delete(m.id!);clearTimeout(pending.timer);
            const r=m.payload as {ok:boolean;result:unknown;error:Failure};
            if(r.ok)pending.resolve(r.result);else pending.reject(new BackendError(r.error));
          }else if(m.type==="event"){
            if(typeof m.sequence!=="number"||m.sequence<=this.sequence)throw new Error("Invalid event sequence");
            this.sequence=m.sequence;
            if(m.name==="system.ready")this.ready=true;
            if(m.name==="system.error")this.failure=(m.payload as {message:string}).message;
            this.emit(m);
          }else throw new Error("Invalid backend message");
        }
        if(Buffer.byteLength(buf)>MAX_LINE)throw new Error("Oversized backend message");
      }
      if(!this.closing)this.fail("Backend connection closed");
    }catch{if(!this.closing)this.fail("Backend protocol stream failed")}
    finally{reader.releaseLock()}
  }
  command<T=unknown>(name:string,payload:RecordValue={}):Promise<T>{
    if(!this.ready||!this.writer)return Promise.reject(new Error(this.failure||"Backend not ready"));
    const id=crypto.randomUUID(),line=JSON.stringify({version:1,type:"command",id,name,payload})+"\n";
    if(Buffer.byteLength(line)>262144)return Promise.reject(new Error("Command too large"));
    return new Promise<T>((resolve,reject)=>{
      const timer=setTimeout(()=>{this.pending.delete(id);reject(new Error("Response timeout; reload state before retry"))},30000);
      this.pending.set(id,{resolve:v=>resolve(v as T),reject,timer});
      try{this.writer!.write(line);this.writer!.flush()}catch(e){clearTimeout(timer);this.pending.delete(id);reject(e)}
    })
  }
  async close(){
    if(this.closing)return;
    this.closing=true;
    if(this.ready)try{await this.command("system.shutdown")}catch{}
    try{this.writer?.end()}catch{}
    await this.child?.exited;
  }
}
const bridge=new PythonBridge();
const renderer=await createCliRenderer({exitOnCtrlC:false,useMouse:true});
const root=createRoot(renderer);
let exiting=false;
async function closeApp(){if(exiting)return;exiting=true;await bridge.close();root.unmount();renderer.destroy();process.exit(0)}
process.on("SIGINT",()=>{void closeApp()});
process.on("SIGTERM",()=>{void closeApp()});

function useLayout(){const {width,height}=useTerminalDimensions();return {width,height,compact:width<100||height<30,expanded:width>=150&&height>=42}}
type FocusEntry={id:string;run:()=>void};
type FocusContextValue={focused:string;register:(entry:FocusEntry)=>()=>void;focus:(id:string)=>void;modal:string|null;registerModal:(id:string)=>()=>void};
const FocusContext=createContext<FocusContextValue>({focused:"",register:()=>()=>{},focus:()=>{},modal:null,registerModal:()=>()=>{}});
function FocusScope({children}:{children:ReactNode}){
  const [focused,setFocused]=useState("");
  const [modals,setModals]=useState<string[]>([]);
  const modal=modals.at(-1)??null;
  const registerModal=useRef((id:string)=>{setModals(old=>[...old,id]);setFocused(id+"-no");return()=>setModals(old=>old.filter(v=>v!==id))}).current;
  const entries=useRef(new Map<string,FocusEntry>());
  const register=useRef((e:FocusEntry)=>{entries.current.set(e.id,e);return()=>{entries.current.delete(e.id)}}).current;
  useKeyboard(key=>{
    if(key.name==="tab"){
      const ids=[...entries.current.keys()].filter(id=>!modal||id.startsWith(modal+"-"));if(!ids.length)return;
      const i=ids.indexOf(focused);setFocused(ids[(i+(key.shift?-1:1)+ids.length)%ids.length]);
    }else if((key.name==="return"||key.name==="space")&&focused&&!focused.startsWith("input-")&&(!modal||focused.startsWith(modal+"-"))){
      entries.current.get(focused)?.run();
    }
  });
  return <FocusContext.Provider value={{focused,register,focus:setFocused,modal,registerModal}}>{children}</FocusContext.Provider>
}
function Button({id,label:caption,onPress,disabled=false,selected=false,danger=false,primary=false,flex=1,height=3}:{id:string;label:string;onPress:()=>void;disabled?:boolean;selected?:boolean;danger?:boolean;primary?:boolean;flex?:number;height?:number}){
  const ctx=useContext(FocusContext),ref=useRef(onPress);ref.current=onPress;
  disabled=disabled||Boolean(ctx.modal&&!id.startsWith(ctx.modal+"-")&&id!=="stop"&&id!=="query-stop");
  useEffect(()=>disabled?undefined:ctx.register({id,run:()=>ref.current()}),[id,disabled,ctx.register]);
  const active=ctx.focused===id, color=disabled?"#202a32":danger?palette.danger:selected?palette.selected:primary?palette.primary:palette.secondary;
  return <box flexGrow={flex} flexBasis={flex?0:"auto"} flexShrink={1} minWidth={5} height={height} backgroundColor={color}
    border={height>1} borderColor={active?palette.accent:palette.line} justifyContent="center" alignItems="center"
    onMouseDown={()=>{if(!disabled){ctx.focus(id);onPress()}}}>
    <text fg={disabled?palette.muted:palette.text} wrapMode="none" truncate textAlign="center">{caption}</text>
  </box>
}
function InputField({id,caption,value,onChange,width,disabled=false}:{id:string;caption:string;value:string;onChange:(s:string)=>void;width?:number;disabled?:boolean}){
  const ctx=useContext(FocusContext),fid="input-"+id;
  disabled=disabled||Boolean(ctx.modal);
  useEffect(()=>disabled?undefined:ctx.register({id:fid,run:()=>{}}),[fid,disabled,ctx.register]);
  return <box flexDirection="column" flexGrow={1} minWidth={8} width={width}>
    <text fg={palette.muted}>{caption}</text>
    <box height={3} border borderColor={ctx.focused===fid?palette.accent:palette.line} onMouseDown={()=>{if(!disabled)ctx.focus(fid)}}>
      {disabled?<text fg={palette.muted}>{value}</text>:<input value={value} focused={ctx.focused===fid} onInput={onChange}/>}
    </box>
  </box>
}
function Panel({title,children,flex=0}:{title:string;children:ReactNode;flex?:number}){
  return <box border borderColor={palette.line} flexDirection="column" paddingLeft={1} paddingRight={1} flexGrow={flex} flexShrink={1} minHeight={0}>
    <text fg={palette.accent}>{title}</text>{children}
  </box>
}
function Row({children}:{children:ReactNode}){return <box flexDirection="row" gap={1} flexShrink={0}>{children}</box>}
function Bar({value,max}:{value:number;max:number}){const p=max>0?Math.min(100,Math.max(0,value/max*100)):0;return <box flexDirection="row" height={1}><box backgroundColor="#273542" flexGrow={1} height={1}><box backgroundColor={palette.primary} width={(p+"%") as `${number}%`} height={1}/></box><text fg={palette.text}> {max>0?p.toFixed(2)+"%":"—"}</text></box>}
function Header({title,children}:{title:string;children?:ReactNode}){return <Row><box flexGrow={1}><text fg={palette.accent}>{title}</text></box>{children}</Row>}
function useCommand(){
  const [error,setError]=useState(""),[pending,setPending]=useState(false);
  const pendingRef=useRef(false);
  async function run<T>(name:string,p:RecordValue={},handle?:(e:BackendError)=>Promise<T|undefined>):Promise<T|undefined>{
    if(pendingRef.current)return;
    pendingRef.current=true;setPending(true);setError("");
    try{return await bridge.command<T>(name,p)}catch(e){
      if(e instanceof BackendError&&handle){try{return await handle(e)}catch(inner){setError(String(inner));return}}
      setError(e instanceof Error?e.message:String(e));
    }finally{pendingRef.current=false;setPending(false)}
  }
  return {run,error,pending,setError}
}
type Confirm={message:string;action:()=>void};
function ConfirmPanel({confirm,onCancel}:{confirm:Confirm;onCancel:()=>void}){
  const id="confirm-"+useId(),ctx=useContext(FocusContext);
  useEffect(()=>ctx.registerModal(id),[id,ctx.registerModal]);
  useKeyboard(k=>{if(k.name==="escape"&&ctx.modal===id)onCancel()});
  return <Panel title="ยืนยันการดำเนินการ"><text fg={palette.warning}>{confirm.message}</text><Row>
    <Button id={id+"-no"} label="ยกเลิก" onPress={onCancel}/><Button id={id+"-yes"} label="ยืนยัน" primary onPress={()=>{onCancel();confirm.action()}}/>
  </Row></Panel>
}
function AuthPanel({auth,busy,offline,onAuth}:{auth:Auth;busy:boolean;offline:boolean;onAuth:()=>void}){
  const layout=useLayout();const [now,setNow]=useState(Date.now()/1000);
  useEffect(()=>{const t=setInterval(()=>setNow(Date.now()/1000),1000);return()=>clearInterval(t)},[]);
  const remaining=auth.jwt.expires_at?duration(auth.jwt.expires_at-now):"—";
  const allow=!offline&&(!busy||["WAITING_AUTH","AUTH_RETRY_WAIT"].includes(auth.auth.state));
  if(layout.compact)return <Row><box flexGrow={1}><text fg={palette.good}>JWT {label(auth.jwt.status)} {remaining} | Cookie {label(auth.cookie.status)} | {label(auth.auth.state)}</text></box><Button id="auth" label="ยืนยันตัวตน" height={1} disabled={!allow} onPress={onAuth}/></Row>
  return <Row><box flexGrow={1} flexBasis={0}><Panel title="BEARER JWT"><text fg={auth.jwt.status==="VALID"?palette.good:palette.warning}>{label(auth.jwt.status)} | {remaining}</text><text fg={palette.muted}>หมดอายุ {auth.jwt.expires} | ต่ออายุ {auth.jwt.refresh_count}</text></Panel></box>
    <box flexGrow={1} flexBasis={0}><Panel title="COOKIE SESSION"><text fg={auth.cookie.status==="VALID"?palette.good:palette.warning}>{label(auth.cookie.status)}</text><text fg={palette.muted}>ตรวจล่าสุด {stamp(auth.cookie.last_check_at)}</text></Panel></box>
    <box flexGrow={1} flexBasis={0}><Panel title="การยืนยันตัวตน"><text>{label(auth.auth.state)} | ครั้ง {auth.auth.attempts} | ไม่สำเร็จ {auth.auth.failures}</text><Button id="auth" label="ยืนยันตัวตน" height={1} primary disabled={!allow} onPress={onAuth}/></Panel></box></Row>
}
function CatalogTable({overview}:{overview:Overview}){
  const {compact,expanded}=useLayout();const cubes=overview.cubes;
  const categories=[...new Set(cubes.map(v=>v.category))];
  const [category,setCategory]=useState(categories[0]??"AH");
  const totals=cubes.reduce((a,v)=>({fields:a.fields+(v.fields?.total??0),verified:a.verified+(v.fields?.verified??0),available:a.available+Number(v.availability==="AVAILABLE"),complete:a.complete+(v.inventory.hierarchies_complete??0),hier:a.hier+(v.inventory.hierarchies_total??0)}),{fields:0,verified:0,available:0,complete:0,hier:0});
  const cell=(c:Cube|undefined)=>!c?"—":c.availability!=="AVAILABLE"?label(c.availability):!c.catalog_ready?"ต้องเตรียมแค็ตตาล็อก":fraction(c.fields?.verified,c.fields?.total)+" | "+fraction(c.inventory.hierarchies_complete,c.inventory.hierarchies_total);
  const get=(code:string,y:string)=>cubes.find(c=>c.category===code&&c.year_type===y);
  return <><text fg={palette.accent}>คิวบ์ {totals.available}/15 | ฟิลด์ {count(totals.verified)}/{count(totals.fields)} | มุมมอง {count(totals.complete)}/{count(totals.hier)}</text>
    {overview.inventory_error&&<text fg={palette.warning}>{overview.inventory_error}</text>}
    {compact?<><Row>{categories.map(c=><Button key={c} id={"cat-"+c} label={c} height={1} selected={c===category} onPress={()=>setCategory(c)}/>)}</Row>
      {years.map(y=><Row key={y}><box width={20}><text>{yearLabels[y]}</text></box><text>{cell(get(category,y))}</text></Row>)}</>
      :<><box flexDirection="row" backgroundColor={palette.surface}><box width={expanded?28:24}><text fg={palette.accent}>ประเภทประกันภัย</text></box>{years.map(y=><box key={y} flexGrow={1} flexBasis={0}><text fg={palette.accent}>{yearLabels[y]}</text><Row><box flexGrow={1} flexBasis={0}><text fg={palette.muted}>ฟิลด์</text></box><box flexGrow={1} flexBasis={0}><text fg={palette.muted}>มุมมอง</text></box></Row></box>)}</box>
      {categories.map((code,i)=><box key={code} flexDirection="row" backgroundColor={i%2?palette.surface:palette.bg}><box width={expanded?28:24}><text wrapMode="none" truncate>{get(code,"FY")?.category_label??code}</text></box>{years.map(y=>{const c=get(code,y);return <box key={y} flexGrow={1} flexBasis={0} flexDirection="row">{c?.catalog_ready?<><box flexGrow={1} flexBasis={0}><text fg={palette.accent}>{fraction(c.fields?.verified,c.fields?.total)}</text></box><box flexGrow={1} flexBasis={0}><text fg={palette.warning}>{fraction(c.inventory.hierarchies_complete,c.inventory.hierarchies_total)}</text></box></>:<text fg={palette.muted} wrapMode="none" truncate>{cell(c)}</text>}</box>})}</box>)}</>}
    <text fg={palette.muted}>ฟิลด์: ตรวจสอบแล้ว / ทั้งหมด | มุมมอง: เก็บสมาชิกครบ / ทั้งหมด</text></>
}
function Monitor({op,auth,onStop,onForce}:{op:Operation;auth:Auth;onStop:()=>void;onForce:()=>void}){
  const p=op.progress;const {compact}=useLayout();
  if(!op.busy)return <box height={1}><text fg={palette.good}>การทำงาน | {op.last_result?label(op.last_result.state)+" "+(op.last_result.error??op.last_result.errors?.join("; ")??""):"พร้อมใช้งาน"}</text></box>
  return <box border={!compact} borderColor={palette.line} flexDirection="column" flexShrink={0}>
    <Row><box flexGrow={1}><text fg={palette.accent}>{p.job_id??""} {op.kind} | {label(p.state??"STARTING")} {p.cube??""}</text></box><Button id="stop" label="หยุด" height={1} danger flex={0} disabled={!op.id} onPress={onStop}/>{op.can_force_stop&&<Button id="force" label="หยุดทันที" height={1} danger flex={0} onPress={onForce}/>}</Row>
    {p.cells_planned!==undefined?<><Bar value={p.cells_covered??0} max={p.cells_planned}/><text>เซลล์ {fraction(p.cells_covered,p.cells_planned)} | งาน {fraction(p.jobs_done,p.jobs_total)} | ไม่สำเร็จ {count(p.failed)} | แบ่ง {count(p.splits)}</text><text fg={palette.muted}>คำขอ {fraction(p.requests_running,p.workers)} | {p.speed?.toFixed(1)??"—"} เซลล์/วินาที | เหลือ {duration(p.eta)}</text></>:p.total!==undefined?<Bar value={p.current??0} max={p.total}/>:null}
    {p.message&&<text>{p.message}</text>}
    {auth.auth.state!=="IDLE"&&<text fg={palette.warning}>การยืนยันตัวตน: {label(auth.auth.state)} {auth.auth.last_failure}</text>}
    {p.export?.status&&<text fg={palette.muted}>Excel {p.export.status} | {count(p.export.rows)} แถว | {count(p.export.files)} ไฟล์</text>}
  </box>
}
function Settings({auth,busy,onClose,onRefresh,onAuth}:{auth:Auth;busy:boolean;onClose:()=>void;onRefresh:()=>void;onAuth:()=>void}){
  const cmd=useCommand(),[output,setOutput]=useState(auth.output_dir),[revision,setRevision]=useState(auth.credentials_revision),[clearToken,setClearToken]=useState(false),[clearCookie,setClearCookie]=useState(false);
  // Avoid displaying secrets in a non-masked OpenTUI input. External .env edit is explicit.
  return <Panel title="ตั้งค่า / รายละเอียดการยืนยันตัวตน">
    <text>JWT {label(auth.jwt.status)} | เริ่ม {auth.jwt.issued} | หมดอายุ {auth.jwt.expires} | อายุ {auth.jwt.lifetime}</text>
    <text>ต่ออายุ {auth.jwt.refresh_count} | ล่าสุด {stamp(auth.jwt.last_refresh_at)} | อัตโนมัติ: เปิด</text>
    <text>Cookie {label(auth.cookie.status)} | ตรวจล่าสุด {stamp(auth.cookie.last_check_at)} | อายุโดยเซิร์ฟเวอร์</text>
    <text>เข้าสู่ระบบใหม่ {auth.auth.relogin_count} | ล่าสุด {stamp(auth.auth.last_login_at)} | ครั้ง {auth.auth.attempts} | ไม่สำเร็จ {auth.auth.failures}</text>
    <text fg={palette.warning}>ใส่ข้อมูลรับรองใหม่ในไฟล์ .env ภายนอกขณะระบบว่าง แล้วกดโหลดใหม่ (ไม่แสดงค่าลับในหน้าจอ)</text>
    <InputField id="output" caption="โฟลเดอร์ผลลัพธ์คำขอ" value={output} disabled={busy} onChange={setOutput}/>
    <Row><Button id="clear-token" label="ล้าง JWT" selected={clearToken} disabled={busy} onPress={()=>setClearToken(!clearToken)}/><Button id="clear-cookie" label="ล้าง Cookie" selected={clearCookie} disabled={busy} onPress={()=>setClearCookie(!clearCookie)}/></Row>
    <Row><Button id="reload" label="โหลด .env ใหม่" disabled={busy} onPress={()=>void cmd.run<Auth>("auth.reload").then(r=>{if(r){setRevision(r.credentials_revision);setOutput(r.output_dir);setClearToken(false);setClearCookie(false);onAuth()}})}/>
      <Button id="save" label="บันทึก" primary disabled={busy||cmd.pending||revision!==auth.credentials_revision} onPress={()=>void cmd.run<Auth>("auth.save",{revision,changes:{output_dir:output,...(clearToken?{token:""}:{}),...(clearCookie?{cookie:""}:{})}}).then(r=>{if(r){setRevision(r.credentials_revision);setClearToken(false);setClearCookie(false);onAuth()}})}/>
      <Button id="refresh-all" label="รีเฟรชทั้งหมด" disabled={busy} onPress={onRefresh}/>
      <Button id="query-output" label="ผลลัพธ์คำขอ" onPress={()=>void cmd.run("system.open_output",{target:"query"})}/>
      <Button id="settings-close" label="ปิด" onPress={onClose}/></Row>
    {revision!==auth.credentials_revision&&<text fg={palette.warning}>ข้อมูลรับรองมีการเปลี่ยนแปลง กรุณาโหลดใหม่ก่อนบันทึก</text>}
    {cmd.error&&<text fg={palette.warning}>{cmd.error}</text>}
  </Panel>
}
function MainWindow({initial}:{initial:Snapshot}){
  const layout=useLayout(),cmd=useCommand(),focus=useContext(FocusContext);const [state,setState]=useState(initial),[selected,setSelected]=useState<string|null>(null),[logs,setLogs]=useState<string[]>([]),[settings,setSettings]=useState(false),[confirm,setConfirm]=useState<Confirm|null>(null),[tab,setTab]=useState("ready");
  useEffect(()=>bridge.subscribe(m=>{
    if(m.name==="auth.updated")setState(s=>({...s,auth:m.payload as Auth}));
    else if(m.name==="catalog.updated")setState(s=>({...s,overview:m.payload as Overview}));
    else if(m.name==="job.list_changed"||m.name==="query.list_changed")setState(s=>({...s,...m.payload as Lists}));
    else if(m.name.startsWith("operation."))setState(s=>({...s,operation:m.payload as Operation}));
    else if(m.name==="activity.append"||m.name==="system.error")setLogs(old=>[...old.slice(-1999),new Date().toLocaleTimeString()+" | "+(m.payload as {message:string}).message]);
  }),[]);
  const op=state.operation,busy=op.busy,offline=["JOB_PLAN","CATALOG_EXPORT","EXTERNAL_COLLECTION"].includes(op.kind);
  const ready=[...state.queries.map(q=>({id:q.id,scope:q.config.code+"/"+q.config.cube_type,config:String(q.config.workers)+" | "+q.config.x_chunk+" × "+q.config.y_chunk,status:"READY"})),...state.jobs.filter(j=>j.status==="READY").map(j=>({id:j.id,scope:j.config.scope?.length===15?"ทุกประเภท":j.config.scope?.join(", ")||"ทั้งหมด",config:j.config.workers+" | "+j.config.members_per_request+" × "+j.config.years_per_request,status:j.live_status}))];
  const pending=state.jobs.filter(j=>j.status==="PENDING").map(j=>({id:j.id,scope:j.config.scope?.join(", ")||"ทั้งหมด",config:j.config.workers+" | "+j.config.members_per_request+" × "+j.config.years_per_request,status:j.live_status}));
  const chosen=[...ready,...pending].find(v=>v.id===selected);
  const isJob=chosen?.id.startsWith("J");
  const action=(name:string,p:RecordValue={})=>void cmd.run(name,p);
  const stop=()=>{if(op.id)void bridge.command("operation.stop",{operation_id:op.id}).catch(e=>cmd.setError(String(e)))};
  const force=()=>{if(op.id)void cmd.run("operation.force_stop",{operation_id:op.id},async e=>{if(e.failure.details?.confirmation)setConfirm({message:e.message,action:()=>action("operation.force_stop",{operation_id:op.id,confirmation:e.failure.details?.confirmation})});else throw e;return undefined})};
  const reload=()=>void cmd.run<Snapshot>("system.snapshot").then(v=>{if(v)setState(v)});
  const manage=(a:string)=>{if(!chosen)return;const p={id:chosen.id,action:a,revision:isJob?state.job_revision:state.query_revision};const run=()=>void cmd.run<Lists>(isJob?"job.manage":"query.manage",p).then(v=>{if(v){setState(s=>({...s,...v}));if(a==="remove")setSelected(null)}});if(a==="remove")setConfirm({message:"ลบรายการ "+chosen.id+" (ไม่ลบข้อมูลที่เก็บแล้ว)",action:run});else run()};
  useKeyboard(k=>{if(!k.ctrl)return;if(k.name==="s")stop();if(focus.modal)return;if(k.name==="r"&&!busy)reload();if(k.name==="o")action("system.open_output");if(k.name==="d"&&!busy&&state.jobs.some(j=>j.status==="READY"))action("job.run")});
  function list(title:string,items:typeof ready){
    return <box flexGrow={1} flexBasis={0} minWidth={0}><Panel title={title+" — "+items.length}>
      <box flexDirection="row"><box width={8}><text fg={palette.muted}>รหัส</text></box><box flexGrow={1}><text fg={palette.muted}>ขอบเขต</text></box>{!layout.compact&&<box width={18}><text fg={palette.muted}>ตัวทำงาน | ชุด</text></box>}<box width={18}><text fg={palette.muted}>สถานะ</text></box></box>
      <scrollbox height={Math.max(2,Math.min(8,items.length||2))}>{items.length?items.map(v=><box key={v.id} flexDirection="row" backgroundColor={v.id===selected?palette.selected:palette.bg} onMouseDown={()=>setSelected(v.id)}><box width={8}><text>{v.id}</text></box><box flexGrow={1} flexBasis={0}><text wrapMode="none" truncate>{v.scope}</text></box>{!layout.compact&&<box width={18}><text>{v.config}</text></box>}<box width={18}><text fg={palette.good}>{label(v.status)}</text></box></box>):<text fg={palette.muted}>ยังไม่มีรายการ</text>}</scrollbox>
      {items.length>0&&<Row><Button id={title+"-prev"} label="ก่อนหน้า" height={1} onPress={()=>setSelected(items[Math.max(0,items.findIndex(v=>v.id===selected)-1)].id)}/><Button id={title+"-next"} label="ถัดไป" height={1} onPress={()=>setSelected(items[Math.min(items.length-1,items.findIndex(v=>v.id===selected)+1)].id)}/></Row>}
    </Panel></box>
  }
  return <box flexDirection="column" width="100%" height="100%" backgroundColor={palette.bg}>
    <Header title="OIC / INTELLIGENCE WORKSPACE"><Button id="settings" label="ตั้งค่า" flex={0} height={1} onPress={()=>setSettings(!settings)}/><Button id="output" label="ผลลัพธ์" flex={0} height={1} onPress={()=>action("system.open_output")}/></Header>
    <scrollbox flexGrow={1} minHeight={0}>
      <box flexDirection="column" gap={layout.compact?0:1}>
        <AuthPanel auth={state.auth} busy={busy} offline={offline} onAuth={()=>action("auth.auto")}/>
        {settings&&<Settings auth={state.auth} busy={busy} onClose={()=>setSettings(false)} onRefresh={()=>action("catalog.refresh_all")} onAuth={reload}/>}
        <Panel title="01 / แค็ตตาล็อกและคลังสมาชิก"><CatalogTable overview={state.overview}/>
          <Row>{[["รีเฟรชแค็ตตาล็อก","catalog.refresh"],["ตรวจสอบฟิลด์","catalog.verify"],...(!layout.compact?[["รีเฟรชสมาชิก","inventory.refresh"],["ส่งออกแค็ตตาล็อก","catalog.export"]]:[])].map(([t,n])=><Button key={n} id={n} label={t} disabled={busy||cmd.pending} onPress={()=>action(n)}/>)}</Row>
          {layout.compact&&<Row><Button id="inventory.refresh" label="รีเฟรชสมาชิก" disabled={busy} onPress={()=>action("inventory.refresh")}/><Button id="catalog.export" label="ส่งออกแค็ตตาล็อก" disabled={busy} onPress={()=>action("catalog.export")}/></Row>}
        </Panel>
        <Panel title="02 / จัดการงาน"><Row><Button id="new-query" label="+ สร้างคำขอ" disabled={busy} onPress={()=>action("system.open_designer",{mode:"query"})}/><Button id="new-job" label="+ สร้างงาน" disabled={busy} onPress={()=>action("system.open_designer",{mode:"job"})}/></Row>
          {layout.compact?<><Row><Button id="tab-ready" label="พร้อมใช้งาน" height={1} selected={tab==="ready"} onPress={()=>setTab("ready")}/><Button id="tab-pending" label="รอเตรียม" height={1} selected={tab==="pending"} onPress={()=>setTab("pending")}/></Row>{tab==="ready"?list("พร้อมใช้งาน",ready):list("รอเตรียมแผน",pending)}</>:<Row>{list("พร้อมใช้งาน",ready)}{list("รอเตรียมแผน",pending)}</Row>}
          <Row><Button id="run-q" label="รันคำขอ" primary disabled={busy||!state.queries.length} onPress={()=>action("query.run")}/><Button id="run-j" label="เริ่มเก็บข้อมูล" primary disabled={busy||!state.jobs.some(j=>j.status==="READY")} onPress={()=>action("job.run")}/><Button id="resume" label="ทำต่อ" disabled={busy||!ready.some(v=>v.id===selected)} onPress={()=>{if(selected)action("collection.resume",{item_id:selected})}}/><Button id="plan" label="เตรียมแผน" disabled={busy||!pending.length} onPress={()=>action("job.prepare")}/></Row>
          <text fg={palette.muted}>เลือก: {chosen?.id??"—"}</text><Row><Button id="edit" label="แก้ไข" disabled={busy||!isJob} onPress={()=>action("system.open_designer",{mode:"job",job_id:selected})}/><Button id="remove" label="ลบ" danger disabled={busy||!chosen} onPress={()=>manage("remove")}/><Button id="up" label="เลื่อนขึ้น" disabled={busy||!chosen} onPress={()=>manage("up")}/><Button id="down" label="เลื่อนลง" disabled={busy||!chosen} onPress={()=>manage("down")}/></Row>
        </Panel>
        <Panel title="03 / บันทึกกิจกรรม"><scrollbox stickyScroll stickyStart="bottom" height={Math.max(3,Math.min(16,layout.height-36))}>{logs.map((v,i)=><text key={i} fg={palette.muted}>{v}</text>)}</scrollbox></Panel>
      </box>
    </scrollbox>
    {confirm&&<ConfirmPanel confirm={confirm} onCancel={()=>setConfirm(null)}/>}
    {cmd.error&&<text fg={palette.warning}>{cmd.error}</text>}
    <Monitor op={op} auth={state.auth} onStop={stop} onForce={force}/>
    <text fg={palette.muted}>Tab เลือก | Ctrl+S หยุด | Ctrl+Q ออก</text>
  </box>
}

function QueryDesigner({initial}:{initial:Snapshot}){
  const layout=useLayout(),cmd=useCommand();const [draft,setDraft]=useState<Draft|null>(null),[fields,setFields]=useState<Field[]>([]),[page,setPage]=useState<FieldPage|null>(null),[revision,setRevision]=useState(""),[search,setSearch]=useState(""),[filter,setFilter]=useState("all"),[groups,setGroups]=useState<Set<string>>(new Set()),[highlight,setHighlight]=useState<string|null>(null),[axisSelected,setAxisSelected]=useState<{axis:"rows"|"columns"|"measures";id:string}|null>(null),[preview,setPreview]=useState(""),[notice,setNotice]=useState(""),[confirm,setConfirm]=useState<Confirm|null>(null),[tab,setTab]=useState("fields"),[op,setOp]=useState(initial.operation);
  const drafts=useRef(new Map<string,Draft>()),generation=useRef(0),current=useRef<Draft|null>(null);
  const [loading,setLoading]=useState(false);
  current.current=draft;
  async function load(d:Draft){
    const gen=++generation.current,key=d.category+"/"+d.year_type;
    setLoading(true);
    let cursor:number|null=0,loaded:Field[]=[],first:FieldPage|null=null;
    try{
      do{
        const r:FieldPage=await bridge.command<FieldPage>("catalog.fields",{cube:key,cursor,limit:500});
        if(gen!==generation.current)return;
        if(first&&first.catalog_revision!==r.catalog_revision)throw new Error("Catalog changed while loading; refresh again");
        first??=r;loaded.push(...r.fields);cursor=r.next_cursor;
      }while(cursor!==null);
      if(gen!==generation.current||!first)return;
      setFields(loaded);setPage(first);setDraft({...d,catalog_revision:first.catalog_revision});setHighlight(null);setPreview("");setGroups(new Set(loaded.map(f=>f.type+"/"+f.group+"/"+f.folder)));
    }catch(e){if(gen===generation.current)cmd.setError(String(e))}finally{if(gen===generation.current)setLoading(false)}
  }
  useEffect(()=>{void bridge.command<{draft:Draft;revision:string}>("query.initialize").then(r=>{setRevision(r.revision);void load({...r.draft,workers:String(r.draft.workers),x_chunk:String(r.draft.x_chunk),y_chunk:String(r.draft.y_chunk)})}).catch(e=>cmd.setError(String(e)))},[]);
  useEffect(()=>bridge.subscribe(m=>{if(m.name.startsWith("operation."))setOp(m.payload as Operation);if(m.name==="catalog.fields_changed"&&current.current&&(m.payload as {cube:string}).cube===current.current.category+"/"+current.current.year_type)void load(current.current)}),[]);
  if(!draft)return <text fg={palette.warning}>{cmd.error||"กำลังโหลดคำขอ..."}</text>;
  const d=draft,cube=d.category+"/"+d.year_type,selected=fields.find(f=>f.id===highlight);
  const categories=[...new Map(initial.overview.cubes.map(c=>[c.category,c.category_label])).entries()];
  const update=(patch:Partial<Draft>)=>{setDraft(old=>old?{...old,...patch}:old);setPreview("")};
  const switchCube=(code:string,kind:string)=>{
    if(op.busy||loading)return;
    drafts.current.set(cube,d);
    const key=code+"/"+kind;
    void load(drafts.current.get(key)??{...d,category:code,year_type:kind,rows:[],columns:[],measures:[]});
  };
  const visible=fields.filter(f=>(filter==="all"||filter==="ready"&&f.selectable||filter==="unverified"&&f.status==="UNVERIFIED"||filter==="unsupported"&&f.status==="UNSUPPORTED")&&[f.caption,f.group,f.folder,f.mdx].some(v=>String(v??"").toLocaleLowerCase().includes(search.toLocaleLowerCase())));
  const grouped=new Map<string,Field[]>();
  for(const f of visible){const k=f.type+"/"+f.group+"/"+f.folder;const group=grouped.get(k);if(group)group.push(f);else grouped.set(k,[f])}
  const add=(axis:"rows"|"columns"|"measures")=>{
    if(loading||op.busy||!selected?.selectable)return;
    if((axis==="measures")!==(selected.type==="MEASURE"))return;
    const all={rows:[...d.rows],columns:[...d.columns],measures:[...d.measures]};
    const same=(id:string)=>fields.find(f=>f.id===id)?.mapping_key===selected.mapping_key;
    if(axis==="measures"&&all.measures.some(same)){all.measures=all.measures.filter(id=>!same(id));update(all);return}
    for(const k of ["rows","columns","measures"] as const)all[k]=all[k].filter(id=>!same(id));
    all[axis].push(selected.id);
    if(all.rows.length+all.columns.length>5){cmd.setError("เลือกมุมมองรวมได้สูงสุด 5");return}
    update({...all,...(axis==="columns"&&selected.mdx===page?.year_hierarchy&&d.y_chunk==="20"?{y_chunk:"1"}:{})});
  };
  const changeAxis=(axis:"rows"|"columns"|"measures",act:string)=>{
    if(axisSelected?.axis!==axis)return;
    const items=[...d[axis]],i=items.indexOf(axisSelected.id);
    if(i<0)return;
    if(act==="remove")items.splice(i,1);else{const j=i+(act==="up"?-1:1);if(j>=0&&j<items.length)[items[i],items[j]]=[items[j],items[i]]}
    update({[axis]:items});
  };
  const previewQuery=()=>void cmd.run<{mdx:string}>("query.preview",{draft:d}).then(v=>{if(v){setPreview(v.mdx);setTab("preview")}});
  const apply=(confirmation?:string)=>void cmd.run<{query_id:string;revision:string;worker_allocations:number}>("query.apply",{draft:d,revision,confirmation},async e=>{if(e.failure.details?.confirmation){setConfirm({message:e.message,action:()=>apply(e.failure.details?.confirmation)});return}throw e}).then(v=>{if(v){setRevision(v.revision);setNotice("บันทึก "+v.query_id+" | "+v.worker_allocations+" ตัวทำงาน")}});
  const explorer=<Panel title={"รายการฟิลด์ — "+visible.length+(loading?" | กำลังโหลด":"")}><InputField id="search" caption="ค้นหา" value={search} onChange={setSearch}/><Row>{[["all","ทั้งหมด"],["ready","พร้อม"],["unverified","ยังไม่ตรวจ"],["unsupported","ไม่รองรับ"]].map(([k,t])=><Button key={k} id={"filter-"+k} label={t} selected={filter===k} height={1} onPress={()=>setFilter(k)}/>)}</Row>
    <scrollbox flexGrow={1} minHeight={3} height={layout.compact?Math.max(6,layout.height-15):undefined}>
      {[...grouped].map(([k,items])=><box key={k} flexDirection="column"><box backgroundColor={palette.surface} onMouseDown={()=>setGroups(old=>{const next=new Set(old);next.has(k)?next.delete(k):next.add(k);return next})}><text fg={palette.accent}>{groups.has(k)||search?"▾":"▸"} {k.startsWith("MEASURE")?"ข้อมูล":"มุมมอง"} / {items[0].group}{items[0].folder&&items[0].folder!==items[0].group?" / "+items[0].folder:""}</text></box>
        {(groups.has(k)||search)&&items.map(f=><box key={f.id} paddingLeft={1} backgroundColor={highlight===f.id?palette.selected:palette.bg} onMouseDown={()=>setHighlight(f.id)}><text fg={f.selectable?palette.text:palette.muted}>{f.caption} · {label(f.status)}</text></box>)}</box>)}
    </scrollbox>
    <Row><Button id="field-prev" label="ก่อนหน้า" height={1} onPress={()=>setHighlight(visible[Math.max(0,visible.findIndex(f=>f.id===highlight)-1)]?.id??null)}/><Button id="field-next" label="ถัดไป" height={1} onPress={()=>setHighlight(visible[Math.min(visible.length-1,visible.findIndex(f=>f.id===highlight)+1)]?.id??null)}/></Row>
    {selected&&<text fg={palette.muted}>{selected.caption} | {label(selected.status)} {selected.mapping_reason??""}</text>}
    <Row><Button id="add-x" label="เพิ่มแถว" disabled={!selected?.selectable||selected.type!=="DIMENSION"} onPress={()=>add("rows")}/><Button id="add-y" label="เพิ่มคอลัมน์" disabled={!selected?.selectable||selected.type!=="DIMENSION"} onPress={()=>add("columns")}/><Button id="add-v" label="เพิ่มข้อมูล" disabled={!selected?.selectable||selected.type!=="MEASURE"} onPress={()=>add("measures")}/></Row>
    <Row><Button id="refresh-fields" label="รีเฟรช" disabled={op.busy||loading} onPress={()=>void cmd.run("catalog.refresh",{cube})}/><Button id="verify-field" label="ตรวจสอบฟิลด์" disabled={op.busy||loading||!selected?.selectable} onPress={()=>void cmd.run("catalog.verify_field",{cube,field_id:highlight})}/></Row></Panel>;
  const axes=<box flexDirection="column" flexGrow={1} minHeight={0}>{(["rows","columns","measures"] as const).map((axis,i)=><Panel key={axis} title={["มุมมองแถว","มุมมองคอลัมน์","ข้อมูลที่เก็บ"][i]+" — "+d[axis].length} flex={1}>
    <scrollbox flexGrow={1} minHeight={1} height={layout.compact?3:undefined}>{d[axis].map(id=><box key={id} backgroundColor={axisSelected?.id===id?palette.selected:palette.bg} onMouseDown={()=>setAxisSelected({axis,id})}><text>{fields.find(f=>f.id===id)?.caption??("ฟิลด์เดิมไม่พร้อม: "+id)}</text></box>)}</scrollbox>
    <Row><Button id={axis+"-prev"} label="เลือกก่อน" height={1} onPress={()=>setAxisSelected({axis,id:d[axis][Math.max(0,d[axis].indexOf(axisSelected?.id??"")-1)]??""})}/><Button id={axis+"-next"} label="เลือกถัดไป" height={1} onPress={()=>setAxisSelected({axis,id:d[axis][Math.min(d[axis].length-1,d[axis].indexOf(axisSelected?.id??"")+1)]??""})}/>{["up","down","remove"].map((a,j)=><Button key={a} id={axis+a} label={["ขึ้น","ลง","ลบ"][j]} height={1} onPress={()=>changeAxis(axis,a)}/>)}</Row>
  </Panel>)}</box>;
  const config=<Panel title="การตั้งค่า"><Row>{[["workers","จำนวนตัวทำงาน"],["x_chunk","ขนาดชุดแถว"],["y_chunk","ขนาดชุดคอลัมน์"]].map(([k,t])=><InputField key={k} id={k} caption={t} value={String(d[k as "workers"|"x_chunk"|"y_chunk"])} onChange={v=>update({[k]:v})}/>)}</Row></Panel>;
  const previewPane=<Panel title="ตัวอย่างคำขอ" flex={1}><scrollbox flexGrow={1} minHeight={2}><text>{preview||"กดดูตัวอย่างเพื่อตรวจสอบคำขอ"}</text></scrollbox></Panel>;
  return <box width="100%" height="100%" backgroundColor={palette.bg} flexDirection="column">
    <Header title="OIC / QUERY DESIGNER"/>
    <Row>{categories.map(([code,name])=><Button key={code} id={"code-"+code} label={layout.compact?name.replace(/^ประกันภัย\s*/,""):name} height={layout.compact?1:3} selected={d.category===code} disabled={op.busy||loading} onPress={()=>switchCube(code,"FY")}/>)}</Row>
    <Row>{years.map(y=><Button key={y} id={"year-"+y} label={yearLabels[y]} height={layout.compact?1:3} selected={d.year_type===y} disabled={op.busy||loading||initial.overview.cubes.find(c=>c.key===d.category+"/"+y)?.availability==="NOT_AVAILABLE"} onPress={()=>switchCube(d.category,y)}/>)}</Row>
    <text fg={palette.muted}>{cube} | {page?.availability} | ตรวจสอบแล้ว {fraction(page?.summary.verified,page?.summary.total)}</text>
    {layout.compact?<><Row>{[["fields","ฟิลด์"],["axes","โครงสร้าง"],["config","ตั้งค่า"],["preview","ตัวอย่าง"]].map(([k,t])=><Button key={k} id={"tab-"+k} label={t} height={1} selected={tab===k} onPress={()=>setTab(k)}/>)}</Row><scrollbox flexGrow={1} minHeight={0}>{tab==="fields"?explorer:tab==="axes"?axes:tab==="config"?config:previewPane}</scrollbox></>:<><box flexDirection="row" gap={1} flexGrow={1} minHeight={0}><box flexGrow={38} flexBasis={0} minWidth={0}>{explorer}</box><box flexGrow={36} flexBasis={0} minWidth={0}>{axes}</box>{layout.expanded&&<box flexGrow={26} flexBasis={0} minWidth={0}>{previewPane}</box>}</box>{config}{!layout.expanded&&preview&&<scrollbox height={4}><text>{preview}</text></scrollbox>}</>}
    {confirm&&<ConfirmPanel confirm={confirm} onCancel={()=>setConfirm(null)}/>}
    {cmd.error&&<text fg={palette.warning}>{cmd.error}</text>}{notice&&<text fg={palette.good}>{notice}</text>}
    {op.busy&&<Row><text>{label(op.progress.state)} {op.progress.cube??""}</text><Button id="query-stop" label="หยุด" height={1} danger onPress={()=>void bridge.command("operation.stop",{operation_id:op.id}).catch(e=>cmd.setError(String(e)))}/></Row>}
    <Row><Button id="preview" label="ดูตัวอย่าง" disabled={cmd.pending||op.busy||loading} onPress={previewQuery}/><Button id="apply" label="เพิ่มคำขอ" primary disabled={cmd.pending||op.busy||loading} onPress={()=>apply()}/><Button id="close" label="ปิด" onPress={()=>void closeApp()}/></Row>
  </box>
}
function JobDesigner(){
  const layout=useLayout(),cmd=useCommand();const [data,setData]=useState<JobInitial|null>(null),[draft,setDraft]=useState<Config|null>(null),[confirm,setConfirm]=useState<Confirm|null>(null),[adopting,setAdopting]=useState(false),[plan,setPlan]=useState<string|null>(null);
  useEffect(()=>{void bridge.command<JobInitial>("job.initialize").then(v=>{setData(v);setDraft(strConfig(v.initial_config))}).catch(e=>cmd.setError(String(e)))},[]);
  if(!data||!draft)return <text>{cmd.error||"กำลังโหลดงาน..."}</text>;
  const d=draft,available=data.available_cubes.filter(c=>c.availability==="AVAILABLE").map(c=>c.key),locked=data.scope_locked;
  const categories=[...new Map(data.available_cubes.map(c=>[c.category,c.category_label])).entries()];
  const toggle=(keys:string[])=>{if(locked)return;const group=keys.filter(k=>available.includes(k));setDraft(old=>old?{...old,scope:group.every(k=>old.scope.includes(k))?old.scope.filter(k=>!group.includes(k)):[...new Set([...old.scope,...group])]}:old)};
  const apply=(confirmation?:string)=>void cmd.run<{job_id:string}>("job.apply",{config:d,edit_id:data.original_job?.job_id,revision:data.revision,confirmation},async e=>{if(e.failure.details?.confirmation){setConfirm({message:e.message,action:()=>apply(e.failure.details?.confirmation)});return}throw e}).then(v=>{if(v)void closeApp()});
  const config=<Panel title="01 / การตั้งค่าคำขอ">{[["workers","จำนวนตัวทำงาน (1–16)"],["years_per_request","จำนวนปีต่อคำขอ"],["members_per_request","จำนวนสมาชิกต่อคำขอ"],["timeout","เวลารอสูงสุด (วินาที)"],["delay","เวลาหน่วง (วินาที)"]].map(([k,t])=><InputField key={k} id={k} caption={t} value={String(d[k as keyof Config])} onChange={v=>setDraft(old=>old?{...old,[k]:v}:old)}/>)}<text>ข้อมูลที่เก็บ: ทั้งหมดที่รองรับ</text></Panel>;
  const matrix=<Panel title="02 / ขอบเขตการเก็บข้อมูล"><Row><Button id="all" label="เลือกทั้งหมด" disabled={locked} onPress={()=>setDraft({...d,scope:available})}/><Button id="clear" label="ล้างการเลือก" disabled={locked} onPress={()=>setDraft({...d,scope:[]})}/></Row>
    <Row><box width={layout.compact?20:24}><text fg={palette.muted}>ประเภทประกันภัย</text></box>{years.map(y=><Button key={y} id={"yr-"+y} label={yearLabels[y]} disabled={locked||!available.some(k=>k.endsWith("/"+y))} selected={available.filter(k=>k.endsWith("/"+y)).every(k=>d.scope.includes(k))} onPress={()=>toggle(available.filter(k=>k.endsWith("/"+y)))}/>)}</Row>
    {categories.map(([code,name])=><Row key={code}><box width={layout.compact?20:24}><Button id={"cat-"+code} label={name} disabled={locked||!available.some(k=>k.startsWith(code+"/"))} selected={available.filter(k=>k.startsWith(code+"/")).every(k=>d.scope.includes(k))} onPress={()=>toggle(available.filter(k=>k.startsWith(code+"/")))}/></box>{years.map(y=>{const key=code+"/"+y,c=data.available_cubes.find(v=>v.key===key),chosen=d.scope.includes(key);return <Button key={key} id={key} label={!available.includes(key)?c?.availability==="UNKNOWN"?"ยังไม่ทราบ":"ไม่มีข้อมูล":chosen?"เลือกแล้ว":c?.catalog_ready?"ไม่เลือก":"ต้องเตรียม"} selected={chosen} disabled={locked||!available.includes(key)} onPress={()=>toggle([key])}/>})}</Row>)}
    <text fg={palette.good}>เลือก {d.scope.length}/{available.length} ประเภทปีที่ใช้ได้ {locked?"| ขอบเขตถูกล็อก":""}</text>
    {d.scope.some(k=>!available.includes(k))&&<text fg={palette.warning}>มีขอบเขตเดิมที่ไม่พร้อมใช้งาน กรุณาตรวจสอบ</text>}
    {d.scope.some(k=>!data.available_cubes.find(c=>c.key===k)?.catalog_ready)&&<text fg={palette.warning}>มีขอบเขตที่ต้องเตรียมแค็ตตาล็อกก่อนเตรียมแผน</text>}
  </Panel>;
  const valid=["workers","years_per_request","members_per_request","timeout"].every(k=>/^[0-9]+$/.test(String(d[k as keyof Config]))&&Number(d[k as keyof Config])>0)&&Number(d.workers)<=16&&d.delay.trim()!==""&&Number.isFinite(Number(d.delay))&&Number(d.delay)>=0&&d.scope.length>0;
  return <box width="100%" height="100%" flexDirection="column" backgroundColor={palette.bg}>
    <Header title={"ออกแบบงานเก็บข้อมูล "+(data.original_job?.job_id??"")}/>
    <scrollbox flexGrow={1} minHeight={0}><box flexDirection="column" gap={1}>
      {layout.expanded?<Row><box flexGrow={37} flexBasis={0} minWidth={0}>{config}</box><box flexGrow={63} flexBasis={0} minWidth={0}>{matrix}</box></Row>:<>{config}{matrix}</>}
      <Panel title="03 / สรุปงาน"><text>ตัวทำงาน {d.workers} | สมาชิกต่อคำขอ {d.members_per_request} | ปีต่อคำขอ {d.years_per_request}</text><text>เวลารอสูงสุด {d.timeout} วินาที | เวลาหน่วง {d.delay} วินาที | เลือก {d.scope.length}/{available.length}</text><text fg={valid?palette.good:palette.warning}>{valid?"ค่าผ่านเงื่อนไขเบื้องต้น":"ตรวจสอบค่าที่กรอกและขอบเขต"}</text></Panel>
      {data.adoptable_plans.length>0&&<Panel title="นำแผนเดิมมาใช้"><Button id="adopt-show" label={adopting?"ซ่อนแผน":"เลือกแผนที่บันทึกไว้"} onPress={()=>setAdopting(!adopting)}/>{adopting&&<><scrollbox height={6}>{data.adoptable_plans.map(v=><box key={v.preparation_id} backgroundColor={plan===v.preparation_id?palette.selected:palette.bg} onMouseDown={()=>setPlan(v.preparation_id)}><text>{v.job_id??"—"} | {v.preparation_id.slice(0,12)} | ตัวทำงาน {v.config.workers} | สมาชิก {v.config.members_per_request}</text></box>)}</scrollbox><Row><Button id="adopt-prev" label="ก่อนหน้า" height={1} onPress={()=>setPlan(data.adoptable_plans[Math.max(0,data.adoptable_plans.findIndex(v=>v.preparation_id===plan)-1)]?.preparation_id??null)}/><Button id="adopt-next" label="ถัดไป" height={1} onPress={()=>setPlan(data.adoptable_plans[Math.min(data.adoptable_plans.length-1,data.adoptable_plans.findIndex(v=>v.preparation_id===plan)+1)]?.preparation_id??null)}/><Button id="adopt" label="นำแผนมาใช้" primary disabled={!plan||cmd.pending} onPress={()=>void cmd.run("job.adopt",{preparation_id:plan,revision:data.revision}).then(v=>{if(v)void closeApp()})}/></Row></>}</Panel>}
    </box></scrollbox>
    {confirm&&<ConfirmPanel confirm={confirm} onCancel={()=>setConfirm(null)}/>}
    {cmd.error&&<text fg={palette.warning}>{cmd.error}</text>}
    <Row><Button id="reset" label="คืนค่าเริ่มต้น" onPress={()=>setDraft({...strConfig(data.defaults),scope:locked?[...data.initial_config.scope]:available})}/><Button id="cancel" label="ยกเลิก" onPress={()=>void closeApp()}/><Button id="apply" label="นำไปใช้" primary disabled={!valid||cmd.pending} onPress={()=>apply()}/></Row>
  </box>
}
function App(){
  const [initial,setInitial]=useState<Snapshot|null>(null),[error,setError]=useState(""),[quit,setQuit]=useState(false);
  useEffect(()=>{void bridge.start().then(()=>bridge.command<Snapshot>("system.initialize")).then(setInitial).catch(e=>setError(String(e)));return bridge.subscribe(m=>{if(m.name==="system.error")setError((m.payload as {message:string}).message)})},[]);
  useKeyboard(k=>{if(k.ctrl&&(k.name==="q"||k.name==="c"))setQuit(true);if(k.name==="escape")setQuit(false)});
  return <FocusScope><box width="100%" height="100%" flexDirection="column" backgroundColor={palette.bg}>
    {error?<Panel title="OIC / การเชื่อมต่อไม่สำเร็จ"><text fg={palette.warning}>{error}</text><Button id="exit-error" label="ปิด" onPress={()=>void closeApp()}/></Panel>:initial?(mode==="main"?<MainWindow initial={initial}/>:mode==="query"?<QueryDesigner initial={initial}/>:<JobDesigner/>):<text>กำลังเริ่ม OpenTUI / Python Backend...</text>}
    {quit&&<ConfirmPanel confirm={{message:"ปิดหน้าต่างและหยุดงานที่เป็นเจ้าของอย่างปลอดภัย?",action:()=>void closeApp()}} onCancel={()=>setQuit(false)}/>}
  </box></FocusScope>
}
root.render(<App/>);
