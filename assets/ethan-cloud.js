/* Ethan Office — Neon Managed Better Auth + personal cloud workspace */
import { createAuthClient } from 'https://esm.sh/@neon/neon-js@0.9.0/auth';

(() => {
  'use strict';
  const AUTH_URL = 'https://ep-calm-mountain-bh7yk5jv.neonauth.c-10.eu-central-1.aws.neon.tech/neondb/auth';
  const STORE = 'ethanOfficeV1';
  const auth = createAuthClient(AUTH_URL);
  const defaults = {wordDocs:[],sheets:[],presentations:[],notes:[],events:[],tasks:[],meetings:[],contacts:[],files:[],recents:[]};
  let user = null, syncing = false, syncTimer = null, busy = false;

  const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const localState = () => { try { return JSON.parse(localStorage.getItem(STORE) || '{}'); } catch { return {}; } };
  const hasLocalWork = data => Object.values(data || {}).some(v => Array.isArray(v) && v.length);
  const setStatus = message => { const el=document.getElementById('ecloudMessage'); if(el) el.textContent=message; };
  const token = async () => { const result=await auth.token(); const value=result?.data?.token; if(!value) throw new Error('Your secure session token is not available. Sign in again.'); return value; };
  async function api(method, body) {
    const jwt = await token();
    const response = await fetch('/api/workspace', {method,headers:{'Authorization':'Bearer '+jwt,'Content-Type':'application/json'},body:body?JSON.stringify(body):undefined,cache:'no-store'});
    const payload = await response.json().catch(()=>({}));
    if(!response.ok) throw new Error(payload.error || 'Cloud workspace request failed ('+response.status+').');
    return payload;
  }
  function mountStyles() {
    if(document.getElementById('ecloudStyles')) return;
    const style=document.createElement('style'); style.id='ecloudStyles'; style.textContent=`
      #ecloudGate{position:fixed;inset:0;z-index:100000;background:linear-gradient(135deg,#071d3b,#0b3a78 58%,#1764a8);display:grid;place-items:center;padding:18px;font-family:system-ui,sans-serif}
      #ecloudCard{width:min(900px,100%);background:#fff;color:#172033;border-radius:22px;padding:26px;box-shadow:0 24px 80px #00142b66;display:grid;grid-template-columns:minmax(230px,.82fr) minmax(320px,1.18fr);gap:28px;align-items:center}.ecloudBrand img{width:190px;height:190px;object-fit:contain;display:block;margin:auto}.ecloudBrandCopy h2{margin:9px 0;color:#0b3266}.ecloudBrandCopy p{color:#617087;line-height:1.5}
      #ecloudCard h1{margin:0 0 6px;font-size:25px;color:#0b3266}#ecloudCard p{color:#617087;line-height:1.5}
      #ecloudCard input{width:100%;box-sizing:border-box;padding:13px 14px;margin:6px 0;border:1px solid #d4deeb;border-radius:10px;font:inherit}
      #ecloudSubmit{width:100%;padding:13px;border:0;border-radius:10px;background:#0b3a78;color:white;font-weight:800;font-size:15px;margin-top:10px;cursor:pointer}
      #ecloudSubmit:disabled{opacity:.55;cursor:wait}.ecloudLink{border:0;background:none;color:#0b4d9c;font-weight:700;cursor:pointer;padding:10px 0}
      #ecloudMessage{min-height:22px;color:#a12a32;font-size:13px;margin-top:10px;overflow-wrap:anywhere}
      #ecloudUser{display:inline-flex;align-items:center;gap:8px;padding:7px 10px;border:1px solid #d9e3ef;border-radius:9px;background:#fff;color:#17375f;font-size:12px;font-weight:700;max-width:220px}
      #ecloudUser button{border:0;background:#eef4fb;color:#17375f;border-radius:6px;padding:6px 8px;cursor:pointer;font-weight:700}
      #ecloudSync{font-size:11px;color:#64748b;padding:6px 8px}
      @media(max-width:680px){#ecloudCard{grid-template-columns:1fr;gap:14px;padding:20px;max-width:480px}.ecloudBrand{display:flex;align-items:center;gap:14px}.ecloudBrand img{width:76px;height:76px}.ecloudBrandCopy{min-width:0}#ecloudUser{max-width:150px}}
    `; document.head.appendChild(style);
  }
  function mountGate() {
    mountStyles();
    let gate=document.getElementById('ecloudGate');
    if(!gate){ gate=document.createElement('div'); gate.id='ecloudGate';
    gate.innerHTML=`<div id="ecloudCard">
      <div class="ecloudBrand"><img src="assets/icon-512.png" alt="Ethan Office logo"><div class="ecloudBrandCopy"><div style="font-size:12px;font-weight:800;letter-spacing:2px;color:#1764a8">ETHAN DIGITAL ACADEMY</div><h2>ETHAN OFFICE</h2><p>Your professional workspace. Create, organise and manage your work in one place.</p></div></div>
      <div class="ecloudFormSide"><h1 id="ecloudTitle">Welcome to Ethan Office</h1>
      <p id="ecloudIntro">Sign in or create your free Ethan Office account to access your personal workspace across devices.</p>
      <form id="ecloudForm">
        <input id="ecloudName" autocomplete="name" placeholder="Your full name" required>
        <input id="ecloudEmail" type="email" autocomplete="email" placeholder="Email address" required>
        <input id="ecloudPassword" type="password" autocomplete="new-password" placeholder="Password (minimum 8 characters)" minlength="8" required>
        <input id="ecloudOtp" inputmode="numeric" autocomplete="one-time-code" placeholder="Email verification code" style="display:none">
        <button id="ecloudSubmit" type="submit">Create account</button>
      </form>
      <button id="ecloudToggle" class="ecloudLink" type="button">Already have an account? Sign in</button>
      <button id="ecloudResend" class="ecloudLink" type="button" style="display:none">Resend verification code</button>
      <div id="ecloudMessage" role="status" aria-live="polite">Secure account access powered by Neon.</div></div>
    </div>`;
    document.body.appendChild(gate); }
    if(gate.dataset.authBound==='1') return;
    gate.dataset.authBound='1';
    let mode='signup', awaitingOtp=false;
    const name=document.getElementById('ecloudName'), email=document.getElementById('ecloudEmail'), pass=document.getElementById('ecloudPassword'), otp=document.getElementById('ecloudOtp'), submit=document.getElementById('ecloudSubmit');
    function render(){
      document.getElementById('ecloudTitle').textContent=awaitingOtp?'Verify your email':(mode==='signup'?'Create your Ethan Office account':'Sign in to Ethan Office');
      document.getElementById('ecloudIntro').textContent=awaitingOtp?'Enter the one-time code sent to your email address to activate your account.':'Your personal documents and workspace will be securely associated with your account.';
      name.style.display=mode==='signup'&&!awaitingOtp?'':'none';
      name.required=mode==='signup'&&!awaitingOtp;
      pass.style.display=awaitingOtp?'none':'';
      pass.required=!awaitingOtp;
      otp.style.display=awaitingOtp?'':'none';
      otp.required=awaitingOtp;
      pass.autocomplete=mode==='signup'?'new-password':'current-password';
      submit.textContent=awaitingOtp?'Verify email':(mode==='signup'?'Create account':'Sign in');
      document.getElementById('ecloudToggle').style.display=awaitingOtp?'none':'';
      document.getElementById('ecloudToggle').textContent=mode==='signup'?'Already have an account? Sign in':"New to Ethan Office? Create account";
      document.getElementById('ecloudResend').style.display=awaitingOtp?'':'none';
    }
    document.getElementById('ecloudToggle').onclick=()=>{mode=mode==='signup'?'signin':'signup';awaitingOtp=false;render();setStatus('');};
    document.getElementById('ecloudResend').onclick=async()=>{try{await auth.emailOtp.sendVerificationOtp({email:email.value.trim(),type:'email-verification'});setStatus('A new verification code has been sent.');}catch(e){setStatus(e.message||'Could not resend the code.');}};
    document.getElementById('ecloudForm').onsubmit=async event=>{
      event.preventDefault(); if(busy)return; busy=true; submit.disabled=true; setStatus('Please wait…');
      try{
        const address=email.value.trim().toLowerCase();
        if(awaitingOtp){
          await auth.emailOtp.verifyEmail({email:address,otp:otp.value.trim()});
          const session=await auth.getSession();
          if(!session?.data?.session) await auth.signIn.email({email:address,password:pass.value});
          await finishLogin();
        }else if(mode==='signup'){
          await auth.signUp.email({name:name.value.trim(),email:address,password:pass.value});
          awaitingOtp=true; render(); setStatus('We sent a verification code to '+address+'. Check your inbox and enter it above.');
        }else{
          await auth.signIn.email({email:address,password:pass.value,rememberMe:true});
          await finishLogin();
        }
      }catch(error){setStatus(error?.message||'Authentication failed. Please check your details and try again.');}
      finally{busy=false;submit.disabled=false;}
    };
    render();
  }
  function mountAccount(userData){
    mountStyles();
    const actions=document.querySelector('.top-actions');
    if(!actions)return;
    if(!document.getElementById('ecloudSync')){const sync=document.createElement('span');sync.id='ecloudSync';sync.textContent='Cloud ready';actions.prepend(sync);}
    let holder=document.getElementById('ecloudUser');
    if(!holder){holder=document.createElement('div');holder.id='ecloudUser';actions.prepend(holder);}
    holder.innerHTML='<span title="'+esc(userData.email)+'">'+esc(userData.name||userData.email)+'</span><button type="button" id="ecloudSignOut">Sign out</button>';
    document.getElementById('ecloudSignOut').onclick=async()=>{try{await auth.signOut();sessionStorage.removeItem('ethanOfficeCloudUser');location.reload();}catch(e){alert(e.message||'Sign out failed.');}};
  }
  async function hydrateAndStart(userData){
    user=userData;
    const gate=document.getElementById('ecloudGate');
    setStatus('Connecting your personal cloud workspace…');
    const local=localState();
    const result=await api('GET');
    const seen=sessionStorage.getItem('ethanOfficeCloudUser');
    if(seen!==String(user.id)){
      if(result.workspace && typeof result.workspace==='object'){
        localStorage.setItem(STORE,JSON.stringify(result.workspace));
      }else{
        if(hasLocalWork(local) && confirm('We found office files saved in this browser. Upload these files to your new Ethan Office account so you can access them on other devices? Choose Cancel to start with an empty cloud workspace.')){
          await api('PUT',{workspace:local});
        }else{
          localStorage.setItem(STORE,JSON.stringify(defaults));
          await api('PUT',{workspace:defaults});
        }
      }
      sessionStorage.setItem('ethanOfficeCloudUser',String(user.id));
      location.reload();
      return;
    }
    gate?.remove();
    mountAccount(userData);
    installCloudSync();
  }
  function setSync(message){const el=document.getElementById('ecloudSync');if(el)el.textContent=message;}
  function installCloudSync(){
    if(syncing)return; syncing=true;
    const nativeSet=Storage.prototype.setItem;
    Storage.prototype.setItem=function(key,value){
      nativeSet.call(this,key,value);
      if(key===STORE){setSync('Saving…');clearTimeout(syncTimer);syncTimer=setTimeout(()=>pushWorkspace(value),1200);}
    };
    window.addEventListener('online',()=>{const data=localStorage.getItem(STORE);if(data)pushWorkspace(data);});
    async function pushWorkspace(raw){
      try{const workspace=JSON.parse(raw||'{}');await api('PUT',{workspace});setSync('All changes saved');}
      catch(error){setSync('Offline — saved on this device');console.warn('Ethan Office cloud sync:',error);}
    }
    window.ethanCloudSyncNow=()=>pushWorkspace(localStorage.getItem(STORE));
  }
  async function finishLogin(){
    const result=await auth.getSession();
    if(!result?.data?.user) throw new Error('Your account was verified but the session was not created. Please sign in.');
    await hydrateAndStart(result.data.user);
  }
  async function boot(){
    mountGate();
    try{
      const result=await auth.getSession();
      if(result?.data?.session && result?.data?.user) await hydrateAndStart(result.data.user);
      else setStatus('Create an account or sign in to continue.');
    }catch(error){setStatus('Could not connect to Neon Auth: '+(error?.message||'Check your internet connection and refresh.'));}
  }
  boot();
})();
