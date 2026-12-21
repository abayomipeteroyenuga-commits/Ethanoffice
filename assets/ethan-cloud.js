/* Ethan Office — Neon Managed Better Auth + personal cloud workspace */
import { createAuthClient } from 'https://esm.sh/@neon/neon-js@0.10.3/auth';

(() => {
  'use strict';
  const AUTH_URL = 'https://ep-calm-mountain-bh7yk5jv.neonauth.c-10.eu-central-1.aws.neon.tech/neondb/auth';
  const STORE = 'ethanOfficeV1';
  let auth = null;
  const defaults = {wordDocs:[],sheets:[],presentations:[],notes:[],events:[],tasks:[],meetings:[],contacts:[],files:[],recents:[]};
  let user = null, syncing = false, syncTimer = null, busy = false;

  const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const localState = () => { try { return JSON.parse(localStorage.getItem(STORE) || '{}'); } catch { return {}; } };
  const hasLocalWork = data => Object.values(data || {}).some(v => Array.isArray(v) && v.length);
  const setStatus = message => { const el=document.getElementById('ecloudMessage'); if(el) el.textContent=message; };
  const token = async () => { const result=await auth.getSession(); const value=result?.data?.session?.token; if(!value) throw new Error('Your secure session token is not available. Sign in again.'); return value; };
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
      #ecloudGate{position:fixed;inset:0;z-index:100000;background:radial-gradient(circle at 18% 18%,#1d5fa3 0,#0b3a78 42%,#061a34 100%);display:grid;place-items:center;padding:24px;font-family:system-ui,sans-serif}
      #ecloudCard{width:min(860px,100%);box-sizing:border-box;background:#fff;color:#172033;border:1px solid #e5edf7;border-radius:26px;padding:30px;box-shadow:0 28px 90px #00142b70;display:grid;grid-template-columns:minmax(240px,.88fr) minmax(300px,1.12fr);gap:34px;align-items:center}
      .ecloudBrand{display:flex;flex-direction:column;align-items:center;text-align:center;gap:16px;padding:20px 18px;border-radius:20px;background:linear-gradient(180deg,#f5f9ff,#fff)}
      .ecloudLogoFrame{width:156px;height:156px;display:grid;place-items:center;border-radius:28px;background:#fff;border:1px solid #e3ebf5;box-shadow:0 12px 30px #123e7014;padding:12px;box-sizing:border-box}
      .ecloudBrand img{width:100%;height:100%;object-fit:contain;display:block}
      .ecloudBrandCopy{max-width:270px}.ecloudBrandCopy .ecloudEyebrow{font-size:11px;font-weight:850;letter-spacing:2px;color:#1764a8}
      .ecloudBrandCopy h2{margin:8px 0 5px;color:#0b3266;font-size:25px;letter-spacing:.3px}.ecloudBrandCopy p{margin:0;color:#617087;line-height:1.55;font-size:14px}
      .ecloudFormSide{min-width:0;padding:4px 2px}
      #ecloudCard h1{margin:0 0 8px;font-size:24px;line-height:1.2;color:#0b3266}#ecloudCard .ecloudFormSide>p{margin:0 0 18px;color:#617087;line-height:1.5;font-size:14px}
      #ecloudCard input{width:100%;box-sizing:border-box;padding:13px 14px;margin:6px 0;border:1px solid #d4deeb;border-radius:11px;font:inherit;background:#fff}
      #ecloudCard input:focus{outline:3px solid #dcecff;border-color:#3679c4}
      #ecloudSubmit{width:100%;padding:13px;border:0;border-radius:11px;background:linear-gradient(90deg,#0b3a78,#1764a8);color:white;font-weight:800;font-size:15px;margin-top:10px;cursor:pointer}
      #ecloudSubmit:disabled{opacity:.55;cursor:wait}.ecloudLink{border:0;background:none;color:#0b4d9c;font-weight:700;cursor:pointer;padding:10px 0;font-size:13px}
      #ecloudMessage{min-height:22px;color:#53657d;font-size:12px;margin-top:10px;overflow-wrap:anywhere}
      #ecloudUser{display:inline-flex;align-items:center;gap:8px;padding:7px 10px;border:1px solid #d9e3ef;border-radius:9px;background:#fff;color:#17375f;font-size:12px;font-weight:700;max-width:220px}
      #ecloudUser button{border:0;background:#eef4fb;color:#17375f;border-radius:6px;padding:6px 8px;cursor:pointer;font-weight:700}
      #ecloudSync{font-size:11px;color:#64748b;padding:6px 8px}
      @media(max-width:680px){#ecloudGate{padding:14px;overflow:auto}#ecloudCard{grid-template-columns:1fr;gap:12px;padding:18px;max-width:460px;border-radius:20px}.ecloudBrand{flex-direction:row;text-align:left;justify-content:flex-start;padding:10px 8px;gap:13px}.ecloudLogoFrame{width:76px;height:76px;min-width:76px;border-radius:17px;padding:7px}.ecloudBrandCopy{min-width:0}.ecloudBrandCopy h2{font-size:19px}.ecloudBrandCopy p{font-size:12px}.ecloudBrandCopy .ecloudEyebrow{font-size:9px;letter-spacing:1.2px}#ecloudCard h1{font-size:21px}#ecloudUser{max-width:150px}}
    `; document.head.appendChild(style);
  }
  function mountGate() {
    mountStyles();
    let gate=document.getElementById('ecloudGate');
    if(!gate){ gate=document.createElement('div'); gate.id='ecloudGate';
    gate.innerHTML=`<div id="ecloudCard">
      <div class="ecloudBrand"><div class="ecloudLogoFrame"><img src="assets/icon-512.png" alt="Ethan Digital Academy official logo"></div><div class="ecloudBrandCopy"><div class="ecloudEyebrow">ETHAN DIGITAL ACADEMY</div><p>Your professional workspace. Create, organise and manage your work in one place.</p></div></div>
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
    const authData = async (promise, fallback) => { const result = await promise; if (result?.error) throw new Error(result.error.message || result.error.code || fallback); return result?.data; };
    const cleanOtp = value => String(value || '').replace(/\\D/g, '').slice(0, 6);
    otp.maxLength=6; otp.pattern='[0-9]{6}'; otp.inputMode='numeric'; otp.autocapitalize='off'; otp.spellcheck=false;
    otp.addEventListener('input',()=>{const clean=cleanOtp(otp.value);if(otp.value!==clean)otp.value=clean;});
    otp.addEventListener('paste',event=>{event.preventDefault();const pasted=(event.clipboardData||window.clipboardData).getData('text');otp.value=cleanOtp(pasted);});
    document.getElementById('ecloudResend').onclick=async()=>{const resend=document.getElementById('ecloudResend');if(busy)return;busy=true;resend.disabled=true;setStatus('Requesting a fresh verification code…');try{try{await auth.signOut();}catch(_){}await authData(auth.emailOtp.sendVerificationOtp({email:email.value.trim().toLowerCase(),type:'email-verification'}),'Could not send a new verification code.');otp.value='';setStatus('A fresh verification code has been requested for '+email.value.trim()+'. Check Inbox and Spam, and use the newest code.');}catch(e){setStatus((e.message||'Could not resend the code.')+' You can try again shortly.');}finally{busy=false;resend.disabled=false;}};
    document.getElementById('ecloudForm').onsubmit=async event=>{
      event.preventDefault(); if(busy)return; busy=true; submit.disabled=true; setStatus('Please wait…');
      try{
        const address=email.value.trim().toLowerCase();
        if(awaitingOtp){
          const code=cleanOtp(otp.value); if(code.length!==6) throw new Error('Enter the complete 6-digit verification code from your latest email.');
          await authData(auth.emailOtp.verifyEmail({email:address,otp:code}),'Email verification failed. Request a new code and try again.');
          // Verification can leave a short-lived pre-verification session behind.
          // Clear it and create a fresh password session only after the email is verified.
          try{await auth.signOut();}catch(_){}
          await authData(auth.signIn.email({email:address,password:pass.value,rememberMe:true}),'Your email is verified, but sign-in did not complete. Please sign in with your password.');
          await finishLogin();
        }else if(mode==='signup'){
          try {
            await authData(auth.signUp.email({name:name.value.trim(),email:address,password:pass.value}),'Account creation failed. Check your details and try again.');
            // Neon sends the first verification code during sign-up. Clear the
            // unverified temporary session so resend/verify cannot reuse an expired session.
            try{await auth.signOut();}catch(_){}
            awaitingOtp=true; render(); setStatus('A verification code has been requested for '+address+'. Check Inbox and Spam. If it does not arrive, use Resend verification code.');
          } catch (signupError) {
            const message=String(signupError?.message||'');
            if(/already exists|already registered|user already|email.*(taken|registered|exists)|account.*exists/i.test(message)) {
              mode='signin'; awaitingOtp=false; render();
              setStatus('An account already exists for this email. Sign in with your existing password.');
            } else throw signupError;
          }
        }else{
          await authData(auth.signIn.email({email:address,password:pass.value,rememberMe:true}),'Sign-in failed. Check your email and password.');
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
      auth=createAuthClient(AUTH_URL, { basePath: '' });
      const result=await auth.getSession();
      if(result?.data?.session && result?.data?.user) await hydrateAndStart(result.data.user);
      else setStatus('Create an account or sign in to continue.');
    }catch(error){setStatus('Could not connect to Neon Auth: '+(error?.message||'Check your internet connection and refresh.'));}
  }
  boot();
})();
