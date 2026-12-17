import React, { useEffect, useMemo, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { createClient } from '@supabase/supabase-js';
import { Document, Packer, Paragraph, TextRun, ImageRun, HeadingLevel, AlignmentType } from 'docx';
import { jsPDF } from 'jspdf';
import './style.css';

const SUPABASE_URL = import.meta.env.VITE_SUPABASE_URL || 'https://kaldlutehnoxnxozxjvc.supabase.co';
const SUPABASE_KEY = import.meta.env.VITE_SUPABASE_PUBLISHABLE_KEY || 'sb_publishable_XmQ6bGAlOdO2485R1nvpiQ_cVxr5eGL';
const supabase = createClient(SUPABASE_URL, SUPABASE_KEY);
const BUCKET = 'researchdesk-private';
const uid = () => crypto.randomUUID();
const dateLabel = d => new Date(d).toLocaleDateString(undefined, { day:'numeric', month:'short', year:'numeric' });
const errText = e => e?.message || 'Something went wrong. Please try again.';
const plainTextToHtml = value => (value||'').split(String.fromCharCode(10)).map(line=>line.trim()?'<p>'+line.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')+'</p>':'<p><br/></p>').join('');
const PAGE_SEPARATOR = '<!--RESEARCHDESK_PAGE_SEPARATOR-->';
const htmlToPages = html => { const pages=(html||'').split(PAGE_SEPARATOR); return pages.length?pages:['<p><br/></p>']; };
const htmlToPlainText = html => { const node=document.createElement('div'); node.innerHTML=html||''; return node.innerText||node.textContent||''; };
const starterFormats = [
  { title:'General Academic Paper', institution:'General', academic_level:'All levels', format_type:'Assignment', verification_status:'verified', description:'A clean academic paper structure. Adjust margins, font and spacing to your institution’s instructions.', instructions:{font:'Times New Roman',fontSize:12,lineSpacing:2,margins:'1 inch',citation:'APA 7'} },
  { title:'UNIBEN 500-Level Project', institution:'University of Benin', academic_level:'500 Level', format_type:'Final-year project', verification_status:'unverified', description:'Starter entry only. Confirm every departmental requirement with your supervisor before use.', instructions:{font:'Times New Roman',fontSize:12,lineSpacing:2,margins:'1 inch',note:'Not yet verified against an official departmental handbook.'} },
  { title:'UNIBEN MFA Thesis', institution:'University of Benin', academic_level:'Postgraduate', format_type:'Thesis', verification_status:'unverified', description:'Starter entry only. Upload the official faculty or departmental guide to verify this format.', instructions:{note:'Not yet verified against an official handbook.'} }
];

const helpArticles = [{"category":"Getting started","q":"What should I do first?","a":"Create a project using your assignment or research title. Add your topic and paste your lecturer’s or supervisor’s instructions. You can add other materials later."},{"category":"Getting started","q":"Do I need all my documents before I begin?","a":"No. Start with what you have. You can return to your project and add missing materials later."},{"category":"Research links","q":"Can ResearchDesk read every article link I save?","a":"Not yet. It currently stores the link, title and your notes. Open the original publication and confirm its details before citing it."},{"category":"Academic formats","q":"How do I create a format from my school instructions?","a":"Open Add a format and copy the ResearchDesk prompt. Paste that prompt into ChatGPT together with your assignment sheet or departmental handbook. Ask ChatGPT for the JSON blueprint, then paste its complete response into the Format Prompter. Review every field against the original document before saving."},{"category":"Academic formats","q":"What if my department has no format in the library?","a":"You can save a personal format using the instructions supplied by your department. Keep the original handbook or assignment sheet so you can check the format later."},{"category":"Using GPT","q":"Does ResearchDesk automatically connect to GPT?","a":"No. AI-powered research and writing are not connected in the current version. Where a workflow asks you to use GPT, use it separately and bring the result back into ResearchDesk."},{"category":"Images and files","q":"How do I add photographs?","a":"In Visual Materials, each entry has one photo upload and one description field. Select + Add another photo to create another entry. You can reorder saved photographs."},{"category":"Documents","q":"Can I download my work?","a":"Yes. In the Manuscript workspace, export your current draft as a Word document or PDF. Check the exported document before submitting it."},{"category":"Privacy","q":"Who can see my uploaded documents?","a":"Your project files are stored in private, account-restricted storage. Do not share your password, and sign out on devices other people use."},{"category":"Referencing","q":"Does choosing APA 7 automatically verify my references?","a":"No. Choosing a referencing style records your preference. You must still verify each source and its bibliographic details. Automatic reference checking is not available yet."}];
function App(){
  const [session,setSession]=useState(null), [authMode,setAuthMode]=useState('login'), [email,setEmail]=useState(''), [password,setPassword]=useState(''), [fullName,setFullName]=useState('');
  const [authBusy,setAuthBusy]=useState(false), [notice,setNotice]=useState(''), [error,setError]=useState('');
  const [projects,setProjects]=useState([]), [formats,setFormats]=useState(starterFormats), [active,setActive]=useState(null), [section,setSection]=useState('overview'), [loading,setLoading]=useState(false);
  const [showCreate,setShowCreate]=useState(false), [newTitle,setNewTitle]=useState(''), [newTopic,setNewTopic]=useState(''), [newInstructions,setNewInstructions]=useState(''), [newLevel,setNewLevel]=useState('Undergraduate'), [newStyle,setNewStyle]=useState('APA 7');
  const [sources,setSources]=useState([]), [assets,setAssets]=useState([]), [versions,setVersions]=useState([]), [sourceUrl,setSourceUrl]=useState(''), [sourceTitle,setSourceTitle]=useState(''), [sourceNotes,setSourceNotes]=useState('');
  const [draft,setDraft]=useState(''), [draftHtml,setDraftHtml]=useState(''), [draftTitle,setDraftTitle]=useState('Research draft'), [formatId,setFormatId]=useState(''), [search,setSearch]=useState('');
  const editorRef=useRef(null), pageRefs=useRef([]), savedSelectionRef=useRef(null);
  const [blockMenuOpen,setBlockMenuOpen]=useState(false), [imagePickerOpen,setImagePickerOpen]=useState(false), [imageBusy,setImageBusy]=useState(false);
  const [pageContents,setPageContents]=useState(['<p><br/></p>']), [activePageIndex,setActivePageIndex]=useState(0), [zoom,setZoom]=useState(100); const workspaceRef=useRef(null);
  const [mobileMenuOpen,setMobileMenuOpen]=useState(false);const [busy,setBusy]=useState(false), [showFormat,setShowFormat]=useState(false), [formatTitle,setFormatTitle]=useState(''), [formatInstitution,setFormatInstitution]=useState(''), [formatDescription,setFormatDescription]=useState('');
  const [formatWizardStep,setFormatWizardStep]=useState(1), [formatPromptText,setFormatPromptText]=useState(''), [formatBlueprintText,setFormatBlueprintText]=useState(''), [formatBlueprint,setFormatBlueprint]=useState(null), [formatImportError,setFormatImportError]=useState('');
  const [photoDrafts,setPhotoDrafts]=useState([{id:uid(),file:null,description:''}]);
  const [onboardingOpen,setOnboardingOpen]=useState(false), [onboardingStep,setOnboardingStep]=useState(0);
  const [helpSearch,setHelpSearch]=useState(''), [formatGuideOpen,setFormatGuideOpen]=useState(false), [formatGuideStep,setFormatGuideStep]=useState(0);
  const [isAdmin,setIsAdmin]=useState(false), [adminFormats,setAdminFormats]=useState([]), [adminSubscribers,setAdminSubscribers]=useState([]), [adminUsers,setAdminUsers]=useState([]), [adminUserSearch,setAdminUserSearch]=useState('');
  const [newsletterOptIn,setNewsletterOptIn]=useState(false), [newsletterBusy,setNewsletterBusy]=useState(false);
  const [adminFormatTitle,setAdminFormatTitle]=useState(''), [adminInstitution,setAdminInstitution]=useState(''), [adminLevel,setAdminLevel]=useState('Undergraduate'), [adminType,setAdminType]=useState('Project'), [adminDescription,setAdminDescription]=useState(''), [adminSourceUrl,setAdminSourceUrl]=useState('');
  const [adminFont,setAdminFont]=useState('Times New Roman'), [adminFontSize,setAdminFontSize]=useState('12'), [adminSpacing,setAdminSpacing]=useState('1.5'), [adminMargins,setAdminMargins]=useState('1 inch'), [adminCitation,setAdminCitation]=useState('APA 7');

  useEffect(()=>{ supabase.auth.getSession().then(({data})=>setSession(data.session)); const {data:{subscription}}=supabase.auth.onAuthStateChange((_e,s)=>setSession(s)); return ()=>subscription.unsubscribe(); },[]);
  useEffect(()=>{ if(session){loadWorkspace();loadAdminAccess();loadNewsletterPreference();if(session.user.user_metadata?.researchdesk_onboarding_completed!==true){setOnboardingStep(0);setOnboardingOpen(true);}} else {setProjects([]);setActive(null);setIsAdmin(false);setAdminFormats([]);setAdminSubscribers([]);setAdminUsers([]);setNewsletterOptIn(false);setOnboardingOpen(false);} },[session]);
  useEffect(()=>{ if(active?.id) loadProject(active.id); },[active?.id]);
  useEffect(()=>{ editorRef.current=pageRefs.current[activePageIndex]||null; },[activePageIndex,pageContents,section]);
  useEffect(()=>{ if(notice||error){const t=setTimeout(()=>{setNotice('');setError('')},5000);return ()=>clearTimeout(t)} },[notice,error]);

  async function loadWorkspace(){
    setLoading(true);
    const [{data:p,error:pe},{data:f,error:fe}] = await Promise.all([
      supabase.from('academic_projects').select('*').order('updated_at',{ascending:false}),
      supabase.from('academic_formats').select('*').order('institution').order('title')
    ]);
    if(pe) setError(errText(pe)); else setProjects(p||[]);
    if(!fe && f?.length) setFormats(f);
    setLoading(false);
  }
  async function loadAdminAccess(){
    const {data,error}=await supabase.from('researchdesk_admins').select('user_id').eq('user_id',session.user.id).maybeSingle();
    const allowed=!error&&!!data; setIsAdmin(allowed); if(allowed) await loadAdminData();
  }
  async function loadAdminData(){
    const [f,s,u]=await Promise.all([
      supabase.from('academic_formats').select('*').order('created_at',{ascending:false}),
      supabase.from('newsletter_subscribers').select('id,user_id,email,status,consent_at,unsubscribed_at').order('created_at',{ascending:false}),
      supabase.functions.invoke('admin-users',{body:{}})
    ]);
    if(f.error||s.error){setError(errText(f.error||s.error));return;}
    setAdminFormats(f.data||[]);setAdminSubscribers(s.data||[]);
    if(u.error){setError('Account list could not be loaded: '+errText(u.error));setAdminUsers([]);}else setAdminUsers(u.data?.users||[]);
  }
  async function loadNewsletterPreference(){
    const {data}=await supabase.from('newsletter_subscribers').select('status').eq('user_id',session.user.id).maybeSingle();
    setNewsletterOptIn(data?.status==='subscribed');
  }
  async function saveNewsletterPreference(){
    setNewsletterBusy(true);
    const nextStatus=newsletterOptIn?'unsubscribed':'subscribed';
    const lookup=await supabase.from('newsletter_subscribers').select('id,consent_at').eq('user_id',session.user.id).maybeSingle();
    let error=lookup.error;
    if(!error&&lookup.data){
      const update=await supabase.from('newsletter_subscribers').update({status:nextStatus,consent_at:nextStatus==='subscribed'?new Date().toISOString():lookup.data.consent_at,unsubscribed_at:nextStatus==='unsubscribed'?new Date().toISOString():null}).eq('id',lookup.data.id);
      error=update.error;
    }else if(!error&&nextStatus==='subscribed'){
      const insert=await supabase.from('newsletter_subscribers').insert({user_id:session.user.id,email:session.user.email,status:'subscribed',consent_source:'ResearchDesk account preference'});
      error=insert.error;
    }
    if(error)setError(errText(error));else{setNewsletterOptIn(nextStatus==='subscribed');setNotice(nextStatus==='subscribed'?'You are subscribed to ResearchDesk updates.':'You have been unsubscribed.');if(isAdmin)await loadAdminData();}
    setNewsletterBusy(false);
  }
  async function createAdminFormat(e){
    e.preventDefault(); if(!isAdmin)return;
    const source=adminSourceUrl.trim();
    if(source){try{const u=new URL(source);if(!['http:','https:'].includes(u.protocol))throw new Error();}catch{setError('Enter a complete official guideline URL beginning with https://');return;}}
    const payload={title:adminFormatTitle.trim(),institution:adminInstitution.trim()||null,academic_level:adminLevel,format_type:adminType,description:adminDescription.trim()||null,source_url:source||null,verification_status:'unverified',publication_status:'draft',created_by:session.user.id,instructions:{font:adminFont,fontSize:Number(adminFontSize)||12,lineSpacing:adminSpacing,margins:adminMargins,citation:adminCitation}};
    const {data,error}=await supabase.from('academic_formats').insert(payload).select().single();
    if(error)setError(errText(error));else{setAdminFormats(rows=>[data,...rows]);setFormats(rows=>[data,...rows]);setAdminFormatTitle('');setAdminInstitution('');setAdminDescription('');setAdminSourceUrl('');setNotice('Format saved as a draft. Verify it against the official guide before publishing.');}
  }
  async function updateAdminFormat(id,patch){
    if(!isAdmin)return;
    const {data,error}=await supabase.from('academic_formats').update(patch).eq('id',id).select().single();
    if(error)setError(errText(error));else{setAdminFormats(rows=>rows.map(x=>x.id===id?data:x));setFormats(rows=>rows.map(x=>x.id===id?data:x));setNotice('Format updated.');}
  }
  async function loadProject(id){
    const [s,a,v]=await Promise.all([
      supabase.from('research_sources').select('*').eq('project_id',id).order('created_at',{ascending:false}),
      supabase.from('project_assets').select('*').eq('project_id',id).order('display_order'),
      supabase.from('manuscript_versions').select('*').eq('project_id',id).order('version_number',{ascending:false})
    ]);
    if(s.error||a.error||v.error){setError(errText(s.error||a.error||v.error));return;}
    setSources(s.data||[]);setAssets(a.data||[]);setPhotoDrafts([{id:uid(),file:null,description:''}]);setVersions(v.data||[]);
    if(v.data?.length){const html=v.data[0].content?.html||plainTextToHtml(v.data[0].plain_text||'');const hydrated=await hydrateManuscriptHtml(html,a.data||[]);setDraft(v.data[0].plain_text||'');setDraftHtml(hydrated);setPageContents(htmlToPages(hydrated));setActivePageIndex(0);setDraftTitle(v.data[0].title||'Research draft');}
    else {const html='<p><br/></p>';setDraft('');setDraftHtml(html);setPageContents([html]);setActivePageIndex(0);setDraftTitle('Research draft');}
  }
  async function signIn(e){e.preventDefault();setAuthBusy(true);setError('');setNotice('');try{const r=authMode==='signup'?await supabase.auth.signUp({email:email.trim(),password,options:{data:{full_name:fullName},emailRedirectTo:window.location.origin}}):await supabase.auth.signInWithPassword({email:email.trim(),password});if(r.error)setError(errText(r.error));else if(authMode==='signup'&&!r.data.session)setNotice('Your account has been created. Check your inbox and spam folder for the confirmation email. The link should return you to ResearchDesk.');}catch(e){setError(errText(e));}finally{setAuthBusy(false);}}
  async function signOut(){await supabase.auth.signOut();setSession(null);}
  async function completeOnboarding(openProject=false){const r=await supabase.auth.updateUser({data:{researchdesk_onboarding_completed:true}});if(r.error){setError(errText(r.error));return;}setOnboardingOpen(false);if(openProject)setShowCreate(true);}
  function revisitOnboarding(){setOnboardingStep(0);setOnboardingOpen(true);}
  async function createProject(e){e.preventDefault();if(!newTitle.trim())return;setBusy(true);const r=await supabase.from('academic_projects').insert({user_id:session.user.id,title:newTitle.trim(),research_topic:newTopic,assignment_instructions:newInstructions,academic_level:newLevel,referencing_style:newStyle}).select().single();if(r.error)setError(errText(r.error));else{setProjects(p=>[r.data,...p]);setActive(r.data);setSection('overview');setShowCreate(false);setNewTitle('');setNewTopic('');setNewInstructions('');setNotice('Your project has been created.');}setBusy(false);}
  async function updateProject(patch){const r=await supabase.from('academic_projects').update({...patch,updated_at:new Date().toISOString()}).eq('id',active.id).select().single();if(r.error)setError(errText(r.error));else{setActive(r.data);setProjects(ps=>ps.map(p=>p.id===r.data.id?r.data:p));}}
  async function addSource(e){e.preventDefault();if(!sourceUrl.trim())return;let u;try{u=new URL(sourceUrl.trim());if(!['http:','https:'].includes(u.protocol))throw new Error();}catch{setError('Enter a complete web address beginning with https://');return;}setBusy(true);const r=await supabase.from('research_sources').insert({project_id:active.id,user_id:session.user.id,url:u.href,title:sourceTitle.trim()||null,notes:sourceNotes.trim()||null,verification_status:'pending'}).select().single();if(r.error)setError(errText(r.error));else{setSources(s=>[r.data,...s]);setSourceUrl('');setSourceTitle('');setSourceNotes('');setNotice('Source saved. Check the article details before citing it.');}setBusy(false);}
  async function removeSource(id){const r=await supabase.from('research_sources').delete().eq('id',id);if(r.error)setError(errText(r.error));else setSources(s=>s.filter(x=>x.id!==id));}
  async function savePhotoEntry(entry){
    if(!active||!entry.file)return;
    if(entry.file.size>50*1024*1024){setError('This photograph exceeds the 50 MB limit.');return;}
    setBusy(true);
    const safeName=entry.file.name.replace(/[^a-zA-Z0-9._-]/g,'_');
    const path=session.user.id+'/'+active.id+'/'+uid()+'-'+safeName;
    const uploaded=await supabase.storage.from(BUCKET).upload(path,entry.file,{contentType:entry.file.type,upsert:false});
    if(uploaded.error){setError(errText(uploaded.error));setBusy(false);return;}
    const description=entry.description.trim();
    const saved=await supabase.from('project_assets').insert({project_id:active.id,user_id:session.user.id,asset_type:'photograph',file_name:entry.file.name,storage_path:path,mime_type:entry.file.type,file_size:entry.file.size,display_order:assets.filter(x=>x.asset_type==='photograph').length+1,caption:description||entry.file.name,description:description||null,extracted_text:description||null}).select().single();
    if(saved.error){await supabase.storage.from(BUCKET).remove([path]);setError(errText(saved.error));}
    else{setAssets(rows=>[...rows,saved.data]);setPhotoDrafts(rows=>rows.filter(x=>x.id!==entry.id));setNotice('Photograph saved to Visual Materials.');}
    setBusy(false);
  }
  async function updatePhotoDescription(asset,value){
    const textValue=value.trim();
    const {data,error}=await supabase.from('project_assets').update({caption:textValue||asset.file_name,description:textValue||null,extracted_text:textValue||null}).eq('id',asset.id).select().single();
    if(error)setError(errText(error));else setAssets(rows=>rows.map(x=>x.id===asset.id?data:x));
  }
  async function deleteAsset(asset){const r=await supabase.storage.from(BUCKET).remove([asset.storage_path]);if(r.error){setError(errText(r.error));return;}const d=await supabase.from('project_assets').delete().eq('id',asset.id);if(d.error)setError(errText(d.error));else setAssets(a=>a.filter(x=>x.id!==asset.id));}
  async function reorderAssets(from,to){const photos=assets.filter(x=>x.asset_type==='photograph');if(to<0||to>=photos.length)return;const [m]=photos.splice(from,1);photos.splice(to,0,m);const ordered=photos.map((x,i)=>({...x,display_order:i+1}));setAssets(current=>[...current.filter(x=>x.asset_type!=='photograph'),...ordered]);await Promise.all(ordered.map(x=>supabase.from('project_assets').update({display_order:x.display_order}).eq('id',x.id)));}
  async function saveDraft(){if(!active)return;setBusy(true);const next=(versions[0]?.version_number||0)+1;const cleanDoc=new DOMParser().parseFromString(draftHtml||'<p><br/></p>','text/html');cleanDoc.querySelectorAll('figure[data-asset-id] img').forEach(img=>img.removeAttribute('src'));const storedHtml=cleanDoc.body.innerHTML;const r=await supabase.from('manuscript_versions').insert({project_id:active.id,user_id:session.user.id,title:draftTitle,plain_text:draft,content:{format_id:formatId||active.format_id||null,html:storedHtml},version_number:next,generation_status:'manual'}).select().single();if(r.error)setError(errText(r.error));else{setVersions(v=>[r.data,...v]);setNotice('Draft saved as version '+next+'.');await updateProject({status:'review'});}setBusy(false);}
  function fitPageToWorkspace(){const workspace=workspaceRef.current;const navigator=workspace?.querySelector('.document-page-navigator');if(!workspace)return;const available=workspace.clientWidth-(navigator?.getBoundingClientRect().width||142)-90;setZoom(Math.max(30,Math.min(100,Math.floor(available/793.7*100))));}
  function buildOutline(){const title=active.title||'Research project';const topic=active.research_topic||title;const outline='TITLE\n'+title+'\n\nABSTRACT\n[Write a concise summary of the research problem, aim, method, key findings and conclusion.]\n\nCHAPTER ONE: INTRODUCTION\n1.1 Background to the Study\n[Introduce the topic and establish its context.]\n\n1.2 Statement of the Problem\n[Explain the specific problem the research addresses.]\n\n1.3 Aim and Objectives\n[Aim: '+topic+'.]\n[List specific, measurable objectives.]\n\n1.4 Research Questions\n[State questions aligned with the objectives.]\n\n1.5 Significance of the Study\n[Explain who benefits and how.]\n\n1.6 Scope of the Study\n[Define the subject, location, period and boundaries.]\n\nCHAPTER TWO: LITERATURE REVIEW\n2.1 Conceptual Review\n[Define key concepts using your saved sources.]\n\n2.2 Theoretical Framework\n[Explain relevant theories and why they apply.]\n\n2.3 Review of Related Studies\n[Compare methods, arguments, findings and gaps across sources.]\n\n2.4 Research Gap\n[Identify what existing literature has not adequately addressed.]\n\nCHAPTER THREE: METHODOLOGY\n[Describe research design, population/sample, instruments, procedure and analysis.]\n\nCHAPTER FOUR: PRESENTATION AND DISCUSSION\n[Present findings, figures and photographs in the order you arranged them. Interpret each item.]\n\nCHAPTER FIVE: SUMMARY, CONCLUSION AND RECOMMENDATIONS\n[Summarise findings, answer research questions and make evidence-based recommendations.]\n\nREFERENCES\n[Add only sources you have read and verified. Apply '+(active.referencing_style||'APA 7')+'.]';const html=plainTextToHtml(outline);setDraft(outline);setDraftHtml(html);setPageContents([html]);setActivePageIndex(0);setDraftTitle(title+' | Working outline');setSection('manuscript');setNotice('A research outline has been added. Replace the prompts with your own verified research.');}
  async function exportDocx(){
    setBusy(true);
    try{
      const parsed=new DOMParser().parseFromString(draftHtml||'<p><br/></p>','text/html');
      const children=[new Paragraph({text:draftTitle,heading:HeadingLevel.TITLE,alignment:AlignmentType.CENTER})];
      for(const node of [...parsed.body.children]){
        if(node.matches('figure[data-asset-id]')){
          const asset=assets.find(a=>a.id===node.getAttribute('data-asset-id'));
          if(asset){
            const file=await supabase.storage.from(BUCKET).download(asset.storage_path);
            if(!file.error){
              const bitmap=await createImageBitmap(file.data);
              const scale=Math.min(500/bitmap.width,560/bitmap.height,1);
              const bytes=new Uint8Array(await file.data.arrayBuffer());
              children.push(new Paragraph({children:[new ImageRun({data:bytes,transformation:{width:Math.round(bitmap.width*scale),height:Math.round(bitmap.height*scale)}})],alignment:AlignmentType.CENTER}));
              bitmap.close();
            }
          }
          const caption=node.querySelector('figcaption')?.textContent?.trim();
          if(caption)children.push(new Paragraph({children:[new TextRun({text:caption,italics:true})],alignment:AlignmentType.CENTER,spacing:{after:180}}));
        }else{
          const value=node.innerText||node.textContent||'';
          if(!value.trim())continue;
          const heading=/^(CHAPTER|ABSTRACT|REFERENCES|[1-5]\.\d)/i.test(value.trim())||/^H[1-3]$/.test(node.tagName);
          children.push(new Paragraph({children:[new TextRun({text:value,bold:heading})],spacing:{after:160,line:480},...(heading?{heading:HeadingLevel.HEADING_2}:{})}));
        }
      }
      const doc=new Document({sections:[{properties:{page:{margin:{top:1440,right:1440,bottom:1440,left:1440}}},children}]});
      const blob=await Packer.toBlob(doc);downloadBlob(blob,(draftTitle||'research-draft')+'.docx');
    }catch(e){setError('Word export failed: '+errText(e));}
    setBusy(false);
  }
  async function exportPdf(){
    setBusy(true);
    try{
      const pdf=new jsPDF({unit:'pt',format:'a4'});const margin=55,width=pdf.internal.pageSize.getWidth()-margin*2;let y=65;
      pdf.setFont('times','bold');pdf.setFontSize(18);pdf.text(draftTitle,margin,y,{maxWidth:width});y+=36;
      const parsed=new DOMParser().parseFromString(draftHtml||'<p><br/></p>','text/html');
      for(const node of [...parsed.body.children]){
        if(node.matches('figure[data-asset-id]')){
          const asset=assets.find(a=>a.id===node.getAttribute('data-asset-id'));
          if(asset){
            const file=await supabase.storage.from(BUCKET).download(asset.storage_path);
            if(!file.error){
              const dataUrl=await new Promise((resolve,reject)=>{const reader=new FileReader();reader.onload=()=>resolve(reader.result);reader.onerror=reject;reader.readAsDataURL(file.data);});
              const bitmap=await createImageBitmap(file.data);const scale=Math.min(width/bitmap.width,360/bitmap.height,1);const w=bitmap.width*scale,h=bitmap.height*scale;
              if(y+h+45>pdf.internal.pageSize.getHeight()-50){pdf.addPage();y=55;}
              pdf.addImage(dataUrl,asset.mime_type?.includes('png')?'PNG':'JPEG',margin,y,w,h);y+=h+8;bitmap.close();
            }
          }
          const caption=node.querySelector('figcaption')?.textContent?.trim();
          if(caption){pdf.setFont('times','italic');pdf.setFontSize(10);const lines=pdf.splitTextToSize(caption,width);pdf.text(lines,margin,y);y+=lines.length*14+14;}
        }else{
          const value=node.innerText||node.textContent||'';if(!value.trim())continue;
          const heading=/^(CHAPTER|ABSTRACT|REFERENCES|[1-5]\.\d)/i.test(value.trim())||/^H[1-3]$/.test(node.tagName);
          pdf.setFont('times',heading?'bold':'normal');pdf.setFontSize(11);const lines=pdf.splitTextToSize(value,width);
          if(y+lines.length*17+8>pdf.internal.pageSize.getHeight()-55){pdf.addPage();y=55;}
          pdf.text(lines,margin,y);y+=lines.length*17+7;
        }
      }
      pdf.save((draftTitle||'research-draft')+'.pdf');
    }catch(e){setError('PDF export failed: '+errText(e));}
    setBusy(false);
  }
  function downloadBlob(blob,name){const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=name;a.click();URL.revokeObjectURL(url);}
  function parseFormatBlueprint(){
    setFormatImportError('');
    try{
      const cleaned=formatBlueprintText.trim().replace(/^\x60{3}(?:json)?\s*/i,'').replace(/\s*\x60{3}$/,'');
      const first=cleaned.indexOf('{'),last=cleaned.lastIndexOf('}');
      if(first<0||last<first)throw new Error('Paste ChatGPT’s response containing the JSON blueprint.');
      const raw=JSON.parse(cleaned.slice(first,last+1)),identity=raw.format_identity;
      if(!identity||typeof identity!=='object')throw new Error('The Format Identity section is missing.');
      const val=v=>v===undefined||v===null||v===''?'Not specified':String(v);
      const list=v=>Array.isArray(v)?v.map(String).filter(Boolean):[];
      if(!Array.isArray(raw.preliminary_pages)||!Array.isArray(raw.chapters)||!raw.document_settings||!raw.visual_materials)throw new Error('The blueprint is missing one or more required sections.');
      const data={
        format_identity:Object.fromEntries(['format_title','institution','faculty','department','academic_level','document_type'].map(k=>[k,val(identity[k])])),
        preliminary_pages:list(raw.preliminary_pages),
        chapters:raw.chapters.map((c,i)=>({title:val(c?.title||'Chapter '+(i+1))})),
        document_settings:Object.fromEntries(['font','font_size','line_spacing','margins','citation_style','paragraph_alignment','paragraph_indentation','page_numbering','heading_formatting','page_orientation','paper_size','chapter_numbering','subheading_numbering'].map(k=>[k,val(raw.document_settings[k])])),
        visual_materials:Object.fromEntries(['figure_numbering','figure_caption_position','table_numbering','table_caption_position','image_placement','source_attribution'].map(k=>[k,val(raw.visual_materials[k])])),
        additional_requirements:list(raw.additional_requirements),items_to_confirm:list(raw.items_to_confirm)
      };
      setFormatBlueprint(data);setFormatTitle(data.format_identity.format_title==='Not specified'?'':data.format_identity.format_title);
      setFormatInstitution(data.format_identity.institution==='Not specified'?'':data.format_identity.institution);
      setFormatDescription(data.format_identity.document_type==='Not specified'?'Academic format':data.format_identity.document_type);setFormatWizardStep(3);
    }catch(e){setFormatImportError(e.message||'This blueprint could not be read. Check the response and try again.');}
  }
  async function copyFormatPrompt(){
    const prompt=[
      'You are ResearchDesk’s academic-format extraction assistant. Analyse the complete school document attached or pasted with this prompt. It may be an assignment brief, lecturer instruction, departmental handbook, institutional guideline, or completed sample document.',
      'Extract a REUSABLE set of academic and document-formatting rules. Do not write the student’s assignment. Do not copy personal details, project-specific research content, findings, or topic-specific subheadings into the reusable format.',
      'Return one valid JSON object using exactly these sections and keys. Do not add title_page, explanatory prose, examples, markdown, comments, or unsupported keys:',
      '{"format_identity":{"format_title":"","institution":"","faculty":"","department":"","academic_level":"","document_type":""},"preliminary_pages":[],"chapters":[{"title":"Chapter One: [generic institutional chapter title]"}],"document_settings":{"font":"","font_size":"","line_spacing":"","margins":"","citation_style":"","paragraph_alignment":"","paragraph_indentation":"","page_numbering":"","heading_formatting":"","page_orientation":"","paper_size":"","chapter_numbering":"","subheading_numbering":""},"visual_materials":{"figure_numbering":"","figure_caption_position":"","table_numbering":"","table_caption_position":"","image_placement":"","source_attribution":""},"additional_requirements":[],"items_to_confirm":[]}',
      'FORMAT IDENTITY: Extract institution, faculty, department, academic level and document type when supported. Give the format a neutral reusable title, never an individual research topic.',
      'PRELIMINARY PAGES: Extract only pages actually required and preserve their exact order. Do not insert customary pages without evidence.',
      'CHAPTER STRUCTURE: Extract the number of chapters and generic institutional chapter titles only where supported. If the source is a completed project, distinguish reusable chapter labels from topic-specific wording. Do not extract its actual subheading titles. ResearchDesk’s writing builder will generate unique subheadings from each student’s brief, research links and photographs.',
      'NUMBERING: Extract actual chapter and subheading numbering patterns, including decimal hierarchy such as 1.1, 1.1.1 and 1.2. Put these in chapter_numbering and subheading_numbering. Do not invent a convention.',
      'DOCUMENT SETTINGS: Inspect written instructions AND the visual appearance of the document. Extract font family, body and heading font sizes, line spacing, margins, alignment, indentation, page numbering, heading hierarchy and formatting, orientation, paper size and citation style. Use document metadata and visual evidence where available. Do not mark a setting unspecified merely because it is not written in prose. Label visual inference as observed or estimated, not an explicit rule. If exact measurement is impossible, give the closest reliable observation and state its limitation.',
      'VISUAL MATERIALS: Inspect actual figures, photographs, diagrams and tables. Extract numbering patterns, caption positions, placement rules and source attribution conventions.',
      'ADDITIONAL REQUIREMENTS: Include other academic or submission rules present in the source and not already captured.',
      'ITEMS TO CONFIRM: Record illegible, ambiguous, conflicting or uncertain details. Do not guess.',
      'REUSABILITY: Never include a real student name, matriculation number, address, signature, supervisor name, submission date, research title, findings or topic-specific subheading as a fixed template value. Do not include title-page personal-data fields; ResearchDesk handles student and project identity separately.',
      'STRICT OUTPUT: Return valid JSON only. Use empty arrays when no list items are supported. Use “Not specified” for scalar values that cannot be established. No markdown fences, commentary or additional keys.',
      'Now inspect the supplied document, including its visual layout and document properties where available, and return the JSON object.'
    ].join('\n');
    setFormatPromptText(prompt);
    try{await navigator.clipboard.writeText(prompt);setNotice('ResearchDesk prompt copied. Paste it into ChatGPT with your school document.');}
    catch{setFormatImportError('Clipboard access was blocked. You can select and copy the prompt from the prompt panel.');setFormatPromptText(prompt);}
  }
  async function saveFormat(e){
    e.preventDefault();
    const identity=formatBlueprint.format_identity;
    const instructions={...formatBlueprint,imported_at:new Date().toISOString(),schema_version:2};
    const r=await supabase.from('academic_formats').insert({
      title:formatTitle.trim()||identity.format_title,
      institution:identity.institution||null,
      academic_level:identity.academic_level||'Not stated in the source',
      format_type:identity.document_type||'Academic document',
      description:formatDescription.trim()||null,
      verification_status:'unverified',
      publication_status:'private',
      created_by:session.user.id,
      instructions
    }).select().single();
    if(r.error)setError(errText(r.error));
    else{setFormats(f=>[...f,r.data]);setShowFormat(false);setFormatTitle('');setFormatInstitution('');setFormatDescription('');setFormatBlueprintText('');setFormatBlueprint(null);setFormatWizardStep(1);setNotice('Your format has been saved privately. It is unverified and visible only to your account until an administrator verifies and publishes it.');}
  }
  const visibleProjects=useMemo(()=>projects.filter(p=>(p.title+' '+(p.research_topic||'')).toLowerCase().includes(search.toLowerCase())),[projects,search]);
  const chosenFormat=formats.find(f=>f.id===(formatId||active?.format_id));
  async function hydrateManuscriptHtml(html,library=assets){
    const parser=new DOMParser();const doc=parser.parseFromString(html||'<p><br/></p>','text/html');
    const figures=[...doc.querySelectorAll('figure[data-asset-id]')];
    await Promise.all(figures.map(async figure=>{
      const asset=library.find(item=>item.id===figure.getAttribute('data-asset-id'));
      if(!asset)return;
      const signed=await supabase.storage.from(BUCKET).createSignedUrl(asset.storage_path,3600);
      if(!signed.error){const img=figure.querySelector('img');if(img)img.src=signed.data.signedUrl;figure.setAttribute('data-storage-path',asset.storage_path);}
    }));
    return doc.body.innerHTML;
  }
  function rememberEditorSelection(){
    const selection=window.getSelection();
    if(!selection?.rangeCount)return;
    const index=pageRefs.current.findIndex(el=>el?.contains(selection.anchorNode));
    if(index<0)return;
    editorRef.current=pageRefs.current[index];setActivePageIndex(index);
    savedSelectionRef.current=selection.getRangeAt(0).cloneRange();

  }
  async function insertLibraryImage(asset){
    setImageBusy(true);
    const signed=await supabase.storage.from(BUCKET).createSignedUrl(asset.storage_path,31536000);
    if(signed.error){setError(errText(signed.error));setImageBusy(false);return;}
    const editor=pageRefs.current[activePageIndex];
    if(!editor){setImageBusy(false);return;}
    editor.focus();
    const selection=window.getSelection();
    if(savedSelectionRef.current){selection.removeAllRanges();selection.addRange(savedSelectionRef.current);}
    const figure=document.createElement('figure');figure.className='rd-image-block';figure.setAttribute('data-asset-id',asset.id);figure.setAttribute('data-storage-path',asset.storage_path);figure.setAttribute('contenteditable','true');figure.setAttribute('draggable','true');
    const img=document.createElement('img');img.src=signed.data.signedUrl;img.alt=asset.caption||asset.description||asset.file_name;img.style.width='70%';img.style.height='auto';img.style.maxWidth='100%';img.style.display='block';img.style.margin='0 auto';img.contentEditable='false';img.draggable=true;
    const caption=document.createElement('figcaption');caption.textContent=asset.caption||asset.description||asset.extracted_text||asset.file_name;caption.contentEditable='true';caption.setAttribute('data-caption','true');
    figure.append(img,caption);
    const range=savedSelectionRef.current||document.createRange();
    if(!savedSelectionRef.current){range.selectNodeContents(editor);range.collapse(false);}
    range.deleteContents();range.insertNode(figure);const after=document.createElement('p');after.innerHTML='<br>';figure.after(after);
    updatePageContent(activePageIndex,editor.innerHTML);setImagePickerOpen(false);setBlockMenuOpen(false);setImageBusy(false);setNotice('Photograph inserted with its caption.');
  }
  function handleImageDragStart(e){
    const figure=e.target.closest?.('figure.rd-image-block');if(!figure)return;
    e.dataTransfer.setData('application/x-researchdesk-image',figure.getAttribute('data-asset-id')||'');
    e.dataTransfer.effectAllowed='move';
  }
  function handleImageDrop(e,targetIndex){
    const assetId=e.dataTransfer.getData('application/x-researchdesk-image');if(!assetId)return;
    e.preventDefault();
    const source=pageRefs.current.find(el=>el?.querySelector('figure[data-asset-id="'+assetId+'"]'));
    const figure=source?.querySelector('figure[data-asset-id="'+assetId+'"]');
    const target=pageRefs.current[targetIndex];if(!figure||!target)return;
    let range=document.caretRangeFromPoint?.(e.clientX,e.clientY);
    if(!range&&document.caretPositionFromPoint){const pos=document.caretPositionFromPoint(e.clientX,e.clientY);if(pos){range=document.createRange();range.setStart(pos.offsetNode,pos.offset);range.collapse(true);}}
    if(!range||!target.contains(range.startContainer)){range=document.createRange();range.selectNodeContents(target);range.collapse(false);}
    range.insertNode(figure);
    const sourceIndex=pageRefs.current.indexOf(source);
    if(sourceIndex>=0&&sourceIndex!==targetIndex)updatePageContent(sourceIndex,source.innerHTML);
    updatePageContent(targetIndex,target.innerHTML);setActivePageIndex(targetIndex);setNotice('Image block moved.');
  }
  function insertEditorBlock(type){
    const editor=pageRefs.current[activePageIndex];if(!editor)return;
    editor.focus();
    const selection=window.getSelection();
    let range=savedSelectionRef.current;
    if(range&&editor.contains(range.startContainer)){selection.removeAllRanges();selection.addRange(range);}
    else{range=document.createRange();range.selectNodeContents(editor);range.collapse(false);selection.removeAllRanges();selection.addRange(range);}
    const tag=type==='heading'?'h2':type==='list'?'ul':type==='quote'?'blockquote':type==='separator'?'hr':'p';
    const node=document.createElement(tag);
    if(type==='list')node.innerHTML='<li>List item</li>';else if(type!=='separator')node.innerHTML='<br>';
    range.collapse(false);range.insertNode(node);
    if(type!=='separator'){const caret=document.createRange();caret.selectNodeContents(node);caret.collapse(false);selection.removeAllRanges();selection.addRange(caret);savedSelectionRef.current=caret.cloneRange();}
    updatePageContent(activePageIndex,editor.innerHTML);setBlockMenuOpen(false);
  }
  function updatePageContent(index,html){const next=[...pageContents];next[index]=html;setPageContents(next);setDraftHtml(next.join(PAGE_SEPARATOR));setDraft(next.map(htmlToPlainText).join('\\n\\n'));}
  function addDocumentPage(){const nextIndex=pageContents.length;setPageContents(current=>[...current,'<p><br/></p>']);setDraftHtml(current=>current+PAGE_SEPARATOR+'<p><br/></p>');setActivePageIndex(nextIndex);setNotice('Page '+(nextIndex+1)+' added.');}
  function applyEditorCommand(command,value=null){editorRef.current?.focus();document.execCommand(command,false,value);if(editorRef.current)updatePageContent(activePageIndex,editorRef.current.innerHTML);}
  function insertEditorHeading(){applyEditorCommand('formatBlock','<h2>');}
  function insertEditorPageBreak(){addDocumentPage();}
  if(!session)return <div className="auth-shell"><div className="auth-art"><div className="brand"><span className="brand-mark">R</span> ResearchDesk</div><div className="art-copy"><span className="eyebrow">A CLEARER WAY TO DO RESEARCH</span><h1>Your research,<br/><em>in good order.</em></h1><p>Keep your sources, writing references, images and manuscript together in one thoughtful academic workspace.</p><div className="art-note"><span>01</span> Organise your material <i>·</i> <span>02</span> Develop your argument <i>·</i> <span>03</span> Prepare your document</div></div><div className="art-footer">A workspace for careful academic work.</div></div><div className="auth-panel"><form className="auth-card" onSubmit={signIn}><div className="mobile-brand"><span className="brand-mark">R</span> ResearchDesk</div><span className="eyebrow">{authMode==='login'?'WELCOME BACK':'GET STARTED'}</span><h2>{authMode==='login'?'Sign in to your workspace':'Create your workspace'}</h2><p className="muted">{authMode==='login'?'Continue with your academic projects.':'Your research materials belong in one organised place.'}</p>{authMode==='signup'&&<label>Full name<input value={fullName} onChange={e=>setFullName(e.target.value)} required placeholder="Your name"/></label>}<label>Email address<input type="email" value={email} onChange={e=>setEmail(e.target.value)} required placeholder="you@example.com"/></label><label>Password<input type="password" value={password} onChange={e=>setPassword(e.target.value)} required minLength="6" placeholder="At least 6 characters"/></label>{error&&<div className="alert error">{error}</div>}{notice&&<div className="alert">{notice}</div>}<button className="primary full" disabled={authBusy}>{authBusy?'Please wait…':authMode==='login'?'Sign in':'Create account'}</button><p className="switch-auth">{authMode==='login'?'New to ResearchDesk?':'Already have an account?'} <button type="button" className="text-button" onClick={()=>{setAuthMode(authMode==='login'?'signup':'login');setError('');}}> {authMode==='login'?'Create an account':'Sign in'}</button></p><p className="tiny center">Your files are stored in private, account-restricted storage.</p></form></div></div>;
  return <div className="app-shell"><aside className={"sidebar "+(mobileMenuOpen?"mobile-open":"")}><div className="brand"><span className="brand-mark">R</span> ResearchDesk</div><button type="button" className="mobile-menu-toggle" aria-label={mobileMenuOpen?"Close navigation":"Open navigation"} aria-expanded={mobileMenuOpen} onClick={()=>setMobileMenuOpen(v=>!v)}>{mobileMenuOpen?"✕":"☰"} <span>{mobileMenuOpen?"Close":"Menu"}</span></button><div className="side-label">WORKSPACE</div><button className={'nav-item '+(!active?'selected':'')} onClick={()=>{setActive(null);setSection('overview');setMobileMenuOpen(false)}}><span>⌂</span> Overview</button><button className={'nav-item '+(section==='help'?'selected':'')} onClick={()=>{setActive({id:null,title:'Help Centre'});setSection('help');setMobileMenuOpen(false)}}><span>?</span> Help & support</button>
  {isAdmin&&<><div className="side-label project-label">MANAGEMENT</div><button className={'nav-item '+(section==='admin'?'selected':'')} onClick={()=>{setActive({id:null,title:'Creator Studio'});setSection('admin');setMobileMenuOpen(false);loadAdminData()}}><span>✳</span> Creator Studio</button></>}<div className="side-label project-label">YOUR PROJECTS <button onClick={()=>{setShowCreate(true);setMobileMenuOpen(false)}}>＋</button></div>{projects.slice(0,7).map(p=><button key={p.id} className={'nav-item project-nav '+(active?.id===p.id?'selected':'')} onClick={()=>{setActive(p);setSection('overview');setMobileMenuOpen(false)}}><span className="project-dot"></span><span className="truncate">{p.title}</span></button>)}<div className="side-bottom"><div className="user-chip"><div className="avatar">{(session.user.user_metadata?.full_name||session.user.email||'R').slice(0,1).toUpperCase()}</div><div className="user-meta"><strong>{session.user.user_metadata?.full_name||'Researcher'}</strong><small>{session.user.email}</small></div><button title="Sign out" aria-label="Sign out" onClick={signOut}>↗</button></div><button type="button" className="account-link" onClick={()=>{setActive({id:null,title:'Email preferences'});setSection('newsletter');setMobileMenuOpen(false)}}>Email preferences</button><div className="tiny">ResearchDesk · Student workspace</div></div></aside>
  <main className="main-area"><header className="topbar"><div className="crumb">Workspace <span>/</span> {active?active.title:'Overview'}</div><div className="top-actions"><span className="save-indicator"><i></i> Cloud workspace</span><button className="avatar small">{(session.user.email||'R').slice(0,1).toUpperCase()}</button></div></header>
  <div className="content">{!active?<div className="home-dashboard">
    <div className="welcome-row home-welcome"><div><span className="eyebrow">YOUR WORKSPACE</span><h1>Your research,<br/><em>all in one place.</em></h1><p className="muted">Start a project or pick up where you left off.</p></div><button className="primary" onClick={()=>setShowCreate(true)}>＋ New project</button></div>
    <div className="section-head home-project-head"><div><h2>Your projects</h2><p className="muted">{projects.length ? projects.length + (projects.length===1?' project':' projects') + ' in your workspace.' : 'Your academic work starts here.'}</p></div>{projects.length>0&&<input className="search" aria-label="Search projects" placeholder="Search projects…" value={search} onChange={e=>setSearch(e.target.value)}/>}</div>
    {loading?<div className="empty-state">Loading your workspace…</div>:visibleProjects.length?<div className="project-grid">{visibleProjects.map(p=><button className="project-card" key={p.id} onClick={()=>{setActive(p);setSection('overview')}}><div className="card-top"><span className="project-icon">✳</span><span className="status">{p.status||'In progress'}</span></div><h3>{p.title}</h3><p>{p.research_topic||'Add a research topic when you are ready.'}</p><div className="card-foot"><span>{p.academic_level||'Academic project'}</span><span>{dateLabel(p.updated_at)}</span></div><span className="project-card-action">Open project <b>→</b></span></button>)}</div>:<div className="empty-state home-empty"><div className="empty-icon">✳</div><h3>{search?'No projects match that search.':'Start with one project.'}</h3><p>{search?'Try another title or research topic.':'Give your work a name. You can add your topic, sources, photographs and writing as you go.'}</p>{!search&&<button className="primary" onClick={()=>setShowCreate(true)}>Create your first project</button>}</div>}
    <div className="home-help-row"><span>Need a starting point?</span><button className="text-button" onClick={()=>{setActive({id:null,title:'Help Centre'});setSection('help')}}>Visit the Help Centre →</button><button className="text-button" onClick={()=>{setActive({id:null,title:'Format library'});setSection('formats')}}>Browse academic formats →</button></div>
  </div>:<><div className="project-heading"><div><button className="back-link" onClick={()=>setActive(null)}>← All projects</button><span className="eyebrow">{active.id?'ACADEMIC PROJECT':'REFERENCE LIBRARY'}</span><h1>{active.title}</h1><p className="muted">{active.research_topic||'Manage your research materials and manuscript.'}</p></div>{active.id&&<div className="heading-actions"><span className="status">{active.status||'draft'}</span><button className="secondary" onClick={()=>updateProject({status:'completed'})}>Mark complete</button></div>}</div>{section!=='admin'&&section!=='newsletter'&&<nav className="tabs">{[['overview','Overview'],['sources','Links'],['materials','Visual Materials'],['formats','Formats'],['manuscript','Manuscript']].map(([id,label])=><button key={id} className={section===id?'active':''} onClick={()=>setSection(id)}>{label}</button>)}</nav>}
  {section==='admin'&&isAdmin&&<div className="admin-studio">
    <div className="section-intro"><div><span className="eyebrow">RESEARCHDESK CONTROL ROOM</span><h2>Creator Studio</h2><p>Manage shared academic formats and see the people who have chosen to receive updates.</p></div><span className="soft-tag">Administrator access</span></div>
    <div className="admin-stat-grid"><div className="stat-card"><span>FORMAT RECORDS</span><strong>{adminFormats.length}</strong><small>Drafts, published and archived</small></div><div className="stat-card"><span>PUBLISHED FORMATS</span><strong>{adminFormats.filter(x=>x.publication_status==='published'&&x.verification_status==='verified').length}</strong><small>Visible to students</small></div><div className="stat-card"><span>NEWSLETTER SUBSCRIBERS</span><strong>{adminSubscribers.filter(x=>x.status==='subscribed').length}</strong><small>People who opted in</small></div></div>
    <div className="admin-columns">
      <form className="panel admin-create" onSubmit={createAdminFormat}><div className="panel-head"><div><span className="eyebrow">FORMAT LIBRARY</span><h2>Add a shared format</h2></div><span className="soft-tag">Draft first</span></div>
        <label>Format title<input required value={adminFormatTitle} onChange={e=>setAdminFormatTitle(e.target.value)} placeholder="e.g. UNIBEN 500-Level Project"/></label>
        <div className="two-fields"><label>Institution<input value={adminInstitution} onChange={e=>setAdminInstitution(e.target.value)} placeholder="University or organisation"/></label><label>Academic level<select value={adminLevel} onChange={e=>setAdminLevel(e.target.value)}>{['100 Level','200 Level','300 Level','400 Level','500 Level','Undergraduate','Postgraduate','Masters','Doctoral','All levels'].map(x=><option key={x}>{x}</option>)}</select></label></div>
        <div className="two-fields"><label>Document type<select value={adminType} onChange={e=>setAdminType(e.target.value)}>{['Assignment','Seminar paper','Project','Thesis','Dissertation','Journal article','Research proposal','Other'].map(x=><option key={x}>{x}</option>)}</select></label><label>Citation style<select value={adminCitation} onChange={e=>setAdminCitation(e.target.value)}>{['APA 7','MLA 9','Harvard','Chicago 17','IEEE','Vancouver','Institutional'].map(x=><option key={x}>{x}</option>)}</select></label></div>
        <label>Official guideline URL<input type="url" value={adminSourceUrl} onChange={e=>setAdminSourceUrl(e.target.value)} placeholder="https://..."/></label>
        <label>Description / special requirements<textarea rows="3" value={adminDescription} onChange={e=>setAdminDescription(e.target.value)} placeholder="Explain the intended document and any special rules."/></label>
        <div className="two-fields"><label>Font<select value={adminFont} onChange={e=>setAdminFont(e.target.value)}>{['Times New Roman','Arial','Calibri','Garamond','Other'].map(x=><option key={x}>{x}</option>)}</select></label><label>Font size<input type="number" min="8" max="20" value={adminFontSize} onChange={e=>setAdminFontSize(e.target.value)}/></label></div>
        <div className="two-fields"><label>Line spacing<select value={adminSpacing} onChange={e=>setAdminSpacing(e.target.value)}>{['1','1.15','1.5','2'].map(x=><option key={x}>{x}</option>)}</select></label><label>Margins<input value={adminMargins} onChange={e=>setAdminMargins(e.target.value)} placeholder="e.g. 1 inch"/></label></div>
        <button className="primary full">Save shared format as draft</button>
      </form>
      <div className="admin-right">
        <section className="panel"><div className="panel-head"><div><span className="eyebrow">FORMAT LIBRARY</span><h2>Manage formats</h2></div><span className="soft-tag">{adminFormats.length} records</span></div>
          <div className="admin-format-list">{adminFormats.map(x=><article className="admin-format-row" key={x.id}><div className="admin-format-copy"><strong>{x.title}</strong><small>{x.institution||'General'} · {x.academic_level||'All levels'} · {x.publication_status||'private'}</small><small>{x.verification_status==='verified'?'Verified':'Not verified'}{x.source_url?' · Source attached':''}</small></div><div className="admin-format-actions">{x.verification_status!=='verified'&&<button className="secondary small-button" onClick={()=>updateAdminFormat(x.id,{verification_status:'verified'})}>Verify</button>}{x.publication_status!=='published'&&<button className="primary small-button" disabled={x.verification_status!=='verified'} onClick={()=>updateAdminFormat(x.id,{publication_status:'published'})}>Publish</button>}{x.publication_status==='published'&&<button className="secondary small-button" onClick={()=>updateAdminFormat(x.id,{publication_status:'archived'})}>Archive</button>}</div></article>)}{!adminFormats.length&&<div className="empty-inline">No shared formats yet. Add the first one here.</div>}</div>
        </section>
        <section className="panel"><div className="panel-head"><div><span className="eyebrow">COMMUNITY</span><h2>Newsletter subscribers</h2></div><span className="soft-tag">{adminSubscribers.filter(x=>x.status==='subscribed').length} opted in</span></div>
          <p className="tiny">Only people who explicitly subscribe appear here. Student account emails are not automatically added to marketing mail.</p>
          <div className="admin-subscriber-list">{adminSubscribers.filter(x=>x.status==='subscribed').map(x=><div key={x.id}><strong>{x.email}</strong><small>Subscribed {dateLabel(x.consent_at)}</small></div>)}{!adminSubscribers.some(x=>x.status==='subscribed')&&<div className="empty-inline">No newsletter subscribers yet.</div>}</div>
        </section>
        <section className="panel"><div className="panel-head"><div><span className="eyebrow">ACCOUNT DIRECTORY</span><h2>Registered users</h2></div><span className="soft-tag">{adminUsers.length} accounts</span></div>
          <p className="tiny">Account emails are shown for support and account administration. Only users who separately subscribe are newsletter recipients.</p>
          <label className="admin-user-search">Search by name or email<input value={adminUserSearch} onChange={e=>setAdminUserSearch(e.target.value)} placeholder="Search registered accounts…"/></label>
          <div className="admin-subscriber-list">{adminUsers.filter(u=>(u.email+' '+u.full_name).toLowerCase().includes(adminUserSearch.toLowerCase())).slice(0,10).map(u=>{const sub=adminSubscribers.find(x=>x.user_id===u.id&&x.status==='subscribed');return <div key={u.id}><strong>{u.full_name||'Researcher'} · {u.email}</strong><small>Joined {dateLabel(u.created_at)} · {u.email_confirmed_at?'Email confirmed':'Email not confirmed'} · {sub?'Newsletter opted in':'No newsletter consent'}</small></div>})}{!adminUsers.length&&<div className="empty-inline">No registered accounts found.</div>}</div>
          <p className="tiny">{adminUsers.filter(u=>(u.email+' '+u.full_name).toLowerCase().includes(adminUserSearch.toLowerCase())).length>10?'Showing the first 10 matches. Refine your search to find another account.':''}</p>
        </section>
      </div>
    </div>
  </div>}
  {section==='help'&&<div className="help-centre">
<div className="section-intro"><div><span className="eyebrow">RESEARCHDESK SUPPORT</span><h2>How can we help?</h2><p>Clear answers and practical guidance, whenever you need them.</p></div></div>
<div className="help-search"><span>⌕</span><input aria-label="Search help articles" value={helpSearch} onChange={e=>setHelpSearch(e.target.value)} placeholder="Search a question, feature or topic…"/></div>
<div className="help-welcome"><div><span className="eyebrow">NEW TO RESEARCHDESK?</span><h3>Start with a guided tour.</h3><p>Learn how to organise a project and use the tools one step at a time.</p></div><button className="primary" onClick={revisitOnboarding}>Take the welcome tour →</button></div>
<div className="help-topic-grid">{['Getting started','Research links','Academic formats','Using GPT','Images and files','Documents','Privacy','Referencing'].map(topic=><button key={topic} onClick={()=>setHelpSearch(topic)}>{topic}<span>→</span></button>)}</div>
<div className="help-faq-head"><div><span className="eyebrow">ANSWERS TO COMMON QUESTIONS</span><h3>Frequently asked questions</h3></div><span className="tiny">{helpArticles.filter(x=>(x.q+' '+x.a+' '+x.category).toLowerCase().includes(helpSearch.toLowerCase())).length} answers</span></div>
<div className="help-faq-list">{helpArticles.filter(x=>(x.q+' '+x.a+' '+x.category).toLowerCase().includes(helpSearch.toLowerCase())).map(item=><details className="help-faq-item" key={item.q}><summary><span className="help-category">{item.category}</span><strong>{item.q}</strong><i>＋</i></summary><p>{item.a}</p></details>)}{!helpArticles.some(x=>(x.q+' '+x.a+' '+x.category).toLowerCase().includes(helpSearch.toLowerCase()))&&<div className="empty-inline">No matching answer yet. Try another search term.</div>}</div>
<div className="help-contact-note"><strong>Still unsure?</strong><p>Use the guided tour or the help link inside the feature you are working on. We will keep adding answers as ResearchDesk grows.</p><button className="secondary small-button" onClick={revisitOnboarding}>Open guided tour</button></div></div>}

  {section==='newsletter'&&<div className="panel newsletter-panel"><span className="eyebrow">YOUR EMAIL PREFERENCES</span><h2>ResearchDesk updates</h2><p className="muted">Choose whether you want to receive product news, new academic formats and useful research-workflow updates by email.</p><div className="newsletter-choice"><div><strong>{newsletterOptIn?'You are subscribed':'You are not subscribed'}</strong><small>{session.user.email}</small></div><span className={'verify '+(newsletterOptIn?'verified':'')}>{newsletterOptIn?'OPTED IN':'OPTIONAL'}</span></div><button className={newsletterOptIn?'secondary':'primary'} disabled={newsletterBusy} onClick={saveNewsletterPreference}>{newsletterBusy?'Saving…':newsletterOptIn?'Unsubscribe from updates':'Subscribe to updates'}</button><p className="tiny">You can change this preference at any time. Your email is not shared with other students.</p></div>}
  {section==='overview'&&<div className="project-overview">
     <div className="overview-summary panel">
       <div className="overview-summary-copy"><span className="eyebrow">YOUR RESEARCH WORKSPACE</span><h2>{active.research_topic||'Give your project a research focus'}</h2><p>{active.assignment_instructions?active.assignment_instructions.slice(0,190)+(active.assignment_instructions.length>190?'…':''):'Add your lecturer’s or supervisor’s instructions so your work follows the right brief.'}</p></div>
       <div className="overview-meta"><span><small>ACADEMIC LEVEL</small><strong>{active.academic_level||'Not set'}</strong></span><span><small>REFERENCING STYLE</small><strong>{active.referencing_style||'APA 7'}</strong></span><span><small>PROJECT STATUS</small><strong>{active.status||'Draft'}</strong></span></div>
       <details className="project-details-edit"><summary>Edit project details</summary>
         <label>Research topic<input value={active.research_topic||''} onChange={e=>setActive({...active,research_topic:e.target.value})} onBlur={e=>updateProject({research_topic:e.target.value})} placeholder="Enter your research topic"/></label>
         <label>Assignment / supervisor instructions<textarea rows="3" value={active.assignment_instructions||''} onChange={e=>setActive({...active,assignment_instructions:e.target.value})} onBlur={e=>updateProject({assignment_instructions:e.target.value})} placeholder="Paste the assignment brief or supervisor's instructions."/></label>
         <label>Referencing style<select value={active.referencing_style||'APA 7'} onChange={e=>updateProject({referencing_style:e.target.value})}>{['APA 7','MLA 9','Harvard','Chicago 17','IEEE','Vancouver','Other / department guide'].map(x=><option key={x}>{x}</option>)}</select></label>
       </details>
     </div>
     <div className="overview-progress-heading"><div><span className="eyebrow">PROJECT WORKFLOW</span><h2>Everything in its place.</h2><p className="muted">Move through each stage as your research develops.</p></div><span className="soft-tag">{sources.length+assets.filter(x=>x.asset_type==='photograph').length+(chosenFormat?1:0)+(draft.trim()?1:0)} items added</span></div>
     <div className="overview-stage-grid">
       <button className="overview-stage" onClick={()=>setSection('sources')}><span className="overview-stage-icon">↗</span><span className="overview-stage-top"><strong>Research links</strong><small>{sources.length} saved</small></span><p>Collect journal articles, books and publications for your research.</p><b>{sources.length?'Review your sources':'Add your first source'} →</b></button>
       <button className="overview-stage" onClick={()=>setSection('materials')}><span className="overview-stage-icon">▧</span><span className="overview-stage-top"><strong>Visual materials</strong><small>{assets.filter(x=>x.asset_type==='photograph').length} photos</small></span><p>Upload photographs with descriptions and arrange their order.</p><b>{assets.some(x=>x.asset_type==='photograph')?'Manage photographs':'Add photographs'} →</b></button>
       <button className="overview-stage" onClick={()=>setSection('formats')}><span className="overview-stage-icon">▤</span><span className="overview-stage-top"><strong>Academic format</strong><small>{chosenFormat?'Selected':'Not selected'}</small></span><p>Choose the structure and formatting rules for your document.</p><b>{chosenFormat?chosenFormat.title:'Choose a format'} →</b></button>
       <button className="overview-stage" onClick={()=>setSection('manuscript')}><span className="overview-stage-icon">✎</span><span className="overview-stage-top"><strong>Manuscript</strong><small>{draft.trim()?draft.trim().split(/\\s+/).filter(Boolean).length+' words':'Not started'}</small></span><p>Write, format, save and export your academic document.</p><b>{draft.trim()?'Continue writing':'Open manuscript'} →</b></button>
     </div>
     <div className="overview-next-step"><div><span className="eyebrow">A GOOD PLACE TO CONTINUE</span><strong>{!sources.length?'Start by saving your research sources':!assets.some(x=>x.asset_type==='photograph')?'Add the visual materials for your research':!chosenFormat?'Choose the format required by your institution':!draft.trim()?'Begin developing your manuscript':'Continue reviewing and improving your manuscript'}</strong><p>ResearchDesk keeps each part of your project connected in one workspace.</p></div><button className="primary" onClick={()=>setSection(!sources.length?'sources':!assets.some(x=>x.asset_type==='photograph')?'materials':!chosenFormat?'formats':'manuscript')}>Continue →</button></div>
   </div>}
   {section==='sources'&&<><div className="section-intro"><div><h2>Research links</h2><p>Save articles, journal papers, books and other sources for this project.</p></div><span className="soft-tag">{sources.length} saved</span></div><form className="panel source-form" onSubmit={addSource}><div className="panel-head"><h3>Add a source</h3><span className="tiny">Save the original web address so it remains traceable.</span></div><label>Article or publication URL<input type="url" required placeholder="https://journal.example/article" value={sourceUrl} onChange={e=>setSourceUrl(e.target.value)}/></label><div className="two-fields"><label>Title (optional)<input value={sourceTitle} onChange={e=>setSourceTitle(e.target.value)} placeholder="Article title"/></label><label>Your notes (optional)<input value={sourceNotes} onChange={e=>setSourceNotes(e.target.value)} placeholder="Why is this source useful?"/></label></div><button className="primary" disabled={busy}>＋ Save link</button><p className="tiny">ResearchDesk saves the URL and your notes. It does not claim to have read or verified the article automatically.</p></form><div className="source-list">{sources.map(s=><article className="source-card" key={s.id}><div className="source-symbol">↗</div><div className="source-info"><h3>{s.title||s.url}</h3><a href={s.url} target="_blank" rel="noreferrer">{s.url}</a>{s.notes&&<p>{s.notes}</p>}<span className="tiny">Added {dateLabel(s.created_at)} · {s.verification_status==='verified'?'Verified':'Details need review'}</span></div><button className="icon-button" onClick={()=>removeSource(s.id)} title="Remove source">×</button></article>)}{!sources.length&&<div className="empty-inline">No links saved yet. Add the first article above.</div>}</div></>}
  {section==='materials'&&<><div className="section-intro"><div><h2>Visual Materials</h2><p>Add each photograph separately and explain what it shows or how it relates to your research.</p></div></div><div className="visual-entry-list">{assets.filter(a=>a.asset_type==='photograph').map((a,i)=><article className="visual-entry-card" key={a.id}><div className="visual-entry-heading"><span className="asset-order">{String(i+1).padStart(2,'0')}</span><strong>Photograph {i+1}</strong><div className="asset-actions"><button type="button" disabled={i===0} onClick={()=>reorderAssets(i,i-1)}>↑</button><button type="button" disabled={i===assets.filter(x=>x.asset_type==='photograph').length-1} onClick={()=>reorderAssets(i,i+1)}>↓</button><button type="button" onClick={()=>deleteAsset(a)}>×</button></div></div><div className="visual-entry-fields"><div className="visual-photo-preview"><span>▧</span><strong>{a.file_name}</strong><small>{Math.max(1,Math.round((a.file_size||0)/1024))} KB</small></div><label>Description<textarea rows="2" defaultValue={a.extracted_text||''} placeholder="Describe this photograph and its relevance to your research." onBlur={e=>updatePhotoDescription(a,e.target.value)}/></label></div></article>)}{photoDrafts.map((entry,i)=><article className="visual-entry-card visual-entry-new" key={entry.id}><div className="visual-entry-heading"><span className="asset-order">＋</span><strong>New photograph</strong>{photoDrafts.length>1&&<button type="button" className="text-button" onClick={()=>setPhotoDrafts(rows=>rows.filter(x=>x.id!==entry.id))}>Remove field</button>}</div><div className="visual-entry-fields"><label>Photo<input type="file" accept="image/png,image/jpeg,image/webp" onChange={e=>setPhotoDrafts(rows=>rows.map(x=>x.id===entry.id?{...x,file:e.target.files?.[0]||null}:x))}/><small className="tiny">PNG, JPG or WEBP · 50 MB maximum</small></label><label>Description<textarea rows="2" value={entry.description} onChange={e=>setPhotoDrafts(rows=>rows.map(x=>x.id===entry.id?{...x,description:e.target.value}:x))} placeholder="What does this photograph show? Why is it relevant?"/></label><button type="button" className="secondary small-button" disabled={!entry.file||busy} onClick={()=>savePhotoEntry(entry)}>Save photograph</button></div></article>)}</div><button type="button" className="secondary add-visual-button" onClick={()=>setPhotoDrafts(rows=>[...rows,{id:uid(),file:null,description:''}])}>＋ Add another photo</button><p className="tiny visual-help-note">Each photograph is saved with its own description. Use the arrows to set the order in which the images should appear in your research.</p></>}
  {section==='formats'&&<><div className="section-intro"><div><h2>Writing formats</h2><p>Choose a structure or save the exact guidelines provided by your institution.</p></div><div className="format-head-actions"><button className="text-button" onClick={()=>{setFormatGuideStep(0);setFormatGuideOpen(true)}}>How do I create a format? ⓘ</button><button className="secondary" onClick={()=>{setFormatWizardStep(1);setFormatBlueprint(null);setFormatBlueprintText('');setFormatPromptText('');setFormatImportError('');setShowFormat(true)}}>＋ Add a format</button></div></div><div className="format-warning">Unverified entries are starter guides, not official university requirements. Confirm formatting with your department or supervisor.</div><div className="format-grid">{formats.filter(f=>(f.title+' '+(f.institution||'')+' '+(f.academic_level||'')).toLowerCase().includes(search.toLowerCase())).map(f=><article className="format-card"><div className="format-card-top"><span className="format-icon">▤</span><span className={'verify '+(f.verification_status==='verified'?'verified':'')}>{f.verification_status==='verified'?'Verified guide':'Unverified'}</span></div><h3>{f.title}</h3><p>{f.institution||'General'} · {f.academic_level||'All levels'}</p><div className="format-description">{f.description||'Institutional formatting instructions.'}</div><button className="secondary small-button" onClick={()=>{setFormatId(f.id);if(active.id)updateProject({format_id:f.id});setNotice('Format selected for this project.');}}>Use this format</button></article>)}</div></>}
  
  {section==='manuscript'&&<><div className="section-intro manuscript-heading"><div><span className="eyebrow">DOCUMENT WORKSPACE</span><h2>Manuscript editor</h2><p>Write in a page-based document and export a Word or PDF copy.</p></div><div className="export-actions"><button className="secondary" onClick={buildOutline}>Create chapter outline</button><button className="primary" onClick={saveDraft} disabled={busy}>{busy?'Saving…':'Save version'}</button></div></div>
     <div className="document-editor-shell">
       <div className="document-editor-top"><input value={draftTitle} onChange={e=>setDraftTitle(e.target.value)} aria-label="Document title"/><span>{draft.trim().split(/\\s+/).filter(Boolean).length} words</span><span>{chosenFormat?.title||'General document'}</span><button type="button" className="primary new-page-button" onClick={addDocumentPage}>＋ New Page</button></div>
       <div className="document-toolbar" role="toolbar" aria-label="Document formatting">
         <select aria-label="Font family" defaultValue="Times New Roman" onChange={e=>applyEditorCommand('fontName',e.target.value)}><option>Times New Roman</option><option>Arial</option><option>Calibri</option><option>Garamond</option></select>
         <select aria-label="Font size" defaultValue="3" onChange={e=>applyEditorCommand('fontSize',e.target.value)}><option value="2">10 pt</option><option value="3">12 pt</option><option value="4">14 pt</option><option value="5">18 pt</option></select>
         <button type="button" onClick={()=>applyEditorCommand('bold')}><b>B</b></button><button type="button" onClick={()=>applyEditorCommand('italic')}><i>I</i></button><button type="button" onClick={()=>applyEditorCommand('underline')}><u>U</u></button>
         <button type="button" onClick={insertEditorHeading}>Heading</button><span className="zoom-controls" aria-label="Page zoom"><button type="button" aria-label="Zoom out" title="Zoom out" onClick={()=>setZoom(z=>Math.max(30,z-10))}>−</button><select aria-label="Zoom level" value={zoom} onChange={e=>setZoom(Number(e.target.value))}>{[30,40,50,60,70,80,90,100,110,120,130,140,150,160,170,180,190,200].map(v=><option key={v} value={v}>{v}%</option>)}</select><button type="button" aria-label="Zoom in" title="Zoom in" onClick={()=>setZoom(z=>Math.min(200,z+10))}>＋</button><button type="button" onClick={fitPageToWorkspace}>Fit page</button></span><button type="button" onClick={()=>applyEditorCommand('justifyLeft')}>Align left</button><button type="button" onClick={()=>applyEditorCommand('justifyCenter')}>Centre</button><button type="button" onClick={()=>applyEditorCommand('justifyFull')}>Justify</button><button type="button" onClick={insertEditorPageBreak}>Page break</button><div className="rd-toolbar-insert"><button type="button" className="rd-toolbar-insert-trigger" aria-expanded={blockMenuOpen} onMouseDown={e=>e.preventDefault()} onClick={()=>{const editor=pageRefs.current[activePageIndex];if(!savedSelectionRef.current||!editor?.contains(savedSelectionRef.current.startContainer)){const range=document.createRange();if(editor){range.selectNodeContents(editor);range.collapse(false);savedSelectionRef.current=range;}}setBlockMenuOpen(v=>!v);}}>＋ Insert block</button>{blockMenuOpen&&<div className="rd-inline-menu rd-toolbar-insert-menu"><button type="button" onMouseDown={e=>e.preventDefault()} onClick={()=>insertEditorBlock('paragraph')}>¶ Paragraph</button><button type="button" onMouseDown={e=>e.preventDefault()} onClick={()=>insertEditorBlock('heading')}>H Heading</button><button type="button" onMouseDown={e=>e.preventDefault()} onClick={()=>insertEditorBlock('list')}>☷ List</button><button type="button" onMouseDown={e=>e.preventDefault()} onClick={()=>insertEditorBlock('quote')}>❝ Quote</button><button type="button" onMouseDown={e=>e.preventDefault()} onClick={()=>insertEditorBlock('separator')}>― Separator</button><button type="button" onMouseDown={e=>e.preventDefault()} onClick={()=>{setBlockMenuOpen(false);setImagePickerOpen(true);}}>▧ Image <small>Visual Materials library</small></button></div>}</div>
       </div>
       <div className="document-workspace" ref={workspaceRef}><aside className="document-page-navigator"><div className="page-navigator-heading">PAGES <span>{pageContents.length}</span></div>{pageContents.map((html,index)=><button type="button" className={'page-thumbnail-button '+(activePageIndex===index?'selected':'')} key={index} onClick={()=>{setActivePageIndex(index);pageRefs.current[index]?.closest('.document-page-sheet')?.scrollIntoView({behavior:'smooth',block:'start'});}}><span className="page-thumbnail"><i> {index+1} </i><small>{htmlToPlainText(html).slice(0,85)||'Empty page'}</small></span><span className="page-thumbnail-label">Page {index+1}</span></button>)}<button type="button" className="thumbnail-add-page" onClick={addDocumentPage}>＋ Add page</button></aside><div className="document-page-list" style={{zoom:zoom/100}}>{pageContents.map((html,index)=><section className={'document-page-sheet '+(activePageIndex===index?'active':'')} key={index} onMouseDown={()=>setActivePageIndex(index)}><div className="document-page-number">PAGE {index+1}</div><div className="document-page-content" dir="ltr" ref={el=>{pageRefs.current[index]=el;if(index===activePageIndex)editorRef.current=el;}} contentEditable suppressContentEditableWarning onMouseUp={rememberEditorSelection} onKeyUp={rememberEditorSelection} onDragStart={handleImageDragStart} onDragOver={e=>{if(e.dataTransfer.types.includes('application/x-researchdesk-image'))e.preventDefault();}} onDrop={e=>handleImageDrop(e,index)} onClick={()=>{setActivePageIndex(index);rememberEditorSelection();}} onFocus={()=>setActivePageIndex(index)} onInput={e=>updatePageContent(index,e.currentTarget.innerHTML)} dangerouslySetInnerHTML={{__html:html||'<p><br/></p>'}} aria-label={'Manuscript page '+(index+1)} /></section>)}</div></div>

     <div className="document-editor-footer"><span className="tiny">A4 pages · {pageContents.length} page{pageContents.length===1?'':'s'} · Add pages as you write</span><div><button className="secondary" onClick={exportPdf}>Export PDF</button><button className="primary" onClick={exportDocx}>Export Word</button></div></div>
     </div>
     {versions.length>0&&<div className="versions"><h3>Saved versions</h3>{versions.map(v=><button className="version-row" onClick={()=>{const html=v.content?.html||plainTextToHtml(v.plain_text||'');setDraft(v.plain_text||'');setDraftHtml(html);setPageContents(htmlToPages(html));setActivePageIndex(0);setDraftTitle(v.title);}}><span>Version {v.version_number}</span><strong>{v.title}</strong><small>{dateLabel(v.created_at)}</small></button>)}</div>}</>}
  </>}
  </div></main>
  <nav className="mobile-app-nav" aria-label="Mobile navigation">
    <button type="button" className={!active?'active':''} onClick={()=>{setActive(null);setSection('overview');setMobileMenuOpen(false);}}><span>⌂</span><small>Home</small></button>
    <button type="button" onClick={()=>{if(active?.id){setSection('sources')}else if(projects[0]){setActive(projects[0]);setSection('sources')}else{setShowCreate(true)}}}><span>↗</span><small>Links</small></button>
    <button type="button" className="mobile-nav-create" aria-label="Create project" onClick={()=>setShowCreate(true)}><span>＋</span></button>
    <button type="button" onClick={()=>{if(active?.id){setSection('materials')}else if(projects[0]){setActive(projects[0]);setSection('materials')}else{setShowCreate(true)}}}><span>▧</span><small>Images</small></button>
    <button type="button" onClick={()=>{if(active?.id){setSection('manuscript')}else if(projects[0]){setActive(projects[0]);setSection('manuscript')}else{setShowCreate(true)}}}><span>▤</span><small>Write</small></button>
  </nav>

  {onboardingOpen&&<div className="onboarding-backdrop"><section className="modal welcome-modal" role="dialog" aria-modal="true" aria-labelledby="onboarding-title"><span className="eyebrow">WELCOME TO RESEARCHDESK</span><h2 id="onboarding-title">Start with one project.</h2><p className="muted">Keep your research topic, sources, photographs and writing together. You can add each part whenever you need it.</p><div className="welcome-points"><span><b>01</b> Create a project</span><span><b>02</b> Add your materials</span><span><b>03</b> Write your manuscript</span></div><div className="welcome-actions"><button type="button" className="secondary" onClick={()=>completeOnboarding(false)}>I'll look around first</button><button type="button" className="primary" onClick={()=>completeOnboarding(true)}>Create a project →</button></div></section></div>}
  {formatGuideOpen&&<div className="modal-backdrop" onMouseDown={e=>e.target===e.currentTarget&&setFormatGuideOpen(false)}><section className="modal format-guide-modal" role="dialog" aria-modal="true" aria-labelledby="format-guide-title"><button type="button" className="modal-close" onClick={()=>setFormatGuideOpen(false)}>×</button><span className="eyebrow">FORMAT BUILDER · STEP {formatGuideStep+1} OF 5</span><div className="format-guide-progress"><span style={{width:((formatGuideStep+1)/5*100)+'%'}}/></div><div className="format-guide-number">0{formatGuideStep+1}</div><h2 id="format-guide-title">{['Find your school document','Copy the ResearchDesk prompt','Ask ChatGPT to extract the format','Paste the response into Format Prompter','Review and save your format'][formatGuideStep]}</h2><p className="muted format-guide-body">{['Find the assignment sheet, lecturer brief or departmental handbook. Keep the original file on your device. You will attach or paste it into ChatGPT, not into ResearchDesk.','Open Add a format in ResearchDesk and copy the prepared prompt. It explains the six sections and tells ChatGPT not to invent missing requirements.','Open ChatGPT. Paste the ResearchDesk prompt and attach or paste the original school document. Ask ChatGPT to return the complete JSON response.','Copy ChatGPT’s complete JSON response. Return to ResearchDesk and paste it into the single Format Prompter box. Select Read blueprint.','Review the six sections against the original school document, correct anything necessary and save. Your format stays private and unverified until an administrator checks it.'][formatGuideStep]}</p><div className="format-guide-tip"><strong>Helpful reminder</strong><p>{['The school document remains your source of truth.','The copied prompt contains the ResearchDesk blueprint.','ChatGPT should return all six sections and mark missing details as “Not stated in the source”.','Paste only ChatGPT’s structured response into Format Prompter.','Your supervisor’s latest instructions always take priority.'][formatGuideStep]}</p></div><div className="format-guide-actions">{formatGuideStep>0&&<button className="secondary" onClick={()=>setFormatGuideStep(x=>x-1)}>Back</button>}<span className="tiny">{formatGuideStep+1} / 5</span>{formatGuideStep<4?<button className="primary" onClick={()=>setFormatGuideStep(x=>x+1)}>Next step →</button>:<button className="primary" onClick={()=>setFormatGuideOpen(false)}>Got it</button>}</div></section></div>}

  {showCreate&&<div className="modal-backdrop" onMouseDown={e=>e.target===e.currentTarget&&setShowCreate(false)}><form className="modal" onSubmit={createProject}><button type="button" className="modal-close" onClick={()=>setShowCreate(false)}>×</button><span className="eyebrow">NEW PROJECT</span><h2>What are you working on?</h2><p className="muted">Start with a title. You can add the rest as you go.</p><label>Project title<input required autoFocus value={newTitle} onChange={e=>setNewTitle(e.target.value)} placeholder="e.g. My research project"/></label><label>Research topic <span className="field-optional">optional</span><input value={newTopic} onChange={e=>setNewTopic(e.target.value)} placeholder="What is your research about?"/></label><details className="project-advanced-fields"><summary>Add supervisor instructions and academic settings</summary><label>Assignment / supervisor instructions<textarea rows="3" value={newInstructions} onChange={e=>setNewInstructions(e.target.value)} placeholder="Paste your assignment brief or supervisor's instructions."/></label><div className="two-fields"><label>Academic level<select value={newLevel} onChange={e=>setNewLevel(e.target.value)}><option>Undergraduate</option><option>Postgraduate</option><option>Masters</option><option>Doctoral</option></select></label><label>Referencing style<select value={newStyle} onChange={e=>setNewStyle(e.target.value)}>{['APA 7','MLA 9','Harvard','Chicago 17','IEEE','Vancouver'].map(x=><option key={x}>{x}</option>)}</select></label></div></details><button className="primary full" disabled={busy}>{busy?'Creating…':'Create project'}</button></form></div>}
  {showFormat&&<div className="modal-backdrop" onMouseDown={e=>e.target===e.currentTarget&&setShowFormat(false)}><section className="modal format-builder-modal" role="dialog" aria-modal="true" aria-labelledby="format-builder-title"><button type="button" className="modal-close" onClick={()=>setShowFormat(false)}>×</button><span className="eyebrow">RESEARCHDESK FORMAT BUILDER</span><h2 id="format-builder-title">Create a format from your school guide</h2><div className="format-builder-steps"><span className={formatWizardStep>=1?'active':''}>1. Get the prompt</span><span className={formatWizardStep>=2?'active':''}>2. Paste GPT response</span><span className={formatWizardStep>=3?'active':''}>3. Review & save</span></div>
  {formatWizardStep===1&&<div className="format-builder-pane"><h3>Start with your school's document.</h3><p className="muted">Find the assignment sheet, lecturer's instructions or departmental handbook. Keep that original document on your device. You will give it to ChatGPT together with a prepared ResearchDesk prompt.</p><div className="format-builder-tip"><strong>Where the original document goes</strong><p>Open ChatGPT separately. Attach or paste your school document there. Do not paste the original school instructions into ResearchDesk.</p></div><label>ResearchDesk prompt<textarea rows="12" readOnly value={formatPromptText||'Select “Copy ResearchDesk prompt” to copy the prepared instructions. Paste those instructions into ChatGPT together with your school document.'}/></label><div className="format-builder-actions"><button className="primary" onClick={copyFormatPrompt}>Copy ResearchDesk prompt</button><button className="secondary" onClick={()=>setFormatWizardStep(2)}>I have the GPT response →</button></div><p className="format-unverified-note">The prompt tells ChatGPT to extract the exact requirements and return a structured six-section blueprint. It also tells it not to invent missing rules.</p></div>}
  {formatWizardStep===2&&<div className="format-builder-pane"><h3>Bring ChatGPT's response back here.</h3><p className="muted">After ChatGPT analyses your school document, copy its complete JSON response and paste it into this single box. ResearchDesk will read the blueprint and prepare the fields for you.</p><label>Format Prompter<textarea rows="13" value={formatBlueprintText} onChange={e=>setFormatBlueprintText(e.target.value)} placeholder='Paste the complete JSON response from ChatGPT here...'/></label>{formatImportError&&<p className="format-import-error">{formatImportError}</p>}<div className="format-builder-actions"><button className="secondary" onClick={()=>setFormatWizardStep(1)}>Back</button><button className="primary" disabled={!formatBlueprintText.trim()} onClick={parseFormatBlueprint}>Read blueprint →</button></div></div>}
  {formatWizardStep===3&&formatBlueprint&&<form className="format-builder-pane" onSubmit={saveFormat}><h3>Review your extracted format.</h3><p className="muted">Check every field against the original school document. Nothing marked “Not stated in the source” has been guessed. You can edit the extracted details before saving.</p>
  <div className="format-preview-box">
    <div className="format-preview-group"><b>A. Format identity</b>
      {Object.entries(formatBlueprint.format_identity).map(([key,value])=><label>{key.replaceAll('_',' ')}<input value={value} onChange={e=>setFormatBlueprint(p=>({...p,format_identity:{...p.format_identity,[key]:e.target.value}}))}/></label>)}
      <label>Display name in your library<input required value={formatTitle} onChange={e=>setFormatTitle(e.target.value)}/></label>
      <label>Description<input value={formatDescription} onChange={e=>setFormatDescription(e.target.value)}/></label>
    </div>
    <div className="format-preview-group"><b>B. Preliminary pages</b><label>Pages in the required order, one per line<textarea rows={4} value={formatBlueprint.preliminary_pages.join('\n')} onChange={e=>setFormatBlueprint(p=>({...p,preliminary_pages:e.target.value.split('\n')}))}/></label></div>
    <div className="format-preview-group"><b>C. Chapter structure</b><p className="muted">Chapter titles are retained only where they represent reusable institutional structure. The writing builder will create the student’s actual subheadings from their assignment brief and research materials.</p>{formatBlueprint.chapters.map((chapter,index)=><div className="format-edit-group"><label>Chapter {index+1} title<input value={chapter.title} onChange={e=>setFormatBlueprint(p=>({...p,chapters:p.chapters.map((x,i)=>i===index?{...x,title:e.target.value}:x)}))}/></label><button type="button" className="text-button" onClick={()=>setFormatBlueprint(p=>({...p,chapters:p.chapters.filter((_,i)=>i!==index)}))}>Remove chapter</button></div>)}<button type="button" className="secondary small-button" onClick={()=>setFormatBlueprint(p=>({...p,chapters:[...p.chapters,{title:'Chapter '+(p.chapters.length+1)}]}))}>＋ Add chapter</button></div>
    <div className="format-preview-group"><b>D. Document settings</b>{Object.entries(formatBlueprint.document_settings).map(([key,value])=><label>{key.replaceAll('_',' ')}<input value={value} onChange={e=>setFormatBlueprint(p=>({...p,document_settings:{...p.document_settings,[key]:e.target.value}}))}/></label>)}</div>
    <div className="format-preview-group"><b>E. Visual materials</b>{Object.entries(formatBlueprint.visual_materials).map(([key,value])=><label>{key.replaceAll('_',' ')}<input value={value} onChange={e=>setFormatBlueprint(p=>({...p,visual_materials:{...p.visual_materials,[key]:e.target.value}}))}/></label>)}</div>
    <div className="format-preview-group"><b>F. Additional requirements</b><label>Other rules, one per line<textarea rows={3} value={formatBlueprint.additional_requirements.join('\n')} onChange={e=>setFormatBlueprint(p=>({...p,additional_requirements:e.target.value.split('\n')}))}/></label></div>
    <div className="format-preview-group"><b>Extraction notes</b><label>Unclear or missing details, one per line<textarea rows={3} value={formatBlueprint.items_to_confirm.join('\n')} onChange={e=>setFormatBlueprint(p=>({...p,items_to_confirm:e.target.value.split('\n')}))}/></label></div>
  </div><div className="format-builder-actions"><button type="button" className="secondary" onClick={()=>setFormatWizardStep(2)}>Back to Format Prompter</button><button className="primary">Save my format</button></div><p className="format-unverified-note">This format is saved privately to your account as unverified. It will not appear as an official shared format until an administrator checks and publishes it.</p></form>}</section></div>}
  {imagePickerOpen&&<div className="modal-backdrop" onMouseDown={e=>e.target===e.currentTarget&&setImagePickerOpen(false)}><section className="modal image-library-modal" role="dialog" aria-modal="true"><button type="button" className="modal-close" onClick={()=>setImagePickerOpen(false)}>×</button><span className="eyebrow">VISUAL MATERIALS</span><h2>Choose a photograph</h2><p className="muted">Select an image to insert at your saved cursor position. Its caption will be added underneath.</p><div className="manuscript-image-library">{assets.filter(a=>a.asset_type==='photograph').map(asset=><button type="button" className="manuscript-image-choice" key={asset.id} disabled={imageBusy} onClick={()=>insertLibraryImage(asset)}><span className="image-choice-icon">▧</span><span><strong>{asset.file_name}</strong><small>{asset.caption||asset.description||asset.extracted_text||'No caption added yet'}</small></span><b>Insert →</b></button>)}</div>{!assets.some(a=>a.asset_type==='photograph')&&<div className="empty-inline">No photographs saved yet. Upload them in Visual Materials first.</div>}{imageBusy&&<p className="tiny">Inserting photograph…</p>}</section></div>}
  {(notice||error)&&<div className={'toast '+(error?'toast-error':'')}>{error||notice}<button onClick={()=>{setNotice('');setError('')}}>×</button></div>}
  </div>;
}
createRoot(document.getElementById('root')).render(<App/>);