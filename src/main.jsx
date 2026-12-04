import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import pptxgen from 'pptxgenjs';
import { createRoot } from 'react-dom/client';
import { useEditor, EditorContent } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import Image from '@tiptap/extension-image';
import Placeholder from '@tiptap/extension-placeholder';
import { Table } from '@tiptap/extension-table';
import { TableRow } from '@tiptap/extension-table-row';
import { TableHeader } from '@tiptap/extension-table-header';
import { TableCell } from '@tiptap/extension-table-cell';
import {
  PanelLeftClose, PanelLeftOpen, Plus, FolderPlus, FilePlus2, MoreHorizontal,
  Sun, Moon, Leaf, BookOpen, Search, Download, Upload, Share2, Copy, FileText,
  FileDown, ImagePlus, Table2, Bold, Italic, List, ListOrdered, Heading1,
  Heading2, Quote, Link2, Undo2, Redo2, Trash2, X, Check, Menu, Settings2,
  ChevronDown, Languages, HardDrive, Save, AlignLeft, ExternalLink, FileArchive, Pencil
} from 'lucide-react';
import './style.css';
import { createEncryptedRecord, decryptEncryptedRecord, decryptEncryptedRecordWithKey, encryptWithKey, isEncryptedRecord } from './crypto';
import { AUTH_TEXT } from './authText';

const DB_NAME = 'notes-local-db';
const DB_VERSION = 1;
const LANGS = ['en','de','fr','es','it','nl','pl','ar'];
const UI = {
 en:{projects:'Projects',newProject:'New project',newNote:'New tab',search:'Search notes',untitled:'Untitled note',welcome:'Start writing…',saved:'Saved locally',saving:'Saving…',export:'Export',copy:'Copy text',txt:'Plain text (.txt)',md:'Markdown (.md)',pdf:'PDF (.pdf)',pptx:'PowerPoint (.pptx)',backup:'Backup all data',restore:'Restore backup',settings:'Settings',theme:'Theme',language:'Language',delete:'Delete',rename:'Rename',tabColor:'Tab color',table:'Insert table',tableRows:'Rows',tableCols:'Columns',tableHeader:'Header row',cancel:'Cancel',insertTable:'Insert table',image:'Insert image',wordCount:'words',tabs:'tabs',empty:'Choose a project or create one',confirmDelete:'Delete this item?',close:'Close',share:'Share',projectExport:'Project PDF (.pdf)',projectPptx:'Project PowerPoint (.pptx)',currentTab:'Current tab',allTabs:'All tabs',savedHint:'Your notes stay on this device.'},
 de:{projects:'Projekte',newProject:'Neues Projekt',newNote:'Neuer Tab',search:'Notizen durchsuchen',untitled:'Unbenannte Notiz',welcome:'Schreiben beginnen…',saved:'Lokal gespeichert',saving:'Speichern…',export:'Exportieren',copy:'Text kopieren',txt:'Textdatei (.txt)',md:'Markdown (.md)',pdf:'PDF (.pdf)',pptx:'PowerPoint (.pptx)',backup:'Alle Daten sichern',restore:'Sicherung wiederherstellen',settings:'Einstellungen',theme:'Farbschema',language:'Sprache',delete:'Löschen',rename:'Umbenennen',tabColor:'Tab color',table:'Tabelle einfügen',tableRows:'Zeilen',tableCols:'Spalten',tableHeader:'Kopfzeile',cancel:'Abbrechen',insertTable:'Tabelle einfügen',image:'Bild einfügen',wordCount:'Wörter',tabs:'Tabs',empty:'Projekt auswählen oder erstellen',confirmDelete:'Element löschen?',close:'Schließen',share:'Teilen',projectExport:'Projekt-PDF (.pdf)',projectPptx:'Project PowerPoint (.pptx)',currentTab:'Aktueller Tab',allTabs:'Alle Tabs',savedHint:'Deine Notizen bleiben auf diesem Gerät.'},
 fr:{projects:'Projets',newProject:'Nouveau projet',newNote:'Nouvel onglet',search:'Rechercher',untitled:'Note sans titre',welcome:'Commencer à écrire…',saved:'Enregistré localement',saving:'Enregistrement…',export:'Exporter',copy:'Copier le texte',txt:'Texte (.txt)',md:'Markdown (.md)',pdf:'PDF (.pdf)',pptx:'PowerPoint (.pptx)',backup:'Sauvegarder toutes les données',restore:'Restaurer',settings:'Paramètres',theme:'Thème',language:'Langue',delete:'Supprimer',rename:'Renommer',tabColor:'Tab color',table:'Insérer un tableau',tableRows:'Lignes',tableCols:'Colonnes',tableHeader:'En-tête',cancel:'Annuler',insertTable:'Insérer le tableau',image:'Insérer une image',wordCount:'mots',tabs:'onglets',empty:'Choisissez ou créez un projet',confirmDelete:'Supprimer cet élément ?',close:'Fermer',share:'Partager',projectExport:'PDF du projet (.pdf)',projectPptx:'Project PowerPoint (.pptx)',currentTab:'Onglet actuel',allTabs:'Tous les onglets',savedHint:'Vos notes restent sur cet appareil.'},
 es:{projects:'Proyectos',newProject:'Nuevo proyecto',newNote:'Nueva pestaña',search:'Buscar notas',untitled:'Nota sin título',welcome:'Empieza a escribir…',saved:'Guardado localmente',saving:'Guardando…',export:'Exportar',copy:'Copiar texto',txt:'Texto (.txt)',md:'Markdown (.md)',pdf:'PDF (.pdf)',pptx:'PowerPoint (.pptx)',backup:'Copia de seguridad',restore:'Restaurar copia',settings:'Ajustes',theme:'Tema',language:'Idioma',delete:'Eliminar',rename:'Renombrar',tabColor:'Tab color',table:'Insertar tabla',tableRows:'Filas',tableCols:'Columnas',tableHeader:'Fila de encabezado',cancel:'Cancelar',insertTable:'Insertar tabla',image:'Insertar imagen',wordCount:'palabras',tabs:'pestañas',empty:'Elige o crea un proyecto',confirmDelete:'¿Eliminar este elemento?',close:'Cerrar',share:'Compartir',projectExport:'PDF del proyecto (.pdf)',projectPptx:'Project PowerPoint (.pptx)',currentTab:'Pestaña actual',allTabs:'Todas las pestañas',savedHint:'Tus notas permanecen en este dispositivo.'},
 it:{projects:'Progetti',newProject:'Nuovo progetto',newNote:'Nuova scheda',search:'Cerca note',untitled:'Nota senza titolo',welcome:'Inizia a scrivere…',saved:'Salvato localmente',saving:'Salvataggio…',export:'Esporta',copy:'Copia testo',txt:'Testo (.txt)',md:'Markdown (.md)',pdf:'PDF (.pdf)',pptx:'PowerPoint (.pptx)',backup:'Backup di tutti i dati',restore:'Ripristina backup',settings:'Impostazioni',theme:'Tema',language:'Lingua',delete:'Elimina',rename:'Rinomina',tabColor:'Tab color',table:'Inserisci tabella',tableRows:'Righe',tableCols:'Colonne',tableHeader:'Riga intestazione',cancel:'Annulla',insertTable:'Inserisci tabella',image:'Inserisci immagine',wordCount:'parole',tabs:'schede',empty:'Scegli o crea un progetto',confirmDelete:'Eliminare questo elemento?',close:'Chiudi',share:'Condividi',projectExport:'PDF del progetto (.pdf)',projectPptx:'Project PowerPoint (.pptx)',currentTab:'Scheda attuale',allTabs:'Tutte le schede',savedHint:'Le note restano su questo dispositivo.'},
 nl:{projects:'Projecten',newProject:'Nieuw project',newNote:'Nieuw tabblad',search:'Notities zoeken',untitled:'Naamloze notitie',welcome:'Begin met schrijven…',saved:'Lokaal opgeslagen',saving:'Opslaan…',export:'Exporteren',copy:'Tekst kopiëren',txt:'Tekst (.txt)',md:'Markdown (.md)',pdf:'PDF (.pdf)',pptx:'PowerPoint (.pptx)',backup:'Alle gegevens back-uppen',restore:'Back-up herstellen',settings:'Instellingen',theme:'Thema',language:'Taal',delete:'Verwijderen',rename:'Hernoemen',tabColor:'Tab color',table:'Tabel invoegen',tableRows:'Rijen',tableCols:'Kolommen',tableHeader:'Kopregel',cancel:'Annuleren',insertTable:'Tabel invoegen',image:'Afbeelding invoegen',wordCount:'woorden',tabs:'tabbladen',empty:'Kies of maak een project',confirmDelete:'Dit item verwijderen?',close:'Sluiten',share:'Delen',projectExport:'Project-PDF (.pdf)',projectPptx:'Project PowerPoint (.pptx)',currentTab:'Huidig tabblad',allTabs:'Alle tabbladen',savedHint:'Je notities blijven op dit apparaat.'},
 pl:{projects:'Projekty',newProject:'Nowy projekt',newNote:'Nowa karta',search:'Szukaj notatek',untitled:'Notatka bez tytułu',welcome:'Zacznij pisać…',saved:'Zapisano lokalnie',saving:'Zapisywanie…',export:'Eksportuj',copy:'Kopiuj tekst',txt:'Tekst (.txt)',md:'Markdown (.md)',pdf:'PDF (.pdf)',pptx:'PowerPoint (.pptx)',backup:'Kopia zapasowa danych',restore:'Przywróć kopię',settings:'Ustawienia',theme:'Motyw',language:'Język',delete:'Usuń',rename:'Zmień nazwę',tabColor:'Tab color',table:'Wstaw tabelę',tableRows:'Wiersze',tableCols:'Kolumny',tableHeader:'Wiersz nagłówka',cancel:'Anuluj',insertTable:'Wstaw tabelę',image:'Wstaw obraz',wordCount:'słów',tabs:'karty',empty:'Wybierz lub utwórz projekt',confirmDelete:'Usunąć ten element?',close:'Zamknij',share:'Udostępnij',projectExport:'PDF projektu (.pdf)',projectPptx:'Project PowerPoint (.pptx)',currentTab:'Bieżąca karta',allTabs:'Wszystkie karty',savedHint:'Notatki pozostają na tym urządzeniu.'},
 ar:{projects:'المشاريع',newProject:'مشروع جديد',newNote:'علامة تبويب جديدة',search:'بحث في الملاحظات',untitled:'ملاحظة بلا عنوان',welcome:'ابدأ الكتابة…',saved:'تم الحفظ محلياً',saving:'جارٍ الحفظ…',export:'تصدير',copy:'نسخ النص',txt:'نص (.txt)',md:'Markdown (.md)',pdf:'PDF (.pdf)',pptx:'PowerPoint (.pptx)',backup:'نسخ احتياطي لكل البيانات',restore:'استعادة النسخة',settings:'الإعدادات',theme:'المظهر',language:'اللغة',delete:'حذف',rename:'إعادة تسمية',tabColor:'Tab color',table:'إدراج جدول',tableRows:'الصفوف',tableCols:'الأعمدة',tableHeader:'صف العنوان',cancel:'إلغاء',insertTable:'إدراج جدول',image:'إدراج صورة',wordCount:'كلمات',tabs:'علامات تبويب',empty:'اختر مشروعاً أو أنشئ مشروعاً',confirmDelete:'حذف هذا العنصر؟',close:'إغلاق',share:'مشاركة',projectExport:'PDF المشروع (.pdf)',projectPptx:'Project PowerPoint (.pptx)',currentTab:'علامة التبويب الحالية',allTabs:'كل علامات التبويب',savedHint:'تبقى ملاحظاتك على هذا الجهاز.'}
};

const REMEMBER_TEXT = {
 en:{remember:'Keep me signed in on this device',duration:'Remember for',one:'1 day',seven:'7 days',thirty:'30 days',warning:'A non-extractable key is stored in this browser profile. Anyone with access to this profile may open your notes during this period.'},
 de:{remember:'Auf diesem Gerät angemeldet bleiben',duration:'Angemeldet bleiben für',one:'1 Tag',seven:'7 Tage',thirty:'30 Tage',warning:'Ein nicht exportierbarer Schlüssel wird in diesem Browserprofil gespeichert. Wer Zugriff auf dieses Profil hat, kann deine Notizen während dieses Zeitraums öffnen.'},
 fr:{remember:'Rester connecté sur cet appareil',duration:'Durée',one:'1 jour',seven:'7 jours',thirty:'30 jours',warning:'Une clé non exportable est stockée dans ce profil de navigateur. Toute personne ayant accès à ce profil peut ouvrir vos notes pendant cette période.'},
 es:{remember:'Mantener la sesión en este dispositivo',duration:'Duración',one:'1 día',seven:'7 días',thirty:'30 días',warning:'Se guarda una clave no exportable en este perfil del navegador. Cualquier persona con acceso a este perfil podrá abrir tus notas durante este periodo.'},
 it:{remember:'Resta connesso su questo dispositivo',duration:'Durata',one:'1 giorno',seven:'7 giorni',thirty:'30 giorni',warning:'Una chiave non esportabile viene salvata in questo profilo del browser. Chiunque abbia accesso al profilo può aprire le note durante questo periodo.'},
 nl:{remember:'Aangemeld blijven op dit apparaat',duration:'Duur',one:'1 dag',seven:'7 dagen',thirty:'30 dagen',warning:'Er wordt een niet-exporteerbare sleutel opgeslagen in dit browserprofiel. Iedereen met toegang tot dit profiel kan je notities gedurende deze periode openen.'},
 pl:{remember:'Pozostań zalogowany na tym urządzeniu',duration:'Czas',one:'1 dzień',seven:'7 dni',thirty:'30 dni',warning:'Nieeksportowalny klucz jest przechowywany w tym profilu przeglądarki. Każda osoba mająca dostęp do profilu może otworzyć notatki w tym okresie.'},
 ar:{remember:'البقاء مسجلاً على هذا الجهاز',duration:'المدة',one:'يوم واحد',seven:'7 أيام',thirty:'30 يوماً',warning:'يتم تخزين مفتاح غير قابل للتصدير في ملف المتصفح هذا. يمكن لأي شخص لديه حق الوصول إلى هذا الملف فتح ملاحظاتك خلال هذه الفترة.'}
};

const uid = () => crypto.randomUUID();
const now = () => new Date().toISOString();
function openDB(){return new Promise((resolve,reject)=>{const req=indexedDB.open(DB_NAME,DB_VERSION);req.onupgradeneeded=()=>{const db=req.result;if(!db.objectStoreNames.contains('state'))db.createObjectStore('state',{keyPath:'id'});};req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error);});}
async function readStoredRecord(){const db=await openDB();return new Promise((resolve,reject)=>{const tx=db.transaction('state','readonly');const req=tx.objectStore('state').get('app');req.onsuccess=()=>resolve(req.result||null);req.onerror=()=>reject(req.error);tx.oncomplete=()=>db.close();tx.onerror=()=>db.close();});}
async function writeStoredRecord(record){const db=await openDB();return new Promise((resolve,reject)=>{const tx=db.transaction('state','readwrite');tx.objectStore('state').put(record);tx.oncomplete=()=>{db.close();resolve();};tx.onerror=()=>{db.close();reject(tx.error);};tx.onabort=()=>{db.close();reject(tx.error||new Error('IndexedDB write aborted'));};});}
const initial = () => {const pid=uid(),nid=uid();return {projects:[{id:pid,name:'My first project',created:now(),notes:[{id:nid,title:'Welcome',content:'<h1>Welcome to Notes</h1><p>Your notes are stored locally on this device.</p><p>Use the toolbar to format text, add links, tables and images.</p>',updated:now()}]}],activeProject:pid,activeNote:nid,theme:'paper',language:'en',sidebarOpen:true};};
function download(name,content,type='text/plain'){const blob=new Blob([content],{type});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=name;a.click();URL.revokeObjectURL(url);}
function plainFromHTML(html){const d=document.createElement('div');d.innerHTML=html;return d.innerText||d.textContent||'';}
function htmlToMarkdown(html){let out=html;out=out.replace(/<img[^>]*src="([^"]+)"[^>]*alt="([^"]*)"[^>]*>/gis,'![$2]($1)\n\n').replace(/<img[^>]*src="([^"]+)"[^>]*>/gis,'![]($1)\n\n').replace(/<a[^>]*href="([^"]+)"[^>]*>(.*?)<\/a>/gis,'[$2]($1)').replace(/<h1[^>]*>(.*?)<\/h1>/gis,'# $1\n\n').replace(/<h2[^>]*>(.*?)<\/h2>/gis,'## $1\n\n').replace(/<h3[^>]*>(.*?)<\/h3>/gis,'### $1\n\n').replace(/<strong[^>]*>(.*?)<\/strong>/gis,'**$1**').replace(/<b[^>]*>(.*?)<\/b>/gis,'**$1**').replace(/<em[^>]*>(.*?)<\/em>/gis,'*$1*').replace(/<i[^>]*>(.*?)<\/i>/gis,'*$1*').replace(/<li[^>]*>(.*?)<\/li>/gis,'- $1\n').replace(/<br\s*\/?>/gi,'\n').replace(/<\/p>/gi,'\n\n').replace(/<p[^>]*>/gi,'').replace(/<[^>]+>/g,'');return out.replace(/&nbsp;/g,' ').replace(/&amp;/g,'&').replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').trim();}
function App(){
 const [data,setData]=useState(null),[ready,setReady]=useState(false),[saving,setSaving]=useState(false);
 const [authStatus,setAuthStatus]=useState('loading'),[authError,setAuthError]=useState('');
 const [authLanguage,setAuthLanguage]=useState('en'),[setupKind,setSetupKind]=useState('new');
 const [password,setPassword]=useState(''),[confirmPassword,setConfirmPassword]=useState('');
 const keyRef=useRef(null),encryptionMetaRef=useRef(null),storedRecordRef=useRef(null),legacyDataRef=useRef(null);
 const saveQueueRef=useRef(Promise.resolve());
 const [search,setSearch]=useState(''),[showSettings,setShowSettings]=useState(false),[menu,setMenu]=useState(false);
 const [showTableDialog,setShowTableDialog]=useState(false);
 const [tableRows,setTableRows]=useState(3),[tableCols,setTableCols]=useState(3),[tableHeader,setTableHeader]=useState(true);
 const [rememberDevice,setRememberDevice]=useState(true),[rememberDays,setRememberDays]=useState('7');
 const [sidebarMobile,setSidebarMobile]=useState(false);
 const fileInput=useRef(null),restoreInput=useRef(null);
 const lang=data?.language||'en', t=UI[lang]||UI.en, rtl=lang==='ar';
 const authText=AUTH_TEXT[authLanguage]||AUTH_TEXT.en;
 useEffect(()=>{let cancelled=false;(async()=>{try{const record=await readStoredRecord();if(cancelled)return;if(!record){setSetupKind('new');setAuthLanguage('en');setAuthStatus('setup');return;}if(isEncryptedRecord(record)){storedRecordRef.current=record;setAuthLanguage(record.language||'en');if(record.rememberedKey&&Number(record.rememberUntil)>Date.now()){try{const result=await decryptEncryptedRecordWithKey(record,record.rememberedKey);if(cancelled)return;keyRef.current=result.key;encryptionMetaRef.current=result.meta;setData(result.data);setReady(true);setAuthStatus('ready');return;}catch{delete record.rememberedKey;delete record.rememberUntil;await writeStoredRecord(record);}}else if(record.rememberedKey){delete record.rememberedKey;delete record.rememberUntil;await writeStoredRecord(record);}if(!cancelled)setAuthStatus('unlock');return;}if(record.value&&Array.isArray(record.value.projects)){legacyDataRef.current=record.value;setSetupKind('migration');setAuthLanguage(record.value.language||'en');setAuthStatus('setup');return;}setAuthError(AUTH_TEXT.en.storage);setAuthStatus('fatal');}catch{if(!cancelled){setAuthError(AUTH_TEXT.en.storage);setAuthStatus('fatal');}}})();return()=>{cancelled=true;};},[]);
 useEffect(()=>{if(authStatus!=='ready'||!ready||!data||!keyRef.current||!encryptionMetaRef.current)return;setSaving(true);const snapshot=structuredClone(data),key=keyRef.current,meta={...encryptionMetaRef.current};const id=setTimeout(()=>{saveQueueRef.current=saveQueueRef.current.catch(()=>{}).then(async()=>{const record=await encryptWithKey(snapshot,key,meta);const remembered=storedRecordRef.current;if(remembered?.rememberedKey&&Number(remembered.rememberUntil)>Date.now()){record.rememberedKey=remembered.rememberedKey;record.rememberUntil=remembered.rememberUntil;}await writeStoredRecord(record);storedRecordRef.current=record;});saveQueueRef.current.then(()=>setSaving(false)).catch(()=>setSaving(false));},250);return()=>clearTimeout(id);},[data,ready,authStatus]);
 useEffect(()=>{if('serviceWorker'in navigator)navigator.serviceWorker.register('./sw.js').catch(()=>{});},[]);
 const project=data?.projects.find(p=>p.id===data.activeProject);
 const note=project?.notes.find(n=>n.id===data.activeNote);
 const update=(fn)=>setData(d=>{const n=structuredClone(d);fn(n);return n;});
 const setNoteContent=(html)=>update(d=>{const p=d.projects.find(x=>x.id===d.activeProject);const n=p?.notes.find(x=>x.id===d.activeNote);if(n){n.content=html;n.updated=now();}});
 const editor=useEditor({
  extensions:[StarterKit.configure({link:{openOnClick:true,autolink:true,linkOnPaste:true,HTMLAttributes:{target:'_blank',rel:'noopener noreferrer'}}}),Image.configure({allowBase64:true,inline:false}),Placeholder.configure({placeholder:t.welcome}),Table.configure({resizable:true}),TableRow,TableHeader,TableCell],
  content:note?.content||'<p></p>',contentType:'html',onUpdate:({editor})=>setNoteContent(editor.getHTML()),
  editorProps:{attributes:{class:'tiptap',spellcheck:'true'},handlePaste:(view,event)=>{const files=Array.from(event.clipboardData?.items||[]).map(i=>i.getAsFile?.()).filter(f=>f&&f.type.startsWith('image/'));if(!files.length)return false;files.forEach(file=>{const reader=new FileReader();reader.onload=()=>{const node=view.state.schema.nodes.image.create({src:reader.result,alt:file.name});const tr=view.state.tr.replaceSelectionWith(node);view.dispatch(tr);};reader.readAsDataURL(file);});return true;},handleDrop:(view,event)=>{const files=Array.from(event.dataTransfer?.files||[]).filter(f=>f.type.startsWith('image/'));if(!files.length)return false;files.forEach(file=>{const reader=new FileReader();reader.onload=()=>{const node=view.state.schema.nodes.image.create({src:reader.result,alt:file.name});const pos=view.posAtCoords({left:event.clientX,top:event.clientY})?.pos??view.state.selection.from;view.dispatch(view.state.tr.insert(pos,node));};reader.readAsDataURL(file);});return true;}}
 },[data?.activeNote]);
 useEffect(()=>{if(editor?.isInitialized&&note&&editor.getHTML()!==note.content)editor.commands.setContent(note.content||'<p></p>',false);},[data?.activeNote]);
 const patch=(key,value)=>update(d=>{d[key]=value;});
 const createProject=()=>{const name=prompt('Project name');if(!name?.trim())return;const p={id:uid(),name:name.trim(),created:now(),notes:[]};update(d=>{d.projects.push(p);d.activeProject=p.id;d.activeNote=null;});};
 const createNote=()=>{if(!project)return; if(project.notes.length>=20){alert('A project can contain up to 20 tabs.');return;}const n={id:uid(),title:t.untitled,content:'<p></p>',updated:now()};update(d=>{const p=d.projects.find(x=>x.id===d.activeProject);p.notes.push(n);d.activeNote=n.id;});};
 const renameProject=(p)=>{const name=prompt('Rename project',p.name);if(name?.trim())update(d=>{const x=d.projects.find(y=>y.id===p.id);x.name=name.trim();});};
 const renameNote=(n)=>{const title=prompt('Rename tab',n.title);if(title?.trim())update(d=>{const p=d.projects.find(x=>x.id===d.activeProject);p.notes.find(x=>x.id===n.id).title=title.trim();});};
 const setNoteColor=(noteId,color)=>update(d=>{const p=d.projects.find(x=>x.id===d.activeProject);const n=p?.notes.find(x=>x.id===noteId);if(n){if(color)n.color=color;else delete n.color;}});
 const deleteProject=(p)=>{if(!confirm(t.confirmDelete))return;update(d=>{d.projects=d.projects.filter(x=>x.id!==p.id);if(d.activeProject===p.id){d.activeProject=d.projects[0]?.id||null;d.activeNote=d.projects[0]?.notes[0]?.id||null;}});};
 const deleteNote=(n)=>{if(!confirm(t.confirmDelete))return;update(d=>{const p=d.projects.find(x=>x.id===d.activeProject);p.notes=p.notes.filter(x=>x.id!==n.id);d.activeNote=p.notes[0]?.id||null;});};
 const addImage=(file)=>{if(!file||!file.type.startsWith('image/'))return;const reader=new FileReader();reader.onload=()=>editor?.chain().focus().setImage({src:reader.result,alt:file.name}).run();reader.readAsDataURL(file);};
 const insertLink=()=>{const url=prompt('Enter URL');if(!url)return;const href=/^https?:\/\//i.test(url)?url:'https://'+url;editor?.chain().focus().extendMarkRange('link').setLink({href}).run();};
 const exportNote=async(kind,n=note)=>{if(!n)return;const html=n.content||'';const base=(n.title||'note').replace(/[^\p{L}\p{N}-]+/gu,'-');if(kind==='txt')download(base+'.txt',plainFromHTML(html));if(kind==='md')download(base+'.md',htmlToMarkdown(html),'text/markdown');if(kind==='pdf')printDocument([{title:n.title,content:html}],data.theme);if(kind==='pptx'){try{await exportNotesToPptx([{title:n.title,content:html}],base+'.pptx');}catch(error){console.error('PPTX export failed:',error);alert('Could not create the PowerPoint file.');}}};
 const exportProject=async(all=false,kind='pdf')=>{if(!project)return;const ns=all?project.notes:[note].filter(Boolean);if(!ns.length)return;if(kind==='pptx'){const base=(project.name||'project').replace(/[^\p{L}\p{N}-]+/gu,'-');try{await exportNotesToPptx(ns,base+'.pptx');}catch(error){console.error('PPTX export failed:',error);alert('Could not create the PowerPoint file.');}return;}printDocument(ns.map(n=>({title:n.title,content:n.content})),data.theme);};
 const copyNote=async()=>{if(!note)return;await navigator.clipboard.writeText(plainFromHTML(note.content));alert('Copied.');};
 const shareNote=async()=>{if(!note)return;const text=plainFromHTML(note.content);if(navigator.share){try{await navigator.share({title:note.title,text});}catch{}}else await navigator.clipboard.writeText(text);};
 const backup=async()=>{if(!data||!keyRef.current||!encryptionMetaRef.current)return;try{await saveQueueRef.current.catch(()=>{});const record=await encryptWithKey(data,keyRef.current,encryptionMetaRef.current);download('notes-encrypted-backup-'+new Date().toISOString().slice(0,10)+'.json',JSON.stringify(record,null,2),'application/json');}catch{alert('Could not create the encrypted backup.');}};
 const restore=async(e)=>{const f=e.target.files?.[0];if(!f)return;try{const parsed=JSON.parse(await f.text());let restored;if(isEncryptedRecord(parsed)){const backupPassword=prompt('Enter the master password used for this backup');if(!backupPassword)return;restored=(await decryptEncryptedRecord(parsed,backupPassword)).data;}else if(parsed.projects&&Array.isArray(parsed.projects)){if(!confirm('This backup is unencrypted. Import it and encrypt it with your current master password?'))return;restored=parsed;}else throw Error('Invalid backup');if(confirm('Replace all local Notes data with this backup?'))setData(restored);}catch{alert('Could not read this backup. Check the file and its password.');}finally{e.target.value='';}};
 const handleSetup=async(e)=>{e.preventDefault();setAuthError('');if(password.length<8){setAuthError(authText.short);return;}if(password!==confirmPassword){setAuthError(authText.mismatch);return;}try{const source=setupKind==='migration'?legacyDataRef.current:initial();const language=source?.language||authLanguage||'en';const {record,key,meta}=await createEncryptedRecord(source,password,language);if(rememberDevice){record.rememberedKey=key;record.rememberUntil=Date.now()+Number(rememberDays)*24*60*60*1000;}storedRecordRef.current=record;await writeStoredRecord(record);keyRef.current=key;encryptionMetaRef.current=meta;setAuthLanguage(language);setData(source);setReady(true);setPassword('');setConfirmPassword('');setAuthStatus('ready');}catch{setAuthError(authText.storage);}};
 const handleUnlock=async(e)=>{e.preventDefault();setAuthError('');try{const result=await decryptEncryptedRecord(storedRecordRef.current,password);const record={...storedRecordRef.current};if(rememberDevice){record.rememberedKey=result.key;record.rememberUntil=Date.now()+Number(rememberDays)*24*60*60*1000;}else{delete record.rememberedKey;delete record.rememberUntil;}await writeStoredRecord(record);storedRecordRef.current=record;keyRef.current=result.key;encryptionMetaRef.current=result.meta;setData(result.data);setReady(true);setPassword('');setAuthStatus('ready');}catch{setAuthError(authText.wrong);}};
 const searchMatches=useMemo(()=>{const q=search.toLowerCase();if(!q)return [];return data?.projects.flatMap(p=>p.notes.map(n=>({p,n}))).filter(({p,n})=>(p.name+' '+n.title+' '+plainFromHTML(n.content)).toLowerCase().includes(q))||[];},[search,data]);
 const wordCount=note?plainFromHTML(note.content).trim().split(/\s+/).filter(Boolean).length:0;
 if(authStatus==='loading')return <div className="auth-screen"><div className="auth-card">{authText.loading}</div></div>;
  if(authStatus!=='ready')return <div className="auth-screen" dir={authLanguage==='ar'?'rtl':'ltr'}><div className="auth-card"><div className="auth-brand"><BookOpen size={22}/><strong>Notes</strong></div>{authStatus==='fatal'?<><h1>{authText.fatalTitle}</h1><p>{authError||authText.storage}</p><button className="auth-submit" onClick={()=>window.location.reload()}>{authText.reload}</button></>:<><h1>{authStatus==='setup'?authText.setupTitle:authText.unlockTitle}</h1><p>{authStatus==='setup'?(setupKind==='migration'?authText.migrationIntro:authText.setupIntro):authText.unlockIntro}</p><form onSubmit={authStatus==='setup'?handleSetup:handleUnlock}><label htmlFor="notes-master-password">{authText.password}</label><input id="notes-master-password" type="password" autoComplete={authStatus==='setup'?'new-password':'current-password'} value={password} onChange={e=>setPassword(e.target.value)} required minLength={authStatus==='setup'?8:undefined}/>{authStatus==='setup'&&<><label htmlFor="notes-confirm-password">{authText.confirm}</label><input id="notes-confirm-password" type="password" autoComplete="new-password" value={confirmPassword} onChange={e=>setConfirmPassword(e.target.value)} required/></>}<div className="remember-box"><label className="remember-option"><input type="checkbox" checked={rememberDevice} onChange={e=>setRememberDevice(e.target.checked)}/>{(REMEMBER_TEXT[authLanguage]||REMEMBER_TEXT.en).remember}</label>{rememberDevice&&<label className="remember-duration">{(REMEMBER_TEXT[authLanguage]||REMEMBER_TEXT.en).duration}<select value={rememberDays} onChange={e=>setRememberDays(e.target.value)}><option value="1">{(REMEMBER_TEXT[authLanguage]||REMEMBER_TEXT.en).one}</option><option value="7">{(REMEMBER_TEXT[authLanguage]||REMEMBER_TEXT.en).seven}</option><option value="30">{(REMEMBER_TEXT[authLanguage]||REMEMBER_TEXT.en).thirty}</option></select></label>}<p>{(REMEMBER_TEXT[authLanguage]||REMEMBER_TEXT.en).warning}</p></div><button className="auth-submit" type="submit" disabled={!password||(authStatus==='setup'&&!confirmPassword)}>{authStatus==='setup'?authText.create:authText.unlock}</button></form>{authError&&<p className="auth-error" role="alert">{authError}</p>}<p className="auth-warning">{authText.noRecovery}</p></>}<div className="auth-credit">Notes by LuBi · © 2026</div></div></div>;
  if(!ready||!data)return <div className="loading">Notes</div>;
  return <div className={`app theme-${data.theme}`} dir={rtl?'rtl':'ltr'}>
  <aside className={`sidebar ${data.sidebarOpen?'':'collapsed'} ${sidebarMobile?'mobile-open':''}`}>
   <div className="brand"><div className="brand-mark"><BookOpen size={19}/></div><b>Notes</b><button className="icon-btn mobile-close" onClick={()=>setSidebarMobile(false)}><X/></button><button className="icon-btn collapse-btn" title="Collapse sidebar" onClick={()=>patch('sidebarOpen',!data.sidebarOpen)}><PanelLeftClose size={18}/></button></div>
   <div className="side-actions"><button className="primary-btn" onClick={createProject}><FolderPlus size={16}/><span>{t.newProject}</span></button></div>
   <div className="side-label">{t.projects}</div>
   <div className="project-list">{data.projects.map(p=><div className="project-wrap" key={p.id}><div className={`project-row ${p.id===data.activeProject?'selected':''}`}><button className="project-select" onClick={()=>update(d=>{d.activeProject=p.id;d.activeNote=d.projects.find(x=>x.id===p.id)?.notes[0]?.id||null;})}><span className="folder-dot"/><span className="project-name">{p.name}</span></button><button className="tiny-btn" title="Project options" onClick={()=>{const a=prompt('Type: rename or delete');if(a==='rename')renameProject(p);if(a==='delete')deleteProject(p);}}><MoreHorizontal size={16}/></button></div>{p.id===data.activeProject&&p.notes.length>0&&<div className="side-notes">{p.notes.map(n=><div className="side-note-row" key={n.id}><button className={`side-note ${n.id===data.activeNote?'active':''}`} onClick={()=>{patch('activeNote',n.id);setSidebarMobile(false);}}><FileText size={14}/><span>{n.title}</span></button><button className="side-note-rename" title={t.rename} aria-label={`${t.rename}: ${n.title}`} onClick={()=>renameNote(n)}><Pencil size={13}/></button></div>)}</div>}</div>)}</div>
   <div className="sidebar-bottom"><div className="local-label"><HardDrive size={14}/><span>Local storage only</span></div><button className="text-btn" onClick={()=>setShowSettings(true)}><Settings2 size={16}/>{t.settings}</button><div className="app-credit">Notes by LuBi · © 2026</div></div>
  </aside>
  <main className="main">
   <header className="topbar"><div className="top-left"><button className="icon-btn mobile-menu" onClick={()=>setSidebarMobile(true)}><Menu/></button>{!data.sidebarOpen&&<button className="icon-btn desktop-open" onClick={()=>patch('sidebarOpen',true)}><PanelLeftOpen/></button>}<div className="breadcrumb">{project?.name||'Notes'}{note&&<><span>/</span><strong>{note.title}</strong></>}</div></div><div className="top-actions"><div className="save-state">{saving?<><span className="saving-dot"/>{t.saving}</>:<><Check size={14}/>{t.saved}</>}</div><button className="icon-btn" title="Settings" onClick={()=>setShowSettings(true)}><Settings2 size={18}/></button><button className="icon-btn" title="Export" onClick={()=>setMenu(!menu)}><Download size={18}/></button></div></header>
   {menu&&<div className="export-menu"><b>{t.export}</b><button onClick={()=>{copyNote();setMenu(false)}}><Copy/> {t.copy}</button><button onClick={()=>{exportNote('txt');setMenu(false)}}><FileText/> {t.txt}</button><button onClick={()=>{exportNote('md');setMenu(false)}}><FileText/> {t.md}</button><button onClick={()=>{exportNote('pdf');setMenu(false)}}><FileDown/> {t.pdf}</button><button onClick={()=>{exportNote('pptx');setMenu(false)}}><FileDown/> {t.pptx}</button><hr/><button onClick={()=>{exportProject(true);setMenu(false)}}><FileArchive/> {t.projectExport}</button><button onClick={()=>{exportProject(true,'pptx');setMenu(false)}}><FileArchive/> {t.projectPptx}</button><button onClick={()=>{backup();setMenu(false)}}><HardDrive/> {t.backup}</button><button onClick={()=>{restoreInput.current?.click();setMenu(false)}}><Upload/> {t.restore}</button></div>}
   {project&&<div className="tabs-bar"><div className="tabs-scroll">{project.notes.map(n=><div className={`tab ${n.id===data.activeNote?'active':''}`} key={n.id} style={n.color?{backgroundColor:n.color+'18',borderBottomColor:n.color}:undefined}><select className="tab-color-select" title={t.tabColor} aria-label={`${t.tabColor}: ${n.title}`} value={n.color||''} onChange={e=>setNoteColor(n.id,e.target.value)} style={{backgroundColor:n.color||'var(--panel2)',borderColor:n.color||'var(--line)'}}><option value="">None</option><option value="#e57373">Red</option><option value="#f0ad4e">Orange</option><option value="#e5c84b">Yellow</option><option value="#72ad83">Green</option><option value="#65a9c8">Blue</option><option value="#8b8bd1">Purple</option><option value="#c17ca8">Pink</option><option value="#9b9182">Grey</option></select><button className="tab-name" onClick={()=>patch('activeNote',n.id)} onDoubleClick={()=>renameNote(n)} title="Double-click to rename">{n.title}</button><button className="tab-close" title="Delete tab" onClick={()=>deleteNote(n)}><X size={13}/></button></div>)}</div><button className="add-tab" onClick={createNote} disabled={project.notes.length>=20} title={t.newNote}><Plus size={17}/></button><span className="tab-count">{project.notes.length}/20</span></div>}
   {note&&editor?<><div className="toolbar">
    <button title="Bold" onClick={()=>editor.chain().focus().toggleBold().run()} className={editor.isActive('bold')?'pressed':''}><Bold/></button><button title="Italic" onClick={()=>editor.chain().focus().toggleItalic().run()} className={editor.isActive('italic')?'pressed':''}><Italic/></button><span className="tool-sep"/>
    <button title="Heading 1" onClick={()=>editor.chain().focus().toggleHeading({level:1}).run()}><Heading1/></button><button title="Heading 2" onClick={()=>editor.chain().focus().toggleHeading({level:2}).run()}><Heading2/></button><span className="tool-sep"/>
    <button title="Bullet list" onClick={()=>editor.chain().focus().toggleBulletList().run()}><List/></button><button title="Numbered list" onClick={()=>editor.chain().focus().toggleOrderedList().run()}><ListOrdered/></button><button title="Quote" onClick={()=>editor.chain().focus().toggleBlockquote().run()}><Quote/></button><span className="tool-sep"/>
    <button title="Insert link" onClick={insertLink}><Link2/></button><button title={t.image} onClick={()=>fileInput.current?.click()}><ImagePlus/></button><button title={t.table} onClick={()=>{setTableRows(3);setTableCols(3);setTableHeader(true);setShowTableDialog(true);}}><Table2/></button><span className="tool-sep"/>
    <button title="Undo" onClick={()=>editor.chain().focus().undo().run()}><Undo2/></button><button title="Redo" onClick={()=>editor.chain().focus().redo().run()}><Redo2/></button>
    <input ref={fileInput} hidden type="file" accept="image/*" onChange={e=>{addImage(e.target.files?.[0]);e.target.value='';}}/>
   </div>
   {showTableDialog&&<div className="modal-backdrop" onClick={()=>setShowTableDialog(false)}>
    <div className="settings-modal table-dialog" onClick={e=>e.stopPropagation()}>
     <div className="modal-head"><h2>{t.table}</h2><button className="icon-btn" onClick={()=>setShowTableDialog(false)}><X/></button></div>
     <label>{t.tableRows} (2–12)</label>
     <select value={tableRows} onChange={e=>setTableRows(Number(e.target.value))}>{Array.from({length:11},(_,i)=>i+2).map(value=><option key={value} value={value}>{value}</option>)}</select>
     <label>{t.tableCols} (2–12)</label>
     <select value={tableCols} onChange={e=>setTableCols(Number(e.target.value))}>{Array.from({length:11},(_,i)=>i+2).map(value=><option key={value} value={value}>{value}</option>)}</select>
     <label className="table-header-option"><input type="checkbox" checked={tableHeader} onChange={e=>setTableHeader(e.target.checked)}/>{t.tableHeader}</label>
     <div className="table-dialog-actions">
      <button className="text-btn" onClick={()=>setShowTableDialog(false)}>{t.cancel}</button>
      <button className="primary-btn" onClick={()=>{editor.chain().focus().insertTable({rows:tableRows,cols:tableCols,withHeaderRow:tableHeader}).run();setShowTableDialog(false);}}>{t.insertTable}</button>
     </div>
    </div>
   </div>}
   <section className="editor-wrap"><EditorContent editor={editor}/></section><footer className="editor-footer"><span>{wordCount} {t.wordCount}</span><span>{t.savedHint}</span></footer></>:<div className="empty-state"><BookOpen size={34}/><h2>{t.empty}</h2><p>Create a project and add your first tab.</p>{!project&&<button className="primary-btn" onClick={createProject}><Plus size={16}/>{t.newProject}</button>}{project&&!note&&<button className="primary-btn" onClick={createNote}><Plus size={16}/>{t.newNote}</button>}</div>}
  </main>
  <input ref={restoreInput} hidden type="file" accept="application/json,.json" onChange={restore}/>
  {showSettings&&<div className="modal-backdrop" onClick={()=>setShowSettings(false)}><div className="settings-modal" onClick={e=>e.stopPropagation()}><div className="modal-head"><h2>{t.settings}</h2><button className="icon-btn" onClick={()=>setShowSettings(false)}><X/></button></div><label>{t.theme}</label><div className="theme-options">{[['paper','Paper'],['minimal','Minimal'],['dark','Dark'],['forest','Forest']].map(([v,n])=><button key={v} className={data.theme===v?'chosen':''} onClick={()=>patch('theme',v)}>{v==='paper'?<Sun/>:v==='dark'?<Moon/>:v==='forest'?<Leaf/>:<AlignLeft/>}{n}</button>)}</div><label>{t.language}</label><select value={lang} onChange={e=>patch('language',e.target.value)}>{LANGS.map(v=><option key={v} value={v}>{({en:'English',de:'Deutsch',fr:'Français',es:'Español',it:'Italiano',nl:'Nederlands',pl:'Polski',ar:'العربية'})[v]}</option>)}</select><p className="privacy-note"><HardDrive size={16}/> {t.savedHint} No account, analytics or cloud sync.</p><button className="primary-btn full" onClick={()=>setShowSettings(false)}>{t.close}</button></div></div>}
 </div>;
}
async function exportNotesToPptx(notes, filename){
 const pptx = new pptxgen();
 pptx.layout = 'LAYOUT_WIDE';
 pptx.author = 'Notes by LuBi';
 pptx.subject = 'Notes export';
 pptx.title = filename.replace(/\.pptx$/i,'');
 pptx.theme = { headFontFace:'Aptos Display', bodyFontFace:'Aptos', lang:'en-US' };
 const margin = 0.65;
 const contentWidth = 12.03;
 const bottom = 7.05;
 let slide = null;
 let y = 0;
 let currentTitle = '';

 const addSlide = (title, continuation=false) => {
  slide = pptx.addSlide();
  slide.background = { color:'FFFFFF' };
  slide.addText(title, {
   x:margin, y:0.38, w:contentWidth, h:continuation?0.38:0.55,
   fontFace:'Aptos Display', fontSize:continuation?15:23,
   bold:true, color:'26352D', margin:0, valign:'mid'
  });
  y = continuation ? 0.95 : 1.12;
 };

 const addTextBlock = (text, options={}) => {
  const clean = String(text || '').replace(/\s+/g,' ').trim();
  if (!clean) return;
  const words = clean.split(/\s+/);
  const chunks = [];
  let chunk = '';
  for (const word of words) {
   const candidate = chunk ? chunk + ' ' + word : word;
   if (candidate.length > 650 && chunk) {
    chunks.push(chunk);
    chunk = word;
   } else chunk = candidate;
  }
  if (chunk) chunks.push(chunk);

  for (const part of chunks) {
   const lines = Math.max(1, Math.ceil(part.length / 125));
   const h = Math.min(2.0, Math.max(0.28, lines * (options.fontSize || 11) / 72 * 1.35 + 0.08));
   if (y + h > bottom) addSlide(currentTitle, true);
   slide.addText(part, {
    x:margin + (options.indent || 0), y, w:contentWidth - (options.indent || 0), h,
    fontFace:'Aptos', fontSize:options.fontSize || 11,
    color:'303630', margin:0, valign:'top',
    bold:!!options.bold, italic:!!options.italic,
    paraSpaceAfterPt:3,
   });
   y += h + (options.gap ?? 0.10);
  }
 };

 for (const note of (notes || [])) {
  currentTitle = note.title || 'Untitled note';
  addSlide(currentTitle);
  const doc = new DOMParser().parseFromString(note.content || '', 'text/html');

  const processNode = async (node) => {
   if (node.nodeType === Node.TEXT_NODE) {
    addTextBlock(node.textContent);
    return;
   }
   if (node.nodeType !== Node.ELEMENT_NODE) return;
   const tag = node.tagName.toLowerCase();

   if (tag === 'table') {
    const tableRows = Array.from(node.querySelectorAll('tr')).map(tr =>
     Array.from(tr.querySelectorAll('th,td')).map(cell => ({
      text:(cell.innerText || cell.textContent || '').trim(),
      options:cell.tagName.toLowerCase()==='th' ? {bold:true,fill:'E8EEE9'} : {}
     }))
    ).filter(row=>row.length);
    if (tableRows.length) {
     const tableHeight = Math.max(0.55, tableRows.length * 0.34);
     if (y + Math.min(tableHeight,4.2) > bottom) addSlide(currentTitle,true);
     slide.addTable(tableRows, {
      x:margin, y, w:contentWidth,
      border:{type:'solid',color:'D5DAD6',pt:0.6},
      fontFace:'Aptos',fontSize:9,color:'303630',
      margin:0.06,rowH:0.30,
      autoPage:true
     });
     y += tableHeight + 0.18;
    }
    return;
   }

   if (tag === 'img') {
    const src = node.getAttribute('src') || '';
    if (src.startsWith('data:image/')) {
     try {
      const image = new Image();
      image.src = src;
      await image.decode();
      const scale = Math.min(6.5 / image.naturalWidth, 3.6 / image.naturalHeight, 1);
      const w = image.naturalWidth * scale;
      const h = image.naturalHeight * scale;
      if (y + h > bottom) addSlide(currentTitle,true);
      slide.addImage({data:src,x:margin,y,w,h});
      y += h + 0.18;
     } catch {
      addTextBlock('[Image could not be embedded]',{italic:true,fontSize:9});
     }
    } else {
     const alt = node.getAttribute('alt') || 'Embedded image';
     addTextBlock('[Image: '+alt+' — external image not embedded]',{italic:true,fontSize:9});
    }
    return;
   }

   if (tag === 'ul' || tag === 'ol') {
    Array.from(node.children).filter(el=>el.tagName.toLowerCase()==='li').forEach((li,index)=>{
     const prefix = tag==='ol' ? (index+1)+'. ' : '• ';
     addTextBlock(prefix+(li.innerText || li.textContent || ''),{indent:0.12,gap:0.04});
    });
    y += 0.06;
    return;
   }

   if (tag === 'div' || tag === 'section' || tag === 'article') {
    for (const child of Array.from(node.childNodes)) await processNode(child);
    return;
   }

   const text = node.innerText || node.textContent || '';
   if (tag === 'h1') addTextBlock(text,{fontSize:19,bold:true,gap:0.12});
   else if (tag === 'h2') addTextBlock(text,{fontSize:16,bold:true,gap:0.10});
   else if (tag === 'h3') addTextBlock(text,{fontSize:13,bold:true,gap:0.08});
   else if (tag === 'blockquote') addTextBlock(text,{italic:true,indent:0.18,gap:0.12});
   else if (tag === 'p' || tag === 'pre') addTextBlock(text,{gap:0.12});
   else if (text.trim()) addTextBlock(text);
  };

  for (const child of Array.from(doc.body.childNodes)) await processNode(child);
 }
 if (!slide) addSlide('Notes');
 await pptx.writeFile({ fileName:filename });
}

function printDocument(notes,theme){const w=window.open('','_blank');if(!w){alert('Please allow pop-ups to export PDF.');return;}const html=notes.map(n=>`<article><h1>${escapeHTML(n.title)}</h1>${n.content}</article>`).join('<div class="pagebreak"></div>');w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>Notes export</title><style>body{font:11pt/1.6 Arial,sans-serif;color:#222;max-width:780px;margin:40px auto;padding:0 24px}h1{font-size:23pt}h2{font-size:17pt}table{border-collapse:collapse;width:100%;margin:16px 0}td,th{border:1px solid #999;padding:7px;text-align:left}img{max-width:100%;height:auto}blockquote{border-left:3px solid #888;padding-left:14px;color:#555}.pagebreak{break-before:page}@media print{body{margin:0 auto}.pagebreak{break-before:page}}</style></head><body>${html}<script>window.onload=()=>window.print()<\/script></body></html>`);w.document.close();}
function escapeHTML(s=''){return s.replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
createRoot(document.getElementById('root')).render(<App/>);
