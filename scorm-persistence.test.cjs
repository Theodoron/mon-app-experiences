const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const test = require('node:test');
const source = fs.readFileSync('src/ExperienceApp.jsx', 'utf8');
function fixture() {
  const context = { window: {}, alerts: [], alert(message) { context.alerts.push(message); } };
  vm.createContext(context);
  vm.runInContext(source.slice(source.indexOf('const LZString'), source.indexOf('/* ===== UI helpers =====')) + ';globalThis.subject={Codec,SCORM,exampleExperience,emptyExperience};', context);
  const start = source.indexOf('  function persist(');
  const end = source.indexOf('  // Handlers', start);
  vm.runInContext(source.slice(start, end) + ';globalThis.persist=persist;', context);
  return context;
}
test('SCORM 1.2 saves and restores the example plus a new fiche within 4096 characters', () => {
  const c = fixture(), {Codec, SCORM, exampleExperience, emptyExperience} = c.subject;
  let stored = '', commits = 0;
  SCORM.api = { LMSSetValue(key, value) { if (key === 'cmi.suspend_data') { if(value.length > 4096) return 'false'; stored=value; } return 'true'; }, LMSGetValue() {return 'incomplete';}, LMSCommit() { commits++; return 'true'; } };
  SCORM.version = '1.2';
  const items = [exampleExperience, {...emptyExperience(), titre:'Mon stage', mission:'Accueil du public et suivi des dossiers'}];
  c.legacy = JSON.stringify({v:3,c:'lz-uri',data:items});
  vm.runInContext('globalThis.oldSize=(PREFIX_URI+LZString.compressToEncodedURIComponent(legacy)).length',c);
  assert.ok(c.oldSize > 4096, 'old format reproduces the SCORM 1.2 overflow');
  console.log('Previous format characters:', c.oldSize);
  assert.equal(c.persist(items), true);
  assert.ok(stored.length < 4096);
  assert.equal(JSON.stringify(Codec.decode(stored)), JSON.stringify(items));
  assert.equal(commits, 1);
  assert.equal(c.alerts.length, 0);
  console.log('Stored characters:', stored.length);
});
test('edited examples keep their changes; legacy v3 saves remain readable', () => {
  const c=fixture(), {Codec,exampleExperience}=c.subject;
  const edited=[{...exampleExperience,titre:'Exemple modifie'}];
  assert.equal(JSON.stringify(Codec.decode(Codec.encode(edited))),JSON.stringify(edited));
  c.legacy=JSON.stringify({v:3,c:'lz-uri',data:edited});
  vm.runInContext('globalThis.encodedLegacy=PREFIX_URI+LZString.compressToEncodedURIComponent(legacy)',c);
  assert.equal(JSON.stringify(Codec.decode(c.encodedLegacy)),JSON.stringify(edited));
});
test('Moodle rejection and commit failure are reported rather than silently accepted', () => {
  const c=fixture(), {SCORM,emptyExperience}=c.subject;
  SCORM.version='1.2';
  SCORM.api={LMSSetValue(){return 'false';}, LMSCommit(){throw Error('must not commit rejected data');}};
  assert.equal(c.persist([emptyExperience()]),false);
  assert.equal(c.alerts.length,1);
  SCORM.api={LMSSetValue(){return 'true';},LMSGetValue(){return 'incomplete';},LMSCommit(){return 'false';}};
  assert.equal(c.persist([emptyExperience()]),false);
  assert.equal(c.alerts.length,2);
});
test('SCORM initialization remains valid when React initializes effects twice', () => {
  const c=fixture(), {SCORM}=c.subject;let count=0;
  c.window.API={LMSInitialize(){count++;return count===1?'true':'false';}};
  assert.equal(SCORM.init(),true);assert.equal(SCORM.init(),true);
  assert.equal(count,1);assert.equal(SCORM.version,'1.2');
});

test('SCORM 2004 saves more than 4096 characters and restores 40 fiches in a new session', () => {
  const c=fixture(), {SCORM,Codec,emptyExperience,exampleExperience}=c.subject;
  const saved={};let commits=0;
  function api() {return {
    Initialize(){return 'true';},
    SetValue(key,value){if(key==='cmi.suspend_data' && value.length>64000)return 'false';saved[key]=value;return 'true';},
    GetValue(key){return saved[key] || '';},
    Commit(){commits++;return 'true';},
    Terminate(){return 'true';}
  };}
  c.window.API_1484_11=api();
  assert.equal(SCORM.init(),true);assert.equal(SCORM.version,'2004');
  let seed=12345;
  function content() {let text='';for(let i=0;i<800;i++){seed=(seed*1664525+1013904223)>>>0;text+=String.fromCharCode(97+((seed>>>16)%26));}return text;}
  const items=[exampleExperience,...Array.from({length:40},(_,i)=>({...emptyExperience(),numero:String(i+1),titre:'Experience '+i,notes:content()}))];
  assert.equal(c.persist(items),true);
  assert.ok(saved['cmi.suspend_data'].length>4096);
  assert.ok(saved['cmi.suspend_data'].length<=64000);
  assert.equal(saved['cmi.exit'],'suspend');assert.equal(commits,1);
  assert.equal(SCORM.finish(),true);
  const next=fixture();next.window.API_1484_11=api();assert.equal(next.subject.SCORM.init(),true);
  assert.equal(JSON.stringify(next.subject.Codec.decode(next.subject.SCORM.getSuspendData())),JSON.stringify(items));
  assert.equal(c.alerts.length,0);
  console.log('SCORM 2004 saved characters:',Codec.encode(items).length);
});
