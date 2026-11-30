/* SM App features, school master lists.
   School Master List: reads a department Excel file and extracts the school profile fields.
   School Directory: search every school in the master list, view a profile, activate it for use. */

xAddMenu('Admin',['School Directory','School Master List']);
T.Schools='name,emisNo,district,province,phone,email,address,year,terms:number,sector,schoolType,phase,specialisation,circuit,quintile,noFee,urbanRural,learners:number,educators:number,principal,postalAddress,status,active:sel(Yes|No),municipality';

/* ---------- what to extract from the department's columns ---------- */
var ZML_PROV={GT:'Gauteng',KZN:'KwaZulu-Natal',KZ:'KwaZulu-Natal',EC:'Eastern Cape',FS:'Free State',LP:'Limpopo',MP:'Mpumalanga',NC:'Northern Cape',NW:'North West',WC:'Western Cape'};
var ZML_ALIAS={natemis:'emisNo',nationalemis:'emisNo',emis:'emisNo',emisno:'emisNo',emisnumber:'emisNo',officialinstitutionname:'name',institutionname:'name',schoolname:'name',nameofschool:'name',
 province:'province',status:'status',datayear:'dataYear',eidistrict:'district',district:'district',educationdistrict:'district',eicircuit:'circuit',circuit:'circuit',
 sector:'sector',typedoe:'schoolType',schooltype:'schoolType',phaseped:'phase',phase:'phase',specialisation:'specialisation',quintile:'quintile',nofeeschool:'noFee',nofee:'noFee',urbanrural:'urbanRural',ownerland:'ownerLand',
 telephone:'phone',phone:'phone',telephoneno:'phone',email:'email',emailaddress:'email',streetaddress:'address',physicaladdress:'address',postaladdress:'postalAddress',addressee:'principal',principal:'principal',
 suburb:'suburb',towncity:'town',town:'town',dmunname:'municipality',municipality:'municipality',gislong:'lng',gislat:'lat'};
var ZML_GROUP={core:['emisNo','name','province','district','circuit','status','dataYear'],profile:['sector','schoolType','phase','specialisation','quintile','noFee','urbanRural','learners','educators','ownerLand'],contact:['phone','email','address','postalAddress','principal'],location:['suburb','town','municipality','lat','lng']};
function zmlField(col){var n=String(col).toLowerCase().replace(/[^a-z0-9]/g,'');if(/^learners\d{4}$/.test(n))return'learners';if(/^educators\d{4}$/.test(n))return'educators';return ZML_ALIAS[n]||''}
function zmlGroup(f){for(var g in ZML_GROUP)if(ZML_GROUP[g].indexOf(f)>-1)return g;return''}
function zmlTitle(s){return String(s).toLowerCase().replace(/(^|[\s\-\/(])([a-z\u00c0-\u00ff])/g,function(m,a,b){return a+b.toUpperCase()}).replace(/\b(Ii|Iii|Iv)\b/g,function(x){return x.toUpperCase()})}
function zmlClean(v,f,tidy){
 v=String(v==null?'':v).trim();
 if(f==='province'&&ZML_PROV[v.toUpperCase()])return ZML_PROV[v.toUpperCase()];
 if(f==='name'&&tidy)return zmlTitle(v);
 if(f==='principal'&&tidy)return zmlTitle(v);
 if(f==='phone')return v.replace(/[^\d+]/g,'');
 if(f==='learners'||f==='educators'){var n=Number(v.replace(/[^\d.]/g,''));return isNaN(n)||v===''?'':n}
 if(f==='lat'||f==='lng'){var x=Number(v);return isNaN(x)||v===''?'':x}
 if(f==='emisNo')return v.replace(/\.0+$/,'');
 return v}
/* pure step: turn spreadsheet rows into directory records */
function zmlBuild(rows,groups,tidy,source){
 var hdr=rows.length?Object.keys(rows[0]):[],map={};hdr.forEach(function(h){var f=zmlField(h);if(f&&groups[zmlGroup(f)])map[h]=f});
 var out=[];rows.forEach(function(r){var o={source:source};Object.keys(map).forEach(function(h){o[map[h]]=zmlClean(r[h],map[h],tidy)});if(o.emisNo&&o.name)out.push(o)});
 return{map:map,records:out,ignored:hdr.filter(function(h){return!map[h]})}}

var ZML={rows:[],file:'',wb:null};
async function zmlPage(){
 $('#main').innerHTML='<h2>School Master List</h2><div class="note">Upload a department master list (Excel). SM App finds the columns it needs, such as school name, EMIS number, district, phase, sector, quintile, contact details and location, and ignores the rest. Run this once per province, and again whenever the department publishes a new list: schools already in the directory are updated, not duplicated.</div><div class="card"><div class="bar"><label>Master list file<input id="zf" type="file" accept=".xlsx,.xls,.csv"></label><label>Sheet<select id="zs"></select></label></div><div class="bar"><label style="flex-direction:row;align-items:center"><input id="zg1" type="checkbox" checked disabled> Core (name, EMIS, province, district)</label><label style="flex-direction:row;align-items:center"><input id="zg2" type="checkbox" checked> Profile (sector, phase, quintile, learners)</label><label style="flex-direction:row;align-items:center"><input id="zg3" type="checkbox" checked> Contact (phone, address)</label><label style="flex-direction:row;align-items:center"><input id="zg4" type="checkbox" checked> Location (town, GPS)</label><label style="flex-direction:row;align-items:center"><input id="zt" type="checkbox" checked> Tidy names (Title Case)</label></div><div id="zm"></div></div>';
 $('#zf').onchange=zmlFile;$('#zs').onchange=zmlSheet;['zg2','zg3','zg4','zt'].forEach(function(i){$('#'+i).onchange=zmlPreview})}
async function zmlFile(ev){
 var f=ev.target.files[0];if(!f)return;ZML.file=f.name;
 try{$('#zm').innerHTML='<p>Reading file...</p>';await loadScript(LIB.xlsx);ZML.wb=XLSX.read(await f.arrayBuffer(),{type:'array'});
  $('#zs').innerHTML=opts(ZML.wb.SheetNames.map(function(n){return[n,n]}),ZML.wb.SheetNames[0]);zmlSheet()}catch(e){toast(e.message)}}
function zmlSheet(){ZML.rows=XLSX.utils.sheet_to_json(ZML.wb.Sheets[$('#zs').value],{defval:'',raw:false});zmlPreview()}
function zmlOpts(){return{profile:$('#zg2').checked,contact:$('#zg3').checked,location:$('#zg4').checked,core:true}}
function zmlPreview(){
 var b=zmlBuild(ZML.rows,zmlOpts(),$('#zt').checked,ZML.file);ZML.out=b;
 var prov={};b.records.forEach(function(r){prov[r.province]=(prov[r.province]||0)+1});
 $('#zm').innerHTML='<p><b>'+ZML.rows.length+' rows read, '+b.records.length+' schools found</b>'+(Object.keys(prov).length?' ('+Object.keys(prov).map(function(k){return esc(k)+': '+prov[k]}).join(', ')+')':'')+'.</p>'+
 (b.records.length?'':'<div class="card err">No EMIS number and school name columns were found. Check that this is a master list.</div>')+
 '<div class="tw"><table><thead><tr><th>Column in your file</th><th>Goes into</th></tr></thead><tbody>'+Object.keys(b.map).map(function(h){return'<tr><td>'+esc(h)+'</td><td>'+esc(b.map[h])+' <span class="note">('+zmlGroup(b.map[h])+')</span></td></tr>'}).join('')+'</tbody></table></div><div class="note">Ignored columns: '+(b.ignored.length?esc(b.ignored.slice(0,40).join(', '))+(b.ignored.length>40?'...':''):'none')+'</div>'+
 (b.records.length?'<div class="note">Example: '+esc(JSON.stringify(b.records[0]).slice(0,400))+'</div><div class="bar"><button class="p" onclick="zmlRun()">Import '+b.records.length+' schools</button></div><div id="zp" class="note"></div>':'')}
async function zmlRun(){
 var recs=ZML.out.records,added=0,upd=0;if(!recs.length)return;
 if(!confirm('Import '+recs.length+' schools into the master list?'))return;
 try{for(var i=0;i<recs.length;i+=400){var d=await api('dirImport',{table:'SchoolDirectory',records:recs.slice(i,i+400)});added+=d.added;upd+=d.updated;$('#zp').textContent='Imported '+Math.min(i+400,recs.length)+' of '+recs.length+'...'}
  $('#zp').innerHTML='<b>Done.</b> '+added+' schools added, '+upd+' updated. Open School Directory to search them.';toast('Master list imported')}
 catch(e){$('#zp').innerHTML='<span class="err">Stopped: '+esc(e.message)+'. '+added+' added and '+upd+' updated before the error. You can run the import again safely.</span>';toast(e.message)}}
xReg('School Master List',zmlPage,function(){return xPrin()});

/* ---------- searchable directory ---------- */
var ZD={timer:null,rows:[]};
async function zdPage(){
 await xLoadAll(['Schools']);
 $('#main').innerHTML='<h2>School Directory</h2><div class="note">Every school from the department master lists you have imported. Search, view a profile, and tap Activate to add a school to SM App so it appears in the school box at the top. Your demo schools stay separate.</div><div class="bar"><label>Search<input id="zq" placeholder="Name, EMIS, district or town" style="min-width:200px"></label><label>Province<select id="zp1"></select></label><label>Sector<select id="zp2">'+opts([['','All'],['PUBLIC','Public'],['INDEPENDENT','Independent']],'')+'</select></label><label>Phase<select id="zp3">'+opts([['','All'],['PRIMARY SCHOOL','Primary'],['SECONDARY SCHOOL','Secondary'],['COMBINED SCHOOL','Combined'],['INTERMEDIATE SCHOOL','Intermediate']],'')+'</select></label></div><div id="zr" class="note">Loading...</div>';
 $('#zp1').innerHTML=opts([['','All provinces']],'');
 var go2=function(){clearTimeout(ZD.timer);ZD.timer=setTimeout(zdSearch,350)};$('#zq').oninput=go2;['zp1','zp2','zp3'].forEach(function(i){$('#'+i).onchange=zdSearch});zdSearch(true)}
async function zdSearch(first){
 try{var f={province:$('#zp1').value,sector:$('#zp2').value,phase:$('#zp3').value};
  var d=await api('dirSearch',{table:'SchoolDirectory',text:$('#zq').value,filters:f,limit:40});
  if(first===true||$('#zp1').options.length<=1){var cur=$('#zp1').value;$('#zp1').innerHTML=opts([['','All provinces']].concat(Object.keys(d.provinces).sort().map(function(p){return[p,p+' ('+d.provinces[p]+')']})),cur)}
  ZD.rows=d.rows;var have={};DB.Schools.forEach(function(s){have[String(s.emisNo)]=1});
  $('#zr').innerHTML=(d.total?d.total+' schools found'+(d.total>d.rows.length?', showing the first '+d.rows.length+'. Refine your search to narrow it down.':'.'):'No schools found. Import a master list first under School Master List.')+'<div class="tw"><table><thead><tr><th>School</th><th>EMIS</th><th>District</th><th>Phase</th><th>Sector</th><th>Learners</th><th></th></tr></thead><tbody>'+d.rows.map(function(r,i){return'<tr><td style="white-space:normal">'+esc(r.name)+'</td><td>'+esc(r.emisNo)+'</td><td>'+esc(r.district)+'</td><td>'+esc(String(r.phase).replace(' SCHOOL',''))+'</td><td>'+esc(r.sector)+'</td><td>'+esc(r.learners)+'</td><td><button class="s" onclick="zdView('+i+')">Profile</button> '+(have[String(r.emisNo)]?'<span class="note">Active</span>':xPrin()?'<button class="s" onclick="zdActivate('+i+')">Activate</button>':'')+'</td></tr>'}).join('')+'</tbody></table></div>'}catch(e){$('#zr').innerHTML='<div class="card err">'+esc(e.message)+'</div>'}}
function zdView(i){
 var r=ZD.rows[i],row=function(l,v){return v===''||v==null?'':'<div style="margin:3px 0"><span class="note">'+l+'</span><br>'+esc(v)+'</div>'};
 $('#mbox').innerHTML='<h3>'+esc(r.name)+'</h3>'+row('EMIS number',r.emisNo)+row('Province',r.province)+row('District',r.district+(r.circuit?', circuit '+r.circuit:''))+row('Status',r.status)+row('Sector',r.sector)+row('Type and phase',[r.schoolType,r.phase,r.specialisation].filter(Boolean).join(', '))+row('Quintile',(r.quintile||'')+(String(r.noFee).toUpperCase()==='YES'?' (no-fee school)':''))+row('Urban or rural',r.urbanRural)+row('Learners / educators',(r.learners||'-')+' / '+(r.educators||'-')+(r.dataYear?' ('+r.dataYear+')':''))+row('Principal',r.principal)+row('Telephone',r.phone)+row('Email',r.email)+row('Street address',r.address)+row('Postal address',r.postalAddress)+row('Area',[r.suburb,r.town,r.municipality].filter(Boolean).join(', '))+
 (r.lat&&r.lng?'<div style="margin:8px 0"><a href="https://www.google.com/maps?q='+encodeURIComponent(r.lat+','+r.lng)+'" target="_blank" rel="noopener" style="color:var(--ac)">Open on the map</a></div>':'')+'<div class="bar" style="margin-top:12px"><button class="s" onclick="closeM()">Close</button></div>';
 $('#modal').style.display='flex'}
async function zdActivate(i){
 var r=ZD.rows[i];if(DB.Schools.some(function(s){return String(s.emisNo)===String(r.emisNo)}))return toast('Already active');
 try{await api('save',{table:'Schools',record:{name:r.name,emisNo:r.emisNo,district:r.district,province:r.province,phone:r.phone,email:r.email,address:r.address,year:xYear(),terms:4,sector:r.sector,schoolType:r.schoolType,phase:r.phase,specialisation:r.specialisation,circuit:r.circuit,quintile:r.quintile,noFee:r.noFee,urbanRural:r.urbanRural,learners:r.learners,educators:r.educators,principal:r.principal,postalAddress:r.postalAddress,status:r.status,active:'Yes',source:'Master list',lat:r.lat,lng:r.lng,municipality:r.municipality,dataYear:r.dataYear}});
  await load('Schools',true);var sel=$('#sch');if(sel){sel.innerHTML=opts(DB.Schools.map(function(s){return[s.id,s.name]}),SCHOOL);sel.style.display=''}
  toast(r.name+' is now active. Pick it from the school box at the top.');zdSearch()}catch(e){toast(e.message)}}
xReg('School Directory',zdPage,function(){return xCan('Learners',false)});
if(typeof buildNav==='function'&&document.getElementById('app')&&document.getElementById('app').style.display==='block')buildNav();
