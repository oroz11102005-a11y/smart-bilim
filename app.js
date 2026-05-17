let questionBank=getBank();let selectedSubject='informatics';
function initSubjects(){let grid=document.getElementById('subjectGrid');if(!grid)return;grid.innerHTML='';Object.keys(subjectNames).forEach(k=>grid.innerHTML+=`<div class="subject ${k===selectedSubject?'active':''}" onclick="selectSubject('${k}',this)">${subjectIcons[k]}<br>${subjectNames[k]}</div>`)}
function selectSubject(k,el){selectedSubject=k;document.querySelectorAll('.subject').forEach(s=>s.classList.remove('active'));el.classList.add('active');loadQuestions()}
function loadQuestions(){let form=document.getElementById('quizForm');if(!form)return;let cls=document.getElementById('classSelect').value;let qs=questionBank[cls][selectedSubject];document.getElementById('qCount').textContent=qs.length;form.innerHTML=qs.map((it,idx)=>`<div class="question"><h4>${it.q}<span class="level">${it.level}</span></h4>${it.options.map((o,i)=>`<label><input type="radio" name="q${idx}" value="${['a','b','c'][i]}"> ${o}</label>`).join('')}</div>`).join('')+`<button type="button" class="btn" onclick="checkQuiz()">Жыйынтык чыгаруу</button>`}
function checkQuiz(){let u=currentUser();let name=document.getElementById('studentName').value.trim()||(u?u.name:'');if(!name){alert('Окуучунун аты-жөнүн жазыңыз!');return}let cls=document.getElementById('classSelect').value,qs=questionBank[cls][selectedSubject],score=0,wrong=[];qs.forEach((it,i)=>{let sel=document.querySelector(`input[name="q${i}"]:checked`);if(sel&&sel.value===it.a)score++;else wrong.push((i+1)+'. '+it.explain)});let percent=Math.round(score/qs.length*100);let saved=JSON.parse(localStorage.getItem('smartBilimResults')||'[]');saved.push({name,cls,subject:subjectNames[selectedSubject],score:percent,date:new Date().toLocaleString()});localStorage.setItem('smartBilimResults',JSON.stringify(saved));let box=document.getElementById('resultBox');box.style.display='block';box.innerHTML=`<h3>Жыйынтык</h3><p><b>${name}</b>, ${cls}-класс, ${subjectNames[selectedSubject]}: ${qs.length} суроонун ичинен <b>${score}</b> туура.</p><p>Жалпы балл: <b>${percent}%</b></p>${wrong.length?'<p class="small">Түшүндүрмө:<br>'+wrong.slice(0,7).join('<br>')+'</p>':''}`}
function renderResults(){let saved=JSON.parse(localStorage.getItem('smartBilimResults')||'[]');let tb=document.getElementById('resultsTable');if(!tb)return;tb.innerHTML=saved.map((r,i)=>`<tr><td>${i+1}</td><td>${r.name}</td><td>${r.cls}-класс</td><td>${r.subject}</td><td>${r.score}%</td><td><div class="progress"><div style="width:${r.score}%"></div></div></td></tr>`).join('');let scores=saved.map(r=>r.score),total=scores.length,avg=total?Math.round(scores.reduce((a,b)=>a+b,0)/total):0,max=total?Math.max(...scores):0,pass=total?Math.round(scores.filter(s=>s>=60).length/total*100):0;['totalStudents','avgScore','maxScore','passRate'].forEach(id=>{if(!document.getElementById(id))return});document.getElementById('totalStudents').textContent=total;document.getElementById('avgScore').textContent=avg+'%';document.getElementById('maxScore').textContent=max+'%';document.getElementById('passRate').textContent=pass+'%';let by={};saved.forEach(r=>{by[r.subject]=by[r.subject]||[];by[r.subject].push(r.score)});let chart=document.getElementById('chart');if(chart)chart.innerHTML=Object.values(subjectNames).map(s=>{let arr=by[s]||[],v=arr.length?Math.round(arr.reduce((a,b)=>a+b,0)/arr.length):0;return `<div class="barcol"><div class="barline"><div class="barfill" style="height:${v}%"></div></div><small>${s}<br>${v}%</small></div>`}).join('')}
function getResultRows(){
  let saved=JSON.parse(localStorage.getItem('smartBilimResults')||'[]');
  return saved.map((r,i)=>({
    '№': i+1,
    'Окуучунун аты-жөнү': r.name,
    'Класс': r.cls+'-класс',
    'Предмет': r.subject,
    'Балл (%)': r.score,
    'Статус': r.score>=60?'Өттү':'Өткөн жок',
    'Дата': r.date
  }));
}
function downloadExcel(){
  let rows=getResultRows();
  if(!rows.length){alert('Азырынча жыйынтык жок!');return;}
  if(window.XLSX){
    let wb=XLSX.utils.book_new();
    let ws=XLSX.utils.json_to_sheet(rows);
    ws['!cols']=[{wch:6},{wch:28},{wch:12},{wch:18},{wch:10},{wch:14},{wch:22}];
    XLSX.utils.book_append_sheet(wb,ws,'Жыйынтыктар');
    XLSX.writeFile(wb,'smart_bilim_jyyyntyktar.xlsx');
    return;
  }
  // Эгер интернет жок болуп SheetJS ачылбай калса, Excel ача турган .xls файл катары сактайт
  let html='<html><head><meta charset="UTF-8"></head><body><table border="1"><tr>'+Object.keys(rows[0]).map(h=>'<th>'+h+'</th>').join('')+'</tr>'+rows.map(r=>'<tr>'+Object.values(r).map(v=>'<td>'+String(v).replace(/&/g,'&amp;').replace(/</g,'&lt;')+'</td>').join('')+'</tr>').join('')+'</table></body></html>';
  let a=document.createElement('a');
  a.href=URL.createObjectURL(new Blob([html],{type:'application/vnd.ms-excel;charset=utf-8'}));
  a.download='smart_bilim_jyyyntyktar.xls';
  a.click();
}
function downloadCSV(){downloadExcel()}
function clearResults(){if(confirm('Жыйынтыктар тазалансынбы?')){localStorage.removeItem('smartBilimResults');renderResults()}}
function initAdmin(){let s=document.getElementById('adminSubject');if(!s)return;Object.keys(subjectNames).forEach(k=>s.innerHTML+=`<option value="${k}">${subjectNames[k]}</option>`);showAdminQuestions()}
function addQuestion(){let cls=document.getElementById('adminClass').value,sub=document.getElementById('adminSubject').value,q=document.getElementById('newQuestion').value.trim(),o1=document.getElementById('opt1').value.trim(),o2=document.getElementById('opt2').value.trim(),o3=document.getElementById('opt3').value.trim(),a=document.getElementById('correctAnswer').value,level=document.getElementById('level').value,ex=document.getElementById('explain').value.trim();if(!q||!o1||!o2||!o3){alert('Суроо жана варианттарды толтуруңуз!');return}questionBank[cls][sub].push({q:(questionBank[cls][sub].length+1)+'. '+q,a,level,options:[o1,o2,o3],explain:ex||'Туура жооп белгиленген вариант.'});saveBank(questionBank);document.getElementById('adminMessage').style.display='block';document.getElementById('adminMessage').innerHTML='Суроо ийгиликтүү кошулду.';showAdminQuestions()}
function showAdminQuestions(){let list=document.getElementById('adminList');if(!list)return;let cls=document.getElementById('adminClass').value,sub=document.getElementById('adminSubject').value;list.innerHTML=questionBank[cls][sub].map((q,i)=>`<div class="question"><h4>${i+1}. ${q.q.replace(/^\d+\. /,'')} <span class="level">${q.level}</span></h4><p class="small">${q.options.join(' | ')}</p></div>`).join('')}
function initTimer(){let t=document.getElementById('timer');if(!t)return;let time=900;setInterval(()=>{if(time<=0)return;time--;let m=String(Math.floor(time/60)).padStart(2,'0'),s=String(time%60).padStart(2,'0');t.textContent=m+':'+s},1000)}
