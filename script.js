let students = [];
let editIdx = -1;
let subjects = [];
let charts = [];

function openTab(id) {
    document.querySelectorAll('.tab-content').forEach(d => d.classList.remove('active'));
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    document.getElementById(id).classList.add('active');
    document.querySelector(`.tab-btn[onclick="openTab('${id}')"]`).classList.add('active');
    if(id==='t3') renderStats();
    if(id==='t4') renderCharts();
}

function loadFile() {
    const file = document.getElementById('fileInput').files[0];
    if(!file) return alert('Выберите файл');
    const name = file.name.toLowerCase();
    if(name.endsWith('.xlsx')) readXLSX(file);
    else {
        const r = new FileReader();
        r.onload = e => parseCSV(e.target.result);
        r.readAsText(file, 'windows-1251');
    }
}

function readXLSX(file) {
    const r = new FileReader();
    r.onload = e => {
        try {
            const wb = XLSX.read(new Uint8Array(e.target.result), {type:'array'});
            const json = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {header:1});
            if(json.length < 2) return alert('Файл пуст');
            parseDynamicData(json);
        } catch(err) { alert('Ошибка XLSX: ' + err.message); }
    };
    r.readAsArrayBuffer(file);
}

function parseCSV(text) {
    const lines = text.trim().split('\n').filter(l => l.trim());
    if(lines.length < 2) return alert('Файл пуст');
    parseDynamicData([lines[0].split(';'), ...lines.slice(1).map(l => l.split(';'))]);
}

function parseDynamicData(raw) {
    const headers = raw[0].map(h => h.trim().toLowerCase().replace(/\s+/g, '_'));
    subjects = headers.filter(h => h !== 'name' && h !== 'class' && h !== 'фио' && h !== 'класс');
    
    const map = {};
    headers.forEach((h, i) => {
        if(h.includes('name') || h.includes('фио')) map.name = i;
        else if(h.includes('class') || h.includes('класс')) map.class = i;
        else subjects.forEach(sub => { if(h.includes(sub.slice(0,3))) map[sub] = i; });
    });

    students = [];
    for(let i=1; i<raw.length; i++) {
        const row = raw[i];
        if(!row || row.length === 0) continue;
        const obj = { name: row[map.name]||'', class: row[map.class]||'9a' };
        subjects.forEach(sub => obj[sub] = +row[map[sub]] || 0);
        students.push(obj);
    }
    
    renderDynamicForm();
    renderAll();
    alert(`Загружено: ${students.length} записей | Предметы: ${subjects.length}`);
}

function renderDynamicForm() {
    const container = document.getElementById('dynamicGrades');
    container.innerHTML = subjects.map(sub => `
        <div><label>${formatName(sub)}</label>
        <input type="number" id="g_${sub}" min="2" max="5"></div>
    `).join('');
}

function formatName(str) {
    return str.replace(/_/g, ' ').replace(/\b\w/g, c => c.toUpperCase());
}

function renderAll() { renderPreview(); renderEditorTable(); }

function renderPreview() {
    const tb = document.getElementById('previewBody');
    if(!students.length) { tb.innerHTML = `<tr><td colspan="${subjects.length + 2}" style="color:#94a3b8; text-align:center; padding:20px;">Нет данных</td></tr>`; return; }
    let head = '<thead><tr><th>ФИО</th><th>Класс</th>' + subjects.map(s=>`<th>${formatName(s)}</th>`).join('') + '</tr></thead>';
    let body = students.map(s => `<tr><td>${s.name}</td><td>${s.class}</td>` + subjects.map(sub=>`<td>${s[sub]}</td>`).join('') + '</tr>').join('');
    document.getElementById('previewTable').innerHTML = head + '<tbody id="previewBody">' + body + '</tbody>';
}

function renderEditorTable() {
    const q = document.getElementById('search').value.toLowerCase();
    const tb = document.getElementById('editorBody');
    const filtered = students.filter(s => s.name.toLowerCase().includes(q));
    if(!filtered.length) { tb.innerHTML = `<tr><td colspan="${subjects.length + 3}" style="color:#94a3b8; text-align:center; padding:20px;">Ничего не найдено</td></tr>`; return; }
    
    let head = '<thead><tr><th>ФИО</th><th>Класс</th>' + subjects.map(s=>`<th>${formatName(s).slice(0,4)}.</th>`).join('') + '<th>Действия</th></tr></thead>';
    let body = filtered.map(s => {
        const idx = students.indexOf(s);
        return `<tr><td>${s.name}</td><td>${s.class}</td>` + subjects.map(sub=>`<td>${s[sub]}</td>`).join('') + 
               `<td><button class="btn-yellow" onclick="edit(${idx})">Изменить</button><button class="btn-red" onclick="del(${idx})">Удалить</button></td></tr>`;
    }).join('');
    document.getElementById('editorTable').innerHTML = head + '<tbody id="editorBody">' + body + '</tbody>';
}

function edit(i) {
    editIdx = i; const s = students[i];
    document.getElementById('fio').value = s.name;
    document.getElementById('cls').value = s.class;
    subjects.forEach(sub => document.getElementById(`g_${sub}`).value = s[sub]);
}

function saveStudent() {
    const fio = document.getElementById('fio').value.trim();
    const cls = document.getElementById('cls').value.trim();
    if(!fio || !cls) return alert('Введите ФИО и класс');
    const obj = { name: fio, class: cls.toLowerCase() };
    subjects.forEach(sub => obj[sub] = +document.getElementById(`g_${sub}`).value || 0);
    
    if(editIdx >= 0) students[editIdx] = obj; else students.push(obj);
    clearForm(); renderAll();
}

function del(i) { if(confirm(`Удалить: ${students[i].name}?`)) { students.splice(i,1); clearForm(); renderAll(); } }
function clearForm() { 
    editIdx = -1; document.getElementById('fio').value = ''; document.getElementById('cls').value = '';
    subjects.forEach(sub => document.getElementById(`g_${sub}`).value = '');
}

function exportCSV() {
    if(!students.length) return alert('Нет данных');
    let csv = ['name','class',...subjects].join(';') + '\n';
    students.forEach(s => csv += [s.name, s.class, ...subjects.map(sub=>s[sub])].join(';') + '\n');
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['\ufeff'+csv], {type:'text/csv'})); a.download = 'journal.csv'; a.click();
}

function median(arr) { const s=[...arr].sort((a,b)=>a-b); const m=Math.floor(s.length/2); return s.length%2?s[m]:(s[m-1]+s[m])/2; }

function calc(data, sub) {
    const gr = data.map(s=>s[sub]).filter(g=>g>=2&&g<=5);
    if(!gr.length) return null;
    const avg=(gr.reduce((a,b)=>a+b,0)/gr.length).toFixed(2);
    const med=median(gr).toFixed(2);
    const cnt={2:0,3:0,4:0,5:0}; gr.forEach(g=>cnt[g]++);
    return {avg, med, cnt, total:gr.length, perc:{2:(cnt[2]/gr.length*100).toFixed(1),3:(cnt[3]/gr.length*100).toFixed(1),4:(cnt[4]/gr.length*100).toFixed(1),5:(cnt[5]/gr.length*100).toFixed(1)}};
}

function renderStats() {
    const out = document.getElementById('statsOutput');
    out.innerHTML = '';
    if(!students.length) { out.innerHTML = '<p style="color:#94a3b8">Нет данных</p>'; return; }

    const gradeBlock = (st, sub) => `
        <div class="card"><h4 style="margin:0 0 8px 0">${formatName(sub)}</h4>
        <div style="font-weight:600">Среднее: ${st.avg} | Медиана: ${st.med}</div>
        <div style="margin-top:6px; display:flex; gap:12px; flex-wrap:wrap; font-size:0.95rem;">
            <span>2: ${st.cnt[2]} (${st.perc[2]}%)</span>
            <span>3: ${st.cnt[3]} (${st.perc[3]}%)</span>
            <span>4: ${st.cnt[4]} (${st.perc[4]}%)</span>
            <span>5: ${st.cnt[5]} (${st.perc[5]}%)</span>
        </div></div>`;

    let html = `<div class="card" style="grid-column:1/-1"><h3>Общая статистика (все классы)</h3><div class="grid">`;
    subjects.forEach(sub => { const st=calc(students,sub); if(st) html += gradeBlock(st, sub); });
    html += '</div></div>';

    const classes = [...new Set(students.map(s => s.class))].sort();
    classes.forEach(cls => {
        const d = students.filter(s => s.class === cls);
        html += `<div class="card"><h3>Класс ${cls.toUpperCase()}</h3><div class="grid">`;
        subjects.forEach(sub => { const st=calc(d,sub); if(st) html += gradeBlock(st, sub); });
        html += '</div></div>';
    });
    out.innerHTML = html;
}

function renderCharts() {
    const cont = document.getElementById('chartsOutput');
    cont.innerHTML = '';
    charts.forEach(c=>c.destroy()); charts=[];
    if(!students.length) { cont.innerHTML='<p style="color:#94a3b8">Нет данных</p>'; return; }

    // Круговые диаграммы по предметам
    subjects.forEach(sub => {
        const st=calc(students,sub); if(!st) return;
        const box=document.createElement('div'); box.className='chart-box'; box.innerHTML=`<canvas id="ch_${sub}"></canvas>`; cont.appendChild(box);
        charts.push(new Chart(document.getElementById(`ch_${sub}`), {
            type:'doughnut',
            data: {  
                labels:['5','4','3','2'],
                datasets:[{
                    data: [st.cnt[5], st.cnt[4], st.cnt[3], st.cnt[2]], 
                    backgroundColor:['#10b981','#3b82f6','#f59e0b','#ef4444']
                }]
            },
            options:{responsive:true, maintainAspectRatio:false, plugins:{title:{display:true, text:formatName(sub)}}}
        }));
    });

    // Столбчатые диаграммы по классам
    const classes = [...new Set(students.map(s => s.class))].sort();
    const colors = ['#2563eb', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6'];
    classes.forEach((cls, i) => {
        const d = students.filter(s => s.class === cls);
        const avgs = subjects.map(s => calc(d, s)?.avg || 0);
        const box = document.createElement('div'); box.className = 'chart-box';
        box.innerHTML = `<canvas id="ch_cls_${cls}"></canvas>`; cont.appendChild(box);
        charts.push(new Chart(document.getElementById(`ch_cls_${cls}`), {
            type: 'bar',
            data: {  
                labels: subjects.map(formatName),
                datasets: [{
                    label: `Средний балл`,
                    data: avgs,  
                    backgroundColor: colors[i % colors.length],
                    borderRadius: 6
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: { title: { display: true, text: `Средние оценки — Класс ${cls.toUpperCase()}` } },
                scales: { y: { beginAtZero: true, max: 5 } }
            }
        }));
    });
}