const invoke = window.__TAURI__.core.invoke;
const dialog = window.__TAURI__.pluginDialog || window.__TAURI__.dialog;

// 初始化下拉選單
function initSelects() {
  const days = [1, 2, 3, 4, 5];
  const periods = [1, 2, 3, 4, 5, 6, 7, 8];
  
  const fill = (selector, arr) => {
    document.querySelectorAll(selector).forEach(sel => {
        sel.innerHTML = "";
        arr.forEach(d => sel.innerHTML += `<option value="${d}">${d}</option>`);
    });
  }
  
  fill('select[id$="-day"]', days);
  fill('select[id$="-period"]', periods);
}

// 更新所有老師下拉選單
async function updateTeacherLists() {
    try {
        const teachers = await invoke('get_teacher_names');
        if(!teachers || teachers.length === 0) return;

        const selects = ['swap-name', 'teacher-name'];
        selects.forEach(id => {
            const el = document.getElementById(id);
            if(el) {
                el.innerHTML = ""; 
                if(teachers.length > 0) {
                     teachers.forEach(t => {
                         el.innerHTML += `<option value="${t}">${t}</option>`;
                     });
                } else {
                    el.innerHTML = '<option value="">(無資料)</option>';
                }
            }
        });
    } catch(e) {
        console.error("無法取得教師名單", e);
    }
}

function setMsg(txt) {
  const el = document.getElementById('status-msg');
  if(el) el.textContent = txt;
}

function makeTable(data, columns) {
  if (!data || data.length === 0) return '<p style="padding:10px; color:#aaa;">無資料</p>';
  let html = '<table><thead><tr>';
  columns.forEach(col => html += `<th>${col.header}</th>`);
  html += '</tr></thead><tbody>';
  data.forEach(row => {
    html += '<tr>';
    columns.forEach(col => html += `<td>${row[col.key] || ''}</td>`);
    html += '</tr>';
  });
  html += '</tbody></table>';
  return html;
}

window.switchTab = (tabName) => {
  document.querySelectorAll('.tab').forEach(el => el.classList.remove('active'));
  document.querySelectorAll('.view').forEach(el => el.classList.remove('active'));
  
  document.getElementById(`view-${tabName}`).classList.add('active');
  
  const btns = document.querySelectorAll('.tab');
  for(let btn of btns) {
      if(btn.textContent.includes(tabName === 'swap' ? '互調' : 
                                  tabName === 'free' ? '空堂' : 
                                  tabName === 'teacher' ? '個人' :
                                  tabName === 'rank' ? '排名' : '班級')) {
          btn.classList.add('active');
      }
  }
};

window.doSwap = async () => {
  const name = document.getElementById('swap-name').value;
  const day = parseInt(document.getElementById('swap-day').value);
  const period = parseInt(document.getElementById('swap-period').value);
  if(!name) return alert("請先選擇主角教師");

  try {
    setMsg("搜尋中...");
    const res = await invoke('find_swaps', { name, day, period });
    document.getElementById('res-swap').innerHTML = makeTable(res, [
      {header: '教師', key: 'name'},
      {header: '職稱', key: 'title'},
      {header: '分數', key: 'score'},
      {header: '可換方案', key: 'swaps_str'},
      {header: '說明', key: 'details'}
    ]);
    setMsg(`找到 ${res.length} 筆互調建議`);
  } catch(e) {
    alert("搜尋失敗: " + e);
    setMsg("錯誤");
  }
};

window.doFree = async () => {
  const day = parseInt(document.getElementById('free-day').value);
  const period = parseInt(document.getElementById('free-period').value);
  try {
    const res = await invoke('find_free_teachers', { day, period });
    document.getElementById('res-free').innerHTML = makeTable(res, [
      {header: '教師', key: 'name'},
      {header: '職稱', key: 'title'},
      {header: '基本節數', key: 'base_load'}
    ]);
    setMsg(`該時段有 ${res.length} 位空堂教師`);
  } catch(e) {
    alert("查詢失敗: " + e);
  }
};

window.doTeacherSchedule = async () => {
    const name = document.getElementById('teacher-name').value;
    const day = parseInt(document.getElementById('teacher-day').value);
    if(!name) return alert("請先選擇教師");
    
    try {
        const res = await invoke('get_teacher_schedule', { name, day });
        document.getElementById('res-teacher').innerHTML = makeTable(res, [
            {header: '節次', key: 'period'},
            {header: '科目', key: 'subject'},
            {header: '年級', key: 'grade'},
            {header: '班級', key: 'class_name'}
        ]);
        setMsg(`已顯示 ${name} 週${day} 的課表`);
    } catch(e) {
        alert("查詢失敗: " + e);
    }
}

window.doRank = async () => {
  const day = parseInt(document.getElementById('rank-day').value);
  try {
    const res = await invoke('rank_teachers', { day });
    document.getElementById('res-rank').innerHTML = makeTable(res, [
      {header: '教師', key: 'name'},
      {header: '當日節數', key: 'count'}
    ]);
  } catch(e) {
    alert(e);
  }
};

window.doClass = async () => {
  const day = parseInt(document.getElementById('class-day').value);
  const period = parseInt(document.getElementById('class-period').value);
  try {
    const res = await invoke('list_classes', { day, period });
    document.getElementById('res-class').innerHTML = makeTable(res, [
      {header: '班級代碼', key: 'class_code'},
      {header: '年級', key: 'grade'},
      {header: '班號', key: 'class_no'},
      {header: '科目', key: 'subject'},
      {header: '任課教師', key: 'teacher'}
    ]);
  } catch(e) {
    alert(e);
  }
};

// 通用匯入函數
async function handleImport(type) {
    try {
        if(!dialog) return alert("找不到 Dialog 插件");
        const selected = await dialog.open({
            multiple: true,
            filters: [{ name: 'Excel', extensions: ['xlsx', 'xls'] }]
        });

        if (selected) {
            const paths = Array.isArray(selected) ? selected : [selected];
            setMsg("正在匯入...");
            
            // 根據按鈕類型呼叫不同後端指令
            const command = type === 'guiren' ? 'load_excel_guiren' : 'load_excel_xinhua';
            
            const res = await invoke(command, { paths });
            setMsg(res);
            alert(res);
            await updateTeacherLists();
        }
    } catch(e) {
        alert("匯入錯誤: " + e);
    }
}

window.addEventListener('DOMContentLoaded', () => {
  initSelects();
  
  // 歸仁匯入
  const btnGuiren = document.getElementById('btn-import-guiren');
  if(btnGuiren) {
    btnGuiren.addEventListener('click', () => handleImport('guiren'));
  }

  // 新化匯入
  const btnXinhua = document.getElementById('btn-import-xinhua');
  if(btnXinhua) {
    btnXinhua.addEventListener('click', () => handleImport('xinhua'));
  }
  
  // 匯入 JSON
  const btnImportJson = document.getElementById('btn-import-json');
  if(btnImportJson) {
      btnImportJson.addEventListener('click', async () => {
          try {
              if(!dialog) return alert("找不到 Dialog 插件");
              const selected = await dialog.open({
                  multiple: false,
                  filters: [{ name: 'JSON', extensions: ['json'] }]
              });
              
              if(selected) {
                  setMsg("正在匯入 JSON...");
                  const res = await invoke('import_json', { path: selected });
                  setMsg(res);
                  alert(res);
                  await updateTeacherLists();
              }
          } catch(e) {
              alert("匯入 JSON 錯誤: " + e);
          }
      });
  }

  // 匯出 JSON
  const btnExportJson = document.getElementById('btn-export-json');
  if(btnExportJson) {
      btnExportJson.addEventListener('click', async () => {
          try {
              if(!dialog) return alert("找不到 Dialog 插件");
              const selected = await dialog.save({
                  filters: [{ name: 'JSON', extensions: ['json'] }]
              });
              
              if(selected) {
                  setMsg("正在匯出...");
                  const res = await invoke('export_json', { path: selected });
                  setMsg(res);
                  alert(res);
              }
          } catch(e) {
              alert("匯出 JSON 錯誤: " + e);
          }
      });
  }
});