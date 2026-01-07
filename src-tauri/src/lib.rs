use std::collections::{HashMap, HashSet};
use std::sync::Mutex;
use tauri::State;
use serde::{Deserialize, Serialize};
use calamine::{open_workbook, Reader, Xlsx};
use regex::Regex;
use once_cell::sync::Lazy;

// ================= 資料結構 =================

#[derive(Debug, Clone, Serialize, Deserialize)]
struct Teacher {
    name: String,
    title: String,
    base_load: i32,
    admin: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct ScheduleEntry {
    teacher: String,
    day: i32,
    period: i32,
    subject: String,
    grade: String,
    class_name: String,
    raw: String,
}

#[derive(Serialize)]
struct SwapCandidate {
    name: String,
    title: String,
    score: i32,
    swaps_str: String,
    details: String,
}

#[derive(Serialize)]
struct RankItem {
    name: String,
    count: i32,
}

#[derive(Serialize, Clone)]
struct ClassSubjectItem {
    class_code: i32,
    grade: String,
    class_no: i32,
    subject: String,
    teacher: String,
}

#[derive(Serialize)]
struct TeacherScheduleItem {
    period: i32,
    subject: String,
    grade: String,
    class_name: String,
}

#[derive(Serialize, Deserialize)]
struct ExportData {
    teachers: HashMap<String, Teacher>,
    schedules: Vec<ScheduleEntry>,
}

struct AppState {
    teachers: Mutex<HashMap<String, Teacher>>,
    schedules: Mutex<Vec<ScheduleEntry>>,
}

// ================= 靜態 Regex =================

static RE_PREFIX: Lazy<Regex> = Lazy::new(|| Regex::new(r"^(兼|特)\s*").unwrap());
static RE_CLEAN: Lazy<Regex> = Lazy::new(|| Regex::new(r"[^\p{Han}\s]+").unwrap());
static RE_NAME: Lazy<Regex> = Lazy::new(|| Regex::new(r"([\p{Han}]{2,4})").unwrap());

// 歸仁專用
static RE_FULL_CLASS_G: Lazy<Regex> = Lazy::new(|| Regex::new(r"([一二三七八九壹貳參123789])年?([一二三四五六七八九十零壹貳參\d]+)班").unwrap());
static RE_SIMPLE_CLASS_G: Lazy<Regex> = Lazy::new(|| Regex::new(r"([一二三四五六七八九十零壹貳參\d]+)班").unwrap());
static RE_GRADE_ONLY_G: Lazy<Regex> = Lazy::new(|| Regex::new(r"([一二三七八九壹貳參123789])年").unwrap());
static RE_REMOVE_CLASS_G: Lazy<Regex> = Lazy::new(|| Regex::new(r"([一二三七八九壹貳參123789])年?[一二三四五六七八九十零壹貳參\d]+班").unwrap());

// 新化專用
static RE_XINHUA_CLASS: Lazy<Regex> = Lazy::new(|| Regex::new(r"([七八九789])年?(\d+班|\d+|\S+班)?").unwrap());
static RE_XINHUA_CLASS_SIMPLE: Lazy<Regex> = Lazy::new(|| Regex::new(r"(\d+班)").unwrap());

// ================= 輔助工具 =================

fn chinese_to_int(s: &str) -> Option<i32> {
    let s = s.trim();
    if let Ok(val) = s.parse::<i32>() { return Some(val); }
    let nums: HashMap<char, i32> = HashMap::from([
        ('零', 0), ('一', 1), ('二', 2), ('三', 3), ('四', 4), ('五', 5), ('六', 6), ('七', 7), ('八', 8), ('九', 9),
        ('壹', 1), ('貳', 2), ('參', 3)
    ]);
    if s.chars().count() == 1 { return nums.get(&s.chars().next()?).cloned(); }
    if s.contains('十') {
        let parts: Vec<&str> = s.split('十').collect();
        let left = if parts[0].is_empty() { 1 } else { nums.get(&parts[0].chars().next().unwrap_or(' ')).cloned().unwrap_or(0) };
        let right = if parts.len() > 1 && !parts[1].is_empty() { nums.get(&parts[1].chars().next().unwrap_or(' ')).cloned().unwrap_or(0) } else { 0 };
        return Some(left * 10 + right);
    }
    let mut val = 0;
    for c in s.chars() {
        if let Some(d) = nums.get(&c) { val = val * 10 + d; } else { return None; }
    }
    if val > 0 { Some(val) } else { None }
}

fn grade_text_to_norm(gt: &str) -> String {
    if gt.contains('一') || gt.contains('1') || gt.contains('壹') { return "一年".to_string(); }
    if gt.contains('二') || gt.contains('2') || gt.contains('貳') { return "二年".to_string(); }
    if gt.contains('三') || gt.contains('3') || gt.contains('參') { return "三年".to_string(); }
    if gt.contains('七') || gt.contains('7') { return "七年".to_string(); }
    if gt.contains('八') || gt.contains('8') { return "八年".to_string(); }
    if gt.contains('九') || gt.contains('9') { return "九年".to_string(); }
    "Unknown".to_string()
}

fn normalize_subject(raw: &str, period: i32) -> String {
    let map = [
        ("國輔", "國文"), ("國輔課", "國文"),
        ("社輔", "社會"), ("社輔課", "社會"),
        ("英輔", "英語"), ("英輔課", "英語"),
        ("自輔", "自然"), ("自輔課", "自然"),
        ("數輔", "數學"), ("數輔課", "數學"), ("班輔", "班級輔導"), ("班輔課", "班級輔導"),
    ];
    let mut subj = raw.to_string();
    for (k, v) in map {
        if subj.contains(k) { subj = v.to_string(); break; }
    }
    if period == 8 {
        subj = subj.replace("輔導", "").replace("輔", "");
    } else {
        // 保留 Python 邏輯：部分情況下也要移除輔導
        if subj.contains("輔") {
             if subj.contains("國") { subj = "國文".to_string(); }
             else if subj.contains("社") { subj = "社會".to_string(); }
             else if subj.contains("英") { subj = "英語".to_string(); }
             else if subj.contains("自") { subj = "自然".to_string(); }
             else if subj.contains("數") { subj = "數學".to_string(); }
             else if subj.contains("班") { subj = "班級輔導".to_string(); }
        }
    }
    subj = RE_PREFIX.replace_all(&subj, "").to_string();
    subj = RE_CLEAN.replace_all(&subj, "").to_string();
    subj.trim().to_string()
}

// 歸仁解析
fn parse_cell_content_guiren(text: &str) -> (String, String, String) {
    let lines: Vec<&str> = text.lines().map(|s| s.trim()).filter(|s| !s.is_empty()).collect();
    if lines.is_empty() { return (text.to_string(), "Unknown".to_string(), "".to_string()); }
    let mut subject = String::new();
    let mut grade = "Unknown".to_string();
    let mut class_name = String::new();
    
    let last_line = lines.last().unwrap();
    if let Some(caps) = RE_FULL_CLASS_G.captures(last_line) {
        grade = grade_text_to_norm(caps.get(1).map_or("", |m| m.as_str()));
        let c_raw = caps.get(2).map_or("", |m| m.as_str());
        class_name = format!("{}班", chinese_to_int(c_raw).unwrap_or(0));
        if lines.len() > 1 { subject = lines[0..lines.len()-1].join(" "); }
    } else {
        let mut split_idx = lines.len();
        let mut found = false;
        for (i, line) in lines.iter().enumerate().rev() {
            if let Some(caps) = RE_SIMPLE_CLASS_G.captures(line) {
                let c_raw = caps.get(1).map_or("", |m| m.as_str());
                class_name = format!("{}班", chinese_to_int(c_raw).unwrap_or(0));
                if let Some(gc) = RE_GRADE_ONLY_G.captures(line) {
                    grade = grade_text_to_norm(gc.get(1).unwrap().as_str());
                }
                split_idx = i; found = true; break;
            }
        }
        if found { subject = lines[0..split_idx].join(" "); }
        else { subject = RE_REMOVE_CLASS_G.replace_all(text, "").to_string(); }
    }
    let clean = normalize_subject(&subject, 0);
    subject = if clean.is_empty() { lines[0].to_string() } else { clean };
    (subject.trim().to_string(), grade, class_name)
}

// 新化解析
fn parse_cell_content_xinhua(text: &str) -> (String, String, String) {
    let t = text.replace('\n', " ");
    let t = t.trim();
    let re_first = Regex::new(r"^([\p{Han}]{1,6})").unwrap();
    let subject = if let Some(m) = re_first.captures(t) { m.get(1).unwrap().as_str().to_string() } else { t.split_whitespace().next().unwrap_or(t).to_string() };
    
    let mut grade = "Unknown".to_string();
    let mut class_name = String::new();

    if let Some(caps) = RE_XINHUA_CLASS.captures(t) {
        let g_raw = caps.get(1).map_or("", |m| m.as_str());
        // 新化：保留七八九，不轉為一二三，以便動態列表識別
        grade = match g_raw {
            "7" | "七" => "七年",
            "8" | "八" => "八年",
            "9" | "九" => "九年",
            _ => "Unknown",
        }.to_string();

        let c_raw = caps.get(2).map_or("", |m| m.as_str());
        let c_digits: String = c_raw.chars().filter(|c| c.is_ascii_digit()).collect();
        if let Ok(c_num) = c_digits.parse::<i32>() {
            class_name = format!("{}班", if c_num > 100 { c_num % 100 } else { c_num });
        }
    } else if let Some(caps) = RE_XINHUA_CLASS_SIMPLE.captures(t) {
        class_name = caps.get(1).unwrap().as_str().to_string();
    }
    (subject, grade, class_name)
}

fn is_slot_swappable(entry: &ScheduleEntry) -> bool {
    if entry.day == 1 && entry.period == 1 {
        if entry.raw.contains("導師") || entry.subject.contains("導師") { return false; }
    }
    if entry.subject.contains("社團") || entry.raw.contains("社團") { return false; }
    if entry.subject.contains("體育") || entry.raw.contains("體育") { return false; }
    if entry.subject.contains("專長") && entry.raw.contains("體育") { return false; }
    true
}

// ================= Tauri Commands =================

#[tauri::command]
fn get_teacher_names(state: State<AppState>) -> Vec<String> {
    let teachers = state.teachers.lock().unwrap();
    let mut names: Vec<String> = teachers.keys().cloned().collect();
    names.sort();
    names
}

#[tauri::command]
fn load_excel_guiren(paths: Vec<String>, state: State<AppState>) -> Result<String, String> {
    let mut all_teachers = HashMap::new();
    let mut all_schedules = Vec::new();
    for path in paths {
        let mut workbook = open_workbook::<Xlsx<_>, _>(&path).map_err(|e| e.to_string())?;
        for sheet_name in workbook.sheet_names().to_owned() {
            if let Ok(range) = workbook.worksheet_range(&sheet_name) {
                let a1 = range.get((0, 0)).map(|v| v.to_string()).unwrap_or_default().trim().to_string();
                if a1.is_empty() { continue; }
                let (title, name) = if let Some(idx) = a1.find(':').or(a1.find('：')) {
                    (a1[..idx].trim().to_string(), a1[idx+1..].trim().to_string())
                } else {
                    if let Some(caps) = RE_NAME.captures(&a1) { ("".to_string(), caps.get(1).unwrap().as_str().to_string()) } 
                    else { ("".to_string(), a1.clone()) }
                };
                if name.chars().count() < 2 { continue; }
                let base = chinese_to_int(&range.get((12, 2)).map(|v|v.to_string()).unwrap_or_default()).unwrap_or(0) 
                         + chinese_to_int(&range.get((13, 2)).map(|v|v.to_string()).unwrap_or_default()).unwrap_or(0);
                let admin = ["組長", "主任"].iter().any(|&k| title.contains(k)) && !["導師", "專任"].iter().any(|&k| title.contains(k));
                all_teachers.entry(name.clone()).or_insert(Teacher { name: name.clone(), title, base_load: 0, admin }).base_load += base;
                let col_to_day = HashMap::from([(0, 5), (1, 4), (2, 3), (3, 2), (4, 1)]);
                for r in 3..=10 {
                    let period = (r - 3 + 1) as i32;
                    for c in 0..5 {
                        let day = *col_to_day.get(&c).unwrap_or(&1);
                        let txt = range.get((r, c)).map(|v| v.to_string()).unwrap_or_default().trim().to_string();
                        if txt.is_empty() { continue; }
                        let (raw_subj, grade, class_name) = parse_cell_content_guiren(&txt);
                        all_schedules.push(ScheduleEntry { teacher: name.clone(), day, period, subject: normalize_subject(&raw_subj, period), grade, class_name, raw: txt });
                    }
                }
            }
        }
    }
    *state.teachers.lock().unwrap() = all_teachers;
    *state.schedules.lock().unwrap() = all_schedules;
    Ok("歸仁格式匯入完成".to_string())
}

#[tauri::command]
fn load_excel_xinhua(paths: Vec<String>, state: State<AppState>) -> Result<String, String> {
    let mut all_teachers = HashMap::new();
    let mut all_schedules = Vec::new();

    for path in paths {
        let mut workbook = open_workbook::<Xlsx<_>, _>(&path).map_err(|e| e.to_string())?;
        let sheet_names = workbook.sheet_names().to_owned();
        let mut idx = 0;
        
        while idx < sheet_names.len() {
            let info_sheet = &sheet_names[idx];
            let sched_sheet = if idx + 1 < sheet_names.len() { Some(&sheet_names[idx+1]) } else { None };
            let mut sheet_teachers = Vec::new();

            // 1. 解析教師 (嘗試 A1, C1, E1, F1 - 0-based: (0,0), (0,2)...)
            if let Ok(range) = workbook.worksheet_range(info_sheet) {
                let read = |r, c| range.get((r, c)).map(|v| v.to_string()).unwrap_or_default().trim().to_string();
                let parse_base = |s: &str| s.parse::<i32>().unwrap_or(0);

                // 左邊 (A1, C1)
                let left_name = read(0, 0); 
                if !left_name.is_empty() {
                    let n = RE_NAME.captures(&left_name).map_or(left_name.clone(), |c| c.get(1).unwrap().as_str().to_string());
                    let b = parse_base(&read(0, 2));
                    let t = if left_name.contains("組長") || left_name.contains("主任") { "行政".to_string() } else { "".to_string() };
                    sheet_teachers.push((n, t, b));
                }
                // 右邊 (E1, F1)
                let right_name = read(0, 4);
                if !right_name.is_empty() {
                    let n = RE_NAME.captures(&right_name).map_or(right_name.clone(), |c| c.get(1).unwrap().as_str().to_string());
                    let b = parse_base(&read(0, 5));
                    let t = if right_name.contains("組長") || right_name.contains("主任") { "行政".to_string() } else { "".to_string() };
                    sheet_teachers.push((n, t, b));
                }

                // Fallback: 如果 A1/E1 沒東西，掃描前 4 列 (Python 邏輯)
                if sheet_teachers.is_empty() {
                    for r in 0..4 {
                        for c in 0..20 {
                            let val = read(r, c);
                            if val.is_empty() { continue; }
                            if let Some(caps) = RE_NAME.captures(&val) {
                                let n = caps.get(1).unwrap().as_str().to_string();
                                // 避免重複加入
                                if !sheet_teachers.iter().any(|(ex_n,_,_)| ex_n == &n) {
                                    let t = if val.contains("組長") || val.contains("主任") { "行政".to_string() } else { "".to_string() };
                                    // 嘗試在附近找節數 (Python: c-3 to c+3)
                                    let mut b = 0;
                                    let c_start = if c >= 3 { c - 3 } else { 0 };
                                    for cc in c_start..=(c + 3) {
                                        let b_val = read(r, cc);
                                        if let Ok(bv) = b_val.parse::<i32>() { b = bv; break; }
                                    }
                                    sheet_teachers.push((n, t, b));
                                }
                            }
                        }
                        if !sheet_teachers.is_empty() { break; }
                    }
                }
            }

            // 2. 解析課表 (B2:F9 => (1,1), J2:N9 => (1,9))
            if let Some(s_name) = sched_sheet {
                if let Ok(range) = workbook.worksheet_range(s_name) {
                    let blocks = vec![(1, 1), (1, 9)];
                    for (b_idx, (r_start, c_start)) in blocks.iter().enumerate() {
                        if b_idx >= sheet_teachers.len() { break; }
                        let (name, title, base) = &sheet_teachers[b_idx];
                        
                        let t = all_teachers.entry(name.clone()).or_insert(Teacher { name: name.clone(), title: title.clone(), base_load: 0, admin: title.contains("行政") });
                        t.base_load += base;

                        for r_off in 0..8 {
                            let period = (r_off + 1) as i32;
                            for c_off in 0..5 {
                                let day = (c_off + 1) as i32;
                                let txt = range.get((r_start + r_off, c_start + c_off)).map(|v| v.to_string()).unwrap_or_default().trim().to_string();
                                if txt.is_empty() { continue; }
                                let (raw_subj, grade, class_name) = parse_cell_content_xinhua(&txt);
                                all_schedules.push(ScheduleEntry { teacher: name.clone(), day, period, subject: normalize_subject(&raw_subj, period), grade, class_name, raw: txt });
                            }
                        }
                    }
                }
            }
            idx += 2;
        }
    }
    *state.teachers.lock().unwrap() = all_teachers;
    *state.schedules.lock().unwrap() = all_schedules;
    Ok("新化格式匯入完成".to_string())
}

#[tauri::command]
fn export_json(path: String, state: State<AppState>) -> Result<String, String> {
    let data = ExportData { 
        teachers: state.teachers.lock().unwrap().clone(), 
        schedules: state.schedules.lock().unwrap().clone() 
    };
    let file = std::fs::File::create(&path).map_err(|e| e.to_string())?;
    serde_json::to_writer(file, &data).map_err(|e| e.to_string())?;
    Ok("匯出成功".to_string())
}

#[tauri::command]
fn import_json(path: String, state: State<AppState>) -> Result<String, String> {
    let file = std::fs::File::open(&path).map_err(|e| e.to_string())?;
    let data: ExportData = serde_json::from_reader(file).map_err(|e| e.to_string())?;
    *state.teachers.lock().unwrap() = data.teachers;
    *state.schedules.lock().unwrap() = data.schedules;
    Ok("匯入 JSON 成功".to_string())
}

#[tauri::command]
fn find_swaps(name: String, day: i32, period: i32, state: State<AppState>) -> Result<Vec<SwapCandidate>, String> {
    let schedules = state.schedules.lock().unwrap();
    let teachers = state.teachers.lock().unwrap();
    let class_a = schedules.iter().find(|s| s.teacher == name && s.day == day && s.period == period).ok_or("無排課")?;
    if !is_slot_swappable(class_a) { return Err("不可調".into()); }
    
    let (g, c, s) = (&class_a.grade, &class_a.class_name, &class_a.subject);
    let mates: Vec<&ScheduleEntry> = schedules.iter().filter(|x| x.grade == *g && x.class_name == *c).collect();
    let mut busy: HashSet<(String, i32, i32)> = HashSet::new();
    for x in schedules.iter() { busy.insert((x.teacher.clone(), x.day, x.period)); }
    
    let mut free_slots = HashSet::new();
    let range = if period == 8 { vec![8] } else { (1..=7).collect() };
    for d in 1..=5 {
        for &p in &range {
            if !busy.contains(&(name.clone(), d, p)) { free_slots.insert((d, p)); }
        }
    }

    let mut candidates = Vec::new();
    let unique_teachers: HashSet<String> = mates.iter().map(|x| x.teacher.clone()).collect();
    for cand in unique_teachers {
        if cand == name { continue; }
        let cand_slots: Vec<&ScheduleEntry> = mates.iter().filter(|x| x.teacher == cand).cloned().collect();
        let mut swaps = Vec::new();
        for slot in cand_slots {
            if !range.contains(&slot.period) || !is_slot_swappable(slot) { continue; }
            if !free_slots.contains(&(slot.day, slot.period)) { continue; } // 主角要有空
            if busy.contains(&(cand.clone(), day, period)) { continue; } // 對方在原時段要有空
            swaps.push(format!("週{}第{}({})", slot.day, slot.period, slot.subject));
        }
        if !swaps.is_empty() {
            let t = teachers.get(&cand);
            let mut score = 100 + (swaps.len().min(5) * 5) as i32;
            let mut dets = Vec::new();
            if t.map_or(false, |x| x.admin) { score -= 30; dets.push("行政(-30)"); }
            if swaps.iter().any(|x| x.contains(s)) { score += 50; dets.push("同科(+50)"); }
            candidates.push(SwapCandidate { name: cand, title: t.map_or("".into(), |x| x.title.clone()), score, swaps_str: swaps.join(", "), details: dets.join(", ") });
        }
    }
    candidates.sort_by(|a, b| b.score.cmp(&a.score));
    Ok(candidates)
}

#[tauri::command]
fn find_free_teachers(day: i32, period: i32, state: State<AppState>) -> Vec<Teacher> {
    let schedules = state.schedules.lock().unwrap();
    let teachers = state.teachers.lock().unwrap();
    let busy: HashSet<String> = schedules.iter().filter(|s| s.day == day && s.period == period).map(|s| s.teacher.clone()).collect();
    let mut free: Vec<Teacher> = teachers.values().filter(|t| !busy.contains(&t.name)).cloned().collect();
    free.sort_by(|a, b| a.name.cmp(&b.name));
    free
}

#[tauri::command]
fn get_teacher_schedule(name: String, day: i32, state: State<AppState>) -> Vec<TeacherScheduleItem> {
    let schedules = state.schedules.lock().unwrap();
    let mut res: Vec<TeacherScheduleItem> = schedules.iter().filter(|s| s.teacher == name && s.day == day)
        .map(|s| TeacherScheduleItem { period: s.period, subject: s.subject.clone(), grade: s.grade.clone(), class_name: s.class_name.clone() }).collect();
    res.sort_by_key(|k| k.period);
    res
}

#[tauri::command]
fn rank_teachers(day: i32, state: State<AppState>) -> Vec<RankItem> {
    let schedules = state.schedules.lock().unwrap();
    let teachers = state.teachers.lock().unwrap();
    let mut counts: HashMap<String, i32> = teachers.keys().map(|k| (k.clone(), 0)).collect();
    for s in schedules.iter() { if s.day == day { *counts.entry(s.teacher.clone()).or_default() += 1; } }
    let mut res: Vec<RankItem> = counts.into_iter().map(|(k,v)| RankItem{name: k, count: v}).collect();
    res.sort_by(|a, b| b.count.cmp(&a.count));
    res
}

// 🔥 動態班級總覽：自動偵測有哪些年級
#[tauri::command]
fn list_classes(day: i32, period: i32, state: State<AppState>) -> Vec<ClassSubjectItem> {
    let schedules = state.schedules.lock().unwrap();
    let mut slot_map = HashMap::new();
    
    // 1. 掃描所有資料，找出存在的 (年級, 班號) 組合
    let mut grades_map: HashMap<String, i32> = HashMap::new(); // "一年" -> 1, "七年" -> 7
    let mut max_classes: HashMap<String, i32> = HashMap::new(); // "一年" -> 最大班號

    let parse_cn = |s: &str| s.chars().filter(|c| c.is_ascii_digit()).collect::<String>().parse::<i32>().unwrap_or(0);
    
    for s in schedules.iter() {
        if s.grade == "Unknown" { continue; }
        
        let g_num = match s.grade.as_str() {
            "一年" => 1, "二年" => 2, "三年" => 3,
            "七年" => 7, "八年" => 8, "九年" => 9,
            _ => 99
        };
        grades_map.insert(s.grade.clone(), g_num);
        
        let c = parse_cn(&s.class_name);
        if c > 0 {
            let current_max = max_classes.entry(s.grade.clone()).or_insert(0);
            if c > *current_max { *current_max = c; }
            
            if s.day == day && s.period == period {
                slot_map.insert((s.grade.clone(), c), s.clone());
            }
        }
    }

    // 2. 排序年級 (1,2,3 或 7,8,9)
    let mut sorted_grades: Vec<(String, i32)> = grades_map.into_iter().collect();
    sorted_grades.sort_by_key(|k| k.1);

    // 3. 產生結果
    let mut res = Vec::new();
    for (g_txt, g_num) in sorted_grades {
        let limit = *max_classes.get(&g_txt).unwrap_or(&0);
        for c in 1..=limit {
            let entry = slot_map.get(&(g_txt.clone(), c));
            res.push(ClassSubjectItem {
                class_code: g_num * 100 + c,
                grade: g_txt.clone(),
                class_no: c,
                subject: entry.map_or("-".to_string(), |e| e.subject.clone()),
                teacher: entry.map_or("-".to_string(), |e| e.teacher.clone()),
            });
        }
    }
    res
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init())
        .manage(AppState { teachers: Mutex::new(HashMap::new()), schedules: Mutex::new(Vec::new()) })
        .invoke_handler(tauri::generate_handler![
            load_excel_guiren, load_excel_xinhua, find_swaps, find_free_teachers,
            get_teacher_schedule, rank_teachers, list_classes, get_teacher_names,
            export_json, import_json
        ])
        .run(tauri::generate_context!())
        .expect("error");
}