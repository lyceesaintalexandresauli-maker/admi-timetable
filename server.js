require('dotenv').config();
const express = require('express');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const { Pool } = require('pg');
const axios = require('axios');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 5000;

// Configuration
const UPLOAD_FOLDER = path.join(__dirname, 'upload');
const ALLOWED_EXTENSIONS = ['xlsx', 'xls', 'csv'];
const DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"];
const FIXED_SLOTS = new Set(["ASSEMBLY", "BREAK", "LUNCH"]);

// Database configuration
const DATABASE_URL = process.env.TIMETABLE_DATABASE_URL;
const SUPABASE_URL = process.env.VITE_SUPABASE_URL ? process.env.VITE_SUPABASE_URL.replace(/\/$/, '') : null;
const SUPABASE_ANON_KEY = process.env.VITE_SUPABASE_ANON_KEY || null;
const SUPABASE_STORAGE_BUCKET = process.env.SUPABASE_STORAGE_BUCKET || 'timetables';

// In-memory data
let classesData = {};
let teacherNames = {};

// Create upload folder if it doesn't exist
if (!fs.existsSync(UPLOAD_FOLDER)) {
    fs.mkdirSync(UPLOAD_FOLDER, { recursive: true });
}

// Multer configuration
const storage = multer.diskStorage({
    destination: (req, file, cb) => {
        cb(null, UPLOAD_FOLDER);
    },
    filename: (req, file, cb) => {
        cb(null, file.originalname);
    }
});

const upload = multer({
    storage: storage,
    limits: { fileSize: 16 * 1024 * 1024 },
    fileFilter: (req, file, cb) => {
        const ext = path.extname(file.originalname).toLowerCase().slice(1);
        if (ALLOWED_EXTENSIONS.includes(ext)) {
            cb(null, true);
        } else {
            cb(new Error('Invalid file type'));
        }
    }
});

// PostgreSQL pool
const pool = new Pool({
    connectionString: DATABASE_URL,
});

// Helper functions
function useSupabaseRest() {
    return !!(SUPABASE_URL && SUPABASE_ANON_KEY);
}

function supabaseHeaders(extra = {}) {
    return {
        "apikey": SUPABASE_ANON_KEY,
        "Authorization": `Bearer ${SUPABASE_ANON_KEY}`,
        "Content-Type": "application/json",
        ...extra
    };
}



async function uploadFileToSupabaseStorage(filePath, originalName) {
    if (!useSupabaseRest()) {
        return null;
    }

    try {
        const fileBuffer = fs.readFileSync(filePath);

        const uniqueName = `${Date.now()}_${originalName}`;

        const uploadUrl =
            `${SUPABASE_URL}/storage/v1/object/${SUPABASE_STORAGE_BUCKET}/${uniqueName}`;

        const response = await axios.post(
            uploadUrl,
            fileBuffer,
            {
                headers: {
                    "apikey": SUPABASE_ANON_KEY,
                    "Authorization": `Bearer ${SUPABASE_ANON_KEY}`,
                    "Content-Type": "application/octet-stream"
                },
                maxBodyLength: Infinity,
                maxContentLength: Infinity,
                timeout: 120000
            }
        );

        if ([200, 201].includes(response.status)) {
            return `${SUPABASE_URL}/storage/v1/object/public/${SUPABASE_STORAGE_BUCKET}/${uniqueName}`;
        }

        return null;

    } catch (e) {
        console.error('Supabase storage upload error:', e.response?.data || e.message);
        return null;
    }
}


function allowedFile(filename) {
    const ext = path.extname(filename).toLowerCase().slice(1);
    return ALLOWED_EXTENSIONS.includes(ext);
}

function normalizeTime(t) {
    t = t.trim().replace(/'/g, "").replace(/\u2019/g, "").replace(/\u2018/g, "");
    t = t.replace(/(\d+):(\d+)\s*-\s*(\d+):(\d+)/g, '$1:$2-$3:$4');
    return t;
}

function isTeacherNameEntry(cell) {
    const m = cell.trim().match(/^(\d+)\s*:\s*(.+)$/);
    if (!m) return [null, null];
    
    const code = m[1].trim();
    const name = m[2].trim();
    
    // Exclude time-like values
    if (/\d+-\d+/.test(name) || /\d+:\d+/.test(name)) return [null, null];
    
    // Exclude keywords
    const upperName = name.toUpperCase();
    const keywords = ['TERM', 'LEVEL', 'SCHOOL', 'TIMETABLE', 'ASSEMBLY', 'BREAK', 'LUNCH'];
    if (keywords.some(kw => upperName.includes(kw))) return [null, null];
    
    // Name should contain at least one letter
    if (!/[a-zA-Z]/.test(name)) return [null, null];
    
    return [code, name];
}

function parseCSV(content) {
    return new Promise((resolve, reject) => {
        const results = [];
        const stream = Readable.from(content);
        
        stream
            .pipe(csv())
            .on('data', (row) => {
                const values = Object.values(row).map(v => (v || '').toString().trim());
                results.push(values);
            })
            .on('end', () => resolve(results))
            .on('error', reject);
    });
}

function parseCSVDataframe(rows) {
    const schedule = {};
    let timeCol = -1;
    const dayCols = {};
    
    for (let ri = 0; ri < rows.length; ri++) {
        const r = rows[ri];
        for (let ci = 0; ci < r.length; ci++) {
            const cell = r[ci].toUpperCase().trim();
            if (['TIME', 'TIME / PERIOD', 'TIME/PERIOD'].includes(cell)) {
                timeCol = ci;
                for (let ci2 = 0; ci2 < r.length; ci2++) {
                    for (const d of DAYS) {
                        if (r[ci2].toUpperCase().trim() === d.toUpperCase()) {
                            dayCols[d] = ci2;
                        }
                    }
                }
                break;
            }
        }
        
        if (timeCol >= 0) {
            for (let ri2 = ri + 1; ri2 < rows.length; ri2++) {
                const r2 = rows[ri2];
                const rawTime = timeCol < r2.length ? r2[timeCol] : '';
                if (!rawTime || !/\d/.test(rawTime)) continue;
                
                const ts = normalizeTime(rawTime);
                schedule[ts] = {};
                for (const [day, dc] of Object.entries(dayCols)) {
                    const val = dc < r2.length ? r2[dc] : '';
                    schedule[ts][day] = val || '--';
                }
            }
            break;
        }
    }
    
    return schedule;
}

function parseTimetableFile(filepath) {
    const ext = path.extname(filepath).toLowerCase().slice(1);
    const results = {};
    const names = {};
    
    if (ext === 'csv') {
        const content = fs.readFileSync(filepath, 'utf-8');
        const lines = content.split('\n').map(line => line.split(',').map(cell => cell.trim()));
        const className = path.basename(filepath, path.extname(filepath));
        const schedule = parseCSVDataframe(lines);
        if (Object.keys(schedule).length > 0) {
            results[className] = schedule;
        }
    } else {
        const workbook = XLSX.readFile(filepath);
        
        for (const sheetName of workbook.SheetNames) {
            const worksheet = workbook.Sheets[sheetName];
            const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
            
            // Convert all values to strings and trim
            const processedRows = rows.map(row => 
                row.map(cell => (cell ? String(cell).trim() : ''))
            );
            
            // Find class name
            let className = sheetName;
            for (let r = 0; r < Math.min(5, processedRows.length); r++) {
                for (const cell of processedRows[r]) {
                    if (cell && (cell.toUpperCase().includes('LEVEL') || cell.toUpperCase().includes('SENIOR'))) {
                        className = cell.trim();
                        break;
                    }
                }
            }
            
            // Extract teacher names
            for (const r of processedRows) {
                for (const cell of r) {
                    const [code, name] = isTeacherNameEntry(cell);
                    if (code && name) {
                        names[code] = name;
                    }
                }
            }
            
            // Parse schedule grid
            const schedule = {};
            let timeCol = -1;
            const dayCols = {};
            
            for (let ri = 0; ri < processedRows.length; ri++) {
                const r = processedRows[ri];
                for (let ci = 0; ci < r.length; ci++) {
                    const cu = r[ci].toUpperCase().trim();
                    if (['TIME', 'TIME / PERIOD', 'TIME/PERIOD', 'PERIOD'].includes(cu)) {
                        timeCol = ci;
                        for (let ci2 = 0; ci2 < r.length; ci2++) {
                            const c2u = r[ci2].toUpperCase().trim();
                            for (const d of DAYS) {
                                if (c2u === d.toUpperCase()) {
                                    dayCols[d] = ci2;
                                }
                            }
                        }
                        break;
                    }
                }
                
                if (timeCol >= 0 && Object.keys(dayCols).length > 0) {
                    for (let ri2 = ri + 1; ri2 < processedRows.length; ri2++) {
                        const r2 = processedRows[ri2];
                        if (timeCol < r2.length) {
                            const rawTime = r2[timeCol].trim();
                            if (!rawTime || rawTime.toUpperCase() === '' || rawTime.toUpperCase() === 'NONE') continue;
                            
                            const ts = normalizeTime(rawTime);
                            if (!/\d+:\d+/.test(ts)) continue;
                            
                            schedule[ts] = {};
                            for (const [day, dc] of Object.entries(dayCols)) {
                                const val = dc < r2.length ? r2[dc].trim() : '';
                                schedule[ts][day] = (val && val.toUpperCase() !== 'NONE') ? val : '--';
                            }
                        }
                    }
                    break;
                }
            }
            
            if (Object.keys(schedule).length > 0) {
                results[className] = schedule;
            }
        }
    }
    
    return [results, names];
}

async function initDB() {
    if (useSupabaseRest()) {
        return true;
    }
    
    try {
        await pool.query(`
            CREATE TABLE IF NOT EXISTS timetable (
                "Tid" SERIAL PRIMARY KEY,
                file_path TEXT NOT NULL UNIQUE,
                timetablename TEXT NOT NULL,
                schedule_data JSONB,
                teacher_names JSONB,
                created_at TIMESTAMP NOT NULL DEFAULT NOW()
            )
        `);
        return true;
    } catch (e) {
        console.error('Database initialization error:', e.message);
        return false;
    }
}

async function addTimetableRecord(filePath, timetableName, scheduleData, teacherNamesData) {
    const normalizedPath = path.resolve(filePath).replace(/\\/g, '/');
    
    if (useSupabaseRest()) {
        try {
            const resp = await axios.post(
                `${SUPABASE_URL}/rest/v1/timetable`,
                [{
                    file_path: normalizedPath,
                    timetablename: timetableName,
                    schedule_data: scheduleData,
                    teacher_names: teacherNamesData
                }],
                {
                    headers: supabaseHeaders(),
                    timeout: 30000
                }
            );
            return [200, 201].includes(resp.status);
        } catch (e) {
            console.error('Supabase add record error:', e.message);
            return false;
        }
    }
    
    try {
        await pool.query(
            `INSERT INTO timetable (file_path, timetable_name, schedule_data, teacher_names)
             VALUES ($1, $2, $3, $4)
             ON CONFLICT (file_path)
             DO UPDATE SET timetable_name = EXCLUDED.timetable_name, schedule_data = EXCLUDED.schedule_data, teacher_names = EXCLUDED.teacher_names`,
            [normalizedPath, timetableName, JSON.stringify(scheduleData), JSON.stringify(teacherNamesData)]
        );
        return true;
    } catch (e) {
        console.error('Database add record error:', e.message);
        return false;
    }
}

async function initializeSupabaseTable() {
    if (!useSupabaseRest()) {
        console.log('Supabase not configured, skipping table initialization');
        return false;
    }

    try {
        // Check if table exists by trying to query it
        const checkResp = await axios.get(`${SUPABASE_URL}/rest/v1/timetable?limit=1`, {
            headers: supabaseHeaders()
        });

        // If we get a 200 response, table exists
        if (checkResp.status === 200) {
            console.log('Supabase timetable table already exists');
            return true;
        }
    } catch (e) {
        console.log('Supabase timetable table does not exist or is not accessible');
        console.log('Please create the table in Supabase using the SQL in RENDER_DEPLOYMENT.md');
        return false;
    }

    return true;
}

async function clearTimetableRecords() {
    if (useSupabaseRest()) {
        try {
            const resp = await axios.delete(
                `${SUPABASE_URL}/rest/v1/timetable`,
                {
                    params: { file_path: 'neq.' },
                    headers: supabaseHeaders(),
                    timeout: 30000
                }
            );
            return [200, 204].includes(resp.status);
        } catch (e) {
            console.error('Supabase clear records error:', e.message);
            return false;
        }
    }
    
    try {
        await pool.query('DELETE FROM timetable');
        return true;
    } catch (e) {
        console.error('Database clear records error:', e.message);
        return false;
    }
}

function loadExistingFiles() {
    if (fs.existsSync(UPLOAD_FOLDER)) {
        const files = fs.readdirSync(UPLOAD_FOLDER);
        for (const filename of files) {
            if (allowedFile(filename)) {
                const filepath = path.join(UPLOAD_FOLDER, filename);
                try {
                    const [parsed, names] = parseTimetableFile(filepath);
                    Object.assign(classesData, parsed);
                    Object.assign(teacherNames, names);
                    const timetableName = path.basename(filename, path.extname(filename));
                    addTimetableRecord(filepath, timetableName, parsed, names);
                    console.log(`Loaded ${filename}: ${Object.keys(parsed).length} classes, ${Object.keys(names).length} teachers`);
                } catch (e) {
                    console.error(`Error loading ${filename}:`, e.message);
                }
            }
        }
    }
}

function timeSortKey(t) {
    const m = t.match(/(\d+):(\d+)/);
    if (m) {
        let h = parseInt(m[1]);
        const mins = parseInt(m[2]);
        if (h >= 1 && h <= 6) h += 12;
        return h * 60 + mins;
    }
    return 0;
}

function buildTeacherSchedules() {
    const teachers = {};
    
    for (const [className, schedule] of Object.entries(classesData)) {
        for (const [ts, dayData] of Object.entries(schedule)) {
            for (const [day, cell] of Object.entries(dayData)) {
                if (!cell || cell === '--') continue;
                
                const cu = cell.toUpperCase().trim();
                if (FIXED_SLOTS.has(cu) || ['CPD', 'NONE', ''].includes(cu)) continue;
                
                const m = cell.match(/\((\d+)\)/);
                if (m) {
                    const code = m[1];
                    const subject = cell.replace(/\s*\(\d+\)\s*/g, '').trim();
                    
                    if (!teachers[code]) {
                        teachers[code] = { subjects: new Set(), classes: new Set(), schedule: {} };
                    }
                    teachers[code].subjects.add(subject);
                    teachers[code].classes.add(className);
                    
                    if (!teachers[code].schedule[ts]) {
                        teachers[code].schedule[ts] = {};
                    }
                    teachers[code].schedule[ts][day] = `${subject} (${className})`;
                }
            }
        }
    }
    
    // Collect all time slots and sort
    const allTimes = new Set();
    for (const schedule of Object.values(classesData)) {
        Object.keys(schedule).forEach(t => allTimes.add(t));
    }
    
    const sortedTimes = Array.from(allTimes).sort(timeSortKey);
    
    // Detect fixed time slots
    const fixedMap = {};
    for (const ts of sortedTimes) {
        const vals = new Set();
        for (const schedule of Object.values(classesData)) {
            if (ts in schedule) {
                for (const day of DAYS) {
                    const v = (schedule[ts][day] || '').toUpperCase().trim();
                    if (FIXED_SLOTS.has(v)) {
                        vals.add(v);
                    }
                }
            }
        }
        if (vals.size === 1) {
            fixedMap[ts] = Array.from(vals)[0];
        }
    }
    
    const result = {};
    for (const [code, data] of Object.entries(teachers)) {
        const name = teacherNames[code] || `Teacher ${code}`;
        const fullSchedule = {};
        
        for (const ts of sortedTimes) {
            fullSchedule[ts] = {};
            for (const day of DAYS) {
                if (ts in fixedMap) {
                    fullSchedule[ts][day] = fixedMap[ts];
                } else if (ts in data.schedule && day in data.schedule[ts]) {
                    fullSchedule[ts][day] = data.schedule[ts][day];
                } else {
                    fullSchedule[ts][day] = '--';
                }
            }
        }
        
        result[code] = {
            name: name,
            code: code,
            subjects: Array.from(data.subjects).sort(),
            classes: Array.from(data.classes).sort(),
            schedule: fullSchedule
        };
    }
    
    return result;
}

// Express middleware
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.set('view engine', 'html');
app.set('views', path.join(__dirname, 'templates'));
app.engine('html', require('ejs').renderFile);

// Routes
app.get('/', (req, res) => {
    const teacherSchedules = buildTeacherSchedules();
    const sortedTeachers = Object.values(teacherSchedules).sort((a, b) => {
        const aCode = parseInt(a.code) || 0;
        const bCode = parseInt(b.code) || 0;
        return aCode - bCode;
    });
    res.render('index', { 
        classes: classesData, 
        teachers: sortedTeachers, 
        teacherNames: teacherNames, 
        days: DAYS 
    });
});



app.post('/upload', upload.array('files'), async (req, res) => {
    const uploaded = [];

    if (req.files) {
        for (const file of req.files) {

            // Upload to Supabase Storage
            const storageUrl = await uploadFileToSupabaseStorage(
                file.path,
                file.originalname
            );

            // Existing timetable parsing logic remains unchanged
            const [parsed, names] = parseTimetableFile(file.path);

            Object.assign(classesData, parsed);
            Object.assign(teacherNames, names);

            const timetableName = path.basename(
                file.originalname,
                path.extname(file.originalname)
            );

            // Save storage URL instead of local file path
            await addTimetableRecord(
                storageUrl || file.path,
                timetableName,
                parsed,
                names
            );

            uploaded.push({
                filename: file.originalname,
                storage_url: storageUrl
            });
        }
    }

    loadExistingFiles();

    res.json({
        success: true,
        uploaded,
        classes: Object.keys(classesData),
        teachers: teacherNames
    });
});


app.delete('/delete_class/:className', (req, res) => {
    const className = req.params.className;
    if (classesData[className]) {
        delete classesData[className];
        res.json({ success: true });
    } else {
        res.status(404).json({ error: 'Class not found' });
    }
});

app.post('/update_cell', (req, res) => {
    const { class_name, time_slot, day, value } = req.body;
    const val = value || '--';
    if (classesData[class_name] && classesData[class_name][time_slot]) {
        classesData[class_name][time_slot][day] = val;
        res.json({ success: true });
    } else {
        res.status(404).json({ error: 'Not found' });
    }
});

app.get('/api/classes', (req, res) => {
    res.json(classesData);
});

app.get('/api/teachers', (req, res) => {
    res.json(buildTeacherSchedules());
});

app.get('/api/time', (req, res) => {
    const now = new Date();
    res.json({
        current_time: now.toTimeString().split(' ')[0],
        current_date: now.toISOString().split('T')[0],
        day_of_week: now.toLocaleDateString('en-US', { weekday: 'long' }),
        full_datetime: now.toISOString().replace('T', ' ').split('.')[0]
    });
});

app.post('/api/reload', (req, res) => {
    classesData = {};
    teacherNames = {};
    loadExistingFiles();
    res.json({
        success: true,
        classes_loaded: Object.keys(classesData).length,
        teachers_loaded: Object.keys(teacherNames).length
    });
});

app.delete('/api/delete_all', (req, res) => {
    const deletedFiles = [];
    
    if (fs.existsSync(UPLOAD_FOLDER)) {
        const files = fs.readdirSync(UPLOAD_FOLDER);
        for (const filename of files) {
            if (allowedFile(filename)) {
                const filepath = path.join(UPLOAD_FOLDER, filename);
                try {
                    fs.unlinkSync(filepath);
                    deletedFiles.push(filename);
                } catch (e) {
                    console.error(`Error deleting ${filename}:`, e.message);
                }
            }
        }
    }
    
    classesData = {};
    teacherNames = {};
    clearTimetableRecords().then(dbCleared => {
        res.json({
            success: dbCleared,
            deleted_files: deletedFiles,
            db_cleared: dbCleared,
            message: `Deleted ${deletedFiles.length} timetable files and ${dbCleared ? 'cleared' : 'failed to clear'} database records`
        });
    });
});

app.get('/export_teacher/:code', (req, res) => {
    const teachers = buildTeacherSchedules();
    const code = req.params.code;
    
    if (!teachers[code]) {
        return res.status(404).json({ error: 'Teacher not found' });
    }
    
    const t = teachers[code];
    const wb = XLSX.utils.book_new();
    const wsData = [
        [`Teacher: ${t.name} (Code ${t.code})`],
        [`Classes: ${t.classes.join(', ')}`],
        [],
        ['Time', ...DAYS]
    ];
    
    for (const [ts, dd] of Object.entries(t.schedule)) {
        const row = [ts];
        for (const day of DAYS) {
            row.push(dd[day] || '--');
        }
        wsData.push(row);
    }
    
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    XLSX.utils.book_append_sheet(wb, ws, `${t.name} (${t.code})`);
    
    const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
    res.setHeader('Content-Disposition', `attachment; filename=Timetable_${t.name}_Code${t.code}.xlsx`);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.send(buffer);
});

app.get('/export_all_teachers', (req, res) => {
    const teachers = buildTeacherSchedules();
    const wb = XLSX.utils.book_new();
    
    const sortedTeachers = Object.values(teachers).sort((a, b) => {
        const aCode = parseInt(a.code) || 0;
        const bCode = parseInt(b.code) || 0;
        return aCode - bCode;
    });
    
    for (const t of sortedTeachers) {
        const wsData = [
            [`Teacher: ${t.name} (Code ${t.code})`],
            [`Classes: ${t.classes.join(', ')}`],
            [],
            ['Time', ...DAYS]
        ];
        
        for (const [ts, dd] of Object.entries(t.schedule)) {
            const row = [ts];
            for (const day of DAYS) {
                row.push(dd[day] || '--');
            }
            wsData.push(row);
        }
        
        const ws = XLSX.utils.aoa_to_sheet(wsData);
        const sheetName = `${t.name.substring(0, 20)}(${t.code})`;
        XLSX.utils.book_append_sheet(wb, ws, sheetName);
    }
    
    const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
    res.setHeader('Content-Disposition', 'attachment; filename=All_Teacher_Timetables.xlsx');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.send(buffer);
});

app.post('/chat', async (req, res) => {
    const { message, history = [] } = req.body;
    
    const now = new Date();
    const current_time_info = `Current Date and Time: ${now.toISOString().replace('T', ' ').split('.')[0]} (${now.toLocaleDateString('en-US', { weekday: 'long' })})`;
    
    // Group classes by level
    const levelData = {};
    for (const [cn, schedule] of Object.entries(classesData)) {
        const levelMatch = cn.match(/^(L\d+\s+\w+)/);
        if (levelMatch) {
            const level = levelMatch[1];
            if (!levelData[level]) levelData[level] = {};
            Object.assign(levelData[level], schedule);
        } else {
            levelData[cn] = schedule;
        }
    }
    
    let context = "You are a school timetable assistant. Here is the current timetable data (sorted from morning assembly to evening):\n\n";
    context += `${current_time_info}\n\n`;
    
    for (const [level, schedule] of Object.entries(levelData)) {
        context += `## Level: ${level}\n`;
        const sortedTs = Object.keys(schedule).sort(timeSortKey);
        for (const ts of sortedTs) {
            const dd = schedule[ts];
            context += `  ${ts}: ` + Object.entries(dd).map(([d, v]) => `${d}=${v}`).join(', ') + '\n';
        }
    }
    
    const teachers = buildTeacherSchedules();
    context += "\n## Teachers:\n";
    for (const [code, t] of Object.entries(teachers)) {
        context += `  Code ${code}: ${t.name} - Classes: ${t.classes.join(', ')} - Subjects: ${t.subjects.join(', ')}\n`;
    }
    context += `\nTeacher code mapping: ${JSON.stringify(teacherNames)}\n`;
    context += "\nFormat: SUBJECT(CODE) means teacher with that code teaches that subject.\nWhen asked to create a teacher timetable, format it as a markdown table with Time slots as rows and Monday-Friday as columns.\n";
    
    const messages = [
        { role: 'system', content: context },
        ...history,
        { role: 'user', content: message }
    ];
    
    try {
        const resp = await axios.post('http://localhost:11434/api/chat', {
            model: 'deepseek-v3.1:671b-cloud',
            messages: messages,
            stream: false
        }, { timeout: 120000 });
        
        if (resp.status === 200) {
            const responseContent = resp.data.message?.content || 'No response';
            loadExistingFiles();
            res.json({ response: responseContent });
        } else {
            res.json({ response: `Ollama error: ${resp.status}` });
        }
    } catch (e) {
        if (e.code === 'ECONNREFUSED') {
            res.json({ response: 'Cannot connect to Ollama. Make sure Ollama is running (ollama serve) and the model deepseek-v3.1:671b-cloud is available.' });
        } else {
            res.json({ response: `Error: ${e.message}` });
        }
    }
});

// Start server
async function startServer() {
    await initDB();
    await initializeSupabaseTable();
    loadExistingFiles();
    
    app.listen(PORT, '0.0.0.0', () => {
        console.log(`Timetable App server running on port ${PORT}`);
    });
}

startServer();
