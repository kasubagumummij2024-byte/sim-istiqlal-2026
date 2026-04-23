require('dotenv').config();
const express = require('express');
const app = express();
const path = require('path');
const cookieParser = require('cookie-parser');
const { admin, db, bucket } = require('./config/db');
const multer = require('multer');
const upload = multer({ dest: 'uploads/' });
const QRCode = require('qrcode');
const ExcelJS = require('exceljs'); 
const { PDFDocument, StandardFonts, rgb } = require('pdf-lib');
const fs = require('fs');
const sharp = require('sharp');
const excel = require('exceljs');

// ==================================================
// KONFIGURASI FIREBASE
// ==================================================
// KODE BARU (Bisa baca dari file ATAU dari Railway)
let serviceAccount;

if (process.env.FIREBASE_KEY) {
    // Jika aplikasi berjalan di Railway, ambil kunci dari Environment Variable
    serviceAccount = JSON.parse(process.env.FIREBASE_KEY);
} else {
    // Jika berjalan di laptopmu (lokal), ambil dari file
    serviceAccount = require("./config/firebaseKey.json"); 
}

if (!admin.apps.length) {
  admin.initializeApp({
    credential: admin.credential.cert(serviceAccount),
    storageBucket: "mij-eoffice-system.firebasestorage.app" 
  });
}

const auth = admin.auth();

// ==========================================
// ⭐ SISTEM CACHE MEMORI (PENGHEMAT KUOTA 99%) ⭐
// ==========================================
const memCache = {
    profiles: {}, 
    master: { classes: null, subjects: null, lastFetch: 0 },
    students: {}, // Untuk API
    allUsers: { data: null, lastFetch: 0 },    // <--- KANTONG BARU
    allStudents: { data: null, lastFetch: 0 }  // <--- KANTONG BARU
};
const CACHE_TTL = 18 * 60 * 60 * 1000; // Cache bertahan 18 Jam

// Helper Ambil Master Data (Kelas & Mapel)
async function getMasterData() {
    const now = Date.now();
    // Jika data masih segar (belum 90 menit), ambil dari RAM
    if (memCache.master.classes && (now - memCache.master.lastFetch < CACHE_TTL)) {
        return memCache.master; 
    }
    
    // Jika kosong/basi, baru ambil dari Firebase
    const [cSnap, sSnap] = await Promise.all([db.collection('classes').get(), db.collection('subjects').get()]);
    let classes = []; cSnap.forEach(d => classes.push(d.data()));
    let subjects = []; sSnap.forEach(d => subjects.push(d.data()));
    
    memCache.master = { classes, subjects, lastFetch: now };
    return memCache.master;
}

// ==========================================
// 1. SETUP & CONFIGURATION
// ==========================================
app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views'));
app.use(express.static(path.join(__dirname, 'public')));
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(cookieParser());

// --- HELPER TAHUN PELAJARAN ---
function getTahunPelajaran() {
    const now = new Date();
    const month = now.getMonth(); // 0=Jan, 6=Juli
    const year = now.getFullYear();
    if (month >= 6) return `${year}/${year + 1}`;
    return `${year - 1}/${year}`;
}

// --- MIDDLEWARE UTAMA: CEK LOGIN & PROFIL ---
const checkAuth = async (req, res, next) => {
    const sessionCookie = req.cookies.session || '';
    
    res.locals.user = null;
    res.locals.profile = null;
    res.locals.tapel = getTahunPelajaran();

    if (!sessionCookie) return next();

    try {
        const decodedClaims = await auth.verifySessionCookie(sessionCookie, true);
        const uid = decodedClaims.uid;
        res.locals.user = decodedClaims;

        const now = Date.now();
        // Cek Cache RAM Profil
        if (memCache.profiles[uid] && (now - memCache.profiles[uid].timestamp < CACHE_TTL)) {
            res.locals.profile = memCache.profiles[uid].data;
        } else {
            // Ambil dari Firestore
            const userDoc = await db.collection('users').doc(uid).get();
            if (userDoc.exists) {
                res.locals.profile = userDoc.data();
                memCache.profiles[uid] = { data: userDoc.data(), timestamp: now };
            } else {
                res.locals.profile = { nama_lengkap: decodedClaims.email, nip: '-', unit_id: 'ISTIQLAL', role: 'GURU' };
            }
        }
        next();
    } catch (error) {
        res.clearCookie('session');
        next(); 
    }
};

app.use(checkAuth);

app.get('/', (req, res) => {
    if (res.locals.user) {
        res.redirect('/dashboard');
    } else {
        res.redirect('/login');
    }
});

// ==========================================
// 2. AUTHENTICATION (LOGIN/LOGOUT)
// ==========================================
app.get('/login', (req, res) => {
    if (res.locals.user) return res.redirect('/dashboard');
    res.render('pages/login', { layout: false });
});

app.post('/sessionLogin', async (req, res) => {
    const idToken = req.body.idToken ? req.body.idToken.toString() : '';
    if (!idToken) return res.status(401).send('Token missing');
    const expiresIn = 60 * 60 * 24 * 5 * 1000; 
    try {
        const sessionCookie = await auth.createSessionCookie(idToken, { expiresIn });
        res.cookie('session', sessionCookie, { maxAge: expiresIn, httpOnly: true, secure: false });
        res.end(JSON.stringify({ status: 'success' }));
    } catch (error) {
        res.status(401).send('UNAUTHORIZED REQUEST!');
    }
});

app.get('/logout', (req, res) => { 
    res.clearCookie('session'); 
    res.redirect('/login'); 
});


// ==========================================
// 3. DASHBOARD UTAMA
// ==========================================
app.get('/dashboard', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');

    try {
        const userData = res.locals.profile;
        const uid = res.locals.user.uid;
        
        const qrString = `VALIDASI:${userData.nip}-${userData.unit_id}-${uid}`;
        const qrImage = await QRCode.toDataURL(qrString);

        const now = new Date();
        const startOfDay = new Date(now.setHours(0, 0, 0, 0));
        const endOfDay = new Date(now.setHours(23, 59, 59, 999));
        const todayStr = new Date().toISOString().split('T')[0];

        // MENGGUNAKAN CACHE MASTER UNTUK LIST KELAS
        const master = await getMasterData();
        let listKelasUnit = [];
        let listMapelUnit = []; // <--- 1. TAMBAHKAN VARIABEL INI
        
        master.classes.forEach(d => {
            if (userData.role === 'SUPER_ADMIN' || userData.role === 'YAYASAN') {
                listKelasUnit.push(`${d.nama_kelas} (${d.unit_id})`);
            } else if (d.unit_id === userData.unit_id) {
                listKelasUnit.push(d.nama_kelas);
            }
        });
        listKelasUnit.sort((a, b) => a.localeCompare(b, undefined, {numeric: true, sensitivity: 'base'}));

        // <--- 2. TAMBAHKAN BLOK KODE FILTER MAPEL INI --->
        master.subjects.forEach(d => {
            if (userData.role === 'SUPER_ADMIN' || userData.role === 'YAYASAN') {
                listMapelUnit.push(`${d.nama_mapel} (${d.unit_id})`);
            } else if (d.unit_id === userData.unit_id) {
                listMapelUnit.push(d.nama_mapel);
            }
        });
        listMapelUnit.sort((a, b) => a.localeCompare(b, undefined, {numeric: true, sensitivity: 'base'}));
        // <------------------------------------------------>
        
        const jurnalSnapshot = await db.collection('teaching_journals')
            .where('teacher_id', '==', uid)
            .where('created_at', '>=', startOfDay).where('created_at', '<=', endOfDay)
            .orderBy('created_at', 'desc').get();
        
        let jurnals = [];
        jurnalSnapshot.forEach(doc => {
            let d = doc.data();
            d.progress = d.attachment_url ? 100 : 80; 
            jurnals.push(d);
        });

        const absenSnapshot = await db.collection('attendance_records')
            .where('teacher_id', '==', uid)
            .where('date', '==', todayStr).get();
        
        let uniqueClasses = new Set();
        absenSnapshot.forEach(doc => {
            uniqueClasses.add(doc.data().class);
        });
        let absences = Array.from(uniqueClasses).map(cls => ({ class: cls }));

        res.render('pages/dashboard', { 
            user: res.locals.user,
            profile: res.locals.profile,
            tapel: res.locals.tapel || '2025/2026',
            qrCodeUrl: qrImage, 
            jurnals: jurnals, 
            absences: absences, 
            listKelasUnit: listKelasUnit, 
            listMapelUnit: listMapelUnit, // <--- 3. JANGAN LUPA TAMBAHKAN INI UNTUK DIKIRIM KE DEPAN
            layout: false 
        });

    } catch (error) { 
        console.log(error);
        res.redirect('/login'); 
    }
});


// ==========================================
// 4. IMPORT DATA MASTER
// ==========================================
app.post('/import-master-data', upload.single('file_master'), async (req, res) => {
    if (!req.file) return res.send("File tidak ditemukan!");
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(req.file.path);

    try {
        const batch = db.batch(); 
        let batchCount = 0; 
        const checkBatch = async () => {
            if (batchCount >= 400) { await batch.commit(); batchCount = 0; }
        };

        const unitSheet = workbook.getWorksheet('DATA_SATUAN_PENDIDIKAN');
        if (unitSheet) {
            unitSheet.eachRow((row, rowNumber) => {
                if (rowNumber > 1) {
                    const kodeUnit = row.getCell(1).text.trim();
                    if (kodeUnit) {
                        const unitRef = db.collection('school_units').doc(kodeUnit);
                        batch.set(unitRef, {
                            kode_unit: kodeUnit, nama_resmi: row.getCell(2).text,
                            alamat: row.getCell(3).text, nip_kamad: row.getCell(4).text, kode_surat: row.getCell(5).text
                        });
                        batchCount++;
                    }
                }
            });
            await checkBatch();
        }

        const userSheet = workbook.getWorksheet('USERS_GURU_STAF');
        if (userSheet) {
            for (let i = 2; i <= userSheet.rowCount; i++) {
                const row = userSheet.getRow(i);
                const email = row.getCell(3).text;
                const nama = row.getCell(2).text;
                let password = row.getCell(4).text || '123456';

                if (email && nama) {
                    try {
                        let userRecord;
                        try {
                            userRecord = await auth.getUserByEmail(email);
                            await auth.updateUser(userRecord.uid, { displayName: nama, password: password });
                        } catch (e) {
                            userRecord = await auth.createUser({ email, password, displayName: nama });
                        }

                        const userRef = db.collection('users').doc(userRecord.uid);
                        batch.set(userRef, {
                            uid: userRecord.uid, nip: row.getCell(1).text || '-', nama_lengkap: nama, email: email,
                            no_wa: row.getCell(5).text || '-', role: (row.getCell(6).text || 'GURU').toUpperCase(),
                            unit_id: row.getCell(7).text || 'ISTIQLAL', jabatan: row.getCell(8).text || '-',
                            status: row.getCell(9).text || 'AKTIF', uploaded_at: new Date()
                        }, { merge: true });
                        batchCount++; await checkBatch();
                    } catch (err) {}
                }
            }
        }

        const kelasSheet = workbook.getWorksheet('DATA_KELAS');
        if (kelasSheet) {
            kelasSheet.eachRow((row, rowNumber) => {
                if (rowNumber > 1) {
                    const namaKelas = row.getCell(1).text.trim();
                    const unitId = row.getCell(2).text.trim(); 
                    if (namaKelas) {
                        const classId = `${namaKelas.replace(/\s/g, '').toUpperCase()}_${unitId.toUpperCase()}`;
                        batch.set(db.collection('classes').doc(classId), {
                            nama_kelas: namaKelas, unit_id: unitId,
                            nip_wali_kelas: row.getCell(3).text, tingkat: row.getCell(4).text
                        });
                        batchCount++;
                    }
                }
            });
            await checkBatch();
        }

        const mapelSheet = workbook.getWorksheet('DATA_MAPEL_SENTRA');
        if (mapelSheet) {
            mapelSheet.eachRow((row, rowNumber) => {
                if (rowNumber > 1) {
                    const namaMapel = row.getCell(1).text.trim();
                    const unitMapel = row.getCell(2).text.trim(); 
                    if (namaMapel) {
                        const mapelId = `${namaMapel.replace(/\s/g, '').toUpperCase()}_${unitMapel.toUpperCase()}`;
                        batch.set(db.collection('subjects').doc(mapelId), {
                            nama_mapel: namaMapel, unit_id: unitMapel
                        });
                        batchCount++;
                    }
                }
            });
            await checkBatch();
        }

        const siswaSheet = workbook.getWorksheet('DATA_SISWA');
        if (siswaSheet) {
            siswaSheet.eachRow((row, rowNumber) => {
                if (rowNumber > 1) {
                    const nis = row.getCell(1).text.trim();
                    if (nis) {
                        batch.set(db.collection('students').doc(nis), {
                            nis: nis, nama_siswa: row.getCell(2).text, jenis_kelamin: row.getCell(3).text,
                            unit_id: row.getCell(4).text, kelas_sekarang: row.getCell(5).text,
                            no_wa_ortu: row.getCell(6).text || '-', status: row.getCell(7).text || 'AKTIF'
                        }, { merge: true });
                        batchCount++;
                    }
                }
            });
            await checkBatch();
        }

        if (batchCount > 0) await batch.commit();
        if (fs.existsSync(req.file.path)) fs.unlinkSync(req.file.path);
        
        // HAPUS CACHE KARENA ADA DATA BARU
        memCache.master = { classes: null, subjects: null, lastFetch: 0 };
        memCache.students = {}; 
        
        res.redirect('/dashboard?msg=sukses_import');

    } catch (error) {
        console.error(error);
        res.send("Error Import: " + error.message);
    }
});


// ==========================================
// 5. MANAJEMEN USER (ADMIN)
// ==========================================
app.get('/admin/users', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const myProfile = res.locals.profile;
        const now = Date.now();

        // 1. Ambil Semua User (Dari Cache atau Firebase)
        if (!memCache.allUsers.data || (now - memCache.allUsers.lastFetch > CACHE_TTL)) {
            const snap = await db.collection('users').get(); // Cuma 100 Reads (1x per 90 mnt)
            let tempUsers = [];
            snap.forEach(doc => tempUsers.push({ uid: doc.id, ...doc.data() }));
            memCache.allUsers = { data: tempUsers, lastFetch: now };
        }

        // 2. Filter Data di dalam RAM (Biaya 0 Reads)
        let users = memCache.allUsers.data;
        
        // Jika bukan Super Admin/Yayasan, potong datanya sesuai Unit saja
        if (!['SUPER_ADMIN', 'YAYASAN'].includes(myProfile.role)) {
            users = users.filter(u => u.unit_id === myProfile.unit_id);
        }

        users.sort((a, b) => (a.nama_lengkap || '').localeCompare(b.nama_lengkap || ''));
        res.render('pages/admin-users', { users, layout: false });
    } catch (e) { res.redirect('/dashboard'); }
});

app.post('/admin/users/add', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    const { nip, nama, email, password, role, unit, jabatan, wa } = req.body;
    try {
        const userRecord = await auth.createUser({ email, password, displayName: nama });
        await db.collection('users').doc(userRecord.uid).set({
            nip, nama_lengkap: nama, email, role, unit_id: unit, 
            jabatan_tambahan: jabatan, no_wa: wa, photo_url: null, status: 'AKTIF'
        });
        memCache.allUsers = { data: null, lastFetch: 0 }; // HAPUS CACHE KARENA ADA USER BARU
        res.redirect('/admin/users');
    } catch (error) { res.send(`<script>alert("Gagal: ${error.message}"); window.location.href="/admin/users";</script>`); }
});

app.post('/admin/users/update', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    const { uid, nama, email, password_baru, wa, jabatan, unit, role } = req.body;
    try {
        await db.collection('users').doc(uid).update({
            nama_lengkap: nama, email, no_wa: wa, jabatan_tambahan: jabatan, unit_id: unit, role
        });
        
        let authUpdate = { email, displayName: nama };
        if (password_baru && password_baru.length >= 6) authUpdate.password = password_baru;
        await auth.updateUser(uid, authUpdate);

        delete memCache.profiles[uid]; 
        memCache.allUsers = { data: null, lastFetch: 0 }; // HAPUS CACHE
        res.redirect('/admin/users');
    } catch (e) { res.send(e.message); }
});

app.post('/admin/users/toggle-status', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    const { uid, currentStatus, keterangan } = req.body;
    try {
        const newStatus = (currentStatus === 'AKTIF') ? 'NONAKTIF' : 'AKTIF';
        await auth.updateUser(uid, { disabled: newStatus === 'NONAKTIF' });
        await db.collection('users').doc(uid).update({ status: newStatus, keterangan: keterangan || '-' });
        
        delete memCache.profiles[uid]; 
        memCache.allUsers = { data: null, lastFetch: 0 }; // HAPUS CACHE
        res.redirect('/admin/users');
    } catch (e) { res.send(e.message); }
});

// ==========================================
// 6. MANAJEMEN SISWA (ADMIN)
// ==========================================
app.get('/admin/students', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const myProfile = res.locals.profile;
        const now = Date.now();
        const searchQuery = req.query.q || ''; 

        // 1. Ambil Semua Siswa (Dari Cache atau Firebase)
        if (!memCache.allStudents.data || (now - memCache.allStudents.lastFetch > CACHE_TTL)) {
            const snap = await db.collection('students').get(); // 900 Reads (1x per 90 mnt)
            let tempStudents = [];
            snap.forEach(doc => tempStudents.push(doc.data()));
            memCache.allStudents = { data: tempStudents, lastFetch: now };
        }

        // 2. Filter Data di dalam RAM (Biaya 0 Reads)
        let students = memCache.allStudents.data;

        // A. Filter Unit
        if (!['SUPER_ADMIN', 'YAYASAN'].includes(myProfile.role)) {
            students = students.filter(s => s.unit_id === myProfile.unit_id);
        }

        // B. Filter Pencarian (Search Bar)
        if (searchQuery) {
            const term = searchQuery.toLowerCase();
            students = students.filter(s => 
                (s.nama_siswa || '').toLowerCase().includes(term) || 
                (s.nis || '').includes(term)
            );
        }

        // Sortir berdasarkan Kelas -> lalu Nama
        students.sort((a, b) => {
            const kelasCompare = (a.kelas_sekarang || '').localeCompare(b.kelas_sekarang || '', undefined, {numeric: true});
            if (kelasCompare !== 0) return kelasCompare;
            return (a.nama_siswa || '').localeCompare(b.nama_siswa || '');
        });

        res.render('pages/admin-students', { students, searchQuery });
    } catch (e) {
        res.render('pages/admin-students', { students: [], searchQuery: '' });
    }
});

app.post('/admin/students/update', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    const { nis, nama, kelas, unit, wa_ortu } = req.body;
    try {
        await db.collection('students').doc(String(nis)).update({
            nama_siswa: String(nama), kelas_sekarang: String(kelas),
            unit_id: String(unit), no_wa_ortu: wa_ortu || '-'
        });
        
        memCache.students = {}; // Clear API Cache
        memCache.allStudents = { data: null, lastFetch: 0 }; // HAPUS CACHE MASTER SISWA
        
        res.redirect('/admin/students');
    } catch (e) { res.send(`<script>alert("Gagal Update"); window.location.href="/admin/students";</script>`); }
});

app.post('/admin/students/toggle-status', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    const { nis, currentStatus, keterangan } = req.body;
    try {
        const newStatus = (currentStatus === 'AKTIF') ? 'NONAKTIF' : 'AKTIF';
        await db.collection('students').doc(nis).update({ status: newStatus, keterangan: keterangan || '-' });
        
        memCache.students = {}; 
        memCache.allStudents = { data: null, lastFetch: 0 }; // HAPUS CACHE MASTER SISWA
        
        res.redirect('/admin/students');
    } catch (e) { res.send(e.message); }
});

// ==========================================
// 7. OPERASIONAL GURU (JURNAL, ABSEN, NILAI)
// ==========================================

// --- JURNAL MENGAJAR ---
app.get('/jurnal/entry', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const rawUnit = res.locals.profile.unit_id || '';
        const userUnit = rawUnit.toString().trim().toUpperCase(); 
        const uid = res.locals.user.uid;

        // MENGGUNAKAN CACHE MASTER
        const master = await getMasterData();
        
        let classes = []; 
        master.classes.forEach(d => {
            if ((d.unit_id || '').toString().trim().toUpperCase() === userUnit) classes.push(d);
        });
        classes.sort((a, b) => a.nama_kelas.localeCompare(b.nama_kelas, undefined, {numeric: true}));

        let subjects = [];
        master.subjects.forEach(d => {
            if ((d.unit_id || '').toString().trim().toUpperCase() === userUnit) subjects.push(d);
        });
        subjects.sort((a, b) => a.nama_mapel.localeCompare(b.nama_mapel));

        const resourceSnap = await db.collection('teaching_resources')
            .where('teacher_id', '==', uid).orderBy('uploaded_at', 'desc').get();
        let resources = []; 
        resourceSnap.forEach(d => resources.push(d.data()));

        res.render('pages/jurnal-entry', { classes, subjects, resources });
    } catch (e) { res.redirect('/dashboard'); }
});

app.post('/jurnal/save', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const { date, hours, class_name, subject, topic, notes, attachment_url } = req.body;
        
        await db.collection('teaching_journals').add({
            teacher_id: res.locals.user.uid,
            teacher_name: res.locals.profile.nama_lengkap,
            unit_id: res.locals.profile.unit_id,
            date, hours, class_name, subject, topic, 
            notes: notes || '-', attachment_url: attachment_url || null,
            created_at: new Date()
        });

        // --- TAMBAHAN BARU: AUTO-SELESAI LIVE CLASS ---
        // Asumsi format class_id di db kelas kita adalah NAMA_UNIT (misal: 10A_MA)
        const safeClassId = `${class_name.replace(/\s/g, '').toUpperCase()}_${res.locals.profile.unit_id}`;
        await db.collection('live_classes').doc(safeClassId).delete(); // Bikin kelas jadi kosong otomatis!
        // ----------------------------------------------

        res.redirect('/dashboard?msg=jurnal_saved');
    } catch (e) { res.send(e.message); }
});

// --- ABSENSI SISWA ---
app.get('/absensi/entry', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const userUnit = (res.locals.profile.unit_id || '').trim().toUpperCase();
        
        // MENGGUNAKAN CACHE MASTER
        const master = await getMasterData();
        let classes = [];
        master.classes.forEach(d => {
            if ((d.unit_id || '').trim().toUpperCase() === userUnit) classes.push(d);
        });
        classes.sort((a, b) => a.nama_kelas.localeCompare(b.nama_kelas, undefined, {numeric: true}));
        
        res.render('pages/absensi-entry', { classes });
    } catch (e) { res.redirect('/dashboard'); }
});

app.post('/absensi/save', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const { class_name, date, students } = req.body;
        if (!class_name || !date || !students) throw new Error("Data Absensi Tidak Lengkap!");

        let alpaList = [];
        let dataSiswaArray = []; 

        if (Array.isArray(students)) {
            students.forEach(s => {
                if (s.nis) {
                    dataSiswaArray.push({
                        nis: s.nis,
                        name: s.name || '-',
                        status: s.status || 'H'
                    });
                    if (s.status === 'A') alpaList.push(s.nis);
                }
            });
        }

        const docId = `ABSEN_${date}_${class_name.replace(/\s/g, '')}_${res.locals.profile.unit_id}`;
        
        await db.collection('attendance_records').doc(docId).set({
            date: date, class: class_name, teacher_id: res.locals.user.uid,
            unit_id: res.locals.profile.unit_id, created_at: new Date(),
            students: dataSiswaArray 
        });

        if (alpaList.length > 0) {
            const studentsSnap = await db.collection('students').where('nis', 'in', alpaList.slice(0, 10)).get();
            let alphaData = [];
            studentsSnap.forEach(d => alphaData.push(d.data()));
            
            const tanggalIndo = new Date(date).toLocaleDateString('id-ID', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });
            return res.render('pages/absen-success', { 
                layout: false, students: alphaData, kelas: class_name, 
                teacherName: res.locals.profile.nama_lengkap, tanggal: tanggalIndo 
            });
        }

        res.send(`<script>alert("✅ Absensi Berhasil Disimpan!"); window.location.href="/dashboard";</script>`);
    } catch (e) { res.send(e.message); }
});

// --- PENILAIAN SISWA ---
app.get('/penilaian/entry', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const userUnit = (res.locals.profile.unit_id || '').trim().toUpperCase();

        // MENGGUNAKAN CACHE MASTER
        const master = await getMasterData();
        
        let classes = [];
        master.classes.forEach(d => {
            if ((d.unit_id || '').toUpperCase() === userUnit) classes.push(d);
        });
        classes.sort((a, b) => a.nama_kelas.localeCompare(b.nama_kelas, undefined, {numeric: true}));

        let subjects = [];
        master.subjects.forEach(d => {
            if ((d.unit_id || '').toUpperCase() === userUnit) subjects.push(d);
        });
        subjects.sort((a, b) => a.nama_mapel.localeCompare(b.nama_mapel));

        res.render('pages/penilaian-entry', { classes, subjects });
    } catch (e) { res.redirect('/dashboard'); }
});

app.post('/penilaian/save', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const { class_name, subject, type, topic, meeting, date, scores } = req.body;
        if (!class_name || !scores) throw new Error("Data Nilai Kosong");

        let dataNilaiArray = [];

        if (Array.isArray(scores)) {
            scores.forEach(s => {
                if (s.nis) {
                    dataNilaiArray.push({
                        nis: s.nis, name: s.name, knowledge: parseInt(s.knowledge) || 0,
                        skill: parseInt(s.skill) || 0, attitude: s.attitude || 'B', note: s.note || '-'
                    });
                }
            });
        }

        const safeClass = class_name.replace(/\s/g, '');
        const safeMapel = subject.replace(/\s/g, '');
        const docId = `NILAI_${type}_${safeClass}_${safeMapel}_${meeting}_${date}`; 

        await db.collection('student_scores').doc(docId).set({
            class_name: class_name, subject: subject, type: type, topic: topic,
            meeting: meeting || 1, date_score: date, teacher_id: res.locals.user.uid,
            unit_id: res.locals.profile.unit_id, created_at: new Date(), scores: dataNilaiArray
        });

        res.redirect('/dashboard?msg=nilai_saved');
    } catch (e) { res.send(e.message); }
});

// API Helper MENGGUNAKAN CACHE
app.get('/api/students/:kelas', async (req, res) => {
    if (!res.locals.user) return res.status(401).send([]);
    try {
        const kelas = req.params.kelas;
        const now = Date.now();
        
        // Cek Cache Siswa
        if (memCache.students[kelas] && (now - memCache.students[kelas].timestamp < CACHE_TTL)) {
            return res.json(memCache.students[kelas].data); 
        }

        const snap = await db.collection('students')
            .where('kelas_sekarang', '==', kelas)
            .where('status', '==', 'AKTIF').get();
        let list = [];
        snap.forEach(d => list.push(d.data()));
        list.sort((a, b) => a.nama_siswa.localeCompare(b.nama_siswa));
        
        memCache.students[kelas] = { data: list, timestamp: now };
        res.json(list);
    } catch (e) { res.status(500).json([]); }
});


// ==========================================
// 8. ROUTE SUPERVISI (SMART QUERY WA ORTU)
// ==========================================
app.get('/supervisi', checkAuth, async (req, res) => {
    try {
        const myProfile = res.locals.profile;
        if (!['SUPER_ADMIN', 'YAYASAN', 'KAMAD', 'TU', 'GURU'].includes(myProfile.role)) {
            return res.redirect('/dashboard');
        }

        const todayStr = new Date().toISOString().split('T')[0];
        const now = new Date();
        const startOfDay = new Date(now.setHours(0, 0, 0, 0));
        
        let userQuery = db.collection('users').where('role', '==', 'GURU').where('status', '==', 'AKTIF');
        let jurnalQuery = db.collection('teaching_journals').where('created_at', '>=', startOfDay);
        let absenQuery = db.collection('attendance_records').where('date', '==', todayStr);
        let docQuery = db.collection('teaching_resources').orderBy('uploaded_at', 'desc');

        if (myProfile.role !== 'SUPER_ADMIN' && myProfile.role !== 'YAYASAN') {
            userQuery = userQuery.where('unit_id', '==', myProfile.unit_id);
            jurnalQuery = jurnalQuery.where('unit_id', '==', myProfile.unit_id);
            absenQuery = absenQuery.where('unit_id', '==', myProfile.unit_id);
        }

        const [userSnap, jurnalSnap, absenSnap, docSnap] = await Promise.all([
            userQuery.get(), jurnalQuery.get(), absenQuery.get(), docQuery.get()
        ]);

        // A. DATA GURU
        let totalGuru = 0; let guruMap = {};
        userSnap.forEach(doc => {
            const d = doc.data();
            guruMap[d.uid] = { nama: d.nama_lengkap, nip: d.nip, sudahLapor: false, lastLapor: null };
            totalGuru++;
        });

        let guruSudahLaporCount = 0; let listJurnal = [];
        jurnalSnap.forEach(doc => {
            const d = doc.data(); listJurnal.push(d);
            if (guruMap[d.teacher_id]) {
                if (!guruMap[d.teacher_id].sudahLapor) {
                    guruMap[d.teacher_id].sudahLapor = true;
                    guruMap[d.teacher_id].lastLapor = d.created_at;
                    guruSudahLaporCount++;
                }
            }
        });

        let listGuruBelumLapor = []; let listGuruSudahLapor = [];
        for (const [uid, data] of Object.entries(guruMap)) {
            if (data.sudahLapor) listGuruSudahLapor.push(data);
            else listGuruBelumLapor.push(data);
        }

        // B. DATA SISWA (ARRAY BUNDLING)
        let rekapAbsen = { H: 0, S: 0, I: 0, A: 0 };
        let listSiswaAbsenRaw = [];
        let alpaNisSet = new Set(); // Tampung NIS Alpa utk dicari WA-nya
        
        absenSnap.forEach(doc => {
            const d = doc.data();
            const arrSiswa = d.students || []; 
            
            arrSiswa.forEach(s => {
                if (rekapAbsen[s.status] !== undefined) rekapAbsen[s.status]++;
                
                if (s.status !== 'H') {
                    listSiswaAbsenRaw.push({
                        nama: s.name,
                        kelas: d.class, 
                        status: s.status, 
                        nis: s.nis
                    });
                    if (s.status === 'A') alpaNisSet.add(s.nis);
                }
            });
        });

        // SMART QUERY: Hanya ambil WA ortu untuk anak yang ALPA
        let waMap = {};
        const alpaArr = Array.from(alpaNisSet);
        if (alpaArr.length > 0) {
            // Batasi query 'in' max 10 (aturan Firestore)
            for (let i = 0; i < alpaArr.length; i += 10) {
                const chunk = alpaArr.slice(i, i + 10);
                const sSnap = await db.collection('students').where('nis', 'in', chunk).get();
                sSnap.forEach(d => waMap[d.data().nis] = d.data().no_wa_ortu || '-');
            }
        }

        // Gabungkan nomor WA ke listSiswaAbsen
        let listSiswaAbsen = listSiswaAbsenRaw.map(s => ({
            ...s,
            no_wa: waMap[s.nis] || '-' // Hanya terisi jika Alpa, sakit/izin '-'
        }));

        // C. DOKUMEN
        let rekapDokumen = {};
        docSnap.forEach(doc => {
            const d = doc.data();
            if (guruMap[d.teacher_id]) {
                if (!rekapDokumen[d.teacher_id]) rekapDokumen[d.teacher_id] = { nama: d.teacher_name, total: 0, files: [] };
                rekapDokumen[d.teacher_id].total++;
                rekapDokumen[d.teacher_id].files.push({ title: d.title, type: d.type, url: d.file_url, date: d.uploaded_at });
            }
        });

        // --- 1. TAMBAHKAN KODE INI UNTUK DATA GRID LIVE MONITOR ---
        const master = await getMasterData();
        let listKelasUnit = [];
        let listMapelUnit = []; // <--- 1. TAMBAHKAN VARIABEL INI

        master.classes.forEach(d => {
            const classId = d.nama_kelas.replace(/\s/g, '').toUpperCase() + '_' + d.unit_id;
            if (myProfile.role === 'SUPER_ADMIN' || myProfile.role === 'YAYASAN') {
                listKelasUnit.push({ id: classId, nama: `${d.nama_kelas} (${d.unit_id})` });
            } else if (d.unit_id === myProfile.unit_id) {
                listKelasUnit.push({ id: classId, nama: d.nama_kelas });
            }
        });
        listKelasUnit.sort((a, b) => a.nama.localeCompare(b.nama, undefined, {numeric: true}));
        
        // <--- 2. TAMBAHKAN BLOK KODE FILTER MAPEL INI --->
        master.subjects.forEach(d => {
            if (myProfile.role === 'SUPER_ADMIN' || myProfile.role === 'YAYASAN') {
                listMapelUnit.push(`${d.nama_mapel} (${d.unit_id})`);
            } else if (d.unit_id === myProfile.unit_id) {
                listMapelUnit.push(d.nama_mapel);
            }
        });
        listMapelUnit.sort((a, b) => a.localeCompare(b, undefined, {numeric: true, sensitivity: 'base'}));
        // <------------------------------------------------>

        // <--- 1. TAMBAHKAN BLOK KODE LIST GURU INI --->
        // <--- 1. TAMBAHKAN BLOK KODE LIST GURU (ANTI-KOSONG) INI --->
        let listGuruUnit = [];
        
        // Cek apakah kulkas (cache) ada isinya?
        if (memCache.allUsers && memCache.allUsers.data) {
            listGuruUnit = memCache.allUsers.data;
        } else {
            // Jika kulkas kosong karena server baru restart, lari ke Firebase!
            const usersSnap = await db.collection('users').get();
            let tempUsers = [];
            usersSnap.forEach(doc => tempUsers.push({ uid: doc.id, ...doc.data() }));
            
            // Simpan ke kulkas agar request selanjutnya gratis
            memCache.allUsers = { data: tempUsers, lastFetch: Date.now() };
            listGuruUnit = tempUsers;
        }

        // Filter sesuai unit KAMAD
        if (myProfile.role !== 'SUPER_ADMIN' && myProfile.role !== 'YAYASAN') {
            listGuruUnit = listGuruUnit.filter(u => u.unit_id === myProfile.unit_id);
        }
        
        // Urutkan sesuai abjad
        listGuruUnit.sort((a, b) => (a.nama_lengkap || '').localeCompare(b.nama_lengkap || ''));
        // <-------------------------------------------------------->
        
        let totalSiswa = 'Terekam di sistem';

        // --- 2. UPDATE BAGIAN RES.RENDER INI ---
        res.render('pages/supervisi', {
            layout: false, user: res.locals.user, profile: myProfile,
            tanggalHariIni: new Date().toLocaleDateString('id-ID', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }),
            statsGuru: { total: totalGuru, sudah: guruSudahLaporCount, belum: listGuruBelumLapor.length, listBelum: listGuruBelumLapor, listSudah: listGuruSudahLapor },
            statsSiswa: { total: totalSiswa, rekap: rekapAbsen, detail: listSiswaAbsen },
            statsDokumen: rekapDokumen, jurnals: listJurnal,
            listKelasUnit: listKelasUnit,
            listMapelUnit: listMapelUnit,
            listGuruUnit: listGuruUnit // <--- PASTIKAN BARIS INI MASUK
        });
        // ---------------------------------------
    } catch (e) { res.send("Terjadi kesalahan: " + e.message); }
});


// ==========================================
// 9. UPLOAD RESOURCE (FIX DROPDOWN KELAS ADMIN)
// ==========================================
app.get('/upload-resource', async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const uid = res.locals.user.uid;
        const userData = res.locals.profile;
        const userUnit = (userData.unit_id || '').trim().toUpperCase();
        const userRole = userData.role;

        // MENGGUNAKAN CACHE MASTER
        const master = await getMasterData();
        let classes = []; 
        
        master.classes.forEach(d => {
            const classUnit = (d.unit_id || '').trim().toUpperCase();
            if (userRole === 'SUPER_ADMIN' || userRole === 'YAYASAN') {
                classes.push({ nama_kelas: `${d.nama_kelas} (${d.unit_id})` });
            } else if (classUnit === userUnit) {
                classes.push(d);
            }
        });
        classes.sort((a, b) => a.nama_kelas.localeCompare(b.nama_kelas, undefined, {numeric: true}));

        const rppSnap = await db.collection('teaching_resources')
            .where('teacher_id', '==', uid).orderBy('uploaded_at', 'desc').get();
        let rppList = []; 
        rppSnap.forEach(d => rppList.push({ id: d.id, ...d.data() }));

        res.render('pages/upload-resource', { user: res.locals.user, profile: res.locals.profile, classes, rppList });
    } catch (e) { res.redirect('/dashboard'); }
});

// ==========================================
// 9. UPLOAD RESOURCE (DENGAN SMART DIGITAL STAMP)
// ==========================================
app.post('/upload-resource/process', upload.single('document'), async (req, res) => {
    if (!res.locals.user || !req.file) return res.redirect('/login');
    
    const inputPath = req.file.path; 
    const filenameBaru = 'signed_' + Date.now() + '.pdf';
    const outputPath = path.join(__dirname, 'uploads', filenameBaru);

    try {
        const { title, type, grade } = req.body;
        
        let pageMap = {};
        try { pageMap = JSON.parse(req.body.page_map || '{}'); } catch (e) {}
        const qrSizeOnPdf = parseInt(req.body.qr_size) || 100;

        // --- 1. TRIK CERDAS: GENERATE URL FIREBASE SEBELUM UPLOAD ---
        const uid = res.locals.user.uid;
        const destination = `teaching_resources/${uid}/${filenameBaru}`;
        
        // Buat "kunci" URL lebih awal, meskipun filenya belum terbang ke Firebase
        const [preGeneratedUrl] = await bucket.file(destination).getSignedUrl({ action: 'read', expires: '01-01-2030' });

        // --- 2. RAKIT URL VALIDASI UNTUK ISI QR CODE ---
        const baseUrl = req.protocol + '://' + req.get('host'); // Deteksi otomatis Localhost/Railway
        const docTitle = title || 'Dokumen SIM Istiqlal';
        const docDate = new Date().toISOString().split('T')[0];

        // Gabungkan semuanya jadi link panjang (Gunakan encodeURIComponent agar simbol aman)
        const qrData = `${baseUrl}/verify/${uid}?doc_title=${encodeURIComponent(docTitle)}&doc_date=${docDate}&doc_url=${encodeURIComponent(preGeneratedUrl)}`;

        const logoPath = path.join(__dirname, 'public', 'images', 'logo-mij.png');
        
        // 3. CETAK QR CODE & TEMPEL LOGO
        const baseQrBuffer = await QRCode.toBuffer(qrData, { errorCorrectionLevel: 'H', width: 400, margin: 2 });
        let finalQrBuffer = baseQrBuffer;

        // --- BAGIAN MERAPIKAN LOGO DI QR CODE ---
        if (fs.existsSync(logoPath)) {
            const logoSize = Math.round(400 * 0.28); // Ukuran logo sedikit diperkecil agar proporsional
            
            // Trik: Buat background putih bulat/kotak di belakang logo
            const whiteCircle = Buffer.from(
                `<svg><circle cx="${logoSize/2}" cy="${logoSize/2}" r="${logoSize/2}" fill="white"/></svg>`
            );

            const resizedLogo = await sharp(logoPath)
                .resize(logoSize - 10, logoSize - 10) // Logo lebih kecil dari background putihnya
                .toBuffer();

            // Gabungkan: Background Putih + Logo MIJ
            const logoWithBg = await sharp({
                create: {
                    width: logoSize,
                    height: logoSize,
                    channels: 4,
                    background: { r: 255, g: 255, b: 255, alpha: 1 } // Background Putih Solid
                }
            })
            .composite([{ input: resizedLogo, gravity: 'center' }])
            .png()
            .toBuffer();

            finalQrBuffer = await sharp(baseQrBuffer)
                .composite([{ input: logoWithBg, gravity: 'center' }])
                .png()
                .toBuffer();
        }

        // 4. PROSES PDF
        const existingPdfBytes = fs.readFileSync(inputPath);
        const pdfDoc = await PDFDocument.load(existingPdfBytes);
        const qrImage = await pdfDoc.embedPng(finalQrBuffer);
        const font = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
        const pages = pdfDoc.getPages();

        // 1. Tentukan teks dan ukurannya
        const validationText = 'Validasi Digital Resmi';
        const fontSize = 8;
        // 2. Hitung lebar teks secara dinamis
        const textWidth = font.widthOfTextAtSize(validationText, fontSize);

        pages.forEach((page, index) => {
            if (pageMap[index + 1]) {
                const pos = pageMap[index + 1];
                const { width, height } = page.getSize();
                const pdfX = (width * (pos.x / 100));
                const pdfY = height - (height * (pos.y / 100)) - qrSizeOnPdf;
                
                // Gambar QR Code
                page.drawImage(qrImage, { x: pdfX, y: pdfY, width: qrSizeOnPdf, height: qrSizeOnPdf });
                
                // 3. Rumus Rahasia: Geser X ke tengah QR lalu kurangi setengah dari lebar teks
                const textX = pdfX + (qrSizeOnPdf / 2) - (textWidth / 2);
                
                // Gambar Teks yang sudah di-center
                page.drawText(validationText, { x: textX, y: pdfY - 12, size: fontSize, font, color: rgb(0, 0.4, 0) });
            }
        });

        const pdfBytes = await pdfDoc.save();
        fs.writeFileSync(outputPath, pdfBytes);

        // 5. UPLOAD KE FIREBASE (URL-nya akan otomatis cocok dengan preGeneratedUrl)
        await bucket.upload(outputPath, { destination, metadata: { contentType: 'application/pdf' } });

        // 6. SIMPAN DATA KE DATABASE
        await db.collection('teaching_resources').add({
            teacher_id: uid, 
            teacher_name: res.locals.profile.nama_lengkap,
            unit_id: res.locals.profile.unit_id,
            title, type, grade, file_url: preGeneratedUrl, uploaded_at: new Date()
        });

        if(fs.existsSync(inputPath)) fs.unlinkSync(inputPath);
        if(fs.existsSync(outputPath)) fs.unlinkSync(outputPath);

        res.redirect('/upload-resource');

    } catch (e) {
        console.error(e);
        if(fs.existsSync(inputPath)) fs.unlinkSync(inputPath);
        res.send(`Gagal Upload: ${e.message}`);
    }
});

app.post('/upload-resource/delete', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.status(401).send('Unauthorized');
    try {
        const { doc_id, file_path } = req.body; // doc_id dari Firestore, file_path dari Storage
        
        // 1. Hapus file di Firebase Storage
        if (file_path) {
            const file = bucket.file(file_path);
            await file.delete().catch(e => console.log("File storage mungkin sudah tidak ada"));
        }

        // 2. Hapus data di Firestore
        await db.collection('teaching_resources').doc(doc_id).delete();

        res.redirect('/upload-resource?msg=deleted');
    } catch (e) {
        res.send("Gagal menghapus: " + e.message);
    }
});

// ==========================================
// 10. DOWNLOAD DATA LENGKAP
// ==========================================
app.get('/download/recap', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const { type, start, end, scope, filter_kelas } = req.query; 
        const userRole = res.locals.profile.role;
        const userUnit = res.locals.profile.unit_id;
        const uid = res.locals.user.uid;

        const workbook = new ExcelJS.Workbook();
        const sheet = workbook.addWorksheet('Export Data');

        const buildQuery = (colName, dateField) => {
            let q = db.collection(colName).where(dateField, '>=', start).where(dateField, '<=', end);
            
            if (scope === 'me') {
                q = q.where('teacher_id', '==', uid);
            } else if (scope === 'unit' && ['SUPER_ADMIN', 'KAMAD', 'TU', 'YAYASAN'].includes(userRole)) {
                q = q.where('unit_id', '==', userUnit);
            } 
            
            if (filter_kelas && filter_kelas !== 'SEMUA') {
                const cleanKelas = filter_kelas.split(' (')[0].trim();
                const fieldKelas = (colName === 'attendance_records') ? 'class' : 'class_name';
                q = q.where(fieldKelas, '==', cleanKelas);
            }
            return q;
        };

        if (type === 'jurnal') {
            sheet.columns = [
                { header: 'Tanggal', key: 'date', width: 15 }, { header: 'Guru', key: 'guru', width: 25 },
                { header: 'Jam', key: 'hours', width: 10 }, { header: 'Kelas', key: 'class', width: 10 },
                { header: 'Mapel', key: 'subject', width: 20 }, { header: 'Materi', key: 'topic', width: 30 },
                { header: 'Lampiran', key: 'url', width: 40 }
            ];
            const snap = await buildQuery('teaching_journals', 'date').orderBy('date').get();
            snap.forEach(d => {
                const data = d.data();
                sheet.addRow({
                    date: data.date, guru: data.teacher_name, hours: data.hours, class: data.class_name,
                    subject: data.subject, topic: data.topic, url: data.attachment_url || '-'
                });
            });
        } 
        else if (type === 'absensi') {
            sheet.columns = [
                { header: 'Tanggal', key: 'date', width: 15 }, { header: 'Kelas', key: 'class', width: 10 },
                { header: 'NIS', key: 'nis', width: 15 }, { header: 'Nama', key: 'name', width: 30 },
                { header: 'Status', key: 'status', width: 10 }
            ];
            const snap = await buildQuery('attendance_records', 'date').orderBy('date').get();
            snap.forEach(doc => {
                const data = doc.data();
                const arrSiswa = data.students || []; 
                arrSiswa.forEach(s => {
                    sheet.addRow({
                        date: data.date, class: data.class, nis: s.nis,
                        name: s.name, status: s.status
                    });
                });
            });
        }
        else if (type === 'nilai') {
            sheet.columns = [
                { header: 'Tanggal', key: 'date', width: 15 }, { header: 'Pertemuan', key: 'meet', width: 10 },
                { header: 'Kelas', key: 'class', width: 10 }, { header: 'Mapel', key: 'subject', width: 20 },
                { header: 'Jenis', key: 'type', width: 15 }, { header: 'Materi', key: 'topic', width: 25 },
                { header: 'NIS', key: 'nis', width: 15 }, { header: 'Nama', key: 'name', width: 30 },
                { header: 'Pengetahuan', key: 'know', width: 15 }, { header: 'Keterampilan', key: 'skill', width: 15 },
                { header: 'Sikap', key: 'att', width: 10 }, { header: 'Catatan', key: 'note', width: 25 }
            ];
            const snap = await buildQuery('student_scores', 'date_score').orderBy('date_score').get();
            snap.forEach(doc => {
                const data = doc.data();
                const arrScores = data.scores || []; 
                arrScores.forEach(s => {
                    sheet.addRow({
                        date: data.date_score, meet: data.meeting, class: data.class_name,
                        subject: data.subject, type: data.type, topic: data.topic,
                        nis: s.nis, name: s.name,
                        know: s.knowledge, skill: s.skill,
                        att: s.attitude, note: s.note
                    });
                });
            });
        }

        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', `attachment; filename=Laporan_${type}_${start}_${end}.xlsx`);
        await workbook.xlsx.write(res);
        res.end();

    } catch (e) { res.send(e.message); }
});

// FITUR GANTI FOTO
app.post('/profile/upload-photo', upload.single('photo'), async (req, res) => {
    if (!res.locals.user || !req.file) return res.redirect('/dashboard');
    try {
        const file = req.file;
        const fileName = `profiles/${res.locals.user.uid}_${Date.now()}.jpg`;
        const bucketFile = bucket.file(fileName);
        await bucketFile.save(fs.readFileSync(file.path), { metadata: { contentType: file.mimetype } });
        const [url] = await bucketFile.getSignedUrl({ action: 'read', expires: '01-01-2030' });
        await db.collection('users').doc(res.locals.user.uid).update({ photo_url: url });
        delete memCache.profiles[res.locals.user.uid]; // CLEAR CACHE
        if(fs.existsSync(file.path)) fs.unlinkSync(file.path);
        res.redirect('/dashboard');
    } catch (e) { res.redirect('/dashboard'); }
});

// ==========================================
// 11. LIVE CLASS TRACKER (PUSAT KENDALI KAMAD)
// ==========================================

// A. API untuk mendapatkan kelas mana saja yang sedang dipakai
app.get('/api/live-classes', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.status(401).json([]);
    try {
        const userUnit = (res.locals.profile.unit_id || '').trim().toUpperCase();
        let query = db.collection('live_classes');
        
        // Filter unit (kecuali super admin melihat semua)
        if (!['SUPER_ADMIN', 'YAYASAN'].includes(res.locals.profile.role)) {
            query = query.where('unit_id', '==', userUnit);
        }
        
        const snap = await query.get();
        let activeClasses = [];
        snap.forEach(doc => activeClasses.push({ id: doc.id, ...doc.data() }));
        res.json(activeClasses);
    } catch (e) { res.status(500).json({ error: e.message }); }
});

// B. Tombol "MULAI MENGAJAR"
app.post('/live-class/start', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const { class_id, subject_name } = req.body; // class_id contoh: 10A_MA
        const uid = res.locals.user.uid;
        const profile = res.locals.profile;

        // 1. Cek apakah kelas ini sedang dipakai guru lain?
        const classRef = db.collection('live_classes').doc(class_id);
        const doc = await classRef.get();

        if (doc.exists && doc.data().status === 'TERISI') {
            // Jika guru yang sama klik mulai lagi, biarkan saja (mungkin refresh halaman)
            if (doc.data().teacher_uid !== uid) {
                return res.send(`<script>alert("⛔ Gagal! ${doc.data().teacher_name} sedang mengajar ${doc.data().subject} di kelas ini sejak ${new Date(doc.data().start_time.toDate()).toLocaleTimeString('id-ID')}. Minta beliau klik Selesai dulu!"); window.location.href="/dashboard";</script>`);
            }
        }

        // 2. Jika Kosong (atau dirinya sendiri), set jadi TERISI
        await classRef.set({
            status: 'TERISI',
            class_id: class_id,
            subject: subject_name,
            teacher_uid: uid,
            teacher_name: profile.nama_lengkap,
            unit_id: profile.unit_id,
            start_time: new Date()
        });

        res.redirect('/dashboard?msg=live_started');
    } catch (e) { res.send(e.message); }
});

// C. Tombol "SELESAI MENGAJAR" (Manual Force Stop)
app.post('/live-class/stop', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const { class_id } = req.body;
        // Hapus dokumen agar kelas kembali KOSONG
        await db.collection('live_classes').doc(class_id).delete();
        res.redirect('/dashboard?msg=live_stopped');
    } catch (e) { res.send(e.message); }
});

// ==========================================
// 12. JADWAL & PENILAIAN SUPERVISI FISIK KAMAD
// ==========================================

// A. API untuk Papan Pengumuman Guru & Kamad (Multi-Mode Anti-Crash & Full History)
app.get('/api/supervision-schedule', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.status(401).json([]);
    try {
        const dateWIB = new Date(new Date().toLocaleString("en-US", {timeZone: "Asia/Jakarta"}));
        const todayStr = `${dateWIB.getFullYear()}-${String(dateWIB.getMonth() + 1).padStart(2, '0')}-${String(dateWIB.getDate()).padStart(2, '0')}`;
        
        const userUnit = (res.locals.profile.unit_id || '').trim().toUpperCase();
        const mode = req.query.mode;

        let query = db.collection('supervision_schedules');
        if (!['SUPER_ADMIN', 'YAYASAN'].includes(res.locals.profile.role)) {
            query = query.where('unit_id', '==', userUnit);
        }

        const snap = await query.get();
        let schedules = [];
        
        snap.forEach(doc => {
            const d = doc.data();
            
            let docDate = d.date;
            if (typeof docDate === 'object' && docDate._seconds) {
                const dt = new Date(docDate._seconds * 1000);
                docDate = `${dt.getFullYear()}-${String(dt.getMonth()+1).padStart(2,'0')}-${String(dt.getDate()).padStart(2,'0')}`;
            }
            docDate = String(docDate || ''); 
            d.date = docDate; 
            
            if (mode === 'all') {
                // TAMPILAN KAMAD: Masukkan SEMUA data (Masa Lalu, Hari Ini, Masa Depan)
                schedules.push({ id: doc.id, ...d });
            } else {
                // TAMPILAN GURU: Tampilkan jadwal Hari Ini ATAU yang sedang 'BERLANGSUNG' (Bypass)
                if (docDate === todayStr || d.status === 'BERLANGSUNG') {
                    schedules.push({ id: doc.id, ...d });
                }
            }
        });
        
        schedules.sort((a, b) => {
            const dateA = String(a.date || '');
            const dateB = String(b.date || '');
            if (dateA !== dateB) return dateB.localeCompare(dateA); // Urutkan tanggal terbaru di atas
            return String(a.time_start || '').localeCompare(String(b.time_start || ''));
        });
        
        res.json(schedules);
    } catch (e) { res.status(500).json({ error: e.message }); }
});

// B. Route untuk KAMAD Membuat Jadwal Baru
app.post('/supervisi/schedule/add', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const { date, teacher_uid, class_id, subject, time_start, time_end } = req.body;
        
        // Validasi ekstra: Jika UID ternyata kosong, cegah aplikasi error!
        if (!teacher_uid || teacher_uid.trim() === '') {
            return res.send(`<script>alert('Gagal: Silakan pilih Guru dari daftar!'); window.history.back();</script>`);
        }

        const userDoc = await db.collection('users').doc(teacher_uid).get();
        const teacher_name = userDoc.exists ? userDoc.data().nama_lengkap : 'Guru';

        await db.collection('supervision_schedules').add({
            unit_id: res.locals.profile.unit_id,
            created_by: res.locals.user.uid,
            date, teacher_uid, teacher_name, class_id, subject, time_start, time_end,
            status: 'MENUNGGU',
            created_at: new Date()
        });
        
        res.redirect('/supervisi?msg=schedule_added');
    } catch (e) { 
        // Mengubah format alert agar tahan terhadap pesan error yang mengandung tanda kutip
        res.send(`<script>alert('Gagal menyimpan jadwal: ` + e.message.replace(/'/g, "") + `'); window.location.href='/supervisi';</script>`); 
    }
});

// C. Route untuk Mengubah Status & Menyimpan Nilai Supervisi KBM (10 Indikator Rinci)
app.post('/supervisi/evaluate', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const { 
            schedule_id, status, notes,
            rpp, media, // Persiapan
            mastery, diff, manage, // Pelaksanaan
            hots, active, collab, // Keterlibatan
            feedback, reflect // Penutup
        } = req.body;
        
        let updateData = { status: status, updated_at: new Date() };

        // Jika statusnya SELESAI, berarti form nilai ikut dikirim
        if (status === 'SELESAI') {
            updateData.scores = {
                persiapan: { rpp: parseInt(rpp)||0, media: parseInt(media)||0 },
                pelaksanaan: { mastery: parseInt(mastery)||0, diff: parseInt(diff)||0, manage: parseInt(manage)||0 },
                keterlibatan: { hots: parseInt(hots)||0, active: parseInt(active)||0, collab: parseInt(collab)||0 },
                penutup: { feedback: parseInt(feedback)||0, reflect: parseInt(reflect)||0 }
            };
            
            // Hitung Total Skor (Maksimal 40)
            updateData.total_score = (parseInt(rpp)||0) + (parseInt(media)||0) + (parseInt(mastery)||0) + 
                                     (parseInt(diff)||0) + (parseInt(manage)||0) + (parseInt(hots)||0) + 
                                     (parseInt(active)||0) + (parseInt(collab)||0) + (parseInt(feedback)||0) + (parseInt(reflect)||0);
            
            updateData.catatan_kamad = notes || '-';
        }

        await db.collection('supervision_schedules').doc(schedule_id).update(updateData);
        res.redirect('/supervisi?msg=eval_updated');
    } catch(e) { res.send(e.message); }
});

// ==========================================
// 13. DOWNLOAD REKAP LAPORAN (KUSTOM & DETAIL 10 ASPEK)
// ==========================================
app.post('/supervisi/download-rekap', checkAuth, async (req, res) => {
    if (!res.locals.user) return res.redirect('/login');
    try {
        const { start_date, end_date, reports } = req.body; 
        const userUnit = (res.locals.profile.unit_id || '').trim().toUpperCase();
        const isSuper = ['SUPER_ADMIN', 'YAYASAN'].includes(res.locals.profile.role);

        // Pastikan 'reports' menjadi array (walau cuma centang 1)
        const reportTypes = Array.isArray(reports) ? reports : (reports ? [reports] : []);

        if (reportTypes.length === 0) {
            return res.send(`<script>alert("Pilih minimal 1 jenis laporan!"); window.history.back();</script>`);
        }

        const workbook = new excel.Workbook();
        workbook.creator = 'SIM Istiqlal';

        // --- KONDISI 1: JURNAL MENGAJAR ---
        if (reportTypes.includes('jurnal')) {
            let queryJurnal = db.collection('teaching_journals');
            if (!isSuper) queryJurnal = queryJurnal.where('unit_id', '==', userUnit);
            const snapJurnal = await queryJurnal.get();
            
            let listJurnal = [];
            snapJurnal.forEach(doc => {
                const d = doc.data();
                if (d.date >= start_date && d.date <= end_date) listJurnal.push(d);
            });

            const sheetJurnal = workbook.addWorksheet('Jurnal Mengajar');
            sheetJurnal.columns = [
                { header: 'Tanggal', key: 'date', width: 15 },
                { header: 'Unit', key: 'unit_id', width: 10 },
                { header: 'Nama Guru', key: 'teacher_name', width: 30 },
                { header: 'Kelas', key: 'class_name', width: 15 },
                { header: 'Mata Pelajaran', key: 'subject', width: 25 },
                { header: 'Jam Ke', key: 'hours', width: 15 },
                { header: 'Topik / Materi', key: 'topic', width: 40 },
                { header: 'Catatan Jurnal', key: 'notes', width: 40 }
            ];
            sheetJurnal.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
            sheetJurnal.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0D6EFD' } };
            sheetJurnal.addRows(listJurnal);
        }

        // --- KONDISI 2: HASIL SUPERVISI (FULL 10 ASPEK) ---
        if (reportTypes.includes('supervisi')) {
            let querySuper = db.collection('supervision_schedules');
            if (!isSuper) querySuper = querySuper.where('unit_id', '==', userUnit);
            const snapSuper = await querySuper.get();
            
            let listSuper = [];
            snapSuper.forEach(doc => {
                const d = doc.data();
                if (d.date >= start_date && d.date <= end_date && d.status === 'SELESAI') {
                    const sc = d.scores || { persiapan:{}, pelaksanaan:{}, keterlibatan:{}, penutup:{} };
                    listSuper.push({
                        ...d,
                        class_clean: d.class_id ? d.class_id.split('_')[0] : '-',
                        score_rpp: sc.persiapan?.rpp || '-',
                        score_media: sc.persiapan?.media || '-',
                        score_mastery: sc.pelaksanaan?.mastery || '-',
                        score_diff: sc.pelaksanaan?.diff || '-',
                        score_manage: sc.pelaksanaan?.manage || '-',
                        score_hots: sc.keterlibatan?.hots || '-',
                        score_active: sc.keterlibatan?.active || '-',
                        score_collab: sc.keterlibatan?.collab || '-',
                        score_feedback: sc.penutup?.feedback || '-',
                        score_reflect: sc.penutup?.reflect || '-'
                    });
                }
            });

            const sheetSupervisi = workbook.addWorksheet('Hasil Supervisi');
            sheetSupervisi.columns = [
                { header: 'Tanggal', key: 'date', width: 15 },
                { header: 'Nama Guru', key: 'teacher_name', width: 25 },
                { header: 'Kelas', key: 'class_clean', width: 8 },
                { header: 'Mapel', key: 'subject', width: 20 },
                // --- 10 KOLOM ASPEK ---
                { header: 'RPP/Modul (1-4)', key: 'score_rpp', width: 15 },
                { header: 'Media & IT (1-4)', key: 'score_media', width: 15 },
                { header: 'Materi (1-4)', key: 'score_mastery', width: 12 },
                { header: 'Diferensiasi (1-4)', key: 'score_diff', width: 18 },
                { header: 'Manajemen (1-4)', key: 'score_manage', width: 18 },
                { header: 'HOTS (1-4)', key: 'score_hots', width: 12 },
                { header: 'Keaktifan (1-4)', key: 'score_active', width: 15 },
                { header: 'Kolaborasi (1-4)', key: 'score_collab', width: 15 },
                { header: 'Feedback (1-4)', key: 'score_feedback', width: 15 },
                { header: 'Refleksi (1-4)', key: 'score_reflect', width: 15 },
                // -----------------------
                { header: 'Total Skor', key: 'total_score', width: 12 },
                { header: 'Catatan KAMAD', key: 'catatan_kamad', width: 45 }
            ];
            
            sheetSupervisi.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
            sheetSupervisi.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF198754' } };
            
            // Tengahkan angka skor
            for (let col = 5; col <= 15; col++) {
                sheetSupervisi.getColumn(col).alignment = { horizontal: 'center' };
            }
            sheetSupervisi.getColumn(15).font = { bold: true };

            sheetSupervisi.addRows(listSuper);
        }

        // --- KONDISI 3: ABSENSI SISWA ---
        if (reportTypes.includes('absensi')) {
            const sheetAbsen = workbook.addWorksheet('Rekap Absensi');
            sheetAbsen.addRow(['Rekap Absensi Siswa dalam tahap penyusunan format...']);
        }

        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', `attachment; filename="Laporan_Madrasah_${start_date}_sd_${end_date}.xlsx"`);

        await workbook.xlsx.write(res);
        res.end();

    } catch (e) {
        res.send(`<script>alert("Gagal mengunduh Excel: ${e.message}"); window.history.back();</script>`);
    }
});

// ==========================================
// RUTE VALIDASI DIGITAL (PUBLIC & DIGITAL STAMP)
// ==========================================
app.get('/verify/:uid', async (req, res) => {
    try {
        const uid = req.params.uid;
        // Tangkap informasi dokumen dari URL (jika ini adalah QR Stamp Dokumen)
        const docTitle = req.query.doc_title; 
        const docUrl = req.query.doc_url;
        const docDate = req.query.doc_date;

        const userDoc = await db.collection('users').doc(uid).get();

        if (!userDoc.exists) {
            return res.render('pages/verify', { 
                status: 'invalid', 
                message: 'Identitas tidak ditemukan atau QR Code tidak valid.' 
            });
        }

        const userData = userDoc.data();
        
        // Siapkan paket data dokumen (jika parameternya dikirim)
        let documentData = null;
        if (docTitle && docUrl) {
            documentData = {
                title: docTitle,
                url: docUrl,
                date: docDate || new Date().toISOString().split('T')[0]
            };
        }

        // Render halaman validasi
        res.render('pages/verify', { 
            status: 'valid', 
            user: userData,
            document: documentData, // Kirim data dokumen ke EJS
            scanTime: new Date().toLocaleString('id-ID', { timeZone: 'Asia/Jakarta' })
        });

    } catch (error) {
        console.error('Error saat verifikasi QR:', error);
        res.status(500).send('Terjadi kesalahan pada server validasi.');
    }
});

// Start Server
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => { console.log(`🚀 SIM ISTIQLAL V2.0 READY ON PORT ${PORT}`); });