// scripts/importData.js
const ExcelJS = require('exceljs');
const { db, auth } = require('../config/db'); // Panggil koneksi tadi
const path = require('path');

// Ganti nama file sesuai file Excel yang nanti kamu terima
const FILE_PATH = path.join(__dirname, '../data_master_istiqlal.xlsx');

async function importUsers() {
    const workbook = new ExcelJS.Workbook();
    try {
        await workbook.xlsx.readFile(FILE_PATH);
        const sheet = workbook.getWorksheet('USERS_GURU_STAF');
        
        if (!sheet) {
            console.error("❌ Sheet 'USERS_GURU_STAF' tidak ditemukan!");
            return;
        }

        console.log("🚀 Memulai Import Data Guru & Staf...");

        // Mulai baca dari baris ke-2 (Baris 1 adalah Header)
        sheet.eachRow(async (row, rowNumber) => {
            if (rowNumber === 1) return; // Skip Header

            // Mapping Kolom Excel (Sesuaikan urutan kolom di Template Excel)
            const nip = row.getCell(1).text ? row.getCell(1).text.toString() : null;
            const nama = row.getCell(2).text;
            const email = row.getCell(3).text;
            const no_wa = row.getCell(4).text;
            const role = row.getCell(5).text; // GURU, KAMAD, TU, dll
            const unit_id = row.getCell(6).text; // MTS, MA, dll
            const jabatan = row.getCell(7).text;

            if (!email || !nip) return; // Skip jika data kosong

            try {
                // 1. Cek apakah user sudah ada di Auth?
                let userRecord;
                try {
                    userRecord = await auth.getUserByEmail(email);
                    console.log(`⚠️ User ${email} sudah ada, update data Firestore...`);
                } catch (e) {
                    // Jika belum ada, buat User Baru di Firebase Authentication
                    userRecord = await auth.createUser({
                        email: email,
                        password: 'madrasah123', // Password Default
                        displayName: nama,
                        emailVerified: true
                    });
                    console.log(`✅ Akun dibuat: ${email}`);
                }

                // 2. Simpan Detail Profil ke Firestore (Database)
                // Kita gunakan UID dari Auth sebagai ID dokumen agar sinkron
                await db.collection('users').doc(userRecord.uid).set({
                    nip: nip,
                    nama_lengkap: nama,
                    email: email,
                    no_wa: no_wa,
                    role: role,
                    unit_id: unit_id,
                    jabatan_tambahan: jabatan,
                    created_at: new Date(),
                    is_active: true,
                    // Placeholder untuk Tanda Tangan QR (Nanti di-generate sistem)
                    qr_signature_code: `SIGN-${nip}-${unit_id}` 
                }, { merge: true }); // merge: true agar data lama tidak tertimpa total jika update

            } catch (error) {
                console.error(`❌ Gagal import ${nama}:`, error.message);
            }
        });

    } catch (error) {
        console.error("Error membaca file Excel:", error);
    }
}

// Jalankan Fungsi
importUsers();