// src/controllers/authController.js
const { auth } = require('../../config/db');
const QRCode = require('qrcode'); // Tambahkan baris ini

const loginPage = (req, res) => {
    console.log("👉 Akses ke Halaman Login berhasil masuk!");
    const sessionCookie = req.cookies.session || '';
    if (sessionCookie) {
        res.redirect('/dashboard');
    } else {
        // HAPUS DULU: { layout: 'layouts/main-layout' }
        // Ganti jadi:
        res.render('pages/login', { 
            title: 'Login - SIM Madrasah Istiqlal',
            layout: false // Matikan layout dulu
        });
    }
};

const dashboardPage = async (req, res) => {
    const sessionCookie = req.cookies.session;
    try {
        // 1. Verifikasi Session
        const decodedClaims = await auth.verifySessionCookie(sessionCookie, true);

        // 2. Ambil Data Profil dari Firestore
        const userDoc = await db.collection('users').doc(decodedClaims.uid).get();

        if (!userDoc.exists) {
            return res.redirect('/logout');
        }
        const userData = userDoc.data();

        // 3. GENERATE QR CODE (Bagian Baru)
        // Isi QR Code: String rahasia untuk validasi dokumen
        const qrString = `VALIDASI-DIGITAL:${userData.nip}-${userData.unit_id}-${decodedClaims.uid}`;

        // Ubah text jadi Gambar (Data URL)
        const qrImage = await QRCode.toDataURL(qrString);

        // 4. Kirim ke Dashboard
        res.render('pages/dashboard', { 
            title: 'Dashboard',
            user: decodedClaims,
            profile: userData,
            qrCodeUrl: qrImage, // Kita kirim gambarnya ke sini
            layout: false
        });

    } catch (error) {
        console.error(error);
        res.redirect('/login');
    }
};

const createSession = async (req, res) => {
    // Menerima ID Token dari Frontend dan menukarnya dengan Session Cookie
    const idToken = req.body.idToken.toString();
    const expiresIn = 60 * 60 * 24 * 5 * 1000; // 5 Hari

    try {
        const sessionCookie = await auth.createSessionCookie(idToken, { expiresIn });
        const options = { maxAge: expiresIn, httpOnly: true, secure: false }; // Set secure: true jika sudah https
        res.cookie('session', sessionCookie, options);
        res.end(JSON.stringify({ status: 'success' }));
    } catch (error) {
        res.status(401).send('UNAUTHORIZED REQUEST!');
    }
};

const logout = (req, res) => {
    res.clearCookie('session');
    res.redirect('/login');
};

module.exports = { loginPage, dashboardPage, createSession, logout };