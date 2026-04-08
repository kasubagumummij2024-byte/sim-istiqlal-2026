const admin = require('firebase-admin');

// 1. Trik Membaca Kunci Rahasia (Lokal vs Railway)
let serviceAccount;

if (process.env.FIREBASE_KEY) {
    // Jika di Railway, ambil kunci dari Environment Variable
    serviceAccount = JSON.parse(process.env.FIREBASE_KEY);
} else {
    // Jika di laptop lokal, ambil dari file fisik
    serviceAccount = require('./firebaseKey.json');
}

// 2. Inisialisasi Firebase
if (!admin.apps.length) {
    admin.initializeApp({
        credential: admin.credential.cert(serviceAccount),
        storageBucket: "mij-eoffice-system.firebasestorage.app" 
    });
}

// 3. Export Database & Storage
const db = admin.firestore();
const bucket = admin.storage().bucket();

module.exports = { admin, db, bucket };