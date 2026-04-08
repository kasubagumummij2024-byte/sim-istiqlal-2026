const admin = require("firebase-admin");

// Karena file db.js dan firebaseKey.json SAMA-SAMA di dalam folder 'config',
// maka path-nya cukup './firebaseKey.json'
const serviceAccount = require("./firebaseKey.json"); 

// Inisialisasi (Hanya jika belum ada)
if (!admin.apps.length) {
  admin.initializeApp({
    credential: admin.credential.cert(serviceAccount),
    storageBucket: "mij-eoffice-system.firebasestorage.app" // Pastikan bucket benar
  });
}

// Buat instance
const db = admin.firestore();
const bucket = admin.storage().bucket();

// Export agar bisa dipakai di app.js
module.exports = { admin, db, bucket };