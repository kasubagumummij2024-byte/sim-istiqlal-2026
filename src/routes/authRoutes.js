// src/routes/authRoutes.js
const express = require('express');
const router = express.Router();
const { loginPage, dashboardPage, createSession, logout } = require('../controllers/authController');
const { requireAuth } = require('../middleware/authMiddleware'); // Kita buat middleware sebentar lagi

router.get('/login', loginPage);
router.get('/dashboard', requireAuth, dashboardPage); // Halaman ini DIKUNCI (perlu login)
router.post('/sessionLogin', createSession);
router.get('/logout', logout);

module.exports = router;