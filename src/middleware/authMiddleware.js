// src/middleware/authMiddleware.js
const { auth } = require('../../config/db');

const requireAuth = async (req, res, next) => {
    const sessionCookie = req.cookies.session || '';

    try {
        await auth.verifySessionCookie(sessionCookie, true);
        next(); // Silakan lanjut
    } catch (error) {
        res.redirect('/login'); // Tendang balik ke login
    }
};

module.exports = { requireAuth };