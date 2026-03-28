const express = require('express');
const router = express.Router();
const contactController = require('../controllers/contactController');

// PROFESSIONALLY ROUTED CONTACT POST REQUEST (async errors forwarded so Express returns JSON)
router.post('/contact', (req, res, next) => {
    try {
        Promise.resolve(contactController.sendInquiry(req, res)).catch(next);
    } catch (err) {
        next(err);
    }
});

module.exports = router;
