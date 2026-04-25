const express = require('express');
const router = express.Router();
const dataController = require('../controllers/dataController');

// GET /api/data - fetch all processed student data
router.get('/data', dataController.getAllData);

module.exports = router;
