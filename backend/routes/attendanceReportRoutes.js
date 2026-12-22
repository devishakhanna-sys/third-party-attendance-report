const express = require("express");
const router = express.Router();
const multer = require("multer");

const {
  getAttendanceReport,
  bulkUploadThirdPartyEmployees,
} = require("../controllers/attendanceReportController");

const upload = multer({
  storage: multer.memoryStorage(),
});

router.get("/", getAttendanceReport);
router.post(
  "/bulk-upload",
  upload.single("file"),
  bulkUploadThirdPartyEmployees
);


module.exports = router;
