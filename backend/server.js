const express = require("express");
const cors = require("cors");
require("dotenv").config();

const { poolPromise } = require("./config/db");
const attendanceReportRoutes = require("./routes/attendanceReportRoutes");

const app = express();

app.use(cors());
app.use(express.json());
app.use("/api/attendance-report", attendanceReportRoutes);

app.get("/", (req, res) => {
  res.json({
    success: true,
    message: "Third Party Attendance Report Backend is running!",
  });
});

const PORT = process.env.PORT || 5000;

const startServer = async () => {
  try {
    await poolPromise;

    app.listen(PORT, () => {
      console.log(`Attendance Report Backend running on port ${PORT}`);
    });
  } catch (error) {
    console.error("Server startup failed:", error.message);
    process.exit(1);
  }
};

startServer();
