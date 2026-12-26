const { sql, poolPromise } = require("../config/db");
const XLSX = require("xlsx");

exports.getAttendanceReport = async (req, res) => {
  try {
    const { fromDate, toDate, search, qrStatus, attendanceStatus, state } =
      req.query;

    const pool = await poolPromise;

    const result = await pool
      .request()
      .input("FromDate", sql.Date, fromDate || null)
      .input("ToDate", sql.Date, toDate || null)
      .input("Search", sql.NVarChar(100), search ? search.trim() : null)
      .input("QRStatus", sql.NVarChar(30), qrStatus || null)
      .input("AttendanceStatus", sql.NVarChar(30), attendanceStatus || null)
      .input("State", sql.NVarChar(100), state || null).query(`
        WITH AttendanceData AS (
          SELECT
            a.id AS attendanceID,
            ROW_NUMBER() OVER (
  PARTITION BY
    a.mobile,
    a.PunchInQRMasterID,
    a.punch_in_date
  ORDER BY a.punch_in_time, a.id
) AS roundNumber,

            e.name AS employeeName,
            a.mobile AS mobile,
            CONVERT(VARCHAR(10), a.punch_in_date, 23) AS punchInDate,
CONVERT(VARCHAR(8), a.punch_in_time, 108) AS punchInTime,

CONVERT(VARCHAR(10), a.punch_out_date, 23) AS punchOutDate,
CONVERT(VARCHAR(8), a.punch_out_time, 108) AS punchOutTime,

            a.latitude1 AS punchInLatitude,
            a.longitude1 AS punchInLongitude,
            a.Accuracy1 AS punchInAccuracy,

            a.latitude2 AS punchOutLatitude,
            a.longitude2 AS punchOutLongitude,
            a.Accuracy2 AS punchOutAccuracy,

            a.PunchInQRMasterID AS punchInQRMasterID,
            a.PunchOutQRMasterID AS punchOutQRMasterID,

            pinQR.QRValue AS punchInQRValue,
            pinQR.LocationName AS punchInSite,
            um.Solid AS solId,
            um.StateName AS state,
um.CityName AS city,
            um.UnitName AS unitName,
um.UnitCode AS unitCode,

            poutQR.QRValue AS punchOutQRValue,
            poutQR.LocationName AS punchOutSite,

            a.SelfiePath AS selfiePath,

            CASE
              WHEN NULLIF(
                LTRIM(RTRIM(a.QRVerificationStatus)), ''
              ) IS NOT NULL
                THEN LTRIM(RTRIM(a.QRVerificationStatus))

              WHEN a.PunchInQRMasterID IS NOT NULL
                THEN 'Verified'

              ELSE 'Not Verified'
            END AS qrVerificationStatus,

            CASE
              WHEN a.PunchOutQRMasterID IS NOT NULL
                THEN 'Punched Out'
              ELSE 'Punched In'
            END AS attendanceStatus

          FROM dbo.thirdPartyEmployeeAttendance a

          LEFT JOIN dbo.thirdPartyEmployees e
            ON e.mobile = a.mobile

          LEFT JOIN dbo.QRgenerateMaster_Master pinQR
            ON pinQR.ID = a.PunchInQRMasterID

            LEFT JOIN dbo.UnitMaster um
    ON um.UnitCode = pinQR.UnitCode

          LEFT JOIN dbo.QRgenerateMaster_Master poutQR
            ON poutQR.ID = a.PunchOutQRMasterID
        )

       SELECT
  *,
  CASE roundNumber
    WHEN 1 THEN '1st'
    WHEN 2 THEN '2nd'
    WHEN 3 THEN '3rd'
    ELSE CAST(roundNumber AS VARCHAR(10)) + 'th'
  END AS roundVisit
FROM AttendanceData
WHERE
          (@FromDate IS NULL
            OR CAST(punchInDate AS DATE) >= @FromDate)

          AND (@ToDate IS NULL
            OR CAST(punchInDate AS DATE) <= @ToDate)

          AND (
            @Search IS NULL
            OR employeeName LIKE '%' + @Search + '%'
            OR mobile LIKE '%' + @Search + '%'
          )

          AND (
            @QRStatus IS NULL
            OR qrVerificationStatus = @QRStatus
          )

          AND (
            @AttendanceStatus IS NULL
            OR attendanceStatus = @AttendanceStatus
          )

          AND (
  @State IS NULL
  OR state = @State
)

        ORDER BY punchInDate DESC, punchInTime DESC;
      `);
    const statesResult = await pool.request().query(`
  SELECT DISTINCT
    LTRIM(RTRIM(StateName)) AS state
  FROM dbo.UnitMaster
  WHERE NULLIF(LTRIM(RTRIM(StateName)), '') IS NOT NULL
  ORDER BY state;
`);

    return res.status(200).json({
      success: true,
      message: "Attendance report fetched successfully.",
      totalRecords: result.recordset.length,
      data: result.recordset,
      states: statesResult.recordset.map((row) => row.state),
    });
  } catch (error) {
    console.error("Attendance report error:", error);

    return res.status(500).json({
      success: false,
      message: "Failed to fetch attendance report.",
      error: error.message,
    });
  }
};

exports.bulkUploadThirdPartyEmployees = async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({
        success: false,
        message: "Please upload an Excel file.",
      });
    }

    const workbook = XLSX.read(req.file.buffer, {
      type: "buffer",
    });

    const sheetName = workbook.SheetNames[0];

    if (!sheetName) {
      return res.status(400).json({
        success: false,
        message: "Excel sheet is empty.",
      });
    }

    const worksheet = workbook.Sheets[sheetName];

    const rows = XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      defval: "",
      raw: false,
    });

    if (!rows.length) {
      return res.status(400).json({
        success: false,
        message: "Excel file has no headers.",
      });
    }

    const normalizeHeader = (value) =>
      String(value || "")
        .trim()
        .replace(/\s+/g, " ")
        .toUpperCase();

    const headers = rows[0].map(normalizeHeader);

    const requiredHeaders = [
      "STATE",
      "UNIT",
      "NIGHT ROUNDER NAME",
      "CONTACT NO.",
    ];

    const missingHeaders = requiredHeaders.filter(
      (header) => !headers.includes(header),
    );

    if (missingHeaders.length > 0) {
      return res.status(400).json({
        success: false,
        message: "Invalid Excel headers.",
        missingHeaders,
        expectedHeaders: requiredHeaders,
      });
    }

    const nameIndex = headers.indexOf("NIGHT ROUNDER NAME");
    const mobileIndex = headers.indexOf("CONTACT NO.");

    const pool = await poolPromise;

    let insertedCount = 0;
    let duplicateCount = 0;
    let failedCount = 0;

    const duplicateRecords = [];
    const failedRecords = [];

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];

      if (row.every((value) => String(value).trim() === "")) {
        continue;
      }

      const employeeName = String(row[nameIndex] ?? "").trim();

      const mobile = String(row[mobileIndex] ?? "").trim();

      try {
        const result = await pool
          .request()
          .input("EmployeeName", sql.NVarChar(255), employeeName)
          .input("Mobile", sql.NVarChar(50), mobile).query(`
            IF EXISTS (
              SELECT 1
              FROM dbo.thirdPartyEmployees
              WHERE mobile = @Mobile
            )
            BEGIN
              SELECT 'DUPLICATE' AS uploadStatus;
            END
            ELSE
            BEGIN
              INSERT INTO dbo.thirdPartyEmployees
              (
                name,
                mobile,
                IsMobileVerified
              )
              VALUES
              (
                @EmployeeName,
                @Mobile,
                1
              );

              SELECT 'INSERTED' AS uploadStatus;
            END
          `);

        const status = result.recordset[0].uploadStatus;

        if (status === "DUPLICATE") {
          duplicateCount++;

          duplicateRecords.push({
            row: i + 1,
            name: employeeName,
            mobile,
            message: "Mobile number already exists.",
          });
        } else {
          insertedCount++;
        }
      } catch (rowError) {
        failedCount++;

        failedRecords.push({
          row: i + 1,
          name: employeeName,
          mobile,
          message: rowError.message,
        });

        console.error(
          `Third-party employee upload error at row ${i + 1}:`,
          rowError,
        );
      }
    }

    return res.status(200).json({
      success: true,
      message: "Bulk upload processing completed.",
      summary: {
        inserted: insertedCount,
        duplicates: duplicateCount,
        failed: failedCount,
      },
      duplicateRecords,
      failedRecords,
    });
  } catch (error) {
    console.error("Bulk employee upload error:", error);

    return res.status(500).json({
      success: false,
      message: "Failed to process Excel upload.",
      error: error.message,
    });
  }
};
