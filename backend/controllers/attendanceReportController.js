const { sql, poolPromise } = require("../config/db");

exports.getAttendanceReport = async (req, res) => {
  try {
    const { fromDate, toDate, search, qrStatus, attendanceStatus } = req.query;

    const pool = await poolPromise;

    const result = await pool
      .request()
      .input("FromDate", sql.Date, fromDate || null)
      .input("ToDate", sql.Date, toDate || null)
      .input("Search", sql.NVarChar(100), search ? search.trim() : null)
      .input("QRStatus", sql.NVarChar(30), qrStatus || null)
      .input("AttendanceStatus", sql.NVarChar(30), attendanceStatus || null)
      .query(`
        WITH AttendanceData AS (
          SELECT
            a.id AS attendanceID,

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

        SELECT *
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

        ORDER BY punchInDate DESC, punchInTime DESC;
      `);

    return res.status(200).json({
      success: true,
      message: "Attendance report fetched successfully.",
      totalRecords: result.recordset.length,
      data: result.recordset,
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
