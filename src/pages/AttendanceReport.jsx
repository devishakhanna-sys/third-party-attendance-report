
import { useEffect, useMemo, useState } from "react";
import axios from "axios";
import * as XLSX from "xlsx";
import "./AttendanceReport.css";

const API_URL =
  import.meta.env.VITE_API_URL || "http://localhost:5000/api";

const PAGE_SIZE_OPTIONS = [10, 25, 50, 100];


function formatDate(value) {
  if (!value) return "—";

  const dateString = String(value).slice(0, 10);

  const match = dateString.match(/^(\d{4})-(\d{2})-(\d{2})$/);

  if (match) {
    return `${match[3]}-${match[2]}-${match[1]}`;
  }

  return dateString;
}


function formatTime(value) {
  if (!value) return "—";

  const timeString = String(value);

  const match = timeString.match(/^(\d{1,2}):(\d{2}):(\d{2})/);

  if (!match) return timeString;

  let hours = Number(match[1]);

  const minutes = match[2];
  const seconds = match[3];

  const period = hours >= 12 ? "PM" : "AM";

  hours = hours % 12 || 12;

  return `${String(hours).padStart(2, "0")}:${minutes}:${seconds} ${period}`;
}

function AttendanceReport() {
  const [attendanceData, setAttendanceData] = useState([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState("");

  const [search, setSearch] = useState("");
  const [attendanceStatus, setAttendanceStatus] = useState("");
  const [qrStatus, setQrStatus] = useState("");

  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize, setPageSize] = useState(10);

  // Fetch attendance report from backend
  useEffect(() => {
    let isActive = true;

    const fetchAttendanceReport = async () => {
      try {
        setLoading(true);
        setError("");

        const response = await axios.get(
          `${API_URL}/attendance-report`,
          {
            params: {
              search: search.trim() || undefined,
              attendanceStatus: attendanceStatus || undefined,
              qrStatus: qrStatus || undefined,
            },
          }
        );

        if (!isActive) return;

        if (response.data.success) {
          setAttendanceData(response.data.data || []);
        } else {
          setAttendanceData([]);
          setError(
            response.data.message ||
              "Unable to fetch attendance records."
          );
        }
      } catch (err) {
        if (!isActive) return;

        console.error("Attendance report error:", err);

        setAttendanceData([]);
        setError(
          err.response?.data?.message ||
            "Unable to connect to the attendance report server."
        );
      } finally {
        if (isActive) {
          setLoading(false);
        }
      }
    };

    const timer = setTimeout(fetchAttendanceReport, 300);

    return () => {
      isActive = false;
      clearTimeout(timer);
    };
  }, [search, attendanceStatus, qrStatus]);

  // Reset pagination when filters change
  useEffect(() => {
    setCurrentPage(1);
  }, [search, attendanceStatus, qrStatus]);

  // Pagination calculations
  const totalRecords = attendanceData.length;

  const totalPages = Math.max(
    1,
    Math.ceil(totalRecords / pageSize)
  );

  const startIndex = (currentPage - 1) * pageSize;

  const endIndex = Math.min(
    startIndex + pageSize,
    totalRecords
  );

  // Records for the current page
  const currentRecords = useMemo(() => {
    return attendanceData.slice(startIndex, endIndex);
  }, [attendanceData, startIndex, endIndex]);

  // Keep current page within valid range
  useEffect(() => {
    if (currentPage > totalPages) {
      setCurrentPage(totalPages);
    }
  }, [currentPage, totalPages]);

  // Export all filtered records to Excel
  const exportToExcel = () => {
    if (attendanceData.length === 0) {
      alert("No attendance records available to export.");
      return;
    }

    const exportData = attendanceData.map((record, index) => ({
      "S.No.": index + 1,
      "Employee Name": record.employeeName || "",
      "Mobile Number": record.mobile || "",
      "Punch In Date": formatDate(record.punchInDate),
      "Punch In Time": formatTime(record.punchInTime),
      "Punch Out Date": formatDate(record.punchOutDate),
      "Punch Out Time": formatTime(record.punchOutTime),
      "Punch In Site": record.punchInSite || "—",
      "QR Verification Status":
        record.qrVerificationStatus || "—",
      "Attendance Status": record.attendanceStatus || "—",
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
      workbook,
      worksheet,
      "Attendance Report"
    );

    XLSX.writeFile(
      workbook,
      "Third_Party_Attendance_Report.xlsx"
    );
  };

  // Clear all filters
  const clearFilters = () => {
    setSearch("");
    setAttendanceStatus("");
    setQrStatus("");
    setCurrentPage(1);
  };

  return (
    <div className="attendance-report-page">

      {/* Page Header */}
      <div className="report-header">
        <div>
          <h1>Third Party Employee Attendance Report</h1>
          <p>
            View and manage third-party employee attendance records.
          </p>
        </div>

        <button
          type="button"
          className="export-button"
          onClick={exportToExcel}
          disabled={loading || attendanceData.length === 0}
        >
          Export to Excel
        </button>
      </div>

      {/* Filters */}
      <div className="filter-section">

        <div className="filter-group search-filter">
          <label htmlFor="employeeSearch">
            Search Employee
          </label>

          <input
            id="employeeSearch"
            type="text"
            placeholder="Search by employee name or mobile number"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
          />
        </div>

        <div className="filter-group">
          <label htmlFor="attendanceStatus">
            Attendance Status
          </label>

          <select
            id="attendanceStatus"
            value={attendanceStatus}
            onChange={(e) =>
              setAttendanceStatus(e.target.value)
            }
          >
            <option value="">All</option>
            <option value="Punched In">Punched In</option>
            <option value="Punched Out">Punched Out</option>
          </select>
        </div>

        <div className="filter-group">
          <label htmlFor="qrStatus">
            QR Verification Status
          </label>

          <select
            id="qrStatus"
            value={qrStatus}
            onChange={(e) => setQrStatus(e.target.value)}
          >
            <option value="">All</option>
            <option value="Verified">Verified</option>
            <option value="Not Verified">Not Verified</option>
          </select>
        </div>

        <button
          type="button"
          className="clear-button"
          onClick={clearFilters}
        >
          Clear Filters
        </button>
      </div>

      {/* Attendance Report Table */}
      <div className="report-table-container">

        <div className="table-heading">
          <h2>Attendance Records</h2>

          <span>
            Total Records: <strong>{totalRecords}</strong>
          </span>
        </div>

        {loading ? (
          <div className="report-message">
            Loading attendance records...
          </div>
        ) : error ? (
          <div className="report-error">
            {error}
          </div>
        ) : attendanceData.length === 0 ? (
          <div className="report-message">
            No attendance records found.
          </div>
        ) : (
          <div className="table-responsive">
            <table className="attendance-table">

              <thead>
                <tr>
                  <th>S.No.</th>
                  <th>Employee Name</th>
                  <th>Mobile Number</th>
                  <th>Punch In Date</th>
                  <th>Punch In Time</th>
                  <th>Punch Out Date</th>
                  <th>Punch Out Time</th>
                  <th>Punch In Site</th>
                  <th>QR Verification Status</th>
                  <th>Attendance Status</th>
                </tr>
              </thead>

              <tbody>
                {currentRecords.map((record, index) => (
                  <tr key={record.attendanceID}>
                    <td>{startIndex + index + 1}</td>

                    <td>{record.employeeName || "—"}</td>

                    <td>{record.mobile || "—"}</td>

                    <td>{formatDate(record.punchInDate)}</td>

                    <td>{formatTime(record.punchInTime)}</td>

                    <td>{formatDate(record.punchOutDate)}</td>

                    <td>{formatTime(record.punchOutTime)}</td>

                    <td>{record.punchInSite || "—"}</td>

                    <td>
                      <span
                        className={`status-badge ${
                          record.qrVerificationStatus === "Verified"
                            ? "verified"
                            : "not-verified"
                        }`}
                      >
                        {record.qrVerificationStatus || "—"}
                      </span>
                    </td>

                    <td>
                      <span
                        className={`status-badge ${
                          record.attendanceStatus === "Punched Out"
                            ? "punched-out"
                            : "punched-in"
                        }`}
                      >
                        {record.attendanceStatus || "—"}
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>

            </table>
          </div>
        )}

        {/* Pagination */}
        {!loading && !error && totalRecords > 0 && (
          <div className="pagination-section">

            <div className="pagination-info">
              Showing {startIndex + 1} to {endIndex} of{" "}
              {totalRecords} records
            </div>

            <div className="pagination-controls">

              <label htmlFor="pageSize">
                Rows per page:
              </label>

              <select
                id="pageSize"
                value={pageSize}
                onChange={(e) => {
                  setPageSize(Number(e.target.value));
                  setCurrentPage(1);
                }}
              >
                {PAGE_SIZE_OPTIONS.map((size) => (
                  <option key={size} value={size}>
                    {size}
                  </option>
                ))}
              </select>

              <button
                type="button"
                onClick={() =>
                  setCurrentPage((page) =>
                    Math.max(1, page - 1)
                  )
                }
                disabled={currentPage === 1}
              >
                Previous
              </button>

              <span className="page-number">
                Page {currentPage} of {totalPages}
              </span>

              <button
                type="button"
                onClick={() =>
                  setCurrentPage((page) =>
                    Math.min(totalPages, page + 1)
                  )
                }
                disabled={currentPage === totalPages}
              >
                Next
              </button>

            </div>
          </div>
        )}

      </div>
    </div>
  );
}

export default AttendanceReport;
