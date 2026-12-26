
//import { useEffect, useMemo, useState } from "react";
import { useEffect, useMemo, useRef, useState } from "react";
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
  const [stateOptions, setStateOptions] = useState([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState("");
  const [selectedState, setSelectedState] = useState("");
const [fromDate, setFromDate] = useState("");
const [toDate, setToDate] = useState("");

  const [search, setSearch] = useState("");
  const [attendanceStatus, setAttendanceStatus] = useState("");
  const [qrStatus, setQrStatus] = useState("");

  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize, setPageSize] = useState(100);
  const fileInputRef = useRef(null);
const [uploading, setUploading] = useState(false);
const [uploadResult, setUploadResult] = useState(null);
const [uploadError, setUploadError] = useState("");
const [uploadSuccess, setUploadSuccess] = useState("");
const [refreshKey, setRefreshKey] = useState(0);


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
  state: selectedState || undefined,
  fromDate: fromDate || undefined,
  toDate: toDate || undefined,
},
          }
        );

        if (!isActive) return;

        if (response.data.success) {
  setAttendanceData(response.data.data || []);
  setStateOptions(response.data.states || []);
}
        else {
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
}, [
  search,
  attendanceStatus,
  qrStatus,
  selectedState,
  fromDate,
  toDate,
  refreshKey,
]);


 useEffect(() => {
  setCurrentPage(1);
}, [
  search,
  attendanceStatus,
  qrStatus,
  selectedState,
  fromDate,
  toDate,
]);


  

const filteredAttendanceData = attendanceData;

const totalRecords = filteredAttendanceData.length;

  const totalPages = Math.max(
    1,
    Math.ceil(totalRecords / pageSize)
  );

  const startIndex = (currentPage - 1) * pageSize;

  const endIndex = Math.min(
    startIndex + pageSize,
    totalRecords
  );


 const currentRecords = useMemo(() => {
  return filteredAttendanceData.slice(startIndex, endIndex);
}, [filteredAttendanceData, startIndex, endIndex]);


  useEffect(() => {
    if (currentPage > totalPages) {
      setCurrentPage(totalPages);
    }
  }, [currentPage, totalPages]);


  const exportToExcel = () => {
    //if (attendanceData.length === 0) {
    if (filteredAttendanceData.length === 0) {
      alert("No attendance records available to export.");
      return;
    }

    //const exportData = attendanceData.map((record, index) => ({
      const exportData = filteredAttendanceData.map((record, index) => ({
      "S.No.": index + 1,
      "Employee Name": record.employeeName || "",
      "Mobile Number": record.mobile || "",
      "Sol Id": record.solId || "—",
      "State": record.state || "—",
"City": record.city || "—",
      "Unit Name": record.unitName || "—",
"Unit Code": record.unitCode || "—",
      "Punch In Date": formatDate(record.punchInDate),
      "Round Visit": record.roundVisit || "—",
      "Punch In Time": formatTime(record.punchInTime),
     
      "QR Verification Status":
        record.qrVerificationStatus || "—",
      // "Attendance Status": record.attendanceStatus || "—",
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

  const downloadTemplate = () => {
  const headers = [
    "State",
    "Unit",
    "NIGHT ROUNDER NAME",
    "Contact No.",
  ];

  const worksheet = XLSX.utils.aoa_to_sheet([
    headers,
    ["Delhi", "APS Office", "", ""],
  ]);

  
  worksheet["!cols"] = [
    { wch: 20 },
    { wch: 25 },
    { wch: 30 },
    { wch: 20 },
  ];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Employee Upload");

  XLSX.writeFile(
    workbook,
    "Third_Party_Employee_Upload_Template.xlsx"
  );
};

const handleBulkUpload = async (event) => {
  const file = event.target.files?.[0];
  if (!file) return;

  setUploadResult(null);
  setUploadError("");
  setUploadSuccess("");

  const formData = new FormData();
  formData.append("file", file);

  try {
    setUploading(true);

    const response = await axios.post(
      `${API_URL}/attendance-report/bulk-upload`,
      formData
    );

    // if (response.data.success) {
    //   setUploadResult(response.data);
    //   setRefreshKey((prev) => prev + 1);
    // } else {
    //   setUploadError(response.data.message);
    // }

    if (response.data.success) {
  setUploadSuccess("Excel file uploaded successfully!");
  setRefreshKey((prev) => prev + 1);
} else {
  setUploadError(response.data.message);
}
  } catch (err) {
    setUploadError(
      err.response?.data?.message || "Unable to upload Excel file."
    );
  } finally {
    setUploading(false);
    event.target.value = "";
  }
};


  const clearFilters = () => {
  setSearch("");
  setAttendanceStatus("");
  setQrStatus("");
  setSelectedState("");
  setFromDate("");
  setToDate("");
  setCurrentPage(1);
};
  return (
    <div className="attendance-report-page">

      { }
      <div className="report-header">
        <div>
          <h1>Third Party Employee Attendance Report</h1>
          <p>
            View and manage third-party employee attendance records.
          </p>
        </div>

       <div className="attendance-header-actions">
  <button
    type="button"
    className="template-button"
    onClick={downloadTemplate}
  >
    Download Template
  </button>

  <input
    ref={fileInputRef}
    type="file"
    accept=".xlsx,.xls"
    onChange={handleBulkUpload}
    style={{ display: "none" }}
  />

  <button
    type="button"
    className="upload-button"
    onClick={() => fileInputRef.current?.click()}
    disabled={uploading}
  >
    {uploading ? "Uploading..." : "Upload Excel"}
  </button>

  <button
    type="button"
    className="export-button"
    onClick={exportToExcel}
    disabled={loading || filteredAttendanceData.length === 0}
  >
    Export to Excel
  </button>
</div>
</div>
      { }
      {uploadSuccess && (
  <div className="upload-success">
    {uploadSuccess}
  </div>
)}

{uploadError && (
  <div className="upload-error">
    {uploadError}
  </div>
)}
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
  <label htmlFor="stateFilter">State</label>

  <select
    id="stateFilter"
    value={selectedState}
    onChange={(e) => {
      setSelectedState(e.target.value);
      setCurrentPage(1);
    }}
  >
    <option value="">All States</option>

    {stateOptions.map((state) => (
      <option key={state} value={state}>
        {state}
      </option>
    ))}
  </select>
</div>

<div className="filter-group">
  <label htmlFor="fromDate">From Date</label>

  <input
    type="date"
    id="fromDate"
    value={fromDate}
    max={toDate || undefined}
    onChange={(e) => {
      setFromDate(e.target.value);
      setCurrentPage(1);
    }}
  />
</div>

<div className="filter-group">
  <label htmlFor="toDate">To Date</label>

  <input
    type="date"
    id="toDate"
    value={toDate}
    min={fromDate || undefined}
    onChange={(e) => {
      setToDate(e.target.value);
      setCurrentPage(1);
    }}
  />
</div>

        {/* <div className="filter-group">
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
        </div> */}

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

      { }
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
        ) : filteredAttendanceData.length === 0 ? (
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
                  <th>Sol Id</th>
                  <th>State</th>
<th>City</th>
                  <th>Unit Name</th>
                  <th>Unit Code</th>
                  <th>Punch In Date</th>
                  <th>Round Visit</th>
                  <th>Punch In Time</th>
                  {/* <th>Punch Out Date</th>
                  <th>Punch Out Time</th>
                  <th>Punch In Site</th> */}
                  <th>QR Verification Status</th>
                  {/* <th>Attendance Status</th> */}
                </tr>
              </thead>

              <tbody>
                {currentRecords.map((record, index) => (
                  <tr key={record.attendanceID}>
                    <td>{startIndex + index + 1}</td>

                    <td>{record.employeeName || "—"}</td>

                    <td>{record.mobile || "—"}</td>
                    <td>{record.solId || "—"}</td>
                    <td>{record.state || "—"}</td>
<td>{record.city || "—"}</td>
                    <td>{record.unitName || "—"}</td>
                    <td>{record.unitCode || "—"}</td>

                    <td>{formatDate(record.punchInDate)}</td>
                    <td>{record.roundVisit || "—"}</td>

                    <td>{formatTime(record.punchInTime)}</td>

                    {/* <td>{formatDate(record.punchOutDate)}</td>

                    <td>{formatTime(record.punchOutTime)}</td>

                    <td>{record.punchInSite || "—"}</td> */}

                    <td>
                      <span
                        className={`status-badge ${record.qrVerificationStatus === "Verified"
                            ? "verified"
                            : "not-verified"
                          }`}
                      >
                        {record.qrVerificationStatus || "—"}
                      </span>
                    </td>

                    {/* <td>
                      <span
                        className={`status-badge ${
                          record.attendanceStatus === "Punched Out"
                            ? "punched-out"
                            : "punched-in"
                        }`}
                      >
                        {record.attendanceStatus || "—"}
                      </span>
                    </td> */}
                  </tr>
                ))}
              </tbody>

            </table>
          </div>
        )}

        { }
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
