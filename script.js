const studentNameInput = document.getElementById("studentName");
const addStudentBtn = document.getElementById("addStudentBtn");
const studentList = document.getElementById("studentList");
const attendanceDateInput = document.getElementById("attendanceDate");
const viewHistoryBtn = document.getElementById("viewHistoryBtn");
const exportBtn = document.getElementById("exportBtn");

// Load students or initialize empty
let students = JSON.parse(localStorage.getItem("students")) || [];

// Set date input to today by default
attendanceDateInput.valueAsDate = new Date();

// Save students to localStorage
function saveData() {
  localStorage.setItem("students", JSON.stringify(students));
}

// Render the student list with attendance for selected date
function renderStudents() {
  const selectedDate = attendanceDateInput.value;
  if (!selectedDate) {
    alert("Please select a date first.");
    return;
  }
  console.log("Rendering attendance for date:", selectedDate);
  studentList.innerHTML = "";

  students.forEach((student, index) => {
    const row = document.createElement("tr");

    // Name cell with inline edit
    const nameCell = document.createElement("td");
    nameCell.classList.add("editable");
    nameCell.textContent = student.name;
    nameCell.title = "Click to edit name";
    nameCell.onclick = () => startEditingName(nameCell, index);
    row.appendChild(nameCell);

    // Status cell for selected date
    const statusCell = document.createElement("td");
    const status = student.attendance?.[selectedDate] || "Not Marked";
    statusCell.textContent = status;
    statusCell.className =
      status === "Present"
        ? "status-present"
        : status === "Absent"
        ? "status-absent"
        : "";
    row.appendChild(statusCell);

    // Present button cell
    const presentCell = document.createElement("td");
    const presentBtn = document.createElement("button");
    presentBtn.textContent = "Present";
    presentBtn.style.background = "green";
    presentBtn.onclick = () => markAttendance(index, selectedDate, "Present");
    presentCell.appendChild(presentBtn);
    row.appendChild(presentCell);

    // Absent button cell
    const absentCell = document.createElement("td");
    const absentBtn = document.createElement("button");
    absentBtn.textContent = "Absent";
    absentBtn.style.background = "red";
    absentBtn.onclick = () => markAttendance(index, selectedDate, "Absent");
    absentCell.appendChild(absentBtn);
    row.appendChild(absentCell);

    // Attendance summary (Present / Absent count)
    const summaryCell = document.createElement("td");
    const summary = getAttendanceSummary(student);
    summaryCell.textContent = `${summary.present} / ${summary.absent}`;
    row.appendChild(summaryCell);

    // Delete button cell
    const deleteCell = document.createElement("td");
    const deleteBtn = document.createElement("button");
    deleteBtn.textContent = "Delete";
    deleteBtn.style.background = "#dc3545"; // red
    deleteBtn.onclick = () => deleteStudent(index);
    deleteCell.appendChild(deleteBtn);
    row.appendChild(deleteCell);

    row.style.userSelect = "none"; // prevent text selection while clicking buttons
    studentList.appendChild(row);
  });
}

// Start inline editing of student name
function startEditingName(cell, studentIndex) {
  const oldName = students[studentIndex].name;
  cell.innerHTML = "";
  const input = document.createElement("input");
  input.type = "text";
  input.value = oldName;
  input.className = "editInput";

  // Save edited name on blur or Enter key
  input.onblur = saveEdit;
  input.onkeydown = function (e) {
    if (e.key === "Enter") {
      input.blur();
    } else if (e.key === "Escape") {
      cell.textContent = oldName; // cancel edit on Escape
    }
  };

  cell.appendChild(input);
  input.focus();

  function saveEdit() {
    const newName = input.value.trim();
    if (!newName) {
      alert("Name cannot be empty.");
      input.focus();
      return;
    }
    students[studentIndex].name = newName;
    saveData();
    renderStudents();
  }
}

// Add student with empty attendance history
function addStudent() {
  const name = studentNameInput.value.trim();
  if (!name) {
    alert("Please enter a valid student name.");
    return;
  }
  students.push({ name, attendance: {} });
  saveData();
  renderStudents();
  studentNameInput.value = "";
}

// Mark attendance for a student on a given date
function markAttendance(index, date, status) {
  if (!students[index].attendance) {
    students[index].attendance = {};
  }
  students[index].attendance[date] = status;
  saveData();
  renderStudents();
}

// Delete student
function deleteStudent(index) {
  if (confirm(`Are you sure you want to delete "${students[index].name}"?`)) {
    students.splice(index, 1);
    saveData();
    renderStudents();
  }
}

// Calculate attendance summary
function getAttendanceSummary(student) {
  let present = 0,
    absent = 0;
  for (const key in student.attendance) {
    if (student.attendance[key] === "Present") present++;
    else if (student.attendance[key] === "Absent") absent++;
  }
  return { present, absent };
}

// Export attendance data to Excel
function exportToExcel() {
  let allDatesSet = new Set();
  students.forEach((student) => {
    if (student.attendance) {
      Object.keys(student.attendance).forEach((date) => allDatesSet.add(date));
    }
  });
  const allDates = Array.from(allDatesSet).sort();

  const data = [];
  data.push(["Name", ...allDates, "Total Present", "Total Absent"]);

  students.forEach((student) => {
    const row = [student.name];
    let presentCount = 0,
      absentCount = 0;

    allDates.forEach((date) => {
      const status = student.attendance?.[date] || "Not Marked";
      row.push(status);
      if (status === "Present") presentCount++;
      else if (status === "Absent") absentCount++;
    });

    row.push(presentCount);
    row.push(absentCount);
    data.push(row);
  });

  const worksheet = XLSX.utils.aoa_to_sheet(data);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Attendance");

  XLSX.writeFile(workbook, "attendance.xlsx");
}

// Event listeners
addStudentBtn.addEventListener("click", addStudent);

attendanceDateInput.addEventListener("change", () => {
  if (!attendanceDateInput.value) {
    alert("Please select a date first.");
    return;
  }
  renderStudents();
});

viewHistoryBtn.addEventListener("click", () => {
  if (!attendanceDateInput.value) {
    alert("Please select a date first.");
    return;
  }
  renderStudents();
});

exportBtn.addEventListener("click", exportToExcel);

// Initial render on page load
renderStudents();