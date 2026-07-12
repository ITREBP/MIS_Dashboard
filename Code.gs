// ============================================
// MANAGEMENT DASHBOARD - MAIN ENTRY POINT
// ============================================

function doGet() {
  return HtmlService.createTemplateFromFile('Management_Dashboard')
    .evaluate()
    .setTitle('Management Dashboard - Student Analytics')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Include CSS/JS files
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ============================================
// AUTHENTICATION FUNCTIONS
// ============================================

function managementLogin(username, password) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName('Management_Users');
    
    if (!userSheet) {
      return createDefaultManagementUser(username, password);
    }
    
    const data = userSheet.getDataRange().getValues();
    const headers = data[0];
    
    const usernameCol = headers.indexOf('Username');
    const passwordCol = headers.indexOf('Password');
    const roleCol = headers.indexOf('Role');
    const nameCol = headers.indexOf('Name');
    const permissionsCol = headers.indexOf('Permissions');
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][usernameCol] === username && data[i][passwordCol] === password) {
        const token = Utilities.base64Encode(Utilities.getUuid());
        const cache = CacheService.getScriptCache();
        
        const userData = {
          username: username,
          name: data[i][nameCol] || username,
          role: data[i][roleCol] || 'manager',
          permissions: data[i][permissionsCol] ? JSON.parse(data[i][permissionsCol]) : getDefaultPermissions(data[i][roleCol]),
          timestamp: new Date().getTime()
        };
        
        cache.put(`management_${token}`, JSON.stringify(userData), 3600);
        
        return {
          success: true,
          token: token,
          user: {
            username: username,
            name: userData.name,
            role: userData.role,
            permissions: userData.permissions
          }
        };
      }
    }
    
    return { success: false, message: 'Invalid credentials' };
  } catch (e) {
    console.error('Management login error:', e);
    return { success: false, message: 'Login failed' };
  }
}

function createDefaultManagementUser(username, password) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    if (username === 'admin' && password === 'admin123') {
      const userSheet = ss.insertSheet('Management_Users');
      userSheet.getRange('A1:E1').setValues([['Username', 'Password', 'Name', 'Role', 'Permissions']]);
      
      const defaultPermissions = JSON.stringify({
        viewOverview: true,
        viewStudents: true,
        viewAttendance: true,
        viewClassAnalysis: true,
        viewTrends: true,
        exportData: true,
        manageUsers: false
      });
      
      userSheet.getRange('A2:E2').setValues([[username, password, 'Administrator', 'admin', defaultPermissions]]);
      
      const token = Utilities.base64Encode(Utilities.getUuid());
      const cache = CacheService.getScriptCache();
      
      cache.put(`management_${token}`, JSON.stringify({
        username: username,
        name: 'Administrator',
        role: 'admin',
        permissions: JSON.parse(defaultPermissions),
        timestamp: new Date().getTime()
      }), 3600);
      
      return {
        success: true,
        token: token,
        user: {
          username: username,
          name: 'Administrator',
          role: 'admin',
          permissions: JSON.parse(defaultPermissions)
        }
      };
    }
    
    return { success: false, message: 'Invalid credentials' };
  } catch (e) {
    console.error('Error creating default user:', e);
    return { success: false, message: 'System initialization failed' };
  }
}

function getDefaultPermissions(role) {
  if (role === 'admin') {
    return {
      viewOverview: true,
      viewStudents: true,
      viewAttendance: true,
      viewClassAnalysis: true,
      viewTrends: true,
      exportData: true,
      manageUsers: true
    };
  }
  return {
    viewOverview: true,
    viewStudents: true,
    viewAttendance: true,
    viewClassAnalysis: true,
    viewTrends: true,
    exportData: false,
    manageUsers: false
  };
}

function verifyManagementToken(token) {
  try {
    const cache = CacheService.getScriptCache();
    const userData = cache.get(`management_${token}`);
    
    if (userData) {
      const data = JSON.parse(userData);
      cache.put(`management_${token}`, userData, 3600);
      return data;
    }
    return null;
  } catch (e) {
    console.error('Token verification error:', e);
    return null;
  }
}

// ============================================
// DATA FETCHING FUNCTIONS
// ============================================

function getDashboardData(timeRange = '30days') {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Calculate date range
    const endDate = new Date();
    let startDate = new Date();
    
    switch(timeRange) {
      case '7days':
        startDate.setDate(startDate.getDate() - 7);
        break;
      case '30days':
        startDate.setDate(startDate.getDate() - 30);
        break;
      case '90days':
        startDate.setDate(startDate.getDate() - 90);
        break;
      case 'year':
        startDate.setFullYear(startDate.getFullYear() - 1);
        break;
      default:
        startDate.setDate(startDate.getDate() - 30);
    }
    
    // Get student data
    const studentSheet = ss.getSheetByName('Student_Data');
    if (!studentSheet) throw new Error('Student_Data sheet not found');
    
    const studentData = studentSheet.getDataRange().getValues();
    const studentHeaders = studentData[0];
    
    // Get attendance data
    const attendanceSheet = ss.getSheetByName('Student_Attendance');
    if (!attendanceSheet) throw new Error('Student_Attendance sheet not found');
    
    const attendanceData = attendanceSheet.getDataRange().getValues();
    const attendanceHeaders = attendanceData[0];
    
    // Column indices
    const statusCol = studentHeaders.indexOf('Status');
    const genderCol = studentHeaders.indexOf('Gender');
    const classCol = studentHeaders.indexOf('Student_Class');
    const sectionCol = studentHeaders.indexOf('Student_Section');
    const dojCol = studentHeaders.indexOf('Date_of_Joining');
    const inactiveCol = studentHeaders.indexOf('Inactive_Date');
    const stdIdCol = studentHeaders.indexOf('Std_ID');
    const nameCol = studentHeaders.indexOf('Student_Name');
    
    // Attendance column indices
    const attDateCol = attendanceHeaders.indexOf('Date');
    const attStatusCol = attendanceHeaders.indexOf('Status');
    const attClassSectionCol = attendanceHeaders.indexOf('Class_Section');
    
    // Initialize statistics
    let totalStudents = 0;
    let activeStudents = 0;
    let inactiveStudents = 0;
    let maleCount = 0;
    let femaleCount = 0;
    
    const classStats = {};
    const recentActivity = [];
    const genderData = { male: 0, female: 0 };
    
    // Process student data
    for (let i = 1; i < studentData.length; i++) {
      const status = studentData[i][statusCol]?.toString().toLowerCase();
      const gender = studentData[i][genderCol];
      const studentClass = studentData[i][classCol];
      const studentSection = studentData[i][sectionCol];
      const doj = parseDate(studentData[i][dojCol]);
      const inactiveDate = parseDate(studentData[i][inactiveCol]);
      const stdId = studentData[i][stdIdCol];
      const studentName = studentData[i][nameCol];
      
      if (status === 'active') {
        activeStudents++;
        totalStudents++;
        
        // Gender count
        if (gender === 'Male') maleCount++;
        if (gender === 'Female') femaleCount++;
        
        // Class statistics
        const classKey = `${studentClass}-${studentSection}`;
        if (!classStats[classKey]) {
          classStats[classKey] = { total: 0, present: 0, absent: 0, leave: 0 };
        }
        classStats[classKey].total++;
        
        // Recent additions (within last 30 days)
        if (doj && doj >= startDate && doj <= endDate) {
          recentActivity.push({
            type: 'addition',
            name: studentName,
            class: classKey,
            date: formatDate(doj),
            id: stdId
          });
        }
      } else if (status === 'inactive') {
        inactiveStudents++;
        
        // Recent inactivations
        if (inactiveDate && inactiveDate >= startDate && inactiveDate <= endDate) {
          recentActivity.push({
            type: 'inactivation',
            name: studentName,
            class: `${studentClass}-${studentSection}`,
            date: formatDate(inactiveDate),
            id: stdId
          });
        }
      }
    }
    
    // Process attendance data for trends
    const dailyAttendance = {};
    const classAttendance = {};
    
    for (let i = 1; i < attendanceData.length; i++) {
      const attDate = parseDate(attendanceData[i][attDateCol]);
      if (!attDate || attDate < startDate || attDate > endDate) continue;
      
      const status = attendanceData[i][attStatusCol];
      const classSection = attendanceData[i][attClassSectionCol];
      
      // Daily attendance
      const dateKey = formatDate(attDate, 'yyyy-MM-dd');
      if (!dailyAttendance[dateKey]) {
        dailyAttendance[dateKey] = { present: 0, absent: 0, leave: 0, total: 0 };
      }
      
      dailyAttendance[dateKey].total++;
      if (status === 'Present') dailyAttendance[dateKey].present++;
      else if (status === 'Absent') dailyAttendance[dateKey].absent++;
      else if (status === 'Leave') dailyAttendance[dateKey].leave++;
      
      // Class attendance
      if (!classAttendance[classSection]) {
        classAttendance[classSection] = { present: 0, total: 0 };
      }
      classAttendance[classSection].total++;
      if (status === 'Present') classAttendance[classSection].present++;
    }
    
    // Calculate attendance rates
    const attendanceTrend = [];
    const dates = Object.keys(dailyAttendance).sort();
    
    dates.forEach(date => {
      const day = dailyAttendance[date];
      const rate = day.total > 0 ? Math.round((day.present / day.total) * 100) : 0;
      attendanceTrend.push({
        date: date,
        rate: rate,
        present: day.present,
        absent: day.absent,
        leave: day.leave,
        total: day.total
      });
    });
    
    // Calculate class attendance rates
    const classAttendanceRates = [];
    Object.keys(classAttendance).forEach(classSection => {
      const data = classAttendance[classSection];
      const rate = data.total > 0 ? Math.round((data.present / data.total) * 100) : 0;
      classAttendanceRates.push({
        class: classSection,
        rate: rate,
        present: data.present,
        total: data.total
      });
    });
    
    // Sort recent activity by date (newest first)
    recentActivity.sort((a, b) => new Date(b.date) - new Date(a.date));
    
    // Calculate overall attendance rate
    const totalAttendance = attendanceTrend.reduce((sum, day) => sum + day.total, 0);
    const totalPresent = attendanceTrend.reduce((sum, day) => sum + day.present, 0);
    const overallAttendanceRate = totalAttendance > 0 ? Math.round((totalPresent / totalAttendance) * 100) : 0;
    
    return {
      summary: {
        totalStudents,
        activeStudents,
        inactiveStudents,
        maleStudents: maleCount,
        femaleStudents: femaleCount,
        attendanceRate: overallAttendanceRate,
        totalAttendanceRecords: totalAttendance
      },
      trends: {
        daily: attendanceTrend.slice(-30), // Last 30 days
        weekly: calculateWeeklyPattern(attendanceData, startDate, endDate),
        monthly: calculateMonthlyTrend(attendanceData, startDate, endDate)
      },
      classStats: classAttendanceRates.sort((a, b) => b.rate - a.rate),
      recentActivity: recentActivity.slice(0, 20),
      genderData: {
        labels: ['Male', 'Female'],
        values: [maleCount, femaleCount]
      }
    };
    
  } catch (e) {
    console.error('Error getting dashboard data:', e);
    throw e;
  }
}

function calculateWeeklyPattern(attendanceData, startDate, endDate) {
  const weekdays = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
  const weeklyStats = {};
  
  weekdays.forEach(day => {
    weeklyStats[day] = { present: 0, total: 0 };
  });
  
  const attDateCol = attendanceData[0].indexOf('Date');
  const attStatusCol = attendanceData[0].indexOf('Status');
  
  for (let i = 1; i < attendanceData.length; i++) {
    const date = parseDate(attendanceData[i][attDateCol]);
    if (!date || date < startDate || date > endDate) continue;
    
    const dayName = weekdays[date.getDay() === 0 ? 6 : date.getDay() - 1];
    const status = attendanceData[i][attStatusCol];
    
    weeklyStats[dayName].total++;
    if (status === 'Present') weeklyStats[dayName].present++;
  }
  
  return weekdays.map(day => ({
    day,
    rate: weeklyStats[day].total > 0 ? Math.round((weeklyStats[day].present / weeklyStats[day].total) * 100) : 0
  }));
}

function calculateMonthlyTrend(attendanceData, startDate, endDate) {
  const monthlyStats = {};
  
  const attDateCol = attendanceData[0].indexOf('Date');
  const attStatusCol = attendanceData[0].indexOf('Status');
  
  for (let i = 1; i < attendanceData.length; i++) {
    const date = parseDate(attendanceData[i][attDateCol]);
    if (!date || date < startDate || date > endDate) continue;
    
    const monthKey = formatDate(date, 'MMM yyyy');
    
    if (!monthlyStats[monthKey]) {
      monthlyStats[monthKey] = { present: 0, total: 0 };
    }
    
    monthlyStats[monthKey].total++;
    if (attendanceData[i][attStatusCol] === 'Present') monthlyStats[monthKey].present++;
  }
  
  return Object.keys(monthlyStats).map(month => ({
    month,
    rate: monthlyStats[month].total > 0 ? Math.round((monthlyStats[month].present / monthlyStats[month].total) * 100) : 0
  }));
}

function getStudentAnalytics(filters = {}) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const studentSheet = ss.getSheetByName('Student_Data');
    if (!studentSheet) throw new Error('Student_Data sheet not found');
    
    const attendanceSheet = ss.getSheetByName('Student_Attendance');
    if (!attendanceSheet) throw new Error('Student_Attendance sheet not found');
    
    const studentData = studentSheet.getDataRange().getValues();
    const studentHeaders = studentData[0];
    
    const attendanceData = attendanceSheet.getDataRange().getValues();
    const attendanceHeaders = attendanceData[0];
    
    // Column indices
    const stdIdCol = studentHeaders.indexOf('Std_ID');
    const barcodeCol = studentHeaders.indexOf('Barcode_ID');
    const nameCol = studentHeaders.indexOf('Student_Name');
    const classCol = studentHeaders.indexOf('Student_Class');
    const sectionCol = studentHeaders.indexOf('Student_Section');
    const statusCol = studentHeaders.indexOf('Status');
    const genderCol = studentHeaders.indexOf('Gender');
    const dojCol = studentHeaders.indexOf('Date_of_Joining');
    const inactiveCol = studentHeaders.indexOf('Inactive_Date');
    
    // Attendance column indices
    const attStdIdCol = attendanceHeaders.indexOf('Std_ID');
    const attStatusCol = attendanceHeaders.indexOf('Status');
    
    // Calculate attendance counts per student
    const attendanceCounts = {};
    for (let i = 1; i < attendanceData.length; i++) {
      const stdId = String(attendanceData[i][attStdIdCol]);
      const status = attendanceData[i][attStatusCol];
      
      if (!attendanceCounts[stdId]) {
        attendanceCounts[stdId] = { total: 0, present: 0 };
      }
      
      attendanceCounts[stdId].total++;
      if (status === 'Present') attendanceCounts[stdId].present++;
    }
    
    // Build student list with attendance rates
    const students = [];
    for (let i = 1; i < studentData.length; i++) {
      const stdId = String(studentData[i][stdIdCol]);
      const attendance = attendanceCounts[stdId] || { total: 0, present: 0 };
      const attendanceRate = attendance.total > 0 ? Math.round((attendance.present / attendance.total) * 100) : 0;
      
      const student = {
        id: stdId,
        barcode: studentData[i][barcodeCol],
        name: studentData[i][nameCol],
        class: studentData[i][classCol],
        section: studentData[i][sectionCol],
        status: studentData[i][statusCol],
        gender: studentData[i][genderCol],
        dateOfJoining: formatDate(parseDate(studentData[i][dojCol])),
        inactiveDate: formatDate(parseDate(studentData[i][inactiveCol])),
        attendanceRate: attendanceRate,
        totalDays: attendance.total,
        presents: attendance.present
      };
      
      // Apply filters
      if (filters.class && student.class !== filters.class) continue;
      if (filters.section && student.section !== filters.section) continue;
      if (filters.status && student.status !== filters.status) continue;
      if (filters.gender && student.gender !== filters.gender) continue;
      if (filters.search) {
        const searchLower = filters.search.toLowerCase();
        const matches = student.name.toLowerCase().includes(searchLower) ||
                       student.id.includes(searchLower) ||
                       student.barcode.toLowerCase().includes(searchLower);
        if (!matches) continue;
      }
      
      students.push(student);
    }
    
    return students;
    
  } catch (e) {
    console.error('Error getting student analytics:', e);
    throw e;
  }
}

function getClassAnalytics(className = null, dateRange = {}) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    const studentSheet = ss.getSheetByName('Student_Data');
    if (!studentSheet) throw new Error('Student_Data sheet not found');
    
    const attendanceSheet = ss.getSheetByName('Student_Attendance');
    if (!attendanceSheet) throw new Error('Student_Attendance sheet not found');
    
    const studentData = studentSheet.getDataRange().getValues();
    const studentHeaders = studentData[0];
    
    const attendanceData = attendanceSheet.getDataRange().getValues();
    const attendanceHeaders = attendanceData[0];
    
    // Column indices
    const stdIdCol = studentHeaders.indexOf('Std_ID');
    const classCol = studentHeaders.indexOf('Student_Class');
    const sectionCol = studentHeaders.indexOf('Student_Section');
    const statusCol = studentHeaders.indexOf('Status');
    
    const attStdIdCol = attendanceHeaders.indexOf('Std_ID');
    const attDateCol = attendanceHeaders.indexOf('Date');
    const attStatusCol = attendanceHeaders.indexOf('Status');
    const attClassSectionCol = attendanceHeaders.indexOf('Class_Section');
    
    // Parse date range
    const startDate = dateRange.startDate ? new Date(dateRange.startDate) : new Date(0);
    const endDate = dateRange.endDate ? new Date(dateRange.endDate) : new Date();
    
    // Group students by class
    const classes = {};
    
    for (let i = 1; i < studentData.length; i++) {
      const studentClass = studentData[i][classCol];
      const studentSection = studentData[i][sectionCol];
      const classSection = `${studentClass}-${studentSection}`;
      
      if (className && studentClass !== className) continue;
      
      if (!classes[classSection]) {
        classes[classSection] = {
          class: studentClass,
          section: studentSection,
          totalStudents: 0,
          activeStudents: 0,
          attendanceRecords: 0,
          presents: 0
        };
      }
      
      classes[classSection].totalStudents++;
      if (studentData[i][statusCol] === 'Active') {
        classes[classSection].activeStudents++;
      }
    }
    
    // Process attendance
    for (let i = 1; i < attendanceData.length; i++) {
      const date = parseDate(attendanceData[i][attDateCol]);
      if (!date || date < startDate || date > endDate) continue;
      
      const classSection = attendanceData[i][attClassSectionCol];
      const status = attendanceData[i][attStatusCol];
      
      if (classes[classSection]) {
        classes[classSection].attendanceRecords++;
        if (status === 'Present') classes[classSection].presents++;
      }
    }
    
    // Calculate rates and prepare response
    const result = [];
    Object.keys(classes).forEach(key => {
      const cls = classes[key];
      const attendanceRate = cls.attendanceRecords > 0 ? 
        Math.round((cls.presents / cls.attendanceRecords) * 100) : 0;
      
      result.push({
        classSection: key,
        class: cls.class,
        section: cls.section,
        totalStudents: cls.totalStudents,
        activeStudents: cls.activeStudents,
        inactiveStudents: cls.totalStudents - cls.activeStudents,
        attendanceRate: attendanceRate,
        presents: cls.presents,
        totalAttendance: cls.attendanceRecords
      });
    });
    
    return result.sort((a, b) => a.classSection.localeCompare(b.classSection));
    
  } catch (e) {
    console.error('Error getting class analytics:', e);
    throw e;
  }
}

function getAttendanceAnalytics(dateRange = {}) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const attendanceSheet = ss.getSheetByName('Student_Attendance');
    if (!attendanceSheet) throw new Error('Student_Attendance sheet not found');
    
    const data = attendanceSheet.getDataRange().getValues();
    const headers = data[0];
    
    const dateCol = headers.indexOf('Date');
    const statusCol = headers.indexOf('Status');
    const classSectionCol = headers.indexOf('Class_Section');
    
    const startDate = dateRange.startDate ? new Date(dateRange.startDate) : new Date(0);
    const endDate = dateRange.endDate ? new Date(dateRange.endDate) : new Date();
    
    const dailyStats = {};
    const classStats = {};
    let totalRecords = 0;
    let totalPresent = 0;
    let totalAbsent = 0;
    let totalLeave = 0;
    
    for (let i = 1; i < data.length; i++) {
      const date = parseDate(data[i][dateCol]);
      if (!date || date < startDate || date > endDate) continue;
      
      const status = data[i][statusCol];
      const classSection = data[i][classSectionCol];
      const dateKey = formatDate(date, 'yyyy-MM-dd');
      
      // Daily stats
      if (!dailyStats[dateKey]) {
        dailyStats[dateKey] = { present: 0, absent: 0, leave: 0, total: 0 };
      }
      
      dailyStats[dateKey].total++;
      if (status === 'Present') {
        dailyStats[dateKey].present++;
        totalPresent++;
      } else if (status === 'Absent') {
        dailyStats[dateKey].absent++;
        totalAbsent++;
      } else if (status === 'Leave') {
        dailyStats[dateKey].leave++;
        totalLeave++;
      }
      totalRecords++;
      
      // Class stats
      if (!classStats[classSection]) {
        classStats[classSection] = { present: 0, total: 0 };
      }
      classStats[classSection].total++;
      if (status === 'Present') classStats[classSection].present++;
    }
    
    // Calculate class attendance rates
    const classRates = [];
    Object.keys(classStats).forEach(key => {
      classRates.push({
        class: key,
        rate: Math.round((classStats[key].present / classStats[key].total) * 100),
        present: classStats[key].present,
        total: classStats[key].total
      });
    });
    
    // Prepare daily trend data
    const trendData = {
      labels: [],
      present: [],
      absent: [],
      leave: []
    };
    
    Object.keys(dailyStats).sort().forEach(date => {
      trendData.labels.push(date);
      trendData.present.push(dailyStats[date].present);
      trendData.absent.push(dailyStats[date].absent);
      trendData.leave.push(dailyStats[date].leave);
    });
    
    return {
      summary: {
        totalDays: Object.keys(dailyStats).length,
        totalRecords,
        totalPresent,
        totalAbsent,
        totalLeave,
        averageRate: totalRecords > 0 ? Math.round((totalPresent / totalRecords) * 100) : 0
      },
      trendData,
      classRates: classRates.sort((a, b) => b.rate - a.rate)
    };
    
  } catch (e) {
    console.error('Error getting attendance analytics:', e);
    throw e;
  }
}

// ============================================
// EXPORT FUNCTIONS
// ============================================

function exportToCSV(data, filename) {
  try {
    if (!data || data.length === 0) {
      throw new Error('No data to export');
    }
    
    const headers = Object.keys(data[0]);
    let csv = headers.join(',') + '\n';
    
    data.forEach(row => {
      const values = headers.map(header => {
        const value = row[header] || '';
        // Escape quotes and commas
        if (typeof value === 'string' && (value.includes(',') || value.includes('"'))) {
          return '"' + value.replace(/"/g, '""') + '"';
        }
        return value;
      });
      csv += values.join(',') + '\n';
    });
    
    // Create a temporary file in Drive
    const blob = Utilities.newBlob(csv, 'text/csv', filename);
    const file = DriveApp.createFile(blob);
    
    return {
      success: true,
      url: file.getUrl(),
      filename: filename
    };
    
  } catch (e) {
    console.error('Export error:', e);
    return { success: false, message: e.message };
  }
}

function exportStudentAnalytics(filters = {}) {
  try {
    const students = getStudentAnalytics(filters);
    const filename = `student_analytics_${new Date().toISOString().split('T')[0]}.csv`;
    return exportToCSV(students, filename);
  } catch (e) {
    console.error('Export error:', e);
    return { success: false, message: e.message };
  }
}

function exportAttendanceAnalytics(dateRange = {}) {
  try {
    const data = getAttendanceAnalytics(dateRange);
    const filename = `attendance_report_${new Date().toISOString().split('T')[0]}.csv`;
    return exportToCSV(data.trendData, filename);
  } catch (e) {
    console.error('Export error:', e);
    return { success: false, message: e.message };
  }
}

// ============================================
// HELPER FUNCTIONS
// ============================================

function parseDate(dateValue) {
  if (!dateValue) return null;
  
  if (dateValue instanceof Date && !isNaN(dateValue.getTime())) {
    return dateValue;
  }
  
  if (typeof dateValue === 'string' || typeof dateValue === 'number') {
    const parsed = new Date(dateValue);
    if (!isNaN(parsed.getTime())) {
      return parsed;
    }
  }
  
  return null;
}

function formatDate(date, format = 'MMM d, yyyy') {
  if (!date) return '';
  return Utilities.formatDate(date, Session.getScriptTimeZone(), format);
}

function getClasses() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Class_Sections');
    if (!sheet) return [];
    
    const data = sheet.getDataRange().getValues();
    const classes = new Set();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][2]) {
        classes.add(data[i][2].toString());
      }
    }
    
    return Array.from(classes).sort();
  } catch (e) {
    console.error('Error getting classes:', e);
    return [];
  }
}

function getSections(className) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Class_Sections');
    if (!sheet) return [];
    
    const data = sheet.getDataRange().getValues();
    const sections = new Set();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][2] === className && data[i][3]) {
        const sectionList = data[i][3].toString().split(',').map(s => s.trim());
        sectionList.forEach(s => sections.add(s));
      }
    }
    
    return Array.from(sections).sort();
  } catch (e) {
    console.error('Error getting sections:', e);
    return [];
  }
}