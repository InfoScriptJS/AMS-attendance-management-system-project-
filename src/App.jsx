import React, { useState, useEffect, useRef, useMemo } from 'react';
import * as XLSX from 'xlsx';
import {
  LayoutDashboard,
  BookOpen,
  Users,
  CalendarCheck,
  Network,
  FileText,
  Calendar,
  Settings,
  Bell,
  Lock,
  Unlock,
  ChevronRight,
  Plus,
  BarChart3,
  Search,
  User,
  Book,
  GraduationCap,
  Menu,
  Home,
  UserSquare2,
  Clock,
  LayoutGrid,
  ChevronDown,
  Trash2,
  Pencil,
  X,
  Check,
  Mail,
  Send,
  LogOut
} from 'lucide-react';
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer,
  PieChart, Pie, Cell, AreaChart, Area, LineChart, Line, LabelList
} from 'recharts';
import { saveData, subscribeToAll } from './services/dbService';
import { authService } from './services/authService';

// Initialize default admin
authService.init();

// Define time slots for daily attendance tracking
const slots = ['I', 'II', 'III', 'IV'];

const defaultTimelineOptions = [
  { value: 'P | CT | D', label: 'Proto C-Tech Development' },
  { value: 'P | GD | R', label: 'Proto GD Review' },
  { value: 'P | ID | R', label: 'Proto ID Review' },
  { value: 'P | QA | R', label: 'Proto QA Review' },
  { value: 'P | D', label: 'Proto Delivery' },
  { value: 'GD | D', label: 'GD Development' },
  { value: 'CT | D', label: 'C-Tech Development' },
  { value: 'GD | R', label: 'GD Review' },
  { value: 'ID | R', label: 'ID Review' },
  { value: 'QA | R', label: 'QA Review' },
  { value: 'A | D', label: 'Alpha Delivery' },
  { value: 'B | GD | D', label: 'Beta GD Development' },
  { value: 'B | CT | D', label: 'Beta C-Tech Development' },
  { value: 'B | QA | R', label: 'Beta QA Review' },
  { value: 'B | D', label: 'Beta Delivery' },
  { value: 'G | GD | D', label: 'Gold GD Development' },
  { value: 'G | CT | D', label: 'Gold C-Tech Development' },
  { value: 'G | QA', label: 'Gold QA Review' },
  { value: 'G | D', label: 'Gold Delivery' },
  { value: 'HOLD', label: 'On Hold' },
  { value: 'G | F | GD | D', label: 'Gold Feedback GD Dev' },
  { value: 'G | F | CT | D', label: 'Gold Feedback C-Teck Dev' },
  { value: 'G | F | D', label: 'Gold Feedback Delivery' },
  { value: 'GD + CT', label: 'GD + C Tech Parallel Dev' },
  { value: 'Holiday', label: 'Holiday' },
  { value: 'BT', label: 'Before Time' },
  { value: 'CT + ID', label: 'C-Tech + ID Parallel Dev' },
  { value: 'PE / CR', label: 'Proposal & Change Request' },
  { value: 'WE', label: 'Week End' },
  { value: 'ID | R + QA', label: 'ID & QA Review Parallel' }
];

function App() {
  const [selectedDate, setSelectedDate] = useState(new Date().toLocaleDateString('en-CA', { timeZone: 'Asia/Kolkata' }));
  const today = selectedDate; // Aliasing for compatibility with existing code
  const globalDatePickerRef = useRef(null);
  const allocDatePickerRef = useRef(null);

  // ============= STATE DECLARATIONS =============
  const [persons, setPersons] = useState(['Shakun Sharma', 'Mijan', 'Advait', 'Shivaji', 'Anshu']);
  const [data, setData] = useState({});
  const [courses, setCourses] = useState([
    'CE550 | Gas DOJT',
    'CE558 | Site Safety Training',
    'CE540 | Outside Resource Crew Guides and Assistant Training Program',
    'CE510 | Technical Writing and Documentation',
    'CE520 | Field Operations Basics'
  ]);
  const [editing, setEditing] = useState(null);
  const [editValue, setEditValue] = useState('');
  const [filterPerson, setFilterPerson] = useState('');
  const [showAddCourse, setShowAddCourse] = useState(false);
  const [newCourseName, setNewCourseName] = useState('');
  const [newCourseDevDays, setNewCourseDevDays] = useState('');
  const [editingCourseIndex, setEditingCourseIndex] = useState(null);
  const [editingCourseName, setEditingCourseName] = useState('');
  const [editingCourseDevDays, setEditingCourseDevDays] = useState('');
  const [showManageEmployees, setShowManageEmployees] = useState(false);
  const [reportRange, setReportRange] = useState(6);
  const [showReportSummaryModal, setShowReportSummaryModal] = useState(false);
  const [newEmployeeName, setNewEmployeeName] = useState('');
  const [currentUser, setCurrentUser] = useState(authService.getCurrentUser());
  const [showLogoutConfirm, setShowLogoutConfirm] = useState(false);
  const [authMode, setAuthMode] = useState('login'); // login, register, forgot
  const [loginRole, setLoginRole] = useState('user'); // user, admin
  const [authError, setAuthError] = useState('');
  const [rememberMe, setRememberMe] = useState(false);
  const [showSettingsModal, setShowSettingsModal] = useState(false);
  const [allUsers, setAllUsers] = useState([]);
  const [userSearch, setUserSearch] = useState('');
  const [editingEmployeeIndex, setEditingEmployeeIndex] = useState(null);
  const [editingEmployeeName, setEditingEmployeeName] = useState('');
  const [isLocked, setIsLocked] = useState(true);
  const [leftWidth, setLeftWidth] = useState(20);
  const [hoveredStat, setHoveredStat] = useState(null);
  const [showAddDataDropdown, setShowAddDataDropdown] = useState(false);
  const [activeTab, setActiveTab] = useState('dashboard');
  const [timelineData, setTimelineData] = useState({});
  const [editingTimeline, setEditingTimeline] = useState(null);
  const [courseDetails, setCourseDetails] = useState({});
  const [editingCourseDetail, setEditingCourseDetail] = useState(null);
  const [timelineOptions, setTimelineOptions] = useState(defaultTimelineOptions);
  const [showManageTimelineOptions, setShowManageTimelineOptions] = useState(false);
  const [newOptionValue, setNewOptionValue] = useState('');
  const [newOptionLabel, setNewOptionLabel] = useState('');
  const [editingOptionIndex, setEditingOptionIndex] = useState(null);
  const [editingOptionValue, setEditingOptionValue] = useState('');
  const [editingOptionLabel, setEditingOptionLabel] = useState('');

  const totalEmployees = useMemo(() => persons.length, [persons]);
  const totalCourses = useMemo(() => courses.length, [courses]);
  const totalRecords = useMemo(() => {
    let count = 0;
    Object.keys(data).forEach(date => {
      Object.keys(data[date]).forEach(slot => {
        Object.keys(data[date][slot]).forEach(person => {
          if (data[date][slot][person]) count++;
        });
      });
    });
    return count;
  }, [data]);

  const dashboardDates = useMemo(() => {
    const dates = [];
    let d = new Date(today);
    while (dates.length < 7) {
      dates.push(d.toLocaleDateString('en-CA', { timeZone: 'Asia/Kolkata' }));
      d.setDate(d.getDate() + 1);
    }
    return dates;
  }, [today]);

  const [timelineDates, setTimelineDates] = useState(() => {
    const dates = [];
    const d = new Date(today);
    for (let i = -30; i < 60; i++) {
      const nextDate = new Date(d);
      nextDate.setUTCDate(nextDate.getUTCDate() + i);
      dates.push(nextDate.toISOString().split('T')[0]);
    }
    return dates;
  });
  const [showTimelineDateDropdown, setShowTimelineDateDropdown] = useState(false);
  const [showRemoveDateModal, setShowRemoveDateModal] = useState(false);
  const [selectedRemoveDate, setSelectedRemoveDate] = useState('');
  const [showRemoveAllocDateModal, setShowRemoveAllocDateModal] = useState(false);
  const [selectedRemoveAllocDate, setSelectedRemoveAllocDate] = useState('');

  // Bulk Allocation states
  const [showBulkAllocModal, setShowBulkAllocModal] = useState(false);
  const [bulkAllocFromDate, setBulkAllocFromDate] = useState('');
  const [bulkAllocToDate, setBulkAllocToDate] = useState('');
  const [bulkAllocValue, setBulkAllocValue] = useState('');
  const [bulkAllocEmployee, setBulkAllocEmployee] = useState('all');
  const [bulkAllocSlot, setBulkAllocSlot] = useState('all');
  const [allocationPlanDate, setAllocationPlanDate] = useState(today);
  const [todoList, setTodoList] = useState(Array.from({ length: 5 }, (_, i) => ({ id: i + 1, task: '', detail: '' })));
  const [editingTodo, setEditingTodo] = useState(null);
  const [showBulkTimelineModal, setShowBulkTimelineModal] = useState(false);
  const [bulkCourse, setBulkCourse] = useState('');
  const [bulkFromDate, setBulkFromDate] = useState('');
  const [bulkToDate, setBulkToDate] = useState('');
  const [bulkAbbrev, setBulkAbbrev] = useState('');
  const [showAddDateDropdown, setShowAddDateDropdown] = useState(false);
  const [showAllocAddDateDropdown, setShowAllocAddDateDropdown] = useState(false);
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState(false);
  const [showEmailModal, setShowEmailModal] = useState(false);
  const [emailPreviewContent, setEmailPreviewContent] = useState('');
  const [employeeEmails, setEmployeeEmails] = useState({
    'Shakun Sharma': 'shakun.it@gmail.com',
    'Mijan': 'mijan@example.com',
    'Advait': 'advait@example.com',
    'Shivaji': 'shivaji@example.com',
    'Anshu': 'anshu@example.com'
  });
  const [newEmployeeEmail, setNewEmployeeEmail] = useState('');
  const [editingEmployeeEmail, setEditingEmployeeEmail] = useState('');


  const getStatusBadgeClass = (label) => {
    if (!label) return 'badge-status-tech';
    const l = label.toLowerCase();
    if (l.includes('c-tech')) return 'badge-status-ctech';
    if (l.includes('id')) return 'badge-status-id';
    if (l.includes('gd')) return 'badge-status-gd';
    if (l.includes('qa') || l.includes('delivery')) return 'badge-status-qa-del';
    return 'badge-status-tech';
  };

  const isDraggingRef = useRef(false);
  const [isLoading, setIsLoading] = useState(true);

  // ============= EFFECT FOR FIREBASE SYNC =============
  useEffect(() => {
    const unsub = subscribeToAll({
      attendanceData: setData,
      persons: setPersons,
      employeeEmails: setEmployeeEmails,
      courses: setCourses,
      timelineData: setTimelineData,
      courseDetails: setCourseDetails,
      timelineOptions: setTimelineOptions,
      timelineDates: setTimelineDates,
      dashboardTodos: setTodoList,
      isLocked: setIsLocked,
      allUsers: (data) => {
        const userList = Object.values(data || {});
        setAllUsers(userList);
        // Also update the USERS_KEY in localStorage for authService compatibility
        localStorage.setItem('ams_v3_users', JSON.stringify(userList));
      }
    });
    const timeout = setTimeout(() => setIsLoading(false), 2000);
    return () => {
      unsub();
      clearTimeout(timeout);
    };
  }, []);

  useEffect(() => {
    if (!isLoading && persons.includes('Shakun')) {
      const updated = persons.map(p => p === 'Shakun' ? 'Shakun Sharma' : p);
      setPersons(updated);
      saveData('Allocation/persons', updated);

      const updatedEmails = { ...employeeEmails, 'Shakun Sharma': 'shakun.it@gmail.com' };
      setEmployeeEmails(updatedEmails);
      saveData('Allocation/employeeEmails', updatedEmails);
    }
  }, [isLoading, persons, employeeEmails]);

  // ============= EFFECT FOR SPLIT PANEL DRAGGING =============
  useEffect(() => {
    const handleGlobalMouseUp = () => {
      isDraggingRef.current = false;
      document.body.style.userSelect = 'auto';
      document.body.style.cursor = 'auto';
    };
    const handleGlobalMouseMove = (e) => {
      if (!isDraggingRef.current) return;
      const container = document.querySelector('.app-container');
      if (!container) return;
      const containerRect = container.getBoundingClientRect();
      const newLeftWidth = ((e.clientX - containerRect.left) / containerRect.width) * 100;
      if (newLeftWidth >= 20 && newLeftWidth <= 80) {
        setLeftWidth(newLeftWidth);
      }
    };
    window.addEventListener('mouseup', handleGlobalMouseUp);
    window.addEventListener('mousemove', handleGlobalMouseMove);
    return () => {
      window.removeEventListener('mouseup', handleGlobalMouseUp);
      window.removeEventListener('mousemove', handleGlobalMouseMove);
    };
  }, []);

  // Scroll to current date
  useEffect(() => {
    if (activeTab === 'timeline') {
      const scrollToCurrentDate = () => {
        const wrapper = document.querySelector('.timeline-matrix-wrapper');
        const currentDayHeader = document.querySelector('.today-header');
        const projectColumn = document.querySelector('.project-column-header');
        if (wrapper && currentDayHeader) {
          const stickyWidth = projectColumn ? projectColumn.offsetWidth : 220;
          wrapper.scrollLeft = currentDayHeader.offsetLeft - stickyWidth;
        }
      };
      setTimeout(scrollToCurrentDate, 300);
    }
  }, [activeTab, timelineDates.length]);

  // ============= HANDLERS =============
  const startEdit = (date, slot, person) => {
    const value = data[date]?.[slot]?.[person] || '';
    setEditValue(value);
    setEditing({ date, slot, person });
  };
  const saveEdit = () => {
    const newData = { ...data };
    if (!newData[editing.date]) newData[editing.date] = {};
    if (!newData[editing.date][editing.slot]) newData[editing.date][editing.slot] = {};
    newData[editing.date][editing.slot][editing.person] = editValue;
    setData(newData);
    saveData('Allocation/attendanceData', newData);
    setEditing(null);
  };
  const cancelEdit = () => setEditing(null);
  const deleteEntry = () => {
    const newData = { ...data };
    if (newData[editing.date]?.[editing.slot]?.[editing.person]) {
      delete newData[editing.date][editing.slot][editing.person];
      setData(newData);
      saveData('Allocation/attendanceData', newData);
    }
    setEditing(null);
  };

  const addNewCourse = () => {
    const name = newCourseName.trim();
    if (name && !courses.includes(name)) {
      const updated = [...courses, name];
      setCourses(updated);
      saveData('Allocation/courses', updated);

      if (newCourseDevDays) {
        updateCourseDetail(name, 'devDays', newCourseDevDays);
      }

      setNewCourseName('');
      setNewCourseDevDays('');
    }
  };
  const deleteCourse = (index) => {
    const updatedCourses = courses.filter((_, i) => i !== index);
    setCourses(updatedCourses);
    saveData('Allocation/courses', updatedCourses);
  };
  const startEditCourse = (index, courseName) => {
    setEditingCourseIndex(index);
    setEditingCourseName(courseName);
    setEditingCourseDevDays(courseDetails[courseName]?.devDays || 0);
  };
  const saveEditCourse = (index) => {
    const oldName = courses[index];
    const newName = editingCourseName.trim();
    if (newName && (newName === oldName || !courses.includes(newName))) {
      const updatedCourses = [...courses];
      updatedCourses[index] = newName;

      // Update course details
      const oldDetails = courseDetails[oldName] || {};
      const updatedDetails = { ...courseDetails };
      if (newName !== oldName) {
        updatedDetails[newName] = { ...oldDetails, devDays: editingCourseDevDays };
        delete updatedDetails[oldName];
      } else {
        updatedDetails[oldName] = { ...oldDetails, devDays: editingCourseDevDays };
      }
      setCourseDetails(updatedDetails);
      saveData('Dashboard/courseDetails', updatedDetails);

      // Update attendance data keys if name changed
      let newData = { ...data };
      if (newName !== oldName) {
        Object.keys(newData).forEach(date => {
          slots.forEach(slot => {
            if (newData[date][slot]) {
              Object.keys(newData[date][slot]).forEach(person => {
                if (newData[date][slot][person] === oldName) {
                  newData[date][slot][person] = newName;
                }
              });
            }
          });
        });
      }

      // Update timeline data keys if name changed
      let newTimelineData = { ...timelineData };
      if (newName !== oldName && newTimelineData[oldName]) {
        newTimelineData[newName] = newTimelineData[oldName];
        delete newTimelineData[oldName];
      }

      setCourses(updatedCourses);
      setData(newData);
      setTimelineData(newTimelineData);

      saveData('Allocation/courses', updatedCourses);
      saveData('Allocation/attendanceData', newData);
      saveData('Timeline/data', newTimelineData);

      setEditingCourseIndex(null);
    }
  };
  const cancelEditCourse = () => setEditingCourseIndex(null);

  const addNewEmployee = () => {
    if (newEmployeeName.trim()) {
      const name = newEmployeeName.trim();
      const updated = [...persons, name];
      const updatedEmails = { ...employeeEmails, [name]: newEmployeeEmail.trim() || `${name.toLowerCase()}@example.com` };
      
      setPersons(updated);
      setEmployeeEmails(updatedEmails);
      
      saveData('Allocation/persons', updated);
      saveData('Allocation/employeeEmails', updatedEmails);
      
      setNewEmployeeName('');
      setNewEmployeeEmail('');
    }
  };

  const startEditEmployee = (index, name) => {
    setEditingEmployeeIndex(index);
    setEditingEmployeeName(name);
    setEditingEmployeeEmail(employeeEmails[name] || '');
  };

  const saveEditEmployee = (index) => {
    const oldName = persons[index];
    const newName = editingEmployeeName.trim();
    if (newName) {
      const updatedPersons = [...persons];
      updatedPersons[index] = newName;

      // Update emails
      const updatedEmails = { ...employeeEmails };
      const email = editingEmployeeEmail.trim();
      delete updatedEmails[oldName];
      updatedEmails[newName] = email;
      setEmployeeEmails(updatedEmails);

      // Update attendance data keys if name changed
      let newData = { ...data };
      if (newName !== oldName) {
        Object.keys(newData).forEach(date => {
          Object.keys(newData[date] || {}).forEach(slot => {
            if (newData[date][slot] && newData[date][slot][oldName]) {
              newData[date][slot][newName] = newData[date][slot][oldName];
              delete newData[date][slot][oldName];
            }
          });
        });
      }

      setPersons(updatedPersons);
      setData(newData);
      
      saveData('Allocation/persons', updatedPersons);
      saveData('Allocation/employeeEmails', updatedEmails);
      saveData('Allocation/attendanceData', newData);
      
      setEditingEmployeeIndex(null);
    }
  };
  const deleteEmployee = (index) => {
    const name = persons[index];
    const updatedPersons = persons.filter((_, i) => i !== index);
    setPersons(updatedPersons);

    const updatedEmails = { ...employeeEmails };
    delete updatedEmails[name];
    setEmployeeEmails(updatedEmails);

    saveData('Allocation/persons', updatedPersons);
    saveData('Allocation/employeeEmails', updatedEmails);
  };

  const cancelEditEmployee = () => setEditingEmployeeIndex(null);

  const toggleLock = () => {
    const nextLocked = !isLocked;
    setIsLocked(nextLocked);
    saveData('Allocation/isLocked', nextLocked);
  };

  const addPastTimelineDate = () => {
    const firstDateStr = timelineDates.length > 0 ? timelineDates[0] : today;
    const prevDate = new Date(firstDateStr);
    prevDate.setDate(prevDate.getDate() - 1);
    const newDateStr = prevDate.toISOString().split('T')[0];
    if (!timelineDates.includes(newDateStr)) {
      const updated = [newDateStr, ...timelineDates];
      setTimelineDates(updated);
      saveData('Timeline/dates', updated);
    }
  };
  const addTimelineDate = () => {
    const lastDateStr = timelineDates.length > 0 ? timelineDates[timelineDates.length - 1] : today;
    const nextDate = new Date(lastDateStr);
    nextDate.setDate(nextDate.getDate() + 1);
    const newDateStr = nextDate.toISOString().split('T')[0];
    if (!timelineDates.includes(newDateStr)) {
      const updated = [...timelineDates, newDateStr];
      setTimelineDates(updated);
      saveData('Timeline/dates', updated);
    }
  };
  const addTimelineDatePast = () => addPastTimelineDate();

  const handleUpdateTimelineData = async () => {
    if (!selectedRemoveDate) return;
    const index = timelineDates.indexOf(selectedRemoveDate);
    if (index === -1) return;
    const newTimelineDates = timelineDates.slice(0, index);
    const datesToRemove = timelineDates.slice(index);
    const newTimelineData = { ...timelineData };
    Object.keys(newTimelineData).forEach(course => {
      datesToRemove.forEach(d => {
        if (newTimelineData[course] && newTimelineData[course][d]) delete newTimelineData[course][d];
      });
    });
    setTimelineData(newTimelineData);
    setTimelineDates(newTimelineDates);
    saveData('Timeline/data', newTimelineData);
    saveData('Timeline/dates', newTimelineDates);
    setShowRemoveDateModal(false);
    setSelectedRemoveDate('');
  };

  const addNewTimelineOption = () => {
    if (newOptionValue.trim() && newOptionLabel.trim()) {
      if (!timelineOptions.some(opt => opt.value === newOptionValue.trim())) {
        const updated = [...timelineOptions, { value: newOptionValue.trim(), label: newOptionLabel.trim() }];
        setTimelineOptions(updated);
        saveData('Timeline/options', updated);
        setNewOptionValue('');
        setNewOptionLabel('');
      }
    }
  };
  const deleteTimelineOption = (index) => {
    const updated = timelineOptions.filter((_, i) => i !== index);
    setTimelineOptions(updated);
    saveData('Timeline/options', updated);
  };
  const startEditTimelineOption = (index, option) => {
    setEditingOptionIndex(index);
    setEditingOptionValue(option.value);
    setEditingOptionLabel(option.label);
  };
  const saveEditTimelineOption = (index) => {
    if (editingOptionValue.trim() && editingOptionLabel.trim()) {
      const updated = [...timelineOptions];
      updated[index] = { value: editingOptionValue.trim(), label: editingOptionLabel.trim() };
      setTimelineOptions(updated);
      saveData('Timeline/options', updated);
      setEditingOptionIndex(null);
    }
  };
  const cancelEditTimelineOption = () => setEditingOptionIndex(null);

  const handleMouseDown = (e) => {
    e.preventDefault();
    isDraggingRef.current = true;
    document.body.style.userSelect = 'none';
    document.body.style.cursor = 'col-resize';
  };

  const addNewDate = () => {
    const dates = Object.keys(data).sort();
    const lastDate = dates.length > 0 ? dates[dates.length - 1] : today;
    const nextDate = new Date(lastDate);
    nextDate.setDate(nextDate.getDate() + 1);
    const dateStr = nextDate.toISOString().split('T')[0];
    const newData = { ...data };
    if (!newData[dateStr]) {
      newData[dateStr] = {};
      slots.forEach(slot => { newData[dateStr][slot] = {}; });
    }
    let updatedTimelineDates = timelineDates;
    if (!timelineDates.includes(dateStr)) {
      updatedTimelineDates = [...timelineDates, dateStr].sort();
      setTimelineDates(updatedTimelineDates);
      saveData('Timeline/dates', updatedTimelineDates);
    }
    setData(newData);
    saveData('Allocation/attendanceData', newData);
  };

  const handleSendEmails = () => {
    setShowEmailModal(true);
  };

  const triggerMailto = (person, tasks) => {
    const email = employeeEmails[person] || '';
    const subject = encodeURIComponent(`Your Assigned Tasks for Today - ${new Date(today).toLocaleDateString()}`);
    const body = encodeURIComponent(`Hi ${person},\n\nHere are your assigned tasks for today:\n\n${tasks.join('\n')}\n\nBest regards,\nAllocation Team`);
    window.location.href = `mailto:${email}?subject=${subject}&body=${body}`;
  };

  const addPastAllocationDate = () => {
    const dates = Object.keys(data).sort();
    const firstDateStr = dates.length > 0 ? dates[0] : today;
    const prevDate = new Date(firstDateStr);
    prevDate.setDate(prevDate.getDate() - 1);
    const dateStr = prevDate.toISOString().split('T')[0];
    const newData = { ...data };
    if (!newData[dateStr]) {
      newData[dateStr] = {};
      slots.forEach(slot => { newData[dateStr][slot] = {}; });
    }
    let updatedTimelineDates = timelineDates;
    if (!timelineDates.includes(dateStr)) {
      updatedTimelineDates = [dateStr, ...timelineDates].sort();
      setTimelineDates(updatedTimelineDates);
      saveData('Timeline/dates', updatedTimelineDates);
    }
    setData(newData);
    saveData('Allocation/attendanceData', newData);
  };

  const handleUpdateAllocationData = () => {
    if (!selectedRemoveAllocDate) return;
    const dates = Object.keys(data).sort();
    const index = dates.indexOf(selectedRemoveAllocDate);
    if (index === -1) return;
    const datesToRemove = dates.slice(index);
    const newData = { ...data };
    datesToRemove.forEach(d => { delete newData[d]; });
    const newTimelineDates = timelineDates.filter(d => !datesToRemove.includes(d));
    const newTimelineData = { ...timelineData };
    Object.keys(newTimelineData).forEach(course => {
      datesToRemove.forEach(d => { if (newTimelineData[course] && newTimelineData[course][d]) delete newTimelineData[course][d]; });
    });
    setData(newData);
    setTimelineDates(newTimelineDates);
    setTimelineData(newTimelineData);
    saveData('Allocation/attendanceData', newData);
    saveData('Timeline/dates', newTimelineDates);
    saveData('Timeline/data', newTimelineData);
    setShowRemoveAllocDateModal(false);
    setSelectedRemoveAllocDate('');
  };

  const updateTimelineCell = (course, dateStr, val) => {
    const newData = {
      ...timelineData,
      [course]: { ...(timelineData[course] || {}), [dateStr]: val }
    };
    setTimelineData(newData);
    saveData('Timeline/data', newData);
  };

  const handleTodoChange = (id, field, value) => {
    const newList = todoList.map(todo => todo.id === id ? { ...todo, [field]: value } : todo);
    setTodoList(newList);
    saveData('Dashboard/todos', newList);
  };

  const updateCourseDetail = (course, field, value) => {
    const updated = {
      ...courseDetails,
      [course]: { ...(courseDetails[course] || {}), [field]: value }
    };
    setCourseDetails(updated);
    saveData('Dashboard/courseDetails', updated);
  };

  const exportToExcel = () => {
    const wsData = [];
    wsData.push(['Date', 'Time Slot', ...persons]);
    Object.keys(data).sort().forEach(date => {
      slots.forEach(slot => {
        const row = [date, slot];
        persons.forEach(person => { row.push(data[date]?.[slot]?.[person] || ''); });
        wsData.push(row);
      });
    });
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Attendance');
    XLSX.writeFile(wb, 'attendance.xlsx');
  };

  // ============= RENDER MODALS =============
  const renderEdit = () => (
    <div className="modal-overlay" onClick={() => setEditing(null)}>
      <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '400px' }} onClick={e => e.stopPropagation()}>
        <div className="modal-header-modern">
          <h3>Edit Assignment</h3>
          <button className="close-x" onClick={() => setEditing(null)}><X size={20} /></button>
        </div>

        <div style={{ padding: '30px 24px 10px' }}>
          <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '10px', color: '#64748b' }}>Select Course or Status</label>
          <select
            value={editValue}
            onChange={e => setEditValue(e.target.value)}
            className="edit-input"
            autoFocus
            style={{
              height: '45px',
              fontSize: '14px',
              color: '#1e293b',
              width: '100%'
            }}
          >
            <option value="">Select a course</option>
            {courses.map(course => <option key={course} value={course}>{course}</option>)}
            <option value="Leave">Leave</option>
          </select>
        </div>

        <div style={{ padding: '0 24px 30px' }}>
          <div className="modal-buttons" style={{ display: 'flex', gap: '12px', marginTop: '10px' }}>
            <button className="save-btn" style={{ flex: 1, padding: '12px' }} onClick={saveEdit}>Save</button>
            <button className="cancel-btn" style={{ flex: 1, padding: '12px', backgroundColor: '#fff1f0', color: '#ff4d4f', border: '1px solid #ffccc7' }} onClick={deleteEntry}>Remove</button>
          </div>
        </div>
      </div>
    </div>
  );

  const renderAddCourse = () => (
    <div className="modal-overlay" onClick={() => setShowAddCourse(false)}>
      <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '600px' }} onClick={e => e.stopPropagation()}>
        <div className="modal-header-modern">
          <h3>Manage Courses & Development Days</h3>
          <button className="close-x" onClick={() => setShowAddCourse(false)}><X size={20} /></button>
        </div>

        <div className="modal-table-container" style={{ padding: '0 20px', maxHeight: '400px', overflowY: 'auto' }}>
          <table className="timeline-options-table">
            <thead>
              <tr>
                <th style={{ width: '50%', textAlign: 'left' }}>COURSE NAME</th>
                <th style={{ width: '30%', textAlign: 'center' }}>DEV DAYS</th>
                <th style={{ width: '20%', textAlign: 'center' }}>ACTIONS</th>
              </tr>
            </thead>
            <tbody>
              {courses.map((course, index) => (
                <tr key={index}>
                  <td>
                    {editingCourseIndex === index ? (
                      <input type="text" value={editingCourseName} onChange={e => setEditingCourseName(e.target.value)} className="edit-input-inline" autoFocus />
                    ) : (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                        <span className="option-label" style={{ fontWeight: 700, color: '#002060' }}>{course}</span>
                        <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 500 }}>
                          {course.split('|')[1]?.trim() || ''}
                        </div>
                      </div>
                    )}
                </td>
                <td style={{ textAlign: 'center' }}>
                    {editingCourseIndex === index ? (
                      <input
                        type="number"
                        value={editingCourseDevDays}
                        onChange={e => setEditingCourseDevDays(e.target.value)}
                        className="edit-input-inline"
                        style={{ textAlign: 'center', width: '80px' }}
                      />
                    ) : (
                      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center' }}>
                        <span style={{ fontWeight: 700, color: '#002060', fontSize: '15px' }}>{courseDetails[course]?.devDays || 0}d</span>
                        <div style={{ fontSize: '10px', color: '#94a3b8', marginTop: '2px', whiteSpace: 'nowrap' }}>
                          A:{( (courseDetails[course]?.devDays || 0) * 0.7 ).toFixed(1)} | 
                          B:{( (courseDetails[course]?.devDays || 0) * 0.2 ).toFixed(1)} | 
                          G:{( (courseDetails[course]?.devDays || 0) * 0.1 ).toFixed(1)}
                        </div>
                      </div>
                    )}
                  </td>
                  <td className="col-actions">
                    {editingCourseIndex === index ? (
                      <div className="action-btns-inline">
                        <button onClick={() => saveEditCourse(index)}><Check size={16} strokeWidth={1.2} color="#107c10" /></button>
                        <button onClick={cancelEditCourse}><X size={16} strokeWidth={1.2} color="#ef4444" /></button>
                      </div>
                    ) : (
                      <div className="action-btns-inline">
                        <button onClick={() => startEditCourse(index, course)}><Pencil size={16} /></button>
                        <button className="del-btn" onClick={() => deleteCourse(index)}><Trash2 size={16} /></button>
                      </div>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="add-status-footer" style={{ padding: '20px', background: '#f8fafc', borderTop: '1px solid #e2e8f0', borderRadius: '0 0 12px 12px' }}>
          <div style={{ display: 'flex', gap: '10px', width: '100%' }}>
            <input
              type="text"
              value={newCourseName}
              onChange={e => setNewCourseName(e.target.value)}
              placeholder="Course name"
              style={{ flex: 2, padding: '10px', borderRadius: '8px', border: '1px solid #cbd5e1' }}
            />
            <input
              type="number"
              value={newCourseDevDays}
              onChange={e => setNewCourseDevDays(e.target.value)}
              placeholder="Days"
              style={{ flex: 1, padding: '10px', borderRadius: '8px', border: '1px solid #cbd5e1', textAlign: 'center' }}
              onKeyPress={e => e.key === 'Enter' && addNewCourse()}
            />
            <button className="add-btn-modern" onClick={addNewCourse}>Add Course</button>
          </div>
        </div>
      </div>
    </div>
  );

  const renderManageEmployees = () => (
    <div className="modal-overlay" onClick={() => setShowManageEmployees(false)}>
      <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '500px' }} onClick={e => e.stopPropagation()}>
        <div className="modal-header-modern">
          <h3>Manage Employees</h3>
          <button className="close-x" onClick={() => setShowManageEmployees(false)}><X size={20} /></button>
        </div>

        <div className="modal-table-container" style={{ padding: '0 20px' }}>
          <table className="timeline-options-table">
            <thead>
              <tr>
                <th style={{ width: '40%' }}>NAME</th>
                <th style={{ width: '40%' }}>EMAIL</th>
                <th style={{ width: '20%', textAlign: 'center' }}>ACTIONS</th>
              </tr>
            </thead>
            <tbody>
              {persons.map((person, index) => (
                <tr key={index}>
                  <td>
                    {editingEmployeeIndex === index ? (
                      <input
                        type="text"
                        value={editingEmployeeName}
                        onChange={e => setEditingEmployeeName(e.target.value)}
                        className="edit-input-inline"
                        autoFocus
                      />
                    ) : (
                      <span className="option-label">{person}</span>
                    )}
                  </td>
                  <td>
                    {editingEmployeeIndex === index ? (
                      <input
                        type="text"
                        value={editingEmployeeEmail}
                        onChange={e => setEditingEmployeeEmail(e.target.value)}
                        className="edit-input-inline"
                        placeholder="Email address"
                      />
                    ) : (
                      <span className="option-label" style={{ opacity: 0.6, fontSize: '13px' }}>{employeeEmails[person]}</span>
                    )}
                  </td>
                  <td className="col-actions">
                    {editingEmployeeIndex === index ? (
                      <div className="action-btns-inline">
                        <button onClick={() => saveEditEmployee(index)}><Check size={16} strokeWidth={1.2} color="#107c10" /></button>
                        <button onClick={cancelEditEmployee}><X size={16} strokeWidth={1.2} color="#ef4444" /></button>
                      </div>
                    ) : (
                      <div className="action-btns-inline">
                        <button onClick={() => startEditEmployee(index, person)}><Pencil size={16} /></button>
                        <button className="del-btn" onClick={() => deleteEmployee(index)}><Trash2 size={16} /></button>
                      </div>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="add-status-footer" style={{ padding: '20px', background: '#f8fafc', borderTop: '1px solid #e2e8f0', borderRadius: '0 0 12px 12px' }}>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', width: '100%' }}>
            <div style={{ display: 'flex', gap: '10px' }}>
              <input
                type="text"
                value={newEmployeeName}
                onChange={e => setNewEmployeeName(e.target.value)}
                placeholder="Name"
                style={{ flex: 1, padding: '10px', borderRadius: '8px', border: '1px solid #cbd5e1' }}
              />
              <input
                type="text"
                value={newEmployeeEmail}
                onChange={e => setNewEmployeeEmail(e.target.value)}
                placeholder="Email"
                style={{ flex: 1, padding: '10px', borderRadius: '8px', border: '1px solid #cbd5e1' }}
              />
            </div>
            <button className="add-btn-modern" onClick={addNewEmployee} style={{ width: '100%' }}>Add New Employee</button>
          </div>
        </div>
      </div>
    </div>
  );

  const renderManageTimelineOptions = () => (
    <div className="modal-overlay">
      <div className="modal-content timeline-options-modal-v2">
        <div className="modal-header-modern">
          <h3>Manage Timeline Statuses</h3>
          <button className="close-x" onClick={() => setShowManageTimelineOptions(false)}>✕</button>
        </div>

        <div className="status-grid-header">
          <div className="header-col">Abbreviation</div>
          <div className="header-col">Full Description</div>
        </div>

        <div className="status-scroll-area">
          <table className="status-management-table">
            <tbody>
              {timelineOptions.map((option, index) => {
                const isGreen = option.value.includes('CT | D');
                const isHoliday = option.value === 'Holiday';

                return (
                  <tr key={index} className={`${isGreen ? 'row-green' : ''} ${isHoliday ? 'row-holiday' : ''}`}>
                    <td className="col-abbrev">
                      {editingOptionIndex === index ? (
                        <input type="text" value={editingOptionValue} onChange={e => setEditingOptionValue(e.target.value)} className="inline-edit-input" autoFocus />
                      ) : (
                        <strong>{option.value}</strong>
                      )}
                    </td>
                    <td className="col-label">
                      {editingOptionIndex === index ? (
                        <input type="text" value={editingOptionLabel} onChange={e => setEditingOptionLabel(e.target.value)} className="inline-edit-input" />
                      ) : (
                        <span>{option.label}</span>
                      )}
                    </td>
                    <td className="col-actions">
                      {editingOptionIndex === index ? (
                        <div className="action-btns-inline">
                          <button onClick={() => saveEditTimelineOption(index)}><Check size={16} strokeWidth={1.2} color="#64748b" /></button>
                          <button onClick={cancelEditTimelineOption}><X size={16} strokeWidth={1.2} color="#64748b" /></button>
                        </div>
                      ) : (
                        <div className="action-btns-inline">
                          <button onClick={() => startEditTimelineOption(index, option)}>✎</button>
                          <button className="del-btn" onClick={() => deleteTimelineOption(index)}>🗑</button>
                        </div>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        <div className="add-status-footer">
          <input type="text" value={newOptionValue} onChange={e => setNewOptionValue(e.target.value)} placeholder="Abbrev" />
          <input type="text" value={newOptionLabel} onChange={e => setNewOptionLabel(e.target.value)} placeholder="Description" />
          <button className="add-btn-modern" onClick={addNewTimelineOption}>Add Status</button>
        </div>
      </div>
    </div>
  );

  const renderRemoveDateModal = () => (
    <div className="modal-overlay" onClick={() => setShowRemoveDateModal(false)}>
      <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '400px' }} onClick={e => e.stopPropagation()}>
        <div className="modal-header-modern">
          <h3>Remove Timeline Date</h3>
          <button className="close-x" onClick={() => setShowRemoveDateModal(false)}><X size={20} /></button>
        </div>

        <div style={{ padding: '24px' }}>
          <p style={{ color: '#ef4444', fontSize: '13px', fontWeight: 600, marginBottom: '20px' }}>
            Warning: This will remove the selected date and ALL subsequent dates.
          </p>
          <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '8px', color: '#64748b' }}>Select Date to Start Removal</label>
          <select value={selectedRemoveDate} onChange={(e) => setSelectedRemoveDate(e.target.value)} className="edit-input">
            <option value="">Select a date...</option>
            {timelineDates.map(d => {
              const formatted = new Date(d).toLocaleDateString('en-GB', { day: '2-digit', month: '2-digit', year: 'numeric' }).replace(/\//g, '-');
              return <option key={d} value={d}>{formatted}</option>;
            })}
          </select>

          <div className="modal-buttons" style={{ marginTop: '25px' }}>
            <button className="save-btn" onClick={handleUpdateTimelineData} disabled={!selectedRemoveDate} style={{ background: '#ef4444' }}>Remove</button>
            <button className="cancel-btn" onClick={() => { setShowRemoveDateModal(false); setSelectedRemoveDate(''); }}>Cancel</button>
          </div>
        </div>
      </div>
    </div>
  );

  const renderRemoveAllocDateModal = () => (
    <div className="modal-overlay" onClick={() => setShowRemoveAllocDateModal(false)}>
      <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '400px' }} onClick={e => e.stopPropagation()}>
        <div className="modal-header-modern">
          <h3>Remove Allocation Date</h3>
          <button className="close-x" onClick={() => setShowRemoveAllocDateModal(false)}><X size={20} /></button>
        </div>

        <div style={{ padding: '24px' }}>
          <p style={{ color: '#ef4444', fontSize: '13px', fontWeight: 600, marginBottom: '20px' }}>
            Warning: This will remove the selected date and ALL subsequent dates.
          </p>
          <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '8px', color: '#64748b' }}>Select Date to Start Removal</label>
          <select value={selectedRemoveAllocDate} onChange={(e) => setSelectedRemoveAllocDate(e.target.value)} className="edit-input">
            <option value="">Select a date...</option>
            {Object.keys(data).sort().map(d => {
              const formatted = new Date(d).toLocaleDateString('en-GB', { day: '2-digit', month: '2-digit', year: 'numeric' }).replace(/\//g, '-');
              return <option key={d} value={d}>{formatted}</option>;
            })}
          </select>

          <div className="modal-buttons" style={{ marginTop: '25px' }}>
            <button className="save-btn" onClick={handleUpdateAllocationData} disabled={!selectedRemoveAllocDate} style={{ background: '#ef4444' }}>Remove</button>
            <button className="cancel-btn" onClick={() => { setShowRemoveAllocDateModal(false); setSelectedRemoveAllocDate(''); }}>Cancel</button>
          </div>
        </div>
      </div>
    </div>
  );

  // ============= CALCULATIONS FOR VIEW =============
  const todayIndex = timelineDates.indexOf(today);

  const sortedCourses = [...courses].sort((a, b) => {
    const aHasData = Object.keys(timelineData[a] || {}).some(date => timelineData[a][date]);
    const bHasData = Object.keys(timelineData[b] || {}).some(date => timelineData[b][date]);
    if (aHasData && !bHasData) return -1;
    if (!aHasData && bHasData) return 1;
    return 0;
  });

  const isWeekend = (dateStr) => {
    const d = new Date(dateStr);
    const day = d.getUTCDay();
    return day === 0 || day === 6;
  };

  let filterDate = today;
  if (isWeekend(today)) {
    const d = new Date(today);
    const day = d.getUTCDay();
    const daysToAdd = day === 6 ? 2 : 1; // Sat -> Mon (+2), Sun -> Mon (+1)
    d.setUTCDate(d.getUTCDate() + daysToAdd);
    filterDate = d.toISOString().split('T')[0];
  }

  const filteredDashboardCourses = sortedCourses.filter(course => timelineData[course]?.[filterDate]);
  const dashboardDisplayDate = filterDate;

  // Generate a continuous range of dates for the Allocation tab to avoid gaps
  const rawDates = Object.keys(data);
  let allDatesInRange = [...rawDates];
  if (rawDates.length > 0) {
    const sortedRaw = [...rawDates].sort();
    const minD = new Date(sortedRaw[0]);
    const maxD = new Date(sortedRaw[sortedRaw.length - 1]);
    const todayObj = new Date(today);

    // Range covers min date, max date, and today
    const start = new Date(Math.min(minD, todayObj));
    const end = new Date(Math.max(maxD, todayObj));

    const filled = [];
    let curr = new Date(start);
    while (curr <= end) {
      filled.push(curr.toISOString().split('T')[0]);
      curr.setUTCDate(curr.getUTCDate() + 1);
    }
    allDatesInRange = filled;
  } else if (!allDatesInRange.includes(today)) {
    allDatesInRange.push(today);
  }

  const sortedDates = allDatesInRange.sort((a, b) => {
    if (a === today) return -1;
    if (b === today) return 1;
    return b.localeCompare(a);
  });

  const filteredPersons = useMemo(() => {
    return persons.filter(p => !filterPerson || p.toLowerCase().includes(filterPerson.toLowerCase()));
  }, [persons, filterPerson]);

  const [draggedPersonIndex, setDraggedPersonIndex] = useState(null);

  const handleDragStart = (index) => {
    setDraggedPersonIndex(index);
  };

  const handleDragOver = (e) => {
    e.preventDefault();
  };

  const handleDrop = (index) => {
    if (draggedPersonIndex === null) return;
    const updated = [...persons];
    const [moved] = updated.splice(draggedPersonIndex, 1);
    updated.splice(index, 0, moved);
    setPersons(updated);
    saveData('Allocation/persons', updated);
    setDraggedPersonIndex(null);
  };
  const renderEmployees = () => {
    return (
      <div className="employees-view-container" style={{ padding: '20px' }}>
        <div className="section-header" style={{ marginBottom: '20px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <h3 className="section-title">Team Management</h3>
          <button className="add-btn-modern" onClick={() => setShowManageEmployees(true)}>
            <Users size={18} /> Manage Team
          </button>
        </div>

        <div className="employee-grid" style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(350px, 1fr))', gap: '20px' }}>
          {persons.map((person, index) => {
            let totalTasks = 0;
            let currentTask = '-';
            Object.keys(data).forEach(date => {
              slots.forEach(slot => {
                if (data[date]?.[slot]?.[person]) {
                  totalTasks++;
                  if (date === today) currentTask = data[date][slot][person];
                }
              });
            });

            return (
              <div 
                key={person} 
                className="employee-card" 
                draggable
                onDragStart={() => handleDragStart(index)}
                onDragOver={handleDragOver}
                onDrop={() => handleDrop(index)}
                style={{ 
                  background: 'white', 
                  borderRadius: '15px', 
                  padding: '20px', 
                  boxShadow: '0 4px 6px -1px rgba(0,0,0,0.1)', 
                  border: '1px solid #e2e8f0',
                  cursor: 'move',
                  opacity: draggedPersonIndex === index ? 0.5 : 1,
                  transition: 'all 0.2s ease'
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', gap: '15px', marginBottom: '15px', position: 'relative' }}>
                  <div className="user-avatar" style={{ width: '50px', height: '50px', borderRadius: '12px', background: '#e0e7ff', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#4338ca', fontWeight: 700, fontSize: '20px' }}>
                    {person.charAt(0)}
                  </div>
                  <div style={{ flex: 1 }}>
                    <h4 style={{ margin: 0, fontSize: '18px', color: '#002060' }}>{person}</h4>
                    <p style={{ margin: 0, fontSize: '13px', color: '#64748b' }}>{employeeEmails[person] || 'no email'}</p>
                  </div>
                  <div style={{ display: 'flex', gap: '8px' }}>
                    <button 
                      onClick={() => {
                        setShowManageEmployees(true);
                        startEditEmployee(index, person);
                      }}
                      style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#64748b', padding: '5px' }}
                      title="Edit Employee"
                    >
                      <Pencil size={16} />
                    </button>
                    <button 
                      onClick={() => deleteEmployee(index)}
                      style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#ef4444', padding: '5px' }}
                      title="Delete Employee"
                    >
                      <Trash2 size={16} />
                    </button>
                  </div>
                </div>

                <div className="employee-stats" style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '15px' }}>
                  <div style={{ background: '#f8fafc', padding: '12px', borderRadius: '10px' }}>
                    <div style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Total Units</div>
                    <div style={{ fontSize: '20px', fontWeight: 700, color: '#002060' }}>{totalTasks}</div>
                  </div>
                  <div style={{ background: '#f8fafc', padding: '12px', borderRadius: '10px' }}>
                    <div style={{ fontSize: '11px', color: '#64748b', textTransform: 'uppercase', fontWeight: 600 }}>Today's Task</div>
                    <div style={{ fontSize: '14px', fontWeight: 600, color: currentTask !== '-' ? '#107c10' : '#64748b', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                      {currentTask}
                    </div>
                  </div>
                </div>

                <div style={{ marginTop: '15px' }}>
                  <button 
                    className="add-btn-modern" 
                    style={{ width: '100%', background: '#fff', border: '1px solid #002060', color: '#002060', fontSize: '13px', fontWeight: 700 }}
                    onClick={() => setShowEmailModal(true)}
                  >
                    <Mail size={14} style={{ marginRight: '8px' }} /> Send Task Email
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    );
  };

  const renderReports = () => {
    const reportData = (() => {
      const isProductive = (val, dateStr) => {
        if (!val) return false;
        const vLow = val.toLowerCase();
        const d = new Date(dateStr);
        const day = d.getUTCDay();
        const isWeekend = day === 0 || day === 6;

        const isExcluded = vLow.includes('leave') ||
          vLow.includes('holiday') ||
          vLow.includes('absent') ||
          vLow.includes('off') ||
          vLow === 'h' ||
          vLow === 'l' ||
          vLow === 'we' ||
          isWeekend;
        return !isExcluded;
      };

      // Project Days & Phases Calculation
      const projectDaysData = courses.map(course => {
        let hours = 0;
        Object.keys(data).forEach(date => {
          slots.forEach(slot => {
            persons.forEach(person => {
              const val = data[date]?.[slot]?.[person];
              if (val === course && isProductive(val, date)) hours += 2;
            });
          });
        });

        const totalDevDays = parseFloat(courseDetails[course]?.devDays || 0);
        const usedDays = hours / 8;
        const balanceDays = Math.max(0, totalDevDays - usedDays);

        // Phase Targets (70/20/10)
        const alphaTarget = totalDevDays * 0.7;
        const betaTarget = totalDevDays * 0.2;
        const goldTarget = totalDevDays * 0.1;

        return {
          name: course.split('|')[0].trim(),
          fullName: course,
          totalDevDays,
          usedDays,
          balanceDays,
          alpha: alphaTarget,
          beta: betaTarget,
          gold: goldTarget,
          completion: totalDevDays > 0 ? (usedDays / totalDevDays) * 100 : 0
        };
      }).filter(p => p.totalDevDays > 0 || p.usedDays > 0);

      // Aggregates
      const totalProjectDays = projectDaysData.reduce((acc, curr) => acc + curr.totalDevDays, 0);
      const totalUsedDays = projectDaysData.reduce((acc, curr) => acc + curr.usedDays, 0);
      const totalBalanceDays = projectDaysData.reduce((acc, curr) => acc + curr.balanceDays, 0);

      // Resource Utilization (Monthly)
      const allDates = Object.keys(data).sort();
      const monthsMap = {};
      const startMonth = new Date();
      startMonth.setUTCDate(1);

      allDates.forEach(dateStr => {
        const d = new Date(dateStr);
        const monthKey = d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });
        if (!monthsMap[monthKey]) {
          monthsMap[monthKey] = { month: monthKey };
          persons.forEach(p => monthsMap[monthKey][p] = 0);
        }
        slots.forEach(slot => {
          persons.forEach(person => {
            const val = data[dateStr]?.[slot]?.[person];
            if (isProductive(val, dateStr)) monthsMap[monthKey][person] += 0.25; // 2 hrs = 0.25 days
          });
        });
      });

      const monthlyResourceData = [];
      for (let i = 0; i < reportRange; i++) {
        const d = new Date(startMonth);
        d.setUTCMonth(startMonth.getUTCMonth() + i);
        const monthKey = d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });
        
        const monthData = monthsMap[monthKey] || { month: monthKey, ...Object.fromEntries(persons.map(p => [p, 0])) };
        monthData.capacity = 28; // Default to 28 days as requested
        
        monthlyResourceData.push(monthData);
      }

      // Timeline Trend (Daily Days)
      const sortedDates = Object.keys(data).sort();
      const last14Dates = sortedDates.slice(-14);
      const timelineDaysTrend = last14Dates.map(d => {
        let hrs = 0;
        slots.forEach(slot => {
          persons.forEach(person => {
            const val = data[d]?.[slot]?.[person];
            if (isProductive(val, d)) hrs += 2;
          });
        });
        return { date: d.split('-').slice(1).join('/'), days: hrs / 8 };
      });

      const COLORS = ['#002060', '#107c10', '#7c3aed', '#ea580c', '#0078d4', '#64748b'];

      return { projectDaysData, totalProjectDays, totalUsedDays, totalBalanceDays, monthlyResourceData, timelineDaysTrend, COLORS };
    })();

    return (
      <div className="reports-container" style={{ padding: '0 10px 40px 10px', width: '100%' }}>
        {/* Summary Stats */}
        <div className="stats-grid" style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: '20px', marginBottom: '30px' }}>
          <div className="stat-card-v2" style={{ background: '#fff', padding: '24px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ color: '#64748b', fontSize: '13px', fontWeight: 600, marginBottom: '8px', textTransform: 'uppercase' }}>Total Project Days</div>
            <div style={{ fontSize: reportData.totalProjectDays >= 100 ? '22px' : '28px', fontWeight: 800, color: '#002060', transition: 'font-size 0.2s ease' }}>
              {reportData.totalProjectDays.toFixed(1)} {reportData.totalProjectDays <= 1 ? 'Day' : 'Days'}
            </div>
          </div>
          <div className="stat-card-v2" style={{ background: '#fff', padding: '24px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ color: '#64748b', fontSize: '13px', fontWeight: 600, marginBottom: '8px', textTransform: 'uppercase' }}>Used Days</div>
            <div style={{ fontSize: reportData.totalUsedDays >= 100 ? '22px' : '28px', fontWeight: 800, color: '#107c10', transition: 'font-size 0.2s ease' }}>
              {reportData.totalUsedDays.toFixed(1)} {reportData.totalUsedDays <= 1 ? 'Day' : 'Days'}
            </div>
          </div>
          <div className="stat-card-v2" style={{ background: '#fff', padding: '24px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ color: '#64748b', fontSize: '13px', fontWeight: 600, marginBottom: '8px', textTransform: 'uppercase' }}>Balance Days</div>
            <div style={{ fontSize: reportData.totalBalanceDays >= 100 ? '22px' : '28px', fontWeight: 800, color: '#ea580c', transition: 'font-size 0.2s ease' }}>
              {reportData.totalBalanceDays.toFixed(1)} {reportData.totalBalanceDays <= 1 ? 'Day' : 'Days'}
            </div>
          </div>
          <div className="stat-card-v2" style={{ background: '#fff', padding: '24px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ color: '#64748b', fontSize: '13px', fontWeight: 600, marginBottom: '8px', textTransform: 'uppercase' }}>Completion Avg</div>
            <div style={{ fontSize: '28px', fontWeight: 800, color: '#7c3aed' }}>
              {reportData.totalProjectDays > 0 ? ((reportData.totalUsedDays / reportData.totalProjectDays) * 100).toFixed(1) : 0}%
            </div>
          </div>
        </div>

        {/* Phase-wise Project Progress */}
        <div className="report-card" style={{ background: '#fff', padding: '32px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)', marginBottom: '30px' }}>
          <h3 style={{ marginBottom: '24px', fontSize: '18px', fontWeight: 700, color: '#002060' }}>Project Phase Distribution (Alpha 70% | Beta 20% | Gold 10%)</h3>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(450px, 1fr))', gap: '24px' }}>
            {reportData.projectDaysData.map((proj, idx) => (
              <div key={idx} style={{ padding: '20px', border: '1px solid #f1f5f9', borderRadius: '12px', background: '#f8fafc' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '15px' }}>
                  <span style={{ fontWeight: 700, color: '#002060' }}>{proj.name}</span>
                  <span style={{ fontSize: '12px', fontWeight: 600, color: '#64748b' }}>
                    {proj.usedDays.toFixed(1)} / {proj.totalDevDays} {proj.totalDevDays <= 1 ? 'Day' : 'Days'}
                  </span>
                </div>
                
                {/* Progress Bar with Phase Markers */}
                <div style={{ position: 'relative', height: '12px', background: '#e2e8f0', borderRadius: '6px', marginBottom: '20px', overflow: 'hidden' }}>
                  <div style={{ position: 'absolute', top: 0, left: 0, height: '100%', width: `${Math.min(100, proj.completion)}%`, background: '#0078d4', borderRadius: '6px', transition: 'width 0.5s ease' }}></div>
                  {/* Phase Delineators */}
                  <div style={{ position: 'absolute', top: 0, left: '70%', width: '2px', height: '100%', background: 'rgba(255,255,255,0.5)', zIndex: 1 }}></div>
                  <div style={{ position: 'absolute', top: 0, left: '90%', width: '2px', height: '100%', background: 'rgba(255,255,255,0.5)', zIndex: 1 }}></div>
                </div>

                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: '10px', fontSize: '11px' }}>
                  <div style={{ textAlign: 'center', padding: '8px', background: '#fff', borderRadius: '6px', border: '1px solid #e2e8f0' }}>
                    <div style={{ color: '#64748b', marginBottom: '2px' }}>Alpha Phase</div>
                    <div style={{ fontWeight: 700, color: '#002060' }}>{proj.alpha.toFixed(1)}d</div>
                  </div>
                  <div style={{ textAlign: 'center', padding: '8px', background: '#fff', borderRadius: '6px', border: '1px solid #e2e8f0' }}>
                    <div style={{ color: '#64748b', marginBottom: '2px' }}>Beta Phase</div>
                    <div style={{ fontWeight: 700, color: '#002060' }}>{proj.beta.toFixed(1)}d</div>
                  </div>
                  <div style={{ textAlign: 'center', padding: '8px', background: '#fff', borderRadius: '6px', border: '1px solid #e2e8f0' }}>
                    <div style={{ color: '#64748b', marginBottom: '2px' }}>Gold Phase</div>
                    <div style={{ fontWeight: 700, color: '#002060' }}>{proj.gold.toFixed(1)}d</div>
                  </div>
                </div>
              </div>
            ))}
          </div>
        </div>

        {/* Utilization Chart */}
        <div style={{ display: 'grid', gridTemplateColumns: '2fr 1fr', gap: '30px', marginBottom: '30px' }}>
          <div className="report-card" style={{ background: '#fff', padding: '32px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px' }}>
              <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#002060' }}>Monthly Resource Utilization (Forward Looking - Days)</h3>
              <div className="range-selector" style={{ display: 'flex', gap: '8px', background: '#f1f5f9', padding: '4px', borderRadius: '8px' }}>
                <button 
                  onClick={() => setReportRange(6)} 
                  style={{ 
                    padding: '6px 12px', 
                    borderRadius: '6px', 
                    border: 'none', 
                    fontSize: '12px', 
                    fontWeight: 600,
                    cursor: 'pointer',
                    background: reportRange === 6 ? '#fff' : 'transparent',
                    color: reportRange === 6 ? '#002060' : '#64748b',
                    boxShadow: reportRange === 6 ? '0 1px 3px rgba(0,0,0,0.1)' : 'none'
                  }}
                >6 Months</button>
                <button 
                  onClick={() => setReportRange(12)} 
                  style={{ 
                    padding: '6px 12px', 
                    borderRadius: '6px', 
                    border: 'none', 
                    fontSize: '12px', 
                    fontWeight: 600,
                    cursor: 'pointer',
                    background: reportRange === 12 ? '#fff' : 'transparent',
                    color: reportRange === 12 ? '#002060' : '#64748b',
                    boxShadow: reportRange === 12 ? '0 1px 3px rgba(0,0,0,0.1)' : 'none'
                  }}
                >12 Months</button>
              </div>
            </div>
            <div style={{ width: '100%', height: '350px' }}>
              <ResponsiveContainer>
                <BarChart 
                  data={reportData.monthlyResourceData}
                  barGap={8}
                  barCategoryGap={40}
                >
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                  <XAxis dataKey="month" axisLine={false} tickLine={false} tick={{ fontSize: 12, fill: '#64748b' }} />
                  <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 12, fill: '#64748b' }} domain={[0, 31]} />
                  <Tooltip contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)' }} />
                  <Legend verticalAlign="top" align="right" />
                  <Bar dataKey="capacity" fill="#e2e8f0" radius={[4, 4, 0, 0]} barSize={40} opacity={0.3} name="Total Days (28)" />
                  {persons.map((person, index) => (
                    <Bar key={person} dataKey={person} fill={reportData.COLORS[index % reportData.COLORS.length]} radius={[4, 4, 0, 0]} barSize={24}>
                      <LabelList 
                        dataKey={person} 
                        position="top" 
                        content={(props) => {
                          const { x, y, width, value } = props;
                          if (!value || value === 0) return null;
                          const unit = value <= 1 ? 'Day' : 'Days';
                          const labelY = y - 12; // Increased offset from bar top
                          return (
                            <text 
                              x={x + width / 2 + 4} // Slight x adjustment for centering
                              y={labelY} 
                              fill="#475569" 
                              textAnchor="start" 
                              fontSize={9} 
                              fontWeight={700}
                              transform={`rotate(-90, ${x + width / 2 + 4}, ${labelY})`}
                            >
                              {`${value.toFixed(1)} ${unit}`}
                            </text>
                          );
                        }}
                      />
                    </Bar>
                  ))}
                </BarChart>
              </ResponsiveContainer>
            </div>
            <div style={{ marginTop: '20px', borderTop: '1px solid #f1f5f9', paddingTop: '20px' }}>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px', justifyContent: 'flex-start' }}>
                {persons.map((person, idx) => {
                  const total = reportData.monthlyResourceData.reduce((acc, month) => acc + (month[person] || 0), 0);
                  return (
                    <div key={idx} style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                      <div style={{ width: '14px', height: '14px', borderRadius: '3px', background: reportData.COLORS[idx % reportData.COLORS.length] }}></div>
                      <span style={{ fontSize: '13px', fontWeight: 700, color: '#002060' }}>
                        {person} = {total.toFixed(2)} {total <= 1 ? 'Day' : 'Days'}
                      </span>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>

          <div className="report-card" style={{ background: '#fff', padding: '32px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <h3 style={{ marginBottom: '24px', fontSize: '18px', fontWeight: 700, color: '#002060' }}>Project Allocation (Days)</h3>
            <div style={{ width: '100%', height: '350px' }}>
              <ResponsiveContainer>
                <PieChart>
                  <Pie
                    data={reportData.projectDaysData}
                    cx="50%"
                    cy="50%"
                    innerRadius={60}
                    outerRadius={90}
                    paddingAngle={5}
                    dataKey="usedDays"
                  >
                    {reportData.projectDaysData.map((entry, index) => (
                      <Cell key={`cell-${index}`} fill={reportData.COLORS[index % reportData.COLORS.length]} />
                    ))}
                  </Pie>
                  <Tooltip />
                  <Legend verticalAlign="bottom" />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <div style={{ marginTop: '20px', borderTop: '1px solid #f1f5f9', paddingTop: '20px' }}>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px', justifyContent: 'flex-start' }}>
                {reportData.projectDaysData.map((proj, idx) => (
                  <div key={idx} style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                    <div style={{ width: '14px', height: '14px', borderRadius: '3px', background: reportData.COLORS[idx % reportData.COLORS.length] }}></div>
                    <span style={{ fontSize: '13px', fontWeight: 700, color: '#002060' }}>
                      {proj.name} = {proj.usedDays.toFixed(2)} {proj.usedDays <= 1 ? 'Day' : 'Days'}
                    </span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>

        {/* Allocation Trend */}
        <div className="report-card" style={{ background: '#fff', padding: '32px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
          <h3 style={{ marginBottom: '24px', fontSize: '18px', fontWeight: 700, color: '#002060' }}>Allocation Trend (Daily Total Days)</h3>
          <div style={{ width: '100%', height: '300px' }}>
            <ResponsiveContainer>
              <AreaChart data={reportData.timelineDaysTrend}>
                <defs>
                  <linearGradient id="colorDays" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#0078d4" stopOpacity={0.3} />
                    <stop offset="95%" stopColor="#0078d4" stopOpacity={0} />
                  </linearGradient>
                </defs>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                <XAxis dataKey="date" axisLine={false} tickLine={false} tick={{ fontSize: 11, fill: '#64748b' }} />
                <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 11, fill: '#64748b' }} />
                <Tooltip />
                <Area type="monotone" dataKey="days" stroke="#0078d4" strokeWidth={2} fillOpacity={1} fill="url(#colorDays)" />
              </AreaChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>
    );
  };


  if (!currentUser) {
    return (
      <div className="auth-wrapper">
        <div className="auth-card">
          <div className="auth-header">
            <div className="auth-logo"><GraduationCap size={32} /></div>
            <h2 className="auth-title">
              {authMode === 'login' ? (loginRole === 'admin' ? 'Admin Access' : 'User Login') : authMode === 'register' ? 'Register Account' : 'Reset Password'}
            </h2>
            <p className="auth-subtitle">
              {authMode === 'login' ? `Sign in to the ${loginRole} panel` : 'Join the Attendance Management System'}
            </p>
          </div>

          <div className="auth-form">
            {authMode === 'login' && (
              <div style={{ display: 'flex', background: '#f1f5f9', padding: '4px', borderRadius: '10px', marginBottom: '25px' }}>
                <button 
                  onClick={() => { setLoginRole('user'); setAuthError(''); }}
                  style={{ flex: 1, padding: '10px', border: 'none', borderRadius: '8px', background: loginRole === 'user' ? '#fff' : 'transparent', color: loginRole === 'user' ? '#002060' : '#64748b', fontWeight: 700, cursor: 'pointer', transition: 'all 0.2s', boxShadow: loginRole === 'user' ? '0 2px 4px rgba(0,0,0,0.05)' : 'none' }}
                >
                  User Login
                </button>
                <button 
                  onClick={() => { setLoginRole('admin'); setAuthError(''); }}
                  style={{ flex: 1, padding: '10px', border: 'none', borderRadius: '8px', background: loginRole === 'admin' ? '#fff' : 'transparent', color: loginRole === 'admin' ? '#002060' : '#64748b', fontWeight: 700, cursor: 'pointer', transition: 'all 0.2s', boxShadow: loginRole === 'admin' ? '0 2px 4px rgba(0,0,0,0.05)' : 'none' }}
                >
                  Admin Login
                </button>
              </div>
            )}

            {authError && <div className="auth-error"><X size={16} /> {authError}</div>}
            
            {authMode === 'login' && (
              <form onSubmit={(e) => {
                e.preventDefault();
                try {
                  const user = authService.login(e.target.identifier.value, e.target.password.value, loginRole, rememberMe);
                  setCurrentUser(user);
                  setAuthError('');
                } catch (err) { setAuthError(err.message); }
              }}>
                <div className="form-group">
                  <label className="form-label">{loginRole === 'admin' ? 'Admin ID / Username' : 'User ID / Username'}</label>
                  <input name="identifier" type="text" className="form-input" placeholder={`Enter ${loginRole} ID`} required />
                </div>
                <div className="form-group">
                  <label className="form-label">Password</label>
                  <input name="password" type="password" className="form-input" placeholder="••••••••" required />
                </div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
                  <label style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '13px', color: '#64748b', cursor: 'pointer' }}>
                    <input type="checkbox" checked={rememberMe} onChange={(e) => setRememberMe(e.target.checked)} /> Remember Me
                  </label>
                  <span className="auth-link" style={{ fontSize: '13px' }} onClick={() => setAuthMode('forgot')}>Forgot Password?</span>
                </div>
                <button type="submit" className="auth-btn" style={{ background: loginRole === 'admin' ? '#002060' : '#0078D4' }}>Login to {loginRole === 'admin' ? 'Admin Panel' : 'Dashboard'}</button>
              </form>
            )}

            {authMode === 'register' && (
              <form onSubmit={(e) => {
                e.preventDefault();
                const fd = new FormData(e.target);
                const data = Object.fromEntries(fd.entries());
                if (data.password !== data.confirmPassword) { setAuthError('Passwords do not match'); return; }
                try {
                  authService.register(data);
                  alert('Registration successful! Please login.');
                  setAuthMode('login');
                  setAuthError('');
                } catch (err) { setAuthError(err.message); }
              }}>
                <div className="form-group">
                  <label className="form-label">Full Name</label>
                  <input name="fullName" type="text" className="form-input" required />
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '15px' }}>
                  <div className="form-group">
                    <label className="form-label">Email Address</label>
                    <input name="email" type="email" className="form-input" required />
                  </div>
                  <div className="form-group">
                    <label className="form-label">Mobile Number</label>
                    <input name="mobile" type="tel" className="form-input" required />
                  </div>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '15px' }}>
                  <div className="form-group">
                    <label className="form-label">Employee ID / User ID</label>
                    <input name="id" type="text" className="form-input" placeholder="EMP-000" required />
                  </div>
                  <div className="form-group">
                    <label className="form-label">Username</label>
                    <input name="username" type="text" className="form-input" required />
                  </div>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '15px' }}>
                  <div className="form-group">
                    <label className="form-label">Department</label>
                    <input name="department" type="text" className="form-input" required />
                  </div>
                  <div className="form-group">
                    <label className="form-label">Select Role</label>
                    <select name="role" className="form-input" style={{ padding: '10px' }} required>
                      <option value="user">User</option>
                      <option value="admin">Admin</option>
                    </select>
                  </div>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '15px' }}>
                  <div className="form-group">
                    <label className="form-label">Password</label>
                    <input name="password" type="password" className="form-input" required />
                  </div>
                  <div className="form-group">
                    <label className="form-label">Confirm Password</label>
                    <input name="confirmPassword" type="password" className="form-input" required />
                  </div>
                </div>
                <input type="hidden" name="status" value="active" />
                <button type="submit" className="auth-btn">Register New User</button>
              </form>
            )}

            {authMode === 'forgot' && (
              <div>
                <div className="form-group">
                  <label className="form-label">Registered Email or ID</label>
                  <input type="text" className="form-input" placeholder="Enter your registered details" />
                </div>
                <button className="auth-btn" onClick={() => { alert('Password reset link sent to your email!'); setAuthMode('login'); }}>Reset Password</button>
              </div>
            )}
          </div>

          <div className="auth-footer">
            {authMode === 'login' ? (
              <p>New member? <span className="auth-link" onClick={() => setAuthMode('register')}>Register Here</span></p>
            ) : (
              <p>Already have an account? <span className="auth-link" onClick={() => setAuthMode('login')}>Back to Login</span></p>
            )}
          </div>
        </div>
      </div>
    );
  }

  const canEdit = currentUser?.role === 'admin';

  if (isLoading) {
    return (
      <div className="loading-screen">
        <div className="loading-spinner"></div>
        <p>Syncing with Cloud Database...</p>
      </div>
    );
  }

  return (
    <div className="app-wrapper" onMouseUp={() => { isDraggingRef.current = false; }}>
      <aside className={`sidebar ${isSidebarCollapsed ? 'collapsed' : ''}`}>
        <div className="sidebar-header">
          <div className="sidebar-logo">
            <GraduationCap size={28} />
          </div>
          <div className="sidebar-brand">
            <div className="brand-name">AMS</div>
            <div className="brand-subtext">Enterprise</div>
          </div>
        </div>
        <nav className="sidebar-nav">
          <div className={`nav-item ${activeTab === 'dashboard' ? 'active' : ''}`} onClick={() => setActiveTab('dashboard')}>
            <Home size={20} /> Dashboard
          </div>
          <div className={`nav-item ${activeTab === 'allocation' ? 'active' : ''}`} onClick={() => setActiveTab('allocation')}>
            <LayoutGrid size={20} /> Allocation
          </div>
          <div className={`nav-item ${activeTab === 'timeline' ? 'active' : ''}`} onClick={() => setActiveTab('timeline')}>
            <Clock size={20} /> Timeline
          </div>
          <div className="nav-item"><BookOpen size={20} /> Courses</div>
          <div className={`nav-item ${activeTab === 'employees' ? 'active' : ''}`} onClick={() => setActiveTab('employees')}>
            <UserSquare2 size={20} /> Employees
          </div>
          <div className={`nav-item ${activeTab === 'reports' ? 'active' : ''}`} onClick={() => setActiveTab('reports')}>
            <BarChart3 size={20} /> Reports
          </div>
          {currentUser?.role === 'admin' && (
            <div className={`nav-item ${activeTab === 'settings' ? 'active' : ''}`} onClick={() => { setAllUsers(authService.getAllUsers()); setShowSettingsModal(true); }}>
              <Settings size={20} /> Settings
            </div>
          )}
          <div className="nav-divider" style={{ height: '1px', background: 'rgba(255,255,255,0.1)', margin: '15px 0' }}></div>
          <div className="nav-item logout-nav-item" style={{ color: '#ff4d4d' }} onClick={() => setShowLogoutConfirm(true)}>
            <LogOut size={20} /> Logout
          </div>
        </nav>

        <div className="sidebar-footer">
          <div className="footer-date-info">
            <div className="footer-day">{new Date(today).toLocaleDateString('en-GB', { weekday: 'long' })}</div>
            <div className="footer-full-date">{new Date(today).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })}</div>
          </div>
          <div className="footer-divider"></div>
          <div className="footer-user-info">
            <div className="footer-welcome">Welcome back,</div>
            <div className="footer-username">Admin User 👋</div>
          </div>
        </div>
      </aside>

      <main className="main-area">
        <header className="top-header">
          <div className="header-left">
            <div className="header-menu-btn" onClick={() => setIsSidebarCollapsed(!isSidebarCollapsed)} style={{ cursor: 'pointer' }}>
              <Menu size={24} color="#002060" strokeWidth={2} />
            </div>
            <h1 className="header-title">Attendance Management System</h1>
          </div>
          <div className="header-right">
            <div 
              className="date-display-wrapper" 
              onClick={() => globalDatePickerRef.current?.showPicker?.()} 
              style={{ cursor: 'pointer', position: 'relative' }}
            >
              <Calendar size={18} color="#003087" />
              <span className="current-date-text">{new Date(today).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })}</span>
              <ChevronDown size={16} color="#0078D4" />
              <input 
                ref={globalDatePickerRef}
                type="date" 
                value={today}
                onChange={(e) => setSelectedDate(e.target.value)}
                style={{ position: 'absolute', opacity: 0, width: 0, height: 0, border: 'none', padding: 0 }}
              />
            </div>

            <div className="notification-wrapper">
              <Bell size={20} color="#666" />
              <span className="notification-badge">2</span>
            </div>

            <button className="header-lock-btn" onClick={toggleLock}>
              {isLocked ? <Lock size={18} color="#003087" /> : <Unlock size={18} color="#107c10" />}
            </button>

            <div className="user-profile" style={{ position: 'relative' }}>
              <div 
                className="user-profile-trigger" 
                style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer' }}
                onClick={() => setShowLogoutConfirm(true)}
              >
                <div className="user-avatar-small">
                  <img src={`https://ui-avatars.com/api/?name=${currentUser?.fullName?.replace(' ', '+') || 'User'}&background=626ed4&color=fff`} alt="User" />
                </div>
                <div className="user-info-text">
                  <div className="user-name">{currentUser?.fullName || 'User'}</div>
                  <div className="user-role">{currentUser?.role === 'admin' ? 'Administrator' : (currentUser?.department || 'User')}</div>
                </div>
                <LogOut size={16} color="#ef4444" style={{ marginLeft: '4px' }} />
              </div>
            </div>
          </div>
        </header>

        <div className="main-content-scroll">
          <div className="dashboard-page-header">
            <div className="page-header-left">
              <h2 className="page-title">{activeTab.charAt(0).toUpperCase() + activeTab.slice(1)} Overview</h2>
              <p className="page-subtitle">Welcome back! Here's what's happening today.</p>
            </div>
          </div>

          {activeTab === 'dashboard' && (
            <div className="dashboard-grid" style={{ padding: '0 0 30px 0' }}>
              <div className="dashboard-main">
                <section className="dashboard-section">
                  <div className="section-header">
                    <h3 className="section-title">Today & Tomorrow Task Detail</h3>
                    <div className="legend-items-group" style={{ marginLeft: 'auto', marginRight: '20px', gap: '15px' }}>
                      <span style={{ color: '#002060', fontWeight: 800, fontSize: '13px', marginRight: '5px' }}>Department</span>
                      <div className="legend-item-v2" style={{ gap: '6px' }}>
                        <span className="legend-dot" style={{ background: '#002060', width: '12px', height: '12px' }}></span>
                        <span className="legend-label" style={{ fontSize: '12px' }}>GD</span>
                      </div>
                      <div className="legend-item-v2" style={{ gap: '6px' }}>
                        <span className="legend-dot" style={{ background: '#107C10', width: '12px', height: '12px' }}></span>
                        <span className="legend-label" style={{ fontSize: '12px' }}>C-Tech</span>
                      </div>
                      <div className="legend-item-v2" style={{ gap: '6px' }}>
                        <span className="legend-dot" style={{ background: '#7C3AED', width: '12px', height: '12px' }}></span>
                        <span className="legend-label" style={{ fontSize: '12px' }}>ID</span>
                      </div>
                      <div className="legend-item-v2" style={{ gap: '6px' }}>
                        <span className="legend-dot" style={{ background: '#EA580C', width: '12px', height: '12px' }}></span>
                        <span className="legend-label" style={{ fontSize: '12px' }}>QA</span>
                      </div>
                    </div>
                    <button className="weekly-view-btn">
                      <Calendar size={14} /> Weekly View
                    </button>
                  </div>
                  <div style={{ overflowX: 'auto' }}>
                    <table className="dashboard-gantt-table">
                      <thead>
                        <tr>
                          <th className="header-main" style={{ width: '40px' }}>#</th>
                          <th className="header-main" style={{ width: '180px' }}>Course Name</th>
                          <th className="header-main" style={{ width: '80px' }}>Dev Days</th>
                          <th className="header-main" style={{ width: '100px' }}>Phase</th>
                          <th className="header-main" style={{ width: '120px' }}>Waiting Time</th>
                          <th className="header-main" style={{ width: '150px' }}>Today Task Detail</th>
                          {dashboardDates.slice(1).map((d, i) => {
                            const isWeekend = [0, 6].includes(new Date(d).getDay());
                            return (
                              <th key={i} className={`header-main ${isWeekend ? 'weekend-header' : ''}`} style={{ width: '100px' }}>
                                {new Date(d).toLocaleDateString('en-GB', { day: '2-digit', month: 'short' }).replace(' ', '-')}
                              </th>
                            );
                          })}
                        </tr>
                      </thead>
                      <tbody>
                        {filteredDashboardCourses.map((course, idx) => (
                          <tr key={idx}>
                            <td>{idx + 1}</td>
                            <td className="cell-course-name">{course}</td>
                            <td style={{ fontWeight: 700, color: '#002060', textAlign: 'center' }}>{courseDetails[course]?.devDays || 0}</td>
                            <td><span className="badge badge-phase">Phase 1</span></td>
                            <td style={{ fontWeight: 500, color: '#666' }}>{courseDetails[course]?.waitingTime || '09:30 AM'}</td>
                            <td>
                              {(() => {
                                const val = timelineData[course]?.[today];
                                if (!val) return <span style={{ color: '#ccc' }}>-</span>;
                                if (val === 'WE') return <span className="badge badge-status-weekend">Week End</span>;
                                const opt = timelineOptions.find(o => o.value === val);
                                const label = opt ? opt.label : val;
                                return <span className={`badge ${getStatusBadgeClass(label)}`}>{label}</span>;
                              })()}
                            </td>
                            {dashboardDates.slice(1).map((dateStr, i) => {
                              const day = new Date(dateStr).getDay();
                              const isWeekend = day === 0 || day === 6;
                              if (isWeekend) return <td key={i}><span className="badge badge-status-weekend">Week End</span></td>;

                              const val = timelineData[course]?.[dateStr] || '';
                              const opt = timelineOptions.find(o => o.value === val);
                              const label = opt ? opt.label : val;
                              return (
                                <td key={i}>
                                  {val ? <span className={`badge ${getStatusBadgeClass(label)}`}>{label}</span> : '-'}
                                </td>
                              );
                            })}
                          </tr>
                        ))}
                        {/* Fill empty rows to ensure minimum 5 */}
                        {Array.from({ length: Math.max(0, 5 - filteredDashboardCourses.length) }).map((_, i) => (
                          <tr key={`empty-${i}`}>
                            <td>{filteredDashboardCourses.length + i + 1}</td>
                            <td className="cell-course-name">-</td>
                            <td>-</td>
                            <td>-</td>
                            <td>-</td>
                            <td>-</td>
                            {dashboardDates.slice(1).map((_, dIdx) => (
                              <td key={dIdx}>-</td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </section>

                <section className="dashboard-section">
                  <div className="section-header" style={{ marginBottom: '20px' }}>
                    <h3 className="section-title" style={{ fontSize: '18px', display: 'flex', alignItems: 'center', gap: '12px', color: '#002060' }}>
                      Allocation Plan
                      <div
                        style={{ position: 'relative', display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer' }}
                        onClick={() => allocDatePickerRef.current?.showPicker?.()}
                      >
                        <Calendar size={18} color="#64748b" />
                        <span style={{ fontSize: '14px', color: '#64748b', fontWeight: 500 }}>{allocationPlanDate}</span>
                        <input
                          ref={allocDatePickerRef}
                          type="date"
                          value={allocationPlanDate}
                          onChange={(e) => setAllocationPlanDate(e.target.value)}
                          style={{ position: 'absolute', opacity: 0, width: '0', height: '0', border: 'none', padding: 0 }}
                        />
                      </div>
                    </h3>
                  </div>
                  <div style={{ overflowX: 'auto', borderRadius: '12px' }}>
                    <table className="attendance-table allocation-table">
                      <thead>
                        <tr>
                          <th style={{ width: '120px' }}>Date</th>
                          <th style={{ width: '120px' }}>Time Slot</th>
                          {persons.map((p, i) => (
                            <th key={p}>{p}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {slots.map((slot, sIdx) => (
                          <tr key={slot}>
                            <td style={{ textAlign: 'center', color: '#64748b', fontSize: '13px' }}>{allocationPlanDate}</td>
                            <td style={{ textAlign: 'center' }}>
                              <span className="time-slot-badge">{slot}</span>
                            </td>
                            {persons.map(p => {
                              const val = data[allocationPlanDate]?.[slot]?.[p];
                              return (
                                <td key={p} style={{ textAlign: 'center', padding: '12px 10px' }}>
                                  {val ? (
                                    <span className="allocation-value-badge">{val}</span>
                                  ) : (
                                    <span style={{ color: '#ccc' }}>-</span>
                                  )}
                                </td>
                              );
                            })}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </section>

                <section className="dashboard-section">
                  <div className="section-header">
                    <h3 className="section-title" style={{ fontSize: '18px' }}>To Do List</h3>
                  </div>
                  <div style={{ overflowX: 'auto' }}>
                    <table className="attendance-table todo-table">
                      <thead>
                        <tr>
                          <th style={{ width: '50px' }}>#</th>
                          <th>To Do List</th>
                          <th>Detail</th>
                        </tr>
                      </thead>
                      <tbody>
                        {todoList.map((item, idx) => (
                          <tr key={idx}>
                            <td style={{ fontWeight: 700, color: '#0078D4' }}>{item.id}</td>
                            <td style={{ color: '#d32f2f', fontWeight: 700, textAlign: 'left', paddingLeft: '20px' }}>{item.task || '-'}</td>
                            <td style={{ textAlign: 'left', paddingLeft: '20px', color: '#555' }}>{item.detail || '-'}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </section>
              </div>

              <div className="dashboard-sidebar">
                <section className="dashboard-section">
                  <h3 className="section-title" style={{ marginBottom: '20px', borderBottom: '2.5px solid #0078D4', paddingBottom: '10px', display: 'inline-block', color: '#002060' }}>Statistics</h3>
                  <div className="stats-container" style={{ display: 'flex', flexDirection: 'column', gap: '15px' }}>
                    <div className="stats-card">
                      <div className="stats-icon" style={{ background: '#EAF2FF', color: '#2563eb' }}><Users size={24} /></div>
                      <div className="stats-label">Total Employees</div>
                      <div className="stats-value employees" style={{ fontSize: totalEmployees >= 100 ? '22px' : '28px', transition: 'font-size 0.2s ease' }}>{totalEmployees}</div>
                    </div>
                    <div className="stats-card">
                      <div className="stats-icon" style={{ background: '#F0FDF4', color: '#16a34a' }}><BookOpen size={24} /></div>
                      <div className="stats-label">Total Courses</div>
                      <div className="stats-value courses" style={{ fontSize: totalCourses >= 100 ? '22px' : '28px', transition: 'font-size 0.2s ease' }}>{totalCourses}</div>
                    </div>
                    <div className="stats-card">
                      <div className="stats-icon" style={{ background: '#FFF7ED', color: '#ea580c' }}><FileText size={24} /></div>
                      <div className="stats-label">Total Records</div>
                      <div className="stats-value records" style={{ fontSize: totalRecords >= 1000 ? '18px' : (totalRecords >= 100 ? '20px' : '28px'), transition: 'font-size 0.2s ease' }}>{totalRecords}</div>
                    </div>
                  </div>
                </section>

                <section className="dashboard-section">
                  <h3 className="quick-actions-title">Quick Actions</h3>
                  <div className="action-list">
                    {canEdit && (
                      <div className="action-item action-blue" onClick={() => setShowAddCourse(true)}>
                        <div className="action-info">
                          <div className="action-icon"><BookOpen size={20} /></div>
                          <span>Add Course</span>
                        </div>
                        <ChevronRight size={18} className="action-chevron" />
                      </div>
                    )}
                    {canEdit && (
                      <div className="action-item action-green" onClick={() => setShowManageEmployees(true)}>
                        <div className="action-info">
                          <div className="action-icon"><Users size={20} /></div>
                          <span>Add Employee</span>
                        </div>
                        <ChevronRight size={18} className="action-chevron" />
                      </div>
                    )}
                    <div className="action-item action-orange" onClick={() => setShowReportSummaryModal(true)}>
                      <div className="action-info">
                        <div className="action-icon"><FileText size={20} /></div>
                        <span>View Reports</span>
                      </div>
                      <ChevronRight size={18} className="action-chevron" />
                    </div>
                    {canEdit && (
                      <div className="action-item action-purple" onClick={() => setShowManageTimelineOptions(true)}>
                        <div className="action-info">
                          <div className="action-icon"><Settings size={18} /></div>
                          <span>Manage Allocation</span>
                        </div>
                        <ChevronRight size={18} className="action-chevron" />
                      </div>
                    )}
                  </div>
                </section>
              </div>
            </div>
          )}

          {activeTab === 'allocation' && (
            <div className="timeline-outer-container">
              <div className="timeline-controls-row" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '20px' }}>
                <div style={{ display: 'flex', gap: '12px' }}>
                  {canEdit && (
                    <>
                      <button className="add-btn-modern" style={{ display: 'flex', alignItems: 'center', gap: '8px' }} onClick={() => setShowBulkAllocModal(true)}>
                        <LayoutGrid size={18} /> Bulk Add
                      </button>
                      <div style={{ position: 'relative' }}>
                        <button className="cancel-btn" style={{ background: '#fff', border: '1px solid #e2e8f0', color: '#64748b', fontWeight: 700, borderRadius: '8px', display: 'flex', alignItems: 'center', gap: '8px' }} onClick={() => setShowAllocAddDateDropdown(!showAllocAddDateDropdown)}>
                          <Plus size={18} /> Add New Date <ChevronDown size={14} />
                        </button>
                        {showAllocAddDateDropdown && (
                          <div className="dropdown-menu" style={{ position: 'absolute', top: '100%', left: 0, marginTop: '8px', zIndex: 100, background: 'white', border: '1px solid #e2e8f0', borderRadius: '8px', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.1)', minWidth: '160px', overflow: 'hidden' }}>
                            <button style={{ width: '100%', padding: '12px 16px', textAlign: 'left', background: 'none', border: 'none', cursor: 'pointer', fontSize: '14px', color: '#1e293b' }} onClick={() => { setShowAddDateModal(true); setShowAllocAddDateDropdown(false); }}>Specific Date</button>
                            <button style={{ width: '100%', padding: '12px 16px', textAlign: 'left', background: 'none', border: 'none', cursor: 'pointer', fontSize: '14px', color: '#1e293b', borderTop: '1px solid #f1f5f9' }} onClick={() => { setShowRemoveAllocDateModal(true); setShowAllocAddDateDropdown(false); }}>Remove Date</button>
                          </div>
                        )}
                      </div>
                    </>
                  )}
                </div>
                <div style={{ display: 'flex', gap: '12px', alignItems: 'center', marginLeft: 'auto' }}>
                  <button className="timeline-action-btn settings-btn" style={{ background: '#f8fafc', border: '1px solid #e2e8f0', color: '#64748b', padding: '8px', borderRadius: '8px' }} onClick={() => setShowManageEmployees(true)}>
                    <Settings size={20} />
                  </button>
                </div>
              </div>
              <div style={{ flex: 1, overflow: 'auto' }}>
                <table className="attendance-table allocation-main-table">
                  <thead>
                    <tr>
                      <th>Date</th>
                      <th>Slot</th>
                      {filteredPersons.map(p => <th key={p}>{p}</th>)}
                    </tr>
                  </thead>
                  <tbody>
                    {sortedDates.map(dateStr => {
                      const dateObj = new Date(dateStr);
                      const isToday = dateStr === today;
                      const isWeekend = [0, 6].includes(dateObj.getUTCDay());

                      let rowClass = '';
                      if (isToday) rowClass = 'allocation-row-today';
                      else if (isWeekend) rowClass = 'allocation-row-weekend';

                      let dateCellClass = '';
                      if (isToday) dateCellClass = 'allocation-today-cell';
                      else if (isWeekend) dateCellClass = 'allocation-weekend-cell';

                      let circleClass = 'date-circle-normal';
                      if (isToday) circleClass = 'date-circle-today';
                      else if (isWeekend) circleClass = 'date-circle-weekend';

                      return (
                        <React.Fragment key={dateStr}>
                          {slots.map((slot, idx) => (
                            <tr key={`${dateStr}-${slot}`} className={rowClass}>
                              {idx === 0 && (
                                <td rowSpan={slots.length} className={dateCellClass}>
                                  <div className="date-stack-modern">
                                    <div
                                      className={`date-circle ${circleClass}`}
                                      style={{ cursor: 'pointer' }}
                                      onClick={() => setShowAllocAddDateDropdown(!showAllocAddDateDropdown)}
                                    >
                                      {dateObj.getUTCDate()}
                                    </div>
                                    <div className="date-month">{dateObj.toLocaleDateString('en-GB', { month: 'short', timeZone: 'UTC' }).toUpperCase()}</div>
                                    <div className="date-day-name">{dateObj.toLocaleDateString('en-GB', { weekday: 'short', timeZone: 'UTC' }).toUpperCase()}</div>
                                  </div>
                                </td>
                              )}
                              <td style={{ fontWeight: 700 }}>{slot}</td>
                              {filteredPersons.map(person => {
                                const val = data[dateStr]?.[slot]?.[person] || '';
                                return (
                                  <td key={person} onClick={() => !isLocked && !isWeekend && startEdit(dateStr, slot, person)} style={{ cursor: isWeekend ? 'not-allowed' : 'pointer' }}>
                                    {val ? (
                                      <span className="badge-allocation">{val}</span>
                                    ) : (
                                      isWeekend ? <span className="badge-we">WE</span> : <span style={{ color: '#ccc' }}>-</span>
                                    )}
                                  </td>
                                );
                              })}
                            </tr>
                          ))}
                        </React.Fragment>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {activeTab === 'timeline' && (
            <div className="timeline-outer-container">
              <div className="timeline-controls-row">
                <div className="btn-group">
                  <div className="dropdown-container">
                    <button className="timeline-action-btn" onClick={() => setShowAddDateDropdown(!showAddDateDropdown)}>
                      <Plus size={18} /> Add Date <ChevronDown size={14} />
                    </button>
                    {showAddDateDropdown && (
                      <div className="timeline-dropdown-menu">
                        <div className="dropdown-item" onClick={() => { addTimelineDatePast(); setShowAddDateDropdown(false); }}>
                          <Calendar size={16} /> Add Past Date
                        </div>
                        <div className="dropdown-item" onClick={() => { addTimelineDate(); setShowAddDateDropdown(false); }}>
                          <Plus size={16} /> Add Next Date
                        </div>
                      </div>
                    )}
                  </div>
                  <button className="timeline-action-btn danger-btn-timeline" onClick={() => setShowRemoveDateModal(true)}>
                    <Trash2 size={18} /> Remove Date
                  </button>
                  <button className="timeline-action-btn" onClick={() => setShowBulkTimelineModal(true)}>
                    <LayoutGrid size={18} /> Bulk Add
                  </button>
                  <button className="timeline-action-btn settings-btn" onClick={() => setShowManageTimelineOptions(true)}>
                    <Settings size={18} /> Settings
                  </button>
                </div>
                <div className="timeline-legend">
                  <span className="legend-title">Department</span>
                  <div className="legend-item"><span className="legend-dot navy"></span> GD</div>
                  <div className="legend-item"><span className="legend-dot green"></span> C-Tech</div>
                  <div className="legend-item"><span className="legend-dot purple"></span> ID</div>
                  <div className="legend-item"><span className="legend-dot orange"></span> QA</div>
                </div>
              </div>

              <div className="timeline-matrix-wrapper">
                <table className="timeline-matrix-table">
                  <thead>
                    <tr>
                      <th className="project-column-header">Project / Task</th>
                      {timelineDates.map(d => {
                        const dateObj = new Date(d);
                        const isToday = d === today;
                        const isWeekend = [0, 6].includes(dateObj.getUTCDay());
                        return (
                          <th key={d} className={`timeline-date-header ${isToday ? 'today-header' : ''} ${isWeekend ? 'weekend-header' : ''}`}>
                            <div className="header-date-stack">
                              <span className={`day-number ${isToday ? 'today-circle' : ''}`}>{dateObj.getUTCDate()}</span>
                              <span className="month-label">{dateObj.toLocaleDateString('en-GB', { month: 'short', timeZone: 'UTC' })}</span>
                              <span className="weekday-label">{dateObj.toLocaleDateString('en-GB', { weekday: 'short', timeZone: 'UTC' })}</span>
                            </div>
                          </th>
                        );
                      })}
                    </tr>
                  </thead>
                  <tbody>
                    {sortedCourses.map(course => {
                      let dotColorClass = 'green';
                      if (course.toLowerCase().includes('qa')) dotColorClass = 'purple';
                      else if (course.toLowerCase().includes('alpha')) dotColorClass = 'orange';
                      else if (course.toLowerCase().includes('ce550')) dotColorClass = 'navy';

                      return (
                        <tr key={course}>
                          <td className="course-name-cell">
                            <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                              <span className={`legend-dot ${dotColorClass}`}></span>
                              {course}
                            </div>
                          </td>
                          {timelineDates.map(dateStr => {
                            const val = timelineData[course]?.[dateStr] || '';
                            const isEditing = editingTimeline?.course === course && editingTimeline?.dateStr === dateStr;
                            const isToday = dateStr === today;
                            const isWeekend = [0, 6].includes(new Date(dateStr).getUTCDay());
                            const displayVal = val || (isWeekend ? 'WE' : '');

                            let badgeClass = '';
                            const greenList = ['P | CT | D', 'CT | D', 'B | CT | D', 'G | CT | D', 'G | F | CT | D'];
                            const navyList = ['GD | D', 'GD | R', 'B | GD | D', 'G | GD | D', 'G | F | GD | D', 'WE'];
                            const purpleList = ['P | ID | R', 'ID | R', 'ID | R + QA'];
                            const orangeList = ['P | QA | R', 'P | D', 'QA | R', 'A | D', 'B | QA | R', 'B | D', 'G | QA', 'G | D', 'G | F | D'];

                            if (displayVal === 'WE') badgeClass = 'timeline-badge-weekend';
                            else if (greenList.includes(displayVal)) badgeClass = 'timeline-badge-green';
                            else if (navyList.includes(displayVal)) badgeClass = 'timeline-badge-navy';
                            else if (purpleList.includes(displayVal)) badgeClass = 'timeline-badge-purple';
                            else if (orangeList.includes(displayVal)) badgeClass = 'timeline-badge-orange';

                            return (
                              <td key={dateStr}
                                className={`timeline-cell ${isToday ? 'today-column' : ''} ${isWeekend ? 'weekend-column' : ''}`}
                                onClick={() => !isLocked && !isWeekend && setEditingTimeline({ course, dateStr })}>
                                {isEditing ? (
                                  <select autoFocus value={val} onChange={e => updateTimelineCell(course, dateStr, e.target.value)} onBlur={() => setEditingTimeline(null)} className="timeline-edit-select">
                                    <option value="">-</option>
                                    {timelineOptions.map(opt => <option key={opt.value} value={opt.value}>{opt.value}</option>)}
                                  </select>
                                ) : (
                                  displayVal && <span className={`timeline-badge ${badgeClass}`}>{displayVal}</span>
                                )}
                              </td>
                            );
                          })}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {activeTab === 'employees' && renderEmployees()}

          {activeTab === 'reports' && renderReports()}
        </div>

        <nav className="bottom-nav">
          <div className={`bottom-tab ${activeTab === 'dashboard' ? 'active' : ''}`} onClick={() => setActiveTab('dashboard')}>
            <LayoutDashboard size={20} /> Dashboard
          </div>
          <div className={`bottom-tab ${activeTab === 'allocation' ? 'active' : ''}`} onClick={() => setActiveTab('allocation')}>
            <Users size={20} /> Allocation
          </div>
          <div className={`bottom-tab ${activeTab === 'timeline' ? 'active' : ''}`} onClick={() => setActiveTab('timeline')}>
            <CalendarCheck size={20} /> Timeline
          </div>
          <div className={`bottom-tab ${activeTab === 'reports' ? 'active' : ''}`} onClick={() => setActiveTab('reports')}>
            <BarChart3 size={20} /> Reports
          </div>
        </nav>
      </main>

      {editing && renderEdit()}
      {showAddCourse && renderAddCourse()}
      {showManageEmployees && renderManageEmployees()}
      {showManageTimelineOptions && renderManageTimelineOptions()}
      {showRemoveDateModal && renderRemoveDateModal()}
      {showRemoveAllocDateModal && renderRemoveAllocDateModal()}
      {showBulkTimelineModal && (
        <div className="modal-overlay">
          <div className="modal-content" style={{ maxWidth: '450px' }}>
            <div className="modal-header-modern" style={{ padding: '0 0 20px 0', background: 'none', border: 'none' }}>
              <h3 style={{ margin: 0 }}>Bulk Timeline Entry</h3>
              <button className="close-x" onClick={() => setShowBulkTimelineModal(false)}><X size={20} /></button>
            </div>

            <div style={{ display: 'flex', flexDirection: 'column', gap: '15px' }}>
              <div className="form-group">
                <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '6px', color: '#64748b' }}>Select Course</label>
                <select value={bulkCourse} onChange={e => setBulkCourse(e.target.value)} className="edit-input">
                  <option value="">Select a course...</option>
                  {courses.map(c => <option key={c} value={c}>{c}</option>)}
                </select>
              </div>

              <div style={{ display: 'flex', gap: '15px' }}>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '6px', color: '#64748b' }}>From Date</label>
                  <input type="date" value={bulkFromDate} onChange={e => setBulkFromDate(e.target.value)} className="edit-input" />
                </div>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '6px', color: '#64748b' }}>To Date</label>
                  <input type="date" value={bulkToDate} onChange={e => setBulkToDate(e.target.value)} className="edit-input" />
                </div>
              </div>

              <div className="form-group">
                <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '6px', color: '#64748b' }}>Abbreviation</label>
                <select value={bulkAbbrev} onChange={e => setBulkAbbrev(e.target.value)} className="edit-input">
                  <option value="">Select status...</option>
                  {timelineOptions.map(opt => <option key={opt.value} value={opt.value}>{opt.value} - {opt.label}</option>)}
                </select>
              </div>
            </div>

            <div className="modal-buttons" style={{ marginTop: '30px' }}>
              <button className="save-btn" onClick={() => {
                if (!bulkCourse || !bulkFromDate || !bulkToDate || !bulkAbbrev) {
                  alert('Please fill all fields');
                  return;
                }
                const start = new Date(bulkFromDate);
                const end = new Date(bulkToDate);
                if (start > end) {
                  alert('From Date cannot be after To Date');
                  return;
                }

                const newTimelineData = { ...timelineData };
                if (!newTimelineData[bulkCourse]) newTimelineData[bulkCourse] = {};

                let curr = new Date(start);
                while (curr <= end) {
                  const dStr = curr.toISOString().split('T')[0];
                  // Check if it's a weekend (0 = Sunday, 6 = Saturday)
                  const day = curr.getUTCDay();
                  if (day !== 0 && day !== 6) {
                    newTimelineData[bulkCourse][dStr] = bulkAbbrev;
                  }
                  curr.setUTCDate(curr.getUTCDate() + 1);
                }

                setTimelineData(newTimelineData);
                saveData('Timeline/data', newTimelineData);
                setShowBulkTimelineModal(false);
                // Clear fields
                setBulkCourse(''); setBulkFromDate(''); setBulkToDate(''); setBulkAbbrev('');
              }}>Apply Bulk Entry</button>
              <button className="cancel-btn" onClick={() => setShowBulkTimelineModal(false)}>Cancel</button>
            </div>
          </div>
        </div>
      )}
      {/* Bulk Allocation Modal */}
      {showBulkAllocModal && (
        <div className="modal-overlay" onClick={() => setShowBulkAllocModal(false)}>
          <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '550px' }} onClick={e => e.stopPropagation()}>
            <div className="modal-header-modern">
              <h3 style={{ fontSize: '20px', fontWeight: 800, color: '#002060' }}>Bulk Allocation Entry</h3>
              <button className="close-x" onClick={() => setShowBulkAllocModal(false)}><X size={20} /></button>
            </div>

            {/* Navy Sub-header matching theme */}
            <div style={{ background: '#001f54', color: 'white', padding: '14px 24px', fontSize: '12px', fontWeight: 700, textTransform: 'uppercase', letterSpacing: '1px' }}>
              Allocation Selection Parameters
            </div>

            <div className="modal-body" style={{ padding: '28px' }}>
              <p style={{ fontSize: '14px', color: '#64748b', marginBottom: '24px', lineHeight: '1.6' }}>
                Select the target <strong>employees</strong> and <strong>slots</strong> for the chosen date range. The system will automatically skip weekends.
              </p>

              <div style={{ display: 'flex', gap: '20px', marginBottom: '24px' }}>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '8px', color: '#002060', textTransform: 'uppercase' }}>Employee</label>
                  <select value={bulkAllocEmployee} onChange={e => setBulkAllocEmployee(e.target.value)} className="edit-input" style={{ borderRadius: '8px', padding: '10px 12px' }}>
                    <option value="all">All Employees</option>
                    {persons.map(p => <option key={p} value={p}>{p}</option>)}
                  </select>
                </div>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '8px', color: '#002060', textTransform: 'uppercase' }}>Slot</label>
                  <select value={bulkAllocSlot} onChange={e => setBulkAllocSlot(e.target.value)} className="edit-input" style={{ borderRadius: '8px', padding: '10px 12px' }}>
                    <option value="all">All Slots</option>
                    {slots.map(s => <option key={s} value={s}>{s}</option>)}
                  </select>
                </div>
              </div>

              <div style={{ display: 'flex', gap: '20px', marginBottom: '24px' }}>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '8px', color: '#002060', textTransform: 'uppercase' }}>From Date</label>
                  <input type="date" value={bulkAllocFromDate} onChange={e => setBulkAllocFromDate(e.target.value)} className="edit-input" style={{ borderRadius: '8px', padding: '10px 12px' }} />
                </div>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '8px', color: '#002060', textTransform: 'uppercase' }}>To Date</label>
                  <input type="date" value={bulkAllocToDate} onChange={e => setBulkAllocToDate(e.target.value)} className="edit-input" style={{ borderRadius: '8px', padding: '10px 12px' }} />
                </div>
              </div>

              <div className="form-group" style={{ marginBottom: '30px' }}>
                <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '8px', color: '#002060', textTransform: 'uppercase' }}>Allocation / Course</label>
                <select value={bulkAllocValue} onChange={e => setBulkAllocValue(e.target.value)} className="edit-input" style={{ borderRadius: '8px', padding: '10px 12px' }}>
                  <option value="">Select course...</option>
                  {courses.map(course => <option key={course} value={course}>{course}</option>)}
                </select>
              </div>

              <div className="modal-buttons" style={{ display: 'flex', gap: '15px' }}>
                <button className="add-btn-modern" style={{ flex: 1, padding: '14px', borderRadius: '10px', fontSize: '15px' }} onClick={() => {
                  if (!bulkAllocFromDate || !bulkAllocToDate || !bulkAllocValue) {
                    alert('Please fill all fields');
                    return;
                  }
                  const start = new Date(bulkAllocFromDate);
                  const end = new Date(bulkAllocToDate);
                  if (start > end) {
                    alert('From Date cannot be after To Date');
                    return;
                  }

                  const newData = { ...data };
                  let curr = new Date(start);

                  while (curr <= end) {
                    const dStr = curr.toISOString().split('T')[0];
                    // Check if it's a weekend (0 = Sunday, 6 = Saturday)
                    const day = curr.getUTCDay();
                    if (day !== 0 && day !== 6) {
                      if (!newData[dStr]) newData[dStr] = {};

                      const slotsToUpdate = bulkAllocSlot === 'all' ? slots : [bulkAllocSlot];
                      const employeesToUpdate = bulkAllocEmployee === 'all' ? persons : [bulkAllocEmployee];

                      slotsToUpdate.forEach(slot => {
                        if (!newData[dStr][slot]) newData[dStr][slot] = {};
                        employeesToUpdate.forEach(person => {
                          newData[dStr][slot][person] = bulkAllocValue;
                        });
                      });
                    }
                    curr.setUTCDate(curr.getUTCDate() + 1);
                  }

                  setData(newData);
                  saveData('Allocation/attendanceData', newData);
                  setShowBulkAllocModal(false);
                  // Clear fields
                  setBulkAllocFromDate(''); setBulkAllocToDate(''); setBulkAllocValue('');
                }}>Apply Bulk Allocation</button>
                <button className="cancel-btn" style={{ flex: 1, padding: '14px', borderRadius: '10px', fontSize: '15px', fontWeight: 700 }} onClick={() => setShowBulkAllocModal(false)}>Cancel</button>
              </div>
            </div>
          </div>
        </div>
      )}
      {showEmailModal && (
        <div className="modal-overlay">
          <div className="modal-content" style={{ width: '700px', padding: '0' }}>
            <div className="modal-header-modern" style={{ background: '#002060', color: 'white', padding: '20px 24px', borderRadius: '12px 12px 0 0' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                <div style={{ background: 'rgba(255,255,255,0.2)', padding: '10px', borderRadius: '10px' }}>
                  <Mail size={24} />
                </div>
                <div>
                  <h3 style={{ margin: 0, fontSize: '18px' }}>Task Email Dispatcher</h3>
                  <p style={{ margin: 0, fontSize: '12px', opacity: 0.8 }}>Send personalized tasks to your team</p>
                </div>
              </div>
              <button className="close-x" onClick={() => setShowEmailModal(false)} style={{ color: 'white' }}>✕</button>
            </div>

            <div style={{ padding: '24px', maxHeight: '500px', overflowY: 'auto' }}>
              <div className="dispatch-list" style={{ display: 'flex', flexDirection: 'column', gap: '15px' }}>
                {persons.map(person => {
                  const tasks = [];
                  slots.forEach(slot => {
                    const course = data[today]?.[slot]?.[person];
                    if (course) tasks.push(`${slot}: ${course}`);
                  });

                  return (
                    <div key={person} style={{ border: '1px solid #e2e8f0', borderRadius: '10px', padding: '15px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: tasks.length > 0 ? '#fff' : '#f8fafc', opacity: tasks.length > 0 ? 1 : 0.6 }}>
                      <div style={{ flex: 1 }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                          <span style={{ fontWeight: 700, color: '#002060' }}>{person}</span>
                          <span style={{ fontSize: '12px', color: '#64748b' }}>({employeeEmails[person] || 'no email'})</span>
                        </div>
                        <div style={{ fontSize: '13px', marginTop: '5px', color: tasks.length > 0 ? '#1e293b' : '#94a3b8' }}>
                          {tasks.length > 0 ? tasks.join(' | ') : 'No tasks assigned today'}
                        </div>
                      </div>
                      {tasks.length > 0 && (
                        <a
                          href={`mailto:${employeeEmails[person] || ''}?subject=${encodeURIComponent(`Daily Task Assignment - ${new Date(today).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })}`)}&body=${encodeURIComponent(`Dear ${person},\n\nPlease find below your assigned tasks for today, ${new Date(today).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })}:\n\n${tasks.map(t => `• ${t}`).join('\n')}\n\nPlease reach out if you have any questions.\n\nBest regards,\nAttendance Management System`)}`}
                          className="add-btn-modern"
                          style={{ padding: '8px 16px', fontSize: '13px', display: 'flex', alignItems: 'center', gap: '8px', textDecoration: 'none' }}
                        >
                          <Send size={14} /> Send Now
                        </a>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>

            <div style={{ padding: '20px', borderTop: '1px solid #e2e8f0', display: 'flex', justifyContent: 'flex-end', background: '#f8fafc', borderRadius: '0 0 12px 12px' }}>
              <button className="cancel-btn" onClick={() => setShowEmailModal(false)}>Close Dispatcher</button>
            </div>
          </div>
        </div>
      )}
      {showLogoutConfirm && (
        <div className="modal-overlay" onClick={() => setShowLogoutConfirm(false)}>
          <div className="modal-content logout-confirm-modal" style={{ maxWidth: '400px', textAlign: 'center', padding: '30px' }} onClick={e => e.stopPropagation()}>
            <div className="logout-icon-large" style={{ color: '#ef4444', marginBottom: '20px' }}>
              <LogOut size={48} strokeWidth={1.5} />
            </div>
            <h3 style={{ fontSize: '20px', fontWeight: 800, color: '#002060', marginBottom: '10px' }}>Confirm Logout</h3>
            <p style={{ color: '#64748b', marginBottom: '25px', lineHeight: '1.5' }}>
              Are you sure you want to end your current session? You will need to log in again to access the system.
            </p>
            <div style={{ display: 'flex', gap: '12px' }}>
              <button 
                className="add-btn-modern" 
                style={{ flex: 1, background: '#ef4444', border: 'none' }}
                onClick={() => {
                  authService.logout();
                  setCurrentUser(null);
                  setShowLogoutConfirm(false);
                }}
              >
                Yes, Logout
              </button>
              <button 
                className="cancel-btn" 
                style={{ flex: 1 }}
                onClick={() => setShowLogoutConfirm(false)}
              >
                Cancel
              </button>
            </div>
          </div>
        </div>
      )}

      {showSettingsModal && (
        <div className="modal-overlay" onClick={() => setShowSettingsModal(false)}>
          <div className="modal-content" style={{ width: '900px', maxWidth: '95%', padding: '0', borderRadius: '12px' }} onClick={e => e.stopPropagation()}>
            <div className="modal-header-modern" style={{ background: '#002060', color: 'white', padding: '20px 24px', borderRadius: '12px 12px 0 0' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                <Settings size={24} />
                <h3 style={{ margin: 0, fontSize: '18px', color: 'white' }}>System Settings & User Management</h3>
              </div>
              <button className="close-x" onClick={() => setShowSettingsModal(false)} style={{ color: 'white' }}>✕</button>
            </div>
            
            <div style={{ padding: '20px', borderBottom: '1px solid #e2e8f0', background: '#f8fafc', display: 'flex', justifyContent: 'space-between' }}>
              <div style={{ position: 'relative', width: '300px' }}>
                <Search size={18} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: '#64748b' }} />
                <input 
                  type="text" 
                  placeholder="Search users by name, ID or email..." 
                  className="form-input" 
                  style={{ paddingLeft: '40px' }}
                  value={userSearch}
                  onChange={(e) => setUserSearch(e.target.value)}
                />
              </div>
              <div style={{ fontSize: '13px', color: '#64748b', display: 'flex', alignItems: 'center', gap: '10px' }}>
                <span>Total Users: <strong>{allUsers.length}</strong></span>
              </div>
            </div>

            <div style={{ padding: '20px', maxHeight: '500px', overflowY: 'auto' }}>
              <table className="user-mgmt-table">
                <thead>
                  <tr>
                    <th>User ID</th>
                    <th>Full Name</th>
                    <th>Contact Info</th>
                    <th>Dept / Role</th>
                    <th>System Role</th>
                    <th>Status</th>
                    <th style={{ textAlign: 'center' }}>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {allUsers.filter(u => 
                    u.fullName.toLowerCase().includes(userSearch.toLowerCase()) || 
                    u.email.toLowerCase().includes(userSearch.toLowerCase()) || 
                    u.id.toLowerCase().includes(userSearch.toLowerCase())
                  ).map(u => (
                    <tr key={u.id}>
                      <td style={{ fontWeight: 700, color: '#0078D4' }}>{u.id}</td>
                      <td>
                        <div style={{ fontWeight: 600 }}>{u.fullName}</div>
                        <div style={{ fontSize: '11px', color: '#64748b' }}>Joined: {new Date(u.regDate).toLocaleDateString()}</div>
                      </td>
                      <td>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}><Mail size={12} /> {u.email}</div>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}><Users size={12} /> {u.mobile}</div>
                      </td>
                      <td>{u.department}</td>
                      <td><span className={`role-badge ${u.role === 'admin' ? 'role-admin' : ''}`}>{u.role}</span></td>
                      <td><span className={`status-badge ${u.status === 'active' ? 'status-active' : 'status-inactive'}`}>{u.status}</span></td>
                      <td style={{ textAlign: 'center' }}>
                        <div style={{ display: 'flex', gap: '8px', justifyContent: 'center' }}>
                          <button 
                            className="action-btn" 
                            style={{ background: 'none', border: '1px solid #e2e8f0', borderRadius: '4px', cursor: 'pointer', padding: '4px' }}
                            title={u.status === 'active' ? 'Deactivate' : 'Activate'}
                            onClick={() => {
                              if (u.id === currentUser.id) return alert('Cannot deactivate yourself!');
                              const next = u.status === 'active' ? 'inactive' : 'active';
                              authService.updateUser(u.id, { status: next });
                              setAllUsers(authService.getAllUsers());
                            }}
                          >
                            <Lock size={14} color={u.status === 'active' ? '#ef4444' : '#107c10'} />
                          </button>
                          <button 
                            className="action-btn" 
                            style={{ background: 'none', border: '1px solid #e2e8f0', borderRadius: '4px', cursor: 'pointer', padding: '4px' }}
                            title="Reset Password"
                            onClick={() => {
                              const np = prompt('Enter new password for ' + u.fullName);
                              if (np) {
                                authService.resetPassword(u.id, np);
                                alert('Password reset successful!');
                              }
                            }}
                          >
                            <Settings size={14} color="#64748b" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            
            <div style={{ padding: '20px', borderTop: '1px solid #e2e8f0', display: 'flex', justifyContent: 'flex-end', background: '#f8fafc', borderRadius: '0 0 12px 12px' }}>
              <button className="cancel-btn" onClick={() => setShowSettingsModal(false)}>Close Settings</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

export default App;
