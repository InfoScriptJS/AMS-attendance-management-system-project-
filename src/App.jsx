import React, { useState, useEffect, useRef } from 'react';
import * as XLSX from 'xlsx';
import { saveData, subscribeToAll } from './services/dbService';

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

/**
 * Attendance Management System Component
 * 
 * A comprehensive application for tracking employee attendance across multiple courses
 * and time slots. Features include:
 * - Split-panel layout with draggable divider (20% controls, 80% table)
 * - Add/edit/delete employees, courses, and attendance records
 * - Filter attendance by person
 * - Lock/unlock functionality to prevent accidental modifications
 * - Export to Excel functionality
 * - Persistent data storage using localStorage
 * - Hover tooltips for statistics
 */
function App() {
  // Get today's date in YYYY-MM-DD format according to Indian Standard Time (IST)
  const today = new Date().toLocaleDateString('en-CA', { timeZone: 'Asia/Kolkata' });

  // ============= STATE DECLARATIONS =============

  // List of employees
  const [persons, setPersons] = useState(['Shakun', 'Mijan', 'Advait', 'Shivaji', 'Anshu']);

  // Attendance data structure: { date: { slot: { person: course } } }
  const [data, setData] = useState({});

  // List of available courses for attendance
  const [courses, setCourses] = useState(['Python', 'JavaScript', 'React', 'Java']);

  // Current cell being edited: { date, slot, person }
  const [editing, setEditing] = useState(null);

  // Value being edited in the cell
  const [editValue, setEditValue] = useState('');

  // Filter: selected person for display filtering
  const [filterPerson, setFilterPerson] = useState('');

  // Modal visibility: Add new course dialog
  const [showAddCourse, setShowAddCourse] = useState(false);

  // New course name input
  const [newCourseName, setNewCourseName] = useState('');

  // Currently editing course index
  const [editingCourseIndex, setEditingCourseIndex] = useState(null);

  // Currently editing course name
  const [editingCourseName, setEditingCourseName] = useState('');

  // Modal visibility: Manage employees dialog
  const [showManageEmployees, setShowManageEmployees] = useState(false);

  // New employee name input
  const [newEmployeeName, setNewEmployeeName] = useState('');

  // Currently editing employee index
  const [editingEmployeeIndex, setEditingEmployeeIndex] = useState(null);

  // Currently editing employee name
  const [editingEmployeeName, setEditingEmployeeName] = useState('');

  // Lock state: prevents accidental cell modifications when true
  const [isLocked, setIsLocked] = useState(true);

  // Left panel width percentage (20% controls, 80% table by default)
  const [leftWidth, setLeftWidth] = useState(20);

  // Track which stat item is being hovered for tooltip display
  const [hoveredStat, setHoveredStat] = useState(null);

  // Add Data dropdown visibility state
  const [showAddDataDropdown, setShowAddDataDropdown] = useState(false);

  // Active tab state for bottom navigation
  const [activeTab, setActiveTab] = useState('dashboard');

  // Timeline specific state
  const [timelineData, setTimelineData] = useState({});
  const [editingTimeline, setEditingTimeline] = useState(null); // { course, dateStr }

  const [courseDetails, setCourseDetails] = useState({});
  const [editingCourseDetail, setEditingCourseDetail] = useState(null); // { course, field }

  // Timeline Options specific state
  const [timelineOptions, setTimelineOptions] = useState(defaultTimelineOptions);
  const [showManageTimelineOptions, setShowManageTimelineOptions] = useState(false);
  const [newOptionValue, setNewOptionValue] = useState('');
  const [newOptionLabel, setNewOptionLabel] = useState('');
  const [editingOptionIndex, setEditingOptionIndex] = useState(null);
  const [editingOptionValue, setEditingOptionValue] = useState('');
  const [editingOptionLabel, setEditingOptionLabel] = useState('');

  const [timelineDates, setTimelineDates] = useState(() => {
    // Default: 30 days past, 60 days future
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

  // Dashboard To Do List state
  const [todoList, setTodoList] = useState(Array.from({ length: 5 }, (_, i) => ({ id: i + 1, task: '', detail: '' })));
  const [editingTodo, setEditingTodo] = useState(null); // { id, field }

  // Reference to track dragging state across global mouse events
  const isDraggingRef = useRef(false);

  // Loading state for initial data fetch
  const [isLoading, setIsLoading] = useState(true);

  // ============= EFFECT FOR FIREBASE SYNC =============
  useEffect(() => {
    const unsub = subscribeToAll({
      attendanceData: setData,
      persons: setPersons,
      courses: setCourses,
      timelineData: setTimelineData,
      courseDetails: setCourseDetails,
      timelineOptions: setTimelineOptions,
      timelineDates: setTimelineDates,
      dashboardTodos: setTodoList,
      isLocked: setIsLocked
    });

    // Mark as loaded once we have a connection (or after a timeout)
    const timeout = setTimeout(() => setIsLoading(false), 2000);

    return () => {
      unsub();
      clearTimeout(timeout);
    };
  }, []);

  // Persistence is now handled explicitly in handlers to ensure data integrity and prevent sync loops.

  // ============= EFFECT FOR SPLIT PANEL DRAGGING =============
  /**
   * Set up global mouse event listeners for draggable divider
   * This allows smooth dragging across the entire viewport
   * Clean up listeners when component unmounts
   */
  useEffect(() => {
    // Handle mouse release anywhere on the page
    const handleGlobalMouseUp = () => {
      isDraggingRef.current = false;
      document.body.style.userSelect = 'auto';
      document.body.style.cursor = 'auto';
    };

    // Handle mouse movement for smooth divider dragging
    const handleGlobalMouseMove = (e) => {
      if (!isDraggingRef.current) return;
      
      const container = document.querySelector('.app-container');
      if (!container) return;
      
      // Calculate new left panel width based on mouse position
      const containerRect = container.getBoundingClientRect();
      const newLeftWidth = ((e.clientX - containerRect.left) / containerRect.width) * 100;
      
      // Constrain width between 20% and 80% for usable layout
      if (newLeftWidth >= 20 && newLeftWidth <= 80) {
        setLeftWidth(newLeftWidth);
      }
    };

    // Attach global event listeners
    window.addEventListener('mouseup', handleGlobalMouseUp);
    window.addEventListener('mousemove', handleGlobalMouseMove);

    // Cleanup: remove event listeners when component unmounts
    return () => {
      window.removeEventListener('mouseup', handleGlobalMouseUp);
      window.removeEventListener('mousemove', handleGlobalMouseMove);
    };
  }, []);

  // Scroll to current date in timeline and dashboard views on load
  useEffect(() => {
    if (activeTab === 'timeline') {
      const scrollToCurrentDate = () => {
        const wrapper = document.querySelector('.timeline-matrix-wrapper');
        const currentDayHeader = document.querySelector('.current-day-timeline-header');
        const courseColumn = document.querySelector('.course-column-header');
        
        if (wrapper && currentDayHeader) {
          const stickyWidth = courseColumn ? courseColumn.offsetWidth : 150;
          wrapper.scrollLeft = currentDayHeader.offsetLeft - stickyWidth;
        }
      };
      setTimeout(scrollToCurrentDate, 100);
    } else if (activeTab === 'dashboard') {
      const scrollToCurrentDate = () => {
        const wrapper = document.querySelector('.dashboard-gantt-container');
        const currentDayHeader = document.querySelector('.dashboard-gantt-table .current-day-timeline-header');
        
        if (wrapper && currentDayHeader) {
          // Dashboard has 3 sticky columns, roughly 250+80+100 = 430px total width
          wrapper.scrollLeft = currentDayHeader.offsetLeft - 430;
        }
      };
      setTimeout(scrollToCurrentDate, 100);
    }
  }, [activeTab, timelineDates.length]);

  // ============= UTILITY FUNCTIONS =============

  /**
   * Determine CSS class for table cell based on attendance value
   * @param {string} value - The attendance value (course name, 'Weekend', 'Leave', or empty)
   * @returns {string} CSS class name for styling
   */
  const getCellClass = (value) => {
    if (value === 'Weekend') return 'cell-weekend';
    if (value === 'Leave') return 'cell-leave';
    if (value && value !== 'Weekend' && value !== 'Leave') return 'cell-course';
    return '';
  };

  // ============= ATTENDANCE CELL EDITING =============

  /**
   * Initiate cell editing: load current value and set editing context
   * @param {string} date - The date of the cell
   * @param {string} slot - The time slot (I, II, III, IV)
   * @param {string} person - The employee name
   */
  const startEdit = (date, slot, person) => {
    const value = data[date]?.[slot]?.[person] || '';
    setEditValue(value);
    setEditing({ date, slot, person });
  };

  /**
   * Save the edited cell value to state and close editor
   */
  const saveEdit = () => {
    const newData = { ...data };
    if (!newData[editing.date]) newData[editing.date] = {};
    if (!newData[editing.date][editing.slot]) newData[editing.date][editing.slot] = {};
    newData[editing.date][editing.slot][editing.person] = editValue;
    setData(newData);
    saveData('Allocation/attendanceData', newData);
    setEditing(null);
  };

  /**
   * Cancel editing and close the editor without saving
   */
  const cancelEdit = () => {
    setEditing(null);
  };

  /**
   * Delete the attendance entry for a cell
   */
  const deleteEntry = () => {
    const newData = { ...data };
    if (newData[editing.date]?.[editing.slot]?.[editing.person]) {
      delete newData[editing.date][editing.slot][editing.person];
      setData(newData);
      saveData('Allocation/attendanceData', newData);
    }
    setEditing(null);
  };

  // ============= COURSE MANAGEMENT =============

  /**
   * Add a new course to the courses list
   * Prevents duplicates and trims whitespace
   */
  const addNewCourse = () => {
    if (newCourseName.trim() && !courses.includes(newCourseName.trim())) {
      const updated = [...courses, newCourseName.trim()];
      setCourses(updated);
      saveData('Allocation/courses', updated);
      setNewCourseName('');
    }
  };

  /**
   * Delete a course by index
   * @param {number} index - Index of the course to delete
   */
  const deleteCourse = (index) => {
    const updatedCourses = courses.filter((_, i) => i !== index);
    setCourses(updatedCourses);
    saveData('Allocation/courses', updatedCourses);
  };

  /**
   * Start editing a course: load current name into edit field
   * @param {number} index - Index of the course to edit
   * @param {string} courseName - Current name of the course
   */
  const startEditCourse = (index, courseName) => {
    setEditingCourseIndex(index);
    setEditingCourseName(courseName);
  };

  /**
   * Save course changes: validate and update the course name
   * @param {number} index - Index of the course to save
   */
  const saveEditCourse = (index) => {
    if (editingCourseName.trim() && !courses.includes(editingCourseName.trim())) {
      const updatedCourses = [...courses];
      updatedCourses[index] = editingCourseName.trim();
      setCourses(updatedCourses);
      saveData('Allocation/courses', updatedCourses);
      setEditingCourseIndex(null);
    }
  };

  /**
   * Cancel course editing and close the edit field
   */
  const cancelEditCourse = () => {
    setEditingCourseIndex(null);
  };

  // ============= EMPLOYEE MANAGEMENT =============

  /**
   * Add a new employee to the employees list
   * Prevents duplicates and trims whitespace
   */
  const addNewEmployee = () => {
    if (newEmployeeName.trim() && !persons.includes(newEmployeeName.trim())) {
      const updated = [...persons, newEmployeeName.trim()];
      setPersons(updated);
      saveData('Allocation/persons', updated);
      setNewEmployeeName('');
    }
  };

  /**
   * Delete an employee by index
   * @param {number} index - Index of the employee to delete
   */
  const deleteEmployee = (index) => {
    const updatedPersons = persons.filter((_, i) => i !== index);
    setPersons(updatedPersons);
    saveData('Allocation/persons', updatedPersons);
  };

  /**
   * Start editing an employee: load current name into edit field
   * @param {number} index - Index of the employee to edit
   * @param {string} employeeName - Current name of the employee
   */
  const startEditEmployee = (index, employeeName) => {
    setEditingEmployeeIndex(index);
    setEditingEmployeeName(employeeName);
  };

  /**
   * Save employee changes: validate and update the employee name
   * @param {number} index - Index of the employee to save
   */
  const saveEditEmployee = (index) => {
    if (editingEmployeeName.trim() && !persons.includes(editingEmployeeName.trim())) {
      const updatedPersons = [...persons];
      updatedPersons[index] = editingEmployeeName.trim();
      setPersons(updatedPersons);
      saveData('Allocation/persons', updatedPersons);
      setEditingEmployeeIndex(null);
    }
  };

  /**
   * Cancel employee editing and close the edit field
   */
  const cancelEditEmployee = () => {
    setEditingEmployeeIndex(null);
  };

  /**
   * Toggle the lock state to prevent/allow cell editing
   * When locked: cells cannot be clicked to edit
   * When unlocked: cells can be edited
   */
  const toggleLock = () => {
    const nextLocked = !isLocked;
    setIsLocked(nextLocked);
    saveData('Allocation/isLocked', nextLocked);
  };

  // ============= TIMELINE OPTIONS MANAGEMENT =============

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


  const handleUpdateTimelineData = async () => {
    if (!selectedRemoveDate) return;
    
    const index = timelineDates.indexOf(selectedRemoveDate);
    if (index === -1) return;
    
    // 1. Keep dates before this index
    const newDates = timelineDates.slice(0, index);
    setTimelineDates(newDates);
    
    // 2. Remove entries from timelineData
    const datesToRemove = timelineDates.slice(index);
    const newData = { ...timelineData };
    
    Object.keys(newData).forEach(course => {
      datesToRemove.forEach(d => {
        if (newData[course] && newData[course][d]) {
          delete newData[course][d];
        }
      });
    });
    
    setTimelineData(newData);
    setTimelineDates(newDates);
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

  const cancelEditTimelineOption = () => {
    setEditingOptionIndex(null);
  };

  // ============= SPLIT PANEL DRAGGING HANDLERS =============

  /**
   * Handle mouse down on divider: start dragging
   * @param {Event} e - Mouse event
   */
  const handleMouseDown = (e) => {
    e.preventDefault();
    isDraggingRef.current = true;
    document.body.style.userSelect = 'none';
    document.body.style.cursor = 'col-resize';
  };

  /**
   * Handle mouse up on divider: stop dragging
   */
  const handleMouseUp = () => {
    isDraggingRef.current = false;
    document.body.style.userSelect = 'auto';
    document.body.style.cursor = 'auto';
  };

  // ============= ATTENDANCE OPERATIONS =============

  /**
   * Add a new date to the attendance table
   * Creates entries for all time slots (I, II, III, IV)
   * Automatically calculates next date based on existing records
   */
  const addNewDate = () => {
    const dates = Object.keys(data).sort();
    const lastDate = dates.length > 0 ? dates[dates.length - 1] : today;
    const nextDate = new Date(lastDate);
    nextDate.setDate(nextDate.getDate() + 1);
    const dateStr = nextDate.toISOString().split('T')[0];
    const newData = { ...data };
    if (!newData[dateStr]) {
      newData[dateStr] = {};
      slots.forEach(slot => {
        newData[dateStr][slot] = {};
      });
    }

    // Sync with Timeline
    let updatedTimelineDates = timelineDates;
    if (!timelineDates.includes(dateStr)) {
      updatedTimelineDates = [...timelineDates, dateStr].sort();
      setTimelineDates(updatedTimelineDates);
      saveData('Timeline/dates', updatedTimelineDates);
    }

    setData(newData);
    saveData('Allocation/attendanceData', newData);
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
      slots.forEach(slot => {
        newData[dateStr][slot] = {};
      });
    }

    // Sync with Timeline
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
    
    // 1. Remove from Allocation data
    const datesToRemove = dates.slice(index);
    const newData = { ...data };
    datesToRemove.forEach(d => {
      delete newData[d];
    });
    
    // 2. Remove from Timeline data and dates
    const newTimelineDates = timelineDates.filter(d => !datesToRemove.includes(d));
    const newTimelineData = { ...timelineData };
    Object.keys(newTimelineData).forEach(course => {
      datesToRemove.forEach(d => {
        if (newTimelineData[course] && newTimelineData[course][d]) {
          delete newTimelineData[course][d];
        }
      });
    });
    
    // 3. Update states and Firebase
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
      [course]: {
        ...(timelineData[course] || {}),
        [dateStr]: val
      }
    };
    setTimelineData(newData);
    saveData('Timeline/data', newData);
  };

  const handleTodoChange = (id, field, value) => {
    const newList = todoList.map(todo => 
      todo.id === id ? { ...todo, [field]: value } : todo
    );
    setTodoList(newList);
    saveData('Dashboard/todos', newList);
  };

  const updateCourseDetail = (course, field, value) => {
    const updated = {
      ...courseDetails,
      [course]: {
        ...(courseDetails[course] || {}),
        [field]: value
      }
    };
    setCourseDetails(updated);
    saveData('Dashboard/courseDetails', updated);
  };


  /**
   * Export attendance data to Excel file (.xlsx)
   * Creates a spreadsheet with dates, time slots, and employee attendance records
   */
  const exportToExcel = () => {
    const wsData = [];
    // Add header row
    wsData.push(['Date', 'Time Slot', ...persons]);
    
    // Add data rows: iterate through dates and slots
    Object.keys(data).sort().forEach(date => {
      slots.forEach(slot => {
        const row = [date, slot];
        // Add attendance value for each person
        persons.forEach(person => {
          row.push(data[date]?.[slot]?.[person] || '');
        });
        wsData.push(row);
      });
    });
    
    // Create and download Excel file
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Attendance');
    XLSX.writeFile(wb, 'attendance.xlsx');
  };

  // ============= MODAL RENDER FUNCTIONS =============

  /**
   * Render the edit course modal dialog
   * Displays a dropdown to select a course for a single cell
   */
  const renderEdit = () => (
    <div className="modal-overlay">
      <div className="modal-content">
        <h3>Edit Course</h3>
        <select
          value={editValue}
          onChange={e => setEditValue(e.target.value)}
          className="edit-input"
          autoFocus
        >
          <option value="">Select a course</option>
          {courses.map(course => <option key={course} value={course}>{course}</option>)}
        </select>
        <div className="modal-buttons">
          <button className="save-btn" onClick={saveEdit}>Save</button>
          <button className="cancel-btn" onClick={cancelEdit}>Cancel</button>
          <button className="delete-btn" onClick={deleteEntry}>Delete</button>
        </div>
      </div>
    </div>
  );

  /**
   * Render the "Add New Course" modal dialog
   * Allows users to add courses and view/edit/delete existing courses
   */
  const renderAddCourse = () => (
    <div className="modal-overlay">
      <div className="modal-content">
        <h3>Add New Course</h3>
        <input
          type="text"
          value={newCourseName}
          onChange={e => setNewCourseName(e.target.value)}
          className="edit-input"
          placeholder="Enter course name"
          autoFocus
          onKeyPress={e => e.key === 'Enter' && addNewCourse()}
        />
        <div className="courses-list">
          <h4>Existing Courses:</h4>
          <ul>
            {courses.map((course, index) => (
              <li key={index}>
                {editingCourseIndex === index ? (
                  <>
                    <input
                      type="text"
                      value={editingCourseName}
                      onChange={e => setEditingCourseName(e.target.value)}
                      className="edit-course-input"
                      autoFocus
                    />
                    <button className="course-save-btn" onClick={() => saveEditCourse(index)}>✓</button>
                    <button className="course-cancel-btn" onClick={cancelEditCourse}>✕</button>
                  </>
                ) : (
                  <>
                    <span className="course-name">{course}</span>
                    <button className="course-edit-btn" onClick={() => startEditCourse(index, course)}>✎</button>
                    <button className="course-delete-btn" onClick={() => deleteCourse(index)}>🗑</button>
                  </>
                )}
              </li>
            ))}
          </ul>
        </div>
        <div className="modal-buttons">
          <button className="save-btn" onClick={addNewCourse}>Add</button>
          <button className="cancel-btn" onClick={() => setShowAddCourse(false)}>Cancel</button>
        </div>
      </div>
    </div>
  );

  /**
   * Render the "Manage Employees" modal dialog
   * Allows users to add employees and view/edit/delete existing employees
   */
  const renderManageEmployees = () => (
    <div className="modal-overlay">
      <div className="modal-content">
        <h3>Manage Employees</h3>
        <input
          type="text"
          value={newEmployeeName}
          onChange={e => setNewEmployeeName(e.target.value)}
          className="edit-input"
          placeholder="Enter employee name"
          autoFocus
          onKeyPress={e => e.key === 'Enter' && addNewEmployee()}
        />
        <div className="employees-list">
          <h4>Existing Employees:</h4>
          <ul>
            {persons.map((person, index) => (
              <li key={index}>
                {editingEmployeeIndex === index ? (
                  <>
                    <input
                      type="text"
                      value={editingEmployeeName}
                      onChange={e => setEditingEmployeeName(e.target.value)}
                      className="edit-employee-input"
                      autoFocus
                    />
                    <button className="employee-save-btn" onClick={() => saveEditEmployee(index)}>✓</button>
                    <button className="employee-cancel-btn" onClick={cancelEditEmployee}>✕</button>
                  </>
                ) : (
                  <>
                    <span className="employee-name">{person}</span>
                    <button className="employee-edit-btn" onClick={() => startEditEmployee(index, person)}>✎</button>
                    <button className="employee-delete-btn" onClick={() => deleteEmployee(index)}>🗑</button>
                  </>
                )}
              </li>
            ))}
          </ul>
        </div>
        <div className="modal-buttons">
          <button className="save-btn" onClick={addNewEmployee}>Add</button>
          <button className="cancel-btn" onClick={() => setShowManageEmployees(false)}>Cancel</button>
        </div>
      </div>
    </div>
  );

  /**
   * Render the "Manage Timeline Options" modal dialog
   */
  const renderManageTimelineOptions = () => (
    <div className="modal-overlay">
      <div className="modal-content timeline-options-modal">
        <h3>Manage Timeline Options</h3>
        <div className="add-option-group">
          <input
            type="text"
            value={newOptionValue}
            onChange={e => setNewOptionValue(e.target.value)}
            className="edit-input abbrev-input"
            placeholder="Abbreviation (e.g. WE)"
            autoFocus
          />
          <input
            type="text"
            value={newOptionLabel}
            onChange={e => setNewOptionLabel(e.target.value)}
            className="edit-input label-input"
            placeholder="Full Name (e.g. Week End)"
            onKeyPress={e => e.key === 'Enter' && addNewTimelineOption()}
          />
        </div>
        <div className="employees-list options-list">
          <h4>Existing Options:</h4>
          <ul>
            {timelineOptions.map((option, index) => (
              <li key={index}>
                {editingOptionIndex === index ? (
                  <>
                    <input
                      type="text"
                      value={editingOptionValue}
                      onChange={e => setEditingOptionValue(e.target.value)}
                      className="edit-employee-input abbrev-input-small"
                    />
                    <input
                      type="text"
                      value={editingOptionLabel}
                      onChange={e => setEditingOptionLabel(e.target.value)}
                      className="edit-employee-input label-input-small"
                    />
                    <button className="employee-save-btn" onClick={() => saveEditTimelineOption(index)}>✓</button>
                    <button className="employee-cancel-btn" onClick={cancelEditTimelineOption}>✕</button>
                  </>
                ) : (
                  <>
                    <span className="employee-name option-name"><strong>{option.value}</strong> - {option.label}</span>
                    <button className="employee-edit-btn" onClick={() => startEditTimelineOption(index, option)}>✎</button>
                    <button className="employee-delete-btn" onClick={() => deleteTimelineOption(index)}>🗑</button>
                  </>
                )}
              </li>
            ))}
          </ul>
        </div>
        <div className="modal-buttons">
          <button className="save-btn" onClick={addNewTimelineOption}>Add</button>
          <button className="cancel-btn" onClick={() => setShowManageTimelineOptions(false)}>Done</button>
        </div>
      </div>
    </div>
  );

  /**
   * Render the "Remove Date" modal dialog
   */
  const renderRemoveDateModal = () => (
    <div className="modal-overlay">
      <div className="modal-content">
        <h3>Remove Date</h3>
        <p style={{ marginBottom: '15px' }}>
          Select a date to remove. <br/>
          <strong style={{ color: '#d32f2f' }}>Warning:</strong> This will remove the selected date and <strong>ALL</strong> subsequent dates, along with their data.
        </p>
        <select
          value={selectedRemoveDate}
          onChange={(e) => setSelectedRemoveDate(e.target.value)}
          className="edit-input"
          style={{ marginBottom: '20px' }}
        >
          <option value="">Select a date...</option>
          {timelineDates.map((dateStr) => (
            <option key={dateStr} value={dateStr}>{dateStr}</option>
          ))}
        </select>
        <div className="modal-buttons">
          <button className="save-btn" onClick={handleUpdateTimelineData} disabled={!selectedRemoveDate}>Update Data</button>
          <button className="cancel-btn" onClick={() => {
            setShowRemoveDateModal(false);
            setSelectedRemoveDate('');
          }}>Cancel</button>
        </div>
      </div>
    </div>
  );

  /**
   * Render the "Remove Allocation Date" modal dialog
   */
  const renderRemoveAllocDateModal = () => (
    <div className="modal-overlay">
      <div className="modal-content">
        <h3>Remove Allocation Date</h3>
        <p style={{ marginBottom: '15px' }}>
          Select a date to remove. <br/>
          <strong style={{ color: '#d32f2f' }}>Warning:</strong> This will remove the selected date and <strong>ALL</strong> subsequent dates from the allocation plan.
        </p>
        <select
          value={selectedRemoveAllocDate}
          onChange={(e) => setSelectedRemoveAllocDate(e.target.value)}
          className="edit-input"
          style={{ marginBottom: '20px' }}
        >
          <option value="">Select a date...</option>
          {Object.keys(data).sort().map((dateStr) => (
            <option key={dateStr} value={dateStr}>{dateStr}</option>
          ))}
        </select>
        <div className="modal-buttons">
          <button className="save-btn" onClick={handleUpdateAllocationData} disabled={!selectedRemoveAllocDate}>Remove Data</button>
          <button className="cancel-btn" onClick={() => {
            setShowRemoveAllocDateModal(false);
            setSelectedRemoveAllocDate('');
          }}>Cancel</button>
        </div>
      </div>
    </div>
  );

  // ============= MAIN JSX RENDER =============
  /**
   * Main component render with split-panel layout:
   * 
   * STRUCTURE:
   * - Header: Application title
   * - Tab Navigation (at bottom via flex-direction)
   * - Content Area based on active tab:
   *   - Allocation Tab: Split-panel layout (20% controls, 80% table)
   *   - Dashboard Tab: Overview and statistics
   *   - Timeline Tab: Timeline view of attendance
   * - Modals: Edit, Add Course, Manage Employees
   */
  
  const todayIndex = timelineDates.indexOf(today);
  let dashboardDates = [];
  if (todayIndex !== -1) {
    dashboardDates = timelineDates.slice(todayIndex, todayIndex + 7);
  } else {
    // Fallback if today isn't found in the timeline array
    dashboardDates = timelineDates.slice(0, 7);
  }

  // Sort courses so that those with data appear at the top
  const sortedCourses = [...courses].sort((a, b) => {
    const aHasData = Object.keys(timelineData[a] || {}).some(date => timelineData[a][date]);
    const bHasData = Object.keys(timelineData[b] || {}).some(date => timelineData[b][date]);
    if (aHasData && !bHasData) return -1;
    if (!aHasData && bHasData) return 1;
    return 0;
  });

  // Filter courses to only show those with data for TODAY
  const filteredDashboardCourses = sortedCourses.filter(course => {
    return timelineData[course]?.[today];
  });

  if (isLoading) {
    return (
      <div className="loading-screen">
        <div className="loading-spinner"></div>
        <p>Syncing with Cloud Database...</p>
      </div>
    );
  }

  return (
    <div 
      className="app-container" 
      onMouseUp={handleMouseUp}
      onMouseLeave={handleMouseUp}
    >
      {/* Application Header */}
      <div className="app-header">
        <div className="header-content">
          <h1>Attendance Management System</h1>
          <button 
            className="header-lock-btn" 
            onClick={toggleLock}
            title={isLocked ? 'Unlock to edit' : 'Lock to prevent editing'}
          >
            {isLocked ? '🔒' : '🔓'}
          </button>
        </div>
      </div>

      {/* Tab Navigation */}
      <div className="tabs-navigation">
        <button 
          className={`tab-btn ${activeTab === 'dashboard' ? 'active' : ''}`}
          onClick={() => setActiveTab('dashboard')}
        >
          📊 Dashboard
        </button>
        <button 
          className={`tab-btn ${activeTab === 'allocation' ? 'active' : ''}`}
          onClick={() => setActiveTab('allocation')}
        >
          👥 Allocation
        </button>
        <button 
          className={`tab-btn ${activeTab === 'timeline' ? 'active' : ''}`}
          onClick={() => setActiveTab('timeline')}
        >
          📅 Timeline
        </button>
      </div>
      
      {/* Main Content Area */}
      {/* Dashboard Tab */}
      {activeTab === 'dashboard' && (
        <div className="app-content">
          <div className="dashboard-container">
            <div className="dashboard-content">
              <h2>Dashboard Overview</h2>
              <div className="dashboard-layout" style={{ display: 'flex', gap: '24px', width: '100%', alignItems: 'flex-start' }}>
                <div className="dashboard-gantt-container" style={{ flex: 1, marginTop: '10px', overflowX: 'auto', border: '1px solid #ccc', maxHeight: '600px' }}>
                <table className="timeline-matrix-table dashboard-gantt-table" style={{ width: '100%', borderCollapse: 'collapse' }}>
                  <thead>
                    <tr>
                      <th className="super-header-container" colSpan="4">Today & Tomorrow Task Detail</th>
                      {dashboardDates.length > 0 && (
                        <th className="super-header-date-right" colSpan={dashboardDates.length}>
                          {new Date(today).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }).replace(/ /g, '-')}
                        </th>
                      )}
                    </tr>
                    <tr>
                      <th className="header-index">#</th>
                      <th className="header-course">Course Name</th>
                      <th className="header-phase">Phase</th>
                      <th className="header-waiting">Waiting Time</th>
                      {dashboardDates.map((dateStr, i) => {
                        const d = new Date(dateStr);
                        const day = d.getDate();
                        const month = d.toLocaleString('default', { month: 'short' });
                        const isToday = dateStr === today;
                        return (
                          <th key={i} className="header-date-blue">
                            {isToday ? 'Today Task Detail' : `${day}-${month}`}
                          </th>
                        );
                      })}
                    </tr>
                  </thead>
                  <tbody>
                    {filteredDashboardCourses.map((course, idx) => {
                      const phaseVal = courseDetails[course]?.phase || '';
                      const waitingVal = courseDetails[course]?.waitingTime || '';
                      const isEditingPhase = editingCourseDetail?.course === course && editingCourseDetail?.field === 'phase';
                      const isEditingWaiting = editingCourseDetail?.course === course && editingCourseDetail?.field === 'waitingTime';
                      
                      return (
                        <tr key={idx}>
                          <td className="cell-index">{idx + 1}</td>
                          <td className="cell-course-name">{course}</td>
                          <td 
                            className="cell-phase-yellow"
                            onClick={() => setEditingCourseDetail({ course, field: 'phase' })}
                          >
                            {isEditingPhase ? (
                              <input 
                                autoFocus
                                className="timeline-edit-input"
                                value={phaseVal}
                                onChange={e => updateCourseDetail(course, 'phase', e.target.value)}
                                onBlur={() => setEditingCourseDetail(null)}
                                onKeyDown={e => e.key === 'Enter' && setEditingCourseDetail(null)}
                              />
                            ) : phaseVal}
                          </td>
                          <td 
                            className="cell-waiting-light"
                            onClick={() => setEditingCourseDetail({ course, field: 'waitingTime' })}
                          >
                            {isEditingWaiting ? (
                              <input 
                                autoFocus
                                className="timeline-edit-input"
                                value={waitingVal}
                                onChange={e => updateCourseDetail(course, 'waitingTime', e.target.value)}
                                onBlur={() => setEditingCourseDetail(null)}
                                onKeyDown={e => e.key === 'Enter' && setEditingCourseDetail(null)}
                              />
                            ) : waitingVal}
                          </td>
                          {dashboardDates.map((dateStr, i) => {
                            const d = new Date(dateStr);
                            const dayOfWeek = d.getDay();
                            const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;
                            const cellValue = timelineData[course]?.[dateStr] || '';
                            const label = timelineOptions.find(opt => opt.value === cellValue)?.label || cellValue;
                            
                            let cellClass = "cell-data-blue";
                            if (isWeekend) cellClass = "cell-weekend-black";
                            else if (label.includes("C-Tech Development")) cellClass += " task-highlight-green";

                            return (
                              <td key={i} className={cellClass}>
                                {isWeekend ? 'Week End' : label}
                              </td>
                            );
                          })}
                        </tr>
                      );
                    })}
                    {/* Add empty rows to maintain minimum height (at least 6 rows total) */}
                    {Array.from({ length: Math.max(0, 6 - filteredDashboardCourses.length) }).map((_, i) => (
                      <tr key={`empty-${i}`}>
                        <td className="cell-index">{filteredDashboardCourses.length + i + 1}</td>
                        <td className="cell-course-name"></td>
                        <td className="cell-phase-yellow"></td>
                        <td className="cell-waiting-light"></td>
                        {dashboardDates.map((dateStr, j) => {
                          const d = new Date(dateStr);
                          const dayOfWeek = d.getDay();
                          const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;
                          return (
                            <td key={j} className={isWeekend ? "cell-weekend-black" : "cell-data-blue"}>
                              {isWeekend ? 'Week End' : ''}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="dashboard-stats-sidebar" style={{ width: '280px', flexShrink: 0, marginTop: '10px' }}>
                <h3 style={{ color: '#0078D4', fontSize: '15px', fontWeight: '700', textTransform: 'uppercase', letterSpacing: '0.5px', borderBottom: '2px solid #0078D4', paddingBottom: '8px', margin: '0 0 16px 0' }}>STATISTICS</h3>
                <div className="dashboard-stats" style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                  <div className="dashboard-stat-card-small">
                    <span>Total Employees:</span>
                    <strong>{persons.length}</strong>
                  </div>
                  <div className="dashboard-stat-card-small">
                    <span>Total Courses:</span>
                    <strong>{courses.length}</strong>
                  </div>
                  <div className="dashboard-stat-card-small">
                    <span>Total Records:</span>
                    <strong>{Object.keys(data).filter(date => {
                      const hasData = Object.keys(data[date]).some(slot => 
                        Object.keys(data[date][slot]).some(person => data[date][slot][person])
                      );
                      return hasData;
                    }).length}</strong>
                  </div>
                </div>
              </div>
            </div>
            
            <div className="dashboard-allocation-container" style={{ marginTop: '30px', overflowX: 'auto', marginBottom: '20px' }}>
              <table className="dashboard-allocation-table" style={{ width: '100%', borderCollapse: 'collapse' }}>
                <thead>
                  <tr>
                    <th className="alloc-super-header" colSpan={persons.length + 2}>
                      Allocation Plan: <span style={{ marginLeft: '10px' }}>{today}</span>
                    </th>
                  </tr>
                  <tr>
                    <th className="alloc-date-header">Date</th>
                    <th className="alloc-slot-header">Time Slot</th>
                    {persons.map(p => <th key={p} className="alloc-person-header">{p}</th>)}
                  </tr>
                </thead>
                <tbody>
                  {slots.map((slot, slotIndex) => (
                    <tr key={slot}>
                      <td className="alloc-date-cell">{today}</td>
                      <td className="alloc-slot-cell">{slot}</td>
                      {persons.map(person => {
                        const cellValue = data[today]?.[slot]?.[person] || '';
                        return (
                          <td key={person} className="alloc-value-cell">
                            {cellValue}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            
            <div className="dashboard-todo-container" style={{ marginTop: '20px', marginBottom: '30px' }}>
              <table className="dashboard-todo-table" style={{ width: '100%', borderCollapse: 'collapse' }}>
                <thead>
                  <tr>
                    <th className="todo-id-header">#</th>
                    <th className="todo-task-header">To Do List</th>
                    <th className="todo-detail-header">Detail</th>
                  </tr>
                </thead>
                <tbody>
                  {todoList.map((todo, index) => {
                    const isEditingTask = editingTodo?.id === todo.id && editingTodo?.field === 'task';
                    const isEditingDetail = editingTodo?.id === todo.id && editingTodo?.field === 'detail';
                    
                    return (
                      <tr key={todo.id} className={index % 2 === 0 ? "todo-row-even" : "todo-row-odd"}>
                        <td className="todo-id-cell">{todo.id}</td>
                        <td 
                          className="todo-task-cell"
                          onClick={() => setEditingTodo({ id: todo.id, field: 'task' })}
                        >
                          {isEditingTask ? (
                            <input 
                              autoFocus
                              className="timeline-edit-input"
                              style={{ color: '#d32f2f' }}
                              value={todo.task}
                              onChange={e => handleTodoChange(todo.id, 'task', e.target.value)}
                              onBlur={() => setEditingTodo(null)}
                              onKeyDown={e => e.key === 'Enter' && setEditingTodo(null)}
                            />
                          ) : (
                            <span style={{ color: '#d32f2f', fontWeight: 'bold' }}>{todo.task}</span>
                          )}
                        </td>
                        <td 
                          className="todo-detail-cell"
                          onClick={() => setEditingTodo({ id: todo.id, field: 'detail' })}
                        >
                          {isEditingDetail ? (
                            <input 
                              autoFocus
                              className="timeline-edit-input"
                              style={{ color: '#d32f2f' }}
                              value={todo.detail}
                              onChange={e => handleTodoChange(todo.id, 'detail', e.target.value)}
                              onBlur={() => setEditingTodo(null)}
                              onKeyDown={e => e.key === 'Enter' && setEditingTodo(null)}
                            />
                          ) : (
                            <span style={{ color: '#d32f2f', fontWeight: 'bold' }}>{todo.detail}</span>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    )}

      {/* Allocation Tab - Current Layout */}
      {activeTab === 'allocation' && (
        <div className="app-content">
          {/* LEFT PANEL (20%): Controls and Statistics */}
          {/* Left Panel - Controls */}
          <div className="left-panel" style={{ width: `${leftWidth}%` }}>
            <div className="controls-panel">
              {/* Add Data Dropdown Section */}
              <div className="control-section">
                <h3>Add Data</h3>
                <div className="control-group">
                  <button 
                    className="control-btn btn-add-data-dropdown" 
                    onClick={() => setShowAddDataDropdown(!showAddDataDropdown)}
                  >
                    {showAddDataDropdown ? '▼ Close' : '▶ Open'} Menu
                  </button>
                  
                  {showAddDataDropdown && (
                    <div className="add-data-dropdown">
                      <button className="dropdown-btn btn-add-date" onClick={() => {
                        addPastAllocationDate();
                        setShowAddDataDropdown(false);
                      }}>
                        ➕ Add Past Date
                      </button>
                      <button className="dropdown-btn btn-add-date" onClick={() => {
                        addNewDate();
                        setShowAddDataDropdown(false);
                      }}>
                        ➕ Add Date (End)
                      </button>
                      <button className="dropdown-btn btn-add-date" onClick={() => {
                        setShowRemoveAllocDateModal(true);
                        setShowAddDataDropdown(false);
                      }}>
                        ➖ Remove Date
                      </button>
                      <button className="dropdown-btn btn-export" onClick={() => {
                        exportToExcel();
                        setShowAddDataDropdown(false);
                      }}>
                        📊 Export to Excel
                      </button>
                      <button className="dropdown-btn btn-add-course" onClick={() => {
                        setShowAddCourse(true);
                        setShowAddDataDropdown(false);
                      }}>
                        + Add New Course
                      </button>
                      <button className="dropdown-btn btn-manage-emp" onClick={() => {
                        setShowManageEmployees(true);
                        setShowAddDataDropdown(false);
                      }}>
                        👥 Manage Employees
                      </button>
                    </div>
                  )}
                </div>
              </div>

              {/* Filter Section */}
              <div className="control-section">
                <h3>Filter & Options</h3>
                <div className="control-group">
                  <label>Filter by Person:</label>
                  <select value={filterPerson} onChange={e => setFilterPerson(e.target.value)} className="control-select">
                    <option value="">All</option>
                    {persons.map(p => <option key={p} value={p}>{p}</option>)}
                  </select>
                </div>
              </div>

              <div className="stats-section">
                <h3>Statistics</h3>
                <div 
                  className="stat-item" 
                  onMouseEnter={() => setHoveredStat('employees')}
                  onMouseLeave={() => setHoveredStat(null)}
                >
                  <span>Total Employees:</span>
                  <strong>{persons.length}</strong>
                  {hoveredStat === 'employees' && (
                    <div className="tooltip">
                      <div className="tooltip-title">All Employees:</div>
                      <ul className="tooltip-list">
                        {persons.map((person, index) => (
                          <li key={index}>{person}</li>
                        ))}
                      </ul>
                    </div>
                  )}
                </div>
                <div 
                  className="stat-item"
                  onMouseEnter={() => setHoveredStat('courses')}
                  onMouseLeave={() => setHoveredStat(null)}
                >
                  <span>Total Courses:</span>
                  <strong>{courses.length}</strong>
                  {hoveredStat === 'courses' && (
                    <div className="tooltip">
                      <div className="tooltip-title">All Courses:</div>
                      <ul className="tooltip-list">
                        {courses.map((course, index) => (
                          <li key={index}>{course}</li>
                        ))}
                      </ul>
                    </div>
                  )}
                </div>
                <div 
                  className="stat-item"
                  onMouseEnter={() => setHoveredStat('records')}
                  onMouseLeave={() => setHoveredStat(null)}
                >
                  <span>Total Records:</span>
                  <strong>{Object.keys(data).filter(date => {
                    const hasData = Object.keys(data[date]).some(slot => 
                      Object.keys(data[date][slot]).some(person => data[date][slot][person])
                    );
                    return hasData;
                  }).length}</strong>
                  {hoveredStat === 'records' && (
                    <div className="tooltip">
                      <div className="tooltip-title">Dates with Data:</div>
                      <ul className="tooltip-list">
                        {Object.keys(data).sort().filter(date => {
                          const hasData = Object.keys(data[date]).some(slot => 
                            Object.keys(data[date][slot]).some(person => data[date][slot][person])
                          );
                          return hasData;
                        }).length > 0 ? (
                          Object.keys(data).sort().filter(date => {
                            const hasData = Object.keys(data[date]).some(slot => 
                              Object.keys(data[date][slot]).some(person => data[date][slot][person])
                            );
                            return hasData;
                          }).map((date, index) => (
                            <li key={index}>{date}</li>
                          ))
                        ) : (
                          <li>No records yet</li>
                        )}
                      </ul>
                    </div>
                  )}
                </div>
              </div>
            </div>
          </div>

          {/* Draggable Divider */}
          <div 
            className="divider"
            onMouseDown={handleMouseDown}
          />

          {/* Right Panel - Table */}
          <div className="right-panel" style={{ width: `${100 - leftWidth}%` }}>
            <div className="table-container">
              <table className="attendance-table">
                <thead>
                  <tr>
                    <th>Date</th>
                    <th>Time Slot</th>
                    {persons.filter(p => !filterPerson || p === filterPerson).map(p => <th key={p}>{p}</th>)}
                  </tr>
                </thead>
                <tbody>
                  {Object.keys(data).sort().reverse().map(date =>
                    slots.map((slot, slotIndex) => (
                      <tr key={`${date}-${slot}`} className={`${date === today ? 'current-day' : ''} ${slotIndex === slots.length - 1 ? 'date-separator' : ''}`}>
                        <td>{date}</td>
                        <td>{slot}</td>
                        {persons.filter(p => !filterPerson || p === filterPerson).map(person => (
                          <td
                            key={person}
                            className={`${getCellClass(data[date]?.[slot]?.[person])} ${isLocked ? 'locked' : ''}`}
                            onClick={() => !isLocked && startEdit(date, slot, person)}
                          >
                            {data[date]?.[slot]?.[person] || ''}
                          </td>
                        ))}
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* Timeline Tab */}
      {activeTab === 'timeline' && (
        <div className="app-content">
          {/* LEFT PANEL (20%): Controls and Statistics */}
          <div className="left-panel" style={{ width: `${leftWidth}%` }}>
            <div className="controls-panel">
              <div className="control-section">
                <h3>Update Date</h3>
                <div className="control-group">
                  <button 
                    className="control-btn btn-add-data-dropdown" 
                    onClick={() => setShowTimelineDateDropdown(!showTimelineDateDropdown)}
                  >
                    {showTimelineDateDropdown ? '▼ Close' : '▶'} Add/Remove Date
                  </button>
                  {showTimelineDateDropdown && (
                    <div className="add-data-dropdown" style={{ marginTop: '5px' }}>
                      <button 
                        className="dropdown-btn" 
                        onClick={addPastTimelineDate}
                      >
                        ➕ Add Past Date
                      </button>
                      <button 
                        className="dropdown-btn" 
                        onClick={addTimelineDate}
                      >
                        ➕ Add Date (End)
                      </button>
                      <button 
                        className="dropdown-btn" 
                        onClick={() => {
                          setShowTimelineDateDropdown(false);
                          setShowRemoveDateModal(true);
                        }}
                      >
                        ➖ Remove Date
                      </button>
                    </div>
                  )}
                </div>
              </div>
              <div className="control-section">
                <h3>Timeline Settings</h3>
                <div className="control-group">
                  <button 
                    className="control-btn" 
                    style={{ textAlign: 'left' }}
                    onClick={() => setShowManageTimelineOptions(true)}
                  >
                    ⚙ Manage Options
                  </button>
                </div>
              </div>
            </div>
          </div>

          {/* Draggable Divider */}
          <div 
            className="divider"
            onMouseDown={handleMouseDown}
          />

          {/* Right Panel - Table */}
          <div className="right-panel" style={{ width: `${100 - leftWidth}%` }}>
            <div className="timeline-container">
              <div className="timeline-matrix-wrapper">
              <table className="timeline-matrix-table">
                <thead>
                  <tr>
                    <th className="matrix-header-cell empty-top-left"></th>
                    <th className="matrix-header-cell project-start-header" colSpan={Math.min(3, timelineDates.length)}>Project Start Date</th>
                    {timelineDates.length > 3 && (
                      <th className="matrix-header-cell training-dates-header" colSpan={timelineDates.length - 3}>Training Dates</th>
                    )}
                  </tr>
                  <tr>
                    <th className="course-column-header">Course Name</th>
                    {timelineDates.map((dateStr, i) => {
                      const [y, m, dNum] = dateStr.split('-');
                      const d = new Date(y, parseInt(m)-1, dNum);
                      const day = d.getDate();
                      const month = d.toLocaleString('default', { month: 'short' });
                      const isToday = dateStr === today;
                      return (
                        <th key={i} className={`date-column-header ${isToday ? 'current-day-timeline-header' : ''}`}>{day}-{month}</th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {sortedCourses.map((course, idx) => (
                    <tr key={idx}>
                      <td className="course-name-cell">{course}</td>
                      {timelineDates.map((dateStr, i) => {
                        const [y, m, dNum] = dateStr.split('-');
                        const d = new Date(y, parseInt(m)-1, dNum);
                        const dayOfWeek = d.getDay();
                        const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;
                        const isToday = dateStr === today;
                        const isEditing = editingTimeline && editingTimeline.course === course && editingTimeline.dateStr === dateStr;
                        const cellValue = timelineData[course]?.[dateStr] || '';

                        return (
                          <td 
                            key={i} 
                            className={`timeline-cell ${isWeekend ? 'weekend-cell' : 'weekday-cell'} ${cellValue && !isWeekend ? 'has-data' : ''} ${isToday ? 'current-day-timeline-cell' : ''}`}
                            onClick={() => {
                              if (!isWeekend) {
                                setEditingTimeline({ course, dateStr });
                              }
                            }}
                          >
                            {isWeekend ? 'WE' : (
                              isEditing ? (
                                <select 
                                  autoFocus
                                  className="timeline-dropdown"
                                  value={cellValue}
                                  onChange={(e) => updateTimelineCell(course, dateStr, e.target.value)}
                                  onBlur={() => setEditingTimeline(null)}
                                >
                                  <option value="">Select status</option>
                                  {timelineOptions.map(opt => (
                                    <option key={opt.value} value={opt.value}>{opt.value} - {opt.label}</option>
                                  ))}
                                </select>
                              ) : cellValue
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
          </div>
        </div>
      )}

      {editing && renderEdit()}
      {showAddCourse && renderAddCourse()}
      {showManageEmployees && renderManageEmployees()}
      {showManageTimelineOptions && renderManageTimelineOptions()}
      {showRemoveDateModal && renderRemoveDateModal()}
      {showRemoveAllocDateModal && renderRemoveAllocDateModal()}
    </div>
  );
}

export default App;