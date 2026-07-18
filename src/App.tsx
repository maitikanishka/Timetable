import { useState, useRef } from 'react';
import { 
  Download, 
  Upload, 
  Info, 
  Calendar, 
  Users, 
  AlertCircle, 
  HelpCircle, 
  CheckCircle2, 
  ChevronRight, 
  X, 
  FileSpreadsheet, 
  Activity, 
  Clock 
} from 'lucide-react';
import * as XLSX from 'xlsx';

// --- DATA STRUCTURES & INTERFACES ---
interface Resource {
  name: string;
  maxHours: number;
  minHours: number;
  absentDays: string[]; // List of YYYY-MM-DD strings
}

interface Department {
  name: string;
  minHours: number;
  maxHours: number;
}

interface Mapping {
  resourceName: string;
  departmentName: string;
  isFeasible: boolean;
  minDays: number;
  maxDays: number;
}

interface ScheduleEntry {
  date: string;       // YYYY-MM-DD
  resourceName: string;
  departmentName: string;
  hours: number;
}

interface Violation {
  type: 'resource_min_hours' | 'resource_max_hours' | 'dept_min_hours' | 'dept_max_hours' | 'mapping_min_days' | 'mapping_max_days' | 'absence' | 'overlap';
  description: string;
  severity: 'warning' | 'error';
}

interface ScheduleSolution {
  id: number;
  entries: ScheduleEntry[];
  violations: Violation[];
  score: number; // Penalty score (0 means perfect)
}

function App() {
  // --- UI STATES ---
  const [showHowTo, setShowHowTo] = useState(false);
  const [isProcessing, setIsProcessing] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [successMessage, setSuccessMessage] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // --- MODEL INPUT STATES ---
  const [resources, setResources] = useState<Resource[]>([]);
  const [departments, setDepartments] = useState<Department[]>([]);
  const [mappings, setMappings] = useState<Mapping[]>([]);
  const [horizonStart, setHorizonStart] = useState('2026-08-01');
  const [horizonEnd, setHorizonEnd] = useState('2026-08-07');
  const [defaultAbsences, setDefaultAbsences] = useState<string[]>(['Saturday', 'Sunday']);

  // --- SOLVER RESULT STATES ---
  const [solutions, setSolutions] = useState<ScheduleSolution[]>([]);
  const [currentSolutionIdx, setCurrentSolutionIdx] = useState(0);

  // --- TEMPLATE DOWNLOAD GENERATOR ---
  const handleDownloadTemplate = () => {
    try {
      // 1. Resources sheet data with one example row
      const resourcesData = [
        {
          "Resource Name": "Dr. Sarah Jenkins",
          "Min Total Hours": 20,
          "Max Total Hours": 40,
          "Specific Absent Days (YYYY-MM-DD separated by commas)": "2026-08-04,2026-08-05"
        }
      ];

      // 2. Departments sheet data with example rows
      const departmentsData = [
        {
          "Department Name": "Emergency",
          "Min Hours Needed": 24,
          "Max Hours Limit": 72
        },
        {
          "Department Name": "Pediatrics",
          "Min Hours Needed": 10,
          "Max Hours Limit": 40
        }
      ];

      // 3. Mapping constraints sheet data
      const mappingData = [
        {
          "Resource Name": "Dr. Sarah Jenkins",
          "Department Name": "Emergency",
          "Is Feasible (1=Yes, 0=No)": 1,
          "Min Days Assignment": 2,
          "Max Days Assignment": 5
        },
        {
          "Resource Name": "Dr. Sarah Jenkins",
          "Department Name": "Pediatrics",
          "Is Feasible (1=Yes, 0=No)": 1,
          "Min Days Assignment": 1,
          "Max Days Assignment": 3
        }
      ];

      const wb = XLSX.utils.book_new();

      const wsResources = XLSX.utils.json_to_sheet(resourcesData);
      const wsDepartments = XLSX.utils.json_to_sheet(departmentsData);
      const wsMapping = XLSX.utils.json_to_sheet(mappingData);

      XLSX.utils.book_append_sheet(wb, wsResources, "Resources");
      XLSX.utils.book_append_sheet(wb, wsDepartments, "Departments");
      XLSX.utils.book_append_sheet(wb, wsMapping, "Mappings");

      XLSX.writeFile(wb, "timetable_scheduler_template.xlsx");
      setSuccessMessage("Template downloaded successfully! Customize and upload the spreadsheet.");
      setErrorMessage(null);
    } catch (error) {
      setErrorMessage("Could not generate Excel template download. Please try again.");
    }
  };

  // --- TEMPLATE PARSER & VALIDATOR ---
  const handleUploadExcel = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsProcessing(true);
    setErrorMessage(null);
    setSuccessMessage(null);

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = evt.target?.result;
        if (!data) throw new Error("Could not read file data.");
        
        const workbook = XLSX.read(data, { type: 'binary' });

        // Validate tab presence
        const requiredSheets = ["Resources", "Departments", "Mappings"];
        for (const sheetName of requiredSheets) {
          if (!workbook.SheetNames.includes(sheetName)) {
            throw new Error(`Missing required tab: "${sheetName}". Ensure you are using the downloaded template.`);
          }
        }

        // Parse Resources Tab
        const resourcesSheet = workbook.Sheets["Resources"];
        const resourcesRows = XLSX.utils.sheet_to_json<any>(resourcesSheet);
        const validatedResources: Resource[] = [];

        for (let i = 0; i < resourcesRows.length; i++) {
          const row = resourcesRows[i];
          const rowNum = i + 2; // header is row 1
          const name = row["Resource Name"];
          const minHrs = Number(row["Min Total Hours"]);
          const maxHrs = Number(row["Max Total Hours"]);
          const absencesStr = row["Specific Absent Days (YYYY-MM-DD separated by commas)"] || "";

          if (!name || typeof name !== 'string' || name.trim() === "") {
            throw new Error(`Row ${rowNum} in 'Resources' sheet is missing a valid 'Resource Name'.`);
          }
          if (isNaN(minHrs) || minHrs < 0) {
            throw new Error(`Row ${rowNum} in 'Resources' sheet has an invalid 'Min Total Hours' value.`);
          }
          if (isNaN(maxHrs) || maxHrs < minHrs) {
            throw new Error(`Row ${rowNum} in 'Resources' sheet has an invalid 'Max Total Hours' value. Max must be >= Min.`);
          }

          const absentDays = absencesStr
            ? absencesStr.split(',').map((s: string) => s.trim()).filter((s: string) => {
                if (s === "") return false;
                const reg = /^\d{4}-\d{2}-\d{2}$/;
                if (!reg.test(s)) {
                  throw new Error(`Row ${rowNum} in 'Resources' sheet has an invalid date format "${s}" (expected YYYY-MM-DD).`);
                }
                return true;
              })
            : [];

          validatedResources.push({
            name: name.trim(),
            minHours: minHrs,
            maxHours: maxHrs,
            absentDays
          });
        }

        // Parse Departments Tab
        const departmentsSheet = workbook.Sheets["Departments"];
        const departmentsRows = XLSX.utils.sheet_to_json<any>(departmentsSheet);
        const validatedDepartments: Department[] = [];

        for (let i = 0; i < departmentsRows.length; i++) {
          const row = departmentsRows[i];
          const rowNum = i + 2;
          const name = row["Department Name"];
          const minHrs = Number(row["Min Hours Needed"]);
          const maxHrs = Number(row["Max Hours Limit"]);

          if (!name || typeof name !== 'string' || name.trim() === "") {
            throw new Error(`Row ${rowNum} in 'Departments' sheet is missing a valid 'Department Name'.`);
          }
          if (isNaN(minHrs) || minHrs < 0) {
            throw new Error(`Row ${rowNum} in 'Departments' sheet has an invalid 'Min Hours Needed' value.`);
          }
          if (isNaN(maxHrs) || maxHrs < minHrs) {
            throw new Error(`Row ${rowNum} in 'Departments' sheet has an invalid 'Max Hours Limit' value. Max must be >= Min.`);
          }

          validatedDepartments.push({
            name: name.trim(),
            minHours: minHrs,
            maxHours: maxHrs
          });
        }

        // Parse Mappings Tab
        const mappingsSheet = workbook.Sheets["Mappings"];
        const mappingsRows = XLSX.utils.sheet_to_json<any>(mappingsSheet);
        const validatedMappings: Mapping[] = [];

        for (let i = 0; i < mappingsRows.length; i++) {
          const row = mappingsRows[i];
          const rowNum = i + 2;
          const rName = row["Resource Name"];
          const dName = row["Department Name"];
          const isFeasible = Number(row["Is Feasible (1=Yes, 0=No)"]);
          const minDays = Number(row["Min Days Assignment"]);
          const maxDays = Number(row["Max Days Assignment"]);

          if (!rName || typeof rName !== 'string' || rName.trim() === "") {
            throw new Error(`Row ${rowNum} in 'Mappings' sheet is missing a valid 'Resource Name'.`);
          }
          if (!dName || typeof dName !== 'string' || dName.trim() === "") {
            throw new Error(`Row ${rowNum} in 'Mappings' sheet is missing a valid 'Department Name'.`);
          }
          if (isNaN(isFeasible) || (isFeasible !== 0 && isFeasible !== 1)) {
            throw new Error(`Row ${rowNum} in 'Mappings' sheet must have 'Is Feasible' set to 1 or 0.`);
          }
          if (isNaN(minDays) || minDays < 0) {
            throw new Error(`Row ${rowNum} in 'Mappings' sheet has an invalid 'Min Days Assignment'.`);
          }
          if (isNaN(maxDays) || maxDays < minDays) {
            throw new Error(`Row ${rowNum} in 'Mappings' sheet has an invalid 'Max Days Assignment'. Max must be >= Min.`);
          }

          validatedMappings.push({
            resourceName: rName.trim(),
            departmentName: dName.trim(),
            isFeasible: isFeasible === 1,
            minDays,
            maxDays
          });
        }

        // Apply loaded structures to state
        setResources(validatedResources);
        setDepartments(validatedDepartments);
        setMappings(validatedMappings);
        setSuccessMessage(`Successfully loaded ${validatedResources.length} resources, ${validatedDepartments.length} departments, and ${validatedMappings.length} mappings!`);
        setErrorMessage(null);
      } catch (err: any) {
        setErrorMessage(err.message || "Failed to process Excel spreadsheet layout. Verify headers and types.");
        setSuccessMessage(null);
      } finally {
        setIsProcessing(false);
        if (fileInputRef.current) fileInputRef.current.value = "";
      }
    };

    reader.onerror = () => {
      setErrorMessage("Could not parse file. The input file format is corrupted.");
      setIsProcessing(false);
    };

    reader.readAsBinaryString(file);
  };

  // --- RENDER HOW-TO MODAL ---
  const renderHowToModal = () => {
    if (!showHowTo) return null;
    return (
      <div className="modal-overlay" onClick={() => setShowHowTo(false)}>
        <div className="modal-content" onClick={(e) => e.stopPropagation()}>
          <button className="modal-close" onClick={() => setShowHowTo(false)}><X size={20} /></button>
          <h2>How to Use Timetable Scheduler</h2>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '1rem', marginTop: '0.5rem' }}>
            <p>Welcome! This application automates optimal planning and timetabling based on custom department demands, resource (e.g. staff/doctor) availabilities, and mappings.</p>
            
            <h3 style={{ fontSize: '1rem', fontWeight: 600, color: 'var(--text-dark)' }}>Step 1: Download the Template</h3>
            <p>Click the <strong>Download Template</strong> button to obtain a formatted Excel sheet. The template includes tabs for Resources, Departments, and Mapping constraints with pre-filled examples.</p>
            
            <h3 style={{ fontSize: '1rem', fontWeight: 600, color: 'var(--text-dark)' }}>Step 2: Customize the Horizon & Settings</h3>
            <p>Set your schedule's planning window (Start and End dates) and define default unavailable days (e.g., Saturday & Sunday).</p>

            <h3 style={{ fontSize: '1rem', fontWeight: 600, color: 'var(--text-dark)' }}>Step 3: Fill & Upload Excel Data</h3>
            <p>Upload your filled Excel template using the <strong>Upload Excel Data</strong> button. The app will validate your data for accuracy immediately.</p>

            <h3 style={{ fontSize: '1rem', fontWeight: 600, color: 'var(--text-dark)' }}>Step 4: Generate Schedule</h3>
            <p>Click <strong>Solve Schedule</strong>. If a fully compliant schedule is impossible, the solver automatically relaxes constraints to produce a layout with minimal violations, clearly labeling them.</p>
          </div>
        </div>
      </div>
    );
  };

  return (
    <div className="app-container">
      {/* Header */}
      <header className="header">
        <div className="header-brand">
          <div className="logo-badge">TS</div>
          <h1 className="header-title">Timetable Scheduler & Optimizer</h1>
        </div>
        <div className="header-actions">
          <button className="btn btn-secondary" onClick={() => setShowHowTo(true)}>
            <HelpCircle size={16} /> How to Use
          </button>
        </div>
      </header>

      {/* Main Workspace Grid */}
      <main className="main-content">
        {/* Left Sidebar: Controls & Constraints */}
        <aside style={{ display: 'flex', flexDirection: 'column', gap: '1.5rem' }}>
          
          {/* Card 1: Configuration */}
          <div className="card">
            <h2 className="card-title">
              <Calendar size={18} className="info-icon" style={{ color: 'var(--primary)' }} />
              1. Planning Horizon
            </h2>
            
            <div className="form-group">
              <div className="label-container">
                <label className="form-label" htmlFor="start-date">Start Date</label>
                <div className="tooltip-container">
                  <Info size={14} className="info-icon" />
                  <span className="tooltip-box">The start date of the scheduling period. Format: YYYY-MM-DD. Example: 2026-08-01</span>
                </div>
              </div>
              <input 
                id="start-date" 
                type="date" 
                className="form-input" 
                value={horizonStart} 
                onChange={(e) => setHorizonStart(e.target.value)} 
              />
            </div>

            <div className="form-group">
              <div className="label-container">
                <label className="form-label" htmlFor="end-date">End Date</label>
                <div className="tooltip-container">
                  <Info size={14} className="info-icon" />
                  <span className="tooltip-box">The end date of the scheduling period. Format: YYYY-MM-DD. Example: 2026-08-31</span>
                </div>
              </div>
              <input 
                id="end-date" 
                type="date" 
                className="form-input" 
                value={horizonEnd} 
                onChange={(e) => setHorizonEnd(e.target.value)} 
              />
            </div>
          </div>

          {/* Card 2: Excel Template Management */}
          <div className="card">
            <h2 className="card-title">
              <FileSpreadsheet size={18} className="info-icon" style={{ color: 'var(--primary)' }} />
              2. Excel Template Data
            </h2>
            <p style={{ fontSize: '0.85rem', color: 'var(--text-light)' }}>
              Download the blueprint, insert your requirements, and upload to load resources, departments, and mappings.
            </p>

            <button className="btn btn-secondary" style={{ width: '100%' }} onClick={handleDownloadTemplate}>
              <Download size={16} /> Download Template
            </button>

            <div style={{ borderTop: '1px solid var(--border)', margin: '0.5rem 0' }}></div>

            <input 
              type="file" 
              accept=".xlsx, .xls" 
              style={{ display: 'none' }} 
              ref={fileInputRef} 
              onChange={handleUploadExcel} 
            />
            <button 
              className="btn btn-primary" 
              style={{ width: '100%' }} 
              onClick={() => fileInputRef.current?.click()}
              disabled={isProcessing}
            >
              <Upload size={16} /> {isProcessing ? "Validating data..." : "Upload Excel Data"}
            </button>
          </div>

          {/* Card 3: Model Overview */}
          {resources.length > 0 && (
            <div className="card" style={{ backgroundColor: 'var(--bg)' }}>
              <h2 className="card-title" style={{ fontSize: '0.95rem' }}>
                <Activity size={16} /> Loaded Constraints
              </h2>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '0.75rem', fontSize: '0.8rem' }}>
                <div>
                  <strong>Resources:</strong> {resources.length}
                </div>
                <div>
                  <strong>Departments:</strong> {departments.length}
                </div>
                <div style={{ gridColumn: 'span 2' }}>
                  <strong>Feasible Mappings:</strong> {mappings.filter(m => m.isFeasible).length} mapped
                </div>
              </div>
            </div>
          )}

        </aside>

        {/* Right Area: Interactive Results Grid */}
        <section style={{ display: 'flex', flexDirection: 'column', gap: '1.5rem' }}>
          
          {/* Main Feedback/Error Alerts */}
          {errorMessage && (
            <div style={{ 
              backgroundColor: '#fee2e2', 
              border: '1px solid #fecaca', 
              color: '#991b1b', 
              padding: '1rem', 
              borderRadius: '0.5rem', 
              display: 'flex', 
              alignItems: 'center', 
              gap: '0.75rem' 
            }}>
              <AlertCircle size={20} />
              <div>
                <strong>Error:</strong> {errorMessage}
              </div>
            </div>
          )}

          {successMessage && (
            <div style={{ 
              backgroundColor: '#d1fae5', 
              border: '1px solid #a7f3d0', 
              color: '#065f46', 
              padding: '1rem', 
              borderRadius: '0.5rem', 
              display: 'flex', 
              alignItems: 'center', 
              gap: '0.75rem' 
            }}>
              <CheckCircle2 size={20} />
              <div>
                {successMessage}
              </div>
            </div>
          )}

          {/* Results Display */}
          <div className="card" style={{ flex: 1, minHeight: '400px', display: 'flex', justifyContent: 'center', alignItems: 'center' }}>
            <div style={{ textAlign: 'center', color: 'var(--text-light)', maxWidth: '400px' }}>
              <Calendar size={48} style={{ color: 'var(--border)', marginBottom: '1rem' }} />
              <h3>No Schedule Loaded</h3>
              <p style={{ marginTop: '0.5rem', fontSize: '0.9rem' }}>
                Configure the timeline dates on the left sidebar, download the template, customize your dataset, and upload the finished spreadsheet to optimize your schedule.
              </p>
            </div>
          </div>

        </section>
      </main>

      {renderHowToModal()}
    </div>
  );
}

export default App;
