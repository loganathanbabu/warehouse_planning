import { useState, useRef } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import bgImage from "./light_warehouse_background.png";
import { PieChart, Pie, Cell, Tooltip, ResponsiveContainer, BarChart, Bar, XAxis, YAxis, CartesianGrid, Legend } from 'recharts';

const SAMPLES = {
  demand_forecast: `SKU,Date,Forecast_Units,Channel,Priority,Category
SKU001,2026-05-09,1200,B2C,High,Electronics
SKU002,2026-05-09,850,B2B,Medium,Apparel
SKU003,2026-05-09,2100,B2C,High,FMCG
SKU004,2026-05-09,430,B2B,Low,Pharma
SKU005,2026-05-09,1750,B2C,High,Electronics`,
  labor_roster: `Employee_ID,Name,Shift,Zone,Skill,Status,Hours_Available,Certification
E001,Rajan Kumar,Morning,Inbound,Forklift,Available,8,Certified
E002,Priya S,Morning,Pick_Pack,RF_Scanner,Available,8,Certified
E003,Karthik M,Morning,Outbound,Forklift,On_Leave,0,Certified
E004,Deepa R,Afternoon,Pick_Pack,RF_Scanner,Available,8,Certified
E005,Suresh P,Morning,Inbound,Forklift,Available,6,Certified
E006,Arun V,Afternoon,Outbound,RF_Scanner,Available,8,Trainee`,
  throughput_rates: `Operation,Zone,Units_Per_Hour,Equipment_Required,Staff_Per_Shift,Min_Staff
Receiving,Inbound,400,Forklift,2,1
Picking,Pick_Pack,150,RF_Scanner,1,1
Packing,Pick_Pack,200,None,1,1
Loading,Outbound,350,Forklift,2,1
Putaway,Inbound,180,Forklift,1,1`,
  inbound_shipments: `PO_Number,Carrier,ETA,Units,Pallet_Count,Product_Type,Temp_Control,Weight_KG
PO-2001,Blue Dart,08:00,1200,24,Electronics,No,480
PO-2002,DTDC,09:30,800,16,Apparel,No,320
PO-2003,Delhivery,10:00,400,8,Pharma,Yes,160
PO-2004,FedEx,11:00,2000,40,FMCG,No,800
PO-2005,Ekart,13:00,600,12,Electronics,No,240`,
  outbound_orders: `Order_ID,Carrier,Pickup_Time,Units,Pallet_Count,Destination,Priority,SLA_Hours
ORD-5001,Blue Dart,09:00,500,10,Mumbai,High,24
ORD-5002,Delhivery,10:30,800,16,Delhi,Medium,48
ORD-5003,DTDC,12:00,300,6,Bangalore,Low,72
ORD-5004,FedEx,14:00,1200,24,Chennai,High,24
ORD-5005,Ekart,15:30,450,9,Hyderabad,Medium,48`,
  dock_capacity: `Dock_Door,Type,Status,Equipment_Available,Max_Pallets_Per_Hour,Has_Leveler,Temp_Control
D01,Inbound,Available,Forklift,20,Yes,No
D02,Inbound,Available,Forklift,20,Yes,No
D03,Outbound,Available,Forklift,18,Yes,No
D04,Outbound,Maintenance,None,0,No,No
D05,Flexible,Available,Forklift,22,Yes,No
D06,Inbound,Available,Pallet_Jack,15,Yes,Yes`
};

const RESOURCE_FILES = [
  { key: "demand_forecast", label: "Demand Forecast", icon: "ti-chart-bar", hint: "SKU, Date, Units, Channel, Priority" },
  { key: "labor_roster", label: "Labor Roster", icon: "ti-users", hint: "Employee_ID, Shift, Zone, Skill, Status" },
  { key: "throughput_rates", label: "Throughput Rates", icon: "ti-gauge", hint: "Operation, Zone, Units/Hr, Staff" },
];

const DOCK_FILES = [
  { key: "inbound_shipments", label: "Inbound Shipments", icon: "ti-truck", hint: "PO_Number, Carrier, ETA, Pallets" },
  { key: "outbound_orders", label: "Outbound Orders", icon: "ti-packages", hint: "Order_ID, Carrier, Pickup, Priority" },
  { key: "dock_capacity", label: "Dock Capacity", icon: "ti-building-warehouse", hint: "Dock_Door, Type, Status, Equipment" },
];

function buildResourcePrompt(data) {
  return `You are an expert warehouse resource planning agent. Analyze the data and produce a precise, actionable resource allocation plan.

DEMAND FORECAST DATA:
${JSON.stringify(data.demand_forecast, null, 2)}

LABOR ROSTER DATA:
${JSON.stringify(data.labor_roster, null, 2)}

THROUGHPUT RATES DATA:
${JSON.stringify(data.throughput_rates, null, 2)}

Produce your analysis in STRICT JSON format matching EXACTLY this structure (no markdown code blocks, just raw JSON):
{
  "workload": [
    { "zone": "Inbound", "units": 1000, "hoursRequired": 20, "staffNeeded": 3 }
  ],
  "allocation": [
    { "employeeId": "E001", "name": "Rajan", "zone": "Inbound", "shift": "Morning", "status": "Assigned" }
  ],
  "capacityGaps": [
    { "zone": "Pick_Pack", "shortfallHours": 5, "shortfallUnits": 100, "isCritical": true }
  ],
  "recommendations": [
    "Move Employee X to Zone Y"
  ],
  "riskFlags": [
    { "message": "High priority SKU delayed", "severity": "CRITICAL" }
  ]
}`;
}

function buildDockPrompt(data) {
  return `You are an expert dock scheduling agent. Analyze the data and produce an optimized, conflict-free dock schedule.

INBOUND SHIPMENTS:
${JSON.stringify(data.inbound_shipments, null, 2)}

OUTBOUND ORDERS:
${JSON.stringify(data.outbound_orders, null, 2)}

DOCK CAPACITY:
${JSON.stringify(data.dock_capacity, null, 2)}

Produce your schedule in STRICT JSON format matching EXACTLY this structure (no markdown code blocks, just raw JSON):
{
  "schedule": [
    { "id": "PO-2001", "type": "Inbound", "carrier": "Blue Dart", "timeSlot": "08:00-09:00", "dockDoor": "D01", "durationMins": 60 }
  ],
  "conflicts": [
    { "message": "D01 double booked", "severity": "CRITICAL" }
  ],
  "utilization": [
    { "dockDoor": "D01", "utilizationPercent": 85, "hoursBusy": 6, "status": "High" }
  ],
  "sequencingRisks": [
    "Outbound ORD-5001 waiting on Inbound PO-2001"
  ],
  "actionAlerts": [
    "Re-route PO-2002 to D02"
  ]
}`;
}

const COLORS = ['#0088FE', '#00C49F', '#FFBB28', '#FF8042', '#a855f7', '#ec4899'];

function DashboardPanel({ output, loading, error, activeAgent }) {
  if (loading) return (
    <div style={{ padding: "64px", textAlign: "center", background: "rgba(255,255,255,0.5)", borderRadius: "16px" }}>
      <i className="ti ti-loader-2" style={{ fontSize: "40px", color: "#0088FE", animation: "spin 1s linear infinite", display: "inline-block" }} aria-hidden="true" />
      <p style={{ fontSize: "16px", fontWeight: "500", color: "#333", marginTop: "16px" }}>Analyzing logistics data...</p>
      <style>{`@keyframes spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }`}</style>
    </div>
  );

  if (error) return (
    <div style={{ padding: "24px", background: "rgba(239, 68, 68, 0.1)", borderRadius: "16px", border: "1px solid rgba(239, 68, 68, 0.3)" }}>
      <p style={{ fontSize: "14px", color: "#ef4444", margin: 0, fontWeight: "500" }}>
        <i className="ti ti-alert-circle" style={{ marginRight: "8px", fontSize: "18px", verticalAlign: "-2px" }} aria-hidden="true" />
        {error}
      </p>
    </div>
  );

  if (!output) return (
    <div style={{ padding: "64px", textAlign: "center", border: "2px dashed rgba(0,0,0,0.1)", borderRadius: "16px", background: "rgba(255,255,255,0.4)" }}>
      <i className="ti ti-dashboard" style={{ fontSize: "48px", color: "#9ca3af", display: "block", marginBottom: "16px" }} aria-hidden="true" />
      <p style={{ fontSize: "15px", color: "#6b7280", margin: 0, fontWeight: "500" }}>Upload CSVs and run the agent to view the Analytics Dashboard</p>
    </div>
  );

  let data = {};
  try {
    const cleanOutput = output.replace(/```json/gi, '').replace(/```/g, '').trim();
    data = JSON.parse(cleanOutput);
  } catch (e) {
    return <div style={{ padding: "20px", color: "red" }}>Error parsing agent output to dashboard format. Raw output: {output}</div>;
  }

  const renderCard = (title, value, subtitle, color) => (
    <div style={{ background: "white", padding: "16px", borderRadius: "12px", boxShadow: "0 4px 12px rgba(0,0,0,0.05)", borderLeft: `4px solid ${color}`, flex: 1 }}>
      <p style={{ margin: "0 0 4px", fontSize: "12px", color: "#6b7280", textTransform: "uppercase", fontWeight: "600" }}>{title}</p>
      <p style={{ margin: "0 0 4px", fontSize: "24px", color: "#111827", fontWeight: "700" }}>{value}</p>
      <p style={{ margin: 0, fontSize: "12px", color: color, fontWeight: "500" }}>{subtitle}</p>
    </div>
  );

  if (activeAgent === "resource") {
    const totalUnits = data.workload?.reduce((sum, w) => sum + (w.units || 0), 0) || 0;
    const totalShortfall = data.capacityGaps?.reduce((sum, g) => sum + (g.shortfallHours || 0), 0) || 0;
    const criticalGaps = data.capacityGaps?.filter(g => g.isCritical).length || 0;

    return (
      <div style={{ display: "flex", flexDirection: "column", gap: "20px" }}>
        <div style={{ display: "flex", gap: "12px" }}>
          {renderCard("Total Units", totalUnits, "To Process", "#00C49F")}
          {renderCard("Hours Shortfall", totalShortfall, "Capacity Gap", "#FF8042")}
          {renderCard("Critical Gaps", criticalGaps, "Requires Action", "#ef4444")}
        </div>

        <div style={{ display: "flex", gap: "20px", height: "260px" }}>
          <div style={{ flex: 1, background: "white", padding: "16px", borderRadius: "12px", boxShadow: "0 4px 12px rgba(0,0,0,0.05)" }}>
            <p style={{ margin: "0 0 12px", fontSize: "13px", fontWeight: "600", color: "#374151" }}>Workload by Zone (Units)</p>
            <ResponsiveContainer width="100%" height="100%">
              <PieChart>
                <Pie data={data.workload} dataKey="units" nameKey="zone" cx="50%" cy="50%" innerRadius={50} outerRadius={80} paddingAngle={5}>
                  {data.workload?.map((entry, index) => <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />)}
                </Pie>
                <Tooltip />
                <Legend />
              </PieChart>
            </ResponsiveContainer>
          </div>
          <div style={{ flex: 1.5, background: "white", padding: "16px", borderRadius: "12px", boxShadow: "0 4px 12px rgba(0,0,0,0.05)" }}>
            <p style={{ margin: "0 0 12px", fontSize: "13px", fontWeight: "600", color: "#374151" }}>Staffing: Needed vs Assigned</p>
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={data.workload}>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e5e7eb" />
                <XAxis dataKey="zone" axisLine={false} tickLine={false} tick={{ fontSize: 12 }} />
                <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 12 }} />
                <Tooltip cursor={{ fill: 'rgba(0,0,0,0.05)' }} />
                <Legend iconType="circle" />
                <Bar dataKey="staffNeeded" name="Staff Needed" fill="#0088FE" radius={[4, 4, 0, 0]} />
                <Bar dataKey="hoursRequired" name="Hours Req." fill="#00C49F" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>

        <div style={{ background: "white", padding: "16px", borderRadius: "12px", boxShadow: "0 4px 12px rgba(0,0,0,0.05)" }}>
          <p style={{ margin: "0 0 12px", fontSize: "13px", fontWeight: "600", color: "#374151" }}>Actionable Insights</p>
          <ul style={{ margin: 0, paddingLeft: "20px", fontSize: "13px", color: "#4b5563" }}>
            {data.recommendations?.map((rec, i) => <li key={i} style={{ marginBottom: "6px" }}>{rec}</li>)}
            {data.riskFlags?.map((risk, i) => (
              <li key={`risk-${i}`} style={{ marginBottom: "6px", color: risk.severity === 'CRITICAL' ? '#ef4444' : '#f59e0b', fontWeight: "500" }}>
                [{risk.severity}] {risk.message}
              </li>
            ))}
          </ul>
        </div>
      </div>
    );
  }

  if (activeAgent === "dock") {
    const totalShips = data.schedule?.length || 0;
    const avgUtil = data.utilization?.length ? (data.utilization.reduce((sum, u) => sum + (u.utilizationPercent || 0), 0) / data.utilization.length).toFixed(1) : 0;
    const conflicts = data.conflicts?.length || 0;

    return (
      <div style={{ display: "flex", flexDirection: "column", gap: "20px" }}>
        <div style={{ display: "flex", gap: "12px" }}>
          {renderCard("Scheduled", totalShips, "Total Shipments", "#0088FE")}
          {renderCard("Avg Utilization", `${avgUtil}%`, "Across Docks", "#00C49F")}
          {renderCard("Conflicts", conflicts, "Double Bookings", conflicts > 0 ? "#ef4444" : "#10b981")}
        </div>

        <div style={{ display: "flex", gap: "20px", height: "260px" }}>
          <div style={{ flex: 1, background: "white", padding: "16px", borderRadius: "12px", boxShadow: "0 4px 12px rgba(0,0,0,0.05)" }}>
            <p style={{ margin: "0 0 12px", fontSize: "13px", fontWeight: "600", color: "#374151" }}>Dock Utilization (%)</p>
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={data.utilization} layout="vertical">
                <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#e5e7eb" />
                <XAxis type="number" domain={[0, 100]} axisLine={false} tickLine={false} tick={{ fontSize: 12 }} />
                <YAxis dataKey="dockDoor" type="category" axisLine={false} tickLine={false} tick={{ fontSize: 12 }} />
                <Tooltip cursor={{ fill: 'rgba(0,0,0,0.05)' }} />
                <Bar dataKey="utilizationPercent" name="Utilization %" fill="#8884d8" radius={[0, 4, 4, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
          <div style={{ flex: 1, background: "white", padding: "16px", borderRadius: "12px", boxShadow: "0 4px 12px rgba(0,0,0,0.05)" }}>
            <p style={{ margin: "0 0 12px", fontSize: "13px", fontWeight: "600", color: "#374151" }}>Shipments by Dock</p>
            <ResponsiveContainer width="100%" height="100%">
              <PieChart>
                <Pie data={data.schedule.reduce((acc, curr) => { const existing = acc.find(i => i.dockDoor === curr.dockDoor); if(existing) existing.count++; else acc.push({dockDoor: curr.dockDoor, count: 1}); return acc; }, [])} dataKey="count" nameKey="dockDoor" cx="50%" cy="50%" innerRadius={0} outerRadius={80}>
                  {data.utilization?.map((entry, index) => <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />)}
                </Pie>
                <Tooltip />
                <Legend />
              </PieChart>
            </ResponsiveContainer>
          </div>
        </div>

        <div style={{ background: "white", padding: "16px", borderRadius: "12px", boxShadow: "0 4px 12px rgba(0,0,0,0.05)" }}>
          <p style={{ margin: "0 0 12px", fontSize: "13px", fontWeight: "600", color: "#374151" }}>Scheduling Alerts</p>
          <ul style={{ margin: 0, paddingLeft: "20px", fontSize: "13px", color: "#4b5563" }}>
            {data.actionAlerts?.map((alert, i) => <li key={`action-${i}`} style={{ marginBottom: "6px", color: "#0088FE", fontWeight: "500" }}>{alert}</li>)}
            {data.sequencingRisks?.map((risk, i) => <li key={`seq-${i}`} style={{ marginBottom: "6px", color: "#f59e0b", fontWeight: "500" }}>{risk}</li>)}
            {data.conflicts?.map((conflict, i) => <li key={`conf-${i}`} style={{ marginBottom: "6px", color: "#ef4444", fontWeight: "500" }}>[{conflict.severity}] {conflict.message}</li>)}
            {(!data.actionAlerts?.length && !data.sequencingRisks?.length && !data.conflicts?.length) && <li>No alerts or conflicts detected! Schedule is optimized.</li>}
          </ul>
        </div>
      </div>
    );
  }
}

function UploadZone({ fileConfig, uploadedFiles, onUpload, onDownloadSample }) {
  const inputRef = useRef();
  const [dragging, setDragging] = useState(false);
  const isUploaded = !!uploadedFiles[fileConfig.key];

  const handleFile = (file) => {
    if (file && file.name.endsWith(".csv")) onUpload(fileConfig.key, file);
  };

  return (
    <div style={{
      border: `2px dashed ${isUploaded ? "#10b981" : dragging ? "#0088FE" : "rgba(0,0,0,0.15)"}`,
      borderRadius: "12px",
      padding: "16px",
      background: isUploaded ? "rgba(16, 185, 129, 0.05)" : dragging ? "rgba(0, 136, 254, 0.05)" : "rgba(255,255,255,0.6)",
      transition: "all 0.2s ease",
      cursor: "pointer",
    }}
      onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
      onDragLeave={() => setDragging(false)}
      onDrop={(e) => { e.preventDefault(); setDragging(false); handleFile(e.dataTransfer.files[0]); }}
      onClick={() => inputRef.current?.click()}
    >
      <input ref={inputRef} type="file" accept=".csv" style={{ display: "none" }} onChange={(e) => handleFile(e.target.files[0])} />
      <div style={{ display: "flex", alignItems: "flex-start", gap: "12px" }}>
        <div style={{ background: isUploaded ? "#10b981" : "white", width: "36px", height: "36px", borderRadius: "8px", display: "flex", alignItems: "center", justifyContent: "center", boxShadow: "0 2px 8px rgba(0,0,0,0.05)" }}>
          <i className={`ti ${fileConfig.icon}`} style={{ fontSize: "20px", color: isUploaded ? "white" : "#6b7280" }} aria-hidden="true" />
        </div>
        <div style={{ flex: 1, minWidth: 0 }}>
          <div style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "4px" }}>
            <span style={{ fontSize: "14px", fontWeight: "600", color: "#111827" }}>{fileConfig.label}</span>
            {isUploaded && <i className="ti ti-circle-check-filled" style={{ fontSize: "16px", color: "#10b981" }} aria-hidden="true" />}
          </div>
          <p style={{ fontSize: "12px", color: "#6b7280", margin: "0 0 10px", lineHeight: "1.4" }}>
            {isUploaded ? <span style={{ color: "#10b981", fontWeight: "500" }}>{uploadedFiles[fileConfig.key]}</span> : fileConfig.hint}
          </p>
          <div style={{ display: "flex", gap: "8px", flexWrap: "wrap" }}>
            <button
              className="btn-sample"
              onClick={(e) => { e.stopPropagation(); onDownloadSample(fileConfig.key); }}
              style={{ fontSize: "11px", padding: "4px 10px", cursor: "pointer", display: "inline-flex", alignItems: "center" }}
            >
              <i className="ti ti-download" style={{ fontSize: "12px", marginRight: "4px" }} aria-hidden="true" />
              Sample CSV
            </button>
            <button
              className="btn-sample"
              onClick={(e) => { e.stopPropagation(); inputRef.current?.click(); }}
              style={{ fontSize: "11px", padding: "4px 10px", cursor: "pointer", display: "inline-flex", alignItems: "center" }}
            >
              <i className="ti ti-upload" style={{ fontSize: "12px", marginRight: "4px" }} aria-hidden="true" />
              Upload CSV
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

export default function App() {
  const [activeAgent, setActiveAgent] = useState("resource");
  const [uploadedFiles, setUploadedFiles] = useState({});
  const [parsedData, setParsedData] = useState({});
  const [output, setOutput] = useState(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);
  const [apiKeyInput, setApiKeyInput] = useState(() => localStorage.getItem("warehouse_api_key") || "");

  const currentFiles = activeAgent === "resource" ? RESOURCE_FILES : DOCK_FILES;
  const requiredKeys = currentFiles.map(f => f.key);
  const allUploaded = requiredKeys.every(k => !!parsedData[k]);

  const handleFileUpload = (key, file) => {
    Papa.parse(file, {
      header: true,
      skipEmptyLines: true,
      complete: (results) => {
        setUploadedFiles(prev => ({ ...prev, [key]: file.name }));
        setParsedData(prev => ({ ...prev, [key]: results.data }));
      }
    });
  };

  const downloadSample = (key) => {
    const blob = new Blob([SAMPLES[key]], { type: "text/csv" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${key}_sample.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  const switchAgent = (agent) => {
    setActiveAgent(agent);
    setOutput(null);
    setError(null);
  };

  const downloadExcel = () => {
    if (!output) return;
    try {
      const cleanOutput = output.replace(/```json/gi, '').replace(/```/g, '').trim();
      const data = JSON.parse(cleanOutput);
      const wb = XLSX.utils.book_new();

      Object.entries(data).forEach(([key, val]) => {
        if (Array.isArray(val)) {
          let sheetData = [];
          if (val.length > 0 && typeof val[0] === 'object') {
             sheetData = val;
          } else {
             sheetData = val.map(item => ({ [key]: item }));
          }
          const ws = XLSX.utils.json_to_sheet(sheetData);
          XLSX.utils.book_append_sheet(wb, ws, key.substring(0, 31));
        }
      });
      XLSX.writeFile(wb, `${activeAgent}_dashboard_data.xlsx`);
    } catch(e) {
      alert("Could not export to Excel. " + e.message);
    }
  };

  const runAgent = async () => {
    if (!apiKeyInput.trim()) {
      setError("Please enter your OpenAI API Key at the top to run the agent.");
      return;
    }
    localStorage.setItem("warehouse_api_key", apiKeyInput.trim());
    const missing = requiredKeys.filter(k => !parsedData[k]);
    if (missing.length > 0) {
      setError(`Upload required CSVs first: ${missing.map(k => k.replace(/_/g, " ")).join(", ")}`);
      return;
    }
    setLoading(true);
    setError(null);
    setOutput(null);

    try {
      const prompt = activeAgent === "resource" ? buildResourcePrompt(parsedData) : buildDockPrompt(parsedData);
      const res = await fetch("https://api.openai.com/v1/chat/completions", {
        method: "POST",
        headers: { "Content-Type": "application/json", "Authorization": `Bearer ${apiKeyInput.trim()}` },
        body: JSON.stringify({ model: "gpt-4o", messages: [{ role: "user", content: prompt }], max_tokens: 2000 })
      });
      const data = await res.json();
      if (data.error) throw new Error(data.error.message);
      const text = data.choices?.[0]?.message?.content || "";
      setOutput(text);
    } catch (err) {
      setError("Agent failed: " + err.message);
    }
    setLoading(false);
  };

  const agentConfig = {
    resource: { label: "Resource Planner", icon: "ti-users-group", desc: "Allocates labor to meet demand" },
    dock: { label: "Dock Scheduler", icon: "ti-building-warehouse", desc: "Optimizes inbound/outbound docks" }
  };
  const current = agentConfig[activeAgent];

  return (
    <>
      <style>{`
        .btn-primary {
          background: linear-gradient(135deg, #00C49F 0%, #0088FE 100%);
          color: white;
          border: none;
          box-shadow: 0 6px 20px rgba(0, 136, 254, 0.4);
          transition: all 0.3s cubic-bezier(0.25, 0.8, 0.25, 1);
          border-radius: 12px;
          text-shadow: 0 1px 2px rgba(0,0,0,0.1);
        }
        .btn-primary:hover:not(:disabled) {
          transform: translateY(-2px);
          box-shadow: 0 10px 25px rgba(0, 136, 254, 0.6);
          filter: brightness(1.1);
        }
        .btn-primary:disabled {
          background: #d1d5db;
          box-shadow: none;
          cursor: not-allowed;
          transform: none;
          color: #9ca3af;
        }
        .btn-agent {
          background: rgba(255, 255, 255, 0.6);
          border: 1px solid rgba(0,0,0,0.1);
          color: #4b5563;
          transition: all 0.3s cubic-bezier(0.25, 0.8, 0.25, 1);
          border-radius: 12px;
          box-shadow: 0 2px 8px rgba(0,0,0,0.02);
        }
        .btn-agent:hover:not(.active) {
          background: white;
          transform: translateY(-1px);
          box-shadow: 0 4px 12px rgba(0,0,0,0.05);
        }
        .btn-agent.active {
          background: #0088FE;
          color: white;
          border-color: #0088FE;
          box-shadow: 0 6px 15px rgba(0, 136, 254, 0.3);
          transform: scale(1.02);
        }
        .btn-export {
          background: white;
          color: #10b981;
          border: 1px solid #10b981;
          box-shadow: 0 4px 10px rgba(16, 185, 129, 0.2);
          transition: all 0.3s ease;
          border-radius: 8px;
        }
        .btn-export:hover {
          background: #10b981;
          color: white;
          transform: translateY(-1px);
          box-shadow: 0 6px 15px rgba(16, 185, 129, 0.3);
        }
        .btn-sample {
          background: white;
          color: #4b5563;
          border: 1px solid #d1d5db;
          border-radius: 6px;
          transition: all 0.2s ease;
        }
        .btn-sample:hover {
          background: #f3f4f6;
          border-color: #9ca3af;
          color: #111827;
        }
      `}</style>
      <div style={{
        minHeight: "100vh",
        width: "100%",
        padding: "40px 20px",
        boxSizing: "border-box",
        backgroundImage: `url(${bgImage})`,
        backgroundSize: "cover",
        backgroundPosition: "center",
        backgroundAttachment: "fixed",
        display: "flex",
        justifyContent: "center",
        alignItems: "flex-start",
      }}>
        <div style={{ 
          fontFamily: "var(--font-sans, system-ui, sans-serif)", 
          padding: "32px", 
          maxWidth: "1000px", 
          width: "100%",
          background: "rgba(255, 255, 255, 0.85)",
          backdropFilter: "blur(16px)",
          WebkitBackdropFilter: "blur(16px)",
          borderRadius: "24px",
          boxShadow: "0 20px 60px rgba(0, 0, 0, 0.15)",
          border: "1px solid rgba(255, 255, 255, 0.6)"
        }}>
          <h2 className="sr-only">Warehouse Copilot — AI-powered resource planning and dock scheduling assistant</h2>

          <div style={{ marginBottom: "24px", display: "flex", gap: "24px" }}>
            <div style={{ flex: 1 }}>
              <label style={{ display: "block", fontSize: "11px", fontWeight: "700", textTransform: "uppercase", letterSpacing: "0.1em", color: "#6b7280", marginBottom: "8px" }}>OpenAI API Key</label>
              <input 
                type="password" 
                value={apiKeyInput}
                onChange={(e) => setApiKeyInput(e.target.value)}
                placeholder="sk-..."
                style={{ padding: "12px 16px", borderRadius: "12px", border: "1px solid rgba(0,0,0,0.1)", background: "rgba(255,255,255,0.8)", color: "#111827", fontSize: "14px", width: "100%", outline: "none", boxSizing: "border-box", boxShadow: "inset 0 2px 4px rgba(0,0,0,0.02)", transition: "all 0.2s ease" }}
                onFocus={(e) => { e.target.style.borderColor = "#0088FE"; e.target.style.boxShadow = "0 0 0 3px rgba(0,136,254,0.2)"; }}
                onBlur={(e) => { e.target.style.borderColor = "rgba(0,0,0,0.1)"; e.target.style.boxShadow = "inset 0 2px 4px rgba(0,0,0,0.02)"; }}
              />
            </div>

            <div style={{ flex: 1 }}>
              <label style={{ display: "block", fontSize: "11px", fontWeight: "700", textTransform: "uppercase", letterSpacing: "0.1em", color: "#6b7280", marginBottom: "8px" }}>Select Agent</label>
              <div style={{ display: "flex", gap: "12px" }}>
                {Object.entries(agentConfig).map(([key, cfg]) => (
                  <button
                    key={key}
                    onClick={() => switchAgent(key)}
                    className={`btn-agent ${activeAgent === key ? 'active' : ''}`}
                    style={{ flex: 1, padding: "12px 16px", cursor: "pointer", display: "flex", alignItems: "center", gap: "8px", justifyContent: "center", fontWeight: "600", fontSize: "14px" }}
                  >
                    <i className={`ti ${cfg.icon}`} style={{ fontSize: "18px" }} aria-hidden="true" />
                    {cfg.label}
                  </button>
                ))}
              </div>
            </div>
          </div>

          <div style={{ display: "grid", gap: "32px", gridTemplateColumns: "320px 1fr" }}>
            <div>
              <p style={{ fontSize: "13px", fontWeight: "700", textTransform: "uppercase", letterSpacing: "0.08em", color: "#374151", margin: "0 0 16px", paddingBottom: "8px", borderBottom: "2px solid rgba(0,0,0,0.05)" }}>
                Data Inputs
              </p>
              <div style={{ display: "flex", flexDirection: "column", gap: "12px", marginBottom: "24px" }}>
                {currentFiles.map(f => (
                  <UploadZone key={f.key} fileConfig={f} uploadedFiles={uploadedFiles} onUpload={handleFileUpload} onDownloadSample={downloadSample} />
                ))}
              </div>

              <button
                onClick={runAgent}
                disabled={loading}
                className="btn-primary"
                style={{ width: "100%", padding: "16px", cursor: loading ? "not-allowed" : "pointer", display: "flex", alignItems: "center", justifyContent: "center", gap: "10px", fontSize: "16px", fontWeight: "600" }}
              >
                <i className={`ti ${loading ? "ti-loader-2" : "ti-sparkles"}`} style={{ fontSize: "20px", ...(loading ? { animation: "spin 1s linear infinite" } : {}) }} aria-hidden="true" />
                {loading ? "Generating Dashboard..." : `Run ${current.label}`}
              </button>

              {!allUploaded && (
                <p style={{ fontSize: "12px", color: "#6b7280", textAlign: "center", margin: "12px 0 0", fontWeight: "500" }}>
                  Upload all {currentFiles.length} CSVs to unlock
                </p>
              )}
            </div>

            <div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "16px", paddingBottom: "8px", borderBottom: "2px solid rgba(0,0,0,0.05)" }}>
                <p style={{ fontSize: "13px", fontWeight: "700", textTransform: "uppercase", letterSpacing: "0.08em", color: "#374151", margin: 0 }}>
                  Analytics Dashboard
                </p>
                {output && (
                  <button 
                    onClick={downloadExcel}
                    className="btn-export"
                    style={{ fontSize: "12px", padding: "6px 14px", cursor: "pointer", display: "flex", alignItems: "center", gap: "6px", fontWeight: "600" }}
                  >
                    <i className="ti ti-table" style={{ fontSize: "16px" }} aria-hidden="true" />
                    Export Raw Data to Excel
                  </button>
                )}
              </div>
              <DashboardPanel output={output} loading={loading} error={error} activeAgent={activeAgent} />
            </div>
          </div>
        </div>
      </div>
    </>
  );
}
