import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const workspace = "C:/Users/Sonu computers/Desktop/Iqrafest 2,0";
const outputDir = path.join(workspace, "outputs");
const outputPath = path.join(outputDir, "coolshift_demo_input_public_building.xlsx");

function round(value, digits = 2) {
  const factor = 10 ** digits;
  return Math.round(value * factor) / factor;
}

function timestamp(date) {
  const yyyy = date.getFullYear();
  const mm = String(date.getMonth() + 1).padStart(2, "0");
  const dd = String(date.getDate()).padStart(2, "0");
  const hh = String(date.getHours()).padStart(2, "0");
  const mi = String(date.getMinutes()).padStart(2, "0");
  return `${yyyy}-${mm}-${dd}T${hh}:${mi}:00`;
}

function tariffForHour(hour) {
  if (hour >= 17 && hour < 22) return ["PEAK", 44];
  if (hour >= 8 && hour < 17) return ["ON_PEAK", 34];
  return ["OFF_PEAK", 19];
}

function occupancyForHour(hour) {
  if (hour < 7) return 0;
  if (hour < 8) return 18;
  if (hour < 13) return 72;
  if (hour < 15) return 55;
  if (hour < 17) return 28;
  return 5;
}

function solarForHour(hour, minute) {
  const decimalHour = hour + minute / 60;
  if (decimalHour < 6 || decimalHour > 18.25) return [0, 0];
  const daylightProgress = (decimalHour - 6) / 12.25;
  const irradiance = Math.max(0, Math.sin(Math.PI * daylightProgress)) * 980;
  const dustFactor = decimalHour >= 11 && decimalHour <= 13 ? 0.88 : 1;
  const solarIrradiance = round(irradiance * dustFactor, 1);
  const solarAvailableKw = round((solarIrradiance / 1000) * 20 * 0.78, 2);
  return [solarIrradiance, solarAvailableKw];
}

const workbook = Workbook.create();
const summary = workbook.worksheets.add("Demo_Report");
const profiles = workbook.worksheets.add("Scenario_Profiles");
const appliances = workbook.worksheets.add("Appliances");
const assets = workbook.worksheets.add("Energy_Assets");
const intervals = workbook.worksheets.add("Interval_Inputs");
const baseline = workbook.worksheets.add("Baseline_Schedule");

summary.getRange("A1:F1").merge();
summary.getRange("A1").values = [["CoolShift Demo Input Report - Public Building"]];
summary.getRange("A3:F12").values = [
  ["Purpose", "Second ready-to-import dataset for a school/clinic-style public building", "", "", "", ""],
  ["Scenario ID", "CS_DEMO_PUBLIC_SCHOOL_002", "", "", "", ""],
  ["Building", "Karachi school block with vulnerable occupants and backup battery", "", "", "", ""],
  ["Time Window", "2026-06-19, 24 hours, 15-minute intervals", "", "", "", ""],
  ["Included Factors", "High daytime occupancy, vulnerable occupants, heatwave, solar generation, battery reserve, grid outage, peak tariff, baseline AC/fan schedule", "", "", "", ""],
  ["Import Sheets", "Scenario_Profiles, Appliances, Energy_Assets, Interval_Inputs, Baseline_Schedule", "", "", "", ""],
  ["Demo Story", "System should prioritize comfort during school hours, use solar around midday, save battery for outage/peak, and reduce cooling after occupancy drops.", "", "", "", ""],
  ["Expected Pitch Metrics", "Comfort compliance, avoided peak demand, lower grid cost, solar utilization, outage resilience", "", "", "", ""],
  ["Note", "Extra Demo_Report sheet is human-readable; backend importer reads the required data sheets.", "", "", "", ""],
  ["Currency", "PKR", "", "", "", ""],
];

profiles.getRange("A1:O1").values = [[
  "scenario_id", "name", "timezone", "building_type", "area_m2", "room_count",
  "max_occupancy", "insulation_level", "sun_exposure", "comfort_min_c",
  "comfort_max_c", "vulnerable_occupants", "budget_pkr_per_day",
  "maximum_grid_demand_kw", "evaluation_focus",
]];
profiles.getRange("A2:O2").values = [[
  "CS_DEMO_PUBLIC_SCHOOL_002", "Karachi Public School - Heat Safety Demo",
  "Asia/Karachi", "School", 620, 14, 85, "Low", "High", 23, 27,
  "Yes", 4200, 24, "Protect student comfort while reducing peak grid draw",
]];

appliances.getRange("A1:K1").values = [[
  "appliance_id", "scenario_id", "zone_id", "appliance_type", "quantity",
  "rated_power_kw", "cooling_capacity_kw", "efficiency_label",
  "min_runtime_minutes", "min_setpoint_c", "max_setpoint_c",
]];
appliances.getRange("A2:K6").values = [
  ["AC-CLASS-A", "CS_DEMO_PUBLIC_SCHOOL_002", "Classrooms A", "Inverter AC", 4, 1.45, 3.6, "4 Star", 30, 18, 30],
  ["AC-CLASS-B", "CS_DEMO_PUBLIC_SCHOOL_002", "Classrooms B", "Inverter AC", 4, 1.45, 3.6, "4 Star", 30, 18, 30],
  ["AC-LAB-01", "CS_DEMO_PUBLIC_SCHOOL_002", "Computer Lab", "Portable AC", 2, 1.25, 2.8, "3 Star", 20, 19, 30],
  ["AC-MED-01", "CS_DEMO_PUBLIC_SCHOOL_002", "Health Room", "Inverter AC", 1, 1.1, 2.7, "5 Star", 30, 18, 28],
  ["FAN-SCHOOL", "CS_DEMO_PUBLIC_SCHOOL_002", "ALL", "Ceiling fan", 28, 0.075, 0, "N/A", 0, 0, 0],
];

assets.getRange("A1:J1").values = [[
  "scenario_id", "solar_capacity_kw", "solar_conversion_efficiency",
  "battery_capacity_kwh", "initial_soc_kwh", "minimum_reserve_kwh",
  "max_charge_kw", "max_discharge_kw", "charge_efficiency", "discharge_efficiency",
]];
assets.getRange("A2:J2").values = [[
  "CS_DEMO_PUBLIC_SCHOOL_002", 20, 0.78, 32, 16, 8, 8, 9, 0.93, 0.91,
]];

const intervalHeaders = [
  "scenario_id", "timestamp_local", "interval_minutes", "temperature_c",
  "relative_humidity_pct", "heat_index_c", "solar_irradiance_w_m2",
  "solar_available_kw", "occupancy_count", "grid_available", "tariff_type",
  "tariff_pkr_per_kwh", "grid_carbon_kgco2_per_kwh", "non_cooling_load_kw",
  "source_missing_flag",
];
intervals.getRange("A1:O1").values = [intervalHeaders];

const baselineHeaders = [
  "scenario_id", "timestamp_local", "baseline_ac_units_on",
  "baseline_ac_setpoint_c", "baseline_fan_units_on",
];
baseline.getRange("A1:E1").values = [baselineHeaders];

const intervalRows = [];
const baselineRows = [];
const start = new Date("2026-06-19T00:00:00");
for (let i = 0; i < 96; i++) {
  const dt = new Date(start.getTime() + i * 15 * 60 * 1000);
  const hour = dt.getHours();
  const minute = dt.getMinutes();
  const decimalHour = hour + minute / 60;
  const temp = round(31 + 8.5 * Math.sin(((decimalHour - 7) / 24) * 2 * Math.PI) + (decimalHour >= 11 && decimalHour <= 15 ? 3.2 : 0), 1);
  const humidity = round(76 - 15 * Math.sin(((decimalHour - 9) / 24) * 2 * Math.PI), 1);
  const heatIndex = round(temp + Math.max(0, (humidity - 58) * 0.09) + (temp >= 38 ? 2.2 : 0), 1);
  const [solarIrradiance, solarAvailableKw] = solarForHour(hour, minute);
  const occupancy = occupancyForHour(hour);
  const gridAvailable = hour === 13 || hour === 14 || (hour === 15 && minute < 30) ? 0 : 1;
  const [tariffType, tariffRate] = tariffForHour(hour);
  const nonCoolingLoad = round(1.1 + occupancy * 0.018 + (hour >= 8 && hour < 15 ? 1.25 : 0), 2);
  const missingFlag = i === 44 || i === 61 ? 1 : 0;

  intervalRows.push([
    "CS_DEMO_PUBLIC_SCHOOL_002", timestamp(dt), 15, temp, humidity, heatIndex,
    solarIrradiance, solarAvailableKw, occupancy, gridAvailable, tariffType,
    tariffRate, 0.45, nonCoolingLoad, missingFlag,
  ]);

  let acUnits = 0;
  let setpoint = null;
  let fans = 0;
  if (occupancy > 0) {
    fans = occupancy >= 50 ? 28 : 14;
    if (heatIndex >= 41 && occupancy >= 50) {
      acUnits = 11;
      setpoint = 23;
    } else if (heatIndex >= 37) {
      acUnits = occupancy >= 50 ? 9 : 5;
      setpoint = 24;
    } else {
      acUnits = occupancy >= 50 ? 6 : 2;
      setpoint = 25;
    }
  }
  baselineRows.push(["CS_DEMO_PUBLIC_SCHOOL_002", timestamp(dt), acUnits, setpoint, fans]);
}

intervals.getRangeByIndexes(1, 0, intervalRows.length, intervalHeaders.length).values = intervalRows;
baseline.getRangeByIndexes(1, 0, baselineRows.length, baselineHeaders.length).values = baselineRows;

for (const sheet of [summary, profiles, appliances, assets, intervals, baseline]) {
  sheet.showGridLines = false;
  const used = sheet.getUsedRange();
  used.format.font = { name: "Aptos", size: 10, color: "#111827" };
  used.format.borders = { preset: "all", style: "thin", color: "#D1D5DB" };
}

summary.getRange("A1:F1").format = {
  fill: "#2563EB",
  font: { bold: true, color: "#FFFFFF", size: 16 },
  horizontalAlignment: "center",
};
summary.getRange("A3:A12").format = { fill: "#DBEAFE", font: { bold: true, color: "#0F172A" } };
summary.getRange("B3:F12").merge(true);
summary.getRange("B3:F12").format.wrapText = true;

for (const sheet of [profiles, appliances, assets, intervals, baseline]) {
  const header = sheet.getRangeByIndexes(0, 0, 1, sheet.getUsedRange().columnCount);
  header.format = {
    fill: "#1E293B",
    font: { bold: true, color: "#FFFFFF" },
    horizontalAlignment: "center",
  };
  sheet.freezePanes.freezeRows(1);
}

intervals.getRange("A1:O97").format.columnWidthPx = 135;
intervals.getRange("B:B").format.columnWidthPx = 165;
baseline.getRange("A1:E97").format.columnWidthPx = 150;
profiles.getRange("A1:O2").format.columnWidthPx = 135;
appliances.getRange("A1:K6").format.columnWidthPx = 135;
assets.getRange("A1:J2").format.columnWidthPx = 135;
summary.getRange("A:F").format.columnWidthPx = 145;
summary.getRange("A1:F12").format.rowHeightPx = 28;

const chartsData = [["Hour", "Temperature C", "Solar kW", "Occupancy"]];
for (let h = 0; h < 24; h++) {
  const rows = intervalRows.filter((row) => new Date(row[1]).getHours() === h);
  chartsData.push([
    `${String(h).padStart(2, "0")}:00`,
    round(rows.reduce((s, r) => s + r[3], 0) / rows.length, 1),
    round(rows.reduce((s, r) => s + r[7], 0) / rows.length, 2),
    round(rows.reduce((s, r) => s + r[8], 0) / rows.length, 1),
  ]);
}
summary.getRange("H1:K25").values = chartsData;
summary.getRange("H1:K1").format = {
  fill: "#1E293B",
  font: { bold: true, color: "#FFFFFF" },
};
const chart = summary.charts.add("line", summary.getRange("H1:K25"));
chart.title = "Public Building: Temperature, Solar, Occupancy";
chart.hasLegend = true;
chart.setPosition("A15", "G34");

const outageData = [["Grid Status", "Intervals"]];
outageData.push(["Available", intervalRows.filter((row) => row[9] === 1).length]);
outageData.push(["Outage", intervalRows.filter((row) => row[9] === 0).length]);
summary.getRange("H28:I30").values = outageData;
summary.getRange("H28:I28").format = {
  fill: "#1E293B",
  font: { bold: true, color: "#FFFFFF" },
};
const pie = summary.charts.add("pie", summary.getRange("H28:I30"));
pie.title = "Grid Availability";
pie.hasLegend = true;
pie.setPosition("H15", "L34");

await fs.mkdir(outputDir, { recursive: true });
await workbook.inspect({
  kind: "table",
  range: "Scenario_Profiles!A1:O2",
  include: "values",
  tableMaxRows: 3,
  tableMaxCols: 15,
});
await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 50 },
});
await workbook.render({ sheetName: "Demo_Report", autoCrop: "all", scale: 1, format: "png" });

const xlsx = await SpreadsheetFile.exportXlsx(workbook);
await xlsx.save(outputPath);
console.log(outputPath);
