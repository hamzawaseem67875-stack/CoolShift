import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const workspace = "C:/Users/Sonu computers/Desktop/Iqrafest 2,0";
const outputDir = path.join(workspace, "outputs");
const outputPath = path.join(outputDir, "coolshift_demo_input_all_factors.xlsx");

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
  if (hour >= 18 && hour < 23) return ["PEAK", 42];
  if (hour >= 9 && hour < 18) return ["ON_PEAK", 32];
  return ["OFF_PEAK", 18];
}

function occupancyForHour(hour) {
  if (hour < 6) return 0;
  if (hour < 8) return 2;
  if (hour < 17) return 5;
  if (hour < 22) return 4;
  return 1;
}

function solarForHour(hour, minute) {
  const decimalHour = hour + minute / 60;
  if (decimalHour < 6 || decimalHour > 18.5) return [0, 0];
  const daylightProgress = (decimalHour - 6) / 12.5;
  const irradiance = Math.max(0, Math.sin(Math.PI * daylightProgress)) * 940;
  const cloudFactor = decimalHour >= 14 && decimalHour <= 15.5 ? 0.72 : 1;
  const solarIrradiance = round(irradiance * cloudFactor, 1);
  const solarAvailableKw = round((solarIrradiance / 1000) * 12 * 0.82, 2);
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
summary.getRange("A1").values = [["CoolShift Demo Input Report"]];
summary.getRange("A3:F12").values = [
  ["Purpose", "Ready-to-import hackathon demo dataset for CoolShift", "", "", "", ""],
  ["Scenario ID", "CS_DEMO_KARACHI_HOME_001", "", "", "", ""],
  ["Building", "Karachi household with solar + battery", "", "", "", ""],
  ["Time Window", "2026-06-18, 24 hours, 15-minute intervals", "", "", "", ""],
  ["Included Factors", "Weather, heat index, humidity, solar, occupancy, grid outage, tariff, carbon factor, appliance limits, battery limits, baseline schedule", "", "", "", ""],
  ["Import Sheets", "Scenario_Profiles, Appliances, Energy_Assets, Interval_Inputs, Baseline_Schedule", "", "", "", ""],
  ["Demo Story", "Optimizer should pre-cool before evening peak, use solar in daytime, charge battery from solar, discharge battery during peak/outage, and protect comfort during heat risk.", "", "", "", ""],
  ["Expected Pitch Metrics", "Cost saving, peak reduction, solar utilization, comfort compliance, emissions avoided", "", "", "", ""],
  ["Note", "Extra Demo_Report sheet is for humans; backend importer will use the required data sheets.", "", "", "", ""],
  ["Currency", "PKR", "", "", "", ""],
];

profiles.getRange("A1:O1").values = [[
  "scenario_id", "name", "timezone", "building_type", "area_m2", "room_count",
  "max_occupancy", "insulation_level", "sun_exposure", "comfort_min_c",
  "comfort_max_c", "vulnerable_occupants", "budget_pkr_per_day",
  "maximum_grid_demand_kw", "evaluation_focus",
]];
profiles.getRange("A2:O2").values = [[
  "CS_DEMO_KARACHI_HOME_001", "Karachi Home - Solar Battery Heatwave Demo",
  "Asia/Karachi", "Household", 180, 5, 6, "Medium", "High", 22, 26,
  "Yes", 1200, 9.5, "Minimize cost and peak demand while protecting comfort",
]];

appliances.getRange("A1:K1").values = [[
  "appliance_id", "scenario_id", "zone_id", "appliance_type", "quantity",
  "rated_power_kw", "cooling_capacity_kw", "efficiency_label",
  "min_runtime_minutes", "min_setpoint_c", "max_setpoint_c",
]];
appliances.getRange("A2:K5").values = [
  ["AC-LIVING-01", "CS_DEMO_KARACHI_HOME_001", "Living Room", "Inverter AC", 1, 1.35, 3.8, "5 Star", 30, 18, 30],
  ["AC-BED-01", "CS_DEMO_KARACHI_HOME_001", "Bedroom Zone", "Inverter AC", 2, 1.15, 3.2, "4 Star", 30, 18, 30],
  ["AC-STUDY-01", "CS_DEMO_KARACHI_HOME_001", "Study", "Window AC", 1, 1.6, 3.5, "3 Star", 20, 19, 30],
  ["FAN-ALL-01", "CS_DEMO_KARACHI_HOME_001", "ALL", "Ceiling fan", 6, 0.075, 0, "N/A", 0, 0, 0],
];

assets.getRange("A1:J1").values = [[
  "scenario_id", "solar_capacity_kw", "solar_conversion_efficiency",
  "battery_capacity_kwh", "initial_soc_kwh", "minimum_reserve_kwh",
  "max_charge_kw", "max_discharge_kw", "charge_efficiency", "discharge_efficiency",
]];
assets.getRange("A2:J2").values = [[
  "CS_DEMO_KARACHI_HOME_001", 12, 0.82, 18, 7.2, 3.6, 4.5, 5, 0.94, 0.92,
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
const start = new Date("2026-06-18T00:00:00");
for (let i = 0; i < 96; i++) {
  const dt = new Date(start.getTime() + i * 15 * 60 * 1000);
  const hour = dt.getHours();
  const minute = dt.getMinutes();
  const decimalHour = hour + minute / 60;
  const temp = round(32 + 7.8 * Math.sin(((decimalHour - 7) / 24) * 2 * Math.PI) + (decimalHour >= 12 && decimalHour <= 16 ? 2.5 : 0), 1);
  const humidity = round(72 - 18 * Math.sin(((decimalHour - 8) / 24) * 2 * Math.PI), 1);
  const heatIndex = round(temp + Math.max(0, (humidity - 55) * 0.075) + (temp >= 38 ? 1.8 : 0), 1);
  const [solarIrradiance, solarAvailableKw] = solarForHour(hour, minute);
  const occupancy = occupancyForHour(hour);
  const gridAvailable = hour === 15 || hour === 16 ? 0 : 1;
  const [tariffType, tariffRate] = tariffForHour(hour);
  const nonCoolingLoad = round(0.45 + (occupancy * 0.08) + (hour >= 19 && hour <= 22 ? 0.35 : 0), 2);
  const missingFlag = i === 37 || i === 58 ? 1 : 0;

  intervalRows.push([
    "CS_DEMO_KARACHI_HOME_001", timestamp(dt), 15, temp, humidity, heatIndex,
    solarIrradiance, solarAvailableKw, occupancy, gridAvailable, tariffType,
    tariffRate, 0.43, nonCoolingLoad, missingFlag,
  ]);

  let acUnits = 0;
  let setpoint = null;
  let fans = 0;
  if (occupancy > 0) {
    fans = 6;
    if (heatIndex >= 40) {
      acUnits = 4;
      setpoint = 23;
    } else if (heatIndex >= 35) {
      acUnits = 3;
      setpoint = 24;
    } else {
      acUnits = 2;
      setpoint = 25;
    }
  }
  baselineRows.push(["CS_DEMO_KARACHI_HOME_001", timestamp(dt), acUnits, setpoint, fans]);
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
  fill: "#0F766E",
  font: { bold: true, color: "#FFFFFF", size: 16 },
  horizontalAlignment: "center",
};
summary.getRange("A3:A12").format = { fill: "#E0F2FE", font: { bold: true, color: "#0F172A" } };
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
appliances.getRange("A1:K5").format.columnWidthPx = 135;
assets.getRange("A1:J2").format.columnWidthPx = 135;
summary.getRange("A:F").format.columnWidthPx = 145;
summary.getRange("A1:F12").format.rowHeightPx = 28;

const chartsData = [
  ["Hour", "Temperature C", "Solar kW", "Occupancy"],
];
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
chart.title = "Demo Day: Temperature, Solar, Occupancy";
chart.hasLegend = true;
chart.setPosition("A15", "G34");

const tariffData = [["Tariff Type", "Intervals"]];
for (const type of ["OFF_PEAK", "ON_PEAK", "PEAK"]) {
  tariffData.push([type, intervalRows.filter((row) => row[10] === type).length]);
}
summary.getRange("H28:I31").values = tariffData;
summary.getRange("H28:I28").format = {
  fill: "#1E293B",
  font: { bold: true, color: "#FFFFFF" },
};
const pie = summary.charts.add("pie", summary.getRange("H28:I31"));
pie.title = "Tariff Mix";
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
