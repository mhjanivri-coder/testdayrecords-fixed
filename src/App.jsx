import React, { useEffect, useMemo, useRef, useState } from "react";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";
import * as XLSX from "xlsx";

const BREEDS = ["Murrah buffalo", "Nili-Ravi buffalo"];
const SEX_OPTIONS = ["Female", "Male"];
const STATUS_OPTIONS = ["Active (present in herd)", "Dead", "Culled"];
const CALVING_OUTCOMES = ["Normal calving", "Stillbirth", "Abortion"];
const ENTRY_MODES = ["Manual", "Friday Records"];
const AI_RESULTS = ["Pending", "Negative", "Conceived"];
const FEMALE_TABS = ["pedigree", "reproduction", "calving", "production", "health", "history"];
const MALE_TABS = ["pedigree", "disease testing", "dam record", "ai information", "progenies born", "performance of daughters", "health", "overall history sheet"];
const HEALTH_SUBTABS = [
  { id: "bodyWeight", label: "Body Weight" },
  { id: "deworming", label: "Deworming" },
  { id: "vaccination", label: "Vaccination" },
  { id: "treatment", label: "Treatment" },
];
const COLOSTRUM_DAYS = 5;
const STORAGE_KEY = "dairyscope_frontend_animals_v1";

const emptyAnimal = {
  tagNo: "",
  breed: "Nili-Ravi buffalo",
  dob: "",
  category: "Female",
  identificationMark: "",
  status: "Active (present in herd)",
  exitDate: "",
  exitReason: "",
  isBreedingBull: "No",
  breedingSet: "",
};

const emptyPedigree = {
  sire: "",
  dam: "",
  sireSire: "",
  sireDam: "",
  damSire: "",
  damDam: "",
  sireSireSire: "",
  sireSireDam: "",
  sireDamSire: "",
  sireDamDam: "",
  damSireSire: "",
  damSireDam: "",
  damDamSire: "",
  damDamDam: "",
};

function makeCalvingParity(parityNo) {
  return {
    parityNo: String(parityNo),
    calvingDate: "",
    calfSex: "",
    calfTag: "",
    calfSire: "",
    calvingOutcome: "Normal calving",
    remarks: "",
  };
}

function makeReproParity(parityNo) {
  return {
    parityNo: String(parityNo),
    conceptionDate: "",
    expectedCalvingDate: "",
    remarks: "",
    aiRecords: [],
  };
}

function makeFridayRecord(date = "") {
  return {
    date,
    morningMilk: "",
    eveningMilk: "",
    totalDailyYield: "",
    fatPct: "",
    snfPct: "",
    tsPct: "",
  };
}

function makeProductionLactation(parityNo) {
  return {
    parityNo: String(parityNo),
    entryMode: "Manual",
    calvingDate: "",
    dryDate: "",
    manualSummary: {
      totalLactationMilk: "",
      standardLactationMilk: "",
      peakYield: "",
    },
    fridayRecords: [],
  };
}

function makeBodyWeightRecord() {
  return { recordDate: "", bodyWeight: "" };
}

function makeDewormingRecord() {
  return { dewormingDate: "", anthelminticUsed: "" };
}

function makeVaccinationRecord() {
  return { vaccinationDate: "", vaccineUsed: "" };
}

function makeTreatmentRecord() {
  return { treatmentDate: "", diagnosis: "", treatmentGiven: "" };
}

function makeDiseaseTestRecord() {
  return { testDate: "", testName: "", result: "", remarks: "" };
}

const emptyHealth = {
  bodyWeightRecords: [makeBodyWeightRecord()],
  dewormingRecords: [makeDewormingRecord()],
  vaccinationRecords: [makeVaccinationRecord()],
  treatmentRecords: [makeTreatmentRecord()],
};

const emptyFemaleDetails = {
  pedigree: { ...emptyPedigree },
  calvingParities: [makeCalvingParity(1)],
  reproductionParities: [makeReproParity(0)],
  selectedReproParity: "0",
  productionLactations: [makeProductionLactation(1)],
  selectedProductionParity: "1",
  health: { ...emptyHealth },
  historyMeta: {
    reasonForCulling: "",
    bookValue: "",
  },
};

const emptyMaleDetails = {
  pedigree: { ...emptyPedigree },
  diseaseTests: [makeDiseaseTestRecord()],
  health: { ...emptyHealth },
  historyMeta: {
    remarks: "",
    bookValue: "",
  },
};

const initialAnimals = [];

function parseDisplayDate(value) {
  if (!value || typeof value !== "string") return null;
  const parts = value.trim().split("/");
  if (parts.length !== 3) return null;
  const day = Number(parts[0]);
  const month = Number(parts[1]);
  const year = Number(parts[2]);
  if (!day || !month || !year) return null;
  const dt = new Date(year, month - 1, day);
  if (dt.getFullYear() !== year || dt.getMonth() !== month - 1 || dt.getDate() !== day) return null;
  return dt;
}

function formatDateDisplay(date) {
  const dd = String(date.getDate()).padStart(2, "0");
  const mm = String(date.getMonth() + 1).padStart(2, "0");
  const yyyy = String(date.getFullYear());
  return `${dd}/${mm}/${yyyy}`;
}

function normalizeDisplayDate(value) {
  const dt = parseDisplayDate(value);
  return dt ? formatDateDisplay(dt) : value;
}

function daysBetween(start, end) {
  const a = parseDisplayDate(start);
  const b = parseDisplayDate(end);
  if (!a || !b) return 0;
  return Math.max(0, Math.round((b.getTime() - a.getTime()) / 86400000));
}

function addDays(dateStr, days) {
  const dt = parseDisplayDate(dateStr);
  if (!dt) return "";
  const copy = new Date(dt);
  copy.setDate(copy.getDate() + days);
  return formatDateDisplay(copy);
}

function isFridayDisplayDate(value) {
  const dt = parseDisplayDate(value);
  return Boolean(dt) && dt.getDay() === 5;
}

function parseNumericValue(value) {
  if (value === null || value === undefined || value === "") return "";
  const normalized = String(value).replace(/,/g, "").trim();
  if (!normalized) return "";
  const num = Number(normalized);
  return Number.isFinite(num) ? String(num) : "";
}

function splitDelimitedLine(line, delimiter) {
  const out = [];
  let current = "";
  let inQuotes = false;
  for (let i = 0; i < line.length; i += 1) {
    const ch = line[i];
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        current += '"';
        i += 1;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === delimiter && !inQuotes) {
      out.push(current);
      current = "";
    } else {
      current += ch;
    }
  }
  out.push(current);
  return out.map((cell) => cell.trim());
}

function parseDelimitedText(text) {
  const lines = String(text || "").replace(/^\ufeff/, "").split(/\r?\n/).filter((line) => line.trim());
  if (!lines.length) return [];
  const headerLine = lines[0];
  const delimiter = headerLine.includes("	") ? "	" : headerLine.includes(";") && !headerLine.includes(",") ? ";" : ",";
  const headers = splitDelimitedLine(headerLine, delimiter).map((h) => h.trim());
  return lines.slice(1).map((line) => {
    const values = splitDelimitedLine(line, delimiter);
    return headers.reduce((acc, header, idx) => {
      acc[header] = values[idx] ?? "";
      return acc;
    }, {});
  });
}

function parseSpreadsheetFile(file, fileContent) {
  const name = String(file?.name || "").toLowerCase();
  const isExcel = name.endsWith(".xlsx") || name.endsWith(".xls");
  if (isExcel) {
    const workbook = XLSX.read(fileContent, { type: "array" });
    const firstSheetName = workbook.SheetNames?.[0];
    if (!firstSheetName) return [];
    const sheet = workbook.Sheets[firstSheetName];
    return XLSX.utils.sheet_to_json(sheet, { defval: "" });
  }
  return parseDelimitedText(String(fileContent || ""));
}

function getCurrentOrLatestLactation(animal) {
  const lactations = animal?.femaleDetails?.productionLactations || [];
  if (!lactations.length) return null;
  return [...lactations].sort((a, b) => Number(b.parityNo) - Number(a.parityNo))[0] || null;
}

function getLactationForDate(animal, dateStr) {
  const target = parseDisplayDate(dateStr);
  if (!target || animal?.category !== "Female") return null;
  const lactations = [...(animal?.femaleDetails?.productionLactations || [])].sort((a, b) => Number(a.parityNo) - Number(b.parityNo));
  let matched = null;
  lactations.forEach((l) => {
    const calving = parseDisplayDate(l.calvingDate || "");
    if (!calving || calving.getTime() > target.getTime()) return;
    const dry = parseDisplayDate(l.dryDate || "");
    if (dry && dry.getTime() < target.getTime()) return;
    matched = l;
  });
  return matched || null;
}

function isFemaleInMilkOnDate(animal, dateStr) {
  return getFemaleLifecycleOnDate(animal, dateStr) === "Milk";
}

function countsAsDryOnDate(animal, dateStr) {
  const lifecycle = getFemaleLifecycleOnDate(animal, dateStr);
  return lifecycle === "Dry" || lifecycle === "Colostrum";
}

function countsAsHeiferOnDate(animal, dateStr) {
  const lifecycle = getFemaleLifecycleOnDate(animal, dateStr);
  return lifecycle === "Heifer" || lifecycle === "Colostrum-Heifer";
}

function getFridayMilkEntryAnimals(animals, dateStr) {
  return animals
    .filter((a) => a.category === "Female" && !isArchivedAnimal(a) && isFemaleInMilkOnDate(a, dateStr))
    .slice()
    .sort(sortByTag);
}

function getDryFemaleAnimalsOnDate(animals, dateStr) {
  const target = parseDisplayDate(dateStr);
  if (!target) return [];
  return animals.filter((a) => a.category === "Female" && !isArchivedAnimal(a) && countsAsDryOnDate(a, dateStr));
}

function buildWAFridayRow(animals, dateStr) {
  const milkAnimals = getFridayMilkEntryAnimals(animals, dateStr);
  const dryAnimals = getDryFemaleAnimalsOnDate(animals, dateStr);
  const totalMilk = milkAnimals.reduce((sum, animal) => {
    const lactation = getLactationForDate(animal, dateStr);
    const record = lactation?.fridayRecords?.find((r) => normalizeDisplayDate(r.date || "") === normalizeDisplayDate(dateStr));
    return sum + Number(record?.totalDailyYield || 0);
  }, 0);
  const milkCount = milkAnimals.length;
  const dryCount = dryAnimals.length;
  const herdCount = milkCount + dryCount;
  return {
    date: normalizeDisplayDate(dateStr),
    milkAnimals: milkCount,
    dryAnimals: dryCount,
    totalMilk: Number(totalMilk.toFixed(2)),
    wa: milkCount ? Number((totalMilk / milkCount).toFixed(2)) : 0,
    ha: herdCount ? Number((totalMilk / herdCount).toFixed(2)) : 0,
  };
}

function getAllFridaySummaryRows(animals) {
  const dates = new Set();
  animals.filter((a) => a.category === "Female").forEach((animal) => {
    (animal?.femaleDetails?.productionLactations || []).forEach((l) => {
      (l.fridayRecords || []).forEach((r) => {
        if (isFridayDisplayDate(r.date || "")) dates.add(normalizeDisplayDate(r.date || ""));
      });
    });
  });
  return [...dates]
    .sort((a, b) => {
      const ad = parseDisplayDate(a); const bd = parseDisplayDate(b);
      if (!ad || !bd) return 0;
      return bd.getTime() - ad.getTime();
    })
    .map((dateStr) => buildWAFridayRow(animals, dateStr));
}

function expectedCalving(dateStr) {
  return dateStr ? addDays(dateStr, 310) : "";
}

function firstRecordableFriday(calvingDate) {
  const base = parseDisplayDate(calvingDate);
  if (!base) return "";
  for (let i = 0; i <= 14; i += 1) {
    const d = new Date(base);
    d.setDate(d.getDate() + i);
    const candidate = formatDateDisplay(d);
    const gap = daysBetween(calvingDate, candidate);
    if (d.getDay() === 5 && gap > 5) return candidate;
  }
  return "";
}

function sortByTag(a, b) {
  const an = Number(a.tagNo);
  const bn = Number(b.tagNo);
  const aNum = Number.isFinite(an) && !Number.isNaN(an);
  const bNum = Number.isFinite(bn) && !Number.isNaN(bn);
  if (aNum && bNum) return an - bn;
  return String(a.tagNo).localeCompare(String(b.tagNo), undefined, { numeric: true, sensitivity: "base" });
}

function normalizeRomanInput(value) {
  return (value || "").toUpperCase().replace(/[^IVXLCDM]/g, "");
}

function isArchivedAnimal(animal) {
  const archivedStatus = animal?.status === "Dead" || animal?.status === "Culled";
  return archivedStatus && Boolean((animal?.exitDate || "").trim()) && Boolean((animal?.exitReason || "").trim());
}

function normalizeAnimalFormData(form) {
  const next = { ...form };
  if (next.status === "Active (present in herd)") {
    next.exitDate = "";
    next.exitReason = "";
  }
  if (next.category !== "Male") {
    next.isBreedingBull = "No";
    next.breedingSet = "";
  } else {
    next.isBreedingBull = next.isBreedingBull || "No";
    next.breedingSet = next.isBreedingBull === "Yes" ? normalizeRomanInput(next.breedingSet || "") : "";
  }
  return next;
}

function femaleHasAnyCalving(animal) {
  return Boolean(animal?.femaleDetails?.calvingParities?.some((p) => p.calvingDate));
}

function getLastNormalCalving(animal) {
  const calvings = animal?.femaleDetails?.calvingParities || [];
  const valid = calvings
    .filter((p) => p.calvingDate && (p.calvingOutcome || "Normal calving") === "Normal calving")
    .sort((a, b) => {
      const ad = parseDisplayDate(a.calvingDate);
      const bd = parseDisplayDate(b.calvingDate);
      if (!ad || !bd) return 0;
      return bd.getTime() - ad.getTime();
    });
  return valid[0] || null;
}

function getCurrentLactationDryDate(animal) {
  const lactations = animal?.femaleDetails?.productionLactations || [];
  if (!lactations.length) return "";
  const sorted = [...lactations].sort((a, b) => Number(a.parityNo) - Number(b.parityNo));
  return sorted[sorted.length - 1]?.dryDate || "";
}

function getFemaleLifecycleOnDate(animal, dateStr) {
  if (!animal || animal.category !== "Female") return animal?.category || "";
  const targetDate = normalizeDisplayDate(dateStr || formatDateDisplay(new Date()));
  const target = parseDisplayDate(targetDate);
  if (!target) return "";

  const normalCalvings = (animal?.femaleDetails?.calvingParities || [])
    .filter((p) => p.calvingDate && (p.calvingOutcome || "Normal calving") === "Normal calving")
    .filter((p) => {
      const d = parseDisplayDate(p.calvingDate || "");
      return d && d.getTime() <= target.getTime();
    })
    .sort((a, b) => {
      const ad = parseDisplayDate(a.calvingDate || "");
      const bd = parseDisplayDate(b.calvingDate || "");
      if (!ad || !bd) return 0;
      return bd.getTime() - ad.getTime();
    });

  if (!normalCalvings.length) return "Heifer";

  const lastCalving = normalCalvings[0];
  const latestParityNo = Number(lastCalving?.parityNo || 0);
  const daysSinceCalving = daysBetween(lastCalving.calvingDate, targetDate);
  if (daysSinceCalving < COLOSTRUM_DAYS) {
    return latestParityNo <= 1 ? "Colostrum-Heifer" : "Colostrum";
  }

  const lactation = getLactationForDate(animal, targetDate);
  if (lactation?.dryDate) {
    const dry = parseDisplayDate(lactation.dryDate || "");
    if (dry && dry.getTime() <= target.getTime()) return "Dry";
  }

  const previousLifecycle = animal?.preCalvingLifecycle || "Heifer";
  if (previousLifecycle === "Heifer") return "Milk";
  return "Milk";
}

function getFemaleLifecycle(animal) {
  return getFemaleLifecycleOnDate(animal, formatDateDisplay(new Date()));
}

function recalcFridayRecord(record) {
  const hasMilkEntry = record.morningMilk !== "" || record.eveningMilk !== "";
  const total = Number(record.morningMilk || 0) + Number(record.eveningMilk || 0);
  return {
    ...record,
    totalDailyYield: hasMilkEntry ? String(total) : record.totalDailyYield || "",
  };
}

function getNextFridayRecordDate(lactation) {
  const existing = lactation?.fridayRecords || [];
  if (!existing.length) return firstRecordableFriday(lactation?.calvingDate || "");
  const lastDate = existing[existing.length - 1]?.date || "";
  return lastDate ? addDays(lastDate, 7) : "";
}

function getHealthWithDefaults(health) {
  return {
    ...emptyHealth,
    ...(health || {}),
    bodyWeightRecords: health?.bodyWeightRecords?.length ? health.bodyWeightRecords.map((r) => ({ ...r })) : [makeBodyWeightRecord()],
    dewormingRecords: health?.dewormingRecords?.length ? health.dewormingRecords.map((r) => ({ ...r })) : [makeDewormingRecord()],
    vaccinationRecords: health?.vaccinationRecords?.length ? health.vaccinationRecords.map((r) => ({ ...r })) : [makeVaccinationRecord()],
    treatmentRecords: health?.treatmentRecords?.length ? health.treatmentRecords.map((r) => ({ ...r })) : [makeTreatmentRecord()],
  };
}

function withDefaults(animal) {
  const femaleDetails = {
    ...emptyFemaleDetails,
    ...(animal.femaleDetails || {}),
    pedigree: { ...emptyPedigree, ...(animal.femaleDetails?.pedigree || {}) },
    calvingParities: animal.femaleDetails?.calvingParities?.length ? animal.femaleDetails.calvingParities.map((p) => ({ ...p })) : [makeCalvingParity(1)],
    reproductionParities: animal.femaleDetails?.reproductionParities?.length
      ? animal.femaleDetails.reproductionParities.map((p) => syncReproConceptionFields({
          ...makeReproParity(p.parityNo ?? 0),
          ...p,
          aiRecords: (p.aiRecords || []).map((r) => ({ ...r, aiBullNo: r.aiBullNo ?? r.aiBull ?? "", aiSetNo: r.aiSetNo ?? "" })),
        }))
      : [makeReproParity(0)],
    productionLactations: animal.femaleDetails?.productionLactations?.length
      ? animal.femaleDetails.productionLactations.map((l) => ({
          ...l,
          fridayRecords: (l.fridayRecords || []).map((r) => recalcFridayRecord({ ...makeFridayRecord(r.date || ""), ...r, totalDailyYield: r.totalDailyYield ?? r.totalMilk ?? "" })),
        }))
      : [makeProductionLactation(1)],
    health: getHealthWithDefaults(animal.femaleDetails?.health),
    historyMeta: { ...emptyFemaleDetails.historyMeta, ...(animal.femaleDetails?.historyMeta || {}) },
  };

  const maleDetails = {
    ...emptyMaleDetails,
    ...(animal.maleDetails || {}),
    pedigree: { ...emptyPedigree, ...(animal.maleDetails?.pedigree || {}) },
    diseaseTests: animal.maleDetails?.diseaseTests?.length ? animal.maleDetails.diseaseTests.map((r) => ({ ...r })) : [makeDiseaseTestRecord()],
    health: getHealthWithDefaults(animal.maleDetails?.health),
    historyMeta: { ...emptyMaleDetails.historyMeta, ...(animal.maleDetails?.historyMeta || {}) },
  };

  const calvingCount = femaleDetails.calvingParities.length;
  const reproMap = new Map(femaleDetails.reproductionParities.map((p) => [String(p.parityNo), p]));
  if (!reproMap.has("0")) reproMap.set("0", makeReproParity(0));
  for (let i = 1; i <= calvingCount; i += 1) {
    if (!reproMap.has(String(i))) reproMap.set(String(i), makeReproParity(i));
  }
  const reproductionParities = [...reproMap.values()].sort((a, b) => Number(a.parityNo) - Number(b.parityNo));

  const lactationMap = new Map(femaleDetails.productionLactations.map((p) => [String(p.parityNo), p]));
  for (let i = 1; i <= calvingCount; i += 1) {
    if (!lactationMap.has(String(i))) lactationMap.set(String(i), makeProductionLactation(i));
  }
  const productionLactations = [...lactationMap.values()]
    .filter((p) => Number(p.parityNo) >= 1 && Number(p.parityNo) <= calvingCount)
    .sort((a, b) => Number(a.parityNo) - Number(b.parityNo))
    .map((l) => {
      const calvingDate = femaleDetails.calvingParities.find((c) => String(c.parityNo) === String(l.parityNo))?.calvingDate || "";
      return { ...l, calvingDate };
    });

  const selectedReproParity = reproductionParities.some((p) => String(p.parityNo) === String(femaleDetails.selectedReproParity)) ? String(femaleDetails.selectedReproParity) : "0";
  const selectedProductionParity = productionLactations.some((p) => String(p.parityNo) === String(femaleDetails.selectedProductionParity)) ? String(femaleDetails.selectedProductionParity) : productionLactations[0]?.parityNo || "1";

  return {
    ...animal,
    preCalvingLifecycle: animal.preCalvingLifecycle || "Heifer",
    exitDate: animal.exitDate || "",
    exitReason: animal.exitReason || "",
    isBreedingBull: animal.category === "Male" ? animal.isBreedingBull || "No" : "No",
    breedingSet: animal.category === "Male" && animal.isBreedingBull === "Yes" ? normalizeRomanInput(animal.breedingSet || "") : "",
    femaleDetails: {
      ...femaleDetails,
      reproductionParities,
      selectedReproParity,
      productionLactations,
      selectedProductionParity,
    },
    maleDetails,
  };
}

function getSireStringFromAnimal(animal) {
  if (!animal) return "";
  return animal.category === "Female" ? animal.femaleDetails?.pedigree?.sire || "" : animal.maleDetails?.pedigree?.sire || "";
}

function isProgenyOfBull(progeny, bull) {
  const sire = getSireStringFromAnimal(progeny).trim();
  const bullTag = (bull?.tagNo || "").trim();
  if (!sire || !bullTag) return false;
  return sire === bullTag || sire.startsWith(`${bullTag}/`) || sire.startsWith(`${bullTag} `);
}

function buildAutoCalfAnimal(dam, calvingParity) {
  if (dam?.category !== "Female") return null;
  if ((calvingParity?.calvingOutcome || "") !== "Normal calving") return null;
  const calfTag = (calvingParity?.calfTag || "").trim();
  const calfSex = calvingParity?.calfSex || "";
  const calfDob = calvingParity?.calvingDate || "";
  const calfSire = (calvingParity?.calfSire || getCalfSireForCalving(dam, calvingParity?.parityNo) || "").trim();
  if (!calfTag || !calfSex || !calfDob) return null;

  const base = {
    id: `calf-${dam.id}-${calvingParity.parityNo}`,
    tagNo: calfTag,
    breed: dam.breed || "Nili-Ravi buffalo",
    dob: calfDob,
    category: calfSex === "Female" ? "Female" : "Male",
    identificationMark: "",
    status: "Active (present in herd)",
    exitDate: "",
    exitReason: "",
    isBreedingBull: "No",
    breedingSet: "",
    linkedDamId: dam.id,
    linkedCalvingParityNo: String(calvingParity.parityNo),
    autoAddedFromBirth: true,
  };

  if (calfSex === "Female") {
    return withDefaults({
      ...base,
      femaleDetails: {
        ...emptyFemaleDetails,
        pedigree: { ...emptyPedigree, dam: dam.tagNo || "", sire: calfSire },
      },
    });
  }

  return withDefaults({
    ...base,
    maleDetails: {
      ...emptyMaleDetails,
      pedigree: { ...emptyPedigree, dam: dam.tagNo || "", sire: calfSire },
    },
  });
}

function syncDamCalvesInHerd(animals, dam) {
  if (!dam || dam.category !== "Female") return animals;
  const calfRecords = (dam.femaleDetails?.calvingParities || []).map((cp) => buildAutoCalfAnimal(dam, cp)).filter(Boolean);

  let nextAnimals = animals.filter((animal) => {
    if (!animal?.autoAddedFromBirth || animal?.linkedDamId !== dam.id) return true;
    return calfRecords.some((calf) => calf.id === animal.id);
  });

  calfRecords.forEach((calf) => {
    const existingIdx = nextAnimals.findIndex((animal) => animal.id === calf.id || (animal.tagNo === calf.tagNo && animal.id !== dam.id));
    if (existingIdx >= 0) {
      nextAnimals[existingIdx] = withDefaults({
        ...nextAnimals[existingIdx],
        ...calf,
        femaleDetails: calf.category === "Female" ? calf.femaleDetails : nextAnimals[existingIdx].femaleDetails,
        maleDetails: calf.category === "Male" ? calf.maleDetails : nextAnimals[existingIdx].maleDetails,
      });
    } else {
      nextAnimals = [calf, ...nextAnimals];
    }
  });

  return nextAnimals;
}

function nextDetailTab(tab, tabs) {
  const idx = tabs.indexOf(tab);
  return idx >= 0 && idx < tabs.length - 1 ? tabs[idx + 1] : tab;
}

function getSelectedReproParity(animal) {
  return animal?.femaleDetails?.reproductionParities?.find((p) => String(p.parityNo) === String(animal?.femaleDetails?.selectedReproParity)) || null;
}

function getSelectedLactation(animal) {
  return animal?.femaleDetails?.productionLactations?.find((p) => String(p.parityNo) === String(animal?.femaleDetails?.selectedProductionParity)) || null;
}

function getCalvingDateForParity(animal, parityNo) {
  const p = Number(parityNo);
  if (p <= 0) return "";
  return animal?.femaleDetails?.calvingParities?.find((c) => Number(c.parityNo) === p)?.calvingDate || "";
}

function getReproParityByNo(animal, parityNo) {
  return animal?.femaleDetails?.reproductionParities?.find((p) => Number(p.parityNo) === Number(parityNo)) || null;
}

function sortAIRecords(aiRecords = []) {
  return [...aiRecords].filter((r) => r.aiDate).sort((a, b) => {
    const ad = parseDisplayDate(a.aiDate);
    const bd = parseDisplayDate(b.aiDate);
    if (!ad || !bd) return 0;
    return ad.getTime() - bd.getTime();
  });
}

function getConceivedAIRecord(reproParity) {
  if (!reproParity) return null;
  const aiRecords = sortAIRecords(reproParity.aiRecords || []);
  if (!aiRecords.length) return null;
  return aiRecords.find((r) => r.result === "Conceived") || null;
}

function syncReproConceptionFields(reproParity) {
  const conceivedAI = getConceivedAIRecord(reproParity);
  const conceptionDate = conceivedAI?.aiDate || "";
  return {
    ...reproParity,
    conceptionDate,
    expectedCalvingDate: conceptionDate ? expectedCalving(conceptionDate) : "",
  };
}

function formatBullSet(aiRecord) {
  if (!aiRecord) return "";
  const bullNo = (aiRecord.aiBullNo || "").trim();
  const setNo = (aiRecord.aiSetNo || "").trim();
  if (bullNo && setNo) return `${bullNo}/${setNo}`;
  return bullNo || setNo || "";
}

function getCalfSireForCalving(animal, calvingParityNo) {
  const sourceReproParity = Number(calvingParityNo) - 1;
  if (sourceReproParity < 0) return "";
  const reproParity = getReproParityByNo(animal, sourceReproParity);
  return formatBullSet(getConceivedAIRecord(reproParity));
}

function cleanPedValue(v) {
  return String(v || "").trim().toUpperCase();
}

function getFemalePedigreeMap(animal) {
  const p = animal?.femaleDetails?.pedigree || {};
  return {
    self: cleanPedValue(animal?.tagNo),
    sire: cleanPedValue(p.sire),
    dam: cleanPedValue(p.dam),
    sireSire: cleanPedValue(p.sireSire),
    sireDam: cleanPedValue(p.sireDam),
    damSire: cleanPedValue(p.damSire),
    damDam: cleanPedValue(p.damDam),
  };
}

function getMalePedigreeMap(animal) {
  const p = animal?.maleDetails?.pedigree || {};
  return {
    self: cleanPedValue(animal?.tagNo),
    sire: cleanPedValue(p.sire),
    dam: cleanPedValue(p.dam),
    sireSire: cleanPedValue(p.sireSire),
    sireDam: cleanPedValue(p.sireDam),
    damSire: cleanPedValue(p.damSire),
    damDam: cleanPedValue(p.damDam),
  };
}

function estimateRelationshipScore(female, bull) {
  const f = getFemalePedigreeMap(female);
  const b = getMalePedigreeMap(bull);

  let score = 0;
  const reasons = [];

  if (!bull?.tagNo || bull?.category !== "Male" || bull?.isBreedingBull !== "Yes") {
    return { score: 999, inbreedingPct: "High", status: "Avoid", reasons: ["Not marked as breeding bull"] };
  }

  if (b.self && (b.self === f.sire || b.self === f.dam)) {
    return { score: 999, inbreedingPct: "25.0", status: "Avoid", reasons: ["Direct parent match"] };
  }

  if (f.sire && b.sire && f.sire === b.sire) {
    score += 12.5;
    reasons.push("Same sire");
  }

  if (f.dam && b.dam && f.dam === b.dam) {
    score += 12.5;
    reasons.push("Same dam");
  }

  const femaleGrandparents = [f.sireSire, f.sireDam, f.damSire, f.damDam].filter(Boolean);
  const bullGrandparents = [b.sireSire, b.sireDam, b.damSire, b.damDam].filter(Boolean);

  femaleGrandparents.forEach((gp) => {
    if (bullGrandparents.includes(gp)) {
      score += 3.125;
      reasons.push(`Shared grandparent ${gp}`);
    }
  });

  if (b.self && femaleGrandparents.includes(b.self)) {
    score += 12.5;
    reasons.push("Bull matches female grandparent");
  }

  if (f.self && bullGrandparents.includes(f.self)) {
    score += 12.5;
    reasons.push("Female matches bull grandparent");
  }

  let status = "Preferred";
  if (score >= 12.5) status = "Avoid";
  else if (score >= 3.125) status = "Use with caution";

  return {
    score,
    inbreedingPct: score.toFixed(3),
    status,
    reasons: reasons.length ? reasons : ["No close pedigree conflict detected"],
  };
}

function getPreviouslyUsedBullKeys(female) {
  if (!female || female.category !== "Female") return new Set();
  const keys = new Set();
  (female.femaleDetails?.reproductionParities || []).forEach((parity) => {
    (parity.aiRecords || []).forEach((r) => {
      const bullNo = cleanPedValue(r.aiBullNo || "");
      const setNo = cleanPedValue(r.aiSetNo || "");
      if (bullNo || setNo) keys.add(`${bullNo}__${setNo}`);
    });
  });
  return keys;
}

function makeBullKey(bull) {
  return `${cleanPedValue(bull?.tagNo)}__${cleanPedValue(bull?.breedingSet)}`;
}

function classifyMateSelectionAdvanced(female, bull) {
  const relationship = estimateRelationshipScore(female, bull);
  const usedKeys = getPreviouslyUsedBullKeys(female);
  const currentBullKey = makeBullKey(bull);
  const reasons = [...relationship.reasons];
  let status = relationship.status;
  let sortScore = relationship.score;

  if (usedKeys.has(currentBullKey)) {
    reasons.push("Already used in previous parity/AI records");
    sortScore += 100;
    if (status === "Preferred") status = "Use with caution";
    if (relationship.score >= 12.5) status = "Avoid";
  }

  return {
    bull,
    status,
    sortScore,
    inbreedingPct: relationship.inbreedingPct,
    reason: reasons.join("; "),
    alreadyUsed: usedKeys.has(currentBullKey),
  };
}

function getMateSelectionRowsAdvanced(female, animals) {
  if (!female || female.category !== "Female") return [];
  return animals
    .filter((a) => a.category === "Male" && a.isBreedingBull === "Yes" && !isArchivedAnimal(a))
    .map((bull) => classifyMateSelectionAdvanced(female, bull))
    .sort((a, b) => {
      if (a.sortScore !== b.sortScore) return a.sortScore - b.sortScore;
      return String(a.bull.tagNo).localeCompare(String(b.bull.tagNo), undefined, { numeric: true, sensitivity: "base" });
    });
}


function getYearFromDisplayDate(value) {
  const dt = parseDisplayDate(value);
  return dt ? dt.getFullYear() : null;
}

function getMonthIndexFromDisplayDate(value) {
  const dt = parseDisplayDate(value);
  return dt ? dt.getMonth() : null;
}

function normKey(value) {
  return String(value || "").trim().toUpperCase();
}

function getFemaleGroupForConception(parityNo) {
  return Number(parityNo) === 0 ? "Heifer" : "Milk+ dry";
}

function getAllAIEvents(animals) {
  const rows = [];
  (animals || []).forEach((animal) => {
    if (animal?.category !== "Female") return;
    const femaleTag = animal.tagNo || "";
    const reproParities = animal?.femaleDetails?.reproductionParities || [];

    reproParities.forEach((parity) => {
      const parityNo = Number(parity?.parityNo || 0);
      const group = getFemaleGroupForConception(parityNo);
      const conceptionDate = parity?.conceptionDate || "";
      const conceptionDt = parseDisplayDate(conceptionDate || "");

      const aiRecords = (parity?.aiRecords || [])
        .map((rec) => ({
          aiDate: rec?.aiDate || "",
          bullNo: String(rec?.aiBullNo || rec?.bullNo || "").trim(),
          setNo: String(rec?.aiSetNo || rec?.setNo || "").trim(),
          result: String(rec?.result || "Pending").trim(),
        }))
        .filter((rec) => rec.aiDate)
        .sort((a, b) => {
          const ad = parseDisplayDate(a.aiDate);
          const bd = parseDisplayDate(b.aiDate);
          if (!ad || !bd) return 0;
          return ad.getTime() - bd.getTime();
        });

      if (!aiRecords.length) return;

      let conceivedIdx = aiRecords.findIndex((rec) => rec.result === "Conceived");
      if (conceivedIdx < 0 && conceptionDate) {
        const exactIdx = aiRecords.findIndex((rec) => rec.aiDate === conceptionDate);
        if (exactIdx >= 0) conceivedIdx = exactIdx;
      }
      if (conceivedIdx < 0 && conceptionDt) {
        let latestIdx = -1;
        aiRecords.forEach((rec, idx) => {
          const dt = parseDisplayDate(rec.aiDate);
          if (dt && dt.getTime() <= conceptionDt.getTime()) latestIdx = idx;
        });
        if (latestIdx >= 0) conceivedIdx = latestIdx;
      }

      const bullAttemptCounter = new Map();
      aiRecords.forEach((rec, idx) => {
        const bullKey = `${normKey(rec.bullNo)}__${normKey(rec.setNo)}`;
        const bullAiNo = (bullAttemptCounter.get(bullKey) || 0) + 1;
        bullAttemptCounter.set(bullKey, bullAiNo);

        rows.push({
          femaleId: animal.id,
          femaleTag,
          parityNo,
          group,
          aiNo: idx + 1,
          bullAiNo,
          aiDate: rec.aiDate,
          bullNo: rec.bullNo,
          setNo: rec.setNo,
          result: idx === conceivedIdx ? "Conceived" : rec.result,
          conceptionDate: idx === conceivedIdx ? (conceptionDate || rec.aiDate) : "",
        });
      });
    });
  });

  return rows.sort((a, b) => {
    const ad = parseDisplayDate(a.aiDate);
    const bd = parseDisplayDate(b.aiDate);
    if (!ad || !bd) return 0;
    return ad.getTime() - bd.getTime();
  });
}

function matchesBullRecord(aiRow, bullAnimal) {
  if (!aiRow || !bullAnimal) return false;
  const rowBull = normKey(aiRow?.bullNo);
  const rowSet = normKey(aiRow?.setNo);
  const bullTag = normKey(bullAnimal?.tagNo);
  const bullSet = normKey(bullAnimal?.breedingSet);
  if (!rowBull || !bullTag) return false;
  if (rowBull !== bullTag) return false;
  if (rowSet && bullSet) return rowSet === bullSet;
  return true;
}

function getBullAIStats(aiRows) {
  const totalAI = aiRows.length;
  const conceived = aiRows.filter((r) => r.result === "Conceived").length;
  const negative = aiRows.filter((r) => r.result === "Negative").length;
  const pending = aiRows.filter((r) => r.result === "Pending").length;
  const crPct = totalAI ? ((conceived / totalAI) * 100).toFixed(2) : "0.00";

  const femaleParityMap = new Map();
  aiRows.forEach((row) => {
    const key = `${normKey(row?.femaleTag)}__${normKey(row?.parityNo)}`;
    if (!femaleParityMap.has(key)) femaleParityMap.set(key, []);
    femaleParityMap.get(key).push(row);
  });

  let femalesServed = 0;
  let firstAttemptConceived = 0;

  femaleParityMap.forEach((rows) => {
    const sortedRows = [...rows].sort((a, b) => {
      const ad = parseDisplayDate(a?.aiDate);
      const bd = parseDisplayDate(b?.aiDate);
      if (!ad || !bd) return 0;
      return ad.getTime() - bd.getTime();
    });
    if (!sortedRows.length) return;
    femalesServed += 1;
    if (sortedRows[0]?.result === "Conceived") firstAttemptConceived += 1;
  });

  const firstServiceConceptionRate = femalesServed
    ? ((firstAttemptConceived / femalesServed) * 100).toFixed(2)
    : "0.00";

  return {
    totalAI,
    conceived,
    negative,
    pending,
    crPct,
    femalesServed,
    firstAttemptConceived,
    firstServiceConceptionRate,
  };
}

function monthLabelFromIndex(idx) {
  return ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][idx] || "";
}

function getFinancialYearOptions(animals) {
  const years = new Set();
  (animals || []).forEach((a) => {
    const dates = [a?.dob, a?.exitDate];
    (a?.femaleDetails?.calvingParities || []).forEach((c) => dates.push(c.calvingDate));
    (a?.femaleDetails?.reproductionParities || []).forEach((p) => {
      dates.push(p.conceptionDate);
      (p.aiRecords || []).forEach((r) => dates.push(r.aiDate));
    });
    (a?.femaleDetails?.productionLactations || []).forEach((l) => {
      dates.push(l.calvingDate);
      dates.push(l.dryDate);
      (l.fridayRecords || []).forEach((r) => dates.push(r.date));
    });
    dates.forEach((d) => {
      const yr = getYearFromDisplayDate(d);
      if (yr) {
        const fyStart = (parseDisplayDate(d).getMonth() >= 3) ? yr : yr - 1;
        years.add(fyStart);
      }
    });
  });
  if (!years.size) {
    const now = new Date();
    const fyStart = now.getMonth() >= 3 ? now.getFullYear() : now.getFullYear() - 1;
    years.add(fyStart);
  }
  return [...years].sort((a,b)=>b-a).map((start)=>({ value:String(start), label:`${start}-${String(start+1).slice(-2)}` }));
}

function getCalendarYearOptions(animals) {
  const years = new Set();
  getAllAIEvents(animals).forEach((r) => {
    const yr = getYearFromDisplayDate(r.aiDate);
    if (yr) years.add(yr);
  });
  if (!years.size) years.add(new Date().getFullYear());
  return [...years].sort((a,b)=>b-a).map((y)=>({ value:String(y), label:String(y) }));
}

function buildMonthlyFinancialSummary(animals, fyStartYear) {
  const rows = [];
  for (let offset = 0; offset < 12; offset += 1) {
    const monthIndex = (3 + offset) % 12;
    const year = monthIndex >= 3 ? fyStartYear : fyStartYear + 1;
    const row = { month: monthLabelFromIndex(monthIndex), monthIndex, year, calvings:0, stillbirths:0, abortions:0, mortality:0, lactationsCompleted:0 };
    (animals || []).forEach((a) => {
      (a?.femaleDetails?.calvingParities || []).forEach((c) => {
        const dt = parseDisplayDate(c.calvingDate || "");
        if (!dt || dt.getFullYear() !== year || dt.getMonth() !== monthIndex) return;
        if ((c.calvingOutcome || "Normal calving") === "Normal calving") row.calvings += 1;
        if (c.calvingOutcome === "Stillbirth") row.stillbirths += 1;
        if (c.calvingOutcome === "Abortion") row.abortions += 1;
      });
      if (isArchivedAnimal(a)) {
        const dt = parseDisplayDate(a.exitDate || "");
        if (dt && dt.getFullYear() === year && dt.getMonth() === monthIndex) row.mortality += 1;
      }
      (a?.femaleDetails?.productionLactations || []).forEach((l) => {
        const dt = parseDisplayDate(l.dryDate || "");
        if (dt && dt.getFullYear() === year && dt.getMonth() === monthIndex) row.lactationsCompleted += 1;
      });
    });
    rows.push(row);
  }
  return rows;
}


function getFinancialMonthYear(fyStartYear, monthLabel) {
  const monthMap = { Apr: 3, May: 4, Jun: 5, Jul: 6, Aug: 7, Sep: 8, Oct: 9, Nov: 10, Dec: 11, Jan: 0, Feb: 1, Mar: 2 };
  const monthIndex = monthMap[monthLabel];
  if (monthIndex === undefined) return null;
  const year = monthIndex >= 3 ? fyStartYear : fyStartYear + 1;
  return { monthIndex, year };
}

function ageInMonthsBetween(startStr, endStr) {
  const start = parseDisplayDate(startStr);
  const end = parseDisplayDate(endStr);
  if (!start || !end) return "";
  const months = (end.getFullYear() - start.getFullYear()) * 12 + (end.getMonth() - start.getMonth()) - (end.getDate() < start.getDate() ? 1 : 0);
  return String(Math.max(0, months));
}

function buildMonthlyEventDetails(animals, fyStartYear, monthLabel, type) {
  const info = getFinancialMonthYear(fyStartYear, monthLabel);
  if (!info) return [];
  const { monthIndex, year } = info;
  const out = [];

  (animals || []).forEach((animal) => {
    if (animal?.category !== "Female" && type !== "mortality") return;

    if (type === "calvings") {
      (animal?.femaleDetails?.calvingParities || []).forEach((c) => {
        const dt = parseDisplayDate(c.calvingDate || "");
        if (!dt || dt.getFullYear() !== year || dt.getMonth() !== monthIndex) return;
        if ((c.calvingOutcome || "Normal calving") !== "Normal calving") return;
        const metrics = computeCalvingMetrics(animal, c.parityNo);
        out.push({
          tagNo: animal.tagNo || "",
          parityNo: String(c.parityNo || ""),
          calvingDate: c.calvingDate || "",
          calfSex: c.calfSex || "",
          calfTag: c.calfTag || "",
          calfSire: c.calfSire || getCalfSireForCalving(animal, c.parityNo) || "",
          afc: Number(c.parityNo) === 1 ? (metrics.afc ?? "") : "",
          sp: Number(c.parityNo) >= 2 ? (metrics.servicePeriod ?? "") : "",
          ci: Number(c.parityNo) >= 2 ? (metrics.calvingInterval ?? "") : "",
        });
      });
    }

    if (type === "stillbirths") {
      (animal?.femaleDetails?.calvingParities || []).forEach((c) => {
        const dt = parseDisplayDate(c.calvingDate || "");
        if (!dt || dt.getFullYear() !== year || dt.getMonth() !== monthIndex) return;
        if (c.calvingOutcome !== "Stillbirth") return;
        out.push({
          tagNo: animal.tagNo || "",
          stillbirthDate: c.calvingDate || "",
          calfSire: c.calfSire || getCalfSireForCalving(animal, c.parityNo) || "",
        });
      });
    }

    if (type === "abortions") {
      (animal?.femaleDetails?.calvingParities || []).forEach((c) => {
        const dt = parseDisplayDate(c.calvingDate || "");
        if (!dt || dt.getFullYear() !== year || dt.getMonth() !== monthIndex) return;
        if (c.calvingOutcome !== "Abortion") return;
        const repro = getReproParityByNo(animal, Number(c.parityNo) - 1);
        out.push({
          tagNo: animal.tagNo || "",
          conceptionDate: repro?.conceptionDate || "",
          abortionDate: c.calvingDate || "",
          calfSire: c.calfSire || getCalfSireForCalving(animal, c.parityNo) || "",
        });
      });
    }

    if (type === "lactationsCompleted") {
      (animal?.femaleDetails?.productionLactations || []).forEach((l) => {
        const dt = parseDisplayDate(l.dryDate || "");
        if (!dt || dt.getFullYear() !== year || dt.getMonth() !== monthIndex) return;
        const metrics = computeProductionMetrics(l);
        out.push({
          tagNo: animal.tagNo || "",
          parityNo: String(l.parityNo || ""),
          dryDate: l.dryDate || "",
          lactationLength: metrics.lactationLength || "",
          tlmy: l.entryMode === "Manual" ? (l.manualSummary.totalLactationMilk || "") : Number(metrics.totalLactationMilk || 0).toFixed(1),
          slmy: l.entryMode === "Manual" ? (l.manualSummary.standardLactationMilk || "") : Number(metrics.standardLactationMilk || 0).toFixed(1),
          peakYield: l.entryMode === "Manual" ? (l.manualSummary.peakYield || "") : Number(metrics.peakYield || 0).toFixed(1),
        });
      });
    }
  });

  if (type === "mortality") {
    (animals || []).forEach((animal) => {
      if (!isArchivedAnimal(animal)) return;
      const dt = parseDisplayDate(animal.exitDate || "");
      if (!dt || dt.getFullYear() !== year || dt.getMonth() !== monthIndex) return;
      out.push({
        tagNo: animal.tagNo || "",
        dob: animal.dob || "",
        deathDate: animal.exitDate || "",
        ageAtDeathMonths: ageInMonthsBetween(animal.dob || "", animal.exitDate || ""),
        cause: animal.exitReason || "",
      });
    });
  }

  return out.sort((a, b) => String(a.tagNo).localeCompare(String(b.tagNo), undefined, { numeric: true, sensitivity: "base" }));
}

function SummaryDetailTable({ detailType, rows, monthLabel, financialYearLabel, onClose }) {
  const titleMap = {
    calvings: "Calvings",
    stillbirths: "Stillbirths",
    abortions: "Abortions",
    mortality: "Mortality",
    lactationsCompleted: "Lactations Completed",
  };
  const title = titleMap[detailType] || "Details";

  return (
    <div className="mt-5 rounded-2xl border border-emerald-100 bg-white p-4">
      <div className="mb-3 flex items-center justify-between">
        <div className="text-xl font-semibold text-emerald-900">{title} · {monthLabel} · FY {financialYearLabel}</div>
        <button className="rounded-xl border border-emerald-300 bg-white px-3 py-2 text-sm text-emerald-800 hover:bg-emerald-50" onClick={onClose}>Close</button>
      </div>
      <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70 p-1">
        {detailType === "calvings" && (
          <table className="min-w-full border-collapse text-sm">
            <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Tag Number","Parity","Date of calving","Sex of calf","Tag Number of calf","Sire of calf","AFC (days)","Service period","Calving interval"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
            <tbody>{rows.map((r, i)=><tr key={i}><td className="border border-emerald-100 px-2 py-2">{r.tagNo}</td><td className="border border-emerald-100 px-2 py-2">{r.parityNo}</td><td className="border border-emerald-100 px-2 py-2">{r.calvingDate}</td><td className="border border-emerald-100 px-2 py-2">{r.calfSex}</td><td className="border border-emerald-100 px-2 py-2">{r.calfTag}</td><td className="border border-emerald-100 px-2 py-2">{r.calfSire}</td><td className="border border-emerald-100 px-2 py-2">{r.afc}</td><td className="border border-emerald-100 px-2 py-2">{r.sp}</td><td className="border border-emerald-100 px-2 py-2">{r.ci}</td></tr>)}</tbody>
          </table>
        )}
        {detailType === "stillbirths" && (
          <table className="min-w-full border-collapse text-sm">
            <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Tag Number","Date of stillbirth","Sire of calf"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
            <tbody>{rows.map((r, i)=><tr key={i}><td className="border border-emerald-100 px-2 py-2">{r.tagNo}</td><td className="border border-emerald-100 px-2 py-2">{r.stillbirthDate}</td><td className="border border-emerald-100 px-2 py-2">{r.calfSire}</td></tr>)}</tbody>
          </table>
        )}
        {detailType === "abortions" && (
          <table className="min-w-full border-collapse text-sm">
            <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Tag Number","Date of conception","Date of abortion","Sire of calf"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
            <tbody>{rows.map((r, i)=><tr key={i}><td className="border border-emerald-100 px-2 py-2">{r.tagNo}</td><td className="border border-emerald-100 px-2 py-2">{r.conceptionDate}</td><td className="border border-emerald-100 px-2 py-2">{r.abortionDate}</td><td className="border border-emerald-100 px-2 py-2">{r.calfSire}</td></tr>)}</tbody>
          </table>
        )}
        {detailType === "mortality" && (
          <table className="min-w-full border-collapse text-sm">
            <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Tag Number","Date of Birth","Date of death","Age at which died (months)","Cause of death"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
            <tbody>{rows.map((r, i)=><tr key={i}><td className="border border-emerald-100 px-2 py-2">{r.tagNo}</td><td className="border border-emerald-100 px-2 py-2">{r.dob}</td><td className="border border-emerald-100 px-2 py-2">{r.deathDate}</td><td className="border border-emerald-100 px-2 py-2">{r.ageAtDeathMonths}</td><td className="border border-emerald-100 px-2 py-2">{r.cause}</td></tr>)}</tbody>
          </table>
        )}
        {detailType === "lactationsCompleted" && (
          <table className="min-w-full border-collapse text-sm">
            <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Tag Number","Current Parity","Date of Drying","Lactation length (days)","Total Lactation milk yield (kg)","Standard lactation Milk yield (kg)","Peak Yield (Kg)"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
            <tbody>{rows.map((r, i)=><tr key={i}><td className="border border-emerald-100 px-2 py-2">{r.tagNo}</td><td className="border border-emerald-100 px-2 py-2">{r.parityNo}</td><td className="border border-emerald-100 px-2 py-2">{r.dryDate}</td><td className="border border-emerald-100 px-2 py-2">{r.lactationLength}</td><td className="border border-emerald-100 px-2 py-2">{r.tlmy}</td><td className="border border-emerald-100 px-2 py-2">{r.slmy}</td><td className="border border-emerald-100 px-2 py-2">{r.peakYield}</td></tr>)}</tbody>
          </table>
        )}
      </div>
      {rows.length === 0 && <div className="mt-3 text-sm text-slate-500">No animal records found for this month and section.</div>}
    </div>
  );
}

function buildMonthlyConceptionSummary(aiRows, calYear) {
  return Array.from({ length: 12 }, (_, idx) => {
    const totalAI = (aiRows || []).filter((r) => getYearFromDisplayDate(r.aiDate) === calYear && getMonthIndexFromDisplayDate(r.aiDate) === idx).length;
    const conceived = (aiRows || []).filter((r) => r.result === "Conceived" && getYearFromDisplayDate(r.conceptionDate || r.aiDate) === calYear && getMonthIndexFromDisplayDate(r.conceptionDate || r.aiDate) === idx).length;
    return { month: monthLabelFromIndex(idx), totalAI, conceived, crPct: totalAI ? ((conceived / totalAI) * 100).toFixed(2) : "0.00" };
  });
}

function buildMonthlyConceptionDetailRows(animals, aiRows, calYear, monthLabel) {
  const monthIdx = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"].indexOf(monthLabel);
  if (monthIdx < 0) return [];

  const animalMap = new Map((animals || []).map((animal) => [animal.id, animal]));

  const rowsByFemaleParity = new Map();
  (aiRows || []).forEach((row) => {
    const femaleId = row?.femaleId;
    if (!femaleId) return;
    const key = `${femaleId}__${Number(row?.parityNo || 0)}`;
    if (!rowsByFemaleParity.has(key)) rowsByFemaleParity.set(key, []);
    rowsByFemaleParity.get(key).push(row);
  });

  rowsByFemaleParity.forEach((rows) => {
    rows.sort((a, b) => {
      const ad = parseDisplayDate(a.aiDate);
      const bd = parseDisplayDate(b.aiDate);
      if (ad && bd && ad.getTime() !== bd.getTime()) return ad.getTime() - bd.getTime();
      return Number(a.aiNo || 0) - Number(b.aiNo || 0);
    });
  });

  return (aiRows || [])
    .filter((row) => getYearFromDisplayDate(row.aiDate) === calYear && getMonthIndexFromDisplayDate(row.aiDate) === monthIdx)
    .map((row) => {
      const animal = animalMap.get(row.femaleId);
      const parityNo = Number(row.parityNo || 0);
      const parityKey = `${row.femaleId}__${parityNo}`;
      const currentParityRows = rowsByFemaleParity.get(parityKey) || [];
      const parityAIIndex = currentParityRows.findIndex((r) => r.aiDate === row.aiDate && Number(r.aiNo || 0) === Number(row.aiNo || 0));
      const parityCalvingDate = parityNo > 0 ? getCalvingDateForParity(animal, parityNo) : "";
      return {
        tagNo: row.femaleTag || animal?.tagNo || "",
        lastCalvingDate: parityCalvingDate || "—",
        totalAISoFar: parityAIIndex >= 0 ? parityAIIndex + 1 : row.aiNo || "",
        bullUsed: [row.bullNo || "", row.setNo ? `Set ${row.setNo}` : ""].filter(Boolean).join(" / ") || "—",
        currentAIDate: row.aiDate || "",
        inseminationResult: row.result === "Conceived" ? "Conceived" : "Not-conceived",
      };
    })
    .sort((a, b) => {
      const ad = parseDisplayDate(a.currentAIDate);
      const bd = parseDisplayDate(b.currentAIDate);
      if (!ad || !bd) return String(a.tagNo).localeCompare(String(b.tagNo), undefined, { numeric: true, sensitivity: "base" });
      if (ad.getTime() !== bd.getTime()) return ad.getTime() - bd.getTime();
      return String(a.tagNo).localeCompare(String(b.tagNo), undefined, { numeric: true, sensitivity: "base" });
    });
}

function buildQuarterWiseConceptionSummary(aiRows, calYear) {
  const quarters = [
    { label: "Jan-Mar", months: [0, 1, 2] },
    { label: "Apr-Jun", months: [3, 4, 5] },
    { label: "Jul-Sep", months: [6, 7, 8] },
    { label: "Oct-Dec", months: [9, 10, 11] },
  ];
  return quarters.map((q) => {
    const totalAI = (aiRows || []).filter((r) => getYearFromDisplayDate(r.aiDate) === calYear && q.months.includes(getMonthIndexFromDisplayDate(r.aiDate))).length;
    const conceived = (aiRows || []).filter((r) => r.result === "Conceived" && getYearFromDisplayDate(r.conceptionDate || r.aiDate) === calYear && q.months.includes(getMonthIndexFromDisplayDate(r.conceptionDate || r.aiDate))).length;
    return { quarter: q.label, totalAI, conceived, crPct: totalAI ? ((conceived / totalAI) * 100).toFixed(2) : "0.00" };
  });
}

function buildBullWiseConceptionSummary(aiRows, calYear) {
  const map = new Map();
  (aiRows || []).forEach((row) => {
    if (getYearFromDisplayDate(row.aiDate) !== calYear) return;
    const key = `${normKey(row.bullNo)}__${normKey(row.setNo)}`;
    if (!map.has(key)) map.set(key, { bullNo: row.bullNo || "", setNo: row.setNo || "", totalAI: 0, conceived: 0 });
    const rec = map.get(key);
    rec.totalAI += 1;
    if (row.result === "Conceived" && getYearFromDisplayDate(row.conceptionDate || row.aiDate) === calYear) rec.conceived += 1;
  });
  return [...map.values()]
    .map((r) => ({ ...r, crPct: r.totalAI ? ((r.conceived / r.totalAI) * 100).toFixed(2) : "0.00" }))
    .sort((a, b) => String(a.bullNo).localeCompare(String(b.bullNo), undefined, { numeric: true, sensitivity: "base" }));
}

function buildFemaleConceptionByNthAI(aiRows, calYear) {
  const base = () => ({ ai: 0, conceived: 0, crPct: "0.00" });
  const out = {
    Heifer: { 1: base(), 2: base(), 3: base(), 4: base() },
    "Milk+ dry": { 1: base(), 2: base(), 3: base(), 4: base() },
  };
  (aiRows || []).forEach((r) => {
    if (getYearFromDisplayDate(r.aiDate) !== calYear) return;
    const grp = r.group === "Heifer" ? "Heifer" : "Milk+ dry";
    const nth = r.aiNo >= 4 ? 4 : r.aiNo;
    out[grp][nth].ai += 1;
    if (r.result === "Conceived" && getYearFromDisplayDate(r.conceptionDate || r.aiDate) === calYear) out[grp][nth].conceived += 1;
  });
  Object.values(out).forEach((groupObj) => {
    Object.values(groupObj).forEach((slot) => {
      slot.crPct = slot.ai ? ((slot.conceived / slot.ai) * 100).toFixed(2) : "0.00";
    });
  });
  return out;
}

function computeCalvingMetrics(animal, calvingParityNo) {
  const p = Number(calvingParityNo);
  const currentCalving = getCalvingDateForParity(animal, p);
  const previousCalving = getCalvingDateForParity(animal, p - 1);
  const previousRepro = getReproParityByNo(animal, p - 1);
  let afc = null;
  if (p === 1 && animal?.dob && currentCalving) afc = daysBetween(animal.dob, currentCalving);
  let gestationPeriod = null;
  if (previousRepro?.conceptionDate && currentCalving) gestationPeriod = daysBetween(previousRepro.conceptionDate, currentCalving);
  let servicePeriod = null;
  if (p >= 2 && previousCalving && previousRepro?.conceptionDate) servicePeriod = daysBetween(previousCalving, previousRepro.conceptionDate);
  let calvingInterval = null;
  if (p >= 2 && previousCalving && currentCalving) calvingInterval = daysBetween(previousCalving, currentCalving);
  return { afc, gestationPeriod, servicePeriod, calvingInterval };
}

function computeReproSummary(animal, parity) {
  if (!animal || !parity) return { parityLabel: "Heifer stage", lastAIDate: "", services: 0 };
  const parityNo = Number(parity.parityNo);
  const aiRecords = sortAIRecords(parity.aiRecords || []);
  const lastAIDate = aiRecords.length ? aiRecords[aiRecords.length - 1].aiDate : "";
  return { parityLabel: parityNo === 0 ? "Heifer stage" : `Parity ${parityNo}`, lastAIDate, services: aiRecords.length };
}

function computeProductionMetrics(lactation) {
  if (!lactation) return { lactationLength: 0, totalLactationMilk: 0, standardLactationMilk: 0, peakYield: 0 };
  const calvingDate = lactation.calvingDate || "";
  const dryDate = lactation.dryDate || "";
  const lactationLength = calvingDate && dryDate ? daysBetween(calvingDate, dryDate) + 1 : 0;

  if (lactation.entryMode === "Manual") {
    return {
      lactationLength,
      totalLactationMilk: Number(lactation.manualSummary.totalLactationMilk || 0),
      standardLactationMilk: Number(lactation.manualSummary.standardLactationMilk || 0),
      peakYield: Number(lactation.manualSummary.peakYield || 0),
    };
  }

  const records = [...(lactation.fridayRecords || [])].filter((r) => r.date).sort((a, b) => {
    const ad = parseDisplayDate(a.date);
    const bd = parseDisplayDate(b.date);
    if (!ad || !bd) return 0;
    return ad.getTime() - bd.getTime();
  });

  const firstFriday = firstRecordableFriday(calvingDate);
  let total = 0;
  let standard = 0;
  let peak = 0;
  let usedDays = 0;
  let standardUsed = 0;
  const hardLength = lactationLength > 0 ? lactationLength : Infinity;

  records.forEach((r, index) => {
    const milk = Number(r.totalDailyYield || 0);
    peak = Math.max(peak, milk);
    const fullBlock = index === 0 && firstFriday && r.date === firstFriday ? daysBetween(calvingDate, firstFriday) + 7 : 7;
    const applied = Math.max(0, Math.min(fullBlock, hardLength - usedDays));
    usedDays += applied;
    total += milk * applied;
    const standardApplied = Math.max(0, Math.min(applied, 305 - standardUsed));
    standardUsed += standardApplied;
    standard += milk * standardApplied;
  });

  return { lactationLength, totalLactationMilk: total, standardLactationMilk: standard, peakYield: peak };
}

function getMonthlyMilkSplit(lactation) {
  if (!lactation || lactation.entryMode !== "Friday Records") return [];
  const calvingDate = lactation.calvingDate || "";
  const dryDate = lactation.dryDate || "";
  const calving = parseDisplayDate(calvingDate);
  if (!calving) return [];

  const records = [...(lactation.fridayRecords || [])].filter((r) => r.date).sort((a, b) => {
    const ad = parseDisplayDate(a.date);
    const bd = parseDisplayDate(b.date);
    if (!ad || !bd) return 0;
    return ad.getTime() - bd.getTime();
  });
  if (!records.length) return [];

  const firstFriday = firstRecordableFriday(calvingDate);
  const lactationLength = calvingDate && dryDate ? daysBetween(calvingDate, dryDate) + 1 : Infinity;
  const monthMap = new Map();
  let usedDays = 0;

  records.forEach((r, index) => {
    const milk = Number(r.totalDailyYield || 0);
    const fullBlock = index === 0 && firstFriday && r.date === firstFriday ? daysBetween(calvingDate, firstFriday) + 7 : 7;
    const applied = Math.max(0, Math.min(fullBlock, lactationLength - usedDays));
    if (applied <= 0) return;
    const blockStart = parseDisplayDate(index === 0 && firstFriday && r.date === firstFriday ? calvingDate : r.date);
    if (!blockStart) return;

    for (let dayOffset = 0; dayOffset < applied; dayOffset += 1) {
      const d = new Date(blockStart);
      d.setDate(d.getDate() + dayOffset);
      const key = `${d.toLocaleString("en-US", { month: "long" })} ${d.getFullYear()}`;
      const existing = monthMap.get(key) || { month: key, milkYield: 0 };
      existing.milkYield += milk;
      monthMap.set(key, existing);
    }

    usedDays += applied;
  });

  return Array.from(monthMap.values()).map((row) => ({ ...row, milkYield: Number(row.milkYield.toFixed(1)) }));
}

function computeHistoryRows(animal) {
  const rows = [];
  for (let p = 0; p <= 10; p += 1) {
    const repro = getReproParityByNo(animal, p);
    const calving = animal?.femaleDetails?.calvingParities?.find((c) => Number(c.parityNo) === p) || null;
    const lactation = animal?.femaleDetails?.productionLactations?.find((l) => Number(l.parityNo) === p) || null;
    const prod = lactation ? computeProductionMetrics(lactation) : null;
    const aiRecords = sortAIRecords(repro?.aiRecords || []);
    const firstAI = aiRecords[0]?.aiDate || "";
    const conceivedAI = getConceivedAIRecord(repro);
    const bullNo = formatBullSet(conceivedAI || aiRecords[aiRecords.length - 1]);
    const totalAI = aiRecords.length ? String(aiRecords.length) : "";
    const calfTag = calving?.calfTag || "";
    const currentCalvingDate = getCalvingDateForParity(animal, p);
    const nextCalvingDate = getCalvingDateForParity(animal, p + 1);
    const rowServicePeriod = p >= 1 && currentCalvingDate && repro?.conceptionDate ? String(daysBetween(currentCalvingDate, repro.conceptionDate)) : "";
    const rowCalvingInterval = p >= 1 && currentCalvingDate && nextCalvingDate ? String(daysBetween(currentCalvingDate, nextCalvingDate)) : "";
    const metrics = p >= 1 ? computeCalvingMetrics(animal, p) : { afc: null, gestationPeriod: null };

    rows.push({
      parity: String(p),
      dateCalved: calving?.calvingDate || "",
      gp: metrics.gestationPeriod === null ? "" : String(metrics.gestationPeriod),
      sexOfCalf: calving?.calvingOutcome === "Normal calving" ? calving?.calfSex || "" : calving?.calvingOutcome || "",
      calfTag,
      firstAI,
      conceptionDate: repro?.conceptionDate || "",
      bullNo,
      totalAI,
      dryDate: lactation?.dryDate || "",
      tlmy: lactation ? (lactation.entryMode === "Manual" ? lactation.manualSummary.totalLactationMilk || "" : prod ? String(prod.totalLactationMilk.toFixed(1)) : "") : "",
      slmy: lactation ? (lactation.entryMode === "Manual" ? lactation.manualSummary.standardLactationMilk || "" : prod ? String(prod.standardLactationMilk.toFixed(1)) : "") : "",
      ll: lactation && lactation.dryDate && prod ? String(prod.lactationLength) : "",
      py: lactation ? (lactation.entryMode === "Manual" ? lactation.manualSummary.peakYield || "" : prod ? String(prod.peakYield.toFixed(1)) : "") : "",
      sp: rowServicePeriod,
      ci: rowCalvingInterval,
      fat: "",
      snf: "",
      ts: "",
    });
  }
  return rows;
}

function getDamRecordRowsForMale(animal, animals) {
  if (!animal || animal.category !== "Male") return null;
  const damTag = String(animal?.maleDetails?.pedigree?.dam || "").trim();
  if (!damTag) return null;
  const dam = (animals || []).find((a) => a?.category === "Female" && [a?.tagNo, a?.id].map((v) => String(v || "").trim()).includes(damTag));
  if (!dam) return null;

  const historyRows = computeHistoryRows(dam);
  const afcValue = computeCalvingMetrics(dam, 1).afc;
  const byParity = (parityNo, key) => historyRows.find((row) => Number(row.parity) === parityNo)?.[key] || "";

  return {
    damTag: dam.tagNo || damTag,
    tlmy: Array.from({ length: 10 }, (_, idx) => byParity(idx + 1, "tlmy")),
    slmy: Array.from({ length: 10 }, (_, idx) => byParity(idx + 1, "slmy")),
    py: Array.from({ length: 10 }, (_, idx) => byParity(idx + 1, "py")),
    sp: Array.from({ length: 10 }, (_, idx) => byParity(idx + 1, "sp")),
    ci: Array.from({ length: 10 }, (_, idx) => byParity(idx + 1, "ci")),
    afc: afcValue == null ? "" : String(afcValue),
  };
}

function exportHistoryPdf(animal) {
  if (!animal) return;
  const full = withDefaults(animal);
  const rows = computeHistoryRows(full);
  const doc = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });

  doc.setFontSize(14);
  doc.text("BUFFALO HISTORY SHEET", 148, 12, { align: "center" });
  doc.setFontSize(10);
  doc.text("ICAR-CENTRAL INSTITUTE FOR RESEARCH ON BUFFALOES", 148, 18, { align: "center" });
  doc.text("SUB-CAMPUS, NABHA PUNJAB 147201", 148, 23, { align: "center" });
  doc.setFontSize(9);
  doc.text(`Animal No.: ${full.tagNo || ""}`, 14, 32);
  doc.text(`Date of Birth: ${full.dob || ""}`, 70, 32);
  doc.text(`AFC (days): ${computeCalvingMetrics(full, 1).afc ?? ""}`, 120, 32);
  doc.text(`Reason for culling: ${full.femaleDetails.historyMeta.reasonForCulling || ""}`, 165, 32);
  doc.text(`Book Value: ${full.femaleDetails.historyMeta.bookValue || ""}`, 235, 32);

  autoTable(doc, {
    startY: 36,
    styles: { fontSize: 6.5, cellPadding: 1.2, overflow: "linebreak" },
    headStyles: { fillColor: [220, 245, 232], textColor: 20, fontStyle: "bold" },
    theme: "grid",
    head: [["Parity", "Date Calved", "GP", "Sex of Calf", "Tag No. of Calf", "Date of 1st A.I", "Date of Conception", "Bull No./Set No.", "Total no. of AI", "Dry Date", "TLMY", "SLMY", "LL", "PY", "SP", "CI", "Fat %", "SNF %", "TS %"]],
    body: rows.map((r) => [r.parity, r.dateCalved, r.gp, r.sexOfCalf, r.calfTag, r.firstAI, r.conceptionDate, r.bullNo, r.totalAI, r.dryDate, r.tlmy, r.slmy, r.ll, r.py, r.sp, r.ci, r.fat, r.snf, r.ts]),
    margin: { left: 8, right: 8 },
  });

  doc.save(`buffalo-history-sheet-${full.tagNo || "animal"}.pdf`);
}

function exportBreedingBullHistoryPdf(animal, options = {}) {
  if (!animal) return;
  const full = withDefaults(animal);
  const doc = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 10;
  const lineGap = 5;

  const diseaseRows = (full.maleDetails?.diseaseTests || []).map((row) => [
    row?.testDate || "",
    row?.testName || "",
    row?.result || "",
    row?.remarks || "",
  ]);

  const femaleProgenies = (options.femaleProgenies || []).map((d) => [
    d?.tagNo || "",
    d?.dob || "",
  ]);

  const daughterProductionRows = (options.femaleProgenies || []).map((d) => {
    const lactations = d?.femaleDetails?.productionLactations || [];
    const latest = lactations.length ? lactations[lactations.length - 1] : null;
    const metrics = latest ? computeProductionMetrics(latest) : { totalLactationMilk: 0, standardLactationMilk: 0, peakYield: 0 };
    return [
      d?.tagNo || "",
      getFemaleLifecycle(d) || "",
      String((d?.femaleDetails?.calvingParities || []).filter((p) => p?.calvingDate).length || ""),
      latest ? metrics.totalLactationMilk.toFixed(1) : "",
      latest ? metrics.standardLactationMilk.toFixed(1) : "",
      latest ? metrics.peakYield.toFixed(1) : "",
    ];
  });

  const daughterReproductionRows = (options.femaleProgenies || []).map((d) => {
    const calvingParities = (d?.femaleDetails?.calvingParities || []).filter((p) => p?.calvingDate).sort((a, b) => Number(a?.parityNo) - Number(b?.parityNo));
    const afc = computeCalvingMetrics(d, 1).afc ?? "";
    const servicePeriods = calvingParities.map((cp) => computeCalvingMetrics(d, cp.parityNo).servicePeriod).filter((v) => v !== null && v !== undefined && v !== "").join(", ");
    const calvingIntervals = calvingParities.map((cp) => computeCalvingMetrics(d, cp.parityNo).calvingInterval).filter((v) => v !== null && v !== undefined && v !== "").join(", ");
    return [d?.tagNo || "", String(afc), servicePeriods, calvingIntervals];
  });

  const bullAIStats = options.selectedBullAIStats || {};
  const bullAIEvents = (options.selectedBullAIEvents || []).map((row) => [
    row?.femaleTag || "",
    row?.parityNo || "",
    row?.bullAiNo || "",
    row?.aiDate || "",
    row?.setNo || "—",
    row?.result || "",
    row?.conceptionDate || "—",
  ]);

  const addTitleBlock = () => {
    doc.setFontSize(14);
    doc.text("BREEDING BULL HISTORY SHEET", pageWidth / 2, 12, { align: "center" });
    doc.setFontSize(10);
    doc.text("ICAR-CENTRAL INSTITUTE FOR RESEARCH ON BUFFALOES", pageWidth / 2, 18, { align: "center" });
    doc.text("SUB-CAMPUS, NABHA PUNJAB 147201", pageWidth / 2, 23, { align: "center" });
    doc.setFontSize(9);
    doc.text(`Bull No.: ${full.tagNo || ""}`, marginX, 31);
    doc.text(`Date of Birth: ${full.dob || ""}`, 70, 31);
    doc.text(`Breeding Set: ${full.breedingSet || ""}`, 126, 31);
    doc.text(`Sire: ${full.maleDetails?.pedigree?.sire || ""}`, 180, 31);
    doc.text(`Dam: ${full.maleDetails?.pedigree?.dam || ""}`, 235, 31);

    doc.text(`Female progenies: ${options.femaleProgenies?.length || 0}`, marginX, 36);
    doc.text(`Male progenies: ${options.maleProgenies?.length || 0}`, 70, 36);
    doc.text(`Book Value: ${full.maleDetails?.historyMeta?.bookValue || ""}`, 126, 36);
    doc.text(`Remarks: ${full.maleDetails?.historyMeta?.remarks || ""}`, 180, 36, { maxWidth: 100 });
  };

  const ensureSpace = (needed = 18) => {
    const currentY = (doc.lastAutoTable?.finalY || 40) + 6;
    if (currentY + needed > pageHeight - 10) {
      doc.addPage();
      return 14;
    }
    return currentY;
  };

  const addSection = (title, head, body, options = {}) => {
    const safeBody = body && body.length ? body : [["—"]];
    const safeHead = head && head.length ? head : [""];
    const startY = ensureSpace(options.estimatedHeight || 24);
    doc.setFontSize(11);
    doc.text(title, marginX, startY);
    autoTable(doc, {
      startY: startY + 3,
      head: [safeHead],
      body: safeBody,
      theme: "grid",
      styles: { fontSize: options.fontSize || 8, cellPadding: 1.6, overflow: "linebreak" },
      headStyles: { fillColor: [220, 245, 232], textColor: 20, fontStyle: "bold" },
      margin: { left: marginX, right: marginX },
      ...options.tableOptions,
    });
  };

  addTitleBlock();

  addSection(
    "Disease Testing",
    ["Disease test date", "Disease/test", "Result", "Remarks"],
    diseaseRows.length ? diseaseRows : [["", "", "", ""]],
    { estimatedHeight: Math.max(24, diseaseRows.length * lineGap + 16) }
  );

  addSection(
    "AI Summary",
    ["No. of AI", "No. conceived", "Negative", "Pending", "CR %", "Conceived in first attempt", "FSCR %"],
    [[
      bullAIStats.totalAI ?? 0,
      bullAIStats.conceived ?? 0,
      bullAIStats.negative ?? 0,
      bullAIStats.pending ?? 0,
      bullAIStats.crPct ?? "0.00",
      bullAIStats.firstAttemptConceived ?? 0,
      bullAIStats.firstServiceConceptionRate ?? "0.00",
    ]],
    { estimatedHeight: 24 }
  );

  addSection(
    "AI Records",
    ["Female Tag", "Conception Date"],
    bullAIEvents.length ? bullAIEvents.map((row) => [row[0], row[6]]) : [["", ""]],
    { estimatedHeight: Math.max(28, bullAIEvents.length * 5 + 16), fontSize: 8 }
  );

  addSection(
    "Female Progenies",
    ["Tag No.", "DOB"],
    femaleProgenies.length ? femaleProgenies : [["", ""]],
    { estimatedHeight: Math.max(24, femaleProgenies.length * lineGap + 16) }
  );

  addSection(
    "Performance of Daughters · Production",
    ["Daughter", "Current category", "Parity count", "Latest TLMY", "Latest SLMY", "Peak yield"],
    daughterProductionRows.length ? daughterProductionRows : [["", "", "", "", "", ""]],
    { estimatedHeight: Math.max(24, daughterProductionRows.length * lineGap + 16) }
  );

  addSection(
    "Performance of Daughters · Reproduction",
    ["Daughter", "AFC (days)", "Service periods (days)", "Calving Intervals (days)"],
    daughterReproductionRows.length ? daughterReproductionRows : [["", "", "", ""]],
    { estimatedHeight: Math.max(24, daughterReproductionRows.length * lineGap + 16) }
  );

  doc.save(`breeding-bull-history-sheet-${full.tagNo || "animal"}.pdf`);
}

function Section({ title, children }) {
  return (
    <div className="group relative overflow-hidden rounded-[30px] border border-white/70 bg-white/92 p-5 shadow-[0_24px_60px_rgba(15,23,42,0.08)] backdrop-blur-xl transition duration-300 hover:shadow-[0_28px_80px_rgba(15,23,42,0.10)] sm:p-6">
      <div className="pointer-events-none absolute inset-x-0 top-0 h-20 bg-gradient-to-r from-emerald-500/6 via-cyan-400/6 to-transparent opacity-80" />
      <div className="relative mb-4 text-xl font-semibold tracking-tight text-slate-900">{title}</div>
      <div className="relative">{children}</div>
    </div>
  );
}

function Grid({ children }) {
  return <div className="grid grid-cols-1 gap-3 md:grid-cols-3">{children}</div>;
}

function TextField({ label, value, onChange, type = "text", readOnly = false, placeholder = "" }) {
  return (
    <label className="flex flex-col gap-1.5 text-sm">
      <span className="font-medium text-slate-600">{label}</span>
      <input
        className="rounded-2xl border border-slate-200 bg-white/90 px-4 py-3 text-slate-800 shadow-sm transition duration-200 focus:border-emerald-400 focus:outline-none focus:ring-4 focus:ring-emerald-100"
        type={type}
        value={value}
        readOnly={readOnly}
        placeholder={placeholder}
        onChange={readOnly ? undefined : (e) => onChange(e.target.value)}
      />
    </label>
  );
}

function DateField({ label, value, onChange, readOnly = false }) {
  return <TextField label={label} value={value} onChange={(v) => onChange(normalizeDisplayDate(v))} readOnly={readOnly} placeholder="dd/mm/yyyy" />;
}

function SelectField({ label, value, onChange, options, disabled = false }) {
  return (
    <label className="flex flex-col gap-1.5 text-sm">
      <span className="font-medium text-slate-600">{label}</span>
      <select
        className="rounded-2xl border border-slate-200 bg-white/90 px-4 py-3 text-slate-800 shadow-sm transition duration-200 focus:border-emerald-400 focus:outline-none focus:ring-4 focus:ring-emerald-100"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        disabled={disabled}
      >
        {options.map((o) => {
          const optValue = typeof o === "object" && o !== null ? o.value : o;
          const optLabel = typeof o === "object" && o !== null ? o.label : o;
          return (
            <option key={String(optValue)} value={optValue}>
              {optLabel || "—"}
            </option>
          );
        })}
      </select>
    </label>
  );
}

function AreaField({ label, value, onChange, rows = 4, readOnly = false }) {
  return (
    <label className="flex flex-col gap-1 text-sm md:col-span-3">
      <span>{label}</span>
      <textarea className="rounded-xl border border-emerald-200 px-3 py-2 focus:border-emerald-500 focus:outline-none" rows={rows} value={value} readOnly={readOnly} onChange={readOnly ? undefined : (e) => onChange(e.target.value)} />
    </label>
  );
}

function StatCard({ title, value, onClick, hint }) {
  return (
    <button
      type="button"
      onClick={onClick}
      className={`group relative flex min-h-[150px] w-full flex-col justify-between overflow-hidden rounded-[26px] border border-white/70 bg-white/92 p-5 text-left shadow-[0_18px_45px_rgba(15,23,42,0.08)] backdrop-blur-xl transition duration-300 hover:-translate-y-1 hover:shadow-[0_24px_60px_rgba(15,23,42,0.12)] ${onClick ? "cursor-pointer" : "cursor-default"}`}
    >
      <div className="pointer-events-none absolute inset-x-0 top-0 h-16 bg-gradient-to-r from-emerald-500/8 via-cyan-400/8 to-transparent opacity-0 transition duration-300 group-hover:opacity-100" />
      <div className="relative min-h-[3.25rem] max-w-[10ch] text-[10px] font-semibold uppercase leading-5 tracking-[0.1em] text-slate-500 sm:max-w-none sm:text-[11px]">{title}</div>
      <div className="relative mt-4 text-3xl font-semibold tracking-tight text-slate-900 sm:text-[2.1rem]">{value}</div>
      {hint ? <div className="relative mt-3 text-xs font-medium text-emerald-700">{hint}</div> : null}
    </button>
  );
}

function EmptyState({ title, description, actionLabel, onAction }) {
  return (
    <div className="flex min-h-[200px] flex-col items-center justify-center rounded-[26px] border border-dashed border-slate-200 bg-[linear-gradient(180deg,rgba(255,255,255,0.95),rgba(248,250,252,0.95))] p-6 text-center shadow-[0_12px_30px_rgba(15,23,42,0.04)]">
      <div className="flex h-16 w-16 items-center justify-center rounded-[20px] bg-gradient-to-br from-slate-900 to-slate-700 text-xl text-white shadow-lg ring-8 ring-slate-100">◎</div>
      <div className="mt-5 text-lg font-semibold tracking-tight text-slate-900">{title}</div>
      <div className="mt-2 max-w-sm text-sm leading-6 text-slate-500">{description}</div>
      {actionLabel && onAction ? (
        <button
          className="mt-5 rounded-2xl bg-gradient-to-r from-emerald-500 to-cyan-500 px-4 py-3 font-medium text-white shadow-lg transition duration-200 hover:scale-[1.01] hover:opacity-95"
          onClick={onAction}
        >
          {actionLabel}
        </button>
      ) : null}
    </div>
  );
}

function ProgressMetric({ label, value, tone = "emerald" }) {
  const safe = Math.max(0, Math.min(100, Number(value) || 0));
  const tones = {
    emerald: "from-emerald-400 to-emerald-500",
    cyan: "from-cyan-400 to-cyan-500",
    amber: "from-amber-400 to-orange-400",
    violet: "from-violet-400 to-indigo-400",
  };
  return (
    <div className="rounded-[24px] border border-white/70 bg-white/88 p-5 shadow-[0_14px_30px_rgba(15,23,42,0.07)]">
      <div className="flex items-center justify-between">
        <div className="text-sm font-medium text-slate-600">{label}</div>
        <div className="text-sm font-semibold text-slate-900">{safe.toFixed(0)}%</div>
      </div>
      <div className="mt-4 h-2 overflow-hidden rounded-full bg-slate-100">
        <div className={`h-full rounded-full bg-gradient-to-r ${tones[tone] || tones.emerald}`} style={{ width: `${safe}%` }} />
      </div>
    </div>
  );
}

function SparkBars({ title, data, labels = [] }) {
  const max = Math.max(1, ...(data || [0]));
  return (
    <div className="rounded-[28px] border border-white/70 bg-white/90 p-5 shadow-[0_18px_45px_rgba(15,23,42,0.08)] backdrop-blur-xl">
      <div className="mb-4 flex items-center justify-between">
        <div className="text-lg font-semibold tracking-tight text-slate-900">{title}</div>
        <div className="text-xs uppercase tracking-[0.18em] text-slate-400">Live</div>
      </div>
      <div className="flex h-48 items-end gap-3">
        {(data || []).map((value, idx) => (
          <div key={`${title}-${idx}`} className="flex flex-1 flex-col items-center gap-2">
            <div className="flex h-40 w-full items-end">
              <div
                className="w-full rounded-t-2xl bg-gradient-to-t from-emerald-500 to-cyan-400 shadow-md"
                style={{ height: `${Math.max(8, (Number(value || 0) / max) * 100)}%` }}
              />
            </div>
            <div className="text-xs font-medium text-slate-500">{labels[idx] || idx + 1}</div>
          </div>
        ))}
      </div>
    </div>
  );
}

function MiniInsight({ title, subtitle, value, tone = "emerald" }) {
  const accents = {
    emerald: "bg-emerald-50 text-emerald-700",
    cyan: "bg-cyan-50 text-cyan-700",
    amber: "bg-amber-50 text-amber-700",
    violet: "bg-violet-50 text-violet-700",
  };
  return (
    <div className="rounded-[24px] border border-white/70 bg-white/92 p-5 shadow-[0_14px_30px_rgba(15,23,42,0.07)] transition duration-300 hover:-translate-y-0.5 hover:shadow-[0_18px_40px_rgba(15,23,42,0.09)]">
      <div className="flex items-start justify-between gap-3">
        <div>
          <div className="text-sm font-medium text-slate-500">{title}</div>
          <div className="mt-1 text-2xl font-semibold tracking-tight text-slate-900">{value}</div>
        </div>
        <div className={`rounded-2xl px-3 py-2 text-xs font-semibold ${accents[tone] || accents.emerald}`}>{subtitle}</div>
      </div>
    </div>
  );
}



function getCurrentFemaleReproParity(animal) {
  if (!animal || animal.category !== "Female") return null;
  const normalCalvings = (animal?.femaleDetails?.calvingParities || [])
    .filter((c) => c.calvingDate && (c.calvingOutcome || "Normal calving") === "Normal calving")
    .map((c) => Number(c.parityNo || 0));
  const currentParityNo = normalCalvings.length ? Math.max(...normalCalvings) : 0;
  return getReproParityByNo(animal, currentParityNo) || getReproParityByNo(animal, 0) || null;
}

function getCurrentFemaleReproStatus(animal) {
  const parity = getCurrentFemaleReproParity(animal);
  if (!parity) return "Not inseminated";
  const aiRecords = sortAIRecords(parity.aiRecords || []);
  if (getConceivedAIRecord(parity)) return "Conceived";
  if (!aiRecords.length) return "Not inseminated";
  const last = aiRecords[aiRecords.length - 1];
  if ((last?.result || "") === "Pending") return "Pending";
  return "Inseminated but Not pregnant";
}

function getDaysInMilkBucket(animal) {
  const lifecycle = getFemaleLifecycle(animal);
  if (lifecycle !== "Milk") return null;
  const lastCalving = getLastNormalCalving(animal);
  if (!lastCalving?.calvingDate) return null;
  const dim = daysBetween(lastCalving.calvingDate, formatDateDisplay(new Date()));
  if (dim <= 60) return "<60 days";
  if (dim <= 90) return "61-90 days";
  if (dim <= 120) return "91-120 days";
  return ">120 days";
}

function getHeiferAgeBucket(animal) {
  const lifecycle = getFemaleLifecycle(animal);
  if (!["Heifer", "Colostrum-Heifer"].includes(lifecycle)) return null;
  const dob = parseDisplayDate(animal?.dob || "");
  if (!dob) return null;
  const now = new Date();
  const months = (now.getFullYear() - dob.getFullYear()) * 12 + (now.getMonth() - dob.getMonth()) - (now.getDate() < dob.getDate() ? 1 : 0);
  if (months < 24) return null;
  if (months < 30) return "24-30 months";
  if (months < 36) return "30-36 months";
  if (months < 42) return "36-42 months";
  if (months < 48) return "42-48 months";
  return ">48 months";
}

function makeStatusRowMap(columnKeys) {
  const statuses = ["Conceived", "Pending", "Inseminated but Not pregnant", "Not inseminated"];
  const out = {};
  statuses.forEach((s) => {
    out[s] = Object.fromEntries([...columnKeys, "Total"].map((k) => [k, 0]));
  });
  out.Total = Object.fromEntries([...columnKeys, "Total"].map((k) => [k, 0]));
  return out;
}

function buildMilkStatusSummary(animals) {
  const cols = ["<60 days", "61-90 days", "91-120 days", ">120 days"];
  const out = makeStatusRowMap(cols);
  (animals || []).filter((a) => a.category === "Female" && !isArchivedAnimal(a)).forEach((animal) => {
    const bucket = getDaysInMilkBucket(animal);
    if (!bucket) return;
    const status = getCurrentFemaleReproStatus(animal);
    out[status][bucket] += 1;
    out[status].Total += 1;
    out.Total[bucket] += 1;
    out.Total.Total += 1;
  });
  return { columns: cols, rows: out };
}

function buildDryStatusSummary(animals) {
  const statuses = ["Conceived", "Pending", "Inseminated but Not pregnant", "Not inseminated"];
  const out = Object.fromEntries([...statuses, "Total"].map((s) => [s, 0]));
  (animals || []).filter((a) => a.category === "Female" && !isArchivedAnimal(a) && countsAsDryOnDate(a, formatDateDisplay(new Date()))).forEach((animal) => {
    const status = getCurrentFemaleReproStatus(animal);
    out[status] += 1;
    out.Total += 1;
  });
  return out;
}

function buildHeiferStatusSummary(animals) {
  const cols = ["24-30 months", "30-36 months", "36-42 months", "42-48 months", ">48 months"];
  const out = makeStatusRowMap(cols);
  (animals || []).filter((a) => a.category === "Female" && !isArchivedAnimal(a)).forEach((animal) => {
    const bucket = getHeiferAgeBucket(animal);
    if (!bucket) return;
    const status = getCurrentFemaleReproStatus(animal);
    out[status][bucket] += 1;
    out[status].Total += 1;
    out.Total[bucket] += 1;
    out.Total.Total += 1;
  });
  return { columns: cols, rows: out };
}

function buildHerdSnapshotRows(animals) {
  const active = (animals || []).filter((a) => !isArchivedAnimal(a));
  const females = active.filter((a) => a.category === "Female");
  const males = active.filter((a) => a.category === "Male");
  return [
    { label: "Total active herd", value: active.length },
    { label: "Total females", value: females.length },
    { label: "Heifers", value: females.filter((a) => countsAsHeiferOnDate(a, formatDateDisplay(new Date()))).length },
    { label: "Colostrum-Heifers", value: females.filter((a) => getFemaleLifecycle(a) === "Colostrum-Heifer").length },
    { label: "Colostrum animals", value: females.filter((a) => getFemaleLifecycle(a) === "Colostrum").length },
    { label: "Buffaloes in milk", value: females.filter((a) => getFemaleLifecycle(a) === "Milk").length },
    { label: "Dry buffaloes", value: females.filter((a) => countsAsDryOnDate(a, formatDateDisplay(new Date()))).length },
    { label: "Total males", value: males.length },
    { label: "Breeding bulls", value: males.filter((a) => a.isBreedingBull === "Yes").length },
    { label: "Teasers / other males", value: males.filter((a) => a.isBreedingBull !== "Yes").length },
  ];
}

function DashboardMatrixTable({ columns, rows }) {
  const rowOrder = ["Conceived", "Pending", "Inseminated but Not pregnant", "Not inseminated", "Total"];
  return (
    <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
      <table className="min-w-full text-sm">
        <thead className="bg-slate-50/90">
          <tr>
            <th className="whitespace-nowrap px-4 py-3 text-left text-sm font-semibold text-slate-700">Reproductive status</th>
            {columns.map((c) => <th key={c} className="whitespace-nowrap px-4 py-3 text-left text-sm font-semibold text-slate-700">{c}</th>)}
            <th className="whitespace-nowrap px-4 py-3 text-left text-sm font-semibold text-slate-700">Total</th>
          </tr>
        </thead>
        <tbody>
          {rowOrder.map((label) => (
            <tr key={label}>
              <td className="whitespace-nowrap px-4 py-3 text-slate-700 font-medium">{label}</td>
              {columns.map((c) => <td key={c} className="whitespace-nowrap px-4 py-3 text-slate-700">{rows[label]?.[c] ?? 0}</td>)}
              <td className="whitespace-nowrap px-4 py-3 text-slate-700">{rows[label]?.Total ?? 0}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function DashboardSingleTable({ rows }) {
  const rowOrder = ["Conceived", "Pending", "Inseminated but Not pregnant", "Not inseminated", "Total"];
  return (
    <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
      <table className="min-w-full text-sm">
        <thead className="bg-slate-50/90">
          <tr>
            <th className="whitespace-nowrap px-4 py-3 text-left text-sm font-semibold text-slate-700">Reproductive status</th>
            <th className="whitespace-nowrap px-4 py-3 text-left text-sm font-semibold text-slate-700">Count</th>
          </tr>
        </thead>
        <tbody>
          {rowOrder.map((label) => (
            <tr key={label}>
              <td className="whitespace-nowrap px-4 py-3 text-slate-700 font-medium">{label}</td>
              <td className="whitespace-nowrap px-4 py-3 text-slate-700">{rows[label] ?? 0}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

export default function AnimalDataRecordingApp() {
  const [animals, setAnimals] = useState(() => {
    try {
      const raw = window.localStorage.getItem(STORAGE_KEY);
      if (!raw) return initialAnimals;
      const parsed = JSON.parse(raw);
      return Array.isArray(parsed) ? parsed : initialAnimals;
    } catch {
      return initialAnimals;
    }
  });
  const [search, setSearch] = useState("");
  const [showAdd, setShowAdd] = useState(false);
  const [selectedId, setSelectedId] = useState(null);
  const [editAnimalId, setEditAnimalId] = useState(null);
  const [detailTab, setDetailTab] = useState("pedigree");
  const [healthSubTab, setHealthSubTab] = useState("bodyWeight");
  const [maleProgenySubTab, setMaleProgenySubTab] = useState("female");
  const [daughterPerfSubTab, setDaughterPerfSubTab] = useState("production");
  const [herdView, setHerdView] = useState("current");
  const [sidebarView, setSidebarView] = useState("home");
  const [currentHerdSex, setCurrentHerdSex] = useState("Female");
  const [archiveHerdSex, setArchiveHerdSex] = useState("Female");
  const [newAnimal, setNewAnimal] = useState({ ...emptyAnimal });
  const [showSummary, setShowSummary] = useState(false);
  const [selectedFinancialYear, setSelectedFinancialYear] = useState("");
  const [selectedFinancialMonth, setSelectedFinancialMonth] = useState("Overall");
  const [selectedCalendarYear, setSelectedCalendarYear] = useState("");
  const [selectedCalendarMonth, setSelectedCalendarMonth] = useState("Overall");
  const [selectedConceptionDetailMonth, setSelectedConceptionDetailMonth] = useState(null);
  const [selectedBullAIYear, setSelectedBullAIYear] = useState("All");
  const [summaryDetail, setSummaryDetail] = useState(null);
  const [showMonthlyTLMBreakup, setShowMonthlyTLMBreakup] = useState(false);
  const [selectedWAFriday, setSelectedWAFriday] = useState(formatDateDisplay(new Date()));
  const [waUploadMessage, setWAUploadMessage] = useState("");
  const waUploadInputRef = useRef(null);

  const normalizedAnimals = useMemo(() => animals.map((a) => withDefaults(a)), [animals]);

  useEffect(() => {
    try {
      window.localStorage.setItem(STORAGE_KEY, JSON.stringify(animals));
    } catch {
      // ignore storage errors in browser-only mode
    }
  }, [animals]);

  const activeAnimals = useMemo(() => normalizedAnimals.filter((a) => !isArchivedAnimal(a)), [normalizedAnimals]);
  const archivedAnimals = useMemo(() => normalizedAnimals.filter((a) => isArchivedAnimal(a)), [normalizedAnimals]);

  const filteredCurrentAnimals = useMemo(() => {
    const q = search.toLowerCase();
    return activeAnimals.filter((a) => [a.tagNo, a.breed, a.category, a.status, a.isBreedingBull, a.breedingSet, getFemaleLifecycle(a)].join(" ").toLowerCase().includes(q));
  }, [activeAnimals, search]);

  const filteredArchivedAnimals = useMemo(() => {
    const q = search.toLowerCase();
    return archivedAnimals.filter((a) => [a.tagNo, a.breed, a.category, a.status, a.exitDate, a.exitReason].join(" ").toLowerCase().includes(q));
  }, [archivedAnimals, search]);

  const femaleAnimals = useMemo(() => filteredCurrentAnimals.filter((a) => a.category === "Female").slice().sort(sortByTag), [filteredCurrentAnimals]);
  const maleAnimals = useMemo(() => filteredCurrentAnimals.filter((a) => a.category === "Male").slice().sort(sortByTag), [filteredCurrentAnimals]);
  const archivedFemaleAnimals = useMemo(() => filteredArchivedAnimals.filter((a) => a.category === "Female").slice().sort(sortByTag), [filteredArchivedAnimals]);
  const archivedMaleAnimals = useMemo(() => filteredArchivedAnimals.filter((a) => a.category === "Male").slice().sort(sortByTag), [filteredArchivedAnimals]);

  const registryAnimals = useMemo(() => {
    if (sidebarView === "archives") {
      return archiveHerdSex === "Female" ? archivedFemaleAnimals : archivedMaleAnimals;
    }
    return currentHerdSex === "Female" ? femaleAnimals : maleAnimals;
  }, [sidebarView, archiveHerdSex, currentHerdSex, archivedFemaleAnimals, archivedMaleAnimals, femaleAnimals, maleAnimals]);

  const registryTitle = useMemo(() => {
    if (sidebarView === "archives") return archiveHerdSex === "Female" ? "Archived Female Animals" : "Archived Male Animals";
    return currentHerdSex === "Female" ? "Current Female Animals" : "Current Male Animals";
  }, [sidebarView, archiveHerdSex, currentHerdSex]);

  const stats = useMemo(() => {
    const females = activeAnimals.filter((a) => a.category === "Female");
    const males = activeAnimals.filter((a) => a.category === "Male");
    return {
      totalAnimals: activeAnimals.length,
      femaleCount: females.length,
      maleCount: males.length,
      heiferCount: females.filter((a) => getFemaleLifecycle(a) === "Heifer").length,
      colostrumHeiferCount: females.filter((a) => getFemaleLifecycle(a) === "Colostrum-Heifer").length,
      colostrumCount: females.filter((a) => getFemaleLifecycle(a) === "Colostrum").length,
      milkCount: females.filter((a) => getFemaleLifecycle(a) === "Milk").length,
      dryCount: females.filter((a) => getFemaleLifecycle(a) === "Dry").length,
    };
  }, [activeAnimals]);

  const herdSnapshotRows = useMemo(() => buildHerdSnapshotRows(activeAnimals), [activeAnimals]);
  const milkStatusSummary = useMemo(() => buildMilkStatusSummary(activeAnimals), [activeAnimals]);
  const dryStatusSummary = useMemo(() => buildDryStatusSummary(activeAnimals), [activeAnimals]);
  const heiferStatusSummary = useMemo(() => buildHeiferStatusSummary(activeAnimals), [activeAnimals]);

  const selectedAnimal = normalizedAnimals.find((a) => a.id === selectedId) || null;
  const uiSelectedAnimal = (sidebarView === "current" || sidebarView === "archives") ? (selectedAnimal && registryAnimals.some((a) => a.id === selectedAnimal.id) ? selectedAnimal : null) : selectedAnimal;
  const activeAnimal = uiSelectedAnimal;
  const selectedReproParity = activeAnimal ? getSelectedReproParity(activeAnimal) : null;
  const selectedLactation = activeAnimal ? getSelectedLactation(activeAnimal) : null;
  const reproSummary = activeAnimal && selectedReproParity ? computeReproSummary(activeAnimal, selectedReproParity) : null;
  const productionMetrics = selectedLactation ? computeProductionMetrics(selectedLactation) : { lactationLength: 0, totalLactationMilk: 0, standardLactationMilk: 0, peakYield: 0 };
  const monthlyTLMBreakup = selectedLactation ? getMonthlyMilkSplit(selectedLactation) : [];

  const waEligibleAnimals = useMemo(() => getFridayMilkEntryAnimals(normalizedAnimals, selectedWAFriday), [normalizedAnimals, selectedWAFriday]);
  const waFridaySummary = useMemo(() => buildWAFridayRow(normalizedAnimals, selectedWAFriday), [normalizedAnimals, selectedWAFriday]);
  const waHistoryRows = useMemo(() => getAllFridaySummaryRows(normalizedAnimals), [normalizedAnimals]);

  useEffect(() => {
    setShowMonthlyTLMBreakup(false);
  }, [selectedId, activeAnimal?.femaleDetails?.selectedProductionParity, selectedLactation?.entryMode]);
  const historyRows = activeAnimal?.category === "Female" ? computeHistoryRows(activeAnimal) : [];
  const afcValue = activeAnimal?.category === "Female" ? computeCalvingMetrics(activeAnimal, 1).afc ?? "" : "";
  const visibleTabs = activeAnimal?.category === "Female" ? FEMALE_TABS : activeAnimal?.category === "Male" && activeAnimal?.isBreedingBull === "Yes" ? MALE_TABS : [];
  const mateSelectionRows = useMemo(() => {
    if (!activeAnimal || activeAnimal.category !== "Female") return [];
    return getMateSelectionRowsAdvanced(activeAnimal, normalizedAnimals);
  }, [activeAnimal, normalizedAnimals]);

  const femaleProgenies = useMemo(() => {
    if (!activeAnimal || activeAnimal.category !== "Male" || activeAnimal.isBreedingBull !== "Yes") return [];
    return normalizedAnimals.filter((a) => a.category === "Female" && a.id !== activeAnimal.id && isProgenyOfBull(a, activeAnimal)).sort(sortByTag);
  }, [normalizedAnimals, activeAnimal]);

  const maleProgenies = useMemo(() => {
    if (!activeAnimal || activeAnimal.category !== "Male" || activeAnimal.isBreedingBull !== "Yes") return [];
    return normalizedAnimals.filter((a) => a.category === "Male" && a.id !== activeAnimal.id && isProgenyOfBull(a, activeAnimal)).sort(sortByTag);
  }, [normalizedAnimals, activeAnimal]);
  const maleDamRecord = useMemo(() => {
    if (!activeAnimal || activeAnimal.category !== "Male" || activeAnimal.isBreedingBull !== "Yes") return null;
    return getDamRecordRowsForMale(activeAnimal, normalizedAnimals);
  }, [activeAnimal, normalizedAnimals]);

  const allAIEvents = useMemo(() => getAllAIEvents(normalizedAnimals), [normalizedAnimals]);
  const financialYearOptions = useMemo(() => getFinancialYearOptions(normalizedAnimals), [normalizedAnimals]);
  const calendarYearOptions = useMemo(() => getCalendarYearOptions(normalizedAnimals), [normalizedAnimals]);

  React.useEffect(() => {
    if (!selectedFinancialYear && financialYearOptions.length) setSelectedFinancialYear(financialYearOptions[0].value);
  }, [selectedFinancialYear, financialYearOptions]);

  React.useEffect(() => {
    if (!selectedCalendarYear && calendarYearOptions.length) setSelectedCalendarYear(calendarYearOptions[0].value);
  }, [selectedCalendarYear, calendarYearOptions]);

  const selectedFinancialYearNum = Number(String(selectedFinancialYear || financialYearOptions[0]?.value || new Date().getFullYear()).slice(0, 4));
  const selectedCalendarYearNum = Number(String(selectedCalendarYear || calendarYearOptions[0]?.value || new Date().getFullYear()).slice(0, 4));

  const bullAIYearOptions = useMemo(() => {
    if (!activeAnimal || activeAnimal.category !== "Male") return ["All"];

    const years = [...new Set(
      allAIEvents
        .filter((row) => matchesBullRecord(row, activeAnimal))
        .map((row) => getYearFromDisplayDate(row.aiDate))
        .filter(Boolean)
    )].sort((a, b) => a - b);

    return ["All", ...years.map(String)];
  }, [allAIEvents, activeAnimal]);


  const monthlyFinancialSummary = useMemo(() => {
    let rows = buildMonthlyFinancialSummary(normalizedAnimals, selectedFinancialYearNum);
    if (selectedFinancialMonth !== "Overall") {
      rows = rows.filter((r) => r.month === selectedFinancialMonth);
    }
    return rows;
  }, [normalizedAnimals, selectedFinancialYearNum, selectedFinancialMonth]);

  const annualFinancialSummary = useMemo(() => {
    const rows = buildMonthlyFinancialSummary(normalizedAnimals, selectedFinancialYearNum);
    const lactations = normalizedAnimals.filter((a) => a.category === "Female").flatMap((a) =>
      (a.femaleDetails?.productionLactations || [])
        .map((l) => ({ animal: a, lactation: l, metrics: computeProductionMetrics(l) }))
        .filter(({ lactation }) => {
          const d = parseDisplayDate(lactation.dryDate || "");
          return d && ((d.getMonth() >= 3 ? d.getFullYear() : d.getFullYear() - 1) === selectedFinancialYearNum);
        })
    );
    const reproRows = normalizedAnimals.filter((a) => a.category === "Female").flatMap((a) => computeHistoryRows(a)).filter((r) => {
      const d = parseDisplayDate(r.dateCalved || "");
      return d && ((d.getMonth() >= 3 ? d.getFullYear() : d.getFullYear() - 1) === selectedFinancialYearNum);
    });
    const avg = (arr) => arr.length ? (arr.reduce((s,v)=>s+Number(v||0),0)/arr.length).toFixed(2) : "0.00";
    return {
      calvings: rows.reduce((s,r)=>s+r.calvings,0),
      stillbirths: rows.reduce((s,r)=>s+r.stillbirths,0),
      abortions: rows.reduce((s,r)=>s+r.abortions,0),
      mortality: rows.reduce((s,r)=>s+r.mortality,0),
      lactationsCompleted: rows.reduce((s,r)=>s+r.lactationsCompleted,0),
      avgTLMY: avg(lactations.map((x)=>x.metrics.totalLactationMilk.toFixed ? x.metrics.totalLactationMilk.toFixed(2) : x.metrics.totalLactationMilk)),
      avgSLMY: avg(lactations.map((x)=>x.metrics.standardLactationMilk.toFixed ? x.metrics.standardLactationMilk.toFixed(2) : x.metrics.standardLactationMilk)),
      avgLL: avg(lactations.map((x)=>x.metrics.lactationLength)),
      avgPY: avg(lactations.map((x)=>x.metrics.peakYield.toFixed ? x.metrics.peakYield.toFixed(2) : x.metrics.peakYield)),
      avgAFC: avg(reproRows.map((r)=>r.afc)),
      avgSP: avg(reproRows.map((r)=>r.sp)),
      avgDP: avg(reproRows.map((r)=>r.dp)),
      avgCI: avg(reproRows.map((r)=>r.ci)),
    };
  }, [normalizedAnimals, selectedFinancialYearNum]);

  const monthlyConceptionRows = useMemo(() => {
    let rows = buildMonthlyConceptionSummary(allAIEvents, selectedCalendarYearNum);
    if (selectedCalendarMonth !== "Overall") {
      rows = rows.filter((r) => r.month === selectedCalendarMonth);
    }
    return rows;
  }, [allAIEvents, selectedCalendarYearNum, selectedCalendarMonth]);

  const annualConceptionSummary = useMemo(() => {
    const totalAI = allAIEvents.filter((r) => getYearFromDisplayDate(r.aiDate) === selectedCalendarYearNum).length;
    const conceived = allAIEvents.filter((r) => r.result === "Conceived" && getYearFromDisplayDate(r.conceptionDate || r.aiDate) === selectedCalendarYearNum).length;
    return { totalAI, conceived, crPct: totalAI ? ((conceived / totalAI) * 100).toFixed(2) : "0.00" };
  }, [allAIEvents, selectedCalendarYearNum]);

  const conceptionDetailRows = useMemo(() => {
    if (!selectedConceptionDetailMonth) return [];
    return buildMonthlyConceptionDetailRows(normalizedAnimals, allAIEvents, selectedCalendarYearNum, selectedConceptionDetailMonth);
  }, [normalizedAnimals, allAIEvents, selectedCalendarYearNum, selectedConceptionDetailMonth]);

  const quarterWiseConceptionRows = useMemo(() => buildQuarterWiseConceptionSummary(allAIEvents, selectedCalendarYearNum), [allAIEvents, selectedCalendarYearNum]);
  const bullWiseConceptionRows = useMemo(() => buildBullWiseConceptionSummary(allAIEvents, selectedCalendarYearNum), [allAIEvents, selectedCalendarYearNum]);
  const femaleConceptionByNthAI = useMemo(() => buildFemaleConceptionByNthAI(allAIEvents, selectedCalendarYearNum), [allAIEvents, selectedCalendarYearNum]);

  function exportAnalyticsSummaryPdf() {
    const doc = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });
    const pageWidth = doc.internal.pageSize.getWidth();
    const marginX = 10;
    const pageHeight = doc.internal.pageSize.getHeight();

    const addTitleBlock = () => {
      doc.setFontSize(15);
      doc.text("ANALYTICAL SUMMARY", pageWidth / 2, 12, { align: "center" });
      doc.setFontSize(9);
      doc.text(`Financial Year: ${financialYearOptions.find((o) => String(o.value) === String(selectedFinancialYear))?.label || String(selectedFinancialYear || "")}`, marginX, 20);
      doc.text(`Financial Month: ${selectedFinancialMonth || "Overall"}`, 90, 20);
      doc.text(`Calendar Year: ${selectedCalendarYearNum || ""}`, 170, 20);
      doc.text(`Calendar Month: ${selectedCalendarMonth || "Overall"}`, 235, 20);
    };

    const ensureSpace = (needed = 18) => {
      const currentY = (doc.lastAutoTable?.finalY || 24) + 6;
      if (currentY + needed > pageHeight - 12) {
        doc.addPage();
        return 14;
      }
      return currentY;
    };

    const addSection = (title, head, body, options = {}) => {
      const startY = ensureSpace(options.estimatedHeight || 22);
      doc.setFontSize(11);
      doc.text(title, marginX, startY);
      autoTable(doc, {
        startY: startY + 3,
        head: [head],
        body,
        theme: "grid",
        styles: { fontSize: options.fontSize || 8, cellPadding: 1.6, overflow: "linebreak" },
        headStyles: { fillColor: [220, 245, 232], textColor: 20, fontStyle: "bold" },
        margin: { left: marginX, right: marginX },
        ...options.tableOptions,
      });
    };

    addTitleBlock();

    addSection(
      "Monthly Summary · Financial Year",
      ["Month", "Calvings", "Stillbirths", "Abortions", "Mortality", "Lactations Completed"],
      monthlyFinancialSummary.map((r) => [r.month, r.calvings, r.stillbirths, r.abortions, r.mortality, r.lactationsCompleted]),
      { estimatedHeight: 55 }
    );

    if (summaryDetail) {
      const summaryRows = buildMonthlyEventDetails(normalizedAnimals, selectedFinancialYearNum, summaryDetail.month, summaryDetail.type);
      const detailHead = summaryDetail.type === "mortality"
        ? ["Animal No.", "Event Date", "Status", "Category", "Reason"]
        : summaryDetail.type === "lactationsCompleted"
        ? ["Animal No.", "Dry Date", "Parity", "TLMY", "SLMY", "LL", "PY"]
        : ["Animal No.", "Event Date", "Parity", "Sex of Calf", "Calf Tag"];
      const detailBody = summaryRows.map((r) => summaryDetail.type === "mortality"
        ? [r.tagNo || "—", r.eventDate || "—", r.status || "—", r.category || "—", r.reason || "—"]
        : summaryDetail.type === "lactationsCompleted"
        ? [r.tagNo || "—", r.dryDate || "—", r.parity || "—", r.tlmy || "—", r.slmy || "—", r.ll || "—", r.py || "—"]
        : [r.tagNo || "—", r.eventDate || "—", r.parity || "—", r.sexOfCalf || "—", r.calfTag || "—"]);
      addSection(
        `Financial Year Detail · ${summaryDetail.month} · ${summaryDetail.type}`,
        detailHead,
        detailBody.length ? detailBody : [["No records", "", "", "", ""]],
        { estimatedHeight: 40, fontSize: 7.5 }
      );
    }

    addSection(
      "Conception Dashboard · Calendar Year",
      ["Month", "Total AI", "Total Conceived", "Conception Rate %"],
      monthlyConceptionRows.map((r) => [r.month, r.totalAI, r.conceived, r.crPct]),
      { estimatedHeight: 55 }
    );

    addSection(
      "Conception Totals",
      ["Total AI", "Conceived", "CR %"],
      [[annualConceptionSummary.totalAI, annualConceptionSummary.conceived, annualConceptionSummary.crPct]],
      { estimatedHeight: 20 }
    );

    if (selectedConceptionDetailMonth) {
      addSection(
        `AI Details · ${selectedConceptionDetailMonth} ${selectedCalendarYearNum}`,
        ["Animal inseminated", "Date of last calving", "No. of AI so far", "Bull used for current AI", "Date of current AI", "Result of insemination"],
        conceptionDetailRows.length
          ? conceptionDetailRows.map((row) => [row.tagNo, row.lastCalvingDate, row.totalAISoFar, row.bullUsed, row.currentAIDate, row.inseminationResult])
          : [["No AI records found for this month.", "", "", "", "", ""]],
        { estimatedHeight: 45, fontSize: 7.5 }
      );
    }

    addSection(
      "Quarter-wise Conception Rate",
      ["Quarter", "No. of AI", "Pregnant animals", "CR %"],
      quarterWiseConceptionRows.map((r) => [r.quarter, r.totalAI, r.conceived, r.crPct]),
      { estimatedHeight: 35 }
    );

    addSection(
      "Bull-wise Conception Rate",
      ["Bull No.", "Set No.", "Total No. of AI", "Total Conceived", "CR %"],
      bullWiseConceptionRows.map((r) => [r.bullNo, r.setNo || "—", r.totalAI, r.conceived, r.crPct]),
      { estimatedHeight: 45 }
    );

    addSection(
      "Female Conception Rate by AI Number (nth)",
      ["Group", "1st AI", "2nd AI", "3rd AI", "4th & above"],
      ["Heifer", "Milk+ dry"].map((grp) => [
        grp,
        `${femaleConceptionByNthAI[grp][1].ai}/${femaleConceptionByNthAI[grp][1].conceived} (${femaleConceptionByNthAI[grp][1].crPct}%)`,
        `${femaleConceptionByNthAI[grp][2].ai}/${femaleConceptionByNthAI[grp][2].conceived} (${femaleConceptionByNthAI[grp][2].crPct}%)`,
        `${femaleConceptionByNthAI[grp][3].ai}/${femaleConceptionByNthAI[grp][3].conceived} (${femaleConceptionByNthAI[grp][3].crPct}%)`,
        `${femaleConceptionByNthAI[grp][4].ai}/${femaleConceptionByNthAI[grp][4].conceived} (${femaleConceptionByNthAI[grp][4].crPct}%)`,
      ]),
      { estimatedHeight: 28 }
    );

    doc.save(`analytical-summary-${selectedCalendarYearNum || "report"}.pdf`);
  }

  const selectedBullAIEvents = useMemo(() => {
    if (!activeAnimal) return [];
    if (activeAnimal.category !== "Male") return [];
    if (!allAIEvents || !Array.isArray(allAIEvents)) return [];

    let rows = allAIEvents.filter((row) => matchesBullRecord(row, activeAnimal));

    if (selectedBullAIYear !== "All") {
      rows = rows.filter((row) => getYearFromDisplayDate(row.aiDate) === Number(selectedBullAIYear));
    }

    return rows.sort((a, b) => {
      const ad = parseDisplayDate(a.aiDate);
      const bd = parseDisplayDate(b.aiDate);
      if (!ad || !bd) return 0;
      return bd.getTime() - ad.getTime();
    });
  }, [allAIEvents, selectedAnimal, selectedBullAIYear]);


  function downloadWAFridayTemplate() {
    if (!isFridayDisplayDate(selectedWAFriday)) {
      setWAUploadMessage("Please select a valid Friday date before downloading the milk sheet.");
      return;
    }
    const rows = getFridayMilkEntryAnimals(normalizedAnimals, selectedWAFriday);
    const headers = ["Friday Date", "Tag No.", "Parity", "Date of Calving", "Morning Milk", "Evening Milk", "Total Milk", "Remarks"];
    const csvRows = [
      headers.join(","),
      ...rows.map((animal) => {
        const lactation = getLactationForDate(animal, selectedWAFriday) || getCurrentOrLatestLactation(animal);
        const existing = lactation?.fridayRecords?.find((r) => normalizeDisplayDate(r.date || "") === normalizeDisplayDate(selectedWAFriday));
        const cells = [
          normalizeDisplayDate(selectedWAFriday),
          animal.tagNo || "",
          lactation?.parityNo || "",
          lactation?.calvingDate || "",
          existing?.morningMilk || "",
          existing?.eveningMilk || "",
          existing?.totalDailyYield || "",
          "",
        ];
        return cells.map((cell) => `"${String(cell ?? "").replace(/"/g, '""')}"`).join(",");
      }),
    ].join("\n");
    const blob = new Blob([csvRows], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `wa-ha-friday-sheet-${normalizeDisplayDate(selectedWAFriday).replaceAll("/", "-")}.csv`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    setWAUploadMessage(`Friday milk sheet downloaded for ${normalizeDisplayDate(selectedWAFriday)}.`);
  }

  function triggerWAUpload() {
    if (!isFridayDisplayDate(selectedWAFriday)) {
      setWAUploadMessage("Please select a valid Friday date before uploading a filled sheet.");
      return;
    }
    waUploadInputRef.current?.click();
  }

  function handleWAUploadFile(event) {
    const file = event.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsedRows = parseSpreadsheetFile(file, reader.result);
        if (!parsedRows.length) {
          setWAUploadMessage("The uploaded file is empty or could not be read. Please upload the generated Friday sheet.");
          event.target.value = "";
          return;
        }
        const targetFriday = normalizeDisplayDate(selectedWAFriday);
        const validRows = parsedRows.filter((row) => normalizeDisplayDate(row["Friday Date"] || row["Friday date"] || row["Date"] || "") === targetFriday && String(row["Tag No."] || row["Tag No"] || row["Animal No."] || "").trim());
        if (!validRows.length) {
          setWAUploadMessage(`No usable rows found for ${targetFriday}. Please upload the same Friday sheet after filling it.`);
          event.target.value = "";
          return;
        }

        const uploadResult = { updatedCount: 0, missingTags: [], notFound: [] };

        setAnimals((prev) => {
          const baseAnimals = prev.map((animal) => withDefaults(animal));
          const indexByTag = new Map(baseAnimals.map((animal, idx) => [String(animal.tagNo || "").trim(), idx]));
          const touchedTags = new Set();
          const nextAnimals = [...baseAnimals];

          validRows.forEach((row) => {
            const tag = String(row["Tag No."] || row["Tag No"] || row["Animal No."] || "").trim();
            if (!tag || touchedTags.has(tag)) return;
            touchedTags.add(tag);
            const idx = indexByTag.get(tag);
            if (idx === undefined) {
              uploadResult.notFound.push(tag);
              return;
            }
            const animal = nextAnimals[idx];
            if (animal.category !== "Female") return;
            const morningMilk = parseNumericValue(row["Morning Milk"] || row["Morning"] || "");
            const eveningMilk = parseNumericValue(row["Evening Milk"] || row["Evening"] || "");
            if (morningMilk === "" && eveningMilk === "") return;

            const lactation = getLactationForDate(animal, targetFriday);
            if (!lactation) {
              uploadResult.missingTags.push(tag);
              return;
            }

            const lactations = [...animal.femaleDetails.productionLactations];
            const lactationIdx = lactations.findIndex((l) => String(l.parityNo) === String(lactation.parityNo));
            if (lactationIdx < 0) {
              uploadResult.missingTags.push(tag);
              return;
            }

            const existingRows = [...(lactations[lactationIdx].fridayRecords || [])];
            const rowIdx = existingRows.findIndex((r) => normalizeDisplayDate(r.date || "") === targetFriday);
            const nextRecord = recalcFridayRecord({
              ...makeFridayRecord(targetFriday),
              ...(rowIdx >= 0 ? existingRows[rowIdx] : {}),
              date: targetFriday,
              morningMilk,
              eveningMilk,
            });
            if (rowIdx >= 0) existingRows[rowIdx] = nextRecord;
            else existingRows.push(nextRecord);
            existingRows.sort((a, b) => {
              const ad = parseDisplayDate(a.date || "");
              const bd = parseDisplayDate(b.date || "");
              if (!ad || !bd) return 0;
              return ad.getTime() - bd.getTime();
            });

            lactations[lactationIdx] = {
              ...lactations[lactationIdx],
              entryMode: "Friday Records",
              fridayRecords: existingRows,
            };

            nextAnimals[idx] = {
              ...animal,
              femaleDetails: {
                ...animal.femaleDetails,
                productionLactations: lactations,
              },
            };
            uploadResult.updatedCount += 1;
          });

          return nextAnimals;
        });

        const parts = [`Uploaded ${uploadResult.updatedCount} animal record(s) for ${targetFriday}. Herd analytics has been refreshed in the frontend.`];
        if (uploadResult.missingTags.length) parts.push(`Skipped ${uploadResult.missingTags.length} tag(s) not in milk on that Friday.`);
        if (uploadResult.notFound.length) parts.push(`Unknown tags: ${uploadResult.notFound.join(", ")}.`);
        setWAUploadMessage(parts.join(" "));
      } catch (error) {
        setWAUploadMessage("The uploaded file could not be processed. Please upload the generated CSV/XLSX Friday sheet without changing the column headings.");
      }
      event.target.value = "";
    };

    const name = String(file.name || "").toLowerCase();
    if (name.endsWith(".xlsx") || name.endsWith(".xls")) reader.readAsArrayBuffer(file);
    else reader.readAsText(file);
  }
  const selectedBullAIStats = useMemo(() => getBullAIStats(selectedBullAIEvents), [selectedBullAIEvents]);

  useEffect(() => {
    setSelectedBullAIYear("All");
  }, [selectedAnimal?.id]);

  useEffect(() => {
    setSelectedConceptionDetailMonth(selectedCalendarMonth !== "Overall" ? selectedCalendarMonth : null);
  }, [selectedCalendarMonth, selectedCalendarYear]);

  useEffect(() => {
    if (sidebarView === "add") {
      setShowAdd(true);
      setShowSummary(false);
    } else if (sidebarView === "analytics") {
      setShowSummary(true);
      setShowAdd(false);
    } else {
      setShowSummary(false);
      if (sidebarView !== "add") setShowAdd(false);
    }
    if (sidebarView === "current") setHerdView("current");
    if (sidebarView === "archives") setHerdView("archive");
  }, [sidebarView]);

  useEffect(() => {
    if ((sidebarView === "current" || sidebarView === "archives") && selectedId !== null) {
      const existsInVisibleRegistry = registryAnimals.some((animal) => animal.id === selectedId);
      if (!existsInVisibleRegistry) {
        setSelectedId(null);
        setDetailTab("pedigree");
      }
    }
  }, [sidebarView, currentHerdSex, archiveHerdSex, registryAnimals, selectedId]);



  function handleFormStatusChange(status) {
    setNewAnimal((s) => normalizeAnimalFormData({ ...s, status }));
  }

  function handleFormCategoryChange(category) {
    setNewAnimal((s) => normalizeAnimalFormData({ ...s, category }));
  }

  function addAnimal() {
    if (!newAnimal.tagNo.trim()) return;
    const prepared = normalizeAnimalFormData(newAnimal);
    if (editAnimalId) {
      setAnimals((prev) => {
        let updatedAnimal = null;
        const mapped = prev.map((a) => {
          if (a.id !== editAnimalId) return a;
          updatedAnimal = withDefaults({ ...a, ...prepared, id: a.id });
          return updatedAnimal;
        });
        return updatedAnimal?.category === "Female" ? syncDamCalvesInHerd(mapped, updatedAnimal) : mapped;
      });
      setSelectedId(editAnimalId);
      setEditAnimalId(null);
    } else {
      const item = withDefaults({ id: Date.now(), ...prepared });
      setAnimals((prev) => [item, ...prev]);
      setSelectedId(item.id);
    }
    setNewAnimal({ ...emptyAnimal });
    setShowAdd(false);
    setSidebarView("current");
  }

  function startEditAnimal() {
    if (!activeAnimal) return;
    setEditAnimalId(activeAnimal.id);
    setNewAnimal({
      tagNo: activeAnimal.tagNo || "",
      breed: activeAnimal.breed || "Nili-Ravi buffalo",
      dob: activeAnimal.dob || "",
      category: activeAnimal.category || "Female",
      identificationMark: activeAnimal.identificationMark || "",
      status: activeAnimal.status || "Active (present in herd)",
      exitDate: activeAnimal.exitDate || "",
      exitReason: activeAnimal.exitReason || "",
      isBreedingBull: activeAnimal.isBreedingBull || "No",
      breedingSet: activeAnimal.breedingSet || "",
    });
    setShowAdd(true);
    setSidebarView("add");
  }

  function deleteSelectedAnimal() {
    if (!uiSelectedAnimal) return;
    const ok = window.confirm(`Delete animal tag no. ${uiSelectedAnimal.tagNo}? This cannot be undone.`);
    if (!ok) return;
    setAnimals((prev) => prev.filter((a) => a.id !== uiSelectedAnimal.id));
    setSelectedId(null);
    setDetailTab("pedigree");
    setEditAnimalId(null);
    setShowAdd(false);
    setSidebarView(sidebarView === "archives" ? "archives" : "current");
  }

  function cancelForm() {
    setShowAdd(false);
    setEditAnimalId(null);
    setNewAnimal({ ...emptyAnimal });
    setSidebarView("");
  }

  function patchSelected(fn) {
    setAnimals((prev) => {
      let updatedSelected = null;
      const mapped = prev.map((a) => {
        if (a.id !== selectedId) return a;
        updatedSelected = fn(withDefaults(a));
        return updatedSelected;
      });
      return updatedSelected?.category === "Female" ? syncDamCalvesInHerd(mapped, updatedSelected) : mapped;
    });
  }

  function updateFemalePedigree(key, value) {
    patchSelected((a) => ({ ...a, femaleDetails: { ...a.femaleDetails, pedigree: { ...a.femaleDetails.pedigree, [key]: value } } }));
  }

  function updateMalePedigree(key, value) {
    patchSelected((a) => ({ ...a, maleDetails: { ...a.maleDetails, pedigree: { ...a.maleDetails.pedigree, [key]: value } } }));
  }

  function updateCalvingParity(rowIdx, key, value) {
    patchSelected((a) => {
      const parities = [...a.femaleDetails.calvingParities];
      const updated = { ...parities[rowIdx], [key]: value };
      if (key === "calvingDate" && value) {
        updated.calfSire = getCalfSireForCalving(a, parities[rowIdx].parityNo);
        a = { ...a, preCalvingLifecycle: getFemaleLifecycle(a) };
      }
      if (key === "calvingOutcome" && value !== "Normal calving") {
        updated.calfSex = "";
        updated.calfTag = "";
        updated.calfSire = "";
      }
      parities[rowIdx] = updated;
      return withDefaults({ ...a, femaleDetails: { ...a.femaleDetails, calvingParities: parities } });
    });
  }

  function incrementCalvingParity() {
    patchSelected((a) => withDefaults({ ...a, femaleDetails: { ...a.femaleDetails, calvingParities: [...a.femaleDetails.calvingParities, makeCalvingParity(a.femaleDetails.calvingParities.length + 1)] } }));
  }

  function decrementCalvingParity() {
    patchSelected((a) => {
      if (a.femaleDetails.calvingParities.length <= 1) return a;
      return withDefaults({ ...a, femaleDetails: { ...a.femaleDetails, calvingParities: a.femaleDetails.calvingParities.slice(0, -1) } });
    });
  }

  function incrementReproParity() {
    patchSelected((a) => {
      const current = Number(a.femaleDetails.selectedReproParity || 0);
      const nextNo = String(current + 1);
      const exists = a.femaleDetails.reproductionParities.some((p) => String(p.parityNo) === nextNo);
      return withDefaults({ ...a, femaleDetails: { ...a.femaleDetails, selectedReproParity: nextNo, reproductionParities: exists ? a.femaleDetails.reproductionParities : [...a.femaleDetails.reproductionParities, makeReproParity(nextNo)] } });
    });
  }

  function decrementReproParity() {
    patchSelected((a) => ({ ...a, femaleDetails: { ...a.femaleDetails, selectedReproParity: String(Math.max(0, Number(a.femaleDetails.selectedReproParity || 0) - 1)) } }));
  }

  function updateSelectedRepro(key, value) {
    patchSelected((a) => {
      const parities = [...a.femaleDetails.reproductionParities];
      const idx = parities.findIndex((p) => String(p.parityNo) === String(a.femaleDetails.selectedReproParity));
      if (idx < 0) return a;
      const updated = { ...parities[idx], [key]: value };
      parities[idx] = key === "conceptionDate" ? parities[idx] : syncReproConceptionFields(updated);
      return { ...a, femaleDetails: { ...a.femaleDetails, reproductionParities: parities } };
    });
  }

  function addAIRecord() {
    patchSelected((a) => {
      const parities = [...a.femaleDetails.reproductionParities];
      const idx = parities.findIndex((p) => String(p.parityNo) === String(a.femaleDetails.selectedReproParity));
      if (idx < 0) return a;
      parities[idx] = syncReproConceptionFields({ ...parities[idx], aiRecords: [...parities[idx].aiRecords, { aiDate: "", aiBullNo: "", aiSetNo: "", result: "Pending" }] });
      return { ...a, femaleDetails: { ...a.femaleDetails, reproductionParities: parities } };
    });
  }

  function removeAIRecord() {
    patchSelected((a) => {
      const parities = [...a.femaleDetails.reproductionParities];
      const idx = parities.findIndex((p) => String(p.parityNo) === String(a.femaleDetails.selectedReproParity));
      if (idx < 0 || parities[idx].aiRecords.length === 0) return a;
      parities[idx] = syncReproConceptionFields({ ...parities[idx], aiRecords: parities[idx].aiRecords.slice(0, -1) });
      return { ...a, femaleDetails: { ...a.femaleDetails, reproductionParities: parities } };
    });
  }

  function updateAIRecord(rowIdx, key, value) {
    patchSelected((a) => {
      const parities = [...a.femaleDetails.reproductionParities];
      const idx = parities.findIndex((p) => String(p.parityNo) === String(a.femaleDetails.selectedReproParity));
      if (idx < 0) return a;
      const aiRecords = [...parities[idx].aiRecords];
      const rec = { ...(aiRecords[rowIdx] || { aiDate: "", aiBullNo: "", aiSetNo: "", result: "Pending" }), [key]: key === "aiBullNo" || key === "aiSetNo" ? String(value || "").trim() : value };
      aiRecords[rowIdx] = rec;
      const updated = syncReproConceptionFields({ ...parities[idx], aiRecords });
      parities[idx] = updated;
      return { ...a, femaleDetails: { ...a.femaleDetails, reproductionParities: parities } };
    });
  }

  function applyBullToSelectedParity(bull) {
    patchSelected((a) => {
      const parities = [...a.femaleDetails.reproductionParities];
      const idx = parities.findIndex((p) => String(p.parityNo) === String(a.femaleDetails.selectedReproParity));
      if (idx < 0) return a;

      const aiRecords = [...(parities[idx].aiRecords || [])];
      const baseRecord = aiRecords.length > 0
        ? aiRecords[aiRecords.length - 1]
        : { aiDate: "", aiBullNo: "", aiSetNo: "", result: "Pending" };

      const updatedRecord = {
        ...baseRecord,
        aiBullNo: bull.tagNo || "",
        aiSetNo: bull.breedingSet || "",
      };

      if (aiRecords.length === 0) aiRecords.push(updatedRecord);
      else aiRecords[aiRecords.length - 1] = updatedRecord;

      parities[idx] = { ...parities[idx], aiRecords };
      return { ...a, femaleDetails: { ...a.femaleDetails, reproductionParities: parities } };
    });
  }

  function selectProductionParity(value) {
    patchSelected((a) => ({ ...a, femaleDetails: { ...a.femaleDetails, selectedProductionParity: String(value) } }));
  }

  function addFridayRecord() {
    patchSelected((a) => {
      const lactations = [...a.femaleDetails.productionLactations];
      const idx = lactations.findIndex((l) => String(l.parityNo) === String(a.femaleDetails.selectedProductionParity));
      if (idx < 0) return a;
      const nextDate = getNextFridayRecordDate(lactations[idx]);
      lactations[idx] = { ...lactations[idx], fridayRecords: [...(lactations[idx].fridayRecords || []), makeFridayRecord(nextDate)] };
      return { ...a, femaleDetails: { ...a.femaleDetails, productionLactations: lactations } };
    });
  }

  function removeFridayRecord() {
    patchSelected((a) => {
      const lactations = [...a.femaleDetails.productionLactations];
      const idx = lactations.findIndex((l) => String(l.parityNo) === String(a.femaleDetails.selectedProductionParity));
      if (idx < 0) return a;
      lactations[idx] = { ...lactations[idx], fridayRecords: (lactations[idx].fridayRecords || []).slice(0, -1) };
      return { ...a, femaleDetails: { ...a.femaleDetails, productionLactations: lactations } };
    });
  }

  function updateSelectedLactation(key, value) {
    patchSelected((a) => {
      const lactations = [...a.femaleDetails.productionLactations];
      const idx = lactations.findIndex((l) => String(l.parityNo) === String(a.femaleDetails.selectedProductionParity));
      if (idx < 0) return a;
      const updated = { ...lactations[idx], [key]: value };
      if (key === "entryMode" && value === "Friday Records" && !(updated.fridayRecords || []).length) updated.fridayRecords = [];
      lactations[idx] = updated;
      return { ...a, femaleDetails: { ...a.femaleDetails, productionLactations: lactations } };
    });
  }

  function updateManualSummary(key, value) {
    patchSelected((a) => {
      const lactations = [...a.femaleDetails.productionLactations];
      const idx = lactations.findIndex((l) => String(l.parityNo) === String(a.femaleDetails.selectedProductionParity));
      if (idx < 0) return a;
      lactations[idx] = { ...lactations[idx], manualSummary: { ...lactations[idx].manualSummary, [key]: value } };
      return { ...a, femaleDetails: { ...a.femaleDetails, productionLactations: lactations } };
    });
  }

  function updateFridayRecord(rowIdx, key, value) {
    patchSelected((a) => {
      const lactations = [...a.femaleDetails.productionLactations];
      const idx = lactations.findIndex((l) => String(l.parityNo) === String(a.femaleDetails.selectedProductionParity));
      if (idx < 0) return a;
      const records = [...(lactations[idx].fridayRecords || [])];
      const existing = records[rowIdx] || makeFridayRecord("");
      records[rowIdx] = recalcFridayRecord({ ...existing, [key]: value });
      lactations[idx] = { ...lactations[idx], fridayRecords: records };
      return { ...a, femaleDetails: { ...a.femaleDetails, productionLactations: lactations } };
    });
  }

  function addHealthRecord(target, section, blankRecord) {
    patchSelected((a) => ({
      ...a,
      [target]: {
        ...a[target],
        health: {
          ...a[target].health,
          [section]: [...(a[target].health[section] || []), blankRecord],
        },
      },
    }));
  }

  function removeHealthRecord(target, section) {
    patchSelected((a) => {
      const current = a[target].health[section] || [];
      if (current.length <= 1) return a;
      return {
        ...a,
        [target]: {
          ...a[target],
          health: {
            ...a[target].health,
            [section]: current.slice(0, -1),
          },
        },
      };
    });
  }

  function updateHealthRecord(target, section, rowIdx, key, value) {
    patchSelected((a) => {
      const current = [...(a[target].health[section] || [])];
      current[rowIdx] = { ...(current[rowIdx] || {}), [key]: value };
      return {
        ...a,
        [target]: {
          ...a[target],
          health: {
            ...a[target].health,
            [section]: current,
          },
        },
      };
    });
  }

  function addDiseaseTest() {
    patchSelected((a) => ({ ...a, maleDetails: { ...a.maleDetails, diseaseTests: [...(a.maleDetails.diseaseTests || []), makeDiseaseTestRecord()] } }));
  }

  function removeDiseaseTest() {
    patchSelected((a) => {
      if ((a.maleDetails.diseaseTests || []).length <= 1) return a;
      return { ...a, maleDetails: { ...a.maleDetails, diseaseTests: a.maleDetails.diseaseTests.slice(0, -1) } };
    });
  }

  function updateDiseaseTest(rowIdx, key, value) {
    patchSelected((a) => {
      const current = [...(a.maleDetails.diseaseTests || [])];
      current[rowIdx] = { ...(current[rowIdx] || {}), [key]: value };
      return { ...a, maleDetails: { ...a.maleDetails, diseaseTests: current } };
    });
  }

  function updateFemaleHistoryMeta(key, value) {
    patchSelected((a) => ({ ...a, femaleDetails: { ...a.femaleDetails, historyMeta: { ...a.femaleDetails.historyMeta, [key]: value } } }));
  }

  function updateMaleHistoryMeta(key, value) {
    patchSelected((a) => ({ ...a, maleDetails: { ...a.maleDetails, historyMeta: { ...a.maleDetails.historyMeta, [key]: value } } }));
  }

  const femaleTarget = "femaleDetails";
  const maleTarget = "maleDetails";
  const selectedHealthTarget = activeAnimal?.category === "Female" ? femaleTarget : maleTarget;
  const selectedHealth = activeAnimal?.category === "Female" ? selectedAnimal?.femaleDetails?.health : selectedAnimal?.maleDetails?.health;

  return (
    <div className="min-h-screen bg-[radial-gradient(circle_at_top_left,_rgba(16,185,129,0.12),_transparent_28%),radial-gradient(circle_at_top_right,_rgba(6,182,212,0.12),_transparent_24%),linear-gradient(180deg,_#f7faf9_0%,_#edf7f5_45%,_#eaf4f3_100%)] p-4 text-slate-800 md:p-6">
      <div className="mx-auto max-w-[1780px]">
        <div className="grid gap-6 xl:grid-cols-[270px_1fr]">
          <aside className="hidden xl:flex xl:min-h-[calc(100vh-3rem)] xl:flex-col xl:justify-between rounded-[30px] border border-white/60 bg-slate-950 p-5 text-white shadow-[0_30px_80px_rgba(15,23,42,0.25)]">
            <div>
              <div className="flex items-center gap-3">
                <div className="flex h-11 w-11 items-center justify-center rounded-2xl bg-emerald-500/20 text-xl font-semibold text-emerald-300">D</div>
                <div>
                  <div className="text-lg font-semibold tracking-tight">DairyScope</div>
                  <div className="text-xs text-slate-400">Smart Eyes for Your Smart Herd</div>
                </div>
              </div>

              <div className="mt-8 space-y-2">
                <button className={`flex w-full items-center rounded-2xl px-4 py-3 text-left transition ${sidebarView === "home" ? "bg-white text-slate-900 shadow-lg" : "text-slate-300 hover:bg-white/10"}`} onClick={() => setSidebarView("home")}>
                  <span>Home</span>
                </button>
                <button className={`flex w-full items-center justify-between rounded-2xl px-4 py-3 text-left transition ${sidebarView === "dashboard" ? "bg-white text-slate-900 shadow-lg" : "text-slate-300 hover:bg-white/10"}`} onClick={() => setSidebarView("dashboard")}>
                  <span>Dashboard</span>
                  
                </button>

                <div className="space-y-2">
                  <button className={`flex w-full items-center justify-between rounded-2xl px-4 py-3 text-left transition ${sidebarView === "current" ? "bg-white text-slate-900 shadow-lg" : "text-slate-300 hover:bg-white/10"}`} onClick={() => setSidebarView("current")}>
                    <span>Current Herd</span>
                    
                  </button>
                  {sidebarView === "current" && (
                    <div className="ml-3 space-y-2 border-l border-white/10 pl-3">
                      <button className={`w-full rounded-2xl px-4 py-2 text-left text-sm transition ${currentHerdSex === "Female" ? "bg-emerald-500 text-white" : "text-slate-300 hover:bg-white/10"}`} onClick={() => setCurrentHerdSex("Female")}>Female</button>
                      <button className={`w-full rounded-2xl px-4 py-2 text-left text-sm transition ${currentHerdSex === "Male" ? "bg-emerald-500 text-white" : "text-slate-300 hover:bg-white/10"}`} onClick={() => setCurrentHerdSex("Male")}>Male</button>
                    </div>
                  )}
                </div>

                <div className="space-y-2">
                  <button className={`flex w-full items-center justify-between rounded-2xl px-4 py-3 text-left transition ${sidebarView === "archives" ? "bg-white text-slate-900 shadow-lg" : "text-slate-300 hover:bg-white/10"}`} onClick={() => setSidebarView("archives")}>
                    <span>Archives</span>
                    
                  </button>
                  {sidebarView === "archives" && (
                    <div className="ml-3 space-y-2 border-l border-white/10 pl-3">
                      <button className={`w-full rounded-2xl px-4 py-2 text-left text-sm transition ${archiveHerdSex === "Female" ? "bg-emerald-500 text-white" : "text-slate-300 hover:bg-white/10"}`} onClick={() => setArchiveHerdSex("Female")}>Female</button>
                      <button className={`w-full rounded-2xl px-4 py-2 text-left text-sm transition ${archiveHerdSex === "Male" ? "bg-emerald-500 text-white" : "text-slate-300 hover:bg-white/10"}`} onClick={() => setArchiveHerdSex("Male")}>Male</button>
                    </div>
                  )}
                </div>

                <button className={`flex w-full items-center justify-between rounded-2xl px-4 py-3 text-left transition ${sidebarView === "analytics" ? "bg-emerald-500 text-white shadow-lg" : "text-slate-300 hover:bg-white/10"}`} onClick={() => setSidebarView("analytics")}>
                  <span>Herd Analytics</span>
                  
                </button>
                <button className={`mt-2 flex w-full items-center justify-between rounded-2xl px-4 py-3 text-left transition ${sidebarView === "testday" ? "bg-emerald-500 text-white shadow-lg" : "text-slate-300 hover:bg-white/10"}`} onClick={() => setSidebarView("testday")}>
                  <span>Test day Records</span>
                  <span className="rounded-full bg-white/15 px-2 py-0.5 text-xs">WA/HA</span>
                </button>

                <button className={`mt-2 w-full rounded-2xl bg-gradient-to-r from-emerald-500 to-cyan-500 px-4 py-3 font-medium text-white shadow-lg transition hover:opacity-95 ${sidebarView === "add" ? "ring-2 ring-white/40" : ""}`} onClick={() => { setSidebarView("add"); setEditAnimalId(null); setNewAnimal({ ...emptyAnimal }); }}>
                  Add Animal
                </button>
              </div>
            </div>


          </aside>

          <div className="space-y-6">
            <div className="rounded-[32px] border border-white/70 bg-white/86 p-6 shadow-[0_24px_70px_rgba(15,23,42,0.08)] backdrop-blur-xl">
              <div className="flex flex-col gap-5 lg:flex-row lg:items-center lg:justify-between">
                <div className="space-y-3">
                  <div>
                    <div className="text-4xl font-semibold tracking-tight text-slate-950">DairyScope</div>
                    <div className="mt-2 max-w-2xl text-sm leading-6 text-slate-500">Smart Eyes for Your Smart Herd</div>
                  </div>
                </div>

              </div>
            </div>


        {sidebarView === "analytics" && (
          <Section title="Analytical Summary">
            <div className="grid gap-5 lg:grid-cols-2">
              <div className="rounded-2xl border border-emerald-100 bg-emerald-50/60 p-4">
                <div className="mb-3 text-xl font-semibold text-emerald-900">Monthly Summary · Financial Year</div>
                <div className="mb-4 grid gap-4 md:grid-cols-2">
                  <SelectField label="Financial Year" value={selectedFinancialYear} onChange={(v) => { setSelectedFinancialYear(v); setSummaryDetail(null); }} options={financialYearOptions} />
                  <SelectField label="Month" value={selectedFinancialMonth} onChange={(v) => { setSelectedFinancialMonth(v); setSummaryDetail(null); }} options={["Overall","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec","Jan","Feb","Mar"]} />
                </div>
                <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70 rounded-2xl border border-emerald-100 bg-white p-3">
                  <table className="min-w-full border-collapse text-sm">
                    <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Month","Calvings","Stillbirths","Abortions","Mortality","Lactations Completed"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                    <tbody>
                      {monthlyFinancialSummary.map((r) => (
                        <tr key={`fy-${r.month}`}>
                          <td className="border border-emerald-100 px-2 py-2">{r.month}</td>
                          <td className="border border-emerald-100 px-2 py-2">{r.calvings > 0 ? <button className="font-semibold text-emerald-700 underline underline-offset-2" onClick={() => setSummaryDetail({ type: "calvings", month: r.month })}>{r.calvings}</button> : r.calvings}</td>
                          <td className="border border-emerald-100 px-2 py-2">{r.stillbirths > 0 ? <button className="font-semibold text-emerald-700 underline underline-offset-2" onClick={() => setSummaryDetail({ type: "stillbirths", month: r.month })}>{r.stillbirths}</button> : r.stillbirths}</td>
                          <td className="border border-emerald-100 px-2 py-2">{r.abortions > 0 ? <button className="font-semibold text-emerald-700 underline underline-offset-2" onClick={() => setSummaryDetail({ type: "abortions", month: r.month })}>{r.abortions}</button> : r.abortions}</td>
                          <td className="border border-emerald-100 px-2 py-2">{r.mortality > 0 ? <button className="font-semibold text-emerald-700 underline underline-offset-2" onClick={() => setSummaryDetail({ type: "mortality", month: r.month })}>{r.mortality}</button> : r.mortality}</td>
                          <td className="border border-emerald-100 px-2 py-2">{r.lactationsCompleted > 0 ? <button className="font-semibold text-emerald-700 underline underline-offset-2" onClick={() => setSummaryDetail({ type: "lactationsCompleted", month: r.month })}>{r.lactationsCompleted}</button> : r.lactationsCompleted}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <div className="mt-3 text-sm text-slate-600">Financial-year reporting runs from April to March.</div>
                {summaryDetail && (
                  <SummaryDetailTable
                    detailType={summaryDetail.type}
                    rows={buildMonthlyEventDetails(normalizedAnimals, selectedFinancialYearNum, summaryDetail.month, summaryDetail.type)}
                    monthLabel={summaryDetail.month}
                    financialYearLabel={financialYearOptions.find((o) => String(o.value) === String(selectedFinancialYear))?.label || String(selectedFinancialYear)}
                    onClose={() => setSummaryDetail(null)}
                  />
                )}
              </div>

              <div className="rounded-2xl border border-emerald-100 bg-emerald-50/60 p-4">
                <div className="mb-3 text-xl font-semibold text-emerald-900">Conception Dashboard · Calendar Year</div>
                <div className="mb-4 grid gap-4 md:grid-cols-2">
                  <SelectField label="Calendar Year" value={selectedCalendarYear} onChange={setSelectedCalendarYear} options={calendarYearOptions} />
                  <SelectField label="Month" value={selectedCalendarMonth} onChange={setSelectedCalendarMonth} options={["Overall","Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]} />
                </div>
                <div className="mb-4 grid gap-4 md:grid-cols-3">
                  <StatCard title="Total AI" value={annualConceptionSummary.totalAI} />
                  <StatCard title="Conceived" value={annualConceptionSummary.conceived} />
                  <StatCard title="CR %" value={annualConceptionSummary.crPct} />
                </div>
                <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70 rounded-2xl border border-emerald-100 bg-white p-3">
                  <table className="min-w-full border-collapse text-sm">
                    <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Month","Total AI","Total Conceived","Conception Rate %"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                    <tbody>
                      {monthlyConceptionRows.map((r) => (
                        <tr key={`cy-${r.month}`}>
                          <td className="border border-emerald-100 px-2 py-2">{r.totalAI > 0 ? <button className="font-semibold text-emerald-700 underline underline-offset-2" onClick={() => setSelectedConceptionDetailMonth(r.month)}>{r.month}</button> : r.month}</td>
                          <td className="border border-emerald-100 px-2 py-2">{r.totalAI}</td>
                          <td className="border border-emerald-100 px-2 py-2">{r.conceived}</td>
                          <td className="border border-emerald-100 px-2 py-2">{r.crPct}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <div className="mt-3 text-sm text-slate-600">Conception reporting runs from January to December.</div>
                {selectedConceptionDetailMonth && (
                  <div className="mt-4 rounded-2xl border border-emerald-100 bg-white p-4">
                    <div className="mb-3 flex items-center justify-between gap-3">
                      <div>
                        <div className="text-lg font-semibold text-emerald-900">AI details · {selectedConceptionDetailMonth} {selectedCalendarYearNum}</div>
                        <div className="text-sm text-slate-600">All inseminations recorded during the selected month.</div>
                      </div>
                      <button className="rounded-xl border border-emerald-200 px-3 py-2 text-sm font-medium text-emerald-700 hover:bg-emerald-50" onClick={() => setSelectedConceptionDetailMonth(null)}>Close</button>
                    </div>
                    <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
                      <table className="min-w-full border-collapse text-sm">
                        <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Animal inseminated","Date of last calving","No. of AI so far","Bull used for current AI","Date of current AI","Result of insemination"].map((h)=><th key={h} className="whitespace-nowrap border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                        <tbody>
                          {conceptionDetailRows.map((row, idx) => (
                            <tr key={`conception-detail-${idx}`}>
                              <td className="border border-emerald-100 px-2 py-2">{row.tagNo}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.lastCalvingDate}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.totalAISoFar}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.bullUsed}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.currentAIDate}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.inseminationResult}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                    {conceptionDetailRows.length === 0 && <div className="mt-3 text-sm text-slate-500">No AI records found for this month.</div>}
                  </div>
                )}
              </div>
            </div>

            <div className="mt-5 grid gap-5 lg:grid-cols-2">
              <div className="rounded-2xl border border-emerald-100 bg-white p-4">
                <div className="mb-3 text-lg font-semibold text-emerald-900">Quarter-wise Conception Rate</div>
                <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
                  <table className="min-w-full border-collapse text-sm">
                    <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Quarter","No. of AI","Pregnant animals","CR %"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                    <tbody>
                      {quarterWiseConceptionRows.map((r)=><tr key={r.quarter}>
                        <td className="border border-emerald-100 px-2 py-2">{r.quarter}</td>
                        <td className="border border-emerald-100 px-2 py-2">{r.totalAI}</td>
                        <td className="border border-emerald-100 px-2 py-2">{r.conceived}</td>
                        <td className="border border-emerald-100 px-2 py-2">{r.crPct}</td>
                      </tr>)}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="rounded-2xl border border-emerald-100 bg-white p-4">
                <div className="mb-3 text-lg font-semibold text-emerald-900">Bull-wise Conception Rate</div>
                <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
                  <table className="min-w-full border-collapse text-sm">
                    <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Bull No.","Set No.","Total No. of AI","Total Conceived","CR %"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                    <tbody>
                      {bullWiseConceptionRows.map((r)=><tr key={`${r.bullNo}-${r.setNo}`}>
                        <td className="border border-emerald-100 px-2 py-2">{r.bullNo}</td>
                        <td className="border border-emerald-100 px-2 py-2">{r.setNo || "—"}</td>
                        <td className="border border-emerald-100 px-2 py-2">{r.totalAI}</td>
                        <td className="border border-emerald-100 px-2 py-2">{r.conceived}</td>
                        <td className="border border-emerald-100 px-2 py-2">{r.crPct}</td>
                      </tr>)}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>

            <div className="mt-5 rounded-2xl border border-emerald-100 bg-white p-4">
              <div className="mb-3 text-lg font-semibold text-emerald-900">Female Conception Rate by AI number (nth)</div>
              <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
                <table className="min-w-full border-collapse text-sm">
                  <thead className="bg-slate-50/90">
                    <tr className="bg-emerald-50 text-left text-emerald-900">
                      <th className="border border-emerald-100 px-2 py-2">Group</th>
                      <th className="border border-emerald-100 px-2 py-2">1st AI</th>
                      <th className="border border-emerald-100 px-2 py-2">2nd AI</th>
                      <th className="border border-emerald-100 px-2 py-2">3rd AI</th>
                      <th className="border border-emerald-100 px-2 py-2">4th & above</th>
                    </tr>
                  </thead>
                  <tbody>
                    {["Heifer","Milk+ dry"].map((grp)=><tr key={grp}>
                      <td className="border border-emerald-100 px-2 py-2 font-medium">{grp}</td>
                      {[1,2,3,4].map((nth)=><td key={`${grp}-${nth}`} className="border border-emerald-100 px-2 py-2">{femaleConceptionByNthAI[grp][nth].ai}/{femaleConceptionByNthAI[grp][nth].conceived} ({femaleConceptionByNthAI[grp][nth].crPct}%)</td>)}
                    </tr>)}
                  </tbody>
                </table>
              </div>
            </div>



            <div className="mt-5 flex justify-end">
              <button
                className="rounded-xl bg-emerald-600 px-4 py-2 font-medium text-white shadow-sm transition hover:bg-emerald-700"
                onClick={exportAnalyticsSummaryPdf}
              >
                Export Present View PDF
              </button>
            </div>
          </Section>
        )}

        {sidebarView === "testday" && (
          <Section title="Test day Records">
            <div className="rounded-2xl border border-emerald-100 bg-white p-4">
              <div className="mb-3 flex flex-col gap-2 md:flex-row md:items-end md:justify-between">
                <div>
                  <div className="text-lg font-semibold text-emerald-900">WA / HA Friday Milk Sheet</div>
                  <div className="text-sm text-slate-600">Download a Friday milk-entry sheet, fill it in Excel, then upload it back to update herd WA/HA and each animal’s Friday production record.</div>
                </div>
                <div className="grid gap-3 md:grid-cols-[180px_auto_auto] md:items-end">
                  <DateField label="Friday date" value={selectedWAFriday} onChange={setSelectedWAFriday} />
                  <button className="rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-2 font-medium text-emerald-800 hover:bg-emerald-100" onClick={downloadWAFridayTemplate}>Download Friday Sheet</button>
                  <button className="rounded-xl bg-emerald-600 px-4 py-2 font-medium text-white hover:bg-emerald-700" onClick={triggerWAUpload}>Upload Filled Sheet</button>
                </div>
              </div>
              <input ref={waUploadInputRef} type="file" accept=".csv,text/csv,.txt,.xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel" className="hidden" onChange={handleWAUploadFile} />
              <div className="mb-4 rounded-xl border border-emerald-100 bg-emerald-50 p-3 text-sm text-slate-700">{waUploadMessage || `Selected Friday: ${normalizeDisplayDate(selectedWAFriday) || "—"}. Eligible milk animals: ${waEligibleAnimals.length}.`}</div>
              <div className="mb-4 grid gap-4 md:grid-cols-5">
                <StatCard title="Milk animals" value={waFridaySummary.milkAnimals} />
                <StatCard title="Dry animals" value={waFridaySummary.dryAnimals} />
                <StatCard title="Total milk" value={waFridaySummary.totalMilk} />
                <StatCard title="WA" value={waFridaySummary.wa} />
                <StatCard title="HA" value={waFridaySummary.ha} />
              </div>
              <div className="grid gap-5 lg:grid-cols-2">
                <div>
                  <div className="mb-2 text-sm font-semibold text-emerald-900">Animals included in selected Friday sheet</div>
                  <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
                    <table className="min-w-full border-collapse text-sm">
                      <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Tag No.","Parity","Calving Date","Existing Friday Milk"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                      <tbody>
                        {waEligibleAnimals.length ? waEligibleAnimals.map((animal) => {
                          const lactation = getLactationForDate(animal, selectedWAFriday) || getCurrentOrLatestLactation(animal);
                          const existing = lactation?.fridayRecords?.find((r) => normalizeDisplayDate(r.date || "") === normalizeDisplayDate(selectedWAFriday));
                          return <tr key={`wa-eligible-${animal.id}`}>
                            <td className="border border-emerald-100 px-2 py-2">{animal.tagNo}</td>
                            <td className="border border-emerald-100 px-2 py-2">{lactation?.parityNo || "—"}</td>
                            <td className="border border-emerald-100 px-2 py-2">{lactation?.calvingDate || "—"}</td>
                            <td className="border border-emerald-100 px-2 py-2">{existing?.totalDailyYield || "—"}</td>
                          </tr>;
                        }) : <tr><td colSpan={4} className="border border-emerald-100 px-2 py-3 text-slate-500">No milk animals are available for the selected Friday.</td></tr>}
                      </tbody>
                    </table>
                  </div>
                </div>
                <div>
                  <div className="mb-2 text-sm font-semibold text-emerald-900">Saved Friday WA / HA history</div>
                  <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
                    <table className="min-w-full border-collapse text-sm">
                      <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Friday","Milk animals","Dry animals","Total milk","WA","HA"].map((h)=><th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                      <tbody>
                        {waHistoryRows.length ? waHistoryRows.slice(0, 20).map((row) => <tr key={`wa-history-${row.date}`}>
                          <td className="border border-emerald-100 px-2 py-2">{row.date}</td>
                          <td className="border border-emerald-100 px-2 py-2">{row.milkAnimals}</td>
                          <td className="border border-emerald-100 px-2 py-2">{row.dryAnimals}</td>
                          <td className="border border-emerald-100 px-2 py-2">{row.totalMilk}</td>
                          <td className="border border-emerald-100 px-2 py-2">{row.wa}</td>
                          <td className="border border-emerald-100 px-2 py-2">{row.ha}</td>
                        </tr>) : <tr><td colSpan={6} className="border border-emerald-100 px-2 py-3 text-slate-500">No uploaded Friday milk sheets yet.</td></tr>}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            </div>
          </Section>
        )}

        {(sidebarView === "add" || showAdd) && (
          <Section title={editAnimalId ? "Edit Animal" : "Add Animal"}>
            <Grid>
              <SelectField label="Breed" value={newAnimal.breed} onChange={(v) => setNewAnimal((s) => ({ ...s, breed: v }))} options={BREEDS} />
              <TextField label="Tag No." value={newAnimal.tagNo} onChange={(v) => setNewAnimal((s) => ({ ...s, tagNo: v }))} />
              <DateField label="Date of birth" value={newAnimal.dob} onChange={(v) => setNewAnimal((s) => ({ ...s, dob: v }))} />
              <SelectField label="Category" value={newAnimal.category} onChange={handleFormCategoryChange} options={SEX_OPTIONS} />
              <TextField label="Identification mark" value={newAnimal.identificationMark} onChange={(v) => setNewAnimal((s) => ({ ...s, identificationMark: v }))} />
              <SelectField label="Status" value={newAnimal.status} onChange={handleFormStatusChange} options={STATUS_OPTIONS} />
              {newAnimal.category === "Male" && (
                <>
                  <SelectField label="Selected for breeding" value={newAnimal.isBreedingBull || "No"} onChange={(v) => setNewAnimal((s) => normalizeAnimalFormData({ ...s, isBreedingBull: v }))} options={["No", "Yes"]} />
                  {newAnimal.isBreedingBull === "Yes" && <TextField label="Included as breeding in which set (Roman numerals only)" value={newAnimal.breedingSet || ""} onChange={(v) => setNewAnimal((s) => ({ ...s, breedingSet: normalizeRomanInput(v) }))} />}
                </>
              )}
              {newAnimal.status !== "Active (present in herd)" && (
                <>
                  <DateField label="Date of Death / Culling" value={newAnimal.exitDate || ""} onChange={(v) => setNewAnimal((s) => ({ ...s, exitDate: v }))} />
                  <AreaField label="Reason of Death / Culling" value={newAnimal.exitReason || ""} onChange={(v) => setNewAnimal((s) => ({ ...s, exitReason: v }))} rows={3} />
                </>
              )}
            </Grid>
            <div className="mt-4 flex gap-2">
              <button className="rounded-xl bg-emerald-600 px-4 py-2 font-medium text-white hover:bg-emerald-700" onClick={addAnimal}>{editAnimalId ? "Save Changes" : "Save Animal"}</button>
              <button className="rounded-xl border border-slate-300 bg-white px-4 py-2 hover:bg-slate-50" onClick={cancelForm}>Cancel</button>
            </div>
          </Section>
        )}

        

        
        {sidebarView === "home" && (
          <Section title="Home">
            <div className="grid gap-6 lg:grid-cols-2">
              <div className="rounded-[24px] border border-white/70 bg-white/92 p-6 shadow-[0_14px_30px_rgba(15,23,42,0.07)]">
                <div className="text-xs uppercase tracking-[0.2em] text-emerald-700">Network Project</div>
                <div className="mt-3 text-2xl font-semibold tracking-tight text-slate-900">Message Board</div>
                <div className="mt-3 text-sm leading-7 text-slate-600">
                  Space reserved for Network Project notes and announcements. You can add project-specific instructions,
                  targets, alerts, and reporting reminders here later.
                </div>
              </div>

              <div className="rounded-[24px] border border-white/70 bg-white/92 p-6 shadow-[0_14px_30px_rgba(15,23,42,0.07)]">
                <div className="text-xs uppercase tracking-[0.2em] text-cyan-700">DairyScope App</div>
                <div className="mt-3 text-2xl font-semibold tracking-tight text-slate-900">Application Notes</div>
                <div className="mt-3 text-sm leading-7 text-slate-600">
                  Space reserved for app guidance, version notes, workflow instructions, and user-facing help content.
                </div>
              </div>

              <div className="rounded-[24px] border border-white/70 bg-white/92 p-6 shadow-[0_14px_30px_rgba(15,23,42,0.07)]">
                <div className="text-xs uppercase tracking-[0.2em] text-violet-700">CIRB</div>
                <div className="mt-3 text-2xl font-semibold tracking-tight text-slate-900">Institute Messages</div>
                <div className="mt-3 text-sm leading-7 text-slate-600">
                  Space reserved for CIRB notices, internal communication, and institute-level updates to be added later.
                </div>
              </div>

              <div className="rounded-[24px] border border-white/70 bg-white/92 p-6 shadow-[0_14px_30px_rgba(15,23,42,0.07)]">
                <div className="text-xs uppercase tracking-[0.2em] text-amber-700">ICAR</div>
                <div className="mt-3 text-2xl font-semibold tracking-tight text-slate-900">Organisation Messages</div>
                <div className="mt-3 text-sm leading-7 text-slate-600">
                  Space reserved for ICAR circulars, organisation-wide communication, and policy updates to be added later.
                </div>
              </div>
            </div>
          </Section>
        )}

{sidebarView === "dashboard" && (
          <>
            <Section title="Herd Snapshot">
              <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
                <table className="min-w-full text-sm">
                  <thead className="bg-slate-50/90">
                    <tr>
                      <th className="whitespace-nowrap px-4 py-3 text-left text-sm font-semibold text-slate-700">Category</th>
                      <th className="whitespace-nowrap px-4 py-3 text-left text-sm font-semibold text-slate-700">Count</th>
                    </tr>
                  </thead>
                  <tbody>
                    {herdSnapshotRows.map((row) => (
                      <tr key={row.label}>
                        <td className="whitespace-nowrap px-4 py-3 text-slate-700 font-medium">{row.label}</td>
                        <td className="whitespace-nowrap px-4 py-3 text-slate-700">{row.value}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </Section>

            <Section title="Reproductive Status · Animals in Milk (Days in Milk)">
              <DashboardMatrixTable columns={milkStatusSummary.columns} rows={milkStatusSummary.rows} />
            </Section>

            <div className="grid gap-6 xl:grid-cols-2">
              <Section title="Reproductive Status · Dry Animals">
                <DashboardSingleTable rows={dryStatusSummary} />
              </Section>

              <Section title="Reproductive Status · Heifers (Age in Months)">
                <DashboardMatrixTable columns={heiferStatusSummary.columns} rows={heiferStatusSummary.rows} />
              </Section>
            </div>
          </>
        )}

        {(sidebarView === "current" || sidebarView === "archives") && (
        <div className="grid grid-cols-1 gap-5 lg:grid-cols-[420px_1fr]">
          <Section title={registryTitle}>
            <TextField label="Search" value={search} onChange={setSearch} />
            <div className="mt-4 rounded-2xl border border-slate-100 bg-slate-50/80 px-4 py-3 text-sm text-slate-500">
              {sidebarView === "archives"
                ? `Showing ${archiveHerdSex.toLowerCase()} archived animals`
                : `Showing ${currentHerdSex.toLowerCase()} animals in the current herd`}
            </div>

            <div className="mt-4 grid gap-3">
              {registryAnimals.map((animal) => (
                <button
                  key={animal.id}
                  className={`rounded-2xl border px-4 py-4 text-left transition ${selectedId === animal.id ? "border-emerald-500 bg-emerald-50/70 shadow-sm" : "border-slate-200 bg-white/92 hover:border-emerald-300 hover:bg-emerald-50/40"}`}
                  onClick={() => { setSelectedId(animal.id); setDetailTab("pedigree"); }}
                >
                  <div className="font-semibold text-slate-900">{animal.tagNo}</div>
                  <div className="mt-1 text-sm text-slate-600">
                    {sidebarView === "archives"
                      ? `${animal.status} · ${animal.exitDate || "No exit date"}`
                      : animal.category === "Female"
                        ? `${animal.breed} · ${getFemaleLifecycle(animal)}`
                        : `${animal.breed} · ${animal.isBreedingBull === "Yes" ? `Breeding Bull (${animal.breedingSet || "Set blank"})` : "Male"}`}
                  </div>
                </button>
              ))}

              {registryAnimals.length === 0 && (
                <EmptyState
                  title={sidebarView === "archives" ? `No archived ${archiveHerdSex.toLowerCase()} animals` : `No ${currentHerdSex.toLowerCase()} animals in herd`}
                  description={sidebarView === "archives"
                    ? "Archived records matching this section will appear here."
                    : "Add animals or change the sidebar category to view a different section of the herd."}
                />
              )}
            </div>
          </Section>

          <div className="grid gap-5">
            <Section title="Selected Animal Preview">
              {uiSelectedAnimal ? (
                <div>
                  <div className="mb-3 flex justify-end gap-3">
                    <button className="rounded-xl border border-rose-300 bg-white px-4 py-2 text-rose-700 hover:bg-rose-50" onClick={deleteSelectedAnimal}>Delete Animal</button>
                    <button className="rounded-xl border border-emerald-300 bg-white px-4 py-2 text-emerald-800 hover:bg-emerald-50" onClick={startEditAnimal}>Edit Animal</button>
                  </div>
                  <div className="grid gap-4 md:grid-cols-2">
                    <div><span className="font-medium">Tag No.:</span> {uiSelectedAnimal.tagNo}</div>
                    <div><span className="font-medium">Breed:</span> {uiSelectedAnimal.breed}</div>
                    <div><span className="font-medium">DOB:</span> {uiSelectedAnimal.dob || "—"}</div>
                    <div><span className="font-medium">Sex:</span> {uiSelectedAnimal.category}</div>
                    <div><span className="font-medium">Status:</span> {uiSelectedAnimal.status}</div>
                    <div><span className="font-medium">Identification Mark:</span> {uiSelectedAnimal.identificationMark || "—"}</div>
                    <div><span className="font-medium">Current female category:</span> {uiSelectedAnimal.category === "Female" ? getFemaleLifecycle(uiSelectedAnimal) : "—"}</div>
                    {uiSelectedAnimal.category === "Male" && <div><span className="font-medium">Breeding bull:</span> {uiSelectedAnimal.isBreedingBull === "Yes" ? `Yes (${uiSelectedAnimal.breedingSet || "Set blank"})` : "No"}</div>}
                    {uiSelectedAnimal.status !== "Active (present in herd)" && (
                      <>
                        <div><span className="font-medium">Date of Death / Culling:</span> {uiSelectedAnimal.exitDate || "—"}</div>
                        <div><span className="font-medium">Reason of Death / Culling:</span> {uiSelectedAnimal.exitReason || "—"}</div>
                      </>
                    )}
                  </div>
                </div>
              ) : (
                <div className="text-slate-500">Select an animal from the registry to unlock pedigree, reproduction, calving, production, and analytics views.</div>
              )}
            </Section>

            {uiSelectedAnimal?.category === "Female" && (
              <Section title="Female Animal Tabs">
                <div className="mb-4 flex flex-wrap gap-3">
                  {FEMALE_TABS.map((tabName) => (
                    <button key={tabName} className={`rounded-xl border px-3 py-2 capitalize ${detailTab === tabName ? "border-emerald-600 bg-emerald-600 text-white" : "border-emerald-200 bg-white text-emerald-800 hover:bg-emerald-50"}`} onClick={() => setDetailTab(tabName)}>
                      {tabName === "history" ? "overall history sheet" : tabName}
                    </button>
                  ))}
                </div>

                {detailTab === "pedigree" && (
                  <Grid>
                    <TextField label="Sire" value={activeAnimal.femaleDetails.pedigree.sire} onChange={(v) => updateFemalePedigree("sire", v)} />
                    <TextField label="Dam" value={activeAnimal.femaleDetails.pedigree.dam} onChange={(v) => updateFemalePedigree("dam", v)} />
                    <TextField label="Sire's sire" value={activeAnimal.femaleDetails.pedigree.sireSire} onChange={(v) => updateFemalePedigree("sireSire", v)} />
                    <TextField label="Sire's dam" value={activeAnimal.femaleDetails.pedigree.sireDam} onChange={(v) => updateFemalePedigree("sireDam", v)} />
                    <TextField label="Dam's sire" value={activeAnimal.femaleDetails.pedigree.damSire} onChange={(v) => updateFemalePedigree("damSire", v)} />
                    <TextField label="Dam's dam" value={activeAnimal.femaleDetails.pedigree.damDam} onChange={(v) => updateFemalePedigree("damDam", v)} />
                    <TextField label="Great-grandsire (SSS)" value={activeAnimal.femaleDetails.pedigree.sireSireSire} onChange={(v) => updateFemalePedigree("sireSireSire", v)} />
                    <TextField label="Great-granddam (SSD)" value={activeAnimal.femaleDetails.pedigree.sireSireDam} onChange={(v) => updateFemalePedigree("sireSireDam", v)} />
                    <TextField label="Great-grandsire (SDS)" value={activeAnimal.femaleDetails.pedigree.sireDamSire} onChange={(v) => updateFemalePedigree("sireDamSire", v)} />
                    <TextField label="Great-granddam (SDD)" value={activeAnimal.femaleDetails.pedigree.sireDamDam} onChange={(v) => updateFemalePedigree("sireDamDam", v)} />
                    <TextField label="Great-grandsire (DSS)" value={activeAnimal.femaleDetails.pedigree.damSireSire} onChange={(v) => updateFemalePedigree("damSireSire", v)} />
                    <TextField label="Great-granddam (DSD)" value={activeAnimal.femaleDetails.pedigree.damSireDam} onChange={(v) => updateFemalePedigree("damSireDam", v)} />
                    <TextField label="Great-grandsire (DDS)" value={activeAnimal.femaleDetails.pedigree.damDamSire} onChange={(v) => updateFemalePedigree("damDamSire", v)} />
                    <TextField label="Great-granddam (DDD)" value={activeAnimal.femaleDetails.pedigree.damDamDam} onChange={(v) => updateFemalePedigree("damDamDam", v)} />
                  </Grid>
                )}

                {detailTab === "reproduction" && selectedReproParity && reproSummary && (
                  <div className="space-y-5">
                    <div className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3">
                      <div className="grid gap-4 md:grid-cols-3">
                        <div className="flex flex-col gap-1 text-sm">
                          <span>Repro parity</span>
                          <div className="flex items-center gap-2">
                            <button className="flex h-12 w-12 items-center justify-center rounded-2xl border border-emerald-300 bg-white text-3xl font-bold text-emerald-800 hover:bg-emerald-50 disabled:opacity-50" onClick={decrementReproParity} disabled={Number(activeAnimal.femaleDetails.selectedReproParity || 0) <= 0}>−</button>
                            <input className="w-24 rounded-xl border border-emerald-200 px-3 py-2 text-center font-semibold focus:border-emerald-500 focus:outline-none" value={activeAnimal.femaleDetails.selectedReproParity} readOnly />
                            <button className="flex h-12 w-12 items-center justify-center rounded-2xl border border-emerald-300 bg-white text-3xl font-bold text-emerald-800 hover:bg-emerald-50" onClick={incrementReproParity}>+</button>
                          </div>
                        </div>
                        <TextField label="Stage" value={reproSummary.parityLabel} onChange={() => {}} readOnly />
                        <TextField label="Last AI date" value={reproSummary.lastAIDate || ""} onChange={() => {}} readOnly />
                        <DateField label="Conception date" value={selectedReproParity.conceptionDate || ""} onChange={() => {}} readOnly />
                        <TextField label="Expected calving date" value={selectedReproParity.expectedCalvingDate || ""} onChange={() => {}} readOnly />
                        <TextField label="Number of services" value={String(reproSummary.services)} onChange={() => {}} readOnly />
                      </div>
                      <div className="mt-3"><AreaField label="Remarks" value={selectedReproParity.remarks || ""} onChange={(v) => updateSelectedRepro("remarks", v)} rows={3} /></div>
                    </div>
                    <div className="rounded-2xl border border-emerald-100 bg-white p-4 shadow-sm">
                      <div className="mb-3 text-base font-semibold text-emerald-900">Mate Selection</div>
                      <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
                        <table className="min-w-full border-collapse text-sm">
                          <thead className="bg-slate-50/90">
                            <tr className="bg-emerald-50 text-left text-emerald-900">
                              <th className="border border-emerald-100 px-2 py-2">Bull No.</th>
                              <th className="border border-emerald-100 px-2 py-2">Set No.</th>
                              <th className="border border-emerald-100 px-2 py-2">Estimated Inbreeding %</th>
                              <th className="border border-emerald-100 px-2 py-2">Status</th>
                              <th className="border border-emerald-100 px-2 py-2">Reason</th>
                              <th className="border border-emerald-100 px-2 py-2">Action</th>
                            </tr>
                          </thead>
                          <tbody>
                            {mateSelectionRows.map((row) => (
                              <tr key={row.bull.id}>
                                <td className="border border-emerald-100 px-2 py-2">{row.bull.tagNo}</td>
                                <td className="border border-emerald-100 px-2 py-2">{row.bull.breedingSet || "—"}</td>
                                <td className="border border-emerald-100 px-2 py-2">{row.inbreedingPct}</td>
                                <td className="border border-emerald-100 px-2 py-2">{row.status}</td>
                                <td className="border border-emerald-100 px-2 py-2">{row.reason}</td>
                                <td className="border border-emerald-100 px-2 py-2">
                                  {row.status !== "Avoid" ? (
                                    <button
                                      className="rounded-xl border border-emerald-300 bg-white px-3 py-1 text-emerald-800 hover:bg-emerald-50"
                                      onClick={() => applyBullToSelectedParity(row.bull)}
                                    >
                                      Use
                                    </button>
                                  ) : (
                                    <span className="text-slate-400">Blocked</span>
                                  )}
                                </td>
                              </tr>
                            ))}
                            {mateSelectionRows.length === 0 && (
                              <tr>
                                <td colSpan={6} className="border border-emerald-100 px-2 py-3 text-center text-slate-500">
                                  No active breeding bulls available.
                                </td>
                              </tr>
                            )}
                          </tbody>
                        </table>
                      </div>
                    </div>
                    <div>
                      <div className="mb-2 font-semibold">AI details in selected parity</div>
                      <div className="grid gap-4">
                        {selectedReproParity.aiRecords.length === 0 ? <div className="rounded-xl border border-emerald-100 bg-white p-3 text-sm text-slate-500">No AI attempts entered yet for this parity.</div> : selectedReproParity.aiRecords.map((rec, idx) => (
                          <div key={`ai-${idx}`} className="rounded-2xl border border-emerald-100 bg-white p-3">
                            <Grid>
                              <DateField label={`AI ${idx + 1} date`} value={rec.aiDate || ""} onChange={(v) => updateAIRecord(idx, "aiDate", v)} />
                              <TextField label="Bull No." value={rec.aiBullNo || ""} onChange={(v) => updateAIRecord(idx, "aiBullNo", v)} />
                              <TextField label="Set No." value={rec.aiSetNo || ""} onChange={(v) => updateAIRecord(idx, "aiSetNo", v)} />
                              <SelectField label="Result" value={rec.result || "Pending"} onChange={(v) => updateAIRecord(idx, "result", v)} options={AI_RESULTS} />
                            </Grid>
                          </div>
                        ))}
                      </div>
                      <div className="mt-3 flex gap-3">
                        <button className="flex h-14 w-14 items-center justify-center rounded-2xl bg-emerald-600 text-4xl font-bold text-white hover:bg-emerald-700" onClick={addAIRecord}>+</button>
                        <button className="flex h-14 w-14 items-center justify-center rounded-2xl border border-slate-300 bg-white text-4xl font-bold text-slate-700 hover:bg-slate-50" onClick={removeAIRecord}>−</button>
                      </div>
                    </div>
                  </div>
                )}

                {detailTab === "calving" && (
                  <div className="space-y-5">
                    {activeAnimal.femaleDetails.calvingParities.map((cp, idx) => {
                      const metrics = computeCalvingMetrics(selectedAnimal, cp.parityNo);
                      const autoCalfSire = getCalfSireForCalving(selectedAnimal, cp.parityNo);
                      const showNormalFields = cp.calvingOutcome === "Normal calving";
                      return (
                        <div key={`calving-${cp.parityNo}`} className="rounded-2xl border border-emerald-100 bg-white p-4">
                          <div className="mb-3 text-base font-semibold text-emerald-900">Calving parity {cp.parityNo}</div>
                          <Grid>
                            <DateField label="Calving date" value={cp.calvingDate || ""} onChange={(v) => updateCalvingParity(idx, "calvingDate", v)} />
                            <SelectField label="Calving outcome" value={cp.calvingOutcome || "Normal calving"} onChange={(v) => updateCalvingParity(idx, "calvingOutcome", v)} options={CALVING_OUTCOMES} />
                            <TextField label="AFC (days)" value={metrics.afc ?? ""} onChange={() => {}} readOnly />
                            <TextField label="Gestation period (days)" value={metrics.gestationPeriod ?? ""} onChange={() => {}} readOnly />
                            <TextField label="Service period (days)" value={metrics.servicePeriod ?? ""} onChange={() => {}} readOnly />
                            <TextField label="Calving interval (days)" value={metrics.calvingInterval ?? ""} onChange={() => {}} readOnly />
                            {showNormalFields && (
                              <>
                                <SelectField label="Calf sex" value={cp.calfSex || ""} onChange={(v) => updateCalvingParity(idx, "calfSex", v)} options={["", ...SEX_OPTIONS]} />
                                <TextField label="Calf tag no. (auto-adds calf to herd)" value={cp.calfTag || ""} onChange={(v) => updateCalvingParity(idx, "calfTag", v)} />
                                <TextField label="Calf sire (auto)" value={autoCalfSire || cp.calfSire || ""} onChange={() => {}} readOnly />
                              </>
                            )}
                          </Grid>
                          <div className="mt-3"><AreaField label="Remarks" value={cp.remarks || ""} onChange={(v) => updateCalvingParity(idx, "remarks", v)} rows={3} /></div>
                        </div>
                      );
                    })}
                    <div className="flex gap-3">
                      <button className="flex h-14 w-14 items-center justify-center rounded-2xl bg-emerald-600 text-4xl font-bold text-white hover:bg-emerald-700" onClick={incrementCalvingParity}>+</button>
                      <button className="flex h-14 w-14 items-center justify-center rounded-2xl border border-slate-300 bg-white text-4xl font-bold text-slate-700 hover:bg-slate-50" onClick={decrementCalvingParity}>−</button>
                    </div>
                  </div>
                )}

                {detailTab === "production" && selectedLactation && (
                  <div className="space-y-5">
                    <div className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3">
                      <Grid>
                        <SelectField label="Select parity" value={activeAnimal.femaleDetails.selectedProductionParity} onChange={selectProductionParity} options={activeAnimal.femaleDetails.productionLactations.map((l) => String(l.parityNo))} />
                        <DateField label="Calving date" value={selectedLactation.calvingDate || ""} onChange={() => {}} readOnly />
                        <DateField label="Dry date" value={selectedLactation.dryDate || ""} onChange={(v) => updateSelectedLactation("dryDate", v)} />
                        <SelectField label="Entry mode" value={selectedLactation.entryMode || "Manual"} onChange={(v) => updateSelectedLactation("entryMode", v)} options={ENTRY_MODES} />
                        <TextField label="Lactation length (days)" value={productionMetrics.lactationLength || ""} onChange={() => {}} readOnly />
                        <TextField label="Peak yield" value={productionMetrics.peakYield || ""} onChange={() => {}} readOnly />
                      </Grid>
                    </div>
                    {selectedLactation.entryMode === "Manual" ? (
                      <div className="rounded-2xl border border-emerald-100 bg-white p-4"><Grid><TextField label="Total lactation milk" value={selectedLactation.manualSummary.totalLactationMilk || ""} onChange={(v) => updateManualSummary("totalLactationMilk", v)} /><TextField label="Standard lactation milk" value={selectedLactation.manualSummary.standardLactationMilk || ""} onChange={(v) => updateManualSummary("standardLactationMilk", v)} /><TextField label="Peak yield" value={selectedLactation.manualSummary.peakYield || ""} onChange={(v) => updateManualSummary("peakYield", v)} /></Grid></div>
                    ) : (
                      <div className="space-y-3">
                        <div className="rounded-2xl border border-emerald-100 bg-white p-4">
                          <div className="mb-3 text-sm text-slate-600">First recordable Friday: {firstRecordableFriday(selectedLactation.calvingDate) || "—"}</div>
                          <div className="grid gap-4">
                            {(selectedLactation.fridayRecords || []).length === 0 ? <div className="rounded-xl border border-emerald-100 bg-white p-3 text-sm text-slate-500">Press + to generate the first recordable Friday and successive Friday rows.</div> : selectedLactation.fridayRecords.map((rec, idx) => (
                              <div key={`fr-${idx}`} className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3">
                                <Grid>
                                  <TextField label={`Friday ${idx + 1} date`} value={rec.date || ""} onChange={() => {}} readOnly />
                                  <TextField label="Morning milk" value={rec.morningMilk || ""} onChange={(v) => updateFridayRecord(idx, "morningMilk", v)} />
                                  <TextField label="Evening milk" value={rec.eveningMilk || ""} onChange={(v) => updateFridayRecord(idx, "eveningMilk", v)} />
                                  <TextField label="Total Daily Yield" value={rec.totalDailyYield || ""} onChange={() => {}} readOnly />
                                  <TextField label="Fat %" value={rec.fatPct || ""} onChange={(v) => updateFridayRecord(idx, "fatPct", v)} />
                                  <TextField label="SNF %" value={rec.snfPct || ""} onChange={(v) => updateFridayRecord(idx, "snfPct", v)} />
                                  <TextField label="TS %" value={rec.tsPct || ""} onChange={(v) => updateFridayRecord(idx, "tsPct", v)} />
                                </Grid>
                              </div>
                            ))}
                          </div>
                          <div className="mt-3 flex gap-3"><button className="flex h-14 w-14 items-center justify-center rounded-2xl bg-emerald-600 text-4xl font-bold text-white hover:bg-emerald-700" onClick={addFridayRecord}>+</button><button className="flex h-14 w-14 items-center justify-center rounded-2xl border border-slate-300 bg-white text-4xl font-bold text-slate-700 hover:bg-slate-50" onClick={removeFridayRecord}>−</button></div>
                        </div>
                        <div className="grid gap-4 md:grid-cols-3">
                          <StatCard
                            title="Total lactation milk"
                            value={productionMetrics.totalLactationMilk.toFixed(1)}
                            onClick={() => setShowMonthlyTLMBreakup((prev) => !prev)}
                            hint="Click to view month-wise split"
                          />
                          <StatCard title="Standard lactation milk" value={productionMetrics.standardLactationMilk.toFixed(1)} />
                          <StatCard title="Peak yield" value={productionMetrics.peakYield.toFixed(1)} />
                        </div>
                        {showMonthlyTLMBreakup && (
                          <div className="rounded-2xl border border-emerald-100 bg-white p-4">
                            <div className="mb-3 flex items-center justify-between gap-3">
                              <div>
                                <div className="text-base font-semibold text-emerald-900">Month-wise Total Lactation Milk split</div>
                                <div className="text-sm text-slate-600">Accumulated from Friday records up to drying date.</div>
                              </div>
                              <button type="button" className="rounded-xl border border-slate-300 px-3 py-2 text-sm text-slate-700 hover:bg-slate-50" onClick={() => setShowMonthlyTLMBreakup(false)}>Close</button>
                            </div>
                            {monthlyTLMBreakup.length ? (
                              <div className="overflow-x-auto rounded-2xl border border-emerald-100">
                                <table className="min-w-full text-sm">
                                  <thead className="bg-emerald-50 text-emerald-900">
                                    <tr>
                                      <th className="border border-emerald-100 px-3 py-2 text-left">Month</th>
                                      <th className="border border-emerald-100 px-3 py-2 text-left">Milk yield</th>
                                    </tr>
                                  </thead>
                                  <tbody>
                                    {monthlyTLMBreakup.map((row) => (
                                      <tr key={row.month}>
                                        <td className="border border-emerald-100 px-3 py-2">{row.month}</td>
                                        <td className="border border-emerald-100 px-3 py-2">{row.milkYield.toFixed(1)}</td>
                                      </tr>
                                    ))}
                                  </tbody>
                                </table>
                              </div>
                            ) : <div className="rounded-xl border border-emerald-100 bg-emerald-50 p-3 text-sm text-slate-600">No month-wise split is available yet. Add Friday records and dry date as needed.</div>}
                          </div>
                        )}
                      </div>
                    )}
                  </div>
                )}

                {detailTab === "health" && selectedHealth && (
                  <div className="space-y-5">
                    <div className="flex flex-wrap gap-3">
                      {HEALTH_SUBTABS.map((sub) => <button key={sub.id} className={`rounded-xl border px-3 py-2 ${healthSubTab === sub.id ? "border-emerald-600 bg-emerald-600 text-white" : "border-emerald-200 bg-white text-emerald-800 hover:bg-emerald-50"}`} onClick={() => setHealthSubTab(sub.id)}>{sub.label}</button>)}
                    </div>
                    {healthSubTab === "bodyWeight" && (
                      <div className="rounded-2xl border border-emerald-100 bg-white p-4"><div className="mb-3 flex items-center justify-between"><div className="text-base font-semibold text-emerald-900">Body weight and recording date</div><div className="flex gap-3"><button className="flex h-12 w-12 items-center justify-center rounded-2xl bg-emerald-600 text-3xl font-bold text-white hover:bg-emerald-700" onClick={() => addHealthRecord(femaleTarget, "bodyWeightRecords", makeBodyWeightRecord())}>+</button><button className="flex h-12 w-12 items-center justify-center rounded-2xl border border-slate-300 bg-white text-3xl font-bold text-slate-700 hover:bg-slate-50" onClick={() => removeHealthRecord(femaleTarget, "bodyWeightRecords")}>−</button></div></div><div className="grid gap-4">{selectedHealth.bodyWeightRecords.map((rec, idx) => <div key={`bw-${idx}`} className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3"><Grid><DateField label="Recording date" value={rec.recordDate || ""} onChange={(v) => updateHealthRecord(femaleTarget, "bodyWeightRecords", idx, "recordDate", v)} /><TextField label="Body weight" value={rec.bodyWeight || ""} onChange={(v) => updateHealthRecord(femaleTarget, "bodyWeightRecords", idx, "bodyWeight", v)} /></Grid></div>)}</div></div>
                    )}
                    {healthSubTab === "deworming" && (
                      <div className="rounded-2xl border border-emerald-100 bg-white p-4"><div className="mb-3 flex items-center justify-between"><div className="text-base font-semibold text-emerald-900">Deworming date and anthelmintic used</div><div className="flex gap-3"><button className="flex h-12 w-12 items-center justify-center rounded-2xl bg-emerald-600 text-3xl font-bold text-white hover:bg-emerald-700" onClick={() => addHealthRecord(femaleTarget, "dewormingRecords", makeDewormingRecord())}>+</button><button className="flex h-12 w-12 items-center justify-center rounded-2xl border border-slate-300 bg-white text-3xl font-bold text-slate-700 hover:bg-slate-50" onClick={() => removeHealthRecord(femaleTarget, "dewormingRecords")}>−</button></div></div><div className="grid gap-4">{selectedHealth.dewormingRecords.map((rec, idx) => <div key={`dw-${idx}`} className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3"><Grid><DateField label="Deworming date" value={rec.dewormingDate || ""} onChange={(v) => updateHealthRecord(femaleTarget, "dewormingRecords", idx, "dewormingDate", v)} /><TextField label="Anthelmintic used" value={rec.anthelminticUsed || ""} onChange={(v) => updateHealthRecord(femaleTarget, "dewormingRecords", idx, "anthelminticUsed", v)} /></Grid></div>)}</div></div>
                    )}
                    {healthSubTab === "vaccination" && (
                      <div className="rounded-2xl border border-emerald-100 bg-white p-4"><div className="mb-3 flex items-center justify-between"><div className="text-base font-semibold text-emerald-900">Vaccination date and vaccine used</div><div className="flex gap-3"><button className="flex h-12 w-12 items-center justify-center rounded-2xl bg-emerald-600 text-3xl font-bold text-white hover:bg-emerald-700" onClick={() => addHealthRecord(femaleTarget, "vaccinationRecords", makeVaccinationRecord())}>+</button><button className="flex h-12 w-12 items-center justify-center rounded-2xl border border-slate-300 bg-white text-3xl font-bold text-slate-700 hover:bg-slate-50" onClick={() => removeHealthRecord(femaleTarget, "vaccinationRecords")}>−</button></div></div><div className="grid gap-4">{selectedHealth.vaccinationRecords.map((rec, idx) => <div key={`vac-${idx}`} className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3"><Grid><DateField label="Vaccination date" value={rec.vaccinationDate || ""} onChange={(v) => updateHealthRecord(femaleTarget, "vaccinationRecords", idx, "vaccinationDate", v)} /><TextField label="Vaccine used" value={rec.vaccineUsed || ""} onChange={(v) => updateHealthRecord(femaleTarget, "vaccinationRecords", idx, "vaccineUsed", v)} /></Grid></div>)}</div></div>
                    )}
                    {healthSubTab === "treatment" && (
                      <div className="rounded-2xl border border-emerald-100 bg-white p-4"><div className="mb-3 flex items-center justify-between"><div className="text-base font-semibold text-emerald-900">Treatment dates, diagnosis and treatment given</div><div className="flex gap-3"><button className="flex h-12 w-12 items-center justify-center rounded-2xl bg-emerald-600 text-3xl font-bold text-white hover:bg-emerald-700" onClick={() => addHealthRecord(femaleTarget, "treatmentRecords", makeTreatmentRecord())}>+</button><button className="flex h-12 w-12 items-center justify-center rounded-2xl border border-slate-300 bg-white text-3xl font-bold text-slate-700 hover:bg-slate-50" onClick={() => removeHealthRecord(femaleTarget, "treatmentRecords")}>−</button></div></div><div className="grid gap-4">{selectedHealth.treatmentRecords.map((rec, idx) => <div key={`tx-${idx}`} className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3"><Grid><DateField label="Treatment date" value={rec.treatmentDate || ""} onChange={(v) => updateHealthRecord(femaleTarget, "treatmentRecords", idx, "treatmentDate", v)} /><TextField label="Diagnosis" value={rec.diagnosis || ""} onChange={(v) => updateHealthRecord(femaleTarget, "treatmentRecords", idx, "diagnosis", v)} /><TextField label="Treatment given" value={rec.treatmentGiven || ""} onChange={(v) => updateHealthRecord(femaleTarget, "treatmentRecords", idx, "treatmentGiven", v)} /></Grid></div>)}</div></div>
                    )}
                  </div>
                )}

                {detailTab === "history" && (
                  <div className="space-y-5">
                    <div className="flex justify-end">
                      <button
                        className="rounded-xl border border-emerald-300 bg-white px-4 py-2 text-sm font-medium text-emerald-800 hover:bg-emerald-50"
                        onClick={() => exportHistoryPdf(activeAnimal)}
                      >
                        Export History PDF
                      </button>
                    </div>
                    <Grid>
                      <TextField label="AFC (days)" value={String(afcValue || "")} onChange={() => {}} readOnly />
                      <TextField label="Reason for culling" value={activeAnimal.femaleDetails.historyMeta.reasonForCulling || ""} onChange={(v) => updateFemaleHistoryMeta("reasonForCulling", v)} />
                      <TextField label="Book value" value={activeAnimal.femaleDetails.historyMeta.bookValue || ""} onChange={(v) => updateFemaleHistoryMeta("bookValue", v)} />
                    </Grid>
                    <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70 rounded-2xl border border-emerald-100 bg-white p-3"><table className="min-w-full border-collapse text-sm"><thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Parity","Date Calved","GP","Sex of Calf","Tag No. of Calf","Date of 1st AI","Date of Conception","Bull No./Set No.","Total AI","Dry Date","TLMY","SLMY","LL","PY","SP","CI"].map((h) => <th key={h} className="whitespace-nowrap border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead><tbody>{historyRows.map((row, idx) => <tr key={`hist-${idx}`} className="hover:bg-emerald-50/50"><td className="border border-emerald-100 px-2 py-2">{row.parity}</td><td className="border border-emerald-100 px-2 py-2">{row.dateCalved}</td><td className="border border-emerald-100 px-2 py-2">{row.gp}</td><td className="border border-emerald-100 px-2 py-2">{row.sexOfCalf}</td><td className="border border-emerald-100 px-2 py-2">{row.calfTag}</td><td className="border border-emerald-100 px-2 py-2">{row.firstAI}</td><td className="border border-emerald-100 px-2 py-2">{row.conceptionDate}</td><td className="border border-emerald-100 px-2 py-2">{row.bullNo}</td><td className="border border-emerald-100 px-2 py-2">{row.totalAI}</td><td className="border border-emerald-100 px-2 py-2">{row.dryDate}</td><td className="border border-emerald-100 px-2 py-2">{row.tlmy}</td><td className="border border-emerald-100 px-2 py-2">{row.slmy}</td><td className="border border-emerald-100 px-2 py-2">{row.ll}</td><td className="border border-emerald-100 px-2 py-2">{row.py}</td><td className="border border-emerald-100 px-2 py-2">{row.sp}</td><td className="border border-emerald-100 px-2 py-2">{row.ci}</td></tr>)}</tbody></table></div>
                  </div>
                )}

                <div className="mt-4 flex justify-end"><button className="rounded-xl border border-emerald-300 bg-white px-4 py-2 text-emerald-800 hover:bg-emerald-50" onClick={() => setDetailTab(nextDetailTab(detailTab, FEMALE_TABS))}>Next Tab</button></div>
              </Section>
            )}

            {uiSelectedAnimal?.category === "Male" && uiSelectedAnimal?.isBreedingBull === "Yes" && (
              <Section title="Breeding Bull Tabs">
                <div className="mb-4 flex flex-wrap gap-3">
                  {MALE_TABS.map((tabName) => (
                    <button key={tabName} className={`rounded-xl border px-3 py-2 capitalize ${detailTab === tabName ? "border-emerald-600 bg-emerald-600 text-white" : "border-emerald-200 bg-white text-emerald-800 hover:bg-emerald-50"}`} onClick={() => setDetailTab(tabName)}>
                      {tabName}
                    </button>
                  ))}
                </div>

                {detailTab === "pedigree" && (
                  <Grid>
                    <TextField label="Sire" value={activeAnimal.maleDetails.pedigree.sire} onChange={(v) => updateMalePedigree("sire", v)} />
                    <TextField label="Dam" value={activeAnimal.maleDetails.pedigree.dam} onChange={(v) => updateMalePedigree("dam", v)} />
                    <TextField label="Sire's sire" value={activeAnimal.maleDetails.pedigree.sireSire} onChange={(v) => updateMalePedigree("sireSire", v)} />
                    <TextField label="Sire's dam" value={activeAnimal.maleDetails.pedigree.sireDam} onChange={(v) => updateMalePedigree("sireDam", v)} />
                    <TextField label="Dam's sire" value={activeAnimal.maleDetails.pedigree.damSire} onChange={(v) => updateMalePedigree("damSire", v)} />
                    <TextField label="Dam's dam" value={activeAnimal.maleDetails.pedigree.damDam} onChange={(v) => updateMalePedigree("damDam", v)} />
                    <TextField label="Great-grandsire (SSS)" value={activeAnimal.maleDetails.pedigree.sireSireSire} onChange={(v) => updateMalePedigree("sireSireSire", v)} />
                    <TextField label="Great-granddam (SSD)" value={activeAnimal.maleDetails.pedigree.sireSireDam} onChange={(v) => updateMalePedigree("sireSireDam", v)} />
                    <TextField label="Great-grandsire (SDS)" value={activeAnimal.maleDetails.pedigree.sireDamSire} onChange={(v) => updateMalePedigree("sireDamSire", v)} />
                    <TextField label="Great-granddam (SDD)" value={activeAnimal.maleDetails.pedigree.sireDamDam} onChange={(v) => updateMalePedigree("sireDamDam", v)} />
                    <TextField label="Great-grandsire (DSS)" value={activeAnimal.maleDetails.pedigree.damSireSire} onChange={(v) => updateMalePedigree("damSireSire", v)} />
                    <TextField label="Great-granddam (DSD)" value={activeAnimal.maleDetails.pedigree.damSireDam} onChange={(v) => updateMalePedigree("damSireDam", v)} />
                    <TextField label="Great-grandsire (DDS)" value={activeAnimal.maleDetails.pedigree.damDamSire} onChange={(v) => updateMalePedigree("damDamSire", v)} />
                    <TextField label="Great-granddam (DDD)" value={activeAnimal.maleDetails.pedigree.damDamDam} onChange={(v) => updateMalePedigree("damDamDam", v)} />
                  </Grid>
                )}

                {detailTab === "disease testing" && (
                  <div className="space-y-5">
                    {(activeAnimal.maleDetails.diseaseTests || []).map((rec, idx) => (
                      <div key={`dt-${idx}`} className="rounded-2xl border border-emerald-100 bg-white p-3">
                        <Grid>
                          <DateField label="Testing date" value={rec.testDate || ""} onChange={(v) => updateDiseaseTest(idx, "testDate", v)} />
                          <TextField label="Disease / test" value={rec.testName || ""} onChange={(v) => updateDiseaseTest(idx, "testName", v)} />
                          <TextField label="Result" value={rec.result || ""} onChange={(v) => updateDiseaseTest(idx, "result", v)} />
                          <AreaField label="Remarks" value={rec.remarks || ""} onChange={(v) => updateDiseaseTest(idx, "remarks", v)} rows={2} />
                        </Grid>
                      </div>
                    ))}
                    <div className="flex gap-3"><button className="flex h-14 w-14 items-center justify-center rounded-2xl bg-emerald-600 text-4xl font-bold text-white hover:bg-emerald-700" onClick={addDiseaseTest}>+</button><button className="flex h-14 w-14 items-center justify-center rounded-2xl border border-slate-300 bg-white text-4xl font-bold text-slate-700 hover:bg-slate-50" onClick={removeDiseaseTest}>−</button></div>
                  </div>
                )}

                {detailTab === "dam record" && (
                  <div className="space-y-5">
                    <div className="rounded-2xl border border-emerald-100 bg-white p-4 shadow-sm">
                      <div className="mb-3 text-base font-semibold text-emerald-900">Dam record</div>
                      {!maleDamRecord ? (
                        <div className="rounded-2xl border border-dashed border-emerald-200 bg-emerald-50 px-4 py-6 text-sm text-slate-600">
                          Enter the dam tag in the male pedigree tab. When a matching female record exists in current or archived animals, her lactation-wise record will appear here automatically.
                        </div>
                      ) : (
                        <div className="space-y-3">
                          <div className="text-sm text-slate-600">Dam tag: <span className="font-semibold text-emerald-900">{maleDamRecord.damTag}</span></div>
                          <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70">
                            <table className="min-w-full border-collapse text-sm">
                              <thead className="bg-slate-50/90">
                                <tr className="bg-emerald-50 text-left text-emerald-900">
                                  <th className="border border-emerald-100 px-2 py-2 align-top" rowSpan={2}>Parameter(s)</th>
                                  <th className="border border-emerald-100 px-2 py-2 text-center" colSpan={10}>Lactation number</th>
                                </tr>
                                <tr className="bg-emerald-50 text-left text-emerald-900">
                                  {Array.from({ length: 10 }, (_, idx) => <th key={`dam-head-${idx + 1}`} className="border border-emerald-100 px-2 py-2 text-center">{idx + 1}</th>)}
                                </tr>
                              </thead>
                              <tbody>
                                {[
                                  ["Total Lactation Milk Yield", maleDamRecord.tlmy],
                                  ["Standard Lactation Milk Yield", maleDamRecord.slmy],
                                  ["Peak Yield", maleDamRecord.py],
                                ].map(([label, values]) => (
                                  <tr key={label}>
                                    <td className="border border-emerald-100 px-2 py-2 font-medium text-slate-800">{label}</td>
                                    {values.map((value, idx) => <td key={`${label}-${idx}`} className="border border-emerald-100 px-2 py-2 text-center">{value || ""}</td>)}
                                  </tr>
                                ))}
                                <tr>
                                  <td className="border border-emerald-100 px-2 py-2 font-medium text-slate-800">Age at first calving (days)</td>
                                  <td className="border border-emerald-100 px-2 py-2 text-center">{maleDamRecord.afc || ""}</td>
                                  <td className="border border-emerald-100 px-2 py-2 bg-emerald-50/60" colSpan={9}></td>
                                </tr>
                                <tr>
                                  <td className="border border-emerald-100 px-2 py-2 font-medium text-slate-800">Service periods (days)</td>
                                  <td className="border border-emerald-100 px-2 py-2 bg-emerald-50/60"></td>
                                  {maleDamRecord.sp.slice(1).map((value, idx) => <td key={`sp-${idx}`} className="border border-emerald-100 px-2 py-2 text-center">{value || ""}</td>)}
                                </tr>
                                <tr>
                                  <td className="border border-emerald-100 px-2 py-2 font-medium text-slate-800">Calving intervals of Dam (days)</td>
                                  <td className="border border-emerald-100 px-2 py-2 bg-emerald-50/60"></td>
                                  {maleDamRecord.ci.slice(1).map((value, idx) => <td key={`ci-${idx}`} className="border border-emerald-100 px-2 py-2 text-center">{value || ""}</td>)}
                                </tr>
                              </tbody>
                            </table>
                          </div>
                        </div>
                      )}
                    </div>
                  </div>
                )}

                {detailTab === "ai information" && (
                  <div className="space-y-5">
                    <div className="flex flex-wrap items-end gap-4">
                      <div className="min-w-[220px]">
                        <label className="mb-1 block text-sm font-medium text-slate-700">AI Year Filter</label>
                        <select
                          className="w-full rounded-xl border border-emerald-200 bg-white px-3 py-2"
                          value={selectedBullAIYear}
                          onChange={(e) => setSelectedBullAIYear(e.target.value)}
                        >
                          {(bullAIYearOptions || ["All"]).map((year) => (
                            <option key={year} value={year}>
                              {year === "All" ? "All Years" : year}
                            </option>
                          ))}
                        </select>
                      </div>
                    </div>
                    <div className="overflow-x-auto rounded-2xl border border-emerald-100 bg-white p-3">
                      <table className="min-w-full border-collapse text-sm">
                        <thead>
                          <tr className="bg-emerald-50 text-left text-emerald-900">
                            {[
                              "Total AI",
                              "Conceived",
                              "Negative",
                              "Pending",
                              "CR %",
                              "Conceived in 1st attempt",
                              "FSCR %",
                            ].map((h) => (
                              <th key={h} className="border border-emerald-100 px-3 py-2 font-semibold">{h}</th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          <tr>
                            <td className="border border-emerald-100 px-3 py-2">{selectedBullAIStats.totalAI}</td>
                            <td className="border border-emerald-100 px-3 py-2">{selectedBullAIStats.conceived}</td>
                            <td className="border border-emerald-100 px-3 py-2">{selectedBullAIStats.negative}</td>
                            <td className="border border-emerald-100 px-3 py-2">{selectedBullAIStats.pending}</td>
                            <td className="border border-emerald-100 px-3 py-2">{selectedBullAIStats.crPct}</td>
                            <td className="border border-emerald-100 px-3 py-2">{selectedBullAIStats.firstAttemptConceived}</td>
                            <td className="border border-emerald-100 px-3 py-2">{selectedBullAIStats.firstServiceConceptionRate}</td>
                          </tr>
                        </tbody>
                      </table>
                    </div>
                    <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70 rounded-2xl border border-emerald-100 bg-white p-3">
                      <table className="min-w-full border-collapse text-sm">
                        <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Female Tag","Parity","AI No.","AI Date","Set No.","Result","Conception Date"].map((h) => <th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                        <tbody>
                          {selectedBullAIEvents.length === 0 ? (
                            <tr><td colSpan={7} className="border border-emerald-100 px-2 py-3 text-center text-slate-500">No inseminations linked to this bull for the selected filter.</td></tr>
                          ) : selectedBullAIEvents.map((row, idx) => (
                            <tr key={`bull-ai-${idx}`}>
                              <td className="border border-emerald-100 px-2 py-2">{row.femaleTag}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.parityNo}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.bullAiNo}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.aiDate}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.setNo || "—"}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.result}</td>
                              <td className="border border-emerald-100 px-2 py-2">{row.conceptionDate || "—"}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                {detailTab === "progenies born" && (
                  <div className="space-y-5">
                    <div className="flex gap-2">
                      <button className={`rounded-xl border px-3 py-2 ${maleProgenySubTab === "female" ? "border-emerald-600 bg-emerald-600 text-white" : "border-emerald-200 bg-white text-emerald-800 hover:bg-emerald-50"}`} onClick={() => setMaleProgenySubTab("female")}>Female progenies</button>
                      <button className={`rounded-xl border px-3 py-2 ${maleProgenySubTab === "male" ? "border-emerald-600 bg-emerald-600 text-white" : "border-emerald-200 bg-white text-emerald-800 hover:bg-emerald-50"}`} onClick={() => setMaleProgenySubTab("male")}>Male progenies</button>
                    </div>
                    <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70 rounded-2xl border border-emerald-100 bg-white p-3">
                      <table className="min-w-full border-collapse text-sm">
                        <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Tag No.", "DOB", "Breed", "Status", "Archived?"].map((h) => <th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                        <tbody>
                          {(maleProgenySubTab === "female" ? femaleProgenies : maleProgenies).map((p) => (
                            <tr key={p.id}><td className="border border-emerald-100 px-2 py-2">{p.tagNo}</td><td className="border border-emerald-100 px-2 py-2">{p.dob}</td><td className="border border-emerald-100 px-2 py-2">{p.breed}</td><td className="border border-emerald-100 px-2 py-2">{p.category === "Female" ? getFemaleLifecycle(p) : "Male"}</td><td className="border border-emerald-100 px-2 py-2">{isArchivedAnimal(p) ? "Yes" : "No"}</td></tr>
                          ))}
                          {(maleProgenySubTab === "female" ? femaleProgenies : maleProgenies).length === 0 && <tr><td colSpan={5} className="border border-emerald-100 px-2 py-3 text-center text-slate-500">No progenies linked to this bull yet.</td></tr>}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                {detailTab === "performance of daughters" && (
                  <div className="space-y-5">
                    <div className="flex gap-2">
                      <button className={`rounded-xl border px-3 py-2 ${daughterPerfSubTab === "production" ? "border-emerald-600 bg-emerald-600 text-white" : "border-emerald-200 bg-white text-emerald-800 hover:bg-emerald-50"}`} onClick={() => setDaughterPerfSubTab("production")}>Production</button>
                      <button className={`rounded-xl border px-3 py-2 ${daughterPerfSubTab === "reproduction" ? "border-emerald-600 bg-emerald-600 text-white" : "border-emerald-200 bg-white text-emerald-800 hover:bg-emerald-50"}`} onClick={() => setDaughterPerfSubTab("reproduction")}>Reproduction</button>
                    </div>
                    <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70 rounded-2xl border border-emerald-100 bg-white p-3">
                      {daughterPerfSubTab === "production" ? (
                        <table className="min-w-full border-collapse text-sm">
                          <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Daughter", "Current category", "Parity count", "Latest TLMY", "Latest SLMY", "Peak yield"].map((h) => <th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                          <tbody>
                            {femaleProgenies.map((d) => {
                              const lactations = d.femaleDetails.productionLactations || [];
                              const latest = lactations.length ? lactations[lactations.length - 1] : null;
                              const metrics = latest ? computeProductionMetrics(latest) : { totalLactationMilk: 0, standardLactationMilk: 0, peakYield: 0 };
                              return <tr key={d.id}><td className="border border-emerald-100 px-2 py-2">{d.tagNo}</td><td className="border border-emerald-100 px-2 py-2">{getFemaleLifecycle(d)}</td><td className="border border-emerald-100 px-2 py-2">{d.femaleDetails.calvingParities.filter((p) => p.calvingDate).length}</td><td className="border border-emerald-100 px-2 py-2">{latest ? metrics.totalLactationMilk.toFixed(1) : ""}</td><td className="border border-emerald-100 px-2 py-2">{latest ? metrics.standardLactationMilk.toFixed(1) : ""}</td><td className="border border-emerald-100 px-2 py-2">{latest ? metrics.peakYield.toFixed(1) : ""}</td></tr>;
                            })}
                            {femaleProgenies.length === 0 && <tr><td colSpan={6} className="border border-emerald-100 px-2 py-3 text-center text-slate-500">No female progenies available yet.</td></tr>}
                          </tbody>
                        </table>
                      ) : (
                        <table className="min-w-full border-collapse text-sm">
                          <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Daughter", "AFC (days)", "Service periods (days)", "Calving Intervals (days)"].map((h) => <th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                          <tbody>
                            {femaleProgenies.map((d) => {
                              const calvingParities = (d.femaleDetails?.calvingParities || []).filter((p) => p.calvingDate).sort((a, b) => Number(a.parityNo) - Number(b.parityNo));
                              const afc = computeCalvingMetrics(d, 1).afc ?? "";
                              const servicePeriods = calvingParities
                                .map((cp) => computeCalvingMetrics(d, cp.parityNo).servicePeriod)
                                .filter((v) => v !== null && v !== undefined && v !== "");
                              const calvingIntervals = calvingParities
                                .map((cp) => computeCalvingMetrics(d, cp.parityNo).calvingInterval)
                                .filter((v) => v !== null && v !== undefined && v !== "");
                              return <tr key={d.id}><td className="border border-emerald-100 px-2 py-2">{d.tagNo}</td><td className="border border-emerald-100 px-2 py-2">{afc}</td><td className="border border-emerald-100 px-2 py-2">{servicePeriods.join(", ")}</td><td className="border border-emerald-100 px-2 py-2">{calvingIntervals.join(", ")}</td></tr>;
                            })}
                            {femaleProgenies.length === 0 && <tr><td colSpan={4} className="border border-emerald-100 px-2 py-3 text-center text-slate-500">No female progenies available yet.</td></tr>}
                          </tbody>
                        </table>
                      )}
                    </div>
                  </div>
                )}

                {detailTab === "health" && selectedHealth && (
                  <div className="space-y-5">
                    <div className="flex flex-wrap gap-3">{HEALTH_SUBTABS.map((sub) => <button key={sub.id} className={`rounded-xl border px-3 py-2 ${healthSubTab === sub.id ? "border-emerald-600 bg-emerald-600 text-white" : "border-emerald-200 bg-white text-emerald-800 hover:bg-emerald-50"}`} onClick={() => setHealthSubTab(sub.id)}>{sub.label}</button>)}</div>
                    {healthSubTab === "bodyWeight" && <div className="rounded-2xl border border-emerald-100 bg-white p-4"><div className="mb-3 flex items-center justify-between"><div className="text-base font-semibold text-emerald-900">Body weight and recording date</div><div className="flex gap-3"><button className="flex h-12 w-12 items-center justify-center rounded-2xl bg-emerald-600 text-3xl font-bold text-white hover:bg-emerald-700" onClick={() => addHealthRecord(maleTarget, "bodyWeightRecords", makeBodyWeightRecord())}>+</button><button className="flex h-12 w-12 items-center justify-center rounded-2xl border border-slate-300 bg-white text-3xl font-bold text-slate-700 hover:bg-slate-50" onClick={() => removeHealthRecord(maleTarget, "bodyWeightRecords")}>−</button></div></div><div className="grid gap-4">{selectedHealth.bodyWeightRecords.map((rec, idx) => <div key={`mbw-${idx}`} className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3"><Grid><DateField label="Recording date" value={rec.recordDate || ""} onChange={(v) => updateHealthRecord(maleTarget, "bodyWeightRecords", idx, "recordDate", v)} /><TextField label="Body weight" value={rec.bodyWeight || ""} onChange={(v) => updateHealthRecord(maleTarget, "bodyWeightRecords", idx, "bodyWeight", v)} /></Grid></div>)}</div></div>}
                    {healthSubTab === "deworming" && <div className="rounded-2xl border border-emerald-100 bg-white p-4"><div className="mb-3 flex items-center justify-between"><div className="text-base font-semibold text-emerald-900">Deworming date and anthelmintic used</div><div className="flex gap-3"><button className="flex h-12 w-12 items-center justify-center rounded-2xl bg-emerald-600 text-3xl font-bold text-white hover:bg-emerald-700" onClick={() => addHealthRecord(maleTarget, "dewormingRecords", makeDewormingRecord())}>+</button><button className="flex h-12 w-12 items-center justify-center rounded-2xl border border-slate-300 bg-white text-3xl font-bold text-slate-700 hover:bg-slate-50" onClick={() => removeHealthRecord(maleTarget, "dewormingRecords")}>−</button></div></div><div className="grid gap-4">{selectedHealth.dewormingRecords.map((rec, idx) => <div key={`mdw-${idx}`} className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3"><Grid><DateField label="Deworming date" value={rec.dewormingDate || ""} onChange={(v) => updateHealthRecord(maleTarget, "dewormingRecords", idx, "dewormingDate", v)} /><TextField label="Anthelmintic used" value={rec.anthelminticUsed || ""} onChange={(v) => updateHealthRecord(maleTarget, "dewormingRecords", idx, "anthelminticUsed", v)} /></Grid></div>)}</div></div>}
                    {healthSubTab === "vaccination" && <div className="rounded-2xl border border-emerald-100 bg-white p-4"><div className="mb-3 flex items-center justify-between"><div className="text-base font-semibold text-emerald-900">Vaccination date and vaccine used</div><div className="flex gap-3"><button className="flex h-12 w-12 items-center justify-center rounded-2xl bg-emerald-600 text-3xl font-bold text-white hover:bg-emerald-700" onClick={() => addHealthRecord(maleTarget, "vaccinationRecords", makeVaccinationRecord())}>+</button><button className="flex h-12 w-12 items-center justify-center rounded-2xl border border-slate-300 bg-white text-3xl font-bold text-slate-700 hover:bg-slate-50" onClick={() => removeHealthRecord(maleTarget, "vaccinationRecords")}>−</button></div></div><div className="grid gap-4">{selectedHealth.vaccinationRecords.map((rec, idx) => <div key={`mv-${idx}`} className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3"><Grid><DateField label="Vaccination date" value={rec.vaccinationDate || ""} onChange={(v) => updateHealthRecord(maleTarget, "vaccinationRecords", idx, "vaccinationDate", v)} /><TextField label="Vaccine used" value={rec.vaccineUsed || ""} onChange={(v) => updateHealthRecord(maleTarget, "vaccinationRecords", idx, "vaccineUsed", v)} /></Grid></div>)}</div></div>}
                    {healthSubTab === "treatment" && <div className="rounded-2xl border border-emerald-100 bg-white p-4"><div className="mb-3 flex items-center justify-between"><div className="text-base font-semibold text-emerald-900">Treatment dates, diagnosis and treatment given</div><div className="flex gap-3"><button className="flex h-12 w-12 items-center justify-center rounded-2xl bg-emerald-600 text-3xl font-bold text-white hover:bg-emerald-700" onClick={() => addHealthRecord(maleTarget, "treatmentRecords", makeTreatmentRecord())}>+</button><button className="flex h-12 w-12 items-center justify-center rounded-2xl border border-slate-300 bg-white text-3xl font-bold text-slate-700 hover:bg-slate-50" onClick={() => removeHealthRecord(maleTarget, "treatmentRecords")}>−</button></div></div><div className="grid gap-4">{selectedHealth.treatmentRecords.map((rec, idx) => <div key={`mt-${idx}`} className="rounded-2xl border border-emerald-100 bg-emerald-50 p-3"><Grid><DateField label="Treatment date" value={rec.treatmentDate || ""} onChange={(v) => updateHealthRecord(maleTarget, "treatmentRecords", idx, "treatmentDate", v)} /><TextField label="Diagnosis" value={rec.diagnosis || ""} onChange={(v) => updateHealthRecord(maleTarget, "treatmentRecords", idx, "diagnosis", v)} /><TextField label="Treatment given" value={rec.treatmentGiven || ""} onChange={(v) => updateHealthRecord(maleTarget, "treatmentRecords", idx, "treatmentGiven", v)} /></Grid></div>)}</div></div>}
                  </div>
                )}

                {detailTab === "overall history sheet" && (
                  <div className="space-y-5">
                    <div className="flex justify-end">
                      <button
                        className="rounded-xl border border-emerald-300 bg-white px-4 py-2 text-sm font-medium text-emerald-800 hover:bg-emerald-50"
                        onClick={() => exportBreedingBullHistoryPdf(activeAnimal, { femaleProgenies, maleProgenies, selectedBullAIEvents, selectedBullAIStats })}
                      >
                        Export History PDF
                      </button>
                    </div>
                    <Grid>
                      <TextField label="Breeding set" value={activeAnimal.breedingSet || ""} onChange={() => {}} readOnly />
                      <TextField label="Female progenies" value={String(femaleProgenies.length)} onChange={() => {}} readOnly />
                      <TextField label="Male progenies" value={String(maleProgenies.length)} onChange={() => {}} readOnly />
                    </Grid>
                    <AreaField label="Remarks" value={activeAnimal.maleDetails.historyMeta.remarks || ""} onChange={(v) => updateMaleHistoryMeta("remarks", v)} />
                    <TextField label="Book value" value={activeAnimal.maleDetails.historyMeta.bookValue || ""} onChange={(v) => updateMaleHistoryMeta("bookValue", v)} />
                    <div className="overflow-x-auto rounded-[24px] border border-slate-100 bg-white/70 rounded-2xl border border-emerald-100 bg-white p-3">
                      <table className="min-w-full border-collapse text-sm">
                        <thead className="bg-slate-50/90"><tr className="bg-emerald-50 text-left text-emerald-900">{["Disease test date", "Disease/test", "Result", "Remarks"].map((h) => <th key={h} className="border border-emerald-100 px-2 py-2">{h}</th>)}</tr></thead>
                        <tbody>
                          {activeAnimal.maleDetails.diseaseTests.map((r, idx) => <tr key={`ht-${idx}`}><td className="border border-emerald-100 px-2 py-2">{r.testDate}</td><td className="border border-emerald-100 px-2 py-2">{r.testName}</td><td className="border border-emerald-100 px-2 py-2">{r.result}</td><td className="border border-emerald-100 px-2 py-2">{r.remarks}</td></tr>)}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                <div className="mt-4 flex justify-end"><button className="rounded-xl border border-emerald-300 bg-white px-4 py-2 text-emerald-800 hover:bg-emerald-50" onClick={() => setDetailTab(nextDetailTab(detailTab, MALE_TABS))}>Next Tab</button></div>
              </Section>
            )}
          </div>
        </div>
        )}
          </div>
        </div>
      </div>
    </div>
  );
}

