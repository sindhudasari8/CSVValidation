import * as XLSX from "xlsx";
import React, { useState } from "react";
import Papa from "papaparse";
import XLSXStyle from "xlsx-js-style";

function DataQuality() {
  const [dataFile, setData] = useState([]);
  const [rules, setRules] = useState([]);
  const [validated, setValidated] = useState([]);
  const [errors, setErrors] = useState([]);

  const validateData = () => {
    if (rules.length === 0 || dataFile.length === 0) {
      alert("Please upload both the files");
      return;
    }

    const validationErrors = [];

    const validatedRows = dataFile.map((row, rowIndex) => {
      const validatedRow = { ...row };

      rules.forEach((rule) => {
        const field = rule["Display Name"]; // Excel column name
        const value = row[field];

        if (value === undefined) return;

        let isValid = true;
        let message = "";

        // Integer check
        if (rule.DataType?.toLowerCase() === "integer" && isNaN(value)) {
          isValid = false;
          message = "Expected Integer";
        }

        // Min Length check
        if (rule.MinLen && value?.length < Number(rule.MinLen)) {
          isValid = false;
          message = `Min Length ${rule.MinLen}`;
        }

        // Max Length check (fixed!)
        if (rule.MaxLen && value?.length > Number(rule.MaxLen)) {
          isValid = false;
          message = `Max Length ${rule.MaxLen}`;
        }

        // RefData LOV (City)
        if (rule.RefData) {
          const allowed = rule.RefData.split("||").map((v) => v.trim());
          if (!allowed.includes(value)) {
            isValid = false;
            message = `Invalid Value (Allowed: ${allowed.join(", ")})`;
          }
        }

        // UOM validation
        if (rule.UOM && rule.UOM.length > 0) {
          const allowedUOMs = rule.UOM.split("||").map((v) => v.trim());
          if (!allowedUOMs.includes(value)) {
            isValid = false;
            message = `Invalid UOM (Allowed: ${allowedUOMs.join(", ")})`;
          }
        }

        // Collect all errors
        if (!isValid) {
          validationErrors.push({
            row: rowIndex + 2, // Excel row
            column: field,
            value,
            message,
          });
        }

        // Add validation output back to row
        validatedRow[field] = { value, isValid, message };
      });

      return validatedRow;
    });

    setValidated(validatedRows);
    setErrors(validationErrors);
  };

  const handleRulesUpload = (e) => {
    const file = e.target.files[0];
    const reader = new FileReader();

    reader.onload = (evt) => {
      const bstr = evt.target.result;
      const workbook = XLSX.read(bstr, { type: "binary" });
      const wsname = workbook.SheetNames[0];
      const ws = workbook.Sheets[wsname];
      const json = XLSX.utils.sheet_to_json(ws);
      setRules(json);
      console.log("Rules Loaded", json);
    };
    reader.readAsBinaryString(file);
  };

  const handleDataUpload = (e) => {
    const file = e.target.files[0];
    Papa.parse(file, {
      header: true,
      skipEmptyLines: true,
      complete: function (results) {
        setData(results.data);
        console.log("Data Loaded:", results.data);
      },
    });
  };
  const exportExcel = () => {
    if (validated.length === 0) return;

    const worksheetData = [];
    const headers = Object.keys(validated[0]);
    worksheetData.push(headers);

    validated.forEach((row) => {
      worksheetData.push(headers.map((h) => row[h].value));
    });

    const ws = XLSX.utils.aoa_to_sheet(worksheetData);

    // Apply styles
    validated.forEach((row, rowIndex) => {
      const excelRow = rowIndex + 1;

      Object.keys(row).forEach((colName, colIndex) => {
        const cellRef = XLSX.utils.encode_cell({
          r: excelRow,
          c: colIndex,
        });

        if (!ws[cellRef]) return;

        if (!row[colName].isValid) {
          ws[cellRef].s = {
            fill: {
              fgColor: { rgb: "FF0000" },
            },
            font: {
              bold: true,
              color: { rgb: "FFFFFF" },
            },
          };
        }
      });
    });

    const wb = { SheetNames: ["ValidatedData"], Sheets: { ValidatedData: ws } };

    // Export using xlsx-js-style
    XLSXStyle.writeFile(wb, "validated_output.xlsx");
  };

  return (
    <div className="max-w-3xl mx-auto bg-white shadow-lg p-6 mt-10 rounded-xl">
      <h1 className="text-2xl font-bold text-center mb-6">
        Data Quality Validator
      </h1>
      <div className="flex flex-col gap-4">
        <div>
          <label className="font-semibold">Upload Rule Excel File:</label>
          <input
            type="file"
            accept=".xls, .xlsx"
            className="mt-1 border p-2 rounded w-full"
            onChange={handleRulesUpload}
          />
        </div>
        <div>
          <label className="font-semibold">Upload Data CSV File: </label>
          <input
            type="file"
            accept=".csv"
            className="mt-1 border p-2 rounded w-full"
            onChange={handleDataUpload}
          />
        </div>
        <button
          onClick={validateData}
          disabled={!rules || !dataFile}
          className="mt-4 bg-blue-600 text-white px-4 py-2 rounded hover:bg-blue-700 disabled:opacity-50"
        >
          Validate
        </button>

        {validated.length > 0 && (
          <button
            onClick={exportExcel}
            className="mt-4 bg-green-600 text-white px-4 py-2 rounded hover:bg-green-700"
          >
            Download Validated Excel
          </button>
        )}
      </div>
    </div>
  );
}

export default DataQuality;
