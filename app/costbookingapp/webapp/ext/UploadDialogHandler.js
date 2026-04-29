/**
 * Upload Dialog Controller Extension
 * Handles Excel parsing via SheetJS and bulk upload to CAP service
 */
sap.ui.define([
  "sap/ui/core/Fragment",
  "sap/ui/model/json/JSONModel",
  "sap/m/MessageToast",
  "sap/m/MessageBox"
], function (Fragment, JSONModel, MessageToast, MessageBox) {
  "use strict";

  var _dialog = null;
  var _parsedRecords = [];
  var _uploadModel = new JSONModel({ records: [], count: 0 });
  var _sheetJsLoaded = false;

  // Column mapping: Excel header → CDS field
  var COLUMN_MAP = {
    "Billing Month": "billingMonth", "Employee Name": "employeeName",
    "Department Group": "departmentGroup", "Chapter Lead": "chapterLead",
    "TAF Anchor": "tafAnchor", "Employee Number": "employeeNumber",
    "NT ID": "ntId", "Skillset (As per SoW JD)": "skillsetSowJd",
    "Skill": "skill", "Grade": "grade", "Emp Status": "empStatus",
    "In-Active Date": "inActiveDate", "Rate Mode": "rateMode", "Rate": "rate",
    "Annual Rate": "annualRate", "SRN ID": "srnId", "SOW JD ID": "sowJdId",
    "Description (As per SRN)": "descriptionSrn", "Skillet SOW JD Type": "skilletSowJdType",
    "Vendor No": "vendorNo", "Vendor Name": "vendorName", "PO Number": "poNumber",
    "PO End Date": "poEndDate", "Contract End Date": "contractEndDate",
    "Period": "period", "Billing Period": "billingPeriod", "SRN Value": "srnValue",
    "SRN Qty": "srnQty", "Absent Days": "absentDays", "Working Days": "workingDays",
    "Working Hours": "workingHours", "SRN Status": "srnStatus",
    "SRN Approved Date": "srnApprovedDate", "Invoice No": "invoiceNo",
    "Invoice Value": "invoiceValue", "Invoice Status": "invoiceStatus",
    "Invoice Approved Date": "invoiceApprovedDate",
    "Euro Conversion Rate": "euroConversionRate", "Project ID": "projectId",
    "Phase ID": "phaseId", "Capacity Utilized (%)": "capacityUtilized",
    "ESP Associate Cost Center": "espAssociateCostCenter",
    "PLW Cost Booking Status": "plwCostBookingStatus",
    "Delivery Remarks": "deliveryRemarks", "Open Points": "openPoints",
    "Estimate at Completion (EAC)": "estimateAtCompletion",
    "PLW Posting Date": "plwPostingDate"
  };

  var NUMERIC = ["rate","annualRate","srnValue","invoiceValue","euroConversionRate",
    "capacityUtilized","workingHours","estimateAtCompletion"];
  var INTEGERS = ["srnQty","absentDays","workingDays"];

  function loadSheetJS() {
    if (_sheetJsLoaded) return Promise.resolve();
    return new Promise(function (resolve, reject) {
      var script = document.createElement("script");
      script.src = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
      script.onload = function () { _sheetJsLoaded = true; resolve(); };
      script.onerror = reject;
      document.head.appendChild(script);
    });
  }

  return {
    onOpenUploadDialog: function () {
      var that = this;
      loadSheetJS().then(function () {
        if (!_dialog) {
          Fragment.load({
            id: "uploadDlg",
            name: "esp.costbooking.costbookingapp.ext.UploadDialog",
            controller: that
          }).then(function (oDialog) {
            _dialog = oDialog;
            _dialog.setModel(_uploadModel, "uploadModel");
            that.getView().addDependent(_dialog);
            _dialog.open();
          });
        } else {
          _dialog.open();
        }
      });
    },

    onCloseUploadDialog: function () {
      if (_dialog) _dialog.close();
    },

    onDownloadTemplate: function () {
      var headers = Object.keys(COLUMN_MAP);
      var ws = window.XLSX.utils.aoa_to_sheet([headers]);
      var wb = window.XLSX.utils.book_new();
      window.XLSX.utils.book_append_sheet(wb, ws, "CostBookings");
      ws["!cols"] = headers.map(function () { return { wch: 22 }; });
      window.XLSX.writeFile(wb, "CostBooking_Template.xlsx");
      MessageToast.show("Template downloaded!");
    },

    onFileSelected: function (oEvent) {
      var oFile = oEvent.getParameter("files")[0];
      if (!oFile) return;

      var reader = new FileReader();
      reader.onload = function (e) {
        try {
          var wb = window.XLSX.read(e.target.result, { type: "array", cellDates: true });
          var ws = wb.Sheets[wb.SheetNames[0]];
          var aRows = window.XLSX.utils.sheet_to_json(ws, { defval: "" });

          _parsedRecords = aRows.map(function (row) {
            var mapped = {};
            Object.keys(row).forEach(function (col) {
              var field = COLUMN_MAP[col.trim()];
              if (field) {
                var val = row[col];
                if (val instanceof Date) val = val.toISOString().split("T")[0];
                if (NUMERIC.indexOf(field) > -1) val = parseFloat(val) || null;
                if (INTEGERS.indexOf(field) > -1) val = parseInt(val) || null;
                mapped[field] = val;
              }
            });
            return mapped;
          });

          _uploadModel.setData({ records: _parsedRecords, count: _parsedRecords.length });
          MessageToast.show(_parsedRecords.length + " records parsed");
        } catch (err) {
          MessageBox.error("Parse error: " + err.message);
        }
      };
      reader.readAsArrayBuffer(oFile);
    },

    onUploadRecords: function () {
      if (!_parsedRecords.length) {
        MessageBox.warning("No records to upload. Select a file first.");
        return;
      }

      var that = this;
      sap.ui.core.BusyIndicator.show(0);

      fetch("/odata/v4/cost-booking/uploadBatch", {
        method: "POST",
        headers: { "Content-Type": "application/json", "Accept": "application/json" },
        body: JSON.stringify({ records: _parsedRecords })
      })
      .then(function (r) { return r.json(); })
      .then(function (result) {
        sap.ui.core.BusyIndicator.hide();
        var oResult;
        try { oResult = JSON.parse(result.value || "{}"); } catch(e) { oResult = { success: 0, failed: 0, errors: [] }; }

        var errorMap = {};
        (oResult.errors || []).forEach(function (e) { errorMap[e.row] = e.error; });

        var updated = _parsedRecords.map(function (rec, idx) {
          var copy = Object.assign({}, rec);
          if (errorMap[idx + 1]) {
            copy._status = "❌"; copy._error = errorMap[idx + 1]; copy._highlight = "Error";
          } else {
            copy._status = "✅"; copy._error = ""; copy._highlight = "Success";
          }
          return copy;
        });
        _uploadModel.setData({ records: updated, count: updated.length });

        if (oResult.failed === 0) {
          MessageToast.show("All " + oResult.success + " records uploaded!");
          setTimeout(function () {
            _dialog.close();
            // Refresh the table
            try { that.getView().getModel().refresh(); } catch(e) {}
          }, 1500);
        } else {
          MessageBox.warning(oResult.failed + " of " + oResult.total + " failed. See Error column.");
        }
      })
      .catch(function (err) {
        sap.ui.core.BusyIndicator.hide();
        MessageBox.error("Upload failed: " + err.message);
      });
    }
  };
});
