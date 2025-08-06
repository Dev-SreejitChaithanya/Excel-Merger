import React, { useState, useCallback } from 'react';
import * as XLSX from 'xlsx';
import { Upload, Download, X, FileSpreadsheet, Check } from 'lucide-react';

const ExcelColumnMerger = () => {
  const [uploadedFiles, setUploadedFiles] = useState([]);
  const [isProcessing, setIsProcessing] = useState(false);

  const handleFileUpload = useCallback(async (event) => {
    const files = Array.from(event.target.files);
    setIsProcessing(true);

    try {
      const processedFiles = await Promise.all(
        files.map(async (file) => {
          const buffer = await file.arrayBuffer();
          const workbook = XLSX.read(buffer, { type: 'array' });
          
          // Get the first sheet
          const sheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[sheetName];
          const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
          
          // Extract headers (first row)
          const headers = data[0] || [];
          const rows = data.slice(1);
          
          return {
            id: Math.random().toString(36).substr(2, 9),
            name: file.name,
            headers: headers.filter(h => h !== undefined && h !== ''),
            data: rows,
            selectedColumns: []
          };
        })
      );

      setUploadedFiles(prev => [...prev, ...processedFiles]);
    } catch (error) {
      alert('Error processing files: ' + error.message);
    } finally {
      setIsProcessing(false);
      event.target.value = ''; // Reset input
    }
  }, []);

  const removeFile = useCallback((fileId) => {
    setUploadedFiles(prev => prev.filter(file => file.id !== fileId));
  }, []);

  const toggleColumnSelection = useCallback((fileId, column) => {
    setUploadedFiles(prev => prev.map(file => {
      if (file.id === fileId) {
        const isSelected = file.selectedColumns.includes(column);
        return {
          ...file,
          selectedColumns: isSelected 
            ? file.selectedColumns.filter(col => col !== column)
            : [...file.selectedColumns, column]
        };
      }
      return file;
    }));
  }, []);

  const generateMergedExcel = useCallback(() => {
    if (uploadedFiles.length === 0) {
      alert('Please upload at least one file');
      return;
    }

    const hasSelections = uploadedFiles.some(file => file.selectedColumns.length > 0);
    if (!hasSelections) {
      alert('Please select at least one column from any file');
      return;
    }

    try {
      // Create merged headers
      const mergedHeaders = [];
      uploadedFiles.forEach(file => {
        file.selectedColumns.forEach(column => {
          const columnIndex = file.headers.indexOf(column);
          if (columnIndex !== -1) {
            mergedHeaders.push(`${column}_${file.name.replace(/\.[^/.]+$/, "")}`);
          }
        });
      });

      // Find the maximum number of rows
      let maxRows = 0;
      uploadedFiles.forEach(file => {
        if (file.selectedColumns.length > 0) {
          maxRows = Math.max(maxRows, file.data.length);
        }
      });

      // Create merged data
      const mergedData = [];
      for (let rowIndex = 0; rowIndex < maxRows; rowIndex++) {
        const row = [];
        uploadedFiles.forEach(file => {
          file.selectedColumns.forEach(column => {
            const columnIndex = file.headers.indexOf(column);
            if (columnIndex !== -1) {
              const value = file.data[rowIndex] ? file.data[rowIndex][columnIndex] : '';
              row.push(value || '');
            }
          });
        });
        mergedData.push(row);
      }

      // Create workbook
      const ws = XLSX.utils.aoa_to_sheet([mergedHeaders, ...mergedData]);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Merged Data');

      // Download
      XLSX.writeFile(wb, 'merged_columns.xlsx');
    } catch (error) {
      alert('Error generating merged file: ' + error.message);
    }
  }, [uploadedFiles]);

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100 p-6">
      <div className="max-w-6xl mx-auto">
        <div className="text-center mb-8">
          <h1 className="text-4xl font-bold text-gray-800 mb-2">Excel Column Merger</h1>
          <p className="text-gray-600">Upload Excel files, select columns, and merge them into one file</p>
        </div>

        {/* Upload Section */}
        <div className="bg-white rounded-xl shadow-lg p-6 mb-6">
          <div className="border-2 border-dashed border-gray-300 rounded-lg p-8 text-center hover:border-blue-400 transition-colors">
            <Upload className="mx-auto h-12 w-12 text-gray-400 mb-4" />
            <label className="cursor-pointer">
              <span className="mt-2 block text-sm font-medium text-gray-900">
                Click to upload Excel files (.xls, .xlsx)
              </span>
              <input
                type="file"
                className="hidden"
                multiple
                accept=".xls,.xlsx"
                onChange={handleFileUpload}
                disabled={isProcessing}
              />
            </label>
            {isProcessing && (
              <div className="mt-4">
                <div className="inline-block animate-spin rounded-full h-6 w-6 border-b-2 border-blue-600"></div>
                <p className="text-sm text-gray-600 mt-2">Processing files...</p>
              </div>
            )}
          </div>
        </div>

        {/* Files and Column Selection */}
        {uploadedFiles.length > 0 && (
          <div className="grid gap-6 mb-6">
            {uploadedFiles.map((file) => (
              <div key={file.id} className="bg-white rounded-xl shadow-lg p-6">
                <div className="flex items-center justify-between mb-4">
                  <div className="flex items-center space-x-3">
                    <FileSpreadsheet className="h-6 w-6 text-green-600" />
                    <h3 className="text-lg font-semibold text-gray-800">{file.name}</h3>
                    <span className="bg-blue-100 text-blue-800 text-xs font-medium px-2.5 py-0.5 rounded">
                      {file.selectedColumns.length} selected
                    </span>
                  </div>
                  <button
                    onClick={() => removeFile(file.id)}
                    className="text-red-500 hover:text-red-700 transition-colors"
                  >
                    <X className="h-5 w-5" />
                  </button>
                </div>

                <div className="space-y-2">
                  <h4 className="text-sm font-medium text-gray-700 mb-3">
                    Select columns to include:
                  </h4>
                  <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 gap-2">
                    {file.headers.map((header) => (
                      <label
                        key={header}
                        className="flex items-center space-x-2 p-2 rounded-lg border hover:bg-gray-50 cursor-pointer transition-colors"
                      >
                        <div className="relative">
                          <input
                            type="checkbox"
                            className="sr-only"
                            checked={file.selectedColumns.includes(header)}
                            onChange={() => toggleColumnSelection(file.id, header)}
                          />
                          <div className={`w-4 h-4 rounded border-2 flex items-center justify-center ${
                            file.selectedColumns.includes(header)
                              ? 'bg-blue-600 border-blue-600'
                              : 'border-gray-300'
                          }`}>
                            {file.selectedColumns.includes(header) && (
                              <Check className="h-3 w-3 text-white" />
                            )}
                          </div>
                        </div>
                        <span className="text-sm text-gray-700 truncate">{header}</span>
                      </label>
                    ))}
                  </div>
                </div>

                {file.selectedColumns.length > 0 && (
                  <div className="mt-4 p-3 bg-gray-50 rounded-lg">
                    <p className="text-sm text-gray-600 mb-2">Preview of selected columns:</p>
                    <div className="flex flex-wrap gap-1">
                      {file.selectedColumns.map((column) => (
                        <span
                          key={column}
                          className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium bg-blue-100 text-blue-800"
                        >
                          {column}_{file.name.replace(/\.[^/.]+$/, "")}
                        </span>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            ))}
          </div>
        )}

        {/* Generate Button */}
        {uploadedFiles.length > 0 && (
          <div className="text-center">
            <button
              onClick={generateMergedExcel}
              className="inline-flex items-center px-6 py-3 bg-blue-600 text-white font-medium rounded-lg hover:bg-blue-700 transition-colors shadow-lg hover:shadow-xl"
            >
              <Download className="h-5 w-5 mr-2" />
              Download Merged Excel File
            </button>
          </div>
        )}

        {uploadedFiles.length === 0 && (
          <div className="text-center py-12">
            <FileSpreadsheet className="mx-auto h-16 w-16 text-gray-300 mb-4" />
            <p className="text-gray-500">Upload Excel files to get started</p>
          </div>
        )}
      </div>
    </div>
  );
};

export default ExcelColumnMerger;