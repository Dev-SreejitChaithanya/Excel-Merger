import React, { useState, useCallback } from 'react';
import * as XLSX from 'xlsx';
import { Upload, Download, X, FileSpreadsheet, Check, Key, AlertCircle, Users } from 'lucide-react';

const ExcelColumnMerger = () => {
  const [uploadedFiles, setUploadedFiles] = useState([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [mergeMode, setMergeMode] = useState('separate'); // 'separate' or 'unique'
  const [uniqueColumn, setUniqueColumn] = useState('');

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
            shortName: file.name.replace(/\.[^/.]+$/, "").toUpperCase(),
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

  // Get all available columns across all files for unique column selection
  const getAllAvailableColumns = useCallback(() => {
    const allColumns = new Set();
    uploadedFiles.forEach(file => {
      file.headers.forEach(header => allColumns.add(header));
    });
    return Array.from(allColumns).sort();
  }, [uploadedFiles]);

  const generateSeparateMergedExcel = useCallback(() => {
    // Create merged headers
    const mergedHeaders = [];
    uploadedFiles.forEach(file => {
      file.selectedColumns.forEach(column => {
        const columnIndex = file.headers.indexOf(column);
        if (columnIndex !== -1) {
          mergedHeaders.push(`${column}_${file.shortName}`);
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

    return { headers: mergedHeaders, data: mergedData };
  }, [uploadedFiles]);

  const generateUniqueMergedExcel = useCallback(() => {
    if (!uniqueColumn) {
      alert('Please select a unique column for merging');
      return null;
    }

    // Find files that contain the unique column and have selected columns
    const filesWithData = uploadedFiles.filter(file => 
      file.headers.includes(uniqueColumn) && file.selectedColumns.length > 0
    );

    if (filesWithData.length === 0) {
      alert(`No files found with the "${uniqueColumn}" column and selected columns`);
      return null;
    }

    // Collect all unique values and create data maps for each file
    const allUniqueValues = new Set();
    const fileDataStructures = [];

    filesWithData.forEach(file => {
      const uniqueColumnIndex = file.headers.indexOf(uniqueColumn);
      const dataMap = {};
      
      // Map each unique value to its row data
      file.data.forEach(row => {
        const uniqueValue = row[uniqueColumnIndex];
        if (uniqueValue !== undefined && uniqueValue !== '') {
          allUniqueValues.add(uniqueValue);
          dataMap[uniqueValue] = row;
        }
      });
      
      fileDataStructures.push({
        file,
        dataMap,
        uniqueColumnIndex
      });
    });

    // Create headers: unique column first, then other columns from each file
    const mergedHeaders = [uniqueColumn];
    fileDataStructures.forEach(({ file }) => {
      file.selectedColumns.forEach(column => {
        if (column !== uniqueColumn) {
          mergedHeaders.push(`${column}_${file.shortName}`);
        }
      });
    });

    // Create merged data
    const mergedData = [];
    const sortedUniqueValues = Array.from(allUniqueValues).sort();
    
    sortedUniqueValues.forEach(uniqueValue => {
      const row = [uniqueValue];
      
      fileDataStructures.forEach(({ file, dataMap }) => {
        const fileRow = dataMap[uniqueValue] || [];
        file.selectedColumns.forEach(column => {
          if (column !== uniqueColumn) {
            const columnIndex = file.headers.indexOf(column);
            const value = fileRow[columnIndex] || '';
            row.push(value);
          }
        });
      });
      
      mergedData.push(row);
    });

    return { headers: mergedHeaders, data: mergedData };
  }, [uploadedFiles, uniqueColumn]);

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
      let result;
      if (mergeMode === 'separate') {
        result = generateSeparateMergedExcel();
      } else {
        result = generateUniqueMergedExcel();
      }

      if (!result) return;

      // Create workbook
      const ws = XLSX.utils.aoa_to_sheet([result.headers, ...result.data]);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Merged Data');

      // Download
      const filename = mergeMode === 'unique' ? `merged_by_${uniqueColumn}.xlsx` : 'merged_columns.xlsx';
      XLSX.writeFile(wb, filename);
    } catch (error) {
      alert('Error generating merged file: ' + error.message);
    }
  }, [uploadedFiles, mergeMode, uniqueColumn, generateSeparateMergedExcel, generateUniqueMergedExcel]);

  const availableColumns = getAllAvailableColumns();

  // Preview what the merged structure will look like
  const getMergePreview = useCallback(() => {
    if (mergeMode !== 'unique' || !uniqueColumn || uploadedFiles.length === 0) {
      return null;
    }

    const filesWithData = uploadedFiles.filter(file => 
      file.headers.includes(uniqueColumn) && file.selectedColumns.length > 0
    );

    if (filesWithData.length === 0) return null;

    const previewHeaders = [uniqueColumn];
    filesWithData.forEach(file => {
      file.selectedColumns.forEach(column => {
        if (column !== uniqueColumn) {
          previewHeaders.push(`${column}_${file.shortName}`);
        }
      });
    });

    return previewHeaders;
  }, [mergeMode, uniqueColumn, uploadedFiles]);

  const mergePreview = getMergePreview();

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

        {/* Merge Mode Selection */}
        {uploadedFiles.length > 0 && (
          <div className="bg-white rounded-xl shadow-lg p-6 mb-6">
            <h3 className="text-lg font-semibold text-gray-800 mb-4">Merge Mode</h3>
            <div className="space-y-4">
              <label className="flex items-center space-x-3 cursor-pointer">
                <input
                  type="radio"
                  name="mergeMode"
                  value="separate"
                  checked={mergeMode === 'separate'}
                  onChange={(e) => setMergeMode(e.target.value)}
                  className="w-4 h-4 text-blue-600"
                />
                <div>
                  <div className="font-medium text-gray-900">Separate Columns (Side by Side)</div>
                  <div className="text-sm text-gray-600">
                    All selected columns are placed side by side: name_A, score_A, email_A, name_B, score_B, email_B
                  </div>
                </div>
              </label>

              <label className="flex items-center space-x-3 cursor-pointer">
                <input
                  type="radio"
                  name="mergeMode"
                  value="unique"
                  checked={mergeMode === 'unique'}
                  onChange={(e) => setMergeMode(e.target.value)}
                  className="w-4 h-4 text-blue-600"
                />
                <div>
                  <div className="font-medium text-gray-900 flex items-center space-x-2">
                    <span>Merge by Unique Values</span>
                    <Users className="h-4 w-4 text-green-600" />
                  </div>
                  <div className="text-sm text-gray-600">
                    Keep unique names/emails with corresponding data: name, score_A, score_B, email_A, email_B
                  </div>
                </div>
              </label>

              {mergeMode === 'unique' && (
                <div className="ml-7 space-y-4">
                  <div className="p-4 bg-green-50 rounded-lg border border-green-200">
                    <label className="block text-sm font-medium text-gray-700 mb-2">
                      Select Column for Unique Values (e.g., name, email, id):
                    </label>
                    <select
                      value={uniqueColumn}
                      onChange={(e) => setUniqueColumn(e.target.value)}
                      className="w-full p-2 border border-gray-300 rounded-md focus:ring-2 focus:ring-green-500 focus:border-transparent"
                    >
                      <option value="">Choose a column...</option>
                      {availableColumns.map(column => (
                        <option key={column} value={column}>{column}</option>
                      ))}
                    </select>
                  </div>

                  {uniqueColumn && mergePreview && (
                    <div className="p-4 bg-blue-50 rounded-lg border border-blue-200">
                      <div className="flex items-center space-x-2 mb-2">
                        <Key className="h-4 w-4 text-blue-600" />
                        <span className="text-sm font-medium text-blue-900">Merge Preview:</span>
                      </div>
                      <div className="flex flex-wrap gap-1">
                        {mergePreview.map((header, index) => (
                          <span
                            key={header}
                            className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium ${
                              index === 0 
                                ? 'bg-green-100 text-green-800' 
                                : 'bg-blue-100 text-blue-800'
                            }`}
                          >
                            {index === 0 && <Key className="h-3 w-3 mr-1" />}
                            {header}
                          </span>
                        ))}
                      </div>
                      <div className="mt-2 text-xs text-blue-800">
                        <strong>Example:</strong> If John appears in both files, you'll get one row: John, 85, 92, john@a.com, john@b.com
                      </div>
                    </div>
                  )}

                  {uniqueColumn && (
                    <div className="p-3 bg-yellow-50 border border-yellow-200 rounded-md">
                      <div className="flex items-start space-x-2">
                        <AlertCircle className="h-4 w-4 text-yellow-600 mt-0.5" />
                        <div className="text-xs text-yellow-800">
                          <p><strong>Important:</strong> Make sure to select columns from each file you want to merge. 
                          Each file should contain the "{uniqueColumn}" column for proper matching.</p>
                        </div>
                      </div>
                    </div>
                  )}
                </div>
              )}
            </div>
          </div>
        )}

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
                    <span className="bg-gray-100 text-gray-800 text-xs font-medium px-2.5 py-0.5 rounded">
                      Suffix: {file.shortName}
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
                    {file.headers.map((header) => {
                      const isUniqueColumn = mergeMode === 'unique' && header === uniqueColumn;
                      const hasUniqueColumn = mergeMode === 'unique' && file.headers.includes(uniqueColumn);
                      
                      return (
                        <label
                          key={header}
                          className={`flex items-center space-x-2 p-2 rounded-lg border hover:bg-gray-50 cursor-pointer transition-colors ${
                            isUniqueColumn ? 'border-green-300 bg-green-50' : ''
                          } ${mergeMode === 'unique' && !hasUniqueColumn ? 'opacity-50' : ''}`}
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
                          <span className={`text-sm truncate flex items-center space-x-1 ${
                            isUniqueColumn ? 'text-green-800 font-medium' : 'text-gray-700'
                          }`}>
                            <span>{header}</span>
                            {isUniqueColumn && <Key className="h-3 w-3" />}
                          </span>
                        </label>
                      );
                    })}
                  </div>
                  
                  {mergeMode === 'unique' && uniqueColumn && !file.headers.includes(uniqueColumn) && (
                    <div className="mt-2 p-2 bg-red-50 border border-red-200 rounded-md">
                      <p className="text-xs text-red-800">
                        <strong>Warning:</strong> This file doesn't contain the "{uniqueColumn}" column and won't be included in the merge.
                      </p>
                    </div>
                  )}
                </div>

                {file.selectedColumns.length > 0 && (
                  <div className="mt-4 p-3 bg-gray-50 rounded-lg">
                    <p className="text-sm text-gray-600 mb-2">Selected columns preview:</p>
                    <div className="flex flex-wrap gap-1">
                      {file.selectedColumns.map((column) => {
                        const isUniqueColumn = mergeMode === 'unique' && column === uniqueColumn;
                        return (
                          <span
                            key={column}
                            className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium ${
                              isUniqueColumn 
                                ? 'bg-green-100 text-green-800' 
                                : 'bg-blue-100 text-blue-800'
                            }`}
                          >
                            {isUniqueColumn ? (
                              <span className="flex items-center space-x-1">
                                <Key className="h-3 w-3" />
                                <span>{column}</span>
                              </span>
                            ) : (
                              `${column}_${file.shortName}`
                            )}
                          </span>
                        );
                      })}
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
              disabled={mergeMode === 'unique' && !uniqueColumn}
              className="inline-flex items-center px-6 py-3 bg-blue-600 text-white font-medium rounded-lg hover:bg-blue-700 transition-colors shadow-lg hover:shadow-xl disabled:opacity-50 disabled:cursor-not-allowed"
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