"use client"

import React, { useState } from 'react';
import { Upload, FileSpreadsheet, Users, Mail, AlertCircle, CheckCircle } from 'lucide-react';
import * as XLSX from 'xlsx';

const ExcelProcessor = () => {
  const [outlookFile, setOutlookFile] = useState(null);
  const [appFile, setAppFile] = useState(null);
  const [results, setResults] = useState(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');

  // Function to read Excel file and return DataFrame-like object
  const readExcelFile = (file) => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, { type: 'array' });
          const sheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[sheetName];
          const jsonData = XLSX.utils.sheet_to_json(worksheet);
          resolve(jsonData);
        } catch (error) {
          reject(error);
        }
      };
      reader.onerror = () => reject(new Error('Failed to read file'));
      reader.readAsArrayBuffer(file);
    });
  };

  // JavaScript equivalent of get_outlook_user_emails function
  const getOutlookUserEmails = (data) => {
    try {
      // Create column mapping
      const processedData = data.map(row => ({
        title: row['Title'] || row['title'] || '',
        office: row['Office'] || row['office'] || '',
        outlook_user_email: row['User principal name'] || row['outlook_user_name'] || row['outlook_user_email'] || ''
      }));

      // Check if required columns exist (at least one row should have the mapped data)
      const hasRequiredColumns = processedData.some(row => 
        row.hasOwnProperty('title') && 
        row.hasOwnProperty('office') && 
        row.hasOwnProperty('outlook_user_email')
      );

      if (!hasRequiredColumns) {
        throw new Error('Required columns missing: title, office, outlook_user_email');
      }

      // Filter rows where either 'title' or 'office' is empty
      const filteredData = processedData.filter(row => 
        (!row.title || row.title === '') || (!row.office || row.office === '')
      );

      // Return the outlook_user_email column as array
      return filteredData
        .map(row => row.outlook_user_email)
        .filter(email => email && email !== '');

    } catch (error) {
      throw new Error(`Error processing outlook data: ${error.message}`);
    }
  };

  // JavaScript equivalent of common_elements function
  const findCommonElements = async (outlookData, appData) => {
    try {
      // Get outlook user emails
      const outlookEmails = getOutlookUserEmails(outlookData);

      // Get app user emails
      const appEmails = appData
        .map(row => row['app_user_email'] || row['esker_user_email'] || '')
        .filter(email => email && email !== '');

      if (appEmails.length === 0) {
        throw new Error('No app_user_email column found or no valid emails');
      }

      // Find common elements (intersection)
      const outlookSet = new Set(outlookEmails);
      const commonEmails = appEmails.filter(email => outlookSet.has(email));

      // Remove duplicates
      return [...new Set(commonEmails)];

    } catch (error) {
      throw new Error(`Error finding common elements: ${error.message}`);
    }
  };

  const handleFileUpload = (file, type) => {
    if (file && file.name.endsWith('.xlsx')) {
      if (type === 'outlook') {
        setOutlookFile(file);
      } else {
        setAppFile(file);
      }
      setError('');
    } else {
      setError('Please upload a valid Excel file (.xlsx)');
    }
  };

  const processFiles = async () => {
    if (!outlookFile || !appFile) {
      setError('Please upload both Excel files');
      return;
    }

    setLoading(true);
    setError('');
    setResults(null);

    try {
      // Read both Excel files
      const outlookData = await readExcelFile(outlookFile);
      const appData = await readExcelFile(appFile);

      // Process the data
      const commonEmails = await findCommonElements(outlookData, appData);

      // Set results
      setResults({
        commonEmails,
        outlookTotalRows: outlookData.length,
        appTotalRows: appData.length,
        commonCount: commonEmails.length
      });

    } catch (error) {
      setError(error.message);
    } finally {
      setLoading(false);
    }
  };

  const FileUploadArea = ({ onFileSelect, file, label, accept = ".xlsx" }) => (
    <div className="border-2 border-dashed border-gray-300 rounded-lg p-6 text-center hover:border-blue-400 transition-colors">
      <input
        type="file"
        accept={accept}
        onChange={(e) => onFileSelect(e.target.files[0])}
        className="hidden"
        id={`file-${label.toLowerCase().replace(' ', '-')}`}
      />
      <label 
        htmlFor={`file-${label.toLowerCase().replace(' ', '-')}`}
        className="cursor-pointer flex flex-col items-center space-y-2"
      >
        <FileSpreadsheet className="w-12 h-12 text-gray-400" />
        <span className="text-sm font-medium text-gray-700">{label}</span>
        {file ? (
          <span className="text-xs text-green-600 flex items-center">
            <CheckCircle className="w-4 h-4 mr-1" />
            {file.name}
          </span>
        ) : (
          <span className="text-xs text-gray-500">Click to upload .xlsx file</span>
        )}
      </label>
    </div>
  );

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100 p-4">
      <div className="max-w-4xl mx-auto">
        {/* Header */}
        <div className="text-center mb-8">
          <h1 className="text-3xl font-bold text-gray-800 mb-2">Active App Users</h1>
          <p className="text-gray-600">Upload Excel files to find inactive app users</p>
        </div>

        {/* File Upload Section */}
        <div className="bg-white rounded-lg shadow-lg p-6 mb-6">
          <h2 className="text-xl font-semibold text-gray-800 mb-4 flex items-center">
            <Upload className="w-5 h-5 mr-2" />
            Upload Files
          </h2>
          
          <div className="grid md:grid-cols-2 gap-4 mb-6">
            <FileUploadArea
              onFileSelect={(file) => handleFileUpload(file, 'outlook')}
              file={outlookFile}
              label="Outlook Users Active"
            />
            <FileUploadArea
              onFileSelect={(file) => handleFileUpload(file, 'app')}
              file={appFile}
              label="App Users Active"
            />
          </div>

          {error && (
            <div className="bg-red-50 border border-red-200 rounded-md p-3 mb-4 flex items-center">
              <AlertCircle className="w-5 h-5 text-red-500 mr-2" />
              <span className="text-red-700">{error}</span>
            </div>
          )}

          <button
            onClick={processFiles}
            disabled={!outlookFile || !appFile || loading}
            className="w-full bg-blue-600 hover:bg-blue-700 disabled:bg-gray-400 text-white font-medium py-3 px-4 rounded-md transition-colors flex items-center justify-center"
          >
            {loading ? (
              <>
                <div className="animate-spin rounded-full h-4 w-4 border-b-2 border-white mr-2"></div>
                Processing...
              </>
            ) : (
              <>
                <Users className="w-5 h-5 mr-2" />
                Process Files
              </>
            )}
          </button>
        </div>

        {/* Results Section */}
        {results && (
          <div className="bg-white rounded-lg shadow-lg p-6">
            <h2 className="text-xl font-semibold text-gray-800 mb-4 flex items-center">
              <Mail className="w-5 h-5 mr-2" />
              Results
            </h2>

            {/* Summary Stats */}
            <div className="grid grid-cols-3 gap-4 mb-6">
              <div className="bg-blue-50 rounded-lg p-4 text-center">
                <div className="text-2xl font-bold text-blue-600">{results.outlookTotalRows}</div>
                <div className="text-sm text-gray-600">Outlook Users</div>
              </div>
              <div className="bg-green-50 rounded-lg p-4 text-center">
                <div className="text-2xl font-bold text-green-600">{results.appTotalRows}</div>
                <div className="text-sm text-gray-600">App Users</div>
              </div>
              <div className="bg-purple-50 rounded-lg p-4 text-center">
                <div className="text-2xl font-bold text-purple-600">{results.commonCount}</div>
                <div className="text-sm text-gray-600">Inactive</div>
              </div>
            </div>

            {/* Inactive App Users List */}
            {results.commonEmails.length > 0 ? (
              <div>
                <h3 className="text-lg font-medium text-gray-800 mb-3">Inactive App Users:</h3>
                <div className="bg-gray-50 rounded-lg p-4 max-h-64 overflow-y-auto">
                  <ul className="space-y-1">
                    {results.commonEmails.map((email, index) => (
                      <li key={index} className="text-sm text-gray-700 py-1 px-2 bg-white rounded border">
                        {email}
                      </li>
                    ))}
                  </ul>
                </div>
              </div>
            ) : (
              <div className="text-center py-8">
                <div className="text-green-600 font-medium text-lg mb-2">All App users active.</div>
                <div className="text-sm text-gray-400">No inactive app users found in the uploaded files</div>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
};

export default ExcelProcessor;
