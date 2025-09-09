import React, { useState } from 'react';
import { Upload, Download, Trash2, FileSpreadsheet, Plus, CheckCircle, AlertCircle } from 'lucide-react';
import * as XLSX from 'xlsx';

const ExcelMerger = () => {
  const [files, setFiles] = useState([]);
  const [mergedData, setMergedData] = useState([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [processStatus, setProcessStatus] = useState('');

  const handleFileUpload = (event) => {
    const selectedFiles = Array.from(event.target.files);
    const excelFiles = selectedFiles.filter(file => 
      file.name.endsWith('.xlsx') || file.name.endsWith('.xls')
    );
    
    if (excelFiles.length !== selectedFiles.length) {
      setProcessStatus('กรุณาเลือกไฟล์ Excel เท่านั้น (.xlsx, .xls)');
      return;
    }

    setFiles(prevFiles => [...prevFiles, ...excelFiles]);
    setProcessStatus(`เพิ่ม ${excelFiles.length} ไฟล์สำเร็จ`);
  };

  const removeFile = (index) => {
    setFiles(files.filter((_, i) => i !== index));
    setProcessStatus('ลบไฟล์สำเร็จ');
  };

  const clearAllFiles = () => {
    setFiles([]);
    setMergedData([]);
    setProcessStatus('ล้างไฟล์ทั้งหมดแล้ว');
  };

  const mergeFiles = async () => {
    if (files.length === 0) {
      setProcessStatus('กรุณาเลือกไฟล์ก่อน');
      return;
    }

    setIsProcessing(true);
    setProcessStatus('กำลังประมวลผล...');

    try {
      let allData = [];
      
      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        
        const arrayBuffer = await file.arrayBuffer();
        const workbook = XLSX.read(arrayBuffer, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { 
          header: 1,
          raw: false
        });
        
        if (i === 0) {
          allData = [...jsonData];
        } else {
          const dataWithoutFirstTwoRows = jsonData.slice(2).filter(row => 
            row.length > 0 && row.some(cell => cell !== undefined && cell !== null && cell !== '')
          );
          allData = [...allData, ...dataWithoutFirstTwoRows];
        }
      }
      
      // กรองแถวว่าง
      const cleanedData = allData.filter(row => 
        row.length > 0 && row.some(cell => cell !== undefined && cell !== null && cell !== '')
      );
      
      // แปลงวันที่ใน cleanedData ให้เป็นรูปแบบ mm/dd/yyyy hh:mm ด้วยปี 4 หลัก
      const formattedData = cleanedData.map(row => 
        row.map(cell => {
          if (typeof cell === 'string' && /(\d{1,2}\/\d{1,2}\/\d{2})\s(\d{1,2}:\d{2})/.test(cell)) {
            // แปลงวันที่จาก mm/dd/yy hh:mm เป็น mm/dd/yyyy hh:mm
            const [datePart, timePart] = cell.split(' ');
            const [month, day, year] = datePart.split('/');
            const fullYear = year.length === 2 ? `20${year}` : year; // สมมติปี 2000s
            return `${month}/${day}/${fullYear} ${timePart}`;
          } else if (typeof cell === 'string' && /^\d{1,2}\/\d{1,2}\/\d{2}$/.test(cell)) {
            // แปลงวันที่จาก mm/dd/yy เป็น mm/dd/yyyy
            const [month, day, year] = cell.split('/');
            const fullYear = year.length === 2 ? `20${year}` : year;
            return `${month}/${day}/${fullYear}`;
          }
          return cell;
        })
      );
      
      setMergedData(formattedData);
      setProcessStatus(`รวมไฟล์เรียบร้อยแล้ว! รวมทั้งหมด ${formattedData.length - 1} แถวข้อมูล`);
      
    } catch (error) {
      console.error('Error merging files:', error);
      setProcessStatus('เกิดข้อผิดพลาดในการรวมไฟล์: ' + error.message);
    } finally {
      setIsProcessing(false);
    }
  };

  // ในฟังก์ชัน downloadMergedFile
  // ใน function downloadMergedFile
const downloadMergedFile = async () => {
  if (mergedData.length === 0) {
    setProcessStatus('ไม่มีข้อมูลให้ดาวน์โหลด');
    return;
  }

  try {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(mergedData);
    
    // กำหนดรูปแบบวันที่ในไฟล์ที่ดาวน์โหลด
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let C = range.s.c; C <= range.e.c; ++C) {
      for (let R = range.s.r + 1; R <= range.e.r; ++R) { // Skip header row
        const cellAddress = XLSX.utils.encode_cell({r: R, c: C});
        const cell = ws[cellAddress];
        
        if (cell && cell.v && typeof cell.v === 'string' && /(\d{2}\/\d{2}\/\d{4})\s(\d{1,2}:\d{2})/.test(cell.v)) {
          const [datePart, timePart] = cell.v.split(' ');
          const [month, day, year] = datePart.split('/');
          const date = new Date(`${year}-${month}-${day} ${timePart}`);
          if (!isNaN(date.getTime())) {
            cell.t = 'n';
            cell.v = Math.floor((date.getTime() / (1000 * 86400)) + 25569);
            cell.z = 'mm/dd/yyyy hh:mm'; // รองรับทั้งวันที่และเวลา
          }
        } else if (cell && cell.v && typeof cell.v === 'string' && /^\d{2}\/\d{2}\/\d{4}$/.test(cell.v)) {
          const [month, day, year] = cell.v.split('/');
          const date = new Date(`${year}-${month}-${day}`);
          if (!isNaN(date.getTime())) {
            cell.t = 'n';
            cell.v = Math.floor((date.getTime() / (1000 * 86400)) + 25569);
            cell.z = 'mm/dd/yyyy';
          }
        }
      }
    }

    // กำหนดรูปแบบตาราง (styling) ให้สวยและอ่านง่าย
    const borderStyle = {
      top: { style: 'thin', color: { rgb: 'D1D5DB' } },
      bottom: { style: 'thin', color: { rgb: 'D1D5DB' } },
      left: { style: 'thin', color: { rgb: 'D1D5DB' } },
      right: { style: 'thin', color: { rgb: 'D1D5DB' } }
    };

    // กำหนดสีพื้นหลังสำหรับ header
    const headerFill = {
      fgColor: { rgb: 'F3F4F6' }
    };

    // กำหนดสีพื้นหลังสลับแถวเพื่อให้อ่านง่าย
    const alternateFill = {
      fgColor: { rgb: 'FAFAFA' }
    };

    for (let R = range.s.r; R <= range.e.r; ++R) {
      for (let C = range.s.c; C <= range.e.c; ++C) {
        const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
        if (!ws[cellAddress]) {
          // สร้างเซลล์ว่างถ้าไม่มีข้อมูล
          ws[cellAddress] = { t: 's', v: '' };
        }
        if (!ws[cellAddress].s) ws[cellAddress].s = {};
        
        // เพิ่มเส้นขอบให้ทุกเซลล์
        ws[cellAddress].s.border = borderStyle;
        
        // จัดตำแหน่งข้อมูลให้ตรงกลาง
        ws[cellAddress].s.alignment = { 
          horizontal: 'center', 
          vertical: 'center',
          wrapText: true 
        };
        
        if (R === 0) {
          // ทำให้ header row เป็นตัวหนาและมีพื้นหลังสี
          ws[cellAddress].s.font = { bold: true, color: { rgb: '374151' } };
          ws[cellAddress].s.fill = headerFill;
        } else if (R % 2 === 0) {
          // สลับสีพื้นหลังแถวเพื่อให้อ่านง่าย
          ws[cellAddress].s.fill = alternateFill;
        }
      }
    }

    // ปรับความกว้างคอลัมน์อัตโนมัติตามเนื้อหา
    const colWidths = [];
    for (let C = range.s.c; C <= range.e.c; ++C) {
      let maxWidth = 0;
      for (let R = range.s.r; R <= range.e.r; ++R) {
        const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
        const cell = ws[cellAddress];
        if (cell && cell.v) {
          const cellWidth = String(cell.v).length;
          maxWidth = Math.max(maxWidth, cellWidth);
        }
      }
      // กำหนดความกว้างขั้นต่ำและสูงสุด
      colWidths.push({ wch: Math.min(Math.max(maxWidth + 2, 10), 50) });
    }
    ws['!cols'] = colWidths;
    
    XLSX.utils.book_append_sheet(wb, ws, 'Merged Data');
    const timestamp = new Date().toISOString().slice(0, 19).replace(/:/g, '-');
    const filename = `merged_excel_${timestamp}.xlsx`;
    XLSX.writeFile(wb, filename);
    setProcessStatus('ดาวน์โหลดไฟล์สำเร็จแล้ว!');
    
  } catch (error) {
    console.error('Error downloading file:', error);
    setProcessStatus('เกิดข้อผิดพลาดในการดาวน์โหลด: ' + error.message);
  }
};

  const formatFileSize = (bytes) => {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
  };

  const formatCellValue = (value) => {
    if (typeof value === 'number' && value > 25000 && value < 100000) {
      const excelDate = new Date((value - 25569) * 86400 * 1000);
      if (excelDate instanceof Date && !isNaN(excelDate)) {
        return excelDate.toLocaleDateString('en-US', { 
          day: '2-digit', 
          month: '2-digit', 
          year: 'numeric' 
        }); // ผลลัพธ์เช่น 08/31/2025
      }
    }
    return value;
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 via-indigo-50 to-purple-50 p-6">
      <div className="max-w-6xl mx-auto">
        {/* Header */}
        <div className="text-center mb-8">
          <div className="flex items-center justify-center gap-3 mb-4">
            <FileSpreadsheet className="h-10 w-10 text-indigo-600" />
            <h1 className="text-4xl font-bold text-gray-800">Excel Files Merger</h1>
          </div>
          <p className="text-gray-600 text-lg">รวมไฟล์ Excel หลายไฟล์เป็นไฟล์เดียว โดยรักษา header จากไฟล์แรกเท่านั้น</p>
        </div>

        {/* Upload Section */}
        <div className="bg-white rounded-xl shadow-lg p-6 mb-6">
          <div className="border-2 border-dashed border-indigo-300 rounded-lg p-8 text-center hover:border-indigo-400 transition-colors">
            <Upload className="h-12 w-12 text-indigo-400 mx-auto mb-4" />
            <div className="space-y-2">
              <p className="text-lg text-gray-700">เลือกไฟล์ Excel ที่ต้องการรวม</p>
              <p className="text-sm text-gray-500">รองรับไฟล์ .xlsx และ .xls</p>
            </div>
            <label className="inline-block mt-4">
              <input
                type="file"
                multiple
                accept=".xlsx,.xls"
                onChange={handleFileUpload}
                className="hidden"
              />
              <div className="bg-indigo-600 hover:bg-indigo-700 text-white px-6 py-3 rounded-lg cursor-pointer inline-flex items-center gap-2 transition-colors">
                <Plus className="h-5 w-5" />
                เลือกไฟล์
              </div>
            </label>
          </div>
        </div>

        {/* Files List */}
        {files.length > 0 && (
          <div className="bg-white rounded-xl shadow-lg p-6 mb-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-xl font-semibold text-gray-800">ไฟล์ที่เลือก ({files.length} ไฟล์)</h2>
              <button
                onClick={clearAllFiles}
                className="text-red-600 hover:text-red-700 px-3 py-1 rounded-lg hover:bg-red-50 transition-colors inline-flex items-center gap-2"
              >
                <Trash2 className="h-4 w-4" />
                ล้างทั้งหมด
              </button>
            </div>
            <div className="space-y-3">
              {files.map((file, index) => (
                <div key={index} className="flex items-center justify-between p-4 bg-gray-50 rounded-lg">
                  <div className="flex items-center gap-3">
                    <FileSpreadsheet className="h-6 w-6 text-green-600" />
                    <div>
                      <p className="font-medium text-gray-800">{file.name}</p>
                      <p className="text-sm text-gray-500">{formatFileSize(file.size)}</p>
                    </div>
                    {index === 0 && (
                      <span className="bg-blue-100 text-blue-800 text-xs px-2 py-1 rounded-full">
                        ไฟล์หลัก (รักษา header)
                      </span>
                    )}
                  </div>
                  <button
                    onClick={() => removeFile(index)}
                    className="text-red-500 hover:text-red-700 p-2 hover:bg-red-50 rounded-lg transition-colors"
                  >
                    <Trash2 className="h-5 w-5" />
                  </button>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Action Buttons */}
        {files.length > 0 && (
          <div className="bg-white rounded-xl shadow-lg p-6 mb-6">
            <div className="flex flex-col sm:flex-row gap-4 items-center justify-center">
              <button
                onClick={mergeFiles}
                disabled={isProcessing}
                className="w-full sm:w-auto bg-indigo-600 hover:bg-indigo-700 disabled:bg-gray-400 text-white px-8 py-3 rounded-lg font-medium transition-colors inline-flex items-center justify-center gap-2"
              >
                {isProcessing ? (
                  <>
                    <div className="animate-spin h-5 w-5 border-2 border-white border-t-transparent rounded-full"></div>
                    กำลังประมวลผล...
                  </>
                ) : (
                  <>
                    <CheckCircle className="h-5 w-5" />
                    รวมไฟล์
                  </>
                )}
              </button>
              
              {mergedData.length > 0 && (
                <button
                  onClick={downloadMergedFile}
                  className="w-full sm:w-auto bg-green-600 hover:bg-green-700 text-white px-8 py-3 rounded-lg font-medium transition-colors inline-flex items-center justify-center gap-2"
                >
                  <Download className="h-5 w-5" />
                  ดาวน์โหลดไฟล์รวม
                </button>
              )}
            </div>
          </div>
        )}

        {/* Status */}
        {processStatus && (
          <div className="bg-white rounded-xl shadow-lg p-6 mb-6">
            <div className="flex items-center gap-3">
              {processStatus.includes('เกิดข้อผิดพลาด') || processStatus.includes('กรุณา') ? (
                <AlertCircle className="h-6 w-6 text-red-500" />
              ) : (
                <CheckCircle className="h-6 w-6 text-green-500" />
              )}
              <p className={`font-medium ${
                processStatus.includes('เกิดข้อผิดพลาด') || processStatus.includes('กรุณา') 
                  ? 'text-red-700' 
                  : 'text-green-700'
              }`}>
                {processStatus}
              </p>
            </div>
          </div>
        )}

        {/* Preview */}
        {mergedData.length > 0 && (
          <div className="bg-white rounded-xl shadow-lg p-6">
            <h2 className="text-xl font-semibold text-gray-800 mb-4">ตัวอย่างข้อมูลที่รวมแล้ว</h2>
            <div className="overflow-x-auto">
              <table className="w-full border-collapse border border-gray-300 text-sm">
                <thead className="bg-gray-50">
                  {mergedData.length > 0 && (
                    <tr>
                      {mergedData[0].map((header, index) => (
                        <th key={index} className="border border-gray-300 px-3 py-2 text-left font-semibold text-gray-700">
                          {header || `Column ${index + 1}`}
                        </th>
                      ))}
                    </tr>
                  )}
                </thead>
                <tbody>
                  {mergedData.slice(1, 11).map((row, rowIndex) => (
                    <tr key={rowIndex} className={rowIndex % 2 === 0 ? 'bg-white' : 'bg-gray-50'}>
                      {row.map((cell, cellIndex) => (
                        <td key={cellIndex} className="border border-gray-300 px-3 py-2 text-gray-600">
                          {formatCellValue(cell) || '-'}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
              {mergedData.length > 11 && (
                <p className="text-center text-gray-500 mt-4 py-2">
                  ... และอีก {mergedData.length - 11} แถว
                </p>
              )}
            </div>
          </div>
        )}

        {/* Instructions */}
        <div className="bg-blue-50 border border-blue-200 rounded-xl p-6 mt-6">
          <h3 className="text-lg font-semibold text-blue-800 mb-3">วิธีใช้งาน:</h3>
          <ol className="text-blue-700 space-y-2 list-decimal list-inside">
            <li>เลือกไฟล์ Excel หลายไฟล์ที่ต้องการรวมกัน</li>
            <li>ไฟล์แรกจะถูกใช้เป็นไฟล์หลัก (รักษา header และแถว 1-2 ไว้)</li>
            <li>ไฟล์ที่เหลือจะตัด 2 แถวบนสุดและนำข้อมูลต่อไปนี้มาต่อกัน</li>
            <li>กดปุ่ม "รวมไฟล์" เพื่อประมวลผล</li>
            <li>ดูตัวอย่างข้อมูลที่รวมแล้ว (วันที่จะแสดงในรูปแบบที่อ่านได้)</li>
            <li>คลิกเซลล์เพื่อแก้ไขข้อมูลผ่าน Formula Bar (สำหรับวันที่ใช้รูปแบบ mm/dd/yyyy)</li>
            <li>กดปุ่ม "ดาวน์โหลดไฟล์รวม" เพื่อบันทึกผลลัพธ์</li>
          </ol>
        </div>
      </div>
      {/* Credit */}
<div className="text-center mt-8 text-gray-500 text-sm">
  © 2025 Kunatip U-tong
</div>

    </div>
  );
};

export default ExcelMerger;