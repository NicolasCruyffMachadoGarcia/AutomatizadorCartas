import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import Docxtemplater from 'docxtemplater';
import PizZip from 'pizzip';
import JSZip from 'jszip';
import { saveAs } from 'file-saver';

function App() {
  const [excelFile, setExcelFile] = useState(null);
  const [isGenerating, setIsGenerating] = useState(false);

  // Manejar subida de Excel
  const handleExcelUpload = (e) => {
    setExcelFile(e.target.files[0]);
  };


  // Obtener fecha actual en español
  const getCurrentDate = () => {
    const date = new Date();
    const meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
    return {
      dia: date.getDate().toString(),
      mes: meses[date.getMonth()]
    };
  };

  // El Algoritmo principal
  const generateContracts = async () => {
    if (!excelFile) {
      alert("Por favor, sube el archivo Excel.");
      return;
    }

    setIsGenerating(true);

    try {
      // 1. Leer la plantilla de Word desde la carpeta 'public'
      // Vite sirve los archivos de 'public' directamente en la ruta '/'
      const response = await fetch('/WordGuiaContratos.docx');
      if (!response.ok) {
        throw new Error("No se pudo encontrar plantilla_contrato.docx en la carpeta public");
      }
      const wordBuffer = await response.arrayBuffer();

      // 2. Leer el Excel
      const excelBuffer = await excelFile.arrayBuffer();
      const workbook = XLSX.read(excelBuffer, { type: 'array' });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      
      // Convertir Excel a JSON
      const data = XLSX.utils.sheet_to_json(worksheet);
      
      const { dia, mes } = getCurrentDate();
      const zip = new JSZip();

      // 3. Iterar sobre cada fila del Excel
      data.forEach((row) => {
        const dni = String(row["Etiquetas de fila"] || "").trim();
        const nombre = String(row["Titular"] || "").trim();
        const monto = String(row["Suma de Importe"] || "").trim();

        // Ignoramos la fila de "Total General"
        if (!dni || dni.toLowerCase().includes("total")) return;

        // Cargar el Word en PizZip
        const zipWord = new PizZip(wordBuffer);
        const doc = new Docxtemplater(zipWord, {
          paragraphLoop: true,
          linebreaks: true,
        });

        // Reemplazar variables
        doc.render({
          nombre: nombre,
          dni: dni,
          monto: monto,
          dia: dia,
          mes: mes
        });

        const blob = doc.getZip().generate({
          type: "blob",
          mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        });

        zip.file(`Contrato_${nombre.replace(/ /g, "_")}.docx`, blob);
      });

      // 4. Descargar el ZIP
      const zipContent = await zip.generateAsync({ type: "blob" });
      saveAs(zipContent, "Contratos_Generados.zip");
      
      alert("¡Contratos generados y descargados con éxito!");

    } catch (error) {
      console.error("Error generando contratos:", error);
      alert("Hubo un error al generar los contratos. Asegúrate de que plantilla_contrato.docx esté en la carpeta public.");
    } finally {
      setIsGenerating(false);
    }
  };

  return (
    <div className="min-h-screen bg-gray-100 flex items-center justify-center p-6">
      <div className="bg-white p-8 rounded-xl shadow-lg w-full max-w-md">
        <h1 className="text-2xl font-bold text-gray-800 mb-6 text-center">
          Generador de Autorizaciones 📄
        </h1>

        <div className="space-y-4">
          {/* Input Excel */}
          <div>
            <label className="block text-sm font-medium text-gray-700 mb-1">
              Sube tu reporte Excel (.xlsx)
            </label>
            <input 
              type="file" 
              accept=".xlsx, .xls" 
              onChange={handleExcelUpload}
              className="block w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-md file:border-0 file:text-sm file:font-semibold file:bg-blue-50 file:text-blue-700 hover:file:bg-blue-100 border border-gray-300 rounded-md"
            />
          </div>

          {/* Botón Generar */}
          <button 
            onClick={generateContracts}
            disabled={isGenerating || !excelFile}
            className={`w-full mt-6 py-2 px-4 border border-transparent rounded-md shadow-sm text-sm font-medium text-white 
              ${(isGenerating || !excelFile) ? 'bg-gray-400 cursor-not-allowed' : 'bg-blue-600 hover:bg-blue-700 focus:ring-2 focus:ring-offset-2 focus:ring-blue-500'}`}
          >
            {isGenerating ? 'Generando...' : 'Generar Contratos'}
          </button>
        </div>
      </div>
    </div>
  );
}

export default App;