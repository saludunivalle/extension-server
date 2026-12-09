const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const os = require('os');
const JSZip = require('jszip');

/**
 * Utilidades para trabajar con archivos Excel
 * Proporciona métodos para crear, modificar y estilizar documentos Excel
 */

/**
 * Crea un libro de Excel desde una plantilla
 * @param {string} templatePath - Ruta al archivo de plantilla
 * @returns {Promise<ExcelJS.Workbook>} - Libro de Excel cargado
 */
const loadTemplateWorkbook = async (templatePath) => {
    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.readFile(templatePath);
      return workbook;
    } catch (error) {
      console.error('Error al cargar la plantilla Excel:', error);
      throw new Error(`Error al cargar plantilla Excel: ${error.message}`);
    }
  };

  /**
   * Crea un libro de Excel desde un stream de datos
   * @param {ReadableStream} stream - Stream de datos de Excel
   * @returns {Promise<ExcelJS.Workbook>} - Libro de Excel cargado
   */
  const loadWorkbookFromStream = async (stream) => {
    try {
      const workbook = new ExcelJS.Workbook();
      return await workbook.xlsx.read(stream);
    } catch (error) {
      console.error('Error al cargar Excel desde stream:', error);
      throw new Error(`Error al cargar Excel desde stream: ${error.message}`);
    }
  };
  
  /**
   * Crea un nuevo libro de Excel
   * @returns {ExcelJS.Workbook} - Nuevo libro de Excel
   */
  const createNewWorkbook = () => {
    return new ExcelJS.Workbook();
  };
  
  /**
   * Reemplaza marcadores en un libro de Excel
   * @param {ExcelJS.Workbook} workbook - Libro de Excel
   * @param {Object} data - Datos para reemplazar los marcadores
   * @param {Boolean} debug - Si es verdadero, muestra información de depuración
   */
  // Formato monetario colombiano. Se aplica como formato de Excel (no como
  // texto) para que los valores continúen siendo utilizables en fórmulas.
  const COP_NUM_FORMAT = '"$" #,##0';
  const monetaryFields = new Set([
    'valor_unitario', 'valor_inscripcion', 'valor_inscripcion_individual',
    'ingresos_vr_unit', 'total_ingresos', 'subtotal_gastos', 'imprevistos_3',
    'total_gastos_imprevistos', 'diferencia', 'fondo_comun',
    'facultad_instituto', 'escuela_departamento', 'total_recursos',
    'costos_indirectos_cantidad', 'administracion_cantidad',
    'descuentos_cantidad', 'total_costo_actividad', 'excedente_cantidad'
  ]);

  const isMonetaryField = (field) => {
    const base = String(field).replace(/_formatted$/, '');
    return monetaryFields.has(base) ||
      /^gasto_.+_valor_(unit|total)$/.test(base);
  };

  const parseNumericValue = (value) => {
    if (typeof value === 'number') return Number.isFinite(value) ? value : null;
    if (typeof value !== 'string') return null;
    const cleaned = value.replace(/[^\d,.-]/g, '').trim();
    if (!cleaned) return null;
    // Valores formateados por Intl.NumberFormat('es-CO'): 1.234.567,89.
    const normalized = cleaned.includes(',')
      ? cleaned.replace(/\./g, '').replace(',', '.')
      : cleaned.replace(/,/g, '');
    const parsed = Number(normalized);
    return Number.isFinite(parsed) ? parsed : null;
  };

  // Ajusta la altura de la fila de una celda según la longitud del texto para evitar que se corte
  const adjustRowHeightForCell = (sheet, cell) => {
    try {
      // No modificar la altura de filas de firmas (64 a 68) para mantener intactas las posiciones originales de firmas
      if (cell.row >= 64 && cell.row <= 68) return;

      const text = String(cell.value || '');
      if (!text || text.length <= 15) return;

      let effectiveWidth = 0;
      let targetRowNumber = cell.row;
      let isSingleRowMerge = true;

      if (cell.isMerged && cell.master) {
        const mergeModel = sheet._merges?.[cell.master.address]?.model;
        if (mergeModel) {
          targetRowNumber = mergeModel.top;
          isSingleRowMerge = mergeModel.top === mergeModel.bottom;
          for (let colIdx = mergeModel.left; colIdx <= mergeModel.right; colIdx++) {
            effectiveWidth += (sheet.getColumn(colIdx).width || 10);
          }
        }
      }

      if (effectiveWidth <= 0) {
        effectiveWidth = sheet.getColumn(cell.col).width || 12;
      }

      // Estimar caracteres por línea (aprox. 0.85 caracteres por unidad de ancho de columna)
      const charsPerLine = Math.max(15, Math.floor(effectiveWidth * 0.85));
      const paragraphs = text.split(/\r?\n/);
      let totalLines = 0;

      for (const para of paragraphs) {
        const linesInPara = Math.max(1, Math.ceil(para.length / charsPerLine));
        totalLines += linesInPara;
      }

      const neededHeight = Math.max(22, totalLines * 16.5 + 8);
      
      if (isSingleRowMerge) {
        const row = sheet.getRow(targetRowNumber);
        if ((row.height || 0) < neededHeight) {
          row.height = neededHeight;
        }
      }
    } catch (err) {
      console.warn('Error al ajustar altura de fila:', err.message);
    }
  };

  const replaceMarkers = (workbook, data, debug = false) => {
    if (!data) return;
    
    // Iteramos por cada hoja
    workbook.eachSheet(sheet => {
      // Marcadores encontrados para depuración
      const markersFound = new Set();
      const markersReplaced = new Set();
      
      // Iteramos por cada celda de la hoja
      sheet.eachRow({ includeEmpty: false }, (row) => {
        row.eachCell({ includeEmpty: false }, (cell) => {
          // Solo procesar celdas con texto
          if (cell.value && typeof cell.value === 'string') {
            const cellValue = cell.value;
            
            // Buscamos todos los marcadores de la forma {{nombre}}
            const markerRegex = /\{\{([^}]+)\}\}/g;
            let match;
            let newValue = cellValue;
            let replaced = false;
            
            while ((match = markerRegex.exec(cellValue)) !== null) {
              const marker = match[1].trim();
              markersFound.add(marker);
              
              // Verificamos si el marcador existe en los datos
              if (data[marker] !== undefined) {
                // Reemplazamos el marcador por el valor correspondiente
                // Cuando la celda contiene únicamente un campo monetario,
                // guardarlo como número permite que Excel calcule sobre él.
                const numericValue = isMonetaryField(marker)
                  ? parseNumericValue(data[marker])
                  : null;
                const replacement = numericValue !== null ? numericValue : data[marker];
                newValue = newValue.replace(`{{${marker}}}`, replacement);
                markersReplaced.add(marker);
                replaced = true;
              } else if (debug) {
                console.warn(`⚠️ Marcador no encontrado en los datos: ${marker}`);
              }
            }
            
            // Solo actualizamos la celda si hubo reemplazos
            if (replaced) {
              const exactMarker = /^\{\{([^}]+)\}\}$/.exec(cellValue);
              const exactField = exactMarker ? exactMarker[1].trim() : null;
              const numericValue = exactField && isMonetaryField(exactField)
                ? parseNumericValue(data[exactField])
                : null;
              cell.value = numericValue !== null ? numericValue : newValue;

              if (exactField && isMonetaryField(exactField)) {
                cell.numFmt = COP_NUM_FORMAT;
              } else if (typeof cell.value === 'string') {
                const trimmed = cell.value.trim().toLowerCase();
                const isShortOrBinary =
                  ['x', 'si', 'no', 'n/a', 'na'].includes(trimmed) ||
                  ['dia', 'mes', 'anio'].includes(exactField);
                
                // Las opciones del Formulario 1 se representan con una "X".
                // La plantilla puede traer una alineación distinta, por lo que
                // la centramos explícitamente tanto horizontal como verticalmente.
                if (trimmed === 'x') {
                  const markAlignment = {
                    ...(cell.alignment || {}),
                    horizontal: 'center',
                    vertical: 'middle',
                  };
                  cell.alignment = markAlignment;

                  if (cell.isMerged && cell.master) {
                    const mergeRange = sheet._merges?.[cell.master.address]?.model;
                    if (mergeRange) {
                      for (let r = mergeRange.top; r <= mergeRange.bottom; r++) {
                        const mRow = sheet.getRow(r);
                        for (let c = mergeRange.left; c <= mergeRange.right; c++) {
                          mRow.getCell(c).alignment = markAlignment;
                        }
                      }
                    }
                  }
                } else if (!isShortOrBinary) {
                  const textAlignment = {
                    ...(cell.alignment || {}),
                    wrapText: true,
                    horizontal: 'justify',
                    vertical: 'top',
                  };
                  cell.alignment = textAlignment;

                  if (cell.isMerged && cell.master) {
                    const mergeRange = sheet._merges?.[cell.master.address]?.model;
                    if (mergeRange) {
                      for (let r = mergeRange.top; r <= mergeRange.bottom; r++) {
                        const mRow = sheet.getRow(r);
                        for (let c = mergeRange.left; c <= mergeRange.right; c++) {
                          mRow.getCell(c).alignment = textAlignment;
                        }
                      }
                    }
                  }

                  adjustRowHeightForCell(sheet, cell);
                }
              }
            }
          }
        });
      });

      // Manejo específico para Formulario 1 (fila 66: Nombre de Solicitante y Director en una sola línea)
      const row66 = sheet.getRow(66);
      const row67 = sheet.getRow(67);
      const row67Col2 = String(row67.getCell(2).value || '').toLowerCase();
      const row67Col10 = String(row67.getCell(10).value || '').toLowerCase();
      const isForm1Signature = row67Col2.includes('coordinador') || row67Col10.includes('visto bueno');

      if (isForm1Signature) {
        const nombreSol = data.nombre_solicitante || data.nombre_coordinador || data.nombre_solicitante_firma;
        const nombreDir = data.nombre_director || data.nombre_director_firma;

        if (nombreSol) {
          try { sheet.unMergeCells('C66:H66'); } catch (e) {}
          try { sheet.unMergeCells('B66:H66'); } catch (e) {}
          sheet.mergeCells('B66:H66');
          const cellSol = sheet.getCell('B66');
          cellSol.value = `Nombre: ${nombreSol}`;
          cellSol.alignment = { horizontal: 'left', vertical: 'middle', wrapText: false };
          cellSol.font = { name: 'Arial', size: 8, color: { theme: 1 }, family: 2 };
        }

        if (nombreDir) {
          try { sheet.unMergeCells('J66:K66'); } catch (e) {}
          try { sheet.unMergeCells('J66:Q66'); } catch (e) {}
          sheet.mergeCells('J66:Q66');
          const cellDir = sheet.getCell('J66');
          cellDir.value = `Nombre: ${nombreDir}`;
          cellDir.alignment = { horizontal: 'left', vertical: 'middle', wrapText: false };
          cellDir.font = { name: 'Arial', size: 8, color: { theme: 1 }, family: 2 };
        }

        // Mantener las alturas exactas de las filas de firma para que el PDF posicione las firmas perfectamente
        sheet.getRow(65).height = 35.25;
        row66.height = 15.75;
        row67.height = 15.75;
      }

      // Manejo específico para Formulario 2 (fila 66 bajo los títulos de Coordinador y Visto Bueno)
      if (sheet.name === 'F-06-MP-05-01-01') {
        const row65 = sheet.getRow(65);
        const cell1Val = String(row65.getCell(1).value || '');
        if (cell1Val.includes('Coordinador')) {
          const row66 = sheet.getRow(66);
          const nombreSol = data.nombre_solicitante || data.nombre_coordinador || data.nombre_solicitante_firma;
          const nombreDir = data.nombre_director || data.nombre_director_firma;
          if (nombreSol) {
            const cellSol = row66.getCell(1);
            cellSol.value = `Nombre: ${nombreSol}`;
            cellSol.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
          }
          if (nombreDir) {
            const cellDir = row66.getCell(22);
            cellDir.value = `Nombre: ${nombreDir}`;
            cellDir.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
          }
        }
      }
      
      // Mostrar información de depuración si está habilitado
      if (debug) {
        console.log(`🔍 Hoja: ${sheet.name}`);
        console.log(`🔍 Marcadores encontrados (${markersFound.size}):`, Array.from(markersFound));
        console.log(`✅ Marcadores reemplazados (${markersReplaced.size}):`, Array.from(markersReplaced));
        console.log(`⚠️ Marcadores no reemplazados (${markersFound.size - markersReplaced.size}):`, 
          Array.from(markersFound).filter(m => !markersReplaced.has(m)));
      }
    });
  };
  
  /**
   * Guarda un libro de Excel en un archivo temporal
   * @param {ExcelJS.Workbook} workbook - Libro de Excel a guardar
   * @param {string} fileName - Nombre del archivo (sin extensión)
   * @returns {Promise<string>} - Ruta del archivo guardado
   */
  const saveToTempFile = async (workbook, fileName) => {
    try {
      const tempDir = os.tmpdir();
      const filePath = path.join(tempDir, `${fileName}.xlsx`);
      
      await workbook.xlsx.writeFile(filePath);
      return filePath;
    } catch (error) {
      console.error('Error al guardar archivo Excel temporal:', error);
      throw new Error(`Error al guardar Excel temporal: ${error.message}`);
    }
  };
  
  /**
   * Aplica estilos básicos a un rango de celdas
   * @param {ExcelJS.Worksheet} sheet - Hoja de Excel
   * @param {string} range - Rango de celdas (ej: 'A1:C5')
   * @param {Object} styles - Estilos a aplicar
   */
  const applyStyleToRange = (sheet, range, styles) => {
    const rangeRegex = /([A-Z]+)(\d+):([A-Z]+)(\d+)/;
    const match = range.match(rangeRegex);
    
    if (!match) {
      throw new Error(`Formato de rango inválido: ${range}`);
    }
    
    const [, startCol, startRow, endCol, endRow] = match;
    const startColIndex = colNameToIndex(startCol);
    const endColIndex = colNameToIndex(endCol);
    
    for (let row = parseInt(startRow); row <= parseInt(endRow); row++) {
      for (let colIdx = startColIndex; colIdx <= endColIndex; colIdx++) {
        const col = indexToColName(colIdx);
        const cellAddress = `${col}${row}`;
        const cell = sheet.getCell(cellAddress);
        
        Object.assign(cell, styles);
      }
    }
  };
  
  /**
   * Convierte nombre de columna a índice (A=0, B=1, etc.)
   * @param {string} colName - Nombre de columna (A, B, AA, etc.)
   * @returns {number} - Índice de columna
   */
  const colNameToIndex = (colName) => {
    let index = 0;
    for (let i = 0; i < colName.length; i++) {
      index = index * 26 + colName.charCodeAt(i) - 64;
    }
    return index - 1; // 0-based index
  };
  
  /**
   * Convierte índice a nombre de columna (0=A, 1=B, etc.)
   * @param {number} index - Índice de columna
   * @returns {string} - Nombre de columna
   */
  const indexToColName = (index) => {
    let name = '';
    index += 1; // 1-based
    
    while (index > 0) {
      const modulo = (index - 1) % 26;
      name = String.fromCharCode(65 + modulo) + name;
      index = Math.floor((index - modulo) / 26);
    }
    
    return name;
  };
  
  /**
   * Crea una tabla formateada en Excel
   * @param {ExcelJS.Worksheet} sheet - Hoja de Excel
   * @param {Array<string>} headers - Cabeceras de la tabla
   * @param {Array<Array>} data - Datos para la tabla
   * @param {Object} options - Opciones de formato
   */
  const createFormattedTable = (sheet, headers, data, options = {}) => {
    const { 
      startRow = 1, 
      startColumn = 'A',
      headerStyle = {
        font: { bold: true, color: { argb: 'FFFFFFFF' } },
        fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4472C4' } }
      },
      rowStyle = {
        font: { color: { argb: 'FF000000' } }
      },
      alternatingRowStyle = {
        fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } }
      }
    } = options;
  
    // Insertar cabeceras
    const headerRow = sheet.getRow(startRow);
    headers.forEach((header, idx) => {
      const cell = headerRow.getCell(colNameToIndex(startColumn) + idx + 1);
      cell.value = header;
      Object.assign(cell, headerStyle);
    });
  
    // Insertar datos
    data.forEach((rowData, rowIdx) => {
      const excelRow = sheet.getRow(startRow + rowIdx + 1);
      
      rowData.forEach((cellData, colIdx) => {
        const cell = excelRow.getCell(colNameToIndex(startColumn) + colIdx + 1);
        cell.value = cellData;
        
        // Aplicar estilo base para todas las filas
        Object.assign(cell, rowStyle);
        
        // Aplicar estilo alternado para filas pares
        if (rowIdx % 2 === 1 && alternatingRowStyle) {
          Object.assign(cell, alternatingRowStyle);
        }
      });
    });
  
    // Auto-ajustar columnas
    const maxColumn = colNameToIndex(startColumn) + headers.length;
    for (let i = colNameToIndex(startColumn); i < maxColumn; i++) {
      const column = sheet.getColumn(i + 1);
      let maxLength = headers[i - colNameToIndex(startColumn)].length;
      
      // Obtener longitud máxima para ajustar columna
      data.forEach(row => {
        const cellValue = String(row[i - colNameToIndex(startColumn)] || '');
        if (cellValue && cellValue.length > maxLength) {
          maxLength = cellValue.length;
        }
      });
      
      column.width = maxLength + 2; // Agregar espacio extra
    }
  };
  
  /**
   * Inserta filas dinámicas en una hoja de Excel a partir de una fila de ejemplo
   * @param {ExcelJS.Workbook} workbook - Libro de Excel
   * @param {string} sheetName - Nombre de la hoja
   * @param {number} exampleRowNumber - Número de la fila de ejemplo (1-based)
   * @param {Array<Array>} rowsData - Datos a insertar (cada elemento es un array de celdas)
   */
  const insertDynamicRows = (workbook, sheetName, exampleRowNumber, rowsData, tipo = 'gastos') => {
    const sheet = workbook.getWorksheet(sheetName);
    if (!sheet) throw new Error(`Hoja ${sheetName} no encontrada`);
    if (!rowsData || !rowsData.length) return;

    // Insertar filas después de la fila de ejemplo
    const insertStart = exampleRowNumber + 1;
    sheet.spliceRows(insertStart, 0, ...rowsData);

    // Copiar el formato de la fila de ejemplo a las nuevas filas
    const exampleRow = sheet.getRow(exampleRowNumber);
    for (let i = 0; i < rowsData.length; i++) {
      const newRow = sheet.getRow(insertStart + i);
      
      exampleRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const newCell = newRow.getCell(colNumber);
        
        // Copiar estilo base de la fila de ejemplo
        newCell.style = { ...cell.style };
        if (cell.numFmt) newCell.numFmt = cell.numFmt;
        if (cell.font) newCell.font = { ...cell.font };
        if (cell.alignment) newCell.alignment = { ...cell.alignment };
        if (cell.border) newCell.border = { ...cell.border };
        if (cell.fill) newCell.fill = { ...cell.fill };

        // Aplicar formato especial para riesgos
        if (tipo === 'riesgos') {
          if (colNumber === 1) { // Columna A
            // Formato especial para columna A: texto ajustado, negrilla, solo borde inferior
            newCell.font = { ...newCell.font, bold: true };
            newCell.alignment = { 
              ...newCell.alignment, 
              wrapText: true, 
              vertical: 'top', 
              horizontal: 'justify' 
            };
            newCell.border = {
              bottom: { style: 'thin', color: { argb: 'FF000000' } }
            };
          } else if (colNumber >= 2 && colNumber <= 3) { // Columnas B, C
            // Bordes externos completos para columnas B, C
            newCell.border = {
              top: { style: 'thin', color: { argb: 'FF000000' } },
              bottom: { style: 'thin', color: { argb: 'FF000000' } },
              left: { style: 'thin', color: { argb: 'FF000000' } },
              right: { style: 'thin', color: { argb: 'FF000000' } }
            };
            newCell.alignment = { 
              ...newCell.alignment, 
              wrapText: true, 
              vertical: 'top',
              horizontal: colNumber === 3 ? 'center' : 'justify'
            };
          } else if (colNumber === 4) { // Columna D
            // Solo bordes superior, izquierdo e inferior (sin borde derecho)
            newCell.border = {
              top: { style: 'thin', color: { argb: 'FF000000' } },
              bottom: { style: 'thin', color: { argb: 'FF000000' } },
              left: { style: 'thin', color: { argb: 'FF000000' } }
              // Sin borde derecho
            };
            newCell.alignment = { 
              ...newCell.alignment, 
              wrapText: true, 
              vertical: 'top',
              horizontal: 'justify'
            };
          }
        }
      });

      if (tipo === 'riesgos') {
        let maxLines = 1;
        const colWidths = { 1: 15, 2: 35, 3: 10, 4: 40 };
        [1, 2, 3, 4].forEach((cNum) => {
          const val = String(newRow.getCell(cNum).value || '');
          if (val) {
            const w = colWidths[cNum] || 25;
            const charsPerLine = Math.max(12, Math.floor(w * 0.85));
            let lines = 0;
            val.split(/\r?\n/).forEach((p) => {
              lines += Math.max(1, Math.ceil(p.length / charsPerLine));
            });
            if (lines > maxLines) maxLines = lines;
          }
        });
        const needed = Math.max(28, maxLines * 16.5 + 8);
        if ((newRow.height || 0) < needed) {
          newRow.height = needed;
        }
      }
    }

    // --- Manejo más seguro de merges para riesgos ---
    if (tipo === 'riesgos') {
      // Para riesgos, evitar copiar merges complejos que pueden causar errores
      console.log(`ℹ️ Aplicando formato simplificado para riesgos (sin merges complejos)`);
    } else {
      // --- Copiar merges de la fila de ejemplo a las filas nuevas (solo para gastos) ---
      try {
        // Forzar rangos esperados para gastos dinámicos
        const forcedExpenseMerges = [
          { startCol: 'F', endCol: 'V' },
          { startCol: 'W', endCol: 'Y' },
          { startCol: 'Z', endCol: 'AB' },
          { startCol: 'AC', endCol: 'AK' }
        ];

        const parseMergeRange = (mergeKey, mergeValue) => {
          const top = mergeValue?.top ?? mergeValue?.model?.top;
          const left = mergeValue?.left ?? mergeValue?.model?.left;
          const bottom = mergeValue?.bottom ?? mergeValue?.model?.bottom;
          const right = mergeValue?.right ?? mergeValue?.model?.right;

          if (top && left && bottom && right) {
            return {
              startCol: indexToColName(left - 1),
              startRow: top,
              endCol: indexToColName(right - 1),
              endRow: bottom,
              range: `${indexToColName(left - 1)}${top}:${indexToColName(right - 1)}${bottom}`
            };
          }

          const match = /^\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/.exec(mergeKey);
          if (!match) return null;
          return {
            startCol: match[1],
            startRow: parseInt(match[2], 10),
            endCol: match[3],
            endRow: parseInt(match[4], 10),
            range: `${match[1]}${match[2]}:${match[3]}${match[4]}`
          };
        };

        const clearDynamicExpenseMerges = (rowNum) => {
          const targetStartCol = colNameToIndex('F');
          const targetEndCol = colNameToIndex('AK');

          const mergeEntries = Object.entries(sheet._merges || {});
          const mergesToClear = mergeEntries
            .map(([mergeKey, mergeValue]) => parseMergeRange(mergeKey, mergeValue))
            .filter((parsed) => {
            if (!parsed) return false;

            const mergeStartCol = colNameToIndex(parsed.startCol);
            const mergeEndCol = colNameToIndex(parsed.endCol);
            const rowOverlaps = parsed.startRow <= rowNum && parsed.endRow >= rowNum;
            const colOverlaps = mergeStartCol <= targetEndCol && mergeEndCol >= targetStartCol;

            return rowOverlaps && colOverlaps;
            })
            .map((parsed) => parsed.range);

          [...new Set(mergesToClear)].forEach((range) => {
            try {
              sheet.unMergeCells(range);
            } catch (e) {
              // Ignorar y continuar para no bloquear el resto de merges
            }
          });
        };

        for (let i = 0; i < rowsData.length; i++) {
          const rowNum = insertStart + i;
          // Limpiar merges heredados en la fila y reaplicar estructura exacta de gastos
          clearDynamicExpenseMerges(rowNum);

          forcedExpenseMerges.forEach(({ startCol, endCol }) => {
            const mergeRange = `${startCol}${rowNum}:${endCol}${rowNum}`;
            try {
              sheet.mergeCells(mergeRange);
            } catch (e) {
              console.warn(`⚠️ No se pudo combinar ${mergeRange}: ${e.message}`);
            }
          });

          // Formato justificado para la descripción del gasto (columna F)
          const descCell = sheet.getCell(`F${rowNum}`);
          descCell.alignment = {
            ...(descCell.alignment || {}),
            wrapText: true,
            horizontal: 'justify',
            vertical: 'middle'
          };

          const descVal = String(descCell.value || '');
          if (descVal.length > 45) {
            const lines = Math.ceil(descVal.length / 42);
            const neededH = Math.max(22, lines * 16 + 6);
            if ((sheet.getRow(rowNum).height || 0) < neededH) {
              sheet.getRow(rowNum).height = neededH;
            }
          }

          // Centrar campos numéricos para dinámicos: cantidad, valor unitario, valor total
          ['W', 'Z', 'AC'].forEach((startCol) => {
            const cell = sheet.getCell(`${startCol}${rowNum}`);
            cell.alignment = {
              ...(cell.alignment || {}),
              horizontal: 'center',
              vertical: 'middle'
            };

            // Formato monetario para filas dinámicas de gastos
            cell.numFmt = COP_NUM_FORMAT;
          });
        }
      } catch (error) {
        console.warn(`⚠️ Error al procesar merges: ${error.message}`);
      }
    }
  };
  
  /**
   * Limpia los archivos temporales
   * @param {Array<string>} filePaths - Rutas de archivos a eliminar
   */
  const preserveTemplateVml = async (templatePath, outputPath) => {
    const source = await JSZip.loadAsync(fs.readFileSync(templatePath));
    const target = await JSZip.loadAsync(fs.readFileSync(outputPath));
    for (const name of Object.keys(source.files)) {
      if (/^xl\/drawings\/(drawing\d+\.xml|vmlDrawing\d+\.vml)$/.test(name) ||
          /^xl\/drawings\/_rels\/drawing\d+\.xml\.rels$/.test(name)) {
        target.file(name, await source.file(name).async('nodebuffer'));
      }
    }
    fs.writeFileSync(outputPath, await target.generateAsync({ type: 'nodebuffer' }));
  };

  const cleanupTempFiles = (filePaths) => {
    filePaths.forEach(filePath => {
      try {
        if (fs.existsSync(filePath)) {
          fs.unlinkSync(filePath);
        }
      } catch (error) {
        console.warn(`Error al eliminar archivo temporal ${filePath}:`, error);
      }
    });
  };
  
  /**
   * Verifica si un directorio temporal existe, lo crea si no
   * @param {string} dirPath - Ruta del directorio
   * @returns {string} - Ruta del directorio
   */
  const ensureTempDir = (dirPath = path.join(os.tmpdir(), 'extension-server-temp')) => {
    if (!fs.existsSync(dirPath)) {
      fs.mkdirSync(dirPath, { recursive: true });
    }
    return dirPath;
  };
  
  /**
   * Convierte datos de una hoja plana a un objeto
   * @param {Array<Array>} rows - Filas de datos
   * @param {Array<string>} headers - Cabeceras (opcional, usa primera fila si no se proporciona)
   * @returns {Array<Object>} - Datos convertidos a objetos
   */
  const rowsToObjects = (rows, headers = null) => {
    if (!rows || !rows.length) return [];
    
    const headerRow = headers || rows[0];
    const dataRows = headers ? rows : rows.slice(1);
    
    return dataRows.map(row => {
      const obj = {};
      headerRow.forEach((header, idx) => {
        obj[header] = row[idx] || '';
      });
      return obj;
    });
  };
  
  module.exports = {
    loadTemplateWorkbook,
    loadWorkbookFromStream,
    createNewWorkbook,
    replaceMarkers,
    saveToTempFile,
    applyStyleToRange,
    colNameToIndex,
    indexToColName,
    createFormattedTable,
    cleanupTempFiles,
    ensureTempDir,
    rowsToObjects,
    preserveTemplateVml,
    insertDynamicRows // Exportar la nueva función
  };
