const { google } = require('googleapis');
const { jwtClient } = require('../config/google');
// --- FIX: Add required utilities ---
const excelUtils = require('../utils/excelUtils'); 
const fs = require('fs');
const path = require('path');
const os = require('os');
// --- End FIX ---
const { generateExpenseRows } = require('./dynamicRows');
const expensesGenerator = require('./dynamicRows/expensesGenerator');
const riskReportService = require('./riskReportService');

/**
 * Servicio para manejar operaciones con Google Drive
 */

class DriveService {
  constructor() {
    this.drive = google.drive({ version: 'v3', auth: this.createDriveAuth() });
    this.templateFolderId = '12bxb0XEArXMLvc7gX2ndqJVqS_sTiiUE'; //Folder con plantillas
    this.uploadsFolder = this.normalizeDriveFolderId(
      process.env.DRIVE_UPLOADS_FOLDER ||
      process.env.DRIVE_UPLOADS_FOLDER_ID ||
      process.env.UPLOADS_FOLDER_ID ||
      '1iDJTcUYCV7C7dTsa0Y3rfBAjFUUelu-x'
    );
    this.uploadsFolderValidated = false;
    
    // IDs de plantillas de formularios
    this.templateIds = {
      1: '1cbKIx8vINJnbRPj0MkNDl6uz6nSzgFru', //Plantilla de formulario 1
      2: '1uv3WH1ivc5hPFPAwH8DVMg_tYsdQpBvB', //Plantilla de formulario 2
      3: '1Tq-V2BSoe17-xjOeWeqaq4Hm6bU1dLx0TG-bcIhnS_4', //Plantilla de formulario 3
      4: '1FTC7Vq3O4ultexRPXYrJKOpL9G0071-0', //Plantilla de formulario 4
    };
  }

  createDriveAuth() {
    const refreshToken = String(process.env.GOOGLE_DRIVE_REFRESH_TOKEN || '').trim();
    if (!refreshToken) return jwtClient;

    const clientId = process.env.GOOGLE_CLIENT_ID || process.env.client_id;
    const clientSecret = process.env.GOOGLE_CLIENT_SECRET || process.env.client_secret;
    const redirectUri = process.env.GOOGLE_DRIVE_REDIRECT_URI ||
      process.env.DRIVE_OAUTH_REDIRECT_URI ||
      'http://localhost:3002/oauth2callback';

    if (!clientId || !clientSecret) {
      throw new Error('Para usar GOOGLE_DRIVE_REFRESH_TOKEN también se requieren GOOGLE_CLIENT_ID y GOOGLE_CLIENT_SECRET');
    }

    const oauthClient = new google.auth.OAuth2(clientId, clientSecret, redirectUri);
    oauthClient.setCredentials({ refresh_token: refreshToken });
    return oauthClient;
  }

  normalizeDriveFolderId(value) {
    const raw = String(value || '').trim();
    if (!raw) return '';

    // Permite enviar directamente el ID o una URL de Drive.
    const folderMatch = raw.match(/\/folders\/([a-zA-Z0-9_-]+)/);
    if (folderMatch && folderMatch[1]) {
      return folderMatch[1];
    }

    return raw;
  }

  async assertFolderAccessible(folderId) {
    if (!folderId) {
      throw new Error('No se definió DRIVE_UPLOADS_FOLDER_ID/UPLOADS_FOLDER_ID para subir adjuntos');
    }

    if (this.uploadsFolderValidated && folderId === this.uploadsFolder) {
      return;
    }

    try {
      const folderInfo = await this.drive.files.get({
        fileId: folderId,
        fields: 'id,name,mimeType,driveId',
        supportsAllDrives: true
      });

      const mimeType = folderInfo.data?.mimeType;
      if (mimeType !== 'application/vnd.google-apps.folder') {
        throw new Error(`El ID ${folderId} existe pero no corresponde a una carpeta de Drive`);
      }

      this.uploadsFolderValidated = true;
      console.log('✅ Carpeta de uploads verificada:', {
        id: folderInfo.data.id,
        name: folderInfo.data.name,
        driveId: folderInfo.data.driveId || 'Mi unidad'
      });

      // Aviso preventivo: con JWT de Service Account, subir a "Mi unidad" suele fallar por cuota.
      if (!folderInfo.data.driveId) {
        console.warn(
          '⚠️ La carpeta de uploads está en Mi unidad. Las Service Accounts sin delegación suelen fallar con storageQuotaExceeded. Se recomienda usar una carpeta en Shared Drive.'
        );
      }
    } catch (error) {
      const serviceAccountEmail = process.env.GOOGLE_CLIENT_EMAIL || 'SERVICE_ACCOUNT';
      throw new Error(
        `No hay acceso a la carpeta de Drive (${folderId}). Comparte esa carpeta con ${serviceAccountEmail} como Editor. Error original: ${error.message}`
      );
    }
  }

  getDriveApiError(error) {
    const apiError = error?.response?.data?.error || {};
    const apiErrorItem = Array.isArray(apiError.errors) ? apiError.errors[0] : null;
    const rawErrorItem = Array.isArray(error?.errors) ? error.errors[0] : null;

    return {
      reason: apiErrorItem?.reason || rawErrorItem?.reason || '',
      message: apiErrorItem?.message || apiError.message || rawErrorItem?.message || error?.message || 'Error desconocido',
      status: error?.response?.status || error?.status || 500
    };
  }

  /**
   * Sube un archivo a Google Drive
   * @param {Object} file - Objeto de archivo de Multer
   * @param {String} folderDestination - ID de carpeta destino (opcional)
   * @param {String} fileName - Nombre opcional para el archivo en Drive
   * @returns {Promise<String>} - URL del archivo subido
   */

  async uploadFile(file, folderDestination = this.uploadsFolder, fileName = file?.originalname) {
    const resolvedFolderId = this.normalizeDriveFolderId(folderDestination);

    try {
      if (!file) {
        throw new Error('No se proporcionó ningún archivo para subir');
      }

      await this.assertFolderAccessible(resolvedFolderId);

      console.log('📤 Iniciando upload a Drive:', {
        originalname: file.originalname,
        mimetype: file.mimetype,
        size: file.size,
        folderDestination: resolvedFolderId
      });

      const fileMetadata = {
        name: fileName || file.originalname,
        parents: [resolvedFolderId]
      };
      
      const media = {
        mimeType: file.mimetype,
        body: fs.createReadStream(file.path)
      };
      
      const uploadedFile = await this.drive.files.create({
        requestBody: fileMetadata,
        media: media,
        fields: 'id',
        supportsAllDrives: true
      });
      
      const fileId = uploadedFile.data.id;
      console.log('✅ Archivo creado en Drive con fileId:', fileId);
      
      // Hacer el archivo accesible públicamente
      await this.makeFilePublic(fileId);
      
      return `https://drive.google.com/file/d/${fileId}/view`;
    } catch (error) {
      console.error('Error al subir archivo a Google Drive:', error);

      const { reason, message } = this.getDriveApiError(error);
      const serviceAccountEmail = process.env.GOOGLE_CLIENT_EMAIL || 'SERVICE_ACCOUNT';

      if (reason === 'storageQuotaExceeded') {
        throw new Error(
          `La Service Account no tiene cuota para subir en Mi unidad. Usa una carpeta en Shared Drive y compártela con ${serviceAccountEmail} como Content manager/Manager. Carpeta actual: ${resolvedFolderId}`
        );
      }

      throw new Error(`Error al subir archivo: ${message}`);
    }
  }

  async sanitizeSpreadsheet(fileId, formNumber) {
    try {
      const auth = this.createDriveAuth();
      const sheets = google.sheets({ version: 'v4', auth });
      const meta = await sheets.spreadsheets.get({
        spreadsheetId: fileId,
        fields: 'sheets.properties'
      });
      const requests = [];
      const sheetsList = meta.data?.sheets || [];

      // Eliminar hoja "Notas" en Formulario 1 si existe
      if (formNumber === 1 && sheetsList.length > 1) {
        sheetsList.forEach((s) => {
          if ((s.properties?.title || '').toLowerCase() === 'notas' && s.properties?.sheetId !== undefined) {
            requests.push({ deleteSheet: { sheetId: s.properties.sheetId } });
          }
        });
      }

      const mainSheet = sheetsList.find(
        (s) => !(formNumber === 1 && (s.properties?.title || '').toLowerCase() === 'notas')
      ) || sheetsList[0];

      const maxCols = formNumber === 1 ? 18 : formNumber === 2 ? 37 : null;
      if (maxCols && mainSheet?.properties?.sheetId !== undefined) {
        const sheetProps = mainSheet.properties;
        const grid = sheetProps.gridProperties || {};
        const nextGrid = {};
        const fields = [];

        if (grid.columnCount > maxCols) {
          nextGrid.columnCount = maxCols;
          fields.push('gridProperties.columnCount');
        }

        // Truncar filas vacías al final para evitar decenas de páginas en blanco al exportar a PDF
        try {
          const maxColLetter = formNumber === 1 ? 'R' : 'AK';
          const sheetTitle = String(sheetProps.title || 'Sheet1').replace(/'/g, "''");
          const valuesRes = await sheets.spreadsheets.values.get({
            spreadsheetId: fileId,
            range: `'${sheetTitle}'!A1:${maxColLetter}`
          });
          const rows = valuesRes.data?.values || [];
          const lastNonEmptyRow = rows.reduce(
            (last, row, idx) => (Array.isArray(row) && row.some((cell) => String(cell ?? '').trim() !== '') ? idx + 1 : last),
            0
          );
          const minRows = formNumber === 1 ? 69 : formNumber === 2 ? 65 : 1;
          const targetRows = Math.max(lastNonEmptyRow, minRows);
          if (targetRows > 0 && grid.rowCount > targetRows) {
            nextGrid.rowCount = targetRows;
            fields.push('gridProperties.rowCount');
          }
        } catch (valErr) {
          console.warn(`Aviso: no se pudo determinar la última fila usada (${fileId}):`, valErr.message);
        }

        if (fields.length > 0) {
          requests.push({
            updateSheetProperties: {
              properties: {
                sheetId: sheetProps.sheetId,
                gridProperties: nextGrid
              },
              fields: fields.join(',')
            }
          });
        }
      }

      if (requests.length > 0) {
        await sheets.spreadsheets.batchUpdate({
          spreadsheetId: fileId,
          requestBody: { requests }
        });
        console.log(`✅ Hoja sanitizada (form ${formNumber}): eliminadas hojas, filas o columnas sobrantes.`);
      }
    } catch (err) {
      console.warn(`Aviso: no se pudo sanitizar la hoja de cálculo (${fileId}):`, err.message);
    }
  }

  async exportFileAsPdf(fileId, outputPath, options = {}) {
    const formNumber = options.formNumber;
    try {
      const auth = this.createDriveAuth();
      const sheets = google.sheets({ version: 'v4', auth });

      let sheetGid = options.sheetGid;
      if (sheetGid === undefined) {
        try {
          const meta = await sheets.spreadsheets.get({
            spreadsheetId: fileId,
            fields: 'sheets.properties'
          });
          const sheetsList = meta.data?.sheets || [];
          if (sheetsList.length > 0) {
            sheetGid = sheetsList[0].properties?.sheetId ?? 0;
            if (formNumber) {
              await this.sanitizeSpreadsheet(fileId, formNumber).catch(() => {});
            }
          }
        } catch (metaErr) {
          console.warn('Aviso: no se pudo consultar metadata para PDF export:', metaErr.message);
        }
      }

      const gidParam = sheetGid !== undefined ? `&gid=${sheetGid}` : '';
      const exportUrl = `https://docs.google.com/spreadsheets/d/${fileId}/export?format=pdf` +
        `&portrait=true` +
        `&size=letter` +
        `&fitw=true` +
        `&gridlines=false` +
        `&printtitle=false` +
        `&sheetnames=false` +
        `&fzr=false` +
        gidParam;

      console.log(`📄 Exportando PDF desde Sheets con fitw=true y gid=${sheetGid ?? 'default'}`);
      const response = await auth.request({
        url: exportUrl,
        responseType: 'arraybuffer'
      });

      if (response?.data && (response.data.byteLength > 0 || response.data.length > 0)) {
        await fs.promises.writeFile(outputPath, Buffer.from(response.data));
        return outputPath;
      }
    } catch (sheetErr) {
      console.warn(`Aviso: exportación optimizada de Sheets falló (${sheetErr.message}). Usando fallback drive.files.export.`);
    }

    const response = await this.drive.files.export(
      { fileId, mimeType: 'application/pdf' },
      { responseType: 'arraybuffer' }
    );
    await fs.promises.writeFile(outputPath, Buffer.from(response.data));
    return outputPath;
  }

  async uploadXlsxAsGoogleSheet(filePath, fileName) {
    const response = await this.drive.files.create({
      requestBody: {
        name: fileName,
        parents: [this.templateFolderId],
        mimeType: 'application/vnd.google-apps.spreadsheet'
      },
      media: {
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        body: fs.createReadStream(filePath)
      },
      fields: 'id'
    });
    await this.makeFilePublic(response.data.id);
    return response.data.id;
  }

  async downloadFileBuffer(fileId) {
    const response = await this.drive.files.get(
      { fileId, alt: 'media' },
      { responseType: 'arraybuffer' }
    );
    return Buffer.from(response.data);
  }

  /**
   * Hace público un archivo en Google Drive
   * @param {String} fileId - ID del archivo
   */

  async makeFilePublic(fileId) {
    try {
      await this.drive.permissions.create({
        fileId,
        supportsAllDrives: true,
        requestBody: {
          role: 'reader',
          type: 'anyone'
        }
      });
      
      return true;
    } catch (error) {
      console.error('Error al hacer público el archivo:', error);
      throw new Error(`Error al modificar permisos: ${error.message}`);
    }
  }

  /**
   * Versión mejorada de processXLSXWithStyles en driveService.js 
   * para manejar correctamente filas dinámicas
   */
  async processXLSXWithStyles(templateId, data, fileName) {
    try {
      console.log(`Descargando la plantilla: ${templateId}`);
      
      // 1. Primero, verificar el tipo de archivo de la plantilla
      const fileInfo = await this.drive.files.get({
        fileId: templateId,
        fields: 'mimeType,name'
      });
      
      const isGoogleSheet = fileInfo.data.mimeType === 'application/vnd.google-apps.spreadsheet';
      console.log(`Tipo de plantilla: ${fileInfo.data.mimeType} (${isGoogleSheet ? 'Google Sheet' : 'XLSX/Excel'})`);
      
      let fileId;
      
      // 2. Extraer y guardar datos dinámicos para procesamiento posterior
      const dynamicRowsData = data['__FILAS_DINAMICAS__'];
      console.log('Datos dinámicos:', dynamicRowsData ? `${dynamicRowsData.gastos?.length || 0} gastos` : 'Ninguno');
      
      // Extraer campos de gastos individuales antes de eliminar __FILAS_DINAMICAS__
      const gastoFields = {};
      if (dynamicRowsData && dynamicRowsData.gastos) {
        console.log(`Procesando ${dynamicRowsData.gastos.length} gastos dinámicos para marcadores`);
        dynamicRowsData.gastos.forEach((gasto, index) => {
          // Manejar ambos formatos de ID (con coma o con punto)
          let idConComa = gasto.id || `14,${index + 1}`;
          let idConPunto = gasto.id || `14.${index + 1}`;
          
          // Asegurar que tenemos ambas versiones
          if (idConComa.includes('.')) {
            idConComa = idConComa.replace('.', ',');
          }
          
          if (idConPunto.includes(',')) {
            idConPunto = idConPunto.replace(',', '.');
          }
          
          // Versión con coma para Excel
          gastoFields[`gasto_${idConComa}_cantidad`] = gasto.cantidad?.toString() || '0';
          gastoFields[`gasto_${idConComa}_valor_unit`] = gasto.valorUnit_formatted || gasto.valor_unit_formatted || '0';
          gastoFields[`gasto_${idConComa}_valor_total`] = gasto.valorTotal_formatted || gasto.valor_total_formatted || '0';
          gastoFields[`gasto_${idConComa}_descripcion`] = gasto.descripcion || gasto.concepto || '';
          
          // Versión con punto (más estándar)
          gastoFields[`gasto_${idConPunto}_cantidad`] = gasto.cantidad?.toString() || '0';
          gastoFields[`gasto_${idConPunto}_valor_unit`] = gasto.valorUnit_formatted || gasto.valor_unit_formatted || '0';
          gastoFields[`gasto_${idConPunto}_valor_total`] = gasto.valorTotal_formatted || gasto.valor_total_formatted || '0';
          gastoFields[`gasto_${idConPunto}_descripcion`] = gasto.descripcion || gasto.concepto || '';
          
          console.log(`Marcadores creados para gasto ${idConComa}`);
        });
      }
      
      // DIFERENTE FLUJO SEGÚN EL TIPO DE PLANTILLA
      if (isGoogleSheet) {
        // ==== FLUJO PARA PLANTILLA DE GOOGLE SHEET === =
        console.log('Usando flujo para plantilla Google Sheet');
        
        // Duplicar la hoja de Google ya existente
        const copyResponse = await this.drive.files.copy({
          fileId: templateId,
          requestBody: {
            name: fileName,
            parents: [this.templateFolderId]
          }
        });
        
        fileId = copyResponse.data.id;
        await this.makeFilePublic(fileId);
        console.log(`Plantilla Google Sheet duplicada con ID: ${fileId}`);
        
        // Crear una copia de los datos sin dinamicRowsData
        const processData = { ...data };
        delete processData['__FILAS_DINAMICAS__'];
        
        // Incorporar los campos individuales de gastos
        Object.assign(processData, gastoFields);
        
        // Reemplazar marcadores en todas las pestañas del Sheet
        const sheets = google.sheets({ version: 'v4', auth: jwtClient });
        // Obtener títulos de todas las hojas
        const spreadsheetInfo = await sheets.spreadsheets.get({
          spreadsheetId: fileId,
          fields: 'sheets.properties(sheetId,title)'
        });
        const sheetProperties = (spreadsheetInfo.data.sheets || []).map(s => s.properties);
        const sheetTitles = sheetProperties.map(properties => properties.title);
        const sheetIdsByTitle = new Map(
          sheetProperties.map(properties => [properties.title, properties.sheetId])
        );
        const updates = [];
        const centeredMarkRequests = [];
        for (const title of sheetTitles) {
          const sheetData = await sheets.spreadsheets.values.get({
            spreadsheetId: fileId,
            range: `'${title}'!A1:ZZZ2000`
          });
          const values = sheetData.data.values || [];
          for (let r = 0; r < values.length; r++) {
            const row = values[r];
            for (let c = 0; c < row.length; c++) {
              const cell = row[c];
              if (typeof cell === 'string' && cell.includes('{{') && cell.includes('}}')) {
                const matches = cell.match(/\{\{([^}]+)\}\}/g);
                if (matches) {
                  let replacedValue = cell;
                  matches.forEach(match => {
                    const key = match.slice(2, -2).trim();
                    if (processData[key] !== undefined) {
                      replacedValue = replacedValue.replace(match, processData[key]);
                    }
                  });
                  if (replacedValue !== cell) {
                    const colLetter = this.indexToColumn(c);
                    updates.push({
                      range: `'${title}'!${colLetter}${r + 1}`,
                      values: [[replacedValue]]
                    });

                    // Las opciones del formulario se representan con una X.
                    // Este flujo usa Google Sheets directamente, por lo que
                    // debemos aplicar aquí la alineación de la marca.
                    if (String(replacedValue).trim().toLowerCase() === 'x') {
                      centeredMarkRequests.push({
                        repeatCell: {
                          range: {
                            sheetId: sheetIdsByTitle.get(title),
                            startRowIndex: r,
                            endRowIndex: r + 1,
                            startColumnIndex: c,
                            endColumnIndex: c + 1,
                          },
                          cell: {
                            userEnteredFormat: {
                              horizontalAlignment: 'CENTER',
                              verticalAlignment: 'MIDDLE',
                            },
                          },
                          fields: 'userEnteredFormat.horizontalAlignment,userEnteredFormat.verticalAlignment',
                        },
                      });
                    }
                  }
                }
              }
            }
          }
        }
        if (updates.length > 0) {
          await sheets.spreadsheets.values.batchUpdate({
            spreadsheetId: fileId,
            resource: {
              valueInputOption: 'RAW',
              data: updates
            }
          });
          console.log(`✅ Reemplazados ${updates.length} marcadores en todas las pestañas del Google Sheet`);
        }

        if (centeredMarkRequests.length > 0) {
          await sheets.spreadsheets.batchUpdate({
            spreadsheetId: fileId,
            resource: { requests: centeredMarkRequests },
          });
          console.log(`✅ Centradas ${centeredMarkRequests.length} marcas X en el reporte`);
        }
        
      } else {
        // ==== FLUJO PARA PLANTILLA XLSX === =
        console.log('Usando flujo para plantilla XLSX');
        
        // Descargar plantilla XLSX
        const fileResponse = await this.drive.files.get(
          { fileId: templateId, alt: 'media' },
          { responseType: 'stream' }
        );
        
        // Cargar el libro desde el stream
        const workbook = await excelUtils.loadWorkbookFromStream(fileResponse.data);
        console.log('Libro XLSX cargado desde stream correctamente');
        
        // Hacer copia de los datos sin dinamicRowsData
        const processData = { ...data };
        delete processData['__FILAS_DINAMICAS__'];
        
        // Incorporar los campos individuales de gastos
        Object.assign(processData, gastoFields);
        
        // Reemplazar marcadores
        excelUtils.replaceMarkers(workbook, processData, true);
        console.log('Marcadores reemplazados correctamente en XLSX');
        
        // Guardar a archivo temporal
        const tempFilePath = await excelUtils.saveToTempFile(workbook, fileName);
        console.log(`Archivo XLSX guardado temporalmente en ${tempFilePath}`);
        
        // Subir a Google Drive como Google Sheets directamente
        const uploadResponse = await this.drive.files.create({
          requestBody: {
            name: fileName,
            parents: [this.templateFolderId],
            mimeType: 'application/vnd.google-apps.spreadsheet', // Subir directamente como Sheet
          },
          media: {
            mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            body: fs.createReadStream(tempFilePath),
          },
        });
        
        fileId = uploadResponse.data.id;
        await this.makeFilePublic(fileId);
        console.log(`Archivo XLSX convertido a Google Sheet con ID: ${fileId}`);
        
        // Limpiar archivos temporales
        excelUtils.cleanupTempFiles([tempFilePath]);
      }
      
      // INDEPENDIENTEMENTE DEL TIPO DE PLANTILLA INICIAL
      // Si hay filas dinámicas, insertarlas en el Sheet final
      if (dynamicRowsData && dynamicRowsData.gastos && dynamicRowsData.gastos.length > 0) {
        try {
          console.log('Iniciando proceso para insertar filas dinámicas...');
          
          // Importar el generador de filas dinámicas
          const { insertDynamicRows } = require('./dynamicRows/expensesGenerator');
          
          // Asegurarse que dynamicRowsData tiene el formato correcto
          const preparedData = {
            ...dynamicRowsData,
            insertarEn: dynamicRowsData.insertarEn || "A43:AK43",
            insertStartRow: dynamicRowsData.insertStartRow || 44
          };
          
          // Insertar filas dinámicas 
          const result = await insertDynamicRows(fileId, preparedData);
          
          if (result) {
            console.log('✅ Filas dinámicas insertadas correctamente');
          } else {
            console.log('⚠️ No se pudieron insertar las filas dinámicas');
          }
        } catch (error) {
          console.error('Error al procesar filas dinámicas:', error);
          console.error('Stack:', error.stack);
        }
      }
      
      // Devolver URL del documento Google Sheet
      return `https://docs.google.com/spreadsheets/d/${fileId}/edit?usp=sharing`;
    } catch (error) {
      console.error('Error al procesar archivo:', error);
      console.error('Stack:', error.stack);
      throw new Error(`Error al procesar archivo: ${error.message}`);
    }
  }

  // New function to insert dynamic rows into a Google Sheet using the dynamicRows service
  async insertDynamicRowsInSheet(fileId, dynamicRowsData) {
    try {
      if (!dynamicRowsData) {
        console.log('No hay datos de filas dinámicas para insertar');
        return false;
      }
      
      console.log(`Procesando inserción de filas dinámicas en el reporte (fileId: ${fileId})`);
      
      // Validate that we have the required data structure
      if (!dynamicRowsData.gastos || !Array.isArray(dynamicRowsData.gastos)) {
        console.log('Estructura de datos inválida - gastos no es un array');
        return false;
      }
      
      // Log the data we're working with
      console.log(`Inserción de ${dynamicRowsData.gastos.length} filas dinámicas`);
      console.log(`Rango de inserción: ${dynamicRowsData.insertarEn || 'No especificado'}`);
      
      // Import the expensesGenerator if not already available
      const { insertDynamicRows } = require('./dynamicRows/expensesGenerator');
      
      // Call the insertDynamicRows function from the expensesGenerator
      const result = await insertDynamicRows(fileId, dynamicRowsData);
      
      if (result) {
        console.log('✅ Filas dinámicas insertadas correctamente');
      } else {
        console.log('⚠️ No se pudieron insertar las filas dinámicas');
      }
      
      return result;
    } catch (error) {
      console.error('Error al insertar filas dinámicas:', error);
      console.error('Stack:', error.stack);
      return false;
    }
  }

  /**
   * Duplica una plantilla de Google Sheets
   * @param {String} templateId - ID de la plantilla a duplicar
   * @param {String} newName - Nombre del nuevo archivo
   * @returns {Promise<String>} - ID del nuevo archivo
   */
  async duplicateTemplate(templateId, newName) {
    try {
      console.log(`Duplicando plantilla: ${templateId} con nombre: ${newName}`);
      
      // 1. Obtener metadatos del archivo original
      const fileMetadata = await this.drive.files.get({
        fileId: templateId,
        fields: 'name,parents'
      });
      
      // 2. Crear una copia con la API de Drive
      const copyResponse = await this.drive.files.copy({
        fileId: templateId,
        requestBody: {
          name: newName,
          parents: fileMetadata.data.parents // Mantener en la misma carpeta
        }
      });
      
      const newFileId = copyResponse.data.id;
      console.log(`✅ Plantilla duplicada exitosamente. Nuevo ID: ${newFileId}`);
      
      // 3. Hacer público el archivo duplicado
      await this.makeFilePublic(newFileId);
      
      return newFileId;
    } catch (error) {
      console.error('Error al duplicar plantilla:', error);
      throw new Error(`Error al duplicar plantilla: ${error.message}`);
    }
  }

  /**
   * Genera un reporte basado en los datos proporcionados
   * @param {Number} formNumber - Número de formulario (1-4)
   * @param {String} solicitudId - ID de la solicitud
   * @param {Object} data - Datos para el reporte
   * @param {String} mode - Modo de acceso al documento (view, edit)
   * @returns {Promise<String>} - URL del documento generado
   */
  async generateReport(formNumber, solicitudId, data, mode = 'view') {
    try {
      const templateId = this.templateIds[formNumber];

      if (!templateId) {
        throw new Error(`Plantilla no encontrada para formulario ${formNumber}`);
      }

      // --- Extract dynamic data early ---
      const dynamicRowsData = data['__FILAS_DINAMICAS__'];
      // Extract risk data separately for form 3
      const riskDynamicData = {};
      Object.keys(data).forEach(key => {
        if (key.startsWith('__FILAS_DINAMICAS_')) {
          riskDynamicData[key] = data[key];
          // Keep it in data for now, riskReportService expects it
          // delete data[key]; // Don't delete yet
        }
      });
      // Create a copy for static placeholder replacement (excluding all dynamic rows)
      const staticData = { ...data };
      delete staticData['__FILAS_DINAMICAS__']; 
      Object.keys(riskDynamicData).forEach(key => delete staticData[key]);


      // Log inicial 
      if (dynamicRowsData) {
        console.log(`Detectadas ${dynamicRowsData.gastos?.length || 0} filas dinámicas de GASTOS (pre-procesamiento)`);
      }
      if (Object.keys(riskDynamicData).length > 0) {
        console.log(`Detectadas ${Object.keys(riskDynamicData).length} secciones de filas dinámicas de RIESGOS (pre-procesamiento)`);
      }


      const fileName = `Formulario${formNumber}_${solicitudId}`;

      // 1. Duplicar la plantilla
      console.log(`Duplicando plantilla: ${templateId} con nombre: ${fileName}`);
      let originalCopyId = await this.duplicateTemplate(templateId, fileName); // Store the ID of the initial copy
      let finalFileId = originalCopyId; // This might change if we convert XLSX

      // 2. Determinar tipo de documento y usar el método adecuado
      const fileMetadata = await this.drive.files.get({
        fileId: originalCopyId, // Check the type of the duplicated file
        fields: 'mimeType'
      });

      const mimeType = fileMetadata.data.mimeType;
      console.log(`Tipo de archivo duplicado: ${mimeType}`);

      // 3. Procesar los datos estáticos (reemplazar marcadores) según el tipo
      if (mimeType === 'application/vnd.google-apps.document') {
        await this.replaceDocPlaceholders(finalFileId, staticData);
      } else if (mimeType === 'application/vnd.google-apps.spreadsheet') {
        // --- It's a Google Sheet, use the Sheets API ---
        console.log('🔄 Reemplazando marcadores usando API de Google Sheets...');
        await this.replacePlaceholders(finalFileId, staticData); // This uses sheets.spreadsheets.values.batchUpdate
      } else if (mimeType === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet') {
        // --- FIX: Handle XLSX MIME type ---
        console.log('🔄 Archivo detectado como XLSX. Usando excelUtils para marcadores y convirtiendo a Google Sheet...');
        
        // Descargar el archivo XLSX duplicado
        const fileResponse = await this.drive.files.get(
          { fileId: originalCopyId, alt: 'media' },
          { responseType: 'stream' }
        );

        // Cargar en exceljs
        const workbook = await excelUtils.loadWorkbookFromStream(fileResponse.data);
        console.log('Libro XLSX cargado desde stream correctamente');

        // Reemplazar marcadores usando excelUtils
        excelUtils.replaceMarkers(workbook, staticData, true); // Enable debug logging in replaceMarkers
        console.log('Marcadores reemplazados en XLSX usando excelUtils');

        // Guardar a archivo temporal
        const tempFilePath = await excelUtils.saveToTempFile(workbook, `${fileName}.xlsx`);
        console.log(`Archivo XLSX modificado guardado temporalmente en ${tempFilePath}`);

        // Eliminar la copia XLSX original de Drive
        console.log(`🗑️ Eliminando copia XLSX original de Drive (ID: ${originalCopyId})...`);
        await this.deleteFile(originalCopyId); // Use the deleteFile method

        // Subir el archivo modificado a Google Drive, convirtiéndolo a Google Sheets
        console.log(`⬆️ Subiendo archivo modificado y convirtiendo a Google Sheet...`);
        const uploadResponse = await this.drive.files.create({
          requestBody: {
            name: fileName, // Use the desired final name
            parents: [this.templateFolderId], // Ensure it's in the correct folder
            mimeType: 'application/vnd.google-apps.spreadsheet', // Convert to Google Sheet on upload
          },
          media: {
            mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            body: fs.createReadStream(tempFilePath),
          },
          fields: 'id' // Get the ID of the newly created Google Sheet
        });

        finalFileId = uploadResponse.data.id; // Update finalFileId to the new Google Sheet ID
        await this.makeFilePublic(finalFileId);
        console.log(`✅ Archivo XLSX convertido a Google Sheet con nuevo ID: ${finalFileId}`);

        // Limpiar archivos temporales
        excelUtils.cleanupTempFiles([tempFilePath]);
        // --- End FIX ---
      } else {
         // --- Handle other unexpected mime types ---
         console.warn(`Tipo de archivo no soportado directamente para reemplazo de marcadores: ${mimeType}. Intentando como Google Sheet.`);
         // Fallback: Try replacing as if it were a Google Sheet, might fail.
         await this.replacePlaceholders(finalFileId, staticData);
      }


      // --- Add detailed logging for dynamic rows ---
      // (Logging code remains the same)
      console.log('🔄 Verificando datos para filas dinámicas ANTES del IF...');
      console.log('   Tiene dynamicRowsData (gastos)?', !!dynamicRowsData);
      if (dynamicRowsData) {
          console.log('   Tiene .gastos?', dynamicRowsData.hasOwnProperty('gastos'));
          if (dynamicRowsData.hasOwnProperty('gastos')) {
              console.log('   Es array?', Array.isArray(dynamicRowsData.gastos));
              console.log('   Longitud de .gastos:', dynamicRowsData.gastos?.length);
          }
      } else {
          console.log('   dynamicRowsData (gastos) es undefined o falsy.');
      }
      console.log('   Tiene riskDynamicData (riesgos)?', Object.keys(riskDynamicData).length > 0);


      // 4. Procesar filas dinámicas de GASTOS si existen (using the extracted variable)
      //    The existing check here is already robust and correct
      if (dynamicRowsData && dynamicRowsData.gastos && dynamicRowsData.gastos.length > 0) {
        console.log(`✅ CONDICIÓN CUMPLIDA (GASTOS): Procesando ${dynamicRowsData.gastos.length} gastos dinámicos en ${finalFileId}`);

        const dinamicConfig = {
          gastos: dynamicRowsData.gastos,
          insertarEn: dynamicRowsData.insertarEn || "A43:AK43", // Default range
          insertStartRow: dynamicRowsData.insertStartRow || 44 // Default start row
        };

        // --- FIX: Use the dedicated expensesGenerator ---
        // await this.insertarFilasDinamicas(finalFileId, dinamicConfig); // Old method
        await expensesGenerator.insertDynamicRows(finalFileId, dinamicConfig);
        console.log(`✅ Filas dinámicas de GASTOS procesadas.`);
        // --- End FIX ---
      } else {
          // Log why the condition failed (this existing block is good)
          console.log('⚠️ CONDICIÓN NO CUMPLIDA para insertar filas dinámicas de GASTOS.');
          // (Reason logging remains the same)
          if (!dynamicRowsData) {
              console.log('   Razón: dynamicRowsData no existe o es falsy.');
          } else if (!dynamicRowsData.gastos) {
              console.log('   Razón: dynamicRowsData.gastos no existe o es falsy.');
          } else if (!Array.isArray(dynamicRowsData.gastos)) {
              console.log('   Razón: dynamicRowsData.gastos no es un array.');
          } else if (dynamicRowsData.gastos.length === 0) {
              console.log('   Razón: dynamicRowsData.gastos está vacío.');
          }
      }
      
      // 5. Procesar filas dinámicas de RIESGOS si existen (Formulario 3)
      if (formNumber === 3 && Object.keys(riskDynamicData).length > 0) {
        console.log(`✅ CONDICIÓN CUMPLIDA (RIESGOS): Procesando secciones de riesgos dinámicos en ${finalFileId}`);
        // Pass the finalFileId (which should now be a Google Sheet ID)
        // Pass only the risk-related dynamic data extracted earlier
        await riskReportService.generateReportWithRisks(finalFileId, riskDynamicData); 
        console.log(`✅ Filas dinámicas de RIESGOS procesadas.`);
      } else if (formNumber === 3) {
         console.log('⚠️ CONDICIÓN NO CUMPLIDA para insertar filas dinámicas de RIESGOS.');
      }


      // Sanitizar la hoja (eliminar hojas o columnas sobrantes)
      if (formNumber === 1 || formNumber === 2) {
        await this.sanitizeSpreadsheet(finalFileId, formNumber).catch(() => {});
      }

      // 6. Construir y devolver el enlace (using finalFileId)
      // --- FIX: Determine link based on the FINAL file type (should be Google Sheet now) ---
      let reportLink = `https://docs.google.com/spreadsheets/d/${finalFileId}/edit?usp=sharing`; // Assume Sheet by default now
      if (mode === 'view') {
         reportLink = `https://docs.google.com/spreadsheets/d/${finalFileId}/view?usp=sharing`;
      }
      // If the original was a Doc, the mimeType check at the start would have handled it
      // We don't need to re-check the mimeType here as we forced conversion to Sheet for XLSX
      // --- End FIX ---


      console.log(`✅ Reporte generado exitosamente. Link: ${reportLink}`);
      return reportLink;
    } catch (error) {
      console.error('Error al generar reporte:', error);
      // Log specific Google API errors if available
      if (error.response && error.response.data && error.response.data.error) {
          console.error('Google API Error:', JSON.stringify(error.response.data.error, null, 2));
      }
      console.error('Stack:', error.stack);
      throw new Error(`Error al generar reporte: ${error.message}`);
    }
  }

  /**
   * Genera un archivo Excel local y retorna la ruta y el nombre
   * @param {Number} formNumber
   * @param {String} solicitudId
   * @param {Object} data
   * @param {String} mode
   * @returns {Promise<{filePath: string, fileName: string}>}
   */
  async generateLocalExcelReport(formNumber, solicitudId, data, mode = 'view') {
    const templateId = this.templateIds[formNumber];
    if (!templateId) {
      throw new Error(`Plantilla no encontrada para formulario ${formNumber}`);
    }
    // Descargar plantilla XLSX
    const fileName = `Formulario${formNumber}_${solicitudId}.xlsx`;
    // Suponemos que la plantilla está en /templates y se llama plantilla_formX.xlsx
    const path = require('path');
    const excelUtils = require('../utils/excelUtils');
    const fs = require('fs');
    const plantillaPath = path.join(__dirname, '../templates', `plantilla_form${formNumber}.xlsx`);
    // Cargar plantilla
    const workbook = await excelUtils.loadTemplateWorkbook(plantillaPath);
    // Reemplazar marcadores
    excelUtils.replaceMarkers(workbook, data, true);

    // Si es el reporte 2 y hay gastos dinámicos, insertar filas dinámicas
    if (formNumber === 2 && data.gastosDinamicos && Array.isArray(data.gastosDinamicos) && data.gastosDinamicos.length > 0) {
      // Determinar la hoja principal (usualmente la primera)
      const sheet = workbook.worksheets[0];

      const parseConceptIdParts = (idValue) => String(idValue || '')
        .trim()
        .replace(/,/g, '.')
        .split('.')
        .map((segment) => {
          const n = parseInt(segment, 10);
          return Number.isNaN(n) ? 0 : n;
        });

      const sortedGastos = [...data.gastosDinamicos].sort((a, b) => {
        const aParts = parseConceptIdParts(a.id || a.id_conceptos || a.id_concepto);
        const bParts = parseConceptIdParts(b.id || b.id_conceptos || b.id_concepto);
        const maxLen = Math.max(aParts.length, bParts.length);
        for (let i = 0; i < maxLen; i++) {
          const av = aParts[i] || 0;
          const bv = bParts[i] || 0;
          if (av !== bv) return av - bv;
        }
        return 0;
      });

      // Convertir los objetos de gastos a una fila ancha (A:AK) respetando columnas reales del template:
      // E=id, F=descripcion, W=cantidad, Z=valor_unit, AC=valor_total
      const gastosRows = sortedGastos.map(gasto => {
        const row = new Array(37).fill('');
        row[4] = String(gasto.id || gasto.id_conceptos || gasto.id_concepto || ''); // E
        row[5] = String(gasto.descripcion || gasto.concepto || ''); // F
        row[22] = Number.isNaN(parseFloat(gasto.cantidad)) ? 0 : parseFloat(gasto.cantidad); // W
        row[25] = Number.isNaN(parseFloat(gasto.valorUnit ?? gasto.valor_unit)) ? 0 : parseFloat(gasto.valorUnit ?? gasto.valor_unit); // Z

        const totalRaw = parseFloat(gasto.valorTotal ?? gasto.valor_total);
        const computedTotal = (Number.isNaN(parseFloat(gasto.cantidad)) ? 0 : parseFloat(gasto.cantidad)) *
          (Number.isNaN(parseFloat(gasto.valorUnit ?? gasto.valor_unit)) ? 0 : parseFloat(gasto.valorUnit ?? gasto.valor_unit));
        row[28] = Number.isNaN(totalRaw) ? computedTotal : totalRaw; // AC

        return row;
      });

      // Insertar después de la fila 43 (concepto padre 14), antes de SUB TOTAL
      excelUtils.insertDynamicRows(workbook, sheet.name, 43, gastosRows);
    }

    // Si es el reporte 3 y hay riesgos dinámicos, insertar filas dinámicas
    if (formNumber === 3) {
      console.log('🔄 Procesando filas dinámicas de riesgos para descarga local...');
      
      // Determinar la hoja principal (usualmente la primera)
      const sheet = workbook.worksheets[0];
      
      // Definir las posiciones de inserción para cada categoría (filas de ejemplo)
      const posicionesInsercion = {
        diseno: 17,     // Después de fila 17 (ejemplo en fila 17, insertar en 18)
        locacion: 23,   // Después de fila 23 (ejemplo en fila 23, insertar en 24)
        desarrollo: 34, // CORREGIDO: Después de fila 34 (ejemplo en fila 34, insertar en 35)
        cierre: 37,     // Después de fila 37 (ejemplo en fila 37, insertar en 38)
        otros: 37       // Por defecto después de fila 37, se ajusta si hay cierre
      };

      // Procesar categorías en orden específico (CRÍTICO: cierre DEBE procesarse antes que otros)
      const ordenCategorias = ['diseno', 'locacion', 'desarrollo', 'cierre', 'otros'];
      let filasInsertadasPorCategoria = {}; // Rastrear filas insertadas por categoría
      
      console.log('🔄 Orden de procesamiento de categorías:', ordenCategorias.join(' → '));

      for (const categoria of ordenCategorias) {
        const campoRiesgos = `__FILAS_DINAMICAS_${categoria.toUpperCase()}__`;
        
        if (data[campoRiesgos] && data[campoRiesgos].riesgos && Array.isArray(data[campoRiesgos].riesgos) && data[campoRiesgos].riesgos.length > 0) {
          const riesgosCategoria = data[campoRiesgos].riesgos;
          console.log(`📋 Procesando ${riesgosCategoria.length} riesgos de categoría ${categoria}`);

          // Calcular posición base
          let posicionEjemplo = posicionesInsercion[categoria];
          
          // Ajustar posición considerando filas insertadas en categorías anteriores
          let ajusteAcumulado = 0;
          for (const cat of ordenCategorias) {
            if (cat === categoria) break; // Solo contar categorías anteriores
            if (filasInsertadasPorCategoria[cat]) {
              // Solo ajustar si la posición de esta categoría es mayor que la categoría anterior
              if (posicionesInsercion[categoria] > posicionesInsercion[cat]) {
                ajusteAcumulado += filasInsertadasPorCategoria[cat];
              }
            }
          }
          
          // Ajuste especial para "otros" - debe ir inmediatamente después de cierre si existe
          if (categoria === 'otros') {
            if (filasInsertadasPorCategoria.cierre && filasInsertadasPorCategoria.cierre > 0) {
              // Posicionarse inmediatamente después de la última fila insertada de cierre
              // La fila de ejemplo será la última fila insertada de cierre
              const posicionAnterior = posicionEjemplo;
              posicionEjemplo = posicionesInsercion.cierre + ajusteAcumulado + filasInsertadasPorCategoria.cierre - 1;
              ajusteAcumulado = 0; // Reset porque ya calculamos la posición exacta
              console.log(`✅ PRIORIDAD APLICADA: "otros" reposicionado de fila ${posicionAnterior} a fila ${posicionEjemplo} (después de ${filasInsertadasPorCategoria.cierre} filas de cierre)`);
            } else {
              console.log(`ℹ️ No hay filas de cierre, "otros" mantendrá posición base ${posicionEjemplo}`);
            }
          }

          // Aplicar ajuste acumulado
          posicionEjemplo += ajusteAcumulado;

          // Convertir riesgos a arrays de celdas
          const riesgosRows = riesgosCategoria.map(riesgo => {
            const row = [];
            row[0] = `OTROS RIESGOS - ${categoria.toUpperCase()}`; // A: "OTROS RIESGOS - CATEGORÍA"
            row[1] = riesgo.nombre_riesgo || riesgo.descripcion || ''; // B: nombre_riesgo
            row[2] = riesgo.aplica || 'No'; // C: aplica
            row[3] = riesgo.mitigacion || riesgo.estrategia || ''; // D: mitigación
            // Completar columnas vacías hasta la longitud necesaria
            while (row.length < 20) row.push('');
            return row;
          });

          // Insertar las filas dinámicas con formato especial para riesgos
          console.log(`🔄 Insertando ${riesgosRows.length} filas de riesgos ${categoria} en fila de ejemplo ${posicionEjemplo}`);
          excelUtils.insertDynamicRows(workbook, sheet.name, posicionEjemplo, riesgosRows, 'riesgos');
          
          // Registrar filas insertadas para esta categoría
          filasInsertadasPorCategoria[categoria] = riesgosRows.length;
          console.log(`✅ Insertadas ${riesgosRows.length} filas de riesgos ${categoria}. Posición final: ${posicionEjemplo + riesgosRows.length}`);
        } else {
          console.log(`ℹ️ No hay riesgos para la categoría ${categoria}`);
          filasInsertadasPorCategoria[categoria] = 0; // Registrar que no se insertaron filas
        }
      }

      const totalFilasInsertadas = Object.values(filasInsertadasPorCategoria).reduce((sum, count) => sum + count, 0);
      console.log(`✅ Filas dinámicas de riesgos procesadas: ${totalFilasInsertadas} filas insertadas total`);
      console.log(`📋 Resumen de procesamiento por categoría:`, filasInsertadasPorCategoria);
      
      // Verificar que cierre se procesó antes que otros (si ambos existen)
      if (filasInsertadasPorCategoria.cierre > 0 && filasInsertadasPorCategoria.otros > 0) {
        console.log(`✅ PRIORIDAD CONFIRMADA: Se procesaron ${filasInsertadasPorCategoria.cierre} filas de "cierre" antes que ${filasInsertadasPorCategoria.otros} filas de "otros"`);
      }
    }
    // Guardar archivo temporal
    const tempFilePath = await excelUtils.saveToTempFile(workbook, `Formulario${formNumber}_${solicitudId}`);
    await excelUtils.preserveTemplateVml(plantillaPath, tempFilePath);
    return { filePath: tempFilePath, fileName };
  }

  /**
   * Inserta filas dinámicas para gastos en una hoja de Google Sheets
   * @param {String} fileId - ID del archivo de Google Sheets
   * @param {Object} dinamicConfig - Configuración para filas dinámicas
   * @returns {Promise<Boolean>} - Éxito de la operación
   */
  async insertarFilasDinamicas(fileId, dinamicConfig) {
    try {
      // Extraer la información de los gastos
      const gastos = dinamicConfig.gastos || [];
      const insertarEn = dinamicConfig.insertarEn || "A43:AK43";
      const insertStartRow = dinamicConfig.insertStartRow || 44;
      
      if (!gastos || gastos.length === 0) {
        console.log('No hay gastos dinámicos para insertar');
        return true;
      }
      
      console.log(`Insertando ${gastos.length} filas dinámicas en ${insertarEn} a partir de la fila ${insertStartRow}`);
      
      // Inicializar Google Sheets API - usar el mismo auth que usa el resto del servicio
      const sheets = google.sheets({ version: 'v4', auth: jwtClient });
      
      // 1. Obtener información de la hoja
      const spreadsheet = await sheets.spreadsheets.get({
        spreadsheetId: fileId,
        fields: 'sheets.properties'
      });
      
      if (!spreadsheet.data.sheets || spreadsheet.data.sheets.length === 0) {
        throw new Error('No se encontraron hojas en el archivo');
      }
      
      // Usar la primera hoja
      const sheetId = spreadsheet.data.sheets[0].properties.sheetId;
      
      // 2. Insertar filas vacías
      await sheets.spreadsheets.batchUpdate({
        spreadsheetId: fileId,
        resource: {
          requests: [{
            insertDimension: {
              range: {
                sheetId: sheetId,
                dimension: 'ROWS',
                startIndex: insertStartRow - 1, // Convertir a índice base 0
                endIndex: insertStartRow - 1 + gastos.length
              },
              inheritFromBefore: true
            }
          }]
        }
      });
      
      console.log(`✅ ${gastos.length} filas vacías insertadas`);
      
      // 3. Insertar datos en las celdas
      const valueRequests = [];
      
      gastos.forEach((gasto, index) => {
        const rowIndex = insertStartRow + index;
        
        // Preparar valores para cada columna según la especificación
        const idValue = gasto.id || gasto.id_conceptos || '';
        const descripcionValue = gasto.descripcion || gasto.concepto || '';
        const cantidadValue = gasto.cantidad?.toString() || '0';
        const valorUnitValue = gasto.valorUnit_formatted || gasto.valor_unit_formatted || '';
        const valorTotalValue = gasto.valorTotal_formatted || gasto.valor_total_formatted || '';
        
        // Log the values being pushed for a specific row (e.g., the first one)
        if (index === 0) {
            console.log(`   Valores para fila ${rowIndex}: ID=${idValue}, Desc=${descripcionValue}, Cant=${cantidadValue}, Unit=${valorUnitValue}, Total=${valorTotalValue}`);
        }

        // Añadir actualizaciones para las celdas específicas según la estructura de la plantilla
        valueRequests.push(
          // ID en columna E (Concepto ID)
          { range: `E${rowIndex}`, values: [[idValue]] },
          // Descripción en columna F (abarca hasta V)
          { range: `F${rowIndex}`, values: [[descripcionValue]] },
          // Cantidad en columna X (abarca hasta Y)
          { range: `X${rowIndex}`, values: [[cantidadValue]] },
          // Valor unitario en columna Z (abarca hasta AB) - Use USER_ENTERED
          { range: `Z${rowIndex}`, values: [[valorUnitValue]] },
          // Valor total en columna AC (abarca hasta AK) - Use USER_ENTERED
          { range: `AC${rowIndex}`, values: [[valorTotalValue]] }
        );
      });

      if (valueRequests.length > 0) {
        console.log(`   Enviando ${valueRequests.length} actualizaciones de valores...`);
        await sheets.spreadsheets.values.batchUpdate({
          spreadsheetId: fileId,
          resource: {
            valueInputOption: 'USER_ENTERED', // Important for currency/numbers
            data: valueRequests
          }
        });
      }

      console.log(`✅ Datos insertados en ${gastos.length} filas dinámicas`);
      return true;
    } catch (error) {
      console.error('❌ Error CRÍTICO al insertar filas dinámicas:', error); // Make error more prominent
      console.error('   Detalles del error:', error.message);
      if (error.response && error.response.data) { // Log Google API specific errors
          console.error('   Error de Google API:', JSON.stringify(error.response.data, null, 2));
      }
      console.error('   Stack:', error.stack); // Log stack trace
      // Consider re-throwing during development/debugging:
      // throw new Error(`Fallo al insertar filas dinámicas: ${error.message}`);
      return false; // Keep returning false for production flow if needed
    }
  }

  /**
   * Convierte una letra de columna a índice (A=0, B=1, etc.)
   * @param {String} col - Letra de columna (A, B, AA, etc.)
   * @returns {Number} - Índice de la columna (0-based)
   */
  columnToIndex(col) {
    let result = 0;
    for (let i = 0; i < col.length; i++) {
      result = result * 26 + (col.charCodeAt(i) - 64);
    }
    return result - 1; // Convertir a índice base 0
  }

  /**
   * Convierte un índice de columna a letra (0=A, 1=B, etc.)
   * @param {Number} index - Índice de columna (0-based)
   * @returns {String} - Letra de columna
   */
  indexToColumn(index) {
    let temp, letter = '';
    while (index >= 0) {
      temp = index % 26;
      letter = String.fromCharCode(temp + 65) + letter;
      index = Math.floor(index / 26) - 1;
    }
    return letter;
  }

  /**
   * Reemplaza marcadores de posición en las celdas de una hoja de Google Sheets
   * @param {String} fileId - ID del archivo de Google Sheets
   * @param {Object} data - Datos para reemplazar marcadores
   * @returns {Promise<Boolean>} - Éxito de la operación
   */
  async replacePlaceholders(fileId, data) {
    try {
      console.log('Reemplazando marcadores en hoja de cálculo...');
      
      // Eliminar campos especiales que no deben procesarse como marcadores
      const processData = { ...data };
      delete processData['__FILAS_DINAMICAS__'];
      
      // Inicializar la API de Sheets
      const sheets = google.sheets({ version: 'v4', auth: jwtClient });
      
      // 1. Obtener metadatos de las hojas para iterar sobre todas las pestañas
      const spreadsheetInfo = await sheets.spreadsheets.get({
        spreadsheetId: fileId,
        fields: 'sheets.properties.title'
      });
      const sheetTitles = (spreadsheetInfo.data.sheets || []).map(s => s.properties.title);
      if (!sheetTitles.length) {
        console.warn('No se encontraron pestañas en el archivo');
        return false;
      }
      
      // 2. Buscar y reemplazar marcadores en todas las pestañas
      const updates = [];
      for (const title of sheetTitles) {
        let response;
        try {
          // Usar comillas simples por si el título contiene espacios
          response = await sheets.spreadsheets.values.get({
            spreadsheetId: fileId,
            range: `'${title}'!A1:ZZZ2000`
          });
        } catch (getError) {
          console.error(`Error al obtener valores de la hoja '${title}':`, getError);
          continue;
        }
        const rows = (response.data && response.data.values) ? response.data.values : [];
        for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
          const row = rows[rowIndex];
          for (let colIndex = 0; colIndex < row.length; colIndex++) {
            const cell = row[colIndex];
            if (typeof cell === 'string' && cell.includes('{{') && cell.includes('}}')) {
              const matches = cell.match(/\{\{([^}]+)\}\}/g);
              if (matches) {
                let newValue = cell;
                matches.forEach(match => {
                  const fieldName = match.substring(2, match.length - 2).trim();
                  const replacement = processData[fieldName] !== undefined ? processData[fieldName] : '';
                  newValue = newValue.replace(match, replacement);
                });
                if (newValue !== cell) {
                  const colLetter = this.indexToColumn(colIndex);
                  updates.push({
                    range: `'${title}'!${colLetter}${rowIndex + 1}`,
                    values: [[newValue]]
                  });
                }
              }
            }
          }
        }
      }
      
      // 3. Aplicar las actualizaciones en lote
      if (updates.length > 0) {
        try {
          await sheets.spreadsheets.values.batchUpdate({
            spreadsheetId: fileId,
            resource: {
              valueInputOption: 'USER_ENTERED',
              data: updates
            }
          });
          console.log(`✅ Reemplazados ${updates.length} marcadores en ${sheetTitles.length} hoja(s)`);
        } catch (updateError) {
          console.error('Error al actualizar celdas:', updateError);
          return false;
        }
      } else {
        console.log('No se encontraron marcadores para reemplazar en ninguna pestaña');
      }
      
      return true;
    } catch (error) {
      console.error('Error general en replacePlaceholders:', error);
      return false; // Devolver false en lugar de lanzar la excepción
    }
  }

  /**
   * Elimina un archivo de Google Drive
   * @param {String} fileId - ID del archivo a eliminar
   */

  async deleteFile(fileId) {
    try {
      await this.drive.files.delete({ fileId });
      return true;
    } catch (error) {
      console.error('Error al eliminar archivo:', error);
      throw new Error(`Error al eliminar archivo: ${error.message}`);
    }
  }

  /**
   * Reemplaza marcadores de posición en el documento con datos reales
   * @param {String} fileId - ID del archivo a modificar
   * @param {Object} data - Datos para reemplazar los marcadores
   */
  async replaceDocPlaceholders(fileId, data) {
    try {
      console.log('Reemplazando marcadores en documento...');
      
      // Primero procesamos los datos especiales para manipulación de tablas
      if (data['__FILAS_DINAMICAS__']) {
        await this.insertDynamicRowsInSheet(fileId, data['__FILAS_DINAMICAS__']);
        // Eliminar este campo especial para no intentar reemplazarlo como marcador normal
        delete data['__FILAS_DINAMICAS__'];
      }
      
      // Extraer el texto del documento
      const response = await this.docs.documents.get({
        documentId: fileId
      });
      
      const document = response.data;
      const requests = [];
      
      // Buscar todos los marcadores de posición
      for (const key in data) {
        const value = data[key];
        if (value !== undefined && value !== null) {
          // Solo procesar si es un valor de cadena (no objetos ni arrays)
          if (typeof value === 'string' || typeof value === 'number') {
            requests.push({
              replaceAllText: {
                containsText: {
                  text: `{{${key}}}`,
                  matchCase: true
                },
                replaceText: String(value)
              }
            });
          }
        }
      }
      
      if (requests.length > 0) {
        await this.docs.documents.batchUpdate({
          documentId: fileId,
          resource: {
            requests: requests
          }
        });
        console.log(`Reemplazados ${requests.length} marcadores en el documento`);
      }
      
      return true;
    } catch (error) {
      console.error('Error al reemplazar marcadores en documento:', error);
      throw error;
    }
  }

  /**
   * Inserta filas dinámicas en el documento
   * @param {String} fileId - ID del documento
   * @param {Object} dynamicRowsData - Datos de filas dinámicas
   */
  async insertDynamicRowsInDoc(fileId, dynamicRowsData) {
    try {
      if (!dynamicRowsData || !dynamicRowsData.gastos || dynamicRowsData.gastos.length === 0) {
        console.log('No hay datos de filas dinámicas para insertar');
        return false;
      }

      console.log(`Insertando ${dynamicRowsData.gastos.length} filas dinámicas en el documento (fileId: ${fileId})`);

      // 1. Obtener el documento y encontrar la tabla objetivo
      const docResponse = await this.docs.documents.get({
        documentId: fileId
      });

      const document = docResponse.data;
      const tablas = this.encontrarTablas(document);

      if (tablas.length === 0) {
        console.error('No se encontraron tablas en el documento');
        return;
      }

      // Encontrar la tabla correcta (normalmente será la que tenga una celda con "Concepto")
      let tablaObjetivo = null;
      let indiceTabla = -1;

      for (let i = 0; i < tablas.length; i++) {
        const tabla = tablas[i];
        // Buscar una celda que contenga "Concepto" o similar
        const tieneCabecera = this.buscarTextoEnTabla(document, tabla, ["concepto", "descripción", "descripcion"]);

        if (tieneCabecera) {
          tablaObjetivo = tabla;
          indiceTabla = i;
          break;
        }
      }

      if (!tablaObjetivo) {
        console.error('No se encontró la tabla de gastos en el documento');
        return;
      }

      console.log(`Encontrada tabla objetivo (#${indiceTabla})`);

      // 2. Preparar las solicitudes para insertar filas
      const requests = [];

      // Determinar la posición de inserción (la última fila después de los gastos existentes)
      const filaInsercion = Math.max(1, tablaObjetivo.rows - 1); // -1 para no contar el encabezado

      // Insertar una fila para cada gasto
      dynamicRowsData.gastos.forEach((gasto, index) => {
        requests.push({
          insertTableRow: {
            tableStartLocation: {
              tableId: tablaObjetivo.tableId
            },
            insertBelow: true,
            rowIndex: filaInsercion + index
          }
        });

        // Llenar las celdas con los datos del gasto
        const celdas = [
          { texto: gasto.concepto || "Concepto sin nombre" },
          { texto: gasto.cantidad.toString() },
          { texto: gasto.valorUnit_formatted },
          { texto: gasto.valorTotal_formatted }
        ];

        celdas.forEach((celda, celdaIndex) => {
          requests.push({
            insertText: {
              location: {
                tableId: tablaObjetivo.tableId,
                rowIndex: filaInsercion + index + 1, // +1 porque ya insertamos la fila
                columnIndex: celdaIndex
              },
              text: celda.texto
            }
          });
        });
      });

      // 3. Ejecutar las solicitudes
      if (requests.length > 0) {
        await this.docs.documents.batchUpdate({
          documentId: fileId,
          resource: {
            requests: requests
          }
        });

        console.log(`Insertadas ${dynamicRowsData.gastos.length} filas dinámicas en el documento`);
      }

      return true;
    } catch (error) {
      console.error('Error al insertar filas dinámicas en el documento:', error);
      throw error;
    }
  }

  /**
   * Inserta datos de gastos en las celdas dinámicas del documento
   * @param {String} fileId - ID del documento
   * @param {Array} gastos - Array de datos de gastos
   * @param {String} insertLocation - Coordenadas donde insertar los datos (ej: 'E44:AK44')
   * @returns {Promise<Boolean>} - Resultado de la operación
   */
  async insertarGastosDinamicos(fileId, gastos, insertLocation = 'E44:AK44') {
    try {
      if (!gastos || gastos.length === 0) {
        console.log('No hay gastos para insertar');
        return false;
      }
      
      console.log(`Intentando insertar ${gastos.length} gastos en ${insertLocation}`);
      
      // Extraer referencia de tabla
      const matchTable = /([A-Z]+)(\d+):([A-Z]+)(\d+)/.exec(insertLocation);
      if (!matchTable) {
        console.error('Formato de coordenadas inválido');
        return false;
      }
      
      const [, colInicioStr, filaInicio, colFinStr, filaFin] = matchTable;
      
      // Convertir coordenadas de Excel a índices
      const colInicio = this.columnToIndex(colInicioStr);
      const colFin = this.columnToIndex(colFinStr);
      
      // Usar Sheets API para insertar los datos
      const sheets = google.sheets({version: 'v4', auth: this.auth});
      
      // Preparar los datos en el formato esperado por Sheets API
      const values = gastos.map(gasto => {
        // Crear un array con celdas vacías para todas las columnas
        const row = Array(colFin - colInicio + 1).fill('');
        
        // Llenar las celdas relevantes
        row[0] = gasto.descripcion || 'Concepto';  // Columna E (índice 0)
        row[1] = gasto.cantidad.toString();        // Columna F (índice 1)
        row[2] = gasto.valorUnit_formatted;        // Columna G (índice 2)
        row[3] = gasto.valorTotal_formatted;       // Columna H (índice 3)
        
        return row;
      });
      
      // Insertar las filas en la tabla
      await sheets.spreadsheets.values.update({
        spreadsheetId: fileId,
        range: insertLocation,
        valueInputOption: 'USER_ENTERED',
        resource: {
          values
        }
      });
      
      console.log(`✅ Insertados ${gastos.length} gastos dinámicos en ${insertLocation}`);
      return true;
    } catch (error) {
      console.error('Error al insertar gastos dinámicos:', error);
      return false;
    }
  }

  /**
   * Convierte una letra de columna de Excel a índice (A=0, B=1, etc.)
   * @param {String} col - Letra de columna (A, B, AA, etc.)
   * @returns {Number} - Índice de la columna
   */
  columnToIndex(col) {
    let result = 0;
    for (let i = 0; i < col.length; i++) {
      result = result * 26 + (col.charCodeAt(i) - 64);
    }
    return result - 1; // 0-based index
  }

  /**
   * Encuentra todas las tablas en un documento
   * @param {Object} document - Documento de Google Docs
   * @returns {Array} Array de datos de tablas
   */
  encontrarTablas(document) {
    const tablas = [];
    
    // Recorrer todos los elementos del documento
    if (document.body && document.body.content) {
      document.body.content.forEach(elemento => {
        if (elemento.table) {
          tablas.push({
            tableId: elemento.table.tableId,
            rows: elemento.table.rows,
            columns: elemento.table.columns
          });
        }
      });
    }
    
    return tablas;
  }

  /**
   * Busca texto en una tabla
   * @param {Object} document - Documento de Google Docs
   * @param {Object} tabla - Datos de la tabla
   * @param {Array} textosBuscar - Textos a buscar
   * @returns {Boolean} Verdadero si se encontró alguno de los textos
   */
  buscarTextoEnTabla(document, tabla, textosBuscar) {
    // Función simplificada para buscar texto en tabla
    // En una implementación real, recorrerías las celdas de la tabla
    return true; // Para este ejemplo, siempre devolvemos true
  }
}

module.exports = new DriveService();
