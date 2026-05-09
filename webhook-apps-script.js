/**
 * LUMINA E-COMMERCE - WEBHOOK BACKEND (PRO)
 * Version: 2.1.0
 * Architecture: Apps Script Web App
 */

// --- CONFIGURATION ---
const CONFIG = {
  SHEET_ID: "1FSAgkVMWB5bYspspTO6Gx81Xn_N_o7tadUpZR35hWk8", // ID Forcé pour éviter les erreurs
  EMAIL_DESTINATAIRE: "ilyashajji770@gmail.com",
  SHEET_NAME_COMMANDES: "Commandes",
  SHEET_NAME_LOGS: "System_Logs",
  LOCK_TIMEOUT_MS: 15000, 
  ANTI_DUPLICATE_WINDOW_MIN: 5 
};

/**
 * Point d'entrée principal (POST)
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("Aucune donnée reçue");
    }
    
    const data = JSON.parse(e.postData.contents);
    
    // 1. Validation & Nettoyage Intelligent
    validateAndCleanData(data);
    
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = getOrCreateSheet(ss, CONFIG.SHEET_NAME_COMMANDES, [
      "ID", "Date", "Nom", "Email", "Téléphone", "Ville", "Adresse", "Produit", "Quantité", "Statut", "Source"
    ]);

    // 2. Anti-Doublon
    if (isDuplicate(sheet, data.telephone)) {
      return createJsonResponse("warning", "Commande déjà enregistrée (doublon)");
    }

    // 3. Enregistrement
    const rowId = Utilities.getUuid();
    const timestamp = new Date();
    
    sheet.appendRow([
      rowId,
      timestamp,
      data.nom,
      data.email || "N/A",
      data.telephone,
      data.ville,
      data.adresse || "N/A",
      data.produit,
      data.quantite,
      "NOUVEAU",
      "Landing Page"
    ]);

    // 4. Email
    sendOrderNotification(data, timestamp);

    return createJsonResponse("success", "Commande validée");

  } catch (error) {
    logError(error, e ? e.postData.contents : "N/A");
    return createJsonResponse("error", error.toString());
    
  } finally {
    lock.releaseLock();
  }
}

/**
 * Nettoyage et Validation
 */
function validateAndCleanData(data) {
  const required = ['nom', 'telephone', 'ville', 'produit'];
  for (const field of required) {
    if (!data[field] || data[field].toString().trim() === "") {
      throw new Error(`Le champ '${field}' est obligatoire.`);
    }
  }
  
  // NETTOYAGE DU TÉLÉPHONE
  let cleanPhone = data.telephone.toString().replace(/\D/g, '');
  if (cleanPhone.startsWith('212')) cleanPhone = '0' + cleanPhone.substring(3);
  if (cleanPhone.startsWith('00212')) cleanPhone = '0' + cleanPhone.substring(5);
  
  const phoneRegex = /^(05|06|07)\d{8}$/;
  if (!phoneRegex.test(cleanPhone)) {
    throw new Error("Format de téléphone invalide: " + data.telephone);
  }
  data.telephone = cleanPhone; // On garde le format 06...
}

function isDuplicate(sheet, phone) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  const startRow = Math.max(2, lastRow - 10);
  const data = sheet.getRange(startRow, 1, (lastRow - startRow + 1), 10).getValues();
  const now = new Date().getTime();
  for (let i = data.length - 1; i >= 0; i--) {
    if (data[i][4] == phone && (now - new Date(data[i][1]).getTime()) < (CONFIG.ANTI_DUPLICATE_WINDOW_MIN * 60000)) return true;
  }
  return false;
}

/**
 * Envoi de l'email de notification avec un design HTML Premium
 */
function sendOrderNotification(data, date) {
  const subject = `💰 COMMANDE COD - ${data.nom.toUpperCase()} (${data.ville})`;
  const whatsappUrl = `https://wa.me/212${data.telephone.substring(1)}`;
  
  const htmlBody = `
    <div style="font-family: 'DM Sans', Arial, sans-serif; max-width: 600px; margin: 0 auto; border: 1px solid #e8d5b0; border-radius: 8px; overflow: hidden; background-color: #fbf8f3;">
      <div style="background-color: #1a1614; padding: 30px; text-align: center;">
        <h1 style="color: #c9a96e; margin: 0; font-family: 'Cormorant Garamond', serif; font-size: 28px; text-transform: uppercase; letter-spacing: 3px;">LUMINA BEAUTY</h1>
        <p style="color: #fbf8f3; margin: 10px 0 0; font-size: 14px; opacity: 0.8;">Nouvelle Commande Reçue</p>
      </div>
      
      <div style="padding: 40px;">
        <div style="margin-bottom: 30px; border-bottom: 1px solid #e8d5b0; padding-bottom: 20px;">
          <h2 style="color: #1a1614; font-size: 18px; margin-bottom: 15px;">Détails de la Commande</h2>
          <table style="width: 100%; font-size: 14px; color: #3d3530;">
            <tr>
              <td style="padding: 8px 0; font-weight: 600; width: 120px;">Produit :</td>
              <td style="padding: 8px 0;">${data.produit}</td>
            </tr>
            <tr>
              <td style="padding: 8px 0; font-weight: 600;">Quantité :</td>
              <td style="padding: 8px 0;">${data.quantite}</td>
            </tr>
            <tr>
              <td style="padding: 8px 0; font-weight: 600;">Date :</td>
              <td style="padding: 8px 0;">${date.toLocaleString()}</td>
            </tr>
          </table>
        </div>
        
        <div style="margin-bottom: 30px;">
          <h2 style="color: #1a1614; font-size: 18px; margin-bottom: 15px;">Informations Client</h2>
          <div style="background-color: #ffffff; padding: 20px; border-radius: 6px; border: 1px solid #f5e6df;">
            <p style="margin: 0 0 10px; font-size: 15px;"><strong>Nom :</strong> ${data.nom}</p>
            <p style="margin: 0 0 10px; font-size: 15px;"><strong>Ville :</strong> ${data.ville}</p>
            <p style="margin: 0 0 10px; font-size: 15px;"><strong>Téléphone :</strong> ${data.telephone}</p>
            <p style="margin: 0; font-size: 15px;"><strong>Adresse :</strong> ${data.adresse || 'Non fournie'}</p>
          </div>
        </div>
        
        <div style="text-align: center; margin-top: 40px;">
          <a href="${whatsappUrl}" style="background-color: #25d366; color: white; padding: 16px 32px; text-decoration: none; border-radius: 50px; font-weight: bold; font-size: 16px; display: inline-block; box-shadow: 0 4px 12px rgba(37, 211, 102, 0.3);">
            📱 Confirmer sur WhatsApp
          </a>
          <p style="color: #7a6e65; font-size: 12px; margin-top: 20px;">Cliquez pour lancer la conversation avec le client.</p>
        </div>
      </div>
      
      <div style="background-color: #f5e6df; padding: 20px; text-align: center; font-size: 12px; color: #7a6e65;">
        © 2026 LUMINA BEAUTY • Système de Commande Automatique
      </div>
    </div>
  `;
  
  MailApp.sendEmail({
    to: CONFIG.EMAIL_DESTINATAIRE,
    subject: subject,
    htmlBody: htmlBody
  });
}

function logError(error, rawData) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const logSheet = getOrCreateSheet(ss, CONFIG.SHEET_NAME_LOGS, ["Date", "Erreur", "Payload"]);
    logSheet.appendRow([new Date(), error.toString(), rawData]);
  } catch(e) {}
}

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
  }
  return sheet;
}

function createJsonResponse(status, message) {
  return ContentService.createTextOutput(JSON.stringify({ status: status, message: message }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput("API v2.1 OK").setMimeType(ContentService.MimeType.TEXT);
}
