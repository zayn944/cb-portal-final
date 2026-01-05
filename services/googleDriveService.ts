
import { RawRow, DriveConfig } from '../types';

/**
 * Service to handle Google Drive and Folder Polling integrations.
 */

export const getDriveFileUrl = (input: string): string => {
  if (!input) return '';
  const trimmed = input.trim();
  
  // Basic URL formatting
  let url = trimmed;
  if (!trimmed.includes('/pub?output=xlsx') && !trimmed.includes('export?format=xlsx') && !trimmed.includes('/exec')) {
    const idMatch = trimmed.match(/\/d\/([a-zA-Z0-9-_]+)/);
    if (idMatch) {
      url = `https://docs.google.com/spreadsheets/d/${idMatch[1]}/export?format=xlsx`;
    } else if (/^[a-zA-Z0-9-_]+$/.test(trimmed)) {
      url = `https://docs.google.com/spreadsheets/d/${trimmed}/export?format=xlsx`;
    }
  }

  // ADD CACHE BUSTER - CRITICAL for Live Watching
  // Only add if it doesn't break the URL
  const separator = url.includes('?') ? '&' : '?';
  return `${url}${separator}_cb=${Date.now()}`;
};

export const fetchDriveFile = async (input: string, fileName: string = 'cloud_sync.xlsx'): Promise<{file: File, timestamp: number} | null> => {
  if (!input || input.length < 5) return null;
  
  const url = getDriveFileUrl(input);
  const isBridge = url.includes('/exec');

  try {
    // Standard fetch with no-cache and redirected follow
    const response = await fetch(url, {
      method: 'GET',
      mode: 'cors',
      credentials: 'omit',
      redirect: 'follow',
      cache: 'no-store'
    });
    
    if (!response.ok) {
      const errorMsg = isBridge 
        ? `Bridge script returned status ${response.status}. Check your Google Apps Script deployment.`
        : `Drive link returned status ${response.status}. Ensure the file is 'Published to Web' as XLSX.`;
      throw new Error(errorMsg);
    }

    if (isBridge) {
      const contentType = response.headers.get('content-type');
      // If we get HTML instead of JSON, the user likely copied the Editor URL
      if (contentType && contentType.includes('text/html')) {
        throw new Error("Received HTML. You must copy the 'Web App URL' from the Deployment window, not the address bar in the script editor.");
      }

      const result = await response.json();
      if (result.error) throw new Error(result.error);
      
      const byteCharacters = atob(result.data);
      const byteNumbers = new Array(byteCharacters.length);
      for (let i = 0; i < byteCharacters.length; i++) {
        byteNumbers[i] = byteCharacters.charCodeAt(i);
      }
      const byteArray = new Uint8Array(byteNumbers);
      const blob = new Blob([byteArray], { type: result.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      return {
        file: new File([blob], result.name || fileName, { type: blob.type }),
        timestamp: result.updated || Date.now()
      };
    }

    const blob = await response.blob();
    return {
      file: new File([blob], fileName, { 
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' 
      }),
      timestamp: Date.now()
    };
  } catch (error: any) {
    if (error.name === 'TypeError' || error.message === 'Failed to fetch') {
      const msg = isBridge 
        ? "Bridge Connection Failed: The script is either blocked by CORS or not deployed correctly. Ensure deployment is 'Web App' with 'Access: Anyone'."
        : "CORS Blocked: Browser cannot fetch Drive files directly. Use 'Publish to Web' as XLSX or the provided Bridge script.";
      console.error(`[Watcher] ${msg}`);
      throw new Error(msg);
    }
    console.error(`[Watcher] Error for ${fileName}:`, error.message);
    throw error;
  }
};

const DRIVE_CONFIG_KEY = 'dispute_delta_drive_config_v12';

export const saveDriveConfig = (config: DriveConfig) => {
  localStorage.setItem(DRIVE_CONFIG_KEY, JSON.stringify(config));
};

export const getDriveConfig = (): DriveConfig => {
  const raw = localStorage.getItem(DRIVE_CONFIG_KEY);
  return raw ? JSON.parse(raw) : { 
    baseFileId: '',
    autoSync: true,
    autoProcess: true,
    opayoBridgeUrl: '',
    opayoFolderName: 'opayo_exports',
    batchBridgeUrl: '',
    batchFolderName: 'new_chargebacks',
    penairBridgeUrl: '',
    penairFolderName: 'penair_reports'
  };
};

export const getBridgeScriptCode = (folderName: string) => `
/**
 * DISPUTE DELTA - AUTOMATIC FOLDER WATCHER BRIDGE
 * 
 * SETUP INSTRUCTIONS:
 * 1. Open Google Drive. Create a folder named: ${folderName}
 * 2. Go to script.google.com and create a new project.
 * 3. Paste this code and save.
 * 4. Click 'Deploy' -> 'New Deployment'.
 * 5. Select 'Web App'.
 * 6. Execute as: 'Me'.
 * 7. Who has access: 'Anyone'.
 * 8. Copy the 'Web App URL' and paste it into the Portal Bridge field.
 */

function doGet(e) {
  try {
    const folderName = "${folderName}";
    const folders = DriveApp.getFoldersByName(folderName);
    
    if (!folders.hasNext()) {
      return createResponse({ error: "Folder '" + folderName + "' not found. Ensure it exists in your Drive." });
    }
    
    const folder = folders.next();
    const files = folder.getFiles();
    let latestFile = null;
    
    while (files.hasNext()) {
      const file = files.next();
      const name = file.getName().toLowerCase();
      if (name.endsWith('.xlsx') || name.endsWith('.xls') || name.endsWith('.csv')) {
        if (!latestFile || file.getLastUpdated() > latestFile.getLastUpdated()) {
          latestFile = file;
        }
      }
    }
    
    if (!latestFile) {
      return createResponse({ error: "No compatible files found in '" + folderName + "'." });
    }
    
    const blob = latestFile.getBlob();
    const base64 = Utilities.base64Encode(blob.getBytes());
    
    return createResponse({
      name: latestFile.getName(),
      data: base64,
      type: latestFile.getMimeType(),
      updated: latestFile.getLastUpdated().getTime()
    });
  } catch (e) {
    return createResponse({ error: e.toString() });
  }
}

function createResponse(data) {
  const output = ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
  return output;
}
`;
