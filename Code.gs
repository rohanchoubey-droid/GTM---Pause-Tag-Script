// Code.gs
/**
 * @OnlyCurrentDoc
 * 
 * REQUIRED: Add appsscript.json with the following content to enable tag editing and publishing:
 * {
 *   "timeZone": "America/New_York",
 *   "dependencies": {},
 *   "exceptionLogging": "STACKDRIVER",
 *   "runtimeVersion": "V8",
 *   "oauthScopes": [
 *     "https://www.googleapis.com/auth/tagmanager.edit.containers",
 *     "https://www.googleapis.com/auth/tagmanager.edit.containerversions",
 *     "https://www.googleapis.com/auth/spreadsheets.currentonly"
 *   ]
 * }
 */

const ACCOUNT_ID = 'XXXXXX';
const TAG_KEYWORD = 'zillow'; 

const DELAY_BETWEEN_REQUESTS = 2100; 
const MAX_RETRIES = 5;
const INITIAL_BACKOFF = 3000; 
const MAX_EXECUTION_TIME = 5 * 60 * 1000; 
const ENABLE_AUTO_RESUME = false;
const PAUSE_TAGS = true; 
const PUBLISH_CONTAINER = true; 
const VERSION_NAME = 'Auto-paused Zillow tags'; 
const VERSION_NOTES = 'Automatically paused Zillow Bozzuto tags via script'; 

let startTime;

function fetchAllZillowTags() {
  startTime = Date.now();
  
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  
  let currentIndex = parseInt(props.getProperty('currentContainerIndex') || '0');
  let totalProcessed = parseInt(props.getProperty('totalProcessed') || '0');
  
  if (currentIndex === 0) {
    Logger.log('Starting new fetch...');
    sheet.clear();
    sheet.appendRow(['Container Name', 'Container ID', 'Workspace Name', 'Tag Name', 'Tag Type', 'Status', 'Action Taken', 'Published']);
  } else {
    Logger.log(`Resuming from container index ${currentIndex}...`);
    Logger.log(`Previously processed: ${totalProcessed} containers`);
  }

  Logger.log('Fetching container list...');
  const containers = listAllContainers(ACCOUNT_ID);
  const totalContainers = containers.length;
  Logger.log(`Found ${totalContainers} containers`);
  
  if (currentIndex >= totalContainers) {
    props.deleteProperty('currentContainerIndex');
    props.deleteProperty('totalProcessed');
    deleteAllTriggers();
    Logger.log('Completed! All containers processed.');
    Logger.log(`Total: ${totalProcessed} containers`);
    return;
  }

  const result = processContainers(containers, currentIndex, totalProcessed, sheet);
  
  if (result.completed) {
    props.deleteProperty('currentContainerIndex');
    props.deleteProperty('totalProcessed');
    deleteAllTriggers();
    Logger.log('Completed! All containers processed.');
    Logger.log(`Total: ${result.totalProcessed} containers`);
  } else {
    props.setProperty('currentContainerIndex', result.nextIndex.toString());
    props.setProperty('totalProcessed', result.totalProcessed.toString());
    
    Logger.log('⏸ Time limit approaching. Progress saved.');
    Logger.log(`Progress: ${result.totalProcessed}/${totalContainers} containers`);
    Logger.log(`Next container index: ${result.nextIndex}`);
    Logger.log('MANUALLY run fetchAllZillowTags() again to continue processing.');

    if (ENABLE_AUTO_RESUME) {
      createTriggerIfNeeded();
    }
  }
}

function processContainers(containers, startIndex, processedSoFar, sheet) {
  let totalProcessed = processedSoFar;
  
  for (let i = startIndex; i < containers.length; i++) {
    if (Date.now() - startTime > MAX_EXECUTION_TIME) {
      Logger.log('Approaching time limit, saving progress...');
      return {
        completed: false,
        nextIndex: i,
        totalProcessed: totalProcessed
      };
    }
    
    const container = containers[i];
    const containerIdClean = container.containerId.split('/').pop();
    Logger.log(`[${i + 1}/${containers.length}] Processing: ${container.name || containerIdClean}`);
    
    try {
      const workspaces = listAllWorkspaces(ACCOUNT_ID, container.containerId);
      let containerModified = false;
      let workspaceIdToPublish = null;
      
      if (workspaces && workspaces.length > 0) {
        for (const workspace of workspaces) {
          if (Date.now() - startTime > MAX_EXECUTION_TIME) {
            Logger.log('Time limit reached during workspace processing');
            return {
              completed: false,
              nextIndex: i,
              totalProcessed: totalProcessed
            };
          }
          
          const tags = listTags(ACCOUNT_ID, container.containerId, workspace.workspaceId);
          
          if (tags && tags.length > 0) {
            const matchingTags = tags.filter(tag => 
              tag && tag.name && tag.name.toLowerCase().includes(TAG_KEYWORD.toLowerCase())
            );
            
            if (matchingTags.length > 0) {
              Logger.log(`  Found ${matchingTags.length} tag(s) containing "${TAG_KEYWORD}"`);

              let shouldPublish = false;
              let anyTagModified = false;
              let allAlreadyPaused = true;
              
              matchingTags.forEach(tag => {
                let status = tag.paused ? 'Already Paused' : 'Active';
                let actionTaken = 'N/A';
                let published = 'N/A';
                
                if (!tag.paused) {
                  allAlreadyPaused = false;
                }

                if (PAUSE_TAGS && !tag.paused) {
                  try {
                    const pauseResult = pauseTag(ACCOUNT_ID, container.containerId, workspace.workspaceId, tag);
                    if (pauseResult) {
                      actionTaken = 'Paused';
                      status = 'Paused';
                      anyTagModified = true;
                      workspaceIdToPublish = workspace.path; // Store full path instead of ID
                      Logger.log(`Paused: ${tag.name}`);
                    } else {
                      actionTaken = 'Failed to pause';
                      Logger.log(`Failed to pause: ${tag.name}`);
                    }
                  } catch (e) {
                    actionTaken = `Error: ${e.message}`;
                    Logger.log(`Error pausing ${tag.name}: ${e.message}`);
                  }
                } else if (!PAUSE_TAGS) {
                  actionTaken = 'Pause disabled';
                } else if (tag.paused) {
                  actionTaken = 'Already paused';
                }
                
                sheet.appendRow([
                  container.name || '',
                  containerIdClean || '',
                  workspace.name || '',
                  tag.name || '',
                  tag.type || '',
                  status,
                  actionTaken,
                  published
                ]);
                Logger.log(`Found: ${tag.name} - ${status}`);
              });

              shouldPublish = anyTagModified || allAlreadyPaused;
              
              if (shouldPublish) {
                containerModified = true;
                if (!workspaceIdToPublish) {
                  workspaceIdToPublish = workspace.path; // Store full path instead of ID
                }
                
                if (allAlreadyPaused && !anyTagModified) {
                  Logger.log(`All ${matchingTags.length} Zillow tag(s) already paused - will publish anyway`);
                }
              }
            }
          }
        }

        if (containerModified && PUBLISH_CONTAINER && workspaceIdToPublish) {
          const containerIdClean = container.containerId.split('/').pop();
          Logger.log(`Publishing container: ${container.name || containerIdClean}...`);
          Logger.log(`  Workspace path: ${workspaceIdToPublish}`);
          try {
            const versionId = publishContainer(workspaceIdToPublish);
            if (versionId) {
              Logger.log(`Published successfully! Version ID: ${versionId}`);
              updatePublishStatus(sheet, containerIdClean, `Version ${versionId}`);
            } else {
              Logger.log(`Failed to publish`);
              updatePublishStatus(sheet, containerIdClean, 'Failed');
            }
          } catch (e) {
            Logger.log(`Error publishing: ${e.message}`);
            updatePublishStatus(sheet, containerIdClean, `Error: ${e.message}`);
          }
        }
      }
      
      totalProcessed++;
      
    } catch (e) {
      Logger.log(`Error: ${e.message}`);
    }
  }

  return {
    completed: true,
    totalProcessed: totalProcessed
  };
}

function pauseTag(accountId, containerId, workspaceId, tag) {
  const url = `https://www.googleapis.com/tagmanager/v2/accounts/${accountId}/containers/${containerId}/workspaces/${workspaceId}/tags/${tag.tagId}`;

  const updatedTag = {
    name: tag.name,
    type: tag.type,
    paused: true,
    fingerprint: tag.fingerprint
  };

  Object.keys(tag).forEach(key => {
    if (!updatedTag.hasOwnProperty(key) && key !== 'path' && key !== 'tagManagerUrl') {
      updatedTag[key] = tag[key];
    }
  });
  
  const options = {
    method: 'put',
    contentType: 'application/json',
    headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
    payload: JSON.stringify(updatedTag),
    muteHttpExceptions: true
  };
  
  const resp = fetchWithRetry(url, 0, options);
  
  if (resp.getResponseCode() === 200) {
    return true;
  } else {
    Logger.log(`  Failed to pause tag. Status: ${resp.getResponseCode()}, Response: ${resp.getContentText()}`);
    return false;
  }
}

function publishContainer(workspacePath) {
  Logger.log(`  Publishing workspace path: ${workspacePath}`);
  
  const url = `https://www.googleapis.com/tagmanager/v2/${workspacePath}:create_version`;
  
  Logger.log(`  URL: ${url}`);
  
  const versionData = {
    name: VERSION_NAME,
    notes: VERSION_NOTES
  };
  
  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
    payload: JSON.stringify(versionData),
    muteHttpExceptions: true
  };

  const createResp = fetchWithRetry(url, 0, options);
  
  if (createResp.getResponseCode() !== 200) {
    Logger.log(`  Failed to create version. Status: ${createResp.getResponseCode()}`);
    Logger.log(`  Response: ${createResp.getContentText().substring(0, 500)}`);
    return null;
  }
  
  const responseData = JSON.parse(createResp.getContentText());
  const versionId = responseData.containerVersion?.containerVersionId;
  
  if (!versionId) {
    Logger.log(`  No version ID returned`);
    return null;
  }
  
  Logger.log(`Version created and published: ${versionId}`);

  return versionId;
}

function updatePublishStatus(sheet, containerId, publishStatus) {
  const lastRow = sheet.getLastRow();
  const containerIds = sheet.getRange(2, 2, lastRow - 1, 1).getValues(); 

  for (let i = 0; i < containerIds.length; i++) {
    if (containerIds[i][0] === containerId) {
      sheet.getRange(i + 2, 8).setValue(publishStatus); 
    }
  }
}

function fetchWithRetry(url, retryCount = 0, options = null) {
  try {
    const fetchOptions = options || {
      headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      muteHttpExceptions: true
    };
    
    const resp = UrlFetchApp.fetch(url, fetchOptions);
    const responseCode = resp.getResponseCode();
    
    if (responseCode === 429) {
      if (retryCount >= MAX_RETRIES) {
        throw new Error(`Max retries exceeded for URL: ${url}`);
      }
      
      const backoffTime = INITIAL_BACKOFF * Math.pow(2, retryCount);
      Logger.log(`Rate limit hit. Waiting ${backoffTime}ms before retry ${retryCount + 1}/${MAX_RETRIES}...`);
      Utilities.sleep(backoffTime);
      
      return fetchWithRetry(url, retryCount + 1, options);
    }
    
    if (responseCode === 200) {
      Utilities.sleep(DELAY_BETWEEN_REQUESTS);
    }
    
    return resp;
    
  } catch (e) {
    Logger.log(`Error fetching ${url}: ${e.message}`);
    throw e;
  }
}

function listAllContainers(accountId) {
  let containers = [];
  let pageToken = null;
  
  do {
    let url = `https://www.googleapis.com/tagmanager/v2/accounts/${accountId}/containers`;
    if (pageToken) url += `?pageToken=${encodeURIComponent(pageToken)}`;
    
    const resp = fetchWithRetry(url);
    
    if (resp.getResponseCode() !== 200) {
      throw new Error('listAllContainers failed: ' + resp.getContentText());
    }
    
    const data = JSON.parse(resp.getContentText());
    if (data.container && data.container.length) containers = containers.concat(data.container);
    pageToken = data.nextPageToken || null;
    
  } while (pageToken);
  
  return containers;
}

function listAllWorkspaces(accountId, containerId) {
  const url = `https://www.googleapis.com/tagmanager/v2/accounts/${accountId}/containers/${containerId}/workspaces`;
  
  const resp = fetchWithRetry(url);
  
  if (resp.getResponseCode() !== 200) {
    Logger.log(`Workspace fetch failed: ${resp.getContentText().substring(0, 100)}`);
    return [];
  }
  
  const data = JSON.parse(resp.getContentText());
  return data.workspace || [];
}

function listTags(accountId, containerId, workspaceId) {
  const url = `https://www.googleapis.com/tagmanager/v2/accounts/${accountId}/containers/${containerId}/workspaces/${workspaceId}/tags`;
  
  const resp = fetchWithRetry(url);
  
  if (resp.getResponseCode() !== 200) {
    Logger.log(`Tag fetch failed: ${resp.getContentText().substring(0, 100)}`);
    return [];
  }
  
  const data = JSON.parse(resp.getContentText());
  return data.tag || [];
}

function createTriggerIfNeeded() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    const existingTrigger = triggers.find(t => t.getHandlerFunction() === 'fetchAllZillowTags');
    
    if (!existingTrigger) {
      ScriptApp.newTrigger('fetchAllZillowTags')
        .timeBased()
        .after(2 * 60 * 1000) 
        .create();
      Logger.log('Auto-resume trigger created for 2 minutes from now');
    }
  } catch (e) {
    Logger.log('Could not create trigger (insufficient permissions). Please run manually.');
    Logger.log('To enable auto-resume, add appsscript.json with required scopes.');
  }
}

function deleteAllTriggers() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
      if (trigger.getHandlerFunction() === 'fetchAllZillowTags') {
        ScriptApp.deleteTrigger(trigger);
      }
    });
    Logger.log('Triggers deleted successfully');
  } catch (e) {
    Logger.log('Could not access triggers (insufficient permissions)');
  }
}

function resetProcessing() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('currentContainerIndex');
  props.deleteProperty('totalProcessed');
  
  try {
    deleteAllTriggers();
  } catch (e) {
    // Ignore trigger errors
  }
  
  Logger.log('Processing state reset. Run fetchAllZillowTags() to start fresh.');
}

function checkProgress() {
  const props = PropertiesService.getScriptProperties();
  const currentIndex = props.getProperty('currentContainerIndex') || '0';
  const totalProcessed = props.getProperty('totalProcessed') || '0';
  
  Logger.log(`Current Progress:`);
  Logger.log(`Next container index: ${currentIndex}`);
  Logger.log(`Containers processed: ${totalProcessed}`);
  
  try {
    const triggers = ScriptApp.getProjectTriggers();
    const activeTrigger = triggers.find(t => t.getHandlerFunction() === 'fetchAllZillowTags');
    
    if (activeTrigger) {
      Logger.log(`  Auto-resume trigger: ACTIVE`);
    } else {
      Logger.log(`  Auto-resume trigger: NONE`);
    }
  } catch (e) {
    Logger.log(`Auto-resume trigger: DISABLED (insufficient permissions)`);
  }
}
