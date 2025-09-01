// =============================================================================
// COMPLETE AWS SES GOOGLE APPS SCRIPT
// =============================================================================

// Global Variables for Spreadsheet Paths
const CLOCK_IN_SHEET = 'ClockIn';
const CLIENT_INFO_SHEET = 'ClientInfo';
const DESIGNER_EMAILS_SHEET = 'DesignerInfo';

// AWS SES Configuration Constants
const AWS_REGION = 'us-east-2';
const FROM_EMAIL = 'billing@susanstraussdesign.com';

// =============================================================================
// MENU FUNCTION
// =============================================================================
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('💼 Billing')
    .addItem('🔄 Refresh Data', 'mergeTables')
    .addItem('📊 Update Summary', 'updateSummarySheet')
    .addSeparator()
    .addItem('📧 Send Emails (SES)', 'processAndSendEmails')
    .addToUi();
}

// =============================================================================
// AWS SES FUNCTIONS
// =============================================================================

/**
 * Setup function to configure AWS credentials
 */
function setupAWSCredentials() {
  const ui = SpreadsheetApp.getUi();
  
  const accessKeyResponse = ui.prompt(
    'AWS SES Setup',
    'Enter your AWS Access Key ID:',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (accessKeyResponse.getSelectedButton() === ui.Button.OK) {
    const accessKey = accessKeyResponse.getResponseText().trim();
    
    const secretKeyResponse = ui.prompt(
      'AWS SES Setup',
      'Enter your AWS Secret Access Key:',
      ui.ButtonSet.OK_CANCEL
    );
    
    if (secretKeyResponse.getSelectedButton() === ui.Button.OK) {
      const secretKey = secretKeyResponse.getResponseText().trim();
      
      // Store credentials in script properties
      const properties = PropertiesService.getScriptProperties();
      properties.setProperties({
        'AWS_ACCESS_KEY_ID': accessKey,
        'AWS_SECRET_ACCESS_KEY': secretKey
      });
      
      ui.alert('AWS credentials saved successfully! You can now test the SES integration.');
    }
  }
}

/**
 * Test function to verify SES setup
 */
function testSESSetup() {
  const testEmail = 'cbarenholtz@proactovate.com';
  const testProject = 'Test Project';
  const testContent = `
    <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 20px;">
      <h2 style="color: #333;">SES Test Email</h2>
      <p>This is a test email to verify AWS SES integration is working correctly.</p>
      <p><strong>Project:</strong> ${testProject}</p>
      <p><strong>Timestamp:</strong> ${new Date().toISOString()}</p>
      <p style="color: #666; font-size: 12px;">If you receive this email, your AWS SES integration is working properly!</p>
    </div>
  `;
  
  const result = sendEmailViaSES(testProject, testEmail, testContent);
  
  if (result) {
    console.log('SES test email sent successfully!');
    SpreadsheetApp.getUi().alert('SES test email sent successfully! Check your email.');
  } else {
    console.log('Failed to send SES test email.');
    SpreadsheetApp.getUi().alert('Failed to send SES test email. Check the execution log for details.');
  }
}

/**
 * Send email using AWS SES
 */
function sendEmailViaSES(project, email, htmlContent) {
  try {
    const accessKeyId = PropertiesService.getScriptProperties().getProperty('AWS_ACCESS_KEY_ID');
    const secretAccessKey = PropertiesService.getScriptProperties().getProperty('AWS_SECRET_ACCESS_KEY');
    
    if (!accessKeyId || !secretAccessKey) {
      throw new Error('AWS credentials not found. Please run "Setup AWS SES" from the menu first.');
    }

    // Build the destination object
    const destination = {
      ToAddresses: [email],
      CcAddresses: ['billing@susanstraussdesign.com']
    };
    
    const params = {
      Source: `${FROM_EMAIL}`,
      Destination: destination,
      Message: {
        Subject: {
          Data: `Project Review Request: ${project}`,
          Charset: 'UTF-8'
        },
        Body: {
          Html: {
            Data: htmlContent,
            Charset: 'UTF-8'
          },
          Text: {
            Data: `Please review the timesheet data for project: ${project}. Please view this email in HTML format for the full details.`,
            Charset: 'UTF-8'
          }
        }
      }
    };

    const response = callSESAPI('SendEmail', params, accessKeyId, secretAccessKey);
    
    if (response.getResponseCode() === 200) {
      console.log(`Email sent successfully to ${email} for project ${project}`);
      return true;
    } else {
      console.error(`Failed to send email: ${response.getContentText()}`);
      return false;
    }
    
  } catch (error) {
    console.error(`Error sending email to ${email}:`, error.toString());
    return false;
  }
}

/**
 * Make authenticated API call to AWS SES
 */
function callSESAPI(action, params, accessKeyId, secretAccessKey) {
  const service = 'ses';
  const region = AWS_REGION;
  const endpoint = `https://email.${region}.amazonaws.com/`;
  
  const payload = `Action=${action}&Version=2010-12-01&${createQueryString(params)}`;
  
  const now = new Date();
  const timestamp = now.toISOString().replace(/[:\-]|\.\d{3}/g, '');
  const date = timestamp.substr(0, 8);
  
  // Headers for signature calculation (including Host)
  const signatureHeaders = {
    'Content-Type': 'application/x-www-form-urlencoded',
    'Host': `email.${region}.amazonaws.com`,
    'X-Amz-Date': timestamp
  };
  
  // Headers for actual HTTP request (excluding Host)
  const requestHeaders = {
    'Content-Type': 'application/x-www-form-urlencoded',
    'X-Amz-Date': timestamp
  };
  
  const signature = createAWSSignature(
    'POST',
    endpoint,
    payload,
    signatureHeaders,
    timestamp,
    date,
    region,
    service,
    secretAccessKey
  );
  
  requestHeaders['Authorization'] = `AWS4-HMAC-SHA256 Credential=${accessKeyId}/${date}/${region}/${service}/aws4_request, SignedHeaders=content-type;host;x-amz-date, Signature=${signature}`;
  
  const options = {
    method: 'POST',
    headers: requestHeaders,
    payload: payload
  };
  
  return UrlFetchApp.fetch(endpoint, options);
}

/**
 * Create query string from parameters object
 */
function createQueryString(params, prefix = '') {
  const queryParts = [];
  
  for (const key in params) {
    if (params.hasOwnProperty(key)) {
      const value = params[key];
      const paramKey = prefix ? `${prefix}.${key}` : key;
      
      if (typeof value === 'object' && value !== null) {
        if (Array.isArray(value)) {
          value.forEach((item, index) => {
            if (typeof item === 'object') {
              queryParts.push(createQueryString(item, `${paramKey}.member.${index + 1}`));
            } else {
              queryParts.push(`${paramKey}.member.${index + 1}=${encodeURIComponent(item)}`);
            }
          });
        } else {
          queryParts.push(createQueryString(value, paramKey));
        }
      } else {
        queryParts.push(`${paramKey}=${encodeURIComponent(value)}`);
      }
    }
  }
  
  return queryParts.join('&');
}

/**
 * Create AWS Signature Version 4
 */
function createAWSSignature(method, endpoint, payload, headers, timestamp, date, region, service, secretAccessKey) {
  const canonicalUri = '/';
  const canonicalQueryString = '';
  
  const signedHeaders = Object.keys(headers)
    .map(key => key.toLowerCase())
    .sort()
    .join(';');
  
  const canonicalHeaders = Object.keys(headers)
    .map(key => key.toLowerCase())
    .sort()
    .map(key => {
      const originalKey = Object.keys(headers).find(k => k.toLowerCase() === key);
      return `${key}:${headers[originalKey]}\n`;
    })
    .join('');
  
  const payloadHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, payload)
    .map(byte => (byte + 256) % 256)
    .map(byte => byte.toString(16).padStart(2, '0'))
    .join('');
  
  const canonicalRequest = [
    method,
    canonicalUri,
    canonicalQueryString,
    canonicalHeaders,
    signedHeaders,
    payloadHash
  ].join('\n');
  
  const algorithm = 'AWS4-HMAC-SHA256';
  const credentialScope = `${date}/${region}/${service}/aws4_request`;
  const canonicalRequestHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, canonicalRequest)
    .map(byte => (byte + 256) % 256)
    .map(byte => byte.toString(16).padStart(2, '0'))
    .join('');
  
  const stringToSign = [
    algorithm,
    timestamp,
    credentialScope,
    canonicalRequestHash
  ].join('\n');
  
  // Calculate signature using Google Apps Script methods
  const kDate = Utilities.computeHmacSha256Signature(date, 'AWS4' + secretAccessKey);
  const kRegion = Utilities.computeHmacSha256Signature(Utilities.newBlob(region).getBytes(), kDate);
  const kService = Utilities.computeHmacSha256Signature(Utilities.newBlob(service).getBytes(), kRegion);
  const kSigning = Utilities.computeHmacSha256Signature(Utilities.newBlob('aws4_request').getBytes(), kService);
  const signature = Utilities.computeHmacSha256Signature(Utilities.newBlob(stringToSign).getBytes(), kSigning)
    .map(byte => (byte + 256) % 256)
    .map(byte => byte.toString(16).padStart(2, '0'))
    .join('');
  
  return signature;
}

// =============================================================================
// EMAIL PROCESSING FUNCTION
// =============================================================================

function processAndSendEmails() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  SpreadsheetApp.setActiveSpreadsheet(ss);
  const mergedSheet = ss.getSheetByName("MergedInfo");
  const summarySheet = ss.getSheetByName("Confirmed Summary");
  
  if (!mergedSheet || !summarySheet) {
    SpreadsheetApp.getUi().alert("Required sheets not found. Please run 'Refresh Data' and 'Update Summary' first.");
    return;
  }
  
  // Check AWS credentials
  const accessKeyId = PropertiesService.getScriptProperties().getProperty('AWS_ACCESS_KEY_ID');
  const secretAccessKey = PropertiesService.getScriptProperties().getProperty('AWS_SECRET_ACCESS_KEY');
  
  if (!accessKeyId || !secretAccessKey) {
    SpreadsheetApp.getUi().alert("AWS SES credentials not found. Please run 'Setup AWS SES' from the menu first.");
    return;
  }
  
  const mergedData = mergedSheet.getDataRange().getValues();
  const summaryData = summarySheet.getDataRange().getValues();
  
  // Get column indexes
  const projectColumnIndex = getColumnIndex(mergedData[0], "PROJECT");
  const designerColumnIndex = getColumnIndex(mergedData[0], "Designer");
  const summaryProjectIndex = getColumnIndex(summaryData[0], "PROJECT");
  const summaryStatusIndex = getColumnIndex(summaryData[0], "STATUS");
  
  // Helper function to format date
  function formatDate(dateValue) {
    if (!dateValue) return '';
    const date = new Date(dateValue);
    if (isNaN(date.getTime())) {
      console.warn(`Invalid date: ${dateValue}`);
      return '';
    }
     return date.toLocaleDateString('en-US', {
      year: 'numeric',
      month: '2-digit',
      day: '2-digit'
    });
  }
  
  // Create project status map
  const projectStatusMap = {};
  for (let i = 1; i < summaryData.length; i++) {
    const projectName = summaryData[i][summaryProjectIndex];
    const status = summaryData[i][summaryStatusIndex];
    projectStatusMap[projectName] = status;
  }
  
  // Get all unique projects
  const allProjects = getUniqueValues(mergedData.slice(1), projectColumnIndex);
  
  // Rate limiting
  const RATE_LIMIT = 100;
  const INTERVAL = 60 * 1000;
  let emailsSent = 0;
  let lastResetTime = new Date().getTime();
  let failedEmails = [];
  let successfulEmails = 0;

  // Process each project
  allProjects.forEach((project) => {
    const projectData = mergedData.filter((row, index) => 
      index !== 0 && row[projectColumnIndex] === project
    );
    
    if (projectData.length === 0) return;
    
    const totalPrice = getTotalPrice(mergedData[0], projectData);
    const totalHours = getTotalHours(mergedData[0], projectData);
    const designer = projectData[0][designerColumnIndex];
    const employeeTotals = getEmployeeTotals(mergedData[0], projectData);
    
    // Check for held hours
    const isCurrentlyOnHold = projectStatusMap[project] === "4- Hold";
    const hasHeldHours = isCurrentlyOnHold;
    
    let heldProjectDetails = [];
    
     if (hasHeldHours) {
      for (let i = 1; i < summaryData.length; i++) {
        const summaryProject = summaryData[i][summaryProjectIndex];
        const summaryStatus = summaryData[i][summaryStatusIndex];
        
        // Check for exact match first, then partial match for cases like "BERNS / Bernstein, Moshe and Toby"
        const isProjectMatch = summaryProject === project || 
                              (summaryProject && project && 
                               (summaryProject.includes(project) || project.includes(summaryProject) ||
                                summaryProject.toLowerCase().includes(project.toLowerCase()) || 
                                project.toLowerCase().includes(summaryProject.toLowerCase())));
        
        if (isProjectMatch && summaryStatus === "4- Hold") {
          const summaryHoursIndex = getColumnIndex(summaryData[0], "HOURS");
          const summaryChargeIndex = getColumnIndex(summaryData[0], "CHARGE");
          const summaryDesignerIndex = getColumnIndex(summaryData[0], "DESIGNER");
          
          console.log(`Found held project match: "${project}" matches "${summaryProject}"`);
          
          heldProjectDetails.push({
            project: summaryData[i][summaryProjectIndex],
            hours: summaryData[i][summaryHoursIndex],
            charge: summaryData[i][summaryChargeIndex],
            designer: summaryData[i][summaryDesignerIndex]
          });
        }
      }
    }

    // Create email content
    const emailContent = `
      <div style="font-family: 'Montserrat', Arial, sans-serif; max-width: 1000px; margin: 0 auto; background-color: #ffffff;">
        <!-- Header with logo -->
        <div style="text-align: center; padding: 40px 0 30px;">
          <img src="https://07itenkikpejemu4.public.blob.vercel-storage.com/SSD%20Logo2-mUfOwrTsVFp259kefHEYKhbE6EZKkE.png" alt="Susan Strauss Design" style="max-width: 240px;">
        </div>
        
        <!-- Title -->
        <div style="text-align: center; margin-bottom: 40px;">
          <h1 style="color: #333333; font-weight: 300; text-transform: uppercase; letter-spacing: 2px; margin: 0; font-size: 24px;">Project Review Request</h1>
          <div style="width: 50px; height: 1px; background-color: #cccccc; margin: 20px auto;"></div>
        </div>

        <!-- Project Details -->
        <div style="padding: 0 40px;">
          <p style="color: #666666; font-weight: 300; line-height: 1.8; margin-bottom: 25px;">
            Please review the timesheet data for project: <strong>${project}</strong>
          </p>
          
          <!-- Current Hours Section -->
          <h3 style="color: #333333; font-size: 18px; margin-top: 30px;">Current Hours</h3>
          <div style="margin: 10px 0;">
            <table style="width: 100%; border-collapse: collapse; font-size: 14px;">
              <thead>
                <tr style="background-color: #f5f5f5;">
                  ${mergedData[0]
                    .slice(0, -2)
                    .map((header) => {
                      const cleanHeader = cleanColumnName(header);
                      if (cleanHeader === "ENTRY DATE") return "Date";
                      if (cleanHeader === "HOURS / TIME") return "HOURS";
                      return cleanHeader;
                    })
                    .map(
                      (header) =>
                        `<th style="padding: 12px; text-align: left; border-bottom: 1px solid #e0e0e0; color: #333333; font-weight: 500; text-transform: uppercase; letter-spacing: 1px;">${header}</th>`,
                    )
                    .join("")}
                </tr>
              </thead>
              <tbody>
                ${projectData
                  .map(
                    (row) =>
                      `<tr style="border-bottom: 1px solid #f0f0f0;">
                        ${row
                          .slice(0, -2)
                          .map((cell, index) => {
                            if (cleanColumnName(mergedData[0][index]) === "PRICE") {
                              const price = parseFloat(cell);
                              return `<td style="padding: 12px; color: #666666;">${price.toLocaleString("en-US", { style: "currency", currency: "USD" })}</td>`;
                            }
                             if (mergedData[0][index] === "ENTRY DATE" || mergedData[0][index] === "ENTRY DATE «") {
                              return `<td style="padding: 12px; color: #666666;">${formatDate(cell)}</td>`;
                            }
                            return `<td style="padding: 12px; color: #666666;">${cell}</td>`;
                          })
                          .join("")}
                      </tr>`,
                  )
                  .join("")}
              </tbody>
            </table>
          </div>

          <!-- Totals -->
          <div style="margin: 30px 0; padding: 20px; background-color: #f9f9f9; border: 1px solid #f0f0f0;">
            <p style="margin: 0; color: #333333; font-size: 14px;">
              <strong style="text-transform: uppercase; letter-spacing: 1px;">Total Hours:</strong> 
              <span style="color: #666666;">${totalHours.toFixed(2)}</span>
            </p>
            <p style="margin: 10px 0 0; color: #333333; font-size: 14px;">
              <strong style="text-transform: uppercase; letter-spacing: 1px;">Total Amount:</strong> 
              <span style="color: #666666;">${totalPrice.toLocaleString("en-US", { style: "currency", currency: "USD" })}</span>
            </p>
          </div>

          <!-- Employee Totals -->
          <div style="margin: 30px 0; padding: 20px; background-color: #f9f9f9; border: 1px solid #f0f0f0;">
            <h3 style="margin: 0 0 15px; color: #333333; font-size: 16px; text-transform: uppercase; letter-spacing: 1px;">Employee Totals</h3>
            <table style="width: 100%; border-collapse: collapse; font-size: 14px;">
              <thead>
                <tr style="background-color: #f5f5f5;">
                  <th style="padding: 12px; text-align: left; border-bottom: 1px solid #e0e0e0; color: #333333; font-weight: 500; text-transform: uppercase; letter-spacing: 1px;">Employee</th>
                  <th style="padding: 12px; text-align: left; border-bottom: 1px solid #e0e0e0; color: #333333; font-weight: 500; text-transform: uppercase; letter-spacing: 1px;">Hours</th>
                  <th style="padding: 12px; text-align: left; border-bottom: 1px solid #e0e0e0; color: #333333; font-weight: 500; text-transform: uppercase; letter-spacing: 1px;">Amount</th>
                </tr>
              </thead>
              <tbody>
                ${Object.entries(employeeTotals)
                  .map(
                    ([employee, { hours, price }]) => `
                      <tr style="border-bottom: 1px solid #f0f0f0;">
                        <td style="padding: 12px; color: #666666;">${employee}</td>
                        <td style="padding: 12px; color: #666666;">${hours.toFixed(4)}</td>
                        <td style="padding: 12px; color: #666666;">${price.toLocaleString("en-US", { style: "currency", currency: "USD" })}</td>
                      </tr>
                    `,
                  )
                  .join("")}
              </tbody>
            </table>
          </div>

          ${hasHeldHours && heldProjectDetails.length > 0 ? `
            <!-- Hold Status Details -->
            <h3 style="color: #E2C595; font-size: 18px; margin-top: 40px;">Previously Held Hours</h3>
            <div style="margin: 10px 0; background-color: #FFF8E8; padding: 15px; border-left: 4px solid #E2C595;">
              <p style="color: #666666; margin-bottom: 15px;">The following hours were previously put on hold for this project:</p>
              
              <table style="width: 100%; border-collapse: collapse; font-size: 14px; margin: 15px 0;">
                <thead>
                  <tr style="background-color: #F5F5DC;">
                    <th style="padding: 12px; text-align: left; border-bottom: 1px solid #e0e0e0; color: #333333; font-weight: 500; text-transform: uppercase; letter-spacing: 1px;">Project</th>
                    <th style="padding: 12px; text-align: left; border-bottom: 1px solid #e0e0e0; color: #333333; font-weight: 500; text-transform: uppercase; letter-spacing: 1px;">Total Hours</th>
                    <th style="padding: 12px; text-align: left; border-bottom: 1px solid #e0e0e0; color: #333333; font-weight: 500; text-transform: uppercase; letter-spacing: 1px;">Total Charge</th>
                  </tr>
                </thead>
                <tbody>
                  ${heldProjectDetails.map(detail => `
                    <tr style="border-bottom: 1px solid #f0f0f0; background-color: #FFFCF5;">
                      <td style="padding: 12px; color: #666666; font-weight: 500;">${detail.project || ''}</td>
                      <td style="padding: 12px; color: #666666;">${isNaN(parseFloat(detail.hours)) ? '' : parseFloat(detail.hours).toFixed(2)}</td>
                      <td style="padding: 12px; color: #666666;">${detail.charge ? parseFloat(detail.charge.toString().replace(/[$,]/g, '')).toLocaleString("en-US", { style: "currency", currency: "USD" }) : '$0.00'}</td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
              
              <div style="margin: 20px 0; padding: 15px; background-color: #FFFCF5; border: 1px solid #f0e68c; border-radius: 4px;">
                <p style="margin: 0; color: #333333; font-size: 14px;">
                  <strong style="text-transform: uppercase; letter-spacing: 1px;">Total Held Hours:</strong> 
                  <span style="color: #666666;">${(() => {
                    const totalHours = heldProjectDetails.reduce((sum, detail) => {
                      const hours = parseFloat(detail.hours);
                      return sum + (isNaN(hours) ? 0 : hours);
                    }, 0);
                    return isNaN(totalHours) ? '' : totalHours.toFixed(2);
                  })()}</span>
                </p>
                <p style="margin: 8px 0 0; color: #333333; font-size: 14px;">
                  <strong style="text-transform: uppercase; letter-spacing: 1px;">Total Held Amount:</strong> 
                  <span style="color: #666666;">${heldProjectDetails.reduce((sum, detail) => {
                    if (!detail.charge) return sum;
                    const charge = detail.charge.toString().replace(/[$,]/g, '');
                    const chargeNum = parseFloat(charge);
                    return sum + (isNaN(chargeNum) ? 0 : chargeNum);
                  }, 0).toLocaleString("en-US", { style: "currency", currency: "USD" })}</span>
                </p>
              </div>
              
              <p style="color: #666666; margin-top: 15px; font-style: italic;">
                Note: These previously held hours are now being included in this review. 
                Please review both current and held hours when making your assessment
              </p>
            </div>
          ` : ''}

          <!-- Action Buttons -->
          <table width="100%" cellspacing="0" cellpadding="0" style="margin: 40px 0;">
            <tr>
              <td>
                <table cellspacing="0" cellpadding="0">
                  <tr>
                    <td style="border-radius: 4px;" bgcolor="#333333">
                      <a href="https://ssd-hours.vercel.app/?project=${encodeURIComponent(project)}&user=${encodeURIComponent(designer)}" style="background-color:#333333;border-radius:4px;color:#ffffff;display:inline-block;font-family:'Montserrat',Arial,sans-serif;font-size:14px;font-weight:bold;line-height:50px;text-align:center;text-decoration:none;width:120px;-webkit-text-size-adjust:none;mso-hide:all;">Add Review</a>
                    </td>
                  </tr>
                </table>
              </td>
            </tr>
          </table>
        </div>
      </div>
    `;

    // Send emails
    const emailAddresses = [...new Set(projectData.map((row) => row[row.length - 1]))];

    emailAddresses.forEach((email) => {
      if (email) {
        const now = new Date().getTime();
        if (now - lastResetTime > INTERVAL) {
          emailsSent = 0;
          lastResetTime = now;
        }

        if (emailsSent < RATE_LIMIT) {
          const success = sendEmailViaSES(project, email, emailContent);
          if (success) {
            emailsSent++;
            successfulEmails++;
            console.log(`Successfully sent email to ${email} for project ${project}`);
          } else {
            failedEmails.push({ project, email, error: 'Send failed' });
            console.error(`Failed to send email to ${email} for project ${project}`);
          }
        } else {
          const waitTime = INTERVAL - (now - lastResetTime);
          console.log(`Rate limit reached. Waiting ${waitTime/1000} seconds...`);
          Utilities.sleep(waitTime);
          emailsSent = 1;
          lastResetTime = new Date().getTime();
          
          const success = sendEmailViaSES(project, email, emailContent);
          if (success) {
            successfulEmails++;
          } else {
            failedEmails.push({ project, email, error: 'Send failed after rate limit wait' });
          }
        }
      }
    });
  });

  // Report results
  const totalAttempted = successfulEmails + failedEmails.length;
  if (failedEmails.length > 0) {
    console.warn(`Email sending completed: ${successfulEmails} successful, ${failedEmails.length} failed out of ${totalAttempted} total`);
    SpreadsheetApp.getUi().alert(`Email sending completed with some issues:\n\n✅ Successful: ${successfulEmails}\n❌ Failed: ${failedEmails.length}\n📊 Total: ${totalAttempted}\n\nCheck the execution log for details.`);
  } else {
    console.log(`All ${successfulEmails} emails sent successfully via AWS SES!`);
    SpreadsheetApp.getUi().alert(`🎉 All ${successfulEmails} emails sent successfully via AWS SES!`);
  }
}

// =============================================================================
// DATA PROCESSING FUNCTIONS
// =============================================================================

function mergeTables() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const clockInSheet = ss.getSheetByName(CLOCK_IN_SHEET);
  const clientInfoSheet = ss.getSheetByName(CLIENT_INFO_SHEET);
  const designerEmailsSheet = ss.getSheetByName(DESIGNER_EMAILS_SHEET);

  const clockInData = clockInSheet.getDataRange().getValues();
  const clientInfoData = clientInfoSheet.getDataRange().getValues();
  const designerEmailsData = designerEmailsSheet.getDataRange().getValues();

  const clockInHeaders = clockInData[0];
  const clientInfoHeaders = clientInfoData[0];
  const designerEmailsHeaders = designerEmailsData[0];

  const activityColumnIndex = getColumnIndex(clockInHeaders, 'ACTIVITY');
  const priceColumnIndex = getColumnIndex(clockInHeaders, 'PRICE'); 
  const nonBillableColumnIndex = getColumnIndex(clockInHeaders, 'NON- BILLABLE');
  const clientCodeColumnIndex = getColumnIndex(clientInfoHeaders, 'Code');
  const designerColumnIndex = getColumnIndex(clientInfoHeaders, 'Designer');
  const designerNameColumnIndex = getColumnIndex(designerEmailsHeaders, 'DesignerName');
  const emailColumnIndex = getColumnIndex(designerEmailsHeaders, 'EmailAddress');

  const clientInfoMap = createMap(clientInfoData, clientCodeColumnIndex, designerColumnIndex);
  const designerEmailMap = createMap(designerEmailsData, designerNameColumnIndex, emailColumnIndex);

  const mergedData = clockInData.map((row, index) => {
    if (index === 0) {
      // Clean the headers when creating the merged data
      const cleanedHeaders = [...row.slice(0, priceColumnIndex + 1), 'Designer', 'Email'].map(header => cleanColumnName(header));
      return cleanedHeaders;
    }

    const code = row[activityColumnIndex];
    const designer = clientInfoMap[code] || '';
    const email = designerEmailMap[designer] || '';
    
    // Create a copy of the row data
    const newRow = [...row.slice(0, priceColumnIndex + 1), designer, email];
    
    // Check if NON- BILLABLE is "Yes" and set price to 0 if so
    const nonBillable = row[nonBillableColumnIndex];
    if (nonBillable && nonBillable.toString().toLowerCase() === 'yes') {
      newRow[priceColumnIndex] = 0;
    }
    
    return newRow;
  });

  const mergedSheet = ss.getSheetByName('MergedInfo') || ss.insertSheet('MergedInfo');
  mergedSheet.clear();
  mergedSheet.getRange(1, 1, 1, mergedData[0].length).setValues([mergedData[0]]);
  mergedSheet.getRange(2, 1, mergedData.length - 1, mergedData[0].length).setValues(mergedData.slice(1));
}


function updateSummarySheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = spreadsheet.getSheetByName('ClockIn');
  const clientInfoSheet = spreadsheet.getSheetByName('ClientInfo');
  const groupedSheetName = 'Grouped Data';
  const summarySheetName = 'Confirmed Summary';

  // Step 1: Calculate 'CHARGE' and update the source sheet
  const data = sourceSheet.getDataRange().getValues();
  const headers = data[0];
  const projectIndex = headers.indexOf('PROJECT');
  const rateIndex = headers.indexOf('RATE/HR.');
  const hoursIndex = headers.indexOf('HOURS / TIME');
  const activityIndex = headers.indexOf('ACTIVITY');
  const billableIndex = headers.indexOf('NON- BILLABLE')

  // Add 'CHARGE' column if it doesn't exist in source sheet
  let chargeIndex = headers.indexOf('PRICE');
  if (chargeIndex === -1) {
    chargeIndex = headers.length; // We don't insert a new column, just calculate
  }

  // Calculate charges (without adding the 'CHARGE' column in the header)
  const chargeValues = [];
  for (let i = 1; i < data.length; i++) {
    const rate = data[i][rateIndex];
    const hours = data[i][hoursIndex];
    const billable = data[i][billableIndex] === "No"
    if (rate && hours && billable) {
      chargeValues.push(rate * hours);
    } else {
      chargeValues.push(0);
    }
  }
  // Set all charge values at once
  const chargeRange = sourceSheet.getRange(2, chargeIndex + 1, chargeValues.length, 1);
  chargeRange.setValues(chargeValues.map(value => [value]));

  // Step 2: Read ClientInfo and map 'Code' to 'Designer'
  const clientInfoData = clientInfoSheet.getDataRange().getValues();
  const clientHeaders = clientInfoData[0];
  const codeIndex = clientHeaders.indexOf('Code');
  const designerIndex = clientHeaders.indexOf('Designer');
  const clientInfoMap = {};

  for (let i = 1; i < clientInfoData.length; i++) {
    const code = clientInfoData[i][codeIndex];
    const designer = clientInfoData[i][designerIndex];
    clientInfoMap[code] = designer;
  }

  // Step 3: Group data by 'PROJECT' and calculate totals
  const projectData = {};
  let grandTotalHours = 0;
  let grandTotalCharge = 0;

  for (let i = 1; i < data.length; i++) {
    const project = data[i][projectIndex];
    const hours = data[i][hoursIndex];
    const charge = chargeValues[i - 1];  // Use pre-calculated charges
    const activity = data[i][activityIndex];
    const designer = clientInfoMap[activity] || "Unknown";


    if (!projectData[project]) {
      projectData[project] = {
        totalHours: 0,
        totalCharge: 0,
        designer: designer,
        rows: [],
      };
    }

    projectData[project].totalHours += hours || 0;
    projectData[project].totalCharge += charge || 0;
    projectData[project].rows.push(data[i]);

    grandTotalHours += hours || 0;
    grandTotalCharge += charge || 0;
  }

  grandTotalHours = grandTotalHours.toFixed(2);
  grandTotalCharge = grandTotalCharge.toFixed(2);

  // Step 4: Create or clear the 'Grouped Data' sheet
  let groupedSheet = spreadsheet.getSheetByName(groupedSheetName);
  if (groupedSheet) {
    groupedSheet.clear();
  } else {
    groupedSheet = spreadsheet.insertSheet(groupedSheetName);
  }

  // Prepare data for 'Grouped Data' sheet (batch the rows)
  const groupedData = [];
  const totalRowIndexes = []; // Track rows that are total rows to bold later
  let rowIndex = 0;

  for (const [project, info] of Object.entries(projectData)) {
    // Add project rows
    groupedData.push(...info.rows);
    rowIndex += info.rows.length;

    // Add total row for each project
    const totalRow = new Array(headers.length).fill('');
    totalRow[0] = 'Totals:';
    totalRow[hoursIndex] = `Total Hours: ${info.totalHours.toFixed(2)}`;
    totalRow[chargeIndex] = `Total Charge: ${info.totalCharge.toFixed(2)}`;
    groupedData.push(totalRow);
    totalRowIndexes.push(rowIndex); // Store the index for bolding
    rowIndex++;
  }

  // Add grand total row at the very end
  const grandTotalRow = new Array(headers.length).fill('');
  grandTotalRow[0] = 'Grand Totals:';
  grandTotalRow[hoursIndex] = `Grand Total Hours: ${grandTotalHours}`;
  grandTotalRow[chargeIndex] = `Grand Total Charge: ${grandTotalCharge}`;
  groupedData.push(grandTotalRow);
  totalRowIndexes.push(rowIndex); // Store the index for bolding

  // Write all data at once
  groupedSheet.getRange(1, 1, groupedData.length, headers.length).setValues(groupedData);

  // Bold all total rows (batch operation)
  totalRowIndexes.forEach(index => {
    groupedSheet.getRange(index + 1, 1, 1, headers.length).setFontWeight('bold');
  });

  // Step 5: Handle the existing Summary sheet and save any 'Hold' rows
  
  // Define status options for dropdown
  const statusOptions = [
    "1- Waiting for Designer",
    "2- Waiting for Follow-up",
    "3- Write Off",
    "4- Hold",
    "5- Ready to Post (Complete)",
    "6- Posted"
  ];
  
  // Prepare for saving Hold items
  let holdItems = [];
  
  // Check if the summary sheet already exists
  let existingSummarySheet = spreadsheet.getSheetByName(summarySheetName);
  if (existingSummarySheet) {
    // Get existing summary data to find items on hold
    const existingSummaryData = existingSummarySheet.getDataRange().getValues();
    const existingHeaders = existingSummaryData[0];
    const statusColumnIndex = existingHeaders.indexOf('STATUS');
    
    // Find all rows with status "4- Hold"
    for (let i = 1; i < existingSummaryData.length; i++) {
      if (existingSummaryData[i][statusColumnIndex] === "4- Hold") {
        holdItems.push(existingSummaryData[i]);
      }
    }
    
    const today = new Date();
    const dateString = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
    
    // Export the existing sheet to Google Drive
    try {
      // Create a copy of the spreadsheet with just this sheet
      const tempSpreadsheet = SpreadsheetApp.create(`${summarySheetName} ${dateString}`);
      const tempSheet = tempSpreadsheet.getActiveSheet();
      
      // Copy data from the existing summary sheet to the temp sheet
      const summaryData = existingSummarySheet.getDataRange().getValues();
      tempSheet.getRange(1, 1, summaryData.length, summaryData[0].length).setValues(summaryData);
      
      // Get the Google Drive folder or create one if it doesn't exist
      const folderName = "Confirmed Summary Archives";
      let folder;
      const folderIterator = DriveApp.getFoldersByName(folderName);
      
      if (folderIterator.hasNext()) {
        folder = folderIterator.next();
      } else {
        folder = DriveApp.createFolder(folderName);
      }
      
      // Move the file to the folder
      const file = DriveApp.getFileById(tempSpreadsheet.getId());
      folder.addFile(file);
      DriveApp.getRootFolder().removeFile(file);
      
      // Delete the existing sheet from the current spreadsheet
      spreadsheet.deleteSheet(existingSummarySheet);
      
    } catch (error) {
      SpreadsheetApp.getUi().alert('Error saving the old sheet: ' + error.toString());
    }
  }

  // Create a new sheet for the summary
  let summarySheet = spreadsheet.insertSheet(summarySheetName);

  const currentDate = new Date();
  const previousMonth = new Date(currentDate.getFullYear(), currentDate.getMonth() - 1, 1);
  const previousMonthName = previousMonth.toLocaleDateString('en-US', { month: 'long' });



  // Set headers for the summary sheet
  const summaryHeaders = ['PROJECT', 'HOURS', 'CHARGE', 'DESIGNER', 'STATUS', 'COMMENT', 'SUBMITTED BY', 'MONTH'];
  summarySheet.appendRow(summaryHeaders);

  const validationRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(statusOptions)
    .setAllowInvalid(false)
    .build();

  // Prepare data for the 'Confirmed Summary' sheet
  const summaryData = [];
  for (const [project, info] of Object.entries(projectData)) {
    summaryData.push([
      project,
      info.totalHours.toFixed(2),
      Utilities.formatString("$%.2f", info.totalCharge),
      info.designer,
      statusOptions[0], // Default
      "", // Comment
      "", // Submitted by
      previousMonthName
    ]);
  }

  // Add the summary data rows
  if (summaryData.length > 0) {
    summarySheet.getRange(2, 1, summaryData.length, summaryData[0].length).setValues(summaryData);
  }
  
  // Add any hold items that we saved from the previous sheet
  if (holdItems.length > 0) {
    const startRow = summarySheet.getLastRow() + 1;
    summarySheet.getRange(startRow, 1, holdItems.length, holdItems[0].length).setValues(holdItems);
  }

  // Apply data validation to status column
  const lastSummaryRow = summarySheet.getLastRow();
  if (lastSummaryRow > 1) { // Make sure there's data to apply validation to
    const statusRange = summarySheet.getRange(2, 5, lastSummaryRow - 1);
    statusRange.setDataValidation(validationRule);
  }

  // Set column widths
  summarySheet.setColumnWidth(1, 300); // PROJECT
  summarySheet.setColumnWidth(2, 100); // TOTAL HOURS
  summarySheet.setColumnWidth(3, 100); // TOTAL CHARGE
  summarySheet.setColumnWidth(4, 100); // DESIGNER
  summarySheet.setColumnWidth(5, 200); // STATUS (wide enough for "5- Ready to Post (Complete)")
  summarySheet.setColumnWidth(6, 200); // COMMENT
  summarySheet.setColumnWidth(7, 150); // SUBMITTED BY

  // Format headers
  const headerRange = summarySheet.getRange(1, 1, 1, summaryHeaders.length);
  headerRange.setBackground('#e8e8e6')             
            .setFontWeight('bold');

  // Format data if there are rows
  if (lastSummaryRow > 1) {
    const dataRange = summarySheet.getRange(2, 1, lastSummaryRow - 1, summaryHeaders.length);
    dataRange.setHorizontalAlignment('left')
            .setVerticalAlignment('middle');
            
    // Format number columns
    summarySheet.getRange(2, 2, lastSummaryRow - 1, 1).setNumberFormat('0.00'); // HOURS
    summarySheet.getRange(2, 3, lastSummaryRow - 1, 1).setNumberFormat('$#,##0.00'); // CHARGE
  }

  // Auto-resize rows
  summarySheet.autoResizeRows(1, Math.max(2, lastSummaryRow));

  // Freeze the header row
  summarySheet.setFrozenRows(1);

  // Add conditional formatting for status column if there are rows
  if (lastSummaryRow > 1) {
    const statusColumnRange = summarySheet.getRange(2, 5, lastSummaryRow - 1, 1);
    
    // Pastel colors for each status
    const colorMap = {
      "1- Waiting for Designer": "#fbfbfa", // Light Pink
      "2- Waiting for Follow-up": "#95B0E2", // Light Peach
      "3- Write Off": "#E29598", // Lavender
      "4- Hold": "#E2C595", // Light Cyan
      "5- Ready to Post (Complete)": "#95CEE2", // Pale Green
      "6- Posted": "#95e2bb" // Plum
    };

    if (lastSummaryRow > 1) {
      const sortRange = summarySheet.getRange(2, 1, lastSummaryRow - 1, summaryHeaders.length);
      sortRange.sort({column: 1, ascending: true});
    }

    // Apply conditional formatting rules
    Object.entries(colorMap).forEach(([status, color]) => {
      let rule = SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(status)
        .setBackground(color)
        .setRanges([statusColumnRange])
        .build();
      let rules = summarySheet.getConditionalFormatRules();
      rules.push(rule);
      summarySheet.setConditionalFormatRules(rules);
    });
  }


  // Notify the user of completion
  SpreadsheetApp.getUi().alert('Grouped Data and Confirmed Summary sheets have been created. Items on hold have been preserved.');
}

// =============================================================================
// HELPER FUNCTIONS
// =============================================================================

function cleanColumnName(columnName) {
  if (!columnName) return columnName;
  return columnName.toString().replace(/[«»]/g, '').trim();
}

function getColumnIndex(header, columnName) {
  // Clean both the header and the column name we're looking for
  const cleanedHeaders = header.map(h => cleanColumnName(h));
  const cleanedColumnName = cleanColumnName(columnName);
  
  const index = cleanedHeaders.indexOf(cleanedColumnName);
  if (index === -1) {
    throw new Error(`Column "${cleanedColumnName}" not found`);
  }
  return index;
}


function createMap(data, keyIndex, valueIndex) {
  const map = {};
  data.forEach(row => {
    map[row[keyIndex]] = row[valueIndex];
  });
  return map;
}

function getTotalPrice(header, data) {
  const priceColumnIndex = header.indexOf("PRICE");
  let totalPrice = 0;
  data.forEach((row) => {
    const price = Number.parseFloat(row[priceColumnIndex]);
    if (!isNaN(price)) {
      totalPrice += price;
    }
  });
  return totalPrice;
}

function getTotalHours(header, data) {
  const hoursColumnIndex = header.indexOf("HOURS / TIME");
  let totalHours = 0;
  data.forEach((row) => {
    const hours = Number.parseFloat(row[hoursColumnIndex]);
    if (!isNaN(hours)) {
      totalHours += hours;
    }
  });
  return totalHours;
}

function getUniqueValues(data, columnIndex) {
  const values = data.map((row) => row[columnIndex]);
  return [...new Set(values)];
}

function getEmployeeTotals(header, data) {
  const employeeColumnIndex = getColumnIndex(header, "EMPLOYEE");
  const hoursColumnIndex = getColumnIndex(header, "HOURS / TIME")
  const priceColumnIndex = getColumnIndex(header, "PRICE");

  const employeeTotals = {};

  data.forEach((row) => {
    const employee = row[employeeColumnIndex];
    const hours = Number.parseFloat(row[hoursColumnIndex]);
    const price = Number.parseFloat(row[priceColumnIndex]);
    

    if (!employeeTotals[employee]) {
      employeeTotals[employee] = { hours: 0, price: 0 };
    }

    if (!isNaN(hours)) {
      employeeTotals[employee].hours += hours;
    }

    if (!isNaN(price) && !isNaN(hours)) {
      employeeTotals[employee].price += price;
    }
  });

  return employeeTotals;
}
