// ===== FUNCTION 1: Main form handler (receives form data) =====
function doPost(e) {
  try {
    if (!e || !e.parameter) {
      return ContentService
        .createTextOutput(JSON.stringify({ 'result': 'error', 'error': 'No form data received' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = spreadsheet.getActiveSheet();
    if (!sheet) { sheet = spreadsheet.insertSheet('Sheet1'); }
    
    var fullName = e.parameter.fullName || '';
    var email = e.parameter.email || '';
    var phone = e.parameter.phone || '';
    var address = e.parameter.address || '';
    var serviceType = e.parameter.serviceType || '';
    var propertySize = e.parameter.propertySize || '';
    var message = e.parameter.message || '';
    var timestamp = new Date();
    
    Logger.log('=== NEW SUBMISSION ===');
    Logger.log('Name: ' + fullName);
    
    var newRow = [timestamp, fullName, email, phone, address, serviceType, propertySize, message];
    sheet.appendRow(newRow);
    
    // 📧 CALL EMAIL FUNCTIONS HERE
    sendAdminEmail(fullName, email, phone, address, serviceType, propertySize, message, timestamp);
    sendCustomerEmail(fullName, email, timestamp);
    
    return ContentService
      .createTextOutput(JSON.stringify({ 'result': 'success', 'message': 'Data saved successfully' }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    Logger.log('ERROR: ' + error.toString());
    return ContentService
      .createTextOutput(JSON.stringify({ 'result': 'error', 'error': error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
//--Function 2
// ===== SEND EMAIL TO ADMIN =====
function sendAdminEmail(fullName, email, phone, address, serviceType, propertySize, message, timestamp) {
  try {
    var adminEmail = 'info@shinelylimited.com'; // ✅ Your real email
    var subject = '🧹 New Quote Request from ' + fullName + ' - SHINELY';
    
    // ✅ Safety check: Create timestamp if undefined
    if (!timestamp) {
      timestamp = new Date();
      Logger.log('⚠️ Timestamp was undefined, created new one');
    }
    
    // ✅ HTML Email Body
    var htmlBody = `
      <html>
  <body style="margin:0; padding:0; font-family: Arial, sans-serif; color:#333333;">
    <table width="100%" cellpadding="0" cellspacing="0" border="0">
      <tr>
        <td align="center">
          
          <!-- Main Container -->
          <table width="600" cellpadding="0" cellspacing="0" border="0" style="border:1px solid #dddddd;">
            
            <!-- Header -->
            <tr>
              <td align="center" style="background-color:#0066cc; padding:20px;">
                <h1 style="color:#ffffff; margin:0; font-size:24px;">New Quote Request</h1>
                <p style="color:#ffffff; margin:5px 0 0 0;">SHINELY Cleaning Services</p>
              </td>
            </tr>
            
            <!-- Content -->
            <tr>
              <td style="padding:20px; background-color:#f9f9f9;">
                
                <h2 style="color:#0066cc; margin-top:0;">Customer Information</h2>
                
                <table width="100%" cellpadding="0" cellspacing="0" border="0">
                  
                  <tr>
                    <td style="padding:8px; font-weight:bold; border-bottom:1px solid #dddddd;">Name:</td>
                    <td style="padding:8px; border-bottom:1px solid #dddddd;">${fullName}</td>
                  </tr>
                  
                  <tr>
                    <td style="padding:8px; font-weight:bold; border-bottom:1px solid #dddddd;">Email:</td>
                    <td style="padding:8px; border-bottom:1px solid #dddddd;">${email}</td>
                  </tr>
                  
                  <tr>
                    <td style="padding:8px; font-weight:bold; border-bottom:1px solid #dddddd;">Phone:</td>
                    <td style="padding:8px; border-bottom:1px solid #dddddd;">${phone}</td>
                  </tr>
                  
                  <tr>
                    <td style="padding:8px; font-weight:bold; border-bottom:1px solid #dddddd;">Address:</td>
                    <td style="padding:8px; border-bottom:1px solid #dddddd;">${address}</td>
                  </tr>
                  
                  <tr>
                    <td style="padding:8px; font-weight:bold; border-bottom:1px solid #dddddd;">Service:</td>
                    <td style="padding:8px; border-bottom:1px solid #dddddd;">${serviceType}</td>
                  </tr>
                  
                  <tr>
                    <td style="padding:8px; font-weight:bold; border-bottom:1px solid #dddddd;">Property Size:</td>
                    <td style="padding:8px; border-bottom:1px solid #dddddd;">${propertySize || 'Not specified'}</td>
                  </tr>
                  
                  <tr>
                    <td style="padding:8px; font-weight:bold; border-bottom:1px solid #dddddd;">Message:</td>
                    <td style="padding:8px; border-bottom:1px solid #dddddd;">${message || 'None'}</td>
                  </tr>
                  
                  <tr>
                    <td style="padding:8px; font-weight:bold;">Time:</td>
                    <td style="padding:8px;">${timestamp.toLocaleString()}</td>
                  </tr>
                  
                </table>

                <!-- Call to Action -->
                <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:20px;">
                  <tr>
                    <td align="center" style="background-color:#0066cc; color:#ffffff; padding:12px;">
                      Contact customer within 24 hours
                    </td>
                  </tr>
                </table>

              </td>
            </tr>

          </table>

        </td>
      </tr>
    </table>
  </body>
</html>
    `;
    
    // ✅ Plain Text Body
    var plainText = `NEW QUOTE REQUEST - SHINELY\nName: ${fullName}\nEmail: ${email}\nPhone: ${phone}\nService: ${serviceType}\nTime: ${timestamp.toLocaleString()}`;
    
    // ✅ Send Email
    GmailApp.sendEmail(adminEmail, subject, plainText, {
      htmlBody: htmlBody,
      name: 'SHINELY Cleaning Services <info@shinelylimited.com>'
    });
    
    Logger.log('✅ Admin email sent to: ' + adminEmail);
    
  } catch (error) {
    Logger.log('❌ ADMIN EMAIL ERROR: ' + error.toString());
  }
}
//---Function 3
// ===== SEND CONFIRMATION TO CUSTOMER =====
function sendCustomerEmail(fullName, customerEmail, timestamp) {
  try {
    if (!customerEmail || customerEmail === '') return;
    
    var subject = 'Thank You - SHINELY Quote Request';
    
    // ... (htmlBody code) ...
    
    GmailApp.sendEmail(customerEmail, subject, plainText, {
      htmlBody: htmlBody,
      name: 'SHINELY Cleaning Services <info@shinelylimited.com>'  // ✅ Updated
    });
    
    Logger.log('Customer email sent');
  } catch (error) {
    Logger.log('CUSTOMER EMAIL ERROR: ' + error.toString());
  }
}
//--Function 4
function testSenderEmail() {
  var testEmail = 'mustaphahabeeb35@gmail.com'; // ← Your email
  
  GmailApp.sendEmail(
    testEmail,
    '✅ SHINELY Sender Test',
    'Check the "From" field to see your custom sender name.',
    {
      htmlBody: '<h2>✅ Test Email</h2><p>Sender name: <strong>SHINELY Cleaning Services &lt;info@shinelylimited.com&gt;</strong></p><p>If you see this, your setup works!</p>',
      name: 'SHINELY Cleaning Services <info@shinelylimited.com>'
    }
  );
  
  Logger.log('Test email sent with custom sender name');
}

// ===== FUNCTION 4: Setup (RUN THIS ONCE) =====
function setup() {
  try {
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = spreadsheet.getActiveSheet();
    if (!sheet) { sheet = spreadsheet.insertSheet('Sheet1'); }
    
    var headers = ['Timestamp', 'fullName', 'email', 'phone', 'address', 'serviceType', 'propertySize', 'message'];
    var existingHeaders = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    
    if (!existingHeaders[0] || existingHeaders[0] !== 'Timestamp') {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      var headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setFontWeight('bold');
      headerRange.setBackground('#0066cc');
      headerRange.setFontColor('#ffffff');
      headerRange.setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
      sheet.autoResizeColumns(1, headers.length);
      Logger.log('✅ Headers created!');
    }
    
    Logger.log('✅ Setup complete!');
    SpreadsheetApp.getUi().alert('✅ Setup Complete!\n\nYour Google Sheet is ready.\n\nNext: Deploy as Web App → Set "Who has access" = Anyone');
    
  } catch (error) {
    Logger.log('❌ Setup Error: ' + error.toString());
    SpreadsheetApp.getUi().alert('❌ Setup Failed: ' + error.toString());
    throw error;
  }
}
