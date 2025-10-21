// Google Apps Script for Mystery Shopper Form Submissions
// This script should be pasted into Google Apps Script Editor

const sheetName = "Sheet1";
const scriptProp = PropertiesService.getScriptProperties();

function initialSetup() {
  const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  scriptProp.setProperty("key", activeSpreadsheet.getId());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const doc = SpreadsheetApp.openById(scriptProp.getProperty("key"));
    const sheet = doc.getSheetByName(sheetName);

    const headers = sheet
      .getRange(1, 1, 1, sheet.getLastColumn())
      .getValues()[0];
    const nextRow = sheet.getLastRow() + 1;

    // Create formatted address field
    const firstName = e.parameter.firstName || "";
    const lastName = e.parameter.lastName || "";
    const streetAddress = e.parameter.streetAddress || "";
    const city = e.parameter.city || "";
    const state = e.parameter.state || "";
    const zip = e.parameter.zip || "";
    const email = e.parameter.email || "";
    const phone = e.parameter.phone || "";

    const formattedAddress = `${firstName.toUpperCase()} ${lastName.toUpperCase()}
${streetAddress.toUpperCase()}
${city.toUpperCase()}, ${state.toUpperCase()}, ${zip.toUpperCase()}
${email.toUpperCase()}
${phone.toUpperCase()}
================`;

    const newRow = headers.map(function (header) {
      if (header === "timestamp") {
        return new Date();
      } else if (header === "formattedAddress") {
        return formattedAddress;
      } else {
        return e.parameter[header];
      }
    });

    sheet.getRange(nextRow, 1, 1, newRow.length).setValues([newRow]);

    // Create form data object for Telegram notification
    const formData = {
      timestamp: new Date(),
      firstName: e.parameter.firstName,
      lastName: e.parameter.lastName,
      email: e.parameter.email,
      phone: e.parameter.phone,
      streetAddress: e.parameter.streetAddress,
      city: e.parameter.city,
      state: e.parameter.state,
      zip: e.parameter.zip,
      age: e.parameter.age,
      experience: e.parameter.experience,
      availability: e.parameter.availability,
      transportation: e.parameter.transportation,
      referralSource: e.parameter.referralSource,
      motivation: e.parameter.motivation,
      formattedAddress: formattedAddress,
    };

    // Send Telegram notification
    //sendTelegramNotification(formData);

    return ContentService.createTextOutput(
      JSON.stringify({
        result: "success",
        row: nextRow,
        message: "Application submitted successfully!",
      })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error("Error in doPost:", error);

    return ContentService.createTextOutput(
      JSON.stringify({
        result: "error",
        error: error.toString(),
        message:
          "There was an error submitting your application. Please try again.",
      })
    ).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// Optional: Send Telegram notification
function sendTelegramNotification(data) {
  try {
    const botToken = "YOUR_BOT_TOKEN_HERE"; // Replace with your bot token from @BotFather
    const chatId = "YOUR_CHAT_ID_HERE"; // Replace with your chat ID

    // Skip Telegram notification if tokens are not configured
    if (botToken === "YOUR_BOT_TOKEN_HERE" || chatId === "YOUR_CHAT_ID_HERE") {
      console.log("Telegram notification skipped - tokens not configured");
      return;
    }

    const message = `🔔 *New Mystery Shopper Application*

${data.formattedAddress}

⏰ *Submitted:* ${data.timestamp}`;

    const telegramUrl = `https://api.telegram.org/bot${botToken}/sendMessage`;

    const payload = {
      chat_id: chatId,
      text: message,
      parse_mode: "Markdown",
    };

    const response = UrlFetchApp.fetch(telegramUrl, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      payload: JSON.stringify(payload),
    });

    const result = JSON.parse(response.getContentText());
    if (!result.ok) {
      console.error("Telegram notification failed:", result.description);
    } else {
      console.log("Telegram notification sent successfully");
    }
  } catch (error) {
    console.error("Error sending Telegram notification:", error);
    // Don't throw the error - we don't want Telegram issues to break form submission
  }
}
