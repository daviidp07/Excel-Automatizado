function onEditHandler(e) {
  if (!e) {
    Logger.log("error script ejecutado sin evento");
    return;
  }

  // verificacion de spreadSheet
  let hoja;
  try {
    hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("RADICADOR");
  } 
  catch (err) {
    // Enviar error como correo
    try {
      MailApp.sendEmail("daviidap07@gmail.com", "ERROR No se pudo obtener la hoja", "hh"
      );
    } 
    catch (sendErr) {
      Logger.log("ERROR al enviar correo de error: ");
    }
    return;
  }

  const celdaEditada = hoja.getRange("G2")

  const estado = celdaEditada.getValue();
  const nombreDocumento = hoja.getRange("C3").getValue();

  const correo = hoja.getRange("B2").getValue();
  const asunto = "asunto prueba"
  const cuerpo = "cuerpo prueba"

  // try envio de correo
  try {
    MailApp.sendEmail(correo, asunto, cuerpo);
  } catch (err) {
    MailApp.sendEmail("daviidap07@gmail.com", "prueba", "fallo en alguno de los 3 campos del send mail");
  }
}