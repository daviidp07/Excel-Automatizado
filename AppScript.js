function onEdit(e) {
  if (!e) {
    Logger.log("error script ejecutado sin evento");
    return;
  }

  const rangoEdit = e.range;
  let hoja = rangoEdit.getSheet();

  const rowEdit = rangoEdit.getRow();
  const columnEdit = rangoEdit.getColumn();

  if (columnEdit === 7) {

    const estadoEdit = rangoEdit.getValue();
    const correo = hoja.getRange("B" + rowEdit).getValue(); //el getValue funciona solo con strings no puede ser contacto en excel
    const nombreDocumento = hoja.getRange("D" + rowEdit).getValue();

    const asunto = "Novedad Radicador de Cuentas OAPI - Cambio de Estado: " + estadoEdit;
    let cuerpoHtml = "El estado del documento (<b>" + nombreDocumento + "</b>) ha sido actualizado a: <b>" + estadoEdit + "</b> <br>" + "Enlace al documento: https://docs.google.com/spreadsheets/d/1w65NmDdaIh5vOpUAYygL0zwCHvqToVFhRifn_X2M1Zk/edit?usp=sharing";

    // try envio de correo
    try {
      MailApp.sendEmail({ 
        to: correo, 
        subject: asunto, 
        htmlBody: cuerpoHtml
    });
    } catch (err) {
      MailApp.sendEmail("daviidap07@gmail.com", "prueba", "fallo en alguno de los 3 campos del send mail");
    }
  }
}