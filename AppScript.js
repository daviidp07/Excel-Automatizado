function onEdit(e) {

  const rangoEdit = e.range;
  let hoja = rangoEdit.getSheet();
  let hojaActiva = SpreadsheetApp.getActiveSheet();
  let nombreHoja = hojaActiva.getName;

  const rowEdit = rangoEdit.getRow();
  const columnEdit = rangoEdit.getColumn();

  if (columnEdit === 8 || nombreHoja === "OCTUBRE 2025") {

    const estadoEdit = rangoEdit.getValue();
    const correo = hoja.getRange("C" + rowEdit).getValue(); //el getValue funciona solo con strings no puede ser contacto en excel
    const nombreDocumento = hoja.getRange("E" + rowEdit).getValue();

    const asunto = "Novedad Radicador de Cuentas OAPI - Cambio de Estado: " + estadoEdit;
    let cuerpoHtml = "El estado del documento (<b>" + nombreDocumento + "</b>) ha sido actualizado a: <b>" + estadoEdit + "</b> <br>" + "Enlace al documento: https://docs.google.com/spreadsheets/d/19k5IyV-nM0ppD16SFBdRm-nXP3Z0XiAcnDLoJl1vuw0/edit?usp=sharing <br>" + "Si tiene alguna inquietud comuniquese directamente con el abogado de revision";

    // try envio de correo
    try {
      MailApp.sendEmail({ 
        to: correo, 
        subject: asunto, 
        htmlBody: cuerpoHtml
    });
    } catch (err) {
      MailApp.sendEmail("johana.alvarez@gestiondelriesgo.gov.co", "prueba", "fallo en alguno de los 3 campos del send mail" + correo);
    }
  }
}