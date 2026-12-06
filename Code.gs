const SHEET_UBICACIONES = "Ubicaciones";
const SHEET_REGISTRADOS = "Registrados";
const API_VERSION = 2;

function doGet(e) {
  if (e && e.parameter && e.parameter.accion === "version") {
    return respuestaJSON({ ok: true, apiVersion: API_VERSION });
  }
  return respuestaJSON({ ok: false, error: "La acción solicitada no es válida." });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const data = JSON.parse(e.postData.contents);
    const accion = data.accion; // "registrar", "editar" o "consultar"
    const alumno = (data.alumno || "").trim();
    const padre = (data.padre || "").trim();             // Invitado 1
    const acompanante = (data.acompanante || "").trim(); // Acompañante 2
    const acomp3 = (data.acomp3 || "").trim();           // Acompañante 3 (Gradas)
    const acomp4 = (data.acomp4 || "").trim();           // Acompañante 4 (Gradas)
    const acomp5 = (data.acomp5 || "").trim();           // Acompañante 5 (Gradas)
    const email = (data.email || "").trim();
    const pinIngresado = (data.pin || "").trim();

    if (!alumno) {
      return respuestaJSON({ ok: false, error: "Por favor seleccioná un alumno/a." });
    }
    if (accion !== "registrar" && accion !== "editar" && accion !== "consultar") {
      return respuestaJSON({ ok: false, error: "La acción solicitada no es válida." });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaUbi = ss.getSheetByName(SHEET_UBICACIONES);
    const hojaReg = ss.getSheetByName(SHEET_REGISTRADOS);

    const alumnoNorm = normalizarNombre(alumno);

    // 1. Buscar ubicación asignada al alumno
    const datosUbi = hojaUbi.getDataRange().getValues();
    let ubicacionAsignada = null;

    for (let i = 1; i < datosUbi.length; i++) {
      if (normalizarNombre(datosUbi[i][1]) === alumnoNorm) {
        ubicacionAsignada = String(datosUbi[i][0]).trim();
        break;
      }
    }

    if (!ubicacionAsignada) {
      return respuestaJSON({ ok: false, error: "El alumno seleccionado no figura en el padrón de ubicaciones." });
    }

    // 2. Verificar si el alumno ya tiene un registro previo
    const datosReg = hojaReg.getDataRange().getValues();
    let filaExistente = -1;
    let pinGuardado = "";

    for (let i = 1; i < datosReg.length; i++) {
      if (normalizarNombre(datosReg[i][1]) === alumnoNorm) {
        filaExistente = i + 1;
        pinGuardado = String(datosReg[i][9]).trim(); // Columna J (índice 9) es PIN
        break;
      }
    }

    if (accion === "consultar") {
      if (filaExistente === -1) {
        return respuestaJSON({ ok: false, error: "No se encontró una invitación para este alumno/a." });
      }
      if (pinIngresado !== pinGuardado) {
        return respuestaJSON({ ok: false, error: "El código PIN ingresado es incorrecto." });
      }

      const fila = datosReg[filaExistente - 1];
      return respuestaJSON({
        ok: true,
        alumno: String(fila[1]),
        ubicacion: ubicacionAsignada,
        padre: valorRegistrado(fila[3]),
        acompanante: valorRegistrado(fila[4]),
        acomp3: valorRegistrado(fila[5]),
        acomp4: valorRegistrado(fila[6]),
        acomp5: valorRegistrado(fila[7]),
        email: valorRegistrado(fila[8])
      });
    }

    if (filaExistente !== -1 && accion === "registrar") {
      return respuestaJSON({
        ok: false,
        yaRegistrado: true,
        error: "Este alumno ya tiene un registro activo. Si necesitás corregir un dato, usá la opción 'Modificar Existente' con tu código PIN."
      });
    }

    if (accion === "editar") {
      if (filaExistente === -1) {
        return respuestaJSON({ ok: false, error: "No se encontró un registro previo para este alumno." });
      }
      if (pinIngresado !== pinGuardado) {
        return respuestaJSON({ ok: false, error: "El código PIN ingresado es incorrecto." });
      }
    }

    // 3. PIN y fecha
    const pinFinal = (accion === "editar") ? pinGuardado : String(Math.floor(1000 + Math.random() * 9000));
    const fechaAhora = Utilities.formatDate(new Date(), "America/Argentina/Buenos_Aires", "dd/MM/yyyy HH:mm:ss");

    const invitadosGradas = [acomp3, acomp4, acomp5].filter(Boolean);

    // 4. Envío de correo si corresponde
    let estadoMail = "Sin correo ingresado";
    let mailEnviado = false;

    if (email !== "") {
      if (!validarEmail(email)) {
        estadoMail = "Formato inválido";
      } else {
        try {
          enviarInvitacionMail(email, alumno, padre, acompanante, invitadosGradas, ubicacionAsignada, pinFinal);
          estadoMail = "Enviado OK";
          mailEnviado = true;
        } catch (errMail) {
          estadoMail = "Error al enviar: " + errMail.message;
        }
      }
    }

    // 5. Guardar o sobreescribir fila en Registrados (11 columnas: A a K)
    const filaValores = [
      fechaAhora,
      alumno,
      ubicacionAsignada,
      padre || "No informado",
      acompanante || "No informado",
      acomp3 || "",
      acomp4 || "",
      acomp5 || "",
      email || "No informado",
      pinFinal,
      estadoMail
    ];

    if (filaExistente !== -1) {
      hojaReg.getRange(filaExistente, 1, 1, 11).setValues([filaValores]);
    } else {
      hojaReg.appendRow(filaValores);
    }

    return respuestaJSON({
      ok: true,
      alumno: alumno,
      padre: padre,
      acompanante: acompanante,
      acomp3: acomp3,
      acomp4: acomp4,
      acomp5: acomp5,
      email: email,
      ubicacion: ubicacionAsignada,
      pin: pinFinal,
      mailEnviado: mailEnviado,
      estadoMail: estadoMail
    });

  } catch (err) {
    return respuestaJSON({ ok: false, error: "Error interno del servidor: " + err.message });
  } finally {
    lock.releaseLock();
  }
}

function valorRegistrado(valor) {
  const texto = String(valor || "").trim();
  return texto === "No informado" ? "" : texto;
}

function normalizarNombre(str) {
  return String(str || "")
    .toLowerCase()
    .replace(/,/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function validarEmail(email) {
  const re = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return re.test(email);
}

function enviarInvitacionMail(destinatario, alumno, padre, acompanante, invitadosGradas, ubicacion, pin) {
  const asunto = "Invitación al Acto de Colación Egreso 2026 - " + alumno + " | Colegio San Diego";

  let bloqueAsistentes = "";
  if (padre) bloqueAsistentes += `<p style="margin:6px 0;"><strong>Invitado 1:</strong> ${padre} — <em>${ubicacion}</em></p>`;
  if (acompanante) bloqueAsistentes += `<p style="margin:6px 0;"><strong>Acompañante 2:</strong> ${acompanante} — <em>${ubicacion}</em></p>`;

  if (invitadosGradas.length > 0) {
    bloqueAsistentes += `<div style="margin-top:10px; padding-top:8px; border-top:1px dashed #cbd5e1;">`;
    invitadosGradas.forEach((nom, idx) => {
      bloqueAsistentes += `<p style="margin:5px 0; font-size:14px;"><strong>Acompañante ${idx + 3}:</strong> ${nom} — <span style="color:#92400e; font-weight:600;">Gradas / público en general</span></p>`;
    });
    bloqueAsistentes += `</div>`;
  }

  const htmlBody = `
    <div style="font-family: 'Segoe UI', Arial, sans-serif; max-width: 580px; margin: 0 auto; border: 2px solid #1e3a8a; border-radius: 12px; overflow: hidden; background-color: #ffffff;">
      <div style="background-color: #1e3a8a; color: #ffffff; padding: 22px; text-align: center;">
        <h2 style="margin: 0; font-size: 21px; letter-spacing: 0.4px;">Colegio San Diego</h2>
        <p style="margin: 6px 0 0; font-size: 16px; font-weight: 600;">Invitación al Acto de Colación Egreso 2026</p>
      </div>
      
      <div style="padding: 26px; color: #1f2937; line-height: 1.6;">
        <p style="font-size: 16px; margin-top: 0;">
          Ud. ha sido invitado al <strong>Acto de Colación</strong> del alumno/a:
        </p>
        
        <div style="background-color: #f0f4ff; border-left: 4px solid #1e3a8a; padding: 14px 18px; margin: 16px 0; border-radius: 4px;">
          <div style="font-size: 20px; font-weight: bold; color: #1e3a8a;">${alumno}</div>
          ${bloqueAsistentes}
        </div>

        <table style="width: 100%; border-collapse: collapse; margin: 18px 0; font-size: 15px;">
          <tr>
            <td style="padding: 8px 0; border-bottom: 1px solid #e5e7eb;"><strong>📅 Fecha:</strong></td>
            <td style="padding: 8px 0; border-bottom: 1px solid #e5e7eb; text-align: right;">10 de Diciembre</td>
          </tr>
          <tr>
            <td style="padding: 8px 0; border-bottom: 1px solid #e5e7eb;"><strong>🕔 Horario:</strong></td>
            <td style="padding: 8px 0; border-bottom: 1px solid #e5e7eb; text-align: right;">17:00 Hrs</td>
          </tr>
          <tr>
            <td style="padding: 8px 0; border-bottom: 1px solid #e5e7eb;"><strong>📍 Lugar:</strong></td>
            <td style="padding: 8px 0; border-bottom: 1px solid #e5e7eb; text-align: right; font-size: 16px; font-weight: bold; color: #111827;">
              Instalaciones del Colegio San Diego (Edificio del nivel primario)
            </td>
          </tr>
        </table>

        <div style="background-color: #fef3c7; border: 1px dashed #d97706; border-radius: 8px; padding: 16px; text-align: center; margin: 20px 0;">
          <span style="display: block; font-size: 12px; text-transform: uppercase; color: #92400e; font-weight: bold;">Ubicación Asignada (Invitado 1 y Acompañante 2)</span>
          <span style="display: block; font-size: 22px; font-weight: bold; color: #78350f; margin-top: 4px;">${ubicacion}</span>
          ${invitadosGradas.length > 0 ? `<span style="display: block; font-size: 13px; color: #92400e; margin-top: 8px;">Acompañantes adicionales: <strong>Gradas / público en general</strong></span>` : ""}
        </div>

        <p style="font-size: 14px; color: #4b5563; background: #f9fafb; padding: 12px; border-radius: 6px;">
          ℹ️ <strong>Importante:</strong> Se recomienda ser puntual y asistir con vestimenta adecuada a la ocasión.
        </p>

        <hr style="border: none; border-top: 1px solid #e5e7eb; margin: 22px 0;">
        <p style="font-size: 12px; color: #6b7280; text-align: center; margin: 0;">
          Código PIN de respaldo por si necesitás modificar tus datos en la web: <strong style="color: #111827; font-size: 14px;">${pin}</strong>
        </p>
      </div>
    </div>
  `;

  MailApp.sendEmail({
    to: destinatario,
    subject: asunto,
    htmlBody: htmlBody
  });
}

function respuestaJSON(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}