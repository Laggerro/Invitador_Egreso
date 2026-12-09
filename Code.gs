const SHEET_UBICACIONES = "Ubicaciones";
const SHEET_REGISTRADOS = "Registrados";
const SHEET_ACREDITACIONES = "Acreditaciones";
const API_VERSION = 4;
const QR_TOKEN_COLUMN = 12;
const CHECKIN_START_COLUMN = 13;
const ATTENDEE_COLUMNS = [3, 4, 5, 6, 7];
const ATTENDANCE_HEADERS = [
  "Token QR",
  "Ingreso Acompañante 1",
  "Ingreso Acompañante 2",
  "Ingreso Acompañante 3",
  "Ingreso Acompañante 4",
  "Ingreso Acompañante 5"
];
const MANUAL_HEADERS = ["Fecha de ingreso", "Alumno/a", "Invitado/a", "Tipo", "Usuario"];

function doGet(e) {
  if (e && e.parameter && e.parameter.accion === "version") {
    return respuestaJSON({ ok: true, apiVersion: API_VERSION });
  }
  return respuestaJSON({ ok: false, error: "La acción solicitada no es válida." });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return respuestaJSON({ ok: false, error: "El sistema está ocupado. Intentá nuevamente en unos segundos." });
  }

  try {
    const data = JSON.parse(e.postData.contents);
    const accion = data.accion;
    if (accion === "login") return iniciarSesionAcreditacion(data);
    if (accion === "logout") return cerrarSesionAcreditacion(data);
    if (esAccionAcreditacion(accion)) {
      const usuario = obtenerUsuarioSesion(data.sesion);
      if (!usuario) return respuestaJSON({ ok: false, error: "La sesión venció. Iniciá sesión nuevamente." });
      return procesarAccionAcreditacion(data, usuario);
    }

    return procesarInvitacion(data);
  } catch (err) {
    return respuestaJSON({ ok: false, error: "Error interno del servidor: " + err.message });
  } finally {
    lock.releaseLock();
  }
}

function procesarInvitacion(data) {
    const accion = data.accion; // "registrar", "editar" o "consultar"
    const alumno = (data.alumno || "").trim();
    const padre = (data.padre || "").trim();             // Acompañante 1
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
    if (!hojaUbi || !hojaReg) {
      return respuestaJSON({ ok: false, error: "No se encontraron las hojas necesarias en la planilla." });
    }
    asegurarColumnasAcreditacion(hojaReg);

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
      const qrToken = asegurarTokenQR(hojaReg, filaExistente, fila);
      return respuestaJSON({
        ok: true,
        alumno: String(fila[1]),
        ubicacion: ubicacionAsignada,
        padre: valorRegistrado(fila[3]),
        acompanante: valorRegistrado(fila[4]),
        acomp3: valorRegistrado(fila[5]),
        acomp4: valorRegistrado(fila[6]),
        acomp5: valorRegistrado(fila[7]),
        email: valorRegistrado(fila[8]),
        qrToken: qrToken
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
    const nombresInvitados = [padre, acompanante, acomp3, acomp4, acomp5];
    const filaAnterior = filaExistente === -1 ? null : datosReg[filaExistente - 1];
    const qrToken = filaAnterior
      ? asegurarTokenQR(hojaReg, filaExistente, filaAnterior)
      : generarTokenQR();
    const ingresosPrevios = nombresInvitados.map((nombre, indice) => {
      if (!filaAnterior || !nombre) return "";
      const nombreAnterior = valorRegistrado(filaAnterior[ATTENDEE_COLUMNS[indice]]);
      return normalizarNombre(nombreAnterior) === normalizarNombre(nombre)
        ? (filaAnterior[CHECKIN_START_COLUMN - 1 + indice] || "")
        : "";
    });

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

    // 5. Guardar la invitación y conservar acreditaciones solo para invitados sin cambios.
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
      estadoMail,
      qrToken,
      ...ingresosPrevios
    ];

    if (filaExistente !== -1) {
      hojaReg.getRange(filaExistente, 1, 1, filaValores.length).setValues([filaValores]);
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
      qrToken: qrToken,
      mailEnviado: mailEnviado,
      estadoMail: estadoMail
    });
}

function esAccionAcreditacion(accion) {
  return ["resumen", "listadoInvitados", "detalleQr", "buscarInvitado", "buscarAlumno", "acreditarGrupo", "acreditarInvitado", "agregarManual"]
    .indexOf(accion) !== -1;
}

function valorRegistrado(valor) {
  const texto = String(valor || "").trim();
  return texto === "No informado" ? "" : texto;
}

function asegurarColumnasAcreditacion(hojaReg) {
  const cantidadNecesaria = QR_TOKEN_COLUMN + ATTENDANCE_HEADERS.length - 1;
  const columnasActuales = hojaReg.getMaxColumns();
  if (columnasActuales < cantidadNecesaria) {
    hojaReg.insertColumnsAfter(columnasActuales, cantidadNecesaria - columnasActuales);
  }

  const rango = hojaReg.getRange(1, QR_TOKEN_COLUMN, 1, ATTENDANCE_HEADERS.length);
  const actuales = rango.getValues()[0].map(valor => String(valor || "").trim());
  const incompatibles = actuales.some((valor, indice) =>
    valor && valor !== ATTENDANCE_HEADERS[indice] && !(indice === 1 && valor === "Ingreso Invitado 1")
  );
  if (incompatibles) {
    throw new Error("Las columnas L a Q de Registrados ya contienen otros datos. Revisá la estructura antes de habilitar la acreditación.");
  }
  rango.setValues([ATTENDANCE_HEADERS]);
}

function generarTokenQR() {
  return Utilities.getUuid().replace(/-/g, "");
}

function asegurarTokenQR(hojaReg, numeroFila, fila) {
  let token = String(fila[QR_TOKEN_COLUMN - 1] || "").trim();
  if (!token) {
    token = generarTokenQR();
    hojaReg.getRange(numeroFila, QR_TOKEN_COLUMN).setValue(token);
  }
  return token;
}

function iniciarSesionAcreditacion(data) {
  const properties = PropertiesService.getScriptProperties();
  const usuarioConfigurado = properties.getProperty("ACREDITACION_USUARIO");
  const passwordConfigurada = properties.getProperty("ACREDITACION_PASSWORD");
  if (!usuarioConfigurado || !passwordConfigurada) {
    return respuestaJSON({
      ok: false,
      error: "Falta configurar ACREDITACION_USUARIO y ACREDITACION_PASSWORD en las propiedades del proyecto de Apps Script."
    });
  }

  const usuario = String(data.usuario || "").trim();
  const password = String(data.password || "");
  if (usuario !== usuarioConfigurado || password !== passwordConfigurada) {
    return respuestaJSON({ ok: false, error: "Usuario o contraseña incorrectos." });
  }

  const sesion = generarTokenQR();
  CacheService.getScriptCache().put("acreditacion:" + sesion, usuario, 21600);
  return respuestaJSON({ ok: true, sesion: sesion, usuario: usuario });
}

function cerrarSesionAcreditacion(data) {
  const sesion = String(data.sesion || "");
  if (sesion) CacheService.getScriptCache().remove("acreditacion:" + sesion);
  return respuestaJSON({ ok: true });
}

function obtenerUsuarioSesion(sesion) {
  if (!sesion) return "";
  return CacheService.getScriptCache().get("acreditacion:" + String(sesion)) || "";
}

function procesarAccionAcreditacion(data, usuario) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaReg = ss.getSheetByName(SHEET_REGISTRADOS);
  const hojaUbi = ss.getSheetByName(SHEET_UBICACIONES);
  if (!hojaReg || !hojaUbi) {
    return respuestaJSON({ ok: false, error: "No se encontraron las hojas necesarias en la planilla." });
  }

  asegurarColumnasAcreditacion(hojaReg);
  switch (data.accion) {
    case "resumen":
      return respuestaJSON(obtenerResumenAcreditacion(ss, hojaReg, hojaUbi));
    case "listadoInvitados":
      return respuestaJSON(obtenerListadoInvitados(hojaReg, hojaUbi));
    case "detalleQr":
      return respuestaJSON(obtenerGrupoPorQR(ss, hojaReg, data.token));
    case "buscarInvitado":
      return respuestaJSON(buscarInvitados(ss, hojaReg, data.texto));
    case "buscarAlumno":
      return respuestaJSON(buscarAlumnosAcreditacion(ss, hojaReg, hojaUbi, data.texto));
    case "acreditarGrupo":
      return respuestaJSON(acreditarGrupo(ss, hojaReg, data.token, data.slots));
    case "acreditarInvitado":
      return respuestaJSON(acreditarInvitado(hojaReg, data.alumno, data.slot));
    case "desacreditarInvitado":
      return respuestaJSON(desacreditarInvitado(hojaReg, data.alumno, data.slot));
    case "agregarManual":
      return respuestaJSON(agregarInvitadoManual(ss, hojaReg, data.alumno, data.nombre, usuario));
    default:
      return respuestaJSON({ ok: false, error: "La acción de acreditación no es válida." });
  }
}

function obtenerResumenAcreditacion(ss, hojaReg, hojaUbi) {
  const registros = hojaReg.getDataRange().getValues();
  const ubicaciones = hojaUbi.getDataRange().getValues();
  const alumnosRegistrados = {};
  const alumnosPadron = [];
  let totalEsperados = 0;
  let invitadosIngresados = 0;
  let alumnosRegistradosSinInvitados = 0;
  const alumnosSinInvitadosAcreditados = [];

  for (let i = 1; i < registros.length; i++) {
    const fila = registros[i];
    const alumno = String(fila[1] || "").trim();
    if (!alumno) continue;
    alumnosRegistrados[normalizarNombre(alumno)] = true;

    const nombres = ATTENDEE_COLUMNS.map(columna => valorRegistrado(fila[columna]));
    const invitados = nombres.filter(Boolean);
    if (invitados.length === 0) alumnosRegistradosSinInvitados++;
    totalEsperados += invitados.length;
    let acreditados = 0;
    nombres.forEach((nombre, indice) => {
      if (nombre && fila[CHECKIN_START_COLUMN - 1 + indice]) {
        invitadosIngresados++;
        acreditados++;
      }
    });
    if (invitados.length > 0 && acreditados === 0) alumnosSinInvitadosAcreditados.push(alumno);
  }

  for (let i = 1; i < ubicaciones.length; i++) {
    const alumno = String(ubicaciones[i][1] || "").trim();
    if (alumno && !alumnosPadron.some(nombre => normalizarNombre(nombre) === normalizarNombre(alumno))) {
      alumnosPadron.push(alumno);
    }
  }

  const alumnosSinInvitacion = alumnosPadron.filter(alumno => !alumnosRegistrados[normalizarNombre(alumno)]);
  const hojaManuales = obtenerHojaAcreditaciones(ss, false);
  const ingresosManuales = hojaManuales && hojaManuales.getLastRow() > 1
    ? hojaManuales.getLastRow() - 1
    : 0;

  return {
    ok: true,
    resumen: {
      esperados: totalEsperados,
      ingresaron: invitadosIngresados + ingresosManuales,
      pendientes: totalEsperados - invitadosIngresados,
      ingresosManuales: ingresosManuales,
      alumnosSinInvitacion: alumnosSinInvitacion.length,
      alumnosRegistradosSinInvitados: alumnosRegistradosSinInvitados,
      alumnosSinInvitadosAcreditados: alumnosSinInvitadosAcreditados.length
    },
    alumnosSinInvitacion: alumnosSinInvitacion,
    alumnosSinInvitadosAcreditados: alumnosSinInvitadosAcreditados,
    alumnos: alumnosPadron
  };
}

function obtenerListadoInvitados(hojaReg, hojaUbi) {
  const ubicaciones = hojaUbi.getDataRange().getValues();
  const ubicacionesPorAlumno = Object.create(null);
  for (let i = 1; i < ubicaciones.length; i++) {
    const alumno = String(ubicaciones[i][1] || "").trim();
    const alumnoNorm = normalizarNombre(alumno);
    if (alumnoNorm && !ubicacionesPorAlumno[alumnoNorm]) {
      ubicacionesPorAlumno[alumnoNorm] = String(ubicaciones[i][0] || "").trim();
    }
  }

  const registros = hojaReg.getDataRange().getValues();
  const alumnosPorNombre = Object.create(null);
  const alumnos = [];
  for (let i = 1; i < registros.length; i++) {
    const fila = registros[i];
    const alumno = String(fila[1] || "").trim();
    if (!alumno) continue;
    const alumnoNorm = normalizarNombre(alumno);

    const invitados = ATTENDEE_COLUMNS.map((columna, slot) => ({
      slot: slot,
      etiqueta: etiquetaInvitado(slot),
      nombre: valorRegistrado(fila[columna])
    })).filter(invitado => invitado.nombre);
    if (invitados.length === 0) continue;

    let grupo = alumnosPorNombre[alumnoNorm];
    if (!grupo) {
      grupo = {
        alumno: alumno,
        ubicacion: String(fila[2] || "").trim() || ubicacionesPorAlumno[alumnoNorm] || "",
        invitados: []
      };
      alumnosPorNombre[alumnoNorm] = grupo;
      alumnos.push(grupo);
    }
    grupo.invitados.push.apply(grupo.invitados, invitados);
  }

  alumnos.sort((a, b) => a.alumno.localeCompare(b.alumno, "es", { sensitivity: "base" }));
  return { ok: true, alumnos: alumnos };
}

function obtenerGrupoPorQR(ss, hojaReg, token) {
  const tokenLimpio = String(token || "").trim();
  if (!/^[a-f0-9]{32}$/i.test(tokenLimpio)) {
    return { ok: false, error: "El código QR no es válido." };
  }

  const filaEncontrada = buscarFilaPorToken(hojaReg, tokenLimpio);
  if (!filaEncontrada) return { ok: false, error: "No se encontró una invitación con ese código QR." };

  const fila = filaEncontrada.valores;
  const invitados = ATTENDEE_COLUMNS.map((columna, slot) => ({
    slot: slot,
    etiqueta: etiquetaInvitado(slot),
    nombre: valorRegistrado(fila[columna]),
    ingresado: Boolean(fila[CHECKIN_START_COLUMN - 1 + slot]),
    fechaIngreso: formatearFechaIngreso(fila[CHECKIN_START_COLUMN - 1 + slot])
  })).filter(invitado => invitado.nombre);

  const hojaManuales = obtenerHojaAcreditaciones(ss, false);
  const manuales = hojaManuales
    ? hojaManuales.getDataRange().getValues().slice(1)
      .filter(registro => normalizarNombre(registro[1]) === normalizarNombre(fila[1]))
      .map(registro => ({ nombre: String(registro[2] || ""), fechaIngreso: formatearFechaIngreso(registro[0]) }))
    : [];

  return {
    ok: true,
    alumno: String(fila[1]),
    ubicacion: String(fila[2] || ""),
    invitados: invitados,
    ingresosManuales: manuales
  };
}

function buscarInvitados(ss, hojaReg, texto) {
  const consulta = normalizarBusqueda(texto);
  if (consulta.length < 2) return { ok: false, error: "Ingresá al menos dos letras del nombre." };

  const registros = hojaReg.getDataRange().getValues();
  const coincidencias = [];
  for (let i = 1; i < registros.length; i++) {
    const fila = registros[i];
    const alumno = String(fila[1] || "").trim();
    if (!alumno) continue;

    ATTENDEE_COLUMNS.forEach((columna, slot) => {
      const nombre = valorRegistrado(fila[columna]);
      if (nombre && normalizarBusqueda(nombre).indexOf(consulta) !== -1) {
        coincidencias.push({
          alumno: alumno,
          nombre: nombre,
          slot: slot,
          etiqueta: etiquetaInvitado(slot),
          ubicacion: String(fila[2] || ""),
          ingresado: Boolean(fila[CHECKIN_START_COLUMN - 1 + slot]),
          fechaIngreso: formatearFechaIngreso(fila[CHECKIN_START_COLUMN - 1 + slot])
        });
      }
    });
  }

  return { ok: true, resultados: coincidencias.slice(0, 100) };
}

function buscarAlumnosAcreditacion(ss, hojaReg, hojaUbi, texto) {
  const consulta = normalizarBusqueda(texto);
  if (consulta.length < 2) return { ok: false, error: "Ingresá al menos dos letras del nombre del alumno/a." };

  const registros = hojaReg.getDataRange().getValues();
  const registrosPorAlumno = {};
  for (let i = 1; i < registros.length; i++) {
    const alumno = String(registros[i][1] || "").trim();
    if (alumno) registrosPorAlumno[normalizarNombre(alumno)] = registros[i];
  }

  const manualesPorAlumno = {};
  const hojaManuales = obtenerHojaAcreditaciones(ss, false);
  if (hojaManuales) {
    const manuales = hojaManuales.getDataRange().getValues();
    for (let i = 1; i < manuales.length; i++) {
      const alumnoNorm = normalizarNombre(manuales[i][1]);
      if (!alumnoNorm) continue;
      if (!manualesPorAlumno[alumnoNorm]) manualesPorAlumno[alumnoNorm] = [];
      manualesPorAlumno[alumnoNorm].push({
        nombre: String(manuales[i][2] || ""),
        fechaIngreso: formatearFechaIngreso(manuales[i][0])
      });
    }
  }

  const alumnos = hojaUbi.getDataRange().getValues();
  const vistos = {};
  const resultados = [];
  for (let i = 1; i < alumnos.length; i++) {
    const alumno = String(alumnos[i][1] || "").trim();
    const alumnoNorm = normalizarNombre(alumno);
    if (!alumno || vistos[alumnoNorm] || normalizarBusqueda(alumno).indexOf(consulta) === -1) continue;
    vistos[alumnoNorm] = true;

    const registro = registrosPorAlumno[alumnoNorm];
    const invitados = registro
      ? ATTENDEE_COLUMNS.map((columna, slot) => ({
          slot: slot,
          nombre: valorRegistrado(registro[columna]),
          etiqueta: etiquetaInvitado(slot),
          ingresado: Boolean(registro[CHECKIN_START_COLUMN - 1 + slot]),
          fechaIngreso: formatearFechaIngreso(registro[CHECKIN_START_COLUMN - 1 + slot])
        })).filter(invitado => invitado.nombre)
      : [];

    resultados.push({
      alumno: alumno,
      ubicacion: registro ? String(registro[2] || "") : String(alumnos[i][2] || ""),
      invitacionRegistrada: Boolean(registro),
      invitados: invitados,
      ingresosManuales: manualesPorAlumno[alumnoNorm] || []
    });
  }

  return { ok: true, resultados: resultados.slice(0, 100), limiteAlcanzado: resultados.length > 100 };
}

function acreditarGrupo(ss, hojaReg, token, slots) {
  const filaEncontrada = buscarFilaPorToken(hojaReg, token);
  if (!filaEncontrada) return { ok: false, error: "No se encontró una invitación con ese código QR." };
  if (!Array.isArray(slots) || slots.length === 0) {
    return { ok: false, error: "Seleccioná al menos un invitado para acreditar." };
  }

  const slotsUnicos = [];
  slots.forEach(slot => {
    const numero = Number(slot);
    if (Number.isInteger(numero) && numero >= 0 && numero < ATTENDEE_COLUMNS.length && slotsUnicos.indexOf(numero) === -1) {
      slotsUnicos.push(numero);
    }
  });
  if (slotsUnicos.length === 0) return { ok: false, error: "La selección de invitados no es válida." };

  const fila = filaEncontrada.valores;
  const ingresos = fila.slice(CHECKIN_START_COLUMN - 1, CHECKIN_START_COLUMN - 1 + ATTENDEE_COLUMNS.length);
  let nuevos = 0;
  slotsUnicos.forEach(slot => {
    const nombre = valorRegistrado(fila[ATTENDEE_COLUMNS[slot]]);
    if (nombre && !ingresos[slot]) {
      ingresos[slot] = new Date();
      nuevos++;
    }
  });

  if (nuevos > 0) {
    hojaReg.getRange(filaEncontrada.numero, CHECKIN_START_COLUMN, 1, ingresos.length).setValues([ingresos]);
  }
  return {
    ok: true,
    nuevos: nuevos,
    grupo: obtenerGrupoPorQR(ss, hojaReg, token)
  };
}

function acreditarInvitado(hojaReg, alumno, slot) {
  const alumnoNorm = normalizarNombre(alumno);
  const numeroSlot = Number(slot);
  if (!alumnoNorm || !Number.isInteger(numeroSlot) || numeroSlot < 0 || numeroSlot >= ATTENDEE_COLUMNS.length) {
    return { ok: false, error: "La selección del invitado no es válida." };
  }

  const registros = hojaReg.getDataRange().getValues();
  for (let i = 1; i < registros.length; i++) {
    if (normalizarNombre(registros[i][1]) !== alumnoNorm) continue;
    const nombre = valorRegistrado(registros[i][ATTENDEE_COLUMNS[numeroSlot]]);
    if (!nombre) return { ok: false, error: "Ese acompañante no figura en la invitación." };
    const actual = registros[i][CHECKIN_START_COLUMN - 1 + numeroSlot];
    if (actual) return { ok: true, yaIngresado: true, nombre: nombre };
    hojaReg.getRange(i + 1, CHECKIN_START_COLUMN + numeroSlot).setValue(new Date());
    return { ok: true, yaIngresado: false, nombre: nombre };
  }
  return { ok: false, error: "No se encontró una invitación para ese alumno/a." };
}

function desacreditarInvitado(hojaReg, alumno, slot) {
  const alumnoNorm = normalizarNombre(alumno);
  const numeroSlot = Number(slot);
  if (!alumnoNorm || !Number.isInteger(numeroSlot) || numeroSlot < 0 || numeroSlot >= ATTENDEE_COLUMNS.length) {
    return { ok: false, error: "La selección del acompañante no es válida." };
  }

  const registros = hojaReg.getDataRange().getValues();
  for (let i = 1; i < registros.length; i++) {
    if (normalizarNombre(registros[i][1]) !== alumnoNorm) continue;
    const nombre = valorRegistrado(registros[i][ATTENDEE_COLUMNS[numeroSlot]]);
    if (!nombre) return { ok: false, error: "Ese acompañante no figura en la invitación." };
    const actual = registros[i][CHECKIN_START_COLUMN - 1 + numeroSlot];
    if (!actual) return { ok: true, yaDesacreditado: true, nombre: nombre };
    hojaReg.getRange(i + 1, CHECKIN_START_COLUMN + numeroSlot).clearContent();
    return { ok: true, yaDesacreditado: false, nombre: nombre };
  }
  return { ok: false, error: "No se encontró una invitación para ese alumno/a." };
}

function agregarInvitadoManual(ss, hojaReg, alumno, nombre, usuario) {
  const alumnoLimpio = String(alumno || "").trim();
  const nombreLimpio = String(nombre || "").trim();
  if (!alumnoLimpio || !nombreLimpio) {
    return { ok: false, error: "Seleccioná el alumno/a e ingresá el nombre de la persona." };
  }

  const ubicaciones = ss.getSheetByName(SHEET_UBICACIONES).getDataRange().getValues();
  const alumnoValido = ubicaciones.slice(1).some(fila => normalizarNombre(fila[1]) === normalizarNombre(alumnoLimpio));
  if (!alumnoValido) return { ok: false, error: "El alumno/a seleccionado no figura en el padrón." };

  const registros = hojaReg.getDataRange().getValues();
  const registroAlumno = registros.slice(1).find(fila => normalizarNombre(fila[1]) === normalizarNombre(alumnoLimpio));
  if (registroAlumno && ATTENDEE_COLUMNS.some(columna => normalizarNombre(valorRegistrado(registroAlumno[columna])) === normalizarNombre(nombreLimpio))) {
    return { ok: false, error: "Esa persona ya figura en la invitación. Buscala por nombre para acreditarla." };
  }

  const hojaManuales = obtenerHojaAcreditaciones(ss, true);
  const manuales = hojaManuales.getDataRange().getValues().slice(1);
  const repetido = manuales.some(fila =>
    normalizarNombre(fila[1]) === normalizarNombre(alumnoLimpio) &&
    normalizarNombre(fila[2]) === normalizarNombre(nombreLimpio)
  );
  if (repetido) return { ok: false, error: "Esa persona ya fue agregada y acreditada para este alumno/a." };

  const fecha = new Date();
  hojaManuales.appendRow([fecha, alumnoLimpio, nombreLimpio, "Manual", usuario]);
  return { ok: true, alumno: alumnoLimpio, nombre: nombreLimpio, fechaIngreso: formatearFechaIngreso(fecha) };
}

function buscarFilaPorToken(hojaReg, token) {
  const tokenLimpio = String(token || "").trim();
  const registros = hojaReg.getDataRange().getValues();
  for (let i = 1; i < registros.length; i++) {
    if (String(registros[i][QR_TOKEN_COLUMN - 1] || "").trim() === tokenLimpio) {
      return { numero: i + 1, valores: registros[i] };
    }
  }
  return null;
}

function obtenerHojaAcreditaciones(ss, crear) {
  let hoja = ss.getSheetByName(SHEET_ACREDITACIONES);
  if (!hoja && crear) hoja = ss.insertSheet(SHEET_ACREDITACIONES);
  if (!hoja) return null;

  if (hoja.getLastRow() === 0) {
    hoja.getRange(1, 1, 1, MANUAL_HEADERS.length).setValues([MANUAL_HEADERS]);
  } else {
    const actuales = hoja.getRange(1, 1, 1, MANUAL_HEADERS.length).getValues()[0]
      .map(valor => String(valor || "").trim());
    const incompatibles = actuales.some((valor, indice) => valor && valor !== MANUAL_HEADERS[indice]);
    if (incompatibles) throw new Error("La hoja Acreditaciones ya existe con encabezados distintos.");
    hoja.getRange(1, 1, 1, MANUAL_HEADERS.length).setValues([MANUAL_HEADERS]);
  }
  return hoja;
}

function etiquetaInvitado(slot) {
  return ["Acompañante 1", "Acompañante 2", "Acompañante 3", "Acompañante 4", "Acompañante 5"][slot];
}

function formatearFechaIngreso(valor) {
  if (!valor) return "";
  if (Object.prototype.toString.call(valor) === "[object Date]") {
    return Utilities.formatDate(valor, "America/Argentina/Buenos_Aires", "dd/MM/yyyy HH:mm:ss");
  }
  return String(valor);
}

function normalizarBusqueda(texto) {
  return normalizarNombre(texto).normalize("NFD").replace(/[\u0300-\u036f]/g, "");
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
  if (padre) bloqueAsistentes += `<p style="margin:6px 0;"><strong>Acompañante 1:</strong> ${padre} — <em>${ubicacion}</em></p>`;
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
            <td style="padding: 8px 0; border-bottom: 1px solid #e5e7eb; text-align: right;">Acreditación 19:45 - Inicio: 20:00 Hrs</td>
          </tr>
          <tr>
            <td style="padding: 8px 0; border-bottom: 1px solid #e5e7eb;"><strong>📍 Lugar:</strong></td>
            <td style="padding: 8px 0; border-bottom: 1px solid #e5e7eb; text-align: right; font-size: 16px; font-weight: bold; color: #111827;">
              Instalaciones del Colegio San Diego (Edificio del nivel primario)
            </td>
          </tr>
        </table>

        <div style="background-color: #fef3c7; border: 1px dashed #d97706; border-radius: 8px; padding: 16px; text-align: center; margin: 20px 0;">
          <span style="display: block; font-size: 12px; text-transform: uppercase; color: #92400e; font-weight: bold;">Ubicación asignada a Acompañantes 1 y 2</span>
          <span style="display: block; font-size: 22px; font-weight: bold; color: #78350f; margin-top: 4px;">${ubicacion}</span>
          ${invitadosGradas.length > 0 ? `<span style="display: block; font-size: 13px; color: #92400e; margin-top: 8px;">Acompañantes adicionales: <strong>Gradas / público en general</strong></span>` : ""}
        </div>

        <p style="font-size: 14px; color: #4b5563; background: #f9fafb; padding: 12px; border-radius: 6px;">
          ℹ️ <strong>Importante:</strong> Se recomienda ser puntual y asistir con vestimenta formal.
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