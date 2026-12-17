#Requires AutoHotkey v2.0
#SingleInstance Force

CoordMode("Mouse", "Screen")
SendMode("Input")

global FilePath := ""
global LogFile := A_ScriptDir "\moverPostes01.log"
global Running := false
global Paused := false
global Cancelled := false

F2:: {
    RunProcess()
}

F3:: {
    TestOnePole()
}

Pause:: {
    global Running, Paused
    if (Running)
        Paused := !Paused
}

Esc:: {
    global Running, Paused, Cancelled
    if (Running) {
        Cancelled := true
        Paused := false
    }
}

RunProcess() {
    global FilePath, LogFile, Running, Paused, Cancelled

    if (Running) {
        MsgBox("El proceso ya está ejecutándose.", "Mover postes", "Icon!")
        return
    }

    errorMessage := ""
    csvContent := ReadCsvFile(&errorMessage)
    if (errorMessage != "") {
        MsgBox(errorMessage, "Mover postes", "Iconx")
        return
    }

    kmlFolder := A_MyDocuments
    csvData := LoadCsvEntries(csvContent)
    csvEntries := csvData["Entries"]
    invalidRowCount := csvData["InvalidRows"]
    missingIdCount := csvData["MissingIds"]
    duplicateIdCount := csvData["DuplicateIds"]
    logWriteFailed := csvData["LogWriteFailed"]

    if (csvEntries.Count = 0) {
        MsgBox("El CSV no contiene IDs válidos para buscar.", "Mover postes", "Icon!")
        return
    }

    handledIds := Map()
    seenScreenIds := Map()
    repeatedMapCount := 0
    unchangedIdCount := 0
    previousIdKey := ""
    unmatchedMapCount := 0
    moveZeroCount := 0
    missingKmlCount := 0
    sequenceCount := 0
    copyError := ""
    stopReason := ""
    Running := true
    Paused := false
    Cancelled := false

    Click(319, 257) ; Selecciona el poste inicial antes de leer su ID.
    Sleep(800)

    while (!Cancelled) {
        while (Paused && !Cancelled)
            Sleep(100)
        if (Cancelled) {
            stopReason := "Cancelado por el usuario."
            break
        }

        currentId := ReadSelectedId(&copyError)
        if (copyError != "") {
            stopReason := copyError
            if (!LogResult("ERROR-COPIA-ID", "", "", copyError))
                logWriteFailed := true
            break
        }

        idKey := NormalizeId(currentId)
        if (!LogResult("ID-COPIADO", "", currentId, "Comprobando el CSV"))
            logWriteFailed := true
        if (previousIdKey = idKey)
            unchangedIdCount += 1
        else
            unchangedIdCount := 0
        previousIdKey := idKey

        if (unchangedIdCount >= 2) {
            stopReason := "La selección no cambió después de varias flechas abajo; se detuvo para evitar un ciclo."
            if (!LogResult("RECORRIDO-DETENIDO", "", currentId, stopReason))
                logWriteFailed := true
            break
        }

        if (seenScreenIds.Has(idKey)) {
            repeatedMapCount += 1
            if (!LogResult("ID-REPETIDO-OMITIDO", "", currentId, "Se avanza al siguiente poste"))
                logWriteFailed := true
            if (handledIds.Count >= csvEntries.Count) {
                stopReason := "Se completaron todos los IDs del CSV."
                break
            }
            MoveToNextPole()
            continue
        }
        seenScreenIds[idKey] := true

        if (!csvEntries.Has(idKey)) {
            unmatchedMapCount += 1
            if (!LogResult("ID-NO-EN-CSV", "", currentId, "Se avanza al siguiente poste"))
                logWriteFailed := true
            MoveToNextPole()
            continue
        }

        entry := csvEntries[idKey]
        handledIds[idKey] := true

        if (entry["Move"] = "0") {
            moveZeroCount += 1
            if (!LogResult("MOVE-0-OMITIDO", entry["Row"], currentId, "Se avanza al siguiente poste"))
                logWriteFailed := true
            if (handledIds.Count >= csvEntries.Count) {
                stopReason := "Se completaron todos los IDs del CSV."
                break
            }
            MoveToNextPole()
            continue
        }

        kmlName := BuildKmlName(entry["Line"])
        kmlPath := kmlFolder "\" kmlName
        if (!FileExist(kmlPath)) {
            missingKmlCount += 1
            if (!LogResult("KML-NO-ENCONTRADO", entry["Row"], currentId, kmlPath))
                logWriteFailed := true
            if (handledIds.Count >= csvEntries.Count) {
                stopReason := "Se revisaron todos los IDs del CSV; quedó al menos un KML pendiente."
                break
            }
            MoveToNextPole()
            continue
        }

        ToolTip("ID encontrado: " currentId " - Cargando " kmlName)
        ExecuteMove(kmlPath)
        sequenceCount += 1
        if (!LogResult("SECUENCIA-ENVIADA", entry["Row"], currentId, kmlPath))
            logWriteFailed := true
        ToolTip()
        if (handledIds.Count >= csvEntries.Count) {
            stopReason := "Se completaron todos los IDs del CSV."
            break
        }
    }

    Running := false
    ToolTip()

    pendingIds := ""
    for idKey, entry in csvEntries {
        if (!handledIds.Has(idKey))
            pendingIds .= (pendingIds = "" ? "" : ", ") entry["ID"]
    }

    summary := "IDs válidos en CSV: " csvEntries.Count "`n"
             . "IDs resueltos: " handledIds.Count "`n"
             . "Secuencias de clics enviadas: " sequenceCount "`n"
             . "Postes de pantalla no encontrados en CSV: " unmatchedMapCount "`n"
             . "IDs repetidos omitidos: " repeatedMapCount "`n"
             . "Omitidos por Move=0: " moveZeroCount "`n"
             . "KML no encontrados: " missingKmlCount "`n"
             . "IDs vacíos omitidos: " missingIdCount "`n"
             . "Filas inválidas: " invalidRowCount "`n"
             . "IDs duplicados: " duplicateIdCount

    if (pendingIds != "")
        summary .= "`nIDs del CSV pendientes: " pendingIds
    if (stopReason != "")
        summary .= "`nMotivo de detención: " stopReason
    if (logWriteFailed)
        summary .= "`nNo se pudo escribir todo el registro: " LogFile
    else
        summary .= "`nRegistro: " LogFile

    if (missingKmlCount > 0 || invalidRowCount > 0 || pendingIds != "" || logWriteFailed)
        MsgBox(summary, "Proceso terminado con observaciones", "Icon!")
    else
        MsgBox(summary, Cancelled ? "Proceso cancelado" : "Proceso terminado", "Iconi")

    ExitApp()
}

TestOnePole() {
    global FilePath, Running

    if (Running) {
        MsgBox("El proceso ya está ejecutándose.", "Prueba", "Icon!")
        return
    }

    if (MsgBox("La prueba seleccionará el poste y copiará su ID, pero no cargará ni moverá el KML.`n`nDeja al frente la aplicación y el poste que quieras probar. ¿Continuar?",
        "Prueba de un poste", "YesNo Icon?") != "Yes")
        return

    errorMessage := ""
    csvContent := ReadCsvFile(&errorMessage)
    if (errorMessage != "") {
        MsgBox(errorMessage, "Prueba", "Iconx")
        return
    }

    kmlFolder := A_MyDocuments
    csvData := LoadCsvEntries(csvContent)
    csvEntries := csvData["Entries"]
    if (csvEntries.Count = 0) {
        MsgBox("El CSV no contiene IDs válidos para buscar.", "Prueba", "Icon!")
        return
    }

    Click(319, 257) ; Selecciona el poste actual para la prueba.
    Sleep(800)
    copyError := ""
    currentId := ReadSelectedId(&copyError)
    if (copyError != "") {
        LogResult("PRUEBA-ERROR-COPIA-ID", "", "", copyError)
        MsgBox(copyError, "Prueba", "Iconx")
        return
    }

    idKey := NormalizeId(currentId)
    if (!csvEntries.Has(idKey)) {
        LogResult("PRUEBA-ID-NO-EN-CSV", "", currentId, "No se realizó ningún movimiento")
        MsgBox("ID copiado: " currentId "`nNo se encontró en el CSV. No se movió ningún poste.",
            "Resultado de prueba", "Icon!")
        return
    }

    entry := csvEntries[idKey]
    if (entry["Move"] = "0") {
        LogResult("PRUEBA-MOVE-0", entry["Row"], currentId, "No se realizó ningún movimiento")
        MsgBox("ID copiado: " currentId "`nCoincidencia encontrada; Move=0.`nNo se movió ningún poste.",
            "Resultado de prueba", "Iconi")
        return
    }

    kmlName := BuildKmlName(entry["Line"])
    kmlPath := kmlFolder "\" kmlName
    if (!FileExist(kmlPath)) {
        LogResult("PRUEBA-KML-NO-ENCONTRADO", entry["Row"], currentId, kmlPath)
        MsgBox("ID copiado: " currentId "`nMove=1.`nNo existe el KML esperado:`n" kmlPath "`nNo se movió ningún poste.",
            "Resultado de prueba", "Icon!")
        return
    }

    LogResult("PRUEBA-LISTA", entry["Row"], currentId, "Move=1; KML=" kmlPath "; no se ejecutó el movimiento")
    MsgBox("ID copiado: " currentId "`nMove=1.`nKML encontrado:`n" kmlPath "`n`nPrueba correcta. No se cargó ni movió el poste.",
        "Resultado de prueba", "Iconi")
}

ReadCsvFile(&errorMessage) {
    global FilePath

    selectedFile := FileSelect("3", A_Desktop, "Selecciona el archivo CSV para este proceso", "CSV (*.csv)")
    if (selectedFile = "") {
        errorMessage := "No se seleccionó ningún archivo CSV."
        return ""
    }
    FilePath := selectedFile

    try {
        return FileRead(FilePath)
    } catch OSError as err {
        errorMessage := "No se pudo leer el archivo:`n" FilePath "`n`n" err.Message
        return ""
    }
}

LoadCsvEntries(csvContent) {
    entries := Map()
    invalidRows := 0
    missingIds := 0
    duplicateIds := 0
    logWriteFailed := false
    rows := StrSplit(csvContent, "`n", "`r")

    for rowNumber, rowText in rows {
        if (rowNumber = 1 || Trim(rowText) = "")
            continue

        columns := ParseCsvLine(rowText)
        if (columns.Length < 3) {
            invalidRows += 1
            if (!LogResult("FILA-INVALIDA", rowNumber, "", "Se esperaban al menos 3 columnas"))
                logWriteFailed := true
            continue
        }

        id := Trim(columns[1])
        move := Trim(columns[2])
        line := Trim(columns[3])

        if (id = "") {
            missingIds += 1
            if (!LogResult("ID-AUSENTE-OMITIDO", rowNumber, id, ""))
                logWriteFailed := true
            continue
        }

        if ((move != "0" && move != "1") || (move = "1" && line = "")) {
            invalidRows += 1
            if (!LogResult("FILA-INVALIDA", rowNumber, id, "Move debe ser 0 o 1; Line es obligatoria con Move=1"))
                logWriteFailed := true
            continue
        }

        idKey := NormalizeId(id)
        if (entries.Has(idKey)) {
            duplicateIds += 1
            if (!LogResult("ID-DUPLICADO", rowNumber, id, "Se usará la primera fila coincidente"))
                logWriteFailed := true
            continue
        }

        entries[idKey] := Map("ID", id, "Move", move, "Line", line, "Row", rowNumber)
    }

    return Map("Entries", entries, "InvalidRows", invalidRows, "MissingIds", missingIds,
               "DuplicateIds", duplicateIds, "LogWriteFailed", logWriteFailed)
}

NormalizeId(id) {
    id := Trim(id)
    id := StrReplace(id, "`r")
    id := StrReplace(id, "`n")
    id := Trim(id, " `t" Chr(34))
    return StrUpper(id)
}

BuildKmlName(lineValue) {
    lineValue := Trim(lineValue)
    if (RegExMatch(lineValue, "i)\.kml$"))
        return lineValue
    return "MP " lineValue ".kml"
}

ReadSelectedId(&errorMessage) {
    A_Clipboard := ""
    Click(1612, 544, "Left", 3) ; Selecciona el ID con tres clics antes de copiarlo.
    Sleep(500)
    SendEvent("^c")

    if (!ClipWait(2)) {
        errorMessage := "No se pudo copiar el ID desde (1612,544)."
        return ""
    }

    id := Trim(A_Clipboard)
    if (id = "")
        errorMessage := "El ID copiado está vacío."
    return id
}

MoveToNextPole() {
    Click(319, 257) ; Vuelve al selector de postes antes de avanzar.
    Sleep(300)
    Send("{Down}")
    Sleep(800)
}

ExecuteMove(kmlPath) {
    SplitPath(kmlPath, &kmlName)
    Click(160, 182) ; Selecciona el poste en el mapa.
    Sleep(2000)
    Click(315, 377) ; Abre la opción para agregar una ruta.
    Sleep(1000)
    Click(1385, 590) ; Abre el menú Archivo.
    Sleep(3000)
    Click(1395, 630) ; Elige Abrir en el menú Archivo.
    Sleep(3000)
    Click(1105, 649) ; Abre la ubicación Documentos en el selector de archivos.
    Sleep(3000)
    Click(1411, 840) ; Enfoca el campo Nombre del selector de archivos.
    Sleep(3000)

    Send("^a") ; Reemplaza cualquier nombre anterior que quede en el campo.
    Sleep(300)
    SendText(kmlName) ; Escribe solo el nombre del KML en la carpeta Documentos.
    Sleep(3000)
    Send("{Enter}")
    Sleep(2000)

    Click(1397, 625) ; Carga la ruta seleccionada.
    Sleep(2000)

    Click(556, 304) ; Mueve el poste con trazo.
    Sleep(2000)
    Click(345, 966) ; Limpia el trazo.
    Sleep(2000)
    Click(302, 313) ; Activa el modo de selección.
    Sleep(2000)
    Click(70, 266) ; Selecciona el poste para avanzar.
    Sleep(2000)
    Send("{Down}") ; Pasa al siguiente poste.
    Sleep(2000)
}

ParseCsvLine(line) {
    fields := []
    value := ""
    inQuotes := false
    position := 1
    lineLength := StrLen(line)
    quote := Chr(34)

    while (position <= lineLength) {
        character := SubStr(line, position, 1)

        if (character = quote) {
            if (inQuotes && SubStr(line, position + 1, 1) = quote) {
                value .= quote
                position += 1
            } else {
                inQuotes := !inQuotes
            }
        } else if (character = "," && !inQuotes) {
            fields.Push(Trim(value))
            value := ""
        } else {
            value .= character
        }

        position += 1
    }

    fields.Push(Trim(value))
    return fields
}

LogResult(status, rowNumber, id, details) {
    global LogFile
    timestamp := FormatTime(, "yyyy-MM-dd HH:mm:ss")
    logLine := timestamp " | " status " | Fila=" rowNumber " | ID=" id " | " details "`r`n"

    try {
        FileAppend(logLine, LogFile, "UTF-8")
        return true
    } catch OSError {
        return false
    }
}
