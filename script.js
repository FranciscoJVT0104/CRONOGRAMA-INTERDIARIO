const ICON_PATHS = {
    zoom: 'img/zoom.png',
    examen: 'img/examen.png',
    gps: 'img/gps.png'
};

const loadedIcons = {};
const isFileProtocol = window.location.protocol === 'file:';
Object.keys(ICON_PATHS).forEach(key => {
    const img = new Image();
    img.onload = () => {
        if (typeof redrawPreviewIfReady === 'function') {
            redrawPreviewIfReady();
        }
    };
    img.onerror = () => {
        if (typeof DEFAULT_ICONS_BASE64 !== 'undefined' && DEFAULT_ICONS_BASE64[key] && img.src !== DEFAULT_ICONS_BASE64[key]) {
            img.src = DEFAULT_ICONS_BASE64[key];
        }
    };
    if (isFileProtocol && typeof DEFAULT_ICONS_BASE64 !== 'undefined' && DEFAULT_ICONS_BASE64[key]) {
        img.src = DEFAULT_ICONS_BASE64[key];
    } else {
        img.src = ICON_PATHS[key];
    }
    loadedIcons[key] = img;
});

let excelData = null;
let bgImage = null;
let bgImageElement = new Image();
let parsedCourses = {};

// Interactive drag state
let interactiveFields = [];
let activeField = null;
let isDraggingPos = false;
let isDraggingWidth = false;
let dragOffsetX = 0;
let dragOffsetY = 0;

const excelUpload = document.getElementById('excelUpload');
const bgUpload = document.getElementById('bgUpload');
const generateBtn = document.getElementById('generateBtn');
const canvasContainer = document.getElementById('canvasContainer');
const previewCanvas = document.getElementById('previewCanvas');
const ctx = previewCanvas.getContext('2d');
const placeholder = document.querySelector('.placeholder-text');

// Funciones de inicialización de fechas
function setInitialDates() {
    const today = new Date();
    // Iniciar desde hoy
    const firstDay = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    // Fin a 30 días
    const lastDay = new Date(today.getFullYear(), today.getMonth(), today.getDate() + 30);
    
    const formatDate = (date) => {
        let d = new Date(date);
        let month = '' + (d.getMonth() + 1);
        let day = '' + d.getDate();
        let year = d.getFullYear();

        if (month.length < 2) month = '0' + month;
        if (day.length < 2) day = '0' + day;

        return [year, month, day].join('-');
    };
    
    document.getElementById('fechaInicio').value = formatDate(firstDay);
    document.getElementById('fechaFin').value = formatDate(lastDay);
}
setInitialDates();

excelUpload.addEventListener('change', handleExcelUpload);
bgUpload.addEventListener('change', handleBgUpload);

const settingsInputs = document.querySelectorAll('input, select');
settingsInputs.forEach(input => {
    if (input.closest('#notePropertiesPanel')) return;
    input.addEventListener('input', () => {
        if (Object.keys(parsedCourses).length > 0 && bgImageElement.src) {
            const firstCourseId = Object.keys(parsedCourses)[0];
            drawPreview(parsedCourses[firstCourseId]);
        }
    });
});

function checkReady() {
    if (excelData && bgImage) {
        generateBtn.disabled = false;
        generateBtn.textContent = "Generar Todos los Cronogramas";
        
        groupDataByCourse();
        if (Object.keys(parsedCourses).length > 0) {
            const firstCourseId = Object.keys(parsedCourses)[0];
            drawPreview(parsedCourses[firstCourseId]);
        } else {
            alert('No se encontraron cursos válidos en el Excel.');
        }
    }
}

function handleExcelUpload(e) {
    const file = e.target.files[0];
    if (!file) return;
    
    document.getElementById('excelFileName').textContent = file.name;
    
    const reader = new FileReader();
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        try {
            const workbook = XLSX.read(data, {type: 'array'});
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            
            excelData = XLSX.utils.sheet_to_json(worksheet, {raw: false});
            console.log("Datos cargados:", excelData);
            const statusExcel = document.getElementById('statusExcel');
            if (statusExcel) {
                statusExcel.classList.add('ready');
                statusExcel.innerHTML = '<span class="dot"></span> Excel listo';
            }
            checkReady();
        } catch (err) {
            alert("Error al leer el archivo Excel. Asegúrate de que es un archivo válido (.xlsx o .xls)");
            console.error(err);
        }
    };
    reader.readAsArrayBuffer(file);
}

function handleBgUpload(e) {
    const file = e.target.files[0];
    if (!file) return;
    
    document.getElementById('bgFileName').textContent = file.name;
    bgImage = file;
    
    const reader = new FileReader();
    reader.onload = function(event) {
        bgImageElement.onload = () => {
            const statusBg = document.getElementById('statusBg');
            if (statusBg) {
                statusBg.classList.add('ready');
                statusBg.innerHTML = '<span class="dot"></span> Fondo listo';
            }
            checkReady();
        };
        bgImageElement.src = event.target.result;
    };
    reader.readAsDataURL(file);
}

function groupDataByCourse() {
    parsedCourses = {};
    
    excelData.forEach(row => {
        const keys = Object.keys(row);
        
        const findKey = (searchArr) => keys.find(k => searchArr.some(s => k.toLowerCase().includes(s)));
        
        let imgNameKey = findKey(['img-name', 'img name']);
        let carreraKey = findKey(['carrera']);
        let cursoKey = findKey(['curso']);
        let docenteKey = findKey(['docente', 'profesor']);
        let aulaKey = findKey(['aula']);
        let zoomVKey = findKey(['zoom virtuales', 'zoom virtual']);
        let pracPKey = findKey(['prácticas presenciales', 'practicas presenciales']);
        let sede1Key = findKey(['sede1', 'sede 1']);
        let sede2Key = findKey(['sede2', 'sede 2']);
        let dir1Key = keys.find(k => k.toLowerCase() === 'dirección' || k.toLowerCase() === 'direccion');
        let dir2Key = keys.find(k => k.toLowerCase() === 'dirección2' || k.toLowerCase() === 'direccion2');
        if(!dir2Key) dir2Key = keys.find(k => k.toLowerCase().includes('dirección 2') || k.toLowerCase().includes('direccion 2'));
        if(!dir1Key) dir1Key = findKey(['dirección', 'direccion']);
        if (dir1Key && dir2Key && dir1Key === dir2Key) dir1Key = keys.find(k => k.toLowerCase() === 'dirección' || k.toLowerCase() === 'direccion');

        let defaultId = `schedule_${Math.random()}`;
        let id = imgNameKey && row[imgNameKey] ? row[imgNameKey] : (cursoKey && row[cursoKey] ? row[cursoKey] : defaultId);
        
        if (!parsedCourses[id]) {
            parsedCourses[id] = {
                id: id,
                imgName: imgNameKey ? row[imgNameKey] : '',
                carrera: carreraKey ? row[carreraKey] : '',
                curso: cursoKey ? row[cursoKey] : '',
                docente: docenteKey ? row[docenteKey] : '',
                aula: aulaKey ? row[aulaKey] : '',
                zoomV: zoomVKey ? row[zoomVKey] : '',
                pracP: pracPKey ? row[pracPKey] : '',
                sede1: sede1Key ? row[sede1Key] : '',
                sede2: sede2Key ? row[sede2Key] : '',
                dir1: dir1Key ? row[dir1Key] : '',
                dir2: dir2Key ? row[dir2Key] : '',
                dias: []
            };
        }
        
        keys.forEach(k => {
            const match = k.match(/^img(\d+)$/i);
            if (match) {
                const diaNumero = parseInt(match[1]);
                let actVal = row[k];
                const actividad = actVal ? actVal.toString().trim() : '';
                
                if (actividad !== '') {
                    parsedCourses[id].dias.push({
                        dia: diaNumero,
                        actividad: actividad
                    });
                }
            }
        });
    });
}

function wrapText(ctx, text, x, y, maxWidth, lineHeight, strokeProps = null) {
    if (!text) return { w: 0, h: 0 };
    const paragraphs = String(text).split('\n');
    let line = '';
    let startY = y;
    let actualMaxWidth = 0;
    
    const drawLine = (textStr, posX, posY) => {
        if (strokeProps && strokeProps.enabled) {
            ctx.lineJoin = 'round';
            ctx.miterLimit = 2;
            ctx.strokeStyle = strokeProps.color;
            ctx.lineWidth = strokeProps.width;
            ctx.strokeText(textStr, posX, posY);
        }
        ctx.fillText(textStr, posX, posY);
        actualMaxWidth = Math.max(actualMaxWidth, ctx.measureText(textStr).width);
    };

    paragraphs.forEach((paragraph, pIdx) => {
        const words = paragraph.split(' ');
        for(let n = 0; n < words.length; n++) {
            const testLine = line + words[n] + ' ';
            const metrics = ctx.measureText(testLine);
            const testWidth = metrics.width;
            if (testWidth > maxWidth && n > 0) {
                drawLine(line, x, y);
                line = words[n] + ' ';
                y += lineHeight;
            } else {
                line = testLine;
            }
        }
        drawLine(line, x, y);
        line = '';
        if (pIdx < paragraphs.length - 1) y += lineHeight;
    });
    return { w: actualMaxWidth, h: (y - startY) + lineHeight };
}

let generatedImages = [];
let stickyNotes = [];
let activeNoteId = null;
let noteIdCounter = 1;

function drawStickyNote(ctxToDraw, note, isPreview, isSelected) {
    ctxToDraw.save();

    // Sombra de nota adhesiva
    if (note.shadow) {
        ctxToDraw.shadowColor = 'rgba(0, 0, 0, 0.28)';
        ctxToDraw.shadowBlur = 14;
        ctxToDraw.shadowOffsetX = 4;
        ctxToDraw.shadowOffsetY = 6;
    }

    // Fondo de la nota
    ctxToDraw.fillStyle = note.bgColor;
    ctxToDraw.fillRect(note.x, note.y, note.w, note.h);

    // Reiniciar sombra para borde, franja superior y texto
    ctxToDraw.shadowColor = 'transparent';
    ctxToDraw.shadowBlur = 0;
    ctxToDraw.shadowOffsetX = 0;
    ctxToDraw.shadowOffsetY = 0;

    // Franja superior sutil estilo nota adhesiva
    const stripH = Math.min(16, Math.max(6, Math.round(note.h * 0.1)));
    ctxToDraw.fillStyle = 'rgba(0, 0, 0, 0.06)';
    ctxToDraw.fillRect(note.x, note.y, note.w, stripH);

    // Borde de la nota
    if (note.borderWidth > 0) {
        ctxToDraw.strokeStyle = note.borderColor;
        ctxToDraw.lineWidth = note.borderWidth;
        ctxToDraw.strokeRect(note.x, note.y, note.w, note.h);
    }

    // Recortar texto dentro de la nota
    ctxToDraw.beginPath();
    ctxToDraw.rect(note.x + 2, note.y + 2, Math.max(0, note.w - 4), Math.max(0, note.h - 4));
    ctxToDraw.clip();

    // Texto dentro de la nota
    const pad = 12;
    const maxTextW = Math.max(20, note.w - pad * 2);
    const lineHeight = note.fontSize * 1.25;
    const fontStyle = `${note.italic ? 'italic ' : ''}${note.bold ? 'bold ' : ''}`;
    ctxToDraw.font = `${fontStyle}${note.fontSize}px ${note.fontFamily}`;
    ctxToDraw.fillStyle = note.textColor;
    ctxToDraw.textBaseline = 'top';
    ctxToDraw.textAlign = note.textAlign || 'left';

    let textX = note.x + pad;
    if (note.textAlign === 'center') textX = note.x + note.w / 2;
    else if (note.textAlign === 'right') textX = note.x + note.w - pad;

    let cursorY = note.y + stripH + 6;
    const paragraphs = String(note.text || '').split('\n');
    paragraphs.forEach((paragraph) => {
        const words = paragraph.split(' ');
        let line = '';
        for (let n = 0; n < words.length; n++) {
            const testLine = line ? line + ' ' + words[n] : words[n];
            if (ctxToDraw.measureText(testLine).width > maxTextW && n > 0) {
                ctxToDraw.fillText(line, textX, cursorY);
                line = words[n];
                cursorY += lineHeight;
            } else {
                line = testLine;
            }
        }
        ctxToDraw.fillText(line, textX, cursorY);
        cursorY += lineHeight;
    });

    ctxToDraw.restore();

    // Controles de selección y puntos de redimensionamiento en Vista Previa
    if (isPreview && isSelected) {
        ctxToDraw.save();
        ctxToDraw.strokeStyle = '#3b82f6';
        ctxToDraw.lineWidth = 2;
        ctxToDraw.setLineDash([5, 5]);
        ctxToDraw.strokeRect(note.x, note.y, note.w, note.h);
        ctxToDraw.setLineDash([]);

        const drawHandle = (hx, hy) => {
            ctxToDraw.fillStyle = '#3b82f6';
            ctxToDraw.strokeStyle = '#ffffff';
            ctxToDraw.lineWidth = 2;
            ctxToDraw.beginPath();
            ctxToDraw.arc(hx, hy, 7, 0, Math.PI * 2);
            ctxToDraw.fill();
            ctxToDraw.stroke();
        };

        // Punto derecho (ancho), punto inferior (alto), punto esquina (ancho y alto)
        drawHandle(note.x + note.w, note.y + note.h / 2);
        drawHandle(note.x + note.w / 2, note.y + note.h);
        drawHandle(note.x + note.w, note.y + note.h);
        ctxToDraw.restore();
    }
}

function drawCourseOnCanvas(canvasToDraw, ctxToDraw, course) {
    canvasToDraw.width = bgImageElement.width;
    canvasToDraw.height = bgImageElement.height;
    
    ctxToDraw.drawImage(bgImageElement, 0, 0);
    
    if (canvasToDraw === previewCanvas) {
        interactiveFields = [];
    }

    const defaultColor = document.getElementById('textColor') ? document.getElementById('textColor').value : '#ffffff';
    ctxToDraw.fillStyle = defaultColor;
    ctxToDraw.textBaseline = 'top';
    
    function drawField(idPrefix, value, boldClass, placeholderText) {
        let textToDraw = value;
        let isPlaceholder = false;
        if (!value || value.toString().trim() === '') {
            if (canvasToDraw === previewCanvas && placeholderText) {
                textToDraw = `[${placeholderText}]`;
                isPlaceholder = true;
            } else {
                return;
            }
        }
        const xEl = document.getElementById(idPrefix + 'X');
        if (!xEl) return;
        const x = parseInt(xEl.value);
        const y = parseInt(document.getElementById(idPrefix + 'Y').value);
        const size = parseInt(document.getElementById(idPrefix + 'Size').value);
        const maxW = parseInt(document.getElementById(idPrefix + 'W').value);
        const colorEl = document.getElementById(idPrefix + 'C');
        const color = colorEl ? colorEl.value : defaultColor;
        
        const strokeWEl = document.getElementById(idPrefix + 'StrokeW');
        const strokeC = document.getElementById(idPrefix + 'StrokeC');
        const strokeW = strokeWEl ? parseInt(strokeWEl.value) : 0;
        const currentStrokeProps = {
            enabled: strokeW > 0,
            color: strokeC ? strokeC.value : '#000000',
            width: strokeW
        };
        
        ctxToDraw.fillStyle = color;
        ctxToDraw.font = `${boldClass} ${size}px Inter, sans-serif`; 
        
        if (isPlaceholder) {
            ctxToDraw.globalAlpha = 0.5;
        }
        
        const dims = wrapText(ctxToDraw, textToDraw, x, y, maxW, size * 1.2, currentStrokeProps);
        
        if (isPlaceholder) {
            ctxToDraw.globalAlpha = 1.0;
        }
        
        if (canvasToDraw === previewCanvas) {
            interactiveFields.push({
                idPrefix, x, y, maxW,
                w: dims.w, h: dims.h, size
            });
            
            if (activeField && activeField.idPrefix === idPrefix) {
                ctxToDraw.strokeStyle = '#3b82f6';
                ctxToDraw.lineWidth = 2;
                ctxToDraw.setLineDash([5, 5]);
                ctxToDraw.strokeRect(x - 5, y - 5, maxW + 10, dims.h + 10);
                ctxToDraw.setLineDash([]);
                
                ctxToDraw.fillStyle = '#3b82f6';
                ctxToDraw.beginPath();
                ctxToDraw.arc(x + maxW, y + (dims.h/2), 8, 0, Math.PI * 2);
                ctxToDraw.fill();
            }
        }
        ctxToDraw.fillStyle = defaultColor;
    }
    
    const globalCarrera = document.getElementById('carreraGlobal').value;
    const finalCarrera = globalCarrera !== 'EXCEL' ? globalCarrera : course.carrera;
    
    drawField('carrera', finalCarrera, 'bold', 'Carrera');
    drawField('curso', course.curso, 'bold', 'Curso');
    drawField('docente', course.docente, 'bold', 'Docente');
    drawField('aula', course.aula, 'bold', 'Aula');
    drawField('zoomV', course.zoomV, 'bold', 'Zoom Virt.');
    drawField('pracP', course.pracP, 'bold', 'Prac. Pres.');
    drawField('sede1', course.sede1, 'bold', 'Sede 1');
    
    let sede2Text = course.sede2;
    if (course.sede2 && course.sede2.trim() !== '') {
        const validGpsActivity = course.dias.find(d => {
            const act = d.actividad.toLowerCase();
            const upperAct = d.actividad.toUpperCase();
            return !act.includes('zoom') && !act.includes('feriado') && !act.includes('exam') && !upperAct.includes('SOP');
        });
        
        if (validGpsActivity) {
            const gpsStr = validGpsActivity.actividad.toString().trim();
            if (gpsStr !== '') {
                sede2Text = "OBS: Considerar " + gpsStr + " como local de " + course.sede2;
            }
        }
    }
    drawField('sede2', sede2Text, 'bold', 'Sede 2');
    
    drawField('dir1', course.dir1, 'bold', 'Dirección');
    drawField('dir2', course.dir2, 'bold', 'Dirección 2');
    
    const gridX = parseInt(document.getElementById('gridX').value);
    const gridY = parseInt(document.getElementById('gridY').value);
    const cellW = parseInt(document.getElementById('cellW').value);
    const cellH = parseInt(document.getElementById('cellH').value);
    const iconSize = parseInt(document.getElementById('iconSize').value);
    const drawNumbers = document.getElementById('drawNumbers').checked;
    const gridColorEl = document.getElementById('gridColor');
    const gridColor = gridColorEl ? gridColorEl.value : defaultColor;
    const gridTextColorEl = document.getElementById('gridTextColor');
    const gridTextColor = gridTextColorEl ? gridTextColorEl.value : defaultColor;
    
    const gridTextStrokeWEl = document.getElementById('gridTextStrokeW');
    const gridTextStrokeC = document.getElementById('gridTextStrokeC');
    const gridTextStrokeWidth = gridTextStrokeWEl ? parseInt(gridTextStrokeWEl.value) : 0;
    const gridStrokeProps = {
        enabled: gridTextStrokeWidth > 0,
        color: gridTextStrokeC ? gridTextStrokeC.value : '#000000',
        width: gridTextStrokeWidth
    };
    
    const feriadoColorEl = document.getElementById('feriadoColor');
    const feriadoColor = feriadoColorEl ? feriadoColorEl.value : '#ff0000';
    const gridTextSizeEl = document.getElementById('gridTextSize');
    const gridTextSize = gridTextSizeEl ? parseInt(gridTextSizeEl.value) : 20;
    const gridNumberSizeEl = document.getElementById('gridNumberSize');
    const gridNumberSize = gridNumberSizeEl ? parseInt(gridNumberSizeEl.value) : Math.floor(cellH/3.5);
    
    const fInicioStr = document.getElementById('fechaInicio').value;
    const fFinStr = document.getElementById('fechaFin').value;
    
    if (!fInicioStr || !fFinStr) return;
    
    const fInicio = new Date(fInicioStr + 'T12:00:00');
    const fFin = new Date(fFinStr + 'T12:00:00');
    
    if (fFin < fInicio) return;

    // ── Grilla Lunes-Viernes (5 columnas) ──────────────────────────────────
    // getDay(): 0=Dom, 1=Lun, 2=Mar, 3=Mié, 4=Jue, 5=Vie, 6=Sáb
    // Columna en la grilla: Lun=0, Mar=1, Mié=2, Jue=3, Vie=4  →  col = getDay() - 1

    // Encontrar el Lunes de la semana que contiene fInicio
    const startMonday = new Date(fInicio);
    const wd0 = startMonday.getDay();            // 0=Dom … 6=Sáb
    const backToMon = wd0 === 0 ? 6 : wd0 - 1; // cuántos días restar para llegar al lunes
    startMonday.setDate(startMonday.getDate() - backToMon);
    startMonday.setHours(12, 0, 0, 0);

    let currentDate = new Date(fInicio);
    let lastRow = 0;
    let totalDaysPlaced = 0;

    while (currentDate <= fFin) {
        const wdJS = currentDate.getDay(); // 0=Dom, 1=Lun, …, 6=Sáb

        // Saltar sábados (6) y domingos (0)
        if (wdJS === 0 || wdJS === 6) {
            currentDate.setDate(currentDate.getDate() + 1);
            continue;
        }

        // Columna: Lun=0, Mar=1, Mié=2, Jue=3, Vie=4
        const col = wdJS - 1;

        // Fila: semanas completas transcurridas desde el lunes inicial
        const msDiff = currentDate - startMonday;
        const row = Math.floor(msDiff / (7 * 24 * 60 * 60 * 1000));
        if (row > lastRow) lastRow = row;

        const cellLeft = gridX + (col * cellW);
        const cellTop  = gridY + (row * cellH);

        const dayNum = currentDate.getDate();

        // ── Dibujar número del día ───────────────────────────────────────
        if (drawNumbers) {
            ctxToDraw.fillStyle = gridColor;
            ctxToDraw.font = `bold ${gridNumberSize}px Inter, sans-serif`;
            if (gridStrokeProps.enabled) {
                ctxToDraw.lineJoin   = 'round';
                ctxToDraw.miterLimit = 2;
                ctxToDraw.strokeStyle = gridStrokeProps.color;
                ctxToDraw.lineWidth   = gridStrokeProps.width;
                ctxToDraw.strokeText(dayNum.toString(), cellLeft + 8, cellTop + 8);
            }
            ctxToDraw.fillText(dayNum.toString(), cellLeft + 8, cellTop + 8);
        }

        // ── Ícono por defecto según día de la semana (siempre se muestra) ─
        // Lun(col=0), Mié(col=2), Vie(col=4) → GPS
        // Mar(col=1), Jue(col=3)             → Zoom (sin texto)
        let iconToDraw      = (col === 1 || col === 3) ? loadedIcons['zoom'] : loadedIcons['gps'];
        let drawText        = (col !== 1 && col !== 3); // false para Zoom
        let actOriginal     = '';
        let currentTextColor = gridTextColor;

        // ── Verificar si el Excel marca algo especial para este día ───────
        const matchingActivities = course.dias.filter(d => d.dia === dayNum);
        if (matchingActivities.length > 0) {
            const item   = matchingActivities[0];
            const actStr = item.actividad.toLowerCase();

            if (actStr.includes('feriado')) {
                // Feriado: sin ícono, texto rojo
                iconToDraw       = null;
                drawText         = true;
                actOriginal      = 'FERIADO';
                currentTextColor = feriadoColor;
            } else if (actStr.includes('exam.parcial') || actStr.includes('exam.final')) {
                // Examen: ícono de examen + texto
                iconToDraw  = loadedIcons['examen'];
                drawText    = true;
                actOriginal = actStr.includes('parcial') ? 'EXAMEN\nPARCIAL' : 'EXAMEN\nFINAL';
            } else {
                // Cualquier otra actividad: mantener el ícono del día
                // y mostrar el texto de la actividad si el día es GPS (Lun/Mié/Vie)
                if (col !== 1 && col !== 3) {
                    actOriginal = item.actividad;
                }
            }
        }

        // ── Dibujar ícono (centrado) + texto debajo (centrado) ───────────
        const cellCenterX = cellLeft + cellW / 2;
        const gap = 3; // px entre ícono y texto

        if (iconToDraw && drawText && actOriginal !== '') {
            // Bloque: ícono arriba, texto abajo — centrado verticalmente en la celda
            const textLine  = actOriginal.replace(/\n/g, ' ');
            ctxToDraw.font  = `bold ${gridTextSize}px Inter, sans-serif`;
            const blockH    = iconSize + gap + gridTextSize;
            const blockTopY = cellTop + (cellH - blockH) / 2;
            const iconX     = cellLeft + (cellW - iconSize) / 2;
            const iconY     = blockTopY;
            const textY     = blockTopY + iconSize + gap;

            ctxToDraw.drawImage(iconToDraw, iconX, iconY, iconSize, iconSize);

            ctxToDraw.textAlign = 'center'; // ← ANTES del stroke y del fill
            if (gridStrokeProps.enabled) {
                ctxToDraw.lineJoin    = 'round';
                ctxToDraw.miterLimit  = 2;
                ctxToDraw.strokeStyle = gridStrokeProps.color;
                ctxToDraw.lineWidth   = gridStrokeProps.width;
                ctxToDraw.strokeText(textLine, cellCenterX, textY, cellW - 8);
            }
            ctxToDraw.fillStyle = currentTextColor;
            ctxToDraw.fillText(textLine, cellCenterX, textY, cellW - 8);
            ctxToDraw.textAlign = 'left';

        } else if (iconToDraw) {
            // Solo ícono — centrado en la celda
            const iconX = cellLeft + (cellW - iconSize) / 2;
            const iconY = cellTop  + (cellH - iconSize) / 2;
            ctxToDraw.drawImage(iconToDraw, iconX, iconY, iconSize, iconSize);

        } else if (drawText && actOriginal !== '') {
            // Solo texto (Feriado) — centrado en la celda
            const textLine = actOriginal.replace(/\n/g, ' ');
            ctxToDraw.font = `bold ${gridTextSize}px Inter, sans-serif`;
            const textY    = cellTop + (cellH - gridTextSize) / 2;

            ctxToDraw.textAlign = 'center'; // ← ANTES del stroke y del fill
            if (gridStrokeProps.enabled) {
                ctxToDraw.lineJoin    = 'round';
                ctxToDraw.miterLimit  = 2;
                ctxToDraw.strokeStyle = gridStrokeProps.color;
                ctxToDraw.lineWidth   = gridStrokeProps.width;
                ctxToDraw.strokeText(textLine, cellCenterX, textY, cellW - 8);
            }
            ctxToDraw.fillStyle = currentTextColor;
            ctxToDraw.fillText(textLine, cellCenterX, textY, cellW - 8);
            ctxToDraw.textAlign = 'left';
        }

        totalDaysPlaced++;
        currentDate.setDate(currentDate.getDate() + 1);
    }

    if (canvasToDraw === previewCanvas) {
        const gridRows   = lastRow + 1;
        const totalGridW = 5 * cellW;
        const totalGridH = gridRows * cellH;

        interactiveFields.push({
            idPrefix: 'grid', x: gridX, y: gridY,
            w: totalGridW, h: totalGridH, maxW: totalGridW,
            type: 'grid', gridRows: gridRows,
            cellW: cellW, cellH: cellH
        });

        if (activeField && activeField.idPrefix === 'grid') {
            ctxToDraw.strokeStyle = '#3b82f6';
            ctxToDraw.lineWidth = 2;
            ctxToDraw.setLineDash([5, 5]);
            ctxToDraw.strokeRect(gridX, gridY, totalGridW, totalGridH);
            ctxToDraw.setLineDash([]);

            ctxToDraw.fillStyle = '#3b82f6';
            ctxToDraw.beginPath();
            ctxToDraw.arc(gridX + totalGridW, gridY + (totalGridH / 2), 8, 0, Math.PI * 2);
            ctxToDraw.fill();

            ctxToDraw.beginPath();
            ctxToDraw.arc(gridX + (totalGridW / 2), gridY + totalGridH, 8, 0, Math.PI * 2);
            ctxToDraw.fill();
        }
    }

    // Dibujar notas adhesivas
    stickyNotes.forEach(note => {
        const isPreview = canvasToDraw === previewCanvas;
        const isSelected = isPreview && activeField && activeField.type === 'note' && activeField.noteId === note.id;
        drawStickyNote(ctxToDraw, note, isPreview, isSelected);
        if (isPreview) {
            interactiveFields.push({
                idPrefix: 'note',
                noteId: note.id,
                type: 'note',
                x: note.x,
                y: note.y,
                w: note.w,
                h: note.h,
                maxW: note.w
            });
        }
    });
}

function drawPreview(course) {
    placeholder.style.display = 'none';
    previewCanvas.style.display = 'block';
    
    drawCourseOnCanvas(previewCanvas, ctx, course);
}

generateBtn.addEventListener('click', () => {
    const gallery = document.getElementById('gallery');
    gallery.innerHTML = '';
    
    document.getElementById('resultsPanel').style.display = 'block';
    document.getElementById('resultsPanel').scrollIntoView({ behavior: 'smooth' });
    generatedImages = [];
    
    Object.values(parsedCourses).forEach(course => {
        const tempCanvas = document.createElement('canvas');
        const tempCtx = tempCanvas.getContext('2d');
        
        drawCourseOnCanvas(tempCanvas, tempCtx, course);
        
        let dataUrl;
        try {
            dataUrl = tempCanvas.toDataURL('image/png');
        } catch (err) {
            console.error('Error al exportar cronograma:', err);
            alert('No se pudo exportar la imagen del cronograma: ' + err.message);
            return;
        }
        const cName = course.imgName || course.curso || course.id;
        generatedImages.push({ name: cName, dataUrl: dataUrl });
        
        const item = document.createElement('div');
        item.className = 'gallery-item';
        
        const img = document.createElement('img');
        img.src = dataUrl;
        
        const title = document.createElement('h3');
        title.textContent = cName;
        
        const downloadBtn = document.createElement('a');
        downloadBtn.href = dataUrl;
        downloadBtn.download = `${cName}.webp`;
        downloadBtn.className = 'secondary-btn';
        downloadBtn.style.display = 'inline-block';
        downloadBtn.style.textDecoration = 'none';
        downloadBtn.textContent = 'Descargar WEBP';
        
        item.appendChild(img);
        item.appendChild(title);
        item.appendChild(downloadBtn);
        
        gallery.appendChild(item);
    });
});

document.getElementById('downloadAllBtn').addEventListener('click', () => {
    if (generatedImages.length === 0) return;
    const btn = document.getElementById('downloadAllBtn');
    const originalText = btn.textContent;
    btn.textContent = 'Generando ZIP...';
    btn.disabled = true;

    const zip = new JSZip();
    
    generatedImages.forEach(img => {
        const base64Data = img.dataUrl.replace(/^data:image\/(png|jpeg);base64,/, "");
        zip.file(`${img.name.replace(/[/\\?%*:|"<>]/g, '-')}.webp`, base64Data, {base64: true});
    });
    
    zip.generateAsync({type:"blob"}).then(function(content) {
        saveAs(content, "Cronogramas.zip");
        btn.textContent = originalText;
        btn.disabled = false;
    });
});

// --- Interactive Canvas Drag & Drop ---
function getMousePos(canvas, evt) {
    const rect = canvas.getBoundingClientRect();
    const scaleX = canvas.width / rect.width;
    const scaleY = canvas.height / rect.height;
    return {
      x: (evt.clientX - rect.left) * scaleX,
      y: (evt.clientY - rect.top) * scaleY
    };
}

previewCanvas.addEventListener('mousedown', (e) => {
   const pos = getMousePos(previewCanvas, e);
   for (let i = interactiveFields.length - 1; i >= 0; i--) {
       const f = interactiveFields[i];
       if (f.type === 'note') {
           if (Math.abs(pos.x - (f.x + f.w)) < 15 && Math.abs(pos.y - (f.y + f.h)) < 15) {
               activeField = f;
               activeNoteId = f.noteId;
               isDraggingWidth = true;
               dragOffsetX = 'noteWH';
               syncNotePanel();
               redrawPreviewIfReady();
               return;
           }
           if (Math.abs(pos.x - (f.x + f.w)) < 15 && Math.abs(pos.y - (f.y + f.h / 2)) < 15) {
               activeField = f;
               activeNoteId = f.noteId;
               isDraggingWidth = true;
               dragOffsetX = 'noteW';
               syncNotePanel();
               redrawPreviewIfReady();
               return;
           }
           if (Math.abs(pos.x - (f.x + f.w / 2)) < 15 && Math.abs(pos.y - (f.y + f.h)) < 15) {
               activeField = f;
               activeNoteId = f.noteId;
               isDraggingWidth = true;
               dragOffsetX = 'noteH';
               syncNotePanel();
               redrawPreviewIfReady();
               return;
           }
           if (pos.x >= f.x - 5 && pos.x <= f.x + f.w + 5 && pos.y >= f.y - 5 && pos.y <= f.y + f.h + 5) {
               activeField = f;
               activeNoteId = f.noteId;
               isDraggingPos = true;
               dragOffsetX = pos.x - f.x;
               dragOffsetY = pos.y - f.y;
               syncNotePanel();
               redrawPreviewIfReady();
               return;
           }
       } else if (f.type === 'grid') {
           if (Math.abs(pos.x - (f.x + f.w)) < 15 && Math.abs(pos.y - (f.y + f.h/2)) < 15) {
               activeField = f;
               isDraggingWidth = true;
               dragOffsetX = 'gridW';
               return;
           }
           if (Math.abs(pos.x - (f.x + f.w/2)) < 15 && Math.abs(pos.y - (f.y + f.h)) < 15) {
               activeField = f;
               isDraggingWidth = true;
               dragOffsetX = 'gridH';
               return;
           }
           if (pos.x >= f.x - 5 && pos.x <= f.x + f.w + 5 && pos.y >= f.y - 5 && pos.y <= f.y + f.h + 5) {
               activeField = f;
               isDraggingPos = true;
               dragOffsetX = pos.x - f.x;
               dragOffsetY = pos.y - f.y;
               return;
           }
       } else {
           if (Math.abs(pos.x - (f.x + f.maxW)) < 15 && pos.y >= f.y - 10 && pos.y <= f.y + f.h + 10) {
               activeField = f;
               isDraggingWidth = true;
               dragOffsetX = 'fieldW';
               return;
           }
           if (pos.x >= f.x - 5 && pos.x <= f.x + f.maxW + 5 && pos.y >= f.y - 5 && pos.y <= f.y + f.h + 5) {
               activeField = f;
               isDraggingPos = true;
               dragOffsetX = pos.x - f.x;
               dragOffsetY = pos.y - f.y;
               return;
           }
       }
   }
   activeField = null;
   const firstId = Object.keys(parsedCourses)[0];
   if (firstId) drawPreview(parsedCourses[firstId]);
});

previewCanvas.addEventListener('dblclick', (e) => {
    const pos = getMousePos(previewCanvas, e);
    for (let i = interactiveFields.length - 1; i >= 0; i--) {
        const f = interactiveFields[i];
        if (f.type === 'note' && pos.x >= f.x && pos.x <= f.x + f.w && pos.y >= f.y && pos.y <= f.y + f.h) {
            activeField = f;
            activeNoteId = f.noteId;
            syncNotePanel();
            redrawPreviewIfReady();
            const noteTextEl = document.getElementById('noteText');
            if (noteTextEl) {
                noteTextEl.focus();
                noteTextEl.select();
            }
            return;
        }
    }
});

previewCanvas.addEventListener('mousemove', (e) => {
   const pos = getMousePos(previewCanvas, e);
   if (isDraggingPos && activeField) {
       let newX = Math.round(pos.x - dragOffsetX);
       let newY = Math.round(pos.y - dragOffsetY);
       if (activeField.type === 'note') {
           const note = getActiveNote();
           if (note) {
               note.x = newX;
               note.y = newY;
               document.getElementById('noteX').value = newX;
               document.getElementById('noteY').value = newY;
           }
       } else if (activeField.type === 'grid') {
           document.getElementById('gridX').value = newX;
           document.getElementById('gridY').value = newY;
       } else {
           document.getElementById(activeField.idPrefix + 'X').value = newX;
           document.getElementById(activeField.idPrefix + 'Y').value = newY;
       }
       const firstId = Object.keys(parsedCourses)[0];
       if (firstId) drawPreview(parsedCourses[firstId]);
   } else if (isDraggingWidth && activeField) {
       if (activeField.type === 'note') {
           const note = getActiveNote();
           if (note) {
               if (dragOffsetX === 'noteW' || dragOffsetX === 'noteWH') {
                   note.w = Math.max(40, Math.round(pos.x - note.x));
                   document.getElementById('noteW').value = note.w;
               }
               if (dragOffsetX === 'noteH' || dragOffsetX === 'noteWH') {
                   note.h = Math.max(40, Math.round(pos.y - note.y));
                   document.getElementById('noteH').value = note.h;
               }
           }
       } else if (activeField.type === 'grid') {
           if (dragOffsetX === 'gridW') {
               let newTotalW = Math.round(pos.x - activeField.x);
               let newCellW = Math.max(20, Math.round(newTotalW / 5));
               document.getElementById('cellW').value = newCellW;
           } else if (dragOffsetX === 'gridH') {
               let newTotalH = Math.round(pos.y - activeField.y);
               let newCellH = Math.max(20, Math.round(newTotalH / activeField.gridRows));
               document.getElementById('cellH').value = newCellH;
           }
       } else {
           let newW = Math.round(pos.x - activeField.x);
           if (newW < 20) newW = 20;
           document.getElementById(activeField.idPrefix + 'W').value = newW;
       }
       const firstId = Object.keys(parsedCourses)[0];
       if (firstId) drawPreview(parsedCourses[firstId]);
   } else {
       let overHandle = false;
       let overField = false;
       let handleType = ''; 
       for (let i = interactiveFields.length - 1; i >= 0; i--) {
           const f = interactiveFields[i];
           if (f.type === 'note') {
               if (Math.abs(pos.x - (f.x + f.w)) < 15 && Math.abs(pos.y - (f.y + f.h)) < 15) {
                   overHandle = true; handleType = 'nwse'; break;
               }
               if (Math.abs(pos.x - (f.x + f.w)) < 15 && Math.abs(pos.y - (f.y + f.h / 2)) < 15) {
                   overHandle = true; handleType = 'ew'; break;
               }
               if (Math.abs(pos.x - (f.x + f.w / 2)) < 15 && Math.abs(pos.y - (f.y + f.h)) < 15) {
                   overHandle = true; handleType = 'ns'; break;
               }
               if (pos.x >= f.x - 5 && pos.x <= f.x + f.w + 5 && pos.y >= f.y - 5 && pos.y <= f.y + f.h + 5) {
                   overField = true; break;
               }
           } else if (f.type === 'grid') {
               if (Math.abs(pos.x - (f.x + f.w)) < 15 && Math.abs(pos.y - (f.y + f.h/2)) < 15) {
                   overHandle = true; handleType = 'ew'; break;
               }
               if (Math.abs(pos.x - (f.x + f.w/2)) < 15 && Math.abs(pos.y - (f.y + f.h)) < 15) {
                   overHandle = true; handleType = 'ns'; break;
               }
               if (pos.x >= f.x - 5 && pos.x <= f.x + f.w + 5 && pos.y >= f.y - 5 && pos.y <= f.y + f.h + 5) {
                   overField = true; break;
               }
           } else {
               if (Math.abs(pos.x - (f.x + f.maxW)) < 15 && pos.y >= f.y - 10 && pos.y <= f.y + f.h + 10) {
                   overHandle = true; handleType = 'ew'; break;
               }
               if (pos.x >= f.x - 5 && pos.x <= f.x + f.maxW + 5 && pos.y >= f.y - 5 && pos.y <= f.y + f.h + 5) {
                   overField = true; break;
               }
           }
       }
       if (overHandle) {
           if (handleType === 'nwse') previewCanvas.style.cursor = 'nwse-resize';
           else if (handleType === 'ns') previewCanvas.style.cursor = 'ns-resize';
           else previewCanvas.style.cursor = 'ew-resize';
       }
       else if (overField) previewCanvas.style.cursor = 'move';
       else previewCanvas.style.cursor = 'default';
   }
});

previewCanvas.addEventListener('mouseup', () => {
    isDraggingPos = false;
    isDraggingWidth = false;
});
previewCanvas.addEventListener('mouseleave', () => {
    isDraggingPos = false;
    isDraggingWidth = false;
});

// --- Lógica del botón Agregar Nota y Panel de Propiedades ---
function getActiveNote() {
    return stickyNotes.find(n => n.id === activeNoteId) || null;
}

function redrawPreviewIfReady() {
    if (Object.keys(parsedCourses).length > 0 && bgImageElement.src) {
        const firstId = Object.keys(parsedCourses)[0];
        drawPreview(parsedCourses[firstId]);
        return true;
    }
    return false;
}

function syncNotePanel() {
    const panel = document.getElementById('notePropertiesPanel');
    const tabsEl = document.getElementById('noteTabs');
    if (stickyNotes.length === 0) {
        panel.style.display = 'none';
        tabsEl.innerHTML = '';
        return;
    }

    if (!getActiveNote()) {
        activeNoteId = stickyNotes[stickyNotes.length - 1].id;
    }
    const note = getActiveNote();
    panel.style.display = 'block';

    tabsEl.innerHTML = '';
    stickyNotes.forEach((n, idx) => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'note-tab-btn' + (n.id === activeNoteId ? ' active' : '');
        btn.textContent = `Nota ${idx + 1}`;
        btn.addEventListener('click', () => {
            activeNoteId = n.id;
            activeField = { idPrefix: 'note', noteId: n.id, type: 'note', x: n.x, y: n.y, w: n.w, h: n.h, maxW: n.w };
            syncNotePanel();
            redrawPreviewIfReady();
        });
        tabsEl.appendChild(btn);
    });

    document.getElementById('noteText').value = note.text;
    document.getElementById('noteBgColor').value = note.bgColor;
    document.getElementById('noteTextColor').value = note.textColor;
    document.getElementById('noteFontSize').value = note.fontSize;
    document.getElementById('noteFontFamily').value = note.fontFamily;
    document.getElementById('noteTextAlign').value = note.textAlign;
    document.getElementById('noteBorderWidth').value = note.borderWidth;
    document.getElementById('noteBorderColor').value = note.borderColor;
    document.getElementById('noteShadow').checked = note.shadow;
    document.getElementById('noteX').value = note.x;
    document.getElementById('noteY').value = note.y;
    document.getElementById('noteW').value = note.w;
    document.getElementById('noteH').value = note.h;

    document.getElementById('noteBoldBtn').classList.toggle('active', note.bold);
    document.getElementById('noteItalicBtn').classList.toggle('active', note.italic);
}

document.getElementById('addNoteBtn').addEventListener('click', () => {
    if (!bgImageElement.src || Object.keys(parsedCourses).length === 0) {
        alert('Primero sube el archivo Excel y la imagen de fondo para ver la Vista Previa.');
        return;
    }
    const offset = (stickyNotes.length % 6) * 25;
    const baseW = Math.min(240, Math.max(140, Math.round(bgImageElement.width * 0.25)));
    const baseH = Math.min(180, Math.max(110, Math.round(bgImageElement.height * 0.18)));
    const startX = Math.round((bgImageElement.width - baseW) / 2) + offset;
    const startY = Math.round((bgImageElement.height - baseH) / 2) + offset;

    const newNote = {
        id: noteIdCounter++,
        x: Math.max(10, startX),
        y: Math.max(10, startY),
        w: baseW,
        h: baseH,
        text: 'Nota adhesiva...\nHaz doble clic o edita abajo.',
        bgColor: '#fef08a',
        textColor: '#1e293b',
        fontSize: 18,
        fontFamily: 'Inter, sans-serif',
        bold: true,
        italic: false,
        textAlign: 'left',
        borderWidth: 1,
        borderColor: '#eab308',
        shadow: true
    };
    stickyNotes.push(newNote);
    activeNoteId = newNote.id;
    activeField = { idPrefix: 'note', noteId: newNote.id, type: 'note', x: newNote.x, y: newNote.y, w: newNote.w, h: newNote.h, maxW: newNote.w };
    syncNotePanel();
    redrawPreviewIfReady();
});

document.getElementById('deleteNoteBtn').addEventListener('click', () => {
    if (activeNoteId === null) return;
    stickyNotes = stickyNotes.filter(n => n.id !== activeNoteId);
    activeNoteId = stickyNotes.length > 0 ? stickyNotes[stickyNotes.length - 1].id : null;
    if (activeNoteId !== null) {
        const n = getActiveNote();
        activeField = { idPrefix: 'note', noteId: n.id, type: 'note', x: n.x, y: n.y, w: n.w, h: n.h, maxW: n.w };
    } else {
        activeField = null;
    }
    syncNotePanel();
    redrawPreviewIfReady();
});

document.querySelectorAll('#noteColorPresets .color-swatch').forEach(btn => {
    btn.addEventListener('click', () => {
        const note = getActiveNote();
        if (!note) return;
        note.bgColor = btn.dataset.color;
        document.getElementById('noteBgColor').value = note.bgColor;
        redrawPreviewIfReady();
    });
});

document.getElementById('noteBoldBtn').addEventListener('click', () => {
    const note = getActiveNote();
    if (!note) return;
    note.bold = !note.bold;
    document.getElementById('noteBoldBtn').classList.toggle('active', note.bold);
    redrawPreviewIfReady();
});

document.getElementById('noteItalicBtn').addEventListener('click', () => {
    const note = getActiveNote();
    if (!note) return;
    note.italic = !note.italic;
    document.getElementById('noteItalicBtn').classList.toggle('active', note.italic);
    redrawPreviewIfReady();
});

const noteInputBindings = [
    ['noteText', 'text', 'string'],
    ['noteBgColor', 'bgColor', 'string'],
    ['noteTextColor', 'textColor', 'string'],
    ['noteFontSize', 'fontSize', 'int', 8],
    ['noteFontFamily', 'fontFamily', 'string'],
    ['noteTextAlign', 'textAlign', 'string'],
    ['noteBorderWidth', 'borderWidth', 'int', 0],
    ['noteBorderColor', 'borderColor', 'string'],
    ['noteShadow', 'shadow', 'bool'],
    ['noteX', 'x', 'int'],
    ['noteY', 'y', 'int'],
    ['noteW', 'w', 'int', 40],
    ['noteH', 'h', 'int', 40]
];

noteInputBindings.forEach(([elId, prop, type, minVal]) => {
    const el = document.getElementById(elId);
    if (!el) return;
    const evtName = (type === 'bool' || el.tagName === 'SELECT') ? 'change' : 'input';
    el.addEventListener(evtName, () => {
        const note = getActiveNote();
        if (!note) return;
        if (type === 'bool') {
            note[prop] = el.checked;
        } else if (type === 'int') {
            const parsed = parseInt(el.value, 10);
            if (!isNaN(parsed)) {
                note[prop] = minVal !== undefined ? Math.max(minVal, parsed) : parsed;
            }
        } else {
            note[prop] = el.value;
        }
        redrawPreviewIfReady();
    });
});

// --- Navegación por pestañas en el panel de controles ---
document.querySelectorAll('.panel-tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
        const targetId = btn.dataset.tab;
        document.querySelectorAll('.panel-tab-btn').forEach(b => b.classList.remove('active'));
        document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));
        btn.classList.add('active');
        const targetPane = document.getElementById(targetId);
        if (targetPane) targetPane.classList.add('active');
    });
});
