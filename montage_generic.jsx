// ============================================================
// Brico Zamzam - Generic Dynamic Montage Sheet Generator
// ============================================================

app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;

try {
    var scriptDir = $.fileName.replace("montage_generic.jsx", "");
    var configFile = new File(scriptDir + "config.json");
    if (!configFile.exists) {
        configFile = new File(Folder.startup + "/config.json");
    }
    configFile.open("r");
    var configData = configFile.read();
    configFile.close();

    function getConfigValue(json, key) {
        var regex = new RegExp('"' + key + '"\\s*:\\s*("([^"]*)"|(-?\\d+(\\.\\d+)?)|(true|false))');
        var match = json.match(regex);
        if (match) {
            if (match[2] !== undefined) return match[2];
            if (match[3] !== undefined) return match[3];
            return match[5];
        }
        return "";
    }

    var aiFolderPath     = getConfigValue(configData, "images_folder");
    var csvFilePath      = getConfigValue(configData, "csv_path");
    var paperSize        = getConfigValue(configData, "paper_size") || "Auto";
    var templateName     = getConfigValue(configData, "template_name") || "template_mall.ai";
    
    var configCols       = getConfigValue(configData, "cols");
    var configRows       = getConfigValue(configData, "rows");
    var configPageW      = getConfigValue(configData, "page_w_mm");
    var configPageH      = getConfigValue(configData, "page_h_mm");
    var configDuplicate  = getConfigValue(configData, "duplicate_on_page");
    var configCapCols    = getConfigValue(configData, "cap_cols");
    var configCapRows    = getConfigValue(configData, "cap_rows");
    var designKey        = getConfigValue(configData, "design_key") || "mall";

    var duplicateOnPage  = (configDuplicate === "true" || configDuplicate === true);
    
    var MM = 2.834645;
    var PAGE_W = 420 * MM; // Default A3
    var PAGE_H = 297 * MM;

    if (configPageW !== "") PAGE_W = parseFloat(configPageW) * MM;
    if (configPageH !== "") PAGE_H = parseFloat(configPageH) * MM;

    var templatePath = scriptDir + templateName;
    var templateFile = new File(templatePath);
    var aiFolder = new Folder(aiFolderPath);
    var outputFolder = new Folder(aiFolderPath);

    if (!templateFile.exists) {
        // Fallback to template_mall.ai in script dir if specific not found
        templatePath = scriptDir + "template_mall.ai";
        templateFile = new File(templatePath);
    }

    if (!templateFile.exists) { alert("Template not found:\n" + templatePath); throw new Error("stop"); }
    if (!aiFolder.exists) { alert("AI folder not found:\n" + aiFolderPath); throw new Error("stop"); }

    // ===== Outlines Drawing helper =====
    function drawOutlines(doc, abX, abY, cols, rows, cardW, cardH, marginX, marginY, pageW, pageH) {
        var layer;
        try { layer = doc.layers.getByName("Outlines"); }
        catch (e) { layer = doc.layers.add(); layer.name = "Outlines"; }
        layer.locked = false;

        var startX = abX + marginX;
        var topY = abY;
        var botY = abY - pageH;

        function makeBlack() {
            var c = new CMYKColor();
            c.cyan = 0; c.magenta = 0; c.yellow = 0; c.black = 100;
            return c;
        }

        for (var c = 0; c <= cols; c++) {
            var x = startX + c * cardW;
            var line = doc.pathItems.add();
            line.stroked = true; line.filled = false;
            line.strokeColor = makeBlack(); line.strokeWidth = 0.25;
            line.setEntirePath([[x, topY], [x, botY]]);
            line.moveToBeginning(layer);
        }

        var totalW = cols * cardW;
        for (var r = 0; r <= rows; r++) {
            var y = abY - marginY - r * cardH;
            var line2 = doc.pathItems.add();
            line2.stroked = true; line2.filled = false;
            line2.strokeColor = makeBlack(); line2.strokeWidth = 0.25;
            line2.setEntirePath([[startX, y], [startX + totalW, y]]);
            line2.moveToBeginning(layer);
        }
    }

    // Filter files to place (ignore montage finals and templates)
    var allFiles = aiFolder.getFiles("*.ai");
    var filteredFiles = [];
    for (var f = 0; f < allFiles.length; f++) {
        var fname = allFiles[f].name;
        var isMontage = (fname.indexOf("montage_") === 0 && (fname.indexOf("_final.ai") !== -1 || fname.indexOf("_final.pdf") !== -1));
        if (allFiles[f].fsName !== templateFile.fsName && !isMontage) {
            filteredFiles.push(allFiles[f]);
        }
    }
    allFiles = filteredFiles;

    // Read CSV to respect quantities
    if (csvFilePath) {
        var csvFile = new File(csvFilePath);
        if (csvFile.exists) {
            csvFile.open("r");
            var content = csvFile.read().replace(/\r\n/g, "\n").replace(/\r/g, "\n");
            csvFile.close();
            var lines = content.split("\n");
            var qtyMap = {};
            for (var i = 1; i < lines.length; i++) {
                var line = lines[i].replace(/^\s+|\s+$/g, "");
                if (line === "") continue;
                var parts = line.split(";");
                if (parts.length >= 5) {
                    var ref = String(parts[1]).replace(/^\s+|\s+$/g, "");
                    var safeRef = ref.replace(/[\/\\:*?"<>|]/g, "_");
                    var qty = parseInt(parts[4]);
                    if (isNaN(qty) || qty < 1) qty = 1;
                    qtyMap[safeRef] = qty;
                }
            }
            var expandedFiles = [];
            for (var f = 0; f < allFiles.length; f++) {
                var safeRef = allFiles[f].name.replace(/\.ai$/i, "");
                var qty = qtyMap[safeRef] || 1;
                for (var q = 0; q < qty; q++) {
                    expandedFiles.push(allFiles[f]);
                }
            }
            allFiles = expandedFiles;
        }
    }

    if (allFiles.length === 0) { 
        alert("No product tickets found to place!"); 
        throw new Error("stop"); 
    }
    allFiles.sort(function (a, b) { return a.name > b.name ? 1 : -1; });

    // Open template
    app.open(templateFile);
    var printDoc = app.activeDocument;

    // Get dynamic card size by placing a temporary file
    var tempPlaced = printDoc.placedItems.add();
    tempPlaced.file = allFiles[0];
    var CARD_W = tempPlaced.width;
    var CARD_H = tempPlaced.height;
    tempPlaced.remove();

    // Determine COLS and ROWS
    var COLS = 1;
    var ROWS = 1;

    if (configCols !== "" && configCols !== null && configCols !== undefined) {
        COLS = parseInt(configCols);
    } else {
        COLS = Math.floor(PAGE_W / CARD_W);
        if (configCapCols !== "") {
            var capC = parseInt(configCapCols);
            if (COLS > capC) COLS = capC;
        }
    }

    if (configRows !== "" && configRows !== null && configRows !== undefined) {
        ROWS = parseInt(configRows);
    } else {
        ROWS = Math.floor(PAGE_H / CARD_H);
        if (configCapRows !== "") {
            var capR = parseInt(configCapRows);
            if (ROWS > capR) ROWS = capR;
        }
    }

    if (COLS < 1) COLS = 1;
    if (ROWS < 1) ROWS = 1;

    var PER_PAGE = COLS * ROWS;
    var totalPages = 1;

    if (duplicateOnPage) {
        // One unique product per sheet (duplicate card across all slots on the sheet)
        totalPages = allFiles.length;
    } else {
        totalPages = Math.ceil(allFiles.length / PER_PAGE);
    }

    var MARGIN_X = (PAGE_W - (COLS * CARD_W)) / 2;
    var MARGIN_Y = (PAGE_H - (ROWS * CARD_H)) / 2;

    // Set up artboards
    var currentAB = printDoc.artboards.length;

    // Force first artboard size
    if (currentAB > 0) {
        var ab0 = printDoc.artboards[0];
        var rect0 = ab0.artboardRect;
        ab0.artboardRect = [rect0[0], rect0[1], rect0[0] + PAGE_W, rect0[1] - PAGE_H];
    }

    if (currentAB > totalPages) {
        for (var d = currentAB - 1; d >= totalPages; d--) printDoc.artboards.remove(d);
    } else if (currentAB < totalPages) {
        var gap = 20 * MM;
        var ab0 = printDoc.artboards[0].artboardRect;
        var startX = ab0[0];
        var startY = ab0[1];
        var abPerRow = 5;

        for (var a = currentAB; a < totalPages; a++) {
            var col = a % abPerRow;
            var row = Math.floor(a / abPerRow);
            var newLeft = startX + col * (PAGE_W + gap);
            var newTop = startY - row * (PAGE_H + gap);
            printDoc.artboards.add([newLeft, newTop, newLeft + PAGE_W, newTop - PAGE_H]);
        }
    }

    // Retrieve final artboard positions
    var allAB = [];
    for (var ab2 = 0; ab2 < printDoc.artboards.length; ab2++) {
        var abRect2 = printDoc.artboards[ab2].artboardRect;
        allAB.push({ x: abRect2[0], y: abRect2[1] });
    }
    allAB.sort(function (a, b) {
        if (Math.abs(a.y - b.y) > 10) return b.y - a.y;
        return a.x - b.x;
    });

    // Place cards on grid
    var cardIndex = 0;

    for (var page = 0; page < totalPages; page++) {
        var abX = allAB[page].x;
        var abY = allAB[page].y;

        if (duplicateOnPage) {
            // Duplicate the exact same card in all slots of this sheet
            for (var pos = 0; pos < PER_PAGE; pos++) {
                var col = pos % COLS;
                var row = Math.floor(pos / COLS);
                var placed = printDoc.placedItems.add();
                placed.file = allFiles[page];
                placed.width = CARD_W;
                placed.height = CARD_H;
                placed.left = abX + MARGIN_X + col * CARD_W;
                placed.top = abY - MARGIN_Y - row * CARD_H;
            }
        } else {
            // Sequentially place different cards across sheet slots
            for (var pos = 0; pos < PER_PAGE && cardIndex < allFiles.length; pos++) {
                var col = pos % COLS;
                var row = Math.floor(pos / COLS);
                var placed = printDoc.placedItems.add();
                placed.file = allFiles[cardIndex];
                placed.width = CARD_W;
                placed.height = CARD_H;
                placed.left = abX + MARGIN_X + col * CARD_W;
                placed.top = abY - MARGIN_Y - row * CARD_H;
                cardIndex++;
            }
        }

        drawOutlines(printDoc, abX, abY, COLS, ROWS, CARD_W, CARD_H, MARGIN_X, MARGIN_Y, PAGE_W, PAGE_H);
    }

    // Save final AI and PDF
    var aiOutput = new File(outputFolder.fsName + "\\montage_" + designKey + "_final.ai");
    var aiOptions = new IllustratorSaveOptions();
    aiOptions.compatibility = Compatibility.ILLUSTRATOR24;
    printDoc.saveAs(aiOutput, aiOptions);

    var pdfOutput = new File(outputFolder.fsName + "\\montage_" + designKey + "_final.pdf");
    var pdfOptions = new PDFSaveOptions();
    printDoc.saveAs(pdfOutput, pdfOptions);

    printDoc.close(SaveOptions.DONOTSAVECHANGES);

} finally {
    app.userInteractionLevel = UserInteractionLevel.DISPLAYALERTS;
}
