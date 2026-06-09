// ============================================================
// Brico Zamzam v6.1 - Generic In-Memory Product Card Updater
// FIX: Reopens fresh template for every product (saveCopyAs not
//      available in all AI versions) — template is never corrupted
// FIX: eval() JSON parser — handles null, booleans, arrays
// FIX: Per-product try/catch — one bad product never kills the run
// FIX: Writes updater_log.txt for diagnostics
// FIX v6.1: Recovery block always closes+reopens template cleanly
//           (previously only reopened when doc count was 0)
// ============================================================

app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;

var logLines = [];
function logMsg(msg) { logLines.push(msg); }

try {
    var scriptDir = $.fileName.replace(/[\/\\][^\/\\]*$/, "") + "/";
    var configFile = new File(scriptDir + "config.json");
    if (!configFile.exists) configFile = new File(Folder.startup + "/config.json");
    if (!configFile.exists) { alert("config.json not found!"); exit(); }

    configFile.open("r");
    var configRaw = configFile.read();
    configFile.close();

    // FIX: eval() is the correct ExtendScript JSON parser — handles null/bool/array
    var cfg;
    try { cfg = eval("(" + configRaw + ")"); }
    catch (evalErr) { alert("config.json parse error: " + evalErr); exit(); }

    var imageFolderPath = cfg.images_folder || "";
    var csvFilePath     = cfg.csv_path      || "";

    var imageFolder = new Folder(imageFolderPath);
    var csvFile     = new File(csvFilePath);

    if (!imageFolder.exists) { alert("Images folder not found:\n" + imageFolderPath); exit(); }
    if (!csvFile.exists)     { alert("CSV not found:\n" + csvFilePath); exit(); }

    // Store the template path from the currently open document
    var templateDoc  = app.activeDocument;
    var templatePath = templateDoc.fullName.fsName;
    logMsg("Template: " + templatePath);

    function unlockAll(d) {
        for (var L = 0; L < d.layers.length; L++) {
            d.layers[L].locked = false; d.layers[L].visible = true;
            for (var SL = 0; SL < d.layers[L].layers.length; SL++) {
                d.layers[L].layers[SL].locked = false;
                d.layers[L].layers[SL].visible = true;
            }
        }
    }
    unlockAll(templateDoc);

    // Read CSV
    csvFile.open("r");
    var content = csvFile.read();
    csvFile.close();
    content = content.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
    var lines  = content.split("\n");
    var products = [];
    for (var i = 1; i < lines.length; i++) {
        var line = lines[i].replace(/^\s+|\s+$/g, "");
        if (line === "") continue;
        var parts = line.split(";");
        if (parts.length >= 4) {
            products.push({
                name  : String(parts[0]).replace(/^\s+|\s+$/g, ""),
                ref   : String(parts[1]).replace(/^\s+|\s+$/g, ""),
                price : String(parts[2]).replace(/^\s+|\s+$/g, ""),
                image : String(parts[3]).replace(/^\s+|\s+$/g, "") + ".png",
                qty   : parseInt(parts[4]) || 1
            });
        }
    }
    logMsg("Products to process: " + products.length);
    if (products.length === 0) {
        templateDoc.close(SaveOptions.DONOTSAVECHANGES);
        exit();
    }

    function updateItems(items, product) {
        for (var j = 0; j < items.length; j++) {
            var item = items[j];
            var n = item.name || "";
            try {
                if (item.typename === "TextFrame") {
                    if (n.indexOf("PRODUCT_NAME_1")   === 0) item.contents = product.name;
                    if (n.indexOf("PRODUCT_REF_1")    === 0) item.contents = product.ref;
                    if (n.indexOf("PRODUCT_PRICE_INT") === 0) item.contents = product.price;
                }
                if (item.typename === "PlacedItem" && n.indexOf("PRODUCT_IMAGE_1") === 0) {
                    var imgFile = new File(imageFolder.fsName + "/" + product.image);
                    if (imgFile.exists) {
                        try { item.layer.locked = false; item.locked = false; item.relink(imgFile); }
                        catch(re) { logMsg("Relink warn " + product.ref + ": " + re); }
                    } else {
                        logMsg("Image missing: " + product.image);
                    }
                }
                if (item.typename === "GroupItem") updateItems(item.pageItems, product);
            } catch(ie) { logMsg("Item err " + product.ref + ": " + ie); }
        }
    }

    var savedCount = 0;
    var failCount  = 0;

    for (var p = 0; p < products.length; p++) {
        var product = products[p];
        try {
            unlockAll(templateDoc);
            updateItems(templateDoc.pageItems, product);

            var safeRef = product.ref.replace(/[\/\\:*?"<>|]/g, "_");
            var outFile = new File(imageFolder.fsName + "/" + safeRef + ".ai");
            var aiOpts  = new IllustratorSaveOptions();
            aiOpts.compatibility  = Compatibility.ILLUSTRATOR24;
            aiOpts.flattenOutput  = OutputFlattening.PRESERVEAPPEARANCE;

            // Save current state as the product file
            templateDoc.saveAs(outFile, aiOpts);
            savedCount++;
            logMsg("OK: " + safeRef + ".ai");

            // Close the now-renamed doc and reopen the original template for next product
            templateDoc.close(SaveOptions.DONOTSAVECHANGES);
            if (p < products.length - 1) {
                app.open(new File(templatePath));
                templateDoc = app.activeDocument;
                unlockAll(templateDoc);
            }
        } catch (pe) {
            failCount++;
            logMsg("FAIL " + product.ref + ": " + pe);
            // Recovery: always close any open doc and reopen clean template
            try {
                // Close whatever is open (may be partial outFile or nothing)
                try { if (app.documents.length > 0) app.activeDocument.close(SaveOptions.DONOTSAVECHANGES); } catch(e2){}
                app.open(new File(templatePath));
                templateDoc = app.activeDocument;
                unlockAll(templateDoc);
            } catch(re2) { logMsg("Recovery failed: " + re2); }
        }
    }

    // Close any leftover open document
    try { if (app.documents.length > 0) app.activeDocument.close(SaveOptions.DONOTSAVECHANGES); } catch(e){}

    // Write diagnostics log
    try {
        var logFile = new File(imageFolder.fsName + "/updater_log.txt");
        logFile.open("w");
        logFile.writeln("=== Zamzam Updater Log ===");
        logFile.writeln("Saved: " + savedCount + "  Failed: " + failCount + "  Total: " + products.length);
        logFile.writeln("");
        for (var lx = 0; lx < logLines.length; lx++) logFile.writeln(logLines[lx]);
        logFile.close();
    } catch(le){}

} catch (globalErr) {
    try {
        var ef = new File(Folder.temp + "/zamzam_updater_crash.txt");
        ef.open("w");
        ef.writeln("CRASH: " + globalErr);
        for (var lx2 = 0; lx2 < logLines.length; lx2++) ef.writeln(logLines[lx2]);
        ef.close();
    } catch(e3){}
    alert("Updater crashed: " + globalErr);
} finally {
    app.userInteractionLevel = UserInteractionLevel.DISPLAYALERTS;
}
