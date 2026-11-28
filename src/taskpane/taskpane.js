
/*
 * Zaaglijst Optimizer - Excel invoegtoepassing
 */

/* global console, document, Excel, Office, navigator */

let partsData = [];
let excelDocumentName = "Document";

// INITIALISEREN

Office.onReady((info) => {

    if (info.host === Office.HostType.Excel) {

        const loadButton = document.getElementById("loadParts");
        const unloadButton = document.getElementById("unloadParts");
        const copyButton = document.getElementById("copyParts");
        const downloadButton = document.getElementById("downloadCsv");

        if (loadButton) {
            loadButton.onclick = loadParts;
        }

        if (unloadButton) {
            unloadButton.onclick = unloadParts;
        }

        if (copyButton) {
            copyButton.onclick = copyParts;
        }

        if (downloadButton) {
            downloadButton.onclick = downloadCsv;
        }

        setStatus("Gereed. Laad je onderdelen om te beginnen.");
    }
});

// STATUSMELDINGEN

function setStatus(message) {

    const status = document.getElementById("status");

    if (status) {
        status.textContent = message;
    }
}

// BESTANDSNAAM OPHALEN

async function getDocumentName(context) {

    const workbook = context.workbook;

    workbook.load("name");

    await context.sync();

    if (workbook.name && workbook.name.trim() !== "") {

        return workbook.name.replace(/\.[^/.]+$/, "");
    }

    return "Document";
}

// ONDERDELEN LADEN VANUIT EXCEL

async function loadParts() {

    try {

        setStatus("Onderdelen worden geladen vanuit Excel...");

        await Excel.run(async (context) => {

            const sheet = context.workbook.worksheets.getItem("Cutlist export");

            const range = sheet.getRange("A2:K451");

            range.load("values");

            await context.sync();

            partsData = range.values

                .filter(row =>
                    row[0] !== "" &&
                    row[1] !== "" &&
                    Number(row[2]) > 0 &&
                    (
                        row[5] === true ||
                        row[5] === 1 ||
                        String(row[5]).toLowerCase() === "true"
                    )
                )

                .map(row => ({

                    length: row[0],
                    width: row[1],
                    quantity: row[2],
                    material: row[3],
                    label: row[4],
                    enabled: true,
                    grain: row[6],
                    topBand: row[7],
                    leftBand: row[8],
                    bottomBand: row[9],
                    rightBand: row[10]

                }));

            // Excel-bestandsnaam ophalen
            excelDocumentName = await getDocumentName(context);

        });

        const preview = document.getElementById("preview");

        if (preview) {
            preview.value = JSON.stringify(partsData, null, 2);
        }

        setStatus(partsData.length + " onderdelen succesvol geladen.");

    } catch (error) {

        console.error(error);

        setStatus("Fout bij het laden van de onderdelen: " + error.message);
    }
}

// ONDERDELEN VERWIJDEREN

function unloadParts() {

    partsData = [];

    const preview = document.getElementById("preview");

    if (preview) {
        preview.value = "";
    }

    setStatus("Alle onderdelen zijn succesvol verwijderd.");
}

// ONDERDELEN KOPIËREN

async function copyParts() {

    try {

        if (partsData.length === 0) {

            setStatus("Laad eerst de onderdelen vanuit Excel.");

            return;
        }

        const headers = [

            "Lengte",
            "Breedte",
            "Aantal",
            "Materiaal",
            "Onderdeel",
            "Ingeschakeld",
            "Nerfrichting",
            "Kantenband boven",
            "Kantenband links",
            "Kantenband onder",
            "Kantenband rechts"

        ];

        const rows = partsData.map(part => [

            part.length,
            part.width,
            part.quantity,
            part.material,
            part.label,
            part.enabled,
            part.grain,
            part.topBand,
            part.leftBand,
            part.bottomBand,
            part.rightBand

        ]);

        const text = [headers, ...rows]

            .map(row => row.join("\t"))

            .join("\n");

        await navigator.clipboard.writeText(text);

        setStatus("Onderdelen succesvol gekopieerd.");

    } catch (error) {

        console.error(error);

        setStatus("Kopiëren mislukt: " + error.message);
    }
}

// CSV-WAARDEN OPMAKEN

function csvValue(value) {

    if (value === null || value === undefined) {
        return "";
    }

    const text = String(value);

    return '"' + text.replace(/"/g, '""') + '"';
}

// CSV-BESTAND DOWNLOADEN

function downloadCsv() {

    try {

        if (partsData.length === 0) {

            setStatus("Laad eerst de onderdelen voordat je het CSV-bestand downloadt.");

            return;
        }

        const headers = [

            "Length",
            "Width",
            "Qty",
            "Material",
            "Label",
            "Enabled",
            "Grain direction",
            "Top band",
            "Left band",
            "Bottom band",
            "Right band"

        ];

        const rows = partsData.map(part => [

            part.length,
            part.width,
            part.quantity,
            part.material,
            part.label,
            "TRUE",
            part.grain,
            part.topBand,
            part.leftBand,
            part.bottomBand,
            part.rightBand

        ]);

        const csvContent = [

            headers,
            ...rows

        ]

            .map(row => row.map(csvValue).join(","))

            .join("\r\n");

        const blob = new Blob(

            ["\uFEFF" + csvContent],

            { type: "text/csv;charset=utf-8;" }

        );

        const url = URL.createObjectURL(blob);

        const link = document.createElement("a");

        link.href = url;

        // Excel-bestandsnaam gebruiken voor de CSV
        const safeFileName = excelDocumentName

            .replace(/[<>:"/\\|?*]/g, "_")

            .trim();

        link.download =
            (safeFileName || "Document") + " Cutlist Optimizer.csv";

        document.body.appendChild(link);

        link.click();

        document.body.removeChild(link);

        setTimeout(() => URL.revokeObjectURL(url), 1000);

        setStatus("Je CSV-bestand is succesvol aangemaakt en gedownload!");

    } catch (error) {

        console.error(error);

        setStatus("Er is een fout opgetreden bij het downloaden: " + error.message);
    }
}
