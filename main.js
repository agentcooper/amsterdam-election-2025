// Initialize the map centered on Amsterdam
const map = L.map("map").setView([52.3676, 4.9041], 11);

// Add OpenStreetMap tile layer
L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", {
  attribution:
    '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors',
  maxZoom: 19,
}).addTo(map);

// Add info button control
L.Control.InfoButton = L.Control.extend({
  onAdd: function (map) {
    const div = L.DomUtil.create(
      "div",
      "leaflet-control-info-button leaflet-bar",
    );
    div.innerHTML = "ℹ";
    div.onclick = function () {
      sourcesControl.addTo(map);
    };
    return div;
  },
});

const infoButton = new L.Control.InfoButton({ position: "topright" });
infoButton.addTo(map);

// Add sources info control
L.Control.Sources = L.Control.extend({
  onAdd: function (map) {
    const div = L.DomUtil.create("div", "info info-sources");
    div.innerHTML = `
            <h4>Data Sources</h4>
            <h5>Election Data</h5>
            <a href="https://onderzoek.amsterdam.nl/dataset/verkiezingen-tweede-kamer-2025" target="_blank">Amsterdam Research - Tweede Kamerverkiezingen 2025</a>
            <h5>Geographic Data</h5>
            <a href="https://maps.amsterdam.nl/open_geodata/geojson_lnglat.php?KAARTLAAG=INDELING_WIJK&THEMA=gebiedsindeling" target="_blank">Amsterdam Open Geodata - Neighborhoods</a>
            <h5>Party Colors</h5>
            <a href="https://en.wikipedia.org/wiki/List_of_political_parties_in_the_Netherlands" target="_blank">Wikipedia - Political Parties</a>
        `;

    // Prevent click events from propagating to the map
    L.DomEvent.disableClickPropagation(div);

    // Add close button
    const closeBtn = L.DomUtil.create("a", "", div);
    closeBtn.innerHTML = "×";
    closeBtn.style.cssText =
      "position: absolute; top: 5px; right: 8px; font-size: 20px; cursor: pointer; color: #777;";
    closeBtn.onclick = function () {
      map.removeControl(sourcesControl);
    };

    return div;
  },
});

const sourcesControl = new L.Control.Sources({ position: "topright" });

// Party colors from Wikipedia
const partyColors = {
  "GROENLINKS / Partij van de Arbeid (PvdA)": "rgb(91, 196, 34)", // GL color
  D66: "rgb(0, 174, 65)",
  VVD: "rgb(10, 44, 202)",
  DENK: "rgb(0, 183, 178)",
  "PVV (Partij voor de Vrijheid)": "rgb(11, 47, 101)",
  "Partij voor de Dieren": "rgb(0, 107, 45)",
  CDA: "rgb(31, 147, 89)",
  "SP (Socialistische Partij)": "rgb(246, 0, 0)",
  JA21: "rgb(38, 53, 115)",
  BIJ1: "#FFD700", // Gold/Yellow (not in Wikipedia list)
  Volt: "rgb(80, 35, 121)",
  "Forum voor Democratie": "rgb(132, 24, 24)",
  ChristenUnie: "rgb(0, 167, 235)",
  "50PLUS": "rgb(146, 16, 125)",
  BBB: "rgb(148, 193, 31)",
  "Nieuw Sociaal Contract (NSC)": "rgb(240, 196, 0)",
  "Vrede voor Dieren": "#90EE90", // Light green (not in Wikipedia list)
  Piratenpartij: "#660099", // Purple (not in Wikipedia list)
  "Staatkundig Gereformeerde Partij (SGP)": "rgb(234, 91, 11)",
  "Belang Van Nederland (BVNL)": "#FFA500", // Orange (not in Wikipedia list)
  "LP (Libertaire Partij)": "#FFD700", // Gold (not in Wikipedia list)
  "NL PLAN": "#808080", // Gray (not in Wikipedia list)
  "Partij voor de Rechtsstaat": "#696969", // Dim gray (not in Wikipedia list)
  ELLECT: "#A9A9A9", // Dark gray (not in Wikipedia list)
};

// Function to process Excel data
function processExcelData(rawData) {
  const electionData = {};

  // First row is the header
  const headerRow = rawData[0];
  const dataRows = rawData.slice(2); // Skip header and total row

  // Get party names from the header
  const parties = [];
  for (let key in headerRow) {
    if (
      key.startsWith("__EMPTY_") &&
      parseInt(key.replace("__EMPTY_", "")) >= 8
    ) {
      parties.push(headerRow[key]);
    }
  }

  // Process each row
  dataRows.forEach((row) => {
    const wijkcode =
      row[
        "Kiesgerechtigden, blanco/ongeldige stemmen, uitgebrachte geldige stemmen en opkomstpercentage per wijk bij de Tweede Kamerverkiezingen, oktober 2025 (aantallen)"
      ];
    const wijknaam = row["__EMPTY"];
    const stadsdeel = row["__EMPTY_1"];
    const totalVotes = row["__EMPTY_3"]; // geldige stembiljetten

    if (!wijkcode || wijkcode === "Totaal") return;

    const partyResults = {};
    let columnIndex = 8;

    parties.forEach((party) => {
      const votes = row[`__EMPTY_${columnIndex}`] || 0;
      const percentage =
        totalVotes > 0 ? ((votes / totalVotes) * 100).toFixed(2) : 0;
      partyResults[party] = {
        votes: votes,
        percentage: parseFloat(percentage),
      };
      columnIndex++;
    });

    electionData[wijkcode] = {
      code: wijkcode,
      name: wijknaam,
      district: stadsdeel,
      totalVotes: totalVotes,
      turnout: row["__EMPTY_7"],
      parties: partyResults,
    };
  });

  return electionData;
}

// Load GeoJSON and Excel file
Promise.all([
  fetch("wijken.json").then((r) => r.json()),
  fetch("2025_tweede_kamerverkiezingen_wijk_stadsdeel_834f523d95.xlsx")
    .then((r) => r.arrayBuffer())
    .then((data) => {
      const workbook = XLSX.read(data, { type: "array" });
      const worksheet = workbook.Sheets[workbook.SheetNames[0]];
      const rawData = XLSX.utils.sheet_to_json(worksheet);
      return processExcelData(rawData);
    }),
])
  .then(([geoData, electionData]) => {
    const data = geoData;

    // Get winning party for a neighborhood
    function getWinningParty(wijkcode) {
      const electionInfo = electionData[wijkcode];
      if (!electionInfo) return null;

      let maxPercentage = 0;
      let winningParty = null;

      for (const [party, data] of Object.entries(electionInfo.parties)) {
        if (data.percentage > maxPercentage) {
          maxPercentage = data.percentage;
          winningParty = party;
        }
      }

      return winningParty;
    }
    // Add GeoJSON layer to the map
    const geojsonLayer = L.geoJSON(data, {
      style: function (feature) {
        const wijkcode = feature.properties.Wijkcode;
        const winningParty = getWinningParty(wijkcode);
        const color = winningParty ? partyColors[winningParty] : "#999999";

        return {
          fillColor: color,
          weight: 2,
          opacity: 1,
          color: "white",
          dashArray: "3",
          fillOpacity: 0.7,
        };
      },
      onEachFeature: function (feature, layer) {
        // Create popup content
        const props = feature.properties;
        const wijkcode = props.Wijkcode;
        const electionInfo = electionData[wijkcode];

        let popupContent =
          '<div style="font-size: 12px; max-height: 400px; overflow-y: auto;">';
        popupContent += `<strong style="font-size: 14px;">${props.Wijk || "N/A"}</strong><br>`;
        popupContent += `<strong>Stadsdeel:</strong> ${props.Stadsdeel || "N/A"}<br>`;

        if (electionInfo) {
          popupContent += `<strong>Opkomst:</strong> ${electionInfo.turnout}%<br>`;
          popupContent += `<strong>Totaal stemmen:</strong> ${electionInfo.totalVotes.toLocaleString()}<br><br>`;

          // Sort parties by percentage (descending)
          const sortedParties = Object.entries(electionInfo.parties)
            .sort((a, b) => b[1].percentage - a[1].percentage)
            .filter(([_, data]) => data.percentage >= 1); // Only show parties with >= 1%

          const winningParty = sortedParties[0][0];
          const winningColor = partyColors[winningParty];

          popupContent += "<strong>Verkiezingsresultaten (>1%):</strong><br>";
          popupContent +=
            '<table style="width: 100%; margin-top: 5px; border-collapse: collapse;">';

          sortedParties.forEach(([party, data], index) => {
            const isWinner = index === 0;
            const bgColor = isWinner ? winningColor : "transparent";
            const textColor = isWinner ? "white" : "black";
            const fontWeight = isWinner ? "bold" : "normal";

            popupContent += `<tr style="background-color: ${bgColor}; color: ${textColor};">`;
            popupContent += `<td style="padding: 3px 5px 3px ${isWinner ? "5px" : "0"}; font-weight: ${fontWeight};">${isWinner ? "★ " : ""}${party}</td>`;
            popupContent += `<td style="padding: 3px ${isWinner ? "5px" : "0"} 3px 0; text-align: right; font-weight: ${fontWeight};">${data.percentage}%</td>`;
            popupContent += `</tr>`;
          });

          popupContent += "</table>";
        } else {
          popupContent += "<br><em>Geen verkiezingsdata beschikbaar</em>";
        }

        popupContent += "</div>";

        layer.bindPopup(popupContent, { maxWidth: 300 });

        // Add tooltip with neighborhood name
        layer.bindTooltip(props.Wijk, {
          permanent: false,
          direction: "auto",
        });

        // Highlight on hover
        layer.on({
          mouseover: highlightFeature,
          mouseout: resetHighlight,
        });
      },
    }).addTo(map);

    // Fit map to the bounds of the GeoJSON data
    map.fitBounds(geojsonLayer.getBounds());

    function highlightFeature(e) {
      const layer = e.target;
      layer.setStyle({
        weight: 5,
        color: "#666",
        dashArray: "",
        fillOpacity: 0.7,
      });
      layer.bringToFront();
    }

    function resetHighlight(e) {
      geojsonLayer.resetStyle(e.target);
    }

    // Add legend showing winning parties
    const legend = L.control({ position: "bottomright" });

    legend.onAdd = function (map) {
      const div = L.DomUtil.create("div", "info");

      // Collect all winning parties and their colors
      const winningParties = new Set();
      for (const wijkcode in electionData) {
        const party = getWinningParty(wijkcode);
        if (party) winningParties.add(party);
      }

      // Convert to array and sort by party name
      const partiesArray = Array.from(winningParties).sort();

      div.innerHTML = "<h4>Winnende Partijen</h4>";
      div.innerHTML += '<div style="max-height: 300px; overflow-y: auto;">';

      partiesArray.forEach((party) => {
        const shortName = party.split("(")[0].trim(); // Shorten long names
        div.innerHTML +=
          '<i style="background:' +
          partyColors[party] +
          '; width: 14px; height: 14px; display: inline-block; margin-right: 5px; border: 1px solid #ccc;"></i> ' +
          '<span style="font-size: 11px;">' +
          shortName +
          "</span><br>";
      });

      div.innerHTML += "</div>";
      return div;
    };

    legend.addTo(map);
  })
  .catch((error) => {
    console.error("Error loading data:", error);
    alert(
      "Failed to load map data. Please make sure wijken.json and the Excel file are in the same directory.",
    );
  });
