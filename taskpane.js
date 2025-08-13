const API_KEY = "58552b3adbb74323b191b77af029a7ea";

Office.onReady(info => {
  if (info.host === Office.HostType.Excel) {
    document.getElementById("refreshBtn").onclick = refreshStockPrices;

    // Listen for F1 key
    document.addEventListener("keydown", event => {
      if (event.key === "F1") {
        event.preventDefault();
        refreshStockPrices();
      }
    });
  }
});

// Fetch basic price data
async function getQuote(symbol) {
  const url = `https://api.twelvedata.com/quote?symbol=${symbol}&apikey=${API_KEY}`;
  try {
    const response = await fetch(url);
    const data = await response.json();
    if (data && !data.code) {
      return {
        price: parseFloat(data.close) || null,
        prevClose: parseFloat(data.previous_close) || null,
        pe: parseFloat(data.pe) || null,
        marketCap: data.market_cap ? (parseFloat(data.market_cap) / 1e6) : null, // millions
        revenue: data.revenue ? (parseFloat(data.revenue) / 1e6) : null // millions
      };
    }
  } catch (err) {
    console.error("Error fetching data:", err);
  }
  return {};
}

function isFXSymbol(symbol) {
  return symbol.includes("/") || /^[A-Za-z]{6}$/.test(symbol);
}

async function refreshStockPrices() {
  const showPrevClose = document.getElementById("showPrevClose").checked;
  const showPE = document.getElementById("showPE").checked;
  const showMarketCap = document.getElementById("showMarketCap").checked;
  const showRevenue = document.getElementById("showRevenue").checked;

  await Excel.run(async context => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const usedRange = sheet.getUsedRange();
    usedRange.load("values, rowCount");

    await context.sync();

    // Set headers
    sheet.getCell(0, 0).values = [["Symbol"]];
    sheet.getCell(0, 1).values = [["Price"]];
    if (showPrevClose) sheet.getCell(0, 2).values = [["Prev Close"]];
    if (showPE) sheet.getCell(0, 3).values = [["P/E"]];
    if (showMarketCap) sheet.getCell(0, 4).values = [["Mkt Cap (M)"]];
    if (showRevenue) sheet.getCell(0, 5).values = [["Revenue (M)"]];

    const data = usedRange.values;

    for (let r = 1; r < data.length; r++) {
      const symbol = data[r][0]?.toString().trim();
      if (symbol) {
        const isFX = isFXSymbol(symbol);
        let quote = {};
        if (!isFX) {
          quote = await getQuote(symbol);
        } else {
          const priceOnly = await getQuote(symbol);
          quote.price = priceOnly.price;
        }

        if (quote.price != null) sheet.getCell(r, 1).values = [[quote.price]];
        if (showPrevClose && !isFX) sheet.getCell(r, 2).values = [[quote.prevClose || ""]];
        if (showPE && !isFX) sheet.getCell(r, 3).values = [[quote.pe || ""]];
        if (showMarketCap && !isFX) sheet.getCell(r, 4).values = [[quote.marketCap || ""]];
        if (showRevenue && !isFX) sheet.getCell(r, 5).values = [[quote.revenue || ""]];
      }
    }

    await context.sync();
  });
}
