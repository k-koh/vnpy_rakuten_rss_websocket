using ExcelDna.Integration;
using Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;
//using ExcelDna.Util;

public static class OptionSheetReader
{
    // 設定 sheet layout (ATM ±22000, 500 step => 89 strikes per month)
    // Row 8-9: NVI/VIX, Row 10-11: Month 1/2 Future
    private const int FirstRow = 8;
    private const int Month1StartRow = 12;
    private const int Month1EndRow = 100;
    private const int Month2StartRow = 102;
    private const int Month2EndRow = 190;
    private const int LastRow = Month2EndRow;

    public static List<OptionRow> ReadOptionRows()
    {
        List<OptionRow> list = new List<OptionRow>();
        dynamic sheet = FindSettingsSheet();
        if (sheet == null) return list;
        // Call data: AN~BG (columns 40~59), Put data: BH~CA (columns 60~79)
        // 末尾の BG / CA は建玉残高。=RssFOPMarket(code,"建玉") を入れておく
        // （OptionSymbolSetup.bas の AddOpenInterestColumns が書く）。
        // We'll use Excel column letters for mapping
        string[] callCols = { "AN", "AO", "AP", "AQ", "AR", "AS", "AT", "AU", "AV", "AW", "AX", "AY", "AZ", "BA", "BB", "BC", "BD", "BE", "BF", "BG" };
        string[] putCols  = { "BH", "BI", "BJ", "BK", "BL", "BM", "BN", "BO", "BP", "BQ", "BR", "BS", "BT", "BU", "BV", "BW", "BX", "BY", "BZ", "CA" };

        for (int row = FirstRow; row <= LastRow; row++)
        {
            // --- Call data ---
            var callSymbol = Get(sheet, callCols[0], row);
            if (!string.IsNullOrWhiteSpace(callSymbol))
            {
                var obj = new OptionRow
                {
                    Symbol = callSymbol,
                    SymbolName = Get(sheet, callCols[1], row),
                    TradingUnit = Get(sheet, callCols[2], row),
                    DerivMonth = Get(sheet, callCols[3], row),
                    PutOrCall = Get(sheet, callCols[4], row),
                    StrikePrice = Get(sheet, callCols[5], row),
                    TradeStart = Get(sheet, callCols[6], row),
                    TradeEnd = Get(sheet, callCols[7], row),
                    Sell1_Price = Get(sheet, callCols[8], row),
                    Sell1_Qty = Get(sheet, callCols[9], row),
                    Buy1_Price = Get(sheet, callCols[10], row),
                    Buy1_Qty = Get(sheet, callCols[11], row),
                    CurrentPrice = Get(sheet, callCols[12], row),
                    TradingVolume = Get(sheet, callCols[13], row),
                    TradingValue = Get(sheet, callCols[14], row),
                    OpeningPrice = Get(sheet, callCols[15], row),
                    HighPrice = Get(sheet, callCols[16], row),
                    LowPrice = Get(sheet, callCols[17], row),
                    PreviousClose = Get(sheet, callCols[18], row),
                    OpenInterest = Get(sheet, callCols[19], row)
                };
                list.Add(obj);
            }
            // --- Put data ---
            var putSymbol = Get(sheet, putCols[0], row);
            if (!string.IsNullOrWhiteSpace(putSymbol))
            {
                var obj = new OptionRow
                {
                    Symbol = putSymbol,
                    SymbolName = Get(sheet, putCols[1], row),
                    TradingUnit = Get(sheet, putCols[2], row),
                    DerivMonth = Get(sheet, putCols[3], row),
                    PutOrCall = Get(sheet, putCols[4], row),
                    StrikePrice = Get(sheet, putCols[5], row),
                    TradeStart = Get(sheet, putCols[6], row),
                    TradeEnd = Get(sheet, putCols[7], row),
                    Sell1_Price = Get(sheet, putCols[8], row),
                    Sell1_Qty = Get(sheet, putCols[9], row),
                    Buy1_Price = Get(sheet, putCols[10], row),
                    Buy1_Qty = Get(sheet, putCols[11], row),
                    CurrentPrice = Get(sheet, putCols[12], row),
                    TradingVolume = Get(sheet, putCols[13], row),
                    TradingValue = Get(sheet, putCols[14], row),
                    OpeningPrice = Get(sheet, putCols[15], row),
                    HighPrice = Get(sheet, putCols[16], row),
                    LowPrice = Get(sheet, putCols[17], row),
                    PreviousClose = Get(sheet, putCols[18], row),
                    OpenInterest = Get(sheet, putCols[19], row)
                };
                list.Add(obj);
            }
        }
        // Add Symbol for VICalculation index
        var viSymbol = "NVI-E";
        if (!string.IsNullOrWhiteSpace(viSymbol))
        {
            double viValue = OptionSheetReader.CalculateNikkeiVI(out double viM1Value);
            string vi = viValue.ToString("F2"); // Convert to string with 2 decimal places
            list.Add(CreateViM1Row(viM1Value.ToString("F2")));
            var obj = new OptionRow
            {
                Symbol = viSymbol,
                SymbolName  = "NVI-E",
                TradingUnit = "1",
                DerivMonth  = "vi-n1",
                PutOrCall   = "V",
                StrikePrice = "0",
                TradeStart  = "",
                TradeEnd    = "2026/02/12",
                Sell1_Price = vi,
                Sell1_Qty   = "1",
                Buy1_Price  = vi,
                Buy1_Qty    = "1",
                CurrentPrice= vi,
                TradingVolume="0",
                TradingValue="0",
                OpeningPrice= vi,
                HighPrice   = vi,
                LowPrice    = vi,
                PreviousClose= vi
            };
            list.Add(obj);
        }
        return list;
    }

    // 1限月だけのVI。銘柄名の問い合わせキーは "vi-m1-V-1"。
    private const string ViM1Symbol = "NVI-M1";
    private const string ViM1DerivMonth = "vi-m1";

    private static OptionRow CreateViM1Row(string vi)
    {
        return new OptionRow
        {
            Symbol = ViM1Symbol,
            SymbolName  = ViM1Symbol,
            TradingUnit = "1",
            DerivMonth  = ViM1DerivMonth,
            PutOrCall   = "V",
            StrikePrice = "0",
            TradeStart  = "",
            TradeEnd    = "2026/02/12",
            Sell1_Price = vi,
            Sell1_Qty   = "1",
            Buy1_Price  = vi,
            Buy1_Qty    = "1",
            CurrentPrice= vi,
            TradingVolume="0",
            TradingValue="0",
            OpeningPrice= vi,
            HighPrice   = vi,
            LowPrice    = vi,
            PreviousClose= vi
        };
    }

    public static Dictionary<string, OptionContract> ReadOptionContracts()
    {
        Dictionary<string, OptionContract> contracts = new Dictionary<string, OptionContract>();
        dynamic sheet = FindSettingsSheet();
        if (sheet == null) return contracts;
        string[] callCols = { "AN", "AO", "AP", "AQ", "AR", "AS", "AT", "AU" };
        string[] putCols = { "BH", "BI", "BJ", "BK", "BL", "BM", "BN", "BO" };

        for (int row = FirstRow; row <= LastRow; row++)
        {
            // --- Call data ---
            var callSymbol = Get(sheet, callCols[0], row);
            if (!string.IsNullOrWhiteSpace(callSymbol))
            {
                var contract = new OptionContract
                {
                    Symbol = callSymbol,
                    SymbolName = Get(sheet, callCols[1], row),
                    TradingUnit = Get(sheet, callCols[2], row),
                    DerivMonth = Get(sheet, callCols[3], row),
                    PutOrCall = Get(sheet, callCols[4], row),
                    StrikePrice = Get(sheet, callCols[5], row),
                    TradeStart = Get(sheet, callCols[6], row),
                    TradeEnd = Get(sheet, callCols[7], row)
                };
                contracts[callSymbol] = contract;
            }
            // --- Put data ---
            var putSymbol = Get(sheet, putCols[0], row);
            if (!string.IsNullOrWhiteSpace(putSymbol))
            {
                var contract = new OptionContract
                {
                    Symbol = putSymbol,
                    SymbolName = Get(sheet, putCols[1], row),
                    TradingUnit = Get(sheet, putCols[2], row),
                    DerivMonth = Get(sheet, putCols[3], row),
                    PutOrCall = Get(sheet, putCols[4], row),
                    StrikePrice = Get(sheet, putCols[5], row),
                    TradeStart = Get(sheet, putCols[6], row),
                    TradeEnd = Get(sheet, putCols[7], row)
                };
                contracts[putSymbol] = contract;
            }
        }
        // Add Symbol for VICalculation index
        var viSymbol = "NVI-E";
        if (!string.IsNullOrWhiteSpace(viSymbol))
        {
            var contract = new OptionContract
            {
                Symbol = viSymbol,
                SymbolName  = "NVI-E",
                TradingUnit = "1",
                DerivMonth  = "vi-n1",
                PutOrCall   = "V",
                StrikePrice = "0",
                TradeStart  = "",
                TradeEnd    = "2026/02/12"
            };
            contracts[viSymbol] = contract;
        }
        // StrikePrice は "0" のまま。0以外だと vnpy 側がオプションとして登録する。
        contracts[ViM1Symbol] = new OptionContract
        {
            Symbol = ViM1Symbol,
            SymbolName  = ViM1Symbol,
            TradingUnit = "1",
            DerivMonth  = ViM1DerivMonth,
            PutOrCall   = "V",
            StrikePrice = "0",
            TradeStart  = "",
            TradeEnd    = "2026/02/12"
        };
        return contracts;
    }


    /// <summary>
    /// 設定シート全体の建玉残高を {限月-売買区分-権利行使価格: 残高} で返す。
    /// キーは ReadSymbolNames と同じ形（例: 26-11-C-68000）。
    /// 建玉は1日1回しか変わらないので、配信ではなくこの一括読みで渡す。
    /// </summary>
    public static Dictionary<string, string> ReadOpenInterest()
    {
        Dictionary<string, string> result = new Dictionary<string, string>();
        dynamic sheet = FindSettingsSheet();
        if (sheet == null) return result;
        // 銘柄コード, 限月, 売買区分, 権利行使価格, 建玉残高
        string[] callCols = { "AN", "AQ", "AR", "AS", "BG" };
        string[] putCols  = { "BH", "BK", "BL", "BM", "CA" };

        for (int row = FirstRow; row <= LastRow; row++)
        {
            foreach (string[] cols in new[] { callCols, putCols })
            {
                var symbol = Get(sheet, cols[0], row);
                if (string.IsNullOrWhiteSpace(symbol)) continue;

                string openInterest = Get(sheet, cols[4], row);
                if (string.IsNullOrWhiteSpace(openInterest)) continue;

                string DerivMonth  = Get(sheet, cols[1], row);
                string PutOrCall   = Get(sheet, cols[2], row);
                string StrikePrice = Get(sheet, cols[3], row);
                result[$"{DerivMonth}-{PutOrCall}-{StrikePrice}"] = openInterest;
            }
        }
        return result;
    }

    public static Dictionary<string, string> ReadSymbolNames()
    {
        Dictionary<string, string> names = new Dictionary<string, string>();
        dynamic sheet = FindSettingsSheet();
        if (sheet == null) return names;
        string[] callCols = { "AN", "AQ", "AR", "AS" };
        string[] putCols  = { "BH", "BK", "BL", "BM" };

        for (int row = FirstRow; row <= LastRow; row++)
        {
            // --- Call data ---
            var callSymbol = Get(sheet, callCols[0], row);
            if (!string.IsNullOrWhiteSpace(callSymbol))
            {
                string DerivMonth  = Get(sheet, callCols[1], row);
                string PutOrCall   = Get(sheet, callCols[2], row);
                string StrikePrice = Get(sheet, callCols[3], row);

                string name = $"{DerivMonth}-{PutOrCall}-{StrikePrice}";
                names[name] = callSymbol;
            }
            // --- Put data ---
            var putSymbol = Get(sheet, putCols[0], row);
            if (!string.IsNullOrWhiteSpace(putSymbol))
            {
                string DerivMonth  = Get(sheet, putCols[1], row);
                string PutOrCall   = Get(sheet, putCols[2], row);
                string StrikePrice = Get(sheet, putCols[3], row);
                string name = $"{DerivMonth}-{PutOrCall}-{StrikePrice}";
                names[name] = putSymbol;
            }
        }
        // Add Symbol for VICalculation index
        var viSymbol = "NVI-E";
        if (!string.IsNullOrWhiteSpace(viSymbol))
        {
            string DerivMonth  = "vi-n1";
            string PutOrCall   = "V";
            string StrikePrice = "0";

            string name = $"{DerivMonth}-{PutOrCall}-{StrikePrice}";
            names[name] = viSymbol;
        }
        names[$"{ViM1DerivMonth}-V-1"] = ViM1Symbol;

        return names;
    }

    /// <summary>
    /// Calculate Nikkei VI (Volatility Index) from option data
    /// Row 10: Month 1 Future, Row 11: Month 2 Future
    /// Rows 12-100: Month 1 Options, Rows 102-190: Month 2 Options
    /// </summary>
    public static double CalculateNikkeiVI()
    {
        return CalculateNikkeiVI(out _);
    }

    /// <summary>
    /// 日経VI(30日)と、同じ読み取りから1限月だけのVI(viM1)も計算する。
    /// シートの読み取りが重いので、2回読まずに1回で両方出す。
    /// </summary>
    public static double CalculateNikkeiVI(out double viM1)
    {
        viM1 = 0;
        try
        {
            dynamic sheet = FindSettingsSheet();
            if (sheet == null) return 0;
            // Column mapping: AN=Symbol, AO=Name, AP=Unit, AQ=DerivMonth, AR=PutOrCall, AS=Strike, AV=Sell1, AX=Buy1, AZ=Current

            // Read underlying futures data
            // Row 10 = Month 1 Future, Row 11 = Month 2 Future
            var month1Future = new VICalculator.UnderlyingData
            {
                Price = GetFuturePrice(sheet, 10),
                ExpiryDate = VICalculator.ParseExpiryDate(Get(sheet, "AQ", 10), DateTime.Now.Year)
            };

            var month2Future = new VICalculator.UnderlyingData
            {
                Price = GetMonth2FuturePrice(sheet, 11),
                ExpiryDate = VICalculator.ParseExpiryDate(Get(sheet, "AQ", 11), DateTime.Now.Year)
            };

            //AddinMain.Log($"[VI] Month1 Future: Price={month1Future.Price}, Expiry={month1Future.ExpiryDate:yyyy-MM-dd}");
            //AddinMain.Log($"[VI] Month2 Future: Price={month2Future.Price}, Expiry={month2Future.ExpiryDate:yyyy-MM-dd}");

            // Read month 1 options (rows 12-100)
            var month1Options = ReadOptionsForVI(sheet, Month1StartRow, Month1EndRow);
            //AddinMain.Log($"[VI] Month1 Options count: {month1Options.Count}");
            
            // 2限月の値が無くても出せるよう、先に計算する
            viM1 = VICalculator.CalculateSingleTermVI(month1Future, month1Options, DateTime.Now);

            // Read month 2 options (rows 102-190)
            var month2Options = ReadOptionsForVI(sheet, Month2StartRow, Month2EndRow);
            //AddinMain.Log($"[VI] Month2 Options count: {month2Options.Count}");

            // Calculate VI
            double vi = VICalculator.CalculateVI(
                month1Future,
                month2Future,
                month1Options,
                month2Options,
                DateTime.Now
            );

            //AddinMain.Log($"[VI] Calculated VI: {vi:F2}");
            return vi;
        }
        catch (Exception ex)
        {
            AddinMain.Log($"[OptionSheetReader] Error calculating VI: {ex.Message}\n{ex.StackTrace}");
            return 0;
        }
    }

    /// <summary>
    /// 先物価格: 現在値(AZ) → 売買気配の仲値(AV/AX) → 前日終値(BF) の順で使う。
    /// 夜間開始直後など約定が無いと現在値が空/0 になり、VIが壊れるため。
    /// </summary>
    private static double GetFuturePrice(dynamic sheet, int row)
    {
        double current = ParseDouble(Get(sheet, "AZ", row));
        if (current > 0) return current;

        double sell = ParseDouble(Get(sheet, "AV", row));
        double buy  = ParseDouble(Get(sheet, "AX", row));
        if (sell > 0 && buy > 0) return (sell + buy) / 2.0;

        return ParseDouble(Get(sheet, "BF", row));
    }

    private const double Month2MaxSpread = 100;

    /// <summary>
    /// 2限先物は約定が少ないので気配を優先する:
    /// 売買気配の仲値(AV/AX, 差 ≤ 100) → 現在値(AZ) → 前日終値(BF)。
    /// </summary>
    private static double GetMonth2FuturePrice(dynamic sheet, int row)
    {
        double sell = ParseDouble(Get(sheet, "AV", row));
        double buy  = ParseDouble(Get(sheet, "AX", row));
        if (sell > 0 && buy > 0 && sell - buy <= Month2MaxSpread) return (sell + buy) / 2.0;

        double current = ParseDouble(Get(sheet, "AZ", row));
        if (current > 0) return current;

        return ParseDouble(Get(sheet, "BF", row));
    }

    // 売買気配の差 / 仲値 の上限。これを超える気配はVI計算に使わない。
    private const double MaxSpreadToMid = 1.0;

    /// <summary>
    /// VI計算用のオプション価格（仲値）。使えない気配は 0 を返す。
    /// 売・買どちらかが無い、または 差 > 仲値 × MaxSpreadToMid の気配は除外する。
    /// 夜間開始直後の「売2000/買0」「売1305/買3」のような仮の気配でVIが跳ねるため。
    /// </summary>
    private static double GetQuoteMid(double sell, double buy)
    {
        if (sell <= 0 || buy <= 0) return 0;
        double mid = (sell + buy) / 2.0;
        if (sell - buy > mid * MaxSpreadToMid) return 0;
        return mid;
    }

    /// <summary>
    /// Read option data for VI calculation from specified row range
    /// </summary>
    private static List<VICalculator.OptionData> ReadOptionsForVI(dynamic sheet, int startRow, int endRow)
    {
        var options = new List<VICalculator.OptionData>();
        // Call columns: AN=Symbol, AS=Strike, AV=Sell1, AX=Buy1, AR=PutOrCall
        // Put columns:  BH=Symbol, BM=Strike, BP=Sell1, BR=Buy1, BL=PutOrCall
        string[] callCols = { "AN", "AS", "AV", "AX", "AR" };
        string[] putCols  = { "BH", "BM", "BP", "BR", "BL" };

        for (int row = startRow; row <= endRow; row++)
        {
            // --- Call options ---
            var callSymbol = Get(sheet, callCols[0], row);
            if (!string.IsNullOrWhiteSpace(callSymbol))
            {
                double strike = ParseDouble(Get(sheet, callCols[1], row));
                double sell = ParseDouble(Get(sheet, callCols[2], row));
                double buy = ParseDouble(Get(sheet, callCols[3], row));
                double mid = GetQuoteMid(sell, buy);

                if (mid > 0 && strike > 0)
                {
                    options.Add(new VICalculator.OptionData
                    {
                        Symbol = callSymbol,
                        StrikePrice = strike,
                        MidPrice = mid,
                        IsCall = true
                    });
                }
            }

            // --- Put options ---
            var putSymbol = Get(sheet, putCols[0], row);
            if (!string.IsNullOrWhiteSpace(putSymbol))
            {
                double strike = ParseDouble(Get(sheet, putCols[1], row));
                double sell = ParseDouble(Get(sheet, putCols[2], row));
                double buy = ParseDouble(Get(sheet, putCols[3], row));
                double mid = GetQuoteMid(sell, buy);

                if (mid > 0 && strike > 0)
                {
                    options.Add(new VICalculator.OptionData
                    {
                        Symbol = putSymbol,
                        StrikePrice = strike,
                        MidPrice = mid,
                        IsCall = false
                    });
                }
            }
        }

        return options;
    }

    /// <summary>
    /// Safely parse string to double
    /// </summary>
    private static double ParseDouble(string value)
    {
        if (string.IsNullOrWhiteSpace(value))
            return 0;
        
        double.TryParse(value, out double result);
        return result;
    }

    private const string SettingsSheetName = "設定_vnpy_rakuten_rss_option";
    private static bool _settingsSheetMissingLogged = false;

    /// <summary>
    /// Find the 設定 sheet: ActiveWorkbook first, then any open workbook.
    /// Returns null when no workbook is open yet (e.g. right after AutoOpen) or none has the sheet.
    /// </summary>
    private static dynamic FindSettingsSheet()
    {
        dynamic app = ExcelDnaUtil.Application;
        dynamic sheet = FindSheetIn(app.ActiveWorkbook);
        if (sheet == null)
        {
            foreach (dynamic wb in app.Workbooks)
            {
                sheet = FindSheetIn(wb);
                if (sheet != null) break;
            }
        }

        if (sheet == null)
        {
            if (!_settingsSheetMissingLogged)
            {
                AddinMain.Log($"[OptionSheetReader] Waiting for a workbook with sheet '{SettingsSheetName}'.");
                _settingsSheetMissingLogged = true;
            }
        }
        else if (_settingsSheetMissingLogged)
        {
            AddinMain.Log($"[OptionSheetReader] Found sheet '{SettingsSheetName}' in {sheet.Parent.Name}.");
            _settingsSheetMissingLogged = false;
        }
        return sheet;
    }

    private static dynamic FindSheetIn(dynamic wb)
    {
        if (wb == null) return null;
        foreach (dynamic ws in wb.Worksheets)
        {
            if (ws.Name == SettingsSheetName) return ws;
        }
        return null;
    }

    private static string Get(dynamic ws, string col, int row)
    {
        try
        {
            dynamic r = ws.Range[$"{col}{row}"];
            object v = r.Value;

            // --- Null（空白セル） ---
            if (v == null)
            {
                return "";
            }

            // --- String but empty ---
            if (v is string str && string.IsNullOrWhiteSpace(str))
            {
                return "";
            }


            // Excel の COM エラーはすべて 0x800A0000 (-2146828288) 付近
            if (v is int iv && (uint)iv >= 0x800A0000)
                return "";

            // --- Normal value ---
            string s = v.ToString();
            return s;
        }
        catch (Exception ex)
        {
            AddinMain.Log($"[OptionSheetReader] ERROR at {SettingsSheetName}!{col}{row}: {ex.Message}");
            return null;
        }
    }
}
