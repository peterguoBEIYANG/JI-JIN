using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace FundYieldPredictor
{
    public sealed class FundDataService : IDisposable
    {
        private const string FundListUrl = "http://fund.eastmoney.com/js/fundcode_search.js";
        private const int MaxConcurrentQueries = 100;
        private const int PerFundQueryTimeoutSeconds = 60;
        private readonly HttpClient _httpClient;
        private readonly JavaScriptSerializer _serializer = new JavaScriptSerializer();
        private readonly FundDatabase _db;

        public HttpClient HttpClient { get { return _httpClient; } }
        private bool _disposed;

        public FundDataService()
        {
            ServicePointManager.DefaultConnectionLimit = MaxConcurrentQueries;
            ServicePointManager.Expect100Continue = false;

            var handler = new HttpClientHandler
            {
                AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate
            };

            _httpClient = new HttpClient(handler);
            _httpClient.Timeout = TimeSpan.FromSeconds(20);
            _httpClient.DefaultRequestHeaders.TryAddWithoutValidation("User-Agent", "Mozilla/5.0");

            _db = new FundDatabase();
            _db.Initialize();
        }

        public FundDatabase Database
        {
            get { return _db; }
        }

        public async Task<List<FundProjection>> LoadProjectionsAsync(
            decimal principal,
            int maxFunds,
            IProgress<LoadProgress> progress,
            CancellationToken cancellationToken)
        {
            var queryTime = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

            if (progress != null)
            {
                progress.Report(new LoadProgress("正在下载基金代码列表...", 0, 1));
            }
            var funds = await LoadFundListAsync(cancellationToken).ConfigureAwait(false);
            if (maxFunds > 0)
            {
                funds = funds.Take(maxFunds).ToList();
            }

            var results = new List<FundProjection>();
            var locker = new object();
            var finished = 0;
            var total = funds.Count;
            var semaphore = new SemaphoreSlim(100);
            var tasks = funds.Select(fund => Task.Run(async () =>
            {
                await semaphore.WaitAsync(cancellationToken).ConfigureAwait(false);
                CancellationTokenSource perFundCts = null;
                try
                {
                    perFundCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
                    perFundCts.CancelAfter(TimeSpan.FromSeconds(PerFundQueryTimeoutSeconds));

                    var projection = await BuildProjectionAsync(fund, principal, perFundCts.Token).ConfigureAwait(false);
                    lock (locker)
                    {
                        results.Add(projection);
                    }

                    // 写入 SQLite 数据库
                    _db.SaveFund(projection, queryTime);
                }
                catch (OperationCanceledException)
                {
                    if (cancellationToken.IsCancellationRequested)
                    {
                        throw;
                    }
                }
                catch
                {
                }
                finally
                {
                    if (perFundCts != null)
                    {
                        perFundCts.Dispose();
                    }

                    var current = Interlocked.Increment(ref finished);
                    if (progress != null)
                    {
                        progress.Report(new LoadProgress(
                            string.Format("正在处理 {0}/{1}：{2} {3}", current, total, fund.Code, fund.Name),
                            current,
                            total));
                    }
                    semaphore.Release();
                }
            }, cancellationToken));

            await Task.WhenAll(tasks).ConfigureAwait(false);

            // 最终展示列表统一从数据库读取，确保含科率等字段来自 SQLite 基金查询记录
            return _db.LoadAllFunds();
        }

        private async Task<List<FundInfo>> LoadFundListAsync(CancellationToken cancellationToken)
        {
            var bytes = await _httpClient.GetByteArrayAsync(FundListUrl).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();

            var text = DecodeText(bytes);
            var matches = Regex.Matches(
                text,
                "\\[\"(?<code>\\d{6})\",\"[^\"]*\",\"(?<name>[^\"]+)\",\"(?<type>[^\"]*)\",\"[^\"]*\"\\]");

            var funds = new List<FundInfo>();
            var seen = new HashSet<string>();
            foreach (Match match in matches)
            {
                var code = match.Groups["code"].Value;
                if (seen.Add(code))
                {
                    funds.Add(new FundInfo
                    {
                        Code = code,
                        Name = match.Groups["name"].Value,
                        Type = match.Groups["type"].Value
                    });
                }
            }

            return funds;
        }

        private async Task<FundProjection> BuildProjectionAsync(
            FundInfo fund,
            decimal principal,
            CancellationToken cancellationToken)
        {
            var navTask = LoadRecentNavAsync(fund.Code, cancellationToken);
            var scaleTask = LoadNetAssetScaleAsync(fund.Code, cancellationToken);
            await Task.WhenAll(navTask, scaleTask).ConfigureAwait(false);

            var navItems = navTask.Result;
            var netAssetScale = scaleTask.Result;
            var currentMonthItems = SelectCurrentMonthItems(navItems);
            var dailyRatePercent = CalculateAverageDailyRatePercent(currentMonthItems);
            var latest = navItems.OrderByDescending(x => x.Date).FirstOrDefault();

            var projection = new FundProjection
            {
                Code = fund.Code,
                Name = fund.Name,
                Type = fund.Type,
                NetAssetScale = netAssetScale,
                TechGrowthHoldingRatioPercent = 0m,
                PurchaseLimit = latest == null ? "未获取" : NormalizeStatus(latest.PurchaseStatus),
                RedemptionLimit = latest == null ? "未获取" : NormalizeStatus(latest.RedemptionStatus),
                LatestNavDate = latest == null ? "" : latest.Date.ToString("yyyy-MM-dd"),
                LatestNav = latest == null ? 0m : latest.UnitNav,
                LatestDailyGrowthDate = latest == null ? "" : latest.Date.ToString("yyyy-MM-dd"),
                LatestDailyGrowthPercent = latest == null || !latest.DailyRatePercent.HasValue ? 0m : latest.DailyRatePercent.Value,
                DailyGrowthRatePercent = dailyRatePercent,
                Month1GrowthPercent = CalculatePeriodGrowthPercent(navItems, 21),
                Quarter1GrowthPercent = CalculatePeriodGrowthPercent(navItems, 63),
                YearGrowthPercent = CalculatePeriodGrowthPercent(navItems, 250)
            };

            projection.SetForecasts(principal, dailyRatePercent);
            return projection;
        }

        private async Task<List<NavItem>> LoadRecentNavAsync(string code, CancellationToken cancellationToken)
        {
            var allItems = new List<NavItem>();
            const int pageSize = 20;
            const int maxPages = 15; // 15 * 20 = 300条，足够近1年约250个交易日

            for (var pageIndex = 1; pageIndex <= maxPages; pageIndex++)
            {
                cancellationToken.ThrowIfCancellationRequested();

                var url = string.Format(
                    CultureInfo.InvariantCulture,
                    "https://api.fund.eastmoney.com/f10/lsjz?fundCode={0}&pageIndex={1}&pageSize={2}&startDate=&endDate=",
                    code, pageIndex, pageSize);

                using (var request = new HttpRequestMessage(HttpMethod.Get, url))
                {
                    request.Headers.TryAddWithoutValidation("Referer", "https://fundf10.eastmoney.com/");
                    request.Headers.TryAddWithoutValidation("User-Agent", "Mozilla/5.0");

                    var json = await _httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
                    json.EnsureSuccessStatusCode();
                    var content = await json.Content.ReadAsStringAsync().ConfigureAwait(false);
                    cancellationToken.ThrowIfCancellationRequested();

                    var response = _serializer.Deserialize<LsjzResponse>(content);
                    if (response == null || response.Data == null || response.Data.LSJZList == null || response.Data.LSJZList.Count == 0)
                    {
                        break;
                    }

                    var items = response.Data.LSJZList
                        .Select(x => NavItem.FromDto(x))
                        .Where(x => x.Date != DateTime.MinValue)
                        .ToList();

                    allItems.AddRange(items);

                    // 如果本页不足20条，说明已取完所有数据
                    if (response.Data.LSJZList.Count < pageSize)
                    {
                        break;
                    }
                }
            }

            return allItems.OrderByDescending(x => x.Date).ToList();
        }

        public async Task<List<FundHolding>> LoadHoldingsAsync(string code, CancellationToken cancellationToken)
        {
            var url = string.Format(
                CultureInfo.InvariantCulture,
                "https://fundf10.eastmoney.com/FundArchivesDatas.aspx?type=jjcc&code={0}&topline=10&year=&month=",
                code);

            using (var request = new HttpRequestMessage(HttpMethod.Get, url))
            {
                request.Headers.TryAddWithoutValidation("Referer", "https://fundf10.eastmoney.com/ccmx_" + code + ".html");
                request.Headers.TryAddWithoutValidation("User-Agent", "Mozilla/5.0");

                var response = await _httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
                response.EnsureSuccessStatusCode();
                var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();

                return ParseHoldings(content);
            }
        }

        public async Task<int> UpdateHoldingsAndTechRatiosAsync(
            IProgress<LoadProgress> progress,
            CancellationToken cancellationToken)
        {
            return await Task.Run(async () =>
            {
                var funds = _db.LoadFundInfos();
                var total = funds.Count;
                var updated = 0;
                var finished = 0;
                var queryTime = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                var lastProgressTime = 0L;

                if (progress != null)
                {
                    progress.Report(new LoadProgress("准备更新持仓明细...", 0, Math.Max(1, total)));
                }

                foreach (var fund in funds)
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    try
                    {
                        var holdings = await LoadHoldingsAsync(fund.Code, cancellationToken).ConfigureAwait(false);
                        _db.SaveHoldings(fund.Code, holdings, queryTime);

                        var ratio = CalculateTechGrowthHoldingRatio(holdings);
                        _db.UpdateFundTechGrowthRatio(fund.Code, ratio);
                        updated++;
                    }
                    catch (OperationCanceledException)
                    {
                        throw;
                    }
                    catch
                    {
                    }
                    finally
                    {
                        finished++;
                        var current = finished;
                        if (progress != null)
                        {
                            var now = Environment.TickCount;
                            if (now - lastProgressTime >= 200 || current >= total)
                            {
                                lastProgressTime = now;
                                progress.Report(new LoadProgress(
                                    string.Format("正在更新持仓明细 {0}/{1}：{2} {3}", current, total, fund.Code, fund.Name),
                                    current,
                                    total));
                            }
                        }
                    }
                }

                return updated;
            }).ConfigureAwait(false);
        }

        private async Task<string> LoadNetAssetScaleAsync(string code, CancellationToken cancellationToken)
        {
            try
            {
                var url = "https://fundf10.eastmoney.com/jbgk_" + code + ".html";
                using (var request = new HttpRequestMessage(HttpMethod.Get, url))
                {
                    request.Headers.TryAddWithoutValidation("Referer", "https://fundf10.eastmoney.com/");
                    request.Headers.TryAddWithoutValidation("User-Agent", "Mozilla/5.0");

                    var response = await _httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
                    response.EnsureSuccessStatusCode();
                    var bytes = await response.Content.ReadAsByteArrayAsync().ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
                var html = DecodeText(bytes);

                var match = Regex.Match(
                    html,
                    "资产规模：\\s*<span>\\s*(?<scale>.*?)\\s*（截止至：(?<date>.*?)）\\s*</span>",
                    RegexOptions.Singleline);

                if (match.Success)
                {
                    return CleanHtml(match.Groups["scale"].Value) + "（截止至：" + CleanHtml(match.Groups["date"].Value) + "）";
                }
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch
            {
            }

            return "未获取";
        }

        private static List<NavItem> SelectCurrentMonthItems(List<NavItem> navItems)
        {
            if (navItems == null || navItems.Count == 0)
            {
                return new List<NavItem>();
            }

            var now = DateTime.Now;
            var current = navItems
                .Where(x => x.Date.Year == now.Year && x.Date.Month == now.Month)
                .ToList();

            if (current.Count > 0)
            {
                return current;
            }

            var latest = navItems.Max(x => x.Date);
            return navItems
                .Where(x => x.Date.Year == latest.Year && x.Date.Month == latest.Month)
                .ToList();
        }

        private static decimal CalculateAverageDailyRatePercent(List<NavItem> items)
        {
            var rates = items
                .Where(x => x.DailyRatePercent.HasValue)
                .Select(x => x.DailyRatePercent.Value)
                .ToList();

            if (rates.Count > 0)
            {
                return Math.Round(rates.Average(), 6);
            }

            var ordered = items.OrderBy(x => x.Date).Where(x => x.UnitNav > 0).ToList();
            if (ordered.Count < 2)
            {
                return 0m;
            }

            var computedRates = new List<decimal>();
            for (var i = 1; i < ordered.Count; i++)
            {
                if (ordered[i - 1].UnitNav > 0)
                {
                    computedRates.Add((ordered[i].UnitNav / ordered[i - 1].UnitNav - 1m) * 100m);
                }
            }

            return computedRates.Count == 0 ? 0m : Math.Round(computedRates.Average(), 6);
        }

        private static decimal CalculatePeriodGrowthPercent(List<NavItem> navItems, int tradingDays)
        {
            if (navItems == null || navItems.Count < 2)
            {
                return 0m;
            }

            var ordered = navItems.OrderByDescending(x => x.Date).ToList();
            var latest = ordered.FirstOrDefault();
            if (latest == null || latest.UnitNav <= 0)
            {
                return 0m;
            }

            var past = ordered.ElementAtOrDefault(Math.Min(tradingDays, ordered.Count - 1));
            if (past == null || past.UnitNav <= 0)
            {
                return 0m;
            }

            return Math.Round((latest.UnitNav / past.UnitNav - 1m) * 100m, 4);
        }

        private static string DecodeText(byte[] bytes)
        {
            var utf8 = Encoding.UTF8.GetString(bytes);
            if (!utf8.Contains("�"))
            {
                return utf8;
            }

            try
            {
                return Encoding.GetEncoding("GB18030").GetString(bytes);
            }
            catch
            {
                return utf8;
            }
        }

        private static string CleanHtml(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return "";
            }

            return WebUtility.HtmlDecode(Regex.Replace(value, "<.*?>", ""))
                .Replace("\r", "")
                .Replace("\n", "")
                .Replace("\t", "")
                .Trim();
        }

        private static string NormalizeStatus(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return "未获取";
            }

            return CleanHtml(value);
        }

        private static List<FundHolding> ParseHoldings(string html)
        {
            var reportDate = "";
            var dateMatch = Regex.Match(html, "截止至：<font[^>]*>(?<date>.*?)</font>", RegexOptions.Singleline);
            if (dateMatch.Success)
            {
                reportDate = CleanHtml(dateMatch.Groups["date"].Value);
            }

            var holdings = new List<FundHolding>();
            var rows = Regex.Matches(html, "<tr>(?<row>.*?)</tr>", RegexOptions.Singleline);
            foreach (Match rowMatch in rows)
            {
                var row = rowMatch.Groups["row"].Value;
                var cells = Regex.Matches(row, "<td[^>]*>(?<cell>.*?)</td>", RegexOptions.Singleline);
                if (cells.Count < 9)
                {
                    continue;
                }

                var rankText = CleanHtml(cells[0].Groups["cell"].Value);
                int rank;
                if (!int.TryParse(rankText, out rank))
                {
                    continue;
                }

                var marketValueText = CleanHtml(cells[8].Groups["cell"].Value);
                var marketValue = ParseDecimal(marketValueText);

                holdings.Add(new FundHolding
                {
                    Rank = rank,
                    StockCode = CleanHtml(cells[1].Groups["cell"].Value),
                    StockName = CleanHtml(cells[2].Groups["cell"].Value),
                    NetValueRatio = CleanHtml(cells[6].Groups["cell"].Value),
                    SharesText = CleanHtml(cells[7].Groups["cell"].Value),
                    MarketValueWan = marketValue,
                    MarketValueText = marketValueText,
                    MarketValueYuan = marketValue * 10000m,
                    ReportDate = reportDate
                });
            }

            return holdings;
        }

        private static decimal ParseDecimal(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return 0m;
            }

            decimal value;
            return decimal.TryParse(text.Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, out value)
                ? value
                : 0m;
        }

        private static decimal CalculateTechGrowthHoldingRatio(List<FundHolding> holdings)
        {
            decimal relatedMarket = 0m;
            decimal total = 0m;

            foreach (var item in holdings)
            {
                total += item.MarketValueWan;
                if (IsStarMarket(item.StockCode) || IsGrowthEnterpriseMarket(item.StockCode))
                {
                    relatedMarket += item.MarketValueWan;
                }
            }

            return total == 0m ? 0m : Math.Round(relatedMarket / total * 100m, 2);
        }

        private static bool IsStarMarket(string stockCode)
        {
            if (string.IsNullOrWhiteSpace(stockCode))
            {
                return false;
            }

            return stockCode.StartsWith("688", StringComparison.Ordinal) || stockCode.StartsWith("689", StringComparison.Ordinal);
        }

        private static bool IsGrowthEnterpriseMarket(string stockCode)
        {
            if (string.IsNullOrWhiteSpace(stockCode))
            {
                return false;
            }

            return stockCode.StartsWith("300", StringComparison.Ordinal) || stockCode.StartsWith("301", StringComparison.Ordinal);
        }

        public async Task<List<FundProjection>> LoadHoldingProjectionsAsync(
            List<SimulatedHolding> holdings,
            IProgress<LoadProgress> progress,
            CancellationToken cancellationToken)
        {
            var results = new List<FundProjection>();
            var total = holdings.Count;
            var finished = 0;
            var semaphore = new SemaphoreSlim(10);
            var tasks = holdings.Select(holding => Task.Run(async () =>
            {
                await semaphore.WaitAsync(cancellationToken).ConfigureAwait(false);
                CancellationTokenSource perFundCts = null;
                try
                {
                    perFundCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
                    perFundCts.CancelAfter(TimeSpan.FromSeconds(PerFundQueryTimeoutSeconds));

                    var fund = new FundInfo { Code = holding.FundCode, Name = "", Type = "" };
                    var projection = await BuildProjectionAsync(fund, holding.HoldingAmount, perFundCts.Token).ConfigureAwait(false);
                    lock (results)
                    {
                        results.Add(projection);
                    }
                }
                catch (OperationCanceledException)
                {
                    if (cancellationToken.IsCancellationRequested) throw;
                }
                catch { }
                finally
                {
                    if (perFundCts != null) perFundCts.Dispose();
                    var current = Interlocked.Increment(ref finished);
                    if (progress != null)
                    {
                        progress.Report(new LoadProgress(
                            string.Format("正在加载持仓 {0}/{1}：{2}", current, total, holding.FundCode),
                            current, total));
                    }
                    semaphore.Release();
                }
            }, cancellationToken));
            await Task.WhenAll(tasks).ConfigureAwait(false);
            return results;
        }

        public void Dispose()
        {
            if (!_disposed)
            {
                _disposed = true;
                if (_db != null)
                {
                    _db.Dispose();
                }
            }
        }
    }

    public sealed class FundInfo
    {
        public string Code { get; set; }
        public string Name { get; set; }
        public string Type { get; set; }
    }

    public sealed class FundProjection
    {
        public string Code { get; set; }
        public string Name { get; set; }
        public string Type { get; set; }
        public string NetAssetScale { get; set; }
        public decimal TechGrowthHoldingRatioPercent { get; set; }
        public string PurchaseLimit { get; set; }
        public string RedemptionLimit { get; set; }
        public string LatestNavDate { get; set; }
        public decimal LatestNav { get; set; }
        public string LatestDailyGrowthDate { get; set; }
        public decimal LatestDailyGrowthPercent { get; set; }
        public decimal DailyGrowthRatePercent { get; set; }
        public decimal Month1Profit { get; set; }
        public decimal Month2Profit { get; set; }
        public decimal Month3Profit { get; set; }
        public decimal Month4Profit { get; set; }
        public decimal Month5Profit { get; set; }
        public decimal Month6Profit { get; set; }
        public decimal Month7Profit { get; set; }
        public decimal Month8Profit { get; set; }
        public decimal Month9Profit { get; set; }
        public decimal Month10Profit { get; set; }
        public decimal Month11Profit { get; set; }
        public decimal Month12Profit { get; set; }
        public decimal Month1GrowthPercent { get; set; }
        public decimal Quarter1GrowthPercent { get; set; }
        public decimal YearGrowthPercent { get; set; }
        public bool IsWatched { get; set; }

        public void SetForecasts(decimal principal, decimal dailyRatePercent)
        {
            Month1Profit = ForecastProfit(principal, dailyRatePercent, 1);
            Month2Profit = ForecastProfit(principal, dailyRatePercent, 2);
            Month3Profit = ForecastProfit(principal, dailyRatePercent, 3);
            Month4Profit = ForecastProfit(principal, dailyRatePercent, 4);
            Month5Profit = ForecastProfit(principal, dailyRatePercent, 5);
            Month6Profit = ForecastProfit(principal, dailyRatePercent, 6);
            Month7Profit = ForecastProfit(principal, dailyRatePercent, 7);
            Month8Profit = ForecastProfit(principal, dailyRatePercent, 8);
            Month9Profit = ForecastProfit(principal, dailyRatePercent, 9);
            Month10Profit = ForecastProfit(principal, dailyRatePercent, 10);
            Month11Profit = ForecastProfit(principal, dailyRatePercent, 11);
            Month12Profit = ForecastProfit(principal, dailyRatePercent, 12);
        }

        public static FundProjection Failed(FundInfo fund)
        {
            return new FundProjection
            {
                Code = fund.Code,
                Name = fund.Name,
                Type = fund.Type,
                NetAssetScale = "获取失败",
                TechGrowthHoldingRatioPercent = 0m,
                PurchaseLimit = "获取失败",
                RedemptionLimit = "获取失败",
                LatestNavDate = "",
                LatestNav = 0m,
                LatestDailyGrowthDate = "",
                LatestDailyGrowthPercent = 0m,
                DailyGrowthRatePercent = 0m
            };
        }

        private static decimal ForecastProfit(decimal principal, decimal dailyRatePercent, int months)
        {
            var days = months * 21;
            var factor = Math.Pow(1d + (double)(dailyRatePercent / 100m), days);
            var amount = (decimal)((double)principal * factor);
            return Math.Round(amount - principal, 2);
        }
    }

    public sealed class LoadProgress
    {
        public LoadProgress(string message, int current, int total)
        {
            Message = message;
            Current = current;
            Total = total <= 0 ? 1 : total;
        }

        public string Message { get; private set; }
        public int Current { get; private set; }
        public int Total { get; private set; }
    }

    public sealed class FundHolding
    {
        public int Rank { get; set; }
        public string StockCode { get; set; }
        public string StockName { get; set; }
        public string NetValueRatio { get; set; }
        public string SharesText { get; set; }
        public decimal MarketValueWan { get; set; }
        public string MarketValueText { get; set; }
        public decimal MarketValueYuan { get; set; }
        public string ReportDate { get; set; }
        public decimal DailyChangePercent { get; set; }
        public decimal LatestPrice { get; set; }
    }

    internal sealed class LsjzResponse
    {
        public LsjzData Data { get; set; }
    }

    internal sealed class LsjzData
    {
        public List<NavDto> LSJZList { get; set; }
    }

    internal sealed class NavDto
    {
        public string FSRQ { get; set; }
        public string DWJZ { get; set; }
        public string JZZZL { get; set; }
        public string SGZT { get; set; }
        public string SHZT { get; set; }
    }

    internal sealed class NavItem
    {
        public DateTime Date { get; set; }
        public decimal UnitNav { get; set; }
        public decimal? DailyRatePercent { get; set; }
        public string PurchaseStatus { get; set; }
        public string RedemptionStatus { get; set; }

        public static NavItem FromDto(NavDto dto)
        {
            DateTime date;
            decimal unitNav;
            decimal dailyRate;

            DateTime.TryParse(dto.FSRQ, out date);
            decimal.TryParse(dto.DWJZ, NumberStyles.Any, CultureInfo.InvariantCulture, out unitNav);

            return new NavItem
            {
                Date = date,
                UnitNav = unitNav,
                PurchaseStatus = dto.SGZT,
                RedemptionStatus = dto.SHZT,
                DailyRatePercent = decimal.TryParse(dto.JZZZL, NumberStyles.Any, CultureInfo.InvariantCulture, out dailyRate)
                    ? (decimal?)dailyRate
                    : null
            };
        }
    }

    public sealed class SimulatedHolding
    {
        public string FundCode { get; set; }
        public string FundName { get; set; }
        public string FundType { get; set; }
        public decimal HoldingAmount { get; set; }
        public string AddedAt { get; set; }
    }
}
