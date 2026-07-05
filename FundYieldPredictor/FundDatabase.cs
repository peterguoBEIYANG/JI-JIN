using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.IO;

namespace FundYieldPredictor
{
    public sealed class FundDatabase : IDisposable
    {
        private readonly string _connectionString;
        private readonly object _syncRoot = new object();
        private SQLiteConnection _connection;

        public FundDatabase()
        {
            var folder = AppDomain.CurrentDomain.BaseDirectory;
            var dbPath = Path.Combine(folder, "funddata.db");
            _connectionString = string.Format(
                "Data Source={0};Version=3;Pooling=True;Max Pool Size=100;Journal Mode=Wal;",
                dbPath);
        }

        public void Initialize()
        {
            _connection = new SQLiteConnection(_connectionString);
            _connection.Open();
            CreateTables();
        }

        private void CreateTables()
        {
            ExecuteNonQuery(@"
                CREATE TABLE IF NOT EXISTS Inputs (
                    Id INTEGER PRIMARY KEY CHECK (Id = 1),
                    Principal TEXT NOT NULL,
                    MaxFunds REAL NOT NULL
                );
            ");

            ExecuteNonQuery(@"
                CREATE TABLE IF NOT EXISTS Funds (
                    Code TEXT PRIMARY KEY,
                    Name TEXT NOT NULL,
                    Type TEXT,
                    NetAssetScale TEXT,
                    PurchaseLimit TEXT,
                    RedemptionLimit TEXT,
                    LatestNavDate TEXT,
                    LatestNav REAL DEFAULT 0,
                    LatestDailyGrowthDate TEXT,
                    LatestDailyGrowthPercent REAL DEFAULT 0,
                    DailyGrowthRatePercent REAL DEFAULT 0,
                    TechGrowthHoldingRatioPercent REAL DEFAULT 0,
                    Month1Profit REAL DEFAULT 0,
                    Month2Profit REAL DEFAULT 0,
                    Month3Profit REAL DEFAULT 0,
                    Month4Profit REAL DEFAULT 0,
                    Month5Profit REAL DEFAULT 0,
                    Month6Profit REAL DEFAULT 0,
                    Month7Profit REAL DEFAULT 0,
                    Month8Profit REAL DEFAULT 0,
                    Month9Profit REAL DEFAULT 0,
                    Month10Profit REAL DEFAULT 0,
                    Month11Profit REAL DEFAULT 0,
                    Month12Profit REAL DEFAULT 0,
                    Month1GrowthPercent REAL DEFAULT 0,
                    Quarter1GrowthPercent REAL DEFAULT 0,
                    YearGrowthPercent REAL DEFAULT 0,
                    QueryTime TEXT NOT NULL
                );
            ");

            ExecuteNonQuery(@"
                CREATE TABLE IF NOT EXISTS Holdings (
                    Id INTEGER PRIMARY KEY AUTOINCREMENT,
                    FundCode TEXT NOT NULL,
                    Rank INTEGER NOT NULL,
                    StockCode TEXT,
                    StockName TEXT,
                    NetValueRatio TEXT,
                    SharesText TEXT,
                    MarketValueWan REAL DEFAULT 0,
                    MarketValueText TEXT,
                    MarketValueYuan REAL DEFAULT 0,
                    ReportDate TEXT,
                    QueryTime TEXT NOT NULL,
                    FOREIGN KEY (FundCode) REFERENCES Funds(Code) ON DELETE CASCADE
                );
            ");

            ExecuteNonQuery(@"
                CREATE TABLE IF NOT EXISTS StockConcepts (
                    StockCode TEXT PRIMARY KEY,
                    StockName TEXT,
                    MainConcept TEXT,
                    AllConcepts TEXT,
                    Source TEXT,
                    UpdatedAt TEXT
                );
            ");

            EnsureColumn("Funds", "TechGrowthHoldingRatioPercent", "REAL DEFAULT 0");
            EnsureColumn("Funds", "Month1GrowthPercent", "REAL DEFAULT 0");
            EnsureColumn("Funds", "Quarter1GrowthPercent", "REAL DEFAULT 0");
            EnsureColumn("Funds", "YearGrowthPercent", "REAL DEFAULT 0");
            ExecuteNonQuery("CREATE TABLE IF NOT EXISTS WatchedFunds (Code TEXT PRIMARY KEY, WatchedAt TEXT)");
            ExecuteNonQuery(@"
                CREATE TABLE IF NOT EXISTS SimulatedHoldings (
                    Id INTEGER PRIMARY KEY AUTOINCREMENT,
                    FundCode TEXT NOT NULL,
                    FundName TEXT,
                    FundType TEXT,
                    HoldingAmount REAL NOT NULL,
                    AddedAt TEXT NOT NULL
                );
            ");
            EnsureColumn("SimulatedHoldings", "FundName", "TEXT");
            EnsureColumn("SimulatedHoldings", "FundType", "TEXT");
            ExecuteNonQuery("CREATE INDEX IF NOT EXISTS idx_holdings_fundcode ON Holdings(FundCode);");
            ExecuteNonQuery("CREATE INDEX IF NOT EXISTS idx_stockconcepts_mainconcept ON StockConcepts(MainConcept);");
        }

        private void EnsureColumn(string tableName, string columnName, string columnDefinition)
        {
            using (var cmd = _connection.CreateCommand())
            {
                cmd.CommandText = "PRAGMA table_info(" + tableName + ")";
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        if (string.Equals(Convert.ToString(reader["name"]), columnName, StringComparison.OrdinalIgnoreCase))
                        {
                            return;
                        }
                    }
                }
            }

            ExecuteNonQuery("ALTER TABLE " + tableName + " ADD COLUMN " + columnName + " " + columnDefinition);
        }

        public void SaveInputs(string principal, decimal maxFunds)
        {
            lock (_syncRoot)
            {
                ExecuteNonQuery(
                    "INSERT OR REPLACE INTO Inputs (Id, Principal, MaxFunds) VALUES (1, @Principal, @MaxFunds)",
                    new SQLiteParameter("@Principal", principal),
                    new SQLiteParameter("@MaxFunds", maxFunds));
            }
        }

        public bool LoadInputs(out string principal, out decimal maxFunds)
        {
            lock (_syncRoot)
            {
                principal = null;
                maxFunds = 0m;

                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = "SELECT Principal, MaxFunds FROM Inputs WHERE Id = 1";
                    using (var reader = cmd.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            principal = reader.GetString(0);
                            maxFunds = reader.GetDecimal(1);
                            return true;
                        }
                    }
                }

                return false;
            }
        }

        public void ClearFundsAndInputs()
        {
            lock (_syncRoot)
            {
                ExecuteNonQuery("DELETE FROM Funds");
                ExecuteNonQuery("DELETE FROM Inputs");
            }
        }

        public void SaveFund(FundProjection projection, string queryTime)
        {
            lock (_syncRoot)
            {
                ExecuteNonQuery(@"
                    INSERT OR REPLACE INTO Funds
                        (Code, Name, Type, NetAssetScale, PurchaseLimit, RedemptionLimit,
                         LatestNavDate, LatestNav, LatestDailyGrowthDate, LatestDailyGrowthPercent,
                         DailyGrowthRatePercent, TechGrowthHoldingRatioPercent,
                         Month1Profit, Month2Profit, Month3Profit, Month4Profit, Month5Profit, Month6Profit,
                         Month7Profit, Month8Profit, Month9Profit, Month10Profit, Month11Profit, Month12Profit,
                         Month1GrowthPercent, Quarter1GrowthPercent, YearGrowthPercent,
                         QueryTime)
                    VALUES
                        (@Code, @Name, @Type, @NetAssetScale, @PurchaseLimit, @RedemptionLimit,
                         @LatestNavDate, @LatestNav, @LatestDailyGrowthDate, @LatestDailyGrowthPercent,
                         @DailyGrowthRatePercent, @TechGrowthHoldingRatioPercent,
                         @Month1Profit, @Month2Profit, @Month3Profit, @Month4Profit, @Month5Profit, @Month6Profit,
                         @Month7Profit, @Month8Profit, @Month9Profit, @Month10Profit, @Month11Profit, @Month12Profit,
                         @Month1GrowthPercent, @Quarter1GrowthPercent, @YearGrowthPercent,
                         @QueryTime)",
                    new SQLiteParameter("@Code", projection.Code),
                    new SQLiteParameter("@Name", projection.Name ?? ""),
                    new SQLiteParameter("@Type", projection.Type ?? ""),
                    new SQLiteParameter("@NetAssetScale", projection.NetAssetScale ?? ""),
                    new SQLiteParameter("@PurchaseLimit", projection.PurchaseLimit ?? ""),
                    new SQLiteParameter("@RedemptionLimit", projection.RedemptionLimit ?? ""),
                    new SQLiteParameter("@LatestNavDate", projection.LatestNavDate ?? ""),
                    new SQLiteParameter("@LatestNav", projection.LatestNav),
                    new SQLiteParameter("@LatestDailyGrowthDate", projection.LatestDailyGrowthDate ?? ""),
                    new SQLiteParameter("@LatestDailyGrowthPercent", projection.LatestDailyGrowthPercent),
                    new SQLiteParameter("@DailyGrowthRatePercent", projection.DailyGrowthRatePercent),
                    new SQLiteParameter("@TechGrowthHoldingRatioPercent", projection.TechGrowthHoldingRatioPercent),
                    new SQLiteParameter("@Month1Profit", projection.Month1Profit),
                    new SQLiteParameter("@Month2Profit", projection.Month2Profit),
                    new SQLiteParameter("@Month3Profit", projection.Month3Profit),
                    new SQLiteParameter("@Month4Profit", projection.Month4Profit),
                    new SQLiteParameter("@Month5Profit", projection.Month5Profit),
                    new SQLiteParameter("@Month6Profit", projection.Month6Profit),
                    new SQLiteParameter("@Month7Profit", projection.Month7Profit),
                    new SQLiteParameter("@Month8Profit", projection.Month8Profit),
                    new SQLiteParameter("@Month9Profit", projection.Month9Profit),
                    new SQLiteParameter("@Month10Profit", projection.Month10Profit),
                    new SQLiteParameter("@Month11Profit", projection.Month11Profit),
                    new SQLiteParameter("@Month12Profit", projection.Month12Profit),
                    new SQLiteParameter("@Month1GrowthPercent", projection.Month1GrowthPercent),
                    new SQLiteParameter("@Quarter1GrowthPercent", projection.Quarter1GrowthPercent),
                    new SQLiteParameter("@YearGrowthPercent", projection.YearGrowthPercent),
                    new SQLiteParameter("@QueryTime", queryTime));
            }
        }

        public void SaveHoldings(string fundCode, List<FundHolding> holdings, string queryTime)
        {
            lock (_syncRoot)
            {
                ExecuteNonQuery("DELETE FROM Holdings WHERE FundCode = @FundCode",
                    new SQLiteParameter("@FundCode", fundCode));
            }

            if (holdings == null || holdings.Count == 0)
            {
                return;
            }

            lock (_syncRoot)
            {
                using (var transaction = _connection.BeginTransaction())
                {
                    try
                    {
                        using (var cmd = _connection.CreateCommand())
                        {
                            cmd.CommandText = @"INSERT INTO Holdings
                            (FundCode, Rank, StockCode, StockName, NetValueRatio, SharesText,
                             MarketValueWan, MarketValueText, MarketValueYuan, ReportDate, QueryTime)
                            VALUES
                            (@FundCode, @Rank, @StockCode, @StockName, @NetValueRatio, @SharesText,
                             @MarketValueWan, @MarketValueText, @MarketValueYuan, @ReportDate, @QueryTime)";
                            cmd.Transaction = transaction;

                            cmd.Parameters.Add(new SQLiteParameter("@FundCode"));
                            cmd.Parameters.Add(new SQLiteParameter("@Rank"));
                            cmd.Parameters.Add(new SQLiteParameter("@StockCode"));
                            cmd.Parameters.Add(new SQLiteParameter("@StockName"));
                            cmd.Parameters.Add(new SQLiteParameter("@NetValueRatio"));
                            cmd.Parameters.Add(new SQLiteParameter("@SharesText"));
                            cmd.Parameters.Add(new SQLiteParameter("@MarketValueWan"));
                            cmd.Parameters.Add(new SQLiteParameter("@MarketValueText"));
                            cmd.Parameters.Add(new SQLiteParameter("@MarketValueYuan"));
                            cmd.Parameters.Add(new SQLiteParameter("@ReportDate"));
                            cmd.Parameters.Add(new SQLiteParameter("@QueryTime"));

                            foreach (var h in holdings)
                            {
                                cmd.Parameters["@FundCode"].Value = fundCode;
                                cmd.Parameters["@Rank"].Value = h.Rank;
                                cmd.Parameters["@StockCode"].Value = (object)h.StockCode ?? DBNull.Value;
                                cmd.Parameters["@StockName"].Value = (object)h.StockName ?? DBNull.Value;
                                cmd.Parameters["@NetValueRatio"].Value = (object)h.NetValueRatio ?? DBNull.Value;
                                cmd.Parameters["@SharesText"].Value = (object)h.SharesText ?? DBNull.Value;
                                cmd.Parameters["@MarketValueWan"].Value = h.MarketValueWan;
                                cmd.Parameters["@MarketValueText"].Value = (object)h.MarketValueText ?? DBNull.Value;
                                cmd.Parameters["@MarketValueYuan"].Value = h.MarketValueYuan;
                                cmd.Parameters["@ReportDate"].Value = (object)h.ReportDate ?? DBNull.Value;
                                cmd.Parameters["@QueryTime"].Value = queryTime;
                                cmd.ExecuteNonQuery();
                            }
                        }

                        transaction.Commit();
                    }
                    catch
                    {
                        transaction.Rollback();
                    }
                }
            }
        }

        public List<FundInfo> LoadFundInfos()
        {
            lock (_syncRoot)
            {
                var list = new List<FundInfo>();
                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = "SELECT Code, Name, Type FROM Funds ORDER BY Code ASC";
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            list.Add(new FundInfo
                            {
                                Code = reader.IsDBNull(0) ? "" : reader.GetString(0),
                                Name = reader.IsDBNull(1) ? "" : reader.GetString(1),
                                Type = reader.IsDBNull(2) ? "" : reader.GetString(2)
                            });
                        }
                    }
                }

                return list;
            }
        }

        public void UpdateFundTechGrowthRatio(string fundCode, decimal ratio)
        {
            lock (_syncRoot)
            {
                ExecuteNonQuery(
                    "UPDATE Funds SET TechGrowthHoldingRatioPercent = @Ratio WHERE Code = @FundCode",
                    new SQLiteParameter("@Ratio", ratio),
                    new SQLiteParameter("@FundCode", fundCode));
            }
        }

        public int UpdateFundTechGrowthRatiosFromDatabaseHoldings()
        {
            lock (_syncRoot)
            {
                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = @"
                        UPDATE Funds
                        SET TechGrowthHoldingRatioPercent = (
                            SELECT CASE
                                WHEN IFNULL(SUM(MarketValueWan), 0) = 0 THEN 0
                                ELSE ROUND(
                                    SUM(CASE
                                        WHEN substr(StockCode, 1, 3) IN ('688','689','300','301')
                                        THEN MarketValueWan ELSE 0
                                    END) / SUM(MarketValueWan) * 100,
                                    2
                                )
                            END
                            FROM Holdings
                            WHERE Holdings.FundCode = Funds.Code
                        )
                        WHERE EXISTS (
                            SELECT 1
                            FROM Holdings
                            WHERE Holdings.FundCode = Funds.Code
                        )";

                    return cmd.ExecuteNonQuery();
                }
            }
        }

        public List<StockInstitutionHolding> LoadStockInstitutionHoldings(string stockCode)
        {
            lock (_syncRoot)
            {
                var list = new List<StockInstitutionHolding>();
                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = @"
                        SELECT
                            h.FundCode,
                            IFNULL(f.Name, '') AS FundName,
                            IFNULL(f.Type, '') AS FundType,
                            h.StockCode,
                            MAX(IFNULL(h.StockName, '')) AS StockName,
                            MAX(IFNULL(h.NetValueRatio, '')) AS NetValueRatio,
                            SUM(IFNULL(h.MarketValueWan, 0)) AS MarketValueWan,
                            SUM(IFNULL(h.MarketValueYuan, 0)) AS MarketValueYuan,
                            MAX(IFNULL(h.ReportDate, '')) AS ReportDate,
                            MAX(IFNULL(h.QueryTime, '')) AS QueryTime
                        FROM Holdings h
                        LEFT JOIN Funds f ON f.Code = h.FundCode
                        WHERE h.StockCode = @StockCode
                        GROUP BY h.FundCode, h.StockCode
                        ORDER BY MarketValueWan DESC, h.FundCode ASC";
                    cmd.Parameters.Add(new SQLiteParameter("@StockCode", stockCode));

                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            list.Add(new StockInstitutionHolding
                            {
                                FundCode = reader.IsDBNull(0) ? "" : reader.GetString(0),
                                FundName = reader.IsDBNull(1) ? "" : reader.GetString(1),
                                FundType = reader.IsDBNull(2) ? "" : reader.GetString(2),
                                StockCode = reader.IsDBNull(3) ? "" : reader.GetString(3),
                                StockName = reader.IsDBNull(4) ? "" : reader.GetString(4),
                                NetValueRatio = reader.IsDBNull(5) ? "" : reader.GetString(5),
                                MarketValueWan = reader.IsDBNull(6) ? 0m : reader.GetDecimal(6),
                                MarketValueYuan = reader.IsDBNull(7) ? 0m : reader.GetDecimal(7),
                                ReportDate = reader.IsDBNull(8) ? "" : reader.GetString(8),
                                QueryTime = reader.IsDBNull(9) ? "" : reader.GetString(9)
                            });
                        }
                    }
                }

                return list;
            }
        }

        public List<SectorHoldingRawItem> LoadSectorHoldingRawItems()
        {
            lock (_syncRoot)
            {
                var list = new List<SectorHoldingRawItem>();
                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = @"
                        SELECT
                            h.FundCode,
                            IFNULL(f.Name, '') AS FundName,
                            IFNULL(f.Type, '') AS FundType,
                            IFNULL(h.StockCode, '') AS StockCode,
                            IFNULL(h.StockName, '') AS StockName,
                            IFNULL(h.MarketValueWan, 0) AS MarketValueWan,
                            IFNULL(h.ReportDate, '') AS ReportDate
                        FROM Holdings h
                        LEFT JOIN Funds f ON f.Code = h.FundCode
                        WHERE IFNULL(h.StockCode, '') <> ''
                        ORDER BY h.StockCode ASC, h.FundCode ASC";

                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            list.Add(new SectorHoldingRawItem
                            {
                                FundCode = reader.IsDBNull(0) ? "" : reader.GetString(0),
                                FundName = reader.IsDBNull(1) ? "" : reader.GetString(1),
                                FundType = reader.IsDBNull(2) ? "" : reader.GetString(2),
                                StockCode = reader.IsDBNull(3) ? "" : reader.GetString(3),
                                StockName = reader.IsDBNull(4) ? "" : reader.GetString(4),
                                MarketValueWan = reader.IsDBNull(5) ? 0m : reader.GetDecimal(5),
                                ReportDate = reader.IsDBNull(6) ? "" : reader.GetString(6)
                            });
                        }
                    }
                }

                return list;
            }
        }

        public Dictionary<string, string> LoadStockMainConceptMap()
        {
            lock (_syncRoot)
            {
                var map = new Dictionary<string, string>();
                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = "SELECT StockCode, MainConcept FROM StockConcepts WHERE IFNULL(StockCode, '') <> '' AND IFNULL(MainConcept, '') <> ''";
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            var code = reader.IsDBNull(0) ? "" : reader.GetString(0);
                            var concept = reader.IsDBNull(1) ? "" : reader.GetString(1);
                            if (!string.IsNullOrWhiteSpace(code) && !map.ContainsKey(code))
                            {
                                map.Add(code, concept);
                            }
                        }
                    }
                }

                return map;
            }
        }

        public List<FundProjection> LoadAllFunds()
        {
            lock (_syncRoot)
            {
                var list = new List<FundProjection>();

                // 先加载关注列表
                var watchedCodes = new HashSet<string>();
                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = "SELECT Code FROM WatchedFunds";
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            watchedCodes.Add(reader.GetString(0));
                        }
                    }
                }

                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = @"SELECT Code, Name, Type, NetAssetScale, PurchaseLimit, RedemptionLimit,
                        LatestNavDate, LatestNav, LatestDailyGrowthDate, LatestDailyGrowthPercent,
                        DailyGrowthRatePercent, TechGrowthHoldingRatioPercent,
                        Month1Profit, Month2Profit, Month3Profit, Month4Profit, Month5Profit, Month6Profit,
                        Month7Profit, Month8Profit, Month9Profit, Month10Profit, Month11Profit, Month12Profit,
                        Month1GrowthPercent, Quarter1GrowthPercent, YearGrowthPercent
                        FROM Funds ORDER BY DailyGrowthRatePercent DESC, Code ASC";

                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            list.Add(new FundProjection
                            {
                                Code = reader.GetString(0),
                                Name = reader.IsDBNull(1) ? "" : reader.GetString(1),
                                Type = reader.IsDBNull(2) ? "" : reader.GetString(2),
                                NetAssetScale = reader.IsDBNull(3) ? "" : reader.GetString(3),
                                PurchaseLimit = reader.IsDBNull(4) ? "" : reader.GetString(4),
                                RedemptionLimit = reader.IsDBNull(5) ? "" : reader.GetString(5),
                                LatestNavDate = reader.IsDBNull(6) ? "" : reader.GetString(6),
                                LatestNav = reader.IsDBNull(7) ? 0m : reader.GetDecimal(7),
                                LatestDailyGrowthDate = reader.IsDBNull(8) ? "" : reader.GetString(8),
                                LatestDailyGrowthPercent = reader.IsDBNull(9) ? 0m : reader.GetDecimal(9),
                                DailyGrowthRatePercent = reader.IsDBNull(10) ? 0m : reader.GetDecimal(10),
                                TechGrowthHoldingRatioPercent = reader.IsDBNull(11) ? 0m : reader.GetDecimal(11),
                                Month1Profit = reader.IsDBNull(12) ? 0m : reader.GetDecimal(12),
                                Month2Profit = reader.IsDBNull(13) ? 0m : reader.GetDecimal(13),
                                Month3Profit = reader.IsDBNull(14) ? 0m : reader.GetDecimal(14),
                                Month4Profit = reader.IsDBNull(15) ? 0m : reader.GetDecimal(15),
                                Month5Profit = reader.IsDBNull(16) ? 0m : reader.GetDecimal(16),
                                Month6Profit = reader.IsDBNull(17) ? 0m : reader.GetDecimal(17),
                                Month7Profit = reader.IsDBNull(18) ? 0m : reader.GetDecimal(18),
                                Month8Profit = reader.IsDBNull(19) ? 0m : reader.GetDecimal(19),
                                Month9Profit = reader.IsDBNull(20) ? 0m : reader.GetDecimal(20),
                                Month10Profit = reader.IsDBNull(21) ? 0m : reader.GetDecimal(21),
                                Month11Profit = reader.IsDBNull(22) ? 0m : reader.GetDecimal(22),
                                Month12Profit = reader.IsDBNull(23) ? 0m : reader.GetDecimal(23),
                                Month1GrowthPercent = reader.IsDBNull(24) ? 0m : reader.GetDecimal(24),
                                Quarter1GrowthPercent = reader.IsDBNull(25) ? 0m : reader.GetDecimal(25),
                                YearGrowthPercent = reader.IsDBNull(26) ? 0m : reader.GetDecimal(26),
                                IsWatched = watchedCodes.Contains(reader.GetString(0))
                            });
                        }
                    }
                }

                return list;
            }
        }

        public void UpdateFundWatchStatus(string fundCode, bool isWatched)
        {
            lock (_syncRoot)
            {
                using (var cmd = _connection.CreateCommand())
                {
                    if (isWatched)
                    {
                        cmd.CommandText = "INSERT OR REPLACE INTO WatchedFunds (Code, WatchedAt) VALUES (@Code, @WatchedAt)";
                        cmd.Parameters.Add(new SQLiteParameter("@Code", fundCode));
                        cmd.Parameters.Add(new SQLiteParameter("@WatchedAt", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")));
                    }
                    else
                    {
                        cmd.CommandText = "DELETE FROM WatchedFunds WHERE Code = @Code";
                        cmd.Parameters.Add(new SQLiteParameter("@Code", fundCode));
                    }
                    cmd.ExecuteNonQuery();
                }
            }
        }

        public List<string> GetWatchedFundCodes()
        {
            lock (_syncRoot)
            {
                var codes = new List<string>();
                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = "SELECT Code FROM WatchedFunds";
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            codes.Add(reader.GetString(0));
                        }
                    }
                }
                return codes;
            }
        }

        public List<FundHolding> LoadHoldings(string fundCode)
        {
            lock (_syncRoot)
            {
                var list = new List<FundHolding>();

                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = @"SELECT Rank, StockCode, StockName, NetValueRatio, SharesText,
                        MarketValueWan, MarketValueText, MarketValueYuan, ReportDate
                        FROM Holdings WHERE FundCode = @FundCode ORDER BY Rank ASC";
                    cmd.Parameters.Add(new SQLiteParameter("@FundCode", fundCode));

                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            list.Add(new FundHolding
                            {
                                Rank = reader.GetInt32(0),
                                StockCode = reader.IsDBNull(1) ? "" : reader.GetString(1),
                                StockName = reader.IsDBNull(2) ? "" : reader.GetString(2),
                                NetValueRatio = reader.IsDBNull(3) ? "" : reader.GetString(3),
                                SharesText = reader.IsDBNull(4) ? "" : reader.GetString(4),
                                MarketValueWan = reader.IsDBNull(5) ? 0m : reader.GetDecimal(5),
                                MarketValueText = reader.IsDBNull(6) ? "" : reader.GetString(6),
                                MarketValueYuan = reader.IsDBNull(7) ? 0m : reader.GetDecimal(7),
                                ReportDate = reader.IsDBNull(8) ? "" : reader.GetString(8)
                            });
                        }
                    }
                }

                return list;
            }
        }

        public int GetFundCount()
        {
            lock (_syncRoot)
            {
                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = "SELECT COUNT(*) FROM Funds";
                    var result = cmd.ExecuteScalar();
                    return result == null ? 0 : Convert.ToInt32(result);
                }
            }
        }

        public bool HasHoldings(string fundCode)
        {
            lock (_syncRoot)
            {
                return HasHoldingsInternal(fundCode);
            }
        }

        private bool HasHoldingsInternal(string fundCode)
        {
            using (var cmd = _connection.CreateCommand())
            {
                cmd.CommandText = "SELECT COUNT(*) FROM Holdings WHERE FundCode = @FundCode";
                cmd.Parameters.Add(new SQLiteParameter("@FundCode", fundCode));
                var result = cmd.ExecuteScalar();
                return result != null && Convert.ToInt32(result) > 0;
            }
        }

        private void ExecuteNonQuery(string sql, params SQLiteParameter[] parameters)
        {
            using (var cmd = _connection.CreateCommand())
            {
                cmd.CommandText = sql;
                if (parameters != null)
                {
                    foreach (var p in parameters)
                    {
                        cmd.Parameters.Add(p);
                    }
                }

                cmd.ExecuteNonQuery();
            }
        }

        public void Dispose()
        {
            if (_connection != null)
            {
                _connection.Close();
                _connection.Dispose();
                _connection = null;
            }
        }

        public void SaveSimulatedHolding(string fundCode, string fundName, string fundType, decimal holdingAmount)
        {
            lock (_syncRoot)
            {
                ExecuteNonQuery(
                    "INSERT OR REPLACE INTO SimulatedHoldings (FundCode, FundName, FundType, HoldingAmount, AddedAt) VALUES (@FundCode, @FundName, @FundType, @HoldingAmount, @AddedAt)",
                    new SQLiteParameter("@FundCode", fundCode),
                    new SQLiteParameter("@FundName", fundName ?? ""),
                    new SQLiteParameter("@FundType", fundType ?? ""),
                    new SQLiteParameter("@HoldingAmount", holdingAmount),
                    new SQLiteParameter("@AddedAt", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")));
            }
        }

        public void DeleteSimulatedHolding(string fundCode)
        {
            lock (_syncRoot)
            {
                ExecuteNonQuery("DELETE FROM SimulatedHoldings WHERE FundCode = @FundCode",
                    new SQLiteParameter("@FundCode", fundCode));
            }
        }

        public List<SimulatedHolding> LoadSimulatedHoldings()
        {
            lock (_syncRoot)
            {
                var list = new List<SimulatedHolding>();
                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = "SELECT FundCode, FundName, FundType, HoldingAmount, AddedAt FROM SimulatedHoldings ORDER BY AddedAt DESC";
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            list.Add(new SimulatedHolding
                            {
                                FundCode = reader.GetString(0),
                                FundName = reader.IsDBNull(1) ? "" : reader.GetString(1),
                                FundType = reader.IsDBNull(2) ? "" : reader.GetString(2),
                                HoldingAmount = reader.IsDBNull(3) ? 0m : reader.GetDecimal(3),
                                AddedAt = reader.IsDBNull(4) ? "" : reader.GetString(4)
                            });
                        }
                    }
                }
                return list;
            }
        }

        public string GetFundNameByCode(string code)
        {
            lock (_syncRoot)
            {
                using (var cmd = _connection.CreateCommand())
                {
                    cmd.CommandText = "SELECT Name FROM Funds WHERE Code = @Code LIMIT 1";
                    cmd.Parameters.Add(new SQLiteParameter("@Code", code));
                    var result = cmd.ExecuteScalar();
                    return result != null ? result.ToString() : null;
                }
            }
        }
    }

    public sealed class StockInstitutionHolding
    {
        public string FundCode { get; set; }
        public string FundName { get; set; }
        public string FundType { get; set; }
        public string StockCode { get; set; }
        public string StockName { get; set; }
        public string NetValueRatio { get; set; }
        public decimal MarketValueWan { get; set; }
        public decimal MarketValueYuan { get; set; }
        public string ReportDate { get; set; }
        public string QueryTime { get; set; }
    }

    public sealed class SectorHoldingRawItem
    {
        public string FundCode { get; set; }
        public string FundName { get; set; }
        public string FundType { get; set; }
        public string StockCode { get; set; }
        public string StockName { get; set; }
        public decimal MarketValueWan { get; set; }
        public string ReportDate { get; set; }
    }
}
