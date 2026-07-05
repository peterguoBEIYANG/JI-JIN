using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;

namespace FundYieldPredictor
{
    public sealed class MainForm : Form
    {
        private readonly FundDataService _service = new FundDataService();

        private TextBox _principalTextBox;

        private NumericUpDown _maxFundsNumericUpDown;

        private Button _loadButton;

        private Button _cancelButton;

        private Button _exportButton;

        private Button _updateHoldingsButton;

        private Button _updateRatioFromDbButton;

        private TextBox _stockCodeTextBox;

        private Button _queryInstitutionHoldingsButton;

        private Button _analyzeSectorButton;


        private TextBox _searchTextBox;

        private TextBox _nameSearchTextBox;

        private CheckBox _hideClosedAndSuspendedCheckBox;

        private CheckBox _showOnlyWatchedCheckBox;

        private CheckBox _hideMoneyMarketCheckBox;

        private CheckBox _hideEtfCheckBox;

        private DataGridView _grid;

        private ProgressBar _progressBar;

        private Label _statusLabel;

        private Label _dailyEstimateLabel;

        private Button _simulatedHoldingButton;

        private Button _refreshHoldingButton;

        private Button _followedFundsButton;

        private Button _simulatedHoldingSummaryButton;

        private Label _simulatedAvgLabel;

        private Label _watchedAvgLabel;

        private System.Windows.Forms.Timer _simulatedAvgTimer;

        private System.Windows.Forms.Timer _watchedAvgTimer;

        private SplitContainer _splitContainer;

        private DataGridView _holdingGrid;

        private CancellationTokenSource _cancellationTokenSource;

        private DataTable _sourceDataTable;

        public MainForm()
        {
            InitializeComponent();
            LoadSavedState();
        }

        private void InitializeComponent()
        {
            this.Text = "公募基金收益预测工具";
            base.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            base.Width = 1400;
            base.Height = 820;
            this.MinimumSize = new System.Drawing.Size(1100, 650);
            this.Font = new System.Drawing.Font("Microsoft YaHei UI", 9f);
            System.Windows.Forms.Panel panel = new System.Windows.Forms.Panel();
            panel.Dock = System.Windows.Forms.DockStyle.Top;
            panel.Height = 200;
            panel.Padding = new System.Windows.Forms.Padding(12);
            System.Windows.Forms.Panel panel2 = panel;
            System.Windows.Forms.Label label = new System.Windows.Forms.Label();
            label.Text = "本金：";
            label.AutoSize = true;
            label.Left = 12;
            label.Top = 18;
            System.Windows.Forms.Label value = label;
            this._principalTextBox = new System.Windows.Forms.TextBox
            {
                Left = 64,
                Top = 14,
                Width = 140,
                Text = "10000"
            };
            System.Windows.Forms.Label label2 = new System.Windows.Forms.Label();
            label2.Text = "检索数量（0=全部）：";
            label2.AutoSize = true;
            label2.Left = 224;
            label2.Top = 18;
            System.Windows.Forms.Label value2 = label2;
            this._maxFundsNumericUpDown = new System.Windows.Forms.NumericUpDown
            {
                Left = 360,
                Top = 14,
                Width = 100,
                Minimum = 0m,
                Maximum = 100000m,
                Value = 200m,
                ThousandsSeparator = true
            };
            this._loadButton = new System.Windows.Forms.Button
            {
                Text = "开始检索并计算",
                Left = 484,
                Top = 12,
                Width = 132,
                Height = 28
            };
            this._loadButton.Click += new System.EventHandler(LoadButton_Click);
            this._cancelButton = new System.Windows.Forms.Button
            {
                Text = "取消",
                Left = 628,
                Top = 12,
                Width = 80,
                Height = 28,
                Enabled = false
            };
            this._cancelButton.Click += new System.EventHandler(CancelButton_Click);
            this._exportButton = new System.Windows.Forms.Button
            {
                Text = "导出Excel",
                Left = 720,
                Top = 12,
                Width = 92,
                Height = 28
            };
            this._exportButton.Click += new System.EventHandler(ExportButton_Click);
            this._updateHoldingsButton = new System.Windows.Forms.Button
            {
                Text = "更新持仓明细",
                Left = 828,
                Top = 50,
                Width = 116,
                Height = 28,
                Enabled = false
            };
            this._updateHoldingsButton.Click += new System.EventHandler(UpdateHoldingsButton_Click);
            this._updateRatioFromDbButton = new System.Windows.Forms.Button
            {
                Text = "数据库更新含科率",
                Left = 956,
                Top = 50,
                Width = 132,
                Height = 28,
                Enabled = false
            };
            this._updateRatioFromDbButton.Click += new System.EventHandler(UpdateRatioFromDbButton_Click);
            this._simulatedHoldingButton = new System.Windows.Forms.Button
            {
                Text = "模拟持仓",
                Left = 12,
                Top = 126,
                Width = 80,
                Height = 28
            };
            this._simulatedHoldingButton.Click += new System.EventHandler(SimulatedHoldingButton_Click);
            this._refreshHoldingButton = new System.Windows.Forms.Button
            {
                Text = "刷新持仓",
                Left = 100,
                Top = 126,
                Width = 80,
                Height = 28,
                Enabled = false
            };
            this._refreshHoldingButton.Click += new System.EventHandler(RefreshHoldingButton_Click);
            this._followedFundsButton = new System.Windows.Forms.Button
            {
                Text = "已关注基金持股汇总",
                Left = 185,
                Top = 126,
                Width = 130,
                Height = 28,
                Enabled = false
            };
            this._followedFundsButton.Click += new System.EventHandler(FollowedFundsButton_Click);
            this._simulatedHoldingSummaryButton = new System.Windows.Forms.Button
            {
                Text = "模拟持仓基金持股汇总",
                Left = 320,
                Top = 126,
                Width = 150,
                Height = 28,
                Enabled = false
            };
            this._simulatedHoldingSummaryButton.Click += new System.EventHandler(SimulatedHoldingSummaryButton_Click);
            this._simulatedAvgLabel = new System.Windows.Forms.Label
            {
                Left = 12,
                Top = 156,
                AutoSize = true,
                ForeColor = System.Drawing.Color.Red,
                Font = new System.Drawing.Font("Microsoft YaHei UI", 9f),
                TextAlign = System.Drawing.ContentAlignment.MiddleLeft,
                Text = ""
            };
            this._simulatedAvgTimer = new System.Windows.Forms.Timer();
            this._simulatedAvgTimer.Interval = 30000;
            this._simulatedAvgTimer.Tick += async delegate
            {
                await this.RefreshSimulatedAvgAsync();
            };
            this._watchedAvgLabel = new System.Windows.Forms.Label
            {
                Left = 12,
                Top = 170,
                AutoSize = true,
                ForeColor = System.Drawing.Color.Red,
                Font = new System.Drawing.Font("Microsoft YaHei UI", 9f),
                TextAlign = System.Drawing.ContentAlignment.MiddleLeft,
                Text = ""
            };
            this._watchedAvgTimer = new System.Windows.Forms.Timer();
            this._watchedAvgTimer.Interval = 30000;
            this._watchedAvgTimer.Tick += async delegate
            {
                await this.RefreshWatchedAvgAsync();
            };
            System.Windows.Forms.Panel panel3 = new System.Windows.Forms.Panel();
            panel3.Left = 12;
            panel3.Top = 88;
            panel3.Width = 520;
            panel3.Height = 34;
            panel3.BackColor = System.Drawing.Color.AliceBlue;
            panel3.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            System.Windows.Forms.Panel panel4 = panel3;
            System.Windows.Forms.Label label3 = new System.Windows.Forms.Label();
            label3.Text = "股票代码：";
            label3.AutoSize = true;
            label3.Left = 12;
            label3.Top = 9;
            label3.Font = new System.Drawing.Font("Microsoft YaHei UI", 9f, System.Drawing.FontStyle.Bold);
            System.Windows.Forms.Label value3 = label3;
            this._stockCodeTextBox = new System.Windows.Forms.TextBox
            {
                Left = 84,
                Top = 5,
                Width = 130
            };
            this._queryInstitutionHoldingsButton = new System.Windows.Forms.Button
            {
                Text = "查询机构持仓",
                Left = 226,
                Top = 3,
                Width = 116,
                Height = 26
            };
            this._queryInstitutionHoldingsButton.Click += new System.EventHandler(QueryInstitutionHoldingsButton_Click);
            System.Windows.Forms.Label label4 = new System.Windows.Forms.Label();
            label4.Text = "本功能读取本地持仓数据库";
            label4.AutoSize = true;
            label4.Left = 356;
            label4.Top = 9;
            label4.ForeColor = System.Drawing.Color.SteelBlue;
            System.Windows.Forms.Label value4 = label4;
            panel4.Controls.Add(value3);
            panel4.Controls.Add(this._stockCodeTextBox);
            panel4.Controls.Add(this._queryInstitutionHoldingsButton);
            panel4.Controls.Add(value4);
            System.Windows.Forms.Panel panel5 = new System.Windows.Forms.Panel();
            panel5.Left = 548;
            panel5.Top = 88;
            panel5.Width = 220;
            panel5.Height = 34;
            panel5.BackColor = System.Drawing.Color.MistyRose;
            panel5.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            System.Windows.Forms.Panel panel6 = panel5;
            this._analyzeSectorButton = new System.Windows.Forms.Button
            {
                Text = "分析机构持仓板块",
                Left = 12,
                Top = 3,
                Width = 160,
                Height = 26
            };
            this._analyzeSectorButton.Click += new System.EventHandler(AnalyzeSectorButton_Click);
            panel6.Controls.Add(this._analyzeSectorButton);
            System.Windows.Forms.Label label5 = new System.Windows.Forms.Label();
            label5.Text = "基金编号搜索：";
            label5.AutoSize = true;
            label5.Left = 828;
            label5.Top = 18;
            System.Windows.Forms.Label value5 = label5;
            this._searchTextBox = new System.Windows.Forms.TextBox
            {
                Left = 924,
                Top = 14,
                Width = 160,
                Enabled = false
            };
            this._searchTextBox.TextChanged += new System.EventHandler(SearchTextBox_TextChanged);
            System.Windows.Forms.Label label6 = new System.Windows.Forms.Label();
            label6.Text = "基金名称搜索：";
            label6.AutoSize = true;
            label6.Left = 1094;
            label6.Top = 18;
            System.Windows.Forms.Label value6 = label6;
            this._nameSearchTextBox = new System.Windows.Forms.TextBox
            {
                Left = 1190,
                Top = 14,
                Width = 160,
                Enabled = false
            };
            this._nameSearchTextBox.TextChanged += new System.EventHandler(NameSearchTextBox_TextChanged);
            this._hideClosedAndSuspendedCheckBox = new System.Windows.Forms.CheckBox
            {
                Text = "不显示 暂停申购和封闭期 基金",
                AutoSize = true,
                Left = 1360,
                Top = 17,
                Checked = false
            };
            this._hideClosedAndSuspendedCheckBox.CheckedChanged += new System.EventHandler(HideClosedAndSuspendedCheckBox_CheckedChanged);
            this._showOnlyWatchedCheckBox = new System.Windows.Forms.CheckBox
            {
                Text = "只显示关注的基金",
                AutoSize = true,
                Left = 1360,
                Top = 36,
                Checked = false,
                Enabled = false
            };
            this._showOnlyWatchedCheckBox.CheckedChanged += new System.EventHandler(ShowOnlyWatchedCheckBox_CheckedChanged);
            this._hideMoneyMarketCheckBox = new System.Windows.Forms.CheckBox
            {
                Text = "不显示货币基金",
                AutoSize = true,
                Left = 1360,
                Top = 90,
                Checked = false,
                Enabled = false
            };
            this._hideMoneyMarketCheckBox.CheckedChanged += new System.EventHandler(HideMoneyMarketCheckBox_CheckedChanged);
            this._hideEtfCheckBox = new System.Windows.Forms.CheckBox
            {
                Text = "不显示ETF",
                AutoSize = true,
                Left = 1360,
                Top = 108,
                Checked = false,
                Enabled = false
            };
            this._hideEtfCheckBox.CheckedChanged += new System.EventHandler(HideEtfCheckBox_CheckedChanged);
            this._dailyEstimateLabel = new System.Windows.Forms.Label
            {
                AutoSize = true,
                Left = 1100,
                Top = 72,
                ForeColor = System.Drawing.Color.Red,
                Font = new System.Drawing.Font("Microsoft YaHei UI", 10f, System.Drawing.FontStyle.Bold),
                Text = ""
            };
            this._progressBar = new System.Windows.Forms.ProgressBar
            {
                Left = 12,
                Top = 54,
                Width = 800,
                Height = 18,
                Minimum = 0
            };
            this._statusLabel = new System.Windows.Forms.Label
            {
                Left = 1100,
                Top = 54,
                AutoSize = true,
                Text = "输入本金后点击开始。点击列名可排序。"
            };
            panel2.Controls.Add(value);
            panel2.Controls.Add(this._principalTextBox);
            panel2.Controls.Add(value2);
            panel2.Controls.Add(this._maxFundsNumericUpDown);
            panel2.Controls.Add(this._loadButton);
            panel2.Controls.Add(this._cancelButton);
            panel2.Controls.Add(this._exportButton);
            panel2.Controls.Add(this._updateHoldingsButton);
            panel2.Controls.Add(this._updateRatioFromDbButton);
            panel2.Controls.Add(this._simulatedHoldingButton);
            panel2.Controls.Add(this._refreshHoldingButton);
            panel2.Controls.Add(this._followedFundsButton);
            panel2.Controls.Add(this._simulatedHoldingSummaryButton);
            panel2.Controls.Add(this._simulatedAvgLabel);
            panel2.Controls.Add(this._watchedAvgLabel);
            panel2.Controls.Add(panel4);
            panel2.Controls.Add(panel6);
            panel2.Controls.Add(value5);
            panel2.Controls.Add(this._searchTextBox);
            panel2.Controls.Add(value6);
            panel2.Controls.Add(this._nameSearchTextBox);
            panel2.Controls.Add(this._hideClosedAndSuspendedCheckBox);
            panel2.Controls.Add(this._showOnlyWatchedCheckBox);
            panel2.Controls.Add(this._hideMoneyMarketCheckBox);
            panel2.Controls.Add(this._hideEtfCheckBox);
            panel2.Controls.Add(this._dailyEstimateLabel);
            panel2.Controls.Add(this._progressBar);
            panel2.Controls.Add(this._statusLabel);
            this._grid = new System.Windows.Forms.DataGridView
            {
                Dock = System.Windows.Forms.DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                BackgroundColor = System.Drawing.Color.White,
                BorderStyle = System.Windows.Forms.BorderStyle.None
            };
            this._grid.DataBindingComplete += new System.Windows.Forms.DataGridViewBindingCompleteEventHandler(Grid_DataBindingComplete);
            this._grid.CellFormatting += new System.Windows.Forms.DataGridViewCellFormattingEventHandler(Grid_CellFormatting);
            this._grid.CellValueChanged += new System.Windows.Forms.DataGridViewCellEventHandler(Grid_CellValueChanged);
            this._grid.CurrentCellDirtyStateChanged += new System.EventHandler(Grid_CurrentCellDirtyStateChanged);
            this._grid.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(Grid_CellDoubleClick);
            this._grid.KeyDown += new System.Windows.Forms.KeyEventHandler(Grid_KeyDown);
            this._grid.CellMouseDown += new System.Windows.Forms.DataGridViewCellMouseEventHandler(Grid_CellMouseDown);
            this._holdingGrid = new System.Windows.Forms.DataGridView
            {
                Dock = System.Windows.Forms.DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                BackgroundColor = System.Drawing.Color.White,
                BorderStyle = System.Windows.Forms.BorderStyle.None,
                ReadOnly = true
            };
            this._holdingGrid.CellFormatting += new System.Windows.Forms.DataGridViewCellFormattingEventHandler(HoldingGrid_CellFormatting);
            this._holdingGrid.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(HoldingGrid_CellDoubleClick);
            this._splitContainer = new System.Windows.Forms.SplitContainer
            {
                Dock = System.Windows.Forms.DockStyle.Fill,
                Orientation = System.Windows.Forms.Orientation.Horizontal,
                SplitterWidth = 4,
                SplitterDistance = 400
            };
            this._splitContainer.Panel1.Controls.Add(this._grid);
            this._splitContainer.Panel2.Controls.Add(this._holdingGrid);
            base.Controls.Add(this._splitContainer);
            base.Controls.Add(panel2);
        }

        private async void LoadButton_Click(object sender, EventArgs e)
        {
            decimal principal;
            if (!TryParsePrincipal(out principal) || principal <= 0m)
            {
                MessageBox.Show("请输入大于 0 的本金。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                return;
            }
            SetBusy(busy: true);
            _cancellationTokenSource = new CancellationTokenSource();
            Progress<LoadProgress> progress = new Progress<LoadProgress>(delegate(LoadProgress p)
            {
                _progressBar.Maximum = Math.Max(1, p.Total);
                _progressBar.Value = Math.Min(p.Current, _progressBar.Maximum);
                _statusLabel.Text = p.Message;
            });
            try
            {
                int maxFunds = (int)_maxFundsNumericUpDown.Value;
                _service.Database.ClearFundsAndInputs();
                List<FundProjection> results = await _service.LoadProjectionsAsync(principal, maxFunds, progress, _cancellationTokenSource.Token);
                _service.Database.SaveInputs(_principalTextBox.Text, _maxFundsNumericUpDown.Value);
                _sourceDataTable = BuildDataTable(results);
                _grid.DataSource = _sourceDataTable;
                _searchTextBox.Enabled = true;
                _nameSearchTextBox.Enabled = true;
                _hideClosedAndSuspendedCheckBox.Enabled = true;
                _showOnlyWatchedCheckBox.Enabled = true;
                _hideMoneyMarketCheckBox.Enabled = true;
                _hideEtfCheckBox.Enabled = true;
                _searchTextBox.Text = "";
                _nameSearchTextBox.Text = "";
                ApplyFilters();
                _statusLabel.Text = "完成：共 " + results.Count + " 条记录（已存入本地数据库）。";
            }
            catch (OperationCanceledException)
            {
                _statusLabel.Text = "已取消。";
            }
            catch (Exception ex2)
            {
                MessageBox.Show(ex2.Message, "运行出错", MessageBoxButtons.OK, MessageBoxIcon.Hand);
                _statusLabel.Text = "运行出错。";
            }
            finally
            {
                _cancellationTokenSource.Dispose();
                _cancellationTokenSource = null;
                SetBusy(busy: false);
            }
        }

        private void CancelButton_Click(object sender, EventArgs e)
        {
            if (_cancellationTokenSource != null)
            {
                _cancellationTokenSource.Cancel();
                _statusLabel.Text = "正在取消...";
            }
        }

        private async void UpdateHoldingsButton_Click(object sender, EventArgs e)
        {
            if (_service.Database.GetFundCount() == 0)
            {
                MessageBox.Show("数据库中没有基金数据，请先点击搜索导入基金数据。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                return;
            }
            SetBusy(busy: true);
            _cancellationTokenSource = new CancellationTokenSource();
            Progress<LoadProgress> progress = new Progress<LoadProgress>(delegate(LoadProgress p)
            {
                _progressBar.Maximum = Math.Max(1, p.Total);
                _progressBar.Value = Math.Min(p.Current, _progressBar.Maximum);
                _statusLabel.Text = p.Message;
            });
            try
            {
                int updatedCount = await _service.UpdateHoldingsAndTechRatiosAsync(progress, _cancellationTokenSource.Token);
                List<FundProjection> results = _service.Database.LoadAllFunds();
                _sourceDataTable = BuildDataTable(results);
                _grid.DataSource = _sourceDataTable;
                _searchTextBox.Enabled = true;
                _nameSearchTextBox.Enabled = true;
                _hideClosedAndSuspendedCheckBox.Enabled = true;
                _hideMoneyMarketCheckBox.Enabled = true;
                _hideEtfCheckBox.Enabled = true;
                ApplyFilters();
                MessageBox.Show("持仓明细更新完成，共更新 " + updatedCount + " 个基金的持仓数据。", "持仓明细更新完成", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                _statusLabel.Text = "持仓明细更新完成：共更新 " + updatedCount + " 个基金，界面已刷新。";
            }
            catch (OperationCanceledException)
            {
                _statusLabel.Text = "持仓明细更新已取消。";
            }
            catch (Exception ex2)
            {
                MessageBox.Show(ex2.Message, "更新持仓明细失败", MessageBoxButtons.OK, MessageBoxIcon.Hand);
                _statusLabel.Text = "更新持仓明细失败。";
            }
            finally
            {
                _cancellationTokenSource.Dispose();
                _cancellationTokenSource = null;
                SetBusy(busy: false);
            }
        }

        private async void UpdateRatioFromDbButton_Click(object sender, EventArgs e)
        {
            if (_service.Database.GetFundCount() == 0)
            {
                MessageBox.Show("数据库中没有基金数据，请先点击搜索导入基金数据。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                return;
            }
            SetBusy(busy: true);
            _statusLabel.Text = "正在从数据库持仓表计算含科率...";
            try
            {
                int updatedCount = await Task.Run(() => _service.Database.UpdateFundTechGrowthRatiosFromDatabaseHoldings());
                List<FundProjection> results = _service.Database.LoadAllFunds();
                _sourceDataTable = BuildDataTable(results);
                _grid.DataSource = _sourceDataTable;
                _searchTextBox.Enabled = true;
                _nameSearchTextBox.Enabled = true;
                _hideClosedAndSuspendedCheckBox.Enabled = true;
                _hideMoneyMarketCheckBox.Enabled = true;
                _hideEtfCheckBox.Enabled = true;
                ApplyFilters();
                MessageBox.Show("数据库含科率更新完成，共更新 " + updatedCount + " 条基金数据。", "数据库含科率更新完成", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                _statusLabel.Text = "数据库含科率更新完成：共更新 " + updatedCount + " 条基金数据，界面已刷新。";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "数据库含科率更新失败", MessageBoxButtons.OK, MessageBoxIcon.Hand);
                _statusLabel.Text = "数据库含科率更新失败。";
            }
            finally
            {
                SetBusy(busy: false);
            }
        }

        private void QueryInstitutionHoldingsButton_Click(object sender, EventArgs e)
        {
            string text = (_stockCodeTextBox.Text ?? "").Trim();
            if (string.IsNullOrWhiteSpace(text))
            {
                MessageBox.Show("请输入股票代码。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                return;
            }
            try
            {
                List<StockInstitutionHolding> list = _service.Database.LoadStockInstitutionHoldings(text);
                using (InstitutionHoldingForm institutionHoldingForm = new InstitutionHoldingForm(text, list))
                {
                    institutionHoldingForm.ShowDialog(this);
                }
                _statusLabel.Text = string.Format("机构持仓查询完成：股票代码 {0}，共 {1} 个基金。", text, list.Count);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "查询机构持仓失败", MessageBoxButtons.OK, MessageBoxIcon.Hand);
                _statusLabel.Text = "查询机构持仓失败。";
            }
        }

        private void AnalyzeSectorButton_Click(object sender, EventArgs e)
        {
            try
            {
                List<SectorHoldingRawItem> list = _service.Database.LoadSectorHoldingRawItems();
                if (list.Count == 0)
                {
                    MessageBox.Show("数据库持仓表中没有可分析的数据，请先更新持仓明细。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                    return;
                }
                Dictionary<string, string> conceptMap = _service.Database.LoadStockMainConceptMap();
                List<SectorAnalysisItem> list2 = BuildSectorAnalysis(list, conceptMap);
                using (SectorAnalysisForm sectorAnalysisForm = new SectorAnalysisForm(list2))
                {
                    sectorAnalysisForm.ShowDialog(this);
                }
                _statusLabel.Text = "机构持仓板块分析完成：共 " + list2.Count + " 个板块。";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "分析机构持仓板块失败", MessageBoxButtons.OK, MessageBoxIcon.Hand);
                _statusLabel.Text = "分析机构持仓板块失败。";
            }
        }


        private static List<SectorAnalysisItem> BuildSectorAnalysis(IList<SectorHoldingRawItem> rawItems, IDictionary<string, string> conceptMap)
        {
            return (from x in (from x in rawItems
                    where !string.IsNullOrWhiteSpace(x.StockCode)
                    group x by GetMainSectorName(x.StockCode, x.StockName, conceptMap)).Select(delegate(IGrouping<string, SectorHoldingRawItem> g)
                {
                    SectorAnalysisItem sectorAnalysisItem = new SectorAnalysisItem
                    {
                        SectorName = g.Key,
                        MarketValueWan = g.Sum((SectorHoldingRawItem x) => x.MarketValueWan),
                        StockCount = g.Select((SectorHoldingRawItem x) => x.StockCode).Distinct().Count(),
                        FundCount = (from x in g
                            select x.FundCode into x
                            where !string.IsNullOrWhiteSpace(x)
                            select x).Distinct().Count()
                    };
                    sectorAnalysisItem.Stocks = (from x in g
                        group x by x.StockCode into s
                        select new SectorStockDetail
                        {
                            StockCode = s.Key,
                            StockName = (s.Select((SectorHoldingRawItem x) => x.StockName).FirstOrDefault((string x) => !string.IsNullOrWhiteSpace(x)) ?? ""),
                            MarketValueWan = s.Sum((SectorHoldingRawItem x) => x.MarketValueWan),
                            FundCount = (from x in s
                                select x.FundCode into x
                                where !string.IsNullOrWhiteSpace(x)
                                select x).Distinct().Count()
                        } into x
                        orderby x.MarketValueWan descending, x.StockCode
                        select x).ToList();
                    sectorAnalysisItem.Funds = (from x in g
                        group x by x.FundCode into f
                        select new SectorFundDetail
                        {
                            FundCode = f.Key,
                            FundName = (f.Select((SectorHoldingRawItem x) => x.FundName).FirstOrDefault((string x) => !string.IsNullOrWhiteSpace(x)) ?? ""),
                            FundType = (f.Select((SectorHoldingRawItem x) => x.FundType).FirstOrDefault((string x) => !string.IsNullOrWhiteSpace(x)) ?? ""),
                            MarketValueWan = f.Sum((SectorHoldingRawItem x) => x.MarketValueWan),
                            StockCount = f.Select((SectorHoldingRawItem x) => x.StockCode).Distinct().Count()
                        } into x
                        orderby x.MarketValueWan descending, x.FundCode
                        select x).ToList();
                    return sectorAnalysisItem;
                })
                orderby x.MarketValueWan descending, x.SectorName
                select x).ToList();
        }

        private static string GetMainSectorName(string stockCode, string stockName, IDictionary<string, string> conceptMap)
        {
            if (!string.IsNullOrWhiteSpace(stockCode) && conceptMap != null && conceptMap.ContainsKey(stockCode))
            {
                string text = conceptMap[stockCode];
                if (!string.IsNullOrWhiteSpace(text))
                {
                    return text;
                }
            }
            string value = stockName ?? "";
            if (ContainsAny(value, "银行"))
            {
                return "银行";
            }
            if (ContainsAny(value, "证券", "券商", "期货", "保险", "信托", "金控", "财富", "东方财富", "同花顺"))
            {
                return "非银金融";
            }
            if (ContainsAny(value, "半导体", "芯片", "微电", "电子", "光电", "集成", "晶圆", "封测", "传感", "显示", "面板", "闻泰", "立讯", "歌尔", "京东方", "韦尔", "兆易", "卓胜微", "北方华创", "中芯", "沪硅"))
            {
                return "电子";
            }
            if (ContainsAny(value, "通信", "通讯", "信通", "电信", "移动", "联通", "中兴", "烽火", "光迅", "亨通", "中天科技", "中国卫通"))
            {
                return "通信";
            }
            if (ContainsAny(value, "电气", "电源", "电机", "电池", "锂电", "光伏", "风电", "储能", "能源", "逆变", "输变电", "宁德", "阳光电源", "隆基", "通威", "晶科", "天合", "亿纬", "璞泰来", "恩捷", "先导智能", "迈为", "固德威", "锦浪"))
            {
                return "电力设备";
            }
            if (ContainsAny(value, "有色", "黄金", "铜", "铝", "锂", "钴", "镍", "钨", "钼", "稀土", "矿业", "矿产", "紫金", "赣锋", "天齐", "华友", "洛阳钼业", "山东黄金", "中金黄金", "中国铝业", "北方稀土"))
            {
                return "有色金属";
            }
            if (ContainsAny(value, "电力", "水电", "火电", "核电", "华能", "华电", "国电", "长江电力", "三峡", "浙能", "川投能源"))
            {
                return "公用事业";
            }
            if (ContainsAny(value, "医药", "生物", "药业", "制药", "医疗", "疫苗", "康泰", "恒瑞", "迈瑞", "药明", "爱尔", "片仔癀", "智飞", "沃森"))
            {
                return "医药生物";
            }
            if (ContainsAny(value, "白酒", "酒", "食品", "饮料", "乳业", "调味", "茅台", "五粮液", "泸州老窖", "山西汾酒", "伊利", "海天", "双汇", "青岛啤酒"))
            {
                return "食品饮料";
            }
            if (ContainsAny(value, "软件", "信息", "数据", "网络", "智能", "科技", "云", "数字", "安全", "金山", "用友", "科大讯飞", "恒生电子", "浪潮信息", "宝信软件"))
            {
                return "计算机";
            }
            if (ContainsAny(value, "汽车", "汽配", "轮胎", "长城", "长安", "上汽", "广汽", "比亚迪", "赛力斯", "江淮", "福耀", "德赛西威", "拓普"))
            {
                return "汽车";
            }
            if (ContainsAny(value, "地产", "置业", "万科", "保利发展", "招商蛇口", "金地"))
            {
                return "房地产";
            }
            if (ContainsAny(value, "煤", "石油", "石化", "燃气", "中国石油", "中国石化", "陕西煤业", "中国神华", "兖矿", "中煤"))
            {
                return "能源";
            }
            if (ContainsAny(value, "钢铁", "宝钢", "包钢", "鞍钢", "华菱", "首钢"))
            {
                return "钢铁";
            }
            if (ContainsAny(value, "化工", "化学", "材料", "万华", "荣盛石化", "恒力石化", "卫星化学", "龙佰"))
            {
                return "基础化工";
            }
            if (ContainsAny(value, "机械", "重工", "机床", "机器人", "三一", "中联重科", "徐工", "汇川技术", "大族激光"))
            {
                return "机械设备";
            }
            if (ContainsAny(value, "建筑", "建材", "水泥", "中国建筑", "海螺水泥", "中国中铁", "中国交建", "中国铁建"))
            {
                return "建筑建材";
            }
            if (ContainsAny(value, "航空", "机场", "航运", "物流", "快递", "铁路", "高速", "顺丰", "南方航空", "中国国航", "上海机场", "京沪高铁"))
            {
                return "交通运输";
            }
            if (ContainsAny(value, "传媒", "影视", "出版", "教育", "游戏", "广告", "芒果超媒", "分众传媒", "三七互娱", "世纪华通"))
            {
                return "传媒";
            }
            if (string.IsNullOrWhiteSpace(stockCode))
            {
                return "其它行业";
            }
            return "其它行业";
        }

        private static bool ContainsAny(string value, params string[] keywords)
        {
            if (string.IsNullOrWhiteSpace(value) || keywords == null)
            {
                return false;
            }
            foreach (string value2 in keywords)
            {
                if (!string.IsNullOrWhiteSpace(value2) && value.IndexOf(value2, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }
            }
            return false;
        }

        private async void Grid_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _grid.Rows.Count)
            {
                return;
            }
            if (e.ColumnIndex >= 0 && _grid.Columns[e.ColumnIndex].HeaderText == "基金名称")
            {
                DataGridViewCell dataGridViewCell = _grid.Rows[e.RowIndex].Cells["基金代码"];
                if (dataGridViewCell != null && dataGridViewCell.Value != null)
                {
                    string arg = dataGridViewCell.Value.ToString().Trim();
                    string fileName = "https://fund.eastmoney.com/" + arg + ".html";
                    Process.Start(fileName);
                }
            }
            else
            {
                await OpenHoldingDetailForRowAsync(_grid.Rows[e.RowIndex]);
            }
        }

        private async void Grid_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Space && _grid.CurrentRow != null && !_grid.CurrentRow.IsNewRow)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                await OpenHoldingDetailForRowAsync(_grid.CurrentRow);
            }
        }

        private void Grid_CellMouseDown(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.RowIndex == -1 && e.ColumnIndex >= 0 && e.Button == MouseButtons.Right)
            {
                DataGridViewColumn dataGridViewColumn = _grid.Columns[e.ColumnIndex];
                if (dataGridViewColumn != null)
                {
                    dataGridViewColumn.Visible = false;
                }
            }
        }

        private async Task OpenHoldingDetailForRowAsync(DataGridViewRow row)
        {
            string code = Convert.ToString(row.Cells["基金代码"].Value);
            string name = Convert.ToString(row.Cells["基金名称"].Value);
            if (string.IsNullOrWhiteSpace(code))
            {
                return;
            }
            SetBusy(busy: true);
            _statusLabel.Text = "正在获取持仓明细：" + code + " " + name;
            try
            {
                List<FundHolding> holdings;
                if (_service.Database.HasHoldings(code))
                {
                    holdings = _service.Database.LoadHoldings(code);
                    _statusLabel.Text = string.Format("从本地数据库加载持仓：{0} {1}，共 {2} 条。", code, name, holdings.Count);
                }
                else
                {
                    holdings = await _service.LoadHoldingsAsync(code, CancellationToken.None);
                }
                using (HoldingDetailForm holdingDetailForm = new HoldingDetailForm(code, name, holdings))
                {
                    holdingDetailForm.ShowDialog(this);
                }
                _statusLabel.Text = string.Format("已打开持仓明细：{0} {1}，共 {2} 条。", code, name, holdings.Count);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "获取持仓明细失败", MessageBoxButtons.OK, MessageBoxIcon.Hand);
                _statusLabel.Text = "获取持仓明细失败。";
            }
            finally
            {
                SetBusy(busy: false);
            }
        }

        private void ExportButton_Click(object sender, EventArgs e)
        {
            if (_grid.Rows.Count == 0)
            {
                MessageBox.Show("当前没有可导出的结果。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                return;
            }
            using (SaveFileDialog saveFileDialog = new SaveFileDialog())
            {
                saveFileDialog.Title = "导出Excel";
                saveFileDialog.Filter = "Excel 97-2003 工作簿 (*.xls)|*.xls";
                saveFileDialog.FileName = "基金收益预测_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xls";
                saveFileDialog.OverwritePrompt = true;
                if (saveFileDialog.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }
                try
                {
                    ExportGridToExcel(saveFileDialog.FileName);
                    _statusLabel.Text = "已导出Excel：" + saveFileDialog.FileName;
                    MessageBox.Show("导出完成。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "导出失败", MessageBoxButtons.OK, MessageBoxIcon.Hand);
                }
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            base.OnFormClosing(e);
        }

        private bool TryParsePrincipal(out decimal principal)
        {
            string s = (_principalTextBox.Text ?? "").Trim();
            return decimal.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, out principal) || decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out principal);
        }

        private void SetBusy(bool busy)
        {
            _loadButton.Enabled = !busy;
            _cancelButton.Enabled = busy;
            _exportButton.Enabled = !busy;
            _updateHoldingsButton.Enabled = !busy && _sourceDataTable != null;
            _updateRatioFromDbButton.Enabled = !busy && _sourceDataTable != null;
            _queryInstitutionHoldingsButton.Enabled = !busy;
            _stockCodeTextBox.Enabled = !busy;
            _analyzeSectorButton.Enabled = !busy;
            _principalTextBox.Enabled = !busy;
            _maxFundsNumericUpDown.Enabled = !busy;
            _searchTextBox.Enabled = !busy && _sourceDataTable != null;
            _nameSearchTextBox.Enabled = !busy && _sourceDataTable != null;
            _simulatedHoldingSummaryButton.Enabled = !busy && _service.Database.LoadSimulatedHoldings().Count > 0;
            _hideClosedAndSuspendedCheckBox.Enabled = !busy && _sourceDataTable != null;
            _showOnlyWatchedCheckBox.Enabled = !busy && _sourceDataTable != null;
            _hideMoneyMarketCheckBox.Enabled = !busy && _sourceDataTable != null;
            _hideEtfCheckBox.Enabled = !busy && _sourceDataTable != null;
            _progressBar.Value = 0;
        }

        private void SearchTextBox_TextChanged(object sender, EventArgs e)
        {
            ApplyFilters();
        }

        private void NameSearchTextBox_TextChanged(object sender, EventArgs e)
        {
            ApplyFilters();
        }

        private void HideClosedAndSuspendedCheckBox_CheckedChanged(object sender, EventArgs e)
        {
            ApplyFilters();
        }

        private void ApplyFilters()
        {
            if (_sourceDataTable == null)
            {
                return;
            }
            string value = (_searchTextBox.Text ?? "").Trim();
            string value2 = (_nameSearchTextBox.Text ?? "").Trim();
            List<string> list = new List<string>();
            if (!string.IsNullOrEmpty(value))
            {
                list.Add("[基金代码] LIKE '%" + EscapeRowFilterValue(value) + "%'");
            }
            if (!string.IsNullOrEmpty(value2))
            {
                list.Add("[基金名称] LIKE '%" + EscapeRowFilterValue(value2) + "%'");
            }
            if (_hideClosedAndSuspendedCheckBox.Checked)
            {
                list.Add("([申购限制] IS NULL OR (Convert([申购限制], 'System.String') NOT LIKE '%暂停申购%' AND Convert([申购限制], 'System.String') NOT LIKE '%封闭期%'))");
            }
            if (_showOnlyWatchedCheckBox.Checked)
            {
                list.Add("[关注] = True");
            }
            if (_hideMoneyMarketCheckBox.Checked)
            {
                list.Add("(Convert([基金类型], 'System.String') NOT LIKE '%货币%')");
            }
            if (_hideEtfCheckBox.Checked)
            {
                list.Add("(Convert([基金名称], 'System.String') NOT LIKE '%ETF%')");
            }
            DataView defaultView = _sourceDataTable.DefaultView;
            defaultView.RowFilter = string.Join(" AND ", list.ToArray());
            DataTable dataTable = defaultView.ToTable();
            if (dataTable.Columns.Contains("序号"))
            {
                for (int i = 0; i < dataTable.Rows.Count; i++)
                {
                    dataTable.Rows[i]["序号"] = i + 1;
                }
            }
            if (dataTable.Rows.Count > 0)
            {
                DataRow dataRow = dataTable.NewRow();
                dataRow["基金代码"] = "合计";
                dataRow["基金名称"] = "共" + dataTable.Rows.Count + "条";
                dataRow["序号"] = DBNull.Value;
                foreach (DataColumn column in dataTable.Columns)
                {
                    if (!(column.DataType == typeof(decimal)) || !(column.ColumnName != "序号"))
                    {
                        continue;
                    }
                    decimal num = 0m;
                    foreach (DataRow row in dataTable.Rows)
                    {
                        if (row[column] != DBNull.Value && row[column] != null)
                        {
                            num += Convert.ToDecimal(row[column]);
                        }
                    }
                    dataRow[column.ColumnName] = num;
                }
                dataTable.Rows.Add(dataRow);
            }
            _grid.DataSource = dataTable;
            if (string.IsNullOrEmpty(value) && !_hideClosedAndSuspendedCheckBox.Checked && !_showOnlyWatchedCheckBox.Checked && !_hideMoneyMarketCheckBox.Checked && !_hideEtfCheckBox.Checked)
            {
                _statusLabel.Text = "共 " + _sourceDataTable.Rows.Count + " 条记录。";
            }
            else
            {
                _statusLabel.Text = "当前筛选：共 " + _grid.Rows.Count + " 条记录。";
            }
            UpdateWatchedAvgGrowth();
        }

        private void UpdateWatchedAvgGrowth()
        {
            decimal principal;
            if (_sourceDataTable == null)
            {
                _dailyEstimateLabel.Text = "";
                return;
            }
            decimal num = 0m;
            int num2 = 0;
            foreach (DataRow row in _sourceDataTable.Rows)
            {
                if ((bool)row["关注"])
                {
                    object obj = row["最近一日涨幅(%)"];
                    if (obj != DBNull.Value && obj != null)
                    {
                        num += Convert.ToDecimal(obj);
                        num2++;
                    }
                }
            }
            if (num2 > 0)
            {
                decimal num3 = num / (decimal)num2;
                if (TryParsePrincipal(out principal) && principal > 0m)
                {
                    decimal num4 = principal * num3 / 100m;
                    _dailyEstimateLabel.Text = "当日收益测算金额: " + num4.ToString("N2");
                }
                else
                {
                    _dailyEstimateLabel.Text = "";
                }
            }
            else
            {
                _dailyEstimateLabel.Text = "";
            }
        }

        private void ShowOnlyWatchedCheckBox_CheckedChanged(object sender, EventArgs e)
        {
            ApplyFilters();
        }

        private void HideMoneyMarketCheckBox_CheckedChanged(object sender, EventArgs e)
        {
            ApplyFilters();
        }

        private void HideEtfCheckBox_CheckedChanged(object sender, EventArgs e)
        {
            ApplyFilters();
        }

        private static string EscapeRowFilterValue(string value)
        {
            return value.Replace("'", "''").Replace("[", "[[]").Replace("%", "[%]")
                .Replace("*", "[*]");
        }

        private DataTable BuildDataTable(IEnumerable<FundProjection> results)
        {
            decimal value;
            List<SimulatedHolding> list = _service.Database.LoadSimulatedHoldings();
            Dictionary<string, decimal> dictionary = new Dictionary<string, decimal>();
            foreach (SimulatedHolding item in list)
            {
                dictionary[item.FundCode] = item.HoldingAmount;
            }
            DataTable dataTable = new DataTable();
            dataTable.TableName = "Results";
            dataTable.Columns.Add("序号", typeof(int));
            dataTable.Columns.Add("基金代码", typeof(string));
            dataTable.Columns.Add("基金名称", typeof(string));
            dataTable.Columns.Add("基金类型", typeof(string));
            dataTable.Columns.Add("净资产规模", typeof(string));
            dataTable.Columns.Add("申购限制", typeof(string));
            dataTable.Columns.Add("赎回限制", typeof(string));
            dataTable.Columns.Add("最新净值日期", typeof(string));
            dataTable.Columns.Add("最新单位净值", typeof(decimal));
            dataTable.Columns.Add("最近涨幅日期", typeof(string));
            dataTable.Columns.Add("最近一日涨幅(%)", typeof(decimal));
            dataTable.Columns.Add("当月日均增长率(%)", typeof(decimal));
            dataTable.Columns.Add("含科率(%)", typeof(decimal));
            dataTable.Columns.Add("关注", typeof(bool));
            dataTable.Columns.Add("近1月涨幅(%)", typeof(decimal));
            dataTable.Columns.Add("近3月涨幅(%)", typeof(decimal));
            dataTable.Columns.Add("近1年涨幅(%)", typeof(decimal));
            dataTable.Columns.Add("模拟持仓金额", typeof(decimal));
            int num = 0;
            foreach (FundProjection result in results)
            {
                dictionary.TryGetValue(result.Code, out value);
                dataTable.Rows.Add(++num, result.Code, result.Name, result.Type, result.NetAssetScale, result.PurchaseLimit, result.RedemptionLimit, result.LatestNavDate, result.LatestNav, result.LatestDailyGrowthDate, result.LatestDailyGrowthPercent, result.DailyGrowthRatePercent, result.TechGrowthHoldingRatioPercent, result.IsWatched, result.Month1GrowthPercent, result.Quarter1GrowthPercent, result.YearGrowthPercent, value);
            }
            return dataTable;
        }

        private void LoadSavedState()
        {
            decimal maxFunds;
            string principal;
            try
            {
                FundDatabase database = _service.Database;
                if (database.LoadInputs(out principal, out maxFunds))
                {
                    _principalTextBox.Text = principal;
                    if (maxFunds < _maxFundsNumericUpDown.Minimum)
                    {
                        maxFunds = _maxFundsNumericUpDown.Minimum;
                    }
                    if (maxFunds > _maxFundsNumericUpDown.Maximum)
                    {
                        maxFunds = _maxFundsNumericUpDown.Maximum;
                    }
                    _maxFundsNumericUpDown.Value = maxFunds;
                }
                int fundCount = database.GetFundCount();
                if (fundCount > 0)
                {
                    List<FundProjection> list = database.LoadAllFunds();
                    _sourceDataTable = BuildDataTable(list);
                    _grid.DataSource = _sourceDataTable;
                    _searchTextBox.Enabled = true;
                    _nameSearchTextBox.Enabled = true;
                    _hideClosedAndSuspendedCheckBox.Enabled = true;
                    _showOnlyWatchedCheckBox.Enabled = true;
                    _hideMoneyMarketCheckBox.Enabled = true;
                    _hideEtfCheckBox.Enabled = true;
                    _updateHoldingsButton.Enabled = true;
                    _updateRatioFromDbButton.Enabled = true;
                    _followedFundsButton.Enabled = _service.Database.GetWatchedFundCodes().Count > 0;
                    _simulatedHoldingSummaryButton.Enabled = _service.Database.LoadSimulatedHoldings().Count > 0;
                    _searchTextBox.Text = "";
                    _nameSearchTextBox.Text = "";
                    _statusLabel.Text = "已从本地数据库恢复 " + list.Count + " 条记录。点击列名可排序，也可以重新检索。";
                    Task task = RefreshSimulatedAvgAsync();
                    Task task2 = RefreshWatchedAvgAsync();
                }
                else
                {
                    TryLoadLegacyXmlState();
                }
            }
            catch
            {
                _statusLabel.Text = "未能恢复上次数据，可以重新检索。";
            }
            _followedFundsButton.Enabled = _service.Database.GetWatchedFundCodes().Count > 0;
            _simulatedHoldingSummaryButton.Enabled = _service.Database.LoadSimulatedHoldings().Count > 0;
        }

        private void TryLoadLegacyXmlState()
        {
            decimal result;
            try
            {
                string legacyStateFilePath = GetLegacyStateFilePath();
                if (!File.Exists(legacyStateFilePath))
                {
                    return;
                }
                DataSet dataSet = new DataSet("FundYieldPredictorState");
                dataSet.ReadXml(legacyStateFilePath, XmlReadMode.ReadSchema);
                if (dataSet.Tables.Contains("Inputs") && dataSet.Tables["Inputs"].Rows.Count > 0)
                {
                    DataRow dataRow = dataSet.Tables["Inputs"].Rows[0];
                    _principalTextBox.Text = Convert.ToString(dataRow["Principal"], CultureInfo.InvariantCulture);
                    if (decimal.TryParse(Convert.ToString(dataRow["MaxFunds"], CultureInfo.InvariantCulture), out result))
                    {
                        if (result < _maxFundsNumericUpDown.Minimum)
                        {
                            result = _maxFundsNumericUpDown.Minimum;
                        }
                        if (result > _maxFundsNumericUpDown.Maximum)
                        {
                            result = _maxFundsNumericUpDown.Maximum;
                        }
                        _maxFundsNumericUpDown.Value = result;
                    }
                }
                if (dataSet.Tables.Contains("Results"))
                {
                    DataTable dataTable = dataSet.Tables["Results"];
                    EnsureTechRatioColumn(dataTable);
                    _sourceDataTable = dataTable;
                    _grid.DataSource = dataTable;
                    _searchTextBox.Enabled = true;
                    _nameSearchTextBox.Enabled = true;
                    _hideClosedAndSuspendedCheckBox.Enabled = true;
                    _hideMoneyMarketCheckBox.Enabled = true;
                    _hideEtfCheckBox.Enabled = true;
                    _updateHoldingsButton.Enabled = true;
                    _updateRatioFromDbButton.Enabled = true;
                    _followedFundsButton.Enabled = _service.Database.GetWatchedFundCodes().Count > 0;
                    _simulatedHoldingSummaryButton.Enabled = _service.Database.LoadSimulatedHoldings().Count > 0;
                    _searchTextBox.Text = "";
                    _nameSearchTextBox.Text = "";
                    _statusLabel.Text = "已从旧版缓存恢复 " + dataTable.Rows.Count + " 条记录。";
                }
            }
            catch
            {
            }
        }

        private static void EnsureTechRatioColumn(DataTable table)
        {
            if (!table.Columns.Contains("含科率(%)"))
            {
                table.Columns.Add("含科率(%)", typeof(decimal));
            }
            foreach (DataRow row in table.Rows)
            {
                if (row["含科率(%)"] == DBNull.Value || string.IsNullOrWhiteSpace(Convert.ToString(row["含科率(%)"])))
                {
                    row["含科率(%)"] = 0m;
                }
            }
            if (table.Columns.Contains("当月日均增长率(%)"))
            {
                table.Columns["含科率(%)"].SetOrdinal(table.Columns["当月日均增长率(%)"].Ordinal + 1);
            }
        }

        private static string GetLegacyStateFilePath()
        {
            string folderPath = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(folderPath, "FundYieldPredictor", "state.xml");
        }

        private void ExportGridToExcel(string filePath)
        {
            StringBuilder stringBuilder = new StringBuilder();
            stringBuilder.AppendLine("<?xml version=\"1.0\"?>");
            stringBuilder.AppendLine("<?mso-application progid=\"Excel.Sheet\"?>");
            stringBuilder.AppendLine("<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\"");
            stringBuilder.AppendLine(" xmlns:o=\"urn:schemas-microsoft-com:office:office\"");
            stringBuilder.AppendLine(" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"");
            stringBuilder.AppendLine(" xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\">");
            stringBuilder.AppendLine("<Worksheet ss:Name=\"基金收益预测\">");
            stringBuilder.AppendLine("<Table>");
            stringBuilder.AppendLine("<Row>");
            foreach (DataGridViewColumn column in _grid.Columns)
            {
                if (column.Visible)
                {
                    AppendExcelCell(stringBuilder, column.HeaderText, isNumber: false);
                }
            }
            stringBuilder.AppendLine("</Row>");
            foreach (DataGridViewRow item in _grid.Rows.Cast<DataGridViewRow>())
            {
                if (item.IsNewRow)
                {
                    continue;
                }
                stringBuilder.AppendLine("<Row>");
                foreach (DataGridViewColumn column2 in _grid.Columns)
                {
                    if (column2.Visible)
                    {
                        object value = item.Cells[column2.Index].Value;
                        bool isNumber = value is byte || value is short || value is int || value is long || value is float || value is double || value is decimal;
                        AppendExcelCell(stringBuilder, (value == null) ? "" : Convert.ToString(value, CultureInfo.InvariantCulture), isNumber);
                    }
                }
                stringBuilder.AppendLine("</Row>");
            }
            stringBuilder.AppendLine("</Table>");
            stringBuilder.AppendLine("</Worksheet>");
            stringBuilder.AppendLine("</Workbook>");
            File.WriteAllText(filePath, stringBuilder.ToString(), Encoding.UTF8);
        }

        private static void AppendExcelCell(StringBuilder builder, string value, bool isNumber)
        {
            decimal result;
            if (isNumber && decimal.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out result))
            {
                builder.Append("<Cell><Data ss:Type=\"Number\">");
                builder.Append(result.ToString(CultureInfo.InvariantCulture));
                builder.AppendLine("</Data></Cell>");
            }
            else
            {
                builder.Append("<Cell><Data ss:Type=\"String\">");
                builder.Append(EscapeXml(value));
                builder.AppendLine("</Data></Cell>");
            }
        }

        private static string EscapeXml(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return "";
            }
            return value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
                .Replace("\"", "&quot;")
                .Replace("'", "&apos;");
        }

        private void Grid_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            foreach (DataGridViewColumn column in _grid.Columns)
            {
                column.SortMode = DataGridViewColumnSortMode.Automatic;
                if (column.ValueType == typeof(decimal))
                {
                    column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                    if (column.HeaderText.Contains("增长率"))
                    {
                        column.DefaultCellStyle.Format = "N6";
                    }
                    else
                    {
                        column.DefaultCellStyle.Format = "N2";
                    }
                }
            }
            if (_grid.Columns.Contains("基金名称"))
            {
                _grid.Columns["基金名称"].Width = 220;
            }
            if (_grid.Columns.Contains("关注"))
            {
                DataGridViewColumn dataGridViewColumn2 = _grid.Columns["关注"];
                dataGridViewColumn2.ReadOnly = false;
                dataGridViewColumn2.Width = 50;
                dataGridViewColumn2.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter;
                dataGridViewColumn2.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            }
            if (_grid.Columns.Contains("近1月涨幅(%)"))
            {
                _grid.Columns["近1月涨幅(%)"].Width = 95;
            }
            if (_grid.Columns.Contains("近3月涨幅(%)"))
            {
                _grid.Columns["近3月涨幅(%)"].Width = 95;
            }
            if (_grid.Columns.Contains("近1年涨幅(%)"))
            {
                _grid.Columns["近1年涨幅(%)"].Width = 95;
            }
        }

        private void Grid_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        {
            if (_grid.IsCurrentCellDirty && _grid.CurrentCell is DataGridViewCheckBoxCell)
            {
                _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            }
        }

        private void Grid_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0 || _grid.Columns[e.ColumnIndex].Name != "关注")
            {
                return;
            }
            DataGridViewRow dataGridViewRow = _grid.Rows[e.RowIndex];
            string text = dataGridViewRow.Cells["基金代码"].Value as string;
            bool flag = dataGridViewRow.Cells["关注"].Value is bool && (bool)dataGridViewRow.Cells["关注"].Value;
            if (string.IsNullOrEmpty(text))
            {
                return;
            }
            if (_sourceDataTable != null)
            {
                foreach (DataRow row in _sourceDataTable.Rows)
                {
                    if (row["基金代码"] as string == text)
                    {
                        row["关注"] = flag;
                        break;
                    }
                }
            }
            try
            {
                _service.Database.UpdateFundWatchStatus(text, flag);
            }
            catch (Exception ex)
            {
                _statusLabel.Text = "保存关注状态失败: " + ex.Message;
            }
            UpdateWatchedAvgGrowth();
        }

        private void Grid_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            decimal result;
            if (e.RowIndex < 0 || e.ColumnIndex < 0)
            {
                return;
            }
            DataGridViewColumn dataGridViewColumn = _grid.Columns[e.ColumnIndex];
            if (dataGridViewColumn == null)
            {
                return;
            }
            object value = _grid.Rows[e.RowIndex].Cells["基金代码"].Value;
            if (value != null && value.ToString() == "合计")
            {
                e.CellStyle.Font = new Font(e.CellStyle.Font, FontStyle.Bold);
            }
            if (dataGridViewColumn.HeaderText == "申购限制")
            {
                string text = ((e.Value == null) ? "" : Convert.ToString(e.Value));
                if (text.Contains("暂停申购"))
                {
                    e.CellStyle.BackColor = Color.DimGray;
                    e.CellStyle.ForeColor = Color.White;
                    e.CellStyle.SelectionBackColor = Color.DarkSlateGray;
                    e.CellStyle.SelectionForeColor = Color.White;
                }
                else if (text.Contains("限制大额申购"))
                {
                    e.CellStyle.BackColor = Color.LightYellow;
                    e.CellStyle.SelectionBackColor = Color.Khaki;
                    e.CellStyle.ForeColor = Color.Black;
                    e.CellStyle.SelectionForeColor = Color.Black;
                }
                else if (text.Contains("开放申购"))
                {
                    e.CellStyle.BackColor = Color.Honeydew;
                    e.CellStyle.SelectionBackColor = Color.LightGreen;
                    e.CellStyle.ForeColor = Color.Black;
                    e.CellStyle.SelectionForeColor = Color.Black;
                }
                else
                {
                    e.CellStyle.BackColor = Color.White;
                    e.CellStyle.SelectionBackColor = SystemColors.Highlight;
                    e.CellStyle.ForeColor = Color.Black;
                    e.CellStyle.SelectionForeColor = Color.White;
                }
                return;
            }
            string[] source = new string[4] { "当月日均增长率(%)", "近1月涨幅(%)", "近3月涨幅(%)", "近1年涨幅(%)" };
            if (source.Contains(dataGridViewColumn.HeaderText))
            {
                if (e.Value == null || !decimal.TryParse(Convert.ToString(e.Value, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out result))
                {
                    e.CellStyle.BackColor = Color.White;
                }
                else if (result > 0m)
                {
                    e.CellStyle.BackColor = Color.MistyRose;
                    e.CellStyle.SelectionBackColor = Color.LightCoral;
                }
                else if (result < 0m)
                {
                    e.CellStyle.BackColor = Color.Honeydew;
                    e.CellStyle.SelectionBackColor = Color.LightGreen;
                }
                else
                {
                    e.CellStyle.BackColor = Color.White;
                }
            }
        }

        private void HoldingGrid_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0)
            {
                return;
            }
            object value = _holdingGrid.Rows[e.RowIndex].Cells["基金代码"].Value;
            if (value != null && value.ToString() == "合计")
            {
                e.CellStyle.Font = new Font(e.CellStyle.Font, FontStyle.Bold);
                e.CellStyle.BackColor = Color.FromArgb(240, 240, 240);
            }
            DataGridViewColumn dataGridViewColumn = _holdingGrid.Columns[e.ColumnIndex];
            if (dataGridViewColumn == null)
            {
                return;
            }
            decimal result;
            if (dataGridViewColumn.HeaderText == "持仓金额")
            {
                if (e.Value != null && decimal.TryParse(Convert.ToString(e.Value, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out result))
                {
                    e.Value = (result / 10000m).ToString("F2") + "万";
                    e.FormattingApplied = true;
                }
            }
            else if (dataGridViewColumn.HeaderText == "近1日收益" && e.Value != null && decimal.TryParse(Convert.ToString(e.Value, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out result))
            {
                e.Value = (result / 10000m).ToString("F2") + "万";
                e.FormattingApplied = true;
            }
        }

        private void HoldingGrid_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0)
            {
                return;
            }
            DataGridViewCell dataGridViewCell;
            string text;
            if (_holdingGrid.Columns[e.ColumnIndex].HeaderText == "基金名称")
            {
                dataGridViewCell = _holdingGrid.Rows[e.RowIndex].Cells["基金代码"];
                if (dataGridViewCell != null && dataGridViewCell.Value != null)
                {
                    text = dataGridViewCell.Value.ToString().Trim();
                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        string fileName = "https://fund.eastmoney.com/" + text + ".html";
                        Process.Start(fileName);
                    }
                }
                return;
            }
            DataGridViewRow dataGridViewRow = _holdingGrid.Rows[e.RowIndex];
            dataGridViewCell = dataGridViewRow.Cells["基金代码"];
            text = "";
            if (dataGridViewCell != null && dataGridViewCell.Value != null)
            {
                text = dataGridViewCell.Value.ToString().Trim();
            }
            if (!(text == "合计"))
            {
                DataGridViewCell dataGridViewCell2 = dataGridViewRow.Cells["基金名称"];
                string name = ((dataGridViewCell2 != null && dataGridViewCell2.Value != null) ? dataGridViewCell2.Value.ToString().Trim() : "");
                if (!string.IsNullOrWhiteSpace(text))
                {
                    OpenHoldingDetailFromHoldingGrid(text, name);
                }
            }
        }

        private async void OpenHoldingDetailFromHoldingGrid(string code, string name)
        {
            _statusLabel.Text = "正在获取持仓明细：" + code + " " + name;
            try
            {
                List<FundHolding> holdings = ((!_service.Database.HasHoldings(code)) ? (await _service.LoadHoldingsAsync(code, CancellationToken.None)) : _service.Database.LoadHoldings(code));
                using (HoldingDetailForm holdingDetailForm = new HoldingDetailForm(code, name, holdings))
                {
                    holdingDetailForm.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("获取持仓明细失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Hand);
            }
        }

        private async void SimulatedHoldingButton_Click(object sender, EventArgs e)
        {
            FundDatabase db = _service.Database;
            List<SimulatedHolding> holdings = db.LoadSimulatedHoldings();
            if (holdings.Count > 0)
            {
                if (!ShowHoldingListDialog(holdings, db))
                {
                    return;
                }
                List<SimulatedHolding> updatedHoldings = db.LoadSimulatedHoldings();
                if (updatedHoldings.Count > 0)
                {
                    _cancellationTokenSource = new CancellationTokenSource();
                    _refreshHoldingButton.Enabled = false;
                    _statusLabel.Text = "正在加载模拟持仓数据...";
                    Progress<LoadProgress> progress = new Progress<LoadProgress>(delegate(LoadProgress p)
                    {
                        _statusLabel.Text = p.Message;
                    });
                    try
                    {
                        DisplayHoldingResults(await _service.LoadHoldingProjectionsAsync(updatedHoldings, progress, _cancellationTokenSource.Token).ConfigureAwait(continueOnCapturedContext: true), updatedHoldings);
                    }
                    catch (Exception ex)
                    {
                        _statusLabel.Text = "加载失败: " + ex.Message;
                    }
                    finally
                    {
                        _cancellationTokenSource.Dispose();
                        _cancellationTokenSource = null;
                        _refreshHoldingButton.Enabled = updatedHoldings.Count > 0;
                    }
                }
                else
                {
                    _holdingGrid.DataSource = BuildEmptyHoldingTable();
                    _refreshHoldingButton.Enabled = false;
                    _statusLabel.Text = "模拟持仓列表（请在上方点击\"模拟持仓\"录入）";
                }
                RefreshMainGridHoldingColumn();
                return;
            }
            using (HoldingEntryForm holdingEntryForm = new HoldingEntryForm(null, _service))
            {
                if (holdingEntryForm.ShowDialog() == DialogResult.OK && holdingEntryForm.SavedHolding != null)
                {
                    db.SaveSimulatedHolding(holdingEntryForm.SavedHolding.FundCode, holdingEntryForm.SavedHolding.FundName, holdingEntryForm.SavedHolding.FundType, holdingEntryForm.SavedHolding.HoldingAmount);
                    LoadHoldingData();
                    RefreshMainGridHoldingColumn();
                }
            }
        }

        private bool ShowHoldingListDialog(List<SimulatedHolding> holdings, FundDatabase db)
        {
            Form listForm = new Form();
            try
            {
                listForm.Text = "模拟持仓管理";
                listForm.StartPosition = FormStartPosition.CenterParent;
                listForm.Width = 500;
                listForm.Height = 350;
                listForm.Font = new Font("Microsoft YaHei UI", 9f);
                listForm.FormBorderStyle = FormBorderStyle.FixedDialog;
                listForm.MaximizeBox = false;
                listForm.MinimizeBox = false;
                DataTable dataTable = new DataTable();
                dataTable.Columns.Add("基金代码", typeof(string));
                dataTable.Columns.Add("基金名称", typeof(string));
                dataTable.Columns.Add("持仓金额", typeof(decimal));
                foreach (SimulatedHolding holding in holdings)
                {
                    dataTable.Rows.Add(holding.FundCode, holding.FundName, holding.HoldingAmount);
                }
                DataGridView grid = new DataGridView
                {
                    Dock = DockStyle.Fill,
                    AllowUserToAddRows = false,
                    AllowUserToDeleteRows = false,
                    SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                    RowHeadersVisible = false,
                    ReadOnly = true,
                    DataSource = dataTable
                };
                Panel panel = new Panel();
                panel.Dock = DockStyle.Bottom;
                panel.Height = 44;
                Panel panel2 = panel;
                Button button = new Button();
                button.Text = "添加";
                button.Left = 10;
                button.Top = 8;
                button.Width = 80;
                Button button2 = button;
                Button button3 = new Button();
                button3.Text = "修改";
                button3.Left = 100;
                button3.Top = 8;
                button3.Width = 80;
                Button button4 = button3;
                Button button5 = new Button();
                button5.Text = "删除";
                button5.Left = 190;
                button5.Top = 8;
                button5.Width = 80;
                Button button6 = button5;
                Button button7 = new Button();
                button7.Text = "关闭";
                button7.Left = 320;
                button7.Top = 8;
                button7.Width = 80;
                button7.DialogResult = DialogResult.Cancel;
                Button value = button7;
                panel2.Controls.Add(button2);
                panel2.Controls.Add(button4);
                panel2.Controls.Add(button6);
                panel2.Controls.Add(value);
                listForm.Controls.Add(grid);
                listForm.Controls.Add(panel2);
                button2.Click += delegate
                {
                    using (HoldingEntryForm holdingEntryForm = new HoldingEntryForm(null, _service))
                    {
                        if (holdingEntryForm.ShowDialog() == DialogResult.OK && holdingEntryForm.SavedHolding != null)
                        {
                            db.SaveSimulatedHolding(holdingEntryForm.SavedHolding.FundCode, holdingEntryForm.SavedHolding.FundName, holdingEntryForm.SavedHolding.FundType, holdingEntryForm.SavedHolding.HoldingAmount);
                            listForm.DialogResult = DialogResult.OK;
                            listForm.Close();
                        }
                    }
                };
                button4.Click += delegate
                {
                    if (grid.SelectedRows.Count != 0)
                    {
                        string code = (string)grid.SelectedRows[0].Cells["基金代码"].Value;
                        SimulatedHolding simulatedHolding = holdings.FirstOrDefault((SimulatedHolding x) => x.FundCode == code);
                        if (simulatedHolding != null)
                        {
                            using (HoldingEntryForm holdingEntryForm = new HoldingEntryForm(simulatedHolding, _service))
                            {
                                if (holdingEntryForm.ShowDialog() == DialogResult.OK)
                                {
                                    if (holdingEntryForm.Deleted)
                                    {
                                        db.DeleteSimulatedHolding(code);
                                    }
                                    else if (holdingEntryForm.SavedHolding != null)
                                    {
                                        db.SaveSimulatedHolding(holdingEntryForm.SavedHolding.FundCode, holdingEntryForm.SavedHolding.FundName, holdingEntryForm.SavedHolding.FundType, holdingEntryForm.SavedHolding.HoldingAmount);
                                    }
                                    listForm.DialogResult = DialogResult.OK;
                                    listForm.Close();
                                }
                            }
                        }
                    }
                };
                button6.Click += delegate
                {
                    if (grid.SelectedRows.Count != 0)
                    {
                        string text = (string)grid.SelectedRows[0].Cells["基金代码"].Value;
                        if (MessageBox.Show("确定删除 " + text + " 的持仓？", "确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                        {
                            db.DeleteSimulatedHolding(text);
                            listForm.DialogResult = DialogResult.OK;
                            listForm.Close();
                        }
                    }
                };
                return listForm.ShowDialog() == DialogResult.OK;
            }
            finally
            {
                if (listForm != null)
                {
                    ((IDisposable)listForm).Dispose();
                }
            }
        }

        private void RefreshMainGridHoldingColumn()
        {
            if (_sourceDataTable == null)
            {
                return;
            }
            List<SimulatedHolding> list = _service.Database.LoadSimulatedHoldings();
            Dictionary<string, decimal> dictionary = new Dictionary<string, decimal>();
            foreach (SimulatedHolding item in list)
            {
                dictionary[item.FundCode] = item.HoldingAmount;
            }
            if (!_sourceDataTable.Columns.Contains("模拟持仓金额"))
            {
                return;
            }
            foreach (DataRow row in _sourceDataTable.Rows)
            {
                string key = row["基金代码"] as string;
            if (key != null && dictionary.ContainsKey(key))                {
                    row["模拟持仓金额"] = dictionary[key];
                }
                else
                {
                    row["模拟持仓金额"] = 0m;
                }
            }
        }

        private async void LoadHoldingData()
        {
            List<SimulatedHolding> holdings = _service.Database.LoadSimulatedHoldings();
            if (holdings.Count == 0)
            {
                _holdingGrid.DataSource = BuildEmptyHoldingTable();
                _statusLabel.Text = "模拟持仓列表（请在上方点击\"模拟持仓\"录入）";
                _refreshHoldingButton.Enabled = false;
                return;
            }
            _refreshHoldingButton.Enabled = true;
            _statusLabel.Text = "正在加载模拟持仓数据...";
            Application.DoEvents();
            Progress<LoadProgress> progress = new Progress<LoadProgress>(delegate(LoadProgress p)
            {
                _statusLabel.Text = p.Message;
            });
            _cancellationTokenSource = new CancellationTokenSource();
            try
            {
                DisplayHoldingResults(await _service.LoadHoldingProjectionsAsync(holdings, progress, _cancellationTokenSource.Token), holdings);
            }
            catch (OperationCanceledException)
            {
                _statusLabel.Text = "已取消。";
            }
            catch (Exception ex2)
            {
                _statusLabel.Text = "加载失败: " + ex2.Message;
            }
            finally
            {
                _cancellationTokenSource.Dispose();
                _cancellationTokenSource = null;
            }
        }

        private static DataTable BuildEmptyHoldingTable()
        {
            DataTable dataTable = new DataTable();
            dataTable.TableName = "HoldingResults";
            dataTable.Columns.Add("序号", typeof(int));
            dataTable.Columns.Add("基金代码", typeof(string));
            dataTable.Columns.Add("基金名称", typeof(string));
            dataTable.Columns.Add("净资产规模", typeof(string));
            dataTable.Columns.Add("申购限制", typeof(string));
            dataTable.Columns.Add("赎回限制", typeof(string));
            dataTable.Columns.Add("最新净值日期", typeof(string));
            dataTable.Columns.Add("最新单位净值", typeof(decimal));
            dataTable.Columns.Add("最近1日涨幅(%)", typeof(decimal));
            dataTable.Columns.Add("近1日收益", typeof(decimal));
            dataTable.Columns.Add("近1月涨幅(%)", typeof(decimal));
            dataTable.Columns.Add("近3月涨幅(%)", typeof(decimal));
            dataTable.Columns.Add("近1年涨幅(%)", typeof(decimal));
            dataTable.Columns.Add("近1月日均涨幅(%)", typeof(decimal));
            dataTable.Columns.Add("含科率(%)", typeof(decimal));
            dataTable.Columns.Add("持仓金额", typeof(decimal));
            return dataTable;
        }

        private void DisplayHoldingResults(List<FundProjection> projections, List<SimulatedHolding> holdings)
        {
            decimal value;
            Dictionary<string, decimal> dictionary = holdings.ToDictionary((SimulatedHolding x) => x.FundCode, (SimulatedHolding x) => x.HoldingAmount);
            Dictionary<string, string> dictionary2 = holdings.ToDictionary((SimulatedHolding x) => x.FundCode, (SimulatedHolding x) => x.FundName);
            DataTable dataTable = BuildEmptyHoldingTable();
            int num = 0;
            decimal num2 = 0m;
            decimal num3 = 0m;
            decimal num4 = 0m;
            foreach (FundProjection projection in projections)
            {
                if (!dictionary.TryGetValue(projection.Code, out value))
                {
                    value = 0m;
                }
                num2 += value;
                decimal dailyGrowthRatePercent = projection.DailyGrowthRatePercent;
                num3 += dailyGrowthRatePercent * value;
                num4 += projection.LatestDailyGrowthPercent;
                string text = projection.Name;
                if (string.IsNullOrEmpty(text) && dictionary2.ContainsKey(projection.Code))
                {
                    text = dictionary2[projection.Code];
                }
                dataTable.Rows.Add(++num, projection.Code, text, projection.NetAssetScale, projection.PurchaseLimit, projection.RedemptionLimit, projection.LatestNavDate, projection.LatestNav, projection.LatestDailyGrowthPercent, value * projection.LatestDailyGrowthPercent / 100m, projection.Month1GrowthPercent, projection.Quarter1GrowthPercent, projection.YearGrowthPercent, dailyGrowthRatePercent, projection.TechGrowthHoldingRatioPercent, value);
            }
            if (projections.Count > 0)
            {
                DataRow dataRow = dataTable.NewRow();
                dataRow["序号"] = DBNull.Value;
                dataRow["基金代码"] = "合计";
                dataRow["基金名称"] = "共" + projections.Count + "只";
                dataRow["净资产规模"] = "";
                dataRow["申购限制"] = "";
                dataRow["赎回限制"] = "";
                dataRow["最新净值日期"] = "";
                dataRow["最新单位净值"] = DBNull.Value;
                dataRow["最近1日涨幅(%)"] = ((projections.Count > 0) ? (num4 / (decimal)projections.Count) : 0m);
                dataRow["近1日收益"] = 0m;
                dataRow["近1月涨幅(%)"] = DBNull.Value;
                dataRow["近3月涨幅(%)"] = DBNull.Value;
                dataRow["近1年涨幅(%)"] = DBNull.Value;
                dataRow["近1月日均涨幅(%)"] = DBNull.Value;
                dataRow["含科率(%)"] = DBNull.Value;
                dataRow["持仓金额"] = num2;
                decimal num5 = 0m;
                foreach (DataRow row in dataTable.Rows)
                {
                    object obj = row["近1日收益"];
                    if (obj != null && obj != DBNull.Value)
                    {
                        num5 += Convert.ToDecimal(obj);
                    }
                }
                dataRow["近1日收益"] = num5;
                dataTable.Rows.Add(dataRow);
            }
            if (num2 > 0m && holdings.Count > 0)
            {
                decimal num6 = num3 / num2;
                _statusLabel.Text = string.Format("模拟持仓共 {0} 只，总金额 {1:N2}，加权近1月日均涨幅 {2:F4}%，当月预估收益 {3:N2}", holdings.Count, num2, num6, num2 * num6 / 100m);
            }
            else
            {
                _statusLabel.Text = "模拟持仓共 " + holdings.Count + " 只";
            }
            _holdingGrid.DataSource = dataTable;
            foreach (DataGridViewColumn column in _holdingGrid.Columns)
            {
                column.SortMode = DataGridViewColumnSortMode.Automatic;
                if (column.ValueType == typeof(decimal))
                {
                    column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                    column.DefaultCellStyle.Format = "N4";
                }
            }
            if (_holdingGrid.Columns.Contains("持仓金额"))
            {
                _holdingGrid.Columns["持仓金额"].DefaultCellStyle.Format = "N2";
            }
        }

        private void RefreshHoldingButton_Click(object sender, EventArgs e)
        {
            _refreshHoldingButton.Enabled = false;
            try
            {
                LoadHoldingData();
                RefreshMainGridHoldingColumn();
            }
            finally
            {
                if (_service.Database.LoadSimulatedHoldings().Count > 0)
                {
                    _refreshHoldingButton.Enabled = true;
                }
            }
        }

        private async void FollowedFundsButton_Click(object sender, EventArgs e)
        {
            _followedFundsButton.Enabled = false;
            try
            {
                List<string> watchedCodes = _service.Database.GetWatchedFundCodes();
                if (watchedCodes.Count == 0)
                {
                    MessageBox.Show("暂无已关注基金。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                    return;
                }
                _statusLabel.Text = "正在加载 " + watchedCodes.Count + " 只关注基金的持仓数据...";
                List<FundHolding> allHoldings = new List<FundHolding>();
                foreach (string code in watchedCodes)
                {
                    try
                    {
                        List<FundHolding> holdings = ((!_service.Database.HasHoldings(code)) ? (await _service.LoadHoldingsAsync(code, CancellationToken.None)) : _service.Database.LoadHoldings(code));
                        allHoldings.AddRange(holdings);
                    }
                    catch
                    {
                    }
                }
                using (FollowedFundsSummaryForm followedFundsSummaryForm = new FollowedFundsSummaryForm(allHoldings))
                {
                    followedFundsSummaryForm.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("加载失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Hand);
            }
            finally
            {
                _followedFundsButton.Enabled = true;
            }
        }

        private async void SimulatedHoldingSummaryButton_Click(object sender, EventArgs e)
        {
            _simulatedHoldingSummaryButton.Enabled = false;
            try
            {
                List<SimulatedHolding> simulated = _service.Database.LoadSimulatedHoldings();
                if (simulated.Count == 0)
                {
                    MessageBox.Show("暂无模拟持仓基金。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                    return;
                }
                _statusLabel.Text = "正在加载 " + simulated.Count + " 只模拟持仓基金的持股数据...";
                List<FundHolding> allHoldings = new List<FundHolding>();
                foreach (SimulatedHolding item in simulated)
                {
                    try
                    {
                        List<FundHolding> holdings = ((!_service.Database.HasHoldings(item.FundCode)) ? (await _service.LoadHoldingsAsync(item.FundCode, CancellationToken.None)) : _service.Database.LoadHoldings(item.FundCode));
                        allHoldings.AddRange(holdings);
                    }
                    catch
                    {
                    }
                }
                using (FollowedFundsSummaryForm followedFundsSummaryForm = new FollowedFundsSummaryForm(allHoldings, "模拟持仓基金持股汇总"))
                {
                    followedFundsSummaryForm.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("加载失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Hand);
            }
            finally
            {
                _simulatedHoldingSummaryButton.Enabled = true;
            }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            LoadHoldingData();
            _simulatedAvgTimer.Start();
            _watchedAvgTimer.Start();
            Task task = RefreshSimulatedAvgAsync();
            Task task2 = RefreshWatchedAvgAsync();
        }

        private async Task RefreshWatchedAvgAsync()
        {
            try
            {
                List<string> watchedCodes = new List<string>();
                if (_sourceDataTable != null)
                {
                    foreach (DataRow row in _sourceDataTable.Rows)
                    {
                        if (row["关注"] != DBNull.Value && row["关注"] != null && Convert.ToBoolean(row["关注"]))
                        {
                            string text = row["基金代码"] as string;
                            if (!string.IsNullOrWhiteSpace(text) && !watchedCodes.Contains(text))
                            {
                                watchedCodes.Add(text);
                            }
                        }
                    }
                }
                if (watchedCodes.Count == 0)
                {
                    watchedCodes = _service.Database.GetWatchedFundCodes();
                }
                List<FundHolding> watchedHoldings = new List<FundHolding>();
                foreach (string code in watchedCodes)
                {
                    try
                    {
                        List<FundHolding> holdings = ((!_service.Database.HasHoldings(code)) ? (await _service.LoadHoldingsAsync(code, CancellationToken.None)) : _service.Database.LoadHoldings(code));
                        watchedHoldings.AddRange(holdings);
                    }
                    catch
                    {
                    }
                }
                using (FollowedFundsSummaryForm form = new FollowedFundsSummaryForm(null, "已关注基金持股汇总", false))
                {
                    await form.LoadDataAsync(watchedHoldings);
                    decimal? avgChange = form.CalculatedAvgChange;
                    if (!base.IsHandleCreated)
                    {
                        return;
                    }
                    Invoke((Action)delegate
                    {
                        _watchedAvgLabel.Text = string.Format("已关注基金平均股票涨幅（已关注基金{0}只,含股票{1}只）：{2}", watchedCodes.Count, (watchedHoldings.Count > 0) ? (from h in watchedHoldings
                            group h by h.StockCode).Count() : 0, avgChange.HasValue ? (avgChange.Value.ToString("F2") + "%") : "--");
                    });
                }
            }
            catch
            {
            }
        }

        private async Task RefreshSimulatedAvgAsync()
        {
            try
            {
                List<SimulatedHolding> simulated = _service.Database.LoadSimulatedHoldings();
                List<FundHolding> simulatedHoldings = new List<FundHolding>();
                foreach (SimulatedHolding item in simulated)
                {
                    try
                    {
                        List<FundHolding> holdings = ((!_service.Database.HasHoldings(item.FundCode)) ? (await _service.LoadHoldingsAsync(item.FundCode, CancellationToken.None)) : _service.Database.LoadHoldings(item.FundCode));
                        simulatedHoldings.AddRange(holdings);
                    }
                    catch
                    {
                    }
                }
                Tuple<decimal?, int> simulatedResult = await CalcAvgChangeAsync(simulatedHoldings);
                if (base.IsHandleCreated)
                {
                    Invoke((Action)delegate
                    {
                        _simulatedAvgLabel.Text = string.Format("股票平均涨幅（模拟持仓{0}只基金,持股{1}只）：{2}", simulated.Count, simulatedResult.Item2, simulatedResult.Item1.HasValue ? (simulatedResult.Item1.Value.ToString("F2") + "%") : "--");
                    });
                }
            }
            catch
            {
            }
        }

        private async Task<Tuple<decimal?, int>> CalcAvgChangeAsync(List<FundHolding> holdings)
        {
            if (holdings.Count == 0)
            {
                return Tuple.Create<decimal?, int>(null, 0);
            }
            List<FundHolding> unique = (from h in holdings
                group h by h.StockCode into g
                select g.OrderByDescending((FundHolding x) => x.MarketValueWan).First()).ToList();
            if (unique.Count == 0)
            {
                return Tuple.Create<decimal?, int>(null, 0);
            }
            List<string> codeList = (from h in unique
                select h.StockCode into c
                where !string.IsNullOrWhiteSpace(c)
                select c).ToList();
            int batchSize = 60;
            List<List<string>> batches = new List<List<string>>();
            for (int num = 0; num < codeList.Count; num += batchSize)
            {
                batches.Add(codeList.Skip(num).Take(batchSize).ToList());
            }
            List<decimal> changes = new List<decimal>();
            decimal result;
            decimal result2;
            decimal result3;
            using (WebClient client = new WebClient())
            {
                client.Encoding = Encoding.UTF8;
                foreach (List<string> batch in batches)
                {
                    string query = string.Join(",", batch.Select(delegate(string c)
                    {
                        if (c.StartsWith("6"))
                        {
                            return "sh" + c;
                        }
                        return (c.StartsWith("4") || c.StartsWith("8")) ? ("bj" + c) : ("sz" + c);
                    }).ToArray());
                    string url = "http://qt.gtimg.cn/q=" + query;
                    try
                    {
                        string[] lines = (await client.DownloadStringTaskAsync(url)).Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries);
                        string[] array = lines;
                        foreach (string text in array)
                        {
                            string text2 = text.Trim();
                            if (!text2.StartsWith("v_"))
                            {
                                continue;
                            }
                            int num3 = text2.IndexOf('=');
                            if (num3 < 0)
                            {
                                continue;
                            }
                            string text3 = text2.Substring(2, num3 - 2);
                            if (text3.Length > 2)
                            {
                                text3.Substring(2);
                            }
                            string text4 = text2.Substring(num3 + 1).Trim('"');
                            string[] array2 = text4.Split('~');
                            if (array2.Length >= 34 && decimal.TryParse(array2[3], NumberStyles.Any, CultureInfo.InvariantCulture, out result))
                            {
                                if (decimal.TryParse(array2[4], NumberStyles.Any, CultureInfo.InvariantCulture, out result2) && result2 != 0m)
                                {
                                    changes.Add((result - result2) / result2 * 100m);
                                }
                                else if (decimal.TryParse(array2[33], NumberStyles.Any, CultureInfo.InvariantCulture, out result3))
                                {
                                    changes.Add(result3);
                                }
                            }
                        }
                        if (1 == 0)
                        {
                        }
                    }
                    catch
                    {
                    }
                }
            }
            if (changes.Count == 0)
            {
                return Tuple.Create<decimal?, int>(null, unique.Count);
            }
            return Tuple.Create((decimal?)changes.Average(), unique.Count);
        }
    }
    public sealed class FollowedFundsSummaryForm : Form
    {
        private readonly DataGridView _grid;

        private readonly Label _statusLabel;

        private readonly Label _avgChangeLabel;

        public decimal? CalculatedAvgChange { get; private set; }

        public FollowedFundsSummaryForm(IList<FundHolding> allHoldings, string title = null, bool autoLoad = true)
        {
            Text = title ?? "已关注基金持股汇总";
            base.StartPosition = FormStartPosition.CenterParent;
            base.Width = 1200;
            base.Height = 700;
            MinimumSize = new Size(900, 500);
            Font = new Font("Microsoft YaHei UI", 9f);
            base.KeyPreview = true;
            base.KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Space)
                {
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                    Close();
                }
            };
            _statusLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 30,
                Padding = new Padding(12, 8, 12, 0),
                Text = "正在加载股票数据..."
            };
            _avgChangeLabel = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 30,
                Padding = new Padding(12, 8, 12, 0),
                Text = "",
                Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold)
            };
            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None
            };
            _grid.DataBindingComplete += delegate
            {
                foreach (DataGridViewColumn column in _grid.Columns)
                {
                    column.SortMode = DataGridViewColumnSortMode.Automatic;
                    if (column.ValueType == typeof(decimal))
                    {
                        column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                        column.DefaultCellStyle.Format = "N2";
                    }
                }
            };
            _grid.CellFormatting += delegate(object s, DataGridViewCellFormattingEventArgs e)
            {
                if (e.RowIndex >= 0 && e.ColumnIndex >= 0)
                {
                    decimal changeVal = 0m;
                    DataGridViewColumn dataGridViewColumn = _grid.Columns[e.ColumnIndex];
                    if (dataGridViewColumn != null && dataGridViewColumn.HeaderText == "当前涨幅" && e.Value != null && decimal.TryParse(Convert.ToString(e.Value, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out changeVal))
                    {
                        e.Value = changeVal.ToString("F2");
                        e.FormattingApplied = true;
                        if (changeVal > 0m)
                        {
                            e.CellStyle.ForeColor = Color.Red;
                        }
                        else if (changeVal < 0m)
                        {
                            e.CellStyle.ForeColor = Color.Green;
                        }
                        else
                        {
                            e.CellStyle.ForeColor = Color.Black;
                        }
                    }
                }
            };
            _grid.CellDoubleClick += delegate(object s, DataGridViewCellEventArgs e)
            {
                if (e.RowIndex >= 0)
                {
                    string text = _grid.Rows[e.RowIndex].Cells["股票代码"].Value as string;
                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        string fileName = "http://basic.10jqka.com.cn/" + text + "/";
                        Process.Start(fileName);
                    }
                }
            };
            base.Controls.Add(_grid);
            base.Controls.Add(_statusLabel);
            base.Controls.Add(_avgChangeLabel);
            if (autoLoad && allHoldings != null)
            {
                LoadDataAsync(allHoldings);
            }
        }

        public async Task LoadDataAsync(IList<FundHolding> allHoldings)
        {
            decimal result;
            decimal result2;
            decimal result4;
            try
            {
                CalculatedAvgChange = null;
                List<FundHolding> unique = (from h in allHoldings
                    group h by h.StockCode into g
                    select g.OrderByDescending((FundHolding x) => x.MarketValueWan).First() into h
                    orderby h.MarketValueWan descending
                    select h).ToList();
                DataTable table = new DataTable
                {
                    Columns = 
                    {
                        {
                            "序号",
                            typeof(int)
                        },
                        {
                            "股票代码",
                            typeof(string)
                        },
                        {
                            "股票名称",
                            typeof(string)
                        },
                        {
                            "当前涨幅",
                            typeof(decimal)
                        },
                        {
                            "价格",
                            typeof(decimal)
                        },
                        {
                            "市值(万元)",
                            typeof(decimal)
                        },
                        {
                            "市盈率",
                            typeof(decimal)
                        }
                    }
                };
                int seq = 0;
                foreach (FundHolding item in unique)
                {
                    DataRowCollection rows = table.Rows;
                    object[] array = new object[7];
                    int num;
                    seq = (num = seq + 1);
                    array[0] = num;
                    array[1] = item.StockCode;
                    array[2] = item.StockName;
                    array[3] = 0m;
                    array[4] = 0m;
                    array[5] = item.MarketValueWan;
                    array[6] = 0m;
                    rows.Add(array);
                }
                _grid.DataSource = table;
                _statusLabel.Text = "共 " + unique.Count + " 只不重复股票，正在获取实时数据...";
                List<string> codeList = (from h in unique
                    select h.StockCode into c
                    where !string.IsNullOrWhiteSpace(c)
                    select c).ToList();
                int batchSize = 60;
                List<List<string>> batches = new List<List<string>>();
                for (int num2 = 0; num2 < codeList.Count; num2 += batchSize)
                {
                    batches.Add(codeList.Skip(num2).Take(batchSize).ToList());
                }
                using (WebClient client = new WebClient())
                {
                    client.Encoding = Encoding.UTF8;
                    foreach (List<string> batch in batches)
                    {
                        string query = string.Join(",", batch.Select(delegate(string c)
                        {
                            if (c.StartsWith("6"))
                            {
                                return "sh" + c;
                            }
                            return (c.StartsWith("4") || c.StartsWith("8")) ? ("bj" + c) : ("sz" + c);
                        }).ToArray());
                        string url = "http://qt.gtimg.cn/q=" + query;
                        try
                        {
                            string[] lines = (await client.DownloadStringTaskAsync(url)).Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries);
                            string[] array2 = lines;
                            foreach (string text in array2)
                            {
                                string text2 = text.Trim();
                                if (!text2.StartsWith("v_"))
                                {
                                    continue;
                                }
                                int num4 = text2.IndexOf('=');
                                if (num4 < 0)
                                {
                                    continue;
                                }
                                string text3 = text2.Substring(2, num4 - 2);
                                string code = ((text3.Length > 2) ? text3.Substring(2) : "");
                                string text4 = text2.Substring(num4 + 1).Trim('"');
                                string[] array3 = text4.Split('~');
                                if (array3.Length < 34)
                                {
                                    continue;
                                }
                                DataRow dataRow = table.Rows.Cast<DataRow>().FirstOrDefault((DataRow r) => r["股票代码"] as string == code);
                                if (dataRow != null)
                                {
                                    if (decimal.TryParse(array3[3], NumberStyles.Any, CultureInfo.InvariantCulture, out result))
                                    {
                                        dataRow["价格"] = result;
                                    }
                                    decimal result3;
                                    if (decimal.TryParse(array3[4], NumberStyles.Any, CultureInfo.InvariantCulture, out result2) && result2 != 0m)
                                    {
                                        dataRow["当前涨幅"] = (result - result2) / result2 * 100m;
                                    }
                                    else if (decimal.TryParse(array3[33], NumberStyles.Any, CultureInfo.InvariantCulture, out result3))
                                    {
                                        dataRow["当前涨幅"] = result3;
                                    }
                                    if (decimal.TryParse(array3[38], NumberStyles.Any, CultureInfo.InvariantCulture, out result4))
                                    {
                                        dataRow["市盈率"] = result4;
                                    }
                                }
                            }
                            if (1 == 0)
                            {
                            }
                        }
                        catch
                        {
                        }
                    }
                }
                List<DataRow> validRows = (from DataRow r in table.Rows
                    where r["当前涨幅"] != DBNull.Value && r["当前涨幅"] != null
                    select r).ToList();
                if (validRows.Count > 0)
                {
                    decimal num5 = validRows.Average((DataRow r) => Convert.ToDecimal(r["当前涨幅"]));
                    CalculatedAvgChange = num5;
                    Color foreColor = ((num5 > 0m) ? Color.Red : ((num5 < 0m) ? Color.Green : Color.Black));
                    _avgChangeLabel.ForeColor = foreColor;
                    _avgChangeLabel.Text = string.Format("平均涨幅：{0:F2}%（共 {1} 只股票）", num5, validRows.Count);
                }
                else
                {
                    _avgChangeLabel.Text = "平均涨幅：--";
                }
                _statusLabel.Text = Text + "，共 " + unique.Count + " 只不重复股票";
            }
            catch (Exception ex)
            {
                _statusLabel.Text = "加载失败：" + ex.Message;
            }
        }
    }
    public sealed class SectorAnalysisItem
    {
        public string SectorName { get; set; }

        public decimal MarketValueWan { get; set; }

        public int StockCount { get; set; }

        public int FundCount { get; set; }

        public List<SectorStockDetail> Stocks { get; set; }

        public List<SectorFundDetail> Funds { get; set; }
    }
    public sealed class SectorStockDetail
    {
        public string StockCode { get; set; }

        public string StockName { get; set; }

        public decimal MarketValueWan { get; set; }

        public int FundCount { get; set; }
    }
    public sealed class SectorFundDetail
    {
        public string FundCode { get; set; }

        public string FundName { get; set; }

        public string FundType { get; set; }

        public decimal MarketValueWan { get; set; }

        public int StockCount { get; set; }
    }
    public sealed class SectorAnalysisForm : Form
    {
        private readonly IList<SectorAnalysisItem> _sectors;

        private readonly Label _totalLabel;

        private readonly DataGridView _grid;

        public SectorAnalysisForm(IList<SectorAnalysisItem> sectors)
        {
            _sectors = sectors ?? new List<SectorAnalysisItem>();
            Text = "机构持仓板块分析";
            base.StartPosition = FormStartPosition.CenterParent;
            base.Width = 980;
            base.Height = 650;
            MinimumSize = new Size(820, 520);
            Font = new Font("Microsoft YaHei UI", 9f);
            base.KeyPreview = true;
            base.KeyDown += SectorAnalysisForm_KeyDown;
            _totalLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 70,
                Padding = new Padding(14, 10, 14, 8),
                ForeColor = Color.Red,
                Font = new Font("Microsoft YaHei UI", 22f, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft
            };
            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                DataSource = BuildSectorTable(_sectors)
            };
            _grid.DataBindingComplete += Grid_DataBindingComplete;
            _grid.CellClick += Grid_CellClick;
            base.Controls.Add(_grid);
            base.Controls.Add(_totalLabel);
            decimal num = _sectors.Sum((SectorAnalysisItem x) => x.MarketValueWan) / 10000m;
            _totalLabel.Text = "机构持仓板块总金额：" + num.ToString("N2", CultureInfo.CurrentCulture) + "亿元";
        }

        private void SectorAnalysisForm_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Space)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                Close();
            }
        }

        private static DataTable BuildSectorTable(IList<SectorAnalysisItem> sectors)
        {
            DataTable dataTable = new DataTable();
            dataTable.Columns.Add("板块名称", typeof(string));
            dataTable.Columns.Add("持仓金额(亿元)", typeof(decimal));
            dataTable.Columns.Add("股票数量", typeof(int));
            dataTable.Columns.Add("持仓基金数量", typeof(int));
            foreach (SectorAnalysisItem sector in sectors)
            {
                dataTable.Rows.Add(sector.SectorName, Math.Round(sector.MarketValueWan / 10000m, 4), sector.StockCount, sector.FundCount);
            }
            return dataTable;
        }

        private void Grid_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            foreach (DataGridViewColumn column in _grid.Columns)
            {
                column.SortMode = DataGridViewColumnSortMode.Automatic;
                if (column.ValueType == typeof(decimal))
                {
                    column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                    column.DefaultCellStyle.Format = "N4";
                }
                if (column.HeaderText == "股票数量" || column.HeaderText == "持仓基金数量")
                {
                    column.DefaultCellStyle.ForeColor = Color.Blue;
                    column.DefaultCellStyle.Font = new Font(_grid.Font, FontStyle.Underline);
                }
                if (column.HeaderText == "模拟持仓金额")
                {
                    column.DefaultCellStyle.Format = "N2";
                    column.DefaultCellStyle.BackColor = Color.FromArgb(255, 255, 220);
                }
            }
        }

        private void Grid_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0)
            {
                return;
            }
            string headerText = _grid.Columns[e.ColumnIndex].HeaderText;
            if (headerText != "股票数量" && headerText != "持仓基金数量")
            {
                return;
            }
            string sectorName = Convert.ToString(_grid.Rows[e.RowIndex].Cells["板块名称"].Value);
            SectorAnalysisItem sectorAnalysisItem = _sectors.FirstOrDefault((SectorAnalysisItem x) => x.SectorName == sectorName);
            if (sectorAnalysisItem == null)
            {
                return;
            }
            if (headerText == "股票数量")
            {
                using (SimpleTableForm simpleTableForm = new SimpleTableForm("股票构成 - " + sectorName, BuildSectorStockTable(sectorAnalysisItem.Stocks)))
                {
                    simpleTableForm.ShowDialog(this);
                    return;
                }
            }
            using (SimpleTableForm simpleTableForm = new SimpleTableForm("持仓基金构成 - " + sectorName, BuildSectorFundTable(sectorAnalysisItem.Funds)))
            {
                simpleTableForm.ShowDialog(this);
            }
        }

        private static DataTable BuildSectorStockTable(IList<SectorStockDetail> stocks)
        {
            DataTable dataTable = new DataTable();
            dataTable.Columns.Add("股票代码", typeof(string));
            dataTable.Columns.Add("股票名称", typeof(string));
            dataTable.Columns.Add("持仓金额(亿元)", typeof(decimal));
            dataTable.Columns.Add("持仓基金数量", typeof(int));
            foreach (SectorStockDetail stock in stocks)
            {
                dataTable.Rows.Add(stock.StockCode, stock.StockName, Math.Round(stock.MarketValueWan / 10000m, 4), stock.FundCount);
            }
            return dataTable;
        }

        private static DataTable BuildSectorFundTable(IList<SectorFundDetail> funds)
        {
            DataTable dataTable = new DataTable();
            dataTable.Columns.Add("基金代码", typeof(string));
            dataTable.Columns.Add("基金名称", typeof(string));
            dataTable.Columns.Add("基金类型", typeof(string));
            dataTable.Columns.Add("持仓金额(亿元)", typeof(decimal));
            dataTable.Columns.Add("持仓股票数量", typeof(int));
            foreach (SectorFundDetail fund in funds)
            {
                dataTable.Rows.Add(fund.FundCode, fund.FundName, fund.FundType, Math.Round(fund.MarketValueWan / 10000m, 4), fund.StockCount);
            }
            return dataTable;
        }
    }
    public sealed class SimpleTableForm : Form
    {
        private readonly DataGridView _grid;

        public SimpleTableForm(string title, DataTable table)
        {
            Text = title;
            base.StartPosition = FormStartPosition.CenterParent;
            base.Width = 820;
            base.Height = 560;
            MinimumSize = new Size(680, 420);
            Font = new Font("Microsoft YaHei UI", 9f);
            base.KeyPreview = true;
            base.KeyDown += SimpleTableForm_KeyDown;
            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                DataSource = table
            };
            _grid.DataBindingComplete += Grid_DataBindingComplete;
            base.Controls.Add(_grid);
        }

        private void SimpleTableForm_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Space)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                Close();
            }
        }

        private void Grid_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            foreach (DataGridViewColumn column in _grid.Columns)
            {
                column.SortMode = DataGridViewColumnSortMode.Automatic;
                if (column.ValueType == typeof(decimal))
                {
                    column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                    column.DefaultCellStyle.Format = "N4";
                }
            }
        }
    }
    public sealed class InstitutionHoldingForm : Form
    {
        private readonly Label _totalLabel;
        private readonly Label _marketCapLabel;

        private readonly DataGridView _grid;

        public InstitutionHoldingForm(string stockCode, IList<StockInstitutionHolding> holdings)
        {
            Text = "机构持仓 - " + stockCode;
            base.StartPosition = FormStartPosition.CenterParent;
            base.Width = 980;
            base.Height = 650;
            MinimumSize = new Size(820, 520);
            Font = new Font("Microsoft YaHei UI", 9f);
            base.KeyPreview = true;
            base.KeyDown += InstitutionHoldingForm_KeyDown;
            _totalLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 76,
                Padding = new Padding(14, 10, 14, 8),
                ForeColor = Color.Red,
                Font = new Font("Microsoft YaHei UI", 24f, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft
            };
            _marketCapLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 28,
                Padding = new Padding(14, 4, 14, 4),
                ForeColor = Color.DarkBlue,
                Font = new Font("Microsoft YaHei UI", 10f),
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "正在获取流通市值..."
            };
            var gridPanel = new Panel { Dock = DockStyle.Fill };
            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                DataSource = BuildInstitutionHoldingTable(holdings)
            };
            _grid.DataBindingComplete += Grid_DataBindingComplete;
            gridPanel.Controls.Add(_grid);
            base.Controls.Add(gridPanel);
            base.Controls.Add(_marketCapLabel);
            base.Controls.Add(_totalLabel);
            decimal totalWan = (holdings != null ? holdings.Sum((StockInstitutionHolding x) => x.MarketValueWan) : 0m);
            decimal totalYi = totalWan / 10000m;
            string text = ((holdings != null && holdings.Count > 0) ? holdings[0].StockName : "");
            _totalLabel.Text = string.Format("股票 {0}{1} 总持仓 {2}亿元", stockCode, string.IsNullOrWhiteSpace(text) ? "" : ("（" + text + "）"), totalYi.ToString("N2", CultureInfo.CurrentCulture));

            LoadCirculatingMarketCapAsync(stockCode, totalWan);
        }

        private async void LoadCirculatingMarketCapAsync(string stockCode, decimal totalHoldingsWan)
        {
            try
            {
                var prefix = stockCode.StartsWith("6") ? "sh" : (stockCode.StartsWith("4") || stockCode.StartsWith("8") ? "bj" : "sz");
                var url = "http://qt.gtimg.cn/q=" + prefix + stockCode;
                using (var client = new WebClient { Encoding = Encoding.GetEncoding("gbk") })
                {
                    var resp = await client.DownloadStringTaskAsync(url);
                    var parts = resp.Split(new[] { '~' });
                    if (parts.Length > 45)
                    {
                        decimal circulatingYi = 0;
                        if (decimal.TryParse(parts[45], NumberStyles.Any, CultureInfo.InvariantCulture, out circulatingYi) && circulatingYi > 0)
                        {
                            var holdingsYi = totalHoldingsWan / 10000m;
                            var pct = holdingsYi / circulatingYi * 100m;
                            if (IsHandleCreated)
                            {
                                Invoke(new Action(() =>
                                {
                                    _marketCapLabel.Text = string.Format("总流通市值 {0}亿元，机构持仓占比 {1:F2}%",
                                        circulatingYi.ToString("N2", CultureInfo.CurrentCulture), pct);
                                }));
                            }
                            return;
                        }
                    }
                    if (IsHandleCreated)
                    {
                        Invoke(new Action(() =>
                        {
                            _marketCapLabel.Text = "流通市值数据暂不可用";
                        }));
                    }
                }
            }
            catch
            {
                if (IsHandleCreated)
                {
                    Invoke(new Action(() =>
                    {
                        _marketCapLabel.Text = "获取流通市值失败";
                    }));
                }
            }
        }

        private void InstitutionHoldingForm_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Space)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                Close();
            }
        }

        private static DataTable BuildInstitutionHoldingTable(IList<StockInstitutionHolding> holdings)
        {
            DataTable dataTable = new DataTable();
            dataTable.Columns.Add("基金代码", typeof(string));
            dataTable.Columns.Add("基金名称", typeof(string));
            dataTable.Columns.Add("基金类型", typeof(string));
            dataTable.Columns.Add("股票代码", typeof(string));
            dataTable.Columns.Add("股票名称", typeof(string));
            dataTable.Columns.Add("占净值比例", typeof(string));
            dataTable.Columns.Add("持仓市值(万元)", typeof(decimal));
            dataTable.Columns.Add("持仓金额(亿元)", typeof(decimal));
            dataTable.Columns.Add("截止日期", typeof(string));
            dataTable.Columns.Add("更新时间", typeof(string));
            if (holdings != null)
            {
                foreach (StockInstitutionHolding holding in holdings)
                {
                    dataTable.Rows.Add(holding.FundCode, holding.FundName, holding.FundType, holding.StockCode, holding.StockName, holding.NetValueRatio, holding.MarketValueWan, Math.Round(holding.MarketValueWan / 10000m, 4), holding.ReportDate, holding.QueryTime);
                }
            }
            return dataTable;
        }

        private void Grid_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            foreach (DataGridViewColumn column in _grid.Columns)
            {
                column.SortMode = DataGridViewColumnSortMode.Automatic;
                if (column.ValueType == typeof(decimal))
                {
                    column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                    column.DefaultCellStyle.Format = (column.HeaderText.Contains("亿元") ? "N4" : "N2");
                }
            }
            if (_grid.Columns.Contains("基金名称"))
            {
                _grid.Columns["基金名称"].FillWeight = 180f;
            }
            if (_grid.Columns.Contains("基金代码"))
            {
                _grid.Columns["基金代码"].FillWeight = 85f;
            }
            if (_grid.Columns.Contains("股票名称"))
            {
                _grid.Columns["股票名称"].FillWeight = 110f;
            }
        }
    }
    public sealed class HoldingDetailForm : Form
    {
        private readonly DataGridView _grid;

        private readonly Label _summaryLabel;

        private readonly Label _techRatioLabel;

        private readonly Label _avgChangeLabel;

        private readonly Chart _chart;

        public HoldingDetailForm(string fundCode, string fundName, IList<FundHolding> holdings)
        {
            HoldingDetailForm holdingDetailForm = this;
            Text = "持仓明细 - " + fundCode + " " + fundName;
            base.StartPosition = FormStartPosition.CenterParent;
            base.Width = 980;
            base.Height = 720;
            MinimumSize = new Size(820, 560);
            Font = new Font("Microsoft YaHei UI", 9f);
            base.KeyPreview = true;
            base.KeyDown += HoldingDetailForm_KeyDown;
            _summaryLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 34,
                Padding = new Padding(12, 12, 12, 0),
                AutoSize = false
            };
            _techRatioLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 58,
                Padding = new Padding(12, 4, 12, 6),
                AutoSize = false,
                ForeColor = Color.Red,
                Font = new Font("Microsoft YaHei UI", 22f, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft
            };
            _avgChangeLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 30,
                Padding = new Padding(12, 4, 12, 4),
                AutoSize = false,
                ForeColor = Color.Red,
                Font = new Font("Microsoft YaHei UI", 12f, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "平均涨幅：计算中..."
            };
            _chart = BuildBoardChart(holdings);
            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                DataSource = BuildHoldingTable(holdings)
            };
            _grid.DataBindingComplete += Grid_DataBindingComplete;
            DataGridView grid = _grid;
            DataGridViewCellFormattingEventHandler value = delegate(object s, DataGridViewCellFormattingEventArgs ce)
            {
                if (ce.RowIndex >= 0 && ce.ColumnIndex >= 0)
                {
                    decimal val = 0m;
                    DataGridViewColumn dataGridViewColumn = _grid.Columns[ce.ColumnIndex];
                    if (dataGridViewColumn != null && dataGridViewColumn.HeaderText == "当日涨幅" && ce.Value != null && decimal.TryParse(Convert.ToString(ce.Value, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out val))
                    {
                        ce.Value = val.ToString("F2") + "%";
                        ce.FormattingApplied = true;
                        if (val > 0m)
                        {
                            ce.CellStyle.ForeColor = Color.Red;
                        }
                        else if (val < 0m)
                        {
                            ce.CellStyle.ForeColor = Color.Green;
                        }
                        else
                        {
                            ce.CellStyle.ForeColor = Color.Black;
                        }
                    }
                }
            };
            grid.CellFormatting += value;
            _grid.CellDoubleClick += delegate(object s, DataGridViewCellEventArgs e)
            {
                if (e.RowIndex >= 0)
                {
                    string text2 = _grid.Rows[e.RowIndex].Cells["股票代码"].Value as string;
                    if (!string.IsNullOrWhiteSpace(text2))
                    {
                        string fileName = "http://basic.10jqka.com.cn/" + text2 + "/";
                        Process.Start(fileName);
                    }
                }
            };
            base.Resize += HoldingDetailForm_Resize;
            base.Controls.Add(_grid);
            base.Controls.Add(_chart);
            base.Controls.Add(_avgChangeLabel);
            base.Controls.Add(_techRatioLabel);
            base.Controls.Add(_summaryLabel);
            string text = ((holdings.Count > 0) ? holdings[0].ReportDate : "");
            decimal num = CalculateTechGrowthRatio(holdings);
            _summaryLabel.Text = string.Format("{0} {1} 持仓股票明细，共 {2} 条。{3}", fundCode, fundName, holdings.Count, string.IsNullOrWhiteSpace(text) ? "" : ("截止至：" + text));
            _techRatioLabel.Text = "含科比率：" + num.ToString("N2", CultureInfo.CurrentCulture) + "%（科创板 + 创业板）";
            base.Shown += async delegate
            {
                if (holdings.Count == 0)
                {
                    return;
                }
                try
                {
                    List<DataRow> rows = ((DataTable)holdingDetailForm._grid.DataSource).Rows.Cast<DataRow>().ToList();
                    List<string> codeList = (from r in rows
                        select r["股票代码"] as string into c
                        where !string.IsNullOrWhiteSpace(c)
                        select c).ToList();
                    if (codeList.Count != 0)
                    {
                        int batchSize = 60;
                        List<List<string>> batches = new List<List<string>>();
                        for (int num2 = 0; num2 < codeList.Count; num2 += batchSize)
                        {
                            batches.Add(codeList.Skip(num2).Take(batchSize).ToList());
                        }
                        using (WebClient client = new WebClient())
                        {
                            client.Encoding = Encoding.UTF8;
                            foreach (List<string> batch in batches)
                            {
                                string query = string.Join(",", batch.Select(delegate(string c)
                                {
                                    if (c.StartsWith("6"))
                                    {
                                        return "sh" + c;
                                    }
                                    return (c.StartsWith("4") || c.StartsWith("8")) ? ("bj" + c) : ("sz" + c);
                                }).ToArray());
                                string url = "http://qt.gtimg.cn/q=" + query;
                                try
                                {
                                    string[] lines = (await client.DownloadStringTaskAsync(url)).Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries);
                                    string[] array = lines;
                                    foreach (string text2 in array)
                                    {
                                        string text3 = text2.Trim();
                                        if (text3.StartsWith("v_"))
                                        {
                                            int num4 = text3.IndexOf('=');
                                            if (num4 >= 0)
                                            {
                                                string text4 = text3.Substring(2, num4 - 2);
                                                string code = ((text4.Length > 2) ? text4.Substring(2) : "");
                                                string text5 = text3.Substring(num4 + 1).Trim('"');
                                                string[] array2 = text5.Split('~');
                                                if (array2.Length >= 34)
                                                {
                                                    DataRow dataRow = rows.FirstOrDefault((DataRow r) => r["股票代码"] as string == code);
                                                    if (dataRow != null)
                                                    {
                                                        decimal p = 0m;
                                                        decimal prev = 0m;
                                                        if (decimal.TryParse(array2[3], NumberStyles.Any, CultureInfo.InvariantCulture, out p))
                                                        {
                                                            dataRow["当日价格"] = p;
                                                        }
                                                        if (decimal.TryParse(array2[4], NumberStyles.Any, CultureInfo.InvariantCulture, out prev) && prev != 0m)
                                                        {
                                                            dataRow["当日涨幅"] = (p - prev) / prev * 100m;
                                                        }
                                                        else
                                                        {
                                                            decimal chg = 0m;
                                                            if (decimal.TryParse(array2[33], NumberStyles.Any, CultureInfo.InvariantCulture, out chg))
                                                            {
                                                                dataRow["当日涨幅"] = chg;
                                                            }
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    }
                                    if (1 == 0)
                                    {
                                    }
                                }
                                catch
                                {
                                }
                            }
                        }
                        holdingDetailForm._grid.Refresh();
                        List<DataRow> validRows = rows.Where((DataRow r) => r["当日涨幅"] != DBNull.Value && r["当日涨幅"] != null).ToList();
                        if (validRows.Count > 0)
                        {
                            decimal num5 = validRows.Average((DataRow r) => Convert.ToDecimal(r["当日涨幅"]));
                            holdingDetailForm._avgChangeLabel.Text = "平均涨幅：" + num5.ToString("F2") + "%";
                        }
                        else
                        {
                            holdingDetailForm._avgChangeLabel.Text = "平均涨幅：--";
                        }
                    }
                }
                catch
                {
                }
            };
        }

        private void HoldingDetailForm_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Space)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                Close();
            }
        }

        private static DataTable BuildHoldingTable(IList<FundHolding> holdings)
        {
            DataTable dataTable = new DataTable();
            dataTable.Columns.Add("序号", typeof(int));
            dataTable.Columns.Add("股票代码", typeof(string));
            dataTable.Columns.Add("股票名称", typeof(string));
            dataTable.Columns.Add("当日涨幅", typeof(decimal));
            dataTable.Columns.Add("当日价格", typeof(decimal));
            dataTable.Columns.Add("占净值比例", typeof(string));
            dataTable.Columns.Add("持股数(万股)", typeof(string));
            dataTable.Columns.Add("持仓市值(万元)", typeof(decimal));
            dataTable.Columns.Add("持仓金额(元)", typeof(decimal));
            dataTable.Columns.Add("截止日期", typeof(string));
            foreach (FundHolding holding in holdings)
            {
                dataTable.Rows.Add(holding.Rank, holding.StockCode, holding.StockName, holding.DailyChangePercent, holding.LatestPrice, holding.NetValueRatio, holding.SharesText, holding.MarketValueWan, holding.MarketValueYuan, holding.ReportDate);
            }
            return dataTable;
        }

        private static Chart BuildBoardChart(IList<FundHolding> holdings)
        {
            decimal num = 0m;
            decimal num2 = 0m;
            decimal num3 = 0m;
            foreach (FundHolding holding in holdings)
            {
                if (IsStarMarket(holding.StockCode))
                {
                    num += holding.MarketValueWan;
                }
                else if (IsGrowthEnterpriseMarket(holding.StockCode))
                {
                    num2 += holding.MarketValueWan;
                }
                else
                {
                    num3 += holding.MarketValueWan;
                }
            }
            decimal num4 = num + num2 + num3;
            decimal value = ((num4 == 0m) ? 0m : Math.Round(num / num4 * 100m, 2));
            decimal value2 = ((num4 == 0m) ? 0m : Math.Round(num2 / num4 * 100m, 2));
            decimal value3 = ((num4 == 0m) ? 0m : Math.Round(num3 / num4 * 100m, 2));
            Chart chart = new Chart();
            chart.Dock = DockStyle.Top;
            chart.Height = 250;
            chart.BackColor = Color.White;
            chart.Padding = new Padding(0);
            Chart chart2 = chart;
            ChartArea chartArea = new ChartArea("持仓占比");
            chartArea.Position.Auto = false;
            chartArea.Position.X = 2f;
            chartArea.Position.Y = 14f;
            chartArea.Position.Width = 96f;
            chartArea.Position.Height = 82f;
            chartArea.InnerPlotPosition.Auto = false;
            chartArea.InnerPlotPosition.X = 8f;
            chartArea.InnerPlotPosition.Y = 6f;
            chartArea.InnerPlotPosition.Width = 88f;
            chartArea.InnerPlotPosition.Height = 82f;
            chartArea.AxisX.MajorGrid.Enabled = false;
            chartArea.AxisX.Interval = 1.0;
            chartArea.AxisY.Title = "持仓占比";
            chartArea.AxisY.LabelStyle.Format = "{0}%";
            chartArea.AxisY.Minimum = 0.0;
            chartArea.AxisY.Maximum = 100.0;
            chartArea.AxisY.MajorGrid.LineColor = Color.Gainsboro;
            chart2.ChartAreas.Add(chartArea);
            Series series = new Series("持仓占比");
            series.ChartType = SeriesChartType.Column;
            series.ChartArea = "持仓占比";
            series.IsValueShownAsLabel = true;
            series.LabelFormat = "0.00'%'";
            series.Font = new Font("Microsoft YaHei UI", 9f);
            series.Color = Color.SteelBlue;
            Series series2 = series;
            AddChartPoint(series2, "科创板", value, Color.FromArgb(75, 128, 210));
            AddChartPoint(series2, "创业板", value2, Color.FromArgb(72, 170, 125));
            AddChartPoint(series2, "其它类型", value3, Color.FromArgb(230, 150, 70));
            chart2.Series.Add(series2);
            Title title = new Title("持仓板块占比（按持仓市值汇总）");
            title.Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(40, 40, 40);
            Title item = title;
            chart2.Titles.Add(item);
            return chart2;
        }

        private static void AddChartPoint(Series series, string label, decimal value, Color color)
        {
            int index = series.Points.AddXY(label, (double)value);
            series.Points[index].Color = color;
            series.Points[index].Label = value.ToString("N2", CultureInfo.CurrentCulture) + "%";
        }

        private static decimal CalculateTechGrowthRatio(IList<FundHolding> holdings)
        {
            decimal num = 0m;
            decimal num2 = 0m;
            foreach (FundHolding holding in holdings)
            {
                num2 += holding.MarketValueWan;
                if (IsStarMarket(holding.StockCode) || IsGrowthEnterpriseMarket(holding.StockCode))
                {
                    num += holding.MarketValueWan;
                }
            }
            return (num2 == 0m) ? 0m : Math.Round(num / num2 * 100m, 2);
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

        private void Grid_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            foreach (DataGridViewColumn column in _grid.Columns)
            {
                column.SortMode = DataGridViewColumnSortMode.Automatic;
                if (column.ValueType == typeof(decimal))
                {
                    column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                    column.DefaultCellStyle.Format = "N2";
                }
            }
            if (_grid.Columns.Contains("股票名称"))
            {
                _grid.Columns["股票名称"].FillWeight = 140f;
            }
            if (_grid.Columns.Contains("序号"))
            {
                _grid.Columns["序号"].FillWeight = 55f;
            }
            if (_grid.Columns.Contains("股票代码"))
            {
                _grid.Columns["股票代码"].FillWeight = 90f;
            }
            if (_grid.Columns.Contains("当日涨幅"))
            {
                _grid.Columns["当日涨幅"].FillWeight = 85f;
            }
            if (_grid.Columns.Contains("当日价格"))
            {
                _grid.Columns["当日价格"].FillWeight = 85f;
            }
            if (_grid.Columns.Contains("占净值比例"))
            {
                _grid.Columns["占净值比例"].FillWeight = 90f;
            }
            if (_grid.Columns.Contains("持股数(万股)"))
            {
                _grid.Columns["持股数(万股)"].FillWeight = 100f;
            }
            if (_grid.Columns.Contains("持仓市值(万元)"))
            {
                _grid.Columns["持仓市值(万元)"].FillWeight = 115f;
            }
            if (_grid.Columns.Contains("持仓金额(元)"))
            {
                _grid.Columns["持仓金额(元)"].FillWeight = 125f;
            }
            if (_grid.Columns.Contains("截止日期"))
            {
                _grid.Columns["截止日期"].FillWeight = 95f;
            }
        }

        private void HoldingDetailForm_Resize(object sender, EventArgs e)
        {
            _chart.Width = base.ClientSize.Width;
            _grid.Width = base.ClientSize.Width;
            _chart.Invalidate();
        }
    }
    public sealed class HoldingEntryForm : Form
    {
        private TextBox _codeTextBox;

        private Label _fundNameLabel;

        private Label _fundTypeLabel;

        private TextBox _amountTextBox;

        private Button _saveButton;

        private Button _cancelButton;

        private FundDataService _service;

        private Label _statusLabel;

        private string _cachedFundType;

        public SimulatedHolding SavedHolding;

        public bool Deleted;

        public HoldingEntryForm(SimulatedHolding existing, FundDataService service)
        {
            _service = service;
            Deleted = false;
            Text = ((existing == null) ? "添加模拟持仓" : "修改模拟持仓");
            base.StartPosition = FormStartPosition.CenterParent;
            base.Width = 400;
            base.Height = 250;
            Font = new Font("Microsoft YaHei UI", 9f);
            base.FormBorderStyle = FormBorderStyle.FixedDialog;
            base.MaximizeBox = false;
            base.MinimizeBox = false;
            Label value = new Label
            {
                Text = "基金代码：",
                Left = 20,
                Top = 20,
                AutoSize = true
            };
            _codeTextBox = new TextBox
            {
                Left = 110,
                Top = 17,
                Width = 200,
                MaxLength = 6,
                Text = ((existing != null) ? existing.FundCode : "")
            };
            Label value2 = new Label
            {
                Text = "基金名称：",
                Left = 20,
                Top = 55,
                AutoSize = true
            };
            _fundNameLabel = new Label
            {
                Left = 110,
                Top = 55,
                Width = 260,
                Text = ""
            };
            Label value3 = new Label
            {
                Text = "基金类型：",
                Left = 20,
                Top = 80,
                AutoSize = true
            };
            _fundTypeLabel = new Label
            {
                Left = 110,
                Top = 80,
                Width = 260,
                Text = ""
            };
            Label value4 = new Label
            {
                Text = "持仓金额：",
                Left = 20,
                Top = 110,
                AutoSize = true
            };
            _amountTextBox = new TextBox
            {
                Left = 110,
                Top = 107,
                Width = 200,
                Text = ((existing != null) ? existing.HoldingAmount.ToString("N2") : "")
            };
            _statusLabel = new Label
            {
                Left = 20,
                Top = 140,
                Width = 350,
                ForeColor = Color.Gray,
                AutoSize = true,
                Text = ""
            };
            Panel panel = new Panel
            {
                Top = 155,
                Left = 20,
                Width = 350,
                Height = 40
            };
            _saveButton = new Button
            {
                Text = "保存",
                Left = 90,
                Top = 8,
                Width = 80,
                DialogResult = DialogResult.OK
            };
            _saveButton.Click += SaveButton_Click;
            _cancelButton = new Button
            {
                Text = ((existing == null) ? "取消" : "删除此持仓"),
                Left = 180,
                Top = 8,
                Width = 80
            };
            _cancelButton.Click += CancelButton_Click;
            if (existing == null)
            {
                _cancelButton.Text = "取消";
                _cancelButton.DialogResult = DialogResult.Cancel;
            }
            panel.Controls.Add(_saveButton);
            panel.Controls.Add(_cancelButton);
            base.Controls.Add(value);
            base.Controls.Add(_codeTextBox);
            base.Controls.Add(value2);
            base.Controls.Add(_fundNameLabel);
            base.Controls.Add(value3);
            base.Controls.Add(_fundTypeLabel);
            base.Controls.Add(value4);
            base.Controls.Add(_amountTextBox);
            base.Controls.Add(_statusLabel);
            base.Controls.Add(panel);
            _codeTextBox.TextChanged += CodeTextBox_TextChanged;
            if (existing != null)
            {
                _codeTextBox.Enabled = false;
                _fundNameLabel.Text = existing.FundName;
                _fundTypeLabel.Text = existing.FundType;
                _cachedFundType = existing.FundType;
            }
        }

        private void CodeTextBox_TextChanged(object sender, EventArgs e)
        {
            string text = _codeTextBox.Text.Trim();
            if (text.Length == 6)
            {
                _fundNameLabel.Text = "正在查询...";
                _fundTypeLabel.Text = "";
                _statusLabel.Text = "";
                LoadFundName(text);
            }
            else
            {
                _fundNameLabel.Text = "";
                _fundTypeLabel.Text = "";
                _statusLabel.Text = "";
            }
        }

        private void LoadFundName(string code)
        {
            Task.Run(async delegate
            {
                try
                {
                    FundDatabase db = _service.Database;
                    string name = db.GetFundNameByCode(code);
                    string type = null;
                    if (string.IsNullOrEmpty(name))
                    {
                        string url = "http://fund.eastmoney.com/js/fundcode_search.js";
                        HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Get, url);
                        request.Headers.TryAddWithoutValidation("User-Agent", "Mozilla/5.0");
                        HttpResponseMessage resp = await _service.HttpClient.SendAsync(request);
                        resp.EnsureSuccessStatusCode();
                        string content = await resp.Content.ReadAsStringAsync();
                        string pattern = "\\[\"" + code + "\",\"([^\"]*)\",\"([^\"]*)\"";
                        Match match = Regex.Match(content, pattern);
                        if (match.Success)
                        {
                            name = match.Groups[1].Value;
                            type = match.Groups[2].Value;
                        }
                    }
                    Invoke((Action)delegate
                    {
                        if (!string.IsNullOrEmpty(name))
                        {
                            _fundNameLabel.Text = name;
                            _fundTypeLabel.Text = type ?? "";
                            _cachedFundType = type ?? "";
                            _statusLabel.Text = "";
                        }
                        else
                        {
                            _fundNameLabel.Text = "";
                            _fundTypeLabel.Text = "";
                            _cachedFundType = "";
                            _statusLabel.Text = "未找到该基金";
                            _statusLabel.ForeColor = Color.Red;
                        }
                    });
                }
                catch
                {
                    Invoke((Action)delegate
                    {
                        _fundNameLabel.Text = "";
                        _fundTypeLabel.Text = "";
                        _cachedFundType = "";
                        _statusLabel.Text = "查询失败";
                        _statusLabel.ForeColor = Color.Red;
                    });
                }
            });
        }

        private void SaveButton_Click(object sender, EventArgs e)
        {
            decimal result;
            string text = _codeTextBox.Text.Trim();
            if (text.Length != 6)
            {
                MessageBox.Show("请输入6位基金代码。", "提示");
                return;
            }
            if (!decimal.TryParse(_amountTextBox.Text.Trim(), out result) || result <= 0m)
            {
                MessageBox.Show("请输入有效的持仓金额。", "提示");
                return;
            }
            SavedHolding = new SimulatedHolding
            {
                FundCode = text,
                FundName = _fundNameLabel.Text,
                FundType = _fundTypeLabel.Text,
                HoldingAmount = result,
                AddedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
            };
            base.DialogResult = DialogResult.OK;
            Close();
        }

        private void CancelButton_Click(object sender, EventArgs e)
        {
            if (_cancelButton.Text == "删除此持仓")
            {
                if (MessageBox.Show("确定删除该持仓？", "确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    Deleted = true;
                    base.DialogResult = DialogResult.OK;
                    Close();
                }
            }
            else
            {
                base.DialogResult = DialogResult.Cancel;
                Close();
            }
        }
    }

}
