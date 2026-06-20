using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using XLS = Microsoft.Office.Interop.Excel;


namespace DiscountGemelModel
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }


        private void BtnFMRmodel_Click(object sender, RoutedEventArgs e)
        {

            //            DateTime ReportDate = new DateTime(2019, 10, 2);
            string Query = "exec dbDiscountModel.dbo.UpdateFMR";
            Methods.ExecNonQuery(Query);
            Query = "select top (1) ModelDate  from dbDiscountModel.dbo.FundModelListFMR order by ModelDate desc";
            DateTime ReportDate = Methods.GetDate(Query);
            DateTime curDate = ReportDate.AddMonths(-3);
            //           string Query = @"SELECT  max(Report_date) FROM dbCommon.dbo.IndexDataHistory as r
            //WHERE r.index_id = 137  and year(r.Report_date)= " + curDate.Year + " and month(r.Report_date)= " + curDate.Month;
            for (int i = 0; i < 12; i++)
            {
                Query = @"UPDATE    dbDiscountModel.dbo.FundModelListFMR
SET              Creations_" + i + @" = FD.Monetary
FROM         dbDiscountModel.dbo.FundModelListFMR INNER JOIN
                      dbHolding.dbo.RwMutualMonthFundDataMagna AS FD ON dbDiscountModel.dbo.FundModelListFMR.FundID = FD.Fund_id
WHERE     (YEAR(FD.Report_date) = " + curDate.Year + ") AND (MONTH(FD.Report_date) = " + curDate.Month + ") AND (FD.Asset_Code = 314); ";
                Query += @"UPDATE    dbDiscountModel.dbo.FundModelListFMR
SET              Redemptions_" + i + @" = FD.Monetary
FROM         dbDiscountModel.dbo.FundModelListFMR INNER JOIN
                      dbHolding.dbo.RwMutualMonthFundDataMagna AS FD ON dbDiscountModel.dbo.FundModelListFMR.FundID = FD.Fund_id
WHERE     (YEAR(FD.Report_date) = " + curDate.Year + ") AND (MONTH(FD.Report_date) = " + curDate.Month + ") AND (FD.Asset_Code = 316); ";
                Methods.ExecNonQuery(Query);
                curDate = curDate.AddMonths(-1);
            }
            DateTime startDate = DateTime.MinValue;
            DateTime endDate = new DateTime(ReportDate.Year, ReportDate.Month, 1);
            for (int i = 0; i < 36; i++)
            {
                startDate = endDate.AddMonths(-1);
                Query = @"UPDATE    dbDiscountModel.dbo.FundModelListFMR
                set FundYield_" + i + @" = dbMutualFund.dbo.GetFundReturn(FundID,'" + startDate.AddDays(-1).ToString("yyyy-MM-dd") +
                "', '" + endDate.AddDays(-1).ToString("yyyy-MM-dd") + "')";
                Methods.ExecNonQuery(Query);
                endDate = startDate;
            }
            for (int i = 0; i < 36; i++)
            {
                Query = @"UPDATE    dbDiscountModel.dbo.FundModelListFMR
SET              FundYieldGroup_" + i + @" = g.sumGroup
FROM         dbDiscountModel.dbo.FundModelListFMR INNER JOIN
                          (SELECT     GroupID, AVG(FundYield_" + i + @") AS sumGroup
                            FROM          dbDiscountModel.dbo.FundModelListFMR AS FundModelListFMR_1
                            GROUP BY GroupID) AS g ON dbDiscountModel.dbo.FundModelListFMR.GroupID = g.GroupID; ";
                Query += @"UPDATE    dbDiscountModel.dbo.FundModelListFMR
SET              FundYieldGroupW_" + i + @" = g.sumGroup
FROM         dbDiscountModel.dbo.FundModelListFMR INNER JOIN
                          (SELECT     GroupID, sum(FundYield_" + i + @"*TotalAssetModel)/SUM(TotalAssetModel) AS sumGroup
                            FROM          dbDiscountModel.dbo.FundModelListFMR AS FundModelListFMR_1
                            GROUP BY GroupID) AS g ON dbDiscountModel.dbo.FundModelListFMR.GroupID = g.GroupID";
                Methods.ExecNonQuery(Query);
            }
            endDate = new DateTime(ReportDate.Year, 1, 1);
            if (ReportDate.Month == 1) endDate = endDate.AddYears(-1);
            Query = @"UPDATE    dbDiscountModel.dbo.FundModelListFMR
                set FundYieldPreviousYear = dbMutualFund.dbo.GetFundReturn(FundID,'" + endDate.AddYears(-1).AddDays(-1).ToString("yyyy-MM-dd") +
            "', '" + endDate.AddDays(-1).ToString("yyyy-MM-dd") + "'), " +
            "FundStDevPreviousYear = dbMutualFund.dbo.GetFundStDev(FundID,'" + endDate.AddYears(-1).AddDays(-1).ToString("yyyy-MM-dd") +
            "', '" + endDate.AddDays(-1).ToString("yyyy-MM-dd") + "'), " +
            "FundSharpPreviousYear = dbMutualFund.dbo.GetSharpeRatio(FundID, 800, '" + endDate.AddYears(-1).AddDays(-1).ToString("yyyy-MM-dd") +
            "', '" + endDate.AddDays(-1).ToString("yyyy-MM-dd") + "')";
            Methods.ExecNonQuery(Query);
            Query = @"UPDATE    dbDiscountModel.dbo.FundModelListFMR
SET              FundYieldGroupPreviousYear = g.sumGroupYield, FundStDevGroupPreviousYear = g.sumGroupStDev, FundSharpGroupPreviousYear = g.sumGroupSharp
FROM         dbDiscountModel.dbo.FundModelListFMR INNER JOIN
                          (SELECT     GroupID, AVG(FundYieldPreviousYear) AS sumGroupYield,
                            AVG(FundStDevPreviousYear) AS sumGroupStDev, AVG(FundSharpPreviousYear) AS sumGroupSharp
                            FROM          dbDiscountModel.dbo.FundModelListFMR AS FundModelListFMR_1
                            GROUP BY GroupID) AS g ON dbDiscountModel.dbo.FundModelListFMR.GroupID = g.GroupID; ";
            Methods.ExecNonQuery(Query);
            lblMsg.Content = "End FMR Model";

        }

        private void BtnMakeExcelFRM_Click(object sender, RoutedEventArgs e)
        {
            //            DateTime ReportDate = new DateTime(2019, 10, 2);
            string Query = "select top (1) ModelDate  from dbDiscountModel.dbo.FundModelListFMR order by ModelDate desc";
            DateTime ReportDate = Methods.GetDate(Query);
            Query = @"SELECT     TOP (1) report_date
FROM         dbMutualFund.dbo.PriceHistory
ORDER BY report_date DESC";
            DateTime SendDate = Methods.GetDate(Query);
            Query = @"SELECT     TOP (1) report_date
FROM         dbCommon.dbo.IndexStructureHistory
WHERE     (index_id = 800)
ORDER BY report_date DESC";
            //            DateTime TodayDate = DateTime.Now.Date;
            DateTime TodayDate = Methods.GetDate(Query);
            DateTime stDate = new DateTime(SendDate.Year, 1, 1).AddDays(-1);
            Query = @"UPDATE    dbDiscountModel.dbo.FundModelListFMR
                set FundYieldYear = dbMutualFund.dbo.GetFundReturn(FundID,'" + stDate.ToString("yyyy-MM-dd") +
            "', '" + SendDate.ToString("yyyy-MM-dd") + "') ";
            Methods.ExecNonQuery(Query);
            stDate = new DateTime(SendDate.Year, SendDate.Month, 1).AddDays(-1);
            Query = @"UPDATE    dbDiscountModel.dbo.FundModelListFMR
                set FundYieldMonth = dbMutualFund.dbo.GetFundReturn(FundID,'" + stDate.ToString("yyyy-MM-dd") +
            "', '" + SendDate.ToString("yyyy-MM-dd") + "') ";
            Methods.ExecNonQuery(Query);
            Query = @"UPDATE    dbDiscountModel.dbo.FundModelListFMR
SET              GroupYieldYear = g.sumGroupYieldYear, GroupYieldMonth = g.sumGroupYieldMonth
FROM         dbDiscountModel.dbo.FundModelListFMR INNER JOIN
                          (SELECT     GroupID, AVG(FundYieldYear) AS sumGroupYieldYear,
                            AVG(FundYieldMonth) AS sumGroupYieldMonth
                            FROM          dbDiscountModel.dbo.FundModelListFMR AS FundModelListFMR_1
                            GROUP BY GroupID) AS g ON dbDiscountModel.dbo.FundModelListFMR.GroupID = g.GroupID; ";
            Methods.ExecNonQuery(Query);


            //            string Query = @"SELECT FundID, FundName, DateLaunch, DateLastYieldZero, FundType, GroupID, GroupName, NumberInGroup, ExposureShares, ExposureForeign, OsafaFee, ManagerFee, DistributionFee, IsTracking,
            //                      ManagerID, ManagerName, TaxID, DividendPolicy, ModelDate, TotalAssetModel, IsHosting, ExternalManagerID, ExternalManagerName, TrusteeFee, MER, FundYield52, FundStDev52, FundSharp52,
            //                      FundYield104, FundStDev104, FundSharp104, FundYield156, FundStDev156, FundSharp156, FundYieldPreviousYear, FundStDevPreviousYear, FundSharpPreviousYear,
            //FundYieldGroup52, FundStDevGroup52, FundSharpGroup52, FundYieldGroup104, FundStDevGroup104,
            //                      FundSharpGroup104, FundYieldGroup156, FundStDevGroup156, FundSharpGroup156, FundYieldGroupPreviousYear, FundStDevGroupPreviousYear, FundSharpGroupPreviousYear, UnderAvg2Year, UnderZero2Year, TotalAssets_0, TotalAssets_1, TotalAssets_2, TotalAssets_3, TotalAssets_4,
            //                      TotalAssets_5, TotalAssets_6, TotalAssets_7, TotalAssets_8, TotalAssets_9, TotalAssets_10, TotalAssets_11, Creations_0, Creations_1, Creations_2, Creations_3, Creations_4, Creations_5, 
            //                      Creations_6, Creations_7, Creations_8, Creations_9, Creations_10, Creations_11, Redemptions_0, Redemptions_1, Redemptions_2, Redemptions_3, Redemptions_4, Redemptions_5, 
            //                      Redemptions_6, Redemptions_7, Redemptions_8, Redemptions_9, Redemptions_10, Redemptions_11, FundYield_0, FundYield_1, FundYield_2, FundYield_3, FundYield_4, FundYield_5, 
            //                      FundYield_6, FundYield_7, FundYield_8, FundYield_9, FundYield_10, FundYield_11, FundYield_12, FundYield_13, FundYield_14, FundYield_15, FundYield_16, FundYield_17, FundYield_18, 
            //                      FundYield_19, FundYield_20, FundYield_21, FundYield_22, FundYield_23, FundYield_24, FundYield_25, FundYield_26, FundYield_27, FundYield_28, FundYield_29, FundYield_30, FundYield_31, 
            //                      FundYield_32, FundYield_33, FundYield_34, FundYield_35, FundYieldGroup_0, FundYieldGroup_1, FundYieldGroup_2, FundYieldGroup_3, FundYieldGroup_4, FundYieldGroup_5, 
            //                      FundYieldGroup_6, FundYieldGroup_7, FundYieldGroup_8, FundYieldGroup_9, FundYieldGroup_10, FundYieldGroup_11, FundYieldGroup_12, FundYieldGroup_13, FundYieldGroup_14, 
            //                      FundYieldGroup_15, FundYieldGroup_16, FundYieldGroup_17, FundYieldGroup_18, FundYieldGroup_19, FundYieldGroup_20, FundYieldGroup_21, FundYieldGroup_22, FundYieldGroup_23, 
            //                      FundYieldGroup_24, FundYieldGroup_25, FundYieldGroup_26, FundYieldGroup_27, FundYieldGroup_28, FundYieldGroup_29, FundYieldGroup_30, FundYieldGroup_31, FundYieldGroup_32, 
            //                      FundYieldGroup_33, FundYieldGroup_34, FundYieldGroup_35, FundYieldGroupW_0, FundYieldGroupW_1, FundYieldGroupW_2, FundYieldGroupW_3, FundYieldGroupW_4, FundYieldGroupW_5, 
            //                      FundYieldGroupW_6, FundYieldGroupW_7, FundYieldGroupW_8, FundYieldGroupW_9, FundYieldGroupW_10, FundYieldGroupW_11, FundYieldGroupW_12, FundYieldGroupW_13, 
            //                      FundYieldGroupW_14, FundYieldGroupW_15, FundYieldGroupW_16, FundYieldGroupW_17, FundYieldGroupW_18, FundYieldGroupW_19, FundYieldGroupW_20, FundYieldGroupW_21, 
            //                      FundYieldGroupW_22, FundYieldGroupW_23, FundYieldGroupW_24, FundYieldGroupW_25, FundYieldGroupW_26, FundYieldGroupW_27, FundYieldGroupW_28, FundYieldGroupW_29, 
            //                      FundYieldGroupW_30, FundYieldGroupW_31, FundYieldGroupW_32, FundYieldGroupW_33, FundYieldGroupW_34, FundYieldGroupW_35
            //FROM dbDiscountModel.dbo.FundModelListFMR";
            Query = @"SELECT     ML.FundID, ML.FundName, CONVERT(nvarchar(10), ML.DateLaunch,23) as DateLaunch, CONVERT(nvarchar(10),ISNULL(YZ.report_date, ML.DateLastYieldZero),23) as DateLastYieldZero,
    case when (SELECT     TOP (1) DateCloseAnnounced FROM dbMutualFund.dbo.FundList WHERE     (fund_id =ML.FundID) AND (DateCloseAnnounced > '" + ReportDate.ToString("yyyy-MM-dd") + @"')) is null then 'לא' else 'כן' end as LiquidationOrMerging,
                        ML.FundType,  PC.Category1Name as Category1, PC.Category2Name as Category2, PC.Category3Name as Category3, ML.GroupID, 
                ML.GroupName, ML.NumberInGroup, ML.ExposureShares, ML.ExposureForeign, TES.description as ExposureSharesDescription, TEF.description as ExposureForeignDescription, ML.OsafaFee, 
                      (SELECT  TOP (1) manager_fee FROM dbMutualFund.dbo.ManagerFeeHistory WHERE (fund_id = ML.FundID) ORDER BY report_date DESC) as ManagerFee, 
                        ML.DistributionFee, ML.IsTracking, ML.ManagerID, ML.ManagerName, TG.group_name_hebrew, ML.DividendPolicy, '" + SendDate.ToString("yyyy-MM-dd") + @"' as CurrentDate, CONVERT(nvarchar(10),ML.ModelDate,23) as ModelDate, ML.TotalAssetModel, ML.IsHosting, ML.ExternalManagerID, 
                      ML.ExternalManagerName, (SELECT  TOP (1) trustee_fee FROM dbMutualFund.dbo.TrusteeFeeHistory WHERE (fund_id = ML.FundID) ORDER BY report_date DESC) as TrusteeFee,
                       ML.MER, ML.FundYieldYear, ML.GroupYieldYear, ML.FundYieldMonth, ML.GroupYieldMonth, ML.FundYield52, ML.FundStDev52, ML.FundSharp52, ML.FundYield104, ML.FundStDev104, ML.FundSharp104, ML.FundYield156, 
                      ML.FundStDev156, ML.FundSharp156, ML.FundYieldPreviousYear, ML.FundStDevPreviousYear, ML.FundSharpPreviousYear, ML.FundYieldGroup52, ML.FundStDevGroup52, 
                      ML.FundSharpGroup52, ML.FundYieldGroup104, ML.FundStDevGroup104, ML.FundSharpGroup104, ML.FundYieldGroup156, ML.FundStDevGroup156, ML.FundSharpGroup156, 
                      ML.FundYieldGroupPreviousYear, ML.FundStDevGroupPreviousYear, ML.FundSharpGroupPreviousYear,ML.FundPriceMax52, FundPriceMin52,
                      ML.UnderAvg2Year, ML.UnderZero2Year, ML.TotalAssets_0, ML.TotalAssets_1, 
                      ML.TotalAssets_2, ML.TotalAssets_3, ML.TotalAssets_4, ML.TotalAssets_5, ML.TotalAssets_6, ML.TotalAssets_7, ML.TotalAssets_8, ML.TotalAssets_9, ML.TotalAssets_10, ML.TotalAssets_11, 
                      ML.Creations_0, ML.Creations_1, ML.Creations_2, ML.Creations_3, ML.Creations_4, ML.Creations_5, ML.Creations_6, ML.Creations_7, ML.Creations_8, ML.Creations_9, ML.Creations_10, 
                      ML.Creations_11, ML.Redemptions_0, ML.Redemptions_1, ML.Redemptions_2, ML.Redemptions_3, ML.Redemptions_4, ML.Redemptions_5, ML.Redemptions_6, ML.Redemptions_7, 
                      ML.Redemptions_8, ML.Redemptions_9, ML.Redemptions_10, ML.Redemptions_11
FROM         dbDiscountModel.dbo.FundModelListFMR AS ML   inner join 
dbMutualFund.dbo.tblPolicyCategory as PC on ML.GroupID = PC.GroupID inner join
dbMutualFund.dbo.tblTaxGroup as TG on ML.TaxID = TG. tax_group_id inner join
dbMutualFund.dbo.tblExposure as TES on  ML.ExposureShares = TES.exposure_id  inner join
dbMutualFund.dbo.tblExposure as TEF on ML.ExposureForeign = TEF.exposure_currency
outer apply (SELECT  top (1)   report_date
FROM         dbMutualFund.dbo.FundPolicyHistory
WHERE     (report_date > '" + ReportDate.ToString("yyyy-MM-dd") + "') AND (yield_to_zero = 1) AND (fund_id = ML.FundID) order by report_date desc) YZ" +
" where ML.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close > '" + ReportDate.ToString("yyyy-MM-dd") + "'))";
            DataTable dt = Methods.FillTable(Query);
            dt.TableName = "FMRModel";
            string basePath = System.IO.Directory.GetCurrentDirectory();
            //    convertTableToTxtData(dt, basePath + @"\Data\FMRModel" + TodayDate.ToString("yyyyMMdd") + ".csv");
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++)
                {
                    string colType = dt.Columns[j].DataType.ToString().Substring(7);
                    if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = 0;
                    else if ((colType == "String") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = "";

                }
            dt.WriteXml(basePath + @"\Data\FMRModel" + TodayDate.ToString("yyyyMMdd") + ".xml");

            int rowNum = dt.Rows.Count;
            int colNum = dt.Columns.Count;
            object[,] rowData = new object[rowNum, colNum];
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++)
                {
                    string colType = dt.Columns[j].DataType.ToString().Substring(7);
                    if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) rowData[i, j] = 0;
                    else
                        rowData[i, j] = dt.Rows[i][j];

                }

            //     string basePath = System.IO.Directory.GetCurrentDirectory();
            //      string basePath = ConfigurationManager.AppSettings["dataDirectory"].ToString();
            File.Copy(basePath + @"\Data\FMRTmpl.xlsx", basePath + @"\Data\FMR" + TodayDate.ToString("yyyyMMdd") + ".xlsx", true);
            var excelApp = new XLS.Application();
            excelApp.Workbooks.Open(basePath + @"\Data\FMR" + TodayDate.ToString("yyyyMMdd") + ".xlsx");
            // Make the object visible.
            excelApp.Visible = true;
            XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[1];
            int stColumn = 0;
            for (int i = 0; i < dt.Columns.Count; i++)
            {
                ws.Cells[2, i + 1] = dt.Columns[i].ColumnName;
                if (dt.Columns[i].ColumnName == "TotalAssets_0") stColumn = i;
            }
            if (stColumn != 0)
            {
                DateTime startDate = new DateTime(ReportDate.Year, ReportDate.Month, 1);
                for (int i = 0; i < 12; i++)
                {
                    switch (i)
                    {
                        case 0:
                            ws.Cells[1, stColumn + 1] = "סה\"כ נכסים\n" + startDate.AddMonths(-1).AddDays(-1).ToString("dd-MM-yyyy") + "\n(חודש אחרון)";
                            break;
                        case 1:
                            ws.Cells[1, stColumn + 2] = "סה\"כ נכסים\n" + startDate.AddMonths(-2).AddDays(-1).ToString("dd-MM-yyyy") + "\n(לפני חודשיים)";
                            break;
                        default:
                            ws.Cells[1, stColumn + 1 + i] = "סה\"כ נכסים\n" + startDate.AddMonths(-1 - i).AddDays(-1).ToString("dd-MM-yyyy") +
                                "\n(לפני " + (i + 1).ToString() + " חודשים)";
                            break;
                    }
                    ws.Cells[1, stColumn + 13 + i] = "יצירות\n" + startDate.AddMonths(-2 - i).AddDays(-1).ToString("dd-MM-yyyy");
                    ws.Cells[1, stColumn + 25 + i] = "פדיונות\n" + startDate.AddMonths(-2 - i).AddDays(-1).ToString("dd-MM-yyyy");
                }
            }
            XLS.Range c2;
            c2 = (XLS.Range)ws.Cells[3, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData);
            // Policy
            Query = @"SELECT     FundID,
                          (SELECT     TOP (1) cast(replace( cast(policy_text as nvarchar(max)),char(13),'') as ntext)
                            FROM         dbMutualFund.dbo.FundPolicyTextHistory
                            WHERE      (fund_id = FL.FundID)
                            ORDER BY report_date DESC) AS Policy
FROM         dbDiscountModel.dbo.FundModelListFMR AS FL" +
" where Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close > '" + ReportDate.ToString("yyyy-MM-dd") + "'))";
            ;
            dt.Columns.Clear();
            dt = Methods.FillTable(Query);
            dt.TableName = "Policy";
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++)
                {
                    string colType = dt.Columns[j].DataType.ToString().Substring(7);
                    if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = 0;
                    else if ((colType == "String") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = "";

                }
            dt.WriteXml(basePath + @"\Data\FMRPolicy" + TodayDate.ToString("yyyyMMdd") + ".xml");
            rowNum = dt.Rows.Count;
            colNum = dt.Columns.Count;
            object[,] rowDataP = new object[rowNum, colNum];
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++) rowDataP[i, j] = dt.Rows[i][j];

            ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[2];
            for (int i = 0; i < dt.Columns.Count; i++) ws.Cells[1, i + 1] = dt.Columns[i].ColumnName;
            c2 = (XLS.Range)ws.Cells[2, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowDataP);
            //Holdings
            Query = @"SELECT     FundID, CONVERT(nvarchar(10),HLD.Report_date,23) as Report_date, HLD.Asset_number, HLD.Full_Asset_Name, HLD.Monetary
FROM        dbDisCountModel.dbo.FundModelListFMR AS FL outer apply (SELECT     TOP (10) Report_date, Asset_number, Full_Asset_Name, Monetary
FROM       dbHolding.dbo.RwMutualMonthFundDataMagna
WHERE     (Asset_Code < 200) AND (Fund_id = FL.FundID) AND (YEAR(Report_date) = " + ReportDate.AddMonths(-3).Year + ") AND (MONTH(Report_date) = " + ReportDate.AddMonths(-3).Month + @")
ORDER BY Monetary DESC) HLD" +
" where FL.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close > '" + ReportDate.ToString("yyyy-MM-dd") + "'))";

            dt.Columns.Clear();
            dt = Methods.FillTable(Query);
            dt.TableName = "Holdings";
            //   convertTableToTxtData(dt, basePath + @"\Data\FMRHoldings" + TodayDate.ToString("yyyyMMdd") + ".csv");
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++)
                {
                    string colType = dt.Columns[j].DataType.ToString().Substring(7);
                    if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = 0;
                    else if ((colType == "String") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = "";

                }
            dt.WriteXml(basePath + @"\Data\FMRHoldings" + TodayDate.ToString("yyyyMMdd") + ".xml");
            rowNum = dt.Rows.Count;
            colNum = dt.Columns.Count;
            object[,] rowDataH = new object[rowNum, colNum];
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++) rowDataH[i, j] = dt.Rows[i][j];

            ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[3];
            for (int i = 0; i < dt.Columns.Count; i++) ws.Cells[2, i + 1] = dt.Columns[i].ColumnName;
            c2 = (XLS.Range)ws.Cells[3, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowDataH);

            //Rating
            Query = @"SELECT RH.FundID, CONVERT(nvarchar(10),RH.ReportDate,23) as ReportDate, case when YZ.report_date is null then RH.StarPercentile else 0 end as StarPercentile
FROM         dbDiscountMarker.dbo.FundRankHistoryA AS RH INNER JOIN
                      dbDiscountModel.dbo.FundModelListFMR AS FL ON RH.FundID = FL.FundID AND RH.ReportDate = FL.ModelDate   outer apply (SELECT top (1)    report_date
FROM         dbMutualFund.dbo.FundPolicyHistory
WHERE     (report_date > '" + ReportDate.ToString("yyyy-MM-dd") + "') AND (yield_to_zero = 1) AND (fund_id = RH.FundID) order by report_date desc) YZ" +
" where FL.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE (datecloseannounced is not null))" +
" and FL.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE (date_close is not null))";

            dt.Columns.Clear();
            dt = Methods.FillTable(Query);
            dt.TableName = "Rating";
            //  convertTableToTxtData(dt, basePath + @"\Data\FMRRating" + TodayDate.ToString("yyyyMMdd") + ".csv");
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++)
                {
                    string colType = dt.Columns[j].DataType.ToString().Substring(7);
                    if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = 0;
                    else if ((colType == "String") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = "";

                }
            dt.WriteXml(basePath + @"\Data\FMRRating" + TodayDate.ToString("yyyyMMdd") + ".xml");
            rowNum = dt.Rows.Count;
            colNum = dt.Columns.Count;
            object[,] rowDataR = new object[rowNum, colNum];
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++) rowDataR[i, j] = dt.Rows[i][j];

            ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[4];
            for (int i = 0; i < dt.Columns.Count; i++) ws.Cells[2, i + 1] = dt.Columns[i].ColumnName;
            c2 = (XLS.Range)ws.Cells[3, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowDataR);

            //Yields
            Query = @"SELECT     ML.FundID,  ML.FundYield_0, ML.FundYield_1, ML.FundYield_2, ML.FundYield_3, ML.FundYield_4, ML.FundYield_5, 
                      ML.FundYield_6, ML.FundYield_7, ML.FundYield_8, ML.FundYield_9, ML.FundYield_10, ML.FundYield_11, ML.FundYield_12, ML.FundYield_13, ML.FundYield_14, ML.FundYield_15, 
                      ML.FundYield_16, ML.FundYield_17, ML.FundYield_18, ML.FundYield_19, ML.FundYield_20, ML.FundYield_21, ML.FundYield_22, ML.FundYield_23, ML.FundYield_24, ML.FundYield_25, 
                      ML.FundYield_26, ML.FundYield_27, ML.FundYield_28, ML.FundYield_29, ML.FundYield_30, ML.FundYield_31, ML.FundYield_32, ML.FundYield_33, ML.FundYield_34, ML.FundYield_35, 
                      ML.FundYieldGroup_0, ML.FundYieldGroup_1, ML.FundYieldGroup_2, ML.FundYieldGroup_3, ML.FundYieldGroup_4, ML.FundYieldGroup_5, ML.FundYieldGroup_6, ML.FundYieldGroup_7, 
                      ML.FundYieldGroup_8, ML.FundYieldGroup_9, ML.FundYieldGroup_10, ML.FundYieldGroup_11, ML.FundYieldGroup_12, ML.FundYieldGroup_13, ML.FundYieldGroup_14, ML.FundYieldGroup_15, 
                      ML.FundYieldGroup_16, ML.FundYieldGroup_17, ML.FundYieldGroup_18, ML.FundYieldGroup_19, ML.FundYieldGroup_20, ML.FundYieldGroup_21, ML.FundYieldGroup_22, 
                      ML.FundYieldGroup_23, ML.FundYieldGroup_24, ML.FundYieldGroup_25, ML.FundYieldGroup_26, ML.FundYieldGroup_27, ML.FundYieldGroup_28, ML.FundYieldGroup_29, 
                      ML.FundYieldGroup_30, ML.FundYieldGroup_31, ML.FundYieldGroup_32, ML.FundYieldGroup_33, ML.FundYieldGroup_34, ML.FundYieldGroup_35, ML.FundYieldGroupW_0, 
                      ML.FundYieldGroupW_1, ML.FundYieldGroupW_2, ML.FundYieldGroupW_3, ML.FundYieldGroupW_4, ML.FundYieldGroupW_5, ML.FundYieldGroupW_6, ML.FundYieldGroupW_7, 
                      ML.FundYieldGroupW_8, ML.FundYieldGroupW_9, ML.FundYieldGroupW_10, ML.FundYieldGroupW_11, ML.FundYieldGroupW_12, ML.FundYieldGroupW_13, ML.FundYieldGroupW_14, 
                      ML.FundYieldGroupW_15, ML.FundYieldGroupW_16, ML.FundYieldGroupW_17, ML.FundYieldGroupW_18, ML.FundYieldGroupW_19, ML.FundYieldGroupW_20, ML.FundYieldGroupW_21, 
                      ML.FundYieldGroupW_22, ML.FundYieldGroupW_23, ML.FundYieldGroupW_24, ML.FundYieldGroupW_25, ML.FundYieldGroupW_26, ML.FundYieldGroupW_27, ML.FundYieldGroupW_28, 
                      ML.FundYieldGroupW_29, ML.FundYieldGroupW_30, ML.FundYieldGroupW_31, ML.FundYieldGroupW_32, ML.FundYieldGroupW_33, ML.FundYieldGroupW_34, ML.FundYieldGroupW_35
FROM         dbDiscountModel.dbo.FundModelListFMR AS ML   " +
" where ML.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close > '" + ReportDate.ToString("yyyy-MM-dd") + "'))";

            dt.Columns.Clear();
            dt = Methods.FillTable(Query);
            dt.TableName = "Yields";
            // convertTableToTxtData(dt, basePath + @"\Data\FMRYields" + TodayDate.ToString("yyyyMMdd") + ".csv");
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++)
                {
                    string colType = dt.Columns[j].DataType.ToString().Substring(7);
                    if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = 0;
                    else if ((colType == "String") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = "";

                }
            dt.WriteXml(basePath + @"\Data\FMRYields" + TodayDate.ToString("yyyyMMdd") + ".xml");
            rowNum = dt.Rows.Count;
            colNum = dt.Columns.Count;
            object[,] rowDataY = new object[rowNum, colNum];
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++)
                {
                    string colType = dt.Columns[j].DataType.ToString().Substring(7);
                    if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) rowDataY[i, j] = 0;
                    else
                        rowDataY[i, j] = dt.Rows[i][j];

                }

            //for (int i = 0; i < dt.Rows.Count; i++)
            //    for (int j = 0; j < dt.Columns.Count; j++) rowDataY[i, j] = dt.Rows[i][j];

            ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[5];
            for (int i = 0; i < dt.Columns.Count; i++) ws.Cells[2, i + 1] = dt.Columns[i].ColumnName;
            c2 = (XLS.Range)ws.Cells[3, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowDataY);

            //            System.Globalization.CultureInfo oldCI =
            //System.Threading.Thread.CurrentThread.CurrentCulture;
            //            System.Threading.Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("he-IL");
            //            DateTimeFormatInfo dtfi = CultureInfo.GetCultureInfo("he-IL").DateTimeFormat;
            //            System.Threading.Thread.CurrentThread.CurrentCulture.DateTimeFormat = dtfi;

            excelApp.DisplayAlerts = false;
            excelApp.Workbooks[1].Save();
            //          excelApp.Workbooks[1].Worksheets[1]._SaveAs(basePath + @"\Data\FMRModel" + ReportDate.ToString("yyyyMMdd") + ".csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing);
            //excelApp.Workbooks[1].Worksheets[3]._SaveAs(basePath + @"\Data\FMRHoldings" + ReportDate.ToString("yyyyMMdd") + ".csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing);
            //excelApp.Workbooks[1].Worksheets[4]._SaveAs(basePath + @"\Data\FMRRating" + ReportDate.ToString("yyyyMMdd") + ".csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlShared,
            //    Type.Missing, Type.Missing);
            //excelApp.Workbooks[1].Worksheets[5]._SaveAs(basePath + @"\Data\FMRYields" + ReportDate.ToString("yyyyMMdd") + ".csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing);
            ////excelApp.Workbooks[1].Worksheets[1].SaveAs(basePath + @"\Data\FMRModel" + ReportDate.ToString("yyyyMMdd") + ".csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);
            //excelApp.Workbooks[1].Worksheets[3].SaveAs(basePath + @"\Data\FMRHoldings" + ReportDate.ToString("yyyyMMdd") + ".csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);
            //excelApp.Workbooks[1].Worksheets[4].SaveAs(basePath + @"\Data\FMRRating" + ReportDate.ToString("yyyyMMdd") + ".csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);
            excelApp.Workbooks.Close();
            excelApp.Quit();
            excelApp = null;
            //System.Threading.Thread.CurrentThread.CurrentCulture = oldCI;

            lblMsg.Content = "End Make Excel";

        }
        private void convertTableToTxtData(DataTable dt, string FileName)
        {
            StreamWriter sw = new StreamWriter(FileName, false, Encoding.GetEncoding(1255));
            string sLine = dt.Columns[0].ColumnName;
            for (int i = 1; i < dt.Columns.Count; i++)
            {
                sLine += "," + dt.Columns[i].ColumnName;
            }
            sw.WriteLine(sLine);
            for (int i = 0; i < dt.Rows.Count; i++)
            {

                if (!Convert.IsDBNull(dt.Rows[i][0]) && dt.Columns[0].ColumnName.ToLower().IndexOf("date") != -1)
                    sLine = Convert.ToDateTime(dt.Rows[i][0]).ToString("dd/MM/yyyy");
                else sLine = dt.Rows[i][0].ToString().Replace("\n", "").Replace("\r", "").Replace("\t", "").Replace(",", "");
                for (int j = 1; j < dt.Columns.Count; j++)
                {
                    string colType = dt.Columns[j].DataType.ToString().Substring(7);
                    if (!Convert.IsDBNull(dt.Rows[i][j]) && dt.Columns[j].ColumnName.ToLower().IndexOf("date") != -1)
                        sLine += "," + Convert.ToDateTime(dt.Rows[i][j]).ToString("dd/MM/yyyy");
                    else if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) sLine += ",0";
                    else sLine += "," + dt.Rows[i][j].ToString().Replace("\n", "").Replace("\r", "").Replace("\t", "").Replace(",", "");
                }
                sw.WriteLine(sLine);

            }

            sw.Close();

        }
    }
}
