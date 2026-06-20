using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net.Mail;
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

        private void BtnStart_Click(object sender, RoutedEventArgs e)
        {
           // DateTime ReportDate = new DateTime(2021, 8, 31);
            DateTime ReportDate = new DateTime(2023, 8, 31);
            string Query = "select top (1) ReportDate from DiscountGemelModelFull " +
                "where ReportDate<'" + ReportDate.AddDays(-10).ToString("yyyy-MM-dd") + "' order by ReportDate desc";
            DateTime ReportDatePrev = Methods.GetDate(Query);
            //isnull((select top (1) ManagerFee_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc), Manager_Fee) as
            //            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
            //    TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, 
            //                      case when smiles=0 then 0 else 1 end as Medurag
            //, Keren_id, name_hebrew, ReportDate, Total_assets, TotalAssetsYearAgo, Fund_start_date, isnull(ManagerFeeAsset,0) as ManagerFeeAsset ,
            // (select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and 
            //ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc) as FeeNeto
            //, Management_id, YieldYear, Yield2Year, dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) Yield3Year1, Yield3YearM, Yield5YearM, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, 
            //                      EquityExposure, PercentCD, PercentECEqEx, case when PercentD > EquityExposure then  PercentCD else
            //	 PercentC + PercentE + EquityExposure end as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation, 
            //isnull(Manager_Fee,0) as Manager_Fee, ManagerFeeWeight, Manager_FeeAdj, 
            //                      case when smiles=0 then null else ManagerFeeScore end as ManagerFeeScore, ServMof, ServiceMofWeight, ServMofAdj, case when smiles=0 then null else ServiceMofScore end as ServiceMofScore, Yield3Year, Yield3YearsWeight, Yield3YearAdj, case when smiles=0 then null else Yield3YearScore end as Yield3YearScore, 
            //                      Sharp3Year, Sharp3YearsWeight, Sharp3YearAdj, case when smiles=0 then null else Sharp3YearScore end AS Sharp3YearScore, StDev3Year, StDev3YearsWeight, StDev3YearAdj, case when smiles=0 then null else StDev3YearScore end as StDev3YearScore, SV3Year, NegativeYiels3YearsWeight, SV3YearAdj, 
            //                      case when smiles=0 then null else SV3YearScore end as SV3YearScore, Yield5Year, Yield5YearsWeight, Yield5YearAdj, case when smiles=0 then null else Yield5YearScore end as Yield5YearScore, Sharp5Year, Sharp5YearsWeight, Sharp5YearAdj, case when smiles=0 then null else Sharp5YearScore end as Sharp5YearScore, StDev5Year, StDev5YearsWeight, 
            //                      StDev5YearAdj, case when smiles=0 then null else StDev5YearScore end as StDev5YearScore, 
            //    SV5Year, NegativeYiels5YearsWeight, SV5YearAdj, case when smiles=0 then null else SV5YearScore end as SV5YearScore, 
            //    ConsistencyIndex, ConsistencyIndexWeight, ConsistencyIndexAdj, case when smiles=0 then null else ConsistencyIndexScore end as ConsistencyIndexScore,
            //case when RiskGroupChange > 0 then 'עלה ב-' +cast(RiskGroupChange as varchar(2))
            //when RiskGroupChange < 0 then 'ירד ב' +cast(RiskGroupChange as varchar(3)) else '' end as RiskGroupChange 
            //FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "'  order by fund_subtype_id, RiskGroupFinal";
            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
    TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, 
                      case when smiles=0 then 0 else 1 end as Medurag
, Keren_id, name_hebrew, ReportDate, Total_assets, TotalAssetsYearAgo, Fund_start_date, isnull(ManagerFeeAsset,0) as ManagerFeeAsset ,
 (select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and 
ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
     order by ReportDate desc) as FeeNeto
, Management_id, YieldYear, Yield2Year, dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) Yield3Year1, Yield3YearM, Yield5YearM, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, 
                      EquityExposure, PercentCD, PercentECEqEx,  
 case when PercentD > EquityExposure then  PercentCD else
            	 PercentC + PercentE + EquityExposure end as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation, 
isnull(Manager_Fee,0) as Manager_Fee, ManagerFeeWeight, Manager_FeeAdj, 
                      case when smiles=0 then null else ManagerFeeScore end as ManagerFeeScore, ServMof, ServiceMofWeight, ServMofAdj, case when smiles=0 then null else ServiceMofScore end as ServiceMofScore, Yield3Year, Yield3YearsWeight, Yield3YearAdj, case when smiles=0 then null else Yield3YearScore end as Yield3YearScore, 
                      Sharp3Year, Sharp3YearsWeight, Sharp3YearAdj, case when smiles=0 then null else Sharp3YearScore end AS Sharp3YearScore, StDev3Year, StDev3YearsWeight, StDev3YearAdj, case when smiles=0 then null else StDev3YearScore end as StDev3YearScore, SV3Year, NegativeYiels3YearsWeight, SV3YearAdj, 
                      case when smiles=0 then null else SV3YearScore end as SV3YearScore, Yield5Year, Yield5YearsWeight, Yield5YearAdj, case when smiles=0 then null else Yield5YearScore end as Yield5YearScore, Sharp5Year, Sharp5YearsWeight, Sharp5YearAdj, case when smiles=0 then null else Sharp5YearScore end as Sharp5YearScore, StDev5Year, StDev5YearsWeight, 
                      StDev5YearAdj, case when smiles=0 then null else StDev5YearScore end as StDev5YearScore, 
    SV5Year, NegativeYiels5YearsWeight, SV5YearAdj, case when smiles=0 then null else SV5YearScore end as SV5YearScore, 
    ConsistencyIndex, ConsistencyIndexWeight, ConsistencyIndexAdj, case when smiles=0 then null else ConsistencyIndexScore end as ConsistencyIndexScore,
case when RiskGroupChange > 0 then 'עלה ב-' +cast(RiskGroupChange as varchar(2))
when RiskGroupChange < 0 then 'ירד ב' +cast(RiskGroupChange as varchar(3)) else '' end as RiskGroupChange 
FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "'  order by fund_subtype_id, RiskGroupFinal";
            DataTable dtg = Methods.FillTable(Query);
            //            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
            //    cast(TotalScore as decimal(10,2)) as TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, 
            //                      case when smiles=0 then 0 else 1 end as Medurag
            //, Keren_id, name_hebrew, ReportDate, cast(Total_assets as decimal(10,2)) as Total_assets, cast(TotalAssetsYearAgo as decimal(10,2)) as TotalAssetsYearAgo, Fund_start_date, cast(isnull(ManagerFeeAsset,0) as decimal(10,2)) as ManagerFeeAsset,
            //cast(isnull( (select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc),0)  as decimal(10,2)) as FeeNeto
            //, Management_id, cast(YieldYear as decimal(10,2)) as YieldYear, cast(Yield2Year as decimal(10,2)) as Yield2Year, 
            //cast(dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) as decimal(10,2)) Yield3Year1, cast(Yield3YearM as decimal(10,2)) as Yield3YearM, cast(Yield5YearM as decimal(10,2)) as Yield5YearM, 
            //cast(PercentA as decimal(10,2)) as PercentA, cast(PercentB as decimal(10,2)) as PercentB, cast(PercentC as decimal(10,2)) as PercentC, cast(PercentD as decimal(10,2)) as PercentD, cast(PercentE as decimal(10,2)) as PercentE, cast(CurrencyExposure as decimal(10,2)) as CurrencyExposure, 
            //                      cast(EquityExposure as decimal(10,2)) as EquityExposure, cast(PercentCD as decimal(10,2)) as PercentCD, cast(PercentECEqEx as decimal(10,2)) as PercentECEqEx, 
            //cast(case when PercentD > EquityExposure then  PercentCD else PercentC + PercentE + EquityExposure end as decimal(10,2)) as ChosenRisk, RiskGroup, cast(MaxCurrencyExposure as decimal(10,2)) as MaxCurrencyExposure, 
            //cast(CurrencyExposureDiff as decimal(10,2)) as CurrencyExposureDiff, cast(CurrencyViolation as decimal(10,2)) as CurrencyViolation, 
            //cast( isnull(Manager_Fee,0)  as decimal(10,2)) as Manager_Fee,
            //ManagerFeeWeight, cast(Manager_FeeAdj as decimal(10,2)) as Manager_FeeAdj, cast(case when smiles=0 then null else ManagerFeeScore end as decimal(10,2)) as ManagerFeeScore, 
            //cast(ServMof as decimal(10,2)) as ServMof, ServiceMofWeight, cast(ServMofAdj as decimal(10,2)) as ServMofAdj, cast(case when smiles=0 then null else ServiceMofScore end as decimal(10,2)) as ServiceMofScore, 
            //cast(Yield3Year as decimal(10,2)) as Yield3Year, Yield3YearsWeight, cast(Yield3YearAdj as decimal(10,2)) as Yield3YearAdj, cast(case when smiles=0 then null else Yield3YearScore end as decimal(10,2)) as Yield3YearScore, 
            //                      cast(Sharp3Year as decimal(10,2)) as Sharp3Year, Sharp3YearsWeight, cast(Sharp3YearAdj as decimal(10,2)) as Sharp3YearAdj, cast(case when smiles=0 then null else Sharp3YearScore end as decimal(10,2)) AS Sharp3YearScore,
            //cast(StDev3Year as decimal(10,2)) as StDev3Year, StDev3YearsWeight, cast(StDev3YearAdj as decimal(10,2)) as StDev3YearAdj, cast(case when smiles=0 then null else StDev3YearScore end as decimal(10,2)) as StDev3YearScore, 
            //cast(SV3Year as decimal(10,2)) as SV3Year, NegativeYiels3YearsWeight, cast(SV3YearAdj as decimal(10,2)) as SV3YearAdj, cast(case when smiles=0 then null else SV3YearScore end as decimal(10,2)) as SV3YearScore, 
            //cast(Yield5Year as decimal(10,2)) as Yield5Year, Yield5YearsWeight, cast(Yield5YearAdj as decimal(10,2)) as Yield5YearAdj, cast(case when smiles=0 then null else Yield5YearScore end as decimal(10,2)) as Yield5YearScore, 
            //cast(Sharp5Year as decimal(10,2)) as Sharp5Year, Sharp5YearsWeight, cast(Sharp5YearAdj as decimal(10,2)) as Sharp5YearAdj, cast(case when smiles=0 then null else Sharp5YearScore end as decimal(10,2)) as Sharp5YearScore, 
            //cast(StDev5Year as decimal(10,2)) as StDev5Year, StDev5YearsWeight, cast(StDev5YearAdj as decimal(10,2)) as StDev5YearAdj, cast(case when smiles=0 then null else StDev5YearScore end as decimal(10,2)) as StDev5YearScore, 
            //    cast(SV5Year as decimal(10,2)) as SV5Year, NegativeYiels5YearsWeight, cast(SV5YearAdj as decimal(10,2)) as SV5YearAdj, cast(case when smiles=0 then null else SV5YearScore end as decimal(10,2)) as SV5YearScore, 
            //    cast(ConsistencyIndex as decimal(10,2)) as ConsistencyIndex, ConsistencyIndexWeight, cast(ConsistencyIndexAdj as decimal(10,2)) as ConsistencyIndexAdj, 
            //cast(case when smiles=0 then null else ConsistencyIndexScore end as decimal(10,2)) as ConsistencyIndexScore
            //FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "' order by fund_subtype_id, RiskGroupFinal";
            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
    cast(TotalScore as decimal(10,2)) as TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, 
                      case when smiles=0 then 0 else 1 end as Medurag
, Keren_id, name_hebrew, ReportDate, cast(Total_assets as decimal(10,2)) as Total_assets, cast(TotalAssetsYearAgo as decimal(10,2)) as TotalAssetsYearAgo, Fund_start_date, cast(isnull(ManagerFeeAsset,0) as decimal(10,2)) as ManagerFeeAsset,
cast(isnull( (select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
     order by ReportDate desc),0)  as decimal(10,2)) as FeeNeto
, Management_id, cast(YieldYear as decimal(10,2)) as YieldYear, cast(Yield2Year as decimal(10,2)) as Yield2Year, 
cast(dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) as decimal(10,2)) Yield3Year1, cast(Yield3YearM as decimal(10,2)) as Yield3YearM, cast(Yield5YearM as decimal(10,2)) as Yield5YearM, 
cast(PercentA as decimal(10,2)) as PercentA, cast(PercentB as decimal(10,2)) as PercentB, cast(PercentC as decimal(10,2)) as PercentC, cast(PercentD as decimal(10,2)) as PercentD, cast(PercentE as decimal(10,2)) as PercentE, cast(CurrencyExposure as decimal(10,2)) as CurrencyExposure, 
                      cast(EquityExposure as decimal(10,2)) as EquityExposure, cast(PercentCD as decimal(10,2)) as PercentCD, cast(PercentECEqEx as decimal(10,2)) as PercentECEqEx, 
cast(case when PercentD > EquityExposure then  PercentCD else PercentC + PercentE + EquityExposure end as decimal(10,2)) as ChosenRisk, RiskGroup, cast(MaxCurrencyExposure as decimal(10,2)) as MaxCurrencyExposure, 
cast(CurrencyExposureDiff as decimal(10,2)) as CurrencyExposureDiff, cast(CurrencyViolation as decimal(10,2)) as CurrencyViolation, 
cast( isnull(Manager_Fee,0)  as decimal(10,2)) as Manager_Fee,
ManagerFeeWeight, cast(Manager_FeeAdj as decimal(10,2)) as Manager_FeeAdj, cast(case when smiles=0 then null else ManagerFeeScore end as decimal(10,2)) as ManagerFeeScore, 
cast(ServMof as decimal(10,2)) as ServMof, ServiceMofWeight, cast(ServMofAdj as decimal(10,2)) as ServMofAdj, cast(case when smiles=0 then null else ServiceMofScore end as decimal(10,2)) as ServiceMofScore, 
cast(Yield3Year as decimal(10,2)) as Yield3Year, Yield3YearsWeight, cast(Yield3YearAdj as decimal(10,2)) as Yield3YearAdj, cast(case when smiles=0 then null else Yield3YearScore end as decimal(10,2)) as Yield3YearScore, 
                      cast(Sharp3Year as decimal(10,2)) as Sharp3Year, Sharp3YearsWeight, cast(Sharp3YearAdj as decimal(10,2)) as Sharp3YearAdj, cast(case when smiles=0 then null else Sharp3YearScore end as decimal(10,2)) AS Sharp3YearScore,
cast(StDev3Year as decimal(10,2)) as StDev3Year, StDev3YearsWeight, cast(StDev3YearAdj as decimal(10,2)) as StDev3YearAdj, cast(case when smiles=0 then null else StDev3YearScore end as decimal(10,2)) as StDev3YearScore, 
cast(SV3Year as decimal(10,2)) as SV3Year, NegativeYiels3YearsWeight, cast(SV3YearAdj as decimal(10,2)) as SV3YearAdj, cast(case when smiles=0 then null else SV3YearScore end as decimal(10,2)) as SV3YearScore, 
cast(Yield5Year as decimal(10,2)) as Yield5Year, Yield5YearsWeight, cast(Yield5YearAdj as decimal(10,2)) as Yield5YearAdj, cast(case when smiles=0 then null else Yield5YearScore end as decimal(10,2)) as Yield5YearScore, 
cast(Sharp5Year as decimal(10,2)) as Sharp5Year, Sharp5YearsWeight, cast(Sharp5YearAdj as decimal(10,2)) as Sharp5YearAdj, cast(case when smiles=0 then null else Sharp5YearScore end as decimal(10,2)) as Sharp5YearScore, 
cast(StDev5Year as decimal(10,2)) as StDev5Year, StDev5YearsWeight, cast(StDev5YearAdj as decimal(10,2)) as StDev5YearAdj, cast(case when smiles=0 then null else StDev5YearScore end as decimal(10,2)) as StDev5YearScore, 
    cast(SV5Year as decimal(10,2)) as SV5Year, NegativeYiels5YearsWeight, cast(SV5YearAdj as decimal(10,2)) as SV5YearAdj, cast(case when smiles=0 then null else SV5YearScore end as decimal(10,2)) as SV5YearScore, 
    cast(ConsistencyIndex as decimal(10,2)) as ConsistencyIndex, ConsistencyIndexWeight, cast(ConsistencyIndexAdj as decimal(10,2)) as ConsistencyIndexAdj, 
cast(case when smiles=0 then null else ConsistencyIndexScore end as decimal(10,2)) as ConsistencyIndexScore
FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "' order by fund_subtype_id, RiskGroupFinal";
            DataTable dtg1 = Methods.FillTable(Query);
            dtg1.TableName = "GemelModel";
            string basePath = System.IO.Directory.GetCurrentDirectory();
            // dtg.WriteXml(basePath + @"\Data\GemelModel" + ReportDate.ToString("MMyyyy") + ".xml");
            int rowNum = dtg.Rows.Count;
            int colNum = dtg.Columns.Count;
            object[,] rowData = new object[rowNum, colNum];
            for (int i = 0; i < dtg.Rows.Count; i++)
                for (int j = 0; j < dtg.Columns.Count; j++) rowData[i, j] = dtg.Rows[i][j];

            //      string basePath = ConfigurationManager.AppSettings["dataDirectory"].ToString();
            File.Copy(basePath + @"\Data\GemelModelTmpl.xlsx", basePath + @"\Data\FundsModel" + ReportDate.ToString("MMyyyy") + "_" + DateTime.Now.Date.ToString("ddMMyyyy") + ".xlsx", true);
            var excelApp = new XLS.Application();
            excelApp.Workbooks.Open(basePath + @"\Data\FundsModel" + ReportDate.ToString("MMyyyy") + "_" + DateTime.Now.Date.ToString("ddMMyyyy") + ".xlsx");
            // Make the object visible.
            excelApp.Visible = true;
            XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[1];

            XLS.Range c2;
            c2 = (XLS.Range)ws.Cells[2, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData);

            //            Query = @"SELECT     MF.Fund_id, MF.Name_short, MF.name_hebrew, MF.Fund_start_date, MF.RiskGroupFinal, MF.Reason, DiscountGemelReason.name, MF.PercentBM + MF.PercentCM AS BC, MF.PercentAM + MF.PercentDM AS AD, 
            //                      CASE WHEN Fund_subtype_id IN (10, 30) THEN dbo.getYieldMonths(Fund_id, '2019-5-31') ELSE DATEDIFF(month, Fund_start_date, '2019-5-31') END AS period, MF.Total_assets
            //FROM         DiscountGemelModelFull AS MF INNER JOIN
            //                      DiscountGemelReason ON MF.Reason = DiscountGemelReason.id
            //WHERE     (MF.Reason IS NOT NULL) and ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "'";
            //            Query = @"SELECT     MF.Fund_id, MF.Name_short,  MF.name_hebrew, MF.Fund_start_date, MF.RiskGroupFinal, MF.Reason, DiscountGemelReason.name,  
            //                      CASE WHEN Fund_subtype_id IN (10, 30) THEN dbo.getYieldMonths(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"') ELSE DATEDIFF(month, Fund_start_date, '" + ReportDate.ToString("yyyy-MM-dd") + @"') END AS period,
            //                       MF.Total_assets, case when MF.RiskGroupFinal In (1,4) and Total_assets <=10 then 'yes' when MF.RiskGroupFinal In (2,3) and Total_assets <=50 then 'yes' else 'no' end as nexas,
            //                       CASE WHEN Fund_subtype_id IN (10, 30) and dbo.getYieldMonths(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + "') < 24 then 'yes' when Fund_subtype_id IN (5, 6) and  DATEDIFF(month, Fund_start_date, '" + ReportDate.ToString("yyyy-MM-dd") + @"') <26 then 'yes' else 'no' END AS periodyn,
            //                       case when Reason = 1 then 'yes' else 'no' end as group8, (SELECT     Rank
            //FROM         DiscountGemelRank
            //WHERE     (FundId = MF.Fund_id) AND (ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"')) AS BankRank
            //FROM         DiscountGemelModelFull AS MF INNER JOIN
            //                      DiscountGemelReason ON MF.Reason = DiscountGemelReason.id
            //WHERE     (MF.Reason IS NOT NULL) and ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + @"'";
            Query = @"SELECT     MF.Fund_id, MF.Name_short,  MF.name_hebrew, MF.Fund_start_date, MF.RiskGroupFinal, MF.Reason, DiscountGemelReason.name,  
                        DATEDIFF(month, Fund_start_date, '" + ReportDate.ToString("yyyy-MM-dd") + @"')   AS period,
                       MF.Total_assets, case when MF.RiskGroupFinal In (1,4) and Total_assets <=10 then 'yes' when MF.RiskGroupFinal In (2,3) and Total_assets <=50 then 'yes' else 'no' end as nexas,
                       CASE WHEN dbo.isYield24MonthsExists( Fund_id,'" + ReportDate.ToString("yyyy-MM-dd") + @"')=1 then 'no' else 'yes' END AS periodyn,
                       case when Reason = 1 then 'yes' else 'no' end as group8, (SELECT     Smiles
FROM         DiscountGemelModelFull
WHERE     (Fund_id = MF.Fund_id) AND (ReportDate = '" + ReportDatePrev.ToString("yyyy-MM-dd") + @"')) AS RankPrev
FROM         DiscountGemelModelFull AS MF INNER JOIN
                      DiscountGemelReason ON MF.Reason = DiscountGemelReason.id
WHERE     (MF.Reason IS NOT NULL) and ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + @"'";
            // dt.Columns.Clear();
            DataTable dt = Methods.FillTable(Query);
            rowNum = dt.Rows.Count;
            colNum = dt.Columns.Count;
            object[,] rowData2 = new object[rowNum, colNum];
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++) rowData2[i, j] = dt.Rows[i][j];

            ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[2];

            c2 = (XLS.Range)ws.Cells[2, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData2);

            // Groups
            ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[3];
            ws.Cells[2, 2] = ReportDate.ToString("dd-MM-yyyy");
            Query = @"SELECT     COUNT(*) AS Expr1
FROM         DiscountGemelModelFull
WHERE     (ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "') AND (Reason IS NOT NULL)";
            ws.Cells[3, 2] = Methods.GetInt(Query);
            dt.Columns.Clear();
            Query = @"SELECT     COUNT(*) AS Expr1, Smiles
FROM         DiscountGemelModel 
WHERE     (ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + @"')
GROUP BY Smiles
ORDER BY Smiles";
            dt = Methods.FillTable(Query);
            for (int i = 0; i < 4; i++) ws.Cells[i + 4, 2] = dt.Rows[i][0];
            //1
            for (int j = 1; j <= 4; j++)
            {
                Query = @"SELECT     COUNT(*) AS Expr1
FROM         DiscountGemelModelFull
WHERE     (ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "') AND (Reason IS NOT NULL) AND (RiskGroupFinal = " + j + ")";
                ws.Cells[3, 3 + 2 * j] = Methods.GetInt(Query);
                dt.Columns.Clear();
                Query = @"SELECT     COUNT(*) AS Expr1, Smiles
FROM         DiscountGemelModel where   (ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + @"') and  (RiskGroupFinal =  " + j + @")
GROUP BY Smiles
ORDER BY Smiles";
                dt = Methods.FillTable(Query);
                for (int i = 0; i < dt.Rows.Count; i++) ws.Cells[(int)dt.Rows[i][1] + 3, 3 + 2 * j] = dt.Rows[i][0];
            }


            //4
//            DiscountGemelModelFull_1.TotalScore as ts1,DiscountGemelModelFull_1.TotalScoreNew as tsnew1,
            Query = @"SELECT     drv.Fund_id, DiscountGemelModelFull_2.Name_short, DiscountGemelModelFull_2.ManagerName, 
DiscountGemelModelFull_2.RiskGroupFinal, ISNULL(DiscountGemelModelFull_1.Smiles, 0)   AS sm1, 
ISNULL(DiscountGemelModelFull_2.Smiles, 0) AS sm2,  ISNULL(DiscountGemelModelFull_2.Smiles, 0) - ISNULL(DiscountGemelModelFull_1.Smiles, 0) AS diff,
                    ISNULL(DiscountGemelModelFull_2.SmilesNew, 0) AS SmilesNew,
DiscountGemelModelFull_2.TotalScore as ts2,DiscountGemelModelFull_2.TotalScoreNew as tsnew2

FROM         (SELECT DISTINCT Fund_id
                       FROM          DiscountGemelModelFull
                       WHERE      (ReportDate IN ('" + ReportDatePrev.ToString("yyyy-MM-dd") + @"', '" + ReportDate.ToString("yyyy-MM-dd") + @"'))) AS drv LEFT OUTER JOIN
                      DiscountGemelModelFull AS DiscountGemelModelFull_2 ON drv.Fund_id = DiscountGemelModelFull_2.Fund_id AND DiscountGemelModelFull_2.ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + @"' LEFT OUTER JOIN
                      DiscountGemelModelFull AS DiscountGemelModelFull_1 ON drv.Fund_id = DiscountGemelModelFull_1.Fund_id AND DiscountGemelModelFull_1.ReportDate = '" + ReportDatePrev.ToString("yyyy-MM-dd") + @"'";
            dt.Columns.Clear();
            dt = Methods.FillTable(Query);
            rowNum = dt.Rows.Count;
            colNum = dt.Columns.Count;
            object[,] rowData4 = new object[rowNum, colNum];
            for (int i = 0; i < dt.Rows.Count; i++)
                for (int j = 0; j < dt.Columns.Count; j++) rowData4[i, j] = dt.Rows[i][j];

            ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[4];
            ws.Cells[2, 5] = "StarPercentile " + ReportDatePrev.ToString("yyyy-MM-dd");
            ws.Cells[2, 6] = "StarPercentile " + ReportDate.ToString("yyyy-MM-dd");

            c2 = (XLS.Range)ws.Cells[3, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData4);
            // 5 bank rank
            ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[5];
            CreateBankRank(ReportDate, ws);

            //6 Bituah
            //            Query = @"SELECT     Fund_id, name_short,
            //                          (SELECT     ISNULL(SUM(SMH.Percentage), 0) AS Expr1
            //                            FROM          dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH INNER JOIN
            //                                                   SegmentDiscountAlex AS SD ON SMH.Segment_id = SD.Segment_id
            //                            WHERE      (SMH.Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (SMH.Fund_id = FL.Fund_id) AND (SD.Classification = 'A') AND (SD.Segmenet_base = 9)) AS PercentA,
            //                          (SELECT     ISNULL(SUM(SMH.Percentage), 0) AS Expr1
            //                            FROM          dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH INNER JOIN
            //                                                   SegmentDiscountAlex AS SD ON SMH.Segment_id = SD.Segment_id
            //                            WHERE      (SMH.Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (SMH.Fund_id = FL.Fund_id) AND (SD.Classification = 'B') AND (SD.Segmenet_base = 9)) AS PercentB,
            //                          (SELECT     ISNULL(SUM(SMH.Percentage), 0) AS Expr1
            //                            FROM          dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH INNER JOIN
            //                                                   SegmentDiscountAlex AS SD ON SMH.Segment_id = SD.Segment_id
            //                            WHERE      (SMH.Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (SMH.Fund_id = FL.Fund_id) AND (SD.Classification = 'C') AND (SD.Segmenet_base = 9)) AS PercentC,
            //                          (SELECT     ISNULL(SUM(SMH.Percentage), 0) AS Expr1
            //                            FROM          dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH INNER JOIN
            //                                                   SegmentDiscountAlex AS SD ON SMH.Segment_id = SD.Segment_id
            //                            WHERE      (SMH.Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (SMH.Fund_id = FL.Fund_id) AND (SD.Classification = 'D') AND (SD.Segmenet_base = 9)) AS PercentD,
            //                          (SELECT     isnull(SUM(SMH.Percentage),0) AS Expr1
            //                            FROM           dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH INNER JOIN
            //                                                   SegmentDiscountAlex AS SD ON SMH.Segment_id = SD.Segment_id
            //                            WHERE      (SMH.Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (SMH.Fund_id = FL.Fund_id) AND (SD.E = 'E') AND (SD.Segmenet_base = 9)) AS PercentE
            //                   , dbInsurance.dbo.getYieldYearsAverage(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 2)
            //                   , dbInsurance.dbo.getYieldYearsAverage(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3)
            //FROM         dbInsurance.dbo.MofInsuranceFundList AS FL
            //WHERE     (isExist = 1)";

            //            Query = @"SELECT     Fund_id_mof, name_short, Fund_subtype_id, Fund_subtype_name, PercentA, PercentB, PercentC, PercentD, PercentE, EquityExposure, PercentC + PercentD AS percentCD, 
            //                      PercentC + PercentE + EquityExposure AS ECEq, CASE WHEN PercentD > EquityExposure THEN PercentC + percentd ELSE PercentC + PercentE + EquityExposure END AS ChosenRisk, Yield2Years, 
            //                      Yield3Years
            //FROM         (SELECT     Fund_id_mof, name_short, 71 AS Fund_subtype_id, 'ביטוח' AS Fund_subtype_name,
            //                                                  (SELECT     ISNULL(SUM(Percentage), 0) AS Expr1
            //                                                    FROM          dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH
            //                                                    WHERE      (Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (Fund_id = FL.Fund_id) AND (Segment_id = 33)) AS EquityExposure,
            //                                                  (SELECT     ISNULL(SUM(SMH.Percentage), 0) AS Expr1
            //                                                    FROM          dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH INNER JOIN
            //                                                                           SegmentDiscountAlex AS SD ON SMH.Segment_id = SD.Segment_id
            //                                                    WHERE      (SMH.Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (SMH.Fund_id = FL.Fund_id) AND (SD.Classification = 'A') AND (SD.Segmenet_base = 9)) AS PercentA,
            //                                                  (SELECT     ISNULL(SUM(SMH.Percentage), 0) AS Expr1
            //                                                    FROM          dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH INNER JOIN
            //                                                                           SegmentDiscountAlex AS SD ON SMH.Segment_id = SD.Segment_id
            //                                                    WHERE      (SMH.Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (SMH.Fund_id = FL.Fund_id) AND (SD.Classification = 'B') AND (SD.Segmenet_base = 9)) AS PercentB,
            //                                                  (SELECT     ISNULL(SUM(SMH.Percentage), 0) AS Expr1
            //                                                    FROM          dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH INNER JOIN
            //                                                                           SegmentDiscountAlex AS SD ON SMH.Segment_id = SD.Segment_id
            //                                                    WHERE      (SMH.Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (SMH.Fund_id = FL.Fund_id) AND (SD.Classification = 'C') AND (SD.Segmenet_base = 9)) AS PercentC,
            //                                                  (SELECT     ISNULL(SUM(SMH.Percentage), 0) AS Expr1
            //                                                    FROM          dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH INNER JOIN
            //                                                                           SegmentDiscountAlex AS SD ON SMH.Segment_id = SD.Segment_id
            //                                                    WHERE      (SMH.Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (SMH.Fund_id = FL.Fund_id) AND (SD.Classification = 'D') AND (SD.Segmenet_base = 9)) AS PercentD,
            //                                                  (SELECT     ISNULL(SUM(SMH.Percentage), 0) AS Expr1
            //                                                    FROM          dbInsurance.dbo.InsuranceSegmentPortfolioMonthlyHistory AS SMH INNER JOIN
            //                                                                           SegmentDiscountAlex AS SD ON SMH.Segment_id = SD.Segment_id
            //                                                    WHERE      (SMH.Report_Date = '" + ReportDate.ToString("yyyy-MM-dd") + @"') AND (SMH.Fund_id = FL.Fund_id) AND (SD.E = 'E') AND (SD.Segmenet_base = 9)) AS PercentE, 
            //                                              dbInsurance.dbo.getYieldYearsAverage(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 2) AS Yield2Years, dbInsurance.dbo.getYieldYearsAverage(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) AS Yield3Years
            //                       FROM          dbInsurance.dbo.MofInsuranceFundList AS FL
            //                       WHERE      (isExist = 1)) AS drv";
            Query = @"SELECT     Fund_id, Name_short, Fund_subtype_id, Fund_subtype_name, RiskGroupFinal, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, EquityExposure, PercentCD, PercentECEq, 
                      RiskFloat as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation,  Yield2Years, Yield3Years, YieldYear
FROM         DiscountBituahModel where ReportDate='" + ReportDate.ToString("yyyy-MM-dd") + @"'";
            // dt.Columns.Clear();
            DataTable dtb1 = Methods.FillTable(Query);
            dtb1.TableName = "BituahModel";
            DataSet ds = new DataSet();
            ds.Tables.Add(dtg1);
            ds.Tables.Add(dtb1);
          ds.WriteXml(basePath + @"\Data\FundsModel" + ReportDate.ToString("MMyyyy") + ".xml");
        //   ds.WriteXml(basePath + @"\Data\FundsModel" + ReportDate.ToString("MMyyyy") + ".xml", 0);
            //  dtb1.WriteXml(basePath + @"\Data\BituahFunds.xml");
            Query = @"SELECT     Fund_id, Name_short, Fund_subtype_id, Fund_subtype_name, RiskGroupFinal, ReportDate, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, EquityExposure, PercentCD, PercentECEq, 
                      RiskFloat as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation,  Yield2Years, Yield3Years, YieldYear
FROM         DiscountBituahModel where ReportDate='" + ReportDate.ToString("yyyy-MM-dd") + @"'";
            // dt.Columns.Clear();
            DataTable dtb = Methods.FillTable(Query);
            rowNum = dtb.Rows.Count;
            colNum = dtb.Columns.Count;
            object[,] rowData6 = new object[rowNum, colNum];
            for (int i = 0; i < dtb.Rows.Count; i++)
                for (int j = 0; j < dtb.Columns.Count; j++) rowData6[i, j] = dtb.Rows[i][j];

            ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[6];

            c2 = (XLS.Range)ws.Cells[2, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData6);

            Query = @"SELECT     Fund_id, ReportDate, CurrencyViolation , RiskFloat AS ChosenRisk, RiskGroup, RiskGroupFinal
FROM         DiscountGemelModelFull
WHERE     (ReportDate > '" + ReportDate.AddDays(1).AddMonths(-5).ToString("yyyy-MM-dd") + @"')
ORDER BY Fund_id, ReportDate";
            // dt.Columns.Clear();
            DataTable dtH = Methods.FillTable(Query);
            rowNum = dtH.Rows.Count;
            colNum = dtH.Columns.Count;
            object[,] rowData9 = new object[rowNum, colNum];
            for (int i = 0; i < dtH.Rows.Count; i++)
                for (int j = 0; j < dtH.Columns.Count; j++) rowData9[i, j] = dtH.Rows[i][j];

            ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[9];
            for (int i = 0; i < dtH.Columns.Count; i++)
            {
                ws.Cells[1, i + 1] = dtH.Columns[i].ColumnName;
            }

            c2 = (XLS.Range)ws.Cells[2, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData9);


            excelApp.DisplayAlerts = false;
            excelApp.Workbooks[1].Save();
            //excelApp.Workbooks[1].SaveAs(basePath + @"\Data\GemelFunds.csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);
            excelApp.Workbooks.Close();
            excelApp.Quit();
            excelApp = null;

        }

        private void BtnSmiles_Click(object sender, RoutedEventArgs e)
        {
            DateTime ReportDate = new DateTime(2020, 12, 31);
            string basePath = System.IO.Directory.GetCurrentDirectory();
            //      string basePath = ConfigurationManager.AppSettings["dataDirectory"].ToString();
            File.Copy(basePath + @"\Data\GemelModelTmpl.xlsx", basePath + @"\Data\GemelModel" + ReportDate.ToString("MMyyyy") + ".xlsx", true);
            var excelApp = new XLS.Application();
            excelApp.Workbooks.Open(basePath + @"\Data\GemelModel" + ReportDate.ToString("MMyyyy") + ".xlsx");
            // Make the object visible.
            excelApp.Visible = true;
            XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[5];

            CreateBankRank(ReportDate, ws);
        }

        private static void CreateBankRank(DateTime ReportDate, XLS._Worksheet ws)
        {
            XLS.Range c2;
            string Query = @"SELECT DISTINCT ReportDate, 1 as orderDates
FROM         DiscountGemelBankSmiles
WHERE     (ReportDate BETWEEN '" + ReportDate.AddDays(10).AddMonths(-18).ToString("yyyy-MM-dd") +
@"' AND '" + ReportDate.AddDays(10).ToString("yyyy-MM-dd") + @"')
ORDER BY ReportDate";

            DataTable dtDates = Methods.FillTable(Query);
            for (int i = 0; i < dtDates.Rows.Count; i++) dtDates.Rows[i][1] = i;
            Dictionary<DateTime, int> dcDates = dtDates.AsEnumerable().ToDictionary<DataRow, DateTime, int>(row => row.Field<DateTime>(0), row => row.Field<int>(1));



            for (int i = 0; i < dtDates.Rows.Count; i++) ws.Cells[2, 3 + i] = Convert.ToDateTime(dtDates.Rows[i][0]).ToString("yyyy-MM");
            Query = @"SELECT DISTINCT DiscountGemelBankSmiles.FundId, ProvidentFundList.Name_short, 1 as orderFund
FROM         DiscountGemelBankSmiles INNER JOIN
                      ProvidentFundList ON DiscountGemelBankSmiles.FundId = ProvidentFundList.Fund_id
WHERE     (DiscountGemelBankSmiles.ReportDate BETWEEN '" + ReportDate.AddDays(10).AddMonths(-18).ToString("yyyy-MM-dd") +
@"' AND '" + ReportDate.AddDays(10).ToString("yyyy-MM-dd") + @"')
ORDER BY DiscountGemelBankSmiles.FundId";
            DataTable dtFunds = Methods.FillTable(Query);
            for (int i = 0; i < dtFunds.Rows.Count; i++) dtFunds.Rows[i][2] = i;
            Dictionary<int, int> dcFunds = dtFunds.AsEnumerable().ToDictionary<DataRow, int, int>(row => row.Field<int>(0), row => row.Field<int>(2));



            int rowNum = dtFunds.Rows.Count;
            int colNum = 2 + dtDates.Rows.Count;
            object[,] rowData = new object[rowNum, colNum];
            for (int i = 0; i < dtFunds.Rows.Count; i++)
                for (int j = 0; j < dtFunds.Columns.Count - 1; j++) rowData[i, j] = dtFunds.Rows[i][j];
            Query = @"SELECT     ReportDate, FundId, Smiles
FROM         DiscountGemelBankSmiles
WHERE     (ReportDate BETWEEN '" + ReportDate.AddDays(10).AddMonths(-18).ToString("yyyy-MM-dd") +
@"' AND '" + ReportDate.AddDays(10).ToString("yyyy-MM-dd") + @"') AND (Smiles IS NOT NULL)
ORDER BY FundId, ReportDate";
            DataTable dtSmiles = Methods.FillTable(Query);
            int curD = 0, curF = 0;
            for (int i = 0; i < dtSmiles.Rows.Count; i++)
            {
                curD = dcDates[Convert.ToDateTime(dtSmiles.Rows[i][0])];
                curF = dcFunds[(int)dtSmiles.Rows[i][1]];
                rowData[curF, 2 + curD] = dtSmiles.Rows[i][2];
            }

            c2 = (XLS.Range)ws.Cells[3, 1];
            //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData);
        }

        private void BtnFMRmodel_Click(object sender, RoutedEventArgs e)
        {
            DateTime stDatePrev;
            DateTime endDatePrev;
            MakeModelFmr(out stDatePrev,out endDatePrev);
            lblMsg.Content = "End FMR Model";

        }
        private void MakeModelFmr(out DateTime stDatePrev, out DateTime endDatePrev)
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
            stDatePrev = endDate.AddYears(-1).AddDays(-1);
            endDatePrev = endDate.AddDays(-1);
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

        }

        private void MakeModelFmrLastDay(out DateTime stDatePrev, out DateTime endDatePrev)
        {

            //            DateTime ReportDate = new DateTime(2019, 10, 2);
//            string Query = "exec dbDiscountModel.dbo.UpdateFMRLastDayEtf2Test";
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
          //  if (ReportDate.Month == 1) endDate = endDate.AddYears(-1);
            stDatePrev = endDate.AddYears(-1).AddDays(-1);
            endDatePrev = endDate.AddDays(-1);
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

        }

        private void BtnMakeExcelFRM_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                DateTime stDatePrev;
                DateTime endDatePrev;
                MakeModelFmr(out stDatePrev, out endDatePrev);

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
                Query = @"SELECT     ML.FundID, ML.FundName, ML.ShortHebrewName, CONVERT(nvarchar(10), ML.DateLaunch,23) as DateLaunch, CONVERT(nvarchar(10),ISNULL(YZ.report_date, ML.DateLastYieldZero),23) as DateLastYieldZero,
    case when (SELECT     TOP (1) DateCloseAnnounced FROM dbMutualFund.dbo.FundList WHERE     (fund_id =ML.FundID) AND (DateCloseAnnounced > '" + ReportDate.ToString("yyyy-MM-dd") + @"')) is null then '0' else '1' end as LiquidationOrMerging,
                        ML.FundType,PC.Category1ID,  PC.Category1Name as Category1, PC.Category2ID, PC.Category2Name as Category2, PC.Category3ID, PC.Category3Name as Category3, ML.GroupID, 
                ML.GroupName, ML.NumberInGroup, ML.ExposureShares, ML.ExposureForeign, TES.description as ExposureSharesDescription, TEF.description as ExposureForeignDescription, ML.OsafaFee, 
                    ML.ManagerFee, 
                        ML.DistributionFee, ML.IsTracking, ML.MinufMakor,ML.MinufMakorRatio,ML.HasifaHafuhaMakor, ML.WatchFund, ML.ForeignCurrency, ML.FundKosher, ML.FundTaxFree, 
ML.ManagerID, ML.ManagerName, ML.TaxID, TG.group_name_hebrew, ML.F131TaxCurrency,ML.UnlimitedFundInForeignSec, ML.dividend_payment_type, 
ML.DividendPolicy, '" + SendDate.ToString("yyyy-MM-dd") + @"' as CurrentDate, CONVERT(nvarchar(10),ML.ModelDate,23) as ModelDate, ML.TotalAssetModel,
ML.IsHosting, ML.ExternalManagerID, 
                      ML.ExternalManagerName, ML.trustee_id, ML.trustee_name, ML.TrusteeFee,
                        ML.FundRedemptionCreationFee,
                       ML.MER,ML.VarFee,ML.FeeFromBase,ML.FinishAdjFundAssets,ML.price_ask, ML.price_offer, ML.FundYieldYear, ML.GroupYieldYear, ML.FundYieldLastDay, ML.GroupYieldLastDay, ML.FundYieldMonth, ML.GroupYieldMonth, ML.FundYield52, ML.FundStDev52, ML.FundSharp52, ML.FundYield104, ML.FundStDev104, ML.FundSharp104, 
                        ML.FundYield156, ML.FundStDev156, ML.FundSharp156, ML.FundYield260, ML.FundStDev260, ML.FundSharp260,
                    ML.FundYieldPreviousYear, ML.FundStDevPreviousYear, ML.FundSharpPreviousYear, ML.FundYieldGroup52, ML.FundStDevGroup52, 
                      ML.FundSharpGroup52, ML.FundYieldGroup104, ML.FundStDevGroup104, ML.FundSharpGroup104, ML.FundYieldGroup156, ML.FundStDevGroup156, ML.FundSharpGroup156, 
                      ML.FundYieldGroupPreviousYear, ML.FundStDevGroupPreviousYear, ML.FundSharpGroupPreviousYear,ML.FundPriceMax52, FundPriceMin52,
                      ML.UnderAvg2Year, ML.UnderZero2Year, ML.TotalAssets_0, ML.TotalAssets_1, 
                      ML.TotalAssets_2, ML.TotalAssets_3, ML.TotalAssets_4, ML.TotalAssets_5, ML.TotalAssets_6, ML.TotalAssets_7, ML.TotalAssets_8, ML.TotalAssets_9, ML.TotalAssets_10, ML.TotalAssets_11, 
                      ML.Creations_0, ML.Creations_1, ML.Creations_2, ML.Creations_3, ML.Creations_4, ML.Creations_5, ML.Creations_6, ML.Creations_7, ML.Creations_8, ML.Creations_9, ML.Creations_10, 
                      ML.Creations_11, ML.Redemptions_0, ML.Redemptions_1, ML.Redemptions_2, ML.Redemptions_3, ML.Redemptions_4, ML.Redemptions_5, ML.Redemptions_6, ML.Redemptions_7, 
                      ML.Redemptions_8, ML.Redemptions_9, ML.Redemptions_10, ML.Redemptions_11, ML.name_english, ML.ShortEnglishName,
                    ML.manager_name_english, ML.trustee_name_english, TG.group_name_english as tax_name_english, ML.DividendPolicyEnglish,
                ML.external_manager_name_english, ML.work_days 
FROM         dbDiscountModel.dbo.FundModelListFMR AS ML   inner join 
dbMutualFund.dbo.tblPolicyCategory as PC on ML.GroupID = PC.GroupID inner join
dbMutualFund.dbo.tblTaxGroup as TG on ML.TaxID = TG. tax_group_id inner join
dbMutualFund.dbo.tblExposure as TES on  ML.ExposureShares = TES.exposure_id  inner join
dbMutualFund.dbo.tblExposure as TEF on ML.ExposureForeign = TEF.exposure_currency
outer apply (SELECT  top (1)   report_date
FROM         dbMutualFund.dbo.FundPolicyHistory
WHERE     (report_date > '" + ReportDate.ToString("yyyy-MM-dd") + "') AND (yield_to_zero = 1) AND (fund_id = ML.FundID) order by report_date desc) YZ";
                // + " where ML.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close > '" + ReportDate.ToString("yyyy-MM-dd") + "'))";
                DataTable dt = Methods.FillTable(Query);
                dt.TableName = "FMRModel";
                string basePath = System.IO.Directory.GetCurrentDirectory();
                ClearFolder(basePath + @"\Data\FMR\");
                //    convertTableToTxtData(dt, basePath + @"\Data\FMRModel" + TodayDate.ToString("yyyyMMdd") + ".csv");
                for (int i = 0; i < dt.Rows.Count; i++)
                    for (int j = 0; j < dt.Columns.Count; j++)
                    {
                        string colType = dt.Columns[j].DataType.ToString().Substring(7);
                        if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = 0;
                        else if ((colType == "String") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = "";

                    }
                dt.WriteXml(basePath + @"\Data\FMR\FMRModel" + TodayDate.ToString("yyyyMMdd") + ".xml");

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
                File.Copy(basePath + @"\Data\FMRTmpl.xlsx", basePath + @"\Data\FMR\FMR" + TodayDate.ToString("yyyyMMdd") + ".xlsx", true);
                var excelApp = new XLS.Application();
                excelApp.Workbooks.Open(basePath + @"\Data\FMR\FMR" + TodayDate.ToString("yyyyMMdd") + ".xlsx");
                // Make the object visible.
                excelApp.Visible = true;
                XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[1];
                string PrevYearRange = stDatePrev.AddDays(1).ToString("dd/MM/yy") + "-" + endDatePrev.ToString("dd/MM/yy");
                ws.Cells[1, 68] = "תשואה של השנה הקודמת(" + PrevYearRange + ")";
                ws.Cells[1, 69] = "סטיית תקן של השנה הקודמת(" + PrevYearRange + ")";
                ws.Cells[1, 70] = "שארפ של השנה הקודמת(" + PrevYearRange + ")";

                ws.Cells[1, 80] = "תשואה של הקבוצה בשנה הקודמת(" + PrevYearRange + ")";
                ws.Cells[1, 81] = "סטיית תקן של הקבוצה בשנה הקודמת(" + PrevYearRange + ")";
                ws.Cells[1, 82] = "שארפ של הקבוצה בשנה הקודמת(" + PrevYearRange + ")";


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
    " where Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close < '" + ReportDate.ToString("yyyy-MM-dd") + "'))";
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
                dt.WriteXml(basePath + @"\Data\FMR\FMRPolicy" + TodayDate.ToString("yyyyMMdd") + ".xml");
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
                //            Query = @"SELECT     FundID, CONVERT(nvarchar(10),HLD.Report_date,23) as Report_date, HLD.Asset_number, HLD.Full_Asset_Name, HLD.Monetary
                //FROM        dbDisCountModel.dbo.FundModelListFMR AS FL outer apply (SELECT     TOP (10) Report_date, Asset_number, Full_Asset_Name, Monetary
                //FROM       dbHolding.dbo.RwMutualMonthFundDataMagna
                //WHERE     (Asset_Code < 200) AND (Fund_id = FL.FundID) AND (YEAR(Report_date) = " + ReportDate.AddMonths(-3).Year + ") AND (MONTH(Report_date) = " + ReportDate.AddMonths(-3).Month + @")
                //ORDER BY Monetary DESC) HLD" +
                //" where FL.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close > '" + ReportDate.ToString("yyyy-MM-dd") + "'))";
                Query = @"SELECT     FundID, CONVERT(nvarchar(10),HLD.Report_date,23) as Report_date, HLD.Asset_number, HLD.Full_Asset_Name, HLD.Monetary, 
         HLD.Quantity, HLD.Price, HLD.AssetCodeName
FROM        dbDisCountModel.dbo.FundModelListFMR AS FL outer apply (SELECT     FD.Report_date, FD.Asset_number, FD.Full_Asset_Name, FD.Monetary, 
        AC.AssetCodeName, FD.Quantity, FD.Price
FROM         dbHolding.dbo.RwMutualMonthFundDataMagna AS FD INNER JOIN
                      dbHolding.dbo.tblAssetCode42021 AS AC ON FD.Asset_Code = AC.AssetCode
WHERE     (FD.Asset_Code < 200) AND (FD.Fund_id = FL.FundID) AND (YEAR(FD.Report_date) = " + ReportDate.AddMonths(-3).Year + ") AND (MONTH(FD.Report_date) = " + ReportDate.AddMonths(-3).Month + @")
) HLD" +
     " where FL.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close < '" + ReportDate.ToString("yyyy-MM-dd") + "'))";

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
                dt.WriteXml(basePath + @"\Data\FMR\FMRHoldings" + TodayDate.ToString("yyyyMMdd") + ".xml");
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
                Query = @"SELECT RH.FundID, CONVERT(nvarchar(10),RH.ReportDate,23) as ReportDate, 
        case when YZ.report_date is null then RH.StarPercentile else 0 end as StarPercentile, 
        dbMutualFund.dbo.getFundFeeChangeIndex(RH.FundID, '2018-1-1') as FeeChange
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
                dt.WriteXml(basePath + @"\Data\FMR\FMRRating" + TodayDate.ToString("yyyyMMdd") + ".xml");
                rowNum = dt.Rows.Count;
                colNum = dt.Columns.Count;
                object[,] rowDataR = new object[rowNum, colNum];
                for (int i = 0; i < dt.Rows.Count; i++)
                    for (int j = 0; j < dt.Columns.Count; j++) rowDataR[i, j] = dt.Rows[i][j];

                ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[4];
                for (int i = 0; i < dt.Columns.Count; i++) ws.Cells[2, i + 1] = dt.Columns[i].ColumnName;
                c2 = (XLS.Range)ws.Cells[3, 1];
                //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
                if (rowNum > 0)
                {
                    c2 = c2.get_Resize(rowNum, colNum);
                    c2.set_Value(Type.Missing, rowDataR);
                }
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
FROM         dbDiscountModel.dbo.FundModelListFMR AS ML   ";
//                " where ML.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close > '" + ReportDate.ToString("yyyy-MM-dd") + "'))";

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
                dt.WriteXml(basePath + @"\Data\FMR\FMRYields" + TodayDate.ToString("yyyyMMdd") + ".xml");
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
                string zipPath = basePath + @"\Data\FMR" + TodayDate.ToString("yyyyMMdd") + ".zip";
                if (File.Exists(zipPath)) File.Delete(zipPath);
                ZipFile.CreateFromDirectory(basePath + @"\Data\FMR\", zipPath);
                lblMsg.Content = "End Make Excel";
            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }
        private void ClearFolder(string dirPath)
        {
            string[] filePaths = Directory.GetFiles(dirPath);
            foreach (string filePath in filePaths)
                File.Delete(filePath);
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

        private void btnUpdate_Click(object sender, RoutedEventArgs e)
        {
            //    string Query= "exec UpdateDiscountGemelModel '" + ReportDate
        }

        private void btnTest_Click(object sender, RoutedEventArgs e)
        {
            DataSet ds = new DataSet();
            string basePath = System.IO.Directory.GetCurrentDirectory();
            DateTime ReportDate = new DateTime(2020,8, 31);
            try
            {
                ds.ReadXml(basePath + @"\Data\FundsModel" + ReportDate.ToString("MMyyyy") + ".xml", 0);
                // ds.ReadXml(basePath + @"\Data\FundsModel" + ReportDate.ToString("MMyyyy") + ".xml", XmlReadMode.ReadSchema);
            }
            catch (Exception ex)
            {
                int aaa = 0;
            }
        }

        private void btnCalculator_Click(object sender, RoutedEventArgs e)
        {
            DateTime ReportDate = new DateTime(2020,8, 31);
            string Query = "select top (1) ReportDate from DiscountGemelModelFull " +
                "where ReportDate<'" + ReportDate.AddDays(-10).ToString("yyyy-MM-dd") + "' order by ReportDate desc";
            DateTime ReportDatePrev = Methods.GetDate(Query);
            //isnull((select top (1) ManagerFee_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc), Manager_Fee) as
            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
    TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, 
                      case when smiles=0 then 0 else 1 end as Medurag
, Keren_id, name_hebrew, ReportDate, Total_assets, TotalAssetsYearAgo, Fund_start_date, ManagerFeeAsset,
isnull((select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
     order by ReportDate desc), ManagerFeeAsset) as FeeNeto
, Management_id, YieldYear, Yield2Year, dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) Yield3Year1, Yield3YearM, Yield5YearM, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, 
                      EquityExposure, PercentCD, PercentECEqEx, case when PercentD > EquityExposure then  PercentCD else
	 PercentC + PercentE + EquityExposure end as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation, 
Manager_Fee, ManagerFeeWeight, Manager_FeeAdj, 
                      case when smiles=0 then null else ManagerFeeScore end as ManagerFeeScore, ServMof, ServiceMofWeight, ServMofAdj, case when smiles=0 then null else ServiceMofScore end as ServiceMofScore, Yield3Year, Yield3YearsWeight, Yield3YearAdj, case when smiles=0 then null else Yield3YearScore end as Yield3YearScore, 
                      Sharp3Year, Sharp3YearsWeight, Sharp3YearAdj, case when smiles=0 then null else Sharp3YearScore end AS Sharp3YearScore, StDev3Year, StDev3YearsWeight, StDev3YearAdj, case when smiles=0 then null else StDev3YearScore end as StDev3YearScore, SV3Year, NegativeYiels3YearsWeight, SV3YearAdj, 
                      case when smiles=0 then null else SV3YearScore end as SV3YearScore, Yield5Year, Yield5YearsWeight, Yield5YearAdj, case when smiles=0 then null else Yield5YearScore end as Yield5YearScore, Sharp5Year, Sharp5YearsWeight, Sharp5YearAdj, case when smiles=0 then null else Sharp5YearScore end as Sharp5YearScore, StDev5Year, StDev5YearsWeight, 
                      StDev5YearAdj, case when smiles=0 then null else StDev5YearScore end as StDev5YearScore, 
    SV5Year, NegativeYiels5YearsWeight, SV5YearAdj, case when smiles=0 then null else SV5YearScore end as SV5YearScore, 
    ConsistencyIndex, ConsistencyIndexWeight, ConsistencyIndexAdj, case when smiles=0 then null else ConsistencyIndexScore end as ConsistencyIndexScore
FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "' and fund_subtype_id in (10,30) order by fund_subtype_id, RiskGroupFinal, Medurag, TotalScore";
            DataTable dtg = Methods.FillTable(Query);
            string basePath = System.IO.Directory.GetCurrentDirectory();
            // dtg.WriteXml(basePath + @"\Data\GemelModel" + ReportDate.ToString("MMyyyy") + ".xml");
            int rowNum = dtg.Rows.Count;
            int colNum = dtg.Columns.Count;
            object[,] rowData = new object[rowNum, colNum];
            for (int i = 0; i < dtg.Rows.Count; i++)
                for (int j = 0; j < dtg.Columns.Count; j++) rowData[i, j] = dtg.Rows[i][j];
            //int rowNum = dtg.Rows.Count+1;
            //int colNum = dtg.Columns.Count;
            //object[,] rowData = new object[rowNum, colNum];
            //for (int j = 0; j < dtg.Columns.Count; j++) rowData[0, j] = dtg.Rows[0][j];
            //for (int i = 0; i < dtg.Rows.Count; i++)
            //    for (int j = 0; j < dtg.Columns.Count; j++) rowData[i+1, j] = dtg.Rows[i][j];

            //      string basePath = ConfigurationManager.AppSettings["dataDirectory"].ToString();
            File.Copy(basePath + @"\Data\GemelModelTmpl.xlsx", basePath + @"\Data\FundsModelCalc" + ReportDate.ToString("MMyyyy") + ".xlsx", true);
            var excelApp = new XLS.Application();
            excelApp.Workbooks.Open(basePath + @"\Data\FundsModelCalc" + ReportDate.ToString("MMyyyy") + ".xlsx");
            // Make the object visible.
            excelApp.Visible = true;
            XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[1];

            XLS.Range c2;
            c2 = (XLS.Range)ws.Cells[2, 1];
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData);


            c2 = (XLS.Range)ws.Cells[1, 45];
            c2 = c2.get_Resize(rowNum + 1, 65);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            for (int i = 1; i <= 60; i++) ws.Cells[1, 44 + i] = "Ym" + i;
            for (int i = 1; i <= 5; i++) ws.Cells[1, 104 + i] = "YY" + i;
            //  object[,] yieldData = new object[rowNum, 60];
            DateTime startDate = ReportDate;
            DateTime endDate = ReportDate.AddDays(1).AddMonths(-59).AddDays(-1);
            DataTable dtY;

            c2 = (XLS.Range)ws.Cells[1, 8];
            c2 = c2.get_Resize(rowNum + 1, 2);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            ws.Cells[1, 8] = "ציון תקן סופי חדש";
            ws.Cells[1, 9] = "חיוכים חדשים";
            string sug = "", riskGroup = "", isRanked = "";
            string sugPrev = "", riskGroupPrev = "", isRankedPrev = "";
            int stRow = 0, enRow = 0;
            bool isGroup = false;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                string fundId = dtg.Rows[i]["Fund_id"].ToString();
                Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistory
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                dtY = Methods.FillTable(Query);
                for (int j = 0; j < dtY.Rows.Count; j++)
                {
                    DateTime curDate = Convert.ToDateTime(dtY.Rows[j][0]);
                    if (curDate.Month != startDate.AddDays(-15).AddMonths(-j).Month) break;
                    //  yieldData[i, j] = dtY.Rows[j][1];
                    if (!Convert.IsDBNull(dtY.Rows[j][1]))
                        ws.Cells[i + 2, 47 + j].FormulaR1C1 = "=1.0+ " + dtY.Rows[j][1].ToString() + "/100.0-(((1.0 + RC[-" + (j + 29) + "]/100.0)^(1/12))-1.0)";
                }
                // if (dtY.Rows.Count < 60) ws.Cells[i + 2, 47 + dtY.Rows.Count+1] = 0.0;
                ws.Cells[i + 2, 47 + 60].FormulaR1C1 = "=PRODUCT(RC[-60]:RC[-49])";
                ws.Cells[i + 2, 47 + 61].FormulaR1C1 = "=PRODUCT(RC[-49]:RC[-38])";
                ws.Cells[i + 2, 47 + 62].FormulaR1C1 = "=PRODUCT(RC[-38]:RC[-27])";
                ws.Cells[i + 2, 47 + 63].FormulaR1C1 = "=PRODUCT(RC[-27]:RC[-16])";
                ws.Cells[i + 2, 47 + 64].FormulaR1C1 = "=PRODUCT(RC[-16]:RC[-5])";
                //Yield
                ws.Cells[i + 2, 47 + 64 + 1].FormulaR1C1 = "=(PRODUCT(RC[-5]:RC[-3])^(1.0/3.0)-1.0)*100.0";
                ws.Cells[i + 2, 47 + 64 + 17].FormulaR1C1 = "=(PRODUCT(RC[-21]:RC[-17])^(1.0/5.0)-1.0)*100.0";
                ////stdev
                //ws.Cells[i + 2, 45 + 64 + 9].FormulaR1C1 = "=STDEV(RC[-73]:RC[-37])*100.0";
                //ws.Cells[i + 2, 45 + 64 + 25].FormulaR1C1 = "=STDEV(RC[-89]:RC[-30])*100.0";

                ////Sharp
                //DateTime endDate3 = ReportDate.AddDays(1).AddMonths(-36).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //double indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 5].FormulaR1C1 = "=((PRODUCT(RC[-9]:RC[-7])-1.0)*100.0 -" +indYield+")/RC[4]";
                //endDate3 = ReportDate.AddDays(1).AddMonths(-60).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 21].FormulaR1C1 = "=((PRODUCT(RC[-25]:RC[-21])-1.0)*100.0 -" + indYield + ")/RC[4]";


                dtY.Columns.Clear();
                sug = dtg.Rows[i]["Fund_subtype_id"].ToString();
                riskGroup = dtg.Rows[i]["RiskGroupFinal"].ToString();
                isRanked = dtg.Rows[i]["Medurag"].ToString();
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && !isGroup)
                {
                    stRow = i;
                    if (isRanked == "1")
                    {
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }

                }
                else
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && isGroup)
                {
                    enRow = i - 1;
                    //assigning average for 5 years
                    bool isBlank = false;
                    bool isBlankPrev = false;
                    string prodForm = "";
                    string prodFormP = "";
                    for (int j = stRow; j <= enRow; j++)
                    {
                        var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                        if (number != null)
                        {
                            isBlankPrev = false;
                            prodFormP = "DX" + (j + 2);
                            prodForm = prodFormP;
                            break;
                        }
                    }
                    for (int j = stRow + 1; j <= enRow; j++)
                    {
                        var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                        if (number != null) isBlank = false;
                        else isBlank = true;
                        if (isBlank != isBlankPrev && isBlank)
                        {
                            isBlankPrev = true;
                            if (prodFormP == "DX" + (j + 1)) prodForm += ",";
                            else prodForm += ":DX" + (j + 1) + ",";
                        }
                        else if (isBlank != isBlankPrev && !isBlank)
                        {
                            isBlankPrev = false;
                            prodFormP = "DX" + (j + 2);
                            prodForm += "DX" + (j + 2);
                        }

                    }
                    prodForm += ":DX" + (enRow + 2);
                    for (int j = stRow + 1; j <= enRow; j++)
                    {
                        var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                        if (number == null) ws.Cells[j + 2, 47 + 64 + 17].Formula = "=AVERAGE(" + prodForm + ")";
                    }
                    //calculating adjusting
                    for (int j = stRow; j <= enRow; j++)
                    {
                        string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                        string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                        ws.Cells[j + 2, 47 + 64 + 3].FormulaR1C1 = "=(RC[-2]-AVERAGE(R" + ff + "C[-2]:R" + ss + "C[-2]))/STDEVP(R" + ff + "C[-2]:R" + ss + "C[-2])";
                        ws.Cells[j + 2, 47 + 64 + 4].FormulaR1C1 = "=RC[-2]*RC[-1]";
                        ws.Cells[j + 2, 47 + 64 + 19].FormulaR1C1 = "=(RC[-2]-AVERAGE(R" + ff + "C[-2]:R" + ss + "C[-2]))/STDEVP(R" + ff + "C[-2]:R" + ss + "C[-2])";
                        ws.Cells[j + 2, 47 + 64 + 20].FormulaR1C1 = "=RC[-2]*RC[-1]";
                        ws.Cells[j + 2, 8].FormulaR1C1 = "= RC[107] + RC[111] + RC[115] + RC[119] + RC[123] + RC[127] + RC[131] + RC[135] + RC[139]";
                    }
                    for (int j = stRow; j <= enRow; j++)
                    {
                        string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                        string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                        ws.Cells[j + 2, 9].FormulaR1C1 = "= IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.2), 1, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.5), 2, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.8), 3, 4)))";
                    }
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 18];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);

                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightBlue);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 8];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGreen);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 9];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightPink);
                    if (isRanked == "1")
                    {
                        stRow = i;
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }
                    else
                    {
                        isGroup = false;
                    }

                }
            }

            //c2 = (XLS.Range)ws.Cells[2, 45];
            //c2 = c2.get_Resize(rowNum, 60);
            //c2.set_Value(Type.Missing, yieldData);


            excelApp.DisplayAlerts = false;
            excelApp.Workbooks[1].Save();
            //excelApp.Workbooks[1].SaveAs(basePath + @"\Data\GemelFunds.csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);
            excelApp.Workbooks.Close();
            excelApp.Quit();
            excelApp = null;

        }

        private void btnCalculatorSort_Click(object sender, RoutedEventArgs e)
        {
            DateTime ReportDate = new DateTime(2023, 8, 31);
            string Query = "select top (1) ReportDate from DiscountGemelModelFull " +
                "where ReportDate<'" + ReportDate.AddDays(-10).ToString("yyyy-MM-dd") + "' order by ReportDate desc";
            DateTime ReportDatePrev = Methods.GetDate(Query);
            //isnull((select top (1) ManagerFee_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc), Manager_Fee) as
            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
    TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, null as TotalScoreNew, null as SmilesNew,
                      case when smiles=0 then 0 else 1 end as Medurag
, Keren_id, name_hebrew, ReportDate, Total_assets, TotalAssetsYearAgo, Fund_start_date, ManagerFeeAsset,
isnull((select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
     order by ReportDate desc), 0) as FeeNeto
, Management_id, YieldYear, Yield2Year, dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) Yield3Year1, Yield3YearM, Yield5YearM, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, 
                      EquityExposure, PercentCD, PercentECEqEx, case when PercentD > EquityExposure then  PercentCD else
	 PercentC + PercentE + EquityExposure end as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation, 
isnull(Manager_Fee,0) as Manager_Fee, ManagerFeeWeight, Manager_FeeAdj, 
                      case when smiles=0 then null else ManagerFeeScore end as ManagerFeeScore, ServMof, ServiceMofWeight, ServMofAdj, case when smiles=0 then null else ServiceMofScore end as ServiceMofScore, Yield3Year, Yield3YearsWeight, Yield3YearAdj, case when smiles=0 then null else Yield3YearScore end as Yield3YearScore, 
                      Sharp3Year, Sharp3YearsWeight, Sharp3YearAdj, case when smiles=0 then null else Sharp3YearScore end AS Sharp3YearScore, StDev3Year, StDev3YearsWeight, StDev3YearAdj, case when smiles=0 then null else StDev3YearScore end as StDev3YearScore, SV3Year, NegativeYiels3YearsWeight, SV3YearAdj, 
                      case when smiles=0 then null else SV3YearScore end as SV3YearScore, Yield5Year, Yield5YearsWeight, Yield5YearAdj, case when smiles=0 then null else Yield5YearScore end as Yield5YearScore, Sharp5Year, Sharp5YearsWeight, Sharp5YearAdj, case when smiles=0 then null else Sharp5YearScore end as Sharp5YearScore, StDev5Year, StDev5YearsWeight, 
                      StDev5YearAdj, case when smiles=0 then null else StDev5YearScore end as StDev5YearScore, 
    SV5Year, NegativeYiels5YearsWeight, SV5YearAdj, case when smiles=0 then null else SV5YearScore end as SV5YearScore, 
    ConsistencyIndex, ConsistencyIndexWeight, ConsistencyIndexAdj, case when smiles=0 then null else ConsistencyIndexScore end as ConsistencyIndexScore
FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "' and fund_subtype_id in (10,30) order by fund_subtype_id, RiskGroupFinal, Medurag, TotalScore";
            DataTable dtg = Methods.FillTable(Query);
            string basePath = System.IO.Directory.GetCurrentDirectory();
            // dtg.WriteXml(basePath + @"\Data\GemelModel" + ReportDate.ToString("MMyyyy") + ".xml");
            int rowNum = dtg.Rows.Count;
            int colNum = dtg.Columns.Count;
            object[,] rowData = new object[rowNum, colNum];
            for (int i = 0; i < dtg.Rows.Count; i++)
                for (int j = 0; j < dtg.Columns.Count; j++) rowData[i, j] = dtg.Rows[i][j];
            //int rowNum = dtg.Rows.Count+1;
            //int colNum = dtg.Columns.Count;
            //object[,] rowData = new object[rowNum, colNum];
            //for (int j = 0; j < dtg.Columns.Count; j++) rowData[0, j] = dtg.Rows[0][j];
            //for (int i = 0; i < dtg.Rows.Count; i++)
            //    for (int j = 0; j < dtg.Columns.Count; j++) rowData[i+1, j] = dtg.Rows[i][j];

            //      string basePath = ConfigurationManager.AppSettings["dataDirectory"].ToString();
            File.Copy(basePath + @"\Data\GemelModelCalcSortTmpl.xlsx", basePath + @"\Data\FundsModelCalcSort" + ReportDate.ToString("MMyyyy") + "_Gemel.xlsx", true);
            var excelApp = new XLS.Application();
            excelApp.Workbooks.Open(basePath + @"\Data\FundsModelCalcSort" + ReportDate.ToString("MMyyyy") + "_Gemel.xlsx");
            // Make the object visible.
            excelApp.Visible = false;
            XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[1];

            XLS.Range c2;
            c2 = (XLS.Range)ws.Cells[2, 1];
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData);


            c2 = (XLS.Range)ws.Cells[1, 45];
            c2 = c2.get_Resize(rowNum + 1, 65);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            for (int i = 1; i <= 60; i++) ws.Cells[1, 44 + i] = "Ym" + i;
            for (int i = 1; i <= 5; i++) ws.Cells[1, 104 + i] = "YY" + i;
            //  object[,] yieldData = new object[rowNum, 60];
            DateTime startDate = ReportDate;
            DateTime endDate = ReportDate.AddDays(1).AddMonths(-59).AddDays(-1);
            DataTable dtY;

            //c2 = (XLS.Range)ws.Cells[1, 8];
            //c2 = c2.get_Resize(rowNum + 1, 2);
            //c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
            //        XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            //ws.Cells[1, 8] = "ציון תקן סופי חדש";
            //ws.Cells[1, 9] = "חיוכים חדשים";
            //c2 = (XLS.Range)ws.Cells[1, 8];
            //c2 = c2.get_Resize(rowNum + 1, 1);
            //c2.NumberFormat = "###0.00";
            string sug = "", riskGroup = "", isRanked = "";
            string sugPrev = "", riskGroupPrev = "", isRankedPrev = "";
            int stRow = 0, enRow = 0;
            bool isGroup = false;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                string fundId = dtg.Rows[i]["Fund_id"].ToString();
                             if (dtg.Rows[i]["Smiles"].ToString() == "0")
                    Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistory 
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                else
   Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistoryDiscount
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                dtY = Methods.FillTable(Query);
                for (int j = 0; j < dtY.Rows.Count; j++)
                {
                    DateTime curDate = Convert.ToDateTime(dtY.Rows[j][0]);
                    if (curDate.Month != startDate.AddDays(-15).AddMonths(-j).Month) break;
                    //  yieldData[i, j] = dtY.Rows[j][1];
                    if (!Convert.IsDBNull(dtY.Rows[j][1]))
                        ws.Cells[i + 2, 45 + j].FormulaR1C1 = "=1.0+ " + dtY.Rows[j][1].ToString() + "/100.0-(((1.0 + RC[-" + (j + 27) + "]/100.0)^(1/12))-1.0)";
                }
                // if (dtY.Rows.Count < 60) ws.Cells[i + 2, 47 + dtY.Rows.Count+1] = 0.0;
                ws.Cells[i + 2, 45 + 60].FormulaR1C1 = "=PRODUCT(RC[-60]:RC[-49])";
                ws.Cells[i + 2, 45 + 61].FormulaR1C1 = "=PRODUCT(RC[-49]:RC[-38])";
                ws.Cells[i + 2, 45 + 62].FormulaR1C1 = "=PRODUCT(RC[-38]:RC[-27])";
                ws.Cells[i + 2, 45 + 63].FormulaR1C1 = "=PRODUCT(RC[-27]:RC[-16])";
                ws.Cells[i + 2, 45 + 64].FormulaR1C1 = "=PRODUCT(RC[-16]:RC[-5])";
                //Yield
                ws.Cells[i + 2, 47 + 64 + 1].FormulaR1C1 = "=IF(OR(RC[-5]=0,RC[-7]=0),\"\",(PRODUCT(RC[-7]:RC[-5])^(1.0/3.0)-1.0)*100.0)";
                ws.Cells[i + 2, 47 + 64 + 17].FormulaR1C1 = "=IF(OR(RC[-19]=0,RC[-23]=0),\"\",(PRODUCT(RC[-23]:RC[-19])^(1.0/5.0)-1.0)*100.0)";
                ////stdev
                //ws.Cells[i + 2, 45 + 64 + 9].FormulaR1C1 = "=STDEV(RC[-73]:RC[-37])*100.0";
                //ws.Cells[i + 2, 45 + 64 + 25].FormulaR1C1 = "=STDEV(RC[-89]:RC[-30])*100.0";

                ////Sharp
                //DateTime endDate3 = ReportDate.AddDays(1).AddMonths(-36).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //double indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 5].FormulaR1C1 = "=((PRODUCT(RC[-9]:RC[-7])-1.0)*100.0 -" +indYield+")/RC[4]";
                //endDate3 = ReportDate.AddDays(1).AddMonths(-60).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 21].FormulaR1C1 = "=((PRODUCT(RC[-25]:RC[-21])-1.0)*100.0 -" + indYield + ")/RC[4]";


                dtY.Columns.Clear();
                sug = dtg.Rows[i]["Fund_subtype_id"].ToString();
                riskGroup = dtg.Rows[i]["RiskGroupFinal"].ToString();
                isRanked = dtg.Rows[i]["Medurag"].ToString();
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && !isGroup)
                {
                    stRow = i;
                    if (isRanked == "1")
                    {
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }

                }
                else
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && isGroup)
                {
                    enRow = i - 1;
                    //assigning average for 5 years
                    bool isBlank = false;
                    bool isBlankPrev = false;
                    //string prodForm ="";
                    //string prodFormF = "";
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                    //    if (number != null)
                    //    {
                    //        prodForm += ",DX$" + (j + 2);
                    //    }
                    //    prodFormF += ",DX$" + (j + 2);
                    //}
                    //prodForm = prodForm.Substring(1, prodForm.Length - 1);
                    //prodFormF = prodFormF.Substring(1, prodFormF.Length - 1);
                    //for (int j = stRow ; j <= enRow; j++)
                    //{
                    //    var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                    //    if (number == null) ws.Cells[j + 2, 47 + 64 + 17].Formula = "=AVERAGE(" + prodForm + ")";
                    //}
                    ////calculating adjusting
                    //string prodFormAS = prodFormF.Replace("DX", "DH");
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                    //    string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                    //    ws.Cells[j + 2, 47 + 64 + 3].FormulaArray = "=(DH" + (j + 2) + " - AVERAGE(" + prodFormAS + "))/STDEVP(" + prodFormAS + ")";
                    //    ws.Cells[j + 2, 47 + 64 + 4].FormulaR1C1 = "=RC[-2]*RC[-1]";
                    //    ws.Cells[j + 2, 47 + 64 + 19].Formula = "=(DX" + (j + 2) + " - AVERAGE(" + prodFormF + "))/STDEVP(" + prodFormF + ")";
                    //    ws.Cells[j + 2, 47 + 64 + 20].FormulaR1C1 = "=RC[-2]*RC[-1]";
                    //    ws.Cells[j + 2, 8].FormulaR1C1 = "= RC[107] + RC[111] + RC[115] + RC[119] + RC[123] + RC[127] + RC[131] + RC[135] + RC[139]";
                    //}
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                    //    string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                    //    ws.Cells[j + 2, 9].FormulaR1C1 = "= IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.2), 1, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.5), 2, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.8), 3, 4)))";
                    //}
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 18];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);

                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightBlue);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 8];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGreen);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 9];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightPink);
                    if (isRanked == "1")
                    {
                        stRow = i;
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }
                    else
                    {
                        isGroup = false;
                    }

                }
            }
            c2 = (XLS.Range)ws.Cells[1, 129];
            c2 = c2.get_Resize(rowNum + 1, 1);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            ws.Cells[1, 129] = " ";
            int lr = dtg.Rows.Count + 1;
            int i1 = 0;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                ws.Cells[i1, 47 + 64 + 3].FormulaArray = "=IF(J" + i1 + "=1,(DH" + i1 + "-AVERAGE(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 + ")*($J$2:$J$" + lr +
                    "=1),$DH$2:$DH$" + lr + ",\"\")))/STDEVP(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 +
                ")*($J$2:$J$" + lr + "=1),$DH$2:$DH$" + lr + ",\"\")),\"\")";
                ws.Cells[i1, 47 + 64 + 4].FormulaR1C1 = "=IF(RC[-1]=\"\",\"\", RC[-2]*RC[-1])"; 
                ws.Cells[i1, 47 + 64 + 18].FormulaArray = "=IF(J" + i1 + " = 1, IF(CZ" + i1 + " = \"\", AVERAGE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 +
                    ") * ($J$2:$J$" + lr + " = 1) * ($CZ$2:$CZ$" + lr + " <> \"\"),$DX$2:$DX$" + lr + ",\"\")),DX" + i1 + "),\"\")";

            }
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                ws.Cells[i1, 47 + 64 + 20].FormulaArray = "=IF(J" + i1 + "=1,IF(CZ" + i1 + "<>\"\",(DY" + i1 + "-AVERAGE(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 +
                    ")*($J$2:$J$" + lr + "=1),$DY$2:$DY$" + lr + ",\"\")))/STDEVP(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 + ")*($J$2:$J$" + lr + "=1),$DY$2:$DY$" + lr + ",\"\")),0),\"\")";
                ws.Cells[i1, 47 + 64 + 21].FormulaR1C1 = "=IF(RC[-1]=\"\",\"\",RC[-2]*RC[-1])";
                if (dtg.Rows[i]["Medurag"].ToString() == "1") ws.Cells[i1, 8].FormulaR1C1 = "=  RC[103] + RC[107] + RC[111] + RC[115] + RC[119] + RC[124] + RC[128] + RC[132] + RC[136] + RC[140]";

            }
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                if (dtg.Rows[i]["Medurag"].ToString() == "1")
                {
                    //ws.Cells[i1, 9].NumberFormat = "##0";
                   ws.Cells[i1, 9].FormulaArray = "=IF(H" + i1 + " >= PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + ",\"\"), 0.8), 4, IF(H" + i1 + " >= PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + 
                        ",\"\"), 0.5), 3, IF(H" + i1 + 
                        " >= PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + ", \"\"), 0.2), 2, 1)))";
                    ws.Cells[i1, 9].Replace("(1 = 1)", "($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1)");
                    //  ws.Cells[i1, 9].FormulaArray = "= IF(H2 < PERCENTILE(IF(($C$2:$C$442 = C2) * ($E$2:$E$442 = E2),$H$2:$H$442,\"\"), 0.5), 2, IF(H2 < PERCENTILE(IF(($C$2:$C$442 = C2) * ($E$2:$E$442 = E2) ,$H$2:$H$442,\"\"), 0.8), 3, 4))";
                    //ws.Cells[i1, 9].FormulaArray = "=IF(H" + i1 + " < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + 
                    //    " = 1),$H$2:$H$" + lr + ",\"\"), 0.2), 1, IF(H" + i1 +
                    //" < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1),$H$2:$H$" + lr + ",\"\"), 0.5), 2, IF(H" + i1 +
                    //" < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1),$H$2:$H$" + lr + ",\"\"), 0.8), 3, 4)))";

                }
            }
            //c2 = (XLS.Range)ws.Cells[2, 45];
            //c2 = c2.get_Resize(rowNum, 60);
            //c2.set_Value(Type.Missing, yieldData);


            excelApp.DisplayAlerts = false;
            excelApp.Workbooks[1].Save();
            //excelApp.Workbooks[1].SaveAs(basePath + @"\Data\GemelFunds.csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);
            excelApp.Workbooks.Close();
            excelApp.Quit();
            excelApp = null;



        }

        private void btnCheckFiles_Click(object sender, RoutedEventArgs e)
        {

            string basePath = System.IO.Directory.GetCurrentDirectory();
            DateTime ReportDate = new DateTime(2023, 8, 31);
            try
            {
                DataSet ds1 = new DataSet();
                ds1.ReadXmlSchema(basePath + @"\Data\Xsd\amamKranot.xsd");
                ds1.ReadXml(basePath + @"\Data\FilesToCheck\amamKranot"+ReportDate.ToString("MMyyyy")+".xml", XmlReadMode.IgnoreSchema);
                DataSet ds2 = new DataSet();
                ds2.ReadXmlSchema(basePath + @"\Data\Xsd\amamkupot.xsd");
                ds2.ReadXml(basePath + @"\Data\FilesToCheck\amamkupot"+ReportDate.ToString("MMyyyy")+".xml", XmlReadMode.IgnoreSchema);
                DataSet ds3 = new DataSet();
                ds3.ReadXmlSchema(basePath + @"\Data\Xsd\amamKvuzotRashiotBituach.xsd");
                ds3.ReadXml(basePath + @"\Data\FilesToCheck\amamKvuzotRashiotBituach"+ReportDate.ToString("MMyyyy")+".xml", XmlReadMode.IgnoreSchema);
                DataSet ds4 = new DataSet();
                ds4.ReadXmlSchema(basePath + @"\Data\Xsd\amamKvuzotRashiotGemel.xsd");
                ds4.ReadXml(basePath + @"\Data\FilesToCheck\amamKvuzotRashiotGemel"+ReportDate.ToString("MMyyyy")+".xml", XmlReadMode.IgnoreSchema);
                DataSet ds5 = new DataSet();
                ds5.ReadXmlSchema(basePath + @"\Data\Xsd\amamKvuzotRashiotPensia.xsd");
                ds5.ReadXml(basePath + @"\Data\FilesToCheck\amamKvuzotRashiotPensia"+ReportDate.ToString("MMyyyy")+".xml", XmlReadMode.IgnoreSchema);
                DataSet ds6 = new DataSet();
                ds6.ReadXmlSchema(basePath + @"\Data\Xsd\FundsModel.xsd");
                ds6.ReadXml(basePath + @"\Data\FilesToCheck\FundsModel"+ReportDate.ToString("MMyyyy")+".xml", XmlReadMode.IgnoreSchema);
                //  ds.ReadXml(basePath + @"\Data\FundsModel" + ReportDate.ToString("MMyyyy") + ".xml", 0);
                // ds.ReadXml(basePath + @"\Data\FundsModel" + ReportDate.ToString("MMyyyy") + ".xml", XmlReadMode.ReadSchema);
            }
            catch (Exception ex)
            {
                int aaa = 0;
            }
        }

        private void btnCalculatorSort5_ClickOld(object sender, RoutedEventArgs e)
        {
            DateTime ReportDate = new DateTime(2023, 8, 31);
            string Query = "select top (1) ReportDate from DiscountGemelModelFull " +
                "where ReportDate<'" + ReportDate.AddDays(-10).ToString("yyyy-MM-dd") + "' order by ReportDate desc";
            DateTime ReportDatePrev = Methods.GetDate(Query);
            //isnull((select top (1) ManagerFee_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc), Manager_Fee) as
            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
    TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, null as TotalScoreNew, null as SmilesNew,
                      case when smiles=0 then 0 else 1 end as Medurag
, Keren_id, name_hebrew, ReportDate, Total_assets, TotalAssetsYearAgo, Fund_start_date, ManagerFeeAsset,
isnull((select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
     order by ReportDate desc), 0) as FeeNeto
, Management_id, YieldYear, Yield2Year, dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) Yield3Year1, Yield3YearM, Yield5YearM, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, 
                      EquityExposure, PercentCD, PercentECEqEx, case when PercentD > EquityExposure then  PercentCD else
	 PercentC + PercentE + EquityExposure end as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation, 
isnull(Manager_Fee,0) as Manager_Fee, ManagerFeeWeight, Manager_FeeAdj, 
                      case when smiles=0 then null else ManagerFeeScore end as ManagerFeeScore, ServMof, ServiceMofWeight, ServMofAdj, case when smiles=0 then null else ServiceMofScore end as ServiceMofScore, Yield3Year, Yield3YearsWeight, Yield3YearAdj, case when smiles=0 then null else Yield3YearScore end as Yield3YearScore, 
                      Sharp3Year, Sharp3YearsWeight, Sharp3YearAdj, case when smiles=0 then null else Sharp3YearScore end AS Sharp3YearScore, StDev3Year, StDev3YearsWeight, StDev3YearAdj, case when smiles=0 then null else StDev3YearScore end as StDev3YearScore, SV3Year, NegativeYiels3YearsWeight, SV3YearAdj, 
                      case when smiles=0 then null else SV3YearScore end as SV3YearScore, Yield5Year, Yield5YearsWeight, Yield5YearAdj, case when smiles=0 then null else Yield5YearScore end as Yield5YearScore, Sharp5Year, Sharp5YearsWeight, Sharp5YearAdj, case when smiles=0 then null else Sharp5YearScore end as Sharp5YearScore, StDev5Year, StDev5YearsWeight, 
                      StDev5YearAdj, case when smiles=0 then null else StDev5YearScore end as StDev5YearScore, 
    SV5Year, NegativeYiels5YearsWeight, SV5YearAdj, case when smiles=0 then null else SV5YearScore end as SV5YearScore, 
    ConsistencyIndex, ConsistencyIndexWeight, ConsistencyIndexAdj, case when smiles=0 then null else ConsistencyIndexScore end as ConsistencyIndexScore
FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "' and fund_subtype_id in (5) order by fund_subtype_id, RiskGroupFinal, Medurag, TotalScore";
           //order by ReportDate desc), ManagerFeeAsset) as FeeNeto
            DataTable dtg = Methods.FillTable(Query);
            string basePath = System.IO.Directory.GetCurrentDirectory();
            // dtg.WriteXml(basePath + @"\Data\GemelModel" + ReportDate.ToString("MMyyyy") + ".xml");
            int rowNum = dtg.Rows.Count;
            int colNum = dtg.Columns.Count;
            object[,] rowData = new object[rowNum, colNum];
            for (int i = 0; i < dtg.Rows.Count; i++)
                for (int j = 0; j < dtg.Columns.Count; j++) rowData[i, j] = dtg.Rows[i][j];
            //int rowNum = dtg.Rows.Count+1;
            //int colNum = dtg.Columns.Count;
            //object[,] rowData = new object[rowNum, colNum];
            //for (int j = 0; j < dtg.Columns.Count; j++) rowData[0, j] = dtg.Rows[0][j];
            //for (int i = 0; i < dtg.Rows.Count; i++)
            //    for (int j = 0; j < dtg.Columns.Count; j++) rowData[i+1, j] = dtg.Rows[i][j];

            //      string basePath = ConfigurationManager.AppSettings["dataDirectory"].ToString();
            File.Copy(basePath + @"\Data\GemelModelCalcSortTmpl.xlsx", basePath + @"\Data\FundsModelCalcSort" + ReportDate.ToString("MMyyyy") + "_PensiaKlali.xlsx", true);
            var excelApp = new XLS.Application();
            excelApp.Workbooks.Open(basePath + @"\Data\FundsModelCalcSort" + ReportDate.ToString("MMyyyy") + "_PensiaKlali.xlsx");
            // Make the object visible.
            excelApp.Visible = true;
            XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[1];

            XLS.Range c2;
            c2 = (XLS.Range)ws.Cells[2, 1];
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData);


            c2 = (XLS.Range)ws.Cells[1, 45];
            c2 = c2.get_Resize(rowNum + 1, 65);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            for (int i = 1; i <= 60; i++) ws.Cells[1, 44 + i] = "Ym" + i;
            for (int i = 1; i <= 5; i++) ws.Cells[1, 104 + i] = "YY" + i;
            //  object[,] yieldData = new object[rowNum, 60];
            DateTime startDate = ReportDate;
            DateTime endDate = ReportDate.AddDays(1).AddMonths(-59).AddDays(-1);
            DataTable dtY;

            //c2 = (XLS.Range)ws.Cells[1, 8];
            //c2 = c2.get_Resize(rowNum + 1, 2);
            //c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
            //        XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            //ws.Cells[1, 8] = "ציון תקן סופי חדש";
            //ws.Cells[1, 9] = "חיוכים חדשים";
            //c2 = (XLS.Range)ws.Cells[1, 8];
            //c2 = c2.get_Resize(rowNum + 1, 1);
            //c2.NumberFormat = "###0.00";
            string sug = "", riskGroup = "", isRanked = "";
            string sugPrev = "", riskGroupPrev = "", isRankedPrev = "";
            int stRow = 0, enRow = 0;
            bool isGroup = false;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                string fundId = dtg.Rows[i]["Fund_id"].ToString();
                if (dtg.Rows[i]["Smiles"].ToString() == "0")
                    Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistory 
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                else
                    Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistoryDiscount
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                dtY = Methods.FillTable(Query);
                for (int j = 0; j < dtY.Rows.Count; j++)
                {
                    DateTime curDate = Convert.ToDateTime(dtY.Rows[j][0]);
                    if (curDate.Month != startDate.AddDays(-15).AddMonths(-j).Month) break;
                    //  yieldData[i, j] = dtY.Rows[j][1];
                    if (!Convert.IsDBNull(dtY.Rows[j][1]))
                        ws.Cells[i + 2, 45 + j].FormulaR1C1 = "=1.0+ " + dtY.Rows[j][1].ToString() + "/100.0-(((1.0 + RC[-" + (j + 27) + "]/100.0)^(1/12))-1.0)";
                }
                // if (dtY.Rows.Count < 60) ws.Cells[i + 2, 47 + dtY.Rows.Count+1] = 0.0;
                ws.Cells[i + 2, 45 + 60].FormulaR1C1 = "=PRODUCT(RC[-60]:RC[-49])";
                ws.Cells[i + 2, 45 + 61].FormulaR1C1 = "=PRODUCT(RC[-49]:RC[-38])";
                ws.Cells[i + 2, 45 + 62].FormulaR1C1 = "=PRODUCT(RC[-38]:RC[-27])";
                ws.Cells[i + 2, 45 + 63].FormulaR1C1 = "=PRODUCT(RC[-27]:RC[-16])";
                ws.Cells[i + 2, 45 + 64].FormulaR1C1 = "=PRODUCT(RC[-16]:RC[-5])";
                //Yield
                ws.Cells[i + 2, 47 + 64 + 1].FormulaR1C1 = "=(PRODUCT(RC[-7]:RC[-5])^(1.0/3.0)-1.0)*100.0";
                ws.Cells[i + 2, 47 + 64 + 17].FormulaR1C1 = "=(PRODUCT(RC[-23]:RC[-19])^(1.0/5.0)-1.0)*100.0";
                ////stdev
                //ws.Cells[i + 2, 45 + 64 + 9].FormulaR1C1 = "=STDEV(RC[-73]:RC[-37])*100.0";
                //ws.Cells[i + 2, 45 + 64 + 25].FormulaR1C1 = "=STDEV(RC[-89]:RC[-30])*100.0";

                ////Sharp
                //DateTime endDate3 = ReportDate.AddDays(1).AddMonths(-36).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //double indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 5].FormulaR1C1 = "=((PRODUCT(RC[-9]:RC[-7])-1.0)*100.0 -" +indYield+")/RC[4]";
                //endDate3 = ReportDate.AddDays(1).AddMonths(-60).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 21].FormulaR1C1 = "=((PRODUCT(RC[-25]:RC[-21])-1.0)*100.0 -" + indYield + ")/RC[4]";


                dtY.Columns.Clear();
                sug = dtg.Rows[i]["Fund_subtype_id"].ToString();
                riskGroup = dtg.Rows[i]["RiskGroupFinal"].ToString();
                isRanked = dtg.Rows[i]["Medurag"].ToString();
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && !isGroup)
                {
                    stRow = i;
                    if (isRanked == "1")
                    {
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }

                }
                else
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && isGroup)
                {
                    enRow = i - 1;
                    //assigning average for 5 years
                    bool isBlank = false;
                    bool isBlankPrev = false;
                    //string prodForm ="";
                    //string prodFormF = "";
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                    //    if (number != null)
                    //    {
                    //        prodForm += ",DX$" + (j + 2);
                    //    }
                    //    prodFormF += ",DX$" + (j + 2);
                    //}
                    //prodForm = prodForm.Substring(1, prodForm.Length - 1);
                    //prodFormF = prodFormF.Substring(1, prodFormF.Length - 1);
                    //for (int j = stRow ; j <= enRow; j++)
                    //{
                    //    var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                    //    if (number == null) ws.Cells[j + 2, 47 + 64 + 17].Formula = "=AVERAGE(" + prodForm + ")";
                    //}
                    ////calculating adjusting
                    //string prodFormAS = prodFormF.Replace("DX", "DH");
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                    //    string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                    //    ws.Cells[j + 2, 47 + 64 + 3].FormulaArray = "=(DH" + (j + 2) + " - AVERAGE(" + prodFormAS + "))/STDEVP(" + prodFormAS + ")";
                    //    ws.Cells[j + 2, 47 + 64 + 4].FormulaR1C1 = "=RC[-2]*RC[-1]";
                    //    ws.Cells[j + 2, 47 + 64 + 19].Formula = "=(DX" + (j + 2) + " - AVERAGE(" + prodFormF + "))/STDEVP(" + prodFormF + ")";
                    //    ws.Cells[j + 2, 47 + 64 + 20].FormulaR1C1 = "=RC[-2]*RC[-1]";
                    //    ws.Cells[j + 2, 8].FormulaR1C1 = "= RC[107] + RC[111] + RC[115] + RC[119] + RC[123] + RC[127] + RC[131] + RC[135] + RC[139]";
                    //}
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                    //    string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                    //    ws.Cells[j + 2, 9].FormulaR1C1 = "= IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.2), 1, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.5), 2, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.8), 3, 4)))";
                    //}
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 18];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);

                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightBlue);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 8];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGreen);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 9];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightPink);
                    if (isRanked == "1")
                    {
                        stRow = i;
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }
                    else
                    {
                        isGroup = false;
                    }

                }
            }
            c2 = (XLS.Range)ws.Cells[1, 113];
            c2 = c2.get_Resize(rowNum + 1, 1);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            ws.Cells[1,113] = " ";
            c2 = (XLS.Range)ws.Cells[1, 130];
            c2 = c2.get_Resize(rowNum + 1, 1);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            ws.Cells[1, 130] = " ";
            int lr = dtg.Rows.Count + 1;
            int i1 = 0;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                ws.Cells[i1, 47 + 64 + 2].FormulaArray = "=IF(J" + i1 + " = 1, IF(CB" + i1 + " = \"\", AVERAGE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 +
                ") * ($J$2:$J$" + lr + " = 1) * ($CB$2:$CB$" + lr + " <> \"\"),$DH$2:$DH$" + lr + ",\"\")),DH" + i1 + "),\"\")";
                ws.Cells[i1, 47 + 64 + 4].FormulaArray = "=IF(J" + i1 + "=1,(DI" + i1 + "-AVERAGE(IF(($E$2:$E$" + lr + "=E" + i1 + ")*($J$2:$J$" + lr +
                    "=1)* ($CB$2:$CB$" + lr + " <> \"\"),$DI$2:$DI$" + lr + ",\"\")))/STDEVP(IF(($E$2:$E$" + lr + "=E" + i1 +
                ")*($J$2:$J$" + lr + "=1)* ($CB$2:$CB$" + lr + " <> \"\"),$DI$2:$DI$" + lr + ",\"\")),\"\")";

                ws.Cells[i1, 47 + 64 + 5].FormulaR1C1 = "=RC[-2]*RC[-1]";
                if (!(sug == "5" || sug == "6"))
                {
                    ws.Cells[i1, 47 + 64 + 19].FormulaArray = "=IF(J" + i1 + " = 1, IF(CZ" + i1 + " = \"\", AVERAGE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 +
                    ") * ($J$2:$J$" + lr + " = 1) * ($CZ$2:$CZ$" + lr + " <> \"\"),$DY$2:$DY$" + lr + ",\"\")),DY" + i1 + "),\"\")";
                }
            }
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                if (!(sug == "5" || sug == "6"))
                {
                    ws.Cells[i1, 47 + 64 + 21].FormulaArray = "=IF(J" + i1 + "=1,IF(CZ" + i1 + "<>\"\",(DY" + i1 + "-AVERAGE(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 +
                        ")*($J$2:$J$" + lr + "=1),$DZ$2:$DZ$" + lr + ",\"\")))/STDEVP(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 + ")*($J$2:$J$" + lr + "=1),$DZ$2:$DZ$" + lr + ",\"\")),0),\"\")";
                    ws.Cells[i1, 47 + 64 + 21].FormulaR1C1 = "=RC[-2]*RC[-1]";
                }
                else
                {
                    ws.Cells[i1, 47 + 64 + 21] = 0;
                }
                if (dtg.Rows[i]["Medurag"].ToString() == "1") ws.Cells[i1, 8].FormulaR1C1 = "=RC[34] + RC[103] + RC[108] + RC[112] + RC[116] + RC[120] + RC[125] + RC[129] + RC[133] + RC[137] + RC[141]";

            }
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                if (dtg.Rows[i]["Medurag"].ToString() == "1")
                {
                    //ws.Cells[i1, 9].NumberFormat = "##0";
                    ws.Cells[i1, 9].FormulaArray = "=IF(H" + i1 + " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + ",\"\"), 0.2), 1, IF(H" + i1 + " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr +
                         ",\"\"), 0.5), 2, IF(H" + i1 +
                         " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + ", \"\"), 0.8), 3, 4)))";
                    ws.Cells[i1, 9].Replace("(1 = 1)", "($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1)");
                    //  ws.Cells[i1, 9].FormulaArray = "= IF(H2 < PERCENTILE(IF(($C$2:$C$442 = C2) * ($E$2:$E$442 = E2),$H$2:$H$442,\"\"), 0.5), 2, IF(H2 < PERCENTILE(IF(($C$2:$C$442 = C2) * ($E$2:$E$442 = E2) ,$H$2:$H$442,\"\"), 0.8), 3, 4))";
                    //ws.Cells[i1, 9].FormulaArray = "=IF(H" + i1 + " < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + 
                    //    " = 1),$H$2:$H$" + lr + ",\"\"), 0.2), 1, IF(H" + i1 +
                    //" < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1),$H$2:$H$" + lr + ",\"\"), 0.5), 2, IF(H" + i1 +
                    //" < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1),$H$2:$H$" + lr + ",\"\"), 0.8), 3, 4)))";

                }
            }
            //c2 = (XLS.Range)ws.Cells[2, 45];
            //c2 = c2.get_Resize(rowNum, 60);
            //c2.set_Value(Type.Missing, yieldData);


            excelApp.DisplayAlerts = false;
            excelApp.Workbooks[1].Save();
            //excelApp.Workbooks[1].SaveAs(basePath + @"\Data\GemelFunds.csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);
            excelApp.Workbooks.Close();
            excelApp.Quit();
            excelApp = null;


        }

        private void btnCalculatorSort5_Click(object sender, RoutedEventArgs e)
        {
            DateTime ReportDate = new DateTime(2023, 8, 31);
            string Query = "select top (1) ReportDate from DiscountGemelModelFull " +
                "where ReportDate<'" + ReportDate.AddDays(-10).ToString("yyyy-MM-dd") + "' order by ReportDate desc";
            DateTime ReportDatePrev = Methods.GetDate(Query);
            //isnull((select top (1) ManagerFee_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc), Manager_Fee) as
            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
    TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, null as TotalScoreNew, null as SmilesNew,
                      case when smiles=0 then 0 else 1 end as Medurag
, Keren_id, name_hebrew, ReportDate, Total_assets, TotalAssetsYearAgo, Fund_start_date, ManagerFeeAsset,
isnull((select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
     order by ReportDate desc), 0) as FeeNeto
, Management_id, YieldYear, Yield2Year, dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) Yield3Year1, Yield3YearM, Yield5YearM, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, 
                      EquityExposure, PercentCD, PercentECEqEx, case when PercentD > EquityExposure then  PercentCD else
	 PercentC + PercentE + EquityExposure end as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation, 
isnull(Manager_Fee,0) as Manager_Fee, ManagerFeeWeight, Manager_FeeAdj, 
                      case when smiles=0 then null else ManagerFeeScore end as ManagerFeeScore, ServMof, ServiceMofWeight, ServMofAdj, case when smiles=0 then null else ServiceMofScore end as ServiceMofScore, Yield3Year, Yield3YearsWeight, Yield3YearAdj, case when smiles=0 then null else Yield3YearScore end as Yield3YearScore, 
                      Sharp3Year, Sharp3YearsWeight, Sharp3YearAdj, case when smiles=0 then null else Sharp3YearScore end AS Sharp3YearScore, StDev3Year, StDev3YearsWeight, StDev3YearAdj, case when smiles=0 then null else StDev3YearScore end as StDev3YearScore, SV3Year, NegativeYiels3YearsWeight, SV3YearAdj, 
                      case when smiles=0 then null else SV3YearScore end as SV3YearScore, Yield5Year, Yield5YearsWeight, Yield5YearAdj, case when smiles=0 then null else Yield5YearScore end as Yield5YearScore, Sharp5Year, Sharp5YearsWeight, Sharp5YearAdj, case when smiles=0 then null else Sharp5YearScore end as Sharp5YearScore, StDev5Year, StDev5YearsWeight, 
                      StDev5YearAdj, case when smiles=0 then null else StDev5YearScore end as StDev5YearScore, 
    SV5Year, NegativeYiels5YearsWeight, SV5YearAdj, case when smiles=0 then null else SV5YearScore end as SV5YearScore, 
    ConsistencyIndex, ConsistencyIndexWeight, ConsistencyIndexAdj, case when smiles=0 then null else ConsistencyIndexScore end as ConsistencyIndexScore
FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "' and fund_subtype_id in (5) order by fund_subtype_id, RiskGroupFinal, Medurag, TotalScore";
            //order by ReportDate desc), ManagerFeeAsset) as FeeNeto
            DataTable dtg = Methods.FillTable(Query);
            string basePath = System.IO.Directory.GetCurrentDirectory();
            // dtg.WriteXml(basePath + @"\Data\GemelModel" + ReportDate.ToString("MMyyyy") + ".xml");
            int rowNum = dtg.Rows.Count;
            int colNum = dtg.Columns.Count;
            object[,] rowData = new object[rowNum, colNum];
            for (int i = 0; i < dtg.Rows.Count; i++)
                for (int j = 0; j < dtg.Columns.Count; j++) rowData[i, j] = dtg.Rows[i][j];
            //int rowNum = dtg.Rows.Count+1;
            //int colNum = dtg.Columns.Count;
            //object[,] rowData = new object[rowNum, colNum];
            //for (int j = 0; j < dtg.Columns.Count; j++) rowData[0, j] = dtg.Rows[0][j];
            //for (int i = 0; i < dtg.Rows.Count; i++)
            //    for (int j = 0; j < dtg.Columns.Count; j++) rowData[i+1, j] = dtg.Rows[i][j];

            //      string basePath = ConfigurationManager.AppSettings["dataDirectory"].ToString();
            File.Copy(basePath + @"\Data\GemelModelCalcSortTmpl.xlsx", basePath + @"\Data\FundsModelCalcSort" + ReportDate.ToString("MMyyyy") + "_PensiaKlali.xlsx", true);
            var excelApp = new XLS.Application();
            excelApp.Workbooks.Open(basePath + @"\Data\FundsModelCalcSort" + ReportDate.ToString("MMyyyy") + "_PensiaKlali.xlsx");
            // Make the object visible.
            excelApp.Visible = true;
            XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[1];

            XLS.Range c2;
            c2 = (XLS.Range)ws.Cells[2, 1];
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData);


            c2 = (XLS.Range)ws.Cells[1, 45];
            c2 = c2.get_Resize(rowNum + 1, 65);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            for (int i = 1; i <= 60; i++) ws.Cells[1, 44 + i] = "Ym" + i;
            for (int i = 1; i <= 5; i++) ws.Cells[1, 104 + i] = "YY" + i;
            //  object[,] yieldData = new object[rowNum, 60];
            DateTime startDate = ReportDate;
            DateTime endDate = ReportDate.AddDays(1).AddMonths(-59).AddDays(-1);
            DataTable dtY;

            //c2 = (XLS.Range)ws.Cells[1, 8];
            //c2 = c2.get_Resize(rowNum + 1, 2);
            //c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
            //        XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            //ws.Cells[1, 8] = "ציון תקן סופי חדש";
            //ws.Cells[1, 9] = "חיוכים חדשים";
            //c2 = (XLS.Range)ws.Cells[1, 8];
            //c2 = c2.get_Resize(rowNum + 1, 1);
            //c2.NumberFormat = "###0.00";
            string sug = "", riskGroup = "", isRanked = "";
            string sugPrev = "", riskGroupPrev = "", isRankedPrev = "";
            int stRow = 0, enRow = 0;
            bool isGroup = false;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                string fundId = dtg.Rows[i]["Fund_id"].ToString();
                if (dtg.Rows[i]["Smiles"].ToString() == "0")
                    Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistory 
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                else
                    Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistoryDiscount
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                dtY = Methods.FillTable(Query);
                for (int j = 0; j < dtY.Rows.Count; j++)
                {
                    DateTime curDate = Convert.ToDateTime(dtY.Rows[j][0]);
                    if (curDate.Month != startDate.AddDays(-15).AddMonths(-j).Month) break;
                    //  yieldData[i, j] = dtY.Rows[j][1];
                    if (!Convert.IsDBNull(dtY.Rows[j][1]))
                        ws.Cells[i + 2, 45 + j].FormulaR1C1 = "=1.0+ " + dtY.Rows[j][1].ToString() + "/100.0-(((1.0 + RC[-" + (j + 27) + "]/100.0)^(1/12))-1.0)";
                }
                // if (dtY.Rows.Count < 60) ws.Cells[i + 2, 47 + dtY.Rows.Count+1] = 0.0;
                ws.Cells[i + 2, 45 + 60].FormulaR1C1 = "=PRODUCT(RC[-60]:RC[-49])";
                ws.Cells[i + 2, 45 + 61].FormulaR1C1 = "=PRODUCT(RC[-49]:RC[-38])";
                ws.Cells[i + 2, 45 + 62].FormulaR1C1 = "=PRODUCT(RC[-38]:RC[-27])";
                ws.Cells[i + 2, 45 + 63].FormulaR1C1 = "=PRODUCT(RC[-27]:RC[-16])";
                ws.Cells[i + 2, 45 + 64].FormulaR1C1 = "=PRODUCT(RC[-16]:RC[-5])";
                //Yield
                ws.Cells[i + 2, 47 + 64 + 1].FormulaR1C1 = "=IF(RC[-5]=0,\"\",(PRODUCT(RC[-7]:RC[-5])^(1.0/3.0)-1.0)*100.0)";
                ws.Cells[i + 2, 47 + 64 + 17].FormulaR1C1 = "=IF(RC[-19]=0,\"\",(PRODUCT(RC[-23]:RC[-19])^(1.0/5.0)-1.0)*100.0)";
                ////stdev
                //ws.Cells[i + 2, 45 + 64 + 9].FormulaR1C1 = "=STDEV(RC[-73]:RC[-37])*100.0";
                //ws.Cells[i + 2, 45 + 64 + 25].FormulaR1C1 = "=STDEV(RC[-89]:RC[-30])*100.0";

                ////Sharp
                //DateTime endDate3 = ReportDate.AddDays(1).AddMonths(-36).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //double indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 5].FormulaR1C1 = "=((PRODUCT(RC[-9]:RC[-7])-1.0)*100.0 -" +indYield+")/RC[4]";
                //endDate3 = ReportDate.AddDays(1).AddMonths(-60).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 21].FormulaR1C1 = "=((PRODUCT(RC[-25]:RC[-21])-1.0)*100.0 -" + indYield + ")/RC[4]";


                dtY.Columns.Clear();
                sug = dtg.Rows[i]["Fund_subtype_id"].ToString();
                riskGroup = dtg.Rows[i]["RiskGroupFinal"].ToString();
                isRanked = dtg.Rows[i]["Medurag"].ToString();
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && !isGroup)
                {
                    stRow = i;
                    if (isRanked == "1")
                    {
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }

                }
                else
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && isGroup)
                {
                    enRow = i - 1;
                    //assigning average for 5 years
                    bool isBlank = false;
                    bool isBlankPrev = false;
                    //string prodForm ="";
                    //string prodFormF = "";
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                    //    if (number != null)
                    //    {
                    //        prodForm += ",DX$" + (j + 2);
                    //    }
                    //    prodFormF += ",DX$" + (j + 2);
                    //}
                    //prodForm = prodForm.Substring(1, prodForm.Length - 1);
                    //prodFormF = prodFormF.Substring(1, prodFormF.Length - 1);
                    //for (int j = stRow ; j <= enRow; j++)
                    //{
                    //    var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                    //    if (number == null) ws.Cells[j + 2, 47 + 64 + 17].Formula = "=AVERAGE(" + prodForm + ")";
                    //}
                    ////calculating adjusting
                    //string prodFormAS = prodFormF.Replace("DX", "DH");
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                    //    string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                    //    ws.Cells[j + 2, 47 + 64 + 3].FormulaArray = "=(DH" + (j + 2) + " - AVERAGE(" + prodFormAS + "))/STDEVP(" + prodFormAS + ")";
                    //    ws.Cells[j + 2, 47 + 64 + 4].FormulaR1C1 = "=RC[-2]*RC[-1]";
                    //    ws.Cells[j + 2, 47 + 64 + 19].Formula = "=(DX" + (j + 2) + " - AVERAGE(" + prodFormF + "))/STDEVP(" + prodFormF + ")";
                    //    ws.Cells[j + 2, 47 + 64 + 20].FormulaR1C1 = "=RC[-2]*RC[-1]";
                    //    ws.Cells[j + 2, 8].FormulaR1C1 = "= RC[107] + RC[111] + RC[115] + RC[119] + RC[123] + RC[127] + RC[131] + RC[135] + RC[139]";
                    //}
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                    //    string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                    //    ws.Cells[j + 2, 9].FormulaR1C1 = "= IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.2), 1, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.5), 2, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.8), 3, 4)))";
                    //}
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 18];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);

                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightBlue);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 8];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGreen);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 9];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightPink);
                    if (isRanked == "1")
                    {
                        stRow = i;
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }
                    else
                    {
                        isGroup = false;
                    }

                }
            }
            c2 = (XLS.Range)ws.Cells[1, 113];
            c2 = c2.get_Resize(rowNum + 1, 1);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            ws.Cells[1, 113] = " ";
            c2 = (XLS.Range)ws.Cells[1, 130];
            c2 = c2.get_Resize(rowNum + 1, 1);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            ws.Cells[1, 130] = " ";
            int lr = dtg.Rows.Count + 1;
            int i1 = 0;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                ws.Cells[i1, 47 + 64 + 2].FormulaArray = "=IF(J" + i1 + " = 1, IF(CB" + i1 + " = \"\", AVERAGE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 +
                ") * ($J$2:$J$" + lr + " = 1) * ($CB$2:$CB$" + lr + " <> \"\"),$DH$2:$DH$" + lr + ",\"\")),DH" + i1 + "),\"\")";
                ws.Cells[i1, 47 + 64 + 4].FormulaArray = "=IF(J" + i1 + "=1,(DI" + i1 + "-AVERAGE(IF(($E$2:$E$" + lr + "=E" + i1 + ")*($J$2:$J$" + lr +
                    "=1)* ($CB$2:$CB$" + lr + " <> \"\"),$DI$2:$DI$" + lr + ",\"\")))/STDEVP(IF(($E$2:$E$" + lr + "=E" + i1 +
                ")*($J$2:$J$" + lr + "=1)* ($CB$2:$CB$" + lr + " <> \"\"),$DI$2:$DI$" + lr + ",\"\")),\"\")";

                ws.Cells[i1, 47 + 64 + 5].FormulaR1C1 = "=IF(RC[-1]=\"\",\"\",RC[-2]*RC[-1])";
                //if (!(sug == "5" || sug == "6"))
                //{
                ws.Cells[i1, 47 + 64 + 19].FormulaArray = "=IF(J" + i1 + " = 1, IF(CZ" + i1 + " = \"\", AVERAGE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 +
                ") * ($J$2:$J$" + lr + " = 1) * ($CZ$2:$CZ$" + lr + " <> \"\"),$DY$2:$DY$" + lr + ",\"\")),DY" + i1 + "),\"\")";
                //}
            }
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                //if (!(sug == "5" || sug == "6"))
                //{
                    ws.Cells[i1, 47 + 64 + 21].FormulaArray = "=IF(J" + i1 + "=1,IF(CZ" + i1 + "<>\"\",(DY" + i1 + "-AVERAGE(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 +
                        ")*($J$2:$J$" + lr + "=1),$DZ$2:$DZ$" + lr + ",\"\")))/STDEVP(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 + ")*($J$2:$J$" + lr + "=1),$DZ$2:$DZ$" + lr + ",\"\")),0),\"\")";
                    ws.Cells[i1, 47 + 64 + 22].FormulaR1C1 = "=IF(RC[-1]=\"\",\"\",RC[-2]*RC[-1])";
                //}
                //else
                //{
                //    ws.Cells[i1, 47 + 64 + 21] = 0;
                //}
                if (dtg.Rows[i]["Medurag"].ToString() == "1") ws.Cells[i1, 8].FormulaR1C1 = "=RC[34] + RC[103] + RC[108] + RC[112] + RC[116] + RC[120] + RC[125] + RC[129] + RC[133] + RC[137] + RC[141]";

            }
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                if (dtg.Rows[i]["Medurag"].ToString() == "1")
                {
                    //ws.Cells[i1, 9].NumberFormat = "##0";
                    ws.Cells[i1, 9].FormulaArray = "=IF(H" + i1 + " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + ",\"\"), 0.2), 1, IF(H" + i1 + " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr +
                         ",\"\"), 0.5), 2, IF(H" + i1 +
                         " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + ", \"\"), 0.8), 3, 4)))";
                    ws.Cells[i1, 9].Replace("(1 = 1)", "($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1)");
                    //  ws.Cells[i1, 9].FormulaArray = "= IF(H2 < PERCENTILE(IF(($C$2:$C$442 = C2) * ($E$2:$E$442 = E2),$H$2:$H$442,\"\"), 0.5), 2, IF(H2 < PERCENTILE(IF(($C$2:$C$442 = C2) * ($E$2:$E$442 = E2) ,$H$2:$H$442,\"\"), 0.8), 3, 4))";
                    //ws.Cells[i1, 9].FormulaArray = "=IF(H" + i1 + " < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + 
                    //    " = 1),$H$2:$H$" + lr + ",\"\"), 0.2), 1, IF(H" + i1 +
                    //" < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1),$H$2:$H$" + lr + ",\"\"), 0.5), 2, IF(H" + i1 +
                    //" < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1),$H$2:$H$" + lr + ",\"\"), 0.8), 3, 4)))";

                }
            }
            //c2 = (XLS.Range)ws.Cells[2, 45];
            //c2 = c2.get_Resize(rowNum, 60);
            //c2.set_Value(Type.Missing, yieldData);


            excelApp.DisplayAlerts = false;
            excelApp.Workbooks[1].Save();
            //excelApp.Workbooks[1].SaveAs(basePath + @"\Data\GemelFunds.csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);
            excelApp.Workbooks.Close();
            excelApp.Quit();
            excelApp = null;


        }

        private void btnCalculatorSort6_ClickOld(object sender, RoutedEventArgs e)
        {
            DateTime ReportDate = new DateTime(2023, 8, 31);
            string Query = "select top (1) ReportDate from DiscountGemelModelFull " +
                "where ReportDate<'" + ReportDate.AddDays(-10).ToString("yyyy-MM-dd") + "' order by ReportDate desc";
            DateTime ReportDatePrev = Methods.GetDate(Query);
            //isnull((select top (1) ManagerFee_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc), Manager_Fee) as
            //            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
            //    TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, null as TotalScoreNew, null as SmilesNew,
            //                      case when smiles=0 then 0 else 1 end as Medurag
            //, Keren_id, name_hebrew, ReportDate, Total_assets, TotalAssetsYearAgo, Fund_start_date, ManagerFeeAsset,
            //isnull((select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc), 0) as FeeNeto
            //, Management_id, YieldYear, Yield2Year, dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) Yield3Year1, Yield3YearM, Yield5YearM, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, 
            //                      EquityExposure, PercentCD, PercentECEqEx, case when PercentD > EquityExposure then  PercentCD else
            //	 PercentC + PercentE + EquityExposure end as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation, 
            //isnull(Manager_Fee,0) as Manager_Fee, ManagerFeeWeight, Manager_FeeAdj, 
            //                      case when smiles=0 then null else ManagerFeeScore end as ManagerFeeScore, ServMof, ServiceMofWeight, ServMofAdj, case when smiles=0 then null else ServiceMofScore end as ServiceMofScore, Yield3Year, Yield3YearsWeight, Yield3YearAdj, case when smiles=0 then null else Yield3YearScore end as Yield3YearScore, 
            //                      Sharp3Year, Sharp3YearsWeight, Sharp3YearAdj, case when smiles=0 then null else Sharp3YearScore end AS Sharp3YearScore, StDev3Year, StDev3YearsWeight, StDev3YearAdj, case when smiles=0 then null else StDev3YearScore end as StDev3YearScore, SV3Year, NegativeYiels3YearsWeight, SV3YearAdj, 
            //                      case when smiles=0 then null else SV3YearScore end as SV3YearScore, Yield5Year, Yield5YearsWeight, Yield5YearAdj, case when smiles=0 then null else Yield5YearScore end as Yield5YearScore, Sharp5Year, Sharp5YearsWeight, Sharp5YearAdj, case when smiles=0 then null else Sharp5YearScore end as Sharp5YearScore, StDev5Year, StDev5YearsWeight, 
            //                      StDev5YearAdj, case when smiles=0 then null else StDev5YearScore end as StDev5YearScore, 
            //    SV5Year, NegativeYiels5YearsWeight, SV5YearAdj, case when smiles=0 then null else SV5YearScore end as SV5YearScore, 
            //    ConsistencyIndex, ConsistencyIndexWeight, ConsistencyIndexAdj, case when smiles=0 then null else ConsistencyIndexScore end as ConsistencyIndexScore
            //FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "' and fund_subtype_id in (6) order by fund_subtype_id, RiskGroupFinal, Medurag, TotalScore";
            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
    TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, null as TotalScoreNew, null as SmilesNew,
                      case when smiles=0 then 0 else 1 end as Medurag
, Keren_id, name_hebrew, ReportDate, Total_assets, TotalAssetsYearAgo, Fund_start_date, ManagerFeeAsset,
isnull((select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
     order by ReportDate desc), 0) as FeeNeto
, Management_id, YieldYear, Yield2Year, dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) Yield3Year1, Yield3YearM, Yield5YearM, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, 
                      EquityExposure, PercentCD, PercentECEqEx, 
	 PercentC + PercentE + EquityExposure   as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation, 
isnull(Manager_Fee,0) as Manager_Fee, ManagerFeeWeight, Manager_FeeAdj, 
                      case when smiles=0 then null else ManagerFeeScore end as ManagerFeeScore, ServMof, ServiceMofWeight, ServMofAdj, case when smiles=0 then null else ServiceMofScore end as ServiceMofScore, Yield3Year, Yield3YearsWeight, Yield3YearAdj, case when smiles=0 then null else Yield3YearScore end as Yield3YearScore, 
                      Sharp3Year, Sharp3YearsWeight, Sharp3YearAdj, case when smiles=0 then null else Sharp3YearScore end AS Sharp3YearScore, StDev3Year, StDev3YearsWeight, StDev3YearAdj, case when smiles=0 then null else StDev3YearScore end as StDev3YearScore, SV3Year, NegativeYiels3YearsWeight, SV3YearAdj, 
                      case when smiles=0 then null else SV3YearScore end as SV3YearScore, Yield5Year, Yield5YearsWeight, Yield5YearAdj, case when smiles=0 then null else Yield5YearScore end as Yield5YearScore, Sharp5Year, Sharp5YearsWeight, Sharp5YearAdj, case when smiles=0 then null else Sharp5YearScore end as Sharp5YearScore, StDev5Year, StDev5YearsWeight, 
                      StDev5YearAdj, case when smiles=0 then null else StDev5YearScore end as StDev5YearScore, 
    SV5Year, NegativeYiels5YearsWeight, SV5YearAdj, case when smiles=0 then null else SV5YearScore end as SV5YearScore, 
    ConsistencyIndex, ConsistencyIndexWeight, ConsistencyIndexAdj, case when smiles=0 then null else ConsistencyIndexScore end as ConsistencyIndexScore
FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "' and fund_subtype_id in (6) order by fund_subtype_id, RiskGroupFinal, Medurag, TotalScore";
            DataTable dtg = Methods.FillTable(Query);
            string basePath = System.IO.Directory.GetCurrentDirectory();
            // dtg.WriteXml(basePath + @"\Data\GemelModel" + ReportDate.ToString("MMyyyy") + ".xml");
            int rowNum = dtg.Rows.Count;
            int colNum = dtg.Columns.Count;
            object[,] rowData = new object[rowNum, colNum];
            for (int i = 0; i < dtg.Rows.Count; i++)
                for (int j = 0; j < dtg.Columns.Count; j++) rowData[i, j] = dtg.Rows[i][j];
            //int rowNum = dtg.Rows.Count+1;
            //int colNum = dtg.Columns.Count;
            //object[,] rowData = new object[rowNum, colNum];
            //for (int j = 0; j < dtg.Columns.Count; j++) rowData[0, j] = dtg.Rows[0][j];
            //for (int i = 0; i < dtg.Rows.Count; i++)
            //    for (int j = 0; j < dtg.Columns.Count; j++) rowData[i+1, j] = dtg.Rows[i][j];

            //      string basePath = ConfigurationManager.AppSettings["dataDirectory"].ToString();
            File.Copy(basePath + @"\Data\GemelModelCalcSortTmpl.xlsx", basePath + @"\Data\FundsModelCalcSort" + ReportDate.ToString("MMyyyy") + "_PensiaHadasha.xlsx", true);
            var excelApp = new XLS.Application();
            excelApp.Workbooks.Open(basePath + @"\Data\FundsModelCalcSort" + ReportDate.ToString("MMyyyy") + "_PensiaHadasha.xlsx");
            // Make the object visible.
            excelApp.Visible = true;
            XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[1];

            XLS.Range c2;
            c2 = (XLS.Range)ws.Cells[2, 1];
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData);


            c2 = (XLS.Range)ws.Cells[1, 45];
            c2 = c2.get_Resize(rowNum + 1, 65);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            for (int i = 1; i <= 60; i++) ws.Cells[1, 44 + i] = "Ym" + i;
            for (int i = 1; i <= 5; i++) ws.Cells[1, 104 + i] = "YY" + i;
            //  object[,] yieldData = new object[rowNum, 60];
            DateTime startDate = ReportDate;
            DateTime endDate = ReportDate.AddDays(1).AddMonths(-59).AddDays(-1);
            DataTable dtY;

            //c2 = (XLS.Range)ws.Cells[1, 8];
            //c2 = c2.get_Resize(rowNum + 1, 2);
            //c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
            //        XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            //ws.Cells[1, 8] = "ציון תקן סופי חדש";
            //ws.Cells[1, 9] = "חיוכים חדשים";
            //c2 = (XLS.Range)ws.Cells[1, 8];
            //c2 = c2.get_Resize(rowNum + 1, 1);
            //c2.NumberFormat = "###0.00";
            string sug = "", riskGroup = "", isRanked = "";
            string sugPrev = "", riskGroupPrev = "", isRankedPrev = "";
            int stRow = 0, enRow = 0;
            bool isGroup = false;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                string fundId = dtg.Rows[i]["Fund_id"].ToString();
                if (dtg.Rows[i]["Smiles"].ToString() == "0")
                    Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistory 
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                else
                    Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistoryDiscount
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                dtY = Methods.FillTable(Query);
                for (int j = 0; j < dtY.Rows.Count; j++)
                {
                    DateTime curDate = Convert.ToDateTime(dtY.Rows[j][0]);
                    if (curDate.Month != startDate.AddDays(-15).AddMonths(-j).Month) break;
                    //  yieldData[i, j] = dtY.Rows[j][1];
                    if (!Convert.IsDBNull(dtY.Rows[j][1]))
                        ws.Cells[i + 2, 45 + j].FormulaR1C1 = "=1.0+ " + dtY.Rows[j][1].ToString() + "/100.0-(((1.0 + RC[-" + (j + 27) + "]/100.0)^(1/12))-1.0)";
                }
                // if (dtY.Rows.Count < 60) ws.Cells[i + 2, 47 + dtY.Rows.Count+1] = 0.0;
                ws.Cells[i + 2, 45 + 60].FormulaR1C1 = "=PRODUCT(RC[-60]:RC[-49])";
                ws.Cells[i + 2, 45 + 61].FormulaR1C1 = "=PRODUCT(RC[-49]:RC[-38])";
                ws.Cells[i + 2, 45 + 62].FormulaR1C1 = "=PRODUCT(RC[-38]:RC[-27])";
                ws.Cells[i + 2, 45 + 63].FormulaR1C1 = "=PRODUCT(RC[-27]:RC[-16])";
                ws.Cells[i + 2, 45 + 64].FormulaR1C1 = "=PRODUCT(RC[-16]:RC[-5])";
                //Yield
                ws.Cells[i + 2, 47 + 64 + 1].FormulaR1C1 = "=(PRODUCT(RC[-7]:RC[-5])^(1.0/3.0)-1.0)*100.0";
                ws.Cells[i + 2, 47 + 64 + 17].FormulaR1C1 = "=(PRODUCT(RC[-23]:RC[-19])^(1.0/5.0)-1.0)*100.0";
                ////stdev
                //ws.Cells[i + 2, 45 + 64 + 9].FormulaR1C1 = "=STDEV(RC[-73]:RC[-37])*100.0";
                //ws.Cells[i + 2, 45 + 64 + 25].FormulaR1C1 = "=STDEV(RC[-89]:RC[-30])*100.0";

                ////Sharp
                //DateTime endDate3 = ReportDate.AddDays(1).AddMonths(-36).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //double indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 5].FormulaR1C1 = "=((PRODUCT(RC[-9]:RC[-7])-1.0)*100.0 -" +indYield+")/RC[4]";
                //endDate3 = ReportDate.AddDays(1).AddMonths(-60).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 21].FormulaR1C1 = "=((PRODUCT(RC[-25]:RC[-21])-1.0)*100.0 -" + indYield + ")/RC[4]";


                dtY.Columns.Clear();
                sug = dtg.Rows[i]["Fund_subtype_id"].ToString();
                riskGroup = dtg.Rows[i]["RiskGroupFinal"].ToString();
                isRanked = dtg.Rows[i]["Medurag"].ToString();
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && !isGroup)
                {
                    stRow = i;
                    if (isRanked == "1")
                    {
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }

                }
                else
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && isGroup)
                {
                    enRow = i - 1;
                    //assigning average for 5 years
                    bool isBlank = false;
                    bool isBlankPrev = false;
                    //string prodForm ="";
                    //string prodFormF = "";
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                    //    if (number != null)
                    //    {
                    //        prodForm += ",DX$" + (j + 2);
                    //    }
                    //    prodFormF += ",DX$" + (j + 2);
                    //}
                    //prodForm = prodForm.Substring(1, prodForm.Length - 1);
                    //prodFormF = prodFormF.Substring(1, prodFormF.Length - 1);
                    //for (int j = stRow ; j <= enRow; j++)
                    //{
                    //    var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                    //    if (number == null) ws.Cells[j + 2, 47 + 64 + 17].Formula = "=AVERAGE(" + prodForm + ")";
                    //}
                    ////calculating adjusting
                    //string prodFormAS = prodFormF.Replace("DX", "DH");
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                    //    string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                    //    ws.Cells[j + 2, 47 + 64 + 3].FormulaArray = "=(DH" + (j + 2) + " - AVERAGE(" + prodFormAS + "))/STDEVP(" + prodFormAS + ")";
                    //    ws.Cells[j + 2, 47 + 64 + 4].FormulaR1C1 = "=RC[-2]*RC[-1]";
                    //    ws.Cells[j + 2, 47 + 64 + 19].Formula = "=(DX" + (j + 2) + " - AVERAGE(" + prodFormF + "))/STDEVP(" + prodFormF + ")";
                    //    ws.Cells[j + 2, 47 + 64 + 20].FormulaR1C1 = "=RC[-2]*RC[-1]";
                    //    ws.Cells[j + 2, 8].FormulaR1C1 = "= RC[107] + RC[111] + RC[115] + RC[119] + RC[123] + RC[127] + RC[131] + RC[135] + RC[139]";
                    //}
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                    //    string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                    //    ws.Cells[j + 2, 9].FormulaR1C1 = "= IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.2), 1, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.5), 2, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.8), 3, 4)))";
                    //}
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 18];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);

                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightBlue);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 8];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGreen);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 9];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightPink);
                    if (isRanked == "1")
                    {
                        stRow = i;
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }
                    else
                    {
                        isGroup = false;
                    }

                }
            }
            c2 = (XLS.Range)ws.Cells[1, 113];
            c2 = c2.get_Resize(rowNum + 1, 1);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            ws.Cells[1, 113] = " ";
            c2 = (XLS.Range)ws.Cells[1, 130];
            c2 = c2.get_Resize(rowNum + 1, 1);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            ws.Cells[1, 130] = " ";
            int lr = dtg.Rows.Count + 1;
            int i1 = 0;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                ws.Cells[i1, 47 + 64 + 2].FormulaArray = "=IF(J" + i1 + " = 1, IF(CB" + i1 + " = \"\", AVERAGE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 +
                ") * ($J$2:$J$" + lr + " = 1) * ($CB$2:$CB$" + lr + " <> \"\"),$DH$2:$DH$" + lr + ",\"\")),DH" + i1 + "),\"\")";
                ws.Cells[i1, 47 + 64 + 4].FormulaArray = "=IF(J" + i1 + "=1,(DI" + i1 + "-AVERAGE(IF(($E$2:$E$" + lr + "=E" + i1 + ")*($J$2:$J$" + lr +
                    "=1)* ($CB$2:$CB$" + lr + " <> \"\"),$DI$2:$DI$" + lr + ",\"\")))/STDEVP(IF(($E$2:$E$" + lr + "=E" + i1 +
                ")*($J$2:$J$" + lr + "=1)* ($CB$2:$CB$" + lr + " <> \"\"),$DI$2:$DI$" + lr + ",\"\")),\"\")";

                ws.Cells[i1, 47 + 64 + 5].FormulaR1C1 = "=RC[-2]*RC[-1]";
                if (!(sug == "5" || sug == "6"))
                {
                    ws.Cells[i1, 47 + 64 + 19].FormulaArray = "=IF(J" + i1 + " = 1, IF(CZ" + i1 + " = \"\", AVERAGE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 +
                    ") * ($J$2:$J$" + lr + " = 1) * ($CZ$2:$CZ$" + lr + " <> \"\"),$DY$2:$DY$" + lr + ",\"\")),DY" + i1 + "),\"\")";
                }
            }
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                if (!(sug == "5" || sug == "6"))
                {
                    ws.Cells[i1, 47 + 64 + 21].FormulaArray = "=IF(J" + i1 + "=1,IF(CZ" + i1 + "<>\"\",(DY" + i1 + "-AVERAGE(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 +
                        ")*($J$2:$J$" + lr + "=1),$DZ$2:$DZ$" + lr + ",\"\")))/STDEVP(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 + ")*($J$2:$J$" + lr + "=1),$DZ$2:$DZ$" + lr + ",\"\")),0),\"\")";
                    ws.Cells[i1, 47 + 64 + 21].FormulaR1C1 = "=RC[-2]*RC[-1]";
                }
                else
                {
                    ws.Cells[i1, 47 + 64 + 21] = 0;
                }
                if (dtg.Rows[i]["Medurag"].ToString() == "1") ws.Cells[i1, 8].FormulaR1C1 = "=RC[34] + RC[103] + RC[108] + RC[112] + RC[116] + RC[120] + RC[125] + RC[129] + RC[133] + RC[137] + RC[141]";

            }
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                if (dtg.Rows[i]["Medurag"].ToString() == "1")
                {
                    //ws.Cells[i1, 9].NumberFormat = "##0";
                    ws.Cells[i1, 9].FormulaArray = "=IF(H" + i1 + " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + ",\"\"), 0.2), 1, IF(H" + i1 + " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr +
                         ",\"\"), 0.5), 2, IF(H" + i1 +
                         " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + ", \"\"), 0.8), 3, 4)))";
                    ws.Cells[i1, 9].Replace("(1 = 1)", "($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1)");
                    //  ws.Cells[i1, 9].FormulaArray = "= IF(H2 < PERCENTILE(IF(($C$2:$C$442 = C2) * ($E$2:$E$442 = E2),$H$2:$H$442,\"\"), 0.5), 2, IF(H2 < PERCENTILE(IF(($C$2:$C$442 = C2) * ($E$2:$E$442 = E2) ,$H$2:$H$442,\"\"), 0.8), 3, 4))";
                    //ws.Cells[i1, 9].FormulaArray = "=IF(H" + i1 + " < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + 
                    //    " = 1),$H$2:$H$" + lr + ",\"\"), 0.2), 1, IF(H" + i1 +
                    //" < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1),$H$2:$H$" + lr + ",\"\"), 0.5), 2, IF(H" + i1 +
                    //" < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1),$H$2:$H$" + lr + ",\"\"), 0.8), 3, 4)))";

                }
            }
            //c2 = (XLS.Range)ws.Cells[2, 45];
            //c2 = c2.get_Resize(rowNum, 60);
            //c2.set_Value(Type.Missing, yieldData);


            excelApp.DisplayAlerts = false;
            excelApp.Workbooks[1].Save();
            //excelApp.Workbooks[1].SaveAs(basePath + @"\Data\GemelFunds.csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);
            excelApp.Workbooks.Close();
            excelApp.Quit();
            excelApp = null;


        }


        private void btnCalculatorSort6_Click(object sender, RoutedEventArgs e)
        {
            DateTime ReportDate = new DateTime(2023, 8, 31);
            string Query = "select top (1) ReportDate from DiscountGemelModelFull " +
                "where ReportDate<'" + ReportDate.AddDays(-10).ToString("yyyy-MM-dd") + "' order by ReportDate desc";
            DateTime ReportDatePrev = Methods.GetDate(Query);
            //isnull((select top (1) ManagerFee_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc), Manager_Fee) as
            //            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
            //    TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, null as TotalScoreNew, null as SmilesNew,
            //                      case when smiles=0 then 0 else 1 end as Medurag
            //, Keren_id, name_hebrew, ReportDate, Total_assets, TotalAssetsYearAgo, Fund_start_date, ManagerFeeAsset,
            //isnull((select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
            //     order by ReportDate desc), 0) as FeeNeto
            //, Management_id, YieldYear, Yield2Year, dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) Yield3Year1, Yield3YearM, Yield5YearM, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, 
            //                      EquityExposure, PercentCD, PercentECEqEx, case when PercentD > EquityExposure then  PercentCD else
            //	 PercentC + PercentE + EquityExposure end as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation, 
            //isnull(Manager_Fee,0) as Manager_Fee, ManagerFeeWeight, Manager_FeeAdj, 
            //                      case when smiles=0 then null else ManagerFeeScore end as ManagerFeeScore, ServMof, ServiceMofWeight, ServMofAdj, case when smiles=0 then null else ServiceMofScore end as ServiceMofScore, Yield3Year, Yield3YearsWeight, Yield3YearAdj, case when smiles=0 then null else Yield3YearScore end as Yield3YearScore, 
            //                      Sharp3Year, Sharp3YearsWeight, Sharp3YearAdj, case when smiles=0 then null else Sharp3YearScore end AS Sharp3YearScore, StDev3Year, StDev3YearsWeight, StDev3YearAdj, case when smiles=0 then null else StDev3YearScore end as StDev3YearScore, SV3Year, NegativeYiels3YearsWeight, SV3YearAdj, 
            //                      case when smiles=0 then null else SV3YearScore end as SV3YearScore, Yield5Year, Yield5YearsWeight, Yield5YearAdj, case when smiles=0 then null else Yield5YearScore end as Yield5YearScore, Sharp5Year, Sharp5YearsWeight, Sharp5YearAdj, case when smiles=0 then null else Sharp5YearScore end as Sharp5YearScore, StDev5Year, StDev5YearsWeight, 
            //                      StDev5YearAdj, case when smiles=0 then null else StDev5YearScore end as StDev5YearScore, 
            //    SV5Year, NegativeYiels5YearsWeight, SV5YearAdj, case when smiles=0 then null else SV5YearScore end as SV5YearScore, 
            //    ConsistencyIndex, ConsistencyIndexWeight, ConsistencyIndexAdj, case when smiles=0 then null else ConsistencyIndexScore end as ConsistencyIndexScore
            //FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "' and fund_subtype_id in (6) order by fund_subtype_id, RiskGroupFinal, Medurag, TotalScore";
            Query = @"SELECT    Fund_id, Name_short, Fund_subtype_id, ManagerName, RiskGroupFinal, 
    TotalScore, case when Smiles = 0 then 0 else   Smiles end as Smiles, null as TotalScoreNew, null as SmilesNew,
                      case when smiles=0 then 0 else 1 end as Medurag
, Keren_id, name_hebrew, ReportDate, Total_assets, TotalAssetsYearAgo, Fund_start_date, ManagerFeeAsset,
isnull((select top (1) ManagerFeeAsset_ from DiscountGemelYieldNeto where FundId = DiscountGemelModelFull.Fund_Id and ReportDate <= '" + ReportDate.ToString("yyyy-MM-dd") + @"' 
     order by ReportDate desc), 0) as FeeNeto
, Management_id, YieldYear, Yield2Year, dbo.getYieldYearsAverageBruto(Fund_id, '" + ReportDate.ToString("yyyy-MM-dd") + @"', 3) Yield3Year1, Yield3YearM, Yield5YearM, PercentA, PercentB, PercentC, PercentD, PercentE, CurrencyExposure, 
                      EquityExposure, PercentCD, PercentECEqEx, 
	 PercentC + PercentE + EquityExposure   as ChosenRisk, RiskGroup, MaxCurrencyExposure, CurrencyExposureDiff, CurrencyViolation, 
isnull(Manager_Fee,0) as Manager_Fee, ManagerFeeWeight, Manager_FeeAdj, 
                      case when smiles=0 then null else ManagerFeeScore end as ManagerFeeScore, ServMof, ServiceMofWeight, ServMofAdj, case when smiles=0 then null else ServiceMofScore end as ServiceMofScore, Yield3Year, Yield3YearsWeight, Yield3YearAdj, case when smiles=0 then null else Yield3YearScore end as Yield3YearScore, 
                      Sharp3Year, Sharp3YearsWeight, Sharp3YearAdj, case when smiles=0 then null else Sharp3YearScore end AS Sharp3YearScore, StDev3Year, StDev3YearsWeight, StDev3YearAdj, case when smiles=0 then null else StDev3YearScore end as StDev3YearScore, SV3Year, NegativeYiels3YearsWeight, SV3YearAdj, 
                      case when smiles=0 then null else SV3YearScore end as SV3YearScore, Yield5Year, Yield5YearsWeight, Yield5YearAdj, case when smiles=0 then null else Yield5YearScore end as Yield5YearScore, Sharp5Year, Sharp5YearsWeight, Sharp5YearAdj, case when smiles=0 then null else Sharp5YearScore end as Sharp5YearScore, StDev5Year, StDev5YearsWeight, 
                      StDev5YearAdj, case when smiles=0 then null else StDev5YearScore end as StDev5YearScore, 
    SV5Year, NegativeYiels5YearsWeight, SV5YearAdj, case when smiles=0 then null else SV5YearScore end as SV5YearScore, 
    ConsistencyIndex, ConsistencyIndexWeight, ConsistencyIndexAdj, case when smiles=0 then null else ConsistencyIndexScore end as ConsistencyIndexScore
FROM         DiscountGemelModelFull where ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "' and fund_subtype_id in (6) order by fund_subtype_id, RiskGroupFinal, Medurag, TotalScore";
            DataTable dtg = Methods.FillTable(Query);
            string basePath = System.IO.Directory.GetCurrentDirectory();
            // dtg.WriteXml(basePath + @"\Data\GemelModel" + ReportDate.ToString("MMyyyy") + ".xml");
            int rowNum = dtg.Rows.Count;
            int colNum = dtg.Columns.Count;
            object[,] rowData = new object[rowNum, colNum];
            for (int i = 0; i < dtg.Rows.Count; i++)
                for (int j = 0; j < dtg.Columns.Count; j++) rowData[i, j] = dtg.Rows[i][j];
            //int rowNum = dtg.Rows.Count+1;
            //int colNum = dtg.Columns.Count;
            //object[,] rowData = new object[rowNum, colNum];
            //for (int j = 0; j < dtg.Columns.Count; j++) rowData[0, j] = dtg.Rows[0][j];
            //for (int i = 0; i < dtg.Rows.Count; i++)
            //    for (int j = 0; j < dtg.Columns.Count; j++) rowData[i+1, j] = dtg.Rows[i][j];

            //      string basePath = ConfigurationManager.AppSettings["dataDirectory"].ToString();
            File.Copy(basePath + @"\Data\GemelModelCalcSortTmpl.xlsx", basePath + @"\Data\FundsModelCalcSort" + ReportDate.ToString("MMyyyy") + "_PensiaHadasha.xlsx", true);
            var excelApp = new XLS.Application();
            excelApp.Workbooks.Open(basePath + @"\Data\FundsModelCalcSort" + ReportDate.ToString("MMyyyy") + "_PensiaHadasha.xlsx");
            // Make the object visible.
            excelApp.Visible = true;
            XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[1];

            XLS.Range c2;
            c2 = (XLS.Range)ws.Cells[2, 1];
            c2 = c2.get_Resize(rowNum, colNum);
            c2.set_Value(Type.Missing, rowData);


            c2 = (XLS.Range)ws.Cells[1, 45];
            c2 = c2.get_Resize(rowNum + 1, 65);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            for (int i = 1; i <= 60; i++) ws.Cells[1, 44 + i] = "Ym" + i;
            for (int i = 1; i <= 5; i++) ws.Cells[1, 104 + i] = "YY" + i;
            //  object[,] yieldData = new object[rowNum, 60];
            DateTime startDate = ReportDate;
            DateTime endDate = ReportDate.AddDays(1).AddMonths(-59).AddDays(-1);
            DataTable dtY;

            //c2 = (XLS.Range)ws.Cells[1, 8];
            //c2 = c2.get_Resize(rowNum + 1, 2);
            //c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
            //        XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            //ws.Cells[1, 8] = "ציון תקן סופי חדש";
            //ws.Cells[1, 9] = "חיוכים חדשים";
            //c2 = (XLS.Range)ws.Cells[1, 8];
            //c2 = c2.get_Resize(rowNum + 1, 1);
            //c2.NumberFormat = "###0.00";
            string sug = "", riskGroup = "", isRanked = "";
            string sugPrev = "", riskGroupPrev = "", isRankedPrev = "";
            int stRow = 0, enRow = 0;
            bool isGroup = false;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                string fundId = dtg.Rows[i]["Fund_id"].ToString();
                if (dtg.Rows[i]["Smiles"].ToString() == "0")
                    Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistory 
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                else
                    Query = @"SELECT  Report_Date,  Nominal_Yield 
                            FROM          ProvidentMonthlyHistoryDiscount
                            WHERE      (Fund_id = " + fundId + ") AND (Report_Date between '" + endDate.ToString("yyyy-MM-dd") + "' and '" + startDate.ToString("yyyy-MM-dd") + @"') 
                        Order by Report_Date desc";
                dtY = Methods.FillTable(Query);
                for (int j = 0; j < dtY.Rows.Count; j++)
                {
                    DateTime curDate = Convert.ToDateTime(dtY.Rows[j][0]);
                    if (curDate.Month != startDate.AddDays(-15).AddMonths(-j).Month) break;
                    //  yieldData[i, j] = dtY.Rows[j][1];
                    if (!Convert.IsDBNull(dtY.Rows[j][1]))
                        ws.Cells[i + 2, 45 + j].FormulaR1C1 = "=1.0+ " + dtY.Rows[j][1].ToString() + "/100.0-(((1.0 + RC[-" + (j + 27) + "]/100.0)^(1/12))-1.0)";
                }
                // if (dtY.Rows.Count < 60) ws.Cells[i + 2, 47 + dtY.Rows.Count+1] = 0.0;
                ws.Cells[i + 2, 45 + 60].FormulaR1C1 = "=PRODUCT(RC[-60]:RC[-49])";
                ws.Cells[i + 2, 45 + 61].FormulaR1C1 = "=PRODUCT(RC[-49]:RC[-38])";
                ws.Cells[i + 2, 45 + 62].FormulaR1C1 = "=PRODUCT(RC[-38]:RC[-27])";
                ws.Cells[i + 2, 45 + 63].FormulaR1C1 = "=PRODUCT(RC[-27]:RC[-16])";
                ws.Cells[i + 2, 45 + 64].FormulaR1C1 = "=PRODUCT(RC[-16]:RC[-5])";
                //Yield
                ws.Cells[i + 2, 47 + 64 + 1].FormulaR1C1 = "=IF(RC[-5]=0,\"\",(PRODUCT(RC[-7]:RC[-5])^(1.0/3.0)-1.0)*100.0)";
                ws.Cells[i + 2, 47 + 64 + 17].FormulaR1C1 = "=IF(RC[-19]=0,\"\",(PRODUCT(RC[-23]:RC[-19])^(1.0/5.0)-1.0)*100.0)";
                ////stdev
                //ws.Cells[i + 2, 45 + 64 + 9].FormulaR1C1 = "=STDEV(RC[-73]:RC[-37])*100.0";
                //ws.Cells[i + 2, 45 + 64 + 25].FormulaR1C1 = "=STDEV(RC[-89]:RC[-30])*100.0";

                ////Sharp
                //DateTime endDate3 = ReportDate.AddDays(1).AddMonths(-36).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //double indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 5].FormulaR1C1 = "=((PRODUCT(RC[-9]:RC[-7])-1.0)*100.0 -" +indYield+")/RC[4]";
                //endDate3 = ReportDate.AddDays(1).AddMonths(-60).AddDays(-1);
                //Query = @"select dbCommon.dbo.GetIndexReturn(800, '" + endDate3.ToString("yyyy-MM-dd") + @"',  '" + ReportDate.ToString("yyyy-MM-dd") + @"')";
                //indYield = Methods.GetDouble(Query);
                //ws.Cells[i + 2, 45 + 64 + 21].FormulaR1C1 = "=((PRODUCT(RC[-25]:RC[-21])-1.0)*100.0 -" + indYield + ")/RC[4]";


                dtY.Columns.Clear();
                sug = dtg.Rows[i]["Fund_subtype_id"].ToString();
                riskGroup = dtg.Rows[i]["RiskGroupFinal"].ToString();
                isRanked = dtg.Rows[i]["Medurag"].ToString();
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && !isGroup)
                {
                    stRow = i;
                    if (isRanked == "1")
                    {
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }

                }
                else
                if ((sug != sugPrev || riskGroup != riskGroupPrev) && isGroup)
                {
                    enRow = i - 1;
                    //assigning average for 5 years
                    bool isBlank = false;
                    bool isBlankPrev = false;
                    //string prodForm ="";
                    //string prodFormF = "";
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                    //    if (number != null)
                    //    {
                    //        prodForm += ",DX$" + (j + 2);
                    //    }
                    //    prodFormF += ",DX$" + (j + 2);
                    //}
                    //prodForm = prodForm.Substring(1, prodForm.Length - 1);
                    //prodFormF = prodFormF.Substring(1, prodFormF.Length - 1);
                    //for (int j = stRow ; j <= enRow; j++)
                    //{
                    //    var number = ((XLS.Range)ws.Cells[j + 2, 106]).Value;
                    //    if (number == null) ws.Cells[j + 2, 47 + 64 + 17].Formula = "=AVERAGE(" + prodForm + ")";
                    //}
                    ////calculating adjusting
                    //string prodFormAS = prodFormF.Replace("DX", "DH");
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                    //    string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                    //    ws.Cells[j + 2, 47 + 64 + 3].FormulaArray = "=(DH" + (j + 2) + " - AVERAGE(" + prodFormAS + "))/STDEVP(" + prodFormAS + ")";
                    //    ws.Cells[j + 2, 47 + 64 + 4].FormulaR1C1 = "=RC[-2]*RC[-1]";
                    //    ws.Cells[j + 2, 47 + 64 + 19].Formula = "=(DX" + (j + 2) + " - AVERAGE(" + prodFormF + "))/STDEVP(" + prodFormF + ")";
                    //    ws.Cells[j + 2, 47 + 64 + 20].FormulaR1C1 = "=RC[-2]*RC[-1]";
                    //    ws.Cells[j + 2, 8].FormulaR1C1 = "= RC[107] + RC[111] + RC[115] + RC[119] + RC[123] + RC[127] + RC[131] + RC[135] + RC[139]";
                    //}
                    //for (int j = stRow; j <= enRow; j++)
                    //{
                    //    string ff = (j - stRow == 0) ? "" : "[-" + (j - stRow) + "]";
                    //    string ss = (enRow - j == 0) ? "" : "[" + (enRow - j) + "]";
                    //    ws.Cells[j + 2, 9].FormulaR1C1 = "= IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.2), 1, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.5), 2, IF(RC[-1] < PERCENTILE(R" + ff + "C[-1]:R" + ss + "C[-1], 0.8), 3, 4)))";
                    //}
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 18];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);

                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightBlue);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 8];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGreen);
                    c2 = (XLS.Range)ws.Cells[stRow + 2, 9];
                    c2 = c2.get_Resize(enRow - stRow + 1, 1);
                    c2.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightPink);
                    if (isRanked == "1")
                    {
                        stRow = i;
                        isGroup = true;
                        sugPrev = sug;
                        riskGroupPrev = riskGroup;
                    }
                    else
                    {
                        isGroup = false;
                    }

                }
            }
            c2 = (XLS.Range)ws.Cells[1, 113];
            c2 = c2.get_Resize(rowNum + 1, 1);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            ws.Cells[1, 113] = " ";
            c2 = (XLS.Range)ws.Cells[1, 130];
            c2 = c2.get_Resize(rowNum + 1, 1);
            c2.EntireColumn.Insert(XLS.XlInsertShiftDirection.xlShiftToRight,
                    XLS.XlInsertFormatOrigin.xlFormatFromRightOrBelow);
            ws.Cells[1, 130] = " ";
            int lr = dtg.Rows.Count + 1;
            int i1 = 0;
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                ws.Cells[i1, 47 + 64 + 2].FormulaArray = "=IF(J" + i1 + " = 1, IF(CB" + i1 + " = \"\", AVERAGE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 +
                ") * ($J$2:$J$" + lr + " = 1) * ($CB$2:$CB$" + lr + " <> \"\"),$DH$2:$DH$" + lr + ",\"\")),DH" + i1 + "),\"\")";
                ws.Cells[i1, 47 + 64 + 4].FormulaArray = "=IF(J" + i1 + "=1,(DI" + i1 + "-AVERAGE(IF(($E$2:$E$" + lr + "=E" + i1 + ")*($J$2:$J$" + lr +
                    "=1)* ($CB$2:$CB$" + lr + " <> \"\"),$DI$2:$DI$" + lr + ",\"\")))/STDEVP(IF(($E$2:$E$" + lr + "=E" + i1 +
                ")*($J$2:$J$" + lr + "=1)* ($CB$2:$CB$" + lr + " <> \"\"),$DI$2:$DI$" + lr + ",\"\")),\"\")";

                ws.Cells[i1, 47 + 64 + 5].FormulaR1C1 = "=IF(RC[-1]=\"\",\"\",RC[-2]*RC[-1])";
                //if (!(sug == "5" || sug == "6"))
                //{
                    ws.Cells[i1, 47 + 64 + 19].FormulaArray = "=IF(J" + i1 + " = 1, IF(CZ" + i1 + " = \"\", AVERAGE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 +
                    ") * ($J$2:$J$" + lr + " = 1) * ($CZ$2:$CZ$" + lr + " <> \"\"),$DY$2:$DY$" + lr + ",\"\")),DY" + i1 + "),\"\")";
                //}
            }
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                //if (!(sug == "5" || sug == "6"))
                //{
                    ws.Cells[i1, 47 + 64 + 21].FormulaArray = "=IF(J" + i1 + "=1,IF(CZ" + i1 + "<>\"\",(DY" + i1 + "-AVERAGE(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 +
                        ")*($J$2:$J$" + lr + "=1),$DZ$2:$DZ$" + lr + ",\"\")))/STDEVP(IF(($C$2:$C$" + lr + "=C" + i1 + ")*($E$2:$E$" + lr + "=E" + i1 + ")*($J$2:$J$" + lr + "=1),$DZ$2:$DZ$" + lr + ",\"\")),0),\"\")";
                    ws.Cells[i1, 47 + 64 + 22].FormulaR1C1 = "=IF(RC[-1]=\"\",\"\",RC[-2]*RC[-1])";
                //}
                //else
                //{
                //    ws.Cells[i1, 47 + 64 + 21] = 0;
                //}
                if (dtg.Rows[i]["Medurag"].ToString() == "1") ws.Cells[i1, 8].FormulaR1C1 = "=RC[34] + RC[103] + RC[108] + RC[112] + RC[116] + RC[120] + RC[125] + RC[129] + RC[133] + RC[137] + RC[141]";

            }
            for (int i = 0; i < dtg.Rows.Count; i++)
            {
                i1 = i + 2;
                if (dtg.Rows[i]["Medurag"].ToString() == "1")
                {
                    //ws.Cells[i1, 9].NumberFormat = "##0";
                    ws.Cells[i1, 9].FormulaArray = "=IF(H" + i1 + " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + ",\"\"), 0.2), 1, IF(H" + i1 + " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr +
                         ",\"\"), 0.5), 2, IF(H" + i1 +
                         " < PERCENTILE(IF((1 = 1),$H$2:$H$" + lr + ", \"\"), 0.8), 3, 4)))";
                    ws.Cells[i1, 9].Replace("(1 = 1)", "($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1)");
                    //  ws.Cells[i1, 9].FormulaArray = "= IF(H2 < PERCENTILE(IF(($C$2:$C$442 = C2) * ($E$2:$E$442 = E2),$H$2:$H$442,\"\"), 0.5), 2, IF(H2 < PERCENTILE(IF(($C$2:$C$442 = C2) * ($E$2:$E$442 = E2) ,$H$2:$H$442,\"\"), 0.8), 3, 4))";
                    //ws.Cells[i1, 9].FormulaArray = "=IF(H" + i1 + " < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + 
                    //    " = 1),$H$2:$H$" + lr + ",\"\"), 0.2), 1, IF(H" + i1 +
                    //" < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1),$H$2:$H$" + lr + ",\"\"), 0.5), 2, IF(H" + i1 +
                    //" < PERCENTILE(IF(($C$2:$C$" + lr + " = C" + i1 + ") * ($E$2:$E$" + lr + " = E" + i1 + ") * ($J$2:$J$" + lr + " = 1),$H$2:$H$" + lr + ",\"\"), 0.8), 3, 4)))";

                }
            }
            //c2 = (XLS.Range)ws.Cells[2, 45];
            //c2 = c2.get_Resize(rowNum, 60);
            //c2.set_Value(Type.Missing, yieldData);


            excelApp.DisplayAlerts = false;
            excelApp.Workbooks[1].Save();
            //excelApp.Workbooks[1].SaveAs(basePath + @"\Data\GemelFunds.csv", XLS.XlFileFormat.xlCSVWindows, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XLS.XlSaveAsAccessMode.xlNoChange,
            //    Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);
            excelApp.Workbooks.Close();
            excelApp.Quit();
            excelApp = null;


        }

        private void btnMakeExcelFMRLastDay_Click(object sender, RoutedEventArgs e)
        {
            update_fmr();
        }
        private void update_fmr()
        {
           
                DateTime stDatePrev;
                DateTime endDatePrev;
                MakeModelFmrLastDay(out stDatePrev, out endDatePrev);

                //DateTime ReportDate = new DateTime(2023, 12, 28);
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
                Query = @"SELECT     ML.FundID, ML.FundName, ML.ShortHebrewName, CONVERT(nvarchar(10), ML.DateLaunch,23) as DateLaunch, CONVERT(nvarchar(10),ISNULL(YZ.report_date, ML.DateLastYieldZero),23) as DateLastYieldZero,
    case when (SELECT     TOP (1) DateCloseAnnounced FROM dbMutualFund.dbo.FundList WHERE     (fund_id =ML.FundID) AND (DateCloseAnnounced <= '" + SendDate.ToString("yyyy-MM-dd") + @"')) is null then '0' else '1' end as LiquidationOrMerging,
                        ML.FundType,PC.Category1ID,  PC.Category1Name as Category1, PC.Category2ID, PC.Category2Name as Category2, PC.Category3ID, PC.Category3Name as Category3, ML.GroupID, 
                ML.GroupName, ML.NumberInGroup, ML.ExposureShares, ML.ExposureForeign, 
TES.description as ExposureSharesDescription, TEF.description as ExposureForeignDescription,ML.TrackingIndexId,ML.TrackingIndex, ML.OsafaFee, 
                    ML.LastDateManagerFeeUpdate, ML.ManagerFee, ML.FeeChangeDaily, ML.DistributionFee, 

ML.SuccessFee, ML.SuccessFeeFromYieldID, ML.SuccessFeeFromYield, ML.IsCatchUp, ML.YieldLimit, ML.ZeroSuccessFeeDateID, ML.ZeroSuccessFeeDate, ML.HurdleRateTypeId, 
ML.HurdleRateType, ML.IndexName_InterestType, HurdleRate, CurrencyLinked, 
                      ML.FixedDateFund, ML.Description, ML.LastAnnounceDayBeforeRedemtion,  FundTypeID, FundTypeName,

ML.IsTracking, ML.MinufMakor, ML.MinufMakorRatio,ML.HasifaHafuhaMakor, ML.WatchFund, ML.ForeignCurrency, ML.FundKosher, ML.FundTaxFree, 
ML.ManagerID, ML.ManagerName, ML.TaxID, TG.group_name_hebrew,ML.F131TaxCurrency ,ML.ForeignInvestmentFundPolicy,
ForeignInvestmentFundCurrencyID, ML.ForeignInvestmentFundCurrency, ML.UnlimitedFundInForeignSec, ML.dividend_payment_type, 
ML.DividendPolicy, '" + SendDate.ToString("yyyy-MM-dd") + @"' as CurrentDate, CONVERT(nvarchar(10),ML.ModelDate,23) as ModelDate, ML.TotalAssetModel, ML.IsHosting, ML.ExternalManagerID, 
                      ML.ExternalManagerName, ML.trustee_id, ML.trustee_name, ML.TrusteeFee,
                        ML.FundRedemptionCreationFee,
    ML.MER,ML.VarFee,ML.FeeFromBase,ML.FinishAdjFundAssets,ML.price_ask, ML.price_offer, ML.FundYieldYear, ML.GroupYieldYear, ML.FundYieldLastDay, ML.GroupYieldLastDay, ML.FundYieldMonth, ML.GroupYieldMonth, 
ML.Yield30d, ML.Yield30dAvg, ML.YieldFullMonth, ML.YieldFullMonthAvg
, ML.FundYield52, ML.FundStDev52, ML.FundSharp52, ML.FundYield104, ML.FundStDev104, ML.FundSharp104, 
                        ML.FundYield156, ML.FundStDev156, ML.FundSharp156, ML.FundYield260, ML.FundStDev260, ML.FundSharp260,
                    ML.FundYieldPreviousYear, ML.FundStDevPreviousYear, ML.FundSharpPreviousYear, ML.FundYieldGroup52, ML.FundStDevGroup52, 
                      ML.FundSharpGroup52, ML.FundYieldGroup104, ML.FundStDevGroup104, ML.FundSharpGroup104, ML.FundYieldGroup156, ML.FundStDevGroup156, ML.FundSharpGroup156, 
                      ML.FundYieldGroupPreviousYear, ML.FundStDevGroupPreviousYear, ML.FundSharpGroupPreviousYear,ML.FundPriceMax52, FundPriceMin52,
                      ML.UnderAvg2Year, ML.UnderZero2Year, ML.TotalAssets_0, ML.TotalAssets_1, 
                      ML.TotalAssets_2, ML.TotalAssets_3, ML.TotalAssets_4, ML.TotalAssets_5, ML.TotalAssets_6, ML.TotalAssets_7, ML.TotalAssets_8, ML.TotalAssets_9, ML.TotalAssets_10, ML.TotalAssets_11, 
                      ML.Creations_0, ML.Creations_1, ML.Creations_2, ML.Creations_3, ML.Creations_4, ML.Creations_5, ML.Creations_6, ML.Creations_7, ML.Creations_8, ML.Creations_9, ML.Creations_10, 
                      ML.Creations_11, ML.Redemptions_0, ML.Redemptions_1, ML.Redemptions_2, ML.Redemptions_3, ML.Redemptions_4, ML.Redemptions_5, ML.Redemptions_6, ML.Redemptions_7, 
                      ML.Redemptions_8, ML.Redemptions_9, ML.Redemptions_10, ML.Redemptions_11,ML.Delta1,ML.Delta2, ML.name_english, ML.ShortEnglishName,
                    ML.manager_name_english, ML.trustee_name_english, TG.group_name_english as tax_name_english, ML.DividendPolicyEnglish,
                ML.external_manager_name_english, ML.work_days
FROM         dbDiscountModel.dbo.FundModelListFMR AS ML   inner join 
dbMutualFund.dbo.tblPolicyCategory as PC on ML.GroupID = PC.GroupID inner join
dbMutualFund.dbo.tblTaxGroup as TG on ML.TaxID = TG. tax_group_id LEFT OUTER join
dbMutualFund.dbo.tblExposure as TES on  ML.ExposureShares = TES.exposure_id  LEFT OUTER join
dbMutualFund.dbo.tblExposure as TEF on ML.ExposureForeign = TEF.exposure_currency
outer apply (SELECT  top (1)   report_date
FROM         dbMutualFund.dbo.FundPolicyHistory
WHERE     (report_date > '" + SendDate.ToString("yyyy-MM-dd") + "') AND (yield_to_zero = 1) AND (fund_id = ML.FundID) order by report_date desc) YZ";
                // + " where ML.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close > '" + ReportDate.ToString("yyyy-MM-dd") + "'))";
                DataTable dt = Methods.FillTable(Query);
                dt.TableName = "FMRModel";
                string basePath = System.IO.Directory.GetCurrentDirectory();
                ClearFolder(basePath + @"\Data\FMR\");
                //    convertTableToTxtData(dt, basePath + @"\Data\FMRModel" + TodayDate.ToString("yyyyMMdd") + ".csv");
                for (int i = 0; i < dt.Rows.Count; i++)
                    for (int j = 0; j < dt.Columns.Count; j++)
                    {
                        string colType = dt.Columns[j].DataType.ToString().Substring(7);
                        if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = 0;
                        else if ((colType == "String") && Convert.IsDBNull(dt.Rows[i][j])) dt.Rows[i][j] = "";

                    }
                dt.WriteXml(basePath + @"\Data\FMR\FMRModel" + TodayDate.ToString("yyyyMMdd") + ".xml");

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
                File.Copy(basePath + @"\Data\FMRTmpl.xlsx", basePath + @"\Data\FMR\FMR" + TodayDate.ToString("yyyyMMdd") + ".xlsx", true);
                var excelApp = new XLS.Application();
                excelApp.Workbooks.Open(basePath + @"\Data\FMR\FMR" + TodayDate.ToString("yyyyMMdd") + ".xlsx");
                // Make the object visible.
                excelApp.Visible = false;
                XLS._Worksheet ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[1];
                string PrevYearRange = stDatePrev.AddDays(1).ToString("dd/MM/yy") + "-" + endDatePrev.ToString("dd/MM/yy");
                //ws.Cells[1, 85] = "תשואה של השנה הקודמת(" + PrevYearRange + ")";
                //ws.Cells[1, 86] = "סטיית תקן של השנה הקודמת(" + PrevYearRange + ")";
                //ws.Cells[1, 87] = "שארפ של השנה הקודמת(" + PrevYearRange + ")";

                //ws.Cells[1, 91] = "תשואה של השנה הקודמת(" + PrevYearRange + ")";
                //ws.Cells[1, 92] = "סטיית תקן של השנה הקודמת(" + PrevYearRange + ")";
                //ws.Cells[1, 93] = "שארפ של השנה הקודמת(" + PrevYearRange + ")";

                ws.Cells[1, 97] = "תשואת הקרן בשנה הקודמת(" + PrevYearRange + ")";
                ws.Cells[1, 98] = "סטיית תקן הקרן בשנה הקודמת(" + PrevYearRange + ")";
                ws.Cells[1, 99] = "שארפ הקרן בשנה הקודמת(" + PrevYearRange + ")";

                //ws.Cells[1, 103] = "תשואה של הקבוצה בשנה הקודמת(" + PrevYearRange + ")";
                //ws.Cells[1, 104] = "סטיית תקן של הקבוצה בשנה הקודמת(" + PrevYearRange + ")";
                //ws.Cells[1, 105] = "שארפ של הקבוצה בשנה הקודמת(" + PrevYearRange + ")";

                ws.Cells[1, 109] = "תשואת הקבוצה בשנה הקודמת(" + PrevYearRange + ")";
                ws.Cells[1, 110] = "סטיית תקן של הקבוצה בשנה הקודמת(" + PrevYearRange + ")";
                ws.Cells[1, 111] = "מדד שארפ של הקבוצה בשנה הקודמת(" + PrevYearRange + ")";

            Query= "select top 1 reportdate FROM[dbMutualFund].[dbo].[rneFundStructure] order by reportdate desc";
            DateTime startDate = Methods.GetDate(Query);
            startDate = startDate.AddDays(1);
            ws.Cells[1,152]= "הפרש פדיונות יצירות" + startDate.AddMonths(0).AddDays(-1).ToString("dd-MM-yyyy") + "\n(חודש אחרון)";
            ws.Cells[1,153] = "הפרש פדיונות יצירות" + startDate.AddMonths(-1).AddDays(-1).ToString("dd-MM-yyyy") + "\n(לפני חודשיים)";
            
            int stColumn = 0;
                for (int i = 0; i < dt.Columns.Count; i++)
                {
                    ws.Cells[2, i + 1] = dt.Columns[i].ColumnName;
                    if (dt.Columns[i].ColumnName == "TotalAssets_0") stColumn = i;
                }
                if (stColumn != 0)
                {
                    // DateTime startDate = new DateTime(SendDate.Year, SendDate.Month, 1);
                    Query = "select top 1 report_date from dbMutualFund.dbo.MarketCapitalHistory order by report_date desc";
                    startDate = Methods.GetDate(Query);
                    startDate = startDate.AddDays(1);
                    for (int i = 0; i < 12; i++)
                    {
                        switch (i)
                        {
                            case 0:
                                ws.Cells[1, stColumn + 1] = "סה\"כ נכסים\n" + startDate.AddMonths(0).AddDays(-1).ToString("dd-MM-yyyy") + "\n(חודש אחרון)";
                                break;
                            case 1:
                                ws.Cells[1, stColumn + 2] = "סה\"כ נכסים\n" + startDate.AddMonths(-1).AddDays(-1).ToString("dd-MM-yyyy") + "\n(לפני חודשיים)";
                                break;
                            default:
                                ws.Cells[1, stColumn + 1 + i] = "סה\"כ נכסים\n" + startDate.AddMonths(-i).AddDays(-1).ToString("dd-MM-yyyy") +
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
    " where Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close < '" + SendDate.ToString("yyyy-MM-dd") + "'))";
                ;
                // Policy Etf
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
                dt.WriteXml(basePath + @"\Data\FMR\FMRPolicy" + TodayDate.ToString("yyyyMMdd") + ".xml");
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
                //            Query = @"SELECT     FundID, CONVERT(nvarchar(10),HLD.Report_date,23) as Report_date, HLD.Asset_number, HLD.Full_Asset_Name, HLD.Monetary
                //FROM        dbDisCountModel.dbo.FundModelListFMR AS FL outer apply (SELECT     TOP (10) Report_date, Asset_number, Full_Asset_Name, Monetary
                //FROM       dbHolding.dbo.RwMutualMonthFundDataMagna
                //WHERE     (Asset_Code < 200) AND (Fund_id = FL.FundID) AND (YEAR(Report_date) = " + ReportDate.AddMonths(-3).Year + ") AND (MONTH(Report_date) = " + ReportDate.AddMonths(-3).Month + @")
                //ORDER BY Monetary DESC) HLD" +
                //" where FL.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close > '" + ReportDate.ToString("yyyy-MM-dd") + "'))";
                Query = @"SELECT     TOP (1) Report_date
FROM        dbHolding.dbo.RwMutualMonthFundDataMagna
ORDER BY Report_date DESC";
                DateTime ReportDateHoldings = Methods.GetDate(Query);

                //                Query = @"SELECT     FundID, CONVERT(nvarchar(10),HLD.Report_date,23) as Report_date, HLD.Asset_number, HLD.Full_Asset_Name, HLD.Monetary, 
                //         HLD.Quantity, HLD.Price, HLD.AssetCodeName
                //FROM        dbDisCountModel.dbo.FundModelListFMR AS FL outer apply (SELECT     FD.Report_date, FD.Asset_number, FD.Full_Asset_Name, FD.Monetary, 
                //        AC.AssetCodeName, FD.Quantity, FD.Price
                //FROM         dbHolding.dbo.RwMutualMonthFundDataMagna AS FD INNER JOIN
                //                      dbHolding.dbo.tblAssetCode42021 AS AC ON FD.Asset_Code = AC.AssetCode
                //WHERE     (FD.Asset_Code < 200) AND (FD.Fund_id = FL.FundID) AND (YEAR(FD.Report_date) = " + ReportDateHoldings.Year + ") AND (MONTH(FD.Report_date) = " + ReportDateHoldings.Month + @")
                //) HLD" +
                //     " where FL.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close < '" + ReportDate.ToString("yyyy-MM-dd") + "'))";
                Query = @"SELECT     FundID, CONVERT(nvarchar(10),HLD.Report_date,23) as Report_date, HLD.Asset_number, HLD.Full_Asset_Name, HLD.Monetary, 
         HLD.Quantity, HLD.Price, HLD.AssetCodeName
FROM        dbDisCountModel.dbo.FundModelListFMR AS FL outer apply (SELECT     FD.Report_date, FD.Asset_number, FD.Full_Asset_Name, FD.Monetary, 
        AC.AssetCodeName, FD.Quantity, FD.Price
FROM         dbHolding.dbo.RwMutualMonthFundDataMagna AS FD INNER JOIN
                      dbHolding.dbo.tblAssetCode42021 AS AC ON FD.Asset_Code = AC.AssetCode
WHERE     (FD.Asset_Code < 200) AND (FD.Fund_id = FL.FundID) 
AND (FD.Report_date = (select MAX(Report_date) from dbHolding.dbo.RwMutualMonthFundDataMagna where Fund_ID = FL.FundID) ) 
) HLD" +
" where FL.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close < '" + ReportDate.ToString("yyyy-MM-dd") + "'))";

                //Holdings etf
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
                dt.WriteXml(basePath + @"\Data\FMR\FMRHoldings" + TodayDate.ToString("yyyyMMdd") + ".xml");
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
                Query = @"SELECT RH.FundID, CONVERT(nvarchar(10),RH.ReportDate,23) as ReportDate, 
        case when YZ.report_date is null then RH.StarPercentile else 0 end as StarPercentile, 
        dbMutualFund.dbo.getFundFeeChangeIndex(RH.FundID, '2018-1-1') as FeeChange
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
                dt.WriteXml(basePath + @"\Data\FMR\FMRRating" + TodayDate.ToString("yyyyMMdd") + ".xml");
                rowNum = dt.Rows.Count;
                colNum = dt.Columns.Count;
                object[,] rowDataR = new object[rowNum, colNum];
                for (int i = 0; i < dt.Rows.Count; i++)
                    for (int j = 0; j < dt.Columns.Count; j++) rowDataR[i, j] = dt.Rows[i][j];

                ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[4];
                for (int i = 0; i < dt.Columns.Count; i++) ws.Cells[2, i + 1] = dt.Columns[i].ColumnName;
                c2 = (XLS.Range)ws.Cells[3, 1];
                //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
                if (rowNum > 0)
                {
                    c2 = c2.get_Resize(rowNum, colNum);
                    c2.set_Value(Type.Missing, rowDataR);
                }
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
FROM         dbDiscountModel.dbo.FundModelListFMR AS ML   ";
                //                " where ML.Fundid not in (SELECT     fund_id FROM dbMutualFund.dbo.FundList WHERE(date_close > '" + ReportDate.ToString("yyyy-MM-dd") + "'))";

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
                dt.WriteXml(basePath + @"\Data\FMR\FMRYields" + TodayDate.ToString("yyyyMMdd") + ".xml");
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

                // Series

                Query = @"SELECT     SeriesId, FundId as FundID, IssueDate
FROM dbMutualFund.dbo.HedgeSeries
WHERE(ISNULL(dateCloseorConsolidation, '2035-1-1') > GETDATE())";
                dt.Columns.Clear();
                dt = Methods.FillTable(Query);
                dt.TableName = "Series";
                dt.WriteXml(basePath + @"\Data\FMR\FMRSeries" + TodayDate.ToString("yyyyMMdd") + ".xml");
                rowNum = dt.Rows.Count;
                colNum = dt.Columns.Count;
                object[,] rowDataS = new object[rowNum, colNum];
                for (int i = 0; i < dt.Rows.Count; i++)
                    for (int j = 0; j < dt.Columns.Count; j++)
                    {
                        string colType = dt.Columns[j].DataType.ToString().Substring(7);
                        if ((colType == "Single" || colType == "Double") && Convert.IsDBNull(dt.Rows[i][j])) rowDataS[i, j] = 0;
                        else
                            rowDataS[i, j] = dt.Rows[i][j];

                    }

                //for (int i = 0; i < dt.Rows.Count; i++)
                //    for (int j = 0; j < dt.Columns.Count; j++) rowDataY[i, j] = dt.Rows[i][j];

                ws = (XLS._Worksheet)excelApp.Workbooks[1].Sheets[6];
                for (int i = 0; i < dt.Columns.Count; i++) ws.Cells[2, i + 1] = dt.Columns[i].ColumnName;
                c2 = (XLS.Range)ws.Cells[3, 1];
                //Excel.Range c2 = oSheet.get_Range("B4", vk_missing);
                c2 = c2.get_Resize(rowNum, colNum);
                c2.set_Value(Type.Missing, rowDataS);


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
                string zipPath = basePath + @"\Data\FMR" + TodayDate.ToString("yyyyMMdd") + ".zip";
                if (File.Exists(zipPath)) File.Delete(zipPath);
                ZipFile.CreateFromDirectory(basePath + @"\Data\FMR\", zipPath);
                lblMsg.Content = "End Make Excel";
            
        }

        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            if (!Environment.UserInteractive)
            {
                string Problems = "";
                try
                {
                    update_fmr();
                }
                catch (Exception ex)
                {
                    Problems = ex.ToString();
                }
                
                SendUserMail("gabim@praedicta.com;amosp@praedicta.com", "", "Madke Fmr File " + ((Problems == "") ? "Success" : "Failure"), Problems.ToString());
                this.Close();
            }

        }
        private static void SendUserMail(string Address, string Attach, string MsgSubject, string MsgBody)
        {
            MailAddress from = new MailAddress("predicta@bezeqint.net", "Praedicta");
            MailAddressCollection to = new MailAddressCollection();
            char[] delimeter = { ';' };
            MailAddress toi = new MailAddress(Address.Split(delimeter)[0]);
            MailMessage message = new MailMessage(from, toi);
            for (int i = 1; i < Address.Split(delimeter).Length; i++)
            {
                toi = new MailAddress(Address.Split(delimeter)[i]);
                message.To.Add(toi);
            }
            // message.Subject = "Using the SmtpClient class.";
            message.Subject = MsgSubject;
            message.IsBodyHtml = true;
            message.Body = MsgBody;
            SmtpClient client = new SmtpClient("out.bezeqint.net");

            // Include credentials if the server requires them.
            client.Credentials = new System.Net.NetworkCredential("predicta", "CCcc102030");
            try
            {
                client.Timeout = 500000;
                client.Send(message);
            }
            catch (Exception ex)
            {
                //MessageBox.Show("The following exception occurred: " + ex.ToString());
                ////check the InnerException
                //while (ex.InnerException != null)
                //{
                //    MessageBox.Show("The following InnerException reported: " + ex.InnerException.ToString());
                //    ex = ex.InnerException;
                //}
            }


        }

    }
}
