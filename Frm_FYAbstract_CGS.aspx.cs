using ClosedXML.Excel;
using DocumentFormat.OpenXml.Bibliography;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Spreadsheet;
using iTextSharp.text.pdf;
using System;
using System.Activities;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.Script.Services;
using System.Web.Services;
using System.Web.UI;
using System.Web.UI.WebControls;

public partial class Frm_FYAbstract_CGS : System.Web.UI.Page
{
    static DataTable dt = new DataTable();
    static SqlCmd SqlCmd = new SqlCmd();
    static string[] Param = new string[30];
    static string[] PName = new string[30];
    static int Count = 0;
    static string login_user = "";
    static string companyn = "";
    static string userId = "";

    protected void Page_Load(object sender, EventArgs e)
    {
        if (HttpContext.Current.Session["UserId"] == null)
        {
            Response.Redirect("/Login.aspx");
        }
        else
        {
            string login_user = HttpContext.Current.Session["USERNAME"].ToString();
            userId = HttpContext.Current.Session["UserId"].ToString();
            ClientScript.RegisterStartupScript(this.GetType(), "setUserId",
                 "var loggedUserId = '" + userId + "';", true);
            companyn = HttpContext.Current.Session["StackHolderId"].ToString();
        }
        if (!IsPostBack)
        {

        }
    }

    public class DesignationModel
    {
        public string ID { get; set; }
        public string Name { get; set; }
    }

    [WebMethod]
    public static List<DesignationModel> Get_GenName()
    {
        List<DesignationModel> list = new List<DesignationModel>();
        DataTable dt = SqlCmd.SelectDataCGS("SP_BIND_GENERATION_NAME_Q1", null, null, 0);

        foreach (DataRow dr in dt.Rows)
        {
            list.Add(new DesignationModel()
            {
                ID = dr["BILL_TYPE_ID"].ToString(),
                Name = dr["BILL_TYPE"].ToString()
            });
        }
        return list;
    }



    [WebMethod]
    public static List<object> GetGenerationTypes()
    {
        try
        {
            DataTable dt = SqlCmd.SelectDatakpcl("SP_GET_GENERATION_TYPES", null, null, 0);

            var list = new List<object>();
            foreach (DataRow row in dt.Rows)
            {
                list.Add(new
                {
                    GID = row["GID"].ToString(),
                    GNAME = row["GNAME"].ToString()
                });
            }
            return list;
        }
        catch (Exception ex)
        {
            throw new Exception("Error fetching generation types: " + ex.Message);
        }
    }

    [WebMethod]
    public static List<DesignationModel> get_PlantName(string ddlGenId)
    {
        List<DesignationModel> list = new List<DesignationModel>();
        Param[0] = ddlGenId;
        PName[0] = "@BILL_TYPE_ID";
        DataTable dt = SqlCmd.SelectDataCGS("SP_BIND_PLANT_NAME_Q1", Param, PName, 1);

        foreach (DataRow dr in dt.Rows)
        {
            list.Add(new DesignationModel()
            {
                ID = dr["SCH_ID"].ToString(),
                Name = dr["PLANTNAME"].ToString()
            });
        }
        return list;
    }


    [WebMethod]
    [ScriptMethod(ResponseFormat = ResponseFormat.Json)]
    public static string GetMescomBill(string FinancialYear, string SCH_ID, string GenId, string GenType,
        string Status, string GenName, string Escoms, string Escom_Id)
    {
        try
        {
            int startYear = Convert.ToInt32(FinancialYear.Split('-')[0]);
            int endYear = startYear + 1;

            List<string> months = new List<string>
        {
            "Apr-" + startYear, "May-" + startYear, "Jun-" + startYear,
            "Jul-" + startYear, "Aug-" + startYear, "Sep-" + startYear,
            "Oct-" + startYear, "Nov-" + startYear, "Dec-" + startYear,
            "Jan-" + endYear, "Feb-" + endYear, "Mar-" + endYear
        };

            List<string> PAF_PeakHours = new List<string>(); 
            List<string> PAF_Off_PeakHours = new List<string>();

            int[] fyMonthNos = { 4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3 };

            DataTable dt = SqlCmd.SelectDataCGS("SP_GET_MESCOM_BILL",
                new string[] { FinancialYear, SCH_ID },
                new string[] { "@FinancialYear", "@SCH_ID" }, 2);

            if (dt == null || dt.Rows.Count == 0)
                return new JavaScriptSerializer().Serialize(new { status = "NO_DATA" });

            var rows = new List<Dictionary<string, object>>();

            var dataMap = dt.AsEnumerable()
                .GroupBy(r => r["Description"].ToString())
                .ToDictionary(g => g.Key, g => g.ToList());


            List<string> excelOrder = new List<string>
{
    //"Annual Fixed Cost",
    "Supply Capacity Charges",
    "C-PAF",
    "PAF-Peak Hours",
    "PAF-Off-Peak Hours",
    "NAPAF",
    "Capacity Charges - Peak Hours",
    "Capacity Charges - Off Peak Hours",
    "Suppli. Capacity Charges",
    "Cuml.Karnataka share allocation",
    "Karnataka share allocation-Peak",
    "Karnataka share allocation-Off Peak"
};

            Func<string, int, decimal> GetVal = (desc, monthNo) =>
            {
                if (!dataMap.ContainsKey(desc)) return 0m;

                var r = dataMap[desc].FirstOrDefault(x =>
                    x["MonthNo"] != DBNull.Value &&
                    Convert.ToInt32(x["MonthNo"]) == monthNo);

                return r != null && r["Value"] != DBNull.Value
                    ? Convert.ToDecimal(r["Value"])
                    : 0m;
            };

            decimal FY_NAPAF = 0m;
            if (dataMap.ContainsKey("NAPAF"))
            {
                FY_NAPAF = dataMap["NAPAF"]
                    .Where(x => x["Value"] != DBNull.Value)
                    .Select(x => Convert.ToDecimal(x["Value"]))
                    .FirstOrDefault();
            }

            decimal FY_FIXED_COST = 0m;
            if (dataMap.ContainsKey("Annual Fixed Cost"))
            {
                FY_FIXED_COST = dataMap["Annual Fixed Cost"]
                    .Where(x => x["Value"] != DBNull.Value)
                    .Select(x => Convert.ToDecimal(x["Value"]))
                    .FirstOrDefault();
            }

            var fixedCostRow = new Dictionary<string, object>();
            fixedCostRow["SlNo"] = "I";
            fixedCostRow["Description"] = "Annual Fixed Cost";

            decimal fixedCostFY = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                fixedCostRow[months[i]] = FY_FIXED_COST;
                fixedCostFY += FY_FIXED_COST;
            }

            fixedCostRow["FY_Total"] = fixedCostFY;
            rows.Add(fixedCostRow);

            /* var groups = dt.AsEnumerable()
                 .Where(r => r["Description"].ToString() != "Annual Fixed Cost")
                 .GroupBy(r => new { SlNo = r["SlNo"].ToString(), Desc = r["Description"].ToString() });

             foreach (var g in groups)
             {
                 var row = new Dictionary<string, object>();
                 row["SlNo"] = g.Key.SlNo;
                 row["Description"] = g.Key.Desc;

                 decimal fyTotal = 0m;

                 for (int i = 0; i < months.Count; i++)
                 {
                     int mNo = fyMonthNos[i];

                     var match = g.FirstOrDefault(r =>
                         r["MonthNo"] != DBNull.Value &&
                         Convert.ToInt32(r["MonthNo"]) == mNo);

                     decimal val = match != null && match["Value"] != DBNull.Value
                         ? Convert.ToDecimal(match["Value"])
                         : 0m;

                     fyTotal += val;
                     row[months[i]] = val;
                 }

                 row["FY_Total"] = fyTotal;
                 rows.Add(row);
             }*/

            var peakRow = new Dictionary<string, object>();
            var offPeakRow = new Dictionary<string, object>();
            var SuppliPeakRow = new Dictionary<string, object>();


            peakRow["SlNo"] = "";
            peakRow["Description"] = "Capacity Charges - Peak Hours";

            decimal peakFY = 0m;
            decimal PCCPH = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal PAFPeak = GetVal("PAF-Peak Hours", mNo);

                decimal val = 0m;

                if (FY_NAPAF != 0m)
                {
                    if (mNo == 4)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 12m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 12m)), 0) - PCCPH;
                    }
                    else if (mNo == 5)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 6m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 6m)), 0) - PCCPH;
                    }
                    else if (mNo == 6)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 4m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 4m)), 0) - PCCPH;
                    }
                    else if (mNo == 7)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 3m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 3m)), 0) - PCCPH;
                    }
                    else if (mNo == 8)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (5m / 12m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (5m / 12m)), 0) - PCCPH;
                    }
                    else if (mNo == 9)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 4m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 4m)), 0) - PCCPH;
                    }
                    else if (mNo == 10)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 4m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 4m)), 0) - PCCPH;
                    }
                    else if (mNo == 11)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 4m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 4m)), 0) - PCCPH;
                    }
                    else if (mNo == 12)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 4m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 4m)), 0) - PCCPH;
                    }
                    else if (mNo == 1)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 4m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 4m)), 0) - PCCPH;
                    }
                    else if (mNo == 2)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 4m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 4m)), 0) - PCCPH;
                    }
                    else if (mNo == 3)
                    {
                        val = Math.Round(Math.Min((0.2m * FY_FIXED_COST) * (1m / 4m) * (PAFPeak / FY_NAPAF), (0.2m * FY_FIXED_COST) * (1m / 4m)), 0) - PCCPH;
                    }
                }

                PAF_PeakHours.Add(val.ToString());
                PCCPH += val;
                peakFY += val;
                peakRow[months[i]] = val;
            }

            peakRow["FY_Total"] = peakFY;
            // rows.Add(peakRow);



            offPeakRow["SlNo"] = "";
            offPeakRow["Description"] = "Capacity Charges - Off Peak Hours";

            decimal offPeakFY = 0m;
            decimal OFFPCCPH = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal OFFPeak = GetVal("PAF-Off-Peak Hours", mNo);

                decimal val = 0m;

                if (FY_NAPAF != 0m)
                {
                    if (mNo == 4)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 12m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 12m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 5)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 6m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 6m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 6)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 7)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 3m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 3m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 8)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (5m / 12m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (5m / 12m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 9)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 10)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 11)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 12)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 1)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 2)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - OFFPCCPH;
                    }
                    else if (mNo == 3)
                    {
                        val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - OFFPCCPH;
                    }
                }
                PAF_Off_PeakHours.Add(val.ToString());
                OFFPCCPH += val;
                offPeakFY += val;
                offPeakRow[months[i]] = val;
            }

            offPeakRow["FY_Total"] = offPeakFY;
            // rows.Add(offPeakRow);

            List<string> SuppliPeakRowList = new List<string>();

            SuppliPeakRow["SlNo"] = "";
            SuppliPeakRow["Description"] = "Suppli.Capacity Charges";
            decimal offSuppli = 0m;
            decimal SuppliPCCPH = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];
                decimal OFFPeak = GetVal("PAF-Off-Peak Hours", mNo);
                decimal val = 0m;


                //  = +ROUND(MIN(D6 * (1 / 12) * (D7 / D10), D6 * (1 / 12)), 0)
                /*  if (FY_NAPAF != 0m)
                  {
                      if (mNo == 4)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 12m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 12m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 5)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 6m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 6m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 6)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 7)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 3m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 3m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 8)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (5m / 12m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (5m / 12m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 9)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 10)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 11)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 12)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 1)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 2)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - SuppliPCCPH;
                      }
                      else if (mNo == 3)
                      {
                          val = Math.Round(Math.Min((0.8m * FY_FIXED_COST) * (1m / 4m) * (OFFPeak / FY_NAPAF), (0.8m * FY_FIXED_COST) * (1m / 4m)), 0) - SuppliPCCPH;
                      }
                  }*/
                val = 0m;
                SuppliPeakRowList.Add(val.ToString());
                SuppliPCCPH += val;
                offSuppli += val;
                SuppliPeakRow[months[i]] = val;
            }

            SuppliPeakRow["FY_Total"] = offSuppli;
            // rows.Add(SuppliPeakRow);


            //rows = new List<Dictionary<string, object>>();

            /* foreach (string desc in excelOrder)
             {
                 var row = new Dictionary<string, object>();
                 row["SlNo"] = "";
                 row["Description"] = desc;

                 decimal fyTotal = 0m;

                 for (int i = 0; i < months.Count; i++)
                 {
                     int mNo = fyMonthNos[i];
                     decimal val = 0m;

                     if (desc == "Annual Fixed Cost")
                         val = FY_FIXED_COST;

                     else if (desc == "Capacity Charges - Peak Hours")
                         val = peakRow.ContainsKey(months[i]) ? Convert.ToDecimal(peakRow[months[i]]) : 0m;

                     else if (desc == "Capacity Charges - Off Peak Hours")
                         val = offPeakRow.ContainsKey(months[i]) ? Convert.ToDecimal(offPeakRow[months[i]]) : 0m;

                     else if (desc == "Suppli. Capacity Charges")
                         val = SuppliPeakRow != null && SuppliPeakRow.ContainsKey(months[i])
                             ? Convert.ToDecimal(SuppliPeakRow[months[i]])
                             : 0m;


                     else
                         val = GetVal(desc, mNo);

                     fyTotal += val;
                     row[months[i]] = val;
                 }

                 row["FY_Total"] = fyTotal;
                 rows.Add(row);
             }
 */


            /* foreach (string desc in excelOrder)
             {
                 var row = new Dictionary<string, object>();
                 if (desc == "Supply Capacity Charges")
                 {
                     row["SlNo"] = "II";
                 }

                 else
                 {
                     row["SlNo"] = "";
                 }
                 row["Description"] = desc;

                 decimal fyTotal = 0m;

                 for (int i = 0; i < months.Count; i++)
                 {
                     int mNo = fyMonthNos[i];
                     decimal val = 0m;

                     if (desc == "Annual Fixed Cost")
                         val = FY_FIXED_COST;

                     else if (desc == "Capacity Charges - Peak Hours")
                         val = peakRow.ContainsKey(months[i]) ? Convert.ToDecimal(peakRow[months[i]]) : 0m;

                     else if (desc == "Capacity Charges - Off Peak Hours")
                         val = offPeakRow.ContainsKey(months[i]) ? Convert.ToDecimal(offPeakRow[months[i]]) : 0m;

                     else if (desc == "Suppli. Capacity Charges")
                         val = SuppliPeakRow.ContainsKey(months[i]) ? Convert.ToDecimal(SuppliPeakRow[months[i]]) : 0m;

                     else
                         val = GetVal(desc, mNo);

                     fyTotal += val;
                     row[months[i]] = val;
                 }

                 row["FY_Total"] = fyTotal;
                 rows.Add(row);
             }*/



            // Declare all the lists at the beginning of your method
            List<string> Supply_Capacity_Charges_List = new List<string>();
            List<string> C_PAF_List = new List<string>();
            List<string> PAF_Peak_Hours_List = new List<string>();
            List<string> PAF_Off_Peak_Hours_List = new List<string>();
            List<string> NAPAF_List = new List<string>();
            List<string> Capacity_Charges_Peak_Hours_List = new List<string>();
            List<string> Capacity_Charges_Off_Peak_Hours_List = new List<string>();
            List<string> Suppli_Capacity_Charges_List = new List<string>();
            List<string> Cuml_Karnataka_Share_Allocation_List = new List<string>();
            List<string> Karnataka_Share_Allocation_Peak_List = new List<string>();
            List<string> Karnataka_Share_Allocation_Off_Peak_List = new List<string>();

            // Then modify your foreach loop to populate these lists:
            foreach (string desc in excelOrder)
            {
                var row = new Dictionary<string, object>();
                if (desc == "Supply Capacity Charges")
                {
                    row["SlNo"] = "II";
                }
                else
                {
                    row["SlNo"] = "";
                }
                row["Description"] = desc;

                decimal fyTotal = 0m;

                for (int i = 0; i < months.Count; i++)
                {
                    int mNo = fyMonthNos[i];
                    decimal val = 0m;

                    if (desc == "Annual Fixed Cost")
                        val = FY_FIXED_COST;

                    else if (desc == "Capacity Charges - Peak Hours")
                        val = peakRow.ContainsKey(months[i]) ? Convert.ToDecimal(peakRow[months[i]]) : 0m;

                    else if (desc == "Capacity Charges - Off Peak Hours")
                        val = offPeakRow.ContainsKey(months[i]) ? Convert.ToDecimal(offPeakRow[months[i]]) : 0m;

                    else if (desc == "Suppli. Capacity Charges")
                        val = SuppliPeakRow.ContainsKey(months[i]) ? Convert.ToDecimal(SuppliPeakRow[months[i]]) : 0m;

                    else
                        val = GetVal(desc, mNo);

                    fyTotal += val;
                    row[months[i]] = val;

                    switch (desc)
                    {
                        /*case "Supply Capacity Charges":
                            Supply_Capacity_Charges_List.Add(val.ToString());
                            break;
                        case "C-PAF":
                            C_PAF_List.Add(val.ToString());
                            break;*/
                        case "PAF-Peak Hours":
                            PAF_Peak_Hours_List.Add(val.ToString());
                            break;
                        case "PAF-Off-Peak Hours":
                            PAF_Off_Peak_Hours_List.Add(val.ToString());
                            break;
                        case "NAPAF":
                            NAPAF_List.Add(val.ToString());
                            break;
                       /* case "Capacity Charges - Peak Hours":
                            Capacity_Charges_Peak_Hours_List.Add(val.ToString());
                            break;
                        case "Capacity Charges - Off Peak Hours":
                            Capacity_Charges_Off_Peak_Hours_List.Add(val.ToString());
                            break;*/
                        case "Suppli. Capacity Charges":
                            Suppli_Capacity_Charges_List.Add(val.ToString());
                            break;
                        case "Cuml.Karnataka share allocation":
                            Cuml_Karnataka_Share_Allocation_List.Add(val.ToString());
                            break;
                        case "Karnataka share allocation-Peak":
                            Karnataka_Share_Allocation_Peak_List.Add(val.ToString());
                            break;
                        case "Karnataka share allocation-Off Peak":
                            Karnataka_Share_Allocation_Off_Peak_List.Add(val.ToString());
                            break;
                    }
                }

                row["FY_Total"] = fyTotal;
                rows.Add(row);
            }


            DataTable dt1 = SqlCmd.SelectDataCGS("SP_GET_FORMULAE",
            new string[] { SCH_ID },
            new string[] { "@SCH_ID" }, 1);

            string Formula = dt1.Rows.Count > 0 ? dt1.Rows[0]["FORMULA"].ToString() : "";

            var formulaRow = new Dictionary<string, object>();
            formulaRow["SlNo"] = "III";
            formulaRow["Description"] = "Formula";

            foreach (var m in months)
            {
                formulaRow[m] = "";
            }

            formulaRow["FY_Total"] = "ECR=" + Formula;

            rows.Add(formulaRow);


            DataTable dt2 = SqlCmd.SelectDataCGS("SP_GET_ECRTERMS",
   new string[] { FinancialYear, SCH_ID },
                new string[] { "@FYEAR", "@SCH_ID" }, 2);


            var termMap = dt2.AsEnumerable()
    .GroupBy(r => r["TERM_HEAD"].ToString())
    .ToDictionary(g => g.Key, g => g.ToList());


            Func<string, int, decimal> GetTermVal = (term, monthNo) =>
            {
                if (!termMap.ContainsKey(term)) return 0m;

                var r = termMap[term].FirstOrDefault(x =>
                    x["MONTH_YEAR"] != DBNull.Value &&
                    Convert.ToDateTime(x["MONTH_YEAR"]).Month == monthNo);

                return r != null && r["TERM_VALUE"] != DBNull.Value
                    ? Convert.ToDecimal(r["TERM_VALUE"])
                    : 0m;
            };



            if (dt2 != null && dt2.Rows.Count > 0)
            {
                var termHeads = dt2.AsEnumerable()
                    .Select(r => r["TERM_HEAD"].ToString())
                    .Distinct()
                    .ToList();

                foreach (string term in termHeads)
                {
                    var row = new Dictionary<string, object>();
                    row["SlNo"] = "";
                    row["Description"] = term;

                    decimal fyTotal = 0m;

                    for (int i = 0; i < months.Count; i++)
                    {
                        int mNo = fyMonthNos[i];
                        decimal val = GetTermVal(term, mNo);

                        fyTotal += val;
                        row[months[i]] = val;
                    }

                    row["FY_Total"] = fyTotal;
                    rows.Add(row);
                }
            }

            var ecrRow = new Dictionary<string, object>();
            ecrRow["SlNo"] = "";
            ecrRow["Description"] = "ECR";

            decimal ecrFYTotal = 0m;


            string cleanFormula = Formula
                .Replace("ECR=", "")
                .Replace(" ", "")
                .Replace("(", "")
                .Replace(")", "");

            var matches = Regex.Matches(cleanFormula, @"([+\-\*\/]?)\s*([A-Za-z0-9_]+)");

            List<string> EcrList = new List<string>();

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];
                decimal ecrValue = 0m;

                foreach (Match match in matches)
                {
                    string op = match.Groups[1].Value;
                    string term = match.Groups[2].Value;

                    if (termMap.ContainsKey(term))
                    {
                        decimal termVal = GetTermVal(term, mNo);

                        if (op == "-")
                            ecrValue -= termVal;
                        else
                            ecrValue += termVal;
                    }
                }

                ecrFYTotal += ecrValue;
                ecrRow[months[i]] = ecrValue;

                EcrList.Add(ecrValue.ToString());
            }

            ecrRow["FY_Total"] = ecrFYTotal;
            rows.Add(ecrRow);
            string ESCOMID = HttpContext.Current.Session["Escoms"] == null ? "" : HttpContext.Current.Session["Escoms"].ToString();


            //string ESCOMID = HttpContext.Current.Session["Escoms"]?.ToString()??"";


            if (ESCOMID == null || ESCOMID == "")
            {
                return "login";
                //HttpContext.Current.Response.Redirect("/Login.aspx");
            }

            DataTable dt3 = SqlCmd.SelectDataCGS(
                "SP_GET_GOK_ALLOCATIONS",
                new string[] { FinancialYear },
                new string[] { "@FYEAR" }, 1
            );

            string Perc = dt3.Rows[0][ESCOMID].ToString();


            int startYear1 = int.Parse(FinancialYear.Split('-')[0]);
            int endYear1 = int.Parse(FinancialYear.Split('-')[1]);

            DateTime fromDate = new DateTime(startYear1, 4, 1);
            DateTime toDate = new DateTime(endYear1, 3, 31);


            DataTable dt4 = SqlCmd.SelectDataCGS(
                "SP_GET_KAR_PERCENTAGE",
                new string[] { GenId, SCH_ID, fromDate.ToString("yyyy-MM-dd"), toDate.ToString("yyyy - MM - dd") },
                new string[] { "@BILL_TYPE_ID", "@SCH_ID", "@fromDate", "@toDate" }, 4);


            Dictionary<int, decimal> SCTMonthMap = dt4.AsEnumerable()
    .Where(r => r["MONTH_YEAR"] != DBNull.Value)
    .GroupBy(r =>
        DateTime.ParseExact(
            r["MONTH_YEAR"].ToString(),
            "MMM-yyyy",
            CultureInfo.InvariantCulture
        ).Month
    )
    .ToDictionary(
        g => g.Key,
        g => g.Sum(x =>
            x["ENG_TOTAL"] != DBNull.Value
                ? Convert.ToDecimal(x["ENG_TOTAL"])
                : 0m
        )
    );
            List<string> SCHRowList = new List<string>();

            var SCHRow = new Dictionary<string, object>();
            SCHRow["SlNo"] = "V";
            SCHRow["Description"] = "Scheduled ENERGY-TPS II Stg I";

            decimal SCHFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal val = SCTMonthMap.ContainsKey(mNo)
                    ? SCTMonthMap[mNo]
                    : 0m;

                SCHRowList.Add(val.ToString());
                SCHRow[months[i]] = val;
                SCHFYTotal += val;
            }

            SCHRow["FY_Total"] = SCHFYTotal;

            rows.Add(SCHRow);



            Dictionary<int, decimal> karMonthMap = dt4.AsEnumerable()
    .Where(r => r["MONTH_YEAR"] != DBNull.Value)
    .GroupBy(r =>
        DateTime.ParseExact(
            r["MONTH_YEAR"].ToString(),
            "MMM-yyyy",
            CultureInfo.InvariantCulture
        ).Month
    )
    .ToDictionary(
        g => g.Key,
        g => g.Sum(x =>
            x["ENG_KAR_VALUE"] != DBNull.Value
                ? Convert.ToDecimal(x["ENG_KAR_VALUE"])
                : 0m
        )
    );

            List<string> karRowList = new List<string>();

            var karRow = new Dictionary<string, object>();
            karRow["SlNo"] = "";
            karRow["Description"] = "Karnataka";

            decimal karFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal val = karMonthMap.ContainsKey(mNo)
                    ? karMonthMap[mNo]
                    : 0m;

                karRowList.Add(val.ToString());
                karRow[months[i]] = val;
                karFYTotal += val;
            }

            karRow["FY_Total"] = karFYTotal;

            rows.Add(karRow);


            List<string> Escom_PercRowList = new List<string>();

            /*decimal percentage = Convert.ToDecimal(Perc);*/

            decimal percentage = Convert.ToDecimal(7.470);

            var karPercentRow = new Dictionary<string, object>();
            karPercentRow["SlNo"] = "";
            karPercentRow["Description"] = "MESCOM Share @ 7.470%";

            decimal percentFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal baseVal = karMonthMap.ContainsKey(mNo)
                    ? karMonthMap[mNo]
                    : 0m;

                decimal calcVal = Math.Round(baseVal * percentage / 100m, 0);

                Escom_PercRowList.Add(calcVal.ToString());
                karPercentRow[months[i]] = calcVal;
                percentFYTotal += calcVal;
            }

            karPercentRow["FY_Total"] = percentFYTotal;
            rows.Add(karPercentRow);


            List<string> EnergyList = new List<string>();

            var EnergyPercentRow = new Dictionary<string, object>();
            EnergyPercentRow["SlNo"] = "";
            EnergyPercentRow["Description"] = "Energy";

            decimal EnergyFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal baseVal = karMonthMap.ContainsKey(mNo)
                    ? karMonthMap[mNo]
                    : 0m;

                decimal calcVal = Math.Round(baseVal * percentage / 100m, 0);

                EnergyList.Add(calcVal.ToString());
                EnergyPercentRow[months[i]] = calcVal;
                EnergyFYTotal += calcVal;
            }


            EnergyPercentRow["FY_Total"] = EnergyFYTotal;
            rows.Add(EnergyPercentRow);


            DataTable dt5 = SqlCmd.SelectDataCGS(
    "SP_GET_CGS_PER_ALC",
    new string[] { SCH_ID, fromDate.ToString("yyyy-MM-dd"), toDate.ToString("yyyy-MM-dd") },
    new string[] { "@SCH_ID", "@StartDate", "@EndDate" }, 3);

            Dictionary<int, decimal> peakPercentMap = dt5.AsEnumerable()
    .GroupBy(r => Convert.ToDateTime(r["MONTH_YEAR"]).Month)
    .ToDictionary(
        g => g.Key,
        g => g
            .Where(x => x["PEAK_KAR"] != DBNull.Value)
            .Select(x => Convert.ToDecimal(x["PEAK_KAR"]))
            .DefaultIfEmpty(0m)
            .Average()
    );

            int slNo = 1;


            List<string> ChargesPeakHoursList = new List<string>();
            List<string> Charges_OffPeakHoursList = new List<string>();
            List<string> EnergyChargesRowList = new List<string>();


            var ChargesPeakHours = new Dictionary<string, object>();
            ChargesPeakHours["SlNo"] = slNo++;

            ChargesPeakHours["Description"] = "Capacity Charges-Peak Hours";

            decimal ChargesPeakFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal PeakHours = 0m;
                decimal ph;

                if (i < PAF_PeakHours.Count && decimal.TryParse(PAF_PeakHours[i], out ph))
                    PeakHours = ph;

                decimal peakPercent = peakPercentMap.ContainsKey(mNo)
                    ? peakPercentMap[mNo]
                    : 0m;

                decimal calcVal = Math.Round(
                    PeakHours * ((peakPercent / 100m) * (7.97m / 100m)),
                    0
                );

                ChargesPeakHoursList.Add(calcVal.ToString());
                ChargesPeakHours[months[i]] = calcVal;
                ChargesPeakFYTotal += calcVal;
            }

            ChargesPeakHours["FY_Total"] = ChargesPeakFYTotal;
            rows.Add(ChargesPeakHours);


            DataTable dt6 = SqlCmd.SelectDataCGS(
                "SP_GET_CGS_OffPER_ALC",
                new string[] { SCH_ID, fromDate.ToString("yyyy-MM-dd"), toDate.ToString("yyyy-MM-dd") },
                new string[] { "@SCH_ID", "@StartDate", "@EndDate" }, 3
            );

            Dictionary<int, decimal> OffpeakPercentMap = dt6.AsEnumerable()
                .GroupBy(r => Convert.ToDateTime(r["MONTH_YEAR"]).Month)
                .ToDictionary(
                    g => g.Key,
                    g => g.Where(x => x["OFF_PEAK_KAR"] != DBNull.Value)
                          .Select(x => Convert.ToDecimal(x["OFF_PEAK_KAR"]))
                          .DefaultIfEmpty(0m)
                          .Average()
                );


            var Charges_OffPeakHours = new Dictionary<string, object>();
            Charges_OffPeakHours["SlNo"] = slNo++;
            Charges_OffPeakHours["Description"] = "Capacity Charges-Off Peak Hours";

            
            decimal Charges_OffPeakFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal PeakHours = 0m;
                decimal ph;

                if (i < EnergyList.Count && decimal.TryParse(EnergyList[i], out ph))
                    PeakHours = ph;

                decimal peakPercent = OffpeakPercentMap.ContainsKey(mNo)
                    ? OffpeakPercentMap[mNo]
                    : 0m;

                decimal calcVal = Math.Round(
                    PeakHours * ((peakPercent / 100m) * (7.97m / 100m)),
                    0
                );

                Charges_OffPeakHoursList.Add(calcVal.ToString());
                Charges_OffPeakHours[months[i]] = calcVal;
                Charges_OffPeakFYTotal += calcVal;
            }

            Charges_OffPeakHours["FY_Total"] = Charges_OffPeakFYTotal;
            rows.Add(Charges_OffPeakHours);


            DataTable dt8 = SqlCmd.SelectDataCGS(
               "SP_Cuml_Karnataka",
               new string[] { SCH_ID, fromDate.ToString("yyyy-MM-dd"), toDate.ToString("yyyy-MM-dd") },
               new string[] { "@SCH_ID", "@StartDate", "@EndDate" }, 3
           );

            Dictionary<int, decimal> Cuml_KarnatakaMap = dt8.AsEnumerable()
                .GroupBy(r => Convert.ToDateTime(r["MONTH_YEAR"]).Month)
                .ToDictionary(
                    g => g.Key,
                    g => g.Where(x => x["PEAK_KAR"] != DBNull.Value)
                          .Select(x => Convert.ToDecimal(x["PEAK_KAR"]))
                          .DefaultIfEmpty(0m)
                          .Average()
                );

            var Supli_CapacityRow = new Dictionary<string, object>();
            Supli_CapacityRow["SlNo"] = slNo++;
            Supli_CapacityRow["Description"] = "Supli.Capacity Charges";

            decimal Supli_CapacityRowFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal PeakHours = 0m;
                decimal ph;

                // = +ROUND(D13 * (ROUND(D14 * 7.47 %, 6)), 0)

                if (i < EnergyList.Count && decimal.TryParse(SuppliPeakRowList[i], out ph))
                {
                    PeakHours = ph;
                }

                decimal peakPercent = Cuml_KarnatakaMap.ContainsKey(mNo)
                    ? Cuml_KarnatakaMap[mNo]
                    : 0m;

                decimal calcVal = Math.Round(
                    PeakHours * ((peakPercent / 100m) * (7.97m / 100m)),
                    0
                );

                Charges_OffPeakHoursList.Add(calcVal.ToString());
                Supli_CapacityRow[months[i]] = calcVal;
                Supli_CapacityRowFYTotal += calcVal;
            }

            Supli_CapacityRow["FY_Total"] = Supli_CapacityRowFYTotal;
            rows.Add(Supli_CapacityRow);



            var EnergyChargesRow = new Dictionary<string, object>();
            EnergyChargesRow["SlNo"] = slNo++;
            EnergyChargesRow["Description"] = "Energy Charges";


            decimal EnergyChargesFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                decimal PeakHours1 = 0m;
                decimal EcrValue = 0m;
                decimal ph;

                if (i < PAF_Off_PeakHours.Count && decimal.TryParse(PAF_Off_PeakHours[i], out ph))
                    PeakHours1 = ph;

                if (i < EcrList.Count && decimal.TryParse(EcrList[i], out ph))
                    EcrValue = ph;

                decimal calcVal = Math.Round(PeakHours1 * EcrValue / 100m, 0);

                EnergyChargesRowList.Add(calcVal.ToString());
                EnergyChargesRow[months[i]] = calcVal;
                EnergyChargesFYTotal += calcVal;
            }

            EnergyChargesRow["FY_Total"] = EnergyChargesFYTotal;
            rows.Add(EnergyChargesRow);


            DataTable dt7 = SqlCmd.SelectDataCGS(
                "SP_TRANS_ADDITIONAL_CHARGES",
                new string[] { GenId, SCH_ID, fromDate.ToString("yyyy-MM-dd"), toDate.ToString("yyyy-MM-dd") },
                new string[] { "@BILL_TYPE_ID", "@SCH_ID", "@fromDate", "@toDate" }, 4);

            var addChargeMap = dt7.AsEnumerable()
                .GroupBy(r => r["CHARGECODE"].ToString())
                .ToDictionary(
                    g => g.Key,
                    g => g.ToDictionary(
                        r => Convert.ToDateTime(r["MONTHYEAR"]).Month,
                        r => r["AMOUNT"] != DBNull.Value ? Convert.ToDecimal(r["AMOUNT"]) : 0m
                    )
                );


            Dictionary<int, decimal> additionalChargesByMonth = new Dictionary<int, decimal>();

            foreach (var charge in addChargeMap)
            {
                var row = new Dictionary<string, object>();
                row["SlNo"] = slNo++;
                row["Description"] = charge.Key;

                decimal fyTotal = 0m;

                for (int i = 0; i < months.Count; i++)
                {
                    int mNo = fyMonthNos[i];

                    decimal val = charge.Value.ContainsKey(mNo)
                        ? charge.Value[mNo]
                        : 0m;

                    row[months[i]] = val;
                    fyTotal += val;

                    if (!additionalChargesByMonth.ContainsKey(mNo))
                        additionalChargesByMonth[mNo] = 0m;

                    additionalChargesByMonth[mNo] += val;
                }

                row["FY_Total"] = fyTotal;
                rows.Add(row);
            }


            List<string> ShareRowList = new List<string>();

            var ShareRow = new Dictionary<string, object>();
            ShareRow["SlNo"] = "";
            ShareRow["Description"] = "TOTAL MESCOM SHARE";

            decimal ShareRowFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal p = i < ChargesPeakHoursList.Count ? Convert.ToDecimal(ChargesPeakHoursList[i]) : 0m;
                decimal o = i < Charges_OffPeakHoursList.Count ? Convert.ToDecimal(Charges_OffPeakHoursList[i]) : 0m;
                decimal e = i < EnergyChargesRowList.Count ? Convert.ToDecimal(EnergyChargesRowList[i]) : 0m;
                decimal a = additionalChargesByMonth.ContainsKey(mNo) ? additionalChargesByMonth[mNo] : 0m;

                decimal calcVal = p + o + e + a;

                ShareRowList.Add(calcVal.ToString());
                ShareRow[months[i]] = calcVal;
                ShareRowFYTotal += calcVal;
            }

            ShareRow["FY_Total"] = ShareRowFYTotal;
            rows.Add(ShareRow);

            List<string> AverageRowList = new List<string>();

            var AverageRow = new Dictionary<string, object>();
            AverageRow["SlNo"] = "";
            AverageRow["Description"] = "Average Cost";

            decimal AverageRowFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                decimal Total = 0m;
                decimal Energy = 0m;
                decimal ph, ph1;

                if (decimal.TryParse(EnergyList[i], out ph))
                    Total = ph;

                if (decimal.TryParse(ShareRowList[i], out ph1))
                    Energy = ph1;

                decimal calcVal = 0m;
                if (Total > 0)
                {

                    calcVal = Total / Energy;
                }
                AverageRowList.Add(calcVal.ToString());
                AverageRow[months[i]] = calcVal;
                AverageRowFYTotal += calcVal;
            }

            AverageRow["FY_Total"] = AverageRowFYTotal;
            rows.Add(AverageRow);



            ////////////////////////////////////////////////////////////////////
            /////////////////////////////////////////////////////////////////////


            List<string> RegularRowList = new List<string>();

            var RegularRow = new Dictionary<string, object>();
            RegularRow["SlNo"] = "A";
            RegularRow["Description"] = "Regular Bill";

            decimal RegularRowFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                decimal Total = 0m;
                decimal Energy = 0m;
                decimal ph, ph1;

                if (decimal.TryParse(ShareRowList[i], out ph))
                {
                    Total = ph;

                }

                decimal calcVal = 0m;


                calcVal = Total;

                RegularRowList.Add(calcVal.ToString());
                RegularRow[months[i]] = calcVal;
                RegularRowFYTotal += calcVal;
            }

            RegularRow["FY_Total"] = RegularRowFYTotal;
            rows.Add(RegularRow);



            List<string> Supplimental_ClaimeRowList = new List<string>();

            var Supplimental_ClaimeRow = new Dictionary<string, object>();
            Supplimental_ClaimeRow["SlNo"] = "B";
            Supplimental_ClaimeRow["Description"] = "Supplimental Claim (a)";

            decimal Supplimental_ClaimeRowFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                decimal Total = 0m;
                decimal Energy = 0m;
                decimal ph, ph1;

                /*if (decimal.TryParse(EnergyList[i], out ph))
                    Total = ph;

                if (decimal.TryParse(ShareRowList[i], out ph1))
                    Energy = ph1;*/

                decimal calcVal = 0m;
                Supplimental_ClaimeRowList.Add(calcVal.ToString());
                Supplimental_ClaimeRow[months[i]] = calcVal;
                Supplimental_ClaimeRowFYTotal += calcVal;
            }

            Supplimental_ClaimeRow["FY_Total"] = Supplimental_ClaimeRowFYTotal;
            rows.Add(Supplimental_ClaimeRow);


            List<string> Supplimental_Claime1List = new List<string>();


            var Supplimental_Claime1Row = new Dictionary<string, object>();
            Supplimental_Claime1Row["SlNo"] = "C";
            Supplimental_Claime1Row["Description"] = "Supplimental Claim (b)";

            decimal Supplimental_Claime1RowFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                decimal Total = 0m;
                decimal Energy = 0m;
                decimal ph, ph1;

                /*if (decimal.TryParse(EnergyList[i], out ph))
                    Total = ph;

                if (decimal.TryParse(ShareRowList[i], out ph1))
                    Energy = ph1;*/

                decimal calcVal = 0m;

                Supplimental_Claime1List.Add(calcVal.ToString());
                Supplimental_Claime1Row[months[i]] = calcVal;
                Supplimental_Claime1RowFYTotal += calcVal;
            }

            Supplimental_Claime1Row["FY_Total"] = Supplimental_Claime1RowFYTotal;
            rows.Add(Supplimental_Claime1Row);


            List<string> TOTALList = new List<string>();

            var TOTALRow = new Dictionary<string, object>();
            TOTALRow["SlNo"] = "";
            TOTALRow["Description"] = "TOTAL";

            decimal TOTALRowFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                decimal Regular = 0m;
                decimal Supplimental = 0m;
                decimal Supplimental1 = 0m;

                decimal ph, ph1, ph2;

                if (decimal.TryParse(RegularRowList[i], out ph))
                    Regular = ph;

                if (decimal.TryParse(Supplimental_ClaimeRowList[i], out ph1))
                    Supplimental = ph1;

                if (decimal.TryParse(Supplimental_Claime1List[i], out ph2))
                    Supplimental1 = ph2;

                decimal calcVal = 0m;

                calcVal = Regular + Supplimental + Supplimental1;

                TOTALList.Add(calcVal.ToString());
                TOTALRow[months[i]] = calcVal;
                TOTALRowFYTotal += calcVal;
            }

            TOTALRow["FY_Total"] = TOTALRowFYTotal;
            rows.Add(TOTALRow);




            List<string> ESCOM_BILLRowList = new List<string>();

            DataTable dt9 = SqlCmd.SelectDataCGS(
              "SP_ESCOMS_PLANTCLAIMS",
              new string[] { GenId, SCH_ID, fromDate.ToString("yyyy-MM-dd"), toDate.ToString("yyyy-MM-dd") },
              new string[] { "@BILL_TYPE_ID", "@SCH_ID", "@fromDate", "@toDate" }, 4);

            Dictionary<int, decimal> PLANTCLAIMSMap = dt9.AsEnumerable()
    .Where(r => r["MONTH_YEAR"] != DBNull.Value)
    .GroupBy(r => Convert.ToDateTime(r["MONTH_YEAR"]).Month)
    .ToDictionary(
        g => g.Key,
        g => g.Where(x => x["ESCOM_BILL"] != DBNull.Value)
              .Select(x => Convert.ToDecimal(x["ESCOM_BILL"]))
              .DefaultIfEmpty(0m)
              .Average()
    );


            var ESCOM_BILLRow = new Dictionary<string, object>();
            ESCOM_BILLRow["SlNo"] = "";
            ESCOM_BILLRow["Description"] = ESCOMID + " BILL";

            decimal ESCOM_BILLRowFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal PeakHours = 0m;
                decimal ph;



                decimal val = PLANTCLAIMSMap.ContainsKey(mNo)
                    ? PLANTCLAIMSMap[mNo]
                    : 0m;



                ESCOM_BILLRowList.Add(val.ToString());
                ESCOM_BILLRow[months[i]] = val;
                ESCOM_BILLRowFYTotal += val;
            }

            ESCOM_BILLRow["FY_Total"] = ESCOM_BILLRowFYTotal;
            rows.Add(ESCOM_BILLRow);

            List<string> PlantRowList = new List<string>();

            Dictionary<int, decimal> PLANTCLAIMS1Map = dt9.AsEnumerable()
    .Where(r => r["MONTH_YEAR"] != DBNull.Value)
    .GroupBy(r => Convert.ToDateTime(r["MONTH_YEAR"]).Month)
    .ToDictionary(
        g => g.Key,
        g => g.Where(x => x["Plant_CLAIMES"] != DBNull.Value)
              .Select(x => Convert.ToDecimal(x["Plant_CLAIMES"]))
              .DefaultIfEmpty(0m)
              .Average()
    );

           // List<string> PlantRowList = new List<string>();

            var PlantRow = new Dictionary<string, object>();
            PlantRow["SlNo"] = "";
            PlantRow["Description"] = GenName + " CLAIMES";

            decimal PlantRowFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                int mNo = fyMonthNos[i];

                decimal PeakHours = 0m;
                decimal ph;

                decimal val = PLANTCLAIMS1Map.ContainsKey(mNo)
                    ? PLANTCLAIMS1Map[mNo]
                    : 0m;

                PlantRowList.Add(val.ToString());
                PlantRow[months[i]] = val;
                PlantRowFYTotal += val;
            }

            PlantRow["FY_Total"] = PlantRowFYTotal;
            rows.Add(PlantRow);


            List<string> DIFFRowList = new List<string>();

            var DIFFRow = new Dictionary<string, object>();
            DIFFRow["SlNo"] = "";
            DIFFRow["Description"] = "TOTAL";

            decimal DIFFRowFYTotal = 0m;

            for (int i = 0; i < months.Count; i++)
            {
                decimal PlantRow1 = 0m;
                decimal ESCOM_BILLRow1 = 0m;

                decimal ph1, ph2;


                if (decimal.TryParse(ESCOM_BILLRowList[i], out ph1))
                    ESCOM_BILLRow1 = ph1;

                if (decimal.TryParse(PlantRowList[i], out ph2))
                    PlantRow1 = ph2;

                decimal calcVal = 0m;

                calcVal = PlantRow1 - ESCOM_BILLRow1;

                DIFFRowList.Add(calcVal.ToString());
                DIFFRow[months[i]] = calcVal;
                DIFFRowFYTotal += calcVal;
            }

            DIFFRow["FY_Total"] = DIFFRowFYTotal;
            rows.Add(DIFFRow);



            /*  List<string> Supply_Capacity_Charges_List = new List<string>();
              List<string> C_PAF_List = new List<string>();
              List<string> PAF_Peak_Hours_List = new List<string>();
              List<string> PAF_Off_Peak_Hours_List = new List<string>();
              List<string> NAPAF_List = new List<string>();
              List<string> Capacity_Charges_Peak_Hours_List = new List<string>();
              List<string> Capacity_Charges_Off_Peak_Hours_List = new List<string>();
              List<string> Suppli_Capacity_Charges_List = new List<string>();
              List<string> Cuml_Karnataka_Share_Allocation_List = new List<string>();
              List<string> Karnataka_Share_Allocation_Peak_List = new List<string>();
              List<string> Karnataka_Share_Allocation_Off_Peak_List = new List<string>();*/


            for (int i = 0; i < months.Count; i++)
            {
                string billMonthStr = DateTime.ParseExact(
    "01-" + months[i],
    "dd-MMM-yyyy",
    CultureInfo.InvariantCulture
).ToString("yyyy-MM-dd");

                string PAF_PEAK = "", PAF_OFF_PEAK = "", NAPAF = "", CC_PEAK = "", CC_OFF_PEAK = "", PERC_ALLO_PEAK = "",
                  PERC_ALLO_OFF_PEAK = "", ECR_RATE = "", ENG_TOTAL = "", ENG_KAR = "", ESCOM_SHARE = "", ENG_SHARE_ESCOM = "",
                  CC_PEAK_ESCOM = "", CC_OFF_PEAK_ESCOM = "", ECR_CHARGES_ESCOM="", TOTAL_SHARE_ESCOM="",
                  REG_PRO_BILL_AMT="", SUPLI_BILL_AMT="", SUPLI_BILL_REMARK="", FINAL_AMT="", ESCOM_CLIMED="",
                  GEN_CLIMED="", DIFF = "";

                decimal ph1, ph2, ph3, ph4, ph5, ph6, ph7, ph8, ph9, ph10, ph11, ph12, ph13, ph14, ph15, ph16, ph17,
                    ph18,ph19,ph20;

                if (decimal.TryParse(PAF_Peak_Hours_List[i], out ph1))
                    PAF_PEAK = ph1.ToString();

                if (decimal.TryParse(PAF_Off_Peak_Hours_List[i], out ph2))
                    PAF_OFF_PEAK = ph2.ToString();


                NAPAF = FY_NAPAF.ToString();

                if (decimal.TryParse(PAF_PeakHours[i], out ph4))
                    CC_PEAK = ph4.ToString();

                if (decimal.TryParse(PAF_Off_PeakHours[i], out ph5))
                    CC_OFF_PEAK = ph5.ToString();

                if (decimal.TryParse(Karnataka_Share_Allocation_Peak_List[i], out ph6))
                    PERC_ALLO_PEAK = ph6.ToString();

                if (decimal.TryParse(Karnataka_Share_Allocation_Off_Peak_List[i], out ph7))
                    PERC_ALLO_OFF_PEAK = ph7.ToString();

                if (decimal.TryParse(EcrList[i], out ph8))
                    ECR_RATE = ph8.ToString();

                if (decimal.TryParse(SCHRowList[i], out ph9))
                    ENG_TOTAL = ph9.ToString();

                if (decimal.TryParse(karRowList[i], out ph10))
                    ENG_KAR = ph10.ToString();

                if (decimal.TryParse(Escom_PercRowList[i], out ph11))
                    ESCOM_SHARE = ph11.ToString();

                if (decimal.TryParse(EnergyList[i], out ph12))
                    ENG_SHARE_ESCOM = ph12.ToString();

                 
                if (decimal.TryParse(ChargesPeakHoursList[i], out ph13))
                    CC_PEAK_ESCOM = ph13.ToString();

                if (decimal.TryParse(Charges_OffPeakHoursList[i], out ph14))
                    CC_OFF_PEAK_ESCOM = ph14.ToString();


                if (decimal.TryParse(EnergyChargesRowList[i], out ph15))
                    ECR_CHARGES_ESCOM = ph15.ToString();

                if (decimal.TryParse(ShareRowList[i], out ph16))
                    TOTAL_SHARE_ESCOM = ph16.ToString();

                if (decimal.TryParse(AverageRowList[i], out ph17))
                    REG_PRO_BILL_AMT = ph17.ToString();

                if (decimal.TryParse(Supplimental_ClaimeRowList[i], out ph18))
                    SUPLI_BILL_AMT = ph18.ToString();


                if (decimal.TryParse(Supplimental_Claime1List[i], out ph17))
                    SUPLI_BILL_REMARK = ph17.ToString();

                if (decimal.TryParse(TOTALList[i], out ph18))
                    FINAL_AMT = ph18.ToString();

                if (decimal.TryParse(ESCOM_BILLRowList[i], out ph17))
                    ESCOM_CLIMED = ph17.ToString();

                if (decimal.TryParse(PlantRowList[i], out ph18))
                    GEN_CLIMED = ph18.ToString();

                if (decimal.TryParse(DIFFRowList[i], out ph18))
                    DIFF = ph18.ToString();

                string ADDEDBY = HttpContext.Current.Session["USERNAME"] != null
                ? HttpContext.Current.Session["USERNAME"].ToString()
                : "Unknown";

                string[] Param =
                {
            Escoms, Escom_Id, billMonthStr, GenType, GenId, SCH_ID, "1", "1111-11-11",
            "2111-01-11", "1", "2111-01-11", "2111-01-11", "1", PAF_PEAK, PAF_OFF_PEAK,
            NAPAF, CC_PEAK, CC_OFF_PEAK, PERC_ALLO_PEAK, PERC_ALLO_OFF_PEAK, ECR_RATE,
            ENG_TOTAL, ENG_KAR, ESCOM_SHARE, ENG_SHARE_ESCOM, CC_PEAK_ESCOM,
            CC_OFF_PEAK_ESCOM, ECR_CHARGES_ESCOM, TOTAL_SHARE_ESCOM, REG_PRO_BILL_AMT,
            SUPLI_BILL_AMT, SUPLI_BILL_REMARK, FINAL_AMT, ESCOM_CLIMED, GEN_CLIMED,
            DIFF, ADDEDBY, "1", "777", "ok"
        };

                string[] PName =
                {
            "@ESCOM","@ESCOMID","@BILL_MONTH","@GID","@BILL_TYPE_ID","@SCH_ID",
            "@INV_NO","@INV_DATE","@INV_RECEIPT_DATE","@BR_NO","@BR_DATE","@DUE_DATE",
            "@REF_NO","@PAF_PEAK","@PAF_OFF_PEAK","@NAPAF","@CC_PEAK","@CC_OFF_PEAK",
            "@PERC_ALLO_PEAK","@PERC_ALLO_OFF_PEAK","@ECR_RATE","@ENG_TOTAL","@ENG_KAR",
            "@ESCOM_SHARE","@ENG_SHARE_ESCOM","@CC_PEAK_ESCOM","@CC_OFF_PEAK_ESCOM",
            "@ECR_CHARGES_ESCOM","@TOTAL_SHARE_ESCOM","@REG_PRO_BILL_AMT",
            "@SUPLI_BILL_AMT","@SUPLI_BILL_REMARK","@FINAL_AMT","@ESCOM_CLIMED",
            "@GEN_CLIMED","@DIFF","@ADDEDBY","@PF_ID","@BILLED","@REMARK"
        };

               int j= SqlCmd.ExecNonQueryCGS("SP_INSERT_ENERGY_BILLED_ISGS", Param, PName, 40);
            }




            var result = new
            {
                status = "SUCCESS",
                Months = months,
                TableData = rows,
                FinancialYear = FinancialYear
            };

            return new JavaScriptSerializer().Serialize(result);
        }
        catch (Exception ex)
        {
            return new JavaScriptSerializer().Serialize(new
            {
                status = "ERROR",
                message = ex.Message
            });
        }
    }

    [WebMethod]
    public static List<object> GetEscoms()
    {
        try
        {


            var temp = HttpContext.Current.Session["ESCOMID"].ToString();
            Param[0] = HttpContext.Current.Session["ESCOMID"].ToString();
            PName[0] = "@GETID";

            DataTable dt;

            if (new[] { "100001", "300001", "400001", "500001", "200001" }.Contains(temp))
            {
                dt = SqlCmd.SelectDatakpcl("SP_GET_ESCOMS", Param, PName, 1);
            }
            else
            {
                dt = SqlCmd.SelectQuerykpcl("SP_GET_ESCOMS");
            }
            //  DataTable dt = SqlCmd.SelectQuerykpcl("SP_GET_ESCOMS");

            var list = new List<object>();
            foreach (DataRow row in dt.Rows)
            {
                list.Add(new
                {
                    CMID = row["COMPID"].ToString(),
                    CMNAME = row["CMNAME"].ToString()
                });
            }

            return list;
        }
        catch (Exception ex)
        {
            throw new Exception("Error fetching ESCOM data: " + ex.Message);
        }
    }


    [WebMethod]
    [ScriptMethod(ResponseFormat = ResponseFormat.Json)]
    public static string ExportMescomBillToExcel(
        string FinancialYear,
        string SCH_ID,
        string GenId,
        string GenType,
        string Status,
        string GenName,
        string Escoms,
        string Escom_Id)
    {
        try
        {
            string jsonResult = GetMescomBill(FinancialYear, SCH_ID, GenId, GenType, Status,
                GenName, Escoms, Escom_Id);

            var serializer = new JavaScriptSerializer();
            var result = serializer.Deserialize<Dictionary<string, object>>(jsonResult);

            if (result == null || !result.ContainsKey("status"))
            {
                return new JavaScriptSerializer().Serialize(new { status = "ERROR", message = "Invalid response from GetMescomBill" });
            }

            string status = result["status"].ToString();

            if (status == "NO_DATA")
            {
                return new JavaScriptSerializer().Serialize(new { status = "NO_DATA" });
            }

            if (status == "login")
            {
                return new JavaScriptSerializer().Serialize(new { status = "ERROR", message = "Please login first" });
            }

            if (status != "SUCCESS")
            {
                return new JavaScriptSerializer().Serialize(new { status = "ERROR", message = result.ContainsKey("message") ? result["message"].ToString() : "Unknown error" });
            }

            var months = ((ArrayList)result["Months"])
     .Cast<string>()
     .Select(m =>
     {
         DateTime dt;

         if (DateTime.TryParseExact(
                 m,
                 "dd-MM-yyyy",
                 CultureInfo.InvariantCulture,
                 DateTimeStyles.None,
                 out dt))
         {
             return dt.ToString("MMM-yyyy", CultureInfo.InvariantCulture);
         }

         return m;
     })
     .ToList();


            var tableDataArray = (ArrayList)result["TableData"];
            var tableData = new List<Dictionary<string, object>>();

            foreach (Dictionary<string, object> row in tableDataArray)
            {
                tableData.Add(row);
            }

            if (tableData.Count == 0)
            {
                return new JavaScriptSerializer().Serialize(new { status = "NO_DATA" });
            }

            using (XLWorkbook workbook = new XLWorkbook())
            {
                IXLWorksheet worksheet = workbook.Worksheets.Add("MESCOM Bill Report");

                worksheet.Cell(1, 1).Value = "MESCOM Bill Report - " + FinancialYear;
                worksheet.Range(1, 1, 1, months.Count + 3).Merge();
                worksheet.Cell(1, 1).Style.Font.Bold = true;
                worksheet.Cell(1, 1).Style.Font.FontSize = 14;
                worksheet.Cell(1, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                int headerRow = 2;
                worksheet.Cell(headerRow, 1).Value = "Sl No";
                worksheet.Cell(headerRow, 2).Value = "Description";

                for (int i = 0; i < months.Count; i++)
                {
                    worksheet.Cell(headerRow, i + 3).Value = months[i];
                }

                worksheet.Cell(headerRow, months.Count + 3).Value = "FY Total";

                IXLRange headerRange = worksheet.Range(headerRow, 1, headerRow, months.Count + 3);
                headerRange.Style.Font.Bold = true;
             //headerRange.Style.Fill.BackgroundColor = XLColor.FromArgb(79, 129, 189);
                headerRange.Style.Font.FontColor = XLColor.Black;
                headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                headerRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                headerRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

                int currentRow = 3;

                foreach (Dictionary<string, object> row in tableData)
                {
                    string slNo = row.ContainsKey("SlNo") && row["SlNo"] != null
                        ? row["SlNo"].ToString()
                        : "";

                    string description = row.ContainsKey("Description") && row["Description"] != null
                        ? row["Description"].ToString()
                        : "";

                    worksheet.Cell(currentRow, 1).Value = slNo;
                    worksheet.Cell(currentRow, 2).Value = description;

                    bool isFormulaRow = description == "Formula";

                    if (isFormulaRow)
                    {
                        IXLRange mergeRange = worksheet.Range(currentRow, 3, currentRow, months.Count + 3);
                        mergeRange.Merge();

                        string formulaValue = row.ContainsKey("FY_Total") && row["FY_Total"] != null
                            ? row["FY_Total"].ToString()
                            : "";

                        mergeRange.Value = formulaValue;
                        mergeRange.Style.Font.Bold = true;
                        //mergeRange.Style.Fill.BackgroundColor = XLColor.LightYellow;
                    }
                    else
                    {
                        for (int i = 0; i < months.Count; i++)
                        {
                            string monthKey = months[i];

                            if (row.ContainsKey(monthKey) && row[monthKey] != null)
                            {
                                string stringValue = row[monthKey].ToString();
                                decimal numValue;

                                if (!string.IsNullOrEmpty(stringValue) && decimal.TryParse(stringValue, out numValue))
                                {
                                    worksheet.Cell(currentRow, i + 3).Value = numValue;
                                    worksheet.Cell(currentRow, i + 3).Style.NumberFormat.Format = "#,##0.00";
                                }
                                else if (!string.IsNullOrEmpty(stringValue))
                                {
                                    worksheet.Cell(currentRow, i + 3).Value = stringValue;
                                }
                            }
                        }

                        
                        if (row.ContainsKey("FY_Total") && row["FY_Total"] != null)
                        {
                            string totalValue = row["FY_Total"].ToString();
                            decimal numValue;
                            int totalCol = months.Count + 3;

                            if (!string.IsNullOrEmpty(totalValue) && decimal.TryParse(totalValue, out numValue))
                            {
                                worksheet.Cell(currentRow, totalCol).Value = numValue;
                                worksheet.Cell(currentRow, totalCol).Style.NumberFormat.Format = "#,##0.00";
                                worksheet.Cell(currentRow, totalCol).Style.Font.Bold = true;
                            }
                            else if (!string.IsNullOrEmpty(totalValue))
                            {
                                worksheet.Cell(currentRow, totalCol).Value = totalValue;
                            }
                        }
                    }

                    if (slNo == "I" || slNo == "II" || slNo == "III" || slNo == "V")
                    {
                        /*worksheet.Range(currentRow, 1, currentRow, months.Count + 3)
                            .Style.Fill.BackgroundColor = XLColor.FromArgb(220, 230, 241);*/
                        worksheet.Range(currentRow, 1, currentRow, months.Count + 3)
                            .Style.Font.Bold = true;
                    }
                    else if (slNo == "A" || slNo == "B" || slNo == "C")
                    {
                        /*worksheet.Range(currentRow, 1, currentRow, months.Count + 3)
                            .Style.Fill.BackgroundColor = XLColor.FromArgb(226, 239, 218);*/
                        worksheet.Range(currentRow, 1, currentRow, months.Count + 3)
                            .Style.Font.Bold = true;
                    }

                    if (description.IndexOf("TOTAL", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        description.IndexOf("Average Cost", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        //worksheet.Range(currentRow, 1, currentRow, months.Count + 3)
                           // .Style.Fill.BackgroundColor = XLColor.FromArgb(255, 242, 204);
                        worksheet.Range(currentRow, 1, currentRow, months.Count + 3)
                            .Style.Font.Bold = true;
                    }

                    currentRow++;
                }

                worksheet.Range(headerRow, 1, currentRow - 1, months.Count + 3)
                    .Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                worksheet.Range(headerRow, 1, currentRow - 1, months.Count + 3)
                    .Style.Border.InsideBorder = XLBorderStyleValues.Thin;

                worksheet.Column(1).Width = 10;
                worksheet.Column(2).Width = 40;

                for (int i = 3; i <= months.Count + 3; i++)
                {
                    worksheet.Column(i).Width = 15;
                    worksheet.Column(i).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
                }

                worksheet.SheetView.FreezeRows(headerRow);
                worksheet.SheetView.FreezeColumns(2);

                using (MemoryStream stream = new MemoryStream())
                {
                    workbook.SaveAs(stream);
                    stream.Position = 0;

                    byte[] bytes = stream.ToArray();
                    string base64 = Convert.ToBase64String(bytes);

                    return base64; 
                }

            }
        }
        catch (Exception ex)
        {
            return new JavaScriptSerializer().Serialize(new
            {
                status = "ERROR",
                message = ex.Message,
                stackTrace = ex.StackTrace
            });
        }
    }

}


