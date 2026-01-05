using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
//using Word = Microsoft.Office.Interop.Word;
using System.Runtime.InteropServices;
using System.IO;
using AITS.RECEIPT;
using System.Data;
using System.Data.OracleClient;
using System.Globalization;

public partial class PrintToWord : System.Web.UI.Page
{
    object missing = System.Reflection.Missing.Value;
    protected void Page_Load(object sender, EventArgs e)
    {
        if (!IsPostBack)
        {
            if (Session["Name"] != null)
            {
                string _receiptId = Request.QueryString["pid"];
                if (_receiptId.Length > 3)
                    if (Session["agentcode"].ToString() != _receiptId.Substring(0, 3))
                    {
                        Response.Write("Hóa đơn không thuộc đại lý");
                        return;
                    }
                string _userName = Session["Name"].ToString();
                string _lien = Request.QueryString["lien"];
                string print = Request.QueryString["in"];
                GenCodeHTML(_receiptId, _userName, _lien, print);

                Response.Write("");
            }
            else
            {
                Response.Redirect("/Login.aspx");
            }
        }
        
    }

    public void GenCodeHTML(string receiptId, string _userName, string _lien, string print)
    {
        string _agentCode = receiptId.Substring(0, 3);
        //Microsoft.Office.Interop.Word.Application app = new Microsoft.Office.Interop.Word.ApplicationClass();
        Application app = new Application();
        object openfileName;
        if (print == "1")
        {
            openfileName = Server.MapPath("~/MAU/" + _agentCode + "_in.doc");
            if (!File.Exists(openfileName.ToString()))
            {
                openfileName = Server.MapPath("~/MAU/" + _agentCode + "_in.docx");
                if (!File.Exists(openfileName.ToString()))
                {
                    Response.Write("Loi");
                    app.Application.Quit();
                    return;
                }
            }
        }
        else
        {
            openfileName = Server.MapPath("~/MAU/" + _agentCode + ".doc");
            if (!File.Exists(openfileName.ToString()))
            {
                openfileName = Server.MapPath("~/MAU/" + _agentCode + ".docx");
                if (!File.Exists(openfileName.ToString()))
                {
                    Response.Write("Loi");
                    app.Application.Quit();
                    return;
                }
            }
        }
        //Word.Document doc = app.Documents.Open(ref openfileName, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing);
        Document doc = app.Documents.Open(openfileName, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing);
        doc.Activate();
        try
        {
            string _AgentName = "";
            string _Agentddress = "";
            FopControler.GetAgentInfor(_agentCode, ref _AgentName, ref _Agentddress);
            Receipts receipts = ReceiptsControler.GetById(receiptId);
            IDataReader GetTicket = AITS.RECEIPT.ReportControler.GetReportSource("ReceiptReport_VND.GetTicket", receiptId);
            IDataReader GetVat = (IDataReader)AITS.RECEIPT.ReportControler.GetReportSource("ReceiptReport_VND.GetVat", receiptId);
            IDataReader OrtherTax = (IDataReader)AITS.RECEIPT.ReportControler.GetReportSource("ReceiptReport_VND.OrtherTax", receiptId);
            IDataReader OrtherCharge = (IDataReader)AITS.RECEIPT.ReportControler.GetReportSource("ReceiptReport_VND.OrtherCharge", receiptId);
            IDataReader SaleCommission = (IDataReader)AITS.RECEIPT.ReportControler.GetReportSource("ReceiptReport_VND.SaleCommission", receiptId);
            IDataReader SaleTotal = (IDataReader)AITS.RECEIPT.ReportControler.GetReportSource("ReceiptReport_VND.SaleTotal", receiptId);
            IDataReader Payment = (IDataReader)AITS.RECEIPT.ReportControler.GetReportSource("ReceiptReport_VND.Payment", receiptId);
            IDataReader PayentFop = (IDataReader)AITS.RECEIPT.ReportControler.GetReportSource("ReceiptReport_VND.PayentFop", receiptId);
            string _acountNumber = "";
            string _receiptDate = "";
            string _seriBangke = "";
            string _message = UpdatePrint(receiptId, ref _acountNumber, ref _receiptDate, "", ref _seriBangke);
           
            DateTime date = DateTime.Now;
            TimeSpan time = date - new DateTime(2013, 4, 1);
            string soHieu = time.TotalHours >= 0 ? "HK/13T" : "HK/11T";
            string tktno = "";
            string Route = "";
            string Quantity = "";
            string FARE = "";
            string amount = "";
            string FARECURRENCY = "";
            string donvitinh = "";
            string stt = "";
            int row = 0;

            string sGiatruocVAT = "";
            double TONGKVAT = 0;
            CultureInfo cul = CultureInfo.GetCultureInfo("vi-VN");
            while (GetTicket.Read())
            {
                double GiatruocVAT = 0;
                row++;
                stt += row + "\x0B";
                tktno += GetTicket["TiecketNo"].ToString() + "\x0B";
                Route += GetTicket["Route"].ToString() + "\x0B";
                Quantity += GetTicket["Quantity"].ToString() + "\x0B";
                FARE += GetTicket["FARE"].ToString() + "\x0B";
                amount += GetTicket["amount"].ToString() + "\x0B";
                FARECURRENCY += GetTicket["FARECURRENCY"].ToString() + "\x0B";
                donvitinh += "Vé" + "\x0B";
                GiatruocVAT = (Convert.ToDouble(GetTicket["Quantity"]) * Convert.ToDouble(GetTicket["FARE"]));
                sGiatruocVAT += double.Parse(GiatruocVAT.ToString()).ToString("#,###", cul.NumberFormat) + "\x0B";
                TONGKVAT += GiatruocVAT;
            }
            printWord(app, doc, "[STT]", stt);
            printWord(app, doc, "[TKTNO]", tktno);
            printWord(app, doc, "[ROUTE]", Route);
            printWord(app, doc, "[QUANTITY]", Quantity);
            printWord(app, doc, "[FARE]", FARE);
            printWord(app, doc, "[sGIATRUOCVAT]", sGiatruocVAT);
            printWord(app, doc, "[AMOUNT]", amount);
            printWord(app, doc, "[FARECUR]", FARECURRENCY);
            printWord(app, doc, "[DVT]", donvitinh);
            
            if (_lien == "1")
            {
                _lien = "Liên 1: Lưu (Copy 1 for Filing)";
            }
            else if (_lien == "2")
            {
                _lien = "Liên 2: Giao cho người mua (Copy 2 for Buyer)";
            }
            else
            {

                _lien = " Liên 3: Nội bộ (Copy 3 for Internal  Purpose if Required)";

            }
            printWord(app, doc, "[LIEN]", _lien);
            try
            {
                string[] tach = _receiptDate.Split('/');
                printWord(app, doc, "[Ngayhd]", tach[0]);
                printWord(app, doc, "[Thanghd]", tach[1]);
                printWord(app, doc, "[Namhd]", tach[2]);
            }
            catch (Exception e)
            {
                printWord(app, doc, "[Ngayhd]", "");
                printWord(app, doc, "[Thanghd]", "");
                printWord(app, doc, "[Namhd]", "");
            }
            printWord(app, doc, "[Mauso]", "");
            printWord(app, doc, "[Kyhieu]", soHieu);
            printWord(app, doc, "[Sohoadon]", _acountNumber);

            printWord(app, doc, "[Tendonvi]", _AgentName);
            printWord(app, doc, "[Diachidonvi]", _Agentddress);
            printWord(app, doc, "[Mstdonvi]", "");
            printWord(app, doc, "[Sdtdonvi]", "");
            printWord(app, doc, "[Faxdonvi]", "");
            printWord(app, doc, "[Sotaikhoandonvi]", "");
            printWord(app, doc, "[Nganhangdonvi]", "");

            printWord(app, doc, "[Tencongtykhachhang]", "");
            printWord(app, doc, "[Diachikhachhang]", receipts.Address);
            printWord(app, doc, "[Hotenkhachhang]", receipts.Payer);
            printWord(app, doc, "[Masothue]", receipts.VatCode);

            printWord(app, doc, "[KVAT00]", "");
            printWord(app, doc, "[KVAT05]", "");
            printWord(app, doc, "[KVAT10]", "");

            printWord(app, doc, "[VAT00]", "");
            printWord(app, doc, "[VAT05]", "");
            printWord(app, doc, "[VAT10]", "");

            printWord(app, doc, "[TONGKVAT]", double.Parse(TONGKVAT.ToString()).ToString("#,###", cul.NumberFormat));
            if (GetVat.Read())
            {
                printWord(app, doc, "[TONGVAT]", GetVat["VN_VAT"].ToString());
            }
            else
            {
                printWord(app, doc, "[TONGVAT]", "");
            }
            if (OrtherTax.Read())
            {
                printWord(app, doc, "[THUEKHAC]", OrtherTax["TAX"].ToString());
            }
            else
            {
                printWord(app, doc, "[THUEKHAC]", "");
            }
            if (OrtherCharge.Read())
            {
                printWord(app, doc, "[PHIKHAC]", OrtherCharge["VN_VAT"].ToString());
            }
            else
            {
                printWord(app, doc, "[PHIKHAC]", "");
            }

            if (OrtherCharge.Read())
            {
                printWord(app, doc, "[HOAHONG]", SaleCommission["VN_VAT"].ToString());
            }
            else
            {
                printWord(app, doc, "[HOAHONG]", "");
            }

            if (Payment.Read())
            {
                amount = Payment["AMOUNT"].ToString();
            }
            else
            {
                amount = null;
            }
            printWord(app, doc, "[TONGTT]", amount);
            printWord(app, doc, "[TIENCOC]", "");
            printWord(app, doc, "[CONTT]", "");

            if (string.IsNullOrEmpty(amount))
            {
                printWord(app, doc, "[TIENCHU]", "Không đồng");
            }
            else
            {
                printWord(app, doc, "[TIENCHU]", Common.convertNumertoCharacterFull(double.Parse(amount.Replace(".", "%").Replace(",", ".").Replace("%", ""))) + " đồng");
            }
        
            //doc.Save(); */
            string fileName1 = _agentCode + ".doc";
            if (print == "1")
            {
                fileName1 = _agentCode + "_in.doc";
            }
            string fileOutlocation = HttpContext.Current.Server.MapPath("DocFileOut") + "\\" + fileName1;
            doc.SaveAs2(fileOutlocation);


            doc.Close(ref missing, ref missing, ref missing);
            app.Application.Quit(ref missing, ref missing, ref missing);

            //string filePath = Server.MapPath("~/DocFileOut/" + fileName1);

            Response.Clear();
            Response.AppendHeader("content-disposition", "attachment; filename=" + fileName1);
            Response.ContentType = "application/octet-stream";
            Response.TransmitFile(fileOutlocation);
            Response.Flush();
            Response.End();
            
        }
        catch (Exception e)
        {

            doc.Close(ref missing, ref missing, ref missing);
            app.Application.Quit(ref missing, ref missing, ref missing);
        }
    }

    private void printWord(Application app, Document doc, string timchuoi, string chuoithaythe)
    {

        Range rng = doc.Range(ref missing, ref missing);

        rng.Find.ClearFormatting();
        rng.Find.Replacement.ClearFormatting();
        rng.Find.Text = timchuoi;
        rng.Find.Replacement.Text = chuoithaythe;
        rng.Find.Wrap = WdFindWrap.wdFindContinue;

        object arg1 = missing; //Find Pattern
        object arg2 = missing; //MatchCase
        object arg3 = missing; //MatchWholeWord
        object arg4 = missing; //MatchWildcards
        object arg5 = missing; //MatchSoundsLike
        object arg6 = missing; //MatchAllWordForms
        object arg7 = missing; //Forward
        object arg8 = missing; //Wrap
        object arg9 = missing; //Format
        object arg10 = missing; //ReplaceWith
        object arg11 = WdReplace.wdReplaceAll; //Replace
        object arg12 = missing; //MatchKashida
        object arg13 = missing; //MatchDiacritics
        object arg14 = missing; //MatchAlefHamza
        object arg15 = missing; //MatchControl

        rng.Find.Execute(
            ref arg1, ref arg2, ref arg3, ref arg4, ref arg5,
            ref arg6, ref arg7, ref arg8, ref arg9, ref arg10,
            ref arg11, ref arg12, ref arg13, ref arg14, ref arg15);
        rng.Select();

    }

    protected string UpdatePrint(string _receiptId, ref string _accountNumber, ref string _receipDate, string type, ref string _seri)
    {

        Receipts receipts = new Receipts();
        receipts.ReceiptId = _receiptId;
        receipts.ReceiptPrinter = "P";

        //string _message = ReceiptsControler.GetMessageCheck(_receiptId);
        //if (_message.Length > 0)
        //{
        //    return _message;
        //}
        ReceiptsControler.UpdatePrinterWithBangKe(receipts, ref _accountNumber, ref _receipDate, ref _seri, type);
        if (_accountNumber.Trim().Length != 7)
        {
            return "Không in được hóa đơn!";
        }
        return "";
    }
}