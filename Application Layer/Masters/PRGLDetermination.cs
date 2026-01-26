using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Payroll
{
    public class PRGLDetermination
    {
        SAPbouiCOM.Form frmGLDetermination;
        SAPbouiCOM.ChooseFromList CFLOACT, CFLOACT1, CFLOACT2, CFLOACT3, CFLOACT4, CFLOACT5, CFLOACT6, CFLOACT7, CFLOACT8, CFLOACT9, CFLOACTAD, CFLOACTAC, CFLOACTDD, CFLOACTDC, CFLOACTCD, CFLOACTCC, CFLOACTLVD, CFLOACTLVC, CFLOACTLND, CFLOACTLNC, CFLOACTAVD, CFLOACTAVC, CFLOACTOVD, CFLOACTOVC, CFLOCash, CFLOMCDAC, CFLOMCCAC;
        SAPbouiCOM.DBDataSource oDBDSHeader, oDBDSDetail;
        SAPbouiCOM.Conditions AcctConds;
        SAPbouiCOM.Condition AcctCond;
        SAPbobsCOM.GeneralService oGeneralService = null;
        SAPbobsCOM.GeneralData oGeneralData = null;
        SAPbobsCOM.GeneralDataCollection oSons = null;
        SAPbobsCOM.GeneralData oSon = null;
        SAPbobsCOM.CompanyService sCmp = null;
        SAPbobsCOM.GeneralDataParams oGeneralParams;
        SAPbouiCOM.DataTable dtAdd, dtDed, dtCont, dtLeave, dtLoan, dtAdv, dtOvt;
        SAPbouiCOM.Matrix mtGeneric, mtAdd, mtDed, mtCont, mtLeave, mtLoan, mtAdv, mtOVT;
        SAPbouiCOM.EditText t_GLDCode, t_BasicDAC, t_BasicCAC, t_ArrDAC, t_ArrCAC, t_GRDAC, t_GRCAC, t_EOSDAC, t_EOSCAC, t_ITDAC, t_ITCAC, t_CashAC, t_MCDAC, t_MCCAC;
        private SAPbouiCOM.Folder fldadd;
        private SAPbouiCOM.Item b_Copy;
        private string matrixid;
        //SAPbouiCOM.ComboBox cmbPType;
        string strQuery, trnDate;
        private int ErrorCode, DocNum;
        private string ErrorMessage, DocEntry, Mode, Old_GLDCode;
        double ApprovedAmount = 0;
        bool Copy_Flag = false;
        SAPbobsCOM.Recordset rsetGLDReq, rsetPayElementHeader, rsetPayElementAdd, rsetPayElementDed, rsetPayElementCont, rsetPayElementLoan, rsetPayElementLeave, rsetPayElementAdv, rsetPayElementOvt;
        private Column colAddCode, colAddDesc, colAddDrc, colAddDrd, colAddCrc, colAddCrd, colAddGLT;
        private Column colDedCode, colDedDesc, colDedDrc, colDedDrd, colDedCrc, colDedCrd, colDedGLT;
        private Column colCntCode, colCntDesc, colCntDrc, colCntDrd, colCntCrc, colCntCrd, colCntGLT;
        private Column colLvCode, colLvDesc, colLvDrc, colLvDrd, colLvCrc, colLvCrd, colLvGLT;
        private Column colLnCode, colLnDesc, colLnDrc, colLnDrd, colLnCrc, colLnCrd, colLnGLT;
        private Column colAdvCode, colAdvDesc, colAdvDrc, colAdvDrd, colAdvCrc, colAdvCrd, colAdvGLT;
        private Column colOvtCode, colOvtDesc, colOvtDrc, colOvtDrd, colOvtCrc, colOvtCrd, colOvtGLT;

        public void LoadGLDeterminationDetail()
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmGLDetermination, GlobalVariables.gldeterminationID, GlobalVariables.gldeterminationxml);
                frmGLDetermination = EventHandler.oApplication.Forms.Item(GlobalVariables.gldeterminationID);
                oDBDSHeader = frmGLDetermination.DataSources.DBDataSources.Item(0);
                oDBDSDetail = frmGLDetermination.DataSources.DBDataSources.Item(1);

                dtAdd = frmGLDetermination.DataSources.DataTables.Item("dtAdd");
                dtDed = frmGLDetermination.DataSources.DataTables.Item("dtDed");
                dtCont = frmGLDetermination.DataSources.DataTables.Item("dtCont");
                dtLeave = frmGLDetermination.DataSources.DataTables.Item("dtLeave");
                dtLoan = frmGLDetermination.DataSources.DataTables.Item("dtLoan");
                dtAdv = frmGLDetermination.DataSources.DataTables.Item("dtAdv");
                dtOvt = frmGLDetermination.DataSources.DataTables.Item("dtOvt");

                mtAdd = frmGLDetermination.Items.Item("mtAdd").Specific;
                mtDed = frmGLDetermination.Items.Item("mtDed").Specific;
                mtCont = frmGLDetermination.Items.Item("mtCont").Specific;
                mtLeave = frmGLDetermination.Items.Item("mtLeave").Specific;
                mtLoan = frmGLDetermination.Items.Item("mtLoan").Specific;
                mtAdv = frmGLDetermination.Items.Item("mtAdv").Specific;
                mtOVT = frmGLDetermination.Items.Item("mtOVT").Specific;

                this.b_Copy = frmGLDetermination.Items.Item("b_Copy");
                fldadd = frmGLDetermination.Items.Item("fldadd").Specific;
                colAddCode = mtAdd.Columns.Item("colAddCode");
                colAddDesc = mtAdd.Columns.Item("colAddDesc");
                colAddDrc = mtAdd.Columns.Item("colAddDrc");
                colAddDrd = mtAdd.Columns.Item("colAddDrd");
                colAddCrc = mtAdd.Columns.Item("colAddCrc");
                colAddCrd = mtAdd.Columns.Item("colAddCrd");
                colAddGLT = mtAdd.Columns.Item("colAddGLT");

                mtAdd.Columns.Item("colAddCode").DataBind.Bind("dtAdd", "dtAddPC");
                mtAdd.Columns.Item("colAddDesc").DataBind.Bind("dtAdd", "dtAddPD");
                mtAdd.Columns.Item("colAddDrc").DataBind.Bind("dtAdd", "dtAddDC");
                mtAdd.Columns.Item("colAddDrd").DataBind.Bind("dtAdd", "dtAddDD");
                mtAdd.Columns.Item("colAddCrc").DataBind.Bind("dtAdd", "dtAddCC");
                mtAdd.Columns.Item("colAddCrd").DataBind.Bind("dtAdd", "dtAddCD");
                mtAdd.Columns.Item("colAddGLT").DataBind.Bind("dtAdd", "dtAddGLT");


                colDedCode = mtDed.Columns.Item("colDedCode");
                colDedDesc = mtDed.Columns.Item("colDedDesc");
                colDedDrc = mtDed.Columns.Item("colDedDrc");
                colDedDrd = mtDed.Columns.Item("colDedDrd");
                colDedCrc = mtDed.Columns.Item("colDedCrc");
                colDedCrd = mtDed.Columns.Item("colDedCrd");
                colDedGLT = mtDed.Columns.Item("colDedGLT");

                mtDed.Columns.Item("colDedCode").DataBind.Bind("dtDed", "dtDedPC");
                mtDed.Columns.Item("colDedDesc").DataBind.Bind("dtDed", "dtDedPD");
                mtDed.Columns.Item("colDedDrc").DataBind.Bind("dtDed", "dtDedDC");
                mtDed.Columns.Item("colDedDrd").DataBind.Bind("dtDed", "dtDedDD");
                mtDed.Columns.Item("colDedCrc").DataBind.Bind("dtDed", "dtDedCC");
                mtDed.Columns.Item("colDedCrd").DataBind.Bind("dtDed", "dtDedCD");
                mtDed.Columns.Item("colDedGLT").DataBind.Bind("dtDed", "dtDedGLT");

                colCntCode = mtCont.Columns.Item("colCntCode");
                colCntDesc = mtCont.Columns.Item("colCntDesc");
                colCntDrc = mtCont.Columns.Item("colCntDrc");
                colCntDrd = mtCont.Columns.Item("colCntDrd");
                colCntCrc = mtCont.Columns.Item("colCntCrc");
                colCntCrd = mtCont.Columns.Item("colCntCrd");
                colCntGLT = mtCont.Columns.Item("colCntGLT");

                mtCont.Columns.Item("colCntCode").DataBind.Bind("dtCont", "dtContPC");
                mtCont.Columns.Item("colCntDesc").DataBind.Bind("dtCont", "dtContPD");
                mtCont.Columns.Item("colCntDrc").DataBind.Bind("dtCont", "dtContDC");
                mtCont.Columns.Item("colCntDrd").DataBind.Bind("dtCont", "dtContDD");
                mtCont.Columns.Item("colCntCrc").DataBind.Bind("dtCont", "dtContCC");
                mtCont.Columns.Item("colCntCrd").DataBind.Bind("dtCont", "dtContCD");
                mtCont.Columns.Item("colCntGLT").DataBind.Bind("dtCont", "dtContGLT");

                colLvCode = mtLeave.Columns.Item("colLvCode");
                colLvDesc = mtLeave.Columns.Item("colLvDesc");
                colLvDrc = mtLeave.Columns.Item("colLvDrc");
                colLvDrd = mtLeave.Columns.Item("colLvDrd");
                colLvCrc = mtLeave.Columns.Item("colLvCrc");
                colLvCrd = mtLeave.Columns.Item("colLvCrd");
                colLvGLT = mtLeave.Columns.Item("colLvGLT");

                mtLeave.Columns.Item("colLvCode").DataBind.Bind("dtLeave", "dtLVPC");
                mtLeave.Columns.Item("colLvDesc").DataBind.Bind("dtLeave", "dtLVPD");
                mtLeave.Columns.Item("colLvDrc").DataBind.Bind("dtLeave", "dtLVDC");
                mtLeave.Columns.Item("colLvDrd").DataBind.Bind("dtLeave", "dtLVDD");
                mtLeave.Columns.Item("colLvCrc").DataBind.Bind("dtLeave", "dtLVCC");
                mtLeave.Columns.Item("colLvCrd").DataBind.Bind("dtLeave", "dtLVCD");
                mtLeave.Columns.Item("colLvGLT").DataBind.Bind("dtLeave", "dtLVGLT");


                colLnCode = mtLoan.Columns.Item("colLnCode");
                colLnDesc = mtLoan.Columns.Item("colLnDesc");
                colLnDrc = mtLoan.Columns.Item("colLnDrc");
                colLnDrd = mtLoan.Columns.Item("colLnDrd");
                colLnCrc = mtLoan.Columns.Item("colLnCrc");
                colLnCrd = mtLoan.Columns.Item("colLnCrd");
                colLnGLT = mtLoan.Columns.Item("colLnGLT");

                mtLoan.Columns.Item("colLnCode").DataBind.Bind("dtLoan", "dtLNPC");
                mtLoan.Columns.Item("colLnDesc").DataBind.Bind("dtLoan", "dtLNPD");
                mtLoan.Columns.Item("colLnDrc").DataBind.Bind("dtLoan", "dtLNDC");
                mtLoan.Columns.Item("colLnDrd").DataBind.Bind("dtLoan", "dtLNDD");
                mtLoan.Columns.Item("colLnCrc").DataBind.Bind("dtLoan", "dtLNCC");
                mtLoan.Columns.Item("colLnCrd").DataBind.Bind("dtLoan", "dtLNCD");
                mtLoan.Columns.Item("colLnGLT").DataBind.Bind("dtLoan", "dtLNGLT");


                colAdvCode = mtAdv.Columns.Item("colAdvCode");
                colAdvDesc = mtAdv.Columns.Item("colAdvDesc");
                colAdvDrc = mtAdv.Columns.Item("colAdvDrc");
                colAdvDrd = mtAdv.Columns.Item("colAdvDrd");
                colAdvCrc = mtAdv.Columns.Item("colAdvCrc");
                colAdvCrd = mtAdv.Columns.Item("colAdvCrd");
                colAdvGLT = mtAdv.Columns.Item("colAdvGLT");

                mtAdv.Columns.Item("colAdvCode").DataBind.Bind("dtAdv", "dtADVPC");
                mtAdv.Columns.Item("colAdvDesc").DataBind.Bind("dtAdv", "dtADVPD");
                mtAdv.Columns.Item("colAdvDrc").DataBind.Bind("dtAdv", "dtADVDC");
                mtAdv.Columns.Item("colAdvDrd").DataBind.Bind("dtAdv", "dtADVDD");
                mtAdv.Columns.Item("colAdvCrc").DataBind.Bind("dtAdv", "dtADVCC");
                mtAdv.Columns.Item("colAdvCrd").DataBind.Bind("dtAdv", "dtADVCD");
                mtAdv.Columns.Item("colAdvGLT").DataBind.Bind("dtAdv", "dtADVGLT");

                colOvtCode = mtOVT.Columns.Item("colOvtCode");
                colOvtDesc = mtOVT.Columns.Item("colOvtDesc");
                colOvtDrc = mtOVT.Columns.Item("colOvtDrc");
                colOvtDrd = mtOVT.Columns.Item("colOvtDrd");
                colOvtCrc = mtOVT.Columns.Item("colOvtCrc");
                colOvtCrd = mtOVT.Columns.Item("colOvtCrd");
                colOvtGLT = mtOVT.Columns.Item("colOvtGLT");

                mtOVT.Columns.Item("colOvtCode").DataBind.Bind("dtOvt", "dtOVTPC");
                mtOVT.Columns.Item("colOvtDesc").DataBind.Bind("dtOvt", "dtOVTPD");
                mtOVT.Columns.Item("colOvtDrc").DataBind.Bind("dtOvt", "dtOVTDC");
                mtOVT.Columns.Item("colOvtDrd").DataBind.Bind("dtOvt", "dtOVTDD");
                mtOVT.Columns.Item("colOvtCrc").DataBind.Bind("dtOvt", "dtOVTCC");
                mtOVT.Columns.Item("colOvtCrd").DataBind.Bind("dtOvt", "dtOVTCD");
                mtOVT.Columns.Item("colOvtGLT").DataBind.Bind("dtOvt", "dtOVTGLT");

                t_GLDCode = frmGLDetermination.Items.Item("t_GLDCode").Specific;
                t_BasicDAC = frmGLDetermination.Items.Item("t_BasicDAC").Specific;
                t_BasicCAC = frmGLDetermination.Items.Item("t_BasicCAC").Specific;
                t_ArrDAC = frmGLDetermination.Items.Item("t_ArrDAC").Specific;
                t_ArrCAC = frmGLDetermination.Items.Item("t_ArrCAC").Specific;
                t_GRDAC = frmGLDetermination.Items.Item("t_GRDAC").Specific;
                t_GRCAC = frmGLDetermination.Items.Item("t_GRCAC").Specific;
                t_EOSDAC = frmGLDetermination.Items.Item("t_EOSDAC").Specific;
                t_EOSCAC = frmGLDetermination.Items.Item("t_EOSCAC").Specific;
                t_ITDAC = frmGLDetermination.Items.Item("t_ITDAC").Specific;
                t_ITCAC = frmGLDetermination.Items.Item("t_ITCAC").Specific;
                t_CashAC = frmGLDetermination.Items.Item("t_CashAC").Specific;
                t_MCDAC = frmGLDetermination.Items.Item("t_MCDAC").Specific;
                t_MCCAC = frmGLDetermination.Items.Item("t_MCCAC").Specific;

                t_GLDCode.ChooseFromListUID = "CFLPPRM";
                t_GLDCode.ChooseFromListAlias = "Code";


                CFLOACT = frmGLDetermination.ChooseFromLists.Item("CFLOACT");
                AcctConds = CFLOACT.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACT.SetConditions(AcctConds);

                t_BasicDAC.ChooseFromListUID = "CFLOACT";
                t_BasicDAC.ChooseFromListAlias = "AcctCode";

                CFLOACT1 = frmGLDetermination.ChooseFromLists.Item("CFLOACT1");
                AcctConds = CFLOACT1.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACT1.SetConditions(AcctConds);

                t_BasicCAC.ChooseFromListUID = "CFLOACT1";
                t_BasicCAC.ChooseFromListAlias = "AcctCode";

                CFLOACT2 = frmGLDetermination.ChooseFromLists.Item("CFLOACT2");
                AcctConds = CFLOACT2.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACT2.SetConditions(AcctConds);

                t_ArrDAC.ChooseFromListUID = "CFLOACT2";
                t_ArrDAC.ChooseFromListAlias = "AcctCode";

                CFLOACT3 = frmGLDetermination.ChooseFromLists.Item("CFLOACT3");
                AcctConds = CFLOACT3.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACT3.SetConditions(AcctConds);

                t_ArrCAC.ChooseFromListUID = "CFLOACT3";
                t_ArrCAC.ChooseFromListAlias = "AcctCode";

                CFLOACT4 = frmGLDetermination.ChooseFromLists.Item("CFLOACT4");
                AcctConds = CFLOACT4.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACT4.SetConditions(AcctConds);

                t_GRDAC.ChooseFromListUID = "CFLOACT4";
                t_GRDAC.ChooseFromListAlias = "AcctCode";

                CFLOACT5 = frmGLDetermination.ChooseFromLists.Item("CFLOACT5");
                AcctConds = CFLOACT5.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACT5.SetConditions(AcctConds);

                t_GRCAC.ChooseFromListUID = "CFLOACT5";
                t_GRCAC.ChooseFromListAlias = "AcctCode";

                CFLOACT6 = frmGLDetermination.ChooseFromLists.Item("CFLOACT6");
                AcctConds = CFLOACT6.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACT6.SetConditions(AcctConds);

                t_EOSDAC.ChooseFromListUID = "CFLOACT6";
                t_EOSDAC.ChooseFromListAlias = "AcctCode";

                CFLOACT7 = frmGLDetermination.ChooseFromLists.Item("CFLOACT7");
                AcctConds = CFLOACT7.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACT7.SetConditions(AcctConds);

                t_EOSCAC.ChooseFromListUID = "CFLOACT7";
                t_EOSCAC.ChooseFromListAlias = "AcctCode";

                CFLOACT8 = frmGLDetermination.ChooseFromLists.Item("CFLOACT8");
                AcctConds = CFLOACT8.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACT8.SetConditions(AcctConds);

                t_ITDAC.ChooseFromListUID = "CFLOACT8";
                t_ITDAC.ChooseFromListAlias = "AcctCode";

                CFLOACT9 = frmGLDetermination.ChooseFromLists.Item("CFLOACT9");
                AcctConds = CFLOACT9.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACT9.SetConditions(AcctConds);

                t_ITCAC.ChooseFromListUID = "CFLOACT9";
                t_ITCAC.ChooseFromListAlias = "AcctCode";

                CFLOACTAD = frmGLDetermination.ChooseFromLists.Item("CFLOACTAD");
                AcctConds = CFLOACTAD.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTAD.SetConditions(AcctConds);

                colAddDrc.ChooseFromListUID = "CFLOACTAD";
                colAddDrc.ChooseFromListAlias = "AcctCode";

                CFLOACTDD = frmGLDetermination.ChooseFromLists.Item("CFLOACTDD");
                AcctConds = CFLOACTDD.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTDD.SetConditions(AcctConds);

                colDedDrc.ChooseFromListUID = "CFLOACTDD";
                colDedDrc.ChooseFromListAlias = "AcctCode";

                CFLOACTCD = frmGLDetermination.ChooseFromLists.Item("CFLOACTCD");
                AcctConds = CFLOACTCD.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTCD.SetConditions(AcctConds);

                colCntDrc.ChooseFromListUID = "CFLOACTCD";
                colCntDrc.ChooseFromListAlias = "AcctCode";

                CFLOACTLVD = frmGLDetermination.ChooseFromLists.Item("CFLOACTLVD");
                AcctConds = CFLOACTLVD.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTLVD.SetConditions(AcctConds);

                colLvDrc.ChooseFromListUID = "CFLOACTLVD";
                colLvDrc.ChooseFromListAlias = "AcctCode";

                CFLOACTLND = frmGLDetermination.ChooseFromLists.Item("CFLOACTLND");
                AcctConds = CFLOACTLND.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTLND.SetConditions(AcctConds);

                colLnDrc.ChooseFromListUID = "CFLOACTLND";
                colLnDrc.ChooseFromListAlias = "AcctCode";

                CFLOACTAVD = frmGLDetermination.ChooseFromLists.Item("CFLOACTAVD");
                AcctConds = CFLOACTAVD.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTAVD.SetConditions(AcctConds);

                colAdvDrc.ChooseFromListUID = "CFLOACTAVD";
                colAdvDrc.ChooseFromListAlias = "AcctCode";

                CFLOACTOVD = frmGLDetermination.ChooseFromLists.Item("CFLOACTOVD");
                AcctConds = CFLOACTOVD.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTOVD.SetConditions(AcctConds);

                colOvtDrc.ChooseFromListUID = "CFLOACTOVD";
                colOvtDrc.ChooseFromListAlias = "AcctCode";

                CFLOACTAC = frmGLDetermination.ChooseFromLists.Item("CFLOACTAC");
                AcctConds = CFLOACTAC.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTAC.SetConditions(AcctConds);

                colAddCrc.ChooseFromListUID = "CFLOACTAC";
                colAddCrc.ChooseFromListAlias = "AcctCode";

                CFLOACTDC = frmGLDetermination.ChooseFromLists.Item("CFLOACTDC");
                AcctConds = CFLOACTDC.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTDC.SetConditions(AcctConds);

                colDedCrc.ChooseFromListUID = "CFLOACTDC";
                colDedCrc.ChooseFromListAlias = "AcctCode";

                CFLOACTCC = frmGLDetermination.ChooseFromLists.Item("CFLOACTCC");
                AcctConds = CFLOACTCC.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTCC.SetConditions(AcctConds);

                colCntCrc.ChooseFromListUID = "CFLOACTCC";
                colCntCrc.ChooseFromListAlias = "AcctCode";

                CFLOACTLVC = frmGLDetermination.ChooseFromLists.Item("CFLOACTLVC");
                AcctConds = CFLOACTLVC.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTLVC.SetConditions(AcctConds);

                colLvCrc.ChooseFromListUID = "CFLOACTLVC";
                colLvCrc.ChooseFromListAlias = "AcctCode";

                CFLOACTLNC = frmGLDetermination.ChooseFromLists.Item("CFLOACTLNC");
                AcctConds = CFLOACTLNC.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTLNC.SetConditions(AcctConds);

                colLnCrc.ChooseFromListUID = "CFLOACTLNC";
                colLnCrc.ChooseFromListAlias = "AcctCode";

                CFLOACTAVC = frmGLDetermination.ChooseFromLists.Item("CFLOACTAVC");
                AcctConds = CFLOACTAVC.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTAVC.SetConditions(AcctConds);

                colAdvCrc.ChooseFromListUID = "CFLOACTAVC";
                colAdvCrc.ChooseFromListAlias = "AcctCode";

                CFLOACTOVC = frmGLDetermination.ChooseFromLists.Item("CFLOACTOVC");
                AcctConds = CFLOACTOVC.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOACTOVC.SetConditions(AcctConds);

                colOvtCrc.ChooseFromListUID = "CFLOACTOVC";
                colOvtCrc.ChooseFromListAlias = "AcctCode";

                CFLOCash = frmGLDetermination.ChooseFromLists.Item("CFLCASHAC");
                AcctConds = CFLOCash.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOCash.SetConditions(AcctConds);

                t_CashAC.ChooseFromListUID = "CFLCASHAC";
                t_CashAC.ChooseFromListAlias = "AcctCode";

                CFLOMCDAC = frmGLDetermination.ChooseFromLists.Item("CFLMCDAC");
                AcctConds = CFLOMCDAC.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOMCDAC.SetConditions(AcctConds);

                t_MCDAC.ChooseFromListUID = "CFLMCDAC";
                t_MCDAC.ChooseFromListAlias = "AcctCode";

                CFLOMCCAC = frmGLDetermination.ChooseFromLists.Item("CFLMCCAC");
                AcctConds = CFLOMCCAC.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFLOMCCAC.SetConditions(AcctConds);

                t_MCCAC.ChooseFromListUID = "CFLMCCAC";
                t_MCCAC.ChooseFromListAlias = "AcctCode";

                DefineModesForFields();
                InitForm();
                frmGLDetermination.EnableMenu("1283", true);
                frmGLDetermination.EnableMenu("1293", true);

            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Load XML Method in Leave Request Detail Data Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
            finally
            {
            }
        }

        private void InitForm()
        {
            try
            {
                frmGLDetermination.Freeze(false);
                frmGLDetermination.PaneLevel = 1;
                this.fldadd.Select();
                rsetGLDReq = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                strQuery = @"SELECT IFNULL(MAX(""DocNum""),0)+1 as ""DocNum"" from ""@PGDM""";
                rsetGLDReq.DoQuery(strQuery);
                Int32 vDocNum = rsetGLDReq.Fields.Item("DocNum").Value;
                frmGLDetermination.Items.Item("t_DocNum").Specific.value = vDocNum;
                frmGLDetermination.Settings.MatrixUID = "mtAdd";
                mtAdd.LoadFromDataSource();
                dtAdd.Rows.Clear();
                mtAdd.LoadFromDataSource();
                dtDed.Rows.Clear();
                mtDed.LoadFromDataSource();
                dtCont.Rows.Clear();
                mtCont.LoadFromDataSource();
                dtLeave.Rows.Clear();
                mtLeave.LoadFromDataSource();
                dtLoan.Rows.Clear();
                mtLoan.LoadFromDataSource();
                dtAdv.Rows.Clear();
                mtAdv.LoadFromDataSource();
                dtOvt.Rows.Clear();
                mtOVT.LoadFromDataSource();
                frmGLDetermination.Items.Item("t_GLDCode").Enabled = true;
                frmGLDetermination.ActiveItem = "t_GLDCode";
                frmGLDetermination.Freeze(false);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("InitForm Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmGLDetermination.Freeze(false);
            }
        }
        private void DefineModesForFields()
        {
            try
            {
                //  frmECatogory.Items.Item("t_code").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 1, SAPbouiCOM.BoModeVisualBehavior.mvb_True);
            }
            // frmPayElement.Items.Item("t_paycode").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)
            // frmPayElement.Items.Item("t_name").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 2, SAPbouiCOM.BoModeVisualBehavior.mvb_True)
            // frmPayElement.Items.Item("t_name").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)

            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("DefineModesForFields Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }

        }
        public bool ValidateAll()
        {
            bool ValidateAllRet = false;
            try
            {
                if (frmGLDetermination.Items.Item("t_GLDCode").Specific.value.Equals(""))
                {
                    GlobalVariables.oApplication.StatusBar.SetText("Code Should Not be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return ValidateAllRet;
                }
                if (frmGLDetermination.Items.Item("t_GLDName").Specific.value.Equals(""))
                {
                    GlobalVariables.oApplication.StatusBar.SetText("Description Should Not be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return ValidateAllRet;
                }
                ValidateAllRet = true;
            }
            catch (Exception ex)
            {
                GlobalVariables.oApplication.StatusBar.SetText("Validate Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                ValidateAllRet = false;
            }

            return ValidateAllRet;
        }

        public void ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, ref bool BubbleEvent)
        {
            try
            {
                switch (pVal.EventType)
                {

                    case SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST:
                        {
                            try
                            {
                                SAPbouiCOM.IChooseFromListEvent oCFLEvento = null;
                                oCFLEvento = ((SAPbouiCOM.IChooseFromListEvent)(pVal));
                                string sCFL_ID = null;
                                sCFL_ID = oCFLEvento.ChooseFromListUID;
                                SAPbouiCOM.Form oForm = null;

                                if (oCFLEvento.BeforeAction == false)
                                {
                                    SAPbouiCOM.DataTable oDataTable = null;
                                    oDataTable = oCFLEvento.SelectedObjects;
                                    string val = null;

                                    if (oDataTable != null)
                                    {
                                        val = System.Convert.ToString(oDataTable.GetValue(0, 0));
                                        if (pVal.ItemUID == "t_GLDCode")
                                        {
                                            oDBDSHeader.SetValue("U_PMCode", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_PMDesc", 0, oDataTable.GetValue("Name", 0));
                                            rsetGLDReq = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                            strQuery = @"SELECT IFNULL(MAX(""DocEntry""),0) AS ""DocEntry"" FROM ""@PGDM"" WHERE ""U_PMCode"" = '" + val + "'";
                                            rsetGLDReq.DoQuery(strQuery);
                                            string DocEntry = Convert.ToString(rsetGLDReq.Fields.Item("DocEntry").Value);
                                            oDBDSHeader.SetValue("DocEntry", oDBDSHeader.Offset, DocEntry);
                                        }
                                        if (pVal.ItemUID == "t_BasicDAC")
                                        {
                                            oDBDSHeader.SetValue("U_BSDAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_BSDAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_BasicCAC")
                                        {
                                            oDBDSHeader.SetValue("U_BSCAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_BSCAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_ArrDAC")
                                        {
                                            oDBDSHeader.SetValue("U_ARRDAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_ARRDAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_ArrCAC")
                                        {
                                            oDBDSHeader.SetValue("U_ARRCAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_ARRCAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_GRDAC")
                                        {
                                            oDBDSHeader.SetValue("U_GRDAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_GRDAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_GRCAC")
                                        {
                                            oDBDSHeader.SetValue("U_GRCAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_GRCAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_EOSDAC")
                                        {
                                            oDBDSHeader.SetValue("U_EOSDAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_EOSDAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_EOSCAC")
                                        {
                                            oDBDSHeader.SetValue("U_EOSCAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_EOSCAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_ITDAC")
                                        {
                                            oDBDSHeader.SetValue("U_INTDAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_INTDAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_ITCAC")
                                        {
                                            oDBDSHeader.SetValue("U_INTCAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_INTCAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_CashAC")
                                        {
                                            oDBDSHeader.SetValue("U_CASHAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_CASHAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_MCDAC")
                                        {
                                            oDBDSHeader.SetValue("U_MCDAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_MCDAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ItemUID == "t_MCCAC")
                                        {
                                            oDBDSHeader.SetValue("U_MCCAC", oDBDSHeader.Offset, val);
                                            oDBDSHeader.SetValue("U_MCCAD", 0, oDataTable.GetValue("AcctName", 0));
                                        }
                                        if (pVal.ColUID == "colAddDrc")
                                        {
                                            dtAdd.SetValue("dtAddDC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtAdd.SetValue("dtAddDD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtAdd.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colAddCrc")
                                        {
                                            dtAdd.SetValue("dtAddCC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtAdd.SetValue("dtAddCD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtAdd.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colDedDrc")
                                        {
                                            dtDed.SetValue("dtDedDC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtDed.SetValue("dtDedDD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtDed.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colDedCrc")
                                        {
                                            dtDed.SetValue("dtDedCC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtDed.SetValue("dtDedCD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtDed.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colCntDrc")
                                        {
                                            dtCont.SetValue("dtContDC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtCont.SetValue("dtContDD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtCont.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colCntCrc")
                                        {
                                            dtCont.SetValue("dtContCC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtCont.SetValue("dtContCD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtCont.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colLvDrc")
                                        {
                                            dtLeave.SetValue("dtLVDC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtLeave.SetValue("dtLVDD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtLeave.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colLvCrc")
                                        {
                                            dtLeave.SetValue("dtLVCC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtLeave.SetValue("dtLVCD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtLeave.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colLnDrc")
                                        {
                                            dtLoan.SetValue("dtLNDC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtLoan.SetValue("dtLNDD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtLoan.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colLnCrc")
                                        {
                                            dtLoan.SetValue("dtLNCC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtLoan.SetValue("dtLNCD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtLoan.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colAdvDrc")
                                        {
                                            dtAdv.SetValue("dtADVDC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtAdv.SetValue("dtADVDD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtAdv.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colAdvCrc")
                                        {
                                            dtAdv.SetValue("dtADVCC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtAdv.SetValue("dtADVCD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtAdv.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colOvtDrc")
                                        {
                                            dtOvt.SetValue("dtOVTDC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtOvt.SetValue("dtOVTDD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtOVT.LoadFromDataSource();
                                        }
                                        if (pVal.ColUID == "colOvtCrc")
                                        {
                                            dtOvt.SetValue("dtOVTCC", pVal.Row - 1, oDataTable.GetValue("AcctCode", 0));
                                            dtOvt.SetValue("dtOVTCD", pVal.Row - 1, oDataTable.GetValue("AcctName", 0));
                                            mtOVT.LoadFromDataSource();
                                        }
                                        if (frmGLDetermination.Mode == BoFormMode.fm_OK_MODE)
                                            frmGLDetermination.Mode = BoFormMode.fm_UPDATE_MODE;
                                    }
                                }
                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Choose From List Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }

                            break;
                        }

                    case SAPbouiCOM.BoEventTypes.et_CLICK:
                        {
                            try
                            {
                                switch (pVal.ItemUID)
                                {
                                    case "1":
                                        {
                                            //if (pVal.BeforeAction == true)
                                            //    return;
                                            if (pVal.BeforeAction == true)
                                            {
                                                BubbleEvent = false;
                                                if (frmGLDetermination.Mode == BoFormMode.fm_ADD_MODE || frmGLDetermination.Mode == BoFormMode.fm_UPDATE_MODE)
                                                {
                                                    SAPbobsCOM.GeneralService oGeneralService = null;
                                                    SAPbobsCOM.GeneralData oGeneralData = null;
                                                    SAPbobsCOM.GeneralDataCollection oSons = null;
                                                    SAPbobsCOM.GeneralData oSon = null;
                                                    SAPbobsCOM.CompanyService sCmp = null;
                                                    sCmp = GlobalVariables.oCompany.GetCompanyService();
                                                    oGeneralService = sCmp.GetGeneralService("PGDM");
                                                    oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                                    if (Convert.ToString(oDBDSHeader.GetValue("DocEntry", 0)) != "0" && Convert.ToString(oDBDSHeader.GetValue("DocEntry", 0)) != "")
                                                    {
                                                        string ax = Convert.ToString(oDBDSHeader.GetValue("DocEntry", 0));
                                                        oGeneralParams = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                                                        oGeneralParams.SetProperty("DocEntry", ax);
                                                        oGeneralData = oGeneralService.GetByParams(oGeneralParams);
                                                        oGeneralService.Delete(oGeneralParams);
                                                    }
                                                    sCmp = GlobalVariables.oCompany.GetCompanyService();
                                                    oGeneralService = sCmp.GetGeneralService("PGDM");
                                                    oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                                    oGeneralData.SetProperty("U_PMCode", oDBDSHeader.GetValue("U_PMCode", 0));
                                                    oGeneralData.SetProperty("U_PMDesc", oDBDSHeader.GetValue("U_PMDesc", 0));
                                                    oGeneralData.SetProperty("U_BSDAC", oDBDSHeader.GetValue("U_BSDAC", 0));
                                                    oGeneralData.SetProperty("U_BSDAD", oDBDSHeader.GetValue("U_BSDAD", 0));
                                                    oGeneralData.SetProperty("U_BSCAC", oDBDSHeader.GetValue("U_BSCAC", 0));
                                                    oGeneralData.SetProperty("U_BSCAD", oDBDSHeader.GetValue("U_BSCAD", 0));
                                                    oGeneralData.SetProperty("U_ARRDAC", oDBDSHeader.GetValue("U_ARRDAC", 0));
                                                    oGeneralData.SetProperty("U_ARRDAD", oDBDSHeader.GetValue("U_ARRDAD", 0));
                                                    oGeneralData.SetProperty("U_ARRCAC", oDBDSHeader.GetValue("U_ARRCAC", 0));
                                                    oGeneralData.SetProperty("U_ARRCAD", oDBDSHeader.GetValue("U_ARRCAD", 0));
                                                    oGeneralData.SetProperty("U_GRDAC", oDBDSHeader.GetValue("U_GRDAC", 0));
                                                    oGeneralData.SetProperty("U_GRDAD", oDBDSHeader.GetValue("U_GRDAD", 0));
                                                    oGeneralData.SetProperty("U_GRCAC", oDBDSHeader.GetValue("U_GRCAC", 0));
                                                    oGeneralData.SetProperty("U_GRCAD", oDBDSHeader.GetValue("U_GRCAD", 0));
                                                    oGeneralData.SetProperty("U_EOSDAC", oDBDSHeader.GetValue("U_EOSDAC", 0));
                                                    oGeneralData.SetProperty("U_EOSDAD", oDBDSHeader.GetValue("U_EOSDAD", 0));
                                                    oGeneralData.SetProperty("U_EOSCAC", oDBDSHeader.GetValue("U_EOSCAC", 0));
                                                    oGeneralData.SetProperty("U_EOSCAD", oDBDSHeader.GetValue("U_EOSCAD", 0));
                                                    oGeneralData.SetProperty("U_INTDAC", oDBDSHeader.GetValue("U_INTDAC", 0));
                                                    oGeneralData.SetProperty("U_INTDAD", oDBDSHeader.GetValue("U_INTDAD", 0));
                                                    oGeneralData.SetProperty("U_INTCAC", oDBDSHeader.GetValue("U_INTCAC", 0));
                                                    oGeneralData.SetProperty("U_INTCAD", oDBDSHeader.GetValue("U_INTCAD", 0));
                                                    oGeneralData.SetProperty("U_CASHAC", oDBDSHeader.GetValue("U_CASHAC", 0));
                                                    oGeneralData.SetProperty("U_CASHAD", oDBDSHeader.GetValue("U_CASHAD", 0));
                                                    oGeneralData.SetProperty("U_MCDAC", oDBDSHeader.GetValue("U_MCDAC", 0));
                                                    oGeneralData.SetProperty("U_MCDAD", oDBDSHeader.GetValue("U_MCDAD", 0));
                                                    oGeneralData.SetProperty("U_MCCAC", oDBDSHeader.GetValue("U_MCCAC", 0));
                                                    oGeneralData.SetProperty("U_MCCAD", oDBDSHeader.GetValue("U_MCCAD", 0));


                                                    oSons = oGeneralData.Child("PGDM1");

                                                    if (mtAdd.RowCount > 0)
                                                    {
                                                        for (int i = 1; i <= mtAdd.RowCount; i++)
                                                        {
                                                            if (!string.IsNullOrEmpty(Convert.ToString((mtAdd.Columns.Item(colAddCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value)))
                                                            {
                                                                oSon = oSons.Add();
                                                                string PayElmCode = Convert.ToString((mtAdd.Columns.Item(colAddCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayElmDesc = Convert.ToString((mtAdd.Columns.Item(colAddDesc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayAddDC = Convert.ToString((mtAdd.Columns.Item(colAddDrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayAddDD = Convert.ToString((mtAdd.Columns.Item(colAddDrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayAddCC = Convert.ToString((mtAdd.Columns.Item(colAddCrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayAddCD = Convert.ToString((mtAdd.Columns.Item(colAddCrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayAddGLT = Convert.ToString((mtAdd.Columns.Item(colAddGLT.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                oSon.SetProperty("U_PECode", PayElmCode);
                                                                oSon.SetProperty("U_PEDesc", PayElmDesc);
                                                                oSon.SetProperty("U_PEGLDRC", PayAddDC);
                                                                oSon.SetProperty("U_PEGLDRD", PayAddDD);
                                                                oSon.SetProperty("U_PEGLCRC", PayAddCC);
                                                                oSon.SetProperty("U_PEGLCRD", PayAddCD);
                                                                oSon.SetProperty("U_GLDType", PayAddGLT);
                                                            }
                                                        }
                                                    }
                                                    if (mtDed.RowCount > 0)
                                                    {
                                                        for (int i = 1; i <= mtDed.RowCount; i++)
                                                        {
                                                            if (!string.IsNullOrEmpty(Convert.ToString((mtDed.Columns.Item(colDedCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value)))
                                                            {
                                                                oSon = oSons.Add();
                                                                string PayElmCode = Convert.ToString((mtDed.Columns.Item(colDedCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayElmDesc = Convert.ToString((mtDed.Columns.Item(colDedDesc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayDedDC = Convert.ToString((mtDed.Columns.Item(colDedDrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayDedDD = Convert.ToString((mtDed.Columns.Item(colDedDrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayDedCC = Convert.ToString((mtDed.Columns.Item(colDedCrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayDedCD = Convert.ToString((mtDed.Columns.Item(colDedCrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayDedGLT = Convert.ToString((mtDed.Columns.Item(colDedGLT.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);

                                                                oSon.SetProperty("U_PECode", PayElmCode);
                                                                oSon.SetProperty("U_PEDesc", PayElmDesc);
                                                                oSon.SetProperty("U_PEGLDRC", PayDedDC);
                                                                oSon.SetProperty("U_PEGLDRD", PayDedDD);
                                                                oSon.SetProperty("U_PEGLCRC", PayDedCC);
                                                                oSon.SetProperty("U_PEGLCRD", PayDedCD);
                                                                oSon.SetProperty("U_GLDType", PayDedGLT);
                                                            }
                                                        }
                                                    }
                                                    if (mtCont.RowCount > 0)
                                                    {
                                                        for (int i = 1; i <= mtCont.RowCount; i++)
                                                        {
                                                            if (!string.IsNullOrEmpty(Convert.ToString((mtCont.Columns.Item(colCntCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value)))
                                                            {
                                                                oSon = oSons.Add();
                                                                string PayElmCode = Convert.ToString((mtCont.Columns.Item(colCntCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayElmDesc = Convert.ToString((mtCont.Columns.Item(colCntDesc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayCntDC = Convert.ToString((mtCont.Columns.Item(colCntDrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayCntDD = Convert.ToString((mtCont.Columns.Item(colCntDrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayCntCC = Convert.ToString((mtCont.Columns.Item(colCntCrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayCntCD = Convert.ToString((mtCont.Columns.Item(colCntCrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayCntGLT = Convert.ToString((mtCont.Columns.Item(colCntGLT.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);

                                                                oSon.SetProperty("U_PECode", PayElmCode);
                                                                oSon.SetProperty("U_PEDesc", PayElmDesc);
                                                                oSon.SetProperty("U_PEGLDRC", PayCntDC);
                                                                oSon.SetProperty("U_PEGLDRD", PayCntDD);
                                                                oSon.SetProperty("U_PEGLCRC", PayCntCC);
                                                                oSon.SetProperty("U_PEGLCRD", PayCntCD);
                                                                oSon.SetProperty("U_GLDType", PayCntGLT);
                                                            }
                                                        }
                                                    }
                                                    if (mtLeave.RowCount > 0)
                                                    {
                                                        for (int i = 1; i <= mtLeave.RowCount; i++)
                                                        {
                                                            if (!string.IsNullOrEmpty(Convert.ToString((mtLeave.Columns.Item(colLvCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value)))
                                                            {
                                                                oSon = oSons.Add();
                                                                string PayElmCode = Convert.ToString((mtLeave.Columns.Item(colLvCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayElmDesc = Convert.ToString((mtLeave.Columns.Item(colLvDesc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayLvDC = Convert.ToString((mtLeave.Columns.Item(colLvDrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayLvDD = Convert.ToString((mtLeave.Columns.Item(colLvDrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayLvCC = Convert.ToString((mtLeave.Columns.Item(colLvCrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayLvCD = Convert.ToString((mtLeave.Columns.Item(colLvCrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayLvGLT = Convert.ToString((mtLeave.Columns.Item(colLvGLT.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);

                                                                oSon.SetProperty("U_PECode", PayElmCode);
                                                                oSon.SetProperty("U_PEDesc", PayElmDesc);
                                                                oSon.SetProperty("U_PEGLDRC", PayLvDC);
                                                                oSon.SetProperty("U_PEGLDRD", PayLvDD);
                                                                oSon.SetProperty("U_PEGLCRC", PayLvCC);
                                                                oSon.SetProperty("U_PEGLCRD", PayLvCD);
                                                                oSon.SetProperty("U_GLDType", PayLvGLT);
                                                            }
                                                        }
                                                    }
                                                    if (mtLoan.RowCount > 0)
                                                    {
                                                        for (int i = 1; i <= mtLoan.RowCount; i++)
                                                        {
                                                            if (!string.IsNullOrEmpty(Convert.ToString((mtLoan.Columns.Item(colLnCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value)))
                                                            {
                                                                oSon = oSons.Add();
                                                                string PayElmCode = Convert.ToString((mtLoan.Columns.Item(colLnCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayElmDesc = Convert.ToString((mtLoan.Columns.Item(colLnDesc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayLnDC = Convert.ToString((mtLoan.Columns.Item(colLnDrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayLnDD = Convert.ToString((mtLoan.Columns.Item(colLnDrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayLnCC = Convert.ToString((mtLoan.Columns.Item(colLnCrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayLnCD = Convert.ToString((mtLoan.Columns.Item(colLnCrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayLnGLT = Convert.ToString((mtLoan.Columns.Item(colLnGLT.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);

                                                                oSon.SetProperty("U_PECode", PayElmCode);
                                                                oSon.SetProperty("U_PEDesc", PayElmDesc);
                                                                oSon.SetProperty("U_PEGLDRC", PayLnDC);
                                                                oSon.SetProperty("U_PEGLDRD", PayLnDD);
                                                                oSon.SetProperty("U_PEGLCRC", PayLnCC);
                                                                oSon.SetProperty("U_PEGLCRD", PayLnCD);
                                                                oSon.SetProperty("U_GLDType", PayLnGLT);
                                                            }
                                                        }
                                                    }
                                                    if (mtAdv.RowCount > 0)
                                                    {
                                                        for (int i = 1; i <= mtAdv.RowCount; i++)
                                                        {
                                                            if (!string.IsNullOrEmpty(Convert.ToString((mtAdv.Columns.Item(colAdvCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value)))
                                                            {
                                                                oSon = oSons.Add();
                                                                string PayElmCode = Convert.ToString((mtAdv.Columns.Item(colAdvCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayElmDesc = Convert.ToString((mtAdv.Columns.Item(colAdvDesc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayAdvDC = Convert.ToString((mtAdv.Columns.Item(colAdvDrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayAdvDD = Convert.ToString((mtAdv.Columns.Item(colAdvDrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayAdvCC = Convert.ToString((mtAdv.Columns.Item(colAdvCrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayAdvCD = Convert.ToString((mtAdv.Columns.Item(colAdvCrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayAdvGLT = Convert.ToString((mtAdv.Columns.Item(colAdvGLT.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);

                                                                oSon.SetProperty("U_PECode", PayElmCode);
                                                                oSon.SetProperty("U_PEDesc", PayElmDesc);
                                                                oSon.SetProperty("U_PEGLDRC", PayAdvDC);
                                                                oSon.SetProperty("U_PEGLDRD", PayAdvDD);
                                                                oSon.SetProperty("U_PEGLCRC", PayAdvCC);
                                                                oSon.SetProperty("U_PEGLCRD", PayAdvCD);
                                                                oSon.SetProperty("U_GLDType", PayAdvGLT);
                                                            }
                                                        }
                                                    }

                                                    if (mtOVT.RowCount > 0)
                                                    {
                                                        for (int i = 1; i <= mtOVT.RowCount; i++)
                                                        {
                                                            if (!string.IsNullOrEmpty(Convert.ToString((mtOVT.Columns.Item(colOvtCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value)))
                                                            {
                                                                oSon = oSons.Add();
                                                                string PayElmCode = Convert.ToString((mtOVT.Columns.Item(colOvtCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayElmDesc = Convert.ToString((mtOVT.Columns.Item(colOvtDesc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayOvtDC = Convert.ToString((mtOVT.Columns.Item(colOvtDrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayOvtDD = Convert.ToString((mtOVT.Columns.Item(colOvtDrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayOvtCC = Convert.ToString((mtOVT.Columns.Item(colOvtCrc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayOvtCD = Convert.ToString((mtOVT.Columns.Item(colOvtCrd.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                string PayOvtGLT = Convert.ToString((mtOVT.Columns.Item(colOvtGLT.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                                oSon.SetProperty("U_PECode", PayElmCode);
                                                                oSon.SetProperty("U_PEDesc", PayElmDesc);
                                                                oSon.SetProperty("U_PEGLDRC", PayOvtDC);
                                                                oSon.SetProperty("U_PEGLDRD", PayOvtDD);
                                                                oSon.SetProperty("U_PEGLCRC", PayOvtCC);
                                                                oSon.SetProperty("U_PEGLCRD", PayOvtCD);
                                                                oSon.SetProperty("U_GLDType", PayOvtGLT);
                                                            }
                                                        }
                                                    }
                                                    oGeneralService.Add(oGeneralData);
                                                    System.Media.SystemSounds.Asterisk.Play();
                                                    if (frmGLDetermination.Mode == BoFormMode.fm_UPDATE_MODE)
                                                    {
                                                        frmGLDetermination.Mode = BoFormMode.fm_OK_MODE;
                                                        rsetGLDReq = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                                        strQuery = @"SELECT IFNULL(MAX(""DocEntry""),0) AS ""DocEntry"" FROM ""@PGDM"" WHERE ""U_PMCode"" = '" + oDBDSHeader.GetValue("U_PMCode", 0) + "'";
                                                        rsetGLDReq.DoQuery(strQuery);
                                                        string vDocEntry = Convert.ToString(rsetGLDReq.Fields.Item("DocEntry").Value);
                                                        oDBDSHeader.SetValue("DocEntry", oDBDSHeader.Offset, vDocEntry);
                                                    }
                                                    else
                                                        frmGLDetermination.Mode = BoFormMode.fm_ADD_MODE;

                                                }
                                            }
                                            break;

                                        }
                                    case "b_Copy":
                                        {
                                            if (b_Copy.Enabled == true)
                                            {
                                                Old_GLDCode = frmGLDetermination.Items.Item("t_GLDCode").Specific.Value;
                                                //-------- Initializing Form 
                                                if (Old_GLDCode != "")
                                                {
                                                    frmGLDetermination.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE;
                                                    rsetGLDReq = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                                    //---- Get Max Document Number from PLNR table ----------------------
                                                    strQuery = @"SELECT IFNULL(MAX(""DocNum""),0)+1 as ""DocNum"" from ""@PGDM""";
                                                    rsetGLDReq.DoQuery(strQuery);
                                                    Int32 vDocNum = rsetGLDReq.Fields.Item("DocNum").Value;
                                                    frmGLDetermination.Items.Item("t_DocNum").Specific.value = vDocNum;
                                                    CopyGLTCodeData(Old_GLDCode);
                                                    frmGLDetermination.Items.Item("t_GLDCode").Specific.Value = "";
                                                    frmGLDetermination.Items.Item("t_GLDName").Specific.Value = "";
                                                    frmGLDetermination.Items.Item("b_Copy").Enabled = false;
                                                    Copy_Flag = true;
                                                }
                                            }
                                            //---- Ends
                                            break;
                                        }
                                }
                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }

                            break;
                        }
                    case SAPbouiCOM.BoEventTypes.et_LOST_FOCUS:
                        {
                            try
                            {
                                switch (pVal.ItemUID)
                                {
                                    case "t_GLDCode":
                                        {
                                            if (this.t_GLDCode != null && this.t_GLDCode.Item.Enabled == true)
                                            {
                                                if (pVal.BeforeAction == false)   //frmGLDetermination.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & 
                                                {
                                                    if (frmGLDetermination.Items.Item("t_GLDCode").Specific.value != "")
                                                    {
                                                        rsetGLDReq = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                                        strQuery = "";
                                                        string vPayLoc = frmGLDetermination.Items.Item("t_GLDCode").Specific.value == "" ? "0" : frmGLDetermination.Items.Item("t_GLDCode").Specific.value;
                                                        strQuery = @"SELECT * from ""@PGDM""  Where ""U_PMCode""='" + vPayLoc + @"' AND ""Canceled""='N' ";
                                                        rsetGLDReq.DoQuery(strQuery);
                                                        int i = rsetGLDReq.RecordCount;

                                                        if (rsetGLDReq.RecordCount > 0)
                                                        {
                                                            PopulateMatrixAll();
                                                            frmGLDetermination.Items.Item("b_Copy").Enabled = true;
                                                            frmGLDetermination.Mode = BoFormMode.fm_OK_MODE;
                                                        }
                                                        else
                                                        {
                                                            //------- Populate Matrix ----
                                                            if (Copy_Flag == false)
                                                            {
                                                                oDBDSHeader.SetValue("U_BSDAC", 0, "");
                                                                oDBDSHeader.SetValue("U_BSDAD", 0, "");
                                                                oDBDSHeader.SetValue("U_BSCAC", 0, "");
                                                                oDBDSHeader.SetValue("U_BSCAD", 0, "");
                                                                oDBDSHeader.SetValue("U_ARRDAC", 0, "");
                                                                oDBDSHeader.SetValue("U_ARRDAD", 0, "");
                                                                oDBDSHeader.SetValue("U_ARRCAC", 0, "");
                                                                oDBDSHeader.SetValue("U_ARRCAD", 0, "");
                                                                oDBDSHeader.SetValue("U_GRDAC", 0, "");
                                                                oDBDSHeader.SetValue("U_GRDAD", 0, "");
                                                                oDBDSHeader.SetValue("U_GRCAC", 0, "");
                                                                oDBDSHeader.SetValue("U_GRCAD", 0, "");
                                                                oDBDSHeader.SetValue("U_EOSDAC", 0, "");
                                                                oDBDSHeader.SetValue("U_EOSDAD", 0, "");
                                                                oDBDSHeader.SetValue("U_EOSCAC", 0, "");
                                                                oDBDSHeader.SetValue("U_EOSCAD", 0, "");
                                                                oDBDSHeader.SetValue("U_INTDAC", 0, "");
                                                                oDBDSHeader.SetValue("U_INTDAD", 0, "");
                                                                oDBDSHeader.SetValue("U_INTCAC", 0, "");
                                                                oDBDSHeader.SetValue("U_INTCAD", 0, "");
                                                                oDBDSHeader.SetValue("U_MCDAC", 0, "");
                                                                oDBDSHeader.SetValue("U_MCDAD", 0, "");
                                                                oDBDSHeader.SetValue("U_MCCAC", 0, "");
                                                                oDBDSHeader.SetValue("U_MCCAD", 0, "");
                                                                LoadAllmatrixdata();
                                                                rsetPayElementAdd = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                                                strQuery = @"SELECT ""AcctCode"",""AcctName"" FROM OACT WHERE ""AcctName"" LIKE 'General Cash%'";
                                                                rsetPayElementAdd.DoQuery(strQuery);
                                                                if (rsetPayElementAdd.RecordCount > 0)
                                                                {
                                                                    oDBDSHeader.SetValue("U_CASHAC", 0, rsetPayElementAdd.Fields.Item("AcctCode").Value);
                                                                    oDBDSHeader.SetValue("U_CASHAD", 0, rsetPayElementAdd.Fields.Item("AcctName").Value);
                                                                }
                                                                else
                                                                {
                                                                    oDBDSHeader.SetValue("U_CASHAC", 0, "");
                                                                    oDBDSHeader.SetValue("U_CASHAD", 0, "");
                                                                }
                                                            }
                                                        }
                                                        //------- End populate matric -------
                                                    }
                                                }

                                            }
                                        }
                                        break;
                                }

                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Item Pressed Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }
                            break;
                        }
                }
            }

            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Item Event Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }

        private void PopulateMatrixAll()
        {
            try
            {
                frmGLDetermination.Freeze(true);
                rsetPayElementHeader = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                string vPayLoc;

                vPayLoc = oDBDSHeader.GetValue("U_PMCode", 0); //frmGLDetermination.Items.Item("t_GLDCode").Specific.value == "" ? "0" : frmGLDetermination.Items.Item("t_GLDCode").Specific.value;
                strQuery = @"SELECT ""DocNum"",""DocEntry"", ""U_PMCode"",""U_PMDesc"",""U_BSDAC"",""U_BSDAD"",""U_BSCAC"",""U_BSCAD"", " +
                           @" ""U_ARRDAC"",""U_ARRDAD"",""U_ARRCAC"",""U_ARRCAD"",""U_GRDAC"",""U_GRDAD"",""U_GRCAC"",""U_GRCAD"", " +
                           @" ""U_EOSDAC"",""U_EOSDAD"",""U_EOSCAC"",""U_EOSCAD"",""U_INTDAC"",""U_INTDAD"",""U_INTCAC"",""U_INTCAD"",""U_CASHAC"",""U_CASHAD""," +
                           @" ""U_MCDAC"",""U_MCDAD"",""U_MCCAC"",""U_MCCAD"" " +
                           @" from ""@PGDM"" m " +
                           @" Where m.""U_PMCode""='" + vPayLoc + @"' AND m.""Canceled""='N' ";


                rsetPayElementHeader.DoQuery(strQuery);
                string vLocation = rsetPayElementHeader.Fields.Item("U_PMCode").Value;
                oDBDSHeader.SetValue("DocNum", 0, rsetPayElementHeader.Fields.Item("DocNum").Value);
                oDBDSHeader.SetValue("DocEntry", 0, rsetPayElementHeader.Fields.Item("DocEntry").Value);
                //oDBDSHeader.SetValue("U_PMCode", 0, rsetPayElementHeader.Fields.Item("U_PMCode").Value);
                oDBDSHeader.SetValue("U_PMDesc", 0, rsetPayElementHeader.Fields.Item("U_PMDesc").Value);
                oDBDSHeader.SetValue("U_BSDAC", 0, rsetPayElementHeader.Fields.Item("U_BSDAC").Value);
                oDBDSHeader.SetValue("U_BSDAD", 0, rsetPayElementHeader.Fields.Item("U_BSDAD").Value);
                oDBDSHeader.SetValue("U_BSCAC", 0, rsetPayElementHeader.Fields.Item("U_BSCAC").Value);
                oDBDSHeader.SetValue("U_BSCAD", 0, rsetPayElementHeader.Fields.Item("U_BSCAD").Value);
                oDBDSHeader.SetValue("U_ARRDAC", 0, rsetPayElementHeader.Fields.Item("U_ARRDAC").Value);
                oDBDSHeader.SetValue("U_ARRDAD", 0, rsetPayElementHeader.Fields.Item("U_ARRDAD").Value);
                oDBDSHeader.SetValue("U_ARRCAC", 0, rsetPayElementHeader.Fields.Item("U_ARRCAC").Value);
                oDBDSHeader.SetValue("U_ARRCAD", 0, rsetPayElementHeader.Fields.Item("U_ARRCAD").Value);
                oDBDSHeader.SetValue("U_GRDAC", 0, rsetPayElementHeader.Fields.Item("U_GRDAC").Value);
                oDBDSHeader.SetValue("U_GRDAD", 0, rsetPayElementHeader.Fields.Item("U_GRDAD").Value);
                oDBDSHeader.SetValue("U_GRCAC", 0, rsetPayElementHeader.Fields.Item("U_GRCAC").Value);
                oDBDSHeader.SetValue("U_GRCAD", 0, rsetPayElementHeader.Fields.Item("U_GRCAD").Value);
                oDBDSHeader.SetValue("U_EOSDAC", 0, rsetPayElementHeader.Fields.Item("U_EOSDAC").Value);
                oDBDSHeader.SetValue("U_EOSDAD", 0, rsetPayElementHeader.Fields.Item("U_EOSDAD").Value);
                oDBDSHeader.SetValue("U_EOSCAC", 0, rsetPayElementHeader.Fields.Item("U_EOSCAC").Value);
                oDBDSHeader.SetValue("U_EOSCAD", 0, rsetPayElementHeader.Fields.Item("U_EOSCAD").Value);
                oDBDSHeader.SetValue("U_INTDAC", 0, rsetPayElementHeader.Fields.Item("U_INTDAC").Value);
                oDBDSHeader.SetValue("U_INTDAD", 0, rsetPayElementHeader.Fields.Item("U_INTDAD").Value);
                oDBDSHeader.SetValue("U_INTCAC", 0, rsetPayElementHeader.Fields.Item("U_INTCAC").Value);
                oDBDSHeader.SetValue("U_INTCAD", 0, rsetPayElementHeader.Fields.Item("U_INTCAD").Value);
                oDBDSHeader.SetValue("U_CASHAC", 0, rsetPayElementHeader.Fields.Item("U_CASHAC").Value);
                oDBDSHeader.SetValue("U_CASHAD", 0, rsetPayElementHeader.Fields.Item("U_CASHAD").Value);

                oDBDSHeader.SetValue("U_MCDAC", 0, rsetPayElementHeader.Fields.Item("U_MCDAC").Value);
                oDBDSHeader.SetValue("U_MCDAD", 0, rsetPayElementHeader.Fields.Item("U_MCDAD").Value);
                oDBDSHeader.SetValue("U_MCCAC", 0, rsetPayElementHeader.Fields.Item("U_MCCAC").Value);
                oDBDSHeader.SetValue("U_MCCAD", 0, rsetPayElementHeader.Fields.Item("U_MCCAD").Value);

                rsetPayElementAdd = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Addition' 
                UNION ALL
                SELECT ""Code"" AS ""U_PECode"",""Name"" AS  ""U_PEDesc"",'' ""U_PEGLDRC"",'' ""U_PEGLDRD"",'' ""U_PEGLCRC"",
                '' ""U_PEGLCRD"",'Addition' ""U_GLDType"" FROM ""@OEMD""
                WHERE (""U_ElGroup"" = 'A' OR ""U_ElGroup"" = 'R' ) AND ""U_PaidCat"" <> 'O' AND ""Code"" NOT IN (
                SELECT d.""U_PECode""
                from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry"" = d.""DocEntry""
                Where m.""U_PMCode"" = '" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled"" = 'N' AND d.""U_GLDType"" = 'Addition') ";

                rsetPayElementAdd.DoQuery(strQuery);
                dtAdd.Rows.Clear();

                for (int i = 0; i < rsetPayElementAdd.RecordCount; i++)
                {
                    dtAdd.Rows.Add(1);
                    dtAdd.SetValue("dtAddPC", i, rsetPayElementAdd.Fields.Item("U_PECode").Value);
                    dtAdd.SetValue("dtAddPD", i, rsetPayElementAdd.Fields.Item("U_PEDesc").Value);
                    dtAdd.SetValue("dtAddDC", i, rsetPayElementAdd.Fields.Item("U_PEGLDRC").Value);
                    dtAdd.SetValue("dtAddDD", i, rsetPayElementAdd.Fields.Item("U_PEGLDRD").Value);
                    dtAdd.SetValue("dtAddCC", i, rsetPayElementAdd.Fields.Item("U_PEGLCRC").Value);
                    dtAdd.SetValue("dtAddCD", i, rsetPayElementAdd.Fields.Item("U_PEGLCRD").Value);
                    dtAdd.SetValue("dtAddGLT", i, rsetPayElementAdd.Fields.Item("U_GLDType").Value);
                    rsetPayElementAdd.MoveNext();
                }
                mtAdd.LoadFromDataSource();

                //--------------- Load Deduction Matrix Data
                rsetPayElementDed = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Deduction' 
                UNION ALL
                SELECT ""Code"" AS ""U_PECode"",""Name"" AS  ""U_PEDesc"",'' ""U_PEGLDRC"",'' ""U_PEGLDRD"",'' ""U_PEGLCRC"",
                '' ""U_PEGLCRD"",'Deduction' ""U_GLDType"" FROM ""@OEMD""
                WHERE ""U_ElGroup"" = 'D' AND ""U_PaidCat"" <> 'O' AND ""Code"" NOT IN (
                SELECT d.""U_PECode""
                from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry"" = d.""DocEntry""
                Where m.""U_PMCode"" = '" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled"" = 'N' AND d.""U_GLDType"" = 'Deduction')";

                rsetPayElementDed.DoQuery(strQuery);
                dtDed.Rows.Clear();

                for (int i = 0; i < rsetPayElementDed.RecordCount; i++)
                {
                    dtDed.Rows.Add(1);
                    dtDed.SetValue("dtDedPC", i, rsetPayElementDed.Fields.Item("U_PECode").Value);
                    dtDed.SetValue("dtDedPD", i, rsetPayElementDed.Fields.Item("U_PEDesc").Value);
                    dtDed.SetValue("dtDedDC", i, rsetPayElementDed.Fields.Item("U_PEGLDRC").Value);
                    dtDed.SetValue("dtDedDD", i, rsetPayElementDed.Fields.Item("U_PEGLDRD").Value);
                    dtDed.SetValue("dtDedCC", i, rsetPayElementDed.Fields.Item("U_PEGLCRC").Value);
                    dtDed.SetValue("dtDedCD", i, rsetPayElementDed.Fields.Item("U_PEGLCRD").Value);
                    dtDed.SetValue("dtDedGLT", i, rsetPayElementDed.Fields.Item("U_GLDType").Value);
                    rsetPayElementDed.MoveNext();
                }
                mtDed.LoadFromDataSource();

                ////--------------- End ---------------------

                ////--------------- Load Contribution Matrix Data --------
                rsetPayElementCont = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Cont' 
                UNION ALL
                SELECT ""Code"" AS ""U_PECode"",""Name"" AS  ""U_PEDesc"",'' ""U_PEGLDRC"",'' ""U_PEGLDRD"",'' ""U_PEGLCRC"",
                '' ""U_PEGLCRD"",'Cont' ""U_GLDType"" FROM ""@OEMD""
                WHERE ""U_ElGroup"" = 'C' AND ""Code"" NOT IN (
                SELECT d.""U_PECode""
                from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry"" = d.""DocEntry""
                Where m.""U_PMCode"" = '" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled"" = 'N' AND d.""U_GLDType"" = 'Cont')";
                rsetPayElementCont.DoQuery(strQuery);
                dtCont.Rows.Clear();
                for (int i = 0; i < rsetPayElementCont.RecordCount; i++)
                {
                    dtCont.Rows.Add(1);
                    dtCont.SetValue("dtContPC", i, rsetPayElementCont.Fields.Item("U_PECode").Value);
                    dtCont.SetValue("dtContPD", i, rsetPayElementCont.Fields.Item("U_PEDesc").Value);
                    dtCont.SetValue("dtContDC", i, rsetPayElementCont.Fields.Item("U_PEGLDRC").Value);
                    dtCont.SetValue("dtContDD", i, rsetPayElementCont.Fields.Item("U_PEGLDRD").Value);
                    dtCont.SetValue("dtContCC", i, rsetPayElementCont.Fields.Item("U_PEGLCRC").Value);
                    dtCont.SetValue("dtContCD", i, rsetPayElementCont.Fields.Item("U_PEGLCRD").Value);
                    dtCont.SetValue("dtContGLT", i, rsetPayElementCont.Fields.Item("U_GLDType").Value);
                    rsetPayElementCont.MoveNext();
                }
                mtCont.LoadFromDataSource();
                //--------------- End --------------------------
                //--------------- Load Leave Matrix data
                rsetPayElementLeave = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Leave' 
                    UNION ALL
                SELECT 'LENCASH' ""U_PECode"",'Leave Encashment' ""U_PEDesc"",'' ""U_PEGLDRC"",'' ""U_PEGLDRD"",'' ""U_PEGLCRC"",'' ""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Leave' " +
                @" AND NOT EXISTS(SELECT * FROM  ""@PGDM"" mm Inner Join ""@PGDM1"" dd ON m.""DocEntry"" = d.""DocEntry""
                   Where mm.""U_PMCode"" = '" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND mm.""Canceled"" = 'N' AND dd.""U_GLDType"" = 'Leave' AND dd.""U_PECode"" = 'LENCASH')";
                rsetPayElementLeave.DoQuery(strQuery);
                dtLeave.Rows.Clear();
                if (rsetPayElementLeave.RecordCount > 0)
                {
                    for (int i = 0; i < rsetPayElementLeave.RecordCount; i++)
                    {
                        dtLeave.Rows.Add(1);
                        dtLeave.SetValue("dtLVPC", i, rsetPayElementLeave.Fields.Item("U_PECode").Value);
                        dtLeave.SetValue("dtLVPD", i, rsetPayElementLeave.Fields.Item("U_PEDesc").Value);
                        dtLeave.SetValue("dtLVDC", i, rsetPayElementLeave.Fields.Item("U_PEGLDRC").Value);
                        dtLeave.SetValue("dtLVDD", i, rsetPayElementLeave.Fields.Item("U_PEGLDRD").Value);
                        dtLeave.SetValue("dtLVCC", i, rsetPayElementLeave.Fields.Item("U_PEGLCRC").Value);
                        dtLeave.SetValue("dtLVCD", i, rsetPayElementLeave.Fields.Item("U_PEGLCRD").Value);
                        dtLeave.SetValue("dtLVGLT", i, rsetPayElementLeave.Fields.Item("U_GLDType").Value);
                        rsetPayElementLeave.MoveNext();
                    }
                }
                else
                {
                    dtLeave.Rows.Add(1);
                    dtLeave.SetValue("dtLVPC", 0, "LWOP");
                    dtLeave.SetValue("dtLVPD", 0, "Leave Without Pay");
                    dtLeave.SetValue("dtLVGLT", 0, "Leave");

                    dtLeave.Rows.Add(1);
                    dtLeave.SetValue("dtLVPC", 1, "LENCASH");
                    dtLeave.SetValue("dtLVPD", 1, "Leave Encashment");
                    dtLeave.SetValue("dtLVGLT", 1, "Leave");
                }
                mtLeave.LoadFromDataSource();
                //--------------- End --------------------
                //--------------- Load Loan Matrix data
                rsetPayElementLoan = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Loan' 
                   UNION ALL 
                  SELECT ""Code"",""Name"",'','','','','Loan' " +
                 @" from ""@PLAD"" m  Where m.""Code"" is not null AND m.""Canceled""='N' AND ""Code"" NOT IN (SELECT ""U_PECode"" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Loan')";
                rsetPayElementLoan.DoQuery(strQuery);
                dtLoan.Rows.Clear();
                for (int i = 0; i < rsetPayElementLoan.RecordCount; i++)
                {
                    dtLoan.Rows.Add(1);
                    dtLoan.SetValue("dtLNPC", i, rsetPayElementLoan.Fields.Item("U_PECode").Value);
                    dtLoan.SetValue("dtLNPD", i, rsetPayElementLoan.Fields.Item("U_PEDesc").Value);
                    dtLoan.SetValue("dtLNDC", i, rsetPayElementLoan.Fields.Item("U_PEGLDRC").Value);
                    dtLoan.SetValue("dtLNDD", i, rsetPayElementLoan.Fields.Item("U_PEGLDRD").Value);
                    dtLoan.SetValue("dtLNCC", i, rsetPayElementLoan.Fields.Item("U_PEGLCRC").Value);
                    dtLoan.SetValue("dtLNCD", i, rsetPayElementLoan.Fields.Item("U_PEGLCRD").Value);
                    dtLoan.SetValue("dtLNGLT", i, rsetPayElementLoan.Fields.Item("U_GLDType").Value);
                    rsetPayElementLoan.MoveNext();
                }
                mtLoan.LoadFromDataSource();
                //--------------- End --------------------
                //--------------- Load Advance Matrix -----
                rsetPayElementAdv = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Advance' ";
                rsetPayElementAdv.DoQuery(strQuery);
                dtAdv.Rows.Clear();
                if (rsetPayElementAdv.RecordCount > 0)
                {
                    for (int i = 0; i < rsetPayElementAdv.RecordCount; i++)
                    {
                        dtAdv.Rows.Add(1);
                        dtAdv.SetValue("dtADVPC", i, rsetPayElementAdv.Fields.Item("U_PECode").Value);
                        dtAdv.SetValue("dtADVPD", i, rsetPayElementAdv.Fields.Item("U_PEDesc").Value);
                        dtAdv.SetValue("dtADVDC", i, rsetPayElementAdv.Fields.Item("U_PEGLDRC").Value);
                        dtAdv.SetValue("dtADVDD", i, rsetPayElementAdv.Fields.Item("U_PEGLDRD").Value);
                        dtAdv.SetValue("dtADVCC", i, rsetPayElementAdv.Fields.Item("U_PEGLCRC").Value);
                        dtAdv.SetValue("dtADVCD", i, rsetPayElementAdv.Fields.Item("U_PEGLCRD").Value);
                        dtAdv.SetValue("dtADVGLT", i, rsetPayElementAdv.Fields.Item("U_GLDType").Value);
                        rsetPayElementAdv.MoveNext();
                    }
                }
                else
                {
                    dtAdv.Rows.Add(1);
                    dtAdv.SetValue("dtADVPC", 0, "ADV");
                    dtAdv.SetValue("dtADVPD", 0, "Advance Against Salary");
                    dtAdv.SetValue("dtADVGLT", 0, "Advance");
                }
                mtAdv.LoadFromDataSource();
                //---------------End-------------------- -
                //--------------- Load OVT Matrix -----
                rsetPayElementOvt = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='OverTime'
                UNION ALL
                SELECT ""Code"" AS ""U_PECode"",""Name"" AS  ""U_PEDesc"",'' ""U_PEGLDRC"",'' ""U_PEGLDRD"",'' ""U_PEGLCRC"",
                '' ""U_PEGLCRD"",'OverTime' ""U_GLDType"" FROM ""@OEMD""
                WHERE ""U_ElGroup"" = 'A' AND ""U_PaidCat"" = 'O' AND ""Code"" NOT IN (
                SELECT d.""U_PECode""
                from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry"" = d.""DocEntry""
                Where m.""U_PMCode"" = '" + oDBDSHeader.GetValue("U_PMCode", 0) + @"' AND m.""Canceled"" = 'N' AND d.""U_GLDType"" = 'OverTime') ";
                rsetPayElementOvt.DoQuery(strQuery);
                dtOvt.Rows.Clear();
                if (rsetPayElementOvt.RecordCount > 0)
                {
                    for (int i = 0; i < rsetPayElementOvt.RecordCount; i++)
                    {
                        dtOvt.Rows.Add(1);
                        dtOvt.SetValue("dtOVTPC", i, rsetPayElementOvt.Fields.Item("U_PECode").Value);
                        dtOvt.SetValue("dtOVTPD", i, rsetPayElementOvt.Fields.Item("U_PEDesc").Value);
                        dtOvt.SetValue("dtOVTDC", i, rsetPayElementOvt.Fields.Item("U_PEGLDRC").Value);
                        dtOvt.SetValue("dtOVTDD", i, rsetPayElementOvt.Fields.Item("U_PEGLDRD").Value);
                        dtOvt.SetValue("dtOVTCC", i, rsetPayElementOvt.Fields.Item("U_PEGLCRC").Value);
                        dtOvt.SetValue("dtOVTCD", i, rsetPayElementOvt.Fields.Item("U_PEGLCRD").Value);
                        dtOvt.SetValue("dtOVTGLT", i, rsetPayElementOvt.Fields.Item("U_GLDType").Value);
                        rsetPayElementOvt.MoveNext();
                    }
                }
                else
                {
                    dtOvt.Rows.Add(1);
                    dtOvt.SetValue("dtOVTPC", 0, "OT");
                    dtOvt.SetValue("dtOVTPD", 0, "OverTime Salary");
                    dtOvt.SetValue("dtOVTGLT", 0, "OverTime");
                }

                mtOVT.LoadFromDataSource();
                frmGLDetermination.Freeze(false);
            }
            catch (Exception ex)
            {
                frmGLDetermination.Freeze(false);
                EventHandler.oApplication.StatusBar.SetText("Addition Load Matric Item Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }

        private void CopyGLTCodeData(string vGLTCode)
        {
            try
            {
                rsetPayElementHeader = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                //string vPayLoc = "";
                if (vGLTCode != "")
                {
                    // vPayLoc = frmGLDetermination.Items.Item("t_GLDCode").Specific.value == "" ? "0" : frmGLDetermination.Items.Item("t_GLDCode").Specific.value;
                    strQuery = @"SELECT ""DocNum"",""DocEntry"", ""U_PMCode"",""U_PMDesc"",""U_BSDAC"",""U_BSDAD"",""U_BSCAC"",""U_BSCAD"", " +
                               @" ""U_ARRDAC"",""U_ARRDAD"",""U_ARRCAC"",""U_ARRCAD"",""U_GRDAC"",""U_GRDAD"",""U_GRCAC"",""U_GRCAD"", " +
                               @" ""U_EOSDAC"",""U_EOSDAD"",""U_EOSCAC"",""U_EOSCAD"",""U_INTDAC"",""U_INTDAD"",""U_INTCAC"",""U_INTCAD"" " +
                               @" from ""@PGDM"" m " +
                               @" Where m.""U_PMCode""='" + vGLTCode + @"' AND m.""Canceled""='N' ";

                    //    strQuery = @"SELECT ""DocNum"", ""U_PMCode"",""U_PMDesc"",""U_BSDAC"",""U_BSDAD"",""U_BSCAC"",""U_BSCAD"", " +
                    //@" ""U_ARRDAC"",""U_ARRDAD"",""U_ARRCAC"",""U_ARRCAD"",""U_GRDAC"",""U_GRDAD"",""U_GRCAC"",""U_GRCAD"", " +
                    //@" ""U_EOSDAC"",""U_EOSDAD"",""U_EOSCAC"",""U_EOSCAD"",""U_INTDAC"",""U_INTDAD"",""U_INTCAC"",""U_INTCAD"", " +
                    //@" ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                    //@" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                    //@" Where m.""U_PMCode""='" + vPayLoc + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Addition' ";
                }

                rsetPayElementHeader.DoQuery(strQuery);

                //int aa = oDBDSDetail.Size;
                //for (int a = 0; a < aa; a++)
                //{
                //    oDBDSDetail.RemoveRecord(0);
                //}
                string vLocation = rsetPayElementHeader.Fields.Item("U_PMCode").Value;
                //    oDBDSHeader.SetValue("DocNum", 0, rsetPayElementHeader.Fields.Item("DocNum").Value);
                //    oDBDSHeader.SetValue("DocEntry", 0, rsetPayElementHeader.Fields.Item("DocEntry").Value);
                //oDBDSHeader.SetValue("U_PMCode", 0, rsetPayElementHeader.Fields.Item("U_PMCode").Value);
                //oDBDSHeader.SetValue("U_PMDesc", 0, rsetPayElementHeader.Fields.Item("U_PMDesc").Value);
                string bsAc = rsetPayElementHeader.Fields.Item("U_BSDAC").Value;
                oDBDSHeader.SetValue("U_BSDAC", 0, rsetPayElementHeader.Fields.Item("U_BSDAC").Value);
                oDBDSHeader.SetValue("U_BSDAD", 0, rsetPayElementHeader.Fields.Item("U_BSDAD").Value);
                oDBDSHeader.SetValue("U_BSCAC", 0, rsetPayElementHeader.Fields.Item("U_BSCAC").Value);
                oDBDSHeader.SetValue("U_BSCAD", 0, rsetPayElementHeader.Fields.Item("U_BSCAD").Value);
                oDBDSHeader.SetValue("U_ARRDAC", 0, rsetPayElementHeader.Fields.Item("U_ARRDAC").Value);
                oDBDSHeader.SetValue("U_ARRDAD", 0, rsetPayElementHeader.Fields.Item("U_ARRDAD").Value);
                oDBDSHeader.SetValue("U_ARRCAC", 0, rsetPayElementHeader.Fields.Item("U_ARRCAC").Value);
                oDBDSHeader.SetValue("U_ARRCAD", 0, rsetPayElementHeader.Fields.Item("U_ARRCAD").Value);
                oDBDSHeader.SetValue("U_GRDAC", 0, rsetPayElementHeader.Fields.Item("U_GRDAC").Value);
                oDBDSHeader.SetValue("U_GRDAD", 0, rsetPayElementHeader.Fields.Item("U_GRDAD").Value);
                oDBDSHeader.SetValue("U_GRCAC", 0, rsetPayElementHeader.Fields.Item("U_GRCAC").Value);
                oDBDSHeader.SetValue("U_GRCAD", 0, rsetPayElementHeader.Fields.Item("U_GRCAD").Value);
                oDBDSHeader.SetValue("U_EOSDAC", 0, rsetPayElementHeader.Fields.Item("U_EOSDAC").Value);
                oDBDSHeader.SetValue("U_EOSDAD", 0, rsetPayElementHeader.Fields.Item("U_EOSDAD").Value);
                oDBDSHeader.SetValue("U_EOSCAC", 0, rsetPayElementHeader.Fields.Item("U_EOSCAC").Value);
                oDBDSHeader.SetValue("U_EOSCAD", 0, rsetPayElementHeader.Fields.Item("U_EOSCAD").Value);
                oDBDSHeader.SetValue("U_INTDAC", 0, rsetPayElementHeader.Fields.Item("U_INTDAC").Value);
                oDBDSHeader.SetValue("U_INTDAD", 0, rsetPayElementHeader.Fields.Item("U_INTDAD").Value);
                oDBDSHeader.SetValue("U_INTCAC", 0, rsetPayElementHeader.Fields.Item("U_INTCAC").Value);
                oDBDSHeader.SetValue("U_INTCAD", 0, rsetPayElementHeader.Fields.Item("U_INTCAD").Value);

                rsetPayElementAdd = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + vGLTCode + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Addition' ";

                rsetPayElementAdd.DoQuery(strQuery);
                dtAdd.Rows.Clear();

                for (int i = 0; i < rsetPayElementAdd.RecordCount; i++)
                {
                    dtAdd.Rows.Add(1);
                    dtAdd.SetValue("dtAddPC", i, rsetPayElementAdd.Fields.Item("U_PECode").Value);
                    dtAdd.SetValue("dtAddPD", i, rsetPayElementAdd.Fields.Item("U_PEDesc").Value);
                    dtAdd.SetValue("dtAddDC", i, rsetPayElementAdd.Fields.Item("U_PEGLDRC").Value);
                    dtAdd.SetValue("dtAddDD", i, rsetPayElementAdd.Fields.Item("U_PEGLDRD").Value);
                    dtAdd.SetValue("dtAddCC", i, rsetPayElementAdd.Fields.Item("U_PEGLCRC").Value);
                    dtAdd.SetValue("dtAddCD", i, rsetPayElementAdd.Fields.Item("U_PEGLCRD").Value);
                    dtAdd.SetValue("dtAddGLT", i, rsetPayElementAdd.Fields.Item("U_GLDType").Value);
                    rsetPayElementAdd.MoveNext();
                }
                mtAdd.LoadFromDataSource();

                //--------------- Load Deduction Matrix Data
                rsetPayElementDed = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + vGLTCode + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Deduction' ";

                rsetPayElementDed.DoQuery(strQuery);
                dtDed.Rows.Clear();

                for (int i = 0; i < rsetPayElementDed.RecordCount; i++)
                {
                    dtDed.Rows.Add(1);
                    dtDed.SetValue("dtDedPC", i, rsetPayElementDed.Fields.Item("U_PECode").Value);
                    dtDed.SetValue("dtDedPD", i, rsetPayElementDed.Fields.Item("U_PEDesc").Value);
                    dtDed.SetValue("dtDedDC", i, rsetPayElementDed.Fields.Item("U_PEGLDRC").Value);
                    dtDed.SetValue("dtDedDD", i, rsetPayElementDed.Fields.Item("U_PEGLDRD").Value);
                    dtDed.SetValue("dtDedCC", i, rsetPayElementDed.Fields.Item("U_PEGLCRC").Value);
                    dtDed.SetValue("dtDedCD", i, rsetPayElementDed.Fields.Item("U_PEGLCRD").Value);
                    dtDed.SetValue("dtDedGLT", i, rsetPayElementDed.Fields.Item("U_GLDType").Value);
                    rsetPayElementDed.MoveNext();
                }
                mtDed.LoadFromDataSource();

                ////--------------- End ---------------------

                ////--------------- Load Contribution Matrix Data --------
                rsetPayElementCont = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + vGLTCode + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Cont' ";
                rsetPayElementCont.DoQuery(strQuery);
                dtCont.Rows.Clear();
                for (int i = 0; i < rsetPayElementCont.RecordCount; i++)
                {
                    dtCont.Rows.Add(1);
                    dtCont.SetValue("dtContPC", i, rsetPayElementCont.Fields.Item("U_PECode").Value);
                    dtCont.SetValue("dtContPD", i, rsetPayElementCont.Fields.Item("U_PEDesc").Value);
                    dtCont.SetValue("dtContDC", i, rsetPayElementCont.Fields.Item("U_PEGLDRC").Value);
                    dtCont.SetValue("dtContDD", i, rsetPayElementCont.Fields.Item("U_PEGLDRD").Value);
                    dtCont.SetValue("dtContCC", i, rsetPayElementCont.Fields.Item("U_PEGLCRC").Value);
                    dtCont.SetValue("dtContCD", i, rsetPayElementCont.Fields.Item("U_PEGLCRD").Value);
                    dtCont.SetValue("dtContGLT", i, rsetPayElementCont.Fields.Item("U_GLDType").Value);
                    rsetPayElementCont.MoveNext();
                }
                mtCont.LoadFromDataSource();
                //--------------- End --------------------------
                //--------------- Load Leave Matrix data
                rsetPayElementLeave = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + vGLTCode + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Leave' ";
                rsetPayElementLeave.DoQuery(strQuery);
                dtLeave.Rows.Clear();
                for (int i = 0; i < rsetPayElementLeave.RecordCount; i++)
                {
                    dtLeave.Rows.Add(1);
                    dtLeave.SetValue("dtLVPC", i, rsetPayElementLeave.Fields.Item("U_PECode").Value);
                    dtLeave.SetValue("dtLVPD", i, rsetPayElementLeave.Fields.Item("U_PEDesc").Value);
                    dtLeave.SetValue("dtLVDC", i, rsetPayElementLeave.Fields.Item("U_PEGLDRC").Value);
                    dtLeave.SetValue("dtLVDD", i, rsetPayElementLeave.Fields.Item("U_PEGLDRD").Value);
                    dtLeave.SetValue("dtLVCC", i, rsetPayElementLeave.Fields.Item("U_PEGLCRC").Value);
                    dtLeave.SetValue("dtLVCD", i, rsetPayElementLeave.Fields.Item("U_PEGLCRD").Value);
                    dtLeave.SetValue("dtLVGLT", i, rsetPayElementLeave.Fields.Item("U_GLDType").Value);
                    rsetPayElementLeave.MoveNext();
                }

                mtLeave.LoadFromDataSource();
                //--------------- End --------------------
                //--------------- Load Loan Matrix data
                rsetPayElementLoan = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + vGLTCode + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Loan' ";
                rsetPayElementLoan.DoQuery(strQuery);
                dtLoan.Rows.Clear();
                for (int i = 0; i < rsetPayElementLoan.RecordCount; i++)
                {
                    dtLoan.Rows.Add(1);
                    dtLoan.SetValue("dtLNPC", i, rsetPayElementLoan.Fields.Item("U_PECode").Value);
                    dtLoan.SetValue("dtLNPD", i, rsetPayElementLoan.Fields.Item("U_PEDesc").Value);
                    dtLoan.SetValue("dtLNDC", i, rsetPayElementLoan.Fields.Item("U_PEGLDRC").Value);
                    dtLoan.SetValue("dtLNDD", i, rsetPayElementLoan.Fields.Item("U_PEGLDRD").Value);
                    dtLoan.SetValue("dtLNCC", i, rsetPayElementLoan.Fields.Item("U_PEGLCRC").Value);
                    dtLoan.SetValue("dtLNCD", i, rsetPayElementLoan.Fields.Item("U_PEGLCRD").Value);
                    dtLoan.SetValue("dtLNGLT", i, rsetPayElementLoan.Fields.Item("U_GLDType").Value);
                    rsetPayElementLoan.MoveNext();
                }
                mtLoan.LoadFromDataSource();
                //--------------- End --------------------
                //--------------- Load Advance Matrix -----
                rsetPayElementAdv = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + vGLTCode + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='Advance' ";
                rsetPayElementAdv.DoQuery(strQuery);

                dtAdv.Rows.Clear();
                for (int i = 0; i < rsetPayElementAdv.RecordCount; i++)
                {
                    dtAdv.Rows.Add(1);
                    dtAdv.SetValue("dtADVPC", i, rsetPayElementAdv.Fields.Item("U_PECode").Value);
                    dtAdv.SetValue("dtADVPD", i, rsetPayElementAdv.Fields.Item("U_PEDesc").Value);
                    dtAdv.SetValue("dtADVDC", i, rsetPayElementAdv.Fields.Item("U_PEGLDRC").Value);
                    dtAdv.SetValue("dtADVDD", i, rsetPayElementAdv.Fields.Item("U_PEGLDRD").Value);
                    dtAdv.SetValue("dtADVCC", i, rsetPayElementAdv.Fields.Item("U_PEGLCRC").Value);
                    dtAdv.SetValue("dtADVCD", i, rsetPayElementAdv.Fields.Item("U_PEGLCRD").Value);
                    dtAdv.SetValue("dtADVGLT", i, rsetPayElementAdv.Fields.Item("U_GLDType").Value);
                    rsetPayElementAdv.MoveNext();
                }

                mtAdv.LoadFromDataSource();
                //---------------End-------------------- -
                //--------------- Load OVT Matrix -----
                rsetPayElementOvt = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_PECode"",""U_PEDesc"",""U_PEGLDRC"",""U_PEGLDRD"",""U_PEGLCRC"",""U_PEGLCRD"",""U_GLDType"" " +
                @" from ""@PGDM"" m Inner Join ""@PGDM1"" d ON m.""DocEntry""=d.""DocEntry"" " +
                @" Where m.""U_PMCode""='" + vGLTCode + @"' AND m.""Canceled""='N' AND d.""U_GLDType""='OverTime' ";
                rsetPayElementOvt.DoQuery(strQuery);

                dtOvt.Rows.Clear();
                for (int i = 0; i < rsetPayElementOvt.RecordCount; i++)
                {
                    dtOvt.Rows.Add(1);
                    dtOvt.SetValue("dtOVTPC", i, rsetPayElementOvt.Fields.Item("U_PECode").Value);
                    dtOvt.SetValue("dtOVTPD", i, rsetPayElementOvt.Fields.Item("U_PEDesc").Value);
                    dtOvt.SetValue("dtOVTDC", i, rsetPayElementOvt.Fields.Item("U_PEGLDRC").Value);
                    dtOvt.SetValue("dtOVTDD", i, rsetPayElementOvt.Fields.Item("U_PEGLDRD").Value);
                    dtOvt.SetValue("dtOVTCC", i, rsetPayElementOvt.Fields.Item("U_PEGLCRC").Value);
                    dtOvt.SetValue("dtOVTCD", i, rsetPayElementOvt.Fields.Item("U_PEGLCRD").Value);
                    dtOvt.SetValue("dtOVTGLT", i, rsetPayElementOvt.Fields.Item("U_GLDType").Value);
                    rsetPayElementOvt.MoveNext();
                }

                mtOVT.LoadFromDataSource();
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Addition Load Matric Item Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }

        private void LoadAllmatrixdata()
        {
            try
            {
                rsetPayElementAdd = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                string vPayLoc = frmGLDetermination.Items.Item("t_GLDCode").Specific.value == "" ? "0" : frmGLDetermination.Items.Item("t_GLDCode").Specific.value;
                strQuery = @"SELECT ""U_Payelm"",""U_Desc"" " +
                @" from ""@PPRM"" m Inner Join ""@PPRM1"" d ON m.""Code""=d.""Code"" Left Join ""@OEMD"" p ON d.""U_Payelm""=p.""Code"" " +
                @" Where m.""Code""='" + vPayLoc + @"' AND ""U_Payelm"" is not null AND m.""Canceled""='N' AND (p.""U_ElGroup""='A' or p.""U_ElGroup""='R' ) ";
                rsetPayElementAdd.DoQuery(strQuery);
                dtAdd.Rows.Clear();
                //int aa = oDBDSDetail.Size;
                //for (int a = 0; a < aa; a++)
                //{
                //    oDBDSDetail.RemoveRecord(0);
                //}
                for (int i = 0; i < rsetPayElementAdd.RecordCount; i++)
                {
                    dtAdd.Rows.Add(1);
                    dtAdd.SetValue("dtAddPC", i, rsetPayElementAdd.Fields.Item("U_Payelm").Value);
                    dtAdd.SetValue("dtAddPD", i, rsetPayElementAdd.Fields.Item("U_Desc").Value);
                    dtAdd.SetValue("dtAddGLT", i, "Addition");
                    //oDBDSDetail.InsertRecord(i);
                    //oDBDSDetail.SetValue("U_PECode", i, rsetPayElementAdd.Fields.Item("U_Payelm").Value);
                    //oDBDSDetail.SetValue("U_PEDesc", i, rsetPayElementAdd.Fields.Item("U_Desc").Value);

                    rsetPayElementAdd.MoveNext();
                }
                mtAdd.LoadFromDataSource();
                //--------------- Load Deduction Matrix Data
                rsetPayElementDed = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_Payelm"",""U_Desc"" " +
                @" from ""@PPRM"" m Inner Join ""@PPRM1"" d ON m.""Code""=d.""Code"" Left Join ""@OEMD"" p ON d.""U_Payelm""=p.""Code"" " +
                @" Where m.""Code""='" + vPayLoc + @"' AND ""U_Payelm"" is not null AND m.""Canceled""='N' AND p.""U_ElGroup""='D' ";
                rsetPayElementDed.DoQuery(strQuery);
                dtDed.Rows.Clear();
                for (int i = 0; i < rsetPayElementDed.RecordCount; i++)
                {
                    dtDed.Rows.Add(1);
                    dtDed.SetValue("dtDedPC", i, rsetPayElementDed.Fields.Item("U_Payelm").Value);
                    dtDed.SetValue("dtDedPD", i, rsetPayElementDed.Fields.Item("U_Desc").Value);
                    dtDed.SetValue("dtDedGLT", i, "Deduction");
                    rsetPayElementDed.MoveNext();
                }
                mtDed.LoadFromDataSource();
                //--------------- End ---------------------
                //--------------- Load Contribution Matrix Data --------
                rsetPayElementCont = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                strQuery = @"SELECT ""U_Payelm"",""U_Desc"" " +
                @" from ""@PPRM"" m Inner Join ""@PPRM1"" d ON m.""Code""=d.""Code"" Left Join ""@OEMD"" p ON d.""U_Payelm""=p.""Code"" " +
                @" Where m.""Code""='" + vPayLoc + @"' AND ""U_Payelm"" is not null AND m.""Canceled""='N' AND p.""U_ElGroup""='C' ";
                rsetPayElementCont.DoQuery(strQuery);
                dtCont.Rows.Clear();
                for (int i = 0; i < rsetPayElementCont.RecordCount; i++)
                {
                    dtCont.Rows.Add(1);
                    dtCont.SetValue("dtContPC", i, rsetPayElementCont.Fields.Item("U_Payelm").Value);
                    dtCont.SetValue("dtContPD", i, rsetPayElementCont.Fields.Item("U_Desc").Value);
                    dtCont.SetValue("dtContGLT", i, "Cont");
                    rsetPayElementCont.MoveNext();
                }
                mtCont.LoadFromDataSource();
                //--------------- End --------------------------
                //--------------- Load Leave Matrix data
                dtLeave.Rows.Clear();
                dtLeave.Rows.Add(1);
                dtLeave.SetValue("dtLVPC", 0, "LWOP");
                dtLeave.SetValue("dtLVPD", 0, "Leave Without Pay");
                dtLeave.SetValue("dtLVGLT", 0, "Leave");
                dtLeave.Rows.Add(1);
                dtLeave.SetValue("dtLVPC", 1, "LENCASH");
                dtLeave.SetValue("dtLVPD", 1, "Leave Encashment");
                dtLeave.SetValue("dtLVGLT", 1, "Leave");
                mtLeave.LoadFromDataSource();
                //--------------- End --------------------
                //--------------- Load Loan Matrix data
                rsetPayElementLoan = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                strQuery = "";
                //string vPayLoc = frmGLDetermination.Items.Item("t_GLDCode").Specific.value == "" ? "0" : frmGLDetermination.Items.Item("t_GLDCode").Specific.value;
                strQuery = @"SELECT ""Code"",""Name"" " +
                @" from ""@PLAD"" m  Where m.""Code"" is not null AND m.""Canceled""='N' ";
                rsetPayElementLoan.DoQuery(strQuery);
                dtLoan.Rows.Clear();
                for (int i = 0; i < rsetPayElementLoan.RecordCount; i++)
                {
                    dtLoan.Rows.Add(1);
                    dtLoan.SetValue("dtLNPC", i, rsetPayElementLoan.Fields.Item("Code").Value);
                    dtLoan.SetValue("dtLNPD", i, rsetPayElementLoan.Fields.Item("Name").Value);
                    dtLoan.SetValue("dtLNGLT", i, "Loan");
                    rsetPayElementLoan.MoveNext();
                }
                mtLoan.LoadFromDataSource();
                //--------------- End --------------------
                //--------------- Load Advance Matrix -----

                dtAdv.Rows.Clear();
                dtAdv.Rows.Add(1);
                dtAdv.SetValue("dtADVPC", 0, "ADV");
                dtAdv.SetValue("dtADVPD", 0, "Advance Against Salary");
                dtAdv.SetValue("dtADVGLT", 0, "Advance");
                mtAdv.LoadFromDataSource();
                //--------------- End ---------------------
                //--------------- Load Advance Matrix -----

                dtOvt.Rows.Clear();
                dtOvt.Rows.Add(1);
                dtOvt.SetValue("dtOVTPC", 0, "OT");
                dtOvt.SetValue("dtOVTPD", 0, "OverTime Salary");
                dtOvt.SetValue("dtOVTGLT", 0, "OverTime");
                mtOVT.LoadFromDataSource();
                //--------------- End ---------------------
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Addition Load Matric Item Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }


        //public void FormDataEvent(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, ref bool BubbleEvent)
        //{
        //    try
        //    {
        //        switch (BusinessObjectInfo.EventType)
        //        {

        //            case SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD:
        //            case SAPbouiCOM.BoEventTypes.et_FORM_DATA_UPDATE:
        //                {
        //                    try
        //                    {
        //                        BubbleEvent = false;
        //                        if (BusinessObjectInfo.BeforeAction)
        //                        {
        //                            if (ValidateAll() == false)
        //                            {
        //                                System.Media.SystemSounds.Asterisk.Play();
        //                                BubbleEvent = false;
        //                                return;
        //                            }
        //                        }
        //                    }
        //                    catch (Exception ex)
        //                    {
        //                        GlobalVariables.oApplication.StatusBar.SetText("Form Data Add ,Update Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
        //                        GlobalVariables.oApplication.MessageBox("Error : " + ex.Message + " : ", 1, "OK", "CANCEL", "UPDATE");
        //                        BubbleEvent = false;
        //                    }

        //                    break;
        //                }

        //            case SAPbouiCOM.BoEventTypes.et_FORM_DATA_LOAD:
        //                {
        //                    try
        //                    {
        //                        BubbleEvent = false;
        //                        if (BusinessObjectInfo.BeforeAction == false & BusinessObjectInfo.ActionSuccess == true)
        //                        {
        //                            // RemoveMenuDisable()

        //    //                        SAPbouiCOM.ComboBox oCmbSerial = frmGLDDefination.Items.Item("c_type").Specific;
        //    //                        SAPbouiCOM.ComboBox c_paidcat = frmLoanDefination.Items.Item("c_paidcat").Specific;

        //                            // oGFun.SetComboBoxValueRefresh(frmPayElement.Items.Item("c_payeleme").Specific, "EXEC [@INDSPL_PAYELEMENT_AdditionDedution] '" & oCmbSerial.Selected.Value & "','" & c_paidcat.Selected.Value & "'")

        //                        }
        //                    }
        //                    catch (Exception ex)
        //                    {
        //                        GlobalVariables.oApplication.StatusBar.SetText("Form Data Load Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
        //                    }

        //                    break;
        //                }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        GlobalVariables.oApplication.StatusBar.SetText("Form Data Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
        //    }

        //}

        public void MenuEvent(ref SAPbouiCOM.MenuEvent pVal, ref bool BubbleEvent)
        {
            try
            {
                switch (pVal.MenuUID)
                {
                    case "1281":
                        {
                            t_GLDCode.Item.Click();
                            EventHandler.oApplication.StatusBar.SetText("Use Payroll Master Code List to search Record", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            InitForm();
                            BubbleEvent = false;
                            //frmGLDetermination.ActiveItem = "t_DocNum";
                            break;
                        }
                    case "1282":
                        {
                            InitForm();
                            //PopulateMatrixAll();
                            break;
                        }
                    case "1283":
                        {
                            if (pVal.BeforeAction == true)
                            {
                                if (MessageBox.Show("Sure you Want to Remove?", "GL Determination", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.No)
                                {
                                    BubbleEvent = false;
                                }
                            }
                            break;
                        }

                    case "1291":
                        {
                            if (pVal.BeforeAction == false)
                            {
                                PopulateMatrixAll();
                            }
                            break;
                        }
                    case "1290":
                        {
                            // BubbleEvent = false;
                            if (pVal.BeforeAction == false)
                            {
                                PopulateMatrixAll();
                            }
                            break;
                        }
                    case "1288":
                        {
                            //BubbleEvent = false;
                            if (pVal.BeforeAction == false)
                            {
                                PopulateMatrixAll();
                            }
                            break;
                        }
                    case "1289":
                        {
                            // BubbleEvent = false;
                            if (pVal.BeforeAction == false)
                            {
                                PopulateMatrixAll();
                            }
                            break;
                        }
                    case "1293":
                        {
                            if (pVal.BeforeAction == true)
                            {
                                BubbleEvent = false;
                                //if (matrixid == "mtAdd")
                                //{
                                mtGeneric = frmGLDetermination.Items.Item(matrixid).Specific;
                                if (mtGeneric.RowCount == 1)
                                {
                                    EventHandler.oApplication.StatusBar.SetText("Not Allowed to remove last row", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                }
                                else
                                {
                                    for (int a = 1; a <= mtGeneric.RowCount; a++)
                                    {
                                        if (mtGeneric.IsRowSelected(a) == true)
                                        {
                                            mtGeneric.DeleteRow(a);
                                            if (frmGLDetermination.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE)
                                                frmGLDetermination.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE;
                                            break;
                                        }
                                    }
                                }
                                //}

                            }
                            break;
                        }
                    case "1304":
                        {
                            //BubbleEvent = false;
                            if (pVal.BeforeAction == false)
                            {
                                PopulateMatrixAll();
                            }
                            break;
                        }
                }

            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Menu Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }

        }

        public void RightClickEvent(ref SAPbouiCOM.ContextMenuInfo EventInfo, ref bool BubbleEvent)
        {
            try
            {
                switch (EventInfo.EventType)
                {
                    case SAPbouiCOM.BoEventTypes.et_RIGHT_CLICK:
                        {
                            if (frmGLDetermination.Mode != SAPbouiCOM.BoFormMode.fm_FIND_MODE & EventInfo.BeforeAction == true)
                            {
                                matrixid = EventInfo.ItemUID;
                            }

                            break;
                        }
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Right Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }

        }
    }
}
