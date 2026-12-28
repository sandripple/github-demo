using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using Microsoft.MetadirectoryServices;
using System.Xml;
using System.Net;
using System.Security;
using System.Runtime.InteropServices;

namespace FimSync_Ezma
{
    public class WorkdayMAUtils
    {

        public static JArray LoadSchemaConfigFile(string ConfigFileName)
        {

            if (!File.Exists(ConfigFileName))
            {
                throw new FileNotFoundException("Workday MA config file not found", ConfigFileName); 
            }
            JArray config = JArray.Parse(File.ReadAllText(ConfigFileName));
            return config;
            
        }

        public static bool ConvertBooleanParam(string Value)
        {
            bool returnValue = false;

            if (Value.ToLower() == "1")
            { returnValue = true; }
            return returnValue;

        }

        public static string ConvertToUnsecureString(SecureString securePassword)
        {
            if (securePassword == null)
                throw new ArgumentNullException("securePassword");

            IntPtr unmanagedString = IntPtr.Zero;
            try
            {
                unmanagedString = Marshal.SecureStringToGlobalAllocUnicode(securePassword);
                return Marshal.PtrToStringUni(unmanagedString);
            }
            finally
            {
                Marshal.ZeroFreeGlobalAllocUnicode(unmanagedString);
            }
        }

        public static string GetWorkerPhoto(string WID, string endpoint, string UserName, SecureString Password, string ApiVersion)
        {
            string fileData = null;
            string errCode = null;
            string errDesc = null;

            XmlDocument getWorkerPhotoRequest = GenerateGetWorkerPhotoXML(UserName, ConvertToUnsecureString(Password), ApiVersion, WID);
            XmlDocument getWorkerPhotoResponse = PostXMLTransaction(endpoint, getWorkerPhotoRequest, out errCode, out errDesc);
            if (errCode != null)
            {
                throw new FailedConnectionException(errDesc);
            }

            //set up the XML Namespace
            XmlNamespaceManager ns = WorkdayMAUtils.GetXmlNameSpaceMgr(getWorkerPhotoResponse.NameTable);

            XmlNode fileNode = getWorkerPhotoResponse.SelectSingleNode("//wd:Worker_Photo_Data/wd:File", ns);

            if (fileNode != null)
            {
                fileData = fileNode.InnerText;
            }

            return fileData;

        }

        public static XmlDocument GenerateGetWorkersRequestXML(string UserName, string Password, int PageNum, int PageSize, bool IsDelta, string Mode, string ApiVersion, bool IncludeContingent, DateTime WatermarkTime, DateTime RunStartTime, Int32 PreHireDays, Int32 TerminationDays, Int32 DeletionWindowDays)
        {
            
            #region Constants


            XmlDocument doc = new XmlDocument();

            //set the declaration & root
            XmlDeclaration xmlDec = doc.CreateXmlDeclaration("1.0", "UTF-8", null);

            XmlElement dec = doc.DocumentElement;
            doc.InsertBefore(xmlDec, dec);

            //Root Element
            XmlElement root = doc.CreateElement("env", "Envelope", "http://schemas.xmlsoap.org/soap/envelope/");
            root.SetAttribute("xmlns:xsd", "http://www.w3.org/2001/XMLSchema");
            root.SetAttribute("xmlns:wsse", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            doc.AppendChild(root);

            //set the SOAP Header
            XmlElement header = doc.CreateElement("env", "Header", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(header);

            //set the Workday Common Header
            XmlElement wdCommon = doc.CreateElement("wd", "Workday_Common_Header", "urn:com.workday/bsvc");
            header.AppendChild(wdCommon);

            XmlElement item1 = doc.CreateElement("wd", "Include_Reference_Descriptors_In_Response", "urn:com.workday/bsvc");
            item1.InnerText = "true";
            wdCommon.AppendChild(item1);

            //set security
            XmlElement security = doc.CreateElement("wsse", "Security", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.SetAttribute("mustUnderstand", "http://schemas.xmlsoap.org/soap/envelope/", "1");
            header.AppendChild(security);

            XmlElement token = doc.CreateElement("wsse", "UsernameToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.AppendChild(token);

            XmlElement username = doc.CreateElement("wsse", "Username", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            username.InnerText = UserName;
            token.AppendChild(username);

            XmlElement password = doc.CreateElement("wsse", "Password", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            password.SetAttribute("Type", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText");
            password.InnerText = Password;
            token.AppendChild(password);

            //set the SOAP Body
            XmlElement body = doc.CreateElement("env", "Body", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(body);

            XmlElement getWorkersReq = doc.CreateElement("wd", "Get_Workers_Request", "urn:com.workday/bsvc");
            getWorkersReq.SetAttribute("version", "urn:com.workday/bsvc", ApiVersion);
            body.AppendChild(getWorkersReq);

            #endregion

            #region Request_Criteria

            XmlElement reqCriteria = doc.CreateElement("wd", "Request_Criteria", "urn:com.workday/bsvc");
            getWorkersReq.AppendChild(reqCriteria);

            #region Transaction_Log_Criteria

            XmlElement transLogCriteria;
            XmlElement transDateRange;
            XmlElement updatedFrom;
            XmlElement updatedThru;
            XmlElement effFrom;
            XmlElement effThru;
            XmlElement transTypeRefs;
            XmlElement transTypeRef;
            XmlElement ID;
            XmlElement transTypeRef2;

            if (IsDelta)
            {
                switch (Mode)
                {
                    case "prehires":

                        transLogCriteria = doc.CreateElement("wd", "Transaction_Log_Criteria_Data", "urn:com.workday/bsvc");
                        reqCriteria.AppendChild(transLogCriteria);

                        transDateRange = doc.CreateElement("wd", "Transaction_Date_Range_Data", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transDateRange);

                        // Modified to always include all pre-hires during delta import; this is to ensure a hire that is
                        // future dated and not modified in the delta window is still returned to MIM
                        updatedFrom = doc.CreateElement("wd", "Updated_From", "urn:com.workday/bsvc");
                        //updatedFrom.InnerText = WatermarkTime.ToString("o");
                        updatedFrom.InnerText = RunStartTime.AddYears(-100).ToString("o");
                        transDateRange.AppendChild(updatedFrom);

                        updatedThru = doc.CreateElement("wd", "Updated_Through", "urn:com.workday/bsvc");
                        updatedThru.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(updatedThru);

                        effFrom = doc.CreateElement("wd", "Effective_From", "urn:com.workday/bsvc");
                        effFrom.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(effFrom);

                        effThru = doc.CreateElement("wd", "Effective_Through", "urn:com.workday/bsvc");
                        effThru.InnerText = RunStartTime.AddDays(PreHireDays).ToString("o");
                        transDateRange.AppendChild(effThru);

                        transTypeRefs = doc.CreateElement("wd", "Transaction_Type_References", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transTypeRefs);

                        transTypeRef = doc.CreateElement("wd", "Transaction_Type_Reference", "urn:com.workday/bsvc");
                        transTypeRefs.AppendChild(transTypeRef);

                        ID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                        ID.SetAttribute("type", "urn:com.workday/bsvc", "Business_Process_Type");
                        ID.InnerText = "Hire Employee";
                        transTypeRef.AppendChild(ID);

                        if (IncludeContingent)
                        {
                            transTypeRef2 = doc.CreateElement("wd", "Transaction_Type_Reference", "urn:com.workday/bsvc");
                            transTypeRefs.AppendChild(transTypeRef2);

                            ID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                            ID.SetAttribute("type", "urn:com.workday/bsvc", "Business_Process_Type");
                            ID.InnerText = "Contract Contingent Worker";
                            transTypeRef2.AppendChild(ID);
                        }
                        break;

                    case "active1":

                        transLogCriteria = doc.CreateElement("wd", "Transaction_Log_Criteria_Data", "urn:com.workday/bsvc");
                        reqCriteria.AppendChild(transLogCriteria);

                        transDateRange = doc.CreateElement("wd", "Transaction_Date_Range_Data", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transDateRange);

                        updatedFrom = doc.CreateElement("wd", "Updated_From", "urn:com.workday/bsvc");
                        updatedFrom.InnerText = WatermarkTime.ToString("o");
                        transDateRange.AppendChild(updatedFrom);

                        updatedThru = doc.CreateElement("wd", "Updated_Through", "urn:com.workday/bsvc");
                        updatedThru.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(updatedThru);

                        break;

                    case "active2":

                        transLogCriteria = doc.CreateElement("wd", "Transaction_Log_Criteria_Data", "urn:com.workday/bsvc");
                        reqCriteria.AppendChild(transLogCriteria);

                        transDateRange = doc.CreateElement("wd", "Transaction_Date_Range_Data", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transDateRange);

                        effFrom = doc.CreateElement("wd", "Effective_From", "urn:com.workday/bsvc");
                        effFrom.InnerText = WatermarkTime.ToString("o");
                        transDateRange.AppendChild(effFrom);

                        effThru = doc.CreateElement("wd", "Effective_Through", "urn:com.workday/bsvc");
                        effThru.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(effThru);

                        break;

                    case "terms":

                        transLogCriteria = doc.CreateElement("wd", "Transaction_Log_Criteria_Data", "urn:com.workday/bsvc");
                        reqCriteria.AppendChild(transLogCriteria);

                        transDateRange = doc.CreateElement("wd", "Transaction_Date_Range_Data", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transDateRange);

                        // Modified to always include all terms during delta import; this is to ensure a term that is
                        // future dated and not modified in the delta window is still returned to MIM
                        updatedFrom = doc.CreateElement("wd", "Updated_From", "urn:com.workday/bsvc");
                        //updatedFrom.InnerText = WatermarkTime.ToString("o");
                        updatedFrom.InnerText = RunStartTime.AddYears(-100).ToString("o");
                        transDateRange.AppendChild(updatedFrom);

                        updatedThru = doc.CreateElement("wd", "Updated_Through", "urn:com.workday/bsvc");
                        updatedThru.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(updatedThru);

                        effFrom = doc.CreateElement("wd", "Effective_From", "urn:com.workday/bsvc");
                        effFrom.InnerText = RunStartTime.AddDays(TerminationDays * -1).ToString("o");
                        transDateRange.AppendChild(effFrom);

                        effThru = doc.CreateElement("wd", "Effective_Through", "urn:com.workday/bsvc");
                        effThru.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(effThru);

                        transTypeRefs = doc.CreateElement("wd", "Transaction_Type_References", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transTypeRefs);

                        transTypeRef = doc.CreateElement("wd", "Transaction_Type_Reference", "urn:com.workday/bsvc");
                        transTypeRefs.AppendChild(transTypeRef);

                        ID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                        ID.SetAttribute("type", "urn:com.workday/bsvc", "Business_Process_Type");
                        ID.InnerText = "Terminate Employee";
                        transTypeRef.AppendChild(ID);

                        if (IncludeContingent)
                        {
                            transTypeRef2 = doc.CreateElement("wd", "Transaction_Type_Reference", "urn:com.workday/bsvc");
                            transTypeRefs.AppendChild(transTypeRef2);

                            ID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                            ID.SetAttribute("type", "urn:com.workday/bsvc", "Business_Process_Type");
                            ID.InnerText = "End Contingent Worker Contract";
                            transTypeRef2.AppendChild(ID);
                        }

                        break;

                    case "deletes":

                        transLogCriteria = doc.CreateElement("wd", "Transaction_Log_Criteria_Data", "urn:com.workday/bsvc");
                        reqCriteria.AppendChild(transLogCriteria);

                        transDateRange = doc.CreateElement("wd", "Transaction_Date_Range_Data", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transDateRange);

                        // Modified to always include all deletes during delta import; this is to ensure a term that is
                        // future dated and not modified in the delta window is still returned to MIM
                        updatedFrom = doc.CreateElement("wd", "Updated_From", "urn:com.workday/bsvc");
                        //updatedFrom.InnerText = WatermarkTime.ToString("o");
                        updatedFrom.InnerText = RunStartTime.AddYears(-100).ToString("o");
                        transDateRange.AppendChild(updatedFrom);

                        updatedThru = doc.CreateElement("wd", "Updated_Through", "urn:com.workday/bsvc");
                        updatedThru.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(updatedThru);

                        effFrom = doc.CreateElement("wd", "Effective_From", "urn:com.workday/bsvc");
                        effFrom.InnerText = RunStartTime.AddDays((TerminationDays + DeletionWindowDays) * -1).ToString("o");
                        transDateRange.AppendChild(effFrom);

                        effThru = doc.CreateElement("wd", "Effective_Through", "urn:com.workday/bsvc");
                        effThru.InnerText = RunStartTime.AddDays(TerminationDays * -1).ToString("o");
                        transDateRange.AppendChild(effThru);

                        transTypeRefs = doc.CreateElement("wd", "Transaction_Type_References", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transTypeRefs);

                        transTypeRef = doc.CreateElement("wd", "Transaction_Type_Reference", "urn:com.workday/bsvc");
                        transTypeRefs.AppendChild(transTypeRef);

                        ID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                        ID.SetAttribute("type", "urn:com.workday/bsvc", "Business_Process_Type");
                        ID.InnerText = "Terminate Employee";
                        transTypeRef.AppendChild(ID);

                        if (IncludeContingent)
                        {
                            transTypeRef2 = doc.CreateElement("wd", "Transaction_Type_Reference", "urn:com.workday/bsvc");
                            transTypeRefs.AppendChild(transTypeRef2);

                            ID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                            ID.SetAttribute("type", "urn:com.workday/bsvc", "Business_Process_Type");
                            ID.InnerText = "End Contingent Worker Contract";
                            transTypeRef2.AppendChild(ID);
                        }

                        break;
                }
            }
            else
            {
                switch (Mode)
                {
                    case "prehires":

                        transLogCriteria = doc.CreateElement("wd", "Transaction_Log_Criteria_Data", "urn:com.workday/bsvc");
                        reqCriteria.AppendChild(transLogCriteria);

                        transDateRange = doc.CreateElement("wd", "Transaction_Date_Range_Data", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transDateRange);

                        updatedFrom = doc.CreateElement("wd", "Updated_From", "urn:com.workday/bsvc");
                        updatedFrom.InnerText = RunStartTime.AddYears(-100).ToString("o");
                        transDateRange.AppendChild(updatedFrom);

                        updatedThru = doc.CreateElement("wd", "Updated_Through", "urn:com.workday/bsvc");
                        updatedThru.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(updatedThru);

                        effFrom = doc.CreateElement("wd", "Effective_From", "urn:com.workday/bsvc");
                        effFrom.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(effFrom);

                        effThru = doc.CreateElement("wd", "Effective_Through", "urn:com.workday/bsvc");
                        effThru.InnerText = RunStartTime.AddDays(PreHireDays).ToString("o");
                        transDateRange.AppendChild(effThru);

                        transTypeRefs = doc.CreateElement("wd", "Transaction_Type_References", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transTypeRefs);

                        transTypeRef = doc.CreateElement("wd", "Transaction_Type_Reference", "urn:com.workday/bsvc");
                        transTypeRefs.AppendChild(transTypeRef);

                        ID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                        ID.SetAttribute("type", "urn:com.workday/bsvc", "Business_Process_Type");
                        ID.InnerText = "Hire Employee";
                        transTypeRef.AppendChild(ID);

                        if (IncludeContingent)
                        {
                            transTypeRef2 = doc.CreateElement("wd", "Transaction_Type_Reference", "urn:com.workday/bsvc");
                            transTypeRefs.AppendChild(transTypeRef2);

                            ID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                            ID.SetAttribute("type", "urn:com.workday/bsvc", "Business_Process_Type");
                            ID.InnerText = "Contract Contingent Worker";
                            transTypeRef2.AppendChild(ID);
                        }

                        break;

                    case "active1":
                    case "active2":

                        // no transaction log criteria needed for full import of actives
                        break;

                    case "terms":

                        transLogCriteria = doc.CreateElement("wd", "Transaction_Log_Criteria_Data", "urn:com.workday/bsvc");
                        reqCriteria.AppendChild(transLogCriteria);

                        transDateRange = doc.CreateElement("wd", "Transaction_Date_Range_Data", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transDateRange);

                        updatedFrom = doc.CreateElement("wd", "Updated_From", "urn:com.workday/bsvc");
                        updatedFrom.InnerText = RunStartTime.AddYears(-100).ToString("o");
                        transDateRange.AppendChild(updatedFrom);

                        updatedThru = doc.CreateElement("wd", "Updated_Through", "urn:com.workday/bsvc");
                        updatedThru.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(updatedThru);

                        effFrom = doc.CreateElement("wd", "Effective_From", "urn:com.workday/bsvc");
                        effFrom.InnerText = RunStartTime.AddDays(TerminationDays * -1).ToString("o");
                        transDateRange.AppendChild(effFrom);

                        effThru = doc.CreateElement("wd", "Effective_Through", "urn:com.workday/bsvc");
                        effThru.InnerText = RunStartTime.ToString("o");
                        transDateRange.AppendChild(effThru);

                        transTypeRefs = doc.CreateElement("wd", "Transaction_Type_References", "urn:com.workday/bsvc");
                        transLogCriteria.AppendChild(transTypeRefs);

                        transTypeRef = doc.CreateElement("wd", "Transaction_Type_Reference", "urn:com.workday/bsvc");
                        transTypeRefs.AppendChild(transTypeRef);

                        ID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                        ID.SetAttribute("type", "urn:com.workday/bsvc", "Business_Process_Type");
                        ID.InnerText = "Terminate Employee";
                        transTypeRef.AppendChild(ID);

                        if (IncludeContingent)
                        {
                            transTypeRef2 = doc.CreateElement("wd", "Transaction_Type_Reference", "urn:com.workday/bsvc");
                            transTypeRefs.AppendChild(transTypeRef2);

                            ID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                            ID.SetAttribute("type", "urn:com.workday/bsvc", "Business_Process_Type");
                            ID.InnerText = "End Contingent Worker Contract";
                            transTypeRef2.AppendChild(ID);
                        }

                        break;
                }

            }

            #endregion

            //add request criteria
            if (Mode == "active1" || Mode == "active2")
            {
                XmlElement excInactive = doc.CreateElement("wd", "Exclude_Inactive_Workers", "urn:com.workday/bsvc");
                excInactive.InnerText = "true";
                reqCriteria.AppendChild(excInactive);

                XmlElement excEmp = doc.CreateElement("wd", "Exclude_Employees", "urn:com.workday/bsvc");
                excEmp.InnerText = "false";
                reqCriteria.AppendChild(excEmp);

                XmlElement excContingent = doc.CreateElement("wd", "Exclude_Contingent_Workers", "urn:com.workday/bsvc");
                if (IncludeContingent)
                { excContingent.InnerText = "false"; }
                else
                { excContingent.InnerText = "true"; }
                reqCriteria.AppendChild(excContingent);
            }

            #endregion Request_Criteria

            #region Response_Filter

            XmlElement asOfEntry;
            XmlElement asOfEff;

            XmlElement respFilter = doc.CreateElement("wd", "Response_Filter", "urn:com.workday/bsvc");
            getWorkersReq.AppendChild(respFilter);

            asOfEff = doc.CreateElement("wd", "As_Of_Effective_Date", "urn:com.workday/bsvc");
            asOfEff.InnerText = RunStartTime.ToString("o");
            respFilter.AppendChild(asOfEff);

            asOfEntry = doc.CreateElement("wd", "As_Of_Entry_DateTime", "urn:com.workday/bsvc");
            asOfEntry.InnerText = RunStartTime.ToString("o");
            respFilter.AppendChild(asOfEntry);

            XmlElement page = doc.CreateElement("wd", "Page", "urn:com.workday/bsvc");
            page.InnerText = PageNum.ToString();
            respFilter.AppendChild(page);

            XmlElement count = doc.CreateElement("wd", "Count", "urn:com.workday/bsvc");
            count.InnerText = PageSize.ToString();
            respFilter.AppendChild(count);

            #endregion

            #region Response_Group

            XmlElement respGroup = doc.CreateElement("wd", "Response_Group", "urn:com.workday/bsvc");
            getWorkersReq.AppendChild(respGroup);

            //Includes

            XmlElement inc = doc.CreateElement("wd", "Include_Reference", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Personal_Information", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Organizations", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_User_Account", "urn:com.workday/bsvc");
            inc.InnerText = "false";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Employment_Information", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Management_Chain_Data", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            // Excludes

            XmlElement exc = doc.CreateElement("wd", "Exclude_Organization_Support_Role_Data", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Location_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Cost_Center_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Company_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Matrix_Organizations", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Pay_Groups", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Regions", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Region_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Funds", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Fund_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Grants", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Grant_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Business_Units", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Business_Unit_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Programs", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Program_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Gifts", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Gift_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            #endregion

            return doc;

        }

        public static XmlDocument GenerateGetPreHireRequestXML(string UserName, string Password, string ApiVersion, string WID, string HireDate, DateTime RunStartTime)
        {

            XmlDocument doc = new XmlDocument();

            //set the declaration & root
            XmlDeclaration xmlDec = doc.CreateXmlDeclaration("1.0", "UTF-8", null);

            XmlElement dec = doc.DocumentElement;
            doc.InsertBefore(xmlDec, dec);

            //Root Element
            XmlElement root = doc.CreateElement("env", "Envelope", "http://schemas.xmlsoap.org/soap/envelope/");
            root.SetAttribute("xmlns:xsd", "http://www.w3.org/2001/XMLSchema");
            root.SetAttribute("xmlns:wsse", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            doc.AppendChild(root);

            //set the SOAP Header
            XmlElement header = doc.CreateElement("env", "Header", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(header);

            //set the Workday Common Header
            XmlElement wdCommon = doc.CreateElement("wd", "Workday_Common_Header", "urn:com.workday/bsvc");
            header.AppendChild(wdCommon);

            XmlElement item1 = doc.CreateElement("wd", "Include_Reference_Descriptors_In_Response", "urn:com.workday/bsvc");
            item1.InnerText = "true";
            wdCommon.AppendChild(item1);

            //set security
            XmlElement security = doc.CreateElement("wsse", "Security", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.SetAttribute("mustUnderstand", "http://schemas.xmlsoap.org/soap/envelope/", "1");
            header.AppendChild(security);

            XmlElement token = doc.CreateElement("wsse", "UsernameToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.AppendChild(token);

            XmlElement username = doc.CreateElement("wsse", "Username", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            username.InnerText = UserName;
            token.AppendChild(username);

            XmlElement password = doc.CreateElement("wsse", "Password", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            password.SetAttribute("Type", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText");
            password.InnerText = Password;
            token.AppendChild(password);

            //set the SOAP Body
            XmlElement body = doc.CreateElement("env", "Body", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(body);

            XmlElement getWorkersReq = doc.CreateElement("wd", "Get_Workers_Request", "urn:com.workday/bsvc");
            getWorkersReq.SetAttribute("version", "urn:com.workday/bsvc", ApiVersion);
            body.AppendChild(getWorkersReq);

            XmlElement reqRefs = doc.CreateElement("wd", "Request_References", "urn:com.workday/bsvc");
            getWorkersReq.AppendChild(reqRefs);

            //add worker request
            XmlElement workerRef = doc.CreateElement("wd", "Worker_Reference", "urn:com.workday/bsvc");
            reqRefs.AppendChild(workerRef);

            XmlElement workerID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
            workerID.SetAttribute("type", "urn:com.workday/bsvc", "WID");
            workerID.InnerText = WID;
            workerRef.AppendChild(workerID);

            //add response filter
            XmlElement respFilter = doc.CreateElement("wd", "Response_Filter", "urn:com.workday/bsvc");
            getWorkersReq.AppendChild(respFilter);

            XmlElement asOfEntry = doc.CreateElement("wd", "As_Of_Entry_DateTime", "urn:com.workday/bsvc");
            asOfEntry.InnerText = RunStartTime.ToString("o");
            respFilter.AppendChild(asOfEntry);

            XmlElement asOfEffective = doc.CreateElement("wd", "As_Of_Effective_Date", "urn:com.workday/bsvc");
            asOfEffective.InnerText = HireDate;
            respFilter.AppendChild(asOfEffective);

            #region Response_Group

            XmlElement respGroup = doc.CreateElement("wd", "Response_Group", "urn:com.workday/bsvc");
            getWorkersReq.AppendChild(respGroup);

            //Includes

            XmlElement inc = doc.CreateElement("wd", "Include_Reference", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Personal_Information", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Organizations", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_User_Account", "urn:com.workday/bsvc");
            inc.InnerText = "false";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Employment_Information", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Management_Chain_Data", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            // Excludes

            XmlElement exc = doc.CreateElement("wd", "Exclude_Organization_Support_Role_Data", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Location_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Cost_Center_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Company_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Matrix_Organizations", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Pay_Groups", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Regions", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Region_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Funds", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Fund_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Grants", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Grant_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Business_Units", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Business_Unit_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Programs", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Program_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Gifts", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            exc = doc.CreateElement("wd", "Exclude_Gift_Hierarchies", "urn:com.workday/bsvc");
            exc.InnerText = "true";
            respGroup.AppendChild(exc);

            #endregion

            return doc;

        }

        public static XmlDocument GenerateGetSingleWorkerContactInfoXML(string UserName, string Password, string ApiVersion, string WID)
        {

            XmlDocument doc = new XmlDocument();

            //set the declaration & root
            XmlDeclaration xmlDec = doc.CreateXmlDeclaration("1.0", "UTF-8", null);

            XmlElement dec = doc.DocumentElement;
            doc.InsertBefore(xmlDec, dec);

            //Root Element
            XmlElement root = doc.CreateElement("env", "Envelope", "http://schemas.xmlsoap.org/soap/envelope/");
            root.SetAttribute("xmlns:xsd", "http://www.w3.org/2001/XMLSchema");
            root.SetAttribute("xmlns:wsse", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            doc.AppendChild(root);

            //set the SOAP Header
            XmlElement header = doc.CreateElement("env", "Header", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(header);

            //set the Workday Common Header
            XmlElement wdCommon = doc.CreateElement("wd", "Workday_Common_Header", "urn:com.workday/bsvc");
            header.AppendChild(wdCommon);

            XmlElement item1 = doc.CreateElement("wd", "Include_Reference_Descriptors_In_Response", "urn:com.workday/bsvc");
            item1.InnerText = "true";
            wdCommon.AppendChild(item1);

            //set security
            XmlElement security = doc.CreateElement("wsse", "Security", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.SetAttribute("mustUnderstand", "http://schemas.xmlsoap.org/soap/envelope/", "1");
            header.AppendChild(security);

            XmlElement token = doc.CreateElement("wsse", "UsernameToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.AppendChild(token);

            XmlElement username = doc.CreateElement("wsse", "Username", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            username.InnerText = UserName;
            token.AppendChild(username);

            XmlElement password = doc.CreateElement("wsse", "Password", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            password.SetAttribute("Type", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText");
            password.InnerText = Password;
            token.AppendChild(password);

            //set the SOAP Body
            XmlElement body = doc.CreateElement("env", "Body", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(body);

            XmlElement getWorkersReq = doc.CreateElement("wd", "Get_Workers_Request", "urn:com.workday/bsvc");
            getWorkersReq.SetAttribute("version", "urn:com.workday/bsvc", ApiVersion);
            body.AppendChild(getWorkersReq);

            XmlElement reqRefs = doc.CreateElement("wd", "Request_References", "urn:com.workday/bsvc");
            getWorkersReq.AppendChild(reqRefs);

            //add worker request
            XmlElement workerRef = doc.CreateElement("wd", "Worker_Reference", "urn:com.workday/bsvc");
            reqRefs.AppendChild(workerRef);

            XmlElement workerID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
            workerID.SetAttribute("type", "urn:com.workday/bsvc", "WID");
            workerID.InnerText = WID;
            workerRef.AppendChild(workerID);

            //add response filter
            XmlElement respFilter = doc.CreateElement("wd", "Response_Filter", "urn:com.workday/bsvc");
            getWorkersReq.AppendChild(respFilter);

            XmlElement asOfEffective = doc.CreateElement("wd", "As_Of_Effective_Date", "urn:com.workday/bsvc");
            asOfEffective.InnerText = DateTime.UtcNow.ToString("o");
            respFilter.AppendChild(asOfEffective);

            #region Response_Group

            XmlElement respGroup = doc.CreateElement("wd", "Response_Group", "urn:com.workday/bsvc");
            getWorkersReq.AppendChild(respGroup);

            //Includes

            XmlElement inc = doc.CreateElement("wd", "Include_Reference", "urn:com.workday/bsvc");
            inc.InnerText = "false";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Personal_Information", "urn:com.workday/bsvc");
            inc.InnerText = "true";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Organizations", "urn:com.workday/bsvc");
            inc.InnerText = "false";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_User_Account", "urn:com.workday/bsvc");
            inc.InnerText = "false";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Employment_Information", "urn:com.workday/bsvc");
            inc.InnerText = "false";
            respGroup.AppendChild(inc);

            inc = doc.CreateElement("wd", "Include_Management_Chain_Data", "urn:com.workday/bsvc");
            inc.InnerText = "false";
            respGroup.AppendChild(inc);

            #endregion

            return doc;

        }

        public static XmlDocument GenerateGetWorkerPhotoXML(string UserName, string Password, string ApiVersion, string WID)
        {

            XmlDocument doc = new XmlDocument();

            //set the declaration & root
            XmlDeclaration xmlDec = doc.CreateXmlDeclaration("1.0", "UTF-8", null);

            XmlElement dec = doc.DocumentElement;
            doc.InsertBefore(xmlDec, dec);

            //Root Element
            XmlElement root = doc.CreateElement("env", "Envelope", "http://schemas.xmlsoap.org/soap/envelope/");
            root.SetAttribute("xmlns:xsd", "http://www.w3.org/2001/XMLSchema");
            root.SetAttribute("xmlns:wsse", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            doc.AppendChild(root);

            //set the SOAP Header
            XmlElement header = doc.CreateElement("env", "Header", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(header);

            //set the Workday Common Header
            XmlElement wdCommon = doc.CreateElement("wd", "Workday_Common_Header", "urn:com.workday/bsvc");
            header.AppendChild(wdCommon);

            XmlElement item1 = doc.CreateElement("wd", "Include_Reference_Descriptors_In_Response", "urn:com.workday/bsvc");
            item1.InnerText = "true";
            wdCommon.AppendChild(item1);

            //set security
            XmlElement security = doc.CreateElement("wsse", "Security", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.SetAttribute("mustUnderstand", "http://schemas.xmlsoap.org/soap/envelope/", "1");
            header.AppendChild(security);

            XmlElement token = doc.CreateElement("wsse", "UsernameToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.AppendChild(token);

            XmlElement username = doc.CreateElement("wsse", "Username", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            username.InnerText = UserName;
            token.AppendChild(username);

            XmlElement password = doc.CreateElement("wsse", "Password", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            password.SetAttribute("Type", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText");
            password.InnerText = Password;
            token.AppendChild(password);

            //set the SOAP Body
            XmlElement body = doc.CreateElement("env", "Body", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(body);

            XmlElement updateAcctReq = doc.CreateElement("wd", "Get_Worker_Photos_Request", "urn:com.workday/bsvc");
            updateAcctReq.SetAttribute("version", "urn:com.workday/bsvc", ApiVersion);
            body.AppendChild(updateAcctReq);

            //set request references
            XmlElement requestRef = doc.CreateElement("wd", "Request_References", "urn:com.workday/bsvc");
            updateAcctReq.AppendChild(requestRef);

            //set the worker reference
            XmlElement workerRef = doc.CreateElement("wd", "Worker_Reference", "urn:com.workday/bsvc");
            requestRef.AppendChild(workerRef);

            XmlElement typeRef = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
            typeRef.SetAttribute("type", "urn:com.workday/bsvc", "WID");
            typeRef.InnerText = WID;
            workerRef.AppendChild(typeRef);

            return doc;
        }

        public static XmlDocument GeneratePutWorkerPhotoXML(string UserName, string Password, string ApiVersion, string WID, byte[] Photo)
        {

            XmlDocument doc = new XmlDocument();

            //set the declaration & root
            XmlDeclaration xmlDec = doc.CreateXmlDeclaration("1.0", "UTF-8", null);

            XmlElement dec = doc.DocumentElement;
            doc.InsertBefore(xmlDec, dec);

            //Root Element
            XmlElement root = doc.CreateElement("env", "Envelope", "http://schemas.xmlsoap.org/soap/envelope/");
            root.SetAttribute("xmlns:xsd", "http://www.w3.org/2001/XMLSchema");
            root.SetAttribute("xmlns:wsse", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            doc.AppendChild(root);

            //set the SOAP Header
            XmlElement header = doc.CreateElement("env", "Header", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(header);

            //set the Workday Common Header
            XmlElement wdCommon = doc.CreateElement("wd", "Workday_Common_Header", "urn:com.workday/bsvc");
            header.AppendChild(wdCommon);

            XmlElement item1 = doc.CreateElement("wd", "Include_Reference_Descriptors_In_Response", "urn:com.workday/bsvc");
            item1.InnerText = "true";
            wdCommon.AppendChild(item1);

            //set security
            XmlElement security = doc.CreateElement("wsse", "Security", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.SetAttribute("mustUnderstand", "http://schemas.xmlsoap.org/soap/envelope/", "1");
            header.AppendChild(security);

            XmlElement token = doc.CreateElement("wsse", "UsernameToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.AppendChild(token);

            XmlElement username = doc.CreateElement("wsse", "Username", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            username.InnerText = UserName;
            token.AppendChild(username);

            XmlElement password = doc.CreateElement("wsse", "Password", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            password.SetAttribute("Type", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText");
            password.InnerText = Password;
            token.AppendChild(password);

            //set the SOAP Body
            XmlElement body = doc.CreateElement("env", "Body", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(body);

            XmlElement putPhotoReq = doc.CreateElement("wd", "Put_Worker_Photo_Request", "urn:com.workday/bsvc");
            putPhotoReq.SetAttribute("version", "urn:com.workday/bsvc", ApiVersion);
            body.AppendChild(putPhotoReq);

            //set the worker reference
            XmlElement workerRef = doc.CreateElement("wd", "Worker_Reference", "urn:com.workday/bsvc");
            putPhotoReq.AppendChild(workerRef);

            XmlElement typeRef = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
            typeRef.SetAttribute("type", "urn:com.workday/bsvc", "WID");
            typeRef.InnerText = WID;
            workerRef.AppendChild(typeRef);

            //set the photo data
            XmlElement photoData = doc.CreateElement("wd", "Worker_Photo_Data", "urn:com.workday/bsvc");
            putPhotoReq.AppendChild(photoData);

            //add the image
            XmlElement file = doc.CreateElement("wd", "File", "urn:com.workday/bsvc");
            file.InnerText = Convert.ToBase64String(Photo);
            photoData.AppendChild(file);

            return doc;
        }

        public static XmlDocument GenerateUpdateWorkerAccountXML(string UserName, string Password, string ApiVersion, string WID, string EmployeeType, string NewUserID)
        {

            XmlDocument doc = new XmlDocument();

            //set the declaration & root
            XmlDeclaration xmlDec = doc.CreateXmlDeclaration("1.0", "UTF-8", null);

            XmlElement dec = doc.DocumentElement;
            doc.InsertBefore(xmlDec, dec);

            //Root Element
            XmlElement root = doc.CreateElement("env", "Envelope", "http://schemas.xmlsoap.org/soap/envelope/");
            root.SetAttribute("xmlns:xsd", "http://www.w3.org/2001/XMLSchema");
            root.SetAttribute("xmlns:wsse", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            doc.AppendChild(root);

            //set the SOAP Header
            XmlElement header = doc.CreateElement("env", "Header", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(header);

            //set the Workday Common Header
            XmlElement wdCommon = doc.CreateElement("wd", "Workday_Common_Header", "urn:com.workday/bsvc");
            header.AppendChild(wdCommon);

            XmlElement item1 = doc.CreateElement("wd", "Include_Reference_Descriptors_In_Response", "urn:com.workday/bsvc");
            item1.InnerText = "true";
            wdCommon.AppendChild(item1);

            //set security
            XmlElement security = doc.CreateElement("wsse", "Security", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.SetAttribute("mustUnderstand", "http://schemas.xmlsoap.org/soap/envelope/", "1");
            header.AppendChild(security);

            XmlElement token = doc.CreateElement("wsse", "UsernameToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.AppendChild(token);

            XmlElement username = doc.CreateElement("wsse", "Username", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            username.InnerText = UserName;
            token.AppendChild(username);

            XmlElement password = doc.CreateElement("wsse", "Password", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            password.SetAttribute("Type", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText");
            password.InnerText = Password;
            token.AppendChild(password);

            //set the SOAP Body
            XmlElement body = doc.CreateElement("env", "Body", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(body);

            XmlElement updateAcctReq = doc.CreateElement("wd", "Workday_Account_for_Worker_Update", "urn:com.workday/bsvc");
            updateAcctReq.SetAttribute("version", "urn:com.workday/bsvc", ApiVersion);
            body.AppendChild(updateAcctReq);

            //set the worker reference
            XmlElement workerRef = doc.CreateElement("wd", "Worker_Reference", "urn:com.workday/bsvc");
            updateAcctReq.AppendChild(workerRef);

            string refType = "Employee_Reference";
            if (EmployeeType == "Contractor")
            {
                refType = "Contingent_Worker_Reference";
            }

            XmlElement typeRef = doc.CreateElement("wd", refType, "urn:com.workday/bsvc");
            workerRef.AppendChild(typeRef);

            XmlElement intIDRef = doc.CreateElement("wd", "Integration_ID_Reference", "urn:com.workday/bsvc");
            typeRef.AppendChild(intIDRef);

            XmlElement intID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
            intID.SetAttribute("System_ID", "urn:com.workday/bsvc", "WD-WID");
            intID.InnerText = WID;
            intIDRef.AppendChild(intID);

            //set the new account
            XmlElement workdayAcct = doc.CreateElement("wd", "Workday_Account_for_Worker_Data", "urn:com.workday/bsvc");
            updateAcctReq.AppendChild(workdayAcct);

            XmlElement userName = doc.CreateElement("wd", "User_Name", "urn:com.workday/bsvc");
            userName.InnerText = NewUserID;
            workdayAcct.AppendChild(userName);

            return doc;

        }

        //public static XmlDocument GenerateUpdateContactInfoXML_Email(string UserName, string Password, string ApiVersion, string WID, IList<ValueChange> NewValues, string WorkerType, string HireDate)
        public static XmlDocument GenerateUpdateContactInfoXML_Email(string UserName, string Password, string ApiVersion, string WID, IList<XmlNode> NewValues, string HireDate)
        {

            XmlDocument doc = new XmlDocument();

            //set the declaration & root
            XmlDeclaration xmlDec = doc.CreateXmlDeclaration("1.0", "UTF-8", null);

            XmlElement dec = doc.DocumentElement;
            doc.InsertBefore(xmlDec, dec);

            //Root Element
            XmlElement root = doc.CreateElement("env", "Envelope", "http://schemas.xmlsoap.org/soap/envelope/");
            root.SetAttribute("xmlns:xsd", "http://www.w3.org/2001/XMLSchema");
            root.SetAttribute("xmlns:wsse", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            doc.AppendChild(root);

            //set the SOAP Header
            XmlElement header = doc.CreateElement("env", "Header", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(header);

            //set the Workday Common Header
            XmlElement wdCommon = doc.CreateElement("wd", "Workday_Common_Header", "urn:com.workday/bsvc");
            header.AppendChild(wdCommon);

            XmlElement item1 = doc.CreateElement("wd", "Include_Reference_Descriptors_In_Response", "urn:com.workday/bsvc");
            item1.InnerText = "true";
            wdCommon.AppendChild(item1);

            //set security
            XmlElement security = doc.CreateElement("wsse", "Security", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.SetAttribute("mustUnderstand", "http://schemas.xmlsoap.org/soap/envelope/", "1");
            header.AppendChild(security);

            XmlElement token = doc.CreateElement("wsse", "UsernameToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.AppendChild(token);

            XmlElement username = doc.CreateElement("wsse", "Username", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            username.InnerText = UserName;
            token.AppendChild(username);

            XmlElement password = doc.CreateElement("wsse", "Password", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            password.SetAttribute("Type", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText");
            password.InnerText = Password;
            token.AppendChild(password);

            //set the SOAP Body
            XmlElement body = doc.CreateElement("env", "Body", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(body);

            XmlElement maintainContactInfoReq = doc.CreateElement("wd", "Maintain_Contact_Information_for_Person_Event_Request", "urn:com.workday/bsvc");
            maintainContactInfoReq.SetAttribute("Add_Only", "urn:com.workday/bsvc", "0");
            maintainContactInfoReq.SetAttribute("version", "urn:com.workday/bsvc", ApiVersion);
            body.AppendChild(maintainContactInfoReq);

            XmlElement maintainContactInfo = doc.CreateElement("wd", "Maintain_Contact_Information_Data", "urn:com.workday/bsvc");
            maintainContactInfoReq.AppendChild(maintainContactInfo);

            //set the worker reference
            XmlElement workerRef = doc.CreateElement("wd", "Worker_Reference", "urn:com.workday/bsvc");
            maintainContactInfo.AppendChild(workerRef);

            XmlElement idRef = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
            idRef.SetAttribute("type", "urn:com.workday/bsvc", "WID");
            idRef.InnerText = WID;
            workerRef.AppendChild(idRef);

            //set the effectiveDate
            string effectiveDate;
            if (Convert.ToDateTime(HireDate) > DateTime.UtcNow)
            {
                //this is a future hire, make it effective 1hr after their start date
                effectiveDate = Convert.ToDateTime(HireDate).AddHours(1).ToString("o");
            }
            else
            {
                //make it effective now
                effectiveDate = DateTime.UtcNow.AddSeconds(-60).ToString("o");
            }
            XmlElement effDate = doc.CreateElement("wd", "Effective_Date", "urn:com.workday/bsvc");
            effDate.InnerText = effectiveDate;
            maintainContactInfo.AppendChild(effDate);

            //start worker contact information data
            XmlElement contactData = doc.CreateElement("wd", "Worker_Contact_Information_Data", "urn:com.workday/bsvc");
            maintainContactInfo.AppendChild(contactData);

            if (NewValues != null)
            {
                foreach (XmlNode Node in NewValues)
                {
                    contactData.AppendChild(contactData.OwnerDocument.ImportNode(Node, true));

                }
            }

            return doc;

        }

        //public static XmlDocument GenerateUpdateContactInfoXML_Phone(string UserName, string Password, string ApiVersion, string WID, IList<ValueChange> NewValues, string WorkerType, string HireDate)
        public static XmlDocument GenerateUpdateContactInfoXML_Phone(string UserName, string Password, string ApiVersion, string WID, IList<ValueChange> NewValues, string HireDate)
        {

            XmlDocument doc = new XmlDocument();

            //set the declaration & root
            XmlDeclaration xmlDec = doc.CreateXmlDeclaration("1.0", "UTF-8", null);

            XmlElement dec = doc.DocumentElement;
            doc.InsertBefore(xmlDec, dec);

            //Root Element
            XmlElement root = doc.CreateElement("env", "Envelope", "http://schemas.xmlsoap.org/soap/envelope/");
            root.SetAttribute("xmlns:xsd", "http://www.w3.org/2001/XMLSchema");
            root.SetAttribute("xmlns:wsse", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            doc.AppendChild(root);

            //set the SOAP Header
            XmlElement header = doc.CreateElement("env", "Header", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(header);

            //set the Workday Common Header
            XmlElement wdCommon = doc.CreateElement("wd", "Workday_Common_Header", "urn:com.workday/bsvc");
            header.AppendChild(wdCommon);

            XmlElement item1 = doc.CreateElement("wd", "Include_Reference_Descriptors_In_Response", "urn:com.workday/bsvc");
            item1.InnerText = "true";
            wdCommon.AppendChild(item1);

            //set security
            XmlElement security = doc.CreateElement("wsse", "Security", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.SetAttribute("mustUnderstand", "http://schemas.xmlsoap.org/soap/envelope/", "1");
            header.AppendChild(security);

            XmlElement token = doc.CreateElement("wsse", "UsernameToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            security.AppendChild(token);

            XmlElement username = doc.CreateElement("wsse", "Username", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            username.InnerText = UserName;
            token.AppendChild(username);

            XmlElement password = doc.CreateElement("wsse", "Password", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
            password.SetAttribute("Type", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText");
            password.InnerText = Password;
            token.AppendChild(password);

            //set the SOAP Body
            XmlElement body = doc.CreateElement("env", "Body", "http://schemas.xmlsoap.org/soap/envelope/");
            root.AppendChild(body);

            XmlElement maintainContactInfoReq = doc.CreateElement("wd", "Maintain_Contact_Information_for_Person_Event_Request", "urn:com.workday/bsvc");
            maintainContactInfoReq.SetAttribute("Add_Only", "urn:com.workday/bsvc", "0");
            maintainContactInfoReq.SetAttribute("version", "urn:com.workday/bsvc", ApiVersion);
            body.AppendChild(maintainContactInfoReq);

            XmlElement maintainContactInfo = doc.CreateElement("wd", "Maintain_Contact_Information_Data", "urn:com.workday/bsvc");
            maintainContactInfoReq.AppendChild(maintainContactInfo);

            //set the worker reference
            XmlElement workerRef = doc.CreateElement("wd", "Worker_Reference", "urn:com.workday/bsvc");
            maintainContactInfo.AppendChild(workerRef);

            XmlElement idRef = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
            idRef.SetAttribute("type", "urn:com.workday/bsvc", "WID");
            idRef.InnerText = WID;
            workerRef.AppendChild(idRef);

            //set the effectiveDate
            string effectiveDate;
            if (Convert.ToDateTime(HireDate) > DateTime.UtcNow)
            {
                //this is a future hire, make it effective 1hr after their start date
                effectiveDate = Convert.ToDateTime(HireDate).AddHours(1).ToString("o");
            }
            else
            {
                //make it effective now
                effectiveDate = DateTime.UtcNow.AddSeconds(-60).ToString("o");
            }

            XmlElement effDate = doc.CreateElement("wd", "Effective_Date", "urn:com.workday/bsvc");
            effDate.InnerText = effectiveDate;
            maintainContactInfo.AppendChild(effDate);

            //start worker contact information data
            XmlElement contactData = doc.CreateElement("wd", "Worker_Contact_Information_Data", "urn:com.workday/bsvc");
            maintainContactInfo.AppendChild(contactData);

            if (NewValues != null)
            {
                foreach (ValueChange change in NewValues)
                {
                    ValueModificationType ModType = change.ModificationType;
                    string UsageType = change.Value.ToString().Split('|')[0];
                    string DeviceType = change.Value.ToString().Split('|')[1];
                    string Country = change.Value.ToString().Split('|')[2];
                    string AreaCode = change.Value.ToString().Split('|')[3];
                    string PhoneNumber = change.Value.ToString().Split('|')[4];
                    string Primary = change.Value.ToString().Split('|')[5];
                    string Public = change.Value.ToString().Split('|')[6];

                    //start phone data
                    XmlElement phoneData = doc.CreateElement("wd", "Phone_Data", "urn:com.workday/bsvc");
                    contactData.AppendChild(phoneData);

                    //start country
                    if (!String.IsNullOrEmpty(Country))
                    {
                        XmlElement countryEl = doc.CreateElement("wd", "Country_ISO_Code", "urn:com.workday/bsvc");
                        countryEl.InnerText = Country;
                        phoneData.AppendChild(countryEl);
                    }

                    //start area code
                    if (!String.IsNullOrEmpty(AreaCode))
                    {
                        XmlElement areaEl = doc.CreateElement("wd", "Area_Code", "urn:com.workday/bsvc");
                        areaEl.InnerText = AreaCode;
                        phoneData.AppendChild(areaEl);
                    }

                    //start phone number
                    if (!String.IsNullOrEmpty(PhoneNumber))
                    {
                        XmlElement phoneEl = doc.CreateElement("wd", "Phone_Number", "urn:com.workday/bsvc");
                        phoneEl.InnerText = PhoneNumber;
                        phoneData.AppendChild(phoneEl);
                    }

                    //start phone device type
                    XmlElement deviceTypeRef = doc.CreateElement("wd", "Phone_Device_Type_Reference", "urn:com.workday/bsvc");
                    phoneData.AppendChild(deviceTypeRef);

                    XmlElement typeIdRef = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                    typeIdRef.SetAttribute("type", "urn:com.workday/bsvc", "Phone_Device_Type_ID");
                    typeIdRef.InnerText = DeviceType;
                    deviceTypeRef.AppendChild(typeIdRef);

                    //start usage data
                    XmlElement usageData = doc.CreateElement("wd", "Usage_Data", "urn:com.workday/bsvc");
                    usageData.SetAttribute("Public", "urn:com.workday/bsvc", Public);
                    phoneData.AppendChild(usageData);

                    //set type data
                    XmlElement typeData = doc.CreateElement("wd", "Type_Data", "urn:com.workday/bsvc");
                    typeData.SetAttribute("Primary", "urn:com.workday/bsvc", Primary);
                    usageData.AppendChild(typeData);

                    //set type Ref
                    XmlElement typeRef = doc.CreateElement("wd", "Type_Reference", "urn:com.workday/bsvc");
                    typeData.AppendChild(typeRef);

                    //set type id
                    XmlElement typeID = doc.CreateElement("wd", "ID", "urn:com.workday/bsvc");
                    typeID.SetAttribute("type", "urn:com.workday/bsvc", "Communication_Usage_Type_ID");
                    typeID.InnerText = UsageType;
                    typeRef.AppendChild(typeID);
                }
            }
            return doc;

        }

        public static XmlDocument PostXMLTransaction(string url, XmlDocument xmlRequest, out string ErrorCode, out string ErrorDescription)
        {

            XmlDocument xmlResponse = new XmlDocument();
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

            HttpWebRequest httpRequest = (HttpWebRequest)WebRequest.Create(url);
            Stream requestStream = null;

            // Start HttpRequest 
            byte[] bytes;
            bytes = System.Text.Encoding.ASCII.GetBytes(xmlRequest.InnerXml);
            httpRequest.Method = "POST";
            //httpRequest.Credentials = new NetworkCredential(userName, pwd);
            //httpRequest.PreAuthenticate = true;
            httpRequest.ContentLength = bytes.Length;
            httpRequest.ContentType = "text/xml; encoding='utf-8'";
            httpRequest.ProtocolVersion = HttpVersion.Version11;
            httpRequest.KeepAlive = true;
            httpRequest.Host = (new Uri(url)).Host;  // extract host from service endpoint
            httpRequest.AllowAutoRedirect = true;
            httpRequest.Timeout = 600000;          // 10 minutes

            // fill request body
            requestStream = httpRequest.GetRequestStream();
            requestStream.Write(bytes, 0, bytes.Length);
            requestStream.Close();

            try
            {
                using (WebResponse response = httpRequest.GetResponse())
                {
                    using (StreamReader rd = new StreamReader(response.GetResponseStream()))
                    {
                        string soapResult = rd.ReadToEnd();
                        xmlResponse.LoadXml(soapResult);
                        ErrorCode = null;
                        ErrorDescription = null;
                    }
                }
            }
            catch (WebException wex)
            {
                try
                {
                    var pageContent = new StreamReader(wex.Response.GetResponseStream()).ReadToEnd();
                    XmlDocument xmlErr = new XmlDocument();
                    try { xmlErr.LoadXml(pageContent); }
                    catch { }

                    if (xmlErr.InnerXml != null)
                    {
                        try
                        {
                            ErrorCode = xmlErr.SelectSingleNode("//faultcode").InnerText;
                            ErrorDescription = xmlErr.SelectSingleNode("//faultstring").InnerText;
                        }
                        catch
                        {
                            ErrorCode = "HTTP Request Error";
                            ErrorDescription = string.Format("HTTP Request Error. Returned data: {0}", pageContent.ToString());
                        }
                    }
                    else
                    {
                        ErrorCode = "HTTP Request Error";
                        ErrorDescription = string.Format("HTTP Request Error. Returned data: {0}", pageContent.ToString());
                    }

                }
                catch
                {
                    ErrorCode = "Connectivity Error";
                    ErrorDescription = wex.ToString();
                }
            }
            return xmlResponse;
        }

        public static bool IsPreHire (XmlNode Worker, XmlNamespaceManager ns, DateTime RunStartTime, Int32 PreHireDays, JArray Config, out string StartDate)
        {
            bool result = false;
            bool noStartDates = false;
            DateTime contServDateTime;
            StartDate = DateTime.UtcNow.ToString("o");
            string WID = GetAttributeFromWorker(Worker, "WID", ns, Config);
            string hireDateStr = GetAttributeFromWorker(Worker, "HireDate", ns, Config);
            if (string.IsNullOrEmpty(hireDateStr))
            {
                hireDateStr = GetAttributeFromWorker(Worker, "OriginalHireDate", ns, Config);
            }
            if (string.IsNullOrEmpty(hireDateStr))
            {
                noStartDates = true;
            }

            if (!noStartDates)
            {
                DateTime hireDateTime = DateTime.Parse(hireDateStr);
                string contServDateStr = GetAttributeFromWorker(Worker, "ContinuousServiceDate", ns, Config);
                if (contServDateStr == null)
                {
                    contServDateTime = hireDateTime;
                }
                else
                {
                    contServDateTime = DateTime.Parse(contServDateStr);
                }

                if (hireDateTime <= RunStartTime.AddDays(PreHireDays))
                {
                    result = true;
                }

                if (hireDateTime >= RunStartTime)
                {
                    StartDate = hireDateTime.ToUniversalTime().ToString("o");
                }
                else
                {
                    StartDate = contServDateTime.ToUniversalTime().ToString("o");
                }
            }

            return result;
        }

        public static string GetAttributeFromWorker(XmlNode Worker, string AttributeName, XmlNamespaceManager ns, JArray Config)
        {
            string result = null;

            JToken configToken = Config.SelectToken("$[?(@attribute=='" + AttributeName +"')]", true);
            string xpath = configToken["xpath"].Value<string>().Replace("wd:Worker/", "");

            try
            {
                XmlNode node = Worker.SelectSingleNode(xpath, ns);
                if (node != null)
                {
                    result = node.InnerText;
                }
            }
            catch
            {
                throw new UnexpectedDataException(String.Format("Unable to locate the attribute '{0}' using the XPath:  {1}", AttributeName, xpath));
            }

            return result;

        }

        public static XmlNamespaceManager GetXmlNameSpaceMgr(XmlNameTable NameTable)
        {
            //set up the XML Namespace
            XmlNamespaceManager ns = new XmlNamespaceManager(NameTable);
            ns.AddNamespace("wd", "urn:com.workday/bsvc");
            ns.AddNamespace("env", "http://schemas.xmlsoap.org/soap/envelope/");
            ns.AddNamespace("SOAP-ENV", "http://schemas.xmlsoap.org/soap/envelope/");

            return ns;
        }
    }
}
