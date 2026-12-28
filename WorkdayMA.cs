
using System;
using System.IO;
using System.Xml;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using Microsoft.MetadirectoryServices;
using System.Security;
using System.Runtime.InteropServices;
using System.Net;
using FimSync_Ezma;
using Newtonsoft.Json.Linq;
using System.Diagnostics;

namespace FimSync_Ezma
{
    public class EzmaExtension :
    IMAExtensible2CallExport,
    IMAExtensible2CallImport,
    //IMAExtensible2FileImport,
    //IMAExtensible2FileExport,
    //IMAExtensible2GetHierarchy,
    IMAExtensible2GetSchema,
    IMAExtensible2GetCapabilities,
    IMAExtensible2GetParameters
    //IMAExtensible2GetPartitions
    {
        private int m_importDefaultPageSize = 100;
        private int m_importMaxPageSize = 999;
        private int m_exportDefaultPageSize = 10;
        private int m_exportMaxPageSize = 20;
        private int importPageSize;
        private int exportPageSize;
        private string hostName;
        private string importUserName;
        private SecureString importPassword;
        private string exportUserName;
        private SecureString exportPassword;
        private bool includeContingent;
        private bool includeInactive;
        private string inactiveDays;
        private string deleteWindowDays;
        private bool isDelta;
        private bool includePreHires;
        private string prehireDays;
        private string configFile;
        private JArray config;
        private DateTime deltaWatermark;
        private DateTime runStart;
        private ICollection<string> allWIDs = new Collection<string>();

        string apiVersion = "v39.0";

        string mode;

        KeyedCollection<string, SchemaAttribute> schemaAttribs;


        //private Human_ResourcesPortClient wdHRclient;

        public EzmaExtension()
        {
            //
            // TODO: Add constructor logic here
            //
        }

        public MACapabilities Capabilities
        {
            get
            {
                MACapabilities myCapabitities = new MACapabilities();
                myCapabitities.DeltaImport = true;
                myCapabitities.ConcurrentOperation = true;
                myCapabitities.DeleteAddAsReplace = true;
                myCapabitities.DistinguishedNameStyle = MADistinguishedNameStyle.None;
                myCapabitities.ExportType = MAExportType.ObjectReplace;
                myCapabitities.SupportExport = true;
                myCapabitities.SupportImport = true;
                myCapabitities.SupportPartitions = false;
                myCapabitities.SupportHierarchy = false;
                myCapabitities.NoReferenceValuesInFirstExport = false;
                myCapabitities.Normalizations = MANormalizations.None;
                return myCapabitities;
            }
        }

        public IList<ConfigParameterDefinition> GetConfigParameters(KeyedCollection<string, ConfigParameter> configParameters, ConfigParameterPage page)
        {
            List<ConfigParameterDefinition> configParametersDefinitions = new List<ConfigParameterDefinition>();

            switch (page)
            {
                case ConfigParameterPage.Connectivity:

                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateLabelParameter("The target URL will be:"));
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateLabelParameter("  https://<host>/ccx/service/Human_Resources"));
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateStringParameter("Host Name", "", "<host>"));

                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateDividerParameter());
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateStringParameter("Import User Name", "", "UserName@TenantID"));
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateEncryptedStringParameter("Import Password", ""));

                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateDividerParameter());
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateStringParameter("Export User Name", "", ""));
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateEncryptedStringParameter("Export Password", ""));
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateLabelParameter("If Export User Name is not supplied, Import User credentials will be used for exports."));

                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateDividerParameter());
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateCheckBoxParameter("Include Contingent Workers", true));

                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateDividerParameter());
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateCheckBoxParameter("Include Inactive Workers", true));
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateStringParameter("Inactive Days", "", "30"));
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateStringParameter("Deletion Window Days", "", "7"));
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateLabelParameter("'Deletion Window Days' is the number of days AFTER the 'Inactive Days' period to return users to MIM as 'Deletes'. This allows MIM to return deletions in a delta import, so long as MIM sync picks up the user in that window."));

                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateDividerParameter());
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateCheckBoxParameter("Include Pre-Hires", true));
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateStringParameter("Pre-Hire Days", "", "14"));



                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateDividerParameter());
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateStringParameter("Config File", "", "WorkdayMA.json"));
                    configParametersDefinitions.Add(ConfigParameterDefinition.CreateLabelParameter("File must be in the MIM Extensions directory."));
                    break;

                case ConfigParameterPage.Global:
                    break;

                case ConfigParameterPage.Partition:
                    break;

                case ConfigParameterPage.RunStep:
                    break;
            }

            return configParametersDefinitions;
        }

        public ParameterValidationResult ValidateConfigParameters(KeyedCollection<string, ConfigParameter> configParameters, ConfigParameterPage page)
        {
            ParameterValidationResult myResults = new ParameterValidationResult();
            myResults.Code = ParameterValidationResultCode.Success;
            return myResults;

        }

        public Schema GetSchema(KeyedCollection<string, ConfigParameter> configParameters)
        {
            RetrieveConnectionConfigParameters(configParameters);

            Schema schema = Schema.Create();

            //handle people
            Microsoft.MetadirectoryServices.SchemaType personType = Microsoft.MetadirectoryServices.SchemaType.Create("Person", true);

            //load schema from config file
            config = WorkdayMAUtils.LoadSchemaConfigFile(Path.Combine(Utils.ExtensionsDirectory, configFile));

            //add attributes
            foreach (JToken schemaAttribute in config)
            {
                if (schemaAttribute["attribute"].Value<string>().ToLower() == "wid")
                {
                    //hard set Anchor
                    personType.Attributes.Add(SchemaAttribute.CreateAnchorAttribute(schemaAttribute["attribute"].Value<string>(), AttributeType.String));
                }
                else
                {
                    switch (schemaAttribute["type"].Value<string>().ToLower())
                    {
                        case "string":
                            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute(schemaAttribute["attribute"].Value<string>(), AttributeType.String));
                            break;

                        case "reference":
                            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute(schemaAttribute["attribute"].Value<string>(), AttributeType.Reference));
                            break;

                        default:
                            throw new UnexpectedDataException(String.Format("Attribute Type '{0}' not handled by management agent", schemaAttribute["type"].Value<string>().ToLower()));
                    }
                }
            }

            //add custom attributes
            /*personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("AddressLine1", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("AddressLine2", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("Municipality", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("RegionDesc", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("RegionCode", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("PostalCode", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("CountryDesc", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("CountryISO", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("Country3Letter", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("Country2Letter", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("FirstName_Legal", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("FirstName_Preferred", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("MiddleName_Legal", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("MiddleName_Preferred", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("LastName_Legal", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("LastName_Preferred", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("Manager", AttributeType.Reference));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("PositionTitle", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("BusinessTitle", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("OfficeLocation", AttributeType.String));
            //personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("EmailAddress", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("Department", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("Company", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("Active", AttributeType.Boolean));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("StartDate", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("TerminationDate", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("TerminationLastDayOfWork", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("WorkerType", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("WorkerID", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("UserID", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateSingleValuedAttribute("Photo", AttributeType.Binary));
            personType.Attributes.Add(SchemaAttribute.CreateMultiValuedAttribute("PhoneData", AttributeType.String));
            personType.Attributes.Add(SchemaAttribute.CreateMultiValuedAttribute("EmailData", AttributeType.String));*/

            schema.Types.Add(personType);

            return schema;
        }

        public OpenImportConnectionResults OpenImportConnection(KeyedCollection<string, ConfigParameter> configParameters, Schema types, OpenImportConnectionRunStep importRunStep)
        {
            Trace.TraceInformation("Starting OpenImportConnection");
            Trace.TraceWarning("Test Warning");

            isDelta = false;

            OpenImportConnectionResults results = new OpenImportConnectionResults();
            RetrieveConnectionConfigParameters(configParameters);

            //load schema from config file
            config = WorkdayMAUtils.LoadSchemaConfigFile(Path.Combine(Utils.ExtensionsDirectory, configFile));

            //CustomData Format  <DateTimeOfRunStart>#<Mode>#<PageNumber>
            //For Mode: prehires,active,terms,done
            runStart = DateTime.UtcNow.AddSeconds(-60);
            results.CustomData = runStart.ToString("o") + "#prehires#1";
            schemaAttribs = types.Types["Person"].Attributes;
            importPageSize = importRunStep.PageSize;
            try { deltaWatermark = DateTime.Parse(importRunStep.CustomData.Split('#')[0]).ToUniversalTime(); }
            catch { deltaWatermark = runStart; }
            if (importRunStep.ImportType == OperationType.Delta) { isDelta = true; }
            return results;
        }

        public GetImportEntriesResults GetImportEntries(GetImportEntriesRunStep importRunStep)
        {

            bool moreToImport = true;
            bool duplicateWID = false;

            string errCode = null;
            string errDesc = null;

            XmlDocument getWorkersResponse = null;
            XmlDocument getWorkersRequest;

            int totalPages = 0;
            int totalResults = 0;

            string endpoint = string.Format("https://{0}/ccx/service/Human_Resources", hostName.Trim());

            GetImportEntriesResults importReturnInfo = new GetImportEntriesResults();
            List<CSEntryChange> CSentries = new List<CSEntryChange>();

            mode = importRunStep.CustomData.Split('#')[1];

            //skip pre-hires if not selected
            if (mode == "prehires" & !includePreHires)
            {
                mode = "active1";
            }

            //skip mode 'active2' if not delta
            if (!isDelta && mode == "active2") { mode = "terms"; }

            //skip mode 'terms' if terms are not to be included
            if (mode == "terms" && !includeInactive) { mode = "done"; }

            //skip mode 'deletes' if terms are not to be included or it is a full import
            if (mode == "deletes" && (!includeInactive || !isDelta)) { mode = "done"; }

            int page = Convert.ToInt32(importRunStep.CustomData.Split('#')[2]);

            if (mode != "done")
            {

                //Get next page of workers
                getWorkersRequest = WorkdayMAUtils.GenerateGetWorkersRequestXML(importUserName, WorkdayMAUtils.ConvertToUnsecureString(importPassword), page, importPageSize, isDelta, mode, apiVersion, includeContingent, deltaWatermark, runStart, Convert.ToInt32(prehireDays), Convert.ToInt32(inactiveDays), Convert.ToInt32(deleteWindowDays));
                getWorkersResponse = WorkdayMAUtils.PostXMLTransaction(endpoint, getWorkersRequest, out errCode, out errDesc);
                if (errCode != null)
                {
                    throw new FailedConnectionException(errDesc);
                }

                if (getWorkersResponse != null)
                {
                    //set up the XML Namespace
                    XmlNamespaceManager ns = WorkdayMAUtils.GetXmlNameSpaceMgr(getWorkersResponse.NameTable);

                    //Check for errors
                    XmlNode faultString = getWorkersResponse.SelectSingleNode("//faultstring", ns);
                    XmlNode faultCode = getWorkersResponse.SelectSingleNode("//faultcode", ns);
                    if (faultCode != null)
                    {
                        if (faultCode.InnerText == "SOAP-ENV:Client.authenticationError")
                        {
                            throw new BadServerCredentialsException(string.Format("Connection failed; Fault Code: '{0}'; Fault String: '{1}'", faultCode.InnerText, faultString.InnerText));
                        }
                        else
                        {
                            throw new FailedConnectionException(string.Format("Connection failed; Fault Code: '{0}'; Fault String: '{1}'", faultCode.InnerText, faultString.InnerText));
                        }
                    }

                    //get the stats
                    totalPages = Convert.ToInt32(getWorkersResponse.SelectSingleNode("//wd:Total_Pages", ns).InnerText);
                    totalResults = Convert.ToInt32(getWorkersResponse.SelectSingleNode("//wd:Total_Results", ns).InnerText);

                    if (totalResults > 0)
                    {
                        XmlNodeList workerNodes = getWorkersResponse.SelectNodes("//wd:Worker", ns);

                        foreach (XmlNode worker1 in workerNodes)
                        {
                            XmlNode worker = worker1;

                            duplicateWID = false;

                            Boolean skipWorker = false;
                            string WID = WorkdayMAUtils.GetAttributeFromWorker(worker1, "WID", ns, config);
                            string Active = WorkdayMAUtils.GetAttributeFromWorker(worker1, "Active", ns, config);

                            if (mode != "deletes")
                            {
                                //create the CSentry
                                CSEntryChange newCSentry = CSEntryChange.Create();
                                newCSentry.ObjectModificationType = ObjectModificationType.Add;
                                newCSentry.ObjectType = "Person";

                                MAImportError csError = MAImportError.Success;
                                string csErrorDesc = null;
                                string preHireStartDate = null;

                                if (mode == "prehires")
                                {
                                    //skip pre-hire if they are active; worker will show up in employee query later
                                    if (Active == "1") { skipWorker = true; }

                                    //skip pre-hire if they aren't really a pre-hire; handles cases where original start date is in the window but it is amended later
                                    if (!WorkdayMAUtils.IsPreHire(worker1, ns, runStart, Convert.ToInt32(prehireDays), config, out preHireStartDate)) { skipWorker = true; }
                                }

                                if (!skipWorker)
                                {
                                    if (mode == "prehires")
                                    {

                                        if (csError == MAImportError.Success)
                                        {
                                            // get the prehire as of their start/hire date
                                            XmlDocument getPreHireRequest = WorkdayMAUtils.GenerateGetPreHireRequestXML(importUserName, WorkdayMAUtils.ConvertToUnsecureString(importPassword), apiVersion, WID, preHireStartDate, runStart);
                                            XmlDocument getPreHireResponse = WorkdayMAUtils.PostXMLTransaction(endpoint, getPreHireRequest, out errCode, out errDesc);
                                            if (errCode != null)
                                            {
                                                throw new Microsoft.MetadirectoryServices.FailedConnectionException(errDesc);
                                            }
                                            ns = WorkdayMAUtils.GetXmlNameSpaceMgr(getPreHireResponse.NameTable);

                                            //use this response instead of current worker node
                                            XmlNode preHireWorker = getPreHireResponse.SelectSingleNode("//wd:Worker", ns);

                                            // if the lookup succeeded, use the new data
                                            if (preHireWorker != null) { worker = preHireWorker; }
                                        }
                                    }

                                    if (csError == MAImportError.Success)
                                    {

                                        //add attributes
                                        foreach (SchemaAttribute schemaAttrib in schemaAttribs)
                                        {
                                            string stringValue = null;
                                            IList<object> stringValueMV = new List<object>();
                                            JToken configToken = config.SelectToken("$[?(@attribute=='" + schemaAttrib.Name + "')]", true);
                                            string xpath = configToken["xpath"].Value<string>().Replace("wd:Worker/", "");

                                            if (configToken["attribute"].Value<string>().ToLower() == "wid")
                                            {

                                                if (!string.IsNullOrEmpty(WID))
                                                {
                                                    newCSentry.AnchorAttributes.Add(AnchorAttribute.Create(schemaAttrib.Name, WID));
                                                    if (!allWIDs.Contains(WID))
                                                    {
                                                        allWIDs.Add(WID);
                                                    }
                                                    else
                                                    {
                                                        duplicateWID = true;
                                                    }
                                                }
                                                else
                                                {
                                                    csError = MAImportError.ImportErrorInvalidAttributeValue;
                                                    csErrorDesc = "Worker record has no WID";
                                                }
                                            }
                                            else
                                            {
                                                switch (configToken["type"].Value<string>().ToLower())
                                                {
                                                    case "string":
                                                    case "reference":
                                                        try
                                                        {
                                                            if (xpath.ToLower().StartsWith("wd:"))
                                                            {
                                                                stringValue = worker.SelectSingleNode(xpath, ns).InnerText;
                                                            }
                                                            else
                                                            {
                                                                stringValue = worker.CreateNavigator().Evaluate(xpath, ns) as string;
                                                            }
                                                            if (!string.IsNullOrEmpty(stringValue))
                                                            {
                                                                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                                            }
                                                        }
                                                        catch { }
                                                        break;

                                                    default:
                                                        throw new UnexpectedDataException(String.Format("Attribute Type '{0}' not handled by management agent", configToken["type"].Value<string>().ToLower()));
                                                }
                                            }
                                        }

                                    }

                                    #region Attributes
                                    //foreach (SchemaAttribute schemaAttrib in schemaAttribs)
                                    //{
                                    //    string stringValue = null;
                                    //    bool boolValue;
                                    //    XmlNode node = null;
                                    //    IList<object> stringValueMV = new List<object>();

                                    //    switch (schemaAttrib.Name)
                                    //    {
                                    //        case "WID":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode("./wd:Worker_Reference/wd:ID[@wd:type='WID']", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AnchorAttributes.Add(AnchorAttribute.Create(schemaAttrib.Name, stringValue));
                                    //                if (!allWIDs.Contains(stringValue))
                                    //                {
                                    //                    allWIDs.Add(stringValue);
                                    //                }
                                    //                else
                                    //                {
                                    //                    duplicateWID = true;
                                    //                }
                                    //            }

                                    //            break;

                                    //        case "WorkerID":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Worker_Data/wd:Worker_ID", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "UserID":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Worker_Data/wd:User_ID", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "FirstName_Legal":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Legal_Name_Data/wd:Name_Detail_Data/wd:First_Name", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "LastName_Legal":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Legal_Name_Data/wd:Name_Detail_Data/wd:Last_Name", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "MiddleName_Legal":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Legal_Name_Data/wd:Name_Detail_Data/wd:Middle_Name", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "FirstName_Preferred":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Preferred_Name_Data/wd:Name_Detail_Data/wd:First_Name", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "LastName_Preferred":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Preferred_Name_Data/wd:Name_Detail_Data/wd:Last_Name", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "MiddleName_Preferred":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Preferred_Name_Data/wd:Name_Detail_Data/wd:Middle_Name", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "Active":
                                    //            boolValue = false;
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Worker_Status_Data/wd:Active", ns).InnerText;
                                    //                if (stringValue == "0")
                                    //                { boolValue = false; }
                                    //                else
                                    //                { boolValue = true; }
                                    //            }
                                    //            catch { }
                                    //            newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, boolValue));
                                    //            break;

                                    //        case "StartDate":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Worker_Status_Data/wd:Original_Hire_Date", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "TerminationDate":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Worker_Status_Data/wd:Termination_Date", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "TerminationLastDayOfWork":
                                    //            try
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Worker_Status_Data/wd:Termination_Last_Day_of_Work", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "WorkerType":
                                    //            if (mode != "prehires")
                                    //            {
                                    //                XmlNode contID = worker.SelectSingleNode("./wd:Worker_Reference/wd:ID[@wd:type='Contingent_Worker_ID']", ns);
                                    //                if (contID != null)
                                    //                {
                                    //                    stringValue = "ContingentWorker";
                                    //                }
                                    //                else
                                    //                {
                                    //                    stringValue = "Employee";
                                    //                }
                                    //            }
                                    //            else
                                    //            { stringValue = "Pre-Hire"; }
                                    //            newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            break;

                                    //        case "AddressLine1":
                                    //            try
                                    //            {
                                    //                stringValue = primaryAddress.SelectSingleNode(".//wd:Address_Line_Data[@wd:Type='ADDRESS_LINE_1']", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "AddressLine2":
                                    //            try
                                    //            {
                                    //                stringValue = primaryAddress.SelectSingleNode(".//wd:Address_Line_Data[@wd:Type='ADDRESS_LINE_2']", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "PostalCode":
                                    //            try
                                    //            {
                                    //                stringValue = primaryAddress.SelectSingleNode(".//wd:Postal_Code", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "Municipality":
                                    //            try
                                    //            {
                                    //                stringValue = primaryAddress.SelectSingleNode(".//wd:Municipality", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "RegionDesc":
                                    //            try
                                    //            {
                                    //                stringValue = primaryAddress.SelectSingleNode(".//wd:Country_Region_Reference", ns).Attributes["wd:Descriptor"].Value.ToString();
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "RegionCode":
                                    //            try
                                    //            {
                                    //                stringValue = primaryAddress.SelectSingleNode(".//wd:Country_Region_Reference/wd:ID[@wd:type='Country_Region_ID']", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "CountryDesc":
                                    //            try
                                    //            {
                                    //                stringValue = primaryAddress.SelectSingleNode(".//wd:Country_Reference", ns).Attributes["wd:Descriptor"].Value.ToString();
                                    //            }
                                    //            catch
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Worker_Data/wd:Personal_Data/wd:Name_Data/wd:Legal_Name_Data/wd:Name_Detail_Data/wd:Country_Reference", ns).Attributes["wd:Descriptor"].Value.ToString();
                                    //            }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "CountryISO":
                                    //            try
                                    //            {
                                    //                stringValue = primaryAddress.SelectSingleNode(".//wd:Country_Reference/wd:ID[@wd:type='ISO_3166-1_Numeric-3_Code']", ns).InnerText;
                                    //            }
                                    //            catch
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Worker_Data/wd:Personal_Data/wd:Name_Data/wd:Legal_Name_Data/wd:Name_Detail_Data/wd:Country_Reference/wd:ID[@wd:type='ISO_3166-1_Numeric-3_Code']", ns).InnerText;
                                    //            }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "Country2Letter":
                                    //            try
                                    //            {
                                    //                stringValue = primaryAddress.SelectSingleNode(".//wd:Country_Reference/wd:ID[@wd:type='ISO_3166-1_Alpha-2_Code']", ns).InnerText;
                                    //            }
                                    //            catch
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Worker_Data/wd:Personal_Data/wd:Name_Data/wd:Legal_Name_Data/wd:Name_Detail_Data/wd:Country_Reference/wd:ID[@wd:type='ISO_3166-1_Alpha-2_Code']", ns).InnerText;
                                    //            }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "Country3Letter":
                                    //            try
                                    //            {
                                    //                stringValue = primaryAddress.SelectSingleNode(".//wd:Country_Reference/wd:ID[@wd:type='ISO_3166-1_Alpha-3_Code']", ns).InnerText;
                                    //            }
                                    //            catch
                                    //            {
                                    //                stringValue = worker.SelectSingleNode(".//wd:Worker_Data/wd:Personal_Data/wd:Name_Data/wd:Legal_Name_Data/wd:Name_Detail_Data/wd:Country_Reference/wd:ID[@wd:type='ISO_3166-1_Alpha-3_Code']", ns).InnerText;
                                    //            }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "PhoneData":
                                    //            try
                                    //            {
                                    //                node = worker.SelectSingleNode(".//wd:Worker_Data/wd:Personal_Data", ns);
                                    //            }
                                    //            catch { }

                                    //            if (node != null)
                                    //            {
                                    //                stringValueMV = WorkdayMAUtils.GetPhoneNumberStringList(node, ns);
                                    //            }

                                    //            if (stringValueMV != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValueMV));
                                    //            }

                                    //            break;

                                    //        case "EmailData":
                                    //            try
                                    //            {
                                    //                node = worker.SelectSingleNode(".//wd:Worker_Data/wd:Personal_Data", ns);
                                    //            }
                                    //            catch { }

                                    //            if (node != null)
                                    //            {
                                    //                stringValueMV = WorkdayMAUtils.GetEmailStringList(node, ns);
                                    //            }

                                    //            if (stringValueMV != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValueMV));
                                    //            }

                                    //            break;

                                    //        case "Manager":
                                    //            try
                                    //            {
                                    //                stringValue = primaryJob.SelectSingleNode(".//wd:Manager_as_of_last_detected_manager_change_Reference/wd:ID[@wd:type='WID']", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "PositionTitle":
                                    //            try
                                    //            {
                                    //                stringValue = primaryJob.SelectSingleNode(".//wd:Position_Title", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "BusinessTitle":
                                    //            //was JobTitle
                                    //            try
                                    //            {
                                    //                stringValue = primaryJob.SelectSingleNode(".//wd:Business_Title", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "OfficeLocation":
                                    //            try
                                    //            {
                                    //                stringValue = primaryJob.SelectSingleNode(".//wd:Business_Site_Summary_Data/wd:Name", ns).InnerText;
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "Department":
                                    //            try
                                    //            {
                                    //                stringValue = WorkdayMAUtils.GetOrganizationAttributeFromWorkerXML(worker, ns, "Department");
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        case "Company":
                                    //            try
                                    //            {
                                    //                stringValue = WorkdayMAUtils.GetOrganizationAttributeFromWorkerXML(worker, ns, "Company");
                                    //            }
                                    //            catch { }
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //            }
                                    //            break;

                                    //        //case "EmailAddress":
                                    //        //    try
                                    //        //    {
                                    //        //        foreach (XmlNode emailAddrData in worker.SelectNodes(".//wd:Personal_Data/wd:Contact_Data/wd:Email_Address_Data", ns))
                                    //        //        {
                                    //        //            XmlNode type = emailAddrData.SelectSingleNode(".//wd:Usage_Data/wd:Type_Data[@wd:Primary='1']/wd:Type_Reference/wd:ID[@wd:type='Communication_Usage_Type_ID']", ns);
                                    //        //            if (type != null && type.InnerText == "WORK")
                                    //        //            {
                                    //        //                stringValue = emailAddrData.SelectSingleNode("./wd:Email_Address", ns).InnerText;
                                    //        //                break;
                                    //        //            }
                                    //        //        }
                                    //        //    }
                                    //        //    catch { }
                                    //        //    if (stringValue != null)
                                    //        //    {
                                    //        //        newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, stringValue));
                                    //        //    }
                                    //        //    break;

                                    //        case "Photo":
                                    //            stringValue = WorkdayMAUtils.GetWorkerPhoto(WID, endpoint, importUserName, importPassword, apiVersion);
                                    //            if (stringValue != null)
                                    //            {
                                    //                newCSentry.AttributeChanges.Add(AttributeChange.CreateAttributeAdd(schemaAttrib.Name, Convert.FromBase64String(stringValue)));
                                    //            }
                                    //            break;

                                    //        default:
                                    //            throw new UnexpectedDataException(String.Format("Attribute '{0}' not handled in 'GetImportEntries' code block.", schemaAttrib.Name));

                                    //    }

                                    //}
                                    #endregion

                                    if (!duplicateWID)
                                    {
                                        newCSentry.ErrorCodeImport = csError;
                                        newCSentry.ErrorDetail = csErrorDesc;

                                        CSentries.Add(newCSentry);
                                    }

                                }

                            }

                            //handle delta deletions
                            if (mode == "deletes")
                            {
                                //only delete if really termed
                                string termed = "0";
                                try
                                {
                                    termed = worker.SelectSingleNode(".//wd:Worker_Status_Data/wd:Terminated", ns).InnerText;
                                    if (termed == "0")
                                    { skipWorker = true; }
                                }
                                catch { }

                                if (!allWIDs.Contains(WID) && !skipWorker)
                                {
                                    //this should be a delete
                                    CSEntryChange deleteCSentry = CSEntryChange.Create();
                                    deleteCSentry.ObjectModificationType = ObjectModificationType.Delete;
                                    deleteCSentry.ObjectType = "Person";
                                    deleteCSentry.AnchorAttributes.Add(AnchorAttribute.Create("WID", WID));
                                    CSentries.Add(deleteCSentry);
                                    //skip the worker
                                    skipWorker = true;
                                }

                            }

                        }
                    }
                }
            }

            switch (mode)
            {
                case "prehires":
                    if (page == totalPages || totalResults == 0)
                    {
                        mode = "active1";
                        page = 0;
                    }
                    break;

                case "active1":
                    if (page == totalPages || totalResults == 0)
                    {
                        mode = "active2";
                        page = 0;
                    }
                    break;

                case "active2":
                    if (page == totalPages || totalResults == 0)
                    {
                        if (includeInactive)
                        { mode = "terms"; }
                        else
                        { mode = "done"; }
                        page = 0;
                    }
                    break;

                case "terms":
                    if (page == totalPages || totalResults == 0)
                    { mode = "deletes"; page = 0; }
                    break;

                case "deletes":
                    if (page == totalPages || totalResults == 0)
                    {
                        mode = "done";
                        page = 0;
                    }
                    break;

                case "done":
                    page = 0;
                    break;

                default:
                    throw new UnexpectedDataException("Operation mode '{0}' not handled in import code.");
            }

            if (mode == "done")
            { moreToImport = false; }

            importReturnInfo.CustomData = importRunStep.CustomData.Split('#')[0] + "#" + mode + "#" + (page + 1).ToString();

            importReturnInfo.MoreToImport = moreToImport;
            importReturnInfo.CSEntries = CSentries;

            return importReturnInfo;
        }

        public CloseImportConnectionResults CloseImportConnection(CloseImportConnectionRunStep importRunStepInfo)
        {
            return new CloseImportConnectionResults();
        }

        public void OpenExportConnection(KeyedCollection<string, ConfigParameter> configParameters, Schema types,
            OpenExportConnectionRunStep exportRunStep)
        {
            exportPageSize = exportRunStep.BatchSize;
            RetrieveConnectionConfigParameters(configParameters);
        }

        public PutExportEntriesResults PutExportEntries(IList<CSEntryChange> csentries)
        {

            PutExportEntriesResults exportEntriesResults = new PutExportEntriesResults();

            string endpoint = string.Format("https://{0}/ccx/service/Human_Resources", hostName.Trim());

            foreach (CSEntryChange csentryChange in csentries)
            {
                MAExportError result = MAExportError.Success;
                string errorName = "";
                string errorDetail = "";
                string wid = null;
                string workerType = null;
                string hireDate = null;

                XmlDocument request = null;
                XmlDocument response = null;

                wid = csentryChange.AnchorAttributes["WID"].Value.ToString();
                workerType = csentryChange.AttributeChanges["WorkerType"].ValueChanges[0].Value.ToString();
                hireDate = csentryChange.AttributeChanges["HireDate"].ValueChanges[0].Value.ToString();

                foreach (string attrib in csentryChange.ChangedAttributeNames)
                {
                    object newValue = null;
                    IList<ValueChange> newValues = null;

                    try
                    {
                        newValue = csentryChange.AttributeChanges[attrib].ValueChanges[0].Value;
                        newValues = csentryChange.AttributeChanges[attrib].ValueChanges;
                    }
                    catch { }

                    switch (attrib)
                    {
                        case "UserName":
                            switch (csentryChange.ObjectModificationType)
                            {
                                case ObjectModificationType.Replace:
                                case ObjectModificationType.Update:
                                    if (newValue == null)
                                    {
                                        result = MAExportError.ExportErrorInvalidAttributeValue;
                                        errorName = "Exporting NULL Not Supported";
                                        errorDetail = string.Format("Exporting a NULL for '{0}' not supported by code.", csentryChange.ObjectModificationType.ToString());
                                    }
                                    else
                                    {
                                        request = WorkdayMAUtils.GenerateUpdateWorkerAccountXML(exportUserName, WorkdayMAUtils.ConvertToUnsecureString(exportPassword), apiVersion, wid, workerType, newValue.ToString());
                                        response = WorkdayMAUtils.PostXMLTransaction(endpoint, request, out errorName, out errorDetail);
                                        if (errorName != null)
                                        {
                                            result = MAExportError.ExportErrorCustomContinueRun;
                                        }
                                    }
                                    break;
                                default:
                                    result = MAExportError.ExportErrorInvalidAttributeValue;
                                    errorName = "Invalid ObjectModificationType";
                                    errorDetail = string.Format("Object Modification Type '{0}' not supported by code.", csentryChange.ObjectModificationType.ToString());
                                    break;
                            }
                            break;

                        case "EmailAddress":
                            switch (csentryChange.ObjectModificationType)
                            {
                                case ObjectModificationType.Replace:
                                case ObjectModificationType.Update:

                                    request = WorkdayMAUtils.GenerateGetSingleWorkerContactInfoXML(exportUserName, WorkdayMAUtils.ConvertToUnsecureString(exportPassword), apiVersion, wid);
                                    response = WorkdayMAUtils.PostXMLTransaction(endpoint, request, out errorName, out errorDetail);
                                    string xpath = "//wd:Email_Address_Data";

                                    XmlDocument resultXml = new XmlDocument();
                                    resultXml.LoadXml(response.InnerXml);

                                    //set up the XML Namespace
                                    XmlNamespaceManager ns = WorkdayMAUtils.GetXmlNameSpaceMgr(resultXml.NameTable);

                                    XmlNodeList currentEmails = resultXml.SelectNodes(xpath, ns);
                                    IList<XmlNode> newEmails = new List<XmlNode>();
                                    XmlDocument d = new XmlDocument();

                                    string currentWorkEmailID = null;
                                    bool hasPrimaryHome = false;

                                    foreach (XmlNode n in currentEmails)
                                    {
                                        string type = n.SelectSingleNode("wd:Usage_Data/wd:Type_Data/wd:Type_Reference/wd:ID[@wd:type='Communication_Usage_Type_ID']", ns).InnerText;
                                        if (type != "WORK")
                                        {
                                            string isPrimaryHome = "0";
                                            isPrimaryHome = n.SelectSingleNode("wd:Usage_Data/wd:Type_Data", ns).Attributes["wd:Primary"].Value;
                                            if (isPrimaryHome == "1") { hasPrimaryHome = true; }
                                        }
                                    }

                                    // update work email
                                    foreach (XmlNode n in currentEmails)
                                    {
                                        string type = n.SelectSingleNode("wd:Usage_Data/wd:Type_Data/wd:Type_Reference/wd:ID[@wd:type='Communication_Usage_Type_ID']", ns).InnerText;
                                        if (type != "WORK")
                                        {
                                            if (hasPrimaryHome)
                                            {
                                                newEmails.Add(n);
                                            }
                                            else
                                            {
                                                string updatedHome = n.OuterXml.Replace("wd:Primary=\"0\"", "wd:Primary=\"1\"");
                                                d = new XmlDocument();
                                                d.LoadXml(updatedHome);
                                                newEmails.Add(d.DocumentElement);
                                                hasPrimaryHome = true;
                                            }
                                        }
                                        else
                                        {
                                            string isPrimaryWork = "0";
                                            isPrimaryWork = n.SelectSingleNode("wd:Usage_Data/wd:Type_Data", ns).Attributes["wd:Primary"].Value;
                                            if (currentWorkEmailID == null || isPrimaryWork == "1")
                                            {
                                                currentWorkEmailID = n.SelectSingleNode("wd:Usage_Data/wd:Type_Data/wd:Type_Reference/wd:ID[@wd:type='WID']", ns).InnerText;
                                            }
                                        }
                                    }

                                    if (newValue != null)
                                    {
                                        // add/update the WORK email address
                                        string newWork = String.Format("<wd:Email_Address_Data wd:Do_Not_Replace_All=\"true\" xmlns:wd=\"urn:com.workday/bsvc\"><wd:Email_Address>{0}</wd:Email_Address><wd:Usage_Data wd:Public=\"1\"><wd:Type_Data wd:Primary=\"1\"><wd:Type_Reference wd:Descriptor=\"Work\"><wd:ID wd:type=\"Communication_Usage_Type_ID\">WORK</wd:ID></wd:Type_Reference></wd:Type_Data></wd:Usage_Data></wd:Email_Address_Data>", newValue);
                                        if (currentWorkEmailID != null)
                                        {
                                            newWork = String.Format("<wd:Email_Address_Data wd:Do_Not_Replace_All=\"true\" xmlns:wd=\"urn:com.workday/bsvc\"><wd:Email_Address>{0}</wd:Email_Address><wd:Usage_Data wd:Public=\"1\"><wd:Type_Data wd:Primary=\"1\"><wd:Type_Reference wd:Descriptor=\"Work\"><wd:ID wd:type=\"WID\">{1}</wd:ID><wd:ID wd:type=\"Communication_Usage_Type_ID\">WORK</wd:ID></wd:Type_Reference></wd:Type_Data></wd:Usage_Data></wd:Email_Address_Data>", newValue, currentWorkEmailID);
                                        }
                                        d = new XmlDocument();
                                        d.LoadXml(newWork);
                                        newEmails.Add(d.DocumentElement);
                                    }

                                    //request = WorkdayMAUtils.GenerateUpdateContactInfoXML_Email(exportUserName, WorkdayMAUtils.ConvertToUnsecureString(exportPassword), apiVersion, wid, newValues, workerType, hireDate);
                                    request = WorkdayMAUtils.GenerateUpdateContactInfoXML_Email(exportUserName, WorkdayMAUtils.ConvertToUnsecureString(exportPassword), apiVersion, wid, newEmails, hireDate);
                                    response = WorkdayMAUtils.PostXMLTransaction(endpoint, request, out errorName, out errorDetail);
                                    if (errorName != null)
                                    {
                                        result = MAExportError.ExportErrorCustomContinueRun;
                                    }

                                    break;
                                default:
                                    result = MAExportError.ExportErrorInvalidAttributeValue;
                                    errorName = "Invalid ObjectModificationType";
                                    errorDetail = string.Format("Object Modification Type '{0}' not supported by code.", csentryChange.ObjectModificationType.ToString());
                                    break;
                            }
                            break;

                        case "Photo":
                            switch (csentryChange.ObjectModificationType)
                            {
                                case ObjectModificationType.Replace:
                                case ObjectModificationType.Update:
                                    if (newValue == null)
                                    {
                                        result = MAExportError.ExportErrorInvalidAttributeValue;
                                        errorName = "Exporting NULL Not Supported";
                                        errorDetail = string.Format("Exporting a NULL for '{0}' not supported by code.", csentryChange.ObjectModificationType.ToString());
                                    }
                                    else
                                    {
                                        request = WorkdayMAUtils.GeneratePutWorkerPhotoXML(exportUserName, WorkdayMAUtils.ConvertToUnsecureString(exportPassword), apiVersion, wid, (byte[])newValue);
                                        response = WorkdayMAUtils.PostXMLTransaction(endpoint, request, out errorName, out errorDetail);
                                        if (errorName != null)
                                        {
                                            result = MAExportError.ExportErrorCustomContinueRun;
                                        }
                                    }
                                    break;
                                default:
                                    result = MAExportError.ExportErrorInvalidAttributeValue;
                                    errorName = "Invalid ObjectModificationType";
                                    errorDetail = string.Format("Object Modification Type '{0}' not supported by code.", csentryChange.ObjectModificationType.ToString());
                                    break;
                            }
                            break;

                        default:
                            result = MAExportError.ExportErrorInvalidAttributeValue;
                            errorName = "Invalid Attribute";
                            errorDetail = string.Format("Modification of attribute '{0}' not supported by code.", attrib);
                            break;
                    }
                }

                if (result == MAExportError.Success)
                {
                    exportEntriesResults.CSEntryChangeResults.Add(CSEntryChangeResult.Create(csentryChange.Identifier, csentryChange.AttributeChanges, result));
                }
                else
                {
                    exportEntriesResults.CSEntryChangeResults.Add(CSEntryChangeResult.Create(csentryChange.Identifier, csentryChange.AttributeChanges, result, errorName, errorDetail));
                }

            }
            return exportEntriesResults;
        }

        public void CloseExportConnection(CloseExportConnectionRunStep exportRunStep)
        {

        }

        private void RetrieveConnectionConfigParameters(KeyedCollection<string, ConfigParameter> configParameters)
        {
            hostName = configParameters["Host Name"].Value.ToString();
            importUserName = configParameters["Import User Name"].Value.ToString();
            importPassword = configParameters["Import Password"].SecureValue;

            exportUserName = configParameters["Export User Name"].Value.ToString();
            if (exportUserName == null || exportUserName.Trim() == "")
            {
                exportUserName = importUserName;
                exportPassword = importPassword;
            }
            else
            {
                exportPassword = configParameters["Export Password"].SecureValue;
            }

            includeContingent = WorkdayMAUtils.ConvertBooleanParam(configParameters["Include Contingent Workers"].Value.ToString());
            includeInactive = WorkdayMAUtils.ConvertBooleanParam(configParameters["Include Inactive Workers"].Value.ToString());
            inactiveDays = configParameters["Inactive Days"].Value.ToString();
            deleteWindowDays = configParameters["Deletion Window Days"].Value.ToString();
            includePreHires = WorkdayMAUtils.ConvertBooleanParam(configParameters["Include Pre-Hires"].Value.ToString());
            prehireDays = configParameters["Pre-Hire Days"].Value.ToString();
            configFile = configParameters["Config File"].Value.ToString();
        }


        #region PageSizeProperties

        public int ExportDefaultPageSize
        {
            get
            {
                return m_exportDefaultPageSize;
            }
            set
            {
                m_exportDefaultPageSize = value;
            }
        }

        public int ExportMaxPageSize
        {
            get
            {
                return m_exportMaxPageSize;
            }
            set
            {
                m_exportMaxPageSize = value;
            }
        }

        public int ImportMaxPageSize
        {
            get
            {
                return m_importMaxPageSize;
            }
        }

        public int ImportDefaultPageSize
        {
            get
            {
                return m_importDefaultPageSize;
            }
        }

        #endregion PageSizeProperties

    };


}
