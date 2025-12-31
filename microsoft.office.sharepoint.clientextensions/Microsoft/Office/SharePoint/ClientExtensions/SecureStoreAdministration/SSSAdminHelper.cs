using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.Security;
using System.Text;
using System.Web.UI;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

internal static class SSSAdminHelper
{
	internal static SecureStoreServiceApplication GetApplication(string ServiceAppId, out string errorMessage)
	{
		if (string.IsNullOrEmpty(ServiceAppId))
		{
			throw new ArgumentNullException("ServiceAppId");
		}
		Microsoft.Office.SecureStoreService.Server.SecureStoreService secureStoreService = CheckSecureStoreServiceContext(out errorMessage);
		if (null == secureStoreService)
		{
			errorMessage = Resources.ResourceManager.GetString("SSSAdmin_SecureStoreServiceNotInstalled", CultureInfo.CurrentUICulture);
			return null;
		}
		SecureStoreServiceApplication value = secureStoreService.Applications.GetValue<SecureStoreServiceApplication>(ServiceAppId);
		if (null == value)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "SecureStoreServiceApplication {0} is not found.", new object[1] { ServiceAppId }));
			errorMessage = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_ServiceAppNotFound", CultureInfo.CurrentUICulture), new object[1] { ServiceAppId }));
			return null;
		}
		return value;
	}

	internal static SecureStoreServiceApplication GetApplicationById(Guid appId)
	{
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Farm is unavailable.");
			return null;
		}
		return local.GetObject(appId) as SecureStoreServiceApplication;
	}

	internal static ArrayList ConstructPickerEntityList(IList<SecureStoreServiceClaim> claimList)
	{
		bool hasSystemClaim;
		return ConstructPickerEntityList(claimList, out hasSystemClaim);
	}

	internal static ArrayList ConstructPickerEntityList(IList<SecureStoreServiceClaim> claimList, out bool hasSystemClaim)
	{
		hasSystemClaim = false;
		if (claimList == null)
		{
			throw new ArgumentNullException("claimList");
		}
		ArrayList arrayList = new ArrayList();
		foreach (SecureStoreServiceClaim claim in claimList)
		{
			if (SecureStoreServiceClaim.IsSystemClaim(claim))
			{
				hasSystemClaim = true;
				continue;
			}
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.Key = claim.ClaimValue;
			pickerEntity.Claim = new SPClaim(claim.ClaimType, claim.ClaimValue, "http://www.w3.org/2001/XMLSchema#string", claim.ClaimIssuer);
			arrayList.Add(pickerEntity);
		}
		return arrayList;
	}

	internal static SecureStoreServiceApplicationProxy GetApplicationProxy(string ServiceAppProxyId, out string errorMessage)
	{
		if (string.IsNullOrEmpty(ServiceAppProxyId))
		{
			throw new ArgumentNullException("ServiceAppProxyId");
		}
		errorMessage = string.Empty;
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "The farm is unavailable.");
			errorMessage = Resources.ResourceManager.GetString("SSSAdmin_FarmObjectNotAvailable", CultureInfo.CurrentUICulture);
			return null;
		}
		try
		{
			Guid id = new Guid(ServiceAppProxyId);
			SecureStoreServiceApplicationProxy secureStoreServiceApplicationProxy = local.GetObject(id) as SecureStoreServiceApplicationProxy;
			if (secureStoreServiceApplicationProxy == null)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Secure store service application proxy {0} was not found.", ServiceAppProxyId);
				errorMessage = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_ProxyByIdNotFound", CultureInfo.CurrentUICulture), new object[1] { ServiceAppProxyId }));
			}
			return secureStoreServiceApplicationProxy;
		}
		catch (FormatException)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, string.Format(CultureInfo.CurrentUICulture, "Secure store service application proxy ID {0} is invalid.", new object[1] { ServiceAppProxyId }));
			errorMessage = Resources.ResourceManager.GetString("SSSAdmin_InvalidProxyId", CultureInfo.CurrentUICulture);
			return null;
		}
	}

	internal static void RegisterScriptToCloseDialog(Page page)
	{
		ScriptLink.RegisterScriptAfterUI(page, "SP.UI.Dialog.js", localizable: false, defer: false);
		page.ClientScript.RegisterStartupScript(page.GetType(), "__closeCurrentDialog", "<script language=\"Javascript\">\r\n                    var closeCurrentDialog = function() \r\n                    { SP.UI.ModalDialog.commonModalDialogClose(1, null); } \r\n                    ExecuteOrDelayUntilScriptLoaded(closeCurrentDialog, 'sp.ui.dialog.js');\r\n                </script>");
	}

	internal static PrerequisiteStatus EnsurePrerequisite(SecureStoreServiceApplicationProxy proxy, out string errorMessage)
	{
		errorMessage = string.Empty;
		if (!proxy.IsMasterSecretKeyPopulated())
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Master key was not populated while trying to set credentials.");
			errorMessage = SPHttpUtility.NoEncode(Resources.ResourceManager.GetString("SSSAdmin_NoMasterKeyPopulated"));
			return PrerequisiteStatus.noMasterkey;
		}
		return PrerequisiteStatus.fine;
	}

	internal static Dictionary<string, NGenWrapper<bool>> PopulateRibbonCommands()
	{
		Dictionary<string, NGenWrapper<bool>> dictionary = new Dictionary<string, NGenWrapper<bool>>();
		dictionary.Add("SSSvcNewApplication", true);
		dictionary.Add("SSSvcDeleteApplication", true);
		dictionary.Add("SSSvcEditApplication", true);
		dictionary.Add("SSSvcChangeKey", true);
		dictionary.Add("SSSvcRefreshKey", true);
		dictionary.Add("SSSvcSetCredentials", true);
		dictionary.Add("SSSvcSetPermissions", true);
		dictionary.Add("SSSvcAdminTab", true);
		dictionary.Add("SSSvcManageApplications", true);
		dictionary.Add("SSSvcManageKey", true);
		dictionary.Add("SSSvcManageCredentials", true);
		dictionary.Add("SSSvcManagePermissions", true);
		return dictionary;
	}

	internal static void InitializeRibbon(SPRibbon ribbon, Page currentPage)
	{
		if (ribbon == null)
		{
			throw new ArgumentNullException("ribbon");
		}
		if (currentPage == null)
		{
			throw new ArgumentNullException("currentPage");
		}
		ribbon.CommandUIVisible = true;
		ribbon.MakeTabAvailable("Ribbon.Read");
		ribbon.MakeTabAvailable("Ribbon.SSSvcAdmin");
		ribbon.InitialTabId = "Ribbon.SSSvcAdmin";
		ribbon.Minimized = false;
		ScriptLink.RegisterScriptAfterUI(currentPage, "SP.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(currentPage, "SP.Runtime.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(currentPage, "CUI.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(currentPage, "SP.Ribbon.js", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(currentPage, "SP.UI.SSSvcAdminPages.js", localizable: false, defer: true);
		string script = "\r\n                <script type=\"text/javascript\">\r\n                //<![CDATA[\r\n                    function _initSSSvcAdmin()\r\n                    {{                        \r\n                        SP.UI.SSSvcAdminPages.SSSvcAdminPageComponent.registerWithPageManager();\r\n                    }}\r\n                    ExecuteOrDelayUntilScriptLoaded(_initSSSvcAdmin, \"SP.UI.SSSvcAdminPages.js\");\r\n                //]]>\r\n                </script>";
		currentPage.ClientScript.RegisterClientScriptBlock(typeof(SPRibbon), "Initialize", script, addScriptTags: false);
	}

	internal static void SetRibbonClientData(Page currentPage, Dictionary<string, NGenWrapper<bool>> ribbonCommandsForSSSvc, bool IsPartitioned, string serviceAppId)
	{
		if (ribbonCommandsForSSSvc == null)
		{
			throw new ArgumentNullException("ribbonCommandsForSSSvc");
		}
		if (currentPage == null)
		{
			throw new ArgumentNullException("currentPage");
		}
		StringBuilder stringBuilder = new StringBuilder("var SSSvcRibbonEnable = new Array(" + ribbonCommandsForSSSvc.Count + "); \r\n                      var SSSvcRibbonUrl = new Array(" + ribbonCommandsForSSSvc.Count + ");");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcNewApplication']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcNewApplication"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcDeleteApplication']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcDeleteApplication"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcEditApplication']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcEditApplication"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcChangeKey']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcChangeKey"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcRefreshKey']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcRefreshKey"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcSetCredentials']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcSetCredentials"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcSetPermissions']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcSetPermissions"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcAdminTab']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcAdminTab"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcManageApplications']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcManageApplications"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcManageKey']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcManageKey"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcManageCredentials']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcManageCredentials"]) + ";");
		stringBuilder.Append("SSSvcRibbonEnable['SSSvcManagePermissions']=" + ConvertBoolToStringForJavascript(ribbonCommandsForSSSvc["SSSvcManagePermissions"]) + ";");
		stringBuilder.Append("SSSvcRibbonUrl['SSSvcNewApplication']='");
		if (IsPartitioned)
		{
			stringBuilder.Append("TA_ManageTargetApplication.aspx");
		}
		else
		{
			stringBuilder.Append("ManageTargetApplicationInstance.aspx?scenarioid=managetargetapp&AppId=");
			stringBuilder.Append(serviceAppId);
		}
		stringBuilder.Append("';");
		currentPage.ClientScript.RegisterStartupScript(typeof(SPRibbon), "sssvcribbon", stringBuilder.ToString(), addScriptTags: true);
	}

	internal static List<TargetApplicationField> ConstructCredentialFields(DataTable fieldTable)
	{
		List<TargetApplicationField> list = new List<TargetApplicationField>();
		Type typeFromHandle = typeof(SecureStoreCredentialType);
		try
		{
			foreach (DataRow row in fieldTable.Rows)
			{
				SecureStoreCredentialType credentialType = (SecureStoreCredentialType)Enum.Parse(typeFromHandle, (string)row["Type"]);
				TargetApplicationField item = new TargetApplicationField((string)row["Name"], (bool)row["IsMasked"], credentialType);
				list.Add(item);
			}
			return list;
		}
		catch (FormatException)
		{
			return null;
		}
	}

	internal static string ConvertApplicationTypeToLocString(TargetApplicationType type)
	{
		string result = string.Empty;
		switch (type)
		{
		case TargetApplicationType.Group:
			result = Resources.ResourceManager.GetString("SSSAdmin_GroupType");
			break;
		case TargetApplicationType.RestrictedGroup:
			result = Resources.ResourceManager.GetString("SSSAdmin_GroupRestrictedType");
			break;
		case TargetApplicationType.GroupWithTicketing:
			result = Resources.ResourceManager.GetString("SSSAdmin_GroupTicketType");
			break;
		case TargetApplicationType.Individual:
			result = Resources.ResourceManager.GetString("SSSAdmin_IndividualType");
			break;
		case TargetApplicationType.RestrictedIndividual:
			result = Resources.ResourceManager.GetString("SSSAdmin_IndividualRestrictedType");
			break;
		case TargetApplicationType.IndividualWithTicketing:
			result = Resources.ResourceManager.GetString("SSSAdmin_IndividualTicketType");
			break;
		}
		return result;
	}

	internal static DataTable ConstructFieldTable()
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add("Name", typeof(string));
		dataTable.Columns.Add("IsMasked", typeof(bool));
		dataTable.Columns.Add("Type", typeof(string));
		dataTable.Columns.Add("textBoxID", typeof(string));
		dataTable.Columns.Add("checkBoxID", typeof(string));
		dataTable.Columns.Add("selectControlID", typeof(string));
		dataTable.Columns.Add("ID", typeof(string));
		return dataTable;
	}

	internal static DataTable RenderBlankRows(int rowNumber)
	{
		DataTable dataTable = ConstructFieldTable();
		for (int i = 0; i < rowNumber; i++)
		{
			DataRow dataRow = dataTable.NewRow();
			dataRow["Name"] = string.Empty;
			dataRow["IsMasked"] = false;
			dataRow["textBoxID"] = "FieldName" + i;
			dataRow["checkBoxID"] = "IsMasked" + i;
			dataRow["ID"] = i;
			dataTable.Rows.Add(dataRow);
		}
		return dataTable;
	}

	internal static SecureStoreServiceApplicationProxy GetApplicationProxyByName(string ServiceAppProxyId, out string errorMessage)
	{
		if (string.IsNullOrEmpty(ServiceAppProxyId))
		{
			throw new ArgumentNullException("ServiceAppProxyId");
		}
		errorMessage = string.Empty;
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "The farm is unavailable.");
			errorMessage = Resources.ResourceManager.GetString("SSSAdmin_FarmObjectNotAvailable", CultureInfo.CurrentUICulture);
			return null;
		}
		SecureStoreServiceProxy value = local.Services.GetValue<SecureStoreServiceProxy>();
		if (null == value)
		{
			errorMessage = Resources.ResourceManager.GetString("SSSAdmin_SecureStoreServiceNotInstalled", CultureInfo.CurrentUICulture);
			return null;
		}
		SecureStoreServiceApplicationProxy value2 = value.ApplicationProxies.GetValue<SecureStoreServiceApplicationProxy>(ServiceAppProxyId);
		if (null == value2)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "SecureStoreServiceApplicationProxy {0} is not found.", new object[1] { ServiceAppProxyId }));
			errorMessage = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_ProxyNotFound", CultureInfo.CurrentUICulture), new object[1] { ServiceAppProxyId }));
		}
		return value2;
	}

	internal static SecureStoreCredential CreateCredential(string credVal, SecureStoreCredentialType credType)
	{
		SecureString credential = SecureStringHelper.MakeSecureString(credVal);
		return new SecureStoreCredential(credential, credType);
	}

	internal static Microsoft.Office.SecureStoreService.Server.SecureStoreService CheckSecureStoreServiceContext(out string errorMessage)
	{
		errorMessage = string.Empty;
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "The farm is unavailable.");
			errorMessage = Resources.ResourceManager.GetString("SSSAdmin_FarmObjectNotAvailable", CultureInfo.CurrentUICulture);
			return null;
		}
		Microsoft.Office.SecureStoreService.Server.SecureStoreService value = local.Services.GetValue<Microsoft.Office.SecureStoreService.Server.SecureStoreService>();
		if (null == value)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "SecureStoreService is not installed");
			errorMessage = Resources.ResourceManager.GetString("SSSAdmin_SecureStoreServiceNotInstalled", CultureInfo.CurrentUICulture);
			return null;
		}
		return value;
	}

	internal static bool IsIndividualType(TargetApplicationType appType)
	{
		if (appType != TargetApplicationType.Individual && appType != TargetApplicationType.RestrictedIndividual)
		{
			return appType == TargetApplicationType.IndividualWithTicketing;
		}
		return true;
	}

	internal static bool IsTicketingType(TargetApplicationType appType)
	{
		if (appType != TargetApplicationType.IndividualWithTicketing)
		{
			return appType == TargetApplicationType.GroupWithTicketing;
		}
		return true;
	}

	internal static Microsoft.Office.SecureStoreService.Server.SecureStoreService GetService()
	{
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			return null;
		}
		return local.Services.GetValue<Microsoft.Office.SecureStoreService.Server.SecureStoreService>();
	}

	internal static bool ValidateStringParameter(ref string para)
	{
		if (string.IsNullOrEmpty(para))
		{
			return false;
		}
		if (para.Trim().Length == 0)
		{
			return false;
		}
		para = para.Trim();
		return true;
	}

	internal static string[] SplitStringUsingComma(string source, StringSplitOptions option)
	{
		return source.Split(new char[1] { ',' }, option);
	}

	internal static OneTargetApplicationType GetApplicationTypeForUI(TargetApplicationType appType)
	{
		return appType switch
		{
			TargetApplicationType.IndividualWithTicketing => new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_IndividualTicketType", CultureInfo.CurrentUICulture), TargetApplicationType.IndividualWithTicketing), 
			TargetApplicationType.RestrictedIndividual => new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_IndividualRestrictedType", CultureInfo.CurrentUICulture), TargetApplicationType.RestrictedIndividual), 
			TargetApplicationType.Individual => new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_IndividualType", CultureInfo.CurrentUICulture), TargetApplicationType.Individual), 
			TargetApplicationType.GroupWithTicketing => new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_GroupTicketType", CultureInfo.CurrentUICulture), TargetApplicationType.GroupWithTicketing), 
			TargetApplicationType.RestrictedGroup => new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_GroupRestrictedType", CultureInfo.CurrentUICulture), TargetApplicationType.RestrictedGroup), 
			TargetApplicationType.Group => new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_GroupType", CultureInfo.CurrentUICulture), TargetApplicationType.Group), 
			_ => null, 
		};
	}

	internal static void ULSLogNoContext(object item, string method)
	{
		string output = string.Format(CultureInfo.InvariantCulture, "No context found in {0}.{1}", new object[2]
		{
			item.GetType().Name,
			method
		});
		ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, output);
	}

	internal static void ScenarioIdErrorHandler(object item, string method)
	{
		ULSLogNoContext(item, method);
		throw new SPException(Resources.ResourceManager.GetString("SSSAdmin_RequireScenarioId", CultureInfo.CurrentUICulture));
	}

	internal static string ConvertBoolToStringForJavascript(bool value)
	{
		if (value)
		{
			return "true";
		}
		return "false";
	}

	internal static bool CheckAtLeastOneServiceInstanceRunning()
	{
		bool result = false;
		SPFarm local = SPFarm.Local;
		if (null != local)
		{
			foreach (SPServer server in local.Servers)
			{
				if (server.ServiceInstances.GetValue<SecureStoreServiceInstance>() != null && server.ServiceInstances.GetValue<SecureStoreServiceInstance>().Status == SPObjectStatus.Online)
				{
					result = true;
					break;
				}
			}
		}
		return result;
	}

	internal static bool IsDefaultCredentialPage(Uri pageUrl, string targetAppId)
	{
		if (null == pageUrl)
		{
			throw new ArgumentNullException("pageUrl");
		}
		if (string.IsNullOrEmpty(targetAppId))
		{
			throw new ArgumentNullException("targetAppId");
		}
		try
		{
			Uri uri = GenerateDefaultCredentialPageUrl(targetAppId);
			return uri.Equals(pageUrl);
		}
		catch (UriFormatException)
		{
			return false;
		}
	}

	internal static Uri GenerateDefaultCredentialPageUrl(string targetAppId)
	{
		return new Uri(string.Format(CultureInfo.InvariantCulture, "/_layouts/SecureStoreSetCredentials.aspx?TargetAppId={0}", new object[1] { SPHttpUtility.UrlKeyValueEncode(targetAppId) }), UriKind.Relative);
	}

	[Conditional("DEBUG")]
	internal static void Enter(object item, string method)
	{
		string output = "Entering " + item.GetType().Name + "." + method;
		ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Verbose, output);
	}

	[Conditional("DEBUG")]
	internal static void Leave(object item, string method)
	{
		string output = "Leaving " + item.GetType().Name + "." + method;
		ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Verbose, output);
	}
}
