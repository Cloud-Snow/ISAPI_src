using System;
using System.Collections.Generic;
using System.Configuration;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Extended.Administration.Common;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Extended.Administration.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ExtendedSearchCentralAdminPageBase : GlobalAdminPageBase
{
	private string _searchApplicationName;

	private Guid _searchApplicationId;

	internal static string NtscScriptKey = "__SearchApplicationNtscWorkaround";

	public Guid SearchApplicationId => _searchApplicationId;

	public string SearchApplicationName => _searchApplicationName;

	public bool IsSearchApplicationValid => !_searchApplicationId.Equals(Guid.Empty);

	protected override bool AccessibleByDelegatedAdminGroup => true;

	public ExtendedSearchCentralAdminPageBase()
	{
		base.Init += SearchAdminCanaryValidate;
		base.Error += ErrorHandler;
		_searchApplicationId = GetSearchApplicationId(HttpContext.Current.Request);
		_searchApplicationName = GetFastSearchApplicaitonName(_searchApplicationId);
	}

	internal void ErrorHandler(object sender, EventArgs e)
	{
		Exception lastError = base.Server.GetLastError();
		Exception ex = lastError;
		while (ex.InnerException != null)
		{
			ex = ex.InnerException;
		}
	}

	protected static void HandleConfigurationErrors(Exception ex)
	{
		if (ex != null)
		{
			ULS.SendTraceTag(1731492201u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Failed to connect to FAST backend. Exception Message: {0}   Stacktrace: {1}", ex.Message, ex.ToString());
			ReportError(Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.ADMINOM_EXCEPTION_MESSAGE);
		}
	}

	protected static void ReportError(string message)
	{
		SPUtility.TransferToErrorPage(message);
	}

	internal void SearchAdminCanaryValidate(object sender, EventArgs e)
	{
		if (Page.IsPostBack)
		{
			SearchAdminCanaryValidate(fHasWriteOperations: true);
		}
	}

	internal static void SearchAdminCanaryValidate(bool fHasWriteOperations)
	{
		if (fHasWriteOperations)
		{
			SPUtility.ValidateFormDigest();
		}
	}

	protected static bool IsSspAdministrationSite(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return true;
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdmin(GetCurrentSearchApplication(cached: false));
		if (!Page.ClientScript.IsClientScriptBlockRegistered(NtscScriptKey))
		{
			Page.ClientScript.RegisterClientScriptBlock(GetType(), NtscScriptKey, GetNtscJavaScript());
		}
	}

	internal static string GetNtscJavaScript()
	{
		StringBuilder stringBuilder = new StringBuilder(512);
		stringBuilder.Append("   \r\n            <script language='javascript'>\r\n                // force webform_initcallback to be called during page load time\r\n                if (typeof(firstCalled) != 'undefined')\r\n                    firstCalled = false;\r\n                var browser=navigator.appName;\r\n                if(browser == \"Netscape\")\r\n                { \r\n                    HTMLElement.prototype.click = function() \r\n                    { \r\n                        var evt = this.ownerDocument.createEvent('MouseEvents'); \r\n                        evt.initMouseEvent('click', true, true, \r\n                            this.ownerDocument.defaultView, 1, 0, 0, 0, 0, false, false, false, \r\n                            false, 0, null); \r\n                        this.dispatchEvent(evt); \r\n                    } \r\n                }\r\n            </script>");
		return stringBuilder.ToString();
	}

	protected override void OnLoad(EventArgs e)
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidatePremiumSKU();
		ValidateSSA();
		base.OnLoad(e);
	}

	protected string CreatePopUpAndRemoveJS()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(string.Concat("\r\n            var lbUrl ;\r\n            var txtHidden;\r\n            var varParams ;\r\n            var url;\r\n            var separator = ';' ;\r\n            function OpenWindow(lbId,txtId,urlKeyValue) \r\n            {\r\n                lbUrl = document.getElementById(lbId);\r\n                txtHidden = document.getElementById(txtId);\r\n                varParams = lbUrl;\r\n                var mWidth='600';                           //Width of popup window\r\n                var mHeight='500';                          //Height of popup window\r\n                url = 'CentralAdminPopUpSelector.aspx?appid=", _searchApplicationId, "&' + urlKeyValue + '&j=' + "));
		stringBuilder.Append(DateTime.UtcNow.Millisecond);
		stringBuilder.Append(";\r\n                var dialogOptions = {width:mWidth, height:mHeight};\r\n                SP.SOD.executeFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog.showModalDialog', function() { SP.UI.ModalDialog.commonModalDialogOpen(url,dialogOptions,AddMappingsCallback,varParams); });\r\n            }\r\n\r\n            function AddMappingsCallback(dialogResult,arrSel)\r\n            {\r\n\r\n                if ((arrSel == undefined) || (arrSel == null))\r\n                {\r\n                    return ;\r\n                }\r\n\r\n                if ((lbUrl != undefined) && (lbUrl != null))\r\n                {\r\n                    for(var i=lbUrl.options.length-1; i>=0; i--)\r\n                    {\r\n                       lbUrl.remove(i);\r\n                    }\r\n                    txtHidden.value = '';                   \r\n                    for(var i=0 ;i < arrSel.length ; i++)\r\n                    {\r\n                       var found = false ;\r\n                        for (var j=0 ; j<lbUrl.length; j++)\r\n                        {\r\n                           if ((lbUrl.options[j].text == arrSel[i].text) && (lbUrl.options[j].value == arrSel[i].value))\r\n                           {\r\n                               found = true ;\r\n                               break ; \r\n                           }\r\n                        }\r\n                       if (found == false)\r\n                       {\r\n                            lbUrl.length = (lbUrl.length+1) ;\r\n                            lbUrl.options[lbUrl.length-1].text = arrSel[i].text   ;  \r\n                            lbUrl.options[lbUrl.length-1].value = arrSel[i].value ; \r\n                            lbUrl.options[lbUrl.length-1].selected = false;  \r\n                            if (txtHidden.value.length >0)\r\n                                txtHidden.value += separator ;\r\n                            txtHidden.value += arrSel[i].value ; \r\n                        } \r\n                    } \r\n                }\r\n                \r\n            }\r\n            function RemoveItems(lbId,txtId)\r\n            {                                     \r\n                var lbMain = document.getElementById(lbId);\r\n                var txtHidden = document.getElementById(txtId);\r\n                if ((lbMain == undefined) || (lbMain == null) || (txtHidden == undefined) || (txtHidden == null))\r\n                {\r\n                    return ;\r\n                }                    \r\n                for(var i=lbMain.options.length-1;i>=0;i--)\r\n                {\r\n                    if(lbMain.options[i].selected)\r\n                    {\r\n                        var tmpHdn = txtHidden.value + separator ;                        \r\n                        txtHidden.value = tmpHdn.replace(lbMain.options[i].value+ separator, '');                         \r\n                        txtHidden.value = txtHidden.value.replace(/^[;]+/, ''); \r\n                        txtHidden.value = txtHidden.value.replace(/[;]+$/, '');\r\n                        txtHidden.value = txtHidden.value.replace(/;;/, ';');\r\n                        lbMain.remove(i);\r\n                    }\r\n                }\r\n            }");
		return stringBuilder.ToString();
	}

	internal static bool ISFastSearchServiceApplication(SearchServiceApplication serviceApp)
	{
		if (serviceApp == null)
		{
			return false;
		}
		if (serviceApp.Properties.ContainsKey(Microsoft.Office.Server.Search.Administration.FastServiceApplicationPropertiesHelper.GetPropertyString(FastServiceApplicationProperties.FASTSearchAdminServiceLocation)))
		{
			return true;
		}
		return false;
	}

	internal static Guid GetSearchApplicationId(HttpRequest request)
	{
		Guid result = Guid.Empty;
		if (!string.IsNullOrEmpty(request.QueryString[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.QS_SERVICE_APPLICATION_ID]))
		{
			try
			{
				result = new Guid(request.QueryString[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.QS_SERVICE_APPLICATION_ID]);
			}
			catch (FormatException)
			{
				result = Guid.Empty;
			}
		}
		return result;
	}

	protected SearchServiceApplication GetCurrentSearchApplication(bool cached)
	{
		Guid searchApplicationId = SearchApplicationId;
		if (searchApplicationId == Guid.Empty)
		{
			return null;
		}
		SearchServiceApplication searchServiceApplication = SearchService.Service.SearchApplications.GetValue<SearchServiceApplication>(searchApplicationId);
		if (searchServiceApplication != null && !cached)
		{
			searchServiceApplication = searchServiceApplication.Clone() as SearchServiceApplication;
		}
		return searchServiceApplication;
	}

	public string GetSearchApplicaitonPageLink(string page)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(page).Append("?").Append(Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.QS_SERVICE_APPLICATION_ID)
			.Append("=")
			.Append(_searchApplicationId);
		return stringBuilder.ToString();
	}

	private static string GetFastSearchApplicaitonName(Guid appGuid)
	{
		string result = "";
		if (appGuid.Equals(Guid.Empty))
		{
			return string.Empty;
		}
		foreach (SearchServiceApplication searchApplication in SearchService.Service.SearchApplications)
		{
			if (FSMasterJobDefinition.ISFastSearchServiceApplication(searchApplication) && searchApplication.Id == appGuid && !appGuid.Equals(Guid.Empty))
			{
				result = searchApplication.Name;
				break;
			}
		}
		return result;
	}

	private void ValidateSSA()
	{
		if (IsSearchApplicationValid)
		{
			if (!Regex.IsMatch(SPHttpUtility.UrlKeyValueDecode(base.Request.QueryString[Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.QS_SERVICE_APPLICATION_ID]), Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.ALPHANUMERIC_REGEX, RegexOptions.None))
			{
				ReportError(SPHttpUtility.NoEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Invalid_Alpha_Text)));
			}
		}
		else
		{
			ReportError(SPHttpUtility.NoEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_SSA_Query_Praram_Invalid)));
		}
	}

	public void ChangeBreadCrumbProvider()
	{
		if (Page.Master.FindControl("placeholdertitlebreadcrumb") != null)
		{
			SiteMapPath siteMapPath = (SiteMapPath)Page.Master.FindControl("placeholdertitlebreadcrumb").Controls[1];
			siteMapPath.SiteMapProvider = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.EXTENDED_SEARCH_SITEMAP_PROVIDER;
		}
	}

	protected List<AdminListToolBar> CreateToolBar(string defaultAddTitle, string defaultAddNavigateLink, string defaultRefreshLink)
	{
		List<AdminListToolBar> list = new List<AdminListToolBar>();
		if (!string.IsNullOrEmpty(defaultAddNavigateLink))
		{
			list.Add(new AdminListToolBar(defaultAddTitle, defaultAddNavigateLink, images.AddNew));
		}
		if (!string.IsNullOrEmpty(defaultRefreshLink))
		{
			if (!string.IsNullOrEmpty(Page.Request["__EVENTARGUMENT"]) && Page.Request["__EVENTARGUMENT"].Contains("start"))
			{
				list.Add(new AdminListToolBar(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Refresh), "javascript:__doPostBack('__Page','" + SPHttpUtility.EcmaScriptStringLiteralEncode(Page.Request["__EVENTARGUMENT"]) + "');", images.Refresh));
			}
			else
			{
				list.Add(new AdminListToolBar(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Refresh), "javascript:__doPostBack('__Page','start=0');", images.Refresh));
			}
		}
		return list;
	}

	protected static void HandleAdminOMExceptionIfAny(Exception ex)
	{
		if (ex == null)
		{
			return;
		}
		AdminException ex2 = ex as AdminException;
		if (ex2 == null && ex.InnerException != null)
		{
			ex2 = ex.InnerException as AdminException;
		}
		if (ex2 != null)
		{
			if (ex2.ErrorCode != null && (ex2.ErrorCode.Equals("e103", StringComparison.OrdinalIgnoreCase) || ex2.ErrorCode.Equals("e105", StringComparison.OrdinalIgnoreCase) || ex2.ErrorCode.Equals("e106", StringComparison.OrdinalIgnoreCase) || ex2.ErrorCode.Equals("e107", StringComparison.OrdinalIgnoreCase) || ex2.ErrorCode.Equals("e109", StringComparison.OrdinalIgnoreCase) || ex2.ErrorCode.Equals("e711", StringComparison.OrdinalIgnoreCase)))
			{
				ULS.SendTraceTag(1731492202u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Admin OM Exception ocurred. Message: {0} , Error Code:{1}, Stacktrace:{2}", ex2.Message, ex2.ErrorCode, ex2.ToString());
			}
			else
			{
				ULS.SendExceptionTag(1731492203u, ULSCat.msoulscat_SEARCH_Admin, ex2, "Admin OM Exception");
			}
			ReportError(Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.ADMINOM_EXCEPTION_MESSAGE);
		}
		else if (ex is ConfigurationErrorsException)
		{
			ULS.SendTraceTag(1731492204u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Admin OM Exception ocurred. Message: {0} ,  Stacktrace:{2}", ex.Message, ex.ToString());
			ReportError(Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.ADMINOM_EXCEPTION_MESSAGE);
		}
	}
}
