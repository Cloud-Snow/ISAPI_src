using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.RecordsManagement.Controls;

[MdsCompliant(IsCompliant = true)]
public sealed class DeclareRecordAction : WebControl, IPostBackEventHandler
{
	[DataContract]
	internal class JsonDeclareRecord
	{
		[DataMember]
		internal string declareRecordFn;

		[DataMember]
		internal string pbFn;

		[DataMember]
		internal bool iprList;

		[DataMember]
		internal bool userHasRights;

		[DataMember]
		internal bool isRecord;
	}

	internal const string DeclareRecordFieldId = "_DeclareRecordArgument";

	private const string DeclareRecordPostBackEventArgument = "declareRecordNow";

	private string declareRecordResultMessage;

	internal JsonDeclareRecord declareRecord;

	internal bool shouldRegisterClientData;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		Page.PreRenderComplete += Page_PreRenderComplete;
	}

	private void Page_PreRenderComplete(object sender, EventArgs e)
	{
		if (shouldRegisterClientData)
		{
			RegisterClientData();
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void RaisePostBackEvent(string eventArgument)
	{
		if (eventArgument == "declareRecordNow")
		{
			if (!SPUtility.ValidateFormDigest())
			{
				throw new SPException(Utility.GetWebPageResxResourceString("dlcpolicy", "ErrorSecurityValidationFailed"));
			}
			string itemStr = Page.Request.Form["_DeclareRecordArgument"];
			try
			{
				Records.BulkDeclareItemsAsRecords(itemStr, SPContext.Current.List, SPContext.Current.Web.CurrentUser, SPContext.Current.Site.RootWeb);
				declareRecordResultMessage = null;
				Uri currentUri = CommonUtilities.CurrentUri;
				string url = Uri.UnescapeDataString(currentUri.GetLeftPart(UriPartial.Path));
				string queryString = (string.IsNullOrEmpty(currentUri.Query) ? string.Empty : currentUri.Query.TrimStart('?'));
				SPUtility.Redirect(url, SPRedirectFlags.Default, HttpContext.Current, queryString);
			}
			catch (ItemCannotBeDeclaredUndeclaredRecordException ex)
			{
				ULS.SendTraceTag(1700881461u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "BulkDeclareItemsAsRecords: Failed to declare some items.  Arguments: {0}, Exception message: {1}", eventArgument, ex.Message);
				declareRecordResultMessage = ex.Message;
			}
		}
	}

	internal string DeclareRecordPostBack()
	{
		return Page.ClientScript.GetPostBackEventReference(this, "declareRecordNow");
	}

	public void RegisterClientData()
	{
		declareRecord.declareRecordFn = "DeclareSelectedItems()";
		declareRecord.pbFn = DeclareRecordPostBack();
		declareRecord.OutputJson(Page, "declareRecord");
		SPPageContentManager.RegisterHiddenField(Page, "_DeclareRecordArgument", "");
		if (declareRecordResultMessage != null)
		{
			string script = string.Format(CultureInfo.CurrentUICulture, "alert('{0}');\n", new object[1] { SPHttpUtility.EcmaScriptStringLiteralEncode(declareRecordResultMessage) });
			SPPageContentManager.RegisterStartupScript(Page, typeof(DeclareRecordAction), "DeclareRecordResultAlert", script);
		}
	}

	internal static JsonDeclareRecord GetDeclareRecordInfo()
	{
		JsonDeclareRecord declareRecord = new JsonDeclareRecord();
		declareRecord.iprList = false;
		declareRecord.userHasRights = false;
		MonitoredScopeWrapper.RunWithMonitoredScope("JsonUndeclareRecord.GetDeclareRecordInfo", 4, delegate
		{
			SPList list = SPContext.Current.List;
			if (list != null)
			{
				ICachedArea rootArea = CacheManagerFactory.GetManagerForContextSite().ObjectFactory.RootArea;
				ICachedList cachedList = CommonUtilities.GetCachedList(SPContext.Current.Web, SPContext.Current.ListId);
				if (list != null)
				{
					declareRecord.iprList = Records.GetCachedAllowManualRecordDeclarationSetting(cachedList, rootArea.Properties);
					if (declareRecord.iprList)
					{
						declareRecord.userHasRights = Records.CachedDoesUserHavePermissionsToDeclare(list, rootArea.Properties);
					}
				}
			}
		});
		return declareRecord;
	}
}
