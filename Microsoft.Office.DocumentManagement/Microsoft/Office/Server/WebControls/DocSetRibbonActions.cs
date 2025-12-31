using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DocSetRibbonActions : DocSetControl, IPostBackEventHandler
{
	[DataContract]
	internal class JsonDocSetHomePageData
	{
		[DataMember]
		internal bool bCreateVersion;

		[DataMember]
		internal bool bVersionHistory;

		[DataMember]
		internal bool bDeletePermissions;

		[DataMember]
		internal bool bEditPropertiesPermissions;

		[DataMember]
		internal bool bEditPermissionsPermissions;

		[DataMember]
		internal bool bWorkflowPermissions;

		[DataMember]
		internal bool bSendToPermissions;

		[DataMember]
		internal bool bManageVideoRenditions;

		[DataMember]
		internal string urlCreateVersion;

		[DataMember]
		internal string urlVersionHistory;

		[DataMember]
		internal string urlWorkflows;

		[DataMember]
		internal string urlManageVideoRenditions;

		[DataMember]
		internal string urlDownloadCopy;

		[DataMember]
		internal string urlSendToRC;

		[DataMember]
		internal string urlWelcomePage;

		[DataMember]
		internal string idDocSet;

		[DataMember]
		internal string urlDocSet;

		[DataMember]
		internal string fnDeleteSet;

		[DataMember]
		internal string pbFnDeleteSet;

		[DataMember]
		internal string DeleteConfirmation;
	}

	private const string DeleteSetPostBackEventArgument = "_DeleteSet";

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.DocSetRibbonActions" /> object.</summary>
	public DocSetRibbonActions()
	{
	}

	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (SPContext.Current.Web.UIVersion >= 4)
		{
			RegisterClientData();
		}
	}

	/// <param name="eventArgument"></param>
	public void RaisePostBackEvent(string eventArgument)
	{
		if (eventArgument == "_DeleteSet" && base.DocumentSetItem != null && base.DocumentSetFolder != null)
		{
			SPFolder parentFolder = base.DocumentSetFolder.ParentFolder;
			string serverRelativeUrl = parentFolder.ServerRelativeUrl;
			base.DocumentSetItem.Recycle();
			SPUtility.Redirect(serverRelativeUrl, SPRedirectFlags.Static, Context);
		}
	}

	internal string DeleteSetPostBack()
	{
		return Page.ClientScript.GetPostBackEventReference(this, "_DeleteSet");
	}

	private static bool ShouldManageVideoRenditionsEnabled(SPListItem listItem)
	{
		bool result = false;
		if (listItem != null && listItem.ContentTypeId.IsChildOf(DlcContentTypeIds.VideoSet))
		{
			string urlFieldValue = CommonUtilities.GetUrlFieldValue(listItem, FieldId.VideoSetDefaultEncoding);
			result = !string.IsNullOrEmpty(urlFieldValue) & listItem.DoesUserHavePermissions(SPBasePermissions.EditListItems) & listItem.DoesUserHavePermissions(SPBasePermissions.AddListItems);
		}
		return result;
	}

	public void RegisterClientData()
	{
		string text = "/" + SPUtility.ContextLayoutsFolder + "/";
		JsonDocSetHomePageData jsonDocSetHomePageData = new JsonDocSetHomePageData();
		string text2 = base.DocumentSetItem.ID.ToString(CultureInfo.InvariantCulture);
		jsonDocSetHomePageData.bCreateVersion = base.DocumentSetParentList.EnableVersioning & base.DocumentSetItem.DoesUserHavePermissions(SPBasePermissions.EditListItems);
		jsonDocSetHomePageData.bVersionHistory = base.DocumentSetParentList.EnableVersioning & base.DocumentSetItem.DoesUserHavePermissions(SPBasePermissions.ViewListItems);
		jsonDocSetHomePageData.bEditPropertiesPermissions = base.DocumentSetItem.DoesUserHavePermissions(SPBasePermissions.EditListItems);
		jsonDocSetHomePageData.bEditPermissionsPermissions = base.DocumentSetItem.DoesUserHavePermissions(SPBasePermissions.ManagePermissions);
		jsonDocSetHomePageData.bDeletePermissions = base.DocumentSetItem.DoesUserHavePermissions(SPBasePermissions.DeleteListItems);
		jsonDocSetHomePageData.bManageVideoRenditions = ShouldManageVideoRenditionsEnabled(base.DocumentSetItem);
		jsonDocSetHomePageData.bWorkflowPermissions = true;
		jsonDocSetHomePageData.bSendToPermissions = true;
		string baseUrlPath = SPHttpUtility.EcmaScriptStringLiteralEncode(SPContext.Current.Web.Url);
		string text3 = "?List=" + base.DocumentSetParentList.ID.ToString("B") + "&ID=" + text2 + "&" + SPHttpUtility.UrlKeyValueEncode("Source", CommonUtility.CurrentUri.ToString());
		string urlCreateVersion = "SP.UI.ModalDialog.ShowPopupDialog(\"" + SPUrlUtility.CombineUrl(baseUrlPath, text + "CreateDocSetVersion.aspx") + text3 + "\");";
		jsonDocSetHomePageData.urlCreateVersion = urlCreateVersion;
		string urlVersionHistory = "SP.UI.ModalDialog.ShowPopupDialog(\"" + SPUrlUtility.CombineUrl(baseUrlPath, text + "DocSetVersions.aspx") + text3 + "\");";
		jsonDocSetHomePageData.urlVersionHistory = urlVersionHistory;
		string urlWorkflows = "STSNavigate(\"" + SPUrlUtility.CombineUrl(baseUrlPath, text + "workflow.aspx") + text3 + "\");";
		jsonDocSetHomePageData.urlWorkflows = urlWorkflows;
		jsonDocSetHomePageData.urlManageVideoRenditions = GetManageRenditionsClientCodeNavigation(base.DocumentSetItem, null);
		string urlDownloadCopy = "STSNavigate(\"" + SPUrlUtility.CombineUrl(baseUrlPath, text + "DocSetExport.aspx") + text3 + "\");";
		jsonDocSetHomePageData.urlDownloadCopy = urlDownloadCopy;
		string urlSendToRC = "STSNavigate(\"" + SPUrlUtility.CombineUrl(baseUrlPath, text + "DocSetSend.aspx") + text3 + "\");";
		jsonDocSetHomePageData.urlSendToRC = urlSendToRC;
		jsonDocSetHomePageData.idDocSet = text2;
		jsonDocSetHomePageData.urlDocSet = SPHttpUtility.UrlPathEncode(base.DocumentSetFolder.ServerRelativeUrl, allowHashParameter: true);
		jsonDocSetHomePageData.urlWelcomePage = CommonUtility.CurrentUri.AbsoluteUri;
		jsonDocSetHomePageData.fnDeleteSet = "DeleteSet()";
		jsonDocSetHomePageData.pbFnDeleteSet = DeleteSetPostBack();
		jsonDocSetHomePageData.DeleteConfirmation = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetDeleteConfirmation, CultureInfo.CurrentUICulture);
		CommonUtilities.OutputJson(jsonDocSetHomePageData, Page, "docsetHomePageData");
	}

	internal static string GetManageRenditionsClientCodeNavigation(SPListItem videoSetItem, string sourceQueryParamValue)
	{
		return "STSNavigate(\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(SPUrlUtility.CombineUrl(SPUrlUtility.CombineUrl(SPContext.Current.Web.Url, SPUtility.ContextLayoutsFolder), "managevideorenditions.aspx" + GetQueryParamsForManageVideoRenditions(videoSetItem, sourceQueryParamValue))) + "\");";
	}

	private static string GetQueryParamsForManageVideoRenditions(SPListItem videoSetItem, string sourceQueryParamValue)
	{
		NameValueCollection nameValueCollection = new NameValueCollection();
		nameValueCollection.Add("List", videoSetItem.ParentList.ID.ToString("B"));
		nameValueCollection.Add("ID", videoSetItem.ID.ToString(CultureInfo.InvariantCulture));
		nameValueCollection.Add("FolderCTID", videoSetItem.ContentTypeId.ToString());
		nameValueCollection.Add("RootFolder", videoSetItem.Folder.ServerRelativeUrl);
		if (!string.IsNullOrEmpty(sourceQueryParamValue))
		{
			nameValueCollection.Add("Source", sourceQueryParamValue);
		}
		return CommonUtilities.ToQueryString(nameValueCollection, appendToExistingQueryString: false);
	}
}
