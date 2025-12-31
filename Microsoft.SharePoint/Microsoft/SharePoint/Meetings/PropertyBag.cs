using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Meetings;

/// <summary>Represents a property bag and is responsible for rendering the Modify This Workspace link on the Meeting Workspace site. It also returns some global variables that are needed for scripting on the site.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[NonVisualControl]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PropertyBag : Control, IDesignTimeHtmlProvider
{
	private string _linkText = WebPartPageResource.GetString("MtgModifyWorkspace");

	private string _attributeString = string.Empty;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Meetings.PropertyBag" /> class. It sets the prerender function handler.</summary>
	public PropertyBag()
	{
		base.PreRender += HandlePreRender;
	}

	internal void AddToAttributeString(string attribute, string value)
	{
		_attributeString = SPMenuCollection.AddAttributeToString(_attributeString, attribute, value);
	}

	private void HandlePreRender(object sender, EventArgs e)
	{
		SPWeb contextWeb = SPControl.GetContextWeb(Context);
		if (SPMeeting.IsMeetingWorkspaceWeb(contextWeb))
		{
			ScriptBuilder scriptBuilder = new ScriptBuilder(includeScriptTags: false);
			string webRelativeUrlFromUrl = contextWeb.GetWebRelativeUrlFromUrl(SPGlobal.GetVTIRequestUrl(Page.Request, contextWeb.Request).ToString(), includeQueryString: false, canonicalizeUrl: false);
			scriptBuilder.AddVariable("g_pageUrl", "\"" + SPHttpUtility.UrlPathEncode(MtgUtility.GetServerRelativeUrl(contextWeb) + webRelativeUrlFromUrl, allowHashParameter: true) + "\"");
			scriptBuilder.AddVariable("g_webUrl", "\"" + SPHttpUtility.UrlPathEncode(contextWeb.ServerRelativeUrl, allowHashParameter: true) + "\"");
			scriptBuilder.AddVariable("g_instanceId", "\"" + contextWeb.MeetingInformation.InstanceId + "\"");
			scriptBuilder.AddVariable("g_meetingCount", "\"" + contextWeb.MeetingCount + "\"");
			SPList homepageLib = MtgUtility.GetHomepageLib(contextWeb);
			if (homepageLib != null)
			{
				Utility.SplitUrl(webRelativeUrlFromUrl, out var dirName, out var _);
				bool flag = !SPUtility.StsCompareStrings(dirName, contextWeb.MeetingInformation.MakeInstanceFolder(homepageLib.RootFolder.Url));
				scriptBuilder.AddVariable("g_fPageGlobal", flag ? "1" : "0");
				string text = MtgUtility.GetServerRelativeUrl(contextWeb).Substring(1) + homepageLib.RootFolder.Url;
				string strSubFolder = contextWeb.MeetingInformation.MakeInstanceFolder(text);
				SPFolder rootFolder = homepageLib.RootFolder;
				SPListItemCollection allPages = MtgUtility.GetAllPages(homepageLib, rootFolder, text, strSubFolder);
				scriptBuilder.AddVariable("g_meetingPagesCount", "\"" + allPages.Count + "\"");
			}
			SPPageContentManager.RegisterClientScriptBlock(Page, typeof(PropertyBag), "Mtg_MeetingsPropertyBag", scriptBuilder.ScriptText);
		}
	}

	/// <summary>Renders the Modify This Workspace link as static text without the hyperlink and drop-down behavior. This method is used when viewing the page in Microsoft FrontPage.</summary>
	/// <returns>A string that represents the static text for the Modify This Workspace link. </returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public string GetDesignTimeHtml()
	{
		return "<span />";
	}
}
