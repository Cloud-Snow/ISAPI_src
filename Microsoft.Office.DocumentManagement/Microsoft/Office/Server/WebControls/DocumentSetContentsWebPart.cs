using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.DocumentManagement.VideoSets;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.WebControls;

[AspNetHostingPermission(SecurityAction.Demand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:DocumentSetContentsWebPart")]
public class DocumentSetContentsWebPart : DocumentSetBaseWebPart, IWebPartPageComponentProvider
{
	private const string VideoPlayerPageView = "VideoPlayerPageView";

	private const string BaseViewID = "1";

	private const string DefaultViewXslLink = "main.xsl";

	private const uint VideoPlayerPageViewRowLimit = 3u;

	private XsltListViewWebPart m_contentsPart;

	public WebPartContextualInfo WebPartContextualInfo
	{
		get
		{
			if (m_contentsPart == null)
			{
				return null;
			}
			WebPartContextualInfo webPartContextualInfo = m_contentsPart.WebPartContextualInfo;
			if (webPartContextualInfo != null)
			{
				webPartContextualInfo.ConvertableToNormalTab = true;
			}
			return webPartContextualInfo;
		}
	}

	/// <param name="writer"></param>
	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (base.DocumentSetFolder == null)
		{
			writer.Write("<div style=\"width:75%\">");
			writer.Write(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSet_ContentsWP_Usage, CultureInfo.CurrentUICulture));
			writer.Write("</div>");
			writer.Write("<br/>");
		}
		base.RenderWebPart(writer);
	}

	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		EnsureChildControls();
		base.OnLoad(e);
	}

	protected override void CreateChildControls()
	{
		if (base.DocumentSetFolder == null)
		{
			return;
		}
		XsltListViewWebPart xsltListViewWebPart = new XsltListViewWebPart();
		xsltListViewWebPart.ID = "idDocSetListViewWebPart";
		SPView sPView = null;
		if (VideoSet.IsVideoSet(base.DocumentSetItem.ContentType.Id))
		{
			try
			{
				sPView = base.DocumentSetParentList.Views["VideoPlayerPageView"];
			}
			catch (ArgumentException)
			{
				AddVideoPlayerPageView();
			}
			xsltListViewWebPart.InplaceSearchEnabled = false;
		}
		if (sPView == null)
		{
			DocumentSetTemplate documentSetTemplate = DocumentSetTemplate.GetDocumentSetTemplate(base.DocumentSetItem.ContentType);
			SPView welcomePageView = documentSetTemplate.WelcomePageView;
			sPView = ((welcomePageView != null) ? welcomePageView : base.DocumentSetParentList.DefaultView);
		}
		xsltListViewWebPart.ViewFlag = "1";
		xsltListViewWebPart.XmlDefinition = sPView.HtmlSchemaXml;
		xsltListViewWebPart.ViewGuid = sPView.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture);
		xsltListViewWebPart.ListDisplayName = base.DocumentSetParentList.Title;
		xsltListViewWebPart.ListUrl = SPUrlUtility.CombineUrl(base.DocumentSetParentList.ParentWeb.ServerRelativeUrl, base.DocumentSetParentList.RootFolder.Url);
		xsltListViewWebPart.DisableViewSelectorMenu = true;
		xsltListViewWebPart.ChromeType = PartChromeType.None;
		Controls.Add(xsltListViewWebPart);
		m_contentsPart = xsltListViewWebPart;
	}

	private void AddVideoPlayerPageView()
	{
		bool isViewCreated = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(base.DocumentSetParentList.ParentWeb.Site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(base.DocumentSetParentList.ParentWeb.ID);
			SPList sPList = sPWeb.Lists[base.DocumentSetParentList.ID];
			SPView sPView = null;
			foreach (SPView view in sPList.Views)
			{
				if (view.BaseViewID.Equals("1", StringComparison.OrdinalIgnoreCase))
				{
					sPView = view;
					break;
				}
			}
			bool allowUnsafeUpdates = sPWeb.AllowUnsafeUpdates;
			try
			{
				sPWeb.AllowUnsafeUpdates = true;
				sPView = ((sPView != null) ? sPView.Clone("VideoPlayerPageView", 3u, bPaged: true, bMakeViewDefault: false) : sPList.Views.Add("VideoPlayerPageView", new StringCollection(), string.Empty, 3u, bPaged: true, bMakeViewDefault: false));
				SPViewFieldCollection viewFields = sPView.ViewFields;
				viewFields.DeleteAll();
				viewFields.Add("DocIcon");
				viewFields.Add("LinkFilename");
				sPView.XslLink = "main.xsl";
				sPView.Hidden = true;
				sPView.Update();
				isViewCreated = true;
			}
			finally
			{
				sPWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		});
		if (isViewCreated)
		{
			SPUtility.Redirect(SPUtility.OriginalServerRelativeRequestUrl, SPRedirectFlags.Static, HttpContext.Current);
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.DocumentSetContentsWebPart" /> object.</summary>
	public DocumentSetContentsWebPart()
	{
	}
}
