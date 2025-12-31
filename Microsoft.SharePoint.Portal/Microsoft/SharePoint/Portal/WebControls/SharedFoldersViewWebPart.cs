using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.Demand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:SharedFoldersViewWebPart")]
public class SharedFoldersViewWebPart : Microsoft.SharePoint.WebPartPages.WebPart
{
	private const string c_sharedFoldersBaseViewID = "55";

	private const string attrKey_id = "id";

	private const string tagKey_div = "div";

	private const string tagKey_img = "img";

	private const string tagKey_span = "span";

	private const string idPref = "contextMessaging";

	private XsltListViewWebPart m_xlvWebPart;

	private bool m_visible = true;

	private bool m_pageProfileSet;

	private UserProfile m_pageProfile;

	protected UserProfile PageProfile
	{
		get
		{
			if (!m_pageProfileSet)
			{
				m_pageProfile = IdentityControl.GetOwnerProfile(Page, SPContext.Current.Web);
				if (m_pageProfile != null)
				{
					m_pageProfileSet = true;
				}
			}
			return m_pageProfile;
		}
	}

	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (m_visible)
		{
			base.OnPreRender(e);
			ChromeType = PartChromeType.TitleOnly;
			ScriptLink.RegisterOnDemand(Page, "SP.UI.DocumentsSharedWithMe.js", localizable: false);
			ScriptLink.RegisterOnDemand(Page, "followingcommon.js", localizable: false);
			ScriptLink.RegisterOnDemand(Page, "mydocs.js", localizable: false);
			RenderListData();
		}
	}

	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (!m_visible)
		{
			return;
		}
		try
		{
			string text = "contextMessaging" + base.Qualifier;
			base.RenderWebPart(writer);
			writer.AddAttribute("id", "script" + base.Qualifier);
			writer.RenderBeginTag("div");
			writer.RenderEndTag();
			writer.AddAttribute("id", "scriptPaging" + base.Qualifier);
			writer.RenderBeginTag("div");
			writer.RenderEndTag();
			writer.AddAttribute("id", text);
			writer.AddStyleAttribute(HtmlTextWriterStyle.Display, "none");
			writer.RenderBeginTag("div");
			writer.AddAttribute("id", text + "_img");
			writer.AddAttribute(HtmlTextWriterAttribute.Src, SPHttpUtility.HtmlEncode(SPUtility.GetImageUrlWithRevision(SPUrlUtility.CombineUrl(SPUtility.ContextImagesRoot, "loadingcirclests16.gif"))));
			writer.AddStyleAttribute(HtmlTextWriterStyle.VerticalAlign, "bottom");
			writer.AddStyleAttribute(HtmlTextWriterStyle.Display, "inline-block");
			writer.AddStyleAttribute(HtmlTextWriterStyle.MarginLeft, "5px");
			writer.AddStyleAttribute(HtmlTextWriterStyle.MarginRight, "5px");
			writer.AddStyleAttribute(HtmlTextWriterStyle.MarginTop, "15px");
			writer.AddAttribute(HtmlTextWriterAttribute.Onclick, "javascript:this.style.display=\"none\"");
			writer.RenderBeginTag("img");
			writer.RenderEndTag();
			writer.AddAttribute("id", text + "_span");
			writer.RenderBeginTag("span");
			writer.RenderEndTag();
			writer.RenderEndTag();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4745281u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:SharedFoldersViewWebPart.RenderWebPart:Exception", ex.ToString());
			throw;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		string value = string.Empty;
		if (SPContext.Current.Web != null && SPContext.Current.Web.Site != null)
		{
			SPFeature sPFeature = SPContext.Current.Web.Site.Features[MySiteConstants.MySiteDocumentLibraryFeatureGuid];
			if (sPFeature != null)
			{
				value = sPFeature.Version.ToString();
			}
		}
		SPUserEngagement.WriteLog("SharedFoldersWebPartOnLoad", new Dictionary<string, object> { { "MySiteDocumentLibraryFeatureVersion", value } });
		if (EnsureSharedFoldersXlvWebPart())
		{
			m_xlvWebPart.Hidden = true;
			m_xlvWebPart.View.Hidden = true;
		}
		if (SPContext.Current.Web.Site.CompatibilityLevel < 15 || !MySiteFeaturesUtilities.HasFeatureUpgradedTo(SPContext.Current.Web, MySiteConstants.MySiteDocumentLibraryFeatureGuid, "15.0.19.0") || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedFoldersView) || PageProfile == null || !PageProfile.IsSelf || !OnRootFolderPage())
		{
			m_visible = false;
			Hidden = true;
			ChromeType = PartChromeType.None;
			return;
		}
		Title = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_FoldersSharedWithMeView_Text", null, checked((uint)Thread.CurrentThread.CurrentUICulture.LCID));
		ChromeType = PartChromeType.TitleOnly;
		try
		{
			EnsureChildControls();
			base.OnLoad(e);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4745282u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:SharedFoldersViewWebPart.OnLoad:Exception", ex.ToString());
			throw;
		}
	}

	protected override void CreateChildControls()
	{
		if (m_visible)
		{
			base.CreateChildControls();
		}
	}

	private bool EnsureSharedFoldersXlvWebPart()
	{
		if (m_xlvWebPart == null && Parent is WebPartManager { Controls: not null } webPartManager)
		{
			int count = webPartManager.Controls.Count;
			for (int i = 0; i < count; i = checked(i + 1))
			{
				if (webPartManager.Controls[i] is XsltListViewWebPart)
				{
					XsltListViewWebPart xsltListViewWebPart = webPartManager.Controls[i] as XsltListViewWebPart;
					if (xsltListViewWebPart.View.BaseViewID.Equals("55", StringComparison.OrdinalIgnoreCase))
					{
						m_xlvWebPart = xsltListViewWebPart;
						m_xlvWebPart.Title = string.Empty;
						m_xlvWebPart.TitleUrl = null;
						SPReliabilityMonitorBase.WriteStartTag(5269199u, "Shared Folders XSLTListView webpart exists");
					}
				}
			}
		}
		return m_xlvWebPart != null;
	}

	private void RenderListData()
	{
		if (!m_visible)
		{
			return;
		}
		using (new SPMonitoredScope("SharedFoldersViewWebPart.RenderListData"))
		{
			SPList list = SPContext.Current.List;
			string text = "";
			if (list != null)
			{
				text = "if (Boolean(_spBodyOnLoadFunctions)) { _spBodyOnLoadFunctions.push(function () { SP.SOD.executeFunc(\"mydocs.js\", \"RenderSharedFoldersCtxAndData\", function () {RenderSharedFoldersCtxAndData(\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(list.ParentWeb.Url) + "\",\"" + base.Qualifier + "\");}); }); }";
				string script = "document.getElementById('WebPart' + '" + base.Qualifier + "').style.display = 'block';";
				SPPageContentManager.RegisterStartupScript(Page, typeof(SharedFoldersViewWebPart), base.Qualifier, text);
				SPPageContentManager.RegisterStartupScript(Page, typeof(SharedFoldersViewWebPart), base.Qualifier, script);
			}
		}
	}

	private bool OnRootFolderPage()
	{
		if (Page != null && Page.Request != null)
		{
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "RootFolder");
			return string.IsNullOrWhiteSpace(value);
		}
		return false;
	}
}
