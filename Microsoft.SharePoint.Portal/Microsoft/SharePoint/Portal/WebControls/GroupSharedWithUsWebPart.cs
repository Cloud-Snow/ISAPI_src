using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.Demand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:SharedWithMeViewWebPart")]
public class GroupSharedWithUsWebPart : Microsoft.SharePoint.WebPartPages.WebPart
{
	private Guid m_groupId;

	private XsltListViewWebPart m_xsltWebPart;

	private int m_listTemplateType;

	private int m_baseViewID;

	internal GroupSharedWithUsWebPart(Guid groupId, XsltListViewWebPart xsltWebPart, int listTemplateType, int baseViewID)
	{
		m_groupId = groupId;
		m_xsltWebPart = xsltWebPart;
		m_listTemplateType = listTemplateType;
		m_baseViewID = baseViewID;
		ChromeType = PartChromeType.None;
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		ScriptLink.Register(Page, "mydocs.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "SP.UI.DocumentsSharedWithMe.js", localizable: false);
		if (m_xsltWebPart != null)
		{
			SPPageContentManager.RegisterStartupScript(Page, typeof(XsltListViewWebPart), "SharedWithUsTemplateOverridesScript", GetTemplateOverrideScript());
		}
	}

	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		try
		{
			base.RenderWebPart(writer);
			RenderListData();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7886992u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "GroupSharedWithUsWebPart.RenderWebPart:Exception", ex.ToString());
			throw;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			EnsureChildControls();
			base.OnLoad(e);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7886993u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "GroupSharedWithUsWebPart.OnLoad:Exception", ex.ToString());
			throw;
		}
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		Controls.Add(m_xsltWebPart);
	}

	private string GetTemplateOverrideScript()
	{
		return string.Format(CultureInfo.InvariantCulture, "RegisterGroupsSharedWithUsTemplateOverrides({0}, {1});", new object[2] { m_listTemplateType, m_baseViewID });
	}

	private void RenderListData()
	{
		string listDataScript = SharedWithGroupViewWorker.GetListDataScript(m_xsltWebPart.Qualifier, "Modified", isAscendingSort: false, 0, 30, m_groupId);
		SPPageContentManager.RegisterStartupScript(Page, typeof(XsltListViewWebPart), "SharedWithUsListDataScript", listDataScript);
	}
}
