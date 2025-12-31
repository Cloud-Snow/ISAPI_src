using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("Control is obsolete.  Please use SharePoint:ProjectProperty instead.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CategoryProperty : Control, IDesignTimeHtmlProvider
{
	public string Property
	{
		get
		{
			object obj = ViewState["Property"];
			if (obj == null)
			{
				return null;
			}
			return (string)obj;
		}
		set
		{
			ViewState["Property"] = value;
		}
	}

	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		EventArgs e = new EventArgs();
		OnInit(e);
		OnLoad(e);
		OnPreRender(e);
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		HtmlTextWriter writer = new HtmlTextWriter(stringWriter);
		Render(writer);
		return stringWriter.ToString();
	}

	/// <param name="output"></param>
	protected override void Render(HtmlTextWriter output)
	{
		string text = null;
		if (StringSupport.StringCompareInvariantCulture(Property, "Name", ignoreCase: true) == 0)
		{
			PageInfo pageInfo = PageInfo.GetPageInfo();
			Guid categoryId = pageInfo.CategoryId;
			string serverRelativeUrlFromWebId = SPSCategoryUtil.GetServerRelativeUrlFromWebId(categoryId);
			PortalSiteMapProvider webSiteMapProvider = PortalSiteMapProvider.WebSiteMapProvider;
			PortalSiteMapNode portalSiteMapNode = null;
			portalSiteMapNode = ((serverRelativeUrlFromWebId == null) ? (webSiteMapProvider.CurrentNode as PortalSiteMapNode) : (webSiteMapProvider.FindSiteMapNode(serverRelativeUrlFromWebId) as PortalSiteMapNode));
			if (portalSiteMapNode != null)
			{
				text = portalSiteMapNode.Title;
				if (PageInfo.GetPageInfo().IsInEditMode)
				{
					text = StringResourceManager.GetString(LocStringId.AllCategoryControls_EditModePrefix_String_Text) + text;
				}
			}
			else
			{
				text = StringResourceManager.GetString(LocStringId.MultiPage_ErrorMessage_NoCat);
			}
		}
		SPHttpUtility.HtmlEncode(text, output);
	}

	public CategoryProperty()
	{
	}
}
