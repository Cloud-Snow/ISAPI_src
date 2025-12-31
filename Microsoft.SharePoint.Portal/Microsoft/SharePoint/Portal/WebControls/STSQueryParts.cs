using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:stsqueryparts")]
public class STSQueryParts : CacheableWebPart
{
	protected QueryType m_strQueryType = QueryType.NewestSites;

	[DefaultValue(QueryType.NewestSites)]
	[Resources("SiteRegQueryPartsWebpart_Property_Query_Text", "", "SiteRegQueryPartsWebpart_Property_Query_Description")]
	[WebPartStorage(Storage.Shared)]
	public QueryType Query
	{
		get
		{
			return m_strQueryType;
		}
		set
		{
			m_strQueryType = value;
		}
	}

	public STSQueryParts()
	{
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
	}

	protected static HtmlMenu CreateActionMenusTemplates()
	{
		return new HtmlMenu();
	}

	/// <param name="HtwWriter"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter HtwWriter)
	{
		base.RenderWebPart(HtwWriter);
	}

	/// <param name="HtwWriter"></param>
	/// <param name="item"></param>
	protected static void RenderHtml(HtmlTextWriter HtwWriter, SPListItem item)
	{
	}

	/// <param name="HtwWriter"></param>
	/// <param name="item"></param>
	protected void RenderNewestStiesHtml(HtmlTextWriter HtwWriter, SPListItem item)
	{
	}

	/// <param name="HtwWriter"></param>
	/// <param name="strGrp"></param>
	protected void RenderGroupHeader(HtmlTextWriter HtwWriter, string strGrp)
	{
	}

	/// <param name="item"></param>
	/// <param name="mnuToUse"></param>
	protected static string GenerateMenuButtonHtmlForSitesLst(SPListItem item, HtmlMenu mnuToUse)
	{
		return "";
	}
}
