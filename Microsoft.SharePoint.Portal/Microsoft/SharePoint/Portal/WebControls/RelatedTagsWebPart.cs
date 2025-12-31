using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RelatedTagsWebPart : WebPartLoc
{
	private int _maxTerms = 50;

	[DefaultValue(50)]
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("TagCloudWebPart_Property_MaxItems_Text", "TagCloudWebPart_ToolPart_Group", "TagCloudWebPart_Property_MaxItems_Description")]
	[WebBrowsable(true)]
	public int MaxTerms
	{
		get
		{
			return _maxTerms;
		}
		set
		{
			_maxTerms = ((value >= 0) ? value : 0);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		return new ToolPart[2]
		{
			new CustomPropertyToolPart(),
			new WebPartToolPart()
		};
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		Enabled = false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter htw)
	{
	}

	public RelatedTagsWebPart()
	{
	}
}
