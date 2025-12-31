using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

public class PreviewToolBarMenuControl : ToolBarMenuButton
{
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		base.MenuControl.MenuFormat = MenuFormat.ArrowAlwaysVisible;
		base.MenuControl.HoverCellActiveCssClass = string.Empty;
		base.MenuControl.HoverCellInActiveCssClass = "ms-siteactions-normal";
		base.MenuControl.ImageSpanCssClass = "ms-siteactions-imgspan";
		base.MenuControl.ArrowImageUrl = SPUtility.ConcatUrls(SPUtility.GetWebLayoutsFolder(Web), "images/menuligt.gif");
		base.MenuControl.UseShortId = true;
	}
}
