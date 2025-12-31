using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.HtmlControls;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MediaWebPartMobileAdapter : WebPartMobileAdapter
{
	public new MediaWebPart Control
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return base.Control as MediaWebPart;
		}
	}

	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	protected override void CreateControlsForSummaryView()
	{
		Image image = CreateWebPartIcon(WebPartIconLink.NoLink);
		image.BreakAfter = false;
		base.Controls.Add(image);
		base.Controls.Add(CreateWebPartLabel());
		if (!Control.Hidden && !string.IsNullOrEmpty(Control.MediaSource))
		{
			HtmlControl htmlControl = new HtmlGenericControl("video");
			htmlControl.Attributes["src"] = Control.MediaSource;
			if (!string.IsNullOrEmpty(Control.PreviewImageSource))
			{
				htmlControl.Attributes["poster"] = Control.PreviewImageSource;
			}
			htmlControl.Attributes["width"] = Control.Width.Value.ToString(CultureInfo.InvariantCulture);
			htmlControl.Attributes["height"] = Control.Height.Value.ToString(CultureInfo.InvariantCulture);
			htmlControl.Attributes["controls"] = string.Empty;
			if (Control.AutoPlay)
			{
				htmlControl.Attributes["autoplay"] = string.Empty;
			}
			if (Control.Loop)
			{
				htmlControl.Attributes["loop"] = string.Empty;
			}
			htmlControl.Controls.Add(new SPMobileLink
			{
				NavigateUrl = Control.MediaSource,
				Text = Resources.GetString("PlayMediaLinkTip")
			});
			base.Controls.Add(htmlControl);
		}
	}
}
