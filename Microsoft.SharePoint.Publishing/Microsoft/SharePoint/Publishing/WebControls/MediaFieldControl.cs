using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MediaFieldControl : BaseFieldControl
{
	private MediaWebPart inner;

	private Unit width = MediaConstants.DefaultMediaWebPartWidth;

	private Unit height = MediaConstants.DefaultMediaWebPartHeight;

	private bool presentationLocked = true;

	/// <returns>Returns 
	/// <see cref="T:System.Object" />
	/// .</returns>
	public override object Value
	{
		get
		{
			EnsureChildControls();
			return inner.MediaFieldValue;
		}
		set
		{
			EnsureChildControls();
			inner.MediaFieldValue = (MediaFieldValue)value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Title { get; set; }

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string TemplateSource { get; set; }

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string PreviewImageSource { get; set; }

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string MediaSource { get; set; }

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.Publishing.WebControls.MediaDisplayMode" />
	/// .</returns>
	public MediaDisplayMode DisplayMode { get; set; }

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool AutoPlay { get; set; }

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool Loop { get; set; }

	/// <returns>Returns 
	/// <see cref="T:System.Web.UI.WebControls.Unit" />
	/// .</returns>
	public Unit Width
	{
		get
		{
			return width;
		}
		set
		{
			width = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Web.UI.WebControls.Unit" />
	/// .</returns>
	public Unit Height
	{
		get
		{
			return height;
		}
		set
		{
			height = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool PresentationLocked
	{
		get
		{
			return presentationLocked;
		}
		set
		{
			presentationLocked = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		MediaFieldValue mfv = ItemFieldValue as MediaFieldValue;
		inner = GetMediaWebPart(mfv);
		if (PageUtility.IsPageCurrentlyInSomeEditMode(Page) && PresentationLocked)
		{
			inner.PlayerLoadedClientScript = "function(player) { player.presentationLocked = true; }";
		}
		Controls.Add(inner);
	}

	internal MediaWebPart GetMediaWebPart(MediaFieldValue mfv)
	{
		MediaWebPart mediaWebPart = new MediaWebPart();
		mediaWebPart.Title = ((mfv != null && mfv.Title != null) ? mfv.Title : Title);
		mediaWebPart.MediaSource = ((mfv != null && mfv.MediaSource != null) ? mfv.MediaSource : MediaSource);
		mediaWebPart.PreviewImageSource = ((mfv != null && mfv.PreviewImageSource != null) ? mfv.PreviewImageSource : PreviewImageSource);
		mediaWebPart.AutoPlay = ((mfv != null && mfv.AutoPlay) ? mfv.AutoPlay : AutoPlay);
		mediaWebPart.Loop = ((mfv != null && mfv.Loop) ? mfv.Loop : Loop);
		if (PresentationLocked)
		{
			mediaWebPart.TemplateSource = TemplateSource;
			mediaWebPart.Width = Width;
			mediaWebPart.Height = Height;
		}
		else
		{
			mediaWebPart.TemplateSource = ((mfv != null && mfv.TemplateSource != null) ? mfv.TemplateSource : TemplateSource);
			mediaWebPart.Width = ((mfv != null && !string.IsNullOrEmpty(mfv.InlineWidth)) ? Unit.Parse(mfv.InlineWidth, CultureInfo.InvariantCulture) : Width);
			mediaWebPart.Height = ((mfv != null && !string.IsNullOrEmpty(mfv.InlineHeight)) ? Unit.Parse(mfv.InlineHeight, CultureInfo.InvariantCulture) : Height);
		}
		if (base.ControlMode != SPControlMode.Display)
		{
			mediaWebPart.EditMode = true;
		}
		return mediaWebPart;
	}

	/// <param name="output"></param>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "Minimal")]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderFieldForDisplay(HtmlTextWriter output)
	{
		if (inner != null && !string.IsNullOrEmpty(inner.MediaSource))
		{
			RenderChildren(output);
		}
	}

	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "Minimal")]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderFieldForInput(HtmlTextWriter output)
	{
		HtmlAnchor htmlAnchor = new HtmlAnchor();
		htmlAnchor.InnerHtml = SPHttpUtility.HtmlEncode(Resources.GetString("MediaFieldControlEditLinkText"));
		htmlAnchor.HRef = "javascript:Pub.Ribbon.PubRibbonComponent.mediaPlayerClicked(document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(inner.ClientID) + "'));";
		Controls.Add(htmlAnchor);
		RenderChildren(output);
	}

	public MediaFieldControl()
	{
	}
}
