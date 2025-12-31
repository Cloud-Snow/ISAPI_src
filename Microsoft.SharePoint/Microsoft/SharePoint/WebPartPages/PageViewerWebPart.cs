using System;
using System.ComponentModel;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Displays content from a linked Web Page, folder, or file. This Web Part renders its content within an IFRAME element.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SupportsAttributeMarkup(true)]
[XmlRoot(Namespace = "http://schemas.microsoft.com/WebPart/v2/PageViewer")]
public sealed class PageViewerWebPart : WebPart, IDesignTimeHtmlProvider
{
	private const string _pageViewerWebPartQualifier = "MSOPageViewerWebPart_";

	private string _contentLink;

	private PathPattern _sourceType = PathPattern.URL;

	internal string PageViewerStorageKey => "MSOPageViewerWebPart_" + base.DomObjectID;

	internal new PageViewerWebPart WebPartDefault => (PageViewerWebPart)base.WebPartDefault;

	/// <summary>Gets or sets a URL or file path that provides content for this Web Part. </summary>
	/// <returns>A string that contains the URL or file path that provides content for this Web Part.</returns>
	[RequiresDesignerPermission]
	[Resources("ContentLinkLiteral", "Advanced", "ContentLink")]
	[WebPartStorage(Storage.Shared)]
	[XmlElement("ContentLink", IsNullable = false)]
	public string ContentLink
	{
		get
		{
			return Utility.GetMemberString(_contentLink);
		}
		set
		{
			if (!string.IsNullOrEmpty(value) && base.ShouldValidate)
			{
				PathPattern pathPattern = Utility.CheckPath(value, PathPattern.All);
				if (pathPattern == PathPattern.None)
				{
					throw new ApplicationException();
				}
				if ((pathPattern & (PathPattern.File | PathPattern.Folder)) != PathPattern.None && IsInvalidIFramePath(value))
				{
					throw new WebPartPageUserException(WebPartPageResource.GetString("InvalidFilePath", WebPartPageResource.GetString("LinkLiteral")));
				}
				if (base.Web != null)
				{
					string text = Utility.ConvertServerLinksToRelative(value, base.Web);
					if (text != null)
					{
						value = text;
					}
				}
			}
			Utility.SetMemberString(ref _contentLink, value);
		}
	}

	/// <summary>Gets or sets a PathPattern enumeration value that indicates the type of link the Web Part persists in the ContentLink property.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebPartPages.PathPattern" />enumeration that indicates the type of link the Web Part persists in the <see cref="P:Microsoft.SharePoint.WebPartPages.PageViewerWebPart.ContentLink" /> property.</returns>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	[XmlElement("SourceType", IsNullable = false)]
	public PathPattern SourceType
	{
		get
		{
			return _sourceType;
		}
		set
		{
			_sourceType = value;
		}
	}

	protected override bool OverflowAuto
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return false;
		}
	}

	private bool ShouldRenderDefaultPreview
	{
		get
		{
			if (base.RenderMode == RenderMode.Preview)
			{
				return _contentLink == null;
			}
			return false;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.PageViewerWebPart" /> class.</summary>
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	public PageViewerWebPart()
	{
		if (Title.Length == 0)
		{
			Title = WebPartPageResource.GetString("DefaultPageViewerWebPartTitle");
		}
		if (Description.Length == 0)
		{
			Description = WebPartPageResource.GetString("DefaultPageViewerWebPartDescription");
		}
	}

	/// <summary>Indicates whether the ContentLink property should be persisted.</summary>
	/// <returns>true if the property value has been changed from its default; otherwise, false.</returns>
	public bool ShouldSerializeContentLink()
	{
		if (!base.SerializeAll)
		{
			return WebPartDefault._contentLink != _contentLink;
		}
		return true;
	}

	/// <summary>Indicates whether the SourceType property should be persisted.</summary>
	/// <returns>true if the property value has been changed from its default; otherwise, false.</returns>
	public bool ShouldSerializeSourceType()
	{
		if (!base.SerializeAll)
		{
			return WebPartDefault._sourceType != _sourceType;
		}
		return true;
	}

	private static bool IsInvalidIFramePath(string value)
	{
		if (value != null)
		{
			string fileName = Path.GetFileName(value);
			if (fileName.Length > 2)
			{
				int i;
				for (i = 0; i < fileName.Length && fileName[i] == '.'; i++)
				{
				}
				return i == fileName.Length;
			}
		}
		return false;
	}

	/// <summary>Overrides the <see cref="M:Microsoft.SharePoint.WebPartPages.WebPart.CreateWebPartMenu" /> method.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void CreateWebPartMenu()
	{
		if (!base.DownLevelRender)
		{
			string text = ";MSOLayout_PageViewerMinimizeRestore(MenuWebPart,'" + PageViewerStorageKey + "');";
			MenuItem menuItem = base.WebPartMenu.MenuItems.ItemFromID("MSOMenu_Minimize");
			if (menuItem != null)
			{
				menuItem.ClientEvent += text;
			}
			MenuItem menuItem2 = base.WebPartMenu.MenuItems.ItemFromID("MSOMenu_Restore");
			if (menuItem2 != null)
			{
				menuItem2.ClientEvent += text;
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (ShouldRenderDefaultPreview)
		{
			writer.WriteLine("<img alt=\"" + SPHttpUtility.HtmlEncode(WebPartPageResource.GetString("PreviewImageLiteral")) + "\" src=\"" + SPHttpUtility.NoEncode(Utility.MakeLayoutsRootServerRelative(Utility.IsBidiLocale(base.Web.Language) ? "images/cvpvwRTL.gif" : "images/cvpvw.gif")) + "\"/>");
			return;
		}
		if (_contentLink == null)
		{
			if (base.DesignMode)
			{
				writer.WriteLine(SPHttpUtility.HtmlEncode(WebPartPageResource.GetString("PageViewerPartDefaultMessageDesignMode")));
			}
			if (FrameworkClassesToolPart.ShouldCreateDefaultMessage(this))
			{
				writer.WriteLine(SPHttpUtility.NoEncode(FrameworkClassesToolPart.CreateDefaultMessage(this, "PageViewerPartDefaultMessage")));
			}
			return;
		}
		if (!Utility.IsWebServiceRequest() && Utility.BrowserIsNetscape(Context.Request.Browser) && (_sourceType & (PathPattern.File | PathPattern.Folder)) != PathPattern.None)
		{
			writer.WriteLine("<p class=\"UserGeneric\">" + SPHttpUtility.HtmlEncode(WebPartPageResource.GetString("ContentLinkNotSupportedMessage")) + "</p>");
			return;
		}
		string displayTitle = base.DisplayTitle;
		writer.AddAttribute("title", SPHttpUtility.HtmlEncode(displayTitle), fEndode: false);
		writer.AddAttribute("frameBorder", "0", fEndode: false);
		writer.AddAttribute(HtmlTextWriterAttribute.Id, PageViewerStorageKey, fEncode: false);
		writer.AddAttribute(HtmlTextWriterAttribute.Name, PageViewerStorageKey, fEncode: false);
		writer.AddAttribute(HtmlTextWriterAttribute.Width, "100%", fEncode: false);
		if (base.Height.Length > 0)
		{
			writer.AddAttribute(HtmlTextWriterAttribute.Height, "100%", fEncode: false);
		}
		if (_inDesign)
		{
			writer.AddAttribute("src", SPHttpUtility.HtmlUrlAttributeEncode(_contentLink), fEndode: false);
		}
		else
		{
			string urlAttributeToEncode = ReplaceTokens(ContentLink.Trim());
			if (ChromeState != PartChromeState.Minimized)
			{
				writer.AddAttribute("src", SPHttpUtility.HtmlUrlAttributeEncode(urlAttributeToEncode), fEndode: false);
			}
			writer.AddAttribute("ddf_src", SPHttpUtility.HtmlUrlAttributeEncode(urlAttributeToEncode), fEndode: false);
		}
		writer.RenderBeginTag(HtmlTextWriterTag.Iframe);
		writer.Write("<div class=\"UserGeneric\">" + SPHttpUtility.HtmlEncode(WebPartPageResource.GetString("IFramesNotSupported")) + "</div>");
		writer.RenderEndTag();
	}

	/// <summary>Gets the HTML that is used to represent the control at design time. </summary>
	/// <returns>The HTML that is used to represent the control at design time.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public string GetDesignTimeHtml()
	{
		return RenderWebPartForDesign();
	}

	/// <summary>Overrides the <see cref="M:Microsoft.SharePoint.WebPartPages.WebPart.LoadResource(System.String)" /> method. Returns a string that describes the localized Name, Category, and Description property values of the specified resource.</summary>
	/// <returns>String that matches the specified <paramref name="id" />. Default value is an empty string.</returns>
	/// <param name="id">Identifier of the string to look up. The value of the string is determined by this Web Part.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string LoadResource(string id)
	{
		string text = WebPartPageResource.GetString(id);
		if (text != null)
		{
			return text;
		}
		return id;
	}

	/// <summary>Overrides the <see cref="M:Microsoft.SharePoint.WebPartPages.WebPart.GetToolParts" /> method of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPart" /> base class.</summary>
	/// <returns>An array of type <see cref="T:Microsoft.SharePoint.WebPartPages.ToolPart" /> that determines which tool parts will be displayed in the tool pane.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		WebPartToolPart webPartToolPart = new WebPartToolPart();
		webPartToolPart.Hide(WebPartToolPart.Properties.Direction);
		if (((base.WebPartManager != null && base.WebPartManager.CustomizationMode) || Utility.CheckForCustomToolpane(Page) || SPWebPartManager.GetSPWebPartType(this) == WebPartType.OnlyForMe) && (base.WebPartManager == null || (base.WebPartManager != null && base.WebPartManager.IsAllowedToScript(this))))
		{
			PageViewerToolpart pageViewerToolpart = new PageViewerToolpart();
			return new ToolPart[2] { pageViewerToolpart, webPartToolPart };
		}
		MessageToolPart messageToolPart = new MessageToolPart(WebPartPageResource.GetString("PageViewerToolPartCaption"), WebPartPageResource.GetString("PageViewerToolPartNoRights"));
		webPartToolPart.Expand(WebPartToolPart.Categories.Appearance);
		return new ToolPart[2] { messageToolPart, webPartToolPart };
	}
}
