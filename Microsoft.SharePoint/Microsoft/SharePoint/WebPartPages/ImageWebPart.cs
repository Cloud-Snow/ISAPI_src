using System;
using System.Drawing;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages.Communication;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Displays a linked image. It also supports Web Part Connections between compatible Web Parts.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SupportsAttributeMarkup(true)]
[XmlRoot(Namespace = "http://schemas.microsoft.com/WebPart/v2/Image")]
public sealed class ImageWebPart : WebPart, IDesignTimeHtmlProvider, ICellConsumer
{
	private const string _imageWebPartQualifier = "MSOImageWebPart_";

	private const string _interfaceName = "MSOImageWebPart_CellConsumerInterface";

	private static string[] VerticalAlignmentStrings = new string[3] { "top", "middle", "bottom" };

	private static string[] HorizontalAlignmentStrings = new string[3] { "left", "center", "right" };

	private string _imageLink;

	private string _alternativeText;

	private VerticalAlignment _verticalAlignment = VerticalAlignment.Middle;

	private HorizontalAlignment _horizontalAlignment = HorizontalAlignment.Center;

	private string _backgroundColor = "transparent";

	private bool _cellReadyFired;

	private bool _cellReadyError;

	private string _providerPartTitle;

	private string ImageStorageKey => "MSOImageWebPart_" + base.DomObjectID;

	internal new ImageWebPart WebPartDefault => (ImageWebPart)base.WebPartDefault;

	/// <summary>Gets or sets an URL or file path that specifies the location of an image file. </summary>
	/// <returns>String URL or file path that specifies the location of an image file.</returns>
	[Resources("ImageLinkLiteral", "Advanced", "ImageLink")]
	[WebPartStorage(Storage.Shared)]
	[XmlElement("ImageLink", IsNullable = false)]
	public string ImageLink
	{
		get
		{
			return Utility.GetMemberString(_imageLink);
		}
		set
		{
			if (!string.IsNullOrEmpty(value) && base.ShouldValidate && Utility.CheckPath(value, PathPattern.All) == PathPattern.None)
			{
				throw new WebPartPageUserException(WebPartPageResource.GetString("InvalidURLGeneral", WebPartPageResource.GetString("ImageLinkLiteral")));
			}
			if (base.ShouldValidate && !string.IsNullOrEmpty(value) && base.Web != null)
			{
				string text = Utility.ConvertServerLinksToRelative(value, base.Web);
				if (text != null)
				{
					value = text;
				}
			}
			Utility.SetMemberString(ref _imageLink, value);
		}
	}

	[Resources("AlternativeTextLiteral", "Advanced", "AlternativeText")]
	[WebPartStorage(Storage.Shared)]
	[XmlElement("AlternativeText", IsNullable = false)]
	public string AlternativeText
	{
		get
		{
			return Utility.GetMemberString(_alternativeText);
		}
		set
		{
			Utility.SetMemberString(ref _alternativeText, value);
		}
	}

	/// <summary>Gets or sets vertical alignment for the image. </summary>
	/// <returns>Value from the <see cref="T:Microsoft.SharePoint.WebPartPages.VerticalAlignment" /> enumeration that indicates the vertical alignment for the image. Values include "Top," "Middle," and "Bottom."</returns>
	[Resources("VerticalAlignmentLabel", "Advanced", "VerticalAlignment")]
	[WebPartStorage(Storage.Shared)]
	[XmlElement("VerticalAlignment")]
	public VerticalAlignment VerticalAlignment
	{
		get
		{
			return _verticalAlignment;
		}
		set
		{
			_verticalAlignment = value;
		}
	}

	/// <summary>Gets or sets horizontal alignment for the image. </summary>
	/// <returns>Value from the <see cref="T:Microsoft.SharePoint.WebPartPages.HorizontalAlignment" /> enumeration. Values include " Left," "Center," and "Right."</returns>
	[Resources("HorizontalAlignmentLabel", "Advanced", "HorizontalAlignment")]
	[WebPartStorage(Storage.Shared)]
	[XmlElement("HorizontalAlignment")]
	public HorizontalAlignment HorizontalAlignment
	{
		get
		{
			return _horizontalAlignment;
		}
		set
		{
			_horizontalAlignment = value;
		}
	}

	/// <summary>Gets or sets the color applied to the background of this Web Part.</summary>
	/// <returns>A string that specifies the color applied to the background of this Web Part.</returns>
	[Resources("BackgroundColorLabel", "Advanced", "BackgroundColor")]
	[WebPartStorage(Storage.Shared)]
	[XmlElement("BackgroundColor")]
	public string BackgroundColor
	{
		get
		{
			return Utility.GetMemberString(_backgroundColor);
		}
		set
		{
			if ((value != null && value.Length == 0) || string.Compare(value, "transparent", ignoreCase: true, CultureInfo.InvariantCulture) == 0)
			{
				value = "transparent";
			}
			else if (base.ShouldValidate)
			{
				try
				{
					Color color = ColorTranslator.FromHtml(value);
					value = "#" + color.R.ToString("x2") + color.G.ToString("x2") + color.B.ToString("x2");
				}
				catch
				{
					throw new ApplicationException();
				}
			}
			Utility.SetMemberString(ref _backgroundColor, value);
		}
	}

	private bool ShouldRenderDefaultPreview
	{
		get
		{
			if (base.RenderMode == RenderMode.Preview)
			{
				return _imageLink == null;
			}
			return false;
		}
	}

	protected override bool OverflowAuto
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (Page != null)
			{
				return !Utility.BrowserIsIE50(Context.Request.Browser);
			}
			return true;
		}
	}

	internal bool IsConnected => _providerPartTitle != null;

	/// <summary>Occurs when a connection is initialized with another Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer" /> interface. This event passes the internal name and display name of the cell to other connected Web Parts.</summary>
	[method: SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public event CellConsumerInitEventHandler CellConsumerInit;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.ImageWebPart" /> class.</summary>
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	public ImageWebPart()
	{
		if (Title.Length == 0)
		{
			Title = WebPartPageResource.GetString("DefaultImageWebPartTitle");
		}
		if (Description.Length == 0)
		{
			Description = WebPartPageResource.GetString("DefaultImageWebPartDescription");
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected internal override bool RequiresWebPartClientScript()
	{
		return false;
	}

	/// <summary>Indicates whether the ImageLink property should be persisted.</summary>
	/// <returns>true if the property value has been changed from its default; otherwise, false.</returns>
	public bool ShouldSerializeImageLink()
	{
		if (!base.SerializeAll)
		{
			return WebPartDefault._imageLink != _imageLink;
		}
		return true;
	}

	public bool ShouldSerializeAlternativeText()
	{
		if (!base.SerializeAll)
		{
			return WebPartDefault._alternativeText != _alternativeText;
		}
		return true;
	}

	/// <summary>Indicates whether the VerticalAlignment property should be persisted.</summary>
	/// <returns>true if the property value has been changed from its default; otherwise, false.</returns>
	public bool ShouldSerializeVerticalAlignment()
	{
		if (!base.SerializeAll)
		{
			return WebPartDefault._verticalAlignment != _verticalAlignment;
		}
		return true;
	}

	/// <summary>Indicates whether the HorizontalAlignment property should be persisted.</summary>
	/// <returns>true if the property value has been changed from its default; otherwise, false.</returns>
	public bool ShouldSerializeHorizontalAlignment()
	{
		if (!base.SerializeAll)
		{
			return WebPartDefault._horizontalAlignment != _horizontalAlignment;
		}
		return true;
	}

	/// <summary>Indicates whether the BackgroundColor property should be persisted.</summary>
	/// <returns>true if the property value has been changed from its default; otherwise, false.</returns>
	public bool ShouldSerializeBackgroundColor()
	{
		if (!base.SerializeAll)
		{
			return WebPartDefault._backgroundColor != _backgroundColor;
		}
		return true;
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
		if ((base.WebPartManager != null && base.WebPartManager.CustomizationMode) || Utility.CheckForCustomToolpane(Page) || base.WebPartManager.ForWebPartRender || SPWebPartManager.GetSPWebPartType(this) == WebPartType.OnlyForMe)
		{
			ImageToolpart imageToolpart = new ImageToolpart();
			return new ToolPart[2] { imageToolpart, webPartToolPart };
		}
		MessageToolPart messageToolPart = new MessageToolPart(WebPartPageResource.GetString("ImageToolPartCaption"), WebPartPageResource.GetString("ImageToolPartNoRights"));
		webPartToolPart.Expand(WebPartToolPart.Categories.Appearance);
		return new ToolPart[2] { messageToolPart, webPartToolPart };
	}

	/// <summary>Implements the CellProviderInit event handler.</summary>
	/// <param name="sender">The object sending the event.</param>
	/// <param name="cellProviderInitArgs">An instance of CellProviderInitEventArgs that contains the name and type of the cell being sent.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void CellProviderInit(object sender, CellProviderInitEventArgs cellProviderInitArgs)
	{
	}

	/// <summary>Implements the CellReady event handler.</summary>
	/// <param name="sender">Object sending the event.</param>
	/// <param name="cellReadyArgs">Contains an instance of CellReadyEventArgs, which contains information about the cell being sent.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void CellReady(object sender, CellReadyEventArgs cellReadyArgs)
	{
		string text = string.Empty;
		_cellReadyFired = true;
		if (cellReadyArgs != null && (cellReadyArgs.Cell == null || (text = cellReadyArgs.Cell.ToString()).Length == 0))
		{
			_imageLink = null;
			return;
		}
		int num = text.IndexOf(", ");
		if (num >= 0)
		{
			text = text.Substring(0, num);
		}
		try
		{
			ImageLink = text;
		}
		catch
		{
			_cellReadyError = true;
		}
	}

	/// <summary>Overrides the <see cref="M:Microsoft.SharePoint.WebPartPages.WebPart.EnsureInterfaces" /> method.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void EnsureInterfaces()
	{
		RegisterInterface("MSOImageWebPart_CellConsumerInterface", "ICellConsumer", 1, ConnectionRunAt.Server, this, string.Empty, WebPartPageResource.GetString("ImagePartCellConsumerMenuText"), WebPartPageResource.GetString("ImagePartCellConsumerMenuDescriptionText"));
	}

	/// <summary>Overrides the <see cref="M:Microsoft.SharePoint.WebPartPages.WebPart.GetInitEventArgs(System.String)" /> method. It specifies an interface whose initialization events should be fired.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.InitEventArgs" /> object that specifies the column names (the FieldList property) and column captions (the FieldDisplayList property) of the list displayed in this Web Part.</returns>
	/// <param name="interfaceName">Interface whose initialization events should be fired.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override InitEventArgs GetInitEventArgs(string interfaceName)
	{
		if (interfaceName == "MSOImageWebPart_CellConsumerInterface")
		{
			CellConsumerInitEventArgs e = new CellConsumerInitEventArgs();
			e.FieldName = WebPartPageResource.GetString("ImagePartCellConsumerFieldName");
			return e;
		}
		return null;
	}

	/// <summary>Overrides the <see cref="M:Microsoft.SharePoint.WebPartPages.WebPart.CanRunAt" /> method.</summary>
	/// <returns>One of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ConnectionRunAt" /> values.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ConnectionRunAt CanRunAt()
	{
		return ConnectionRunAt.Server;
	}

	/// <summary>Notifies the Web Part that it has been connected. The Web Part is told where it should run, to which Web Part it is connected and over which interface it is connected. </summary>
	/// <param name="interfaceName">Name of interface for this Web Part.</param>
	/// <param name="connectedPart">Reference to the Web Part to which this interface is connected.</param>
	/// <param name="connectedInterfaceName">Name of interface for connected Web Part.</param>
	/// <param name="runAt">Where the interface for this Web Part should run.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void PartCommunicationConnect(string interfaceName, WebPart connectedPart, string connectedInterfaceName, ConnectionRunAt runAt)
	{
		if (connectedPart != null)
		{
			_providerPartTitle = connectedPart.EffectiveTitle;
		}
	}

	/// <summary>Signals when this Web Part can fire any of its server-side init events, such as CellConsumerInit.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void PartCommunicationInit()
	{
		if (this.CellConsumerInit != null)
		{
			CellConsumerInitEventArgs e = new CellConsumerInitEventArgs();
			e.FieldName = "ImageLink";
			e.FieldDisplayName = WebPartPageResource.GetString("ImageLinkLiteral");
			this.CellConsumerInit(this, e);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (ShouldRenderDefaultPreview)
		{
			writer.WriteLine("<img alt=\"" + SPHttpUtility.HtmlEncode(WebPartPageResource.GetString("PreviewImageLiteral")) + "\" src=\"" + SPHttpUtility.NoEncode(Utility.MakeLayoutsRootServerRelative("images/ipvw.gif")) + "\"/>");
			return;
		}
		if (IsConnected)
		{
			if (_cellReadyError)
			{
				writer.WriteLine("<p class=\"UserGeneric\">" + SPHttpUtility.NoEncode(WebPartPageResource.GetString("ImagePartCellReadyErrorMessage", _providerPartTitle)) + "</p>");
				return;
			}
			if (!_cellReadyFired || _imageLink == null)
			{
				writer.WriteLine("<p class=\"UserGeneric\">" + SPHttpUtility.NoEncode(WebPartPageResource.GetString("ImagePartConnectedInitialMessage", _providerPartTitle)) + "</p>");
				return;
			}
		}
		else if (_imageLink == null)
		{
			if (base.DesignMode)
			{
				writer.WriteLine(SPHttpUtility.HtmlEncode(WebPartPageResource.GetString("ImagePartDefaultMessageDesignMode")));
			}
			else if (FrameworkClassesToolPart.ShouldCreateDefaultMessage(this))
			{
				writer.WriteLine(SPHttpUtility.NoEncode(FrameworkClassesToolPart.CreateDefaultMessage(this, "ImagePartDefaultMessage")));
			}
			return;
		}
		writer.AddAttribute(HtmlTextWriterAttribute.Cellpadding, "0", fEncode: false);
		writer.AddAttribute(HtmlTextWriterAttribute.Cellspacing, "0", fEncode: false);
		writer.AddAttribute(HtmlTextWriterAttribute.Border, "0", fEncode: false);
		writer.AddStyleAttribute("width", "100%");
		if (base.Height.Length > 0)
		{
			writer.AddStyleAttribute("height", SPHttpUtility.HtmlEncode(base.Height));
		}
		writer.RenderBeginTag(HtmlTextWriterTag.Table);
		writer.RenderBeginTag(HtmlTextWriterTag.Tr);
		writer.AddAttribute(HtmlTextWriterAttribute.Align, HorizontalAlignmentStrings[(int)HorizontalAlignment], fEncode: false);
		writer.AddAttribute(HtmlTextWriterAttribute.Valign, VerticalAlignmentStrings[(int)VerticalAlignment], fEncode: false);
		if (BackgroundColor.Length > 0)
		{
			writer.AddAttribute(HtmlTextWriterAttribute.Style, "background-color:" + BackgroundColor, fEncode: false);
		}
		writer.RenderBeginTag(HtmlTextWriterTag.Td);
		writer.AddAttribute(HtmlTextWriterAttribute.Border, "0", fEncode: false);
		writer.AddAttribute(HtmlTextWriterAttribute.Id, ImageStorageKey, fEncode: false);
		if (_inDesign)
		{
			writer.AddAttribute("src", SPHttpUtility.HtmlUrlAttributeEncode(_imageLink), fEndode: false);
		}
		else
		{
			string text = ReplaceTokens(ImageLink.Trim());
			if (Utility.BrowserIsNetscape(Context.Request.Browser))
			{
				if (text.Length > 1 && text[0] == '\\' && text[1] == '\\')
				{
					text = "file:///" + text;
				}
				else if (text.Length > 2 && text[1] == ':' && text[2] == '\\')
				{
					text = "file://" + text;
				}
			}
			writer.AddAttribute("src", SPHttpUtility.HtmlUrlAttributeEncode(text), fEndode: false);
		}
		string valueToEncode = string.Empty;
		if (AlternativeText.Trim().Length > 0)
		{
			valueToEncode = AlternativeText;
		}
		writer.AddAttribute(HtmlTextWriterAttribute.Alt, SPHttpUtility.HtmlEncode(valueToEncode), fEncode: false);
		writer.RenderBeginTag(HtmlTextWriterTag.Img);
		writer.RenderEndTag();
		writer.RenderEndTag();
		writer.RenderEndTag();
		writer.RenderEndTag();
	}
}
