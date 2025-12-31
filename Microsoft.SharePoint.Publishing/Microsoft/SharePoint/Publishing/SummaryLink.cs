using System;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing;

/// <summary>A SummaryLink object that provides a way to store Web addresses.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SummaryLink
{
	private string sipAddress = "";

	private string loginName = "";

	private string title = "";

	private string description = "";

	private string imageUrl = "";

	private string imageUrlAltText = "";

	private string linkUrl = "";

	private string linkToolTip = "";

	private string group = "";

	private string style = "";

	private bool openInNewWindow;

	internal string groupStyle = "";

	internal int order;

	internal bool beginColumn;

	private bool isGroupHeader;

	/// <summary>Gets or sets the Session Initiation Protocol (SIP) address of the person whom this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object references.</summary>
	/// <returns>The SIP address of the person that this SummaryLink object references.</returns>
	public string SipAddress
	{
		get
		{
			return sipAddress;
		}
		set
		{
			sipAddress = value;
		}
	}

	/// <summary>Gets or sets the Session Initiation Protocol (SIP) address of the person who this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object references.</summary>
	/// <returns>The SIP address of the person whom this SummaryLink object references.</returns>
	public string LoginName
	{
		get
		{
			return loginName;
		}
		set
		{
			loginName = value;
		}
	}

	/// <summary>Gets or sets the title text of this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object.</summary>
	/// <returns>Title text of this SummaryLink object.</returns>
	/// <exception cref="T:System.ArgumentException">Invalid property value. The value cannot exceed 500 characters.</exception>
	public string Title
	{
		get
		{
			return title;
		}
		set
		{
			SummaryLinkInputValidator.TrimAndValidateTitle(value);
			title = value;
		}
	}

	/// <summary>Gets or sets text that describes the <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object.</summary>
	/// <returns>Text that describes the SummaryLink object.</returns>
	/// <exception cref="T:System.ArgumentException">Invalid property value. The value cannot exceed 1000 characters.</exception>
	public string Description
	{
		get
		{
			return description;
		}
		set
		{
			SummaryLinkInputValidator.TrimAndValidateDescription(value);
			description = value;
		}
	}

	/// <summary>Gets or sets the URL for the image associated with this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object.</summary>
	/// <returns>The URL for the image associated with this SummaryLink.</returns>
	/// <exception cref="T:System.ArgumentException">Invalid property value. The value cannot exceed 2047 characters.</exception>
	/// <exception cref="T:System.ArgumentException">URL is not valid.</exception>
	public string ImageUrl
	{
		get
		{
			return imageUrl;
		}
		set
		{
			SummaryLinkInputValidator.TrimAndValidateImageUrl(value);
			imageUrl = value;
		}
	}

	/// <summary>Gets or sets the text associated with the image URL for this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object.</summary>
	/// <returns>The text associated with the image URL for this SummaryLink object.</returns>
	/// <exception cref="T:System.ArgumentException">Invalid property value. The value cannot exceed 500 characters.</exception>
	public string ImageUrlAltText
	{
		get
		{
			return imageUrlAltText;
		}
		set
		{
			SummaryLinkInputValidator.TrimAndValidateImageUrlAltText(value);
			imageUrlAltText = value;
		}
	}

	/// <summary>Gets or sets the URL of the link item to which this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object links.</summary>
	/// <returns>URL of the link item to which this SummaryLink object links.</returns>
	/// <exception cref="T:System.ArgumentException">Invalid property value. The value cannot exceed 2047 characters.</exception>
	/// <exception cref="T:System.ArgumentException">URL is not valid.</exception>
	public string LinkUrl
	{
		get
		{
			return linkUrl;
		}
		set
		{
			SummaryLinkInputValidator.TrimAndValidateLinkUrl(value);
			linkUrl = value;
		}
	}

	/// <summary>Gets or sets a tool tip for the URL of the <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object.</summary>
	/// <returns>The tool tip for the URL of the SummaryLink object.</returns>
	/// <exception cref="T:System.ArgumentException">Invalid property value. The value cannot exceed 500 characters.</exception>
	public string LinkToolTip
	{
		get
		{
			return linkToolTip;
		}
		set
		{
			SummaryLinkInputValidator.TrimAndValidateLinkToolTip(value);
			linkToolTip = value;
		}
	}

	/// <summary>Gets or sets the group to which this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object belongs.</summary>
	/// <returns>The name of the group to which this SummaryLink object belongs.</returns>
	/// <exception cref="T:System.ArgumentException">Invalid property value. The value cannot exceed 500 characters.</exception>
	public string Group
	{
		get
		{
			return group;
		}
		set
		{
			SummaryLinkInputValidator.TrimAndValidateGroupName(value);
			group = value;
		}
	}

	/// <summary>Gets or sets the style in which to render this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object.</summary>
	/// <returns>The style in which to render this SummaryLink object.</returns>
	public string Style
	{
		get
		{
			return style;
		}
		set
		{
			style = value;
		}
	}

	/// <summary>Gets or sets a value that determines whether or not clicking this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object opens its target in a new window.</summary>
	/// <returns>Boolean value that indicates whether clicking this SummaryLink opens its target in a new window.</returns>
	public bool OpenInNewWindow
	{
		get
		{
			return openInNewWindow;
		}
		set
		{
			openInNewWindow = value;
		}
	}

	/// <summary>Gets template information about how to render the group that contains the <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object.</summary>
	/// <returns>Template information for rendering the group containing the SummaryLink object.</returns>
	public string GroupStyle => groupStyle;

	/// <summary>Gets the current position of the <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object in the <see cref="T:Microsoft.SharePoint.Publishing.SummaryLinkCollection" /> collection.</summary>
	/// <returns>The order of this SummaryLink in the SummaryLinkCollection.</returns>
	public int Order => order;

	/// <summary>Gets data indicating whether this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object should begin in a new column.</summary>
	/// <returns>Data indicating whether this SummaryLink object should begin in a new column.</returns>
	public bool BeginColumn => beginColumn;

	/// <summary>Gets or sets a flag that determines whether this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object is a group header that can be used to organize other SummaryLink objects.</summary>
	/// <returns>A flag that determines whether or not this SummaryLink is a group header.</returns>
	public bool IsGroupHeader
	{
		get
		{
			return isGroupHeader;
		}
		set
		{
			isGroupHeader = value;
		}
	}

	/// <summary>Gets data that determines whether this <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object links to a person.</summary>
	/// <returns>Data that determines whether this SummaryLink object links to a person.</returns>
	public bool IsPeopleLink => !string.IsNullOrEmpty(LoginName);

	internal SummaryLink(XmlReader reader, int deserializedSchemaVersion)
	{
		reader.ReadToDescendant("span");
		SPSite sPSite = CommonUtility.TryGetCurrentContextSite();
		do
		{
			if (!reader.IsStartElement() || !(reader.LocalName == "span"))
			{
				continue;
			}
			switch (reader.GetAttribute("title"))
			{
			case "_title":
				title = reader.ReadString();
				break;
			case "_linkurl":
			{
				reader.ReadToDescendant("a");
				string text = reader.GetAttribute("href");
				if (string.IsNullOrEmpty(text))
				{
					string text2 = reader.ReadString();
					if (!string.IsNullOrEmpty(text2) && text2.StartsWith("mms://", StringComparison.OrdinalIgnoreCase))
					{
						text = text2;
					}
				}
				if (sPSite != null)
				{
					text = TaxonomyNavUrlFixup.DecodeFixupUrl(sPSite, text);
				}
				linkUrl = SPUtility.GetServerRelativeUrlFromPrefixedUrl(text);
				reader.ReadToNextSibling("span");
				break;
			}
			case "_order":
				order = Convert.ToInt32(reader.ReadString(), CultureInfo.InvariantCulture);
				break;
			case "_group":
				group = reader.ReadString();
				break;
			case "_style":
				style = reader.ReadString();
				break;
			case "_begincolumn":
				beginColumn = Convert.ToBoolean(reader.ReadString(), CultureInfo.InvariantCulture);
				break;
			case "_isgroupheader":
				isGroupHeader = Convert.ToBoolean(reader.ReadString(), CultureInfo.InvariantCulture);
				break;
			case "_description":
				description = reader.ReadString();
				break;
			case "_imageurl":
				switch (deserializedSchemaVersion)
				{
				case 1:
					reader.ReadToDescendant("img");
					imageUrl = reader.GetAttribute("src");
					break;
				case 2:
				case 3:
					reader.ReadToDescendant("a");
					imageUrl = reader.GetAttribute("href");
					break;
				}
				imageUrl = SPUtility.GetServerRelativeUrlFromPrefixedUrl(imageUrl);
				reader.ReadToNextSibling("span");
				break;
			case "_imageurlalttext":
				imageUrlAltText = reader.ReadString();
				break;
			case "_linktooltip":
				linkToolTip = reader.ReadString();
				break;
			case "_openinnewwindow":
				openInNewWindow = Convert.ToBoolean(reader.ReadString(), CultureInfo.InvariantCulture);
				break;
			case "_groupstyle":
				groupStyle = reader.ReadString();
				break;
			case "_loginname":
				loginName = reader.ReadString();
				break;
			case "_sipaddress":
				sipAddress = reader.ReadString();
				break;
			}
		}
		while (reader.ReadToNextSibling("span"));
	}

	/// <summary>Constructs a new <see cref="T:Microsoft.SharePoint.Publishing.SummaryLink" /> object with the specified title.</summary>
	/// <param name="title">Title of the SummaryLink object.</param>
	public SummaryLink(string title)
	{
		this.title = title;
	}

	internal void Serialize(XmlWriter writer)
	{
		writer.WriteStartElement("div");
		writer.WriteAttributeString("title", "_link");
		serializeCoreProperties(writer);
		if (IsGroupHeader)
		{
			serializeGroupHeaderProperties(writer);
		}
		else
		{
			if (IsPeopleLink)
			{
				serializePeopleLinkProperties(writer);
			}
			serializeSummaryLinkProperties(writer);
		}
		writer.WriteEndElement();
	}

	private void serializeCoreProperties(XmlWriter writer)
	{
		writer.WriteStartElement("span");
		writer.WriteAttributeString("title", "_title");
		writer.WriteString(Title);
		writer.WriteEndElement();
		writer.WriteStartElement("span");
		writer.WriteAttributeString("title", "_order");
		writer.WriteString(Order.ToString(CultureInfo.InvariantCulture));
		writer.WriteEndElement();
		writer.WriteStartElement("span");
		writer.WriteAttributeString("title", "_begincolumn");
		writer.WriteString(BeginColumn.ToString());
		writer.WriteEndElement();
	}

	private void serializeGroupHeaderProperties(XmlWriter writer)
	{
		writer.WriteStartElement("span");
		writer.WriteAttributeString("title", "_isgroupheader");
		writer.WriteString("True");
		writer.WriteEndElement();
		writer.WriteStartElement("span");
		writer.WriteAttributeString("title", "_groupstyle");
		writer.WriteString(GroupStyle);
		writer.WriteEndElement();
	}

	private void serializeSummaryLinkProperties(XmlWriter writer)
	{
		SummaryLink summaryLink = new SummaryLink(string.Empty);
		if (string.CompareOrdinal(Description, summaryLink.Description) != 0)
		{
			writer.WriteStartElement("span");
			writer.WriteAttributeString("title", "_description");
			writer.WriteString(Description);
			writer.WriteEndElement();
		}
		if (string.CompareOrdinal(Group, summaryLink.Group) != 0)
		{
			writer.WriteStartElement("span");
			writer.WriteAttributeString("title", "_group");
			writer.WriteString(Group);
			writer.WriteEndElement();
		}
		if (string.CompareOrdinal(LinkUrl, summaryLink.LinkUrl) != 0)
		{
			writer.WriteStartElement("span");
			writer.WriteAttributeString("title", "_linkurl");
			writer.WriteStartElement("a");
			string text = TaxonomyNavUrlFixup.EncodeFixupUrlForContextSite(LinkUrl);
			writer.WriteAttributeString("href", text);
			writer.WriteString(text);
			writer.WriteEndElement();
			writer.WriteEndElement();
		}
		if (string.CompareOrdinal(LinkToolTip, summaryLink.LinkToolTip) != 0)
		{
			writer.WriteStartElement("span");
			writer.WriteAttributeString("title", "_linktooltip");
			writer.WriteString(LinkToolTip);
			writer.WriteEndElement();
		}
		if (string.CompareOrdinal(ImageUrl, summaryLink.ImageUrl) != 0)
		{
			writer.WriteStartElement("span");
			writer.WriteAttributeString("title", "_imageurl");
			writer.WriteStartElement("a");
			writer.WriteAttributeString("href", ImageUrl);
			writer.WriteString(ImageUrl);
			writer.WriteEndElement();
			writer.WriteEndElement();
		}
		if (string.CompareOrdinal(imageUrlAltText, summaryLink.ImageUrlAltText) != 0)
		{
			writer.WriteStartElement("span");
			writer.WriteAttributeString("title", "_imageurlalttext");
			writer.WriteString(ImageUrlAltText);
			writer.WriteEndElement();
		}
		if (string.CompareOrdinal(Style, summaryLink.Style) != 0)
		{
			writer.WriteStartElement("span");
			writer.WriteAttributeString("title", "_style");
			writer.WriteString(Style);
			writer.WriteEndElement();
		}
		if (OpenInNewWindow != summaryLink.OpenInNewWindow)
		{
			writer.WriteStartElement("span");
			writer.WriteAttributeString("title", "_openinnewwindow");
			writer.WriteString(OpenInNewWindow.ToString(CultureInfo.InvariantCulture));
			writer.WriteEndElement();
		}
	}

	private void serializePeopleLinkProperties(XmlWriter writer)
	{
		writer.WriteStartElement("span");
		writer.WriteAttributeString("title", "_loginname");
		writer.WriteString(LoginName);
		writer.WriteEndElement();
		writer.WriteStartElement("span");
		writer.WriteAttributeString("title", "_sipaddress");
		writer.WriteString(SipAddress);
		writer.WriteEndElement();
	}
}
