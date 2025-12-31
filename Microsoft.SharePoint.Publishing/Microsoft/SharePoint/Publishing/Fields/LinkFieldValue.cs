using System;
using System.IO;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>A field value class for a <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkField" /> object that represents an &lt;A&gt; tag and specific key attributes for that tag.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class LinkFieldValue : HtmlTagValue
{
	private const char QueryStringIndicator = '?';

	private const int IndexNotFound = -1;

	/// <summary>Gets or sets the URL for the optional icon image that is displayed with this <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkField" /> object.</summary>
	/// <returns>The URL for an optional icon image or an empty string.</returns>
	public string IconUrl
	{
		get
		{
			if (UseDefaultIcon && string.IsNullOrEmpty(base[HtmlTextWriterAttribute.Src]))
			{
				return GetDefaultIconUrl(NavigateUrl, null);
			}
			return base[HtmlTextWriterAttribute.Src];
		}
		set
		{
			base[HtmlTextWriterAttribute.Src] = value;
		}
	}

	/// <summary>Gets or sets a value that determines whether an <see cref="P:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue.IconUrl" /> property is the default URL that is looked up, based on the <see cref="P:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue.NavigateUrl" /> property.</summary>
	/// <returns>A flag that determines whether an IconUrl defaults to the type icon based on the NavigateUrl. The default is False.If set to True, the IconUrl defaults to the type icon based on the NavigateUrl. Otherwise, set to False.</returns>
	public bool UseDefaultIcon
	{
		get
		{
			return true.ToString().ToLowerInvariant() == base["UseDefaultIcon"];
		}
		set
		{
			base["UseDefaultIcon"] = value.ToString().ToLowerInvariant();
		}
	}

	/// <summary>Gets or sets the URL of the hyperlink to this <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" /> object.</summary>
	/// <returns>Returns the URL of the link to this LinkFieldValue object or an empty string. The value of this property is the <paramref name="href" /> attribute in the &lt;A&gt; tag in the <see cref="M:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue.ToString" /> output.</returns>
	public string NavigateUrl
	{
		get
		{
			return base[HtmlTextWriterAttribute.Href];
		}
		set
		{
			base[HtmlTextWriterAttribute.Href] = value;
		}
	}

	/// <summary>Gets or sets the target window of the hyperlink value.</summary>
	/// <returns>Either the target window or frame that displays the Web page content that is linked to when the link is clicked, or an empty string.Empty string is the default.</returns>
	public string Target
	{
		get
		{
			return base[HtmlTextWriterAttribute.Target];
		}
		set
		{
			base[HtmlTextWriterAttribute.Target] = value;
		}
	}

	/// <summary>Gets or sets the text that is displayed for the hyperlink.</summary>
	/// <returns>The text displayed in the hyperlink.The content in the &lt;A&gt; tag in the <see cref="M:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue.ToString" /> output.</returns>
	public string Text
	{
		get
		{
			string text = base["HtmlTagText"];
			if (string.IsNullOrEmpty(text.Trim()))
			{
				return GetDefaultDisplayText(NavigateUrl);
			}
			return text;
		}
		set
		{
			base["HtmlTagText"] = value;
		}
	}

	/// <summary>Gets or sets the text that is displayed on the hyperlink's tooltip.</summary>
	/// <returns>The default is an empty string.</returns>
	public string ToolTip
	{
		get
		{
			return base[HtmlTextWriterAttribute.Title];
		}
		set
		{
			base[HtmlTextWriterAttribute.Title] = value;
		}
	}

	/// <summary>Constructs a new empty instance of a <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" /> object.</summary>
	public LinkFieldValue()
		: base(HtmlTextWriterTag.A)
	{
	}

	/// <summary>Uses an &lt;A&gt; tag in the <paramref name="inputHtml" /> to construct a new instance of a <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" /> object from an HTML string.</summary>
	/// <param name="inputHtml">HTML string that contains an &lt;A&gt; tag with an <paramref name="href" /> attribute and optionally other recognized attributes that is used to initialize a new <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" /> object.</param>
	public LinkFieldValue(string inputHtml)
		: base(inputHtml, HtmlTextWriterTag.A)
	{
	}

	/// <summary>Returns an HTML string with an &lt;A&gt; tag and properties with values as currently set for this <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" /> object.</summary>
	/// <returns>An HTML string with an &lt;A&gt; tag and properties with values as currently set for this LinkFieldValue, or an empty string.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		if (string.IsNullOrEmpty(NavigateUrl))
		{
			return string.Empty;
		}
		if (string.IsNullOrEmpty(IconUrl))
		{
			return base.ToString();
		}
		HtmlTagValue htmlTagValue = new HtmlTagValue(HtmlTextWriterTag.Img);
		htmlTagValue[HtmlTextWriterAttribute.Class] = base[HtmlTextWriterAttribute.Class];
		htmlTagValue[HtmlTextWriterAttribute.Src] = IconUrl;
		htmlTagValue[HtmlTextWriterAttribute.Border] = "0";
		string text = htmlTagValue.ToString();
		return ToStringInternal(text + Text);
	}

	/// <summary>Returns default display text to use for the <paramref name="inputUrl" />.</summary>
	/// <returns>The default display text for the <paramref name="inputUrl" />.</returns>
	/// <param name="inputUrl">URL to get default display text for.</param>
	public static string GetDefaultDisplayText(string inputUrl)
	{
		string text = removeQueryString(inputUrl);
		string text2 = string.Empty;
		try
		{
			text2 = Path.GetFileName(text);
		}
		catch (ArgumentException)
		{
		}
		if (!string.IsNullOrEmpty(text2))
		{
			text = text2;
		}
		return text;
	}

	/// <summary>Returns a URL to a default Microsoft Office SharePoint Server 2007 type icon to use for the file type in the <paramref name="inputUrl" />.</summary>
	/// <returns>A URL to a default Microsoft Office SharePoint Server 2007 type icon to use for the file type in the <paramref name="inputUrl" />.</returns>
	/// <param name="inputUrl">URL for which to get default type icon.</param>
	/// <param name="web">Web to use for looking up the correct type icon URL.</param>
	public static string GetDefaultIconUrl(string inputUrl, SPWeb web)
	{
		string strFileName = removeQueryString(inputUrl);
		string layoutsFileUrl = SiteAdminUrls.GetLayoutsFileUrl("IMAGES/ICGEN.gif", localized: false, relativeToCurrentWeb: false);
		if (web != null)
		{
			string text = SPUtility.MapToIcon(web, strFileName, string.Empty);
			layoutsFileUrl = SiteAdminUrls.GetLayoutsFileUrl("IMAGES/" + text, localized: false, relativeToCurrentWeb: false);
		}
		return layoutsFileUrl;
	}

	private static string removeQueryString(string inputUrl)
	{
		string result = inputUrl;
		int num = inputUrl.IndexOf('?');
		if (num != -1)
		{
			result = inputUrl.Substring(0, num);
		}
		return result;
	}
}
