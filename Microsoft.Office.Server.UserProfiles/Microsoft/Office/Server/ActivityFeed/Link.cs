using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.ServiceModel.Syndication;
using System.Text;
using System.Xml.Linq;
using System.Xml.Schema;
using System.Xml.Serialization;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Stores values for a URL that represents an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> object.</summary>
[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("xsd", "3.5.21022.8")]
[Serializable]
[XmlType(Namespace = "AF")]
public class Link
{
	private string nameField;

	private string valueField;

	private string hrefField;

	private Uri urlField;

	public string Title
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder(string.Empty);
			if (!string.IsNullOrEmpty(Name) && !string.IsNullOrEmpty(Value))
			{
				stringBuilder.Append(Name);
				stringBuilder.Append(StringResourceManager.GetString(LocStringId.ActivityFeedListItemSeparatorColon));
				stringBuilder.Append(Value);
			}
			else if (!string.IsNullOrEmpty(Name))
			{
				stringBuilder.Append(Name);
			}
			else if (!string.IsNullOrEmpty(Value))
			{
				stringBuilder.Append(Value);
			}
			return stringBuilder.ToString();
		}
	}

	/// <summary>Gets or sets the Name for this Link.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public string Name
	{
		get
		{
			return nameField;
		}
		set
		{
			nameField = value;
		}
	}

	/// <summary>Gets or sets the Value for this Link.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public string Value
	{
		get
		{
			return valueField;
		}
		set
		{
			valueField = value;
		}
	}

	/// <summary>Gets or sets the URL for this Link.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified, DataType = "anyURI")]
	public string Href
	{
		get
		{
			if (!string.IsNullOrEmpty(hrefField))
			{
				string text = SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(hrefField, ServerApplication.CurrentUrlZone);
				if (!string.IsNullOrEmpty(text))
				{
					return text;
				}
			}
			return hrefField;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				string text = SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(value);
				hrefField = text;
			}
			else
			{
				hrefField = value;
			}
			urlField = ((value != null) ? new Uri(value) : null);
		}
	}

	internal Uri Url
	{
		get
		{
			if (!string.IsNullOrEmpty(hrefField))
			{
				string text = SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(hrefField, ServerApplication.CurrentUrlZone);
				if (!string.IsNullOrEmpty(text))
				{
					return new Uri(text);
				}
			}
			return urlField;
		}
	}

	internal static Link CreateLink(string href, string name, string alt, string value)
	{
		Link link = new Link();
		link.Href = href;
		link.Name = name;
		link.Value = value;
		return link;
	}

	internal static string UriToString(ContentType ct, CultureInfo ci, string uri)
	{
		return ct switch
		{
			ContentType.PlainText => uri, 
			ContentType.Html => "<a href='" + SPHttpUtility.HtmlUrlAttributeEncode(uri) + "'></a>", 
			_ => null, 
		};
	}

	internal static string UriToString(ContentType ct, CultureInfo ci, string uri, string name, string alt, string value)
	{
		switch (ct)
		{
		case ContentType.PlainText:
			return uri;
		case ContentType.Html:
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<a href='");
			stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(uri));
			if (!string.IsNullOrEmpty(alt))
			{
				stringBuilder.Append("' alt='");
				stringBuilder.Append(alt);
			}
			stringBuilder.Append("'>");
			if (!string.IsNullOrEmpty(name))
			{
				stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(name));
			}
			else
			{
				int num = uri.LastIndexOf('/');
				int num2 = -1;
				if (num >= 0)
				{
					num2 = uri.IndexOf('?', num);
				}
				if (num2 < 0)
				{
					num2 = uri.Length;
				}
				string attributeToEncode = uri.Substring(num, checked(num2 - num + 1));
				stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(attributeToEncode));
			}
			stringBuilder.Append("</a>");
			return stringBuilder.ToString();
		}
		default:
			return null;
		}
	}

	/// <summary>Returns the Href, Name and Value properties of this object as a string.</summary>
	/// <param name="ct">The ContentType of the string to be returned. If the ContentType is Html, then the string will be an Href tag.</param>
	/// <param name="ci">The CultureInfo of the string to be returned.</param>
	public string LinkToString(ContentType ct, CultureInfo ci)
	{
		if (Href == null)
		{
			return null;
		}
		switch (ct)
		{
		case ContentType.PlainText:
		case ContentType.Html:
			return UriToString(ct, ci, Href, Name, null, Value);
		default:
			return null;
		}
	}

	/// <summary>Returns the Name and Value or Name and Href properties of this Link object as a string.</summary>
	/// <param name="ct">The ContentType of the string to be returned. If the ContentType is Html, then the string will be returned as an Href tag.</param>
	/// <param name="ci">The CultureInfo of the string to be returned.</param>
	/// <param name="index"></param>
	public StringBuilder ItemToString(ContentType ct, CultureInfo ci, int index)
	{
		return ItemToString(ct, ci, index, null);
	}

	public StringBuilder ItemToString(ContentType ct, CultureInfo ci, int index, string separator)
	{
		StringBuilder stringBuilder = new StringBuilder(string.Empty);
		switch (ct)
		{
		case ContentType.PlainText:
			if (!string.IsNullOrEmpty(Name))
			{
				stringBuilder.Append(Name);
			}
			if (!string.IsNullOrEmpty(Name) && !string.IsNullOrEmpty(Value))
			{
				stringBuilder.Append(StringResourceManager.GetString(LocStringId.ActivityFeedListItemSeparatorColon) + Value);
			}
			else if (!string.IsNullOrEmpty(Value))
			{
				stringBuilder.Append(Value);
			}
			else if (!string.IsNullOrEmpty(Href))
			{
				stringBuilder.Append(Href);
			}
			return stringBuilder;
		case ContentType.Html:
			if (string.IsNullOrEmpty(separator))
			{
				stringBuilder.Append("<li>");
			}
			if (!string.IsNullOrEmpty(Href))
			{
				stringBuilder.Append("<a href='");
				stringBuilder.Append(Href);
				stringBuilder.Append("'>");
				if (!string.IsNullOrEmpty(Name))
				{
					stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(Name));
				}
				stringBuilder.Append("</a>");
			}
			else
			{
				stringBuilder.Append(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Title));
			}
			if (string.IsNullOrEmpty(separator))
			{
				stringBuilder.Append("</li>");
			}
			return stringBuilder;
		default:
			return null;
		}
	}

	internal XElement GetSerializedXml(string rootElementName)
	{
		XNamespace xNamespace = "AF";
		return new XElement(xNamespace + rootElementName, new XElement(xNamespace + "Uri", Href), new XElement(xNamespace + "Title", Title));
	}

	internal void CreateElementExtensions(SyndicationItem si, string rootElementName)
	{
		si.ElementExtensions.Add(GetSerializedXml(rootElementName).CreateReader());
	}

	/// <summary>Creates an instance of a Link object.</summary>
	public Link()
	{
	}
}
