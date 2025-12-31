using System;
using System.CodeDom.Compiler;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.ServiceModel.Syndication;
using System.Xml.Schema;
using System.Xml.Serialization;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Defines formatting for <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> objects, the structure that contains the standard vocabulary for mapping activity events to syndication feeds.</summary>
[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("xsd", "3.5.21022.8")]
[Serializable]
[XmlRoot(Namespace = "AF", IsNullable = false)]
[XmlType(AnonymousType = true, Namespace = "AF")]
public class ActivityTemplateVariable
{
	internal const string AFTag_Owner = "Owner";

	internal const string AFTag_Publisher = "Publisher";

	internal const string AFTag_PublishDate = "PublishDate";

	internal const string AFTag_Name = "Name";

	internal const string AFTag_Value = "Value";

	internal const string AFTag_Link = "Link";

	internal const string AFTag_Link2 = "Link2";

	internal const string AFTag_DateOnly = "DateOnly";

	internal const string AFTag_List = "List";

	internal const string AFTag_Size = "Size";

	internal const string AFTag_Href = "Href";

	internal const string AFTag_URI = "Uri";

	internal const string AFTag_Title = "Title";

	internal const string AFTag_Separator = "Separator";

	internal static XmlSerializer XmlSerializer;

	internal static Dictionary<string, ActivityManager.TagSerializer> TagHandlers;

	private Entity ownerField;

	private Entity publisherField;

	private DateTime publishDateField;

	private string nameField;

	private string valueField;

	private Link linkField;

	private Link link2Field;

	private DateTime dateOnlyField;

	private bool dateOnlyFieldSpecified;

	private List listField;

	/// <summary>Gets or sets a value representing the entity that owns a feed.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public Entity Owner
	{
		get
		{
			return ownerField;
		}
		set
		{
			ownerField = value;
		}
	}

	/// <summary>Gets or sets a value representing the entity that publishes the feed.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public Entity Publisher
	{
		get
		{
			return publisherField;
		}
		set
		{
			publisherField = value;
		}
	}

	/// <summary>Gets or sets a DateTime object representing the publication date for a feed.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public DateTime PublishDate
	{
		get
		{
			return publishDateField;
		}
		set
		{
			publishDateField = value;
		}
	}

	/// <summary>Gets or sets a value representing a name for a feed.</summary>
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

	/// <summary>Gets or sets a string value representing an ActivityEvent.</summary>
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

	/// <summary>Gets or sets a Link object that represents an item in a feed.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public Link Link
	{
		get
		{
			return linkField;
		}
		set
		{
			linkField = value;
		}
	}

	/// <summary>Gets or sets a Link object that represents an additional link for an item in a feed.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public Link Link2
	{
		get
		{
			return link2Field;
		}
		set
		{
			link2Field = value;
		}
	}

	/// <summary>Gets or sets the DateTime object representing the publication date of a feed represented as a month and day only.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified, DataType = "date")]
	public DateTime DateOnly
	{
		get
		{
			return dateOnlyField;
		}
		set
		{
			dateOnlyField = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether the DateOnly field of the feed is to be specified.</summary>
	[XmlIgnore]
	public bool DateOnlySpecified
	{
		get
		{
			return dateOnlyFieldSpecified;
		}
		set
		{
			dateOnlyFieldSpecified = value;
		}
	}

	/// <summary>Gets or sets a value that represents a variable-length multivalued collection of items. </summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public List List
	{
		get
		{
			return listField;
		}
		set
		{
			listField = value;
		}
	}

	static ActivityTemplateVariable()
	{
		XmlSerializer = new XmlSerializer(typeof(ActivityTemplateVariable));
		TagHandlers = new Dictionary<string, ActivityManager.TagSerializer>(StringComparer.OrdinalIgnoreCase);
		TagHandlers.Add("Owner", OwnerToString);
		TagHandlers.Add("Publisher", PublisherToString);
		TagHandlers.Add("PublishDate", PublishDateToString);
		TagHandlers.Add("Name", NameToString);
		TagHandlers.Add("Value", ValueToString);
		TagHandlers.Add("Link", LinkToString);
		TagHandlers.Add("Link2", Link2ToString);
		TagHandlers.Add("DateOnly", DateOnlyToString);
		TagHandlers.Add("List", ListToString);
		TagHandlers.Add("Size", SizeToString);
	}

	internal ActivityTemplateVariable()
	{
		publishDateField = DateTime.UtcNow;
	}

	internal ActivityTemplateVariable(ActivityTemplateVariable inATV)
	{
		ownerField = inATV.ownerField.Clone();
		publisherField = inATV.publisherField.Clone();
		publishDateField = inATV.publishDateField;
		nameField = inATV.nameField;
		valueField = inATV.valueField;
		dateOnlyField = inATV.dateOnlyField;
		dateOnlyFieldSpecified = inATV.dateOnlyFieldSpecified;
		listField = inATV.listField;
		linkField = inATV.linkField;
		link2Field = inATV.link2Field;
	}

	/// <summary>Static method that converts the Owner property of the specified ActivityTemplateVariable into a string.</summary>
	/// <param name="tag"></param>
	/// <param name="atv">The ActivityTemplateVariable whose Owner property is to be converted into a string.</param>
	/// <param name="ct">The ContentType that is to be returned. If the ContentType is Html, then the string will be HTML-encoded.</param>
	/// <param name="ci">The CultureInfo for this list.</param>
	public static string OwnerToString(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci)
	{
		if (atv == null || atv.Owner == null)
		{
			return null;
		}
		return atv.Owner.EntityToString(ct, ci);
	}

	/// <summary>Static method that converts the Publisher property of the specified ActivityTemplateVariable into a string.</summary>
	/// <param name="tag"></param>
	/// <param name="atv">The ActivityTemplateVariable whose Publisher property is to be converted into a string.</param>
	/// <param name="ct">The ContentType that is to be returned. If the ContentType is Html, then the string will be HTML-encoded.</param>
	/// <param name="ci">The CultureInfo for this list.</param>
	public static string PublisherToString(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci)
	{
		if (atv == null || atv.Owner == null)
		{
			return null;
		}
		return atv.Publisher.EntityToString(ct, ci);
	}

	/// <summary>Static method that converts the PublishDate property of the specified ActivityTemplateVariable into a string.</summary>
	/// <param name="tag"></param>
	/// <param name="atv">The ActivityTemplateVariable whose PublishDate property is to be converted into a string.</param>
	/// <param name="ct">The ContentType that is to be returned. If the ContentType is Html, then the string will be HTML-encoded.</param>
	/// <param name="ci">The CultureInfo for this list.</param>
	public static string PublishDateToString(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci)
	{
		if (atv == null)
		{
			return null;
		}
		switch (ct)
		{
		case ContentType.PlainText:
		case ContentType.Html:
		{
			string text = atv.PublishDate.ToString(ci.DateTimeFormat);
			if (ct == ContentType.Html)
			{
				text = HttpEncodingUtility.HtmlAttributeEncode(text);
			}
			return text;
		}
		default:
			return null;
		}
	}

	/// <summary>Static method that converts the Name property of the specified ActivityTemplateVariable into a string.</summary>
	/// <param name="tag"></param>
	/// <param name="atv">The ActivityTemplateVariable whose Name property is to be converted into a string.</param>
	/// <param name="ct">The ContentType that is to be returned. If the ContentType is Html, then the string will be HTML-encoded.</param>
	/// <param name="ci">The CultureInfo for this list.</param>
	public static string NameToString(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci)
	{
		if (atv == null || string.IsNullOrEmpty(atv.Name))
		{
			return null;
		}
		switch (ct)
		{
		case ContentType.PlainText:
		case ContentType.Html:
		{
			string text = atv.Name;
			if (ct == ContentType.Html)
			{
				text = HttpEncodingUtility.HtmlAttributeEncode(text);
			}
			return text;
		}
		default:
			return null;
		}
	}

	/// <summary>Static method that converts the Value property of the specified ActivityTemplateVariable into a string.</summary>
	/// <param name="tag"></param>
	/// <param name="atv">The ActivityTemplateVariable whose Value property is to be converted into a string.</param>
	/// <param name="ct">The ContentType that is to be returned. If the ContentType is Html, then the string will be HTML-encoded.</param>
	/// <param name="ci">The CultureInfo for this list.</param>
	public static string ValueToString(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci)
	{
		if (atv == null || string.IsNullOrEmpty(atv.Value))
		{
			return null;
		}
		switch (ct)
		{
		case ContentType.PlainText:
		case ContentType.Html:
		{
			string text = atv.Value;
			if (ct == ContentType.Html)
			{
				text = HttpEncodingUtility.HtmlAttributeEncode(text);
			}
			return text;
		}
		default:
			return null;
		}
	}

	/// <summary>Static method that converts the Link property of the specified ActivityTemplateVariable into a string.</summary>
	/// <param name="tag"></param>
	/// <param name="atv">The ActivityTemplateVariable whose Link property is to be converted into a string.</param>
	/// <param name="ct">The ContentType that is to be returned. If the ContentType is Html, then the string will be an &lt;HREF&gt; tag.</param>
	/// <param name="ci">The CultureInfo for this link.</param>
	public static string LinkToString(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci)
	{
		if (atv == null || atv.Link == null)
		{
			return null;
		}
		return atv.Link.LinkToString(ct, ci);
	}

	/// <summary>Static method that converts the Link2 property of the specified ActivityTemplateVariable into a string.</summary>
	/// <param name="tag"></param>
	/// <param name="atv">The ActivityTemplateVariable whose Link2 property is to be converted into a string.</param>
	/// <param name="ct">The ContentType that is to be returned. If the ContentType is Html, then the string will be an &lt;HREF&gt; tag.</param>
	/// <param name="ci">The CultureInfo for this link.</param>
	public static string Link2ToString(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci)
	{
		if (atv == null || atv.Link2 == null)
		{
			return null;
		}
		return atv.Link2.LinkToString(ct, ci);
	}

	/// <summary>Static method that converts the DateOnly property of the specified ActivityTemplateVariable into a string.</summary>
	/// <param name="tag"></param>
	/// <param name="atv">The ActivityTemplateVariable whose DateOnly property is to be converted into a string.</param>
	/// <param name="ct">The ContentType that is to be returned. If the ContentType is Html, then the string will be HTML-encoded.</param>
	/// <param name="ci">The CultureInfo for this date string. This will determine the format of the date.</param>
	public static string DateOnlyToString(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci)
	{
		if (atv == null || !atv.DateOnlySpecified)
		{
			return null;
		}
		switch (ct)
		{
		case ContentType.PlainText:
		case ContentType.Html:
		{
			string text = atv.DateOnly.ToString(ci.DateTimeFormat.MonthDayPattern);
			if (ct == ContentType.Html)
			{
				text = HttpEncodingUtility.HtmlAttributeEncode(text);
			}
			return text;
		}
		default:
			return null;
		}
	}

	/// <summary>Static method that converts the List property of the specified ActivityTemplateVariable into a string.</summary>
	/// <param name="tag"></param>
	/// <param name="atv">The ActivityTemplateVariable whose List property is to be converted into a string.</param>
	/// <param name="ct">The ContentType that is to be returned. If the ContentType is Html, then the string will contain HTML tags.</param>
	/// <param name="ci">The CultureInfo for this list.</param>
	public static string ListToString(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci)
	{
		if (atv == null || atv.List == null || atv.List.Items == null || atv.List.Items.Length < 0)
		{
			return null;
		}
		return atv.List.ListToString(ct, ci);
	}

	/// <summary>Static method that converts the size of the list stored in the List property of the specified ActivityTemplateVariable into a string.</summary>
	/// <param name="tag"></param>
	/// <param name="atv">The ActivityTemplateVariable whose List property size is to be converted into a string.</param>
	/// <param name="ct">The ContentType that is to be returned. If the ContentType is Html, then the string will be HTML-encoded.</param>
	/// <param name="ci">The CultureInfo for this list.</param>
	public static string SizeToString(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci)
	{
		if (atv == null || atv.List == null || atv.List.Items == null || atv.List.Items.Length < 0)
		{
			return null;
		}
		switch (ct)
		{
		case ContentType.PlainText:
		case ContentType.Html:
		{
			string text = atv.List.Items.Length.ToString((IFormatProvider)ci.GetFormat(typeof(NumberFormatInfo)));
			if (ct == ContentType.Html)
			{
				text = HttpEncodingUtility.HtmlAttributeEncode(text);
			}
			return text;
		}
		default:
			return null;
		}
	}

	internal void CreateElementExtensions(SyndicationItem si)
	{
		if (si == null)
		{
			throw new ArgumentNullException("si");
		}
		if (!string.IsNullOrEmpty(Name))
		{
			si.ElementExtensions.Add("Name", "AF", Name);
		}
		if (!string.IsNullOrEmpty(Value))
		{
			si.ElementExtensions.Add("Value", "AF", Value);
		}
		if (DateOnlySpecified)
		{
			si.ElementExtensions.Add("DateOnly", "AF", DateOnly);
		}
		if (Link != null)
		{
			Link.CreateElementExtensions(si, "Link");
		}
		if (Link2 != null)
		{
			Link2.CreateElementExtensions(si, "Link2");
		}
		if (List != null && List.Items != null && List.Items.Length > 0)
		{
			List.CreateElementExtensions(si);
		}
	}
}
