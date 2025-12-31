using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Represents a field that contains <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" /> data.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class LinkField : BaseRichFieldType
{
	/// <summary>Returns a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.RichLinkField" /> control for editing and displaying <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" /> objects.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Publishing.WebControls.RichLinkField" /> control object.</returns>
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			RichLinkField richLinkField = new RichLinkField();
			richLinkField.FieldName = base.InternalName;
			return richLinkField;
		}
	}

	/// <summary>Returns typeof(<see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" />).</summary>
	/// <returns>An object of type System.Type.</returns>
	public override Type FieldValueType => typeof(LinkFieldValue);

	/// <summary>Returns an HTML string of an &lt;A&gt; tag with default property values representing a preview of <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" /> data for fields of this type.</summary>
	/// <returns>An HTML string.</returns>
	public override object PreviewValueTyped
	{
		get
		{
			LinkFieldValue linkFieldValue = new LinkFieldValue();
			linkFieldValue.NavigateUrl = "http://www.microsoft.com";
			linkFieldValue.Text = Resources.GetFormattedString("PreviewFieldValueLinkField", base.Title);
			return linkFieldValue.ToString();
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkField" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly created <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkField" /> object.</param>
	/// <param name="fieldName">Name of the field to create.</param>
	public LinkField(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkField" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly created <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkField" />object.</param>
	/// <param name="typeName">Name of the type of the created field.</param>
	/// <param name="displayName">Display name of the created field.</param>
	public LinkField(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	/// <summary>Returns a <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkField" /> object initialized with the HTML markup string <paramref name="value" /> parameter.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" /> object.</returns>
	/// <param name="value">HTML markup string for an &lt;A&gt; tag.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		return new LinkFieldValue(value);
	}

	/// <summary>Returns the HTML string corresponding to an &lt;A&gt; tag with properties as specified in the <paramref name="value" /> parameter.</summary>
	/// <returns>An HTML string.</returns>
	/// <param name="value">An object of type <see cref="T:Microsoft.SharePoint.Publishing.Fields.LinkFieldValue" />.</param>
	public override string GetValidatedString(object value)
	{
		if (value == null || string.Empty == value as string)
		{
			return string.Empty;
		}
		if (!(value is LinkFieldValue linkFieldValue))
		{
			return string.Empty;
		}
		return linkFieldValue.ToString();
	}
}
