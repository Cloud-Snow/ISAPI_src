using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Represents a field that contains <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkFieldValue" /> data.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SummaryLinkField : SPFieldMultiLineText
{
	/// <summary>Returns the field control object for editing <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkFieldValue" /> objects for this field type.</summary>
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new SummaryLinkFieldControl();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Returns typeof(<see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkFieldValue" />).</summary>
	/// <returns>An object of type System.Type representing the <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkFieldValue" /> type.</returns>
	public override Type FieldValueType => typeof(SummaryLinkFieldValue);

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkField" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkField" /> object.</param>
	/// <param name="fieldName">Name of the field to create.</param>
	public SummaryLinkField(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkField" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkField" /> object.</param>
	/// <param name="typeName">Name of the type of new field to add.</param>
	/// <param name="displayName">Display name for the new field.</param>
	public SummaryLinkField(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
		base.RichText = true;
		SetRichTextMode(SPRichTextMode.FullHtml);
	}

	protected override bool HasValue(object value)
	{
		bool result = false;
		if (value != null && value is SummaryLinkFieldValue summaryLinkFieldValue)
		{
			result = checked(summaryLinkFieldValue.SummaryLinks.Count - summaryLinkFieldValue.Groups.Count) > 0;
		}
		return result;
	}

	/// <summary>Returns a <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkFieldValue" /> object initialized with the <paramref name="value" /> parameter.</summary>
	/// <returns>An object of type <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkFieldValue" />.</returns>
	/// <param name="value">String initialization value.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		return new SummaryLinkFieldValue(value);
	}

	/// <summary>Converts the <paramref name="value" /> parameter into its serialized string representation.</summary>
	/// <returns>The string representation of the <paramref name="value" /> parameter.</returns>
	/// <param name="value">An object of type <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkFieldValue" />.</param>
	public override string GetFieldValueAsText(object value)
	{
		string result = string.Empty;
		if (value is SummaryLinkFieldValue summaryLinkFieldValue)
		{
			result = summaryLinkFieldValue.GetLinksAsText;
		}
		return result;
	}

	/// <summary>Converts the <paramref name="value " />parameter into its string representation formatted as HTML.</summary>
	/// <returns>An HTML string.</returns>
	/// <param name="value">An object of type <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkFieldValue" />.</param>
	public override string GetFieldValueAsHtml(object value)
	{
		string result = string.Empty;
		if (value is SummaryLinkFieldValue summaryLinkFieldValue)
		{
			result = summaryLinkFieldValue.GetLinksAsHtml;
		}
		return result;
	}

	/// <summary>Returns the serialized, validated string representation of the <paramref name="value" /> parameter.</summary>
	/// <returns>The serialized, validated string representation of the <paramref name="value" /> parameter.</returns>
	/// <param name="value">An object of type <see cref="T:Microsoft.SharePoint.Publishing.Fields.SummaryLinkFieldValue" />.</param>
	public override string GetValidatedString(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		return value.ToString();
	}
}
