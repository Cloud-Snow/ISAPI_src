using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Infrastructure;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Represents a publishing-extensible field type for defining rich HTML content.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class HtmlField : BaseRichFieldType
{
	public override bool WikiLinking => true;

	/// <summary>Gets the type of the field value</summary>
	/// <returns>The type object.</returns>
	public override Type FieldValueType => typeof(string);

	/// <summary>Gets a <see cref="T:Microsoft.SharePoint.Publishing.Fields.RichHtmlField" /> control for editing values in this HtmlField property.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Publishing.Fields.HtmlField" /> control object.</returns>
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = ((!base.RichText) ? new NoteField() : new RichHtmlField());
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.HtmlField" /> object.</summary>
	/// <param name="fields">The collection of fields</param>
	/// <param name="fieldName">The name of the field to create from the <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object.</param>
	public HtmlField(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.HtmlField" /> object for addition to a field collection.</summary>
	/// <param name="fields">The collection of fields into which to add the field.</param>
	/// <param name="typeName">The name of the type of new field to add.</param>
	/// <param name="displayName">The display name for the new field.</param>
	public HtmlField(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	/// <summary>Gets the input HTML string value.</summary>
	/// <returns>Default is the string parameter.</returns>
	/// <param name="value">A string parameter.</param>
	public override object GetFieldValue(string value)
	{
		return value;
	}

	/// <summary>Gets the HTML string value with any reusable content sections expanded.</summary>
	/// <param name="value">The string to convert to HTML.</param>
	public override string GetFieldValueAsHtml(object value)
	{
		string text = value as string;
		if (!string.IsNullOrEmpty(text))
		{
			bool canCacheResults = true;
			return base.GetFieldValueAsHtml((object)HtmlEditorInternal.ConvertStorageFormatToViewFormat(text, out canCacheResults));
		}
		return base.GetFieldValueAsHtml(value);
	}

	/// <summary>Gets the string value with any reusable content sections expanded and all HTML tags removed.</summary>
	/// <param name="value">The string to convert to text.</param>
	public override string GetFieldValueAsText(object value)
	{
		return Microsoft.Office.Server.Infrastructure.SafeHtmlWrapper.StripHtmlToPlainText(GetFieldValueAsHtml(value));
	}
}
