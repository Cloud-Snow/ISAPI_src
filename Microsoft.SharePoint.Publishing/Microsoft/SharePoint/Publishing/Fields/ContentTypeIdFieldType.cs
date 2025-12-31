using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Represents a field containing <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" /> data.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentTypeIdFieldType : SPFieldMultiColumn
{
	/// <summary>Returns a <see cref="T: Microsoft.SharePoint.Publishing.Fields.ContentTypeIdField" /> Web control object for displaying and editing <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" /> objects for this field type.</summary>
	/// <returns>An object of type <see cref="T: Microsoft.SharePoint.Publishing.Fields.ContentTypeIdField" />.</returns>
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new ContentTypeIdField();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldType" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldType" />object.</param>
	/// <param name="fieldName">Name of the field to create.</param>
	public ContentTypeIdFieldType(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldType" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldType" /> object.</param>
	/// <param name="typeName">Name of the type of new field to add.</param>
	/// <param name="displayName">Display name for the new field.</param>
	public ContentTypeIdFieldType(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	/// <summary>Returns a <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" /> object initialized with the <paramref name="value" /> parameter.</summary>
	/// <returns>An object of type <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" />.</returns>
	/// <param name="value">The initialization value for the constructor of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" />.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		return new ContentTypeIdFieldValue(value);
	}

	/// <summary>Converts the <paramref name="value" /> parameter into a validated serialized string representing a <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" /> object.</summary>
	/// <returns>A string representation of the <paramref name="value" /> parameter.</returns>
	/// <param name="value">An object of type <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" />.</param>
	public override string GetValidatedString(object value)
	{
		ContentTypeIdFieldValue contentTypeIdFieldValue = value as ContentTypeIdFieldValue;
		if (base.Required && (contentTypeIdFieldValue == null || contentTypeIdFieldValue.IsEmpty))
		{
			throw new SPFieldValidationException(SPResource.GetString("MissingRequiredField"));
		}
		if (contentTypeIdFieldValue == null)
		{
			return string.Empty;
		}
		return contentTypeIdFieldValue.ToString();
	}
}
