using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Represents a field that contains <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /> data.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ImageField : BaseRichFieldType
{
	/// <summary>Returns a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.RichImageField" /> control for editing and displaying <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /> objects.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Publishing.WebControls.RichImageField" /> control object.</returns>
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			RichImageField richImageField = new RichImageField();
			richImageField.FieldName = base.InternalName;
			return richImageField;
		}
	}

	/// <summary>Returns an HTML string of an &lt;IMG&gt; tag with default property values representing a preview of <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /> data for fields of this type.</summary>
	/// <returns>An HTML string.</returns>
	public override object PreviewValueTyped
	{
		get
		{
			ImageFieldValue imageFieldValue = new ImageFieldValue();
			imageFieldValue.ImageUrl = "/_layouts/images/home.gif";
			return imageFieldValue.ToString();
		}
	}

	/// <summary>Returns typeof(<see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" />).</summary>
	/// <returns>An object of type System.Type representing the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /> type.</returns>
	public override Type FieldValueType => typeof(ImageFieldValue);

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageField" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" />object.</param>
	/// <param name="fieldName">Name of the field to create.</param>
	public ImageField(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageField" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /> object.</param>
	/// <param name="typeName">Name of the type of new field to add.</param>
	/// <param name="displayName">Display name for the new field.</param>
	public ImageField(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	/// <summary>Returns an <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /> object initialized with the HTML markup string <paramref name="value" /> parameter.</summary>
	/// <param name="value">HTML markup string for an &lt;IMG&gt; tag.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		return new ImageFieldValue(value);
	}

	/// <summary>Returns an HTML string corresponding to an &lt;IMG&gt; tag with properties as specified in the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /><paramref name="value" /> parameter.</summary>
	/// <returns>An HTML string. </returns>
	/// <param name="value">An object of type <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" />.</param>
	public override string GetValidatedString(object value)
	{
		if (value == null || string.Empty == value as string)
		{
			return string.Empty;
		}
		if (!(value is ImageFieldValue imageFieldValue))
		{
			return string.Empty;
		}
		return imageFieldValue.ToString();
	}
}
