using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a property of a field; that is, a column, on a list. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FieldProperty : FieldMetadata
{
	private string m_propertyName;

	private string m_encode;

	/// <summary>Gets or sets the name of the field (column) property. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the property.</returns>
	public string PropertyName
	{
		get
		{
			return m_propertyName;
		}
		set
		{
			m_propertyName = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether the property is rendered as plain text or as HTML code. </summary>
	/// <returns>A <see cref="T:System.String" /> which specifies whether or not the property is rendered as simple text or as HTML code. </returns>
	public string Encode
	{
		get
		{
			return m_encode;
		}
		set
		{
			m_encode = value;
		}
	}

	/// <summary>Renders the property on the page. </summary>
	/// <param name="output">The object that writes the HTML that is rendered.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		if (string.IsNullOrEmpty(PropertyName))
		{
			throw new ArgumentException("PropertyName value is not specified.");
		}
		if (Encode == "HtmlEncodeAllowSimpleTextFormatting")
		{
			SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Field.GetProperty(PropertyName), output);
		}
		else if (base.List != null && base.List.BaseType == SPBaseType.Survey && PropertyName == "Title")
		{
			SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Field.GetProperty(PropertyName), output, allowHtmlTags: false);
		}
		else
		{
			SPHttpUtility.HtmlEncode(Field.GetProperty(PropertyName), output);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.FieldProperty" /> class. </summary>
	public FieldProperty()
	{
	}
}
