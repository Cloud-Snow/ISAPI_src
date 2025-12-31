using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Indicates the abstract base class for rich, multi-line text field classes.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class BaseRichFieldType : SPFieldMultiLineText
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.BaseRichFieldType" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed object.</param>
	/// <param name="fieldName">Name of the field to create. </param>
	public BaseRichFieldType(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.BaseRichFieldType" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed object.</param>
	/// <param name="typeName">Name of the type of new field to add.</param>
	/// <param name="displayName">Display name for the new field.</param>
	public BaseRichFieldType(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
		base.RichText = true;
		SetRichTextMode(SPRichTextMode.ThemeHtml);
	}
}
