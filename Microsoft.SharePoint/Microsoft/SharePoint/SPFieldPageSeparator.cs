using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a field that is used to insert a page break in a survey list.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldPageSeparator : SPField
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldPageSeparator" /> class.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the page separator field.</param>
	/// <param name="fieldName">A string that contains the name of the new field.</param>
	public SPFieldPageSeparator(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldPageSeparator" /> class based on the specified field collection, type, and display name. Use this constructor to create a field that does not exist in the collection.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the page separator field.</param>
	/// <param name="typeName">A string that specifies the name of the field type definition, for example, SPFieldType.PageSeparator.ToString()</param>
	/// <param name="displayName">A string that contains the display name of the new field.</param>
	public SPFieldPageSeparator(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	internal SPFieldPageSeparator(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}
}
