using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a column returned from the business application. This essentially wraps the TypeDescriptor describing the column in the metadata definition.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Field
{
	private TypeDescriptor typeDescriptor;

	/// <summary>Returns the name of the field.</summary>
	/// <returns>A string.</returns>
	public string Name => typeDescriptor.Name;

	/// <summary>Determines whether a field contains a localized display name.</summary>
	/// <returns>true if the field contains a localized display name; otherwise, false.</returns>
	public bool ContainsLocalizedDisplayName => typeDescriptor.ContainsLocalizedDisplayName();

	/// <summary>Returns the localized display name of the field.</summary>
	/// <returns>A string.</returns>
	public string LocalizedDisplayName => typeDescriptor.GetLocalizedDisplayName();

	/// <summary>Returns the underlying TypeDescriptor that represents the Field.</summary>
	/// <returns>A string</returns>
	public TypeDescriptor TypeDescriptor => typeDescriptor;

	/// <summary>Returns the default display name of the field.</summary>
	/// <returns>A string.</returns>
	public string DefaultDisplayName => typeDescriptor.GetDefaultDisplayName();

	/// <param name="typeDescriptor">The data type of the field.</param>
	public Field(TypeDescriptor typeDescriptor)
	{
		if (typeDescriptor == null)
		{
			throw new ArgumentNullException("typeDescriptor");
		}
		this.typeDescriptor = typeDescriptor;
	}
}
