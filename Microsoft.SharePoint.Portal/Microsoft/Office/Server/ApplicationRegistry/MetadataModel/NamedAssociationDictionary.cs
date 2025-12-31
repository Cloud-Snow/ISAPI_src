using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Association" /> objects from the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NamedAssociationDictionary : Dictionary<string, Association>
{
	/// <summary>Sets or returns the value of an item in the NamedAssociationDictionary object.</summary>
	/// <param name="associationName">The name of the association.</param>
	public new Association this[string associationName]
	{
		get
		{
			if (associationName == null)
			{
				throw new ArgumentNullException("associationName");
			}
			if (associationName.Length == 0 || associationName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("associationName", associationName);
			}
			if (ContainsKey(associationName))
			{
				return base[associationName];
			}
			throw new MetadataObjectNotFoundException(typeof(Association), "Name=" + associationName);
		}
		set
		{
			if (associationName == null)
			{
				throw new ArgumentNullException("associationName");
			}
			if (associationName.Length == 0 || associationName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("associationName", associationName);
			}
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			base[associationName] = value;
		}
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Association" /> objects.</summary>
	public NamedAssociationDictionary()
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Association" /> objects of a specified size.</summary>
	/// <param name="size">Count of associations.</param>
	public NamedAssociationDictionary(int size)
		: base(size)
	{
	}

	/// <summary>Creates a dictionary of associations.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected NamedAssociationDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
