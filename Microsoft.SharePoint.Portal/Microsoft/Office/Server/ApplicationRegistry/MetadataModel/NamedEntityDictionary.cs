using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Entity" /> objects from the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NamedEntityDictionary : Dictionary<string, Entity>
{
	/// <summary>Sets or returns the value of an item in the NamedEntityDictionary object.</summary>
	/// <returns>The name of the entity.</returns>
	/// <param name="entityName">The name of the entity.</param>
	public new Entity this[string entityName]
	{
		get
		{
			if (entityName == null)
			{
				throw new ArgumentNullException("entityName");
			}
			if (entityName.Length == 0 || entityName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("entityName", entityName);
			}
			if (ContainsKey(entityName))
			{
				return base[entityName];
			}
			throw new MetadataObjectNotFoundException(typeof(Entity), "Name=" + entityName);
		}
		set
		{
			if (entityName == null)
			{
				throw new ArgumentNullException("entityName");
			}
			if (entityName.Length == 0 || entityName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("entityName", entityName);
			}
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			base[entityName] = value;
		}
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Entity" /> objects.</summary>
	public NamedEntityDictionary()
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Entity" /> objects of a specified size.</summary>
	/// <param name="size">Count of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Entity" /> objects.</param>
	public NamedEntityDictionary(int size)
		: base(size)
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Entity" /> objects.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected NamedEntityDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
