using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> objects from the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NamedDataClassDictionary : Dictionary<string, DataClass>
{
	/// <summary>Sets or returns the value of an item in the NamedDataClassDictionary object.</summary>
	/// <param name="dataClassName">The name of the data class.</param>
	public new DataClass this[string dataClassName]
	{
		get
		{
			if (dataClassName == null)
			{
				throw new ArgumentNullException("dataClassName");
			}
			if (dataClassName.Length == 0 || dataClassName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("dataClassName", dataClassName);
			}
			if (ContainsKey(dataClassName))
			{
				return base[dataClassName];
			}
			throw new MetadataObjectNotFoundException(typeof(DataClass), "Name=" + dataClassName);
		}
		set
		{
			if (dataClassName == null)
			{
				throw new ArgumentNullException("dataClassName");
			}
			if (dataClassName.Length == 0 || dataClassName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("dataClassName", dataClassName);
			}
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			base[dataClassName] = value;
		}
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> objects.</summary>
	public NamedDataClassDictionary()
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> objects of a specified size.</summary>
	/// <param name="size">Count of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> objects.</param>
	public NamedDataClassDictionary(int size)
		: base(size)
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> objects.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected NamedDataClassDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
