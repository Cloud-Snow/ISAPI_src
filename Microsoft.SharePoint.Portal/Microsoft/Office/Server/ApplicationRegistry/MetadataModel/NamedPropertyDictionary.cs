using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a dictionary of Property objects from the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NamedPropertyDictionary : Dictionary<string, object>
{
	/// <summary>Sets or returns the value of an item in the NamedPropertyDictionary object.</summary>
	/// <returns>The name of the property.</returns>
	/// <param name="propertyName">The name of the property.</param>
	public new object this[string propertyName]
	{
		get
		{
			if (propertyName == null)
			{
				throw new ArgumentNullException("propertyName");
			}
			if (propertyName.Length == 0 || propertyName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("propertyName", propertyName);
			}
			if (ContainsKey(propertyName))
			{
				return base[propertyName];
			}
			throw new MetadataObjectNotFoundException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_NamedPropertyDictionary_cs0), new object[1] { propertyName }));
		}
		set
		{
			if (propertyName == null)
			{
				throw new ArgumentNullException("propertyName");
			}
			if (propertyName.Length == 0 || propertyName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("propertyName", propertyName);
			}
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			if (!(value is long) && !(value is int) && !(value is short) && !(value is byte) && !(value is bool) && !(value is double) && !(value is DateTime) && !(value is decimal) && !(value is float) && !(value is string) && !(value is byte[]) && !(value is uint) && !(value is ulong) && !(value is ushort) && !value.GetType().IsSerializable)
			{
				throw new InvalidCastException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_NamedPropertyDictionary_cs2), new object[1] { value.GetType().FullName }));
			}
			base[propertyName] = value;
		}
	}

	/// <summary>Creates a dictionary of Property objects.</summary>
	public NamedPropertyDictionary()
	{
	}

	/// <summary>Creates a dictionary of Property objects of a specified size.</summary>
	/// <param name="size">Count of properties.</param>
	public NamedPropertyDictionary(int size)
		: base(size)
	{
	}

	/// <summary>Creates a dictionary of Property objects.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected NamedPropertyDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
