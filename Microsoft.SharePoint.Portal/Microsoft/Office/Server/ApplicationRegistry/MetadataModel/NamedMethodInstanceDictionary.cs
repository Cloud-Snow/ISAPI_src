using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> objects from the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NamedMethodInstanceDictionary : Dictionary<string, MethodInstance>
{
	/// <summary>Sets or returns the value of an item in the Dictionary object.</summary>
	/// <returns>The name of the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object.</returns>
	/// <param name="methodInstanceName">The name of the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object.</param>
	public new MethodInstance this[string methodInstanceName]
	{
		get
		{
			if (methodInstanceName == null)
			{
				throw new ArgumentNullException("methodInstanceName");
			}
			if (methodInstanceName.Length == 0 || methodInstanceName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("methodInstanceName", methodInstanceName);
			}
			if (ContainsKey(methodInstanceName))
			{
				return base[methodInstanceName];
			}
			throw new MetadataObjectNotFoundException(typeof(MethodInstance), "Name=" + methodInstanceName);
		}
		set
		{
			if (methodInstanceName == null)
			{
				throw new ArgumentNullException("methodInstanceName");
			}
			if (methodInstanceName.Length == 0 || methodInstanceName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("methodInstanceName", methodInstanceName);
			}
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			base[methodInstanceName] = value;
		}
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> objects.</summary>
	public NamedMethodInstanceDictionary()
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> objects of a specified size.</summary>
	/// <param name="size">Count of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> objects.</param>
	public NamedMethodInstanceDictionary(int size)
		: base(size)
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> objects.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected NamedMethodInstanceDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
