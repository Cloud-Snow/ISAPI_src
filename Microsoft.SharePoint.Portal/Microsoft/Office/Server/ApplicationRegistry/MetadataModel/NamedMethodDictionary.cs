using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Method" /> objectsfrom the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NamedMethodDictionary : Dictionary<string, Method>
{
	/// <summary>Sets or returns the value of an item in the NamedMethodDictionary object.</summary>
	/// <returns>The name of the method.</returns>
	/// <param name="methodName">The name of the method.</param>
	public new Method this[string methodName]
	{
		get
		{
			if (methodName == null)
			{
				throw new ArgumentNullException("methodName");
			}
			if (methodName.Length == 0 || methodName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("methodName", methodName);
			}
			if (ContainsKey(methodName))
			{
				return base[methodName];
			}
			throw new MetadataObjectNotFoundException(typeof(Method), "Name=" + methodName);
		}
		set
		{
			if (methodName == null)
			{
				throw new ArgumentNullException("methodName");
			}
			if (methodName.Length == 0 || methodName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("methodName", methodName);
			}
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			base[methodName] = value;
		}
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Method" /> objects.</summary>
	public NamedMethodDictionary()
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Method" /> objects of a specified size.</summary>
	/// <param name="size">Count of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Method" /> objects.</param>
	public NamedMethodDictionary(int size)
		: base(size)
	{
	}

	/// <summary>Creates a dictionary of methods.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected NamedMethodDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
