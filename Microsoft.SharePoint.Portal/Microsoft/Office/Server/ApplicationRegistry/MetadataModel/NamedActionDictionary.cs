using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Action" /> objects from the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NamedActionDictionary : Dictionary<string, Action>
{
	/// <summary>Sets or gets the value of an item in the NamedActionDictionary object.</summary>
	/// <returns>The name of the action.</returns>
	/// <param name="actionName">The name of the action.</param>
	public new Action this[string actionName]
	{
		get
		{
			if (actionName == null)
			{
				throw new ArgumentNullException("actionName");
			}
			if (actionName.Length == 0 || actionName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("actionName", actionName);
			}
			if (ContainsKey(actionName))
			{
				return base[actionName];
			}
			throw new MetadataObjectNotFoundException(typeof(Action), "Name=" + actionName);
		}
		set
		{
			if (actionName == null)
			{
				throw new ArgumentNullException("actionName");
			}
			if (actionName.Length == 0 || actionName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("actionName", actionName);
			}
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			base[actionName] = value;
		}
	}

	/// <summary>Creates a dictionary of Action objects.</summary>
	public NamedActionDictionary()
	{
	}

	/// <summary>Creates a dictionary of Action objects of a specified size.</summary>
	/// <param name="size">Count of actions.</param>
	public NamedActionDictionary(int size)
		: base(size)
	{
	}

	/// <summary>Creates a dictionary of actions.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected NamedActionDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
