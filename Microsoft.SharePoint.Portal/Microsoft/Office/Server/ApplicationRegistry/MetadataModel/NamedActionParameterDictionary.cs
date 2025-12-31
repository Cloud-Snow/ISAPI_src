using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.ActionParameter" /> objects from the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NamedActionParameterDictionary : Dictionary<string, ActionParameter>
{
	/// <summary>Sets or returns the value of an item in the NamedActionParameterDictionary object.</summary>
	/// <returns>The name of the action parameter.</returns>
	/// <param name="actionParameterName">The name of the action parameter.</param>
	public new ActionParameter this[string actionParameterName]
	{
		get
		{
			if (actionParameterName == null)
			{
				throw new ArgumentNullException("actionParameterName");
			}
			if (actionParameterName.Length == 0 || actionParameterName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("actionParameterName", actionParameterName);
			}
			if (ContainsKey(actionParameterName))
			{
				return base[actionParameterName];
			}
			throw new MetadataObjectNotFoundException(typeof(ActionParameter), "Name=" + actionParameterName);
		}
		set
		{
			if (actionParameterName == null)
			{
				throw new ArgumentNullException("actionParameterName");
			}
			if (actionParameterName.Length == 0 || actionParameterName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("actionParameterName", actionParameterName);
			}
			if (value == null)
			{
				throw new ArgumentNullException("actionParameterName");
			}
			base[actionParameterName] = value;
		}
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.ActionParameter" /> objects.</summary>
	public NamedActionParameterDictionary()
	{
	}

	/// <summary>Creates a new dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.ActionParameter" /> objects of a specified size.</summary>
	/// <param name="size">Count of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.ActionParameter" /> objects.</param>
	public NamedActionParameterDictionary(int size)
		: base(size)
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.ActionParameter" /> objects.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected NamedActionParameterDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
