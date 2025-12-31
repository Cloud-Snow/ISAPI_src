using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> objects from the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NamedLobSystemInstanceDictionary : Dictionary<string, LobSystemInstance>
{
	/// <summary>Sets or returns the value of an item in the NamedLobSystemDictionary object.</summary>
	/// <returns>The name of the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> object.</returns>
	/// <param name="lobSystemInstanceName">The name of the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> object.</param>
	public new LobSystemInstance this[string lobSystemInstanceName]
	{
		get
		{
			if (lobSystemInstanceName == null)
			{
				throw new ArgumentNullException("lobSystemInstanceName");
			}
			if (lobSystemInstanceName.Length == 0 || lobSystemInstanceName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("lobSystemInstanceName", lobSystemInstanceName);
			}
			if (ContainsKey(lobSystemInstanceName))
			{
				return base[lobSystemInstanceName];
			}
			throw new MetadataObjectNotFoundException(typeof(LobSystemInstance), "Name=" + lobSystemInstanceName);
		}
		set
		{
			if (lobSystemInstanceName == null)
			{
				throw new ArgumentNullException("lobSystemInstanceName");
			}
			if (lobSystemInstanceName.Length == 0 || lobSystemInstanceName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("lobSystemInstanceName", lobSystemInstanceName);
			}
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			base[lobSystemInstanceName] = value;
		}
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> objects.</summary>
	public NamedLobSystemInstanceDictionary()
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> objects of a specified size.</summary>
	/// <param name="size">Count of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> objects.</param>
	public NamedLobSystemInstanceDictionary(int size)
		: base(size)
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> objects.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected NamedLobSystemInstanceDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
