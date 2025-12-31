using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> objects from the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NamedLobSystemDictionary : Dictionary<string, LobSystem>
{
	/// <summary>Sets or returns the value of an item in the NamedLobSystemDictionary object.</summary>
	/// <param name="lobSystemName">The name of the LobSystem objects.</param>
	public new LobSystem this[string lobSystemName]
	{
		get
		{
			if (lobSystemName == null)
			{
				throw new ArgumentNullException("lobSystemName");
			}
			if (lobSystemName.Length == 0 || lobSystemName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("lobSystemName", lobSystemName);
			}
			if (ContainsKey(lobSystemName))
			{
				return base[lobSystemName];
			}
			throw new MetadataObjectNotFoundException(typeof(LobSystem), "Name=" + lobSystemName);
		}
		set
		{
			if (lobSystemName == null)
			{
				throw new ArgumentNullException("lobSystemName");
			}
			if (lobSystemName.Length == 0 || lobSystemName.Length > 250)
			{
				throw new ArgumentOutOfRangeException("lobSystemName", lobSystemName);
			}
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			base[lobSystemName] = value;
		}
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> objects .</summary>
	public NamedLobSystemDictionary()
	{
	}

	/// <summary>Creates a dictionary of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> objectsof a specified size.</summary>
	/// <param name="size">Count of LobSystem objects. </param>
	public NamedLobSystemDictionary(int size)
		: base(size)
	{
	}

	/// <summary>Creates a dictionary of LobSystem objects.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected NamedLobSystemDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
