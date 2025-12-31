using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides additional upgrade context.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPUpgradeContext : SPAutoSerializingObject
{
	[Persisted]
	private Dictionary<string, string> m_dictString;

	private Dictionary<Type, object> m_dictType;

	internal Dictionary<string, string> StringDictionary
	{
		get
		{
			if (m_dictString == null)
			{
				m_dictString = new Dictionary<string, string>();
			}
			return m_dictString;
		}
	}

	internal Dictionary<Type, object> TypeDictionary
	{
		get
		{
			if (m_dictType == null)
			{
				m_dictType = new Dictionary<Type, object>();
			}
			return m_dictType;
		}
	}

	/// <summary>Gets or sets the value of the associated key in the upgrade context.</summary>
	/// <returns>A string that contains the value associated with the key.</returns>
	/// <param name="key">A string that contains the key.</param>
	public string this[string key]
	{
		get
		{
			if (StringDictionary.TryGetValue(key, out var value))
			{
				return value;
			}
			return null;
		}
		set
		{
			StringDictionary[key] = value;
		}
	}

	/// <param name="key"></param>
	public object this[Type key]
	{
		get
		{
			if (TypeDictionary.TryGetValue(key, out var value))
			{
				return value;
			}
			return null;
		}
		set
		{
			TypeDictionary[key] = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.SPUpgradeContext" /> class.</summary>
	public SPUpgradeContext()
	{
	}

	/// <summary>Clears the upgrade context.</summary>
	public void Clear()
	{
		StringDictionary.Clear();
		TypeDictionary.Clear();
	}

	internal void EnsureAttribute(string name, Type type, object defaultValue)
	{
		object obj;
		if ((obj = this[name]) == null)
		{
			obj = defaultValue;
			this[name] = obj as string;
		}
		if (!obj.GetType().Equals(type))
		{
			throw new InvalidCastException();
		}
	}
}
