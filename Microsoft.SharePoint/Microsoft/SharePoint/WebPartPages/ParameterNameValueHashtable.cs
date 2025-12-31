using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>A collection of the name/value pairs and ad hoc filters that are used for parameters for the XSL/T value ParameterNameValueHashTable.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ParameterNameValueHashtable
{
	private Hashtable _coll;

	/// <summary>Returns the hash table that is the underlying data store of this object.</summary>
	public Hashtable Collection
	{
		get
		{
			if (_coll == null)
			{
				_coll = new Hashtable();
			}
			return _coll;
		}
	}

	/// <summary>Adds a key/value pair of strings to the collection. </summary>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public void Set(string key, string value)
	{
		Collection[key] = value;
	}

	/// <summary>Returns a string that is the value for the <paramref name="key" /> parameter that is passed in. </summary>
	/// <param name="key"></param>
	public string GetAt(string key)
	{
		object obj = Collection[key];
		if (obj == null)
		{
			return null;
		}
		return (string)obj;
	}

	public ParameterNameValueHashtable()
	{
	}
}
