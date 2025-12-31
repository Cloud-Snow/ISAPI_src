using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPChangeToken" /> objects. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeTokenCollection : SPBaseCollection
{
	private Hashtable m_ht;

	private int m_version;

	internal override bool IsDirty => false;

	/// <summary>Gets the number of change tokens contained in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of change tokens.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_ht.Count;
		}
	}

	/// <summary>Gets the change token at the specified index in the collection of change token objects.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that represents the change token.</returns>
	/// <param name="iIndex">A 32-bit integer that specifies the index.</param>
	public SPChangeToken this[int iIndex]
	{
		get
		{
			if (iIndex < 0 || iIndex >= Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			IDictionaryEnumerator enumerator = m_ht.GetEnumerator();
			int num = 0;
			while (enumerator.MoveNext())
			{
				if (num == iIndex)
				{
					return (SPChangeToken)enumerator.Value;
				}
				num++;
			}
			throw new ArgumentOutOfRangeException();
		}
	}

	/// <summary>Gets the change token with the specified GUID from the collection of change token objects.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that represents the change token.</returns>
	/// <param name="scopeId">A System.Guid that identifies the change token.</param>
	public SPChangeToken this[Guid scopeId] => (SPChangeToken)m_ht[scopeId];

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPChangeTokenCollection" /> class. </summary>
	public SPChangeTokenCollection()
	{
		m_version = 1;
		m_ht = new Hashtable();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPChangeTokenCollection" /> class based on its serialized form.</summary>
	/// <param name="strChangeTokenCollection">A string containing the change token in its serialized form.</param>
	public SPChangeTokenCollection(string strChangeTokenCollection)
	{
		m_ht = new Hashtable();
		char[] separator = new char[1] { '$' };
		int num = 0;
		int num2 = 0;
		string[] array = strChangeTokenCollection.Split(separator);
		foreach (string text in array)
		{
			switch (num)
			{
			case 0:
				m_version = int.Parse(text, CultureInfo.InvariantCulture);
				break;
			case 1:
				num2 = int.Parse(text, CultureInfo.InvariantCulture);
				break;
			default:
			{
				SPChangeToken sPChangeToken = new SPChangeToken(text);
				m_ht.Add(sPChangeToken.ScopeId, sPChangeToken);
				break;
			}
			}
			num++;
		}
		if (num < 2)
		{
			throw new InvalidOperationException();
		}
		if (num2 != m_ht.Count)
		{
			throw new InvalidOperationException();
		}
		if (m_version != 1)
		{
			throw new InvalidOperationException();
		}
	}

	/// <summary>Adds a change token to the collection of change token objects.</summary>
	/// <param name="changeToken">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that represents the change token to create.</param>
	public void Add(SPChangeToken changeToken)
	{
		Add(changeToken, bOverWrite: false);
	}

	/// <summary>Adds a change token to the collection based on the specified change token object and a Boolean value that specifies whether or not to overwrite any existing change token for the <see cref="T:Microsoft.SharePoint.SPChange" /> object.</summary>
	/// <param name="changeToken">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that represents the change token to create.</param>
	/// <param name="bOverWrite">true to overwrite any existing change token for the <see cref="T:Microsoft.SharePoint.SPChange" /> object; otherwise, false.</param>
	public void Add(SPChangeToken changeToken, bool bOverWrite)
	{
		SPChangeToken sPChangeToken = (SPChangeToken)m_ht[changeToken.ScopeId];
		if (sPChangeToken != null)
		{
			if (!bOverWrite)
			{
				throw new ArgumentException(SPResource.GetString("DuplicateChangeToken"));
			}
			m_ht.Remove(changeToken.ScopeId);
		}
		m_ht.Add(changeToken.ScopeId, changeToken);
	}

	/// <summary>Deletes the change token object with the specified GUID from the collection.</summary>
	/// <param name="scopeId">A GUID that specifies the change token to delete.</param>
	public void Delete(Guid scopeId)
	{
		m_ht.Remove(scopeId);
	}

	/// <summary>Gets the serialized string representation of the change token collection.</summary>
	/// <returns>A string that contains the serialized string representation of the collection.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		string text = m_version.ToString(CultureInfo.InvariantCulture) + "$" + Count.ToString(CultureInfo.InvariantCulture);
		IDictionaryEnumerator enumerator = m_ht.GetEnumerator();
		while (enumerator.MoveNext())
		{
			text = text + "$" + ((SPChangeToken)enumerator.Value).ToString();
		}
		return text;
	}

	/// <param name="changeTokenColl1"></param>
	/// <param name="changeTokenColl2"></param>
	public static bool operator ==(SPChangeTokenCollection changeTokenColl1, SPChangeTokenCollection changeTokenColl2)
	{
		if ((object)changeTokenColl1 == null || (object)changeTokenColl2 == null)
		{
			return (object)changeTokenColl1 == changeTokenColl2;
		}
		if (changeTokenColl1.Count != changeTokenColl2.Count || changeTokenColl1.m_version != changeTokenColl2.m_version)
		{
			return false;
		}
		IDictionaryEnumerator enumerator = changeTokenColl1.m_ht.GetEnumerator();
		while (enumerator.MoveNext())
		{
			SPChangeToken sPChangeToken = changeTokenColl2[(Guid)enumerator.Key];
			if (sPChangeToken != (SPChangeToken)enumerator.Value)
			{
				return false;
			}
		}
		return true;
	}

	/// <param name="changeTokenColl1"></param>
	/// <param name="changeTokenColl2"></param>
	public static bool operator !=(SPChangeTokenCollection changeTokenColl1, SPChangeTokenCollection changeTokenColl2)
	{
		return !(changeTokenColl1 == changeTokenColl2);
	}

	/// <param name="o"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool Equals(object o)
	{
		try
		{
			return this == (SPChangeTokenCollection)o;
		}
		catch
		{
			return false;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		int num = m_version;
		IDictionaryEnumerator enumerator = m_ht.GetEnumerator();
		while (enumerator.MoveNext())
		{
			SPChangeToken sPChangeToken = (SPChangeToken)enumerator.Value;
			num ^= sPChangeToken.GetHashCode();
		}
		return num;
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
	}
}
