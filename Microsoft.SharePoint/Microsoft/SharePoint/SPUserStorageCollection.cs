using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPUserStorage" /> objects used to maintain storage information for all users of a Web Part Page.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPUserStorageCollection : ReadOnlyCollectionBase
{
	private enum Fields
	{
		UserId,
		UserName,
		Length
	}

	private SPWeb m_web;

	private string m_serverRelativeUrl;

	private bool m_initialized;

	internal string ServerRelativeUrl => m_serverRelativeUrl;

	internal ArrayList UserStorageObjects
	{
		get
		{
			EnsureUserStorageData();
			return base.InnerList;
		}
	}

	/// <summary>Gets an object that is used to synchronize access to the collection.</summary>
	/// <returns>An object that is used to synchronize access to the collection.</returns>
	public object SyncRoot => this;

	/// <summary>Gets a Boolean value that indicates whether access to the collection is synchronized or thread-safe.</summary>
	/// <returns>true if access to the collection is synchronized; otherwise, false.</returns>
	public bool IsSynchronized => false;

	/// <summary>Gets the user-storage object at the specified index in the collection. In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPUserStorageCollection" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPUserStorage" /> object that represents the user storage.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPUserStorage this[int index] => (SPUserStorage)UserStorageObjects[index];

	/// <summary>Gets the number of user-storage objects in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of user-storage objects.</returns>
	public new int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			EnsureUserStorageData();
			return base.Count;
		}
	}

	internal SPUserStorageCollection(SPWeb web, string serverRelativeUrl)
	{
		m_web = web;
		m_serverRelativeUrl = serverRelativeUrl;
	}

	/// <summary>Returns an enumerator to iterate through the collection. </summary>
	/// <returns>A System.Collections.IEnumerator interface.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public new IEnumerator GetEnumerator()
	{
		EnsureUserStorageData();
		return base.GetEnumerator();
	}

	private void EnsureUserStorageData()
	{
		if (!m_initialized)
		{
			AddUserStorageInfo();
			m_initialized = true;
		}
	}

	/// <summary>Copies the elements of the collection to an array of user-storage objects, starting at the specified array index. </summary>
	/// <param name="userStorageArray">The array that is the destination of the elements copied from the collection. The array must have zero-based indexing.</param>
	/// <param name="index">The index in the array at which copying begins.</param>
	public void CopyTo(SPUserStorage[] userStorageArray, int index)
	{
		if (userStorageArray == null)
		{
			throw new ArgumentNullException();
		}
		for (int i = 0; i < Count; i++)
		{
			userStorageArray.SetValue(this[i], index + i);
		}
	}

	private void AddUserStorageInfo()
	{
		Utility.SplitUrl(ServerRelativeUrl, out var dirName, out var leafName);
		m_web.Request.GetUserStorageInfo(m_web.Url, dirName, leafName, out var pdwRowCount, out var pvarRowSet);
		if (pvarRowSet != null)
		{
			object[,] array = (object[,])pvarRowSet;
			for (int i = 0; i < pdwRowCount; i++)
			{
				SPUserStorage value = new SPUserStorage((long)array[2, i], (string)array[1, i], (int)array[0, i]);
				base.InnerList.Add(value);
			}
		}
	}
}
