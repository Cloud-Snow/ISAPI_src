using System;
using System.Collections;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPFileVersion" /> objects.</summary>
[ClientCallableType(Name = "FileVersionCollection", ServerTypeId = "3826e282-67a6-4861-88fb-474e8aac897b", CollectionIndexerMethodClientName = "GetById", CollectionChildItemType = typeof(SPFileVersion), SampleUrl = "{apiroot}/web/folders/getbyurl({folderrelativeurl})/files/getbyurl({filerelativeurl})/versions")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFileVersionCollection : SPBaseCollection
{
	private class VersionComparer : IComparer
	{
		int IComparer.Compare(object o1, object o2)
		{
			int num = VersionIdFromObject(o1);
			int value = VersionIdFromObject(o2);
			return num.CompareTo(value);
		}
	}

	private SPWeb m_Web;

	private SPFile m_File;

	private bool m_BeingDirtied;

	private SPFileLevel m_level;

	private Hashtable[] m_FileVersions;

	private int m_cVersions;

	/// <summary>Gets the SharePoint site to which the parent file for the collection belongs. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</returns>
	public SPWeb Web => m_Web;

	/// <summary>Gets the parent file object for the collection.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the parent file.</returns>
	public SPFile File => m_File;

	/// <summary>Gets the number of file version objects in the collection. </summary>
	/// <returns>An unsigned 32-bit integer that indicates the number of file version objects.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (m_FileVersions == null)
			{
				GetFileVersions();
			}
			return m_cVersions;
		}
	}

	internal override bool IsDirty => null == m_FileVersions;

	/// <summary>Gets the file version object at the specified index in the collection. In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPFileVersionCollection" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPFileVersion" /> object that represents the file version object.</returns>
	/// <param name="iIndex">A 32-bit integer that specifies the index.</param>
	public SPFileVersion this[int iIndex]
	{
		get
		{
			if (iIndex >= Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			return new SPFileVersion(this, iIndex);
		}
	}

	internal SPFileVersionCollection(SPWeb web, SPFile file)
	{
		m_Web = web;
		m_File = file;
		m_FileVersions = null;
		m_cVersions = 0;
		m_BeingDirtied = false;
		m_level = (SPFileLevel)0;
	}

	internal SPFileVersionCollection(SPWeb web, SPFile file, SPFileLevel lvl)
		: this(web, file)
	{
		m_level = lvl;
	}

	internal Hashtable GetProperties(int iIndex)
	{
		if (m_FileVersions == null)
		{
			GetFileVersions();
		}
		if (iIndex >= m_cVersions)
		{
			throw new ArgumentOutOfRangeException();
		}
		return m_FileVersions[iIndex];
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		if (m_FileVersions == null)
		{
			GetFileVersions();
		}
	}

	internal void Dirty()
	{
		m_FileVersions = null;
		if (!m_BeingDirtied)
		{
			m_BeingDirtied = true;
			m_File.Dirty();
			m_BeingDirtied = false;
		}
	}

	private void GetFileVersions()
	{
		object pvarVersions = null;
		uint pdwcVersions = 0u;
		m_Web.Request.GetFileVersions(m_Web.Url, m_File.Url, (byte)m_level, out pvarVersions, out pdwcVersions);
		m_cVersions = (int)pdwcVersions;
		object[,] array = (object[,])pvarVersions;
		m_FileVersions = new Hashtable[m_cVersions];
		for (int i = 0; i < m_cVersions; i++)
		{
			m_FileVersions[i] = SPUtility.HashtableFromArray(array[0, i]);
		}
	}

	internal static int VersionIdFromObject(object o)
	{
		if (o.GetType() == typeof(int))
		{
			return (int)o;
		}
		if (o.GetType() == typeof(Hashtable))
		{
			Hashtable hashtable = o as Hashtable;
			string text = (string)hashtable["vti_sourcecontrolversion"];
			if (text != null && text[0] == 'V')
			{
				return GetVersion(text.Substring(1));
			}
		}
		if (o.GetType() == typeof(string))
		{
			return GetVersion((string)o);
		}
		throw new ArgumentException();
	}

	/// <summary>Returns the file version object with the specified ID.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPFileVersion" /> object that represents the file version.</returns>
	/// <param name="versionid">A 32-bit integer that specifies the file version.</param>
	[ClientCallableMethod(Name = "GetById", CacheReturnValue = true, OperationType = OperationType.Read)]
	public SPFileVersion GetVersionFromID(int versionid)
	{
		if (m_FileVersions == null)
		{
			GetFileVersions();
		}
		int num = Array.BinarySearch(m_FileVersions, versionid, new VersionComparer());
		if (num < 0)
		{
			return null;
		}
		return this[num];
	}

	/// <summary>Returns the file version object that has the specified version label.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPFileVersion" /> object representing the file version.</returns>
	/// <param name="versionlabel">A string containing the version in the format n.n; for example, 3.1.</param>
	public SPFileVersion GetVersionFromLabel(string versionlabel)
	{
		int version = GetVersion(versionlabel);
		return GetVersionFromID(version);
	}

	/// <summary>Deletes the file version object with the specified integer ID from the collection.</summary>
	/// <param name="vid">A 32-bit integer that specifies the file version object to delete.</param>
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorType = typeof(FileNotFoundException), Condition = "The specified version label is invalid.")]
	[ClientCallable]
	public void DeleteByID([ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "Version Id cannot be zero.")] int vid)
	{
		try
		{
			m_Web.Request.DeleteFileVersion(m_Web.Url, m_File.Url, vid, 3u);
		}
		finally
		{
			Dirty();
		}
	}

	/// <summary>Deletes the file version object at the specified index in the collection. </summary>
	/// <param name="iIndex">A 32-bit integer that specifies the file version object to delete.</param>
	public void Delete(int iIndex)
	{
		DeleteByID(this[iIndex].ID);
	}

	internal static int GetVersion(string fileVersion)
	{
		string[] array = fileVersion.Split('.');
		int num = 0;
		int num2 = 0;
		num = int.Parse(array[0]);
		if (array.Length > 1)
		{
			num2 = int.Parse(array[1]);
		}
		if (num < 214783648 / SPFile.MAX_MINORVERSION && num >= 0 && num2 < SPFile.MAX_MINORVERSION && num2 >= 0 && (num != 0 || num2 != 0))
		{
			return num * SPFile.MAX_MINORVERSION + num2;
		}
		throw new ArgumentException();
	}

	/// <summary>Deletes the file version object with the specified version label.</summary>
	/// <param name="versionlabel">A string specifying the version in the format n.n; for example, 3.1.</param>
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorType = typeof(FileNotFoundException), Condition = "The specified version label is invalid.")]
	[ClientCallable]
	public void DeleteByLabel([ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "d", Value = "Version label must be the return value from VersionLabel property of a Microsoft.Sharepoint.Client.FileVersion object.")][ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty, Value = "Version label MUST not be empty")][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull, Value = "Version label MUST not be NULL")] string versionlabel)
	{
		int version = GetVersion(versionlabel);
		DeleteByID(version);
	}

	/// <summary>Deletes all the file version objects in the collection.</summary>
	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(SPException), ErrorCode = -2130575312, Condition = "The specified file URL is invalid.")]
	[ClientCallable]
	public void DeleteAll()
	{
		try
		{
			m_Web.Request.DeleteAllFileVersions(m_Web.Url, m_File.Url, bOnlyMinors: false, 3u);
		}
		finally
		{
			Dirty();
		}
	}

	/// <summary>Recycles all file version objects in the collection.</summary>
	public void RecycleAll()
	{
		try
		{
			m_Web.Request.DeleteAllFileVersions(m_Web.Url, m_File.Url, bOnlyMinors: false, 4u);
		}
		finally
		{
			Dirty();
		}
	}

	/// <summary>Deletes all the minor file version objects in the collection.</summary>
	public void DeleteAllMinorVersions()
	{
		try
		{
			m_Web.Request.DeleteAllFileVersions(m_Web.Url, m_File.Url, bOnlyMinors: true, 3u);
		}
		finally
		{
			Dirty();
		}
	}

	/// <summary>Recycles all minor file version objects in the collection.</summary>
	public void RecycleAllMinorVersions()
	{
		try
		{
			m_Web.Request.DeleteAllFileVersions(m_Web.Url, m_File.Url, bOnlyMinors: true, 4u);
		}
		finally
		{
			Dirty();
		}
	}

	/// <summary>Restores the file version object that has the specified integer ID to the collection.</summary>
	/// <param name="vid">A 32-bit integer that specifies the version to restore.</param>
	public void RestoreByID(int vid)
	{
		RestoreByID(vid, null);
	}

	public void RestoreByID(int vid, string bypassSharedLockId)
	{
		try
		{
			m_Web.Request.RestoreFileVersion(m_Web.Url, m_File.Url, vid, bypassSharedLockId);
		}
		finally
		{
			Dirty();
		}
	}

	/// <summary>Restores the file version object at the specified index in the collection.</summary>
	/// <param name="iIndex">A 32-bit integer that specifies the index of the version to restore.</param>
	public void Restore(int iIndex)
	{
		RestoreByID(this[iIndex].ID);
	}

	/// <summary>Restores the file version object that has the specified version label.</summary>
	/// <param name="versionlabel">A string containing the version in the format n.n, for example, 3.1.</param>
	[ClientCallable]
	public void RestoreByLabel([ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "d", Value = "Version label MUST be the return value from VersionLabel property of a Microsoft.Sharepoint.Client.FileVersion object.")][ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty, Value = "Version label MUST not be empty")][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull, Value = "Version label MUST not be NULL")] string versionlabel)
	{
		int version = GetVersion(versionlabel);
		RestoreByID(version);
	}
}
