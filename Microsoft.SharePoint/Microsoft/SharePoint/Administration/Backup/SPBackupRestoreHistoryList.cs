using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>A list of past backup and restore operations (including those that failed or were cancelled before finishing) for a particular backup location.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPBackupRestoreHistoryList
{
	private List<SPBackupRestoreHistoryObject> m_List;

	/// <summary>Gets the total number of items in the list. </summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the number of items in the list. </returns>
	public int Count => m_List.Count;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreHistoryObject" /> at the specified indexed location in the collection. </summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreHistoryObject" /> object at the specified index location.</returns>
	/// <param name="index">The indexed location of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreHistoryObject" /> object in the collection.</param>
	public SPBackupRestoreHistoryObject this[int index] => m_List[index];

	internal SPBackupRestoreHistoryList()
	{
		m_List = new List<SPBackupRestoreHistoryObject>();
	}

	internal void Clear()
	{
		m_List.Clear();
	}

	internal void Add(SPBackupRestoreHistoryObject treeNode)
	{
		m_List.Add(treeNode);
	}

	internal void Insert(int index, SPBackupRestoreHistoryObject treeNode)
	{
		m_List.Insert(index, treeNode);
	}
}
