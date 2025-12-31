using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObjectCollection" /> objects. </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPBackupRestoreObjectCollection : IEnumerable
{
	private ArrayList m_List;

	/// <summary>Gets the total number of objects in the collection. </summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the total number of objects in the collection.</returns>
	public int Count => m_List.Count;

	/// <summary>Returns the object at the specified index in the collection. </summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> object at the specified index.</returns>
	/// <param name="index">An <see cref="T:System.Int32" /> that specifies the index of the object in the collection.</param>
	public SPBackupRestoreObject this[int index] => (SPBackupRestoreObject)m_List[index];

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObjectCollection" /> class. </summary>
	public SPBackupRestoreObjectCollection()
	{
		m_List = new ArrayList();
	}

	/// <summary>Adds a new object to the collection. </summary>
	/// <param name="component">The object that is added.</param>
	public void Add(SPBackupRestoreObject component)
	{
		m_List.Add(component);
	}

	/// <summary>Returns an enumerator that can be used to iterate through the collection. </summary>
	/// <returns>An <see cref="T:System.Collections.IEnumerator" /> object.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator GetEnumerator()
	{
		return m_List.GetEnumerator();
	}

	internal void Remove(int index)
	{
		m_List.RemoveAt(index);
	}

	internal void Remove(SPBackupRestoreObject node)
	{
		m_List.Remove(node);
	}

	internal void AddFirst(SPBackupRestoreObject node)
	{
		m_List.Insert(0, node);
	}

	internal void Clear()
	{
		m_List.Clear();
	}
}
