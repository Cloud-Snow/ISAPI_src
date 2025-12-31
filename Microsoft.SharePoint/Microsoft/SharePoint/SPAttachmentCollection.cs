using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents the collection of attachments for a list item. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPAttachmentCollection : ICollection, IEnumerable
{
	private SPListItem m_spItem;

	private string m_strServerRelativeUrlPrefix;

	private string m_strFullUrlPrefix;

	private ArrayList m_Attachments;

	private ArrayList m_AttachmentsToBeDeleted;

	private ArrayList m_AttachmentsToBeRecycled;

	private ArrayList m_AttachmentNamesToBeDeleted;

	private ArrayList m_AttachmentNamesToBeRecycled;

	private ArrayList m_AttachmentsToBeAdded;

	/// <summary>Gets the URL for the directory that contains the collection. </summary>
	/// <returns>A string that contains the full path of the prefix for all attachments to the list item and that ends with a trailing forward slash (/). For example, if a list item in the Announcements list of a top-level Web site has the ID 101, the UrlPrefix property contains a URL in the format http://Server/Lists/Announcements/Attachments/101/.</returns>
	public string UrlPrefix
	{
		get
		{
			if (m_strFullUrlPrefix == null)
			{
				m_strFullUrlPrefix = m_spItem.ListItems.List.Lists.Web.Site.MakeFullUrl(m_strServerRelativeUrlPrefix);
				m_strFullUrlPrefix += "/";
			}
			return m_strFullUrlPrefix;
		}
	}

	/// <summary>Gets the number of attachments in the collection.</summary>
	/// <returns>A 32-bit integer that represents the number of attachments.</returns>
	public int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_Attachments.Count;
		}
	}

	internal string ServerRelativeUrlPrefix => m_strServerRelativeUrlPrefix;

	internal string FilesToBeDeleted => GetIDListString(m_AttachmentsToBeDeleted);

	internal string FilesToBeRecycled => GetIDListString(m_AttachmentsToBeRecycled);

	internal string FileNamesToBeDeleted => GetNameListString(m_AttachmentNamesToBeDeleted);

	internal string FileNamesToBeRecycled => GetNameListString(m_AttachmentNamesToBeRecycled);

	internal string[] FileNamesToBeAdded
	{
		get
		{
			string[] array = new string[m_AttachmentsToBeAdded.Count];
			for (int i = 0; i < m_AttachmentsToBeAdded.Count; i++)
			{
				array[i] = ((SPAttachment)m_AttachmentsToBeAdded[i]).FileName;
			}
			return array;
		}
	}

	internal object[] FileContentsToBeAdded
	{
		get
		{
			object[] array = new object[m_AttachmentsToBeAdded.Count];
			for (int i = 0; i < m_AttachmentsToBeAdded.Count; i++)
			{
				array[i] = ((SPAttachment)m_AttachmentsToBeAdded[i]).Data;
			}
			return array;
		}
	}

	/// <summary>Gets the file name of the attachment at the specified index in the collection. [C#] In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPAttachmentCollection" /> class.</summary>
	/// <returns>A string that contains the file name.</returns>
	/// <param name="iIndex">A 32-bit integer that specifies the index of the attachment.</param>
	public string this[int iIndex]
	{
		get
		{
			if (iIndex < 0 || iIndex >= Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			return GetAttachmentByIndex(iIndex).FileName;
		}
	}

	/// <summary>Gets an object that is used to synchronize access to the collection. </summary>
	/// <returns>An object that is used to synchronize access to the collection.</returns>
	public object SyncRoot
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_Attachments.SyncRoot;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether access to the collection is synchronized or thread safe. </summary>
	/// <returns>true if access to the collection is synchronized or thread safe; otherwise, false.</returns>
	public bool IsSynchronized
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_Attachments.IsSynchronized;
		}
	}

	internal SPAttachmentCollection(SPListItem spItem, string strServerRelativeUrlPrefix, uint uiRowCount, object[,] objArrAttachments)
	{
		m_spItem = spItem;
		m_strServerRelativeUrlPrefix = strServerRelativeUrlPrefix;
		m_Attachments = new ArrayList();
		m_AttachmentsToBeAdded = new ArrayList();
		m_AttachmentsToBeDeleted = new ArrayList();
		m_AttachmentsToBeRecycled = new ArrayList();
		m_AttachmentNamesToBeDeleted = new ArrayList();
		m_AttachmentNamesToBeRecycled = new ArrayList();
		if (m_strServerRelativeUrlPrefix != null)
		{
			for (int i = 0; i < uiRowCount; i++)
			{
				SPAttachment value = new SPAttachment((byte[])objArrAttachments[0, i], (string)objArrAttachments[1, i], null);
				m_Attachments.Add(value);
			}
		}
	}

	private static string GetIDListString(ArrayList list)
	{
		string text = null;
		foreach (Guid item in list)
		{
			text = text + item.ToString("D", CultureInfo.InvariantCulture) + ";";
		}
		return text;
	}

	private static string GetNameListString(ArrayList list)
	{
		string text = null;
		foreach (string item in list)
		{
			text = text + item + ";";
		}
		return text;
	}

	private int FindIndexByFileName(string FileName)
	{
		int num = 0;
		for (num = 0; num < Count && !SPUtility.StsCompareStrings(((SPAttachment)m_Attachments[num]).FileName, FileName); num++)
		{
		}
		return num;
	}

	private int FindIndexById(Guid rowId)
	{
		int num = 0;
		for (num = 0; num < Count && !(((SPAttachment)m_Attachments[num]).ROWID == rowId); num++)
		{
		}
		return num;
	}

	internal SPAttachment GetAttachmentByIndex(int iIndex)
	{
		if (iIndex < 0 || iIndex >= Count)
		{
			throw new ArgumentOutOfRangeException("iIndex");
		}
		return (SPAttachment)m_Attachments[iIndex];
	}

	internal void AddAttachment(string leafName, byte[] data)
	{
		SPAttachment value = new SPAttachment(null, leafName, data);
		m_Attachments.Add(value);
		m_AttachmentsToBeAdded.Add(value);
	}

	/// <summary>Adds the attachment that is represented by the specified file name and byte array to the list item without requiring an update to the parent list item. </summary>
	/// <returns>A string that contains the URL of the attachment.</returns>
	/// <param name="leafName">A string that specifies the name of the file to attach.</param>
	/// <param name="data">A byte array that contains the file to attach.</param>
	public string AddNow(string leafName, byte[] data)
	{
		if (m_strServerRelativeUrlPrefix == null)
		{
			throw new SPException(SPResource.GetString("AttachToNewItemError"));
		}
		if (data == null)
		{
			throw new ArgumentNullException();
		}
		string strUrl = m_strServerRelativeUrlPrefix + leafName;
		AddAttachment(leafName, data);
		SPModerationInformation moderationInformation = m_spItem.ModerationInformation;
		if (moderationInformation != null && moderationInformation.Status == SPModerationStatusType.Approved && m_spItem.ParentList.DoesUserHavePermissions(SPBasePermissions.ApproveItems))
		{
			moderationInformation.Status = SPModerationStatusType.Approved;
		}
		m_spItem.Update();
		return m_spItem.ListItems.List.Lists.Web.GetWebRelativeUrlFromUrl(strUrl);
	}

	/// <summary>Deletes the attachment with the specified file name from the collection without requiring an update to the parent list item. </summary>
	/// <param name="leafName">A string that contains the file name of the attachment to delete.</param>
	public void DeleteNow(string leafName)
	{
		Delete(leafName);
		SPModerationInformation moderationInformation = m_spItem.ModerationInformation;
		if (moderationInformation != null && moderationInformation.Status == SPModerationStatusType.Approved && m_spItem.ParentList.DoesUserHavePermissions(SPBasePermissions.ApproveItems))
		{
			moderationInformation.Status = SPModerationStatusType.Approved;
		}
		m_spItem.Update();
	}

	/// <summary>Recycles the attachment that is represented by the specified file name without requiring an update to the parent list item.</summary>
	/// <param name="leafName">A string that specifies the name of the attached file.</param>
	public void RecycleNow(string leafName)
	{
		Recycle(leafName);
		SPModerationInformation moderationInformation = m_spItem.ModerationInformation;
		if (moderationInformation != null && moderationInformation.Status == SPModerationStatusType.Approved && m_spItem.ParentList.DoesUserHavePermissions(SPBasePermissions.ApproveItems))
		{
			moderationInformation.Status = SPModerationStatusType.Approved;
		}
		m_spItem.Update();
	}

	/// <summary>Adds the attachment that is represented by the specified file name and byte array to the list item. </summary>
	/// <param name="leafName">A string that specifies the name of the file.</param>
	/// <param name="data">A byte array that contains the attachment.</param>
	public void Add(string leafName, byte[] data)
	{
		if (data == null)
		{
			throw new ArgumentNullException();
		}
		int num = FindIndexByFileName(leafName);
		if (num < Count)
		{
			throw new SPException(SPResource.GetString("FileNameExists"));
		}
		AddAttachment(leafName, data);
	}

	private void DeleteCore(string leafName, Guid attachmentRowId, ArrayList listDeleted, ArrayList listNamesDeleted)
	{
		int num = ((leafName == null) ? FindIndexById(attachmentRowId) : FindIndexByFileName(leafName));
		if (num >= Count)
		{
			throw new ArgumentOutOfRangeException((leafName != null) ? "leafName" : "attachmentRowId");
		}
		SPAttachment sPAttachment = (SPAttachment)m_Attachments[num];
		if (sPAttachment.ROWID != Guid.Empty)
		{
			listDeleted.Add(sPAttachment.ROWID);
			listNamesDeleted.Add(sPAttachment.FileName);
		}
		else
		{
			m_AttachmentsToBeAdded.Remove(sPAttachment);
		}
		m_Attachments.RemoveAt(num);
	}

	/// <summary>Deletes the attachment with the specified file name from the collection. </summary>
	/// <param name="leafName">A string that contains the file name of the attachment to delete.</param>
	public void Delete(string leafName)
	{
		DeleteCore(leafName, Guid.Empty, m_AttachmentsToBeDeleted, m_AttachmentNamesToBeDeleted);
	}

	internal void Delete(Guid attachmentRowId)
	{
		DeleteCore(null, attachmentRowId, m_AttachmentsToBeDeleted, m_AttachmentNamesToBeDeleted);
	}

	/// <summary>Recycles the attachment collection.</summary>
	/// <param name="leafName">A string that specifies the name of the attached file.</param>
	public void Recycle(string leafName)
	{
		DeleteCore(leafName, Guid.Empty, m_AttachmentsToBeRecycled, m_AttachmentNamesToBeRecycled);
	}

	internal void Recycle(Guid attachmentRowId)
	{
		DeleteCore(null, attachmentRowId, m_AttachmentsToBeRecycled, m_AttachmentNamesToBeRecycled);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	[SubsetCallableIncludeAsNotImplemented]
	void ICollection.CopyTo(Array array, int index)
	{
		m_Attachments.CopyTo(array, index);
	}

	/// <summary>Returns an enumerator to iterate through the collection. </summary>
	/// <returns>A System.Collections.IEnumerator interface.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator GetEnumerator()
	{
		return new SPAttachmentsEnumerator(m_Attachments.GetEnumerator());
	}
}
