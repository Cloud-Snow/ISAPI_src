using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.DocumentManagement.DocumentSets;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> snapshots.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class DocumentSetVersionCollection : IEnumerable<DocumentSetVersion>, IEnumerable
{
	private class Enumerator : IEnumerator
	{
		private DocumentSetVersionCollection m_base;

		private int m_index;

		object IEnumerator.Current => m_base[m_index];

		internal Enumerator(DocumentSetVersionCollection DocumentSetVersionCollection)
		{
			m_base = DocumentSetVersionCollection;
			m_index = -1;
		}

		bool IEnumerator.MoveNext()
		{
			m_index++;
			return m_index < m_base.Count;
		}

		void IEnumerator.Reset()
		{
			m_index = -1;
		}
	}

	private static class XmlSchema
	{
		public static class Items
		{
			public static class Item
			{
				public const string Title = "Item";

				public const string ItemId = "Id";

				public const string ItemGuid = "Guid";

				public const string ItemUrl = "Url";

				public const string ItemLinkToDoc = "LinkToDoc";
			}

			public const string Title = "Items";
		}

		public static class Snapshots
		{
			public static class Snapshot
			{
				public static class Fields
				{
					public static class Field
					{
						public const string Title = "Field";

						public const string Id = "Id";
					}

					public const string Title = "Fields";
				}

				public static class SnapshotItems
				{
					public static class SnapshotItem
					{
						public const string Title = "SnapshotItem";

						public const string Id = "Id";

						public const string Version = "Version";

						public const string LinkToDocUrl = "LinkToDocUrl";
					}

					public const string Title = "SnapshotItems";
				}

				public const string Title = "Snapshot";

				public const string Label = "Label";

				public const string Major = "Major";

				public const string Created = "Created";

				public const string By = "By";

				public const string Comments = "Comments";
			}

			public const string Title = "Snapshots";
		}

		public const string Title = "SnapshotCollection";

		public const string NextSnapshotNumber = "NextSnapshotNumber";

		public const string NextInternalId = "NextInternalId";
	}

	private const string VERSION_HISTORY_PROPERTY = "snapshots";

	private SPContentTypeId LINK_TO_DOCUMENT = new SPContentTypeId("0x01010A");

	private Guid URL_FIELD_GUID = new Guid("c29e077d-f466-4d8e-8bbe-72b66c5f205c");

	private bool m_isLoaded;

	private SPFolder m_docSetFolder;

	private SortedList<string, DocumentSetVersion> m_snapshotsCollection;

	private Dictionary<int, ContentItem> m_itemsDictionary;

	private int m_iNextSnapshotNumber;

	private int m_iNextInternalId;

	private XmlWriterSettings m_xmlWriterSettings;

	private Dictionary<Guid, int> m_listItemGuidToInternalIdMap;

	private Dictionary<string, int> m_listItemUrlToInternalIdMap;

	private Dictionary<string, string> m_itemVersionUrls;

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> objects in the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionCollection" /> list.</summary>
	/// <returns>An integer that specifies the number of <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> objects in the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionCollection" /> list.</returns>
	public int Count
	{
		get
		{
			if (!m_isLoaded)
			{
				Load();
			}
			return Snapshots.Count;
		}
	}

	/// <summary>Gets the specified <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> snapshot from the collection at the specified index.</summary>
	/// <returns>The specified <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> snapshot.</returns>
	/// <param name="index">An integer that specifies the desired <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> snapshot.</param>
	public DocumentSetVersion this[int index]
	{
		get
		{
			if (!m_isLoaded)
			{
				Load();
			}
			return Snapshots.Values[index];
		}
	}

	/// <summary>Gets the specified <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> snapshot from the collection with the specified version label.</summary>
	/// <returns>The specified <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> snapshot.</returns>
	/// <param name="label">A string that specifies the version label of the desired <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> snapshot.</param>
	public DocumentSetVersion this[string label]
	{
		get
		{
			if (!m_isLoaded)
			{
				Load();
			}
			return Snapshots[label];
		}
	}

	/// <summary>Get the root folder of the document set associated with this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionCollection" /> object.</summary>
	/// <returns>The root folder of the document set associated with this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionCollection" /> object.</returns>
	public SPFolder Folder
	{
		get
		{
			if (!m_isLoaded)
			{
				Load();
			}
			return m_docSetFolder;
		}
	}

	/// <summary>Gets the list containing the root folder of the document set associated with this collection.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPList" /> containing the root folder of the document set associated with this collection.</returns>
	public SPList List
	{
		get
		{
			if (!m_isLoaded)
			{
				Load();
			}
			return Folder.Item.ParentList;
		}
	}

	private SortedList<string, DocumentSetVersion> Snapshots
	{
		get
		{
			if (m_snapshotsCollection == null)
			{
				m_snapshotsCollection = new SortedList<string, DocumentSetVersion>(new DocumentSetVersionLabelComparer());
			}
			return m_snapshotsCollection;
		}
	}

	internal Dictionary<int, ContentItem> Items
	{
		get
		{
			if (m_itemsDictionary == null)
			{
				m_itemsDictionary = new Dictionary<int, ContentItem>();
			}
			return m_itemsDictionary;
		}
	}

	private int NextInternalId
	{
		get
		{
			return m_iNextInternalId;
		}
		set
		{
			m_iNextInternalId = value;
		}
	}

	private XmlWriterSettings WriterSettings
	{
		get
		{
			if (m_xmlWriterSettings == null)
			{
				m_xmlWriterSettings = new XmlWriterSettings();
				m_xmlWriterSettings.OmitXmlDeclaration = true;
				m_xmlWriterSettings.ConformanceLevel = ConformanceLevel.Document;
				m_xmlWriterSettings.NewLineOnAttributes = false;
				m_xmlWriterSettings.Indent = true;
				m_xmlWriterSettings.IndentChars = "\t";
				m_xmlWriterSettings.Encoding = Encoding.Unicode;
			}
			return m_xmlWriterSettings;
		}
	}

	private Dictionary<Guid, int> ListItemGuidToInternalIdMap
	{
		get
		{
			if (m_listItemGuidToInternalIdMap == null)
			{
				m_listItemGuidToInternalIdMap = new Dictionary<Guid, int>(Items.Count);
				foreach (KeyValuePair<int, ContentItem> item in Items)
				{
					ContentItem value = item.Value;
					m_listItemGuidToInternalIdMap.Add(value.ItemGuid, value.InternalId);
				}
			}
			return m_listItemGuidToInternalIdMap;
		}
	}

	private Dictionary<string, int> ListItemUrlToInternalIdMap
	{
		get
		{
			if (m_listItemUrlToInternalIdMap == null)
			{
				m_listItemUrlToInternalIdMap = new Dictionary<string, int>(Items.Count);
				foreach (KeyValuePair<int, ContentItem> item in Items)
				{
					ContentItem value = item.Value;
					if (!m_listItemUrlToInternalIdMap.ContainsKey(value.RelativeUrl))
					{
						m_listItemUrlToInternalIdMap.Add(value.RelativeUrl, value.InternalId);
					}
				}
			}
			return m_listItemUrlToInternalIdMap;
		}
	}

	internal Dictionary<string, string> ItemVersionUrls
	{
		get
		{
			if (m_itemVersionUrls == null)
			{
				m_itemVersionUrls = new Dictionary<string, string>(Items.Count);
			}
			return m_itemVersionUrls;
		}
	}

	internal DocumentSetVersionCollection(SPFolder docSetFolder)
	{
		if (docSetFolder == null)
		{
			throw new ArgumentNullException("docSetFolder");
		}
		if (docSetFolder.Item == null)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_FolderNotItemException, CultureInfo.CurrentUICulture), new object[1] { docSetFolder.Name }), "docSetFolder");
		}
		if (docSetFolder.Item.ParentList == null)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_ParentListNullException, CultureInfo.CurrentUICulture), new object[1] { docSetFolder.Name }), "docSetFolder");
		}
		m_docSetFolder = docSetFolder;
	}

	/// <summary>Adds a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> snapshot of the associated document set to the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionCollection" /> list.</summary>
	/// <param name="isLastMajor">true if only the last major version of the document set contents should be included in the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> object; false to include the last checked-in version (major or minor).</param>
	/// <param name="comments">User comments for the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionCollection" /> snapshot.</param>
	public void Add(bool isLastMajor, string comments)
	{
		using (new SPMonitoredScope("DocumentSetVersionCollection: Add", 2147483647u, new SPSqlQueryCounter()))
		{
			if (!m_isLoaded)
			{
				Load();
			}
			Folder.Item.CheckPermissions(SPBasePermissions.EditListItems);
			SPList list = List;
			if (!list.EnableVersioning)
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_MajorVersioningOffException, CultureInfo.CurrentUICulture), new object[1] { Folder.Name }), "isLastMajor");
			}
			if (!isLastMajor && !list.EnableMinorVersions)
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_MinorVersioningOffException, CultureInfo.CurrentUICulture), new object[1] { Folder.Name }), "isLastMajor");
			}
			DocumentSetVersion snapshot = new DocumentSetVersion(this, GenerateNextSnapshotLabel(), comments, isLastMajor, DateTime.Now, list.ParentWeb.CurrentUser.LoginName);
			try
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					using SPSite sPSite = new SPSite(list.ParentWeb.Site.ID);
					SPWeb sPWeb = sPSite.OpenWeb(list.ParentWeb.ID);
					SPList sPList = sPWeb.Lists[List.ID];
					SPFolder folder = sPList.GetItemById(Folder.Item.ID).Folder;
					ContentIterator contentIterator = new ContentIterator();
					contentIterator.ProcessItemsInFolder(sPList, folder, fRecursive: true, fIncludeFolderItems: false, delegate(SPListItem item)
					{
						if (!DocumentSet.ShouldSkipItem(item))
						{
							SPListItemVersion sPListItemVersion = null;
							using (new SPMonitoredScope("DocumentSetVersionCollection: Add - Search for right version for item - " + item.Url, 2147483647u, new SPSqlQueryCounter()))
							{
								if (isLastMajor)
								{
									if (item.HasPublishedVersion)
									{
										foreach (SPListItemVersion version in item.Versions)
										{
											if (version.Level == SPFileLevel.Published)
											{
												sPListItemVersion = version;
												break;
											}
										}
									}
								}
								else
								{
									foreach (SPListItemVersion version2 in item.Versions)
									{
										if (version2.Level != SPFileLevel.Checkout)
										{
											sPListItemVersion = version2;
											break;
										}
									}
								}
								if (sPListItemVersion == null)
								{
									return;
								}
							}
							bool flag = item.ContentTypeId.IsChildOf(LINK_TO_DOCUMENT);
							int value = 0;
							if (!ListItemGuidToInternalIdMap.TryGetValue(item.UniqueId, out value))
							{
								value = NextInternalId++;
								ListItemGuidToInternalIdMap.Add(item.UniqueId, value);
								Items.Add(value, new ContentItem(value, item.UniqueId, GetDocSetRelativeUrl(item.Url), flag, item));
							}
							else
							{
								ContentItem value2 = Items[value];
								value2.RelativeUrl = GetDocSetRelativeUrl(item.Url);
								Items[value] = value2;
							}
							DocumentSetVersionItem item2 = new DocumentSetVersionItem
							{
								InternalId = value,
								VersionLabel = sPListItemVersion.VersionLabel,
								IsItemFound = true
							};
							if (flag)
							{
								try
								{
									SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(item[URL_FIELD_GUID].ToString());
									item2.LinkToDocumentUrl = sPFieldUrlValue.Url;
								}
								catch (NullReferenceException)
								{
									item2.LinkToDocumentUrl = null;
								}
							}
							snapshot.Contents.Add(item2);
						}
					}, null);
					snapshot.Fields = GetSnapShotFields();
				});
			}
			catch
			{
				throw;
			}
			Snapshots.Add(snapshot.VersionLabel, snapshot);
			if (list.MajorVersionLimit > 0)
			{
				while (Count > list.MajorVersionLimit)
				{
					Snapshots.RemoveAt(Count - 1);
				}
			}
			Update();
		}
	}

	/// <summary>Restores a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> object to the collection.</summary>
	/// <returns>A <see cref="T:System.Collections.Hashtable" /> object that contains the file names and error information for document set items that could not be restored.</returns>
	/// <param name="label">A string that specifies the version label of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> to restore.</param>
	public Hashtable Restore(string label)
	{
		return Restore(label, null);
	}

	internal Hashtable Restore(string label, SPLongOperationState progressState)
	{
		using (new SPMonitoredScope("DocumentSetVersionCollection: Restore", 2147483647u, new SPSqlQueryCounter()))
		{
			if (string.IsNullOrEmpty(label))
			{
				throw new ArgumentNullException("label");
			}
			if (!Contains(label))
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_VersionLabelNotExistsException, CultureInfo.CurrentUICulture), new object[1] { label }), "label");
			}
			if (!m_isLoaded)
			{
				Load();
			}
			Folder.Item.CheckPermissions(SPBasePermissions.EditListItems);
			SPList list = List;
			if (!list.EnableVersioning)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_MajorVersioningOffException, CultureInfo.CurrentUICulture), new object[1] { Folder.Name }));
			}
			if (AreItemsCheckedout())
			{
				throw new InvalidOperationException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_CheckedOutItemsRestoreException, CultureInfo.CurrentUICulture));
			}
			DocumentSetVersion documentSetVersion = Snapshots[label];
			Add(!list.EnableMinorVersions, null);
			Hashtable hashtable = new Hashtable(documentSetVersion.Contents.Count);
			SPFileVersion fileVersion = null;
			SPListItemVersion listItemVersion = null;
			bool flag = false;
			for (int i = 0; i < documentSetVersion.Contents.Count; i++)
			{
				DocumentSetVersionItem documentSetVersionItem = documentSetVersion.Contents[i];
				using (new SPMonitoredScope("DocumentSetVersionCollection: Restore item - " + documentSetVersionItem.InternalId, 2147483647u, new SPSqlQueryCounter()))
				{
					ContentItem lookup = Items[documentSetVersionItem.InternalId];
					try
					{
						if (progressState != null)
						{
							DocumentSet.UpdateProgressText(progressState, string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_RestoreProgressStatus, CultureInfo.CurrentUICulture), new object[2]
							{
								i + 1,
								documentSetVersion.Contents.Count
							}));
						}
						if (lookup.Item != null)
						{
							if (!flag)
							{
								flag = true;
							}
							bool isItemAlreadyAtSpecifiedVersion = false;
							if (DoesSpecifiedItemVersionExist(lookup, documentSetVersionItem.VersionLabel, out fileVersion, out listItemVersion, out isItemAlreadyAtSpecifiedVersion))
							{
								if (isItemAlreadyAtSpecifiedVersion)
								{
									continue;
								}
								if (!list.ForceCheckout)
								{
									goto IL_0271;
								}
								using (EventReceiverUtility.GetDisabledEventFiringScope())
								{
									if (lookup.Item.File != null)
									{
										lookup.Item.File.CheckOut();
										goto IL_0271;
									}
									hashtable.Add(Path.GetFileName(lookup.RelativeUrl), DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_ItemNonAvailableRestoreException, CultureInfo.CurrentUICulture));
								}
								continue;
							}
							hashtable.Add(Path.GetFileName(lookup.Item.Name), string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_VersionNonAvailableRestoreException, CultureInfo.CurrentUICulture), new object[1] { documentSetVersionItem.VersionLabel }));
						}
						else
						{
							hashtable.Add(Path.GetFileName(lookup.RelativeUrl), DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_ItemNonAvailableRestoreException, CultureInfo.CurrentUICulture));
						}
						goto end_IL_0184;
						IL_0271:
						using (new SPMonitoredScope("DocumentSetVersionCollection: Restore item - " + documentSetVersionItem.InternalId + " - Running restore", 2147483647u, new SPSqlQueryCounter()))
						{
							if (fileVersion != null)
							{
								lookup.Item.File.Versions.RestoreByLabel(documentSetVersionItem.VersionLabel);
							}
							else
							{
								lookup.Item.Versions.RestoreByLabel(documentSetVersionItem.VersionLabel);
							}
						}
						if (list.ForceCheckout)
						{
							using (EventReceiverUtility.GetDisabledEventFiringScope())
							{
								lookup.Item.File.CheckIn(string.Empty);
							}
						}
						end_IL_0184:;
					}
					catch (Exception ex)
					{
						hashtable.Add(Path.GetFileName(lookup.RelativeUrl), ex.Message);
					}
				}
			}
			using (new SPMonitoredScope("DocumentSetVersionCollection: Restore - setting folder fields", 2147483647u, new SPSqlQueryCounter()))
			{
				foreach (DocumentSetVersionField field in documentSetVersion.Fields)
				{
					if (field.IsFieldFound)
					{
						try
						{
							DocumentSet.SetFieldValue(Folder.Item, field.Value, Folder.Item.Fields[field.Id]);
						}
						catch
						{
						}
					}
				}
				Folder.Item.SystemUpdate();
			}
			return hashtable;
		}
	}

	private static bool DoesSpecifiedItemVersionExist(ContentItem lookup, string versionLabel, out SPFileVersion fileVersion, out SPListItemVersion listItemVersion, out bool isItemAlreadyAtSpecifiedVersion)
	{
		fileVersion = null;
		listItemVersion = null;
		isItemAlreadyAtSpecifiedVersion = false;
		fileVersion = lookup.Item.File.Versions.GetVersionFromLabel(versionLabel);
		if (fileVersion == null)
		{
			listItemVersion = lookup.Item.Versions.GetVersionFromLabel(versionLabel);
		}
		bool result = fileVersion != null || listItemVersion != null;
		if (fileVersion != null)
		{
			isItemAlreadyAtSpecifiedVersion = fileVersion.VersionLabel.Equals(lookup.Item.File.UIVersionLabel, StringComparison.Ordinal);
		}
		else if (listItemVersion != null)
		{
			isItemAlreadyAtSpecifiedVersion = listItemVersion.VersionLabel.Equals(lookup.Item.Versions[0].VersionLabel, StringComparison.Ordinal);
		}
		return result;
	}

	internal bool AreItemsCheckedout()
	{
		Folder.Item.CheckPermissions(SPBasePermissions.ViewListItems);
		bool itemsAreCheckedOut = false;
		CommonUtilities.RunWithElevatedSiteAndWebEx(List.ParentWeb.Site, List.ParentWeb, allowUnsafeUpdates: false, isImpersonationStateCheckBypassed: false, delegate(SPSite superUserSite, SPWeb superUserWeb, bool isNewUserToken)
		{
			SPList sPList = superUserWeb.Lists[List.ID];
			SPFolder folder = sPList.GetItemById(Folder.Item.ID).Folder;
			itemsAreCheckedOut = CommonUtility.CheckIfListContains("<Where><IsNotNull><FieldRef Name='CheckoutUser'/></IsNotNull></Where>" + ContentIterator.ItemEnumerationOrderByPath, sPList, folder, fRecursive: true);
		});
		return itemsAreCheckedOut;
	}

	/// <summary>Deletes all <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> objects from the collection.</summary>
	public void DeleteAll()
	{
		if (!m_isLoaded)
		{
			Load();
		}
		Snapshots.Clear();
		Items.Clear();
		NextInternalId = 1;
		Update();
	}

	/// <summary>Determines whether the collection contains a document set snapshot with a specific version label.</summary>
	/// <returns>true if the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionCollection" /> includes a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSetVersion" /> object with the specified label; otherwise, false.</returns>
	/// <param name="label">A string that specifies the label to locate in the collection.</param>
	public bool Contains(string label)
	{
		if (string.IsNullOrEmpty(label))
		{
			throw new ArgumentNullException("label");
		}
		if (!m_isLoaded)
		{
			Load();
		}
		return Snapshots.ContainsKey(label);
	}

	/// <summary>Gets an enumerator that can be used to iterate through the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionCollection" /> instance.</summary>
	/// <returns>An enumerator that can be used to iterate through the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionCollection" /> instance.</returns>
	public IEnumerator GetEnumerator()
	{
		if (!m_isLoaded)
		{
			Load();
		}
		return new Enumerator(this);
	}

	IEnumerator<DocumentSetVersion> IEnumerable<DocumentSetVersion>.GetEnumerator()
	{
		return GetEnumerator() as IEnumerator<DocumentSetVersion>;
	}

	private void Load()
	{
		if (m_isLoaded)
		{
			return;
		}
		m_isLoaded = true;
		Folder.Item.CheckPermissions(SPBasePermissions.ViewListItems);
		if (!List.EnableVersioning)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_MajorVersioningOffException, CultureInfo.CurrentUICulture), new object[1] { Folder.Name }));
		}
		if (m_docSetFolder.Properties.Contains("snapshots"))
		{
			XmlReader reader = null;
			StringReader stringReader = null;
			try
			{
				stringReader = new StringReader((string)Folder.Properties["snapshots"]);
				reader = XmlReader.Create(stringReader);
				if (!reader.ReadToFollowing("SnapshotCollection"))
				{
					stringReader.Close();
					reader.Close();
					return;
				}
				while (reader.MoveToNextAttribute())
				{
					switch (reader.Name)
					{
					case "NextSnapshotNumber":
						m_iNextSnapshotNumber = int.Parse(reader.Value, CultureInfo.InvariantCulture);
						break;
					case "NextInternalId":
						NextInternalId = int.Parse(reader.Value, CultureInfo.InvariantCulture);
						break;
					}
				}
				ReadInContentItems(ref reader);
				CacheListItems();
				ReadInSnapshots(ref reader);
				return;
			}
			finally
			{
				reader?.Close();
				stringReader?.Close();
			}
		}
		m_iNextSnapshotNumber = 1;
		NextInternalId = 1;
	}

	private void ReadInContentItems(ref XmlReader reader)
	{
		if (reader.ReadToFollowing("Items") && reader.ReadToDescendant("Item"))
		{
			do
			{
				int num = int.Parse(reader.GetAttribute("Id"), CultureInfo.InvariantCulture);
				Guid guid = XmlConvert.ToGuid(reader.GetAttribute("Guid"));
				string attribute = reader.GetAttribute("Url");
				bool isLinkToDoc = bool.Parse(reader.GetAttribute("LinkToDoc"));
				Items.Add(num, new ContentItem(num, guid, attribute, isLinkToDoc, null));
			}
			while (reader.ReadToNextSibling("Item"));
		}
	}

	private void CacheListItems()
	{
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessItemsInFolder(List, Folder, fRecursive: true, fIncludeFolderItems: false, delegate(SPListItem item)
		{
			if (ListItemGuidToInternalIdMap.ContainsKey(item.UniqueId))
			{
				ContentItem value = Items[ListItemGuidToInternalIdMap[item.UniqueId]];
				value.Item = item;
				Items[ListItemGuidToInternalIdMap[item.UniqueId]] = value;
			}
			else if (ListItemUrlToInternalIdMap.ContainsKey(item.Url))
			{
				ContentItem value2 = Items[ListItemUrlToInternalIdMap[item.Url]];
				if (value2.Item == null)
				{
					value2.Item = item;
					value2.ItemGuid = item.UniqueId;
					Items[ListItemUrlToInternalIdMap[item.Url]] = value2;
				}
			}
		}, null);
	}

	private void ReadInSnapshots(ref XmlReader reader)
	{
		if (!reader.ReadToFollowing("Snapshot"))
		{
			return;
		}
		do
		{
			string attribute = reader.GetAttribute("Label");
			bool isLastMajor = bool.Parse(reader.GetAttribute("Major"));
			DateTime createdOn = DateTime.Parse(reader.GetAttribute("Created"), CultureInfo.InvariantCulture);
			string attribute2 = reader.GetAttribute("By");
			string comments = null;
			if (reader.ReadToFollowing("Comments") && reader.Read() && reader.NodeType == XmlNodeType.Text)
			{
				comments = reader.Value;
			}
			DocumentSetVersion snapshot = new DocumentSetVersion(this, attribute, comments, isLastMajor, createdOn, attribute2);
			ReadInSnapshotFields(ref reader, ref snapshot);
			ReadInSnapshotItems(ref reader, ref snapshot);
			Snapshots.Add(attribute, snapshot);
			while (reader.Read() && reader.Name != "Snapshot")
			{
			}
		}
		while (reader.ReadToNextSibling("Snapshot"));
	}

	private void ReadInSnapshotFields(ref XmlReader reader, ref DocumentSetVersion snapshot)
	{
		if (!reader.ReadToFollowing("Fields") || !reader.ReadToDescendant("Field"))
		{
			return;
		}
		List<DocumentSetVersionField> list = new List<DocumentSetVersionField>(10);
		do
		{
			DocumentSetVersionField item = new DocumentSetVersionField
			{
				Id = XmlConvert.ToGuid(reader.GetAttribute("Id"))
			};
			try
			{
				SPField sPField = Folder.Item.Fields[item.Id];
				if (reader.Read() && reader.NodeType == XmlNodeType.Text)
				{
					object obj = null;
					obj = (item.Value = ((sPField.Type != SPFieldType.DateTime || reader.Value == null) ? sPField.GetFieldValue(reader.Value) : ((object)DateTime.Parse(reader.Value, CultureInfo.InvariantCulture))));
					if (obj != null)
					{
						item.ValidatedString = sPField.GetValidatedString(item.Value);
					}
				}
				item.IsFieldFound = true;
				list.Add(item);
			}
			catch
			{
			}
			finally
			{
				if (reader.NodeType != XmlNodeType.Whitespace)
				{
					reader.Read();
				}
			}
		}
		while (reader.ReadToNextSibling("Field"));
		snapshot.Fields = list;
	}

	private void ReadInSnapshotItems(ref XmlReader reader, ref DocumentSetVersion snapshot)
	{
		if (!reader.ReadToFollowing("SnapshotItems") || !reader.ReadToDescendant("SnapshotItem"))
		{
			return;
		}
		List<DocumentSetVersionItem> list = new List<DocumentSetVersionItem>(10);
		do
		{
			DocumentSetVersionItem item = new DocumentSetVersionItem
			{
				InternalId = int.Parse(reader.GetAttribute("Id"), CultureInfo.InvariantCulture),
				VersionLabel = reader.GetAttribute("Version")
			};
			if (Items[item.InternalId].IsLinkToDoc)
			{
				item.LinkToDocumentUrl = reader.GetAttribute("LinkToDocUrl");
			}
			item.IsItemFound = Items[item.InternalId].Item != null;
			list.Add(item);
		}
		while (reader.ReadToNextSibling("SnapshotItem"));
		snapshot.Contents = list;
	}

	private void Update()
	{
		XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
		xmlWriterSettings.OmitXmlDeclaration = true;
		xmlWriterSettings.ConformanceLevel = ConformanceLevel.Document;
		xmlWriterSettings.NewLineOnAttributes = false;
		xmlWriterSettings.Indent = true;
		xmlWriterSettings.IndentChars = "\t";
		xmlWriterSettings.Encoding = Encoding.Unicode;
		XmlWriter xmlWriter = null;
		MemoryStream memoryStream = null;
		try
		{
			memoryStream = new MemoryStream();
			xmlWriter = XmlWriter.Create(memoryStream, WriterSettings);
			xmlWriter.WriteStartElement("SnapshotCollection");
			xmlWriter.WriteAttributeString("NextSnapshotNumber", m_iNextSnapshotNumber.ToString(CultureInfo.InvariantCulture));
			xmlWriter.WriteAttributeString("NextInternalId", NextInternalId.ToString(CultureInfo.InvariantCulture));
			xmlWriter.WriteStartElement("Items");
			foreach (KeyValuePair<int, ContentItem> item in Items)
			{
				ContentItem value = item.Value;
				xmlWriter.WriteStartElement("Item");
				xmlWriter.WriteAttributeString("Id", value.InternalId.ToString(CultureInfo.InvariantCulture));
				xmlWriter.WriteAttributeString("Guid", value.ItemGuid.ToString());
				xmlWriter.WriteAttributeString("Url", value.RelativeUrl);
				xmlWriter.WriteAttributeString("LinkToDoc", value.IsLinkToDoc.ToString(CultureInfo.InvariantCulture));
				xmlWriter.WriteEndElement();
			}
			xmlWriter.WriteEndElement();
			xmlWriter.WriteStartElement("Snapshots");
			foreach (DocumentSetVersion value3 in Snapshots.Values)
			{
				xmlWriter.WriteStartElement("Snapshot");
				xmlWriter.WriteAttributeString("Label", value3.VersionLabel);
				xmlWriter.WriteAttributeString("Major", value3.IsLastMajor.ToString(CultureInfo.InvariantCulture));
				xmlWriter.WriteAttributeString("Created", value3.Created.ToString(CultureInfo.InvariantCulture));
				xmlWriter.WriteAttributeString("By", value3.CreatedBy);
				xmlWriter.WriteStartElement("Comments");
				if (value3.Comments != null)
				{
					xmlWriter.WriteValue(value3.Comments);
				}
				xmlWriter.WriteEndElement();
				xmlWriter.WriteStartElement("Fields");
				foreach (DocumentSetVersionField field in value3.Fields)
				{
					xmlWriter.WriteStartElement("Field");
					xmlWriter.WriteAttributeString("Id", field.Id.ToString());
					if (field.Value != null)
					{
						if (field.Value is double)
						{
							xmlWriter.WriteValue(((double)field.Value).ToString(CultureInfo.InvariantCulture));
						}
						else if (field.Value is DateTime)
						{
							DateTime dateTime = (DateTime)field.Value;
							if (dateTime.Kind == DateTimeKind.Local)
							{
								dateTime = dateTime.ToUniversalTime();
							}
							xmlWriter.WriteValue(dateTime.ToString(CultureInfo.InvariantCulture));
						}
						else
						{
							string text = field.ValidatedString ?? field.Value.ToString();
							if (text == null)
							{
								text = string.Empty;
							}
							xmlWriter.WriteValue(text);
						}
					}
					xmlWriter.WriteEndElement();
				}
				xmlWriter.WriteEndElement();
				xmlWriter.WriteStartElement("SnapshotItems");
				foreach (DocumentSetVersionItem content in value3.Contents)
				{
					xmlWriter.WriteStartElement("SnapshotItem");
					xmlWriter.WriteAttributeString("Id", content.InternalId.ToString(CultureInfo.InvariantCulture));
					xmlWriter.WriteAttributeString("Version", content.VersionLabel);
					if (content.LinkToDocumentUrl != null)
					{
						xmlWriter.WriteAttributeString("LinkToDocUrl", content.LinkToDocumentUrl);
					}
					xmlWriter.WriteEndElement();
				}
				xmlWriter.WriteEndElement();
				xmlWriter.WriteEndElement();
			}
			xmlWriter.WriteEndElement();
			xmlWriter.WriteEndElement();
			xmlWriter.Flush();
			string value2 = Encoding.Unicode.GetString(memoryStream.ToArray()).Substring(1);
			if (!m_docSetFolder.Properties.Contains("snapshots"))
			{
				Folder.Properties.Add("snapshots", value2);
			}
			else
			{
				Folder.Properties["snapshots"] = value2;
			}
			using (new SPMonitoredScope("DocumentSetVersionCollection: Update - Running Folder Update", 2147483647u, new SPSqlQueryCounter()))
			{
				Folder.Update();
			}
			memoryStream.Close();
		}
		finally
		{
			xmlWriter?.Close();
			memoryStream?.Close();
		}
	}

	internal void Delete(string label)
	{
		if (!Snapshots.ContainsKey(label))
		{
			throw new InvalidOperationException("There is no such object in the collection");
		}
		Snapshots.Remove(label);
		Update();
	}

	private List<DocumentSetVersionField> GetSnapShotFields()
	{
		List<DocumentSetVersionField> list = new List<DocumentSetVersionField>(Folder.Item.Fields.Count);
		foreach (SPField field in Folder.Item.Fields)
		{
			if ((!field.ShowInDisplayForm.HasValue || field.ShowInDisplayForm.Value) && !field.Hidden && !field.ReadOnlyField && field.Type != SPFieldType.Attachments && field.Type != SPFieldType.Calculated && field.Type != SPFieldType.Computed && field.Type != SPFieldType.PageSeparator && Folder.Item.ContentType.Fields.ContainsField(field.InternalName))
			{
				DocumentSetVersionField item = new DocumentSetVersionField
				{
					Id = field.Id
				};
				object value = (item.Value = Folder.Item[field.Id]);
				item.ValidatedString = field.GetValidatedString(value);
				list.Add(item);
			}
		}
		return list;
	}

	internal void FixRenamedItemLink(SPListItem item, string beforeUrl)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (string.IsNullOrEmpty(beforeUrl))
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_ParentListNullException, CultureInfo.CurrentUICulture), new object[1] { item.Name }), "beforeUrl");
		}
		if (item.Url == beforeUrl || item.Folder != null || !(item.File.ParentFolder.Url == Folder.Url))
		{
			return;
		}
		beforeUrl = GetDocSetRelativeUrl(beforeUrl);
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(List.ParentWeb.Site.ID);
				SPWeb sPWeb = sPSite.OpenWeb(List.ParentWeb.ID);
				SPList sPList = sPWeb.Lists[List.ID];
				SPFolder folder = sPList.GetItemById(Folder.Item.ID).Folder;
				if (!folder.Properties.Contains("snapshots"))
				{
					return;
				}
				XmlReader xmlReader = null;
				XmlWriter xmlWriter = null;
				MemoryStream memoryStream = null;
				try
				{
					xmlReader = XmlReader.Create(new StringReader((string)Folder.Properties["snapshots"]));
					if (xmlReader.ReadToFollowing("SnapshotCollection"))
					{
						memoryStream = new MemoryStream();
						xmlWriter = XmlWriter.Create(memoryStream, WriterSettings);
						xmlWriter.WriteStartElement("SnapshotCollection");
						xmlWriter.WriteAttributes(xmlReader, defattr: true);
						if (xmlReader.ReadToFollowing("Items"))
						{
							xmlWriter.WriteStartElement("Items");
							if (xmlReader.ReadToFollowing("Item"))
							{
								do
								{
									string attribute = xmlReader.GetAttribute("Url");
									if (attribute == beforeUrl)
									{
										xmlWriter.WriteStartElement("Item");
										while (xmlReader.MoveToNextAttribute())
										{
											string name;
											if ((name = xmlReader.Name) != null && name == "Url")
											{
												xmlWriter.WriteAttributeString(xmlReader.Name, GetDocSetRelativeUrl(item.Url));
											}
											else
											{
												xmlWriter.WriteAttributeString(xmlReader.Name, xmlReader.Value);
											}
										}
										xmlWriter.WriteEndElement();
										break;
									}
									xmlWriter.WriteNode(xmlReader, defattr: true);
								}
								while (xmlReader.ReadToNextSibling("Item"));
							}
							while (xmlReader.NodeType != XmlNodeType.None)
							{
								xmlWriter.WriteNode(xmlReader, defattr: true);
							}
							xmlWriter.Flush();
							string value = Encoding.Unicode.GetString(memoryStream.ToArray()).Substring(1);
							if (!m_docSetFolder.Properties.Contains("snapshots"))
							{
								Folder.Properties.Add("snapshots", value);
							}
							else
							{
								Folder.Properties["snapshots"] = value;
							}
							Folder.Update();
						}
					}
				}
				finally
				{
					xmlReader?.Close();
					xmlWriter?.Close();
					memoryStream?.Close();
				}
			});
		}
		catch
		{
			throw;
		}
	}

	internal string GenerateNextSnapshotLabel()
	{
		if (!m_isLoaded)
		{
			Load();
		}
		return m_iNextSnapshotNumber++.ToString(CultureInfo.InvariantCulture);
	}

	internal string GetDocSetRelativeUrl(string itemUrl)
	{
		return itemUrl.Substring(Folder.Url.Length + 1);
	}

	internal string GetUrlFromDocSetRelativeUrl(string docSetRelativeUrl)
	{
		return SPUrlUtility.CombineUrl(Folder.Url, docSetRelativeUrl);
	}
}
