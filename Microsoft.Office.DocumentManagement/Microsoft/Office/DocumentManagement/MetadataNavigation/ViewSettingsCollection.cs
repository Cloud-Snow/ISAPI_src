using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.DocumentManagement.MetadataNavigation;

internal sealed class ViewSettingsCollection : KeyedCollection<string, NodeViewSettings>
{
	private MetadataNavigationHierarchy m_hierarchy;

	private bool ensuredFolderUrls;

	internal MetadataNavigationHierarchy Hierarchy => m_hierarchy;

	internal bool IsRootLocation => Hierarchy == null;

	internal bool IsFolderHierarchy
	{
		get
		{
			if (Hierarchy != null)
			{
				return Hierarchy.IsFolderHierarchy;
			}
			return false;
		}
	}

	internal ViewSettingsCollection(MetadataNavigationItem mdnItem)
	{
		m_hierarchy = mdnItem as MetadataNavigationHierarchy;
	}

	internal ViewSettingsCollection()
	{
	}

	internal NodeViewSettings LookupNodeSettings(string uniqueNodeId)
	{
		if (Contains(uniqueNodeId))
		{
			return base[uniqueNodeId];
		}
		return null;
	}

	private void EnsureFolderUrls(SPList list)
	{
		if (!IsFolderHierarchy || ensuredFolderUrls)
		{
			return;
		}
		ensuredFolderUrls = true;
		if (base.Count == 0)
		{
			return;
		}
		using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "PLV CAML for list {0}", new object[1] { list.Title }), 100u, new SPSqlQueryCounter()))
		{
			StringBuilder stringBuilder = new StringBuilder();
			Dictionary<int, NodeViewSettings> dictionary = new Dictionary<int, NodeViewSettings>();
			using (IEnumerator<NodeViewSettings> enumerator = GetEnumerator())
			{
				while (enumerator.MoveNext())
				{
					NodeViewSettings current = enumerator.Current;
					if (!dictionary.ContainsKey(current.FolderId))
					{
						stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "<Value Type=\"Integer\">{0}</Value>", new object[1] { current.FolderId });
						dictionary.Add(current.FolderId, current);
					}
				}
			}
			string format = "<Where>\r\n<In>\r\n    <FieldRef Name=\"ID\"/> \r\n    <Values>{0}</Values>\r\n</In>\r\n</Where>";
			SPQuery sPQuery = new SPQuery();
			sPQuery.Query = string.Format(CultureInfo.InvariantCulture, format, new object[1] { stringBuilder });
			sPQuery.ViewFields = "<FieldRef Name=\"ID\"/>";
			sPQuery.ViewAttributes = "Scope=\"RecursiveAll\" ";
			sPQuery.RowLimit = (uint)base.Count;
			SPListItemCollection sPListItemCollection = list.GetItems(sPQuery);
			if (sPListItemCollection == null)
			{
				return;
			}
			foreach (SPListItem item in sPListItemCollection)
			{
				int iD = item.ID;
				if (dictionary.ContainsKey(item.ID))
				{
					NodeViewSettings nodeViewSettings = dictionary[iD];
					nodeViewSettings.FolderUrl = item.Url;
				}
			}
		}
	}

	internal NodeViewSettings LookupFolderNodeSettings(SPList list, string folderUrl)
	{
		NodeViewSettings result = null;
		EnsureFolderUrls(list);
		Dictionary<string, Guid> dictionary = new Dictionary<string, Guid>();
		using (IEnumerator<NodeViewSettings> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				NodeViewSettings current = enumerator.Current;
				if (current.FolderId == 0)
				{
					result = current;
				}
				if (!string.IsNullOrEmpty(current.FolderUrl) && !string.IsNullOrEmpty(current.UniqueNodeId))
				{
					Guid guid = StringUtility.ParseGuid(current.UniqueNodeId);
					if (guid != Guid.Empty)
					{
						dictionary.Add(current.FolderUrl.ToUpperInvariant(), guid);
					}
				}
			}
		}
		List<string> list2 = new List<string>(dictionary.Keys);
		list2.Sort();
		string text = UrlUtility.EnsureTrailingSlash(list.ParentWeb.ServerRelativeUrl);
		if (folderUrl.StartsWith(text, StringComparison.OrdinalIgnoreCase))
		{
			folderUrl = folderUrl.Substring(text.Length);
		}
		int num = list2.BinarySearch(folderUrl.ToUpperInvariant());
		if (num >= 0)
		{
			goto IL_0107;
		}
		num = ~num - 1;
		if (num >= 0)
		{
			string value = list2[num] + "/";
			if (folderUrl.StartsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				goto IL_0107;
			}
		}
		goto IL_012c;
		IL_0107:
		result = base[dictionary[list2[num]].ToString()];
		goto IL_012c;
		IL_012c:
		return result;
	}

	protected override string GetKeyForItem(NodeViewSettings nodeViewSettings)
	{
		if (nodeViewSettings != null)
		{
			return nodeViewSettings.UniqueNodeId;
		}
		return string.Empty;
	}
}
