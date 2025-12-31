using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Web;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Meetings;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPListItem" /> objects.</summary>
[ClientCallableType(Name = "ListItemCollection", CollectionChildItemType = typeof(SPListItem), ServerTypeId = "{1722DF25-A4D3-44bb-A1C6-04DBB90E9D91}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPListItemCollection : SPBaseCollection, IEnumerable
{
	internal const string GuidFormat = "B";

	private const string IDFieldName = "ID";

	internal const string s_rsdataopen = "<rs:data ItemCount=\"";

	internal const string s_rsitemcountclose = "\"";

	internal const string s_rsdataclose = "</rs:data>";

	internal const string s_zrowopen = "<z:row ";

	private SPListItemCollectionPosition m_licpPos;

	private SPListItemCollectionPosition m_licpPosPrev;

	private string m_rowCount;

	private string m_filterLink;

	private SPListAllAttachments m_lAllAttachments;

	private SPList m_List;

	private ISPListItemCollection m_iCollection;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected int m_iRowCount;

	private int m_iColumnCount;

	private SPChunked2DObjectArray m_arrItemsData;

	private SPListItemRowset m_rowset;

	private bool[] m_arrDirtyItems;

	private bool m_bNeedToFetch = true;

	private bool m_bLoadingData;

	private bool m_bRecurrencePatternV3 = true;

	private Regex m_Regexpv3pattern;

	private bool m_bUsesProjectedFields;

	private string m_strSchema;

	private string m_strFields;

	internal SPFieldMap m_mapFields;

	private int m_iListVersion = -1;

	private SPQuery m_Query;

	private SPQuery m_querySrc;

	private SPFieldCollection m_Fields;

	private Hashtable m_htViewFields;

	private string m_strViewName;

	internal object[,] m_arrListScopeData;

	private int m_iListScopeRow = -1;

	private bool m_bAllProperties;

	private bool m_bAppendOnlyHistory;

	private Hashtable m_dictListScope;

	private bool m_bFetchRenderedView;

	private bool m_bUseManagedPipe;

	private string m_strQualifier;

	private SPChunkedStringBuffer m_strRenderedView;

	private int m_iAttachmentColNum;

	private uint m_uiUpdateVersion;

	private bool m_avoidUserLookupForSelect;

	private XmlDocument m_xdQueryView;

	internal List<int> m_mapRowOrdering;

	private List<string> m_lstColumnNames;

	internal Dictionary<string, int> m_dictColumnsUsed;

	private List<object[]> m_lstEntityData;

	internal List<int> m_searchBasedOrdering;

	private SPTimeZone m_timeZone;

	internal SPListItemCollection m_coll1;

	internal SPListItemCollection m_coll2;

	private SPListItemEntityMetadata m_listEntityMetadata;

	/// <summary>Gets a Boolean value that indicates whether the extended properties of the collection are serialized.</summary>
	/// <returns>true if the extended properties are serialized; otherwise, false.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedProperty)]
	protected bool XMLUseAllProperties
	{
		get
		{
			return m_bAllProperties;
		}
		set
		{
			m_bAllProperties = value;
		}
	}

	internal override bool IsDirty => m_bNeedToFetch;

	internal bool AvoidUserLookupForSelect
	{
		get
		{
			return m_avoidUserLookupForSelect;
		}
		set
		{
			m_avoidUserLookupForSelect = value;
		}
	}

	internal bool IsRecurrencePatternV3
	{
		get
		{
			return m_bRecurrencePatternV3;
		}
		set
		{
			m_bRecurrencePatternV3 = value;
		}
	}

	internal bool XMLAppendOnlyHistory
	{
		get
		{
			return m_bAppendOnlyHistory;
		}
		set
		{
			m_bAppendOnlyHistory = value;
		}
	}

	/// <summary>Gets an object that is used to obtain the next set of rows in a paged view of a list. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemCollectionPosition" /> object.</returns>
	[ClientCallable]
	public SPListItemCollectionPosition ListItemCollectionPosition
	{
		get
		{
			EnsureListItemsData();
			return m_licpPos;
		}
	}

	internal SPListItemEntityCollectionQuery EntitySetQuery { get; set; }

	internal SPListItemCollectionPosition PreviousPage
	{
		get
		{
			EnsureListItemsData();
			return m_licpPosPrev;
		}
	}

	internal string FilterLink
	{
		get
		{
			EnsureListItemsData();
			return m_filterLink;
		}
	}

	internal string RowCount
	{
		get
		{
			EnsureListItemsData();
			return m_rowCount;
		}
	}

	private bool UseBooleanDataType
	{
		get
		{
			if (m_Query != null)
			{
				return (m_Query.DataTableOptions & SPListGetDataTableOptions.UseBooleanDataType) != 0;
			}
			return false;
		}
	}

	private bool UseCalculatedDataType
	{
		get
		{
			if (m_Query != null)
			{
				return (m_Query.DataTableOptions & SPListGetDataTableOptions.UseCalculatedDataType) != 0;
			}
			return false;
		}
	}

	private bool RetrieveLookupIds
	{
		get
		{
			if (m_Query != null)
			{
				return (m_Query.DataTableOptions & SPListGetDataTableOptions.RetrieveLookupIdsOnly) != 0;
			}
			return false;
		}
	}

	private XmlDocument QueryViewXmlDocument
	{
		get
		{
			if (m_xdQueryView == null && QueryInternal != null)
			{
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(QueryInternal.ViewXml)))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				m_xdQueryView = xmlDocument;
			}
			return m_xdQueryView;
		}
	}

	public SPFieldCollection Fields
	{
		get
		{
			if (m_Fields == null)
			{
				m_Fields = new SPFieldCollection(this);
			}
			return m_Fields;
		}
	}

	/// <summary>Gets the parent list of the collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the parent list.</returns>
	public SPList List => m_List;

	internal bool UsesProjectedFields => m_bUsesProjectedFields;

	/// <summary>Gets the number of list items in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of list items.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			EnsureListItemsData();
			return m_iRowCount;
		}
	}

	/// <summary>Gets the schema that defines the XML that is returned by the <see cref="P:Microsoft.SharePoint.SPListItemCollection.Xml" /> property.</summary>
	/// <returns>A string that contains the schema in XMLDATA format.</returns>
	public string XmlDataSchema
	{
		get
		{
			EnsureListItemsData();
			return m_strSchema;
		}
	}

	/// <summary>Gets the number of fields that are represented in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of fields.</returns>
	public int NumberOfFields
	{
		get
		{
			EnsureListItemsData();
			return m_iColumnCount;
		}
	}

	/// <summary>Gets a collection of query field names.</summary>
	/// <returns>A StringCollection object that contains query field names.</returns>
	public StringCollection QueryFieldNames
	{
		get
		{
			if (HasExternalDataSource)
			{
				return new StringCollection();
			}
			EnsureFieldMap();
			return m_mapFields.FieldNames;
		}
	}

	internal SPQuery QueryInternal => m_Query;

	public SPQuery SourceQuery
	{
		get
		{
			if (m_querySrc == null)
			{
				m_querySrc = new SPQuery(m_Query);
			}
			return m_querySrc;
		}
	}

	internal object[,] ItemsData
	{
		get
		{
			EnsureListItemsData();
			return ConvertItemsDataTo2DArray();
		}
	}

	internal uint UpdateVersion => m_uiUpdateVersion;

	internal List<object[]> EntityTable
	{
		get
		{
			EnsureListItemsData();
			return m_lstEntityData;
		}
	}

	internal List<int> EntityRowOrdering
	{
		get
		{
			EnsureListItemsData();
			return m_mapRowOrdering;
		}
	}

	internal SPListItemEntityMetadata ListEntityMetadata
	{
		get
		{
			if (m_listEntityMetadata == null)
			{
				m_listEntityMetadata = new SPListItemEntityMetadata(this);
			}
			return m_listEntityMetadata;
		}
	}

	/// <summary>Gets all the data in the collection in XMLDATA format. </summary>
	/// <returns>A string that contains the data in XMLDATA format.</returns>
	public string Xml => GetXml(allowRichText: true);

	internal string ViewFields
	{
		get
		{
			if (m_mapFields == null)
			{
				return null;
			}
			StringBuilder stringBuilder = new StringBuilder();
			for (int i = 0; i < NumberOfFields; i++)
			{
				SPField fieldObject = m_mapFields.GetFieldObject(i);
				stringBuilder.AppendFormat("<FieldRef Name=\"{0}\" />", fieldObject.InternalName);
			}
			return stringBuilder.ToString();
		}
	}

	internal int ListVersion
	{
		get
		{
			if (m_mapFields == null)
			{
				return -1;
			}
			return m_iListVersion;
		}
	}

	internal List<string> RequestedSearchIDs
	{
		set
		{
			if (value == null)
			{
				return;
			}
			if (m_coll1 != null && m_coll2 != null)
			{
				m_coll1.RequestedSearchIDs = value;
				m_coll2.RequestedSearchIDs = value;
				return;
			}
			List<string> list = new List<string>(value);
			EnsureFieldMap();
			int columnNumber = GetColumnNumber("ID", bThrowException: false);
			if (-1 == columnNumber)
			{
				return;
			}
			List<string> list2 = new List<string>();
			if (m_rowset != null)
			{
				foreach (object[] row in m_rowset.Rows)
				{
					list2.Add(row[columnNumber] as string);
				}
			}
			else if (m_arrItemsData != null)
			{
				int dimension1Length = m_arrItemsData.Dimension1Length;
				for (int i = 0; i < dimension1Length; i++)
				{
					list2.Add(m_arrItemsData[columnNumber, i] as string);
				}
			}
			if (list2.Count <= 0)
			{
				return;
			}
			List<string> list3 = new List<string>(list.Count);
			foreach (string item in list)
			{
				if (list2.Contains(item))
				{
					list3.Add(item);
				}
			}
			m_searchBasedOrdering = new List<int>();
			int count = list2.Count;
			for (int j = 0; j < count; j++)
			{
				string text = list2[j];
				if (!string.IsNullOrEmpty(text))
				{
					m_searchBasedOrdering.Add(list3.IndexOf(text));
				}
			}
		}
	}

	/// <summary>Gets the list item at the specified index in the collection. In C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the item.</returns>
	/// <param name="iIndex">A 32-bit integer that specifies the index.</param>
	public SPListItem this[int iIndex]
	{
		get
		{
			SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.Index.Get");
			if (m_coll1 != null && m_coll2 != null)
			{
				if (iIndex < m_coll1.m_iRowCount)
				{
					return m_coll1[iIndex];
				}
				return m_coll2[iIndex - m_coll1.m_iRowCount];
			}
			SPListItem result = null;
			if (HasExternalDataSource)
			{
				if (EntityRowOrdering.Count > iIndex)
				{
					int index = EntityRowOrdering[iIndex];
					result = new SPListItem(this, EntityTable[index], m_dictColumnsUsed, iIndex);
				}
			}
			else
			{
				if (!SPContext.RenderingFromCurrentMetainfo || !SPContext.GettingItemFromCurrentContextItem)
				{
					EnsureListItemsData();
					if (iIndex < 0 || iIndex >= m_iRowCount)
					{
						throw new ArgumentOutOfRangeException();
					}
					EnsureListItemIsValid(iIndex);
				}
				result = ((m_iCollection == null) ? new SPListItem(this, iIndex) : m_iCollection.ItemFactory(iIndex));
			}
			return result;
		}
	}

	/// <summary>Gets the item object with the specified GUID from the collection. In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the item.</returns>
	/// <param name="uniqueId">A System.Guid objectthat specifies the GUID. </param>
	public SPListItem this[Guid uniqueId]
	{
		get
		{
			SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.Id.Guid.Get");
			if (HasExternalDataSource)
			{
				string text = SPResource.GetString("ExternalDataLists_UnsupportedListItemCollectionIndexer_Guid");
				ULS.SendTraceTag(1701065332u, ULSCat.msoulscat_WSS_Fields, ULSTraceLevel.High, text);
				throw new NotSupportedException(text);
			}
			EnsureListItemsData();
			EnsureFieldMap();
			int i = 0;
			int columnNumber = m_mapFields.GetColumnNumber("UniqueId");
			string text2 = uniqueId.ToString("B").ToLower();
			for (; i < m_iRowCount; i++)
			{
				string text3 = ((string)ReadRawValue(columnNumber, i)).ToLower();
				int num = SPUtility.StsBinaryCompareIndexOf(text3, ";#");
				if (num > 0 && text3.Substring(num + 2) == text2)
				{
					EnsureListItemIsValid(i);
					if (m_iCollection != null)
					{
						return m_iCollection.ItemFactory(i);
					}
					return new SPListItem(this, i);
				}
			}
			throw new ArgumentException();
		}
	}

	internal bool HasExternalDataSource
	{
		get
		{
			if (m_List != null)
			{
				return m_List.HasExternalDataSource;
			}
			return false;
		}
	}

	internal SPListItemCollection(SPList list, SPQuery query)
		: this(list, query, null)
	{
	}

	internal SPListItemCollection(SPList list, SPQuery query, string strViewName)
	{
		Init(list, query, strViewName);
	}

	internal SPListItemCollection(SPList list, SPQuery query, string strViewName, string strQualifer)
	{
		Init(list, query, strViewName);
		m_strQualifier = strQualifer;
		m_bFetchRenderedView = true;
	}

	internal SPListItemCollection()
	{
	}

	internal SPListItemCollection(SPListItemCollection coll1, SPListItemCollection coll2)
	{
		coll1.EnsureListItemsData();
		coll2.m_List.Lists.Web.Request.SetVar(SPAlternateUrl.ContextUri.OriginalString, "IsGroupRender", "1");
		coll2.EnsureListItemsData();
		m_coll1 = coll1;
		m_coll2 = coll2;
		m_strFields = coll2.m_strFields;
		m_List = coll2.m_List;
		m_strViewName = coll2.m_strViewName;
		m_licpPos = coll2.m_licpPos;
		m_licpPosPrev = coll2.m_licpPosPrev;
		m_rowCount = coll2.m_rowCount;
		m_filterLink = coll2.m_filterLink;
		m_iRowCount = coll1.m_iRowCount + coll2.m_iRowCount;
		m_arrDirtyItems = new bool[m_iRowCount];
		for (int i = 0; i < m_iRowCount; i++)
		{
			m_arrDirtyItems[i] = false;
		}
		m_bNeedToFetch = false;
	}

	/// <summary>Initializes the specified list, query, and view.  </summary>
	/// <param name="list">An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.  </param>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPQuery" /> object that represents the query.  </param>
	/// <param name="strViewName">A string that contains the GUID of the view.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected void Init(SPList list, SPQuery query, string strViewName)
	{
		if (query.FolderServerRelativeUrl_Client != null)
		{
			query.Folder = list.ParentWeb.GetFolder(query.FolderServerRelativeUrl_Client);
		}
		m_List = list;
		m_Query = query;
		if (m_Query != null)
		{
			m_Query.List = m_List;
		}
		m_strViewName = strViewName;
		m_iCollection = this as ISPListItemCollection;
	}

	internal void SetIsDirty(bool bDirty)
	{
		if (m_bNeedToFetch == bDirty)
		{
			return;
		}
		if (!bDirty)
		{
			if (m_arrItemsData != null)
			{
				m_bNeedToFetch = bDirty;
			}
		}
		else
		{
			m_bNeedToFetch = bDirty;
		}
	}

	internal void UpdateListItemPosition(string previousID, string nextID)
	{
		if (!string.IsNullOrWhiteSpace(nextID))
		{
			if (m_licpPos != null)
			{
				m_licpPos.PagingDict["p_ID"] = nextID;
				m_licpPos.PagingInfo = m_licpPos.SerializePagingInfo();
			}
			else
			{
				m_licpPos = new SPListItemCollectionPosition("Paged=TRUE&p_ID=" + nextID);
			}
		}
		else
		{
			m_licpPos = null;
		}
		if (!string.IsNullOrWhiteSpace(previousID))
		{
			if (m_licpPosPrev != null)
			{
				m_licpPosPrev.PagingDict["p_ID"] = previousID;
				m_licpPosPrev.PagingInfo = m_licpPosPrev.SerializePagingInfo();
			}
			else
			{
				m_licpPosPrev = new SPListItemCollectionPosition("Paged=TRUE&PagedPrev=TRUE&p_ID=" + previousID);
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override IEnumerator GetEnumerator()
	{
		IEnumerator enumerator = null;
		if (HasExternalDataSource)
		{
			return new SPEntityInstanceEnumerator(this);
		}
		if (IsDirty)
		{
			Undirty();
		}
		return new SPEnumerator(this);
	}

	private object[,] ConvertItemsDataTo2DArray()
	{
		object[,] array = new object[m_iColumnCount, m_iRowCount];
		for (int i = 0; i < m_iRowCount; i++)
		{
			for (int j = 0; j < m_iColumnCount; j++)
			{
				array[j, i] = m_arrItemsData[j, i];
			}
		}
		return array;
	}

	internal string GetXml(bool allowRichText)
	{
		return GetXml(allowRichText, null);
	}

	internal string GetXml(bool allowRichText, Hashtable changes)
	{
		XmlHelperFlags target = XmlHelperFlags.None;
		target = target.SetFlag(XmlHelperFlags.AllowRichText, allowRichText);
		using SPChunkedStringBuffer sPChunkedStringBuffer = GetXmlInternal(changes, target);
		return sPChunkedStringBuffer?.ToString();
	}

	internal SPChunkedStringBuffer GetXmlInternal(Hashtable changes, XmlHelperFlags flags)
	{
		EnsureListItemsData();
		EnsureFieldMap();
		int num = m_strSchema.LastIndexOf("</s:ElementType>", StringComparison.Ordinal);
		int num2 = ((num > 0) ? num : 0);
		num2 = num2 + 128 * m_iRowCount * m_iColumnCount + 4096;
		SPChunkedStringBuffer strXml = new SPChunkedStringBuffer(num2);
		if (num > 0)
		{
			strXml.Append(m_strSchema, 0, num);
		}
		StringCollection scPropertyNames = null;
		bool bAllProperties = m_bAllProperties;
		if (m_iRowCount > 0 && m_Query.IndividualProperties)
		{
			PropertiesHelper(ref strXml, ref scPropertyNames, ref bAllProperties);
		}
		strXml.Append("</s:ElementType></s:Schema>");
		if (m_Query.IncludeAllUserPermissions)
		{
			EnsureListScopeData();
			if (m_Query.IncludePermissions)
			{
				EnsureListScopeDict();
			}
			else
			{
				strXml.Append(ListScopeXmlHelper(flags));
			}
		}
		strXml.Append("<rs:data ItemCount=\"");
		strXml.Append(Count.ToString(CultureInfo.InvariantCulture));
		if (m_licpPos != null && m_licpPos.PagingInfo != null)
		{
			strXml.Append("\" ListItemCollectionPositionNext=\"");
			strXml.AppendHTMLText(m_licpPos.PagingInfo, bPreserveSpaces: false);
		}
		strXml.Append("\">\r\n");
		flags = flags.SetFlag(XmlHelperFlags.AddPermissions, m_Query.IncludePermissions);
		flags = flags.SetFlag(XmlHelperFlags.AddServerRedir, m_Query.IncludePermissions | m_Query.IncludeAllUserPermissions);
		flags = flags.SetFlag(XmlHelperFlags.AllProperties, bAllProperties);
		flags = flags.SetFlag(XmlHelperFlags.AppendOnlyHistory, m_bAppendOnlyHistory);
		for (int i = 0; i < Count; i++)
		{
			strXml.Append("   ");
			XmlHelperCore(ref strXml, i, scPropertyNames, null, changes, flags);
		}
		strXml.Append("</rs:data>\r\n</xml>");
		return strXml;
	}

	internal void SetListItemsStateAsDirty()
	{
		SetOnlyListItemsStateAsDirty();
		if (!m_bLoadingData)
		{
			m_List.Lists.SetListsStateAsDirty();
		}
	}

	internal void SetListItemStateAsDirty(int iIndex)
	{
		if (iIndex >= 0 && !HasExternalDataSource)
		{
			m_arrDirtyItems[iIndex] = true;
		}
	}

	internal void SetOnlyListItemsStateAsDirty()
	{
		m_bNeedToFetch = true;
	}

	internal void SetFileRefForDeleteDocLibItem(SPListItem item)
	{
		SPRequest request = m_List.Lists.Web.Request;
		string url = m_List.Lists.Web.Url;
		string text = (string)item.GetValue("FileRef");
		if (text == null)
		{
			throw new SPException(SPResource.GetString("MissingFileRef"));
		}
		request.ClearAllVars(url);
		request.SetVar(url, "owsfileref", text);
	}

	private int Int32FromByteArray(byte[] b, int i)
	{
		if (i + 4 > b.Length)
		{
			return 0;
		}
		return b[i] | (b[i + 1] << 8) | (b[i + 2] << 16) | (b[i + 3] << 24);
	}

	private ulong Uint64FromByteArray(byte[] b, int i)
	{
		if (i + 8 > b.Length)
		{
			return 0uL;
		}
		return b[i] | ((ulong)b[i + 1] << 8) | ((ulong)b[i + 2] << 16) | ((ulong)b[i + 3] << 24) | ((ulong)b[i + 4] << 32) | ((ulong)b[i + 5] << 40) | ((ulong)b[i + 6] << 48) | ((ulong)b[i + 7] << 56);
	}

	/// <summary>Returns the scope XML of the collection.  </summary>
	/// <returns>A string that contains the scope XML.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected string ListScopeXmlHelper()
	{
		return ListScopeXmlHelper(XmlHelperFlags.None);
	}

	internal string ListScopeXmlHelper(XmlHelperFlags flags)
	{
		m_List.CheckPermissions(SPBasePermissions.EnumeratePermissions);
		Hashtable hashtable = ((flags.HasFlag(XmlHelperFlags.TrimScopes) && m_iListScopeRow > 0 && !SPFarm.CheckFlag(ServerDebugFlags.DisableScopeIdTrimming)) ? new Hashtable(10) : null);
		if (hashtable != null)
		{
			EnsureFieldMap();
			if (m_mapFields != null)
			{
				int columnNumber = m_mapFields.GetColumnNumber("ScopeId", bThrow: false);
				if (columnNumber != -1)
				{
					int attachmentColNumber = GetAttachmentColNumber();
					hashtable.Add(m_List.SecurableObjectImpl.ScopeId, null);
					for (int i = 0; i < Count; i++)
					{
						string columnData = GetColumnData(i, columnNumber, attachmentColNumber);
						int num = SPUtility.StsBinaryCompareIndexOf(columnData, ";#");
						if (num <= 0)
						{
							hashtable = null;
							break;
						}
						string g = columnData.Substring(num + 2);
						try
						{
							Guid guid = new Guid(g);
							if (!hashtable.Contains(guid))
							{
								hashtable.Add(guid, null);
							}
						}
						catch (FormatException)
						{
							hashtable = null;
						}
						catch (OverflowException)
						{
							hashtable = null;
						}
						if (hashtable == null)
						{
							break;
						}
					}
				}
			}
			if (hashtable != null && hashtable.Count == 0)
			{
				hashtable = null;
			}
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<scopes>\r\n");
		for (int j = 0; j < m_iListScopeRow; j++)
		{
			Guid guid2 = new Guid((byte[])m_arrListScopeData[0, j]);
			byte[] array = (byte[])m_arrListScopeData[1, j];
			if (hashtable != null && !hashtable.Contains(guid2))
			{
				continue;
			}
			stringBuilder.Append("<scope id='{");
			stringBuilder.Append(guid2.ToString());
			stringBuilder.Append("}' >\r\n");
			if (array != null)
			{
				int num2 = Int32FromByteArray(array, 12);
				int num3 = 16;
				for (int k = 0; k < num2; k++)
				{
					int value = Int32FromByteArray(array, num3);
					num3 += 4;
					ulong num4 = Uint64FromByteArray(array, num3);
					num3 += 8;
					if (flags.HasFlag(XmlHelperFlags.IncludeDenyMask) && m_List.ParentWeb != null)
					{
						ulong denyPermissionsMask = (ulong)m_List.ParentWeb.Site.DenyPermissionsMask;
						num4 &= ~denyPermissionsMask;
					}
					stringBuilder.Append("<permission memberid='");
					stringBuilder.Append(value);
					stringBuilder.Append("' mask='");
					stringBuilder.Append(num4);
					stringBuilder.Append("' />\r\n");
				}
			}
			stringBuilder.Append("</scope>\r\n");
		}
		stringBuilder.Append("</scopes>\r\n");
		return stringBuilder.ToString();
	}

	/// <summary>Checks scope data for the items and, if necessary, updates it to ensure that the most current data is used.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected void EnsureListScopeData()
	{
		if (m_iListScopeRow == -1)
		{
			if (m_List.HasUniqueScopes)
			{
				uint pdwColCount = 0u;
				uint pdwRowCount = 0u;
				object pvarDataSet = null;
				SPWeb web = m_List.Lists.Web;
				SPRequest request = web.Request;
				request.GetListScopeDataAsSafeArray(web.Url, m_List.InternalName, out pdwColCount, out pdwRowCount, out pvarDataSet);
				m_arrListScopeData = (object[,])pvarDataSet;
				m_iListScopeRow = (int)pdwRowCount;
			}
			else
			{
				m_arrListScopeData = null;
				m_iListScopeRow = 0;
			}
		}
	}

	/// <summary>Checks the scope dictionary for the items and, if necessary, updates it to ensure that the most current data is used.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected void EnsureListScopeDict()
	{
		if (m_dictListScope == null && m_List.HasUniqueScopes)
		{
			m_dictListScope = new Hashtable();
			for (int i = 0; i < m_iListScopeRow; i++)
			{
				Guid guid = new Guid((byte[])m_arrListScopeData[0, i]);
				m_dictListScope[guid] = i;
			}
		}
	}

	/// <summary>Checks data for the items and, if necessary, updates the data to ensure it is current.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected void EnsureListItemsData()
	{
		if (!m_bNeedToFetch || m_List == null)
		{
			m_bNeedToFetch = false;
			return;
		}
		using (new SPMonitoredScope("EnsureListItemsData", 250u, new SPSqlQueryCounter(1)))
		{
			if (HasExternalDataSource)
			{
				string bdcidFirstRow = string.Empty;
				string bdcidNextPageFirstRow = string.Empty;
				EnsureEntityDataViewAndOrdering(ref bdcidFirstRow, ref bdcidNextPageFirstRow);
				m_iColumnCount = m_dictColumnsUsed.Count;
				if (m_Query.ListItemCollectionPosition != null)
				{
					if (!string.IsNullOrEmpty(bdcidNextPageFirstRow))
					{
						m_licpPos = new SPListItemCollectionPosition("Paged=TRUE&p_ID=" + bdcidNextPageFirstRow);
					}
					if (!string.IsNullOrEmpty(bdcidFirstRow))
					{
						m_licpPosPrev = new SPListItemCollectionPosition("Paged=TRUE&PagedPrev=TRUE&p_ID=" + bdcidFirstRow);
					}
				}
				m_strSchema = SPExternalList.GetSchemaXml(this);
				m_iRowCount = m_mapRowOrdering.Count;
			}
			else
			{
				SPWeb web = m_List.Lists.Web;
				SPRequest request = web.Request;
				bool flag = true;
				PrepareSPQueryOpt();
				if (m_Query.ListItemCollectionPosition != null)
				{
					IDictionaryEnumerator enumerator = m_Query.ListItemCollectionPosition.PagingDict.GetEnumerator();
					while (enumerator.MoveNext())
					{
						request.SetVar(web.Url, enumerator.Key.ToString(), enumerator.Value.ToString());
					}
				}
				if (m_Query.IncludeMandatoryColumns)
				{
					request.SetVar(web.Url, "MandatoryColumns", "TRUE");
				}
				else
				{
					request.SetVar(web.Url, "MandatoryColumns", null);
				}
				if (m_Query.ViewFieldsOnly)
				{
					request.SetVar(web.Url, "HtmlViewFieldsOnly", "1");
				}
				else
				{
					request.SetVar(web.Url, "HtmlViewFieldsOnly", null);
				}
				if (m_Query.RenderForDataView)
				{
					request.SetVar(web.Url, "RenderForDataView", m_Query.UseServerDataFormat ? "1" : "2");
				}
				else
				{
					request.SetVar(web.Url, "RenderForDataView", null);
				}
				try
				{
					flag = m_List.HasUniqueScopes;
				}
				catch
				{
					ULS.SendTraceTag(655755u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "SPListItemCollection.EnsureListItemData: exception checking for unique scopes. Skip the mostly managed pipe.");
				}
				if (m_Query.ConsiderManagedPipe && m_Query.SafeArrayFlags == SAFEARRAYFLAGS.SAFEARRAYFLAG_NONE && m_Query.CalendarDate == DateTime.MinValue && !m_Query.IncludeMandatoryColumns && m_Query.ViewFieldsOnly && (m_Query.DataTableOptions & SPListGetDataTableOptions.RetrieveLookupIdsOnly) != SPListGetDataTableOptions.None && (m_Query.DataTableOptions & SPListGetDataTableOptions.UseBooleanDataType) != SPListGetDataTableOptions.None && (m_Query.DataTableOptions & SPListGetDataTableOptions.UseCalculatedDataType) != SPListGetDataTableOptions.None && !string.IsNullOrEmpty(m_Query.ViewFields) && string.IsNullOrEmpty(m_Query.ViewAttributes) && m_List.BaseType != SPBaseType.DiscussionBoard && !QueryIncludesMultiValueLookup(m_Query.ViewFields) && !flag)
				{
					ULS.SendTraceTag(963012918u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "SPListItemCollection.EnsureListItemData: Retrieving data through the managed pipe.");
					m_bUseManagedPipe = true;
				}
				if (!m_bFetchRenderedView)
				{
					if (m_Query.Folder != null)
					{
						request.SetVar(web.Url, "RootFolder", (m_Query.Folder.Url == "*") ? m_Query.Folder.Url : m_Query.Folder.ServerRelativeUrl);
					}
					else
					{
						request.SetVar(web.Url, "RootFolder", null);
					}
				}
				if (m_Query.RecurrenceOrderBy)
				{
					request.SetVar(List.Lists.Web.Url, "RecurrenceOrderBy", "TRUE");
				}
				else
				{
					request.SetVar(List.Lists.Web.Url, "RecurrenceOrderBy", null);
				}
				if (m_Query.ExpandUserField && !AvoidUserLookupForSelect)
				{
					request.SetVar(web.Url, "ExpandUserField", "TRUE");
				}
				else
				{
					request.SetVar(web.Url, "ExpandUserField", null);
				}
				if (m_Query.MeetingInstanceId != -3)
				{
					request.SetVar(web.Url, "InstanceID", m_Query.MeetingInstanceId.ToString());
				}
				else
				{
					request.SetVar(web.Url, "InstanceID", null);
					if (SPMeeting.IsMeetingWorkspaceWeb(web))
					{
						web.MeetingInformation.InitInstanceInfo();
					}
				}
				if (m_Query.SingleItemId != 0)
				{
					request.SetVar(web.Url, "ID", m_Query.SingleItemId.ToString());
				}
				else
				{
					request.SetVar(web.Url, "ID", null);
				}
				if (m_Query.QueryOpt != SPQuery.SPQueryOpt.None)
				{
					request.SetVar(web.Url, "QueryOpt", ((uint)m_Query.QueryOpt).ToString(CultureInfo.InvariantCulture));
				}
				else
				{
					request.SetVar(web.Url, "QueryOpt", null);
				}
				if (m_Query.QueryThrottleMode != SPQueryThrottleOption.Default)
				{
					request.SetVar(web.Url, "ThrottleMode", ((uint)m_Query.QueryThrottleMode).ToString(CultureInfo.InvariantCulture));
				}
				else
				{
					request.SetVar(web.Url, "ThrottleMode", null);
				}
				if (m_Query.ExpandRecurrence && m_Query.CalendarDate != DateTime.MinValue)
				{
					request.SetVar(web.Url, "CalendarDate", string.Format(CultureInfo.InvariantCulture, "{0}-{1}-{2}", new object[3]
					{
						m_Query.CalendarDate.Year,
						m_Query.CalendarDate.Month,
						m_Query.CalendarDate.Day
					}));
				}
				string text = ((m_strViewName != null) ? null : m_Query.GetViewXml(bDontAddViewFieldsIfEmpty: true));
				if (AvoidUserLookupForSelect)
				{
					request.SetVar(web.Url, "AvoidUserLookupForSelect", "TRUE");
				}
				SPListItemSqlClient sPListItemSqlClient = null;
				SP2DSafeArrayWriter sP2DSafeArrayWriter = null;
				SPStringCallback sPStringCallback = null;
				SPStringCallback sPStringCallback2 = null;
				SPStringCallback sPStringCallback3 = null;
				SPStringCallback sPStringCallback4 = null;
				SPStringCallback sPStringCallback5 = new SPStringCallback();
				if (m_bUseManagedPipe)
				{
					sPListItemSqlClient = new SPListItemSqlClient(m_Query.RowLimit);
				}
				else
				{
					sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
					sPStringCallback = new SPStringCallback();
					sPStringCallback2 = new SPStringCallback();
					sPStringCallback3 = new SPStringCallback();
					sPStringCallback4 = new SPStringCallback();
				}
				string text2;
				try
				{
					bool pbMaximalView;
					if (m_bFetchRenderedView)
					{
						m_strRenderedView = new SPChunkedStringBuffer();
						SPChunkedStringCallback pDataCallback = new SPChunkedStringCallback(m_strRenderedView);
						m_Query.CacheRowsetAndId = true;
						request.GetListItemDataAndRenderedViewWithCallback(web.Url, m_List.InternalName, m_strViewName, text, m_Query.SafeArrayFlags, m_strQualifier, sP2DSafeArrayWriter, sPStringCallback, sPStringCallback5, pDataCallback, out pbMaximalView);
					}
					else
					{
						request.GetListItemDataWithCallback2(sPListItemSqlClient, web.Url, m_List.InternalName, m_strViewName, text, m_Query.SafeArrayFlags, sP2DSafeArrayWriter, sPStringCallback, sPStringCallback2, sPStringCallback3, sPStringCallback5, sPStringCallback4, out pbMaximalView);
					}
					m_bUsesProjectedFields = !string.IsNullOrEmpty(m_Query.ProjectedFields);
					if (m_bUseManagedPipe)
					{
						m_rowset = sPListItemSqlClient.Rowset;
						text2 = m_rowset.PagingInfo;
						m_iColumnCount = (int)m_rowset.ColumnCount;
						m_iRowCount = (int)m_rowset.RowCount;
					}
					else
					{
						text2 = sPStringCallback.StringResult;
						m_arrItemsData = sP2DSafeArrayWriter.ChunkedDataArray;
						m_iColumnCount = sP2DSafeArrayWriter.ColumnCount;
						m_iRowCount = sP2DSafeArrayWriter.RowCount;
					}
					PerfEnsureListItemData usageEvent = new PerfEnsureListItemData(m_bUseManagedPipe, m_iRowCount, m_iColumnCount, m_List.InternalName, m_strViewName);
					SPSimpleUsageEventLog.WriteLog(usageEvent);
					ULS.SendTraceTag(6174031u, ULSCat.msoulscat_WSS_Performance, ULSTraceLevel.Verbose, "EnsureListItemData finished. ViewXml: '{0}'", text);
				}
				catch (SPQueryThrottledException ex)
				{
					if (ex.ErrorCode == -2147024749)
					{
						ULS.SendTraceTag(1668231784u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.High, "Query exceeds lookup column threshold. List: {0}, View: '{1}', ViewXml: '{2}'", m_List.InternalName, m_strViewName, text);
					}
					else
					{
						ULS.SendTraceTag(875983465u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.High, "Big list slow query. List: {0}, View: '{1}', ViewXml: '{2}'", m_List.InternalName, m_strViewName, text);
					}
					throw;
				}
				finally
				{
					if (sPListItemSqlClient != null)
					{
						sPListItemSqlClient.Dispose();
						sPListItemSqlClient = null;
					}
				}
				if (!m_Query.RenderForDataView)
				{
					m_strSchema = sPStringCallback5.StringResult;
				}
				else
				{
					m_strFields = sPStringCallback5.StringResult;
				}
				if (text2.Length > 0)
				{
					m_licpPos = new SPListItemCollectionPosition(text2);
				}
				if (sPStringCallback2 != null && !string.IsNullOrEmpty(sPStringCallback2.StringResult))
				{
					m_licpPosPrev = new SPListItemCollectionPosition(sPStringCallback2.StringResult);
				}
				if (sPStringCallback4 != null && !string.IsNullOrEmpty(sPStringCallback4.StringResult))
				{
					m_rowCount = sPStringCallback4.StringResult;
				}
				if (sPStringCallback3 != null && !string.IsNullOrEmpty(sPStringCallback3.StringResult))
				{
					m_filterLink = sPStringCallback3.StringResult;
				}
				m_arrDirtyItems = new bool[m_iRowCount];
				for (int i = 0; i < m_iRowCount; i++)
				{
					m_arrDirtyItems[i] = false;
				}
				m_uiUpdateVersion++;
			}
			m_bNeedToFetch = false;
		}
	}

	private bool ReadXmlNode(XmlReader xrdr, string strName, XmlNodeType type = XmlNodeType.Element)
	{
		bool flag = xrdr.Read();
		if (flag)
		{
			flag = xrdr.NodeType == type && xrdr.Name == strName;
		}
		return flag;
	}

	private void PrepareSPQueryOpt()
	{
		if (m_Query == null || m_List == null || !m_List.IsThrottled)
		{
			return;
		}
		SPQuery.SPQueryOpt sPQueryOpt = SPQuery.SPQueryOpt.None;
		bool flag = m_Query.QueryOpt == SPQuery.SPQueryOpt.None;
		bool flag2 = false;
		if (!flag)
		{
			if (!SPFarm.CheckFlag(ServerDebugFlags.DisableDynamicallyOptimizeSPQueryById))
			{
				flag2 = (SPQuery.SPQueryOpt.IgnoreCollation | SPQuery.SPQueryOpt.ManyFolders) == (m_Query.QueryOpt & (SPQuery.SPQueryOpt.IgnoreCollation | SPQuery.SPQueryOpt.ManyFolders)) && 0 == ((uint)m_Query.QueryOpt & 0xFFFFFDEBu);
			}
			if (!flag2)
			{
				return;
			}
		}
		string text = m_Query.PeekViewXml();
		if (text == null)
		{
			string viewAttributes = m_Query.ViewAttributes;
			if (string.IsNullOrEmpty(viewAttributes))
			{
				return;
			}
			string query = m_Query.Query;
			if (string.IsNullOrEmpty(query))
			{
				return;
			}
			text = "<View " + viewAttributes + ">";
			text = text + "<Query>" + query + "</Query>";
			text += "</View>";
		}
		StringReader stringReader = new StringReader(text);
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.DtdProcessing = DtdProcessing.Prohibit;
		XmlReader xmlReader = XmlReader.Create(stringReader, xmlReaderSettings);
		try
		{
			bool flag3 = true;
			XmlNodeType xmlNodeType = xmlReader.MoveToContent();
			SPQuery.SPQueryOpt sPQueryOpt2;
			if (xmlNodeType == XmlNodeType.Element && xmlReader.Name == "View")
			{
				string text2 = xmlReader["Scope"];
				if (text2 == "RecursiveAll" && ReadXmlNode(xmlReader, "Query") && ReadXmlNode(xmlReader, "Where") && ReadXmlNode(xmlReader, "Eq") && ReadXmlNode(xmlReader, "FieldRef"))
				{
					sPQueryOpt2 = SPQuery.SPQueryOpt.None;
					string text3 = xmlReader["Name"];
					if (flag && text3 == "UniqueId")
					{
						sPQueryOpt2 = SPQuery.SPQueryOpt.UniqueId;
						goto IL_01ed;
					}
					if (flag2 && text3 == "ID")
					{
						sPQueryOpt2 = SPQuery.SPQueryOpt.ItemId;
						goto IL_01ed;
					}
				}
			}
			goto end_IL_00ff;
			IL_01ed:
			if ((xmlReader.IsEmptyElement || ReadXmlNode(xmlReader, "FieldRef", XmlNodeType.EndElement)) && ReadXmlNode(xmlReader, "Value") && !xmlReader.IsEmptyElement && xmlReader.Read() && (xmlReader.NodeType == XmlNodeType.Element || xmlReader.NodeType == XmlNodeType.Text) && ReadXmlNode(xmlReader, "Value", XmlNodeType.EndElement) && ReadXmlNode(xmlReader, "Eq", XmlNodeType.EndElement) && ReadXmlNode(xmlReader, "Where", XmlNodeType.EndElement))
			{
				sPQueryOpt |= sPQueryOpt2;
			}
			end_IL_00ff:;
		}
		catch
		{
		}
		finally
		{
			xmlReader.Close();
			stringReader.Close();
		}
		if (sPQueryOpt != SPQuery.SPQueryOpt.None)
		{
			SPQuery.SPQueryOpt queryOpt = m_Query.QueryOpt;
			if (flag2)
			{
				m_Query.QueryOpt &= ~SPQuery.SPQueryOpt.ManyFolders;
			}
			m_Query.QueryOpt |= sPQueryOpt;
			ULS.SendTraceTag(6415818u, ULSCat.msoulscat_WSS_Performance, ULSTraceLevel.Medium, "Modified query options from '{0}' to '{1}'", queryOpt.ToString(CultureInfo.InvariantCulture), m_Query.QueryOpt.ToString(CultureInfo.InvariantCulture));
		}
	}

	private void EnsureListItemIsValid(int iIndex)
	{
		if (m_arrDirtyItems[iIndex])
		{
			ULS.SendTraceTag(942957171u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPListItemCollection.EnsureListItemIsValid: issuing SQL query");
			EnsureFieldMap();
			int columnNumber = m_mapFields.GetColumnNumber("ID");
			SPQuery sPQuery = new SPQuery(m_Query);
			sPQuery.Query = "<Where><Eq><FieldRef Name=\"ID\"></FieldRef><Value Type=\"Integer\">" + ReadRawValue(columnNumber, iIndex).ToString() + "</Value></Eq></Where>";
			sPQuery.SingleItemId = Convert.ToInt32(ReadRawValue(columnNumber, iIndex), CultureInfo.InvariantCulture);
			sPQuery.RowLimit = 1u;
			SPListItem sPListItem = List.GetItems(sPQuery)[0];
			CopyRow(sPListItem.ListItems, 0, iIndex);
			m_arrDirtyItems[iIndex] = false;
		}
	}

	internal SPChunkedStringBuffer GetRenderedView()
	{
		EnsureListItemsData();
		return m_strRenderedView;
	}

	internal void EnsureAttachmentsData()
	{
		if (m_lAllAttachments == null)
		{
			string pbstrUrlPrefix = null;
			uint pdwRowCount = 0u;
			object pvarAttachments = null;
			SPWeb web = m_List.Lists.Web;
			web.Request.GetAttachmentsInfo(web.Url, m_List.InternalName, Convert.ToInt32("-1", 10), bDoQuery: true, out pbstrUrlPrefix, out pdwRowCount, out pvarAttachments);
			m_lAllAttachments = new SPListAllAttachments(web.Site.MakeFullUrl(pbstrUrlPrefix), pdwRowCount, (object[,])pvarAttachments, m_Query.IncludeAttachmentVersion);
		}
	}

	internal void EnsureFieldMap()
	{
		if (m_mapFields != null)
		{
			return;
		}
		EnsureListItemsData();
		if (HasExternalDataSource)
		{
			m_iAttachmentColNum = -1;
		}
		else
		{
			if (!string.IsNullOrEmpty(m_strFields))
			{
				if (m_strFields[m_strFields.Length - 1] == '.')
				{
					m_strFields = m_strFields.Substring(0, m_strFields.Length - 1);
				}
				string[] array = m_strFields.Split('.');
				StringCollection stringCollection = new StringCollection();
				string[] array2 = array;
				foreach (string value in array2)
				{
					stringCollection.Add(value);
				}
				if (UsesProjectedFields)
				{
					m_mapFields = new SPFieldMap(m_Fields, stringCollection);
				}
				else
				{
					m_mapFields = new SPFieldMap(m_List, stringCollection);
				}
			}
			else if (UsesProjectedFields)
			{
				m_mapFields = new SPFieldMap(m_Fields, m_strSchema);
			}
			else
			{
				m_mapFields = new SPFieldMap(m_List, m_strSchema);
			}
			m_iAttachmentColNum = -2;
		}
		m_iListVersion = m_List.Version;
	}

	internal void InvalidateFieldMap()
	{
		m_mapFields = null;
		m_htViewFields = null;
	}

	private Hashtable BuildViewFieldsDict(string strViewFields)
	{
		Hashtable hashtable = new Hashtable();
		if (!string.IsNullOrEmpty(strViewFields))
		{
			XmlParserContext context = new XmlParserContext(null, null, null, XmlSpace.None);
			using XmlTextReader xmlTextReader = new XmlTextReader(strViewFields, XmlNodeType.Element, context);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			try
			{
				while (xmlTextReader.Read())
				{
					if (xmlTextReader.NodeType != XmlNodeType.Element || xmlTextReader.LocalName != "FieldRef")
					{
						continue;
					}
					SPField sPField = null;
					string attribute = xmlTextReader.GetAttribute("Name");
					if (!string.IsNullOrEmpty(attribute))
					{
						sPField = Fields.GetFieldByInternalName(attribute, bThrowException: false);
					}
					if (sPField == null)
					{
						string attribute2 = xmlTextReader.GetAttribute("ID");
						if (!string.IsNullOrEmpty(attribute2))
						{
							try
							{
								Guid fieldId = new Guid(attribute2);
								sPField = Fields.GetFieldById(fieldId, bThrowException: false);
							}
							catch (ArgumentException)
							{
							}
							catch (OverflowException)
							{
							}
						}
					}
					if (sPField != null)
					{
						hashtable.Add(sPField.InternalName, null);
					}
				}
			}
			catch (XmlException)
			{
			}
		}
		return hashtable;
	}

	private bool IsFieldInViewFields(SPField field)
	{
		if (m_htViewFields == null)
		{
			m_htViewFields = BuildViewFieldsDict(QueryInternal.ViewFields);
		}
		return m_htViewFields.Contains(field.InternalName);
	}

	internal void GetVisibleFieldIndices(DataTableFetchOptions fetchOptions, out int[] arrVisibleFieldIndices, out int iVisibleFieldCount)
	{
		int num = m_iColumnCount;
		if (num == 0 && m_iRowCount == 0 && fetchOptions != DataTableFetchOptions.None)
		{
			num = m_mapFields.FieldNames.Count;
		}
		arrVisibleFieldIndices = new int[num];
		iVisibleFieldCount = 0;
		for (int i = 0; i < num; i++)
		{
			SPField fieldObject = m_mapFields.GetFieldObject(i);
			if (fetchOptions != DataTableFetchOptions.None || (!QueryInternal.ViewFieldsOnly && !fieldObject.Hidden) || IsFieldInViewFields(fieldObject))
			{
				arrVisibleFieldIndices[iVisibleFieldCount++] = i;
			}
		}
	}

	internal SPField GetFieldObjectForColumnNumber(int iCol)
	{
		EnsureFieldMap();
		if (iCol < 0)
		{
			return null;
		}
		if (HasExternalDataSource)
		{
			string text = SPResource.GetString("ExternalDataLists_UnsupportedListItemCollectionIndexer_Guid");
			ULS.SendTraceTag(846018919u, ULSCat.msoulscat_WSS_Fields, ULSTraceLevel.High, text);
			throw new NotSupportedException(text);
		}
		return m_mapFields.GetFieldObject(iCol);
	}

	internal SPField GetFieldObjectForColumnName(string columnName, bool bThrowException)
	{
		EnsureFieldMap();
		if (HasExternalDataSource)
		{
			return m_List.Fields.GetFieldByInternalName(columnName, bThrowException);
		}
		return GetFieldObjectForColumnNumber(GetColumnNumber(columnName, bThrowException));
	}

	internal bool HasColumn(string columnName)
	{
		EnsureFieldMap();
		if (HasExternalDataSource)
		{
			return m_List.Fields.GetFieldByInternalName(columnName, bThrowException: false) != null;
		}
		return m_mapFields.HasColumn(columnName);
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		EnsureListItemsData();
	}

	internal int GetColumnNumber(string groupName, bool bThrowException)
	{
		EnsureFieldMap();
		int value = -1;
		if (HasExternalDataSource)
		{
			if (!m_dictColumnsUsed.TryGetValue(groupName, out value))
			{
				if (bThrowException)
				{
					throw new ArgumentException();
				}
				value = -1;
			}
		}
		else if (m_mapFields != null)
		{
			value = m_mapFields.GetColumnNumber(groupName, bThrowException);
		}
		else if (bThrowException)
		{
			throw new ArgumentException();
		}
		return value;
	}

	internal object GetRawValue(string fieldname, int iIndex)
	{
		return GetRawValue(fieldname, iIndex, bThrow: true);
	}

	internal object GetRawValue(string fieldname, int iIndex, bool bThrow)
	{
		EnsureFieldMap();
		int columnNumber = GetColumnNumber(fieldname, bThrow);
		if (columnNumber < 0)
		{
			return null;
		}
		return GetRawValue(columnNumber, iIndex, bThrow);
	}

	internal object GetRawValue(int iCol, int iIndex)
	{
		return GetRawValue(iCol, iIndex, bThrow: true);
	}

	internal object GetRawValue(int iCol, int iIndex, bool bThrow)
	{
		EnsureListItemsData();
		if (iIndex < 0 || iIndex >= m_iRowCount)
		{
			if (bThrow)
			{
				throw new ArgumentOutOfRangeException("iIndex");
			}
			return null;
		}
		if (iCol < 0 || iCol >= m_iColumnCount)
		{
			if (bThrow)
			{
				throw new ArgumentOutOfRangeException("iCol");
			}
			return null;
		}
		EnsureListItemIsValid(iIndex);
		return ReadRawValue(iCol, iIndex);
	}

	internal object ReadRawValue(int iCol, int iIndex)
	{
		if (m_coll1 != null && m_coll2 != null)
		{
			if (iIndex < m_coll1.m_iRowCount)
			{
				return m_coll1.m_arrItemsData[iCol, iIndex];
			}
			return m_coll2.m_arrItemsData[iCol, iIndex - m_coll1.m_iRowCount];
		}
		object result = null;
		if (m_rowset != null)
		{
			if (m_searchBasedOrdering != null && iIndex >= 0 && iIndex < m_searchBasedOrdering.Count)
			{
				iIndex = m_searchBasedOrdering[iIndex];
			}
			SPField fieldObject = m_mapFields.GetFieldObject(iCol);
			if (fieldObject.Type == SPFieldType.Lookup)
			{
				object obj = m_rowset.Rows[iIndex][m_rowset.LookupColumns[iCol]];
				result = ((obj != DBNull.Value) ? ((int)obj).ToString() : null);
			}
			else
			{
				object obj2 = m_rowset[iIndex, iCol];
				if (obj2 != DBNull.Value)
				{
					result = obj2;
					if (fieldObject.Type == SPFieldType.DateTime || (fieldObject.Type == SPFieldType.Calculated && ((SPFieldCalculated)fieldObject).OutputType == SPFieldType.DateTime && obj2.GetType() != typeof(byte[])))
					{
						DateTime date = (DateTime)obj2;
						SPTimeZone timeZone = GetTimeZone();
						result = timeZone.UTCToLocalTime(date);
					}
					else if (fieldObject.Type == SPFieldType.URL)
					{
						string text = obj2 as string;
						object value = m_rowset.Rows[iIndex][m_rowset.UrlColumns[iCol]];
						StringBuilder stringBuilder = new StringBuilder(80);
						if (text.Length > 0 && text[0] == '/')
						{
							stringBuilder.Append(m_List.Lists.Web.Site.ServerUrl);
						}
						stringBuilder.Append(text.Replace(",", ",,"));
						stringBuilder.Append(", ");
						stringBuilder.Append(value);
						result = stringBuilder.ToString();
					}
					else if (fieldObject.Type == SPFieldType.Calculated && obj2.GetType() == typeof(byte[]))
					{
						byte[] array = (byte[])obj2;
						result = SPFieldCalculated.GetCalcLibErrorString(((array[0] << 8) | array[1]).ToString());
					}
				}
				else
				{
					result = null;
				}
			}
		}
		else if (m_arrItemsData != null)
		{
			if (m_searchBasedOrdering != null && iIndex >= 0 && iIndex < m_searchBasedOrdering.Count)
			{
				iIndex = m_searchBasedOrdering[iIndex];
			}
			result = m_arrItemsData[iCol, iIndex];
		}
		else if (m_lstEntityData != null && m_mapRowOrdering != null)
		{
			result = m_lstEntityData[m_mapRowOrdering[iIndex]][iCol];
		}
		return result;
	}

	internal int GetItemIndexById(int id)
	{
		EnsureListItemsData();
		EnsureFieldMap();
		int i = 0;
		int columnNumber = m_mapFields.GetColumnNumber("ID");
		for (; i < m_iRowCount; i++)
		{
			if (Convert.ToInt32(ReadRawValue(columnNumber, i), CultureInfo.InvariantCulture) == id)
			{
				return i;
			}
		}
		return -1;
	}

	/// <summary>Returns the item with the specified integer ID from the collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the list item.</returns>
	/// <param name="id">A 32-bit integer that identifies the item. The value of this parameter does not correspond to the index of the item within the collection of items for the list, but to the value of the <see cref="P:Microsoft.SharePoint.SPListItem.ID" /> property of the<see cref="T:Microsoft.SharePoint.SPListItem" /> class.</param>
	public SPListItem GetItemById(int id)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.Id.Int32.Get");
		int itemIndexById = GetItemIndexById(id);
		if (itemIndexById < 0)
		{
			throw new ArgumentException();
		}
		EnsureListItemIsValid(itemIndexById);
		if (m_iCollection != null)
		{
			return m_iCollection.ItemFactory(itemIndexById);
		}
		return new SPListItem(this, itemIndexById);
	}

	internal void EnsureEntityDataViewAndOrdering(ref string bdcidFirstRow, ref string bdcidNextPageFirstRow)
	{
		if (m_lstEntityData == null && List.HasExternalDataSource)
		{
			string firstRowId = null;
			int firstRowIndex = 1;
			bool fBackwardsPaging = false;
			if (m_Query.ListItemCollectionPosition != null)
			{
				firstRowId = m_Query.ListItemCollectionPosition.PagingDict["p_ID"] as string;
				firstRowIndex = Convert.ToInt32(m_Query.ListItemCollectionPosition.PagingDict["PageFirstRow"], CultureInfo.InvariantCulture);
				fBackwardsPaging = string.Equals(m_Query.ListItemCollectionPosition.PagingDict["PagedPrev"] as string, "TRUE");
			}
			SPListDataSource dataSource = List.DataSource;
			dataSource.GetFilteredEntityInstances(QueryViewXmlDocument, m_Query.RenderForDataView, !m_Query.DatesInUtc, firstRowId, firstRowIndex, fBackwardsPaging, ref bdcidFirstRow, ref bdcidNextPageFirstRow, out m_lstColumnNames, out m_dictColumnsUsed, out m_mapRowOrdering, out m_lstEntityData);
		}
	}

	[ClientCallableMethod(Name = "GetById", OperationType = OperationType.Read, CacheReturnValue = true, ClientLibraryTargets = (ClientLibraryTargets.DotNetFramework | ClientLibraryTargets.Silverlight))]
	internal SPListItem GetById_Client(int id)
	{
		if (m_bNeedToFetch)
		{
			return m_List.GetItemById(id);
		}
		return GetItemById(id);
	}

	[ClientCallableExceptionConstraint(FixedId = "getex3", Condition = "sId is not a list item identifier, and the list is not an external list.", ErrorType = typeof(FormatException))]
	[ClientCallableExceptionConstraint(FixedId = "getex4", Condition = "The list does NOT have an external data source and the specified ID is an integer requiring more than 32 bits to represent.", ErrorType = typeof(OverflowException))]
	[ClientCallableExceptionConstraint(FixedId = "getex5", ErrorCode = -2130575338, Condition = "List item does not exist, and the list is an external list.", ErrorType = typeof(SPException))]
	[ClientCallableMethod(CacheReturnValue = true, Internal = true, OperationType = OperationType.Read)]
	internal SPListItem GetByStringId(string sId)
	{
		if (HasExternalDataSource)
		{
			SPListDataSource dataSource = List.DataSource;
			return dataSource.GetListItemByBdcIdentity(this, sId);
		}
		int id = Convert.ToInt32(sId, CultureInfo.InvariantCulture);
		return GetById_Client(id);
	}

	public void BeginLoadData()
	{
		m_bLoadingData = true;
	}

	public void EndLoadData()
	{
		m_bLoadingData = false;
		m_List.Lists.SetListsStateAsDirty();
	}

	internal SPListItem Add(SPListItemCreationInformation parameters)
	{
		string folderUrl = m_List.RootFolderUrl;
		string leafName = null;
		SPFileSystemObjectType underlyingObjectType = SPFileSystemObjectType.File;
		if (parameters != null)
		{
			if (parameters.FolderUrl != null)
			{
				folderUrl = parameters.FolderUrl;
			}
			underlyingObjectType = parameters.UnderlyingObjectType;
			leafName = parameters.LeafName;
		}
		return Add(folderUrl, underlyingObjectType, leafName);
	}

	/// <summary>Creates an item but requires the <see cref="M:Microsoft.SharePoint.SPListItem.Update" /> method to actually add the item to the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the new item.</returns>
	public SPListItem Add()
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.New");
		m_List.LogByTemplate(SPList.ListUsageKind.ItemNew);
		return Add(m_List.RootFolderUrl, SPFileSystemObjectType.File, null);
	}

	/// <summary>Creates an item that uses the specified folder URL, object type, and leaf name but requires the <see cref="M:Microsoft.SharePoint.SPListItem.Update" /> method to actually add the item to the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the new item.</returns>
	/// <param name="folderUrl">A string that contains the server-relative URL of the folder, beginning with a forward slash; for example, /sites/mysite/subweb/Lists/mylist/myfolder.</param>
	/// <param name="underlyingObjectType">An <see cref="T:Microsoft.SharePoint.SPFileSystemObjectType" /> value that indicates the object type. Only File and Folder are valid types for the underlying object type.</param>
	/// <param name="leafName">A string that contains the leaf name, which is everything after the last forward slash in the URL, including the file extension. </param>
	public SPListItem Add(string folderUrl, SPFileSystemObjectType underlyingObjectType, string leafName)
	{
		if (leafName == null)
		{
			SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.NoLeafName.New");
		}
		else
		{
			SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.New");
		}
		m_List.LogByTemplate(SPList.ListUsageKind.ItemNew);
		return new SPListItem(this, folderUrl, underlyingObjectType, leafName);
	}

	/// <summary>Creates an item that uses the specified folder URL and object type but requires the <see cref="M:Microsoft.SharePoint.SPListItem.Update" /> method to actually add the item to the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the new item.</returns>
	/// <param name="folderUrl">A string that contains the server-relative URL of the folder, beginning with a forward slash; for example, /sites/mysite/subweb/Lists/mylist/myfolder.</param>
	/// <param name="underlyingObjectType">An <see cref="T:Microsoft.SharePoint.SPFileSystemObjectType" /> value that indicates the object type. Only File and Folder are valid types for the underlying object type.</param>
	public SPListItem Add(string folderUrl, SPFileSystemObjectType underlyingObjectType)
	{
		return Add(folderUrl, underlyingObjectType, null);
	}

	/// <summary>Deletes the item with the specified integer ID from the collection. </summary>
	/// <param name="id">A 32-bit integer that identifies the item to delete.</param>
	public void DeleteItemById(int id)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.Id.Int32.Remove");
		m_List.LogByTemplate(SPList.ListUsageKind.ItemRemove);
		SPListItem itemById = GetItemById(id);
		itemById.Delete();
	}

	/// <summary>Deletes the item at the specified index in the collection. </summary>
	/// <param name="iIndex">A 32-bit integer that specifies the index.</param>
	public void Delete(int iIndex)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.Index.Remove");
		m_List.LogByTemplate(SPList.ListUsageKind.ItemRemove);
		SPListItem sPListItem = this[iIndex];
		sPListItem.Delete();
	}

	private void PropertiesHelper(ref SPChunkedStringBuffer strXml, ref StringCollection scPropertyNames, ref bool bAllProperties)
	{
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.LoadXml("<ViewFields>" + m_Query.ViewFields + "</ViewFields>");
		foreach (XmlNode childNode in xmlDocument.FirstChild.ChildNodes)
		{
			if (!(childNode.Name == "FieldRef"))
			{
				continue;
			}
			bool flag = false;
			string text = null;
			foreach (XmlAttribute attribute in childNode.Attributes)
			{
				if (attribute.Name == "Name")
				{
					flag = attribute.Value == "MetaInfo";
				}
				else if (attribute.Name == "Property")
				{
					text = attribute.Value;
				}
			}
			if (!flag)
			{
				continue;
			}
			if (text != null)
			{
				if (scPropertyNames == null)
				{
					scPropertyNames = new StringCollection();
				}
				scPropertyNames.Add(text);
			}
			else
			{
				bAllProperties = true;
			}
		}
	}

	private SPTimeZone GetTimeZone()
	{
		if (m_timeZone == null)
		{
			SPContext context = SPContext.GetContext(m_List.ParentWeb);
			m_timeZone = context.RegionalSettings.TimeZone;
		}
		return m_timeZone;
	}

	private int GetAttachmentColNumber()
	{
		if (m_iAttachmentColNum != -2)
		{
			return m_iAttachmentColNum;
		}
		m_iAttachmentColNum = -1;
		if (m_Query.IncludeAttachmentUrls)
		{
			for (int i = 0; i < m_iColumnCount; i++)
			{
				if (GetFieldObjectForColumnNumber(i) != null && GetFieldObjectForColumnNumber(i).Type == SPFieldType.Attachments)
				{
					m_iAttachmentColNum = i;
					break;
				}
			}
		}
		return m_iAttachmentColNum;
	}

	internal string GetAttachmentDetails(int iRow)
	{
		EnsureAttachmentsData();
		int columnNumber = m_mapFields.GetColumnNumber("ID");
		int iItemid = Convert.ToInt32(ReadRawValue(columnNumber, iRow), CultureInfo.InvariantCulture);
		return m_lAllAttachments.GetAttachmentsData(iItemid);
	}

	private bool HasAttachments(int iRow, int iColumn)
	{
		return (bool)SPListItem.ValueFromSafeArrayObject(ReadRawValue(iColumn, iRow), GetFieldObjectForColumnNumber(iColumn));
	}

	private string GetColumnData(int iRow, int iColumn, int iAttColNum)
	{
		if (iColumn == iAttColNum && HasAttachments(iRow, iColumn))
		{
			return GetAttachmentDetails(iRow);
		}
		object obj = ReadRawValue(iColumn, iRow);
		if (obj == DBNull.Value)
		{
			return null;
		}
		return (string)obj;
	}

	internal SPBasePermissions PermissionsHelper(int iRow)
	{
		if (m_List.HasUniqueScopes)
		{
			if (m_dictListScope != null)
			{
				string text = (string)GetRawValue("ScopeId", iRow);
				int num = SPUtility.StsBinaryCompareIndexOf(text, ";#");
				if (num <= 0)
				{
					throw new SPException(SPResource.GetString("IncorrectFormat"));
				}
				string g = text.Substring(num + 2);
				Guid guid = new Guid(g);
				int num2 = (int)m_dictListScope[guid];
				return (SPBasePermissions)m_arrListScopeData[2, num2];
			}
			return this[iRow].EffectiveBasePermissions;
		}
		return m_List.EffectiveBasePermissions;
	}

	internal virtual void XmlHelper(ref SPChunkedStringBuffer strXml, int iRow, StringCollection scPropertyNames, XmlHelperFlags flags)
	{
		XmlHelperCore(ref strXml, iRow, scPropertyNames, null, null, flags);
	}

	internal void XmlHelperCore(ref SPChunkedStringBuffer strXml, int iRow, StringCollection scPropertyNames, IDictionary<string, string> addlProps, Hashtable changes, XmlHelperFlags flags)
	{
		EnsureListItemsData();
		EnsureFieldMap();
		string text = null;
		string versionData = null;
		bool removeInvalidXmlChars = flags.HasFlag(XmlHelperFlags.RemoveInvalidXmlChars);
		bool flag = flags.HasFlag(XmlHelperFlags.AllProperties);
		bool flag2 = List.BaseTemplate == SPListTemplateType.Events;
		int num = 0;
		if (flags.HasFlag(XmlHelperFlags.AddServerRedir) && (flags.HasFlag(XmlHelperFlags.ForceBrowserRender) || List.DefaultItemOpen == DefaultItemOpen.Browser))
		{
			num = 1;
		}
		int attachmentColNumber = GetAttachmentColNumber();
		string text2 = null;
		SPListItemVersionCollection sPListItemVersionCollection = null;
		strXml.Append("<z:row ");
		if (flags.HasFlag(XmlHelperFlags.AddNameSpace))
		{
			strXml.Append("xmlns:z='#RowsetSchema' ");
		}
		if (flags.HasFlag(XmlHelperFlags.AppendOnlyHistory))
		{
			sPListItemVersionCollection = new SPListItem(this, iRow).Versions;
		}
		for (int i = 0; i < m_iColumnCount; i++)
		{
			text2 = GetColumnData(iRow, i, attachmentColNumber);
			string text3 = null;
			text3 = ((!HasExternalDataSource) ? m_mapFields.GetFieldName(i) : ("ows_" + m_lstColumnNames[i]));
			if (text2 == null || ((flag || scPropertyNames != null) && text3 == "ows_MetaInfo"))
			{
				continue;
			}
			switch (text3)
			{
			case "ows_DocConcurrencyNumber":
			{
				int num2 = SPUtility.StsBinaryCompareIndexOf(text2, ";#");
				if (num2 > -1)
				{
					versionData = text2.Substring(num2 + 2);
					AppendEtag(ref strXml, this[iRow], versionData);
				}
				continue;
			}
			case "ows_SyncClientId":
				text = text2;
				continue;
			case "ows_LinkFilename":
				if (SPUtility.NeedsClientFileRestore(text2))
				{
					text2 = SPUtility.GetOriginalClientFilename(text2, encoded: false);
				}
				break;
			}
			if (text3 == "ows_EncodedAbsUrl" && SPUtility.NeedsClientFileRestore(text2))
			{
				text2 = SPUtility.GetOriginalClientFilename(text2, encoded: true);
			}
			if (flags.HasFlag(XmlHelperFlags.Workflow))
			{
				SPField fieldObject = m_mapFields.GetFieldObject(i);
				if (fieldObject.Id == SPBuiltInFieldId.ExtendedProperties)
				{
					for (int j = 0; j < m_iColumnCount; j++)
					{
						SPField fieldObject2 = m_mapFields.GetFieldObject(j);
						text2 = text2.Replace("ows_" + fieldObject2.StaticName + "=", "owsextended_" + fieldObject2.StaticName + "=");
					}
					strXml.Append(text2);
					continue;
				}
				strXml.Append("ows_");
				strXml.Append(fieldObject.StaticName);
			}
			else
			{
				if (flags.HasFlag(XmlHelperFlags.SkipFieldsWithInvalidName))
				{
					try
					{
						XmlConvert.VerifyName(text3);
					}
					catch (XmlException)
					{
						ULS.SendTraceTag(71042u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Skipping field with invalid name: [{0}] List ID: {1}", text3, List.ID.ToString("B").ToUpperInvariant());
						continue;
					}
				}
				strXml.Append(text3);
			}
			strXml.Append("='");
			if (flag2 && !m_bRecurrencePatternV3)
			{
				if (m_Regexpv3pattern == null)
				{
					m_Regexpv3pattern = new Regex(" weekday=| weekend_day=|monthlyByDay(.+)day=|yearlyByDay ", RegexOptions.Compiled);
				}
				if (m_mapFields.GetFieldName(i) == "ows_RecurrenceData" && m_Regexpv3pattern.IsMatch(text2))
				{
					text2 = "<V3RecurrencePattern />";
				}
			}
			if (sPListItemVersionCollection != null)
			{
				SPField fieldObject3 = m_mapFields.GetFieldObject(i);
				if (fieldObject3 is SPFieldMultiLineText { AppendOnly: not false })
				{
					StringBuilder stringBuilder = new StringBuilder(text2);
					foreach (SPListItemVersion item in sPListItemVersionCollection)
					{
						stringBuilder.Append("\r\n");
						stringBuilder.Append(item.CreatedBy.LookupValue);
						stringBuilder.Append(" (");
						stringBuilder.Append(Convert.ToString(item.Created, CultureInfo.InvariantCulture));
						stringBuilder.Append(") ");
						stringBuilder.Append(item[text3]);
					}
					text2 = stringBuilder.ToString();
				}
			}
			if (!flags.HasFlag(XmlHelperFlags.AllowRichText) && m_mapFields.GetFieldObject(i) is SPFieldMultiLineText { RichText: not false })
			{
				text2 = SPHttpUtility.ConvertSimpleHtmlToText(text2, -1);
			}
			strXml.AppendXmlValueEncode(text2, removeInvalidXmlChars);
			strXml.Append("' ");
		}
		if (flag || scPropertyNames != null)
		{
			SPListItem sPListItem = this[iRow];
			Hashtable properties = sPListItem.Properties;
			IEnumerable enumerable;
			if (flag)
			{
				if (properties["vti_versionhistory"] == null)
				{
					properties["vti_versionhistory"] = string.Empty;
				}
				enumerable = properties.Keys;
			}
			else
			{
				enumerable = scPropertyNames;
			}
			foreach (object item2 in enumerable)
			{
				string text4 = (string)item2;
				switch (text4)
				{
				case "vti_contentchangeunit":
				case "vti_syncupdatehiddenversion":
				case "vti_clientid":
					continue;
				}
				object obj = properties[text4];
				if (text4 == "vti_versionhistory")
				{
					if (List.IsUserInformationList || (PermissionsHelper(iRow) & SPBasePermissions.EditListItems) != SPBasePermissions.EditListItems)
					{
						obj = null;
					}
					if (obj != null)
					{
						SPVersionHistory sPVersionHistory = new SPVersionHistory(obj.ToString());
						object value = sPListItem.GetValue("owshiddenversion");
						int num3 = int.Parse(value.ToString(), CultureInfo.InvariantCulture);
						int num4 = 0;
						object obj2 = properties["vti_externalversion"];
						if (obj2 != null)
						{
							num4 = int.Parse(obj2.ToString(), CultureInfo.InvariantCulture);
						}
						uint version = 0u;
						if (num3 > num4)
						{
							uint num5 = (uint)(num3 - num4);
							uint num6 = 0u;
							object obj3 = properties["vti_clientversion"];
							if (obj3 != null)
							{
								num6 = uint.Parse(obj3.ToString(), CultureInfo.InvariantCulture);
							}
							if (num6 > int.MaxValue || num5 > int.MaxValue || num5 + num6 > int.MaxValue)
							{
								num6 = sPVersionHistory.RemoveOldVersions(num5);
							}
							version = num5 + num6;
						}
						else
						{
							object obj4 = properties["vti_serverversion"];
							if (obj4 != null)
							{
								version = uint.Parse(obj4.ToString(), CultureInfo.InvariantCulture);
							}
						}
						sPVersionHistory.SetVersion(List.ID, version);
						obj = sPVersionHistory.ToString();
					}
				}
				if (obj != null)
				{
					strXml.Append("ows_MetaInfo_");
					strXml.AppendXmlNameEncode(item2.ToString());
					strXml.Append("='");
					strXml.AppendXmlValueEncode(obj.ToString(), removeInvalidXmlChars);
					strXml.Append("' ");
				}
			}
			if (text != null)
			{
				AppendSyncClientId(ref strXml, text);
			}
			GetChangeUnits(sPListItem, changes, versionData, out var strItemServerVersion, out var strItemClientVersion);
			if (strItemServerVersion.Length > 0)
			{
				strXml.Append("ows_MetaInfo_vti_serverchangeunit");
				strXml.Append("='");
				strXml.AppendXmlValueEncode(strItemServerVersion, removeInvalidXmlChars);
				strXml.Append("' ");
			}
			if (strItemClientVersion.Length > 0)
			{
				strXml.Append("ows_MetaInfo_");
				strXml.AppendXmlNameEncode("vti_contentchangeunit");
				strXml.Append("='");
				strXml.AppendXmlValueEncode(strItemClientVersion, removeInvalidXmlChars);
				strXml.Append("' ");
			}
		}
		if (flags.HasFlag(XmlHelperFlags.AddPermissions))
		{
			SPBasePermissions sPBasePermissions = PermissionsHelper(iRow);
			if (sPBasePermissions != List.EffectiveBasePermissions)
			{
				strXml.Append("EffectivePermMask='");
				strXml.Append(sPBasePermissions.ToString());
				strXml.Append("' ");
			}
		}
		if (flags.HasFlag(XmlHelperFlags.AddServerRedir))
		{
			SPListItem sPListItem2 = this[iRow];
			string serverRedirectedUrl = sPListItem2.ServerRedirectedUrl;
			if (serverRedirectedUrl != null)
			{
				strXml.Append("ows_ServerRedirected='1' ows_ServerRedirectedUrl='");
				strXml.AppendXmlValueEncode(serverRedirectedUrl, removeInvalidXmlChars);
				strXml.AppendXmlValueEncode("&DefaultItemOpen=", removeInvalidXmlChars);
				strXml.Append(num.ToString(CultureInfo.InvariantCulture));
				strXml.Append("' ");
			}
			else
			{
				strXml.Append("ows_ServerRedirected='0' ");
			}
			string serverRedirectedPreviewUrl = sPListItem2.ServerRedirectedPreviewUrl;
			if (!string.IsNullOrEmpty(serverRedirectedPreviewUrl))
			{
				strXml.Append("ows_ServerRedirectedPreviewUrl='");
				strXml.AppendXmlValueEncode(serverRedirectedPreviewUrl, removeInvalidXmlChars);
				strXml.Append("' ");
			}
			string serverRedirectedEmbedUrl = sPListItem2.ServerRedirectedEmbedUrl;
			if (!string.IsNullOrEmpty(serverRedirectedEmbedUrl))
			{
				strXml.Append("ows_ServerRedirectedEmbedUrl='");
				strXml.AppendXmlValueEncode(serverRedirectedEmbedUrl, removeInvalidXmlChars);
				strXml.Append("' ");
			}
			string linkingUrl = sPListItem2.LinkingUrl;
			if (!string.IsNullOrEmpty(linkingUrl))
			{
				strXml.Append("ows_LinkingUrl='");
				strXml.AppendXmlValueEncode(linkingUrl, removeInvalidXmlChars);
				strXml.Append("' ");
			}
		}
		if (addlProps != null)
		{
			foreach (KeyValuePair<string, string> addlProp in addlProps)
			{
				strXml.Append(addlProp.Key);
				strXml.Append("='");
				strXml.Append(addlProp.Value);
				strXml.Append("' ");
			}
		}
		strXml.Append("/>\r\n");
	}

	private static void AppendSyncClientId(ref SPChunkedStringBuffer sb, string strClientId)
	{
		if (TryGetClientIdGuid(strClientId, out var g))
		{
			sb.Append("ows_MetaInfo_");
			sb.AppendXmlNameEncode("vti_clientid");
			sb.Append("='");
			sb.Append(g.ToString("B").ToUpperInvariant());
			sb.Append("' ");
		}
	}

	private static bool TryGetClientIdGuid(string strClientId, out Guid g)
	{
		g = Guid.Empty;
		if (!string.IsNullOrEmpty(strClientId))
		{
			int num = SPUtility.StsBinaryCompareIndexOf(strClientId, ";#0x");
			if (num > 0)
			{
				string text = strClientId.Substring(num + 4);
				if (text.Length > 0)
				{
					byte[] array = ConvertStringToByteArray(text);
					if (array == null || array.Length == 0)
					{
						return false;
					}
					try
					{
						g = new Guid(array);
						return true;
					}
					catch (ArgumentNullException)
					{
						return false;
					}
					catch (ArgumentException)
					{
						return false;
					}
				}
			}
		}
		return false;
	}

	private static byte[] ConvertStringToByteArray(string s)
	{
		int length = s.Length;
		byte[] array = new byte[length / 2];
		int num = 0;
		int num2 = 0;
		while (num < length)
		{
			char c = s[num];
			char c2 = s[num + 1];
			num += 2;
			if (!Uri.IsHexDigit(c) || !Uri.IsHexDigit(c2))
			{
				return null;
			}
			byte b = ConvertCharToByte(c);
			byte b2 = ConvertCharToByte(c2);
			array[num2] = (byte)(((b & 0xF) << 4) | (b2 & 0xF));
			num2++;
		}
		return array;
	}

	private static byte ConvertCharToByte(char c)
	{
		if (c >= '0' && c <= '9')
		{
			return (byte)(c - 48);
		}
		if (c >= 'a' && c <= 'f')
		{
			return (byte)(c - 97 + 10);
		}
		if (c >= 'A' && c <= 'F')
		{
			return (byte)(c - 65 + 10);
		}
		return byte.MaxValue;
	}

	/// <summary>Returns the collection of list items as a data table. </summary>
	/// <returns>A System.Data.DataTable object that contains the list items.</returns>
	public DataTable GetDataTable()
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.DataTable.Get");
		return GetDataTableCore(DataTableFetchOptions.None);
	}

	internal void AppendDataTable(DataTable dataTable)
	{
		if (dataTable == null || dataTable.Columns == null)
		{
			throw new ArgumentException();
		}
		EnsureListItemsData();
		EnsureFieldMap();
		if (m_iRowCount != 0)
		{
			GetVisibleFieldIndices(DataTableFetchOptions.None, out var arrVisibleFieldIndices, out var iVisibleFieldCount);
			if (dataTable.Columns.Count != iVisibleFieldCount)
			{
				throw new ArgumentException();
			}
			AppendDataTableCore(dataTable, arrVisibleFieldIndices, iVisibleFieldCount, DataTableFetchOptions.None);
		}
	}

	private string GetServerChangeUnit(SPListItem item, Hashtable changes)
	{
		string result = string.Empty;
		if (changes != null && changes[item.ID] != null)
		{
			ulong changeNumber = (ulong)((SPChange)changes[item.ID]).ChangeNumber;
			if (changeNumber != 0)
			{
				result = item.Web.Site.WebApplication.Farm.Id.ToString("B").ToUpperInvariant() + ':' + changeNumber.ToString(NumberFormatInfo.InvariantInfo);
			}
		}
		return result;
	}

	private string GetClientChangeUnit(SPListItem item, string versionData)
	{
		string result = string.Empty;
		int num;
		if (List.BaseTemplate == SPListTemplateType.DocumentLibrary && !string.IsNullOrEmpty(versionData))
		{
			num = int.Parse(versionData, CultureInfo.InvariantCulture);
		}
		else
		{
			object value = item.GetValue("owshiddenversion");
			num = int.Parse(value.ToString(), CultureInfo.InvariantCulture);
		}
		object obj = item.Properties["vti_syncupdatehiddenversion"];
		int num2 = -1;
		if (obj != null)
		{
			num2 = int.Parse(obj.ToString(), CultureInfo.InvariantCulture);
		}
		object obj2 = item.Properties["vti_contentchangeunit"];
		if (obj != null && obj2 != null && num2 == num)
		{
			result = obj2.ToString();
		}
		return result;
	}

	private void GetChangeUnits(SPListItem item, Hashtable changes, string versionData, out string strItemServerVersion, out string strItemClientVersion)
	{
		strItemServerVersion = GetServerChangeUnit(item, changes);
		strItemClientVersion = GetClientChangeUnit(item, versionData);
		if (string.IsNullOrEmpty(strItemClientVersion))
		{
			strItemClientVersion = strItemServerVersion;
		}
	}

	internal static void AppendEtag(ref SPChunkedStringBuffer sb, SPListItem item, string versionData)
	{
		sb.Append("Etag=");
		sb.Append(item.ETag);
		sb.Append(" ");
	}

	internal DataTable GetDataTableCore(DataTableFetchOptions fetchOptions)
	{
		DataTable dataTable = null;
		bool useBooleanDataType = UseBooleanDataType;
		bool useCalculatedDataType = UseCalculatedDataType;
		if (HasExternalDataSource)
		{
			SPListDataSource dataSource = List.DataSource;
			XmlDocument queryViewXmlDocument = QueryViewXmlDocument;
			string bdcidFirstRow = string.Empty;
			string bdcidNextPageRow = string.Empty;
			dataSource.GetFilteredEntityInstances(queryViewXmlDocument, fFormatDates: true, !m_Query.DatesInUtc, null, 1, fBackwardsPaging: false, ref bdcidFirstRow, ref bdcidNextPageRow, out var _, out var dictColumnsUsed, out var mapRowOrdering, out var lstEntityData);
			dataTable = new DataTable();
			dataTable.Locale = CultureInfo.CurrentCulture;
			foreach (string key in dictColumnsUsed.Keys)
			{
				SPField fieldByInternalName = List.Fields.GetFieldByInternalName(key);
				DataColumn dataColumn = null;
				string typeName;
				switch (fieldByInternalName.Type)
				{
				case SPFieldType.DateTime:
					typeName = "System.DateTime";
					break;
				case SPFieldType.Number:
				case SPFieldType.Currency:
					typeName = "System.Double";
					break;
				case SPFieldType.Integer:
				case SPFieldType.Counter:
					typeName = "System.Int32";
					break;
				case SPFieldType.Invalid:
				case SPFieldType.Error:
					typeName = "System.String";
					break;
				case SPFieldType.Boolean:
					typeName = (useBooleanDataType ? "System.Boolean" : "System.String");
					break;
				case SPFieldType.Calculated:
					typeName = (useCalculatedDataType ? "System.Object" : "System.String");
					break;
				default:
					typeName = "System.String";
					break;
				}
				dataColumn = dataTable.Columns.Add(fieldByInternalName.InternalName, Type.GetType(typeName));
				if (dataColumn != null)
				{
					dataColumn.Caption = fieldByInternalName.Title;
				}
			}
			for (int i = 0; i < mapRowOrdering.Count; i++)
			{
				dataTable.Rows.Add(lstEntityData[mapRowOrdering[i]]);
			}
		}
		else
		{
			EnsureListItemsData();
			EnsureFieldMap();
			if (m_iRowCount == 0 && fetchOptions == DataTableFetchOptions.None)
			{
				return null;
			}
			GetVisibleFieldIndices(fetchOptions, out var arrVisibleFieldIndices, out var iVisibleFieldCount);
			bool retrieveLookupIds = RetrieveLookupIds;
			int num = 0;
			dataTable = new DataTable(m_List.Title);
			dataTable.Locale = CultureInfo.CurrentCulture;
			for (int j = 0; j < iVisibleFieldCount; j++)
			{
				num = arrVisibleFieldIndices[j];
				SPField fieldObject = m_mapFields.GetFieldObject(num);
				if (fieldObject != null && !dataTable.Columns.Contains(fieldObject.InternalName))
				{
					DataColumn dataColumn2 = null;
					string typeName2 = ComputeFieldTypeString(fieldObject, useBooleanDataType, useCalculatedDataType, retrieveLookupIds);
					dataColumn2 = dataTable.Columns.Add(fieldObject.InternalName, Type.GetType(typeName2));
					if (dataColumn2 != null)
					{
						dataColumn2.Caption = fieldObject.Title;
					}
					num++;
				}
			}
			AppendDataTableCore(dataTable, arrVisibleFieldIndices, iVisibleFieldCount, fetchOptions);
		}
		return dataTable;
	}

	internal string ComputeFieldTypeString(SPField field, bool bUseBooleanDataType, bool bUseCalculatedDataType, bool bRetrieveLookupIds)
	{
		switch (field.Type)
		{
		case SPFieldType.DateTime:
			return "System.DateTime";
		case SPFieldType.Number:
		case SPFieldType.Currency:
			return "System.Double";
		case SPFieldType.Integer:
		case SPFieldType.Counter:
			return "System.Int32";
		case SPFieldType.Invalid:
		case SPFieldType.Error:
			return "System.String";
		case SPFieldType.Boolean:
		case SPFieldType.Attachments:
		case SPFieldType.Recurrence:
		case SPFieldType.CrossProjectLink:
		case SPFieldType.AllDayEvent:
			return bUseBooleanDataType ? "System.Boolean" : "System.String";
		case SPFieldType.Calculated:
			return bUseCalculatedDataType ? "System.Object" : "System.String";
		case SPFieldType.Lookup:
			return (bRetrieveLookupIds && !((SPFieldLookup)field).AllowMultipleValues) ? "System.Int32" : "System.String";
		default:
			return "System.String";
		}
	}

	internal void AppendDataTableCore(DataTable dataTable, int[] arrVisibleFieldIndices, int iVisibleFieldCount, DataTableFetchOptions fetchOptions)
	{
		int num = 0;
		int num2 = 0;
		int i = 0;
		bool flag = m_Query != null && (!string.IsNullOrEmpty(m_Query.ViewFields) || m_Query.HasViewFields) && !m_Query.IncludeMandatoryColumns && m_Query.ViewFieldsOnly;
		bool useBooleanDataType = UseBooleanDataType;
		bool useCalculatedDataType = UseCalculatedDataType;
		bool retrieveLookupIds = RetrieveLookupIds;
		dataTable.BeginLoadData();
		try
		{
			for (; i < m_iRowCount; i++)
			{
				DataRow dataRow = dataTable.NewRow();
				SPListItem sPListItem = null;
				num = 0;
				num2 = 0;
				if (!flag)
				{
					sPListItem = this[i];
				}
				HashSet<SPField> hashSet = new HashSet<SPField>();
				for (int j = 0; j < iVisibleFieldCount; j++)
				{
					num = arrVisibleFieldIndices[j];
					SPField fieldObject = m_mapFields.GetFieldObject(num);
					if (fieldObject == null || hashSet.Contains(fieldObject))
					{
						num++;
						continue;
					}
					hashSet.Add(fieldObject);
					object obj;
					if (flag)
					{
						obj = ReadRawValue(num, i);
					}
					else
					{
						string fieldName = m_mapFields.GetFieldName(num);
						obj = sPListItem[fieldName];
					}
					try
					{
						switch (fieldObject.Type)
						{
						case SPFieldType.Boolean:
						case SPFieldType.Attachments:
						case SPFieldType.Recurrence:
						case SPFieldType.CrossProjectLink:
						case SPFieldType.AllDayEvent:
							if (obj == null)
							{
								dataRow[num2] = (useBooleanDataType ? DBNull.Value : null);
							}
							else
							{
								SetBooleanColumnValue(obj, dataRow, num2, useBooleanDataType);
							}
							break;
						case SPFieldType.Integer:
						case SPFieldType.Counter:
							dataRow[num2] = Convert.ToInt32(obj, CultureInfo.InvariantCulture);
							break;
						case SPFieldType.DateTime:
							if (obj == null)
							{
								dataRow[num2] = DBNull.Value;
							}
							else if (flag)
							{
								if (fetchOptions == DataTableFetchOptions.ForGridSerializer)
								{
									dataRow[num2] = SPListItem.ValueFromSafeArrayObject(obj, fieldObject);
								}
								else if (m_Query.RenderForDataView)
								{
									if (fieldObject is SPFieldDateTime sPFieldDateTime)
									{
										SPDateFormat df = ((sPFieldDateTime.DisplayFormat == SPDateTimeFieldFormatType.DateOnly) ? SPDateFormat.DateOnly : SPDateFormat.DateTime);
										dataRow[num2] = SPFieldDateTime.GetDateTimeFromObject(m_List.Lists.Web, df, obj, bToUtc: false);
									}
								}
								else
								{
									dataRow[num2] = Convert.ToDateTime(obj, CultureInfo.InvariantCulture);
								}
							}
							else
							{
								dataRow[num2] = Convert.ToDateTime(obj, CultureInfo.CurrentCulture);
							}
							break;
						case SPFieldType.Number:
						case SPFieldType.Currency:
							if (obj == null)
							{
								dataRow[num2] = DBNull.Value;
							}
							else
							{
								dataRow[num2] = Convert.ToDouble(obj, CultureInfo.InvariantCulture);
							}
							break;
						case SPFieldType.Lookup:
						case SPFieldType.User:
						{
							string text3 = Convert.ToString(obj, CultureInfo.InvariantCulture);
							if (fetchOptions == DataTableFetchOptions.ForGridSerializer || fetchOptions == DataTableFetchOptions.ForHierarchyInformation)
							{
								dataRow[num2] = text3;
								break;
							}
							int num4 = SPUtility.StsBinaryCompareIndexOf(text3, ";#");
							if (retrieveLookupIds && fieldObject.Type == SPFieldType.Lookup)
							{
								if (num4 > 0)
								{
									if (((SPFieldLookup)fieldObject).AllowMultipleValues)
									{
										dataRow[num2] = ExtractMultiValueLookupIds(text3);
									}
									else
									{
										dataRow[num2] = int.Parse(text3.Substring(0, num4), CultureInfo.InvariantCulture);
									}
								}
								else if (string.IsNullOrEmpty(text3))
								{
									dataRow[num2] = DBNull.Value;
								}
								else
								{
									dataRow[num2] = int.Parse(text3);
								}
							}
							else if (num4 > 0)
							{
								dataRow[num2] = text3.Substring(num4 + 2);
							}
							else
							{
								dataRow[num2] = text3;
							}
							break;
						}
						case SPFieldType.Calculated:
						{
							string text = Convert.ToString(obj, CultureInfo.InvariantCulture);
							int num3 = SPUtility.StsBinaryCompareIndexOf(text, ";#");
							object obj2;
							if (num3 <= 0)
							{
								obj2 = ((!useCalculatedDataType) ? text : obj);
							}
							else
							{
								string text2 = text.Substring(0, num3).ToUpperInvariant();
								text = text.Substring(num3 + 2);
								try
								{
									switch (text2)
									{
									case "INT":
									case "I4":
									case "I2":
									case "UI1":
										obj2 = Convert.ToInt32(text, CultureInfo.InvariantCulture);
										break;
									case "DATETIME":
										obj2 = Convert.ToDateTime(text, DateTimeFormatInfo.InvariantInfo);
										break;
									case "BOOLEAN":
										obj2 = Convert.ToBoolean(text, CultureInfo.InvariantCulture);
										break;
									case "FLOAT":
										obj2 = Convert.ToDouble(text, CultureInfo.InvariantCulture);
										break;
									case "ERROR":
										obj2 = SPFieldCalculated.GetCalcLibErrorString(text);
										break;
									default:
										obj2 = text;
										break;
									}
								}
								catch
								{
									obj2 = text;
								}
							}
							if (!useCalculatedDataType)
							{
								switch (((SPFieldCalculated)fieldObject).OutputType)
								{
								case SPFieldType.Boolean:
									SetBooleanColumnValue(obj2, dataRow, num2, useBooleanDataType);
									break;
								case SPFieldType.DateTime:
									if (!(obj2 is DateTime))
									{
										object obj4 = obj2;
										try
										{
											obj2 = DateTime.FromOADate(Convert.ToDouble(obj2, CultureInfo.InvariantCulture));
										}
										catch
										{
											obj2 = obj4;
										}
									}
									dataRow[num2] = Microsoft.SharePoint.WebPartPages.Utility.PossibleDateToString(obj2);
									break;
								default:
									dataRow[num2] = Convert.ToString(obj2, CultureInfo.InvariantCulture);
									break;
								}
							}
							else
							{
								dataRow[num2] = obj2;
							}
							break;
						}
						default:
							dataRow[num2] = obj;
							break;
						}
					}
					catch
					{
						dataRow[num2] = obj;
					}
					num++;
					num2++;
				}
				dataTable.Rows.Add(dataRow);
			}
		}
		finally
		{
			dataTable.EndLoadData();
		}
	}

	internal bool QueryIncludesMultiValueLookup(string strViewFields)
	{
		try
		{
			string s = string.Format("<{0}>{1}</{0}>", "FieldRefs", strViewFields);
			StringReader input = new StringReader(s);
			XmlTextReader xmlTextReader = new XmlTextReader(input);
			xmlTextReader.Read();
			while (xmlTextReader.Read() && (!(xmlTextReader.Name == "FieldRefs") || xmlTextReader.NodeType != XmlNodeType.EndElement))
			{
				if (xmlTextReader.Name == "FieldRef")
				{
					string attribute = xmlTextReader.GetAttribute("Name");
					if (string.IsNullOrEmpty(attribute))
					{
						throw new ArgumentException();
					}
					if (IsMultiValueLookup(attribute))
					{
						return true;
					}
					continue;
				}
				throw new ArgumentException();
			}
		}
		catch
		{
			return true;
		}
		return false;
	}

	internal bool IsMultiValueLookup(string strFieldName)
	{
		SPField fieldByInternalName = m_List.Fields.GetFieldByInternalName(strFieldName);
		if (fieldByInternalName != null && fieldByInternalName.Type == SPFieldType.Lookup)
		{
			return ((SPFieldLookup)fieldByInternalName).AllowMultipleValues;
		}
		return false;
	}

	internal string ExtractMultiValueLookupIds(string lookupValue)
	{
		string[] separator = new string[1] { ";#" };
		string[] array = lookupValue.Split(separator, StringSplitOptions.None);
		StringBuilder stringBuilder = new StringBuilder(5 * array.Length);
		for (int i = 0; i < array.Length; i += 2)
		{
			if (i > 0)
			{
				stringBuilder.Append(";#");
			}
			stringBuilder.Append(array[i]);
		}
		return stringBuilder.ToString();
	}

	/// <summary>Reorders items in the list. </summary>
	/// <param name="arrMovedItems">A Boolean array that contains bits that specify whether items need to be updated.</param>
	/// <param name="arrNewPositions">An integer array that specifies new positions for items in the collection.</param>
	/// <param name="positionOffset">A 32-bit integer that specifies the starting position of the items that are being reordered.</param>
	public void ReorderItems(bool[] arrMovedItems, int[] arrNewPositions, int positionOffset)
	{
		SPFeatureUseProvider.LogFeatureUse("Content Management.Content.Lists.Items.Index.Move");
		m_List.LogByTemplate(SPList.ListUsageKind.ItemsMove);
		EnsureListItemsData();
		if (m_Query.ExpandRecurrence)
		{
			throw new SPException(SPResource.GetString("CannotUpdateRecurrentItems"));
		}
		SortedList sortedList = new SortedList();
		for (int i = 0; i < Count; i++)
		{
			if (arrMovedItems[i])
			{
				if (arrNewPositions[i] < positionOffset || arrNewPositions[i] > Count + positionOffset)
				{
					throw new ArgumentOutOfRangeException();
				}
				SPListItem sPListItem = this[i];
				int iD = sPListItem.ID;
				sortedList.Add(arrNewPositions[i], iD);
			}
		}
		if (sortedList.Count > 0)
		{
			int[] array = new int[sortedList.Count];
			int[] array2 = new int[sortedList.Count];
			for (int j = 0; j < sortedList.Count; j++)
			{
				array[j] = (int)sortedList.GetByIndex(j);
				array2[j] = (int)sortedList.GetKey(j) + 1;
			}
			object pvarItemIDs = array;
			object pvarPositions = array2;
			string bstrRootFolderUrl = ((m_Query.Folder == null) ? null : m_Query.Folder.ServerRelativeUrl);
			SPWeb web = m_List.Lists.Web;
			SPSecurity.SetListInHttpContext(HttpContext.Current, m_List.InternalName);
			web.Request.ExecuteBatchReorder(web.Url, m_List.ID.ToString("B").ToUpper(), bstrRootFolderUrl, ref pvarItemIDs, ref pvarPositions);
			SetListItemsStateAsDirty();
		}
	}

	internal void CopyRow(SPListItemCollection srcListItems, int iSrcIndex, int iDestIndex)
	{
		srcListItems.EnsureListItemsData();
		if (iSrcIndex < 0 || iSrcIndex >= srcListItems.m_iRowCount)
		{
			throw new ArgumentOutOfRangeException();
		}
		if (iDestIndex < 0 || iDestIndex >= m_iRowCount)
		{
			throw new ArgumentOutOfRangeException();
		}
		for (int i = 0; i < m_iColumnCount; i++)
		{
			m_arrItemsData[i, iDestIndex] = srcListItems.m_arrItemsData[i, iSrcIndex];
		}
		m_arrDirtyItems[iDestIndex] = srcListItems.m_arrDirtyItems[iSrcIndex];
	}

	internal void SetBooleanColumnValue(object value, DataRow dr, int iCol, bool bUseBooleanDataType)
	{
		bool flag;
		switch (Convert.ToString(value, CultureInfo.InvariantCulture))
		{
		case "1":
		case "-1":
			flag = true;
			break;
		case "0":
			flag = false;
			break;
		default:
			flag = Convert.ToBoolean(value, CultureInfo.InvariantCulture);
			break;
		}
		if (bUseBooleanDataType)
		{
			dr[iCol] = flag;
		}
		else
		{
			dr[iCol] = (flag ? "1" : "0");
		}
	}
}
