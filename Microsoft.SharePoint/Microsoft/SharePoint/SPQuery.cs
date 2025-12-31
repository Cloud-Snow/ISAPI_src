using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a query in a list view. </summary>
[ClientCallableType(Name = "CamlQuery", ServerTypeId = "{3d248d7b-fc86-40a3-aa97-02a75d69fb8a}", ValueObject = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPQuery
{
	[Flags]
	internal enum SPQueryOpt : uint
	{
		None = 0u,
		UniqueId = 1u,
		ItemId = 2u,
		IgnoreCollation = 4u,
		ManyItemIds = 8u,
		ManyFolders = 0x10u,
		SearchCrawl = 0x40u,
		ItemIdRange = 0x80u,
		FileRef = 0x100u,
		OptimizeLookups = 0x200u
	}

	private const string BDC_TRIVIAL_QUERY = "<Where><Eq><FieldRef Name=\"BdcIdentity\"/><Value Type=\"Text\"></Value></Eq></Where>";

	private const string BDC_TRIVIAL_QUERY_FIELDREF = "<FieldRef Name=\"BdcIdentity\"/>";

	private bool m_bIncludeMandatoryColumns;

	private bool m_bRecurrenceOrderBy;

	private bool m_bExpandUserField;

	private string m_strMethod;

	private XmlNode m_xnMethod;

	private IView m_iviewFinder;

	private string m_strQuery;

	private string m_strAggregate;

	private string m_strViewFields;

	private string m_strProjectedFields;

	private string m_strJoins;

	private uint m_RowLimit = 2147483647u;

	private string m_folderServerRelativeUrl;

	private SPFolder m_Folder;

	private string m_strViewAttributes;

	private SAFEARRAYFLAGS m_SafeArrayFlags;

	private SPList m_List;

	private int m_iMeetingInstanceId = -3;

	private string m_strViewXml;

	private SPListItemCollectionPosition m_licpPos;

	private bool m_bIndividualProperties;

	private bool m_bIncludePermissions;

	private bool m_bIncludeAttachmentUrls;

	private bool m_bIncludeAttachmentVersion;

	private bool m_bIncludeViewFieldsOnly;

	private bool m_bConsiderManagedPipe;

	private SPListGetDataTableOptions m_DataTableOptions;

	private int m_iSingleItemId;

	private DateTime m_CalendarDate = DateTime.MinValue;

	private SPQueryOpt m_grfQueryOpt;

	private SPQueryThrottleOption m_queryThrottleMode;

	internal bool? m_bExpandUserFieldState = null;

	private bool m_brenderForDataView;

	private bool m_bUseServerFormat;

	public string Method
	{
		get
		{
			return m_strMethod;
		}
		set
		{
			m_strMethod = value;
		}
	}

	private XmlNode MethodXml
	{
		get
		{
			if (m_xnMethod == null && !string.IsNullOrEmpty(m_strMethod))
			{
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(m_strMethod)))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				m_xnMethod = xmlDocument.DocumentElement;
			}
			return m_xnMethod;
		}
	}

	/// <summary>Gets or sets the inner XML used in the query. </summary>
	/// <returns>A string that contains a fragment in Collaborative Application Markup Language that defines the query. The string corresponds to the inner XML of the Query element in CAML, excluding the opening and closing &lt;Query&gt;&lt;/Query&gt; tags.</returns>
	public string Query
	{
		get
		{
			return m_strQuery;
		}
		set
		{
			m_strQuery = value;
		}
	}

	internal string Aggregate
	{
		get
		{
			return m_strAggregate;
		}
		set
		{
			m_strAggregate = value;
		}
	}

	/// <summary>Gets or sets the fields that are returned in the query. </summary>
	/// <returns>A string that contains a fragment in Collaborative Application Markup Language that specifies the view fields.</returns>
	public string ViewFields
	{
		get
		{
			return m_strViewFields;
		}
		set
		{
			m_strViewFields = value;
		}
	}

	internal bool HasViewFields { get; set; }

	public string Joins
	{
		get
		{
			return m_strJoins;
		}
		set
		{
			m_strJoins = value;
		}
	}

	public string ProjectedFields
	{
		get
		{
			return m_strProjectedFields;
		}
		set
		{
			m_strProjectedFields = value;
		}
	}

	/// <summary>Gets or sets a limit for the number of items returned in the query per page. </summary>
	/// <returns>An unsigned 32-bit integer that specifies the row limit.</returns>
	public uint RowLimit
	{
		get
		{
			return m_RowLimit;
		}
		set
		{
			m_RowLimit = value;
		}
	}

	/// <summary>Gets or sets the attributes of the view used in the query. </summary>
	/// <returns>A string that contains the view attributes.</returns>
	public string ViewAttributes
	{
		get
		{
			return m_strViewAttributes;
		}
		set
		{
			m_strViewAttributes = value;
		}
	}

	/// <summary>Gets or sets the ID that specifies the meeting instance from which to return information in the query. </summary>
	/// <returns>A 32-bit integer that specifies the ID.</returns>
	public int MeetingInstanceId
	{
		get
		{
			return m_iMeetingInstanceId;
		}
		set
		{
			m_iMeetingInstanceId = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether fields that are required for calculated fields are returned in the query. Mandatory columns include, for example, owsHiddenVersion, dependent fields, and required fields.</summary>
	/// <returns>true if required and dependent fields are returned; otherwise, false.</returns>
	public bool IncludeMandatoryColumns
	{
		get
		{
			return m_bIncludeMandatoryColumns;
		}
		set
		{
			m_bIncludeMandatoryColumns = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the sort order used to display items in an application that interacts with a SharePoint list remains the same as the sort order used in the browser. </summary>
	/// <returns>true if the sort order within the application remains the same as in the browser; otherwise, false.</returns>
	public bool RecurrenceOrderBy
	{
		get
		{
			return m_bRecurrenceOrderBy;
		}
		set
		{
			m_bRecurrenceOrderBy = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to use special rendering for user field values that makes them include the login name, e-mail address, Session Initiation Protocol (SIP) address, and title, when present, which causes a user field to behave as a multilookup field.</summary>
	/// <returns>true to specify that special rendering be used for user field values so that they include the login name, e-mail address, Session Initiation Protocol (SIP) address, and title; otherwise, false.</returns>
	public bool ExpandUserField
	{
		get
		{
			return m_bExpandUserField;
		}
		set
		{
			m_bExpandUserField = value;
			m_bExpandUserFieldState = m_bExpandUserField;
		}
	}

	[ClientCallable(Name = "FolderServerRelativeUrl")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)]
	internal string FolderServerRelativeUrl_Client
	{
		get
		{
			return m_folderServerRelativeUrl;
		}
		set
		{
			m_folderServerRelativeUrl = value;
		}
	}

	/// <summary>Gets or sets the folder within a document library from which to return items in the query. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the folder.</returns>
	public SPFolder Folder
	{
		get
		{
			return m_Folder;
		}
		set
		{
			m_Folder = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the query returns security information, including access control lists and scopes.</summary>
	/// <returns>true to specify that the query return security information, including access control lists and scopes; otherwise, false.</returns>
	public bool IncludeAllUserPermissions
	{
		get
		{
			return GetSafeArrayFlag(SAFEARRAYFLAGS.SAFEARRAYFLAG_GETSECURITYDATA);
		}
		set
		{
			SetSafeArrayFlag(value, SAFEARRAYFLAGS.SAFEARRAYFLAG_GETSECURITYDATA);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the query returns dates in Coordinated Universal Time (UTC) format. </summary>
	/// <returns>true if dates are returned in UTC format; otherwise, false.</returns>
	[ClientCallableProperty(Name = "DatesInUtc")]
	public bool DatesInUtc
	{
		get
		{
			return GetSafeArrayFlag(SAFEARRAYFLAGS.SAFEARRAYFLAG_DATES_IN_UTC);
		}
		set
		{
			SetSafeArrayFlag(value, SAFEARRAYFLAGS.SAFEARRAYFLAG_DATES_IN_UTC);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether text that resembles a hyperlink within the data set returned by the query is automatically formatted as a hyperlink. </summary>
	/// <returns>true if text that resembles a hyperlink is automatically formatted as a hyperlink; otherwise, false.</returns>
	public bool AutoHyperlink
	{
		get
		{
			return GetSafeArrayFlag(SAFEARRAYFLAGS.SAFEARRAYFLAG_AUTOHYPERLINK);
		}
		set
		{
			SetSafeArrayFlag(value, SAFEARRAYFLAGS.SAFEARRAYFLAG_AUTOHYPERLINK);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to expand recurrent events in the calendar view.</summary>
	/// <returns>true to expand recurrent events; otherwise, false.</returns>
	public bool ExpandRecurrence
	{
		get
		{
			return GetSafeArrayFlag(SAFEARRAYFLAGS.SAFEARRAYFLAG_EXPANDRECURRENCE);
		}
		set
		{
			SetSafeArrayFlag(value, SAFEARRAYFLAGS.SAFEARRAYFLAG_EXPANDRECURRENCE);
		}
	}

	/// <summary>Gets or sets the calendar date of the SharePoint site.</summary>
	/// <returns>A System.DateTime structure that contains the date based on the time-date format definition set on the system.</returns>
	public DateTime CalendarDate
	{
		get
		{
			return m_CalendarDate;
		}
		set
		{
			m_CalendarDate = value;
		}
	}

	internal bool CacheRowsetAndId
	{
		get
		{
			return GetSafeArrayFlag(SAFEARRAYFLAGS.SAFEARRAYFLAG_CACHEROWSETANDID);
		}
		set
		{
			SetSafeArrayFlag(value, SAFEARRAYFLAGS.SAFEARRAYFLAG_CACHEROWSETANDID);
		}
	}

	internal int SingleItemId
	{
		get
		{
			return m_iSingleItemId;
		}
		set
		{
			m_iSingleItemId = value;
			ItemIdQuery = m_iSingleItemId != 0;
		}
	}

	internal SPQueryOpt QueryOpt
	{
		get
		{
			return m_grfQueryOpt;
		}
		set
		{
			m_grfQueryOpt = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether query selectivity is based on list item ID.</summary>
	/// <returns>true to specify that the query is based on list item ID; otherwise, false.</returns>
	public bool ItemIdQuery
	{
		get
		{
			return (m_grfQueryOpt & SPQueryOpt.ItemIdRange) != 0;
		}
		set
		{
			if (value)
			{
				m_grfQueryOpt |= SPQueryOpt.ItemIdRange;
			}
			else
			{
				m_grfQueryOpt &= ~SPQueryOpt.ItemIdRange;
			}
		}
	}

	internal SAFEARRAYFLAGS SafeArrayFlags => m_SafeArrayFlags;

	/// <summary>Gets or sets a Boolean value that specifies whether to include properties in the query.</summary>
	/// <returns>true to include properties in the query; otherwise, false.</returns>
	public bool IndividualProperties
	{
		get
		{
			return m_bIndividualProperties;
		}
		set
		{
			m_bIndividualProperties = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the query returns security information.</summary>
	/// <returns>true to return security information; otherwise, false.</returns>
	public bool IncludePermissions
	{
		get
		{
			return m_bIncludePermissions;
		}
		set
		{
			m_bIncludePermissions = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to include the encoded full URLs, delimited by ;#, of attachments to each item.</summary>
	/// <returns>true to include the encoded full URLs of attachments; otherwise, false.</returns>
	public bool IncludeAttachmentUrls
	{
		get
		{
			return m_bIncludeAttachmentUrls;
		}
		set
		{
			m_bIncludeAttachmentUrls = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to include the unique identifier and version number, delimited by ;#, of attachments to each item.</summary>
	/// <returns>true to include the unique identifier and version number of attachments; otherwise, false.</returns>
	public bool IncludeAttachmentVersion
	{
		get
		{
			return m_bIncludeAttachmentVersion;
		}
		set
		{
			m_bIncludeAttachmentVersion = value;
		}
	}

	public SPQueryThrottleOption QueryThrottleMode
	{
		get
		{
			return m_queryThrottleMode;
		}
		set
		{
			m_queryThrottleMode = value;
		}
	}

	public bool ViewFieldsOnly
	{
		get
		{
			return m_bIncludeViewFieldsOnly;
		}
		set
		{
			m_bIncludeViewFieldsOnly = value;
		}
	}

	internal bool RenderForDataView
	{
		get
		{
			return m_brenderForDataView;
		}
		set
		{
			m_brenderForDataView = value;
		}
	}

	internal bool UseServerDataFormat
	{
		get
		{
			return m_bUseServerFormat;
		}
		set
		{
			m_bUseServerFormat = value;
		}
	}

	internal bool ConsiderManagedPipe
	{
		get
		{
			return m_bConsiderManagedPipe;
		}
		set
		{
			m_bConsiderManagedPipe = value;
		}
	}

	internal SPListGetDataTableOptions DataTableOptions
	{
		get
		{
			return m_DataTableOptions;
		}
		set
		{
			m_DataTableOptions = value;
		}
	}

	/// <summary>Gets or sets the XML schema that defines the view. </summary>
	/// <returns>A string that contains the view schema in Collaborative Application Markup Language.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "aa", Value = "It MUST defines view element")]
	[ClientCallable]
	public string ViewXml
	{
		get
		{
			return GetViewXml(bDontAddViewFieldsIfEmpty: false);
		}
		set
		{
			m_strViewXml = value;
			ExtractJoinsAndProjectedFieldsFromView();
		}
	}

	internal SPList List
	{
		get
		{
			return m_List;
		}
		set
		{
			m_List = value;
		}
	}

	/// <summary>Gets or sets an object that is used to obtain the next set of rows in a paged view of a list. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemCollectionPosition" /> object.</returns>
	[ClientCallable]
	public SPListItemCollectionPosition ListItemCollectionPosition
	{
		get
		{
			return m_licpPos;
		}
		set
		{
			m_licpPos = value;
		}
	}

	internal static SPQuery TrivialQuery
	{
		get
		{
			SPQuery sPQuery = new SPQuery();
			sPQuery.Query = "<Where><Eq><FieldRef Name=\"ID\"/><Value Type=\"Integer\">-1</Value></Eq></Where>";
			sPQuery.ViewFields = "<FieldRef Name=\"ID\"/>";
			return sPQuery;
		}
	}

	internal static SPQuery TrivialQueryUtc
	{
		get
		{
			SPQuery sPQuery = new SPQuery();
			sPQuery.Query = "<Where><Eq><FieldRef Name=\"ID\"/><Value Type=\"Integer\">-1</Value></Eq></Where>";
			sPQuery.ViewFields = "<FieldRef Name=\"ID\"/>";
			sPQuery.DatesInUtc = true;
			return sPQuery;
		}
	}

	internal static SPQuery TrivialQueryExternalList
	{
		get
		{
			SPQuery sPQuery = new SPQuery();
			sPQuery.Query = "<Where><Eq><FieldRef Name=\"BdcIdentity\"/><Value Type=\"Text\"></Value></Eq></Where>";
			sPQuery.ViewFields = "<FieldRef Name=\"BdcIdentity\"/>";
			return sPQuery;
		}
	}

	internal static SPQuery TrivialQueryExternalListUtc
	{
		get
		{
			SPQuery trivialQueryExternalList = TrivialQueryExternalList;
			trivialQueryExternalList.DatesInUtc = true;
			return trivialQueryExternalList;
		}
	}

	internal IView FinderView
	{
		get
		{
			if (m_iviewFinder == null && m_List != null && m_List.HasExternalDataSource)
			{
				XmlNode methodXml = MethodXml;
				SPListDataSource dataSource = m_List.DataSource;
				IMethodInstance methodInstance = dataSource.DetermineFinderByMethodXml(methodXml);
				m_iviewFinder = dataSource.Entity.GetFinderView(methodInstance.Name);
			}
			return m_iviewFinder;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPQuery" /> class.</summary>
	public SPQuery()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPQuery" /> class by using the specified view. </summary>
	/// <param name="view"></param>
	public SPQuery(SPView view)
	{
		m_strMethod = view.Method;
		m_xnMethod = view.GetNodeFromXmlDom("Method");
		m_strQuery = view.Query;
		m_strViewFields = view.ViewFields.SchemaXml;
		m_RowLimit = view.RowLimit;
		m_List = view.ParentList;
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
		XmlAttributeCollection attributes = view.Node.Attributes;
		int count = attributes.Count;
		for (int i = 0; i < count; i++)
		{
			XmlAttribute xmlAttribute = attributes[i];
			xmlTextWriter.WriteAttributeString(xmlAttribute.Name, xmlAttribute.Value);
		}
		m_strViewAttributes = stringWriter.ToString();
	}

	internal SPQuery(SPQuery query)
	{
		Method = query.Method;
		m_xnMethod = query.m_xnMethod;
		Query = query.Query;
		ViewFields = query.ViewFields;
		RowLimit = query.RowLimit;
		ViewAttributes = query.ViewAttributes;
		MeetingInstanceId = query.MeetingInstanceId;
		IncludeMandatoryColumns = query.IncludeMandatoryColumns;
		RecurrenceOrderBy = query.RecurrenceOrderBy;
		IndividualProperties = query.IndividualProperties;
		IncludePermissions = query.IncludePermissions;
		Folder = query.Folder;
		DatesInUtc = query.DatesInUtc;
		List = query.List;
		ListItemCollectionPosition = query.ListItemCollectionPosition;
		m_SafeArrayFlags = query.SafeArrayFlags;
		ViewFieldsOnly = query.ViewFieldsOnly;
		RenderForDataView = query.RenderForDataView;
		ExpandUserField = query.ExpandUserField;
		Aggregate = query.Aggregate;
		Joins = query.Joins;
		ProjectedFields = query.ProjectedFields;
		ExpandRecurrence = query.ExpandRecurrence;
		AutoHyperlink = query.AutoHyperlink;
	}

	internal static SPQuery TrivialItemQuery(int itemID, SPFolder rootfolder, bool expandUserField = false)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<Where><Eq><FieldRef Name=\"ID\"/><Value Type=\"Integer\">" + itemID.ToString(CultureInfo.InvariantCulture) + "</Value></Eq></Where>";
		sPQuery.SingleItemId = itemID;
		string viewAttributes;
		if (rootfolder == null)
		{
			viewAttributes = "Scope=\"RecursiveAll\" ";
		}
		else
		{
			viewAttributes = string.Empty;
			sPQuery.Folder = rootfolder;
		}
		sPQuery.ViewAttributes = viewAttributes;
		if (expandUserField)
		{
			sPQuery.ExpandUserField = true;
		}
		return sPQuery;
	}

	private bool GetSafeArrayFlag(SAFEARRAYFLAGS saflag)
	{
		return (m_SafeArrayFlags & saflag) != 0;
	}

	private void SetSafeArrayFlag(bool bValue, SAFEARRAYFLAGS saflag)
	{
		if (bValue)
		{
			m_SafeArrayFlags |= saflag;
		}
		else
		{
			m_SafeArrayFlags &= ~saflag;
		}
	}

	private bool MethodAllowsField(SPField fldCandidate)
	{
		return SPExternalList.FieldAllowedForSPQuery(fldCandidate, this);
	}

	internal string PeekViewXml()
	{
		return m_strViewXml;
	}

	internal string GetViewXml(bool bDontAddViewFieldsIfEmpty)
	{
		if (m_strViewXml != null)
		{
			return m_strViewXml;
		}
		StringBuilder stringBuilder = new StringBuilder("<View");
		if (m_strViewAttributes != null)
		{
			stringBuilder.Append(" ");
			stringBuilder.Append(m_strViewAttributes);
		}
		stringBuilder.Append(">");
		if (!string.IsNullOrEmpty(m_strMethod))
		{
			stringBuilder.Append(m_strMethod);
		}
		stringBuilder.Append("<Query>");
		if (!string.IsNullOrEmpty(m_strQuery))
		{
			stringBuilder.Append(m_strQuery);
		}
		stringBuilder.Append("</Query>");
		if (!string.IsNullOrEmpty(m_strAggregate))
		{
			stringBuilder.Append(m_strAggregate);
		}
		if (string.IsNullOrEmpty(m_strViewFields))
		{
			if (m_List == null)
			{
				throw new Exception(SPResource.GetString("ListPropertyNotSet"));
			}
			if (!bDontAddViewFieldsIfEmpty)
			{
				SPFieldCollection fields = m_List.Fields;
				stringBuilder.Append("<ViewFields>");
				foreach (SPField item in fields)
				{
					if (m_List == null || !m_List.HasExternalDataSource || MethodAllowsField(item))
					{
						stringBuilder.Append("<FieldRef Name=\"");
						stringBuilder.Append(item.InternalName);
						stringBuilder.Append("\" />");
					}
				}
				if (!string.IsNullOrEmpty(m_strProjectedFields))
				{
					using StringReader input = new StringReader(m_strProjectedFields);
					XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
					xmlReaderSettings.ConformanceLevel = ConformanceLevel.Fragment;
					using XmlReader xmlReader = XmlReader.Create(input, xmlReaderSettings);
					while (xmlReader.Read())
					{
						if (xmlReader.NodeType == XmlNodeType.Element)
						{
							string attribute = xmlReader.GetAttribute("Name");
							if (attribute == null)
							{
								ULS.SendTraceTag(2021159015u, ULSCat.msoulscat_WSS_Fields, ULSTraceLevel.High, "Invalid projected field encountered when creating maximal view.");
								continue;
							}
							stringBuilder.Append("<FieldRef Name=\"");
							stringBuilder.Append(attribute);
							stringBuilder.Append("\" />");
						}
					}
				}
				stringBuilder.Append("</ViewFields>");
			}
		}
		else
		{
			stringBuilder.Append("<ViewFields>");
			stringBuilder.Append(m_strViewFields);
			stringBuilder.Append("</ViewFields>");
		}
		if (!string.IsNullOrEmpty(m_strProjectedFields))
		{
			stringBuilder.Append("<ProjectedFields>");
			stringBuilder.Append(m_strProjectedFields);
			stringBuilder.Append("</ProjectedFields>");
		}
		if (!string.IsNullOrEmpty(m_strJoins))
		{
			stringBuilder.Append("<Joins>");
			stringBuilder.Append(m_strJoins);
			stringBuilder.Append("</Joins>");
		}
		stringBuilder.Append("<RowLimit Paged=\"TRUE\">");
		stringBuilder.Append(m_RowLimit);
		stringBuilder.Append("</RowLimit>");
		stringBuilder.Append("</View>");
		m_strViewXml = stringBuilder.ToString();
		return m_strViewXml;
	}

	internal void ExtractJoinsAndProjectedFieldsFromView()
	{
		if (string.IsNullOrEmpty(m_strViewXml))
		{
			return;
		}
		try
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(m_strViewXml)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			XmlNode xmlNode = xmlDocument.SelectSingleNode("//View/Joins");
			if (xmlNode != null)
			{
				Joins = xmlNode.InnerXml;
			}
			XmlNode xmlNode2 = xmlDocument.SelectSingleNode("//View/ProjectedFields");
			if (xmlNode2 != null)
			{
				ProjectedFields = xmlNode2.InnerXml;
			}
		}
		catch (XmlException)
		{
		}
	}

	internal void LogFeatureUse(string prefix, string suffix)
	{
		if (!string.IsNullOrEmpty(Aggregate))
		{
			SPFeatureUseProvider.LogFeatureUse(prefix + "Aggregate" + suffix);
		}
		if (!string.IsNullOrEmpty(ProjectedFields))
		{
			SPFeatureUseProvider.LogFeatureUse(prefix + "ProjectedFields" + suffix);
		}
		if (!string.IsNullOrEmpty(Joins))
		{
			SPFeatureUseProvider.LogFeatureUse(prefix + "Joins" + suffix);
		}
		if (MeetingInstanceId != -3)
		{
			SPFeatureUseProvider.LogFeatureUse(prefix + "MeetingInstance" + suffix);
		}
		if (QueryOpt != SPQueryOpt.None)
		{
			if ((QueryOpt & SPQueryOpt.UniqueId) == SPQueryOpt.UniqueId)
			{
				SPFeatureUseProvider.LogFeatureUse(prefix + "UniqueId" + suffix);
			}
			if ((QueryOpt & SPQueryOpt.ItemId) == SPQueryOpt.ItemId)
			{
				SPFeatureUseProvider.LogFeatureUse(prefix + "ItemId" + suffix);
			}
			if ((QueryOpt & SPQueryOpt.IgnoreCollation) == SPQueryOpt.IgnoreCollation)
			{
				SPFeatureUseProvider.LogFeatureUse(prefix + "IgnoreCollation" + suffix);
			}
			if ((QueryOpt & SPQueryOpt.ManyItemIds) == SPQueryOpt.ManyItemIds)
			{
				SPFeatureUseProvider.LogFeatureUse(prefix + "ManyItemIds" + suffix);
			}
			if ((QueryOpt & SPQueryOpt.ManyFolders) == SPQueryOpt.ManyFolders)
			{
				SPFeatureUseProvider.LogFeatureUse(prefix + "ManyFolders" + suffix);
			}
			if ((QueryOpt & SPQueryOpt.SearchCrawl) == SPQueryOpt.SearchCrawl)
			{
				SPFeatureUseProvider.LogFeatureUse(prefix + "SearchCrawl" + suffix);
			}
			if ((QueryOpt & SPQueryOpt.FileRef) == SPQueryOpt.FileRef)
			{
				SPFeatureUseProvider.LogFeatureUse(prefix + "FileRef" + suffix);
			}
		}
	}
}
