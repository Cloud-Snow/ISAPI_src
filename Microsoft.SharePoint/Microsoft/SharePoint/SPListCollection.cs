using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPList" /> objects.</summary>
[ClientCallableType(Name = "ListCollection", CollectionChildItemType = typeof(SPList), CollectionIndexerMethodClientName = "GetById", CollectionCreateEntityMethodClientName = "Create", ServerTypeId = "{1E78B736-61F0-441c-A785-10FC25387C8D}", SampleUrl = "{apiroot}/web/lists")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPListCollection : SPBaseCollection
{
	internal enum ListsFields
	{
		Min = -1,
		DocTemplateUrl,
		DefaultViewUrl,
		MobileDefaultViewUrl,
		ID,
		Title,
		Description,
		ImageUrl,
		Name,
		BaseType,
		FeatureId,
		ServerTemplate,
		Created,
		Modified,
		LastDeleted,
		Version,
		Direction,
		ThumbnailSize,
		WebImageWidth,
		WebImageHeight,
		Flags,
		ItemCount,
		AnonymousPermMask,
		RootFolder,
		ReadSecurity,
		WriteSecurity,
		Author,
		EventSinkAssembly,
		EventSinkClass,
		EventSinkData,
		EmailAlias,
		WebFullUrl,
		WebId,
		SendToLocation,
		ScopeId,
		MajorVersionLimit,
		MajorWithMinorVersionsLimit,
		WorkFlowId,
		HasUniqueScopes,
		NoThrottleListOperations,
		HasRelatedLists,
		Followable,
		ValidationFormula,
		ValidationMessage,
		TitleResourceId,
		DescriptionResourceId,
		Acl,
		Flags2,
		RootFolderId,
		Max
	}

	internal enum CreateFlags : uint
	{
		None,
		FromSTP
	}

	private SPWeb m_web;

	private int m_dwCount;

	private object[,] m_arrListsData;

	private bool m_bListsDataInited;

	internal bool m_bFetchedAllLists;

	internal uint m_dwGetListFlags;

	internal bool m_bSecurityTrim = true;

	private SPBaseType m_BaseType;

	private SPBaseType m_BaseTypeAlt = SPBaseType.UnspecifiedBaseType;

	private bool m_bBaseTypeInited;

	private SPListTemplateType m_ListTemplateType = SPListTemplateType.GenericList;

	private bool m_bListTemplateTypeInited;

	internal SPListPropertyFlags m_filterFlags = SPListPropertyFlags.InvalidFlags;

	internal bool m_bPrefetchMetadata;

	internal bool m_bPrefetchRelatedFields;

	internal bool m_bGetSecurityData;

	private int m_citemsRecycled;

	internal override bool IsDirty => !m_bListsDataInited;

	/// <summary>Gets the parent Web site of the collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent Web site.</returns>
	public SPWeb Web => m_web;

	/// <summary>Gets the number of lists in the collection. </summary>
	/// <returns>A 32-bit integer that specifies the number of lists.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			EnsureListsData(null);
			return m_dwCount;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether only lists to which the current user has permissions are returned from the collection. </summary>
	/// <returns>true if only lists to which the user has permissions are returned; false if all lists in the collection are returned.</returns>
	public bool ListsForCurrentUser
	{
		get
		{
			return m_bSecurityTrim;
		}
		set
		{
			if (m_bSecurityTrim != value)
			{
				m_web.Request.UpdateListSecurityTrim(m_web.Url);
				m_bSecurityTrim = value;
				SetListsStateAsDirty();
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to return the URL of the default mobile view for lists in the collection.</summary>
	/// <returns>true to return the URL of the default mobile view for each list in the collection; otherwise, false to return null for the default mobile view URL.</returns>
	public bool IncludeMobileDefaultViewUrl
	{
		get
		{
			return (m_dwGetListFlags & 0x10) == 16;
		}
		set
		{
			if (!IncludeMobileDefaultViewUrl && value)
			{
				if (!IsDirty)
				{
					throw new InvalidOperationException();
				}
				m_dwGetListFlags |= 16u;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the root folder of a list in the collection is returned by the <see cref="P:Microsoft.SharePoint.SPList.RootFolder" /> property.</summary>
	/// <returns>true if the root folder is returned by the <see cref="P:Microsoft.SharePoint.SPList.RootFolder" /> property; otherwise, false.</returns>
	public bool IncludeRootFolder
	{
		get
		{
			return (m_dwGetListFlags & 1) == 1;
		}
		set
		{
			if (!IncludeRootFolder && value)
			{
				m_dwGetListFlags |= 1u;
				SetListsStateAsDirty();
			}
		}
	}

	internal int RecycleBinCount => m_citemsRecycled;

	/// <summary>Gets the list object that has the specified name from the collection. In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPListCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	/// <param name="strListName">A string that contains the name.</param>
	public SPList this[[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)][ClientCallableParameter(Name = "title")] string strListName]
	{
		[ClientCallableMethod(Name = "GetByTitle", ReturnObjectIdentity = true, CacheReturnValue = true, CaseInsensitiveCache = true, OperationType = OperationType.Read)]
		get
		{
			return GetListByName(strListName, bThrowException: true);
		}
	}

	/// <summary>Gets the list object at the specified index in the collection. In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPListCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPList this[int index]
	{
		get
		{
			if (index < 0 || index >= Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			return CreateSPList((uint)index);
		}
	}

	/// <summary>Gets the list object from the collection that has the specified GUID. In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPListCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	/// <param name="uniqueID">A System.Guid objectthat specifies the GUID.</param>
	public SPList this[Guid uniqueID] => GetListById(uniqueID, bThrowException: true);

	internal SPListCollection(SPWeb web)
	{
		m_web = web;
	}

	internal SPListCollection(SPWeb web, SPBaseType baseType)
		: this(web)
	{
		m_BaseType = baseType;
		m_bBaseTypeInited = true;
	}

	internal SPListCollection(SPWeb web, SPBaseType baseType, SPBaseType baseTypeAlt, bool bGetRecycleBinCount)
		: this(web, baseType)
	{
		m_BaseTypeAlt = baseTypeAlt;
		if (bGetRecycleBinCount)
		{
			m_dwGetListFlags |= 2u;
		}
	}

	internal SPListCollection(SPWeb web, SPListTemplateType templateType)
		: this(web)
	{
		m_ListTemplateType = templateType;
		m_bListTemplateTypeInited = true;
	}

	internal SPListCollection(SPWeb web, SPListPropertyFlags flags)
		: this(web)
	{
		m_filterFlags = flags;
	}

	internal SPListCollection(SPWeb web, bool getFGPLists)
		: this(web)
	{
		if (getFGPLists)
		{
			m_dwGetListFlags |= 64u;
		}
	}

	internal SPList GetListByName(string strListName, bool bThrowException)
	{
		EnsureListsData(null);
		SPList sPList = null;
		for (int i = 0; i < m_dwCount; i++)
		{
			if (SPUtility.StsCompareStrings(strListName, (string)m_arrListsData[4, (int)checked((nint)i)]))
			{
				sPList = CreateSPList((uint)i);
				break;
			}
		}
		if (sPList == null && bThrowException)
		{
			string message = SPResource.GetString("ListDoesNotExist", strListName, (Web != null) ? Web.Url : string.Empty);
			ResourceNotFoundException innerException = new ResourceNotFoundException(message);
			throw new ArgumentException(message, innerException);
		}
		return sPList;
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		EnsureListsData(null);
	}

	internal SPList GetListById(Guid uniqueID, bool bThrowException)
	{
		return ItemByInternalName(uniqueID.ToString("B").ToUpper(CultureInfo.InvariantCulture), bThrowException);
	}

	/// <summary>Returns the list with the specified GUID from the collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	/// <param name="uniqueId">The GUID for the list to return.</param>
	/// <param name="bFetchMetadata">true to retrieve metadata for the views and forms of the list; otherwise, false.</param>
	public SPList GetList(Guid uniqueId, bool fetchMetadata)
	{
		m_bPrefetchMetadata = fetchMetadata;
		return this[uniqueId];
	}

	[ClientCallableMethod(CacheReturnValue = true, OperationType = OperationType.Read)]
	internal SPList GetById([ClientCallableParameter(Name = "id")] Guid uniqueId)
	{
		return GetList(uniqueId, fetchMetadata: false);
	}

	/// <summary>Returns the list with the specified GUID from the collection, including security data.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	/// <param name="uniqueId">The GUID for the list to return.</param>
	/// <param name="bFetchMetadata">true to retrieve metadata for the views and forms of the list; otherwise, false.</param>
	/// <param name="bFetchSecurityData">true to retrieve security data for the list; otherwise, false.</param>
	public SPList GetList(Guid uniqueId, bool fetchMetadata, bool fetchSecurityData)
	{
		m_bPrefetchMetadata = fetchMetadata;
		m_bGetSecurityData = fetchSecurityData;
		return this[uniqueId];
	}

	public SPList GetList(Guid uniqueId, bool fetchMetadata, bool fetchSecurityData, bool fetchRelatedFields)
	{
		m_bPrefetchMetadata = fetchMetadata;
		m_bGetSecurityData = fetchSecurityData;
		m_bPrefetchRelatedFields = fetchRelatedFields;
		return this[uniqueId];
	}

	public SPList TryGetList(string listTitle)
	{
		return GetListByName(listTitle, bThrowException: false);
	}

	/// <summary>Checks data for a specified list and, if necessary, updates the list to ensure that the most current data is used.</summary>
	/// <param name="strListName">A string that contains the name of a list.  </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected void EnsureListsData(string strListName)
	{
		EnsureListsData(Guid.Empty, strListName);
	}

	private void EnsureListsData(Guid webId, string strListName)
	{
		if (!m_bListsDataInited || ((!m_bFetchedAllLists || !(Guid.Empty == webId)) && (strListName == null || !(strListName == (string)m_arrListsData[7u, 0u]))))
		{
			SPSecurity.SetListInHttpContext(HttpContext.Current, strListName);
			SP2DSafeArrayWriter sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
			m_web.Request.GetListsWithCallback(m_web.DefaultUrl, webId, strListName, (int)(m_bBaseTypeInited ? m_BaseType : SPBaseType.UnspecifiedBaseType), (int)(m_bBaseTypeInited ? m_BaseTypeAlt : SPBaseType.UnspecifiedBaseType), (int)(m_bListTemplateTypeInited ? m_ListTemplateType : SPListTemplateType.InvalidType), m_dwGetListFlags, (uint)m_filterFlags, m_bPrefetchMetadata, m_bSecurityTrim, bGetSecurityData: true, m_bPrefetchRelatedFields, sP2DSafeArrayWriter, out m_citemsRecycled);
			m_arrListsData = sP2DSafeArrayWriter.DataArray;
			m_dwCount = sP2DSafeArrayWriter.RowCount;
			_ = sP2DSafeArrayWriter.ColumnCount;
			m_bListsDataInited = true;
			if (strListName == null)
			{
				m_bFetchedAllLists = true;
			}
			else
			{
				m_bFetchedAllLists = false;
			}
		}
	}

	internal void SetListsStateAsDirty()
	{
		m_bListsDataInited = false;
		m_web.Request.ClearListCache();
		Web.Request.ClearAllVars(Web.Url);
	}

	private SPList CreateSPList(uint index)
	{
		uint num = Convert.ToUInt32(m_arrListsData[8u, index]);
		SPList sPList = null;
		switch ((SPBaseType)num)
		{
		case SPBaseType.DocumentLibrary:
		{
			SPListTemplateType sPListTemplateType = (SPListTemplateType)m_arrListsData[10u, index];
			SPListTemplateType sPListTemplateType2 = sPListTemplateType;
			if (sPListTemplateType2 == SPListTemplateType.PictureLibrary)
			{
				return new SPPictureLibrary(this, m_arrListsData, index);
			}
			return new SPDocumentLibrary(this, m_arrListsData, index);
		}
		case SPBaseType.Issue:
			return new SPIssueList(this, m_arrListsData, index);
		default:
			return (SPListTemplateType)m_arrListsData[10u, index] switch
			{
				SPListTemplateType.HealthRules => new SPHealthRulesList(this, m_arrListsData, index), 
				SPListTemplateType.HealthReports => new SPHealthReportsList(this, m_arrListsData, index), 
				_ => new SPList(this, m_arrListsData, index), 
			};
		}
	}

	internal SPList ItemByInternalName(string strInternalName)
	{
		return ItemByInternalName(strInternalName, bThrowException: true);
	}

	internal SPList ItemByInternalName(string strInternalName, bool bThrowException)
	{
		if (!string.IsNullOrEmpty(strInternalName))
		{
			try
			{
				strInternalName = new Guid(strInternalName).ToString("B").ToUpper(CultureInfo.InvariantCulture);
			}
			catch (FormatException)
			{
			}
		}
		try
		{
			EnsureListsData(strInternalName);
		}
		catch (SPException ex2)
		{
			if (!bThrowException && ex2.ErrorCode == -2130575322)
			{
				return null;
			}
			throw;
		}
		SPList sPList = null;
		for (uint num = 0u; num < m_dwCount; num++)
		{
			if (string.Compare(strInternalName, (string)m_arrListsData[7u, num], StringComparison.InvariantCultureIgnoreCase) == 0)
			{
				sPList = CreateSPList(num);
			}
		}
		if (sPList == null && bThrowException)
		{
			string message = SPResource.GetString(CultureInfo.CurrentUICulture, "ListGone");
			ResourceNotFoundException innerException = new ResourceNotFoundException(message);
			throw new ArgumentException(message, innerException);
		}
		return sPList;
	}

	internal SPList ItemByInternalName(Guid webId, string listName)
	{
		EnsureListsData(webId, listName);
		for (uint num = 0u; num < m_dwCount; num++)
		{
			if (string.Compare(listName, (string)m_arrListsData[7u, num], StringComparison.InvariantCultureIgnoreCase) == 0)
			{
				return CreateSPList(num);
			}
		}
		throw new ArgumentException();
	}

	internal SPList GetUniqueListByTemplateType(SPListTemplateType type)
	{
		if (m_bListsDataInited && (!m_bListTemplateTypeInited || m_ListTemplateType != type))
		{
			throw new InvalidOperationException();
		}
		m_dwGetListFlags |= 12u;
		return this[0];
	}

	/// <summary>Creates a list with the specified title, description, and list definition type. </summary>
	/// <returns>A System.Guid that identifies the new list.</returns>
	/// <param name="title"></param>
	/// <param name="description"></param>
	/// <param name="templateType">An <see cref="T:Microsoft.SharePoint.SPListTemplateType" /> value that specifies the type of list definition.</param>
	public virtual Guid Add(string title, string description, SPListTemplateType templateType)
	{
		string featureId = LegacyListTemplate.LookupAssociatedFeatureId(ref templateType);
		return Add(title, description, null, featureId, (int)templateType, null, SPListTemplate.QuickLaunchOptions.Off);
	}

	/// <summary>Creates a document library with the specified title, description, URL, Feature ID, list template type, and document template type.</summary>
	/// <returns>A GUID that identifies the new list.</returns>
	/// <param name="title"></param>
	/// <param name="description"></param>
	/// <param name="url"></param>
	/// <param name="featureId"></param>
	/// <param name="templateType">An integer that represents an <see cref="T:Microsoft.SharePoint.SPListTemplateType" /> value that specifies the type of list definition.</param>
	/// <param name="docTemplateType">A string that contains the integer ID for the document template type. This value corresponds to the Type attribute value that is specified for a document template in the Onet.xml file of the specified site template. The following list shows the default possible values:100 — None101 — Microsoft Office Word document102 — Microsoft Office SharePoint Designer Web page103 — Microsoft Office Excel spreadsheet104 — Microsoft Office PowerPoint presentation105 — Basic page 106 — Web Part page130 — Data connection1000 — Blank form</param>
	public virtual Guid Add(string title, string description, string url, string featureId, int templateType, string docTemplateType)
	{
		return Add(title, description, url, featureId, templateType, docTemplateType, SPListTemplate.QuickLaunchOptions.Off);
	}

	[ClientCallableExceptionConstraint(FixedId = "a", ErrorCode = -2130575237, Condition = "The template type used for list list creation is not a valid type specified by ListTemplateType.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "c", ErrorCode = -2130575342, Condition = "The list name specified SPListCreation.Title is already in use.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "e", Condition = "An Entity with the Entity Name equal to ListCreationInformation.DataSourceProperties[Entity]  and Entity Namespace equal to ListCreationInformation.DataSourceProperties[EntityNamespace] doesn't exist on the server, or a specific finder with name equal to ListCreationInformation.DataSourceProperties[SpecificFinderName] doesn't exist on the server.", ErrorType = typeof(MetadataObjectNotFoundException))]
	[ClientCallableMethod(Name = "Add", ReturnObjectIdentity = true, AddReturnValueToCollection = true, ClientMethodEndCodeSnippet = "ret.InitFromCreationInformation({0});")]
	internal SPList Add_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPListCreationInformation parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		string title = parameters.Title;
		string description = parameters.Description;
		string url = parameters.Url;
		IDictionary<string, string> dataSourceProperties = parameters.DataSourceProperties;
		SPListTemplate.QuickLaunchOptions quickLaunchOptions = (SPUtility.IsCompatibilityLevel15Up ? SPListTemplate.QuickLaunchOptions.On : parameters.QuickLaunchOption);
		Guid uniqueId;
		if (dataSourceProperties != null && dataSourceProperties.Count > 0)
		{
			SPListDataSource sPListDataSource = new SPListDataSource();
			foreach (KeyValuePair<string, string> item in dataSourceProperties)
			{
				sPListDataSource.SetProperty(item.Key, item.Value);
			}
			string srurlDefaultView = null;
			uniqueId = Add(title, description, url, sPListDataSource, null, quickLaunchOptions, out srurlDefaultView);
		}
		else
		{
			string featureId = ((!(parameters.TemplateFeatureId == Guid.Empty)) ? parameters.TemplateFeatureId.ToString() : null);
			int templateType = parameters.TemplateType;
			string docTemplateType = null;
			if (parameters.DocumentTemplateType != 0)
			{
				docTemplateType = parameters.DocumentTemplateType.ToString(CultureInfo.InvariantCulture);
			}
			string customSchemaXml = parameters.CustomSchemaXml;
			if (templateType == 122 || templateType == 117)
			{
				quickLaunchOptions = SPListTemplate.QuickLaunchOptions.Off;
			}
			uniqueId = Add(title, description, url, featureId, templateType, docTemplateType, customSchemaXml, null, quickLaunchOptions);
		}
		return GetList(uniqueId, fetchMetadata: false);
	}

	[ClientCallableMethod(Name = "Create", ClientLibraryTargets = ClientLibraryTargets.IntrinsicRESTful)]
	internal SPList Create_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPListEntityData parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		string title = parameters.Title;
		string description = parameters.Description;
		string url = null;
		string featureId = ((!(parameters.TemplateFeatureId == Guid.Empty)) ? parameters.TemplateFeatureId.ToString() : null);
		int baseTemplate = parameters.BaseTemplate;
		string docTemplateType = null;
		string schemaXml = parameters.SchemaXml;
		Guid uniqueId = Add(title, description, url, featureId, baseTemplate, docTemplateType, schemaXml, null, SPListTemplate.QuickLaunchOptions.Default);
		SPList list = GetList(uniqueId, fetchMetadata: false);
		if (RESTfulCreateOperationContext.Current != null)
		{
			RESTfulCreateOperationContext.Current.Update(list);
			list.Update();
		}
		return list;
	}

	/// <summary>Creates a list based on the specified title, description, URL, Feature ID, template type, document template type, and options for displaying a link to the list in Quick Launch.</summary>
	/// <returns>A GUID that identifies the new list.</returns>
	/// <param name="title"></param>
	/// <param name="description"></param>
	/// <param name="url"></param>
	/// <param name="featureId"></param>
	/// <param name="templateType">An integer that represents an <see cref="T:Microsoft.SharePoint.SPListTemplateType" /> value that specifies the type of list definition.</param>
	/// <param name="docTemplateType">A string that contains the integer ID for the document template type. This value corresponds to the Type attribute value that is specified for a document template in the Onet.xml file of the specified site template. The following list shows the default possible values:100 — None101 — Microsoft Office Word document102 — Microsoft Office SharePoint Designer Web page103 — Microsoft Office Excel spreadsheet104 — Microsoft Office PowerPoint presentation105 — Basic page 106 — Web Part page130 — Data connection1000 — Blank form</param>
	/// <param name="quickLaunchOptions">An <see cref="T:Microsoft.SharePoint.SPListTemplate.QuickLaunchOptions" /> value that specifies whether to display Quick Launch links. </param>
	public virtual Guid Add(string title, string description, string url, string featureId, int templateType, string docTemplateType, SPListTemplate.QuickLaunchOptions quickLaunchOptions)
	{
		return CreateList(title, description, url, featureId, templateType, docTemplateType, null, null, null, quickLaunchOptions, CreateFlags.None);
	}

	public virtual Guid Add(string title, string description, string url, string featureId, int templateType, string docTemplateType, string customSchemaXml, SPFeatureDefinition listInstanceFeatureDefintion, SPListTemplate.QuickLaunchOptions quickLaunchOptions)
	{
		return CreateList(title, description, url, featureId, templateType, docTemplateType, null, customSchemaXml, listInstanceFeatureDefintion, quickLaunchOptions, CreateFlags.None);
	}

	/// <summary>Creates a list with the specified title, description, and list template object. </summary>
	/// <returns>A GUID that identifies the new list.</returns>
	/// <param name="title"></param>
	/// <param name="description"></param>
	/// <param name="template">An <see cref="T:Microsoft.SharePoint.SPListTemplate" /> object that represents the list definition or list template.</param>
	public virtual Guid Add(string title, string description, SPListTemplate template)
	{
		if (template == null)
		{
			throw new ArgumentNullException(SPResource.GetString("ListsAddArgumentNullException", "template"));
		}
		if (template.IsCustomTemplate)
		{
			string text = null;
			if (string.IsNullOrEmpty(title))
			{
				throw new ArgumentException();
			}
			text = m_web.Request.CreateCustomList(m_web.Url, title, description, template.InternalName);
			SetListsStateAsDirty();
			return new Guid(text);
		}
		string featureId = template.FeatureId.ToString();
		return Add(title, description, null, featureId, (int)template.Type, null, SPListTemplate.QuickLaunchOptions.Off);
	}

	/// <summary>Creates a document library with the specified title, description, list template object, and document template object. </summary>
	/// <returns>A GUID that identifies the new list.</returns>
	/// <param name="title"></param>
	/// <param name="description"></param>
	/// <param name="template">An <see cref="T:Microsoft.SharePoint.SPListTemplate" /> object that represents the list definition or list template.</param>
	/// <param name="documentTemplate">An <see cref="T:Microsoft.SharePoint.SPDocTemplate" /> object that represents the document template.</param>
	public virtual Guid Add(string title, string description, SPListTemplate template, SPDocTemplate documentTemplate)
	{
		if (template == null)
		{
			throw new ArgumentNullException(SPResource.GetString("ListsAddArgumentNullException", "template"));
		}
		if (documentTemplate == null)
		{
			throw new ArgumentNullException(SPResource.GetString("ListsAddArgumentNullException", "documentTemplate"));
		}
		string strFeatureId = template.FeatureId.ToString();
		return CreateList(title, description, null, strFeatureId, (int)template.Type, Convert.ToString(documentTemplate.Type), null, null, null, SPListTemplate.QuickLaunchOptions.Off, CreateFlags.None);
	}

	public virtual Guid Add(string title, string description, string url, SPListDataSource dataSource)
	{
		SPListTemplate.QuickLaunchOptions qlopts = SPListTemplate.QuickLaunchOptions.Off;
		string srurlDefaultView;
		return SPExternalList.CreateExternalDataList(m_web, title, description, url, dataSource, null, qlopts, out srurlDefaultView);
	}

	internal virtual Guid Add(string strTitle, string strDescription, string strUrl, SPListDataSource datasrc, string sxmlCustomSchema, SPListTemplate.QuickLaunchOptions qlopts, out string srurlDefaultView)
	{
		return SPExternalList.CreateExternalDataList(m_web, strTitle, strDescription, strUrl, datasrc, sxmlCustomSchema, qlopts, out srurlDefaultView);
	}

	internal virtual Guid Add(string strTitle, string strDescription, string strUrl, SPListTemplateElement ltelem)
	{
		string strFeatureId = ltelem.FeatureDefinition.Id.ToString();
		return CreateList(strTitle, strDescription, strUrl, strFeatureId, Convert.ToInt32(ltelem.Type, CultureInfo.InvariantCulture), null, null, null, null, SPListTemplate.QuickLaunchOptions.Off, CreateFlags.None);
	}

	[ClientCallableMethod(Name = "EnsureSitePagesLibrary", ReturnObjectIdentity = true)]
	public SPList EnsureSitePagesLibrary()
	{
		SPList sitePagesLibrary = m_web.SitePagesLibrary;
		bool flag = m_web.Site.CompatibilityLevel >= 15;
		if (sitePagesLibrary != null)
		{
			return sitePagesLibrary;
		}
		Guid uniqueID = CreateList("$Resources:core,WikiLibDefaultTitle;", flag ? null : "$Resources:core,WikiLibDefaultDesc;", "SitePages", "00BFEA71-C796-4402-9F2F-0EB9A6E71B18", 119, "100", null, null, null, (!flag) ? SPListTemplate.QuickLaunchOptions.On : SPListTemplate.QuickLaunchOptions.Off, CreateFlags.None);
		sitePagesLibrary = GetListById(uniqueID, bThrowException: true);
		if (flag)
		{
			EnsureSitePagesWebPartContentType(Web, sitePagesLibrary);
		}
		return sitePagesLibrary;
	}

	internal void EnsureSitePagesWebPartContentType(SPWeb web, SPList sitePagesLibrary)
	{
		try
		{
			string contentTypeId = "0x01010901";
			SPContentType byId = web.AvailableContentTypes.GetById(contentTypeId);
			if (byId != null && !sitePagesLibrary.ContentTypes.ContainsDescendantOf(byId.Id))
			{
				sitePagesLibrary.ContentTypesEnabled = true;
				sitePagesLibrary.ContentTypes.Add(byId);
				sitePagesLibrary.Update();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2889699u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "EnsureSitePagesWebPartContentType: Exception adding WebPartPage ContentType to SitePagesLibrary at '{0}' : {1}", sitePagesLibrary.ParentWebUrl, ex);
		}
	}

	[ClientCallableMethod(Name = "EnsureSiteAssetsLibrary", ReturnObjectIdentity = true)]
	public SPList EnsureSiteAssetsLibrary()
	{
		SPList siteAssetsLibrary = m_web.SiteAssetsLibrary;
		if (siteAssetsLibrary != null)
		{
			return siteAssetsLibrary;
		}
		Guid uniqueID = CreateList("$Resources:core,webpageassetList;", "$Resources:core,WikiAssetLibDefaultDesc;", "SiteAssets", "00bfea71-e717-4e80-aa17-d0c71b360101", 101, "101", null, null, null, SPListTemplate.QuickLaunchOptions.Off, CreateFlags.None);
		siteAssetsLibrary = GetListById(uniqueID, bThrowException: true);
		siteAssetsLibrary.IsSiteAssetsLibrary = true;
		siteAssetsLibrary.IsApplicationList = true;
		siteAssetsLibrary.Update();
		return siteAssetsLibrary;
	}

	internal Guid CreateList(string strTitle, string strDescription, string strListUrl, string strFeatureId, int templateID, string strDocTemplateType, string strDataSource, string customSchemaXml, SPFeatureDefinition listInstanceFeatureDefintion, SPListTemplate.QuickLaunchOptions qlOpt, CreateFlags flags)
	{
		using (new SPMonitoredScope("List Creation: " + strListUrl, 3000u, new SPSqlQueryCounter(), new SPRequestUsageCounter(2)))
		{
			string text = null;
			if (string.IsNullOrEmpty(strTitle))
			{
				throw new ArgumentException("Passing in an empty or null value of parameter 'strTitle'");
			}
			if (Web.Site.WebApplication.Prefixes.Contains(strListUrl) || Web.Site.WebApplication.WebService.HostHeaderPrefixes.Contains(strListUrl))
			{
				throw new SPException(SPResource.GetString("ContainsReservedName", strListUrl));
			}
			if (string.IsNullOrEmpty(strDataSource))
			{
				if (string.IsNullOrEmpty(customSchemaXml))
				{
					if (SPUtility.TryParseGuid(strFeatureId, out var guid) && guid == SPExternalList.TemplateFeatureId && templateID == 600)
					{
						throw new SPException(SPResource.GetString("ListDoesNotExist", strTitle, strListUrl));
					}
				}
				else
				{
					using (new StringReader(customSchemaXml))
					{
						SPListCreationInformation sPListCreationInformation = new SPListCreationInformation();
						sPListCreationInformation.Title = strTitle;
						sPListCreationInformation.Description = strDescription;
						sPListCreationInformation.Url = strListUrl;
						if (!string.IsNullOrEmpty(strFeatureId))
						{
							try
							{
								sPListCreationInformation.TemplateFeatureId = new Guid(strFeatureId);
							}
							catch
							{
								sPListCreationInformation.TemplateFeatureId = Guid.Empty;
							}
						}
						sPListCreationInformation.TemplateType = templateID;
						sPListCreationInformation.DocumentTemplateType = Convert.ToInt32(strDocTemplateType, CultureInfo.InvariantCulture);
						sPListCreationInformation.CustomSchemaXml = customSchemaXml;
						sPListCreationInformation.QuickLaunchOption = qlOpt;
					}
				}
				ISPEnableModuleCallback iSPEnableModuleCallback = null;
				string bstrListInstanceFeaturePath = string.Empty;
				string text2 = null;
				string text3 = null;
				ISPEnableModuleCallback iSPEnableModuleCallback2 = null;
				string bstrListTemplateSolutionInfo = null;
				if (listInstanceFeatureDefintion != null)
				{
					iSPEnableModuleCallback = listInstanceFeatureDefintion.SPFeatureDefinitionContext.GetEnableModuleCallback(listInstanceFeatureDefintion);
					if (iSPEnableModuleCallback != null)
					{
						bstrListInstanceFeaturePath = iSPEnableModuleCallback.GetTemplateRelativePathForFeature();
						text2 = listInstanceFeatureDefintion.SPFeatureDefinitionContext.SolutionSignature;
					}
					else
					{
						bstrListInstanceFeaturePath = listInstanceFeatureDefintion.SPFeatureDefinitionContext.GetRootDirectoryFullPath(listInstanceFeatureDefintion);
					}
					text3 = listInstanceFeatureDefintion.FeatureId.ToString();
				}
				SPFeatureDefinition sPFeatureDefinition = null;
				if (strFeatureId != null && text3 != null && strFeatureId.Equals(text3, StringComparison.OrdinalIgnoreCase))
				{
					sPFeatureDefinition = listInstanceFeatureDefintion;
					bstrListTemplateSolutionInfo = text2;
					iSPEnableModuleCallback2 = iSPEnableModuleCallback;
				}
				else
				{
					int compatibilityLevel = 15;
					if (Web != null && Web.Site != null)
					{
						compatibilityLevel = Web.Site.CompatibilityLevel;
					}
					if (Guid.TryParse(strFeatureId, out var result))
					{
						sPFeatureDefinition = SPFeatureDefinition.GetDefinition(result, Web.Site, Web, compatibilityLevel);
						if (sPFeatureDefinition != null)
						{
							iSPEnableModuleCallback2 = sPFeatureDefinition.SPFeatureDefinitionContext.GetEnableModuleCallback(sPFeatureDefinition);
							if (iSPEnableModuleCallback2 != null)
							{
								bstrListTemplateSolutionInfo = sPFeatureDefinition.SPFeatureDefinitionContext.SolutionSignature;
							}
						}
					}
				}
				text = m_web.Request.CreateList(m_web.Url, strTitle, strDescription, strListUrl, strFeatureId, templateID, strDocTemplateType, (ListQuickLaunchOptions)qlOpt, bProvisionViewsAndForms: true, iSPEnableModuleCallback, text2, bstrListInstanceFeaturePath, text3, customSchemaXml, iSPEnableModuleCallback2, bstrListTemplateSolutionInfo);
				try
				{
					if (109 == templateID)
					{
						SQM.DpIncrementOne(SQMDP.DATAID_LISTCREATEDPICLIB);
					}
				}
				catch
				{
				}
				Guid guid2 = new Guid(text);
				SetListsStateAsDirty();
				FixFieldsForNewList(guid2, (flags & CreateFlags.FromSTP) != 0);
				FixEventReceivers(guid2);
				return guid2;
			}
			SPListDataSource sPListDataSource = new SPListDataSource();
			sPListDataSource.FromXml(strDataSource);
			string srurlDefaultView;
			return Add(strTitle, strDescription, strListUrl, sPListDataSource, customSchemaXml, qlOpt, out srurlDefaultView);
		}
	}

	internal virtual void Delete(string strInternalListName)
	{
		m_web.Request.DeleteList(m_web.Url, strInternalListName, 3u, out var _);
		SetListsStateAsDirty();
	}

	/// <summary>Deletes the list with the specified GUID from the collection. </summary>
	/// <param name="uniqueID">A GUID that specifies the list to delete.</param>
	public virtual void Delete(Guid uniqueID)
	{
		Delete(uniqueID.ToString("B").ToUpper(CultureInfo.InvariantCulture));
	}

	/// <summary>Creates a list from a name value collection that represents the arguments of a form submission.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the new list.</returns>
	/// <param name="queryString">A string that contains a System.Collections.Specialized.NameValueCollection object that represents the arguments from a form submission.</param>
	/// <param name="nextUrl">A string that contains the next URL to display after processing of the request has completed.</param>
	public SPList CreateListFromRpc(NameValueCollection queryString, out Uri nextUrl)
	{
		if (queryString == null)
		{
			throw new ArgumentNullException("queryString");
		}
		SPReliabilityMonitorBase.WriteUsageTag(8693640u, "New list created");
		string text = queryString["ListTemplate"];
		string text2 = queryString["FeatureId"];
		Guid guid = Guid.Empty;
		if (!string.IsNullOrEmpty(text2))
		{
			guid = new Guid(text2);
		}
		int num = 600;
		Guid guid2;
		string pbstrNextUrl;
		if (text == "ExternalList" || (text == num.ToString(CultureInfo.InvariantCulture) && guid == SPExternalList.TemplateFeatureId))
		{
			string text3 = queryString["Title"];
			string strDescription = queryString["Description"];
			string strUrl = "Lists/" + text3;
			SPListDataSource sPListDataSource = new SPListDataSource();
			foreach (string key in SPListDataSource.PropertyWhiteList.Keys)
			{
				string[] values = queryString.GetValues(key);
				if (values == null || values.Length == 0)
				{
					ULS.SendTraceTag(875591793u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "VL Provisioning: Failed to determine the '{0}' value from the query string.", key);
				}
				else
				{
					string value = values[0];
					sPListDataSource.SetProperty(key, value);
				}
			}
			SPListTemplate.QuickLaunchOptions qlopts = SPListTemplate.QuickLaunchOptions.Off;
			if (SPUtility.IsCompatibilityLevel15Up)
			{
				qlopts = SPListTemplate.QuickLaunchOptions.On;
			}
			else
			{
				string value2 = queryString["displayOnLeft"];
				if (!string.IsNullOrEmpty(value2) && bool.Parse(value2))
				{
					qlopts = SPListTemplate.QuickLaunchOptions.On;
				}
			}
			guid2 = Add(text3, strDescription, strUrl, sPListDataSource, null, qlopts, out var srurlDefaultView);
			pbstrNextUrl = srurlDefaultView;
		}
		else
		{
			foreach (string item in queryString)
			{
				string[] values2 = queryString.GetValues(item);
				foreach (string bstrValue in values2)
				{
					Web.Request.SetVar(Web.Url, item, bstrValue);
				}
			}
			string text5 = queryString["Title"];
			if (Web.Site.WebApplication.Prefixes.Contains(text5) || Web.Site.WebApplication.WebService.HostHeaderPrefixes.Contains(text5))
			{
				throw new SPException(SPResource.GetString("ContainsReservedName", text5));
			}
			Web.Request.CreateListFromFormPost(Web.Url, out var pbstrGuid, out pbstrNextUrl);
			guid2 = new Guid(pbstrGuid);
			SetListsStateAsDirty();
			try
			{
				if (text != null && 109 == Convert.ToInt32(text, CultureInfo.InvariantCulture))
				{
					SQM.DpIncrementOne(SQMDP.DATAID_LISTCREATEDPICLIB);
				}
			}
			catch
			{
			}
			bool bCreateFromSTP = !string.IsNullOrEmpty(queryString["CustomTemplate"]) && !SPFarm.CheckFlag(ServerDebugFlags.DisableOfficeMain2304714CreateFromStpFix);
			FixFieldsForNewList(guid2, bCreateFromSTP);
			FixEventReceivers(guid2);
		}
		if (pbstrNextUrl[0] == '/')
		{
			string uriString = Web.Site.MakeFullUrl(pbstrNextUrl);
			nextUrl = new Uri(uriString);
		}
		else
		{
			nextUrl = new Uri(pbstrNextUrl);
		}
		return this[guid2];
	}

	internal void OnNewList(Guid lid)
	{
		FixFieldsForNewList(lid, bCreateFromSTP: false);
		FixEventReceivers(lid);
	}

	private void FixFieldsForNewList(Guid lid, bool bCreateFromSTP)
	{
		SPList sPList = this[lid];
		if (!bCreateFromSTP)
		{
			sPList.FixFieldsFromColumnTemplate();
		}
		SPContentType.SyncNewList(sPList, bCreateFromSTP);
	}

	internal void FixEventReceivers(Guid lid)
	{
		SPList sPList = this[lid];
		SPElementProvider availableProvider = SPElementProvider.GetAvailableProvider();
		List<SPEventElement> list = availableProvider.QueryForEventReceivers(Web, sPList.BaseTemplate, querySiteFeatures: true);
		foreach (SPEventElement item in list)
		{
			item.AddEventReceiversForOneList(Web, sPList);
		}
		string text = "";
		SPContentTypeCollection contentTypes = sPList.ContentTypes;
		foreach (SPContentType item2 in contentTypes)
		{
			SPEventReceiverDefinitionCollection eventReceivers = item2.GetEventReceivers();
			if (0 < eventReceivers.Count)
			{
				text += eventReceivers.GetSqlToAddEventReceiversToList(sPList, item2.Id.ToByteArray(), Guid.Empty, SPEventReceiverSource.ContentType);
			}
		}
		if (!string.IsNullOrEmpty(text))
		{
			SqlSession sqlSession = Web.Site.SqlSession;
			using SPSqlCommand sPSqlCommand = new SPSqlCommand();
			sPSqlCommand.SetQuery(text);
			sqlSession.ExecuteNonQuery(sPSqlCommand);
		}
	}
}
