using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Provides access to the property metadata management system for Enterprise Search.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Schema
{
	public const int MaxManagedPropertiesPerSchema = 1000;

	public const int MaxCrawledPropertiesPerManagedProperty = 100;

	public const int MaxManagedPropertiesPerCrawledProperty = 10;

	private IInternalSearchServiceApplication searchApplication;

	private Func<Microsoft.Office.Server.Search.Administration.ISchemaDatabase> createDatabase;

	private Microsoft.Office.Server.Search.Administration.ISchemaDatabase database;

	private ManagedPropertyCollection managedProperties;

	private CategoryCollection categories;

	private bool includeHiddenProperties;

	private bool schemaSpecificManagedPropertiesOnly;

	private readonly bool skipPropertyAccessControl;

	private Guid tenantId = Guid.Empty;

	private Guid siteCollectionId = Guid.Empty;

	private int ownerSchemaId = -1;

	private int schemaId = -1;

	private readonly SearchObjectOwner owner;

	private int managedPropertiesFirstLevelCount = 1;

	internal static int MaxCharactersInCrawledPropName = 440;

	internal static int MaxCharactersInName = 64;

	internal static int MaxCharactersInSplitString = 63;

	internal static int MaxCharactersInDescription = 2048;

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object representing the search service for the Shared Service Provider.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object.</returns>
	public IInternalSearchServiceApplication SearchApplication => searchApplication;

	public Guid TenantId => tenantId;

	public Guid SiteCollectionId => siteCollectionId;

	/// <summary>Gets the collection of <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> objects representing managed properties in the search schema for the Shared Service Provider.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedPropertyCollection" /> object that represents the managed properties in the search schema.</returns>
	public ManagedPropertyCollection AllManagedProperties
	{
		get
		{
			EnsureManagedPropertiesIsInitialized();
			return managedProperties;
		}
	}

	public int ManagedPropertiesFirstLevelCount
	{
		get
		{
			return managedPropertiesFirstLevelCount;
		}
		set
		{
			managedPropertiesFirstLevelCount = Math.Max(1, value);
		}
	}

	public DateTime LastChangeTime
	{
		get
		{
			SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
			EnsureDatabaseIsInitialized();
			Microsoft.Office.Server.Search.Administration.SchemaDatabase.SchemaHighLevelInfo schemaHighLevelInfo = database.GetSchemaHighLevelInfo();
			return new DateTime[7] { schemaHighLevelInfo.lastCatChange, schemaHighLevelInfo.lastCPAddsBenignModified, schemaHighLevelInfo.lastCPDelete, schemaHighLevelInfo.lastForceIndexConfigUpdate, schemaHighLevelInfo.lastGlobalProps, schemaHighLevelInfo.lastManagedProp, schemaHighLevelInfo.lastManagedPropDeleted }.Max();
		}
	}

	public DateTime LastForceIndexConfigUpdateTime
	{
		get
		{
			SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
			EnsureDatabaseIsInitialized();
			return database.GetSchemaHighLevelInfo().lastForceIndexConfigUpdate;
		}
	}

	/// <summary>Gets the collection of <see cref="T:Microsoft.Office.Server.Search.Administration.Category" /> objects representing the crawled property categories in the search schema for the Shared Service Provider.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CategoryCollection" /> object that represents the crawled property categories in the search schema.</returns>
	public CategoryCollection AllCategories
	{
		get
		{
			SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
			EnsureCategoriesIsInitialized();
			return categories;
		}
	}

	internal bool AreManagedPropertiesInitialized => null != managedProperties;

	internal Microsoft.Office.Server.Search.Administration.ISchemaDatabase Database
	{
		get
		{
			EnsureDatabaseIsInitialized();
			return database;
		}
	}

	internal bool IncludeHiddenProperties => includeHiddenProperties;

	internal bool SchemaSpecificManagedPropertiesOnly => schemaSpecificManagedPropertiesOnly;

	internal bool IsCentralAdmin => schemaId == 0;

	internal bool IsTenant => tenantId != Guid.Empty;

	internal bool IsSiteCollection => siteCollectionId != Guid.Empty;

	internal bool IsSchemaWithoutModifications => schemaId < 0;

	internal bool IsTenantWithoutModifications
	{
		get
		{
			if (IsTenant)
			{
				if (IsSiteCollection)
				{
					return ownerSchemaId < 0;
				}
				return schemaId < 0;
			}
			return false;
		}
	}

	internal SearchObjectOwner Owner => owner;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Schema" /> class.</summary>
	/// <param name="searchContext"></param>
	[Obsolete("This constructor is deprecated now.")]
	public Schema(SearchContext searchContext)
	{
		if (searchContext == null)
		{
			throw new ArgumentNullException("searchContext");
		}
		Initialize(searchContext.SearchApplication.CreateSchemaDatabase, searchContext.SearchApplication, includeHiddenProperties: false, schemaSpecificManagedPropertiesOnly: false, Guid.Empty, Guid.Empty);
	}

	public Schema(SearchServiceApplication searchApplication)
		: this(searchApplication, includeHiddenProperties: false)
	{
	}

	public Schema(SearchServiceApplication searchApplication, Guid tenantId, Guid siteCollectionId)
		: this(searchApplication, includeHiddenProperties: false, tenantId, siteCollectionId)
	{
	}

	internal Schema(SearchServiceApplication searchApplication, bool includeHiddenProperties)
		: this(searchApplication, includeHiddenProperties, Guid.Empty, Guid.Empty)
	{
	}

	internal Schema(SearchServiceApplication searchApplication, bool includeHiddenProperties, Guid tenantId, Guid siteCollectionId)
	{
		if (searchApplication == null)
		{
			throw new ArgumentNullException("searchApplication");
		}
		Initialize(searchApplication.CreateSchemaDatabase, searchApplication, includeHiddenProperties, schemaSpecificManagedPropertiesOnly: false, tenantId, siteCollectionId);
	}

	internal Schema(SearchServiceApplication searchApplication, bool includeHiddenProperties, bool schemaSpecificManagedPropertiesOnly, Guid tenantId, Guid siteCollectionId)
	{
		if (searchApplication == null)
		{
			throw new ArgumentNullException("searchApplication");
		}
		Initialize(searchApplication.CreateSchemaDatabase, searchApplication, includeHiddenProperties, schemaSpecificManagedPropertiesOnly, tenantId, siteCollectionId);
	}

	internal Schema(Func<Microsoft.Office.Server.Search.Administration.ISchemaDatabase> createDatabase, IInternalSearchServiceApplication searchApplication)
		: this(createDatabase, searchApplication, includeHiddenProperties: false)
	{
	}

	internal Schema(Func<Microsoft.Office.Server.Search.Administration.ISchemaDatabase> createDatabase, IInternalSearchServiceApplication searchApplication, SearchObjectOwner owner, bool skipPropertyAccessControl)
		: this(createDatabase, searchApplication, includeHiddenproperties: false, owner, skipPropertyAccessControl)
	{
	}

	internal Schema(Func<Microsoft.Office.Server.Search.Administration.ISchemaDatabase> createDatabase, IInternalSearchServiceApplication searchApplication, bool includeHiddenproperties, SearchObjectOwner owner, bool skipPropertyAccessControl)
	{
		if (createDatabase == null)
		{
			throw new ArgumentNullException("createDatabase");
		}
		if (searchApplication == null)
		{
			throw new ArgumentNullException("searchApplication");
		}
		if (owner == null)
		{
			throw new ArgumentNullException("owner");
		}
		this.owner = owner;
		this.skipPropertyAccessControl = skipPropertyAccessControl;
		Initialize(createDatabase, searchApplication, includeHiddenproperties, schemaSpecificManagedPropertiesOnly: false, owner.SPSiteSubscriptionId, owner.SPSiteId);
	}

	internal Schema(Func<Microsoft.Office.Server.Search.Administration.ISchemaDatabase> createDatabase, IInternalSearchServiceApplication searchApplication, bool includeHiddenProperties, Guid tenantId, Guid siteCollectionId)
	{
		if (createDatabase == null)
		{
			throw new ArgumentNullException("createDatabase");
		}
		if (searchApplication == null)
		{
			throw new ArgumentNullException("searchApplication");
		}
		Initialize(createDatabase, searchApplication, includeHiddenProperties, schemaSpecificManagedPropertiesOnly: false, tenantId, siteCollectionId);
	}

	internal Schema(Func<Microsoft.Office.Server.Search.Administration.ISchemaDatabase> createDatabase, IInternalSearchServiceApplication searchApplication, bool includeHiddenProperties)
		: this(createDatabase, searchApplication, includeHiddenProperties, Guid.Empty, Guid.Empty)
	{
	}

	internal void ResetManagedProperties()
	{
		managedProperties = null;
	}

	public void ForceIndexConfigUpdate()
	{
		SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage);
		ForceIndexConfigUpdateInternal();
	}

	internal void ForceIndexConfigUpdateInternal()
	{
		EnsureDatabaseIsInitialized();
		database.ForceIndexConfigUpdate();
	}

	public void Activate()
	{
		SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage);
		searchApplication.ActiveTopology.Synchronize();
	}

	/// <param name="filter">A string that represents</param>
	/// <param name="cMaxProps">An integer that represents</param>
	/// <param name="lastPropset">A GUID that represents</param>
	/// <param name="lastPropertyName">A string that represents</param>
	/// <param name="forwardDirection">A Boolean value that represents</param>
	public IEnumerable QueryCrawledProperties(string filter, int cMaxProps, Guid lastPropset, string lastPropertyName, bool forwardDirection)
	{
		SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		EnsureDatabaseIsInitialized();
		return Database.QueryCrawledProperties(this, "%%", filter, cMaxProps, lastPropset, lastPropertyName, forwardDirection);
	}

	/// <summary>Returns a <see cref="T:Microsoft.Office.Server.Search.Administration.CrawledProperty" /> object representing a crawled property from the search service's schema.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CrawledProperty" /> object representing the crawled property that matches the property set, name, and data type values specified in the parameters. </returns>
	/// <param name="propset">A GUID that specifies the property set of the crawled property to retrieve.</param>
	/// <param name="name">A string that specifies the name of the crawled property to retrieve.</param>
	/// <param name="variantType">An integer that specifies the variant data type of the crawled property to retrieve.</param>
	[Obsolete("VariantType is no longer supported. Use GetCrawledProperty(Guid, string) instead.")]
	public CrawledProperty GetCrawledProperty(Guid propset, string name, int variantType)
	{
		return GetCrawledProperty(propset, name);
	}

	public CrawledProperty GetCrawledProperty(Guid propset, string name)
	{
		SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		EnsureDatabaseIsInitialized();
		return Database.GetCrawledProperty(this, propset, name);
	}

	public void DeleteSchema()
	{
		SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage);
		EnsureDatabaseIsInitialized();
		Database.DeleteSchema(this);
	}

	internal bool IsSchema(int schemaId)
	{
		return schemaId == this.schemaId;
	}

	internal void SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight right)
	{
		if (owner == null)
		{
			if (right == Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage)
			{
				Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdmin(searchApplication);
			}
		}
		else
		{
			Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(searchApplication, owner.Level, right, throwException: true);
		}
	}

	internal int GetSchemaIdForRead()
	{
		if (schemaId < 0)
		{
			if (ownerSchemaId < 0)
			{
				return 0;
			}
			return ownerSchemaId;
		}
		return schemaId;
	}

	internal int GetSchemaIdForWrite()
	{
		if (schemaId < 0)
		{
			CreateSchemaIdInDataBase();
		}
		return schemaId;
	}

	internal Dictionary<Guid, Category> GetPropSets()
	{
		EnsureDatabaseIsInitialized();
		return database.GetPropsets(this);
	}

	internal List<Mapping> GetPropertyMappings()
	{
		EnsureDatabaseIsInitialized();
		return Database.GetMappings(schemaId);
	}

	internal List<Microsoft.Office.Server.Search.Administration.ManagedPropertyOverride> GetOverrides()
	{
		SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		EnsureDatabaseIsInitialized();
		return Database.GetOverrides();
	}

	internal List<Microsoft.Office.Server.Search.Administration.ManagedPropertyAlias> GetAllAliases()
	{
		SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		EnsureDatabaseIsInitialized();
		return Database.GetAllAliases(schemaId);
	}

	private static Guid NormalizeDefaultTenantId(Guid tenantId)
	{
		if (tenantId == SearchObjectOwner.DefaultTenantId)
		{
			return Guid.Empty;
		}
		return tenantId;
	}

	private void Initialize(Func<Microsoft.Office.Server.Search.Administration.ISchemaDatabase> createDatabase, IInternalSearchServiceApplication searchApplication, bool includeHiddenProperties, bool schemaSpecificManagedPropertiesOnly, Guid tenantId, Guid siteCollectionId)
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ThrowIfConnectorSearchApplication(searchApplication);
		this.searchApplication = searchApplication;
		this.createDatabase = createDatabase;
		this.includeHiddenProperties = includeHiddenProperties;
		this.schemaSpecificManagedPropertiesOnly = schemaSpecificManagedPropertiesOnly;
		this.tenantId = NormalizeDefaultTenantId(tenantId);
		this.siteCollectionId = siteCollectionId;
		EnsureSchemaIdIsLoaded();
	}

	private void EnsureDatabaseIsInitialized()
	{
		if (database == null)
		{
			database = createDatabase();
			if (owner != null && !skipPropertyAccessControl)
			{
				database.EnablePropertyAccessControl();
			}
		}
	}

	private void EnsureCategoriesIsInitialized()
	{
		EnsureDatabaseIsInitialized();
		if (categories == null)
		{
			categories = new CategoryCollection(this);
		}
	}

	private void EnsureManagedPropertiesIsInitialized()
	{
		EnsureDatabaseIsInitialized();
		if (managedProperties == null)
		{
			managedProperties = new ManagedPropertyCollection(this);
		}
	}

	private void EnsureSchemaIdIsLoaded()
	{
		if (schemaId >= 0)
		{
			return;
		}
		if (tenantId == Guid.Empty && siteCollectionId == Guid.Empty)
		{
			schemaId = 0;
			return;
		}
		EnsureDatabaseIsInitialized();
		if (siteCollectionId != Guid.Empty)
		{
			schemaId = database.GetSchemaIdBySiteCollectionId(siteCollectionId, out var tenantSchemaId, out var guid);
			if (tenantId != Guid.Empty)
			{
				ownerSchemaId = database.GetSchemaIdByTenantId(tenantId);
				if (guid != Guid.Empty && tenantId != guid)
				{
					string text = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TenantForSiteCollectionMismatch_FormatMessage), tenantId, siteCollectionId, guid);
					ULS.SendTraceTag(1049479u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
					throw new TenantSiteCollectionMismatchException(text);
				}
			}
			else
			{
				ownerSchemaId = tenantSchemaId;
				tenantId = guid;
			}
		}
		else
		{
			schemaId = database.GetSchemaIdByTenantId(tenantId);
		}
	}

	internal void CreateSchemaIdInDataBase()
	{
		if (schemaId >= 0)
		{
			return;
		}
		if (siteCollectionId != Guid.Empty)
		{
			if (tenantId != Guid.Empty && ownerSchemaId < 0)
			{
				ownerSchemaId = database.AddTenant(tenantId);
			}
			schemaId = database.AddSiteCollection(siteCollectionId, tenantId);
		}
		else
		{
			if (!(tenantId != Guid.Empty))
			{
				throw new CouldNotModifySchemaException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotCreateMasterSchema_Exception));
			}
			schemaId = database.AddTenant(tenantId);
		}
	}

	/// <summary>Gets a Boolean value indicating whether crawled properties with the specified data type can be mapped to managed properties with the specified managed data type.</summary>
	/// <returns>true if crawled properties with the specified data type can be mapped to managed properties with the specified managed type; otherwise, false.</returns>
	/// <param name="managedDataType">A <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedDataType" /> object that represents a managed property data type.</param>
	/// <param name="varType">An integer value that represents a crawled property data type.</param>
	[Obsolete("VariantType is no longer supported. Use IsMappable(ManagedDataType) instead.")]
	public static bool IsMappable(ManagedDataType managedDataType, int varType)
	{
		return true;
	}
}
