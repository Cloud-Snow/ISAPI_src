using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Ceres.Flighting;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Portability;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class SchemaOperations : ISchemaOperations
{
	private sealed class ImportSchemaFilter
	{
		public Predicate<ManagedPropertyInfo> Predicate { get; set; }

		public string Message { get; set; }
	}

	private sealed class SchemaOperationsFeatureConfiguration : Microsoft.Office.Server.Search.Administration.ISchemaFeatureConfiguration
	{
		public bool QueryIndexForImplicitProperties(SearchObjectOwner owner)
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				return VariantConfigurationCache.IsFeatureEnabled(ExpFeatureId.SchemaRedesignQueryIndexForImplicitProperties, (owner?.SPSiteSubscriptionId ?? Guid.Empty).ToString());
			}
			return true;
		}

		public bool IsSPO()
		{
			return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo();
		}
	}

	private static readonly HashSet<string> ExcludedFullTextIndexes = new HashSet<string> { "SpTermsIdx" };

	private readonly Func<Microsoft.Office.Server.Search.Administration.ISchemaDatabase> createSchemaDatabase;

	private readonly IInternalSearchServiceApplication ssa;

	private readonly Microsoft.Office.Server.Search.Administration.IIndexedSchema indexedSchema;

	internal Microsoft.Office.Server.Search.Administration.ISchemaFeatureConfiguration FeatureConfiguration;

	internal SchemaOperations(Func<Microsoft.Office.Server.Search.Administration.ISchemaDatabase> createSchemaDatabase, IInternalSearchServiceApplication ssa)
	{
		this.createSchemaDatabase = createSchemaDatabase;
		this.ssa = ssa;
		indexedSchema = new Microsoft.Office.Server.Search.Administration.IndexedSchema(ssa);
		FeatureConfiguration = new SchemaOperationsFeatureConfiguration();
	}

	internal SchemaOperations(Func<Microsoft.Office.Server.Search.Administration.ISchemaDatabase> createSchemaDatabase, IInternalSearchServiceApplication ssa, Microsoft.Office.Server.Search.Administration.IIndexedSchema indexedSchema)
		: this(createSchemaDatabase, ssa)
	{
		this.indexedSchema = indexedSchema;
	}

	public List<ManagedPropertyInfo> GetManagedProperties()
	{
		return new List<ManagedPropertyInfo>(GetManagedProperties(null, 0, null));
	}

	private static ManagedPropertyInfo RetrievePropertyWithMappings(ManagedProperty managedProperty, int includeMappedCrawledPropertiesNum)
	{
		ManagedPropertyInfo managedPropertyInfo = new ManagedPropertyInfo(managedProperty);
		if (includeMappedCrawledPropertiesNum > 0)
		{
			managedPropertyInfo.MappedCrawledProperties = (from crawledProperty in managedProperty.GetMappedCrawledProperties(includeMappedCrawledPropertiesNum)
				select new CrawledPropertyInfo(crawledProperty)).ToList();
		}
		return managedPropertyInfo;
	}

	public ManagedPropertyInfoCollection GetManagedProperties(string filterString, int includeMappedCrawledPropertiesNum, SearchObjectOwner owner)
	{
		return GetManagedProperties(filterString, includeMappedCrawledPropertiesNum, owner, useFilterOnAliases: false);
	}

	public ManagedPropertyInfoCollection GetManagedProperties(string filterString, int includeMappedCrawledPropertiesNum, SearchObjectOwner owner, bool useFilterOnAliases)
	{
		Schema schema = ((owner != null) ? GetSchema(owner) : GetSchema(includeHiddenProperties: false));
		ManagedPropertyInfoCollection managedPropertyInfoCollection = new ManagedPropertyInfoCollection();
		foreach (ManagedProperty allManagedProperty in schema.AllManagedProperties)
		{
			string[] aliases = allManagedProperty.GetAliases();
			if (filterString != null && allManagedProperty.Name.IndexOf(filterString, StringComparison.OrdinalIgnoreCase) < 0)
			{
				bool flag = false;
				if (useFilterOnAliases)
				{
					string[] array = aliases;
					foreach (string text in array)
					{
						if (text.IndexOf(filterString, StringComparison.OrdinalIgnoreCase) >= 0)
						{
							flag = true;
							break;
						}
					}
				}
				if (!flag)
				{
					continue;
				}
			}
			ManagedPropertyInfo managedPropertyInfo = RetrievePropertyWithMappings(allManagedProperty, includeMappedCrawledPropertiesNum);
			managedPropertyInfo.Aliases = aliases.ToList();
			managedPropertyInfoCollection.Add(managedPropertyInfo);
		}
		managedPropertyInfoCollection.TotalCount = managedPropertyInfoCollection.Count();
		return managedPropertyInfoCollection;
	}

	private static int ForwardCompare(ManagedPropertyInfo lhs, ManagedPropertyInfo rhs)
	{
		return string.Compare(lhs.Name, rhs.Name, StringComparison.OrdinalIgnoreCase);
	}

	private static int BackwardCompare(ManagedPropertyInfo lhs, ManagedPropertyInfo rhs)
	{
		return -ForwardCompare(lhs, rhs);
	}

	public ManagedPropertyInfoCollection QueryManagedProperties(string filterString, int count, string lastPropertyName, bool forward, int includeMappedCrawledPropertiesNum, bool useFilterOnAliases, SearchObjectOwner owner)
	{
		Schema schema = ((owner != null) ? GetSchema(owner, includeHiddenProperties: true) : GetSchema(includeHiddenProperties: true));
		Microsoft.Office.Server.Search.Administration.SchemaWrapper schemaWrapper = GetSchemaWrapper(schema);
		int totalCount;
		ManagedPropertyInfoCollection managedPropertyInfoCollection = new ManagedPropertyInfoCollection(schemaWrapper.QueryManagedProperties(filterString, count, lastPropertyName, forward, includeMappedCrawledPropertiesNum, useFilterOnAliases, out totalCount));
		managedPropertyInfoCollection.TotalCount = totalCount;
		return managedPropertyInfoCollection;
	}

	public ManagedPropertyInfo CreateManagedProperty(string managedPropertyName, ManagedDataType type, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		ManagedProperty managedProperty = schema.AllManagedProperties.Create(managedPropertyName, type);
		return new ManagedPropertyInfo(managedProperty);
	}

	public ManagedPropertyInfo SetManagedPropertyMappings(ManagedPropertyInfo managedProperty, IEnumerable<MappingInfo> mappingCollection, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		ManagedProperty managedProperty2 = GetManagedProperty(managedProperty.Pid, schema);
		MappingCollection mappingCollection2 = new MappingCollection();
		foreach (Mapping item in mappingCollection.Select((MappingInfo mappingInfo) => mappingInfo.GetBackendMapping()))
		{
			mappingCollection2.Add(item);
		}
		MappingCollection mappings = managedProperty2.GetMappings();
		if (mappings.Count == mappingCollection2.Count)
		{
			bool flag = true;
			int num = 0;
			while (flag && num < mappings.Count)
			{
				Mapping mapping = mappings[num];
				Mapping mapping2 = mappingCollection2[num];
				flag &= mapping.CrawledPropset == mapping2.CrawledPropset && mapping.CrawledPropertyName == mapping2.CrawledPropertyName;
				num++;
			}
			if (flag)
			{
				return new ManagedPropertyInfo(managedProperty2);
			}
		}
		Microsoft.Office.Server.Search.Administration.SchemaWrapper wrapper = GetSchemaWrapper(schema);
		foreach (CrawledPropertyInfo item2 in from mapping3 in mappingCollection2
			select wrapper.GetCrawledProperty(mapping3.CrawledPropset, mapping3.CrawledPropertyName, 0, includeManagedMappedProperties: false) into crawledProperty
			where crawledProperty.IsImplicit
			select crawledProperty)
		{
			PromoteImplicitCrawledProperty(item2, schema);
		}
		return new ManagedPropertyInfo(SetManagedPropertyMappings(schema, managedProperty2, mappingCollection2));
	}

	public List<MappingInfo> GetManagedPropertyMappings(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		ManagedProperty managedProperty2 = GetManagedProperty(managedProperty.Name, schema);
		MappingCollection mappings = managedProperty2.GetMappings();
		List<MappingInfo> list = new List<MappingInfo>();
		if (mappings != null)
		{
			foreach (Mapping item in mappings)
			{
				Mapping mapping = item;
				if (mapping != null)
				{
					list.Add(new MappingInfo(mapping));
				}
			}
		}
		return list;
	}

	public void SetManagedPropertyAliases(ManagedPropertyInfo managedProperty, string[] aliases, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		ManagedProperty managedProperty2 = GetManagedProperty(managedProperty.Pid, schema);
		string[] aliases2 = managedProperty2.GetAliases();
		bool flag = false;
		string[] array = aliases2;
		foreach (string text in array)
		{
			if (Array.IndexOf(aliases, text) == -1)
			{
				managedProperty2.DeleteAlias(text);
				flag = true;
			}
		}
		foreach (string text2 in aliases)
		{
			if (Array.IndexOf(aliases2, text2) == -1)
			{
				managedProperty2.AddAlias(text2);
				flag = true;
			}
		}
		if (flag && !schema.IsSchema(managedProperty2.schemaId))
		{
			managedProperty2.AliasesOverridden = true;
			managedProperty2.Update();
		}
	}

	public string[] GetManagedPropertyAliases(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		return GetManagedPropertyInfo(managedProperty.Name, includeAliases: true, includeMappedCrawledProperties: false, schema).Aliases.ToArray();
	}

	public ManagedPropertyInfo GetManagedProperty(string managedPropertyName, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		return GetManagedPropertyInfo(managedPropertyName, includeAliases: true, includeMappedCrawledProperties: true, schema);
	}

	public void DeleteManagedProperty(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		ManagedProperty managedProperty2;
		try
		{
			managedProperty2 = schema.AllManagedProperties[managedProperty.Pid];
		}
		catch (KeyNotFoundException)
		{
			ULS.SendTraceTag(2115802u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SchemaOperations::DeleteManagedProperty--Property with pid:name {0}:{1} could not be found! Ignoring!", managedProperty.Pid, managedProperty.Name);
			return;
		}
		string[] aliases = managedProperty2.GetAliases();
		foreach (string aliasName in aliases)
		{
			managedProperty2.DeleteAlias(aliasName);
		}
		managedProperty2.DeleteAllMappings();
		managedProperty2.Delete();
	}

	public ManagedPropertyInfo UpdateManagedProperty(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		ManagedProperty property = GetManagedProperty(managedProperty.Pid, schema);
		if (schema.IsSchema(property.schemaId))
		{
			if (managedProperty.HasChangedOwned(property))
			{
				managedProperty.FillBackendManagedProperty(ref property);
				property.Update();
			}
		}
		else if (managedProperty.HasChangedOverridden(property))
		{
			managedProperty.FillOverriddenBackendManagedProperty(ref property);
			property.Update();
		}
		return new ManagedPropertyInfo(property);
	}

	public CategoryInfoCollection GetAllCategories(SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		return new CategoryInfoCollection(from Category category in schema.AllCategories
			select new CategoryInfo(category));
	}

	public List<CrawledPropertyInfo> QueryCrawledProperties(CategoryInfo category, string findString, int count, Guid lastPropset, string lastPropertyName, bool forward, bool includeManagedMappedProperties, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		Category category2 = null;
		if (category != null && !string.IsNullOrWhiteSpace(category.Name))
		{
			category2 = GetCategory(schema, category.Name);
			if (category2 == null)
			{
				return new List<CrawledPropertyInfo>();
			}
		}
		Microsoft.Office.Server.Search.Administration.SchemaWrapper schemaWrapper = GetSchemaWrapper(schema);
		return new List<CrawledPropertyInfo>(schemaWrapper.QueryCrawledProperties(category2, findString, count, lastPropset, lastPropertyName, forward, includeManagedMappedProperties));
	}

	public List<CrawledPropertyInfo> GetAllCrawledProperties(string filterString, string categoryName, int numManagedPropertyMapping, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		IEnumerable enumerable = null;
		enumerable = (string.IsNullOrWhiteSpace(categoryName) ? schema.QueryCrawledProperties(filterString, 0, default(Guid), null, forwardDirection: true) : ((!string.IsNullOrWhiteSpace(filterString)) ? schema.Database.QueryCrawledProperties(schema, categoryName, filterString, 0, default(Guid), null, forward: true) : schema.Database.GetAllCrawledProperties(schema, categoryName)));
		if (numManagedPropertyMapping > -1)
		{
			List<CrawledPropertyInfo> list = new List<CrawledPropertyInfo>();
			{
				foreach (CrawledProperty item in enumerable)
				{
					CrawledPropertyInfo crawledPropertyInfo = new CrawledPropertyInfo(item);
					List<ManagedProperty> mappingsForCrawledProperty = schema.Database.GetMappingsForCrawledProperty(schema, item);
					int num = 0;
					foreach (ManagedProperty item2 in mappingsForCrawledProperty)
					{
						crawledPropertyInfo.MappedManagedProperties.Add(new ManagedPropertyInfo(item2));
						num++;
						if (numManagedPropertyMapping == 0)
						{
						}
					}
					list.Add(crawledPropertyInfo);
				}
				return list;
			}
		}
		return (from cProp in enumerable.OfType<CrawledProperty>()
			select new CrawledPropertyInfo(cProp)).ToList();
	}

	public CrawledPropertyInfo GetCrawledProperty(Guid propertySet, string name, int includeNumSamples, bool includeManagedMappedProperties, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		Microsoft.Office.Server.Search.Administration.SchemaWrapper schemaWrapper = GetSchemaWrapper(schema);
		return schemaWrapper.GetCrawledProperty(propertySet, name, includeNumSamples, includeManagedMappedProperties);
	}

	public CrawledPropertyInfo PromoteImplicitCrawledProperty(CrawledPropertyInfo implicitCp, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		CrawledProperty explicitCp;
		try
		{
			explicitCp = GetCrawledProperty(implicitCp.Propset, schema, implicitCp.Name);
		}
		catch (ObjectNotFoundException)
		{
			explicitCp = PromoteImplicitCrawledProperty(implicitCp, schema);
		}
		foreach (ManagedPropertyInfo mappedManagedProperty in implicitCp.MappedManagedProperties)
		{
			ManagedProperty property;
			if (schema.AllManagedProperties.Contains(mappedManagedProperty.Name))
			{
				property = GetManagedProperty(mappedManagedProperty.Name, schema);
			}
			else
			{
				property = schema.AllManagedProperties.Create(mappedManagedProperty.Name, mappedManagedProperty.ManagedType);
				mappedManagedProperty.FillBackendManagedProperty(ref property);
				ApplyWorkaroundsFromPropertyReporter(property);
				property.Update();
			}
			MappingCollection mappings = property.GetMappings();
			if (!mappings.Any((Mapping mapping) => mapping.CrawledPropset == explicitCp.Propset && mapping.CrawledPropertyName == explicitCp.Name))
			{
				mappings.Add(new Mapping
				{
					CrawledPropertyName = explicitCp.Name,
					CrawledPropset = explicitCp.Propset,
					ManagedPid = property.PID
				});
				SetManagedPropertyMappings(schema, property, mappings);
			}
		}
		return GetCrawledProperty(explicitCp.Propset, explicitCp.Name, 0, includeManagedMappedProperties: true, owner);
	}

	private static CrawledProperty PromoteImplicitCrawledProperty(CrawledPropertyInfo implicitCp, Schema schema)
	{
		Category category = GetCategory(schema, implicitCp.Propset);
		CrawledProperty crawledProperty = category.CreateCrawledProperty(implicitCp.Name, implicitCp.IsNameEnum, implicitCp.Propset);
		crawledProperty.IsMappedToContents = implicitCp.IsMappedToContents;
		crawledProperty.Update();
		ULS.SendTraceTag(6563541u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SchemaOperations--Promoted implicit crawled property {0}:{1}.", crawledProperty.Propset, crawledProperty.Name);
		return crawledProperty;
	}

	private static void ApplyWorkaroundsFromPropertyReporter(ManagedProperty property)
	{
		string name = property.Name;
		if (name.EndsWith("OWSHTML", StringComparison.OrdinalIgnoreCase) || name.EndsWith("OWSMTXT", StringComparison.OrdinalIgnoreCase))
		{
			property.MaxCharactersInPropertyStoreForRetrieval = 2097152;
		}
		if (name.EndsWith("OWSUSER", StringComparison.OrdinalIgnoreCase))
		{
			property.HasMultipleValues = true;
		}
		if (!name.EndsWith("OWSUSER", StringComparison.OrdinalIgnoreCase))
		{
			property.SafeForAnonymous = true;
		}
	}

	public CrawledPropertyInfo UpdateCrawledProperty(CrawledPropertyInfo crawledProperty, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		CrawledProperty cProp = GetCrawledProperty(crawledProperty.Propset, schema, crawledProperty.Name);
		if (crawledProperty.HasChanged(cProp))
		{
			crawledProperty.FillBackendCrawledProperty(ref cProp);
			cProp.Update();
		}
		return new CrawledPropertyInfo(cProp);
	}

	public void DeleteCategory(CategoryInfo category, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		Category category2 = GetCategory(schema, category.Name);
		category2.Delete();
	}

	public CategoryInfo UpdateCategory(string categoryName, CategoryInfo category, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		Category cat = GetCategory(schema, categoryName);
		category.FillBackendCategory(ref cat);
		cat.Update();
		return new CategoryInfo(cat);
	}

	public void DeleteUnmappedProperties(CategoryInfo category, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		Category category2 = GetCategory(schema, category.Name);
		category2.DeleteUnmappedProperties();
	}

	public List<CrawledPropertyInfo> GetMappedCrawledProperties(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		ManagedProperty managedProperty2 = GetManagedProperty(managedProperty.Pid, schema);
		List<CrawledProperty> mappedCrawledProperties = managedProperty2.GetMappedCrawledProperties(0);
		return new List<CrawledPropertyInfo>(mappedCrawledProperties.Select((CrawledProperty crawledProperty) => new CrawledPropertyInfo(crawledProperty)));
	}

	public ManagedPropertyInfoCollection GetMappedManagedProperties(CrawledPropertyInfo crawledProperty, SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		CrawledProperty crawledProperty2 = schema.GetCrawledProperty(crawledProperty.Propset, crawledProperty.Name);
		IEnumerable mappedManagedProperties = crawledProperty2.GetMappedManagedProperties();
		return new ManagedPropertyInfoCollection(from prop in mappedManagedProperties.OfType<ManagedProperty>()
			select new ManagedPropertyInfo(prop));
	}

	public SearchSchemaConfigurationSettings ExportSchema(SearchObjectOwner owner)
	{
		try
		{
			Schema schema = GetSchema(owner, includeHiddenProperties: true);
			SearchSchemaConfigurationSettings searchSchemaConfigurationSettings = new SearchSchemaConfigurationSettings();
			searchSchemaConfigurationSettings.ManagedProperties = new ManagedPropertyInfoCollection();
			searchSchemaConfigurationSettings.CategoriesAndCrawledProperties = new Dictionary<Guid, CrawledPropertyInfoCollection>();
			searchSchemaConfigurationSettings.Mappings = new MappingInfoCollection();
			searchSchemaConfigurationSettings.Overrides = new OverrideInfoCollection();
			searchSchemaConfigurationSettings.Aliases = new AliasInfoCollection();
			SearchSchemaConfigurationSettings searchSchemaConfigurationSettings2 = searchSchemaConfigurationSettings;
			if (schema.IsSchemaWithoutModifications)
			{
				return searchSchemaConfigurationSettings2;
			}
			int schemaId = schema.GetSchemaIdForRead();
			searchSchemaConfigurationSettings2.ManagedProperties.AddRange(from x in schema.AllManagedProperties
				where x.schemaId == schemaId && !x.SystemDefined
				select new ManagedPropertyInfo(x));
			ExportOverrides(searchSchemaConfigurationSettings2, schema, schemaId);
			CategoryCollection allCategories = schema.AllCategories;
			foreach (Category item in allCategories)
			{
				foreach (CrawledProperty item2 in from x in item.GetAllCrawledProperties()
					where x.schemaId == schemaId
					select x)
				{
					if (!searchSchemaConfigurationSettings2.CategoriesAndCrawledProperties.TryGetValue(item2.propset, out var value))
					{
						value = new CrawledPropertyInfoCollection();
						searchSchemaConfigurationSettings2.CategoriesAndCrawledProperties[item2.propset] = value;
					}
					value.Add(new CrawledPropertyInfo(item2));
				}
			}
			searchSchemaConfigurationSettings2.Mappings.AddRange(from x in schema.GetPropertyMappings()
				where x.SchemaId == schemaId
				select new MappingInfo(x));
			MappingInfoCollection mappingInfoCollection = new MappingInfoCollection();
			foreach (MappingInfo mapping in searchSchemaConfigurationSettings2.Mappings)
			{
				Guid crawledPropset = mapping.CrawledPropset;
				string name = mapping.CrawledPropertyName;
				try
				{
					if (!searchSchemaConfigurationSettings2.CategoriesAndCrawledProperties.TryGetValue(crawledPropset, out var value2))
					{
						CrawledPropertyInfoCollection crawledPropertyInfoCollection = new CrawledPropertyInfoCollection();
						crawledPropertyInfoCollection.Add(new CrawledPropertyInfo(schema.GetCrawledProperty(crawledPropset, name)));
						value2 = crawledPropertyInfoCollection;
						searchSchemaConfigurationSettings2.CategoriesAndCrawledProperties[crawledPropset] = value2;
					}
					else if (!value2.Any((CrawledPropertyInfo x) => x.Name == name))
					{
						value2.Add(new CrawledPropertyInfo(schema.GetCrawledProperty(crawledPropset, name)));
					}
					mappingInfoCollection.Add(mapping);
				}
				catch (ObjectNotFoundException ex)
				{
					ULS.SendTraceTag(8209349u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "SchemaOperations::Export--Exception: {0}", ex.ToString());
				}
			}
			searchSchemaConfigurationSettings2.Mappings = mappingInfoCollection;
			searchSchemaConfigurationSettings2.Aliases.AddRange(from x in schema.GetAllAliases()
				where x.SchemaId == schemaId
				select new AliasInfo(x));
			return searchSchemaConfigurationSettings2;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2115803u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SchemaOperations::Export--Exception: {0}", ex2.ToString());
			if (ex2.GetType() == typeof(SchemaExportException))
			{
				throw;
			}
			throw new SchemaExportException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Export_UnknownError), ex2);
		}
	}

	public IEnumerable<string> ImportSchema(SearchObjectOwner owner, SearchSchemaConfigurationSettings importSchema)
	{
		List<string> warnings = new List<string>();
		List<string> errors = new List<string>();
		try
		{
			Schema schema = GetSchema(owner, includeHiddenProperties: true);
			if (schema.IsCentralAdmin)
			{
				errors.Add(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_CannotImportCentralAdminSchema));
				throw new SchemaImportException(errors);
			}
			Dictionary<int, int> newPids = new Dictionary<int, int>();
			if (importSchema.ManagedProperties != null)
			{
				foreach (ManagedPropertyInfo managedProperty in importSchema.ManagedProperties)
				{
					List<string> errors2 = errors;
					Action action = delegate
					{
						ImportManagedProperty(schema, managedProperty, newPids, warnings, errors);
					};
					WrapImportException(errors2, action);
				}
			}
			if (importSchema.Overrides != null)
			{
				foreach (OverrideInfo schemaOverride in importSchema.Overrides)
				{
					List<string> errors3 = errors;
					Action action2 = delegate
					{
						ImportOverride(schema, schemaOverride, newPids, errors);
					};
					WrapImportException(errors3, action2);
				}
			}
			if (importSchema.CategoriesAndCrawledProperties != null)
			{
				foreach (KeyValuePair<Guid, CrawledPropertyInfoCollection> categoriesAndCrawledProperty in importSchema.CategoriesAndCrawledProperties)
				{
					foreach (CrawledPropertyInfo crawledProperty in categoriesAndCrawledProperty.Value)
					{
						List<string> errors4 = errors;
						Action action3 = delegate
						{
							ImportCrawledProperty(schema, crawledProperty, warnings);
						};
						WrapImportException(errors4, action3);
					}
				}
			}
			if (importSchema.CrawledProperties != null)
			{
				foreach (CrawledPropertyInfo crawledProperty2 in importSchema.CrawledProperties)
				{
					List<string> errors5 = errors;
					Action action4 = delegate
					{
						ImportCrawledProperty(schema, crawledProperty2, warnings);
					};
					WrapImportException(errors5, action4);
				}
			}
			if (importSchema.Mappings != null)
			{
				foreach (MappingInfo schemaMapping in importSchema.Mappings)
				{
					List<string> errors6 = errors;
					Action action5 = delegate
					{
						ImportMapping(schema, schemaMapping, newPids, warnings, errors);
					};
					WrapImportException(errors6, action5);
				}
			}
			if (importSchema.Aliases != null)
			{
				foreach (AliasInfo schemaAlias in importSchema.Aliases)
				{
					List<string> errors7 = errors;
					Action action6 = delegate
					{
						ImportAlias(schema, schemaAlias, newPids, warnings, errors);
					};
					WrapImportException(errors7, action6);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2115804u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SchemaOperations::Import--Exception: {0}", ex.ToString());
			if (ex.GetType() == typeof(SchemaImportException))
			{
				throw;
			}
			errors.Add(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_UnknownError));
			throw new SchemaImportException(errors, ex);
		}
		if (errors.Count != 0)
		{
			Exception ex2 = new SchemaImportException(errors);
			ULS.SendTraceTag(2115805u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SchemaOperations::Import--Exception: {0}", ex2.ToString());
			throw ex2;
		}
		return warnings;
	}

	public IEnumerable<string> ImportSchemaWithRestrictions(SearchObjectOwner owner, SearchSchemaConfigurationSettings importSchema)
	{
		List<string> list = new List<string>();
		List<ImportSchemaFilter> list2 = new List<ImportSchemaFilter>();
		list2.Add(new ImportSchemaFilter
		{
			Predicate = (ManagedPropertyInfo property) => property.ManagedType != ManagedDataType.YesNo && property.ManagedType != ManagedDataType.Text,
			Message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_InvalidManagedPropertyType)
		});
		list2.Add(new ImportSchemaFilter
		{
			Predicate = (ManagedPropertyInfo property) => property.Refinable || property.Sortable,
			Message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_SortableOrRefinableManagedProperty)
		});
		List<ImportSchemaFilter> filters = list2;
		SearchSchemaConfigurationSettings importSchema2 = FilterSchemaSettings(filters, importSchema, list);
		list.AddRange(ImportSchema(owner, importSchema2));
		return list;
	}

	public AliasInfoCollection GetAllAliases(SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		IEnumerable<AliasInfo> enumerable = from alias in schema.GetAllAliases()
			select new AliasInfo(alias);
		return new AliasInfoCollection(enumerable);
	}

	public IEnumerable<string> GetAllFullTextIndexes(SearchObjectOwner owner)
	{
		Schema schema = GetSchema(owner);
		HashSet<string> hashSet = new HashSet<string>();
		foreach (ManagedProperty allManagedProperty in schema.AllManagedProperties)
		{
			if (allManagedProperty.Searchable)
			{
				string fullTextIndex = allManagedProperty.FullTextIndex;
				if (!string.IsNullOrWhiteSpace(fullTextIndex) && !ExcludedFullTextIndexes.Contains(fullTextIndex))
				{
					hashSet.Add(fullTextIndex);
				}
			}
		}
		return hashSet;
	}

	private void ExportOverrides(SearchSchemaConfigurationSettings exportSchema, Schema schema, int schemaId)
	{
		IEnumerable<Microsoft.Office.Server.Search.Administration.ManagedPropertyOverride> enumerable = from x in schema.GetOverrides()
			where x.SchemaId == schemaId
			select x;
		List<Microsoft.Office.Server.Search.Administration.ManagedPropertyAlias> list = null;
		List<Mapping> list2 = null;
		foreach (Microsoft.Office.Server.Search.Administration.ManagedPropertyOverride propertyOverride in enumerable)
		{
			if (ManagedProperty.IsSystemPid(propertyOverride.ManagedPropertyPid))
			{
				exportSchema.Overrides.Add(new OverrideInfo(propertyOverride));
				continue;
			}
			ManagedPropertyInfo managedPropertyInfo = new ManagedPropertyInfo(schema.AllManagedProperties[propertyOverride.ManagedPropertyPid]);
			managedPropertyInfo.TokenNormalization = propertyOverride.TokenNormalization;
			ManagedPropertyInfo item = managedPropertyInfo;
			exportSchema.ManagedProperties.Add(item);
			if (!propertyOverride.AliasesOverridden)
			{
				if (list == null)
				{
					list = schema.GetAllAliases();
				}
				exportSchema.Aliases.AddRange(from x in list
					where x.ManagedPropertyPID == propertyOverride.ManagedPropertyPid && x.SchemaId != schemaId
					select new AliasInfo(x));
			}
			if (!propertyOverride.MappingsOverridden)
			{
				if (list2 == null)
				{
					list2 = schema.GetPropertyMappings();
				}
				exportSchema.Mappings.AddRange(from x in list2
					where x.ManagedPid == propertyOverride.ManagedPropertyPid && x.SchemaId != schemaId
					select new MappingInfo(x));
			}
		}
	}

	private static void WrapImportException(IList<string> errors, Action action)
	{
		Exception ex = null;
		try
		{
			action();
		}
		catch (SchemaException ex2)
		{
			ex = ex2;
		}
		catch (UnauthorizedAccessException ex3)
		{
			ex = ex3;
		}
		catch (DatabaseException ex4)
		{
			ex = ex4;
		}
		if (ex != null)
		{
			ULS.SendTraceTag(2115806u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SchemaOperations::Import--Error: {0}", ex.ToString());
			errors.Add(ex.ToString());
		}
	}

	private static SearchSchemaConfigurationSettings FilterSchemaSettings(List<ImportSchemaFilter> filters, SearchSchemaConfigurationSettings importSchema, List<string> warnings)
	{
		SearchSchemaConfigurationSettings searchSchemaConfigurationSettings = new SearchSchemaConfigurationSettings();
		List<string> collection = new List<string>();
		List<int> list = new List<int>();
		if (importSchema.ManagedProperties != null)
		{
			searchSchemaConfigurationSettings.ManagedProperties = new ManagedPropertyInfoCollection();
			foreach (ManagedPropertyInfo managedProperty in importSchema.ManagedProperties)
			{
				string text = null;
				foreach (ImportSchemaFilter filter in filters)
				{
					if (filter.Predicate(managedProperty))
					{
						text = filter.Message;
						break;
					}
				}
				if (!string.IsNullOrEmpty(text))
				{
					list.Add(managedProperty.Pid);
					string text2 = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_InvalidManagedProperty), managedProperty.Name, text);
					warnings.Add(text2);
					ULS.SendTraceTag(6412383u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SchemaOperations::Import--Warning: " + text2);
				}
				else
				{
					searchSchemaConfigurationSettings.ManagedProperties.Add(managedProperty);
				}
			}
		}
		if (list.Count == 0)
		{
			return importSchema;
		}
		if (importSchema.Mappings != null)
		{
			searchSchemaConfigurationSettings.Mappings = new MappingInfoCollection();
			foreach (MappingInfo mapping in importSchema.Mappings)
			{
				if (!list.Contains(mapping.ManagedPid))
				{
					searchSchemaConfigurationSettings.Mappings.Add(mapping);
				}
			}
		}
		if (importSchema.Aliases != null)
		{
			searchSchemaConfigurationSettings.Aliases = new AliasInfoCollection();
			foreach (AliasInfo alias in importSchema.Aliases)
			{
				if (!list.Contains(alias.ManagedPid))
				{
					searchSchemaConfigurationSettings.Aliases.Add(alias);
				}
			}
		}
		if (importSchema.Overrides != null)
		{
			searchSchemaConfigurationSettings.Overrides = new OverrideInfoCollection();
			foreach (OverrideInfo @override in importSchema.Overrides)
			{
				if (!list.Contains(@override.ManagedPid))
				{
					searchSchemaConfigurationSettings.Overrides.Add(@override);
				}
			}
		}
		searchSchemaConfigurationSettings.CategoriesAndCrawledProperties = importSchema.CategoriesAndCrawledProperties;
		searchSchemaConfigurationSettings.CrawledProperties = importSchema.CrawledProperties;
		warnings.AddRange(collection);
		return searchSchemaConfigurationSettings;
	}

	private static void ImportManagedProperty(Schema schema, ManagedPropertyInfo property, IDictionary<int, int> newPids, IList<string> warnings, ICollection<string> errors)
	{
		if (schema.AllManagedProperties.Contains(property.Name))
		{
			ManagedPropertyInfo managedPropertyInfo = new ManagedPropertyInfo(schema.AllManagedProperties[property.Name]);
			int pid = managedPropertyInfo.Pid;
			managedPropertyInfo.Pid = property.Pid;
			if (managedPropertyInfo.Equals(property))
			{
				string text = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_ManagedPropertyExists), property.Name);
				ULS.SendTraceTag(2115807u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SchemaOperations::Import--Warning: {0}", text);
				warnings.Add(text);
				newPids.Add(property.Pid, pid);
			}
			else
			{
				string text2 = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_CannotCreateManagedProperty), property.Name);
				ULS.SendTraceTag(2115808u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SchemaOperations::Import--Error: {0}", text2);
				errors.Add(text2);
			}
		}
		else
		{
			ManagedProperty property2 = schema.AllManagedProperties.Create(property.Name, property.ManagedType);
			property.FillBackendManagedProperty(ref property2);
			property2.Update();
			newPids.Add(property.Pid, property2.PID);
		}
	}

	private static void ImportCrawledProperty(Schema schema, CrawledPropertyInfo property, IList<string> warnings)
	{
		Guid propset = property.Propset;
		CategoryCollection allCategories = schema.AllCategories;
		if (!allCategories.Contains(propset))
		{
			string text = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_CannotCreateCategory), propset);
			ULS.SendTraceTag(2115809u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SchemaOperations::Import--Warning: {0}", text);
			warnings.Add(text);
			return;
		}
		Category category = allCategories[propset];
		try
		{
			category.GetCrawledProperty(propset, property.Name);
			string text2 = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_CrawledPropertyExists), property.Name, propset);
			ULS.SendTraceTag(2115810u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SchemaOperations::Import--Warning: {0}", text2);
			warnings.Add(text2);
			return;
		}
		catch (ObjectNotFoundException)
		{
		}
		CrawledProperty cProp = category.CreateCrawledProperty(property.Name, property.IsNameEnum, propset);
		property.FillBackendCrawledProperty(ref cProp);
		cProp.Update();
	}

	private static void ImportMapping(Schema schema, MappingInfo mapping, Dictionary<int, int> newPids, IList<string> warnings, ICollection<string> errors)
	{
		int newPid;
		if (ManagedProperty.IsSystemPid(mapping.ManagedPid))
		{
			newPid = mapping.ManagedPid;
		}
		else if (!newPids.TryGetValue(mapping.ManagedPid, out newPid))
		{
			string text = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_CannotCreateMapping), mapping.ManagedPid);
			ULS.SendTraceTag(2115811u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SchemaOperations::Import--Error: {0}", text);
			errors.Add(text);
			return;
		}
		ManagedProperty managedProperty = schema.AllManagedProperties[newPid];
		MappingCollection mappings = managedProperty.GetMappings();
		if (mappings.Any((Mapping x) => x.CrawledPropset == mapping.CrawledPropset && x.CrawledPropertyName.Equals(mapping.CrawledPropertyName, StringComparison.OrdinalIgnoreCase) && x.ManagedPid == newPid))
		{
			string text2 = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_MappingExists), mapping.CrawledPropertyName, mapping.CrawledPropset, newPid);
			ULS.SendTraceTag(2117632u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SchemaOperations::Import--Warning: {0}", text2);
			warnings.Add(text2);
			return;
		}
		try
		{
			if (!schema.IsSchema(managedProperty.schemaId) && !managedProperty.MappingsOverridden)
			{
				managedProperty.MappingsOverridden = true;
				managedProperty.Update();
			}
			mappings.Add(new Mapping
			{
				CrawledPropset = mapping.CrawledPropset,
				CrawledPropertyName = mapping.CrawledPropertyName,
				ManagedPid = newPid,
				MappingOrder = mapping.MappingOrder
			});
			managedProperty.SetMappings(mappings);
		}
		catch (PropertyCannotHaveMappingsException)
		{
			string text3 = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_CannotCreateMapping), managedProperty.Name);
			ULS.SendTraceTag(2478292u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SchemaOperations::Import--Warning: {0}", text3);
			warnings.Add(text3);
		}
	}

	private static void ImportOverride(Schema schema, OverrideInfo @override, IDictionary<int, int> newPids, IList<string> errors)
	{
		int value;
		if (ManagedProperty.IsSystemPid(@override.ManagedPid))
		{
			value = @override.ManagedPid;
		}
		else if (!newPids.TryGetValue(@override.ManagedPid, out value))
		{
			string text = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_CannotCreateOverride), @override.ManagedPid);
			ULS.SendTraceTag(2117633u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SchemaOperations::Import--Error: {0}", text);
			errors.Add(text);
			return;
		}
		ManagedProperty managedProperty = schema.AllManagedProperties[value];
		managedProperty.MappingsOverridden = @override.MappingsOverridden;
		managedProperty.AliasesOverridden = @override.AliasesOverridden;
		managedProperty.TokenNormalization = @override.TokenNormalization;
		if (managedProperty.ExtraProperties != null)
		{
			managedProperty.ExtraProperties = @override.ExtraProperties;
		}
		managedProperty.Update();
	}

	private static void ImportAlias(Schema schema, AliasInfo alias, IDictionary<int, int> newPids, IList<string> warnings, IList<string> errors)
	{
		int value;
		if (ManagedProperty.IsSystemPid(alias.ManagedPid))
		{
			value = alias.ManagedPid;
		}
		else if (!newPids.TryGetValue(alias.ManagedPid, out value))
		{
			string text = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_CannotCreateAlias), alias.ManagedPid);
			ULS.SendTraceTag(2117634u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SchemaOperations::Import--Error: {0}", text);
			errors.Add(text);
			return;
		}
		ManagedProperty managedProperty = schema.AllManagedProperties[value];
		if (managedProperty.ContainsAlias(alias.Name))
		{
			string text2 = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Import_AliasExists), alias.Name, value);
			ULS.SendTraceTag(2117635u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SchemaOperations::Import--Warning: {0}", text2);
			warnings.Add(text2);
		}
		else
		{
			managedProperty.AddAlias(alias.Name);
		}
	}

	private ManagedProperty SetManagedPropertyMappings(Schema schema, ManagedProperty property, MappingCollection mappings)
	{
		if (!schema.IsSchema(property.schemaId))
		{
			if (schema.IsSiteCollection)
			{
				schema.GetSchemaIdForWrite();
				schema = GetSchema(schema.Owner);
				property = GetManagedProperty(property.PID, schema);
			}
			property.MappingsOverridden = true;
		}
		property.SetMappings(mappings);
		property.Update();
		return property;
	}

	private static Category GetCategory(Schema schema, string name)
	{
		if (!schema.AllCategories.Contains(name))
		{
			ULS.SendTraceTag(2117636u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SchemaOperations::GetCategory--Category with name {0} could not be found!", name);
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Category_Name),
				name
			});
			throw new ObjectNotFoundException(message);
		}
		return schema.AllCategories[name];
	}

	private static Category GetCategory(Schema schema, Guid propset)
	{
		if (!schema.AllCategories.Contains(propset))
		{
			ULS.SendTraceTag(6113089u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SchemaOperations::GetCategory--Category with propset {0} could not be found!", propset);
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Category_Name),
				propset
			});
			throw new ObjectNotFoundException(message);
		}
		return schema.AllCategories[propset];
	}

	private static CrawledProperty GetCrawledProperty(Guid propertySet, Schema schema, string name)
	{
		return schema.GetCrawledProperty(propertySet, name);
	}

	private static ManagedProperty GetManagedProperty(string managedPropertyName, Schema schema)
	{
		try
		{
			return schema.AllManagedProperties[managedPropertyName];
		}
		catch (KeyNotFoundException)
		{
			ULS.SendTraceTag(2117637u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SchemaOperations::GetManagedProperty--Managed Property with name {0} could not be found!", managedPropertyName);
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_Name),
				managedPropertyName
			});
			throw new ObjectNotFoundException(message);
		}
	}

	private static ManagedProperty GetManagedProperty(int pid, Schema schema)
	{
		try
		{
			return schema.AllManagedProperties[pid];
		}
		catch (KeyNotFoundException)
		{
			ULS.SendTraceTag(2117638u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SchemaOperations::GetManagedProperty--Managed Property with Pid {0} could not be found!", pid);
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_Name),
				pid
			});
			throw new ObjectNotFoundException(message);
		}
	}

	private ManagedPropertyInfo GetManagedPropertyInfo(string managedPropertyName, bool includeAliases, bool includeMappedCrawledProperties, Schema schema)
	{
		Microsoft.Office.Server.Search.Administration.SchemaWrapper schemaWrapper = GetSchemaWrapper(schema);
		try
		{
			return schemaWrapper.GetManagedProperty(managedPropertyName, includeAliases, includeMappedCrawledProperties);
		}
		catch (ObjectNotFoundException)
		{
			ULS.SendTraceTag(6563542u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SchemaOperations::GetManagedPropertyInfo--Managed Property with name {0} could not be found!", managedPropertyName);
			throw;
		}
	}

	private Schema GetSchema(bool includeHiddenProperties)
	{
		return new Schema(createSchemaDatabase, ssa, includeHiddenProperties);
	}

	private Schema GetSchema(SearchObjectOwner owner, bool includeHiddenProperties = false)
	{
		return new Schema(createSchemaDatabase, ssa, includeHiddenProperties, owner, !FeatureConfiguration.IsSPO());
	}

	private Microsoft.Office.Server.Search.Administration.SchemaWrapper GetSchemaWrapper(Schema schema)
	{
		if (!FeatureConfiguration.QueryIndexForImplicitProperties(schema.Owner))
		{
			return new Microsoft.Office.Server.Search.Administration.SchemaWrapper(schema);
		}
		return new Microsoft.Office.Server.Search.Administration.SchemaWrapper(schema, indexedSchema);
	}
}
