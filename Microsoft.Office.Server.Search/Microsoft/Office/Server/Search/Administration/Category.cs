using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a category in the Enterprise Search metadata property schema.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Category
{
	internal string name;

	internal string newName;

	private int crawledPropertyCount = -1;

	internal bool discoverNewProperties;

	internal bool mapToContents;

	internal bool fullTextQueriable;

	internal bool retrievable;

	internal bool queryable;

	internal bool multipleValues;

	internal bool scoped;

	internal bool matchExistingManagedProperty;

	internal int maxIndexedStringLength;

	internal int maxNonIndexedStringLength;

	internal string matchIgnorePrefix;

	internal string matchIgnoreSuffix;

	internal List<Guid> propsets;

	private Schema schema;

	private bool isPopulated;

	private bool isChanged;

	private bool isBacked;

	/// <summary>Gets or sets the name of a category.</summary>
	/// <returns>A string specifying the name for the category.</returns>
	public string Name
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return newName;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (!Microsoft.Office.Server.Search.DataVerification.IsValidString(value, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, Schema.MaxCharactersInName, out var message))
			{
				message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectInvalidName_FormatMessage), new object[3]
				{
					Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Category_Name),
					value,
					message
				});
				ULS.SendTraceTag(2115798u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}", message);
				throw new InvalidNameException(message);
			}
			if (value != newName)
			{
				isChanged = true;
				newName = value;
			}
		}
	}

	/// <summary>Gets the number of crawled properties for a category.</summary>
	/// <returns>A 32-bit integer that represents the number of crawled properties for the category.</returns>
	public int CrawledPropertyCount => 0;

	private int CrawledPropertyCountInternal
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (crawledPropertyCount < 0)
			{
				crawledPropertyCount = Database.GetCrawledPropertyCount(propsets, schema);
			}
			return crawledPropertyCount;
		}
	}

	public bool Queryable
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return queryable;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != queryable)
			{
				isChanged = true;
				queryable = value;
			}
		}
	}

	public bool Scoped
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return scoped;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != scoped)
			{
				isChanged = true;
				scoped = value;
			}
		}
	}

	public bool MatchExistingManagedProperty
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return matchExistingManagedProperty;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != matchExistingManagedProperty)
			{
				isChanged = true;
				matchExistingManagedProperty = value;
			}
		}
	}

	public string MatchIgnorePrefix
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return matchIgnorePrefix;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != matchIgnorePrefix)
			{
				isChanged = true;
				matchIgnorePrefix = value;
			}
		}
	}

	public string MatchIgnoreSuffix
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return matchIgnoreSuffix;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != matchIgnoreSuffix)
			{
				isChanged = true;
				matchIgnoreSuffix = value;
			}
		}
	}

	public int MaxIndexedStringLength
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return maxIndexedStringLength;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != maxIndexedStringLength)
			{
				isChanged = true;
				maxIndexedStringLength = value;
			}
		}
	}

	public int MaxNonIndexedStringLength
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return maxNonIndexedStringLength;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != maxNonIndexedStringLength)
			{
				isChanged = true;
				maxNonIndexedStringLength = value;
			}
		}
	}

	public bool MultipleValues
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return multipleValues;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != multipleValues)
			{
				isChanged = true;
				multipleValues = value;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value indicating whether new managed properties should be automatically created for the crawled properties in a category.</summary>
	/// <returns>true if managed properties should be automatically created; otherwise, false.</returns>
	public bool AutoCreateNewManagedProperties
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (!fullTextQueriable && !retrievable)
			{
				return queryable;
			}
			return true;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != fullTextQueriable || value != retrievable || value != queryable)
			{
				isChanged = true;
				fullTextQueriable = value;
				retrievable = value;
				queryable = value;
				if (retrievable && maxIndexedStringLength == 0 && maxNonIndexedStringLength == 0)
				{
					maxNonIndexedStringLength = 4000;
				}
			}
		}
	}

	public bool FullTextQueriable
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return fullTextQueriable;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != fullTextQueriable)
			{
				isChanged = true;
				fullTextQueriable = value;
			}
		}
	}

	public bool Retrievable
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return retrievable;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != retrievable)
			{
				isChanged = true;
				retrievable = value;
				if (retrievable && maxIndexedStringLength == 0 && maxNonIndexedStringLength == 0)
				{
					maxNonIndexedStringLength = 4000;
				}
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the crawler should automatically discover crawled properties with every crawl. </summary>
	/// <returns>true if crawled properties should be discovered with every crawl; otherwise, false.</returns>
	public bool DiscoverNewProperties
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return discoverNewProperties;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != discoverNewProperties)
			{
				isChanged = true;
				discoverNewProperties = value;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value indicating whether all string crawled properties are mapped to content.</summary>
	/// <returns>true if string crawled properties are mapped to content; otherwise, false.</returns>
	public bool MapToContents
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return mapToContents;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (value != mapToContents)
			{
				isChanged = true;
				mapToContents = value;
			}
		}
	}

	internal Microsoft.Office.Server.Search.Administration.ISchemaDatabase Database => schema.Database;

	internal Schema Parent => schema;

	/// <summary>Returns a Boolean value that indicates whether the category contains any crawled properties for the specified property set.</summary>
	/// <returns>true if the category contains crawled properties matching the specified property set; otherwise, false.</returns>
	/// <param name="propset">A GUID that identifies the property set.</param>
	public bool Contains(Guid propset)
	{
		ThrowIfNotBacked();
		EnsurePopulated();
		return propsets.Contains(propset);
	}

	/// <summary>Returns an enumerator that iterates through the category's crawled properties that match the specified parameters.</summary>
	/// <returns>An IEnumerator object that can be used to iterate through the collection.</returns>
	/// <param name="filter">A string that specifies the filter for the crawled properties.</param>
	/// <param name="maxProperties">A 32-bit integer that specifies the maximum number of crawled properties to return.</param>
	/// <param name="lastPropset">A GUID that identifies the last specified property set.</param>
	/// <param name="lastPropertyName">A string that specifies that last specified crawled property name.</param>
	/// <param name="forwardDirection">A Boolean value that specifies the direction of the query.  </param>
	public IEnumerable QueryCrawledProperties(string filter, int maxProperties, Guid lastPropset, string lastPropertyName, bool forwardDirection)
	{
		schema.SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		return Database.QueryCrawledProperties(schema, name, filter, maxProperties, lastPropset, lastPropertyName, forwardDirection);
	}

	/// <summary>Returns a crawled property for the category. </summary>
	/// <returns>A <see cref="Microsoft.Office.Server.Search.Administration.CrawledProperty" /> object that represents the crawled property. </returns>
	/// <param name="propset">A GUID that specifies the property set for the crawled property.</param>
	/// <param name="propertyName"></param>
	/// <param name="variantType">A 32-bit integer that specifies the variant data type.</param>
	[Obsolete("VariantType is no longer supported. Use GetCrawledProperty(Guid,string) instead.")]
	public CrawledProperty GetCrawledProperty(Guid propset, string propertyName, int variantType)
	{
		return GetCrawledProperty(propset, propertyName);
	}

	public CrawledProperty GetCrawledProperty(Guid propset, string propertyName)
	{
		schema.SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		return GetCrawledPropertyInternal(propset, propertyName);
	}

	internal CrawledProperty GetCrawledPropertyInternal(Guid propset, string propertyName)
	{
		if (!propsets.Contains(propset))
		{
			string text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PropsetGuidNotContainedInCategory), new object[2] { propset, name });
			ULS.SendTraceTag(1684878181u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
			throw new ObjectNotFoundException(text);
		}
		return Database.GetCrawledProperty(schema, propset, propertyName);
	}

	/// <summary>Returns an enumerator that iterates through the category's crawled properties.</summary>
	/// <returns>An IEnumerator object that can be used to iterate through the collection.</returns>
	public IEnumerable<CrawledProperty> GetAllCrawledProperties()
	{
		schema.SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		return Database.GetAllCrawledProperties(schema, name);
	}

	/// <summary>Returns an enumerator that iterates through the category's unmapped crawled properties.</summary>
	/// <returns>An IEnumerator object that can be used to iterate through the collection.</returns>
	public IEnumerable GetUnmappedCrawledProperties()
	{
		schema.SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		return Database.GetUnmappedCrawledProperties(schema, name);
	}

	/// <summary>Creates a crawled property for the category.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CrawledProperty" /> object representing the crawled property that was created.</returns>
	/// <param name="propertyName">A string that specifies the name for the crawled property.</param>
	/// <param name="isNameEnum">A Boolean value that specifies whether the crawled property name is enumerable.</param>
	/// <param name="propset">A GUID that specifies the property set for the crawled property.</param>
	/// <param name="variantType">A 32-bit integer that specifies the variant data type of the crawled property.</param>
	[Obsolete("VariantType is no longer supported. Use GetCrawledProperty(string,bool,Guid) instead.")]
	public CrawledProperty CreateCrawledProperty(string propertyName, bool isNameEnum, Guid propset, int variantType)
	{
		return CreateCrawledProperty(propertyName, isNameEnum, propset);
	}

	public CrawledProperty CreateCrawledProperty(string propertyName, bool isNameEnum, Guid propset)
	{
		schema.SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage);
		return CreateCrawledPropertyInternal(propertyName, isNameEnum, propset);
	}

	internal CrawledProperty CreateCrawledPropertyInternal(string propertyName, bool isNameEnum, Guid propset)
	{
		if (!Microsoft.Office.Server.Search.DataVerification.IsValidString(propertyName, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong | Microsoft.Office.Server.Search.StringRestrictions.MustNotContainControlCharacters, Schema.MaxCharactersInCrawledPropName, out var message))
		{
			message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectInvalidName_FormatMessage), new object[3]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawledProperty_Name),
				propertyName,
				message
			});
			ULS.SendTraceTag(2115799u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
			throw new InvalidNameException(message);
		}
		if (!propsets.Contains(propset))
		{
			message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PropsetGuidNotContainedInCategory), new object[2] { propset, name });
			ULS.SendTraceTag(1684878182u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
			throw new CouldNotModifySchemaException(message);
		}
		if (isNameEnum && !int.TryParse(propertyName, out var _))
		{
			message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawledPropertyWithIsEnumMustBeNumber);
			ULS.SendTraceTag(1340640u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
			throw new InvalidNameException(message);
		}
		CrawledProperty crawledProperty = new CrawledProperty(schema, propertyName, isNameEnum, schema.GetSchemaIdForWrite(), name, propset);
		crawledProperty.isMappedToContents = mapToContents;
		Database.AddCrawledProperty(crawledProperty);
		crawledProperty.MarkAsBacked();
		return crawledProperty;
	}

	/// <summary>Creates or returns a crawled property for a category.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CrawledProperty" /> object representing the crawled property created or returned for the category.</returns>
	/// <param name="propertyName">A string that specifies the name for the crawled property.</param>
	/// <param name="isNameEnum">A Boolean value that specifies whether the crawled property name is enumerable.</param>
	/// <param name="propset">A GUID that specifies the property set for the crawled property.</param>
	/// <param name="variantType">A 32-bit integer that specifies the variant data type of the crawled property.</param>
	[Obsolete("VariantType is no longer supported. Use CreateOrGetCrawledProperty(string,bool,Guid) instead.")]
	public CrawledProperty CreateOrGetCrawledProperty(string propertyName, bool isNameEnum, Guid propset, int variantType)
	{
		return CreateOrGetCrawledProperty(propertyName, isNameEnum, propset);
	}

	public CrawledProperty CreateOrGetCrawledProperty(string propertyName, bool isNameEnum, Guid propset)
	{
		CrawledProperty crawledProperty = null;
		try
		{
			crawledProperty = GetCrawledProperty(propset, propertyName);
		}
		catch (ObjectNotFoundException)
		{
			ULS.SendTraceTag(1684878183u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Property set {0} or crawled property {1} not found", propset.ToString(), propertyName);
		}
		catch (DatabaseException)
		{
			ULS.SendTraceTag(1684878185u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SqlError getting property {0}", propertyName);
		}
		if (crawledProperty == null)
		{
			crawledProperty = CreateCrawledProperty(propertyName, isNameEnum, propset);
		}
		if (crawledProperty != null && !crawledProperty.IsMappedToContents)
		{
			crawledProperty.IsMappedToContents = true;
			crawledProperty.Update();
		}
		return crawledProperty;
	}

	/// <summary>Deletes the category in the search schema.  </summary>
	public void Delete()
	{
		SecurityCheckForCentralAdmin();
		ThrowIfNotBacked();
		Database.DeleteUnmappedCrawledProperties(this);
		if (CrawledPropertyCountInternal > 0)
		{
			throw new CouldNotModifySchemaException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Category_Error_CouldNotDeleteNotEmpty_Text));
		}
		Database.DropCategory(this);
		isBacked = false;
		schema.AllCategories.Remove(this);
	}

	/// <summary>Updates the Shared Service Provider's search schema with changes made to the category.</summary>
	public void Update()
	{
		SecurityCheckForCentralAdmin();
		ThrowIfNotBacked();
		if (isChanged)
		{
			Database.UpdateCategory(this);
			name = newName;
			isChanged = false;
		}
	}

	/// <summary>Deletes all crawled properties that are not mapped to managed properties for a category.</summary>
	public void DeleteUnmappedProperties()
	{
		SecurityCheckForCentralAdmin();
		ThrowIfNotBacked();
		if (!schema.IsSchemaWithoutModifications)
		{
			Database.DeleteUnmappedCrawledProperties(this);
		}
	}

	internal Category(Schema schema, string name, Guid propset)
	{
		this.schema = schema;
		this.name = name;
		newName = name;
		propsets = new List<Guid>();
		propsets.Add(propset);
		isPopulated = true;
	}

	internal void MarkAsBacked()
	{
		isBacked = true;
	}

	internal void AddPropset(Guid propset)
	{
		propsets.Add(propset);
	}

	internal IEnumerator GetPropsets()
	{
		return propsets.GetEnumerator();
	}

	internal IEnumerable<Guid> Propsets()
	{
		return propsets;
	}

	private void SecurityCheckForCentralAdmin()
	{
		Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdmin(schema.SearchApplication);
		if (!Parent.IsCentralAdmin)
		{
			throw new UnauthorizedAccessException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SecurityCheckForCentralAdmin_Exception));
		}
	}

	private void ThrowIfNotBacked()
	{
		if (!isBacked)
		{
			ULS.SendTraceTag(1684878186u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Using deleted object {0}", name);
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectDeletedException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Category_Name),
				name
			}));
		}
	}

	private void EnsurePopulated()
	{
		if (!isPopulated)
		{
			Populate();
		}
	}

	private void Populate()
	{
		isPopulated = true;
	}
}
