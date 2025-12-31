using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a crawled property in the Enterprise Search metadata property schema.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CrawledProperty
{
	internal int crawledPropertyId;

	internal string categoryName;

	internal Guid propset;

	internal string name;

	internal bool isNameEnum;

	internal int schemaId;

	internal bool isMappedToContents;

	private Schema schema;

	private bool isChanged;

	private bool isBacked;

	/// <summary>Gets the name of a crawled property.</summary>
	/// <returns>A string containing the name for the crawled property.</returns>
	public string Name
	{
		get
		{
			ThrowIfNotBacked();
			return name;
		}
	}

	/// <summary>Gets the category name for a crawled property.</summary>
	/// <returns>A string that contains the category name.</returns>
	public string CategoryName
	{
		get
		{
			ThrowIfNotBacked();
			return categoryName;
		}
	}

	/// <summary>Gets the property set of a crawled property.</summary>
	/// <returns>A GUID that identifies the property set for the crawled property.</returns>
	public Guid Propset
	{
		get
		{
			ThrowIfNotBacked();
			return propset;
		}
	}

	/// <summary>Gets or sets a Boolean value indicating whether the crawled property is mapped to any managed properties.</summary>
	/// <returns>true if the crawled property is mapped to any managed property; otherwise, false.</returns>
	public bool IsMappedToContents
	{
		get
		{
			ThrowIfNotBacked();
			return isMappedToContents;
		}
		set
		{
			ThrowIfNotBacked();
			if (value != isMappedToContents)
			{
				isChanged = true;
				isMappedToContents = value;
			}
		}
	}

	/// <summary>Determines whether the CrawledProperty.Name is enumerable.</summary>
	/// <returns>A Boolean value that specifies whether the crawled property name is enumerable.
	///
	/// </returns>
	public bool IsNameEnum
	{
		get
		{
			ThrowIfNotBacked();
			return isNameEnum;
		}
	}

	public int SchemaId
	{
		get
		{
			ThrowIfNotBacked();
			return schemaId;
		}
	}

	/// <summary>Gets the variant data type for a crawled property.</summary>
	/// <returns>A 32-bit integer that specifies the variant data type for the crawled property.</returns>
	[Obsolete]
	public int VariantType
	{
		get
		{
			ThrowIfNotBacked();
			return 0;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.ISchemaDatabase Database => schema.Database;

	internal Schema Parent => schema;

	/// <summary>Returns a string that represents the <see cref="T:Microsoft.Office.Server.Search.Administration.CrawledProperty" /> object.</summary>
	/// <returns>A string that represents the object instance. </returns>
	public override string ToString()
	{
		return crawledPropertyId.ToString();
	}

	/// <summary>Updates the Shared Services Provider's search schema with changes made to the crawled property.</summary>
	public void Update()
	{
		schema.SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage);
		SecurityCheckForTenant();
		ThrowIfNotBacked();
		if (isChanged)
		{
			Database.UpdateCrawledProperty(this);
			isChanged = false;
		}
	}

	/// <summary>Returns an enumerator that supports iterating through a collection of crawled property samples.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	/// <param name="sampleCount">An integer that specifies the number of samples to return.</param>
	[Obsolete("Use Query API for this purpose")]
	public IEnumerable GetSamples(int sampleCount)
	{
		return new List<string>();
	}

	/// <summary>Returns an enumerator that can iterate through a <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedPropertyCollection" /> object. </summary>
	/// <returns>An enumerator that can be used to iterate through the collection.</returns>
	public IEnumerable GetMappedManagedProperties()
	{
		schema.SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		return Database.GetMappingsForCrawledProperty(schema, this);
	}

	internal CrawledProperty(Schema schema, string name, bool isNameEnum, int schemaId, string categoryName, Guid propset)
	{
		this.schema = schema;
		this.name = name;
		this.propset = propset;
		this.isNameEnum = isNameEnum;
		this.schemaId = schemaId;
		this.categoryName = categoryName;
		isMappedToContents = true;
	}

	internal void MarkAsBacked()
	{
		isBacked = true;
	}

	private void SecurityCheckForTenant()
	{
		if (!schema.IsSchema(schemaId))
		{
			ULS.SendTraceTag(1340641u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Not allowed to update crawled property {0}", name);
			throw new UnauthorizedAccessException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotAllowedToUpdateCrawledProperty_FormatMessage), new object[1] { name }));
		}
	}

	private void ThrowIfNotBacked()
	{
		if (!isBacked)
		{
			ULS.SendTraceTag(1684878189u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Using deleted object {0}", name);
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectDeletedException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawledProperty_Name),
				name
			}));
		}
	}
}
