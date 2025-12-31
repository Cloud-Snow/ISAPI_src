using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a crawled property mapping to a managed property in the Enterprise Search metadata property schema.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class Mapping : IComparable<Mapping>, IEquatable<Mapping>
{
	internal MappingCollection parent;

	/// <summary>Gets or sets the property set for the crawled property in the property mapping.</summary>
	/// <returns>A GUID identifying the crawled property's property set.</returns>
	public Guid CrawledPropset { get; set; }

	/// <summary>Gets or sets the name of the crawled property for a property mapping.</summary>
	/// <returns>A string specifying the name of the crawled property for the mapping.</returns>
	public string CrawledPropertyName { get; set; }

	/// <summary>Gets or sets the variant data type of the crawled property for the property mapping.</summary>
	/// <returns>A 32-bit integer representing the variant data type for a crawled property. </returns>
	[Obsolete("VariantType is no longer supported.")]
	public int CrawledPropertyVariantType
	{
		get
		{
			return 0;
		}
		set
		{
		}
	}

	/// <summary>Gets or sets the managed property identifier (PID) for the mapping.</summary>
	/// <returns>A 32-bit integer identifying the managed property.</returns>
	public int ManagedPid { get; set; }

	public int SchemaId { get; set; }

	public int MappingOrder { get; set; }

	public Mapping()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Mapping" /> class based on the specified crawled property name, data type, property set, and managed property identifier (PID).</summary>
	/// <param name="crawledPropset">A GUID that identifies the property set for the crawled property.</param>
	/// <param name="crawledPropertyName">A string that specifies the crawled property name.</param>
	/// <param name="crawledPropertyVariantType">A 32-bit integer that specifies the variant data type for the crawled property.</param>
	/// <param name="managedPid">A 32-bit integer that identifies the managed property.</param>
	[Obsolete("VariantType is no longer supported. Use property setters instead.")]
	public Mapping(Guid crawledPropset, string crawledPropertyName, int crawledPropertyVariantType, int managedPid)
	{
		CrawledPropset = crawledPropset;
		CrawledPropertyName = crawledPropertyName;
		ManagedPid = managedPid;
	}

	/// <param name="other">A <see cref="T:Microsoft.Office.Server.Search.Administration.Mapping" /> object representing a property mapping.</param>
	public int CompareTo(Mapping other)
	{
		if (other != null)
		{
			int num = ManagedPid.CompareTo(other.ManagedPid);
			if (num != 0)
			{
				return num;
			}
			num = CrawledPropset.CompareTo(other.CrawledPropset);
			if (num != 0)
			{
				return num;
			}
			num = string.Compare(CrawledPropertyName, other.CrawledPropertyName);
			if (num != 0)
			{
				return num;
			}
			return SchemaId.CompareTo(other.SchemaId);
		}
		return -1;
	}

	/// <summary>Returns a Boolean value indicating whether two property mappings are equivalent.</summary>
	/// <returns>true if the property mappings are equal; otherwise, false.</returns>
	/// <param name="other">A <see cref="T:Microsoft.Office.Server.Search.Administration.Mapping" /> object representing a property mapping.</param>
	public bool Equals(Mapping other)
	{
		return CompareTo(other) == 0;
	}
}
