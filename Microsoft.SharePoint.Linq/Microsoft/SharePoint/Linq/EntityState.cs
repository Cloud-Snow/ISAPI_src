using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Linq;

/// <summary>Records the changed state of an entity (usually a list item; but possibly a detached entity).</summary>
[DataContract]
public enum EntityState
{
	/// <summary>The entity is not changed.</summary>
	[EnumMember]
	Unchanged,
	/// <summary>The entity will be inserted into a list.</summary>
	[EnumMember]
	ToBeInserted,
	/// <summary>The entity will be updated.</summary>
	[EnumMember]
	ToBeUpdated,
	/// <summary>The entity will be recycled.</summary>
	[EnumMember]
	ToBeRecycled,
	/// <summary>The entity will be deleted.</summary>
	[EnumMember]
	ToBeDeleted,
	/// <summary>The entity has been deleted or recycled.</summary>
	[EnumMember]
	Deleted
}
