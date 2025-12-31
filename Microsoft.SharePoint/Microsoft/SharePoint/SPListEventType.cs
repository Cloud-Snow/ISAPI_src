using System;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of an event that occurs in a document library.</summary>
[Obsolete("Use V3 style events")]
public enum SPListEventType
{
	/// <summary>Unused.</summary>
	Invalid = -1,
	/// <summary>A new document is saved to the library.</summary>
	Insert,
	/// <summary>A document in the library is edited.</summary>
	Update,
	/// <summary>A document in the library is deleted.</summary>
	Delete,
	/// <summary>A document is moved or renamed in the library.</summary>
	Move,
	/// <summary>A document is copied within the document library. If a document is copied to a location outside the document library, a Delete event occurs.</summary>
	Copy,
	/// <summary>A document is checked into the library.</summary>
	CheckIn,
	/// <summary>A document is checked out from the library.</summary>
	CheckOut,
	/// <summary>The check-out of a document is undone.</summary>
	UncheckOut
}
