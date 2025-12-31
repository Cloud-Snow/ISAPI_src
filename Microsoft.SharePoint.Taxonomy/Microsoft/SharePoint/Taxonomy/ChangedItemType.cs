using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Taxonomy;

/// <summary>Indicates the type of change made to a ChangedItem object.</summary>
[ClientCallableType(ServerTypeId = "745E28B9-978E-4625-B668-FFABB1B8035A", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
public enum ChangedItemType
{
	/// <summary />
	Unknown,
	/// <summary />
	Term,
	/// <summary />
	TermSet,
	/// <summary />
	Group,
	/// <summary />
	TermStore,
	/// <summary />
	Site
}
