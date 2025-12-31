using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Taxonomy;

/// <summary>Indicates the new type of operation associated the current ChangedItem object.</summary>
[ClientCallableType(ServerTypeId = "9DB7D5D7-AD5D-45cd-A08E-75F12FC5D3F4", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
public enum ChangedOperationType
{
	/// <summary />
	Unknown,
	/// <summary />
	Add,
	/// <summary />
	Edit,
	/// <summary />
	[ClientCallable(Name = "DeleteObject", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	Delete,
	/// <summary />
	Move,
	/// <summary />
	Copy,
	/// <summary />
	PathChange,
	/// <summary />
	Merge,
	/// <summary />
	[ClientCallable(Name = "ImportObject", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	Import,
	/// <summary />
	Restore
}
