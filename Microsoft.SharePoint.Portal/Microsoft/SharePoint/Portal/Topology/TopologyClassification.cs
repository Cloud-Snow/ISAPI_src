using System;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
public enum TopologyClassification
{
	/// <summary>Obsolete.</summary>
	Unsupported,
	/// <summary>Obsolete.</summary>
	Standalone,
	/// <summary>Obsolete.</summary>
	Developer,
	/// <summary>Obsolete.</summary>
	Minifarm,
	/// <summary>Obsolete.</summary>
	Divisional,
	/// <summary>Obsolete.</summary>
	Enterprise,
	/// <summary>Obsolete.</summary>
	FederatedDeveloper,
	/// <summary>Obsolete.</summary>
	FederatedMinifarm,
	/// <summary>Obsolete.</summary>
	FederatedClient
}
