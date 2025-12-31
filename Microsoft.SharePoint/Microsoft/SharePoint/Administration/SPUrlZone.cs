using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Administration;

/// <summary>Specifies the originating zone of a request received by Windows SharePoint Services 2.0.</summary>
[ClientCallableType(ServerTypeId = "{7C07DC97-A102-4e36-BE68-C8CB9D250E40}", Name = "UrlZone", ManagedClientNamespace = "Microsoft.SharePoint.Client", ScriptClientNamespace = "SP")]
[SubsetCallableType]
public enum SPUrlZone
{
	/// <summary>Specifies the default zone used for requests unless another zone is specified.</summary>
	[ClientCallable(Name = "DefaultZone")]
	Default,
	/// <summary>Specifies an intranet zone.</summary>
	Intranet,
	/// <summary>Specifies an Internet zone.</summary>
	Internet,
	/// <summary>Specifies a custom zone.</summary>
	Custom,
	/// <summary>Specifies an extranet zone.</summary>
	Extranet
}
