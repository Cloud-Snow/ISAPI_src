namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

public struct VerifiedDomain
{
	public string Domain { get; set; }

	public string DomainType { get; set; }

	public bool IsRootVanityDomain { get; set; }

	public bool IsPublicVanityDomain { get; set; }

	public bool IsInitialDomain { get; set; }

	public bool IsFullyRedelegatedDomain { get; set; }

	public bool IsOwnedByTenant { get; set; }

	public bool IsYammerActivated { get; set; }
}
