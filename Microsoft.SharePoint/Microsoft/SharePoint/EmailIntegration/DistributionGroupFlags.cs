namespace Microsoft.SharePoint.EmailIntegration;

/// <summary>Indicates whether all e-mail that is addressed to an e-mail distribution group or only authenticated e-mail is received by the group from Microsoft Exchange.</summary>
public enum DistributionGroupFlags
{
	/// <summary>All e-mail is received by the group.</summary>
	None,
	/// <summary>Only authenticated e-mail is received by the group.</summary>
	OnlyAllowAuthenticatedEmail
}
