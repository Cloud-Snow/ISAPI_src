namespace Microsoft.SharePoint.EmailIntegration;

/// <summary>Indicates whether all e-mail that is addressed to a contact or only authenticated e-mail is received by the contact from Microsoft Exchange.</summary>
public enum ContactFlags
{
	/// <summary>All e-mail is received by the contact.</summary>
	None,
	/// <summary>Only authenticated e-mail is received by the contact.</summary>
	OnlyAllowAuthenticatedEmail
}
