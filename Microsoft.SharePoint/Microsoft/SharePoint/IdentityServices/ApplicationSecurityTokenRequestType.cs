namespace Microsoft.SharePoint.IdentityServices;

internal static class ApplicationSecurityTokenRequestType
{
	internal const string ApplicationToken = "application/issue";

	internal const string DelegationToken = "delegation/issue";

	internal const string AuthenticatorToken = "authenticator/issue";

	internal const string LoopbackToken = "loopback/issue";

	internal const string ImpersonationToken = "impersonation/issue";

	internal const string ProofToken = "proof/issue";
}
