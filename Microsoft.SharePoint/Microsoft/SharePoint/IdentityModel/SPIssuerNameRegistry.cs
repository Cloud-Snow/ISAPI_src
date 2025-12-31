using Microsoft.IdentityModel.Tokens;

namespace Microsoft.SharePoint.IdentityModel;

internal static class SPIssuerNameRegistry
{
	internal static IssuerNameRegistry LocalIssuerNameRegistry => new SPLocalIssuerNameRegistry();

	internal static IssuerNameRegistry LoginIssuerNameRegistry => new SPLoginIssuerNameRegistry();

	internal static IssuerNameRegistry TrustedSecurityTokenServiceIssuerNameRegistry => new SPTrustedSecurityTokenServiceNameRegistery();

	internal static IssuerNameRegistry ServiceIssuerNameRegistry => new SPServiceIssuerNameRegistry();
}
