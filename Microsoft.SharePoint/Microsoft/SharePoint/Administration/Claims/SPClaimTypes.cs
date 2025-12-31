using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Claims;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SPClaimTypes
{
	public static string UserIdentifier => "http://schemas.microsoft.com/sharepoint/2009/08/claims/userid";

	public static string UserLogonName => "http://schemas.microsoft.com/sharepoint/2009/08/claims/userlogonname";

	public static string IdentityProvider => "http://schemas.microsoft.com/sharepoint/2009/08/claims/identityprovider";

	public static string DistributionListClaimType => "http://schemas.microsoft.com/sharepoint/2009/08/claims/distributionlistsid";

	public static string FarmId => "http://schemas.microsoft.com/sharepoint/2009/08/claims/farmid";

	public static string IsAuthenticated => "http://sharepoint.microsoft.com/claims/2009/08/isauthenticated";

	public static string ApplicationTokenCacheKey => "http://sharepoint.microsoft.com/claims/2011/12/applicationtokencachekey";

	public static string TokenReference => "http://sharepoint.microsoft.com/claims/2009/08/tokenreference";

	public static string ProviderUserKey => "http://sharepoint.microsoft.com/claims/2009/08/provideruserkey";

	public static string ProofKey => "http://sharepoint.microsoft.com/claims/2011/08/proofkey";

	public static string NameId => "http://schemas.microsoft.com/office/2012/01/nameid";

	public static string UserPrincipalName => "http://schemas.microsoft.com/office/2012/01/upn";

	public static string SMTP => "http://schemas.microsoft.com/office/2012/01/smtp";

	public static string SIP => "http://schemas.microsoft.com/office/2012/01/sip";

	public static string NameIdIssuer => "http://schemas.microsoft.com/office/2012/01/nameidissuer";

	public static string ClaimProviderContext => "http://sharepoint.microsoft.com/claims/2012/02/claimprovidercontext";

	public static string ModernGroupClaimType => "http://schemas.microsoft.com/office/2013/10/unifiedgroupid";

	public static string FederatedDirectoryUserId => "http://schemas.microsoft.com/office/2013/08/federateddirectoryuserid";

	public static string AuthenticationValidFromUtc => "http://schemas.microsoft.com/sharepoint/online/2014/06/claims/authenticationvalidfromutc";

	public static string AuthenticationInstantUtc => "http://schemas.microsoft.com/sharepoint/online/2014/06/claims/AuthenticationInstantutc";

	public static string CookieAuthenticationValidFromUtc => "http://schemas.microsoft.com/sharepoint/online/2014/06/claims/cookieauthenticationvalidfromutc";

	public static string SPFormOperation => "http://schemas.microsoft.com/sharepoint/online/2015/02/claims/spformoperation";

	public static string AlternativeNameId => "http://schemas.microsoft.com/office/2012/01/altnameid";

	public static string AlternativeNameIdIssuer => "http://schemas.microsoft.com/office/2012/01/altnameidissuer";

	public static string ReleaseProgram => "http://schemas.microsoft.com/office/2015/06/releaseprogram";

	public static bool IsValid(string claimType)
	{
		if (claimType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		bool result = true;
		int num = claimType.LastIndexOf('/');
		if (num == -1 || num == 1 || claimType.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			result = false;
		}
		else
		{
			string text = claimType.Substring(0, num);
			string value = claimType.Substring(num + 1);
			if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(value) || text.EndsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				result = false;
			}
		}
		return result;
	}

	public static bool Equals(string claimTypeOne, string claimTypeTwo)
	{
		bool flag = false;
		if (claimTypeOne == null)
		{
			throw new ArgumentNullException("claimTypeOne");
		}
		if (claimTypeTwo == null)
		{
			throw new ArgumentNullException("claimTypeTwo");
		}
		return string.Equals(claimTypeOne, claimTypeTwo, StringComparison.Ordinal);
	}
}
