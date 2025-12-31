using System;
using System.Security.Principal;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration.Claims;

public static class SPClaimUserUtility
{
	public static bool IsClaimUserName(string value)
	{
		if (value == null)
		{
			ULS.SendTraceTag(6366538u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The value is null.");
			throw new ArgumentNullException("value");
		}
		if (string.IsNullOrEmpty(value))
		{
			ULS.SendTraceTag(6366539u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The value is empty.");
			throw new ArgumentException(SPResource.GetString("ArgumentIsEmptyString"), "value");
		}
		bool flag = false;
		string providerName = SPUtility.GetProviderName(value);
		string accountName = SPUtility.GetAccountName(value);
		if (!string.Equals(providerName, "i", StringComparison.OrdinalIgnoreCase))
		{
			return false;
		}
		if (string.IsNullOrEmpty(accountName))
		{
			return false;
		}
		try
		{
			SPClaim claim = SPClaimEncodingManager.DecodeClaimFromFormsSuffix(accountName);
			return IsIdentityClaim(claim);
		}
		catch (Exception)
		{
			return false;
		}
	}

	public static bool IsClaimUserNameSuffix(string value)
	{
		if (value == null)
		{
			ULS.SendTraceTag(6366540u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The value is null.");
			throw new ArgumentNullException("value");
		}
		if (string.IsNullOrEmpty(value))
		{
			ULS.SendTraceTag(6366541u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The value is empty.");
			throw new ArgumentException(SPResource.GetString("ArgumentIsEmptyString"), "value");
		}
		bool flag = false;
		try
		{
			SPClaim claim = SPClaimEncodingManager.DecodeClaimFromFormsSuffix(value);
			return IsIdentityClaim(claim);
		}
		catch (ArgumentException)
		{
			return false;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(6366542u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Exception calling DecodeClaimFromFormsSuffix. Exception: '{0}'.", ex2);
			return false;
		}
	}

	public static bool TryGetClaimsUserNameFromIdentity(IIdentity identity, out string claimUserName)
	{
		bool flag = false;
		claimUserName = null;
		IClaimsIdentity claimsIdentity = null;
		try
		{
			claimsIdentity = identity as IClaimsIdentity;
			if (identity == null)
			{
				ULS.SendTraceTag(7942933u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The identity is null.");
				return false;
			}
			if (claimsIdentity == null)
			{
				ULS.SendTraceTag(7942934u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "The identity is not a claims identity.");
				return false;
			}
			if (!claimsIdentity.IsAuthenticated)
			{
				ULS.SendTraceTag(7942935u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "The identity is not authenticated.");
				return false;
			}
			if (null == SPClaimProviderManager.Local)
			{
				ULS.SendTraceTag(7942936u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Could not get SPClaimProviderManager.");
				return false;
			}
			claimUserName = SPClaimProviderManager.Local.GetUserIdentifierEncodedClaim(claimsIdentity);
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7942937u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Exception getting claims user name from identity. Exception: {0}", ex);
			return false;
		}
	}

	public static bool IsIdentityClaim(SPClaim claim)
	{
		if (claim == null)
		{
			ULS.SendTraceTag(6366543u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The claim is null.");
			throw new ArgumentNullException("claim");
		}
		return IsIdentityClaim(claim.ClaimType, claim.OriginalIssuer);
	}

	internal static bool IsIdentityClaim(string claimType, string claimOriginalIssuer)
	{
		if (claimType == null)
		{
			ULS.SendTraceTag(6366544u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The claimType is null.");
			throw new ArgumentNullException("claimType");
		}
		if (string.IsNullOrEmpty(claimType))
		{
			ULS.SendTraceTag(6366545u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The claimType is empty.");
			throw new ArgumentException(SPResource.GetString("ArgumentIsEmptyString"), "claimType");
		}
		if (claimOriginalIssuer == null)
		{
			ULS.SendTraceTag(6366546u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The claimOriginalIssuer is null.");
			throw new ArgumentNullException("claimOriginalIssuer");
		}
		if (string.IsNullOrEmpty(claimOriginalIssuer))
		{
			ULS.SendTraceTag(6366547u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The claimOriginalIssuer is empty.");
			throw new ArgumentException(SPResource.GetString("ArgumentIsEmptyString"), "claimOriginalIssuer");
		}
		bool result = false;
		SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(claimOriginalIssuer);
		if ((SPOriginalIssuerType.Windows == issuerType || SPOriginalIssuerType.Forms == issuerType) && SPClaimTypes.Equals(SPClaimTypes.UserLogonName, claimType))
		{
			result = true;
		}
		else if (SPOriginalIssuerType.TrustedProvider == issuerType)
		{
			string text = null;
			SPSecurityTokenServiceManager sPSecurityTokenServiceManager = null;
			SPLoginProviderBase sPLoginProviderBase = null;
			if ((text = SPOriginalIssuers.GetIssuerIdentifier(claimOriginalIssuer)) == null || string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(6366548u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Couldn't get the trusted login provider name. Orginal Issuer Value: '{0}'.", claimOriginalIssuer);
				result = false;
			}
			else if (null == (sPSecurityTokenServiceManager = SPSecurityTokenServiceManager.Local))
			{
				ULS.SendTraceTag(6366549u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Couldn't get the SPSecurityTokenServiceManager");
				result = false;
			}
			else if (null == (sPLoginProviderBase = sPSecurityTokenServiceManager.GetLoginProviderByName(text)))
			{
				ULS.SendTraceTag(6366550u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Unknown trusted login provider. Provider Name: '{0}'.", text);
				result = false;
			}
			else if (SPClaimTypes.Equals(sPLoginProviderBase.IdentityClaimTypeInformation.MappedClaimType, claimType))
			{
				result = true;
			}
		}
		else
		{
			ULS.SendTraceTag(6366551u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Unknown original issuer type. Orginal Issuer Value: '{0}'.", claimOriginalIssuer);
			result = false;
		}
		return result;
	}

	public static bool TryGetClaimsIdentityClaimFromIdentity(IIdentity identity, out SPClaim identityClaim)
	{
		bool flag = false;
		identityClaim = null;
		try
		{
			string claimUserName = null;
			if (!TryGetClaimsUserNameFromIdentity(identity, out claimUserName))
			{
				return false;
			}
			if (null == SPClaimProviderManager.Local)
			{
				ULS.SendTraceTag(7942938u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Could not get SPClaimProviderManager.");
				return false;
			}
			identityClaim = SPClaimProviderManager.Local.DecodeClaim(claimUserName);
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7942939u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Exception getting identity claim from identity. Exception: {0}", ex);
			return false;
		}
	}
}
