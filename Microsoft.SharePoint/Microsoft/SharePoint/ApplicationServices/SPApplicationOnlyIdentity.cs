using System;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.ApplicationServices;

internal class SPApplicationOnlyIdentity
{
	internal const string SharePointApplicationOnlyIdentity = "app@sharepoint";

	private static Claim s_SharePointApplicationOnlyNameId;

	internal static Claim SharePointApplicationOnlyNameId
	{
		get
		{
			if (s_SharePointApplicationOnlyNameId == null)
			{
				s_SharePointApplicationOnlyNameId = CreateSharePointApplicationNameIdentifier();
			}
			return s_SharePointApplicationOnlyNameId;
		}
	}

	public static IClaimsIdentity Create(IClaimsIdentity actor)
	{
		if (actor == null)
		{
			throw new ArgumentNullException("actor");
		}
		IClaimsIdentity claimsIdentity = CreateSharePointApplicationIdentity(actor.AuthenticationType);
		claimsIdentity.Actor = actor;
		return claimsIdentity;
	}

	public static IClaimsIdentity CreateIdentity(Claim nameIdentifierClaim, string authenticationType)
	{
		if (nameIdentifierClaim == null)
		{
			throw new ArgumentNullException("nameIdentifierClaim");
		}
		if (string.IsNullOrWhiteSpace(authenticationType))
		{
			throw new ArgumentException(null, "authenticationType");
		}
		IClaimsIdentity claimsIdentity = null;
		claimsIdentity = new ClaimsIdentity(authenticationType);
		claimsIdentity.NameClaimType = nameIdentifierClaim.ClaimType;
		FillClaimsIdentity(claimsIdentity, nameIdentifierClaim);
		return claimsIdentity;
	}

	public static bool IsSharePointApplicationIdentity(IClaimsIdentity identity)
	{
		if (identity == null)
		{
			throw new ArgumentNullException("identity");
		}
		Claim sharePointApplicationOnlyNameId = SharePointApplicationOnlyNameId;
		string name = identity.Name;
		if (!string.IsNullOrWhiteSpace(name))
		{
			return sharePointApplicationOnlyNameId.Value == name;
		}
		return false;
	}

	public static bool IsSharePointApplicationIdentity(SPUserToken userToken)
	{
		if (userToken == null)
		{
			throw new ArgumentNullException("userToken");
		}
		byte[] sid = userToken.GetSid();
		return SPManagedCodeInterop.IsSharePointAppOnlyAccount(sid);
	}

	public static bool IsApplicationOnlyIdentity(IClaimsIdentity identity)
	{
		if (identity == null)
		{
			throw new ArgumentNullException("identity");
		}
		if (identity.Actor != null)
		{
			return false;
		}
		Claim singleClaim = identity.Claims.GetSingleClaim("isuser");
		if (singleClaim == null)
		{
			return true;
		}
		if (!bool.TryParse(singleClaim.Value, out var result))
		{
			return false;
		}
		return !result;
	}

	public static bool IsSharePointApplicationNameClaim(SPClaim claim)
	{
		if (claim == null)
		{
			ULS.SendTraceTag(6590752u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The claim is null.");
			throw new ArgumentNullException("claim");
		}
		return IsSharePointApplicationNameClaim(claim.ClaimType, claim.Value, claim.ValueType, claim.OriginalIssuer);
	}

	public static bool IsSharePointApplicationNameClaim(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		if (claimType == null)
		{
			ULS.SendTraceTag(6590753u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The claimType is null.");
			throw new ArgumentNullException("claimType");
		}
		if (claimValue == null)
		{
			ULS.SendTraceTag(6590754u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The claimValue is null.");
			throw new ArgumentNullException("claimValue");
		}
		if (claimValueType == null)
		{
			ULS.SendTraceTag(6590755u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The claimValueType is null.");
			throw new ArgumentNullException("claimValueType");
		}
		if (claimOriginalIssuer == null)
		{
			ULS.SendTraceTag(6590784u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The claimOriginalIssuer is null.");
			throw new ArgumentNullException("claimOriginalIssuer");
		}
		bool result = false;
		if (SPClaimTypes.Equals(SPServerToServerProtocolConstants.InternalNameIdClaimType, claimType) && SPClaim.EqualClaimValues("app@sharepoint", claimValue) && SPClaimTypes.Equals("http://www.w3.org/2001/XMLSchema#string", claimValueType))
		{
			string sharePointApplicationName = SPApplicationPrincipalName.SharePointApplicationName;
			string issuerOne = SPOriginalIssuers.Format(SPOriginalIssuerType.TrustedProvider, sharePointApplicationName);
			result = SPOriginalIssuers.Equals(issuerOne, claimOriginalIssuer);
		}
		return result;
	}

	private static void FillClaimsIdentity(IClaimsIdentity identity, Claim nameIdentifierClaim)
	{
		if (identity == null)
		{
			throw new ArgumentNullException("identity");
		}
		if (nameIdentifierClaim == null)
		{
			throw new ArgumentNullException("nameIdentifierClaim");
		}
		string issuer = nameIdentifierClaim.Issuer;
		string internalNameIdClaimType = SPServerToServerProtocolConstants.InternalNameIdClaimType;
		string internalNameIdentifierIssuerClaimType = SPServerToServerProtocolConstants.InternalNameIdentifierIssuerClaimType;
		identity.NameClaimType = nameIdentifierClaim.ClaimType;
		Claim claim = new Claim(internalNameIdClaimType, nameIdentifierClaim.Value, nameIdentifierClaim.ValueType, issuer, nameIdentifierClaim.OriginalIssuer);
		identity.Claims.Add(claim);
		Claim claim2 = new Claim(internalNameIdentifierIssuerClaimType, issuer, "http://www.w3.org/2001/XMLSchema#string", issuer, nameIdentifierClaim.OriginalIssuer);
		identity.Claims.Add(claim2);
		ULS.SendTraceTag(1951698u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPIncomingIdentityHandler: Created a claims identity with identity claim:{0}, and an identity provider claim:{1}", claim.ToString(), claim2.ToString());
	}

	private static Claim CreateSharePointApplicationNameIdentifier()
	{
		return CreateLocallyIssuedNameIdentifier("app@sharepoint");
	}

	private static Claim CreateLocallyIssuedNameIdentifier(string value)
	{
		if (string.IsNullOrWhiteSpace(value))
		{
			throw new ArgumentException(null, "value");
		}
		string sharePointApplicationName = SPApplicationPrincipalName.SharePointApplicationName;
		string claimOriginalIssuer = SPOriginalIssuers.Format(SPOriginalIssuerType.TrustedProvider, sharePointApplicationName);
		string value2 = SPClaimEncodingManager.EncodeClaimIntoFormsSuffix(SPServerToServerProtocolConstants.InternalNameIdClaimType, value, "http://www.w3.org/2001/XMLSchema#string", claimOriginalIssuer);
		return new Claim(SPServerToServerProtocolConstants.InternalNameIdClaimType, value2, "http://www.w3.org/2001/XMLSchema#string", sharePointApplicationName, sharePointApplicationName);
	}

	private static IClaimsIdentity CreateSharePointApplicationIdentity(string authenticationType)
	{
		if (string.IsNullOrWhiteSpace(authenticationType))
		{
			throw new ArgumentException(null, "authenticationType");
		}
		Claim sharePointApplicationOnlyNameId = SharePointApplicationOnlyNameId;
		return CreateIdentity(sharePointApplicationOnlyNameId, authenticationType);
	}
}
