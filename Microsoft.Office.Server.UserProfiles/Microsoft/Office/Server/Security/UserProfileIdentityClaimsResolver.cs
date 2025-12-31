using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Security;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class UserProfileIdentityClaimsResolver : IIdentityClaimsResolver
{
	public byte[] GetIdentityKey(IEnumerable<Claim> claims)
	{
		byte[] identityKey = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			UserProfileManager upManager = new UserProfileManager();
			UserProfile singleUserProfileFromClaimsList = UserProfileIdentityClaimMapper.GetSingleUserProfileFromClaimsList(upManager, claims);
			if (singleUserProfileFromClaimsList != null)
			{
				identityKey = singleUserProfileFromClaimsList.ID.ToByteArray();
			}
		});
		return identityKey;
	}

	public IEnumerable<Claim> GetIdentityClaims(byte[] key)
	{
		List<Claim> claims = new List<Claim>();
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			UserProfileManager userProfileManager = new UserProfileManager();
			UserProfile userProfile = userProfileManager.GetUserProfile(new Guid(key));
			if (userProfile == null)
			{
				throw new InvalidOperationException("User profile identity key could not be resolved.");
			}
			ProfileValueCollectionBase profileValueCollection = userProfile.GetProfileValueCollection("SID");
			if (profileValueCollection != null)
			{
				string text = (string)profileValueCollection.Value;
				if (!string.IsNullOrWhiteSpace(text))
				{
					SPClaim sPClaim = DecodeProfileSid(text);
					if (sPClaim != null)
					{
						claims.Add(new Claim(SPClaimTypes.NameId, sPClaim.Value));
						claims.Add(new Claim(SPClaimTypes.IdentityProvider, sPClaim.OriginalIssuer));
					}
				}
			}
			ProfileValueCollectionBase profileValueCollection2 = userProfile.GetProfileValueCollection("SPS-UserPrincipalName");
			if (profileValueCollection2 != null)
			{
				string value = (string)profileValueCollection2.Value;
				if (!string.IsNullOrWhiteSpace(value))
				{
					claims.Add(new Claim(SPClaimTypes.UserPrincipalName, value));
				}
			}
			ProfileValueCollectionBase profileValueCollection3 = userProfile.GetProfileValueCollection("WorkEmail");
			if (profileValueCollection3 != null)
			{
				string value2 = (string)profileValueCollection3.Value;
				if (!string.IsNullOrWhiteSpace(value2))
				{
					claims.Add(new Claim(SPClaimTypes.SMTP, value2));
				}
			}
			ProfileValueCollectionBase profileValueCollection4 = userProfile.GetProfileValueCollection("SPS-SipAddress");
			if (profileValueCollection4 != null)
			{
				string value3 = (string)profileValueCollection4.Value;
				if (!string.IsNullOrWhiteSpace(value3))
				{
					claims.Add(new Claim(SPClaimTypes.SIP, value3));
				}
			}
			if (claims.Count == 0)
			{
				throw new InvalidOperationException("User profile claims could not be resolved.");
			}
		});
		return claims;
	}

	private static SPClaim DecodeProfileSid(string profileSidString)
	{
		if (string.IsNullOrWhiteSpace(profileSidString))
		{
			return null;
		}
		if (SPClaimProviderManager.IsEncodedClaim(profileSidString))
		{
			return SPClaimProviderManager.Local.DecodeClaim(profileSidString);
		}
		if (profileSidString.StartsWith("S-", StringComparison.OrdinalIgnoreCase))
		{
			return new SPClaim(SPClaimTypes.NameId, profileSidString, "http://www.w3.org/2001/XMLSchema#string", SPOriginalIssuers.Format(SPOriginalIssuerType.Windows));
		}
		throw new ArgumentOutOfRangeException("profileSidString", profileSidString, "Unsupported user profile security identifier type.");
	}
}
