using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Security;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class UserProfileIdentityClaimMapper : SPIdentityClaimMapper
{
	public override Claim GetMappedIdentityClaim(Uri context, IEnumerable<Claim> identityClaims)
	{
		string scenarioName = "UPAClaimProvider_GetMappedIdentityClaim";
		uint startTag = TaggingUtilities.ReserveTag(6132955u);
		uint successTag = TaggingUtilities.ReserveTag(6132956u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6132957u);
		SPReliabilityMonitor monitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic);
		try
		{
			if (null == context)
			{
				string text = "Parameter context inside GetMappedIdentityClaim() is null.";
				object[] data = new object[1] { text };
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132958u), "GetMappedIdentityClaim: Failed because the Context is null");
				ULS.SendTraceTag(1156236u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data);
				throw new ArgumentNullException("context");
			}
			if (identityClaims == null)
			{
				string text2 = "Parameter identityClaims inside GetMappedIdentityClaim() is null.";
				object[] data2 = new object[1] { text2 };
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132959u), "GetMappedIdentityClaim: Failed because the identityClaims is null");
				ULS.SendTraceTag(1156237u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data2);
				throw new ArgumentNullException("identityClaims");
			}
			string encodedIdentity = string.Empty;
			Claim result = null;
			try
			{
				using (new SPMonitoredScope("Executing the user mapping operation in GetMappedIdentityClaim()"))
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						SPServiceContext sPServiceContext = null;
						using (new SPMonitoredScope("Getting service Context inside GetMappedIdentityClaim()"))
						{
							sPServiceContext = Microsoft.Office.Server.Security.UserProfileHelpers.GetServiceContextFromUri(context);
						}
						if (sPServiceContext != null)
						{
							UserProfile userProfile = null;
							try
							{
								UserProfileManager upManager = new UserProfileManager(sPServiceContext, IgnoreUserPrivacy: false, backwardCompatible: false);
								userProfile = GetSingleUserProfileFromClaimsList(upManager, identityClaims);
								encodedIdentity = GetProfileAccountNameOrThrow(userProfile);
								if (!string.IsNullOrWhiteSpace(encodedIdentity))
								{
									try
									{
										if (!SPClaimProviderManager.IsEncodedClaim(encodedIdentity))
										{
											SPClaim claim = SPClaimProviderManager.CreateUserClaim(encodedIdentity, SPOriginalIssuerType.Windows);
											encodedIdentity = SPClaimProviderManager.Local.EncodeClaim(claim);
										}
										SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(encodedIdentity);
										result = new Claim(sPClaim.ClaimType, sPClaim.Value, sPClaim.ValueType, null, sPClaim.OriginalIssuer);
										return;
									}
									catch (ArgumentException ex2)
									{
										string text4 = "Error while trying to create the SP claim from the encoded value in GetMappedIdentityClaim()";
										object[] data4 = new object[2]
										{
											text4,
											ex2.ToString()
										};
										monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132960u), "GetMappedIdentityClaim: " + text4 + "; Exception: " + ex2.ToString());
										ULS.SendTraceTag(1156238u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}. The exception message is '{1}'", data4);
										throw;
									}
									catch (Exception ex3)
									{
										monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132961u), "GetMappedIdentityClaim: Creating a new claim instance failed with exception " + ex3.ToString());
										throw;
									}
								}
								string text5 = "An empty encoded identity was found";
								object[] data5 = new object[1] { text5 };
								monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132962u), "GetMappedIdentityClaim: " + text5);
								ULS.SendTraceTag(1156239u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}.", data5);
								throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ErrorEmptyEncodedIdentity));
							}
							catch (SPException ex4)
							{
								string text6 = "SP Error";
								object[] data6 = new object[2]
								{
									text6,
									ex4.ToString()
								};
								monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132963u), "GetMappedIdentityClaim:" + text6 + ".  Exception: " + ex4.ToString());
								ULS.SendTraceTag(1156240u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}. The exception message is '{1}'", data6);
								throw;
							}
							catch (UserProfileException ex5)
							{
								string text7 = "UserProfileException caught.";
								object[] data7 = new object[2]
								{
									text7,
									ex5.ToString()
								};
								monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132992u), "GetMappedIdentityClaim: " + text7 + "  Exception:" + ex5.ToString());
								ULS.SendTraceTag(1156241u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}. Exception {1} is thrown.", data7);
								throw;
							}
						}
						string text8 = "Service Context is null";
						object[] data8 = new object[1] { text8 };
						monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132993u), "GetMappedIdentityClaim: " + text8);
						ULS.SendTraceTag(1156242u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}.", data8);
						throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ErrorServiceContext));
					});
				}
			}
			catch (Exception ex)
			{
				string text3 = "The set of claims could not be mapped to a single user identity";
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132994u), "GetMappedIdentityClaim: " + text3 + ".  Exception: " + ex.ToString());
				object[] data3 = new object[2] { text3, ex.Message };
				ULS.SendTraceTag(1156244u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}. Exception {1} has occured. ", data3);
				throw;
			}
			monitor.Success();
			return result;
		}
		finally
		{
			if (monitor != null)
			{
				((IDisposable)monitor).Dispose();
			}
		}
	}

	internal static UserProfile GetSingleUserProfileFromClaimsList(UserProfileManager upManager, IEnumerable<Claim> identityClaims)
	{
		string scenarioName = "UPAClaimProvider_GetSingleUserProfileFromClaimsList";
		uint startTag = TaggingUtilities.ReserveTag(6132995u);
		uint successTag = TaggingUtilities.ReserveTag(6132996u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6132997u);
		Dictionary<string, List<string>> dictionary = new Dictionary<string, List<string>>();
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic);
		if (upManager == null)
		{
			string text = "Parameter upManager inside GetSingleUserProfileFromClaimsList() is null.";
			object[] data = new object[1] { text };
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132998u), "GetSingleUserProfileFromClaimsList: " + text);
			ULS.SendTraceTag(1156245u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data);
			throw new ArgumentNullException("upManager");
		}
		if (identityClaims == null)
		{
			string text2 = "Parameter identityClaims inside GetSingleUserProfileFromClaimsList() is null.";
			object[] data2 = new object[1] { text2 };
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132999u), "GetSingleUserProfileFromClaimsList: " + text2);
			ULS.SendTraceTag(1156246u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data2);
			throw new ArgumentNullException("identityClaims");
		}
		string empty = string.Empty;
		UserProfile result = null;
		Dictionary<string, List<string>> dictionary2 = new Dictionary<string, List<string>>();
		UserProfile userProfile = null;
		string text3 = string.Empty;
		string text4 = string.Empty;
		string text5 = string.Empty;
		string text6 = string.Empty;
		string text7 = string.Empty;
		string empty2 = string.Empty;
		foreach (Claim identityClaim in identityClaims)
		{
			if (string.IsNullOrWhiteSpace(identityClaim.Value))
			{
				continue;
			}
			try
			{
				if (SPClaimTypes.Equals(identityClaim.ClaimType, SPClaimTypes.NameId) || SPClaimTypes.Equals(identityClaim.ClaimType, "nameid"))
				{
					text6 = identityClaim.Value;
					if (!string.IsNullOrWhiteSpace(text7))
					{
						userProfile = SearchUsingNameIdOrThrow(upManager, text6, text7);
						empty = GetProfileAccountNameOrThrow(userProfile);
						ULS.SendTraceTag(1951648u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Found user profile '{0}' matching NameId claim '{1}' and NameIdIssuer claim '{2}'", empty, text6, text7);
						AddEncodedIdentity(empty, dictionary2, string.Format(CultureInfo.InvariantCulture, "{0}={1},{2}={3}", "nameid", text6, "nii", text7));
					}
				}
				if (SPClaimTypes.Equals(identityClaim.ClaimType, SPClaimTypes.SMTP) || SPClaimTypes.Equals(identityClaim.ClaimType, "smtp"))
				{
					text3 = identityClaim.Value;
					ULS.SendTraceTag(1869523u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Looking up user profile by SMTP claim '{0}'", text3);
					userProfile = GetUserProfileByPropertyOrThrow(upManager, "WorkEmail", text3);
					empty = GetProfileAccountNameOrThrow(userProfile);
					ULS.SendTraceTag(1869524u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Found user profile '{0}' matching SMTP claim '{1}'", empty, text3);
					AddEncodedIdentity(empty, dictionary2, string.Format(CultureInfo.InvariantCulture, "{0}={1}", new object[2] { "smtp", text3 }));
				}
				else if (SPClaimTypes.Equals(identityClaim.ClaimType, SPClaimTypes.UserPrincipalName) || SPClaimTypes.Equals(identityClaim.ClaimType, "upn"))
				{
					text4 = identityClaim.Value;
					ULS.SendTraceTag(1869525u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Looking up user profile by UPN claim '{0}'", text4);
					userProfile = GetUserProfileByPropertyOrThrow(upManager, "SPS-UserPrincipalName", text4);
					empty = GetProfileAccountNameOrThrow(userProfile);
					ULS.SendTraceTag(1869526u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Found user profile '{0}' matching UPN claim '{1}'", empty, text4);
					AddEncodedIdentity(empty, dictionary2, string.Format(CultureInfo.InvariantCulture, "{0}={1}", new object[2] { "upn", text4 }));
				}
				else if (SPClaimTypes.Equals(identityClaim.ClaimType, SPClaimTypes.SIP) || SPClaimTypes.Equals(identityClaim.ClaimType, "sip"))
				{
					text5 = identityClaim.Value;
					ULS.SendTraceTag(1869527u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Looking up user profile by SIP claim '{0}'", text5);
					userProfile = GetUserProfileByPropertyOrThrow(upManager, "SPS-SipAddress", text5);
					empty = GetProfileAccountNameOrThrow(userProfile);
					ULS.SendTraceTag(1869528u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Found user profile '{0}' matching SIP claim '{1}'", empty, text5);
					AddEncodedIdentity(empty, dictionary2, string.Format(CultureInfo.InvariantCulture, "{0}={1}", new object[2] { "sip", text5 }));
				}
				else if (SPClaimTypes.Equals(identityClaim.ClaimType, SPClaimTypes.NameIdIssuer) || SPClaimTypes.Equals(identityClaim.ClaimType, SPClaimTypes.IdentityProvider) || SPClaimTypes.Equals(identityClaim.ClaimType, "nii"))
				{
					text7 = identityClaim.Value;
					if (!string.IsNullOrWhiteSpace(text6))
					{
						userProfile = SearchUsingNameIdOrThrow(upManager, text6, text7);
						empty = GetProfileAccountNameOrThrow(userProfile);
						ULS.SendTraceTag(1951680u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Found user profile '{0}' matching NameId claim '{1}' and NameIdIssuer claim '{2}'", empty, text6, text7);
						AddEncodedIdentity(empty, dictionary2, string.Format(CultureInfo.InvariantCulture, "{0}={1},{2}={3}", "nameid", text6, "nii", text7));
					}
				}
				else if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthzenOAuthOnPremAcceptEvoTokenSID) && SPClaimTypes.Equals(identityClaim.ClaimType, "onprem_sid"))
				{
					empty2 = identityClaim.Value;
					userProfile = SearchUsingSIDOrThrow(upManager, empty2);
					empty = GetProfileAccountNameOrThrow(userProfile);
					ULS.SendTraceTag(8390366u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Found user profile '{0}' matching onprem_sid claim '{1}'", empty, empty2);
					AddEncodedIdentity(empty, dictionary2, string.Format(CultureInfo.InvariantCulture, "{0}={1}", new object[2] { "onprem_sid", empty2 }));
				}
			}
			catch (Microsoft.Office.Server.Security.PropertyEmptyException ex)
			{
				if (!dictionary.ContainsKey(identityClaim.ClaimType))
				{
					dictionary.Add(identityClaim.ClaimType, new List<string>());
				}
				dictionary[identityClaim.ClaimType].Add(identityClaim.Value);
				ULS.SendTraceTag(1951681u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "'{0}' is empty or not of the expected type ", ex.QueryPropertyName);
			}
			catch (UserNotFoundException)
			{
			}
			catch (Exception ex3)
			{
				string text8 = "Error trying to search in the UPA";
				object[] data3 = new object[2]
				{
					text8,
					ex3.ToString()
				};
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6133000u), "GetSingleUserProfileFromClaimsList: " + text8 + ".  Exception: " + ex3.ToString());
				ULS.SendTraceTag(1156247u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}. The exception message is '{1}'", data3);
				throw new InvalidOperationException(ex3.Message, ex3);
			}
		}
		if (1 == dictionary2.Count)
		{
			result = userProfile;
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
			{
				string output = GenerateLogString(dictionary2, text3, text4, text5, text6, text7);
				ULS.SendTraceTag(2409356u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, output);
			}
		}
		else
		{
			string text9 = GenerateLogString(dictionary2, text3, text4, text5, text6, text7);
			ULS.SendTraceTag(1156251u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text9);
			if (dictionary2.Count == 0)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6133001u), "GetSingleUserProfileFromClaimsList: Couldn't get a user.  Message: " + text9);
				throw new Microsoft.Office.Server.Security.UserProfileNoUserFoundException();
			}
			if (1 < dictionary2.Count)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6133002u), "GetSingleUserProfileFromClaimsList: Got more than 1 user.  Message: " + text9);
				throw new Microsoft.Office.Server.Security.UserProfileIdentityClaimsMappedToMultipleUsersException();
			}
		}
		if (dictionary.Count > 0)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133003u), "GetSingleUserProfileFromClaimsList: We failed to match users on some properties");
		}
		else
		{
			sPReliabilityMonitor.Success();
		}
		return result;
	}

	private static string GenerateLogString(Dictionary<string, List<string>> encodedSPIdentityList, string smtp, string upn, string sip, string nameid, string nameidIssuer)
	{
		StringBuilder stringBuilder = new StringBuilder(string.Empty, 500);
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "Identity claims mapped to '{0}' user profiles. Claims: [nameid: '{1}', nii: '{2}', upn: '{3}', smtp: '{4}', sip: '{5}'], User Profiles:", encodedSPIdentityList.Count, nameid, nameidIssuer, upn, smtp, sip);
		foreach (KeyValuePair<string, List<string>> encodedSPIdentity in encodedSPIdentityList)
		{
			stringBuilder.Append(" [Profile: '").Append(encodedSPIdentity.Key).Append("', matchingCriteria:");
			foreach (string item in encodedSPIdentity.Value)
			{
				stringBuilder.Append(" '").Append(item).Append("'");
			}
			stringBuilder.Append("]");
		}
		return stringBuilder.ToString();
	}

	private static UserProfile GetUserProfileByPropertyOrThrow(UserProfileManager upManager, string propertyName, object propertyValue)
	{
		try
		{
			return upManager.GetUserProfileByPropertyValue(propertyName, propertyValue);
		}
		catch (UserNotFoundException)
		{
			ULS.SendTraceTag(1951682u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Couldn't find a user using property '{0}' of value '{1}'", propertyName, propertyValue);
			throw;
		}
	}

	private static string GetProfileAccountNameOrThrow(UserProfile profile)
	{
		ProfileValueCollectionBase profileValueCollection = profile.GetProfileValueCollection("AccountName");
		if (profileValueCollection == null || profileValueCollection.Value == null || string.IsNullOrWhiteSpace(profileValueCollection.Value as string))
		{
			throw new Microsoft.Office.Server.Security.PropertyEmptyException("AccountName");
		}
		return (string)profileValueCollection.Value;
	}

	private static UserProfile SearchUsingNameIdOrThrow(UserProfileManager upManager, string nameId, string nameIdIssuer)
	{
		if (upManager == null)
		{
			throw new ArgumentNullException("upManager");
		}
		if (string.IsNullOrWhiteSpace(nameId))
		{
			throw new ArgumentNullException("nameId");
		}
		if (string.IsNullOrWhiteSpace(nameIdIssuer))
		{
			throw new ArgumentNullException("nameIdIssuer");
		}
		ULS.SendTraceTag(1951683u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Creating encoded sid for nameid '{0}' and nameidissuer '{1}'", nameId, nameIdIssuer);
		string identityProviderType = SPIdentityProviders.GetIdentityProviderType(nameIdIssuer);
		ULS.SendTraceTag(3526862u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Extracted identity provider type '{0}' from nameIdIssuer '{1}'", identityProviderType, nameIdIssuer);
		SPOriginalIssuerType originalIssuerTypeForIdentityProviderType = GetOriginalIssuerTypeForIdentityProviderType(identityProviderType);
		ULSTraceLevel level = ULSTraceLevel.Verbose;
		if (originalIssuerTypeForIdentityProviderType == SPOriginalIssuerType.Unknown)
		{
			level = ULSTraceLevel.Unexpected;
		}
		ULS.SendTraceTag(3526863u, ULSCat.msoulscat_SPS_UserProfiles, level, "Mapped identity provider type '{0}' to originalIssuer '{1}' for nameIdIssuer '{2}'", identityProviderType, originalIssuerTypeForIdentityProviderType, nameIdIssuer);
		byte[] array;
		if (originalIssuerTypeForIdentityProviderType == SPOriginalIssuerType.Windows)
		{
			try
			{
				SecurityIdentifier securityIdentifier = new SecurityIdentifier(nameId);
				array = new byte[securityIdentifier.BinaryLength];
				securityIdentifier.GetBinaryForm(array, 0);
				ULS.SendTraceTag(2097366u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Looking up user profile by nameid claim '{0}' after translating to SecurityIdentifier", nameId);
			}
			catch (ArgumentException ex)
			{
				string text = "Error converting nameId to SecurityIdentifier. This means caller is sending old format NameId (UPN value). This is not how O15 will ship.";
				object[] data = new object[2]
				{
					text,
					ex.ToString()
				};
				ULS.SendTraceTag(2097367u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}. The exception message is '{1}'", data);
				throw new UserNotFoundException(ex.ToString(), ex);
			}
		}
		else
		{
			string issuerIdentifier = SPOriginalIssuers.GetIssuerIdentifier(nameIdIssuer);
			ULS.SendTraceTag(1951684u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.VerboseEx, "OriginalIssuerType '{0}' and OriginalIssuerIdentifier '{1}'", originalIssuerTypeForIdentityProviderType.ToString(), issuerIdentifier.ToString());
			string text2 = SPClaimProviderManager.EncodeProviderUserKey(originalIssuerTypeForIdentityProviderType, issuerIdentifier, nameId);
			if (string.IsNullOrWhiteSpace(text2))
			{
				ULS.SendTraceTag(2097368u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPClaimProviderManager.EncodeProviderUserKey returned empty for nameId '{0}'", nameId);
				throw new UserNotFoundException("");
			}
			array = Encoding.UTF8.GetBytes(text2);
			ULS.SendTraceTag(1951685u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Looking up user profile by nameid claim '{0}'", text2);
		}
		return GetUserProfileByPropertyOrThrow(upManager, "SID", array);
	}

	private static UserProfile SearchUsingSIDOrThrow(UserProfileManager upManager, string onpremSid)
	{
		if (upManager == null)
		{
			ULS.SendTraceTag(8390367u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "The upManager is null.");
			throw new ArgumentNullException("upManager");
		}
		if (string.IsNullOrWhiteSpace(onpremSid))
		{
			ULS.SendTraceTag(8390368u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "The onpremSid is null.");
			throw new ArgumentNullException("onpremSid");
		}
		SPClaim sPClaim = SPClaimUserKeyUtility.BuildUserKeyClaimFromClaimValue(SPClaimsOperationContext.Current.Uri, onpremSid, supportWindows: true, VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthzenOnPremCommonConsentForFormsAuthType), VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthzenOnPremCommonConsentForTrustedAuthType));
		SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
		byte[] array = null;
		if (SPOriginalIssuerType.Windows == issuerType)
		{
			try
			{
				ULS.SendTraceTag(8390369u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Using Windows Claims Authentication Provider.");
				SecurityIdentifier securityIdentifier = new SecurityIdentifier(sPClaim.Value);
				array = new byte[securityIdentifier.BinaryLength];
				securityIdentifier.GetBinaryForm(array, 0);
				ULS.SendTraceTag(8390370u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Looking up user profile by SID. SIDValue: '{0}'.", sPClaim.Value);
			}
			catch (ArgumentException ex)
			{
				string text = "Error converting onprem_sid to SecurityIdentifier. This means caller is sending old format onprem_sid (UPN value). This is not how O15 will ship.";
				object[] data = new object[2]
				{
					text,
					ex.ToString()
				};
				ULS.SendTraceTag(8390371u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}. The exception message is '{1}'", data);
				throw new UserNotFoundException(ex.ToString(), ex);
			}
		}
		else
		{
			ULS.SendTraceTag(8390400u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Using Form or Trusted Claims Authentication Provider.");
			string userKeyStringFromUserKeyClaim = SPClaimUserKeyUtility.GetUserKeyStringFromUserKeyClaim(sPClaim);
			array = Encoding.UTF8.GetBytes(userKeyStringFromUserKeyClaim);
			ULS.SendTraceTag(8390401u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Looking up user profile by SID. SIDValue: '{0}'.", userKeyStringFromUserKeyClaim);
		}
		return GetUserProfileByPropertyOrThrow(upManager, "SID", array);
	}

	private static void AddEncodedIdentity(string encodedIdentity, Dictionary<string, List<string>> encodedSPIdentityList, string searchCriteria)
	{
		if (encodedSPIdentityList == null)
		{
			ULS.SendTraceTag(2409357u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SPClaimProviderManager.AddEncodedIdentity EncodedIdentity is null. Search {0}", searchCriteria);
			throw new ArgumentNullException("encodedSPIdentityList");
		}
		if (string.IsNullOrWhiteSpace(encodedIdentity))
		{
			ULS.SendTraceTag(2409358u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SPClaimProviderManager.AddEncodedIdentity EncodedIdentity is empty. Search {0}", searchCriteria);
			throw new ArgumentException(null, "encodedIdentity");
		}
		if (encodedSPIdentityList == null)
		{
			ULS.SendTraceTag(2409359u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SPClaimProviderManager.AddEncodedIdentity encodedSPIdentityList is null. Search {0}", searchCriteria);
			throw new ArgumentNullException("encodedSPIdentityList");
		}
		if (!encodedSPIdentityList.TryGetValue(encodedIdentity, out var value))
		{
			List<string> list = (encodedSPIdentityList[encodedIdentity] = new List<string>());
			value = list;
		}
		value.Add(searchCriteria);
	}

	private static SPOriginalIssuerType GetOriginalIssuerTypeForIdentityProviderType(string identityProviderType)
	{
		if (string.IsNullOrEmpty(identityProviderType))
		{
			throw new ArgumentNullException("identityProviderType");
		}
		if (string.Equals(identityProviderType, SPIdentityProviderTypes.Windows, StringComparison.OrdinalIgnoreCase))
		{
			ULS.SendTraceTag(3526864u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.VerboseEx, "Mapped identity provider '{0}' to Original issuer '{1}'.", identityProviderType, SPOriginalIssuerType.Windows.ToString());
			return SPOriginalIssuerType.Windows;
		}
		if (string.Equals(identityProviderType, SPIdentityProviderTypes.Forms, StringComparison.OrdinalIgnoreCase))
		{
			ULS.SendTraceTag(3526865u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.VerboseEx, "Mapped identity provider '{0}' to Original issuer '{1}'.", identityProviderType, SPOriginalIssuerType.Forms.ToString());
			return SPOriginalIssuerType.Forms;
		}
		if (string.Equals(identityProviderType, SPIdentityProviderTypes.Trusted, StringComparison.OrdinalIgnoreCase))
		{
			ULS.SendTraceTag(3526866u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.VerboseEx, "Mapped identity provider '{0}' to Original issuer '{1}'.", identityProviderType, SPOriginalIssuerType.TrustedProvider.ToString());
			return SPOriginalIssuerType.TrustedProvider;
		}
		ULS.SendTraceTag(3526867u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Couldn't map '{0}' to a valid identity provider type.", identityProviderType);
		throw new ArgumentException(null, "identityProviderType");
	}
}
