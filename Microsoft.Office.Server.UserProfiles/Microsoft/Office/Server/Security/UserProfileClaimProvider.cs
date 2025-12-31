using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Security;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class UserProfileClaimProvider : SPClaimProvider
{
	private const string ClaimProviderName = "User Profile Claim Provider";

	private const string AuthenticatedUsersGroupSid = "S-1-5-11";

	private const string EveryoneGroupSid = "S-1-1-0";

	private static string SecurityGroupClaimType => "http://schemas.microsoft.com/ws/2008/06/identity/claims/groupsid";

	private static string SecurityGroupClaimValueType => "http://www.w3.org/2001/XMLSchema#string";

	private static string PrimarySidClaimType => "http://schemas.microsoft.com/ws/2008/06/identity/claims/primarysid";

	private static string PrimarySidClaimValueType => "http://www.w3.org/2001/XMLSchema#string";

	private static string UpnClaimType => "http://schemas.xmlsoap.org/ws/2005/05/identity/claims/upn";

	private static string UpnClaimValueType => "http://www.w3.org/2001/XMLSchema#string";

	public override string Name => UserProfileClaimProviderName;

	internal static string UserProfileClaimProviderName => "User Profile Claim Provider";

	public override bool SupportsEntityInformation => true;

	public override bool SupportsHierarchy => false;

	public override bool SupportsResolve => false;

	public override bool SupportsSearch => false;

	public UserProfileClaimProvider(string displayName)
		: base(displayName)
	{
	}

	protected override void FillDefaultLocalizedDisplayName(CultureInfo culture, out string localizedName)
	{
		if (culture == null)
		{
			throw new ArgumentNullException("culture");
		}
		localizedName = StringResourceManager.GetStringWithCultureInfo(LocStringId.UserProfileClaimProviderDisplayName.ToString(), culture);
	}

	protected override void FillClaimsForEntity(Uri context, SPClaim entity, SPClaimProviderContext claimProviderContext, List<SPClaim> claims)
	{
		if (entity == null)
		{
			string text = "Parameter entity inside FillClaimsForEntity is null.";
			object[] data = new object[1] { text };
			ULS.SendTraceTag(1156174u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data);
			throw new ArgumentNullException("entity");
		}
		if (claimProviderContext == null)
		{
			string text2 = "Parameter entityContext inside FillClaimsForEntity is null.";
			object[] data2 = new object[1] { text2 };
			ULS.SendTraceTag(1156175u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data2);
			throw new ArgumentNullException("claimProviderContext");
		}
		if (claims == null)
		{
			string text3 = "Parameter claims inside FillClaimsForEntity is null.";
			object[] data3 = new object[1] { text3 };
			ULS.SendTraceTag(1156176u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data3);
			throw new ArgumentNullException("claims");
		}
		if (IsWindowsAugmentationNeeded(entity, claimProviderContext))
		{
			ULS.SendTraceTag(1156177u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Profile Store Claim Provider: Will begin desired augmentation.");
			TryBlock tryBlock = delegate
			{
				using (new SPMonitoredScope("overloaded FillClaimsForEntity() in " + base.DisplayName + " (" + Name + ")"))
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						SPServiceContext sPServiceContext = null;
						using (new SPMonitoredScope("Inside FillClaimsForEntity(). Getting service Context."))
						{
							sPServiceContext = Microsoft.Office.Server.Security.UserProfileHelpers.GetServiceContextFromUri(context);
						}
						if (sPServiceContext != null)
						{
							SPClaimProviderManager local = SPClaimProviderManager.Local;
							string userIdentifierEncodedClaim = local.GetUserIdentifierEncodedClaim(entity.Value);
							string text4 = "";
							try
							{
								UserProfileManager userProfileManager = new UserProfileManager(sPServiceContext);
								UserProfile userProfile = userProfileManager.GetUserProfile(userIdentifierEncodedClaim);
								text4 = userProfile.AccountName;
								claims.Add(new SPClaim(PrimarySidClaimType, Microsoft.Office.Server.UserProfiles.Helpers.ConvertSidToString(userProfile.SID(), isWindowsAccount: true), PrimarySidClaimValueType, SPIdentityProviderTypes.Windows));
								string value = (string)userProfile.GetProfileValueCollection("SPS-UserPrincipalName").Value;
								if (!string.IsNullOrWhiteSpace(value))
								{
									claims.Add(CreateClaim(UpnClaimType, value, UpnClaimValueType));
								}
								Membership[] items = userProfile.Memberships.GetItems();
								Membership[] array = items;
								foreach (Membership membership in array)
								{
									MemberGroup membershipGroup = membership.MembershipGroup;
									if (membershipGroup.IsSecurityGroup)
									{
										claims.Add(new SPClaim(SecurityGroupClaimType, Microsoft.Office.Server.UserProfiles.Helpers.ConvertSidToString(membershipGroup.SID(), isWindowsAccount: true), SecurityGroupClaimValueType, SPIdentityProviderTypes.Windows));
									}
								}
								return;
							}
							catch (SPException ex)
							{
								string text5 = "Couldn't add desired claims to the SAML token";
								ULS.SendTraceTag(1156178u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}. The exception message is '{1}' for ClaimValue {2} and AccountName {3}", text5, ex.Message, userIdentifierEncodedClaim, text4);
								return;
							}
							catch (UserProfileException ex2)
							{
								string text6 = "Couldn't add desired claims to the SAML token";
								ULS.SendTraceTag(1156179u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}. Exception {1} is thrown for ClaimValue {2} and AccountName {3}", text6, ex2.Message, userIdentifierEncodedClaim, text4);
								return;
							}
						}
						string text7 = "Service Context is null.";
						ULS.SendTraceTag(1156180u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}.", text7);
					});
					AugmentKnownGroupSidsForWindows(claims);
				}
			};
			string errorString = "Desired claims couldn't be added to the SAML token.";
			CatchBlock catchBlock = delegate(Exception e)
			{
				object[] data4 = new object[2] { errorString, e.Message };
				ULS.SendTraceTag(1156182u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}. Exception {1} has occured. ", data4);
			};
			ULS.SendWatsonOnExceptionTag(1156183u, ULSCat.msoulscat_SPS_UserProfiles, errorString, fRethrowException: false, tryBlock, catchBlock, null);
		}
		else
		{
			ULS.SendTraceTag(1156184u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Profile Store Claim Provider: Entity does not need Windows augmentation.");
		}
	}

	private static void AugmentKnownGroupSidsForWindows(List<SPClaim> claims)
	{
		claims.Add(new SPClaim(SecurityGroupClaimType, "S-1-5-11", SecurityGroupClaimValueType, SPIdentityProviderTypes.Windows));
		claims.Add(new SPClaim(SecurityGroupClaimType, "S-1-1-0", SecurityGroupClaimValueType, SPIdentityProviderTypes.Windows));
	}

	private static bool IsWindowsAugmentationNeeded(SPClaim entity, SPClaimProviderContext claimProviderContext)
	{
		if (entity == null)
		{
			string text = "Parameter entity inside IsAugmentationNeeded is null.";
			object[] data = new object[1] { text };
			ULS.SendTraceTag(1156185u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data);
			throw new ArgumentNullException("entity");
		}
		if (claimProviderContext == null)
		{
			string text2 = "Parameter claimProviderContext inside IsAugmentationNeeded is null.";
			object[] data2 = new object[1] { text2 };
			ULS.SendTraceTag(1156186u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data2);
			throw new ArgumentNullException("claimProviderContext");
		}
		bool result = false;
		try
		{
			string originalIssuer = SPClaimProviderManager.Local.DecodeClaimFromFormsSuffix(entity.Value).OriginalIssuer;
			if (originalIssuer.Equals(SPIdentityProviderTypes.Windows, StringComparison.OrdinalIgnoreCase) && !claimProviderContext.IsFullWindowsToken)
			{
				result = true;
			}
		}
		catch (ArgumentException ex)
		{
			string text3 = "Could not decode an original issuer from the entity; will skip SID augmentation";
			object[] data3 = new object[2] { text3, ex.Message };
			ULS.SendTraceTag(1156187u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}. The exception message is '{1}'", data3);
		}
		return result;
	}

	protected override void FillClaimsForEntity(Uri context, SPClaim entity, List<SPClaim> claims)
	{
	}

	protected override void FillClaimTypes(List<string> claimTypes)
	{
		if (claimTypes == null)
		{
			string text = "Parameter claimsTypes inside FillClaimTypes is null.";
			object[] data = new object[1] { text };
			ULS.SendTraceTag(1156189u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data);
			throw new ArgumentNullException("claimTypes");
		}
		TryBlock tryBlock = delegate
		{
			claimTypes.Add(SecurityGroupClaimType);
			claimTypes.Add(PrimarySidClaimType);
			claimTypes.Add(UpnClaimType);
		};
		string errorString = "The claim yypes couldn't be added to the claim Types list";
		CatchBlock catchBlock = delegate(Exception e)
		{
			object[] data2 = new object[2] { errorString, e.Message };
			ULS.SendTraceTag(1156191u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}. Exception {1} has occured.", data2);
		};
		ULS.SendWatsonOnExceptionTag(1156192u, ULSCat.msoulscat_SPS_UserProfiles, errorString, fRethrowException: true, tryBlock, catchBlock, null);
	}

	protected override void FillClaimValueTypes(List<string> claimValueTypes)
	{
		if (claimValueTypes == null)
		{
			string text = "Parameter claimValueTypes inside FillClaimValueTypes is null.";
			object[] data = new object[1] { text };
			ULS.SendTraceTag(1156194u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data);
			throw new ArgumentNullException("claimValueTypes");
		}
		TryBlock tryBlock = delegate
		{
			claimValueTypes.Add(SecurityGroupClaimValueType);
		};
		string errorString = "Couldn't add the claim value type to the claimvaluetypes list";
		CatchBlock catchBlock = delegate(Exception e)
		{
			object[] data2 = new object[2] { errorString, e.Message };
			ULS.SendTraceTag(1156224u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}. Exception {1} has occured.", data2);
		};
		ULS.SendWatsonOnExceptionTag(1156225u, ULSCat.msoulscat_SPS_UserProfiles, errorString, fRethrowException: true, tryBlock, catchBlock, null);
	}

	protected override void FillEntityTypes(List<string> entityTypes)
	{
		throw new NotImplementedException();
	}

	protected override void FillHierarchy(Uri context, string[] entityTypes, string hierarchyNodeID, int numberOfLevels, SPProviderHierarchyTree hierarchy)
	{
		throw new NotImplementedException();
	}

	protected override void FillResolve(Uri context, string[] entityTypes, SPClaim resolveInput, List<PickerEntity> resolved)
	{
		throw new NotImplementedException();
	}

	protected override void FillResolve(Uri context, string[] entityTypes, string resolveInput, List<PickerEntity> resolved)
	{
		throw new NotImplementedException();
	}

	protected override void FillSchema(SPProviderSchema schema)
	{
		throw new NotImplementedException();
	}

	protected override void FillSearch(Uri context, string[] entityTypes, string searchPattern, string hierarchyNodeID, int maxCount, SPProviderHierarchyTree searchTree)
	{
		throw new NotImplementedException();
	}
}
