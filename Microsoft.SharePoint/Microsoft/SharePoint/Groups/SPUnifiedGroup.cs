using System;
using System.Globalization;
using Microsoft.Office.Server.Directory;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Groups;

public sealed class SPUnifiedGroup
{
	private Group m_group;

	internal string DisplayName
	{
		get
		{
			string result = string.Empty;
			if (m_group.GetProperty(DirectoryObject.BuiltInSchema.Properties.DisplayName).IsInitialized && m_group.DisplayName != null)
			{
				result = m_group.DisplayName;
			}
			return result;
		}
	}

	internal Guid Id => m_group.Id;

	internal SPUnifiedGroup(Group unifiedGroup)
	{
		if (unifiedGroup == null)
		{
			throw new ArgumentNullException("unifiedGroup");
		}
		m_group = unifiedGroup;
	}

	internal PickerEntity GetPickerEntityForLink(UserToGroupLinkType linkType)
	{
		FederatedDirectoryClaimProvider federatedDirectoryClaimProvider = GetFederatedDirectoryClaimProvider();
		if (federatedDirectoryClaimProvider == null)
		{
			ULS.SendTraceTag(5871059u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Federated Directory claim provider instance is not available. Group ID: {0}", m_group.Id);
			return null;
		}
		using (new SPMonitoredScope("SPUnifiedGroup.GetPickerEntityForLink: Accessing FD group properties.", TraceSeverity.Medium))
		{
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.ProviderName = federatedDirectoryClaimProvider.Name;
			pickerEntity.ProviderDisplayName = federatedDirectoryClaimProvider.GetLocalizedDisplayName();
			pickerEntity.EntityGroupName = SPResource.GetString(CultureInfo.CurrentUICulture, "ClaimProvider_EntityGroupDisplayName_SecurityGroup");
			pickerEntity.EntityType = FederatedDirectoryClaimProvider.UnifiedGroupEntityType;
			pickerEntity.IsResolved = true;
			try
			{
				pickerEntity.Claim = GetClaim(m_group.Id, linkType);
				if (pickerEntity.Claim == null)
				{
					ULS.SendTraceTag(5871060u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Unified group claim is null. Group ID: {0}", m_group.Id);
					return null;
				}
				bool isInitialized = m_group.GetProperty(DirectoryObject.BuiltInSchema.Properties.DisplayName).IsInitialized;
				if (!isInitialized || string.IsNullOrEmpty(m_group.DisplayName))
				{
					ULS.SendTraceTag(5871061u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.High, "Unified group display name is unitialized, null, or empty. Cannot create picker entity. Group ID: {0} Initialized: {1} DisplayName: {2}", m_group.Id, isInitialized, (m_group.DisplayName == null) ? "Null" : "Empty");
					return null;
				}
				string displayName = m_group.DisplayName;
				pickerEntity.Description = m_group.Description ?? displayName;
				pickerEntity.DisplayText = displayName;
				pickerEntity.EntityData[PeopleEditorEntityDataKeys.DisplayName] = displayName;
				string value = null;
				if (m_group.Properties != null && m_group.GetProperty(DirectoryObject.BuiltInSchema.Properties.Mail).IsInitialized)
				{
					value = m_group.Mail;
				}
				if (string.IsNullOrEmpty(value))
				{
					ULS.SendTraceTag(5871062u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Modern group is missing email address property. Group ID: {0} Email property name: {1}", m_group.Id, DirectoryObject.BuiltInSchema.Properties.Mail);
					pickerEntity.EntityData[PeopleEditorEntityDataKeys.Email] = string.Empty;
				}
				else
				{
					pickerEntity.EntityData[PeopleEditorEntityDataKeys.Email] = value;
				}
			}
			catch (Exception ex)
			{
				string text = string.Format(CultureInfo.InvariantCulture, "Federated directory failed when accessing group properties. GroupId: {0} Exception: {1}", new object[2]
				{
					m_group.Id,
					ex.ToString()
				});
				if (FederatedDirectoryUtilities.ErrorHandling.ShouldExceptionCauseEvent(ex))
				{
					ULS.SendMappedEventTag(5871063u, ULSEvent.eventAuthentication_FederatedDirectoryOperationFailed, FederatedDirectoryUtilities.AppendCorrelationId(text));
				}
				else
				{
					ULS.SendTraceTag(6169924u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, text);
				}
				pickerEntity = null;
			}
			return pickerEntity;
		}
	}

	internal static bool IsUnifiedGroup(PickerEntity entity)
	{
		if (entity == null)
		{
			ULS.SendTraceTag(6334337u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsUnifiedGroup: Supplied picker entity was null. Throwing exception.");
			throw new ArgumentNullException("entity");
		}
		bool result = false;
		if (entity.Claim == null)
		{
			ULS.SendTraceTag(6334338u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsUnifiedGroup: Supplied picker entity claim was null.");
		}
		else
		{
			result = FederatedDirectoryClaimProvider.IsClaimResolvable(entity.Claim);
			ULS.SendTraceTag(6334339u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "IsUnifiedGroup: Checked if the supplied entity was a unified group. Picker entity claim: '{0}' Unified group: '{1}'.", entity.Claim.ToString(full: true), result.ToString(CultureInfo.InvariantCulture));
		}
		return result;
	}

	internal static bool IsUnifiedGroup(SPPrincipal principal)
	{
		if (principal == null)
		{
			ULS.SendTraceTag(6334340u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsUnifiedGroup: Supplied SPPrincipal was null. Throwing exception.");
			throw new ArgumentNullException("principal");
		}
		bool result = false;
		if (string.IsNullOrEmpty(principal.LoginName))
		{
			ULS.SendTraceTag(6334341u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsUnifiedGroup: Supplied SPPrincipal login name was null or empty. LoginName: '{0}'.", principal.LoginName ?? "Null");
		}
		else
		{
			try
			{
				SPClaim sPClaim = SPClaimEncodingManager.DecodeClaim(principal.LoginName);
				if (sPClaim == null)
				{
					ULS.SendTraceTag(6334342u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsUnifiedGroup: SPClaimEncodingManager.DecodeClaim returned a null claim. Will return false. SPPrincipal login name: '{0}'.", principal.LoginName);
				}
				else
				{
					result = FederatedDirectoryClaimProvider.IsClaimResolvable(sPClaim);
					ULS.SendTraceTag(6334343u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "IsUnifiedGroup: Checked if the supplied SPPrincipal was a unified group. SPPrincipal login name: '{0}' Claim: '{1}' Unified group: '{2}'.", principal.LoginName, sPClaim.ToString(full: true), result.ToString(CultureInfo.InvariantCulture));
				}
			}
			catch (Exception ex)
			{
				result = false;
				ULS.SendTraceTag(6334344u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsUnifiedGroup: Caught exception decoding claim. Will return false. SPPrincipal login name: '{0}' Exception: '{1}'.", principal.LoginName, ex.ToString());
			}
		}
		return result;
	}

	internal static bool SetSPSitePermissions(SPSite site, string everyonePrincipalLoginName, UnifiedGroupVisibilityType visibilityType, Guid groupId, string groupEmail, string groupDisplayName, string groupNotes = "")
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (string.IsNullOrEmpty(everyonePrincipalLoginName))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "StringNullOrEmptyMessage", "everyonePrincipalLoginName"), "everyonePrincipalLoginName");
		}
		if (groupId == Guid.Empty)
		{
			ULS.SendTraceTag(5871064u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "The supplied group ID was the empty GUID.");
		}
		if (string.IsNullOrEmpty(groupEmail))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "StringNullOrEmptyMessage", "groupEmail"), "groupEmail");
		}
		if (string.IsNullOrEmpty(groupDisplayName))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "StringNullOrEmptyMessage", "groupDisplayName"), "groupDisplayName");
		}
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb == null)
		{
			ULS.SendTraceTag(5871065u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPSite root web was null. Site URL: {0}", site.Url);
			return false;
		}
		rootWeb.CreateDefaultAssociatedGroups(null, null, rootWeb.Title);
		SPGroup associatedOwnerGroup = rootWeb.AssociatedOwnerGroup;
		SPGroup associatedMemberGroup = rootWeb.AssociatedMemberGroup;
		if (associatedOwnerGroup == null || associatedMemberGroup == null)
		{
			ULS.SendTraceTag(5871066u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "An SPSite built in group was null. Cannot complete the setup of the group site. Url: {0}. Owners: {1} Members: {2}", site.Url, (associatedOwnerGroup == null) ? "Null" : "Present", (associatedMemberGroup == null) ? "Null" : "Present");
			return false;
		}
		string groupLinkLoginName = GetGroupLinkLoginName(UserToGroupLinkType.Member, groupId);
		if (string.IsNullOrEmpty(groupLinkLoginName))
		{
			ULS.SendTraceTag(5871067u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Member login name was null or empty. Cannot complete the setup of the group site. Url: {0}. Login: {1}", site.Url, (groupLinkLoginName == null) ? "Null" : "Empty");
			return false;
		}
		associatedMemberGroup.Users.Add(groupLinkLoginName, groupEmail, groupDisplayName, groupNotes);
		string groupLinkLoginName2 = GetGroupLinkLoginName(UserToGroupLinkType.Owner, groupId);
		if (string.IsNullOrEmpty(groupLinkLoginName2))
		{
			ULS.SendTraceTag(5871068u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Owner login name was null or empty. Cannot complete the setup of the group site. Url: {0}. Login: {1}", site.Url, (groupLinkLoginName2 == null) ? "Null" : "Empty");
			return false;
		}
		associatedOwnerGroup.Users.Add(groupLinkLoginName2, groupEmail, groupDisplayName, groupNotes);
		SPUser byLoginNoThrow = associatedOwnerGroup.Users.GetByLoginNoThrow(groupLinkLoginName2);
		if (byLoginNoThrow == null)
		{
			ULS.SendTraceTag(5871069u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Could not get owner user although we just created it. Cannot complete the setup of the group site. Url: {0}. Login: {1}", site.Url, groupLinkLoginName2);
			return false;
		}
		byLoginNoThrow.IsHidden = true;
		byLoginNoThrow.Update();
		site.Owner = byLoginNoThrow;
		site.Owner.Email = groupEmail;
		ULS.SendTraceTag(6386122u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Assigning site collection owner. Url: {0}. Login: {1}. Email: {2}.", site.Url, byLoginNoThrow, groupEmail);
		SPUser sPUser = rootWeb.EnsureUser(everyonePrincipalLoginName);
		if (sPUser == null)
		{
			ULS.SendTraceTag(5871070u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The supplied 'everyone' principal login was not found in the group SPSite. Cannot complete the setup of the group site. Url: {0}. Everyone login: {1}", site.Url, everyonePrincipalLoginName);
			return false;
		}
		switch (visibilityType)
		{
		case UnifiedGroupVisibilityType.Private:
			rootWeb.RoleAssignments.Add(sPUser);
			break;
		case UnifiedGroupVisibilityType.Public:
			associatedMemberGroup.AddUser(sPUser);
			break;
		default:
			ULS.SendTraceTag(5871071u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Received an unexpected unified group visibility type. Don't know what rights to grant to the 'everyone' user. Url: {0}. Visibility type: {1} Everyone login: {2}", site.Url, visibilityType.ToString(), everyonePrincipalLoginName);
			return false;
		}
		return true;
	}

	internal static SPClaim GetClaim(Guid groupId, UserToGroupLinkType linkType)
	{
		string claimValue = GetClaimValue(groupId, linkType);
		if (string.IsNullOrEmpty(claimValue))
		{
			ULS.SendTraceTag(5871072u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPClaim value is null or empty. Returning a null SPClaim. GroupId: {0} Link type: {1} SPClaim value: {2}", groupId.ToString(), linkType.ToString(), (claimValue == null) ? "Null" : "Empty");
			return null;
		}
		return new SPClaim(FederatedDirectoryClaimProvider.UnifiedGroupClaimType, claimValue, FederatedDirectoryClaimProvider.UnifiedGroupClaimValueType, SPOriginalIssuers.Format(SPOriginalIssuerType.ClaimProvider, FederatedDirectoryClaimProvider.InternalName));
	}

	internal static bool TryParseClaim(SPClaim groupLinkClaim, out Guid groupId, out UserToGroupLinkType linkType)
	{
		groupId = Guid.Empty;
		linkType = UserToGroupLinkType.Member;
		try
		{
			if (groupLinkClaim == null)
			{
				ULS.SendTraceTag(5871073u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Supplied claim is null.");
				return false;
			}
			string issuerIdentifier = SPOriginalIssuers.GetIssuerIdentifier(groupLinkClaim.OriginalIssuer);
			if (groupLinkClaim.ClaimType != FederatedDirectoryClaimProvider.UnifiedGroupClaimType || !SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.ClaimProvider, groupLinkClaim.OriginalIssuer) || !string.Equals(issuerIdentifier, FederatedDirectoryClaimProvider.InternalName, StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(5871074u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Supplied claim has an unexpected type or original issuer. Claim: {0}", groupLinkClaim.ToString(full: true));
				return false;
			}
			if (string.IsNullOrEmpty(groupLinkClaim.Value))
			{
				ULS.SendTraceTag(5871075u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPClaim value is null or empty! Claim: '{0}' Value: {1}", groupLinkClaim.ToString(full: true), (groupLinkClaim.Value == null) ? "Null" : "Empty");
				return false;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5871104u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Caught exception parsing claim. Claim: {0} Exception: {1}", groupLinkClaim.ToString(full: true), ex.ToString());
			return false;
		}
		return TryParseClaim(groupLinkClaim.Value, out groupId, out linkType);
	}

	internal static bool TryParseClaim(string groupLinkClaimValue, out Guid groupId, out UserToGroupLinkType linkType)
	{
		groupId = Guid.Empty;
		linkType = UserToGroupLinkType.Member;
		try
		{
			if (string.IsNullOrEmpty(groupLinkClaimValue))
			{
				ULS.SendTraceTag(5871105u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Supplied claim value is null or empty. Claim value: {0}", (groupLinkClaimValue == null) ? "Null" : "Empty");
				return false;
			}
			if (!groupLinkClaimValue.Contains('_'.ToString()))
			{
				if (!Guid.TryParse(groupLinkClaimValue, out groupId))
				{
					ULS.SendTraceTag(5871106u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Unified group claim value is not a GUID so this claim does not represent a unified group link. Returning false. Claim: '{0}'", groupLinkClaimValue);
					return false;
				}
				linkType = UserToGroupLinkType.Member;
				ULS.SendTraceTag(5871107u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Successfully parsed group ID out of membership claim value. Claim: '{0}' Group ID: {1} Link Type: {2}", groupLinkClaimValue, groupId.ToString(), linkType.ToString());
				return true;
			}
			string[] array = groupLinkClaimValue.Split('_');
			if (array == null || array.Length != 2)
			{
				ULS.SendTraceTag(5871108u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Unified group claim tuple is malformed. Claim: '{0}'", groupLinkClaimValue);
				return false;
			}
			if (!Guid.TryParse(array[0], out groupId))
			{
				ULS.SendTraceTag(5871109u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Failed to parse GUID out of claim value tuple. Claim: '{0}'", groupLinkClaimValue);
				return false;
			}
			if (!Constants.ClaimValueToLinkTypeMap.ContainsKey(array[1]))
			{
				ULS.SendTraceTag(5871110u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Failed to parse link type out of claim value tuple. Claim: '{0}'", groupLinkClaimValue);
				return false;
			}
			linkType = Constants.ClaimValueToLinkTypeMap[array[1]];
			if (!Constants.LinkTypeToFederatedDirectoryLinkTypeMap.ContainsKey(linkType))
			{
				ULS.SendTraceTag(6333153u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "TryParseClaim: Output link type is not in the link type map. Returning false. Claim: '{0}' Group ID: {1} Link Type: {2}", groupLinkClaimValue, groupId.ToString(), linkType.ToString());
				return false;
			}
			ULS.SendTraceTag(5871111u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Successfully parsed group ID and link type out of claim value tuple. Claim: '{0}' Group ID: {1} Link Type: {2}", groupLinkClaimValue, groupId.ToString(), linkType.ToString());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5871112u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Caught exception parsing claim. Claim: {0} Exception: {1}", groupLinkClaimValue, ex.ToString());
			return false;
		}
		return true;
	}

	public static string GetGroupLinkLoginName(UserToGroupLinkType linkType, Guid groupId)
	{
		SPClaim claim = GetClaim(groupId, linkType);
		if (claim == null)
		{
			ULS.SendTraceTag(5871113u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Group claim was null. Group Id: {0} Link Type: {1}", groupId.ToString(), linkType.ToString());
			return null;
		}
		return SPClaimEncodingManager.EncodeClaim(claim);
	}

	private static string GetClaimValue(Guid groupId, UserToGroupLinkType linkType)
	{
		if (groupId == Guid.Empty)
		{
			ULS.SendTraceTag(5871114u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "Supplied group ID is the empty GUID. Link type: {0}", linkType.ToString());
		}
		string empty = string.Empty;
		if (linkType == UserToGroupLinkType.Member)
		{
			return groupId.ToString();
		}
		if (!Constants.LinkTypeToClaimValueMap.ContainsKey(linkType))
		{
			ULS.SendTraceTag(5871116u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Link type map does not contain an entry for the supplied link type. Link type: {0} Group Id: {1}", linkType.ToString(), groupId.ToString());
			return null;
		}
		return string.Format(CultureInfo.InvariantCulture, "{0}{1}{2}", new object[3]
		{
			groupId.ToString(),
			'_'.ToString(),
			Constants.LinkTypeToClaimValueMap[linkType]
		});
	}

	private static FederatedDirectoryClaimProvider GetFederatedDirectoryClaimProvider()
	{
		FederatedDirectoryClaimProvider federatedDirectoryClaimProvider = null;
		SPClaimProviderDefinition claimProvider = SPClaimProviderManager.Local.GetClaimProvider(FederatedDirectoryClaimProvider.InternalName);
		if (claimProvider == null || claimProvider.ClaimProvider == null)
		{
			ULS.SendTraceTag(5871117u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Federated Directory claim provider is not available.");
		}
		else
		{
			federatedDirectoryClaimProvider = claimProvider.ClaimProvider as FederatedDirectoryClaimProvider;
			if (federatedDirectoryClaimProvider == null)
			{
				ULS.SendTraceTag(5871119u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Federated Directory claim provider instance is not of the expected type. Type: {0}", claimProvider.ClaimProvider.GetType().ToString());
			}
		}
		return federatedDirectoryClaimProvider;
	}
}
