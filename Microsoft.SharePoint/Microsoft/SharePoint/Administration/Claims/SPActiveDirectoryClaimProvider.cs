using System;
using System.Collections.Generic;
using System.Globalization;
using System.IdentityModel.Claims;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Administration.Claims;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPActiveDirectoryClaimProvider : SPClaimProvider
{
	internal const string IgnoreContext = "SPActiveDirectoryClaimProviderIgnoreContext";

	private static object s_DisableEmailResolveLockOject = new object();

	private static bool s_DisableEmailResolveSet = false;

	private static bool s_WebAppDisableEmailResolveSet = false;

	private static bool s_DisableEmailResolve = false;

	private static string UserClaimType => SPClaimTypes.UserLogonName;

	private static string UserClaimValueType => "http://www.w3.org/2001/XMLSchema#string";

	private static string UserEntityType => SPClaimEntityTypes.User;

	internal static string EmailClaimType => System.IdentityModel.Claims.ClaimTypes.Email;

	internal static string EmailClaimValueType => "http://www.w3.org/2001/XMLSchema#string";

	internal static string DistributionListClaimType => "http://schemas.microsoft.com/ws/2008/06/identity/claims/groupsid";

	internal static string DistributionListClaimValueType => "http://www.w3.org/2001/XMLSchema#string";

	private static string DistributionListEntityType => SPClaimEntityTypes.DistributionList;

	internal static string SecurityGroupClaimType => "http://schemas.microsoft.com/ws/2008/06/identity/claims/groupsid";

	internal static string SecurityGroupClaimValueType => "http://www.w3.org/2001/XMLSchema#string";

	private static string SecurityGroupEntityType => SPClaimEntityTypes.SecurityGroup;

	public override string Name => SPClaimProviderNames.ActiveDirectory;

	public override bool SupportsEntityInformation => false;

	public override bool SupportsHierarchy => false;

	public override bool SupportsResolve => true;

	public override bool SupportsSearch => true;

	public SPActiveDirectoryClaimProvider(string displayName)
		: base(displayName)
	{
	}

	private static bool IsEmailResolveDisabled()
	{
		bool result = false;
		if (!s_DisableEmailResolveSet)
		{
			lock (s_DisableEmailResolveLockOject)
			{
				if (s_DisableEmailResolveSet)
				{
					result = s_DisableEmailResolve;
				}
				else if (s_DisableEmailResolveSet = SPClaimProvider.TryGetBooleanConfigurationSwitch(SPFarm.Local, "disable-active-directory-resolve", out s_DisableEmailResolve))
				{
					result = s_DisableEmailResolve;
				}
				else
				{
					ULS.SendTraceTag(9244883u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "The {0} property is not set at the farm level.", "disable-active-directory-resolve");
				}
			}
		}
		else
		{
			result = s_DisableEmailResolve;
		}
		return result;
	}

	internal static bool IsEmailResolveDisabled(SPWebApplication webApplication)
	{
		bool flag = false;
		bool flag2 = IsEmailResolveDisabled();
		bool value = false;
		if (null == webApplication)
		{
			ULS.SendTraceTag(9244884u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "IsEmailResolveDisabled: Did not recieve web application, deciding based on farm setting only.");
			return flag2;
		}
		s_WebAppDisableEmailResolveSet = SPClaimProvider.TryGetBooleanConfigurationSwitch(webApplication, "disable-active-directory-resolve", out value);
		if (s_WebAppDisableEmailResolveSet && value)
		{
			ULS.SendTraceTag(9244885u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Disabling email resolve for active directory based on SPWebapplication configuration. SPWebApplication: '{0}'", webApplication.Id);
			return true;
		}
		if (s_WebAppDisableEmailResolveSet && !value)
		{
			ULS.SendTraceTag(9244886u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Enabling email resolve for active directory based on SPWebapplication configuration. SPWebApplication: '{0}'", webApplication.Id);
			return false;
		}
		if (s_DisableEmailResolveSet && flag2)
		{
			ULS.SendTraceTag(9244887u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Disabling email resolve for active directory based on SPFarm configuration.");
			return true;
		}
		if (s_DisableEmailResolveSet && !flag2)
		{
			ULS.SendTraceTag(9244888u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Enabling email resolve for active directory based on SPFarm configuration.");
			return false;
		}
		ULS.SendTraceTag(9244889u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Defaulting to enabling email resolve for active directory due to lack of configuration on SPFarm and SPWebapplication. SPWebApplication: '{0}'", webApplication.Id);
		return false;
	}

	private static bool IsNT4StyleAccountName(string input)
	{
		bool result = false;
		if (string.IsNullOrEmpty(input))
		{
			result = false;
		}
		else
		{
			string[] array = input.Split('\\');
			if (2 == array.Length && 0 < array[0].Length && 0 < array[1].Length)
			{
				result = true;
			}
		}
		return result;
	}

	private static void GetSiteAndWebForContext(Uri context, out SPSite site, out SPWeb web)
	{
		site = null;
		web = null;
		if (!SPThreadContext.Items.Contains("SPActiveDirectoryClaimProviderIgnoreContext"))
		{
			bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
			try
			{
				SPSecurity.CatchAccessDeniedException = false;
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.FixForImpersonationIssue))
				{
					site = new SPSite(context.AbsoluteUri);
				}
				else
				{
					site = new SPSite(context.AbsoluteUri, SPUserToken.SystemAccount);
				}
				if (site != null)
				{
					web = site.OpenWeb();
				}
				if (!web.Exists)
				{
					web = null;
				}
				return;
			}
			catch
			{
				if (site != null)
				{
					site.Dispose();
					web = null;
				}
				return;
			}
			finally
			{
				SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
				ULS.SendTraceTag(4776130u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Using the SPWeb and SPSite. Uri: '{0}', SPSite: '{1}', SPWeb: '{2}'.", context, (site == null) ? Guid.Empty : site.ID, (web == null) ? Guid.Empty : web.ID);
			}
		}
		ULS.SendTraceTag(4776131u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Ingnoring the SPWeb context due to thread flag. Uri: '{0}'.", context);
	}

	private static bool AreClaimTypeAndPrincipalTypeCompatible(string claimType, SPPrincipalType pricipalType)
	{
		bool result = false;
		if ((SPClaimTypes.Equals(claimType, UserClaimType) || SPClaimTypes.Equals(claimType, EmailClaimType)) && (pricipalType & SPPrincipalType.User) == SPPrincipalType.User)
		{
			result = true;
		}
		else if (SPClaimTypes.Equals(claimType, DistributionListClaimType) && (pricipalType & SPPrincipalType.DistributionList) == SPPrincipalType.DistributionList)
		{
			result = true;
		}
		else if (SPClaimTypes.Equals(claimType, SecurityGroupClaimType) && (pricipalType & SPPrincipalType.SecurityGroup) == SPPrincipalType.SecurityGroup)
		{
			result = true;
		}
		return result;
	}

	private PickerEntity CreateUserPickerEntity(SPPrincipalInfo principal)
	{
		if (principal == null)
		{
			throw new ArgumentNullException("principal");
		}
		PickerEntity pickerEntity = CreatePickerEntity();
		PopulateUserPickerEntity(principal, pickerEntity);
		return pickerEntity;
	}

	internal static void PopulateUserPickerEntity(SPPrincipalInfo principal, PickerEntity entity)
	{
		if (principal == null)
		{
			throw new ArgumentNullException("principal");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		entity.Claim = CreateUserClaim(principal.LoginName);
		entity.EntityType = UserEntityType;
		entity.EntityGroupName = SPResource.GetString("ClaimProvider_EntityGroupDisplayName_User");
		entity.DisplayText = principal.DisplayName;
		entity.Description = principal.LoginName;
		entity.HierarchyIdentifier = principal.LoginName;
		entity.EntityData[PeopleEditorEntityDataKeys.JobTitle] = principal.JobTitle;
		entity.EntityData[PeopleEditorEntityDataKeys.Email] = principal.Email;
		entity.EntityData[PeopleEditorEntityDataKeys.SIPAddress] = principal.SIPAddress;
		entity.EntityData[PeopleEditorEntityDataKeys.Department] = principal.Department;
		entity.EntityData[PeopleEditorEntityDataKeys.MobilePhone] = principal.Mobile;
		entity.IsResolved = true;
	}

	private PickerEntity CreateDistributionListPickerEntity(SPPrincipalInfo principal)
	{
		if (principal == null)
		{
			throw new ArgumentNullException("principal");
		}
		PickerEntity pickerEntity = CreatePickerEntity();
		PopulateDistributionListPickerEntity(principal, pickerEntity);
		return pickerEntity;
	}

	internal static void PopulateDistributionListPickerEntity(SPPrincipalInfo principal, PickerEntity entity)
	{
		if (principal == null)
		{
			throw new ArgumentNullException("principal");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		entity.Claim = CreateDistributionListClaim(principal.SID);
		entity.EntityType = DistributionListEntityType;
		entity.EntityGroupName = SPResource.GetString("ClaimProvider_EntityGroupDisplayName_DistributionList");
		entity.DisplayText = principal.DisplayName;
		entity.Description = principal.LoginName;
		entity.EntityData[PeopleEditorEntityDataKeys.Email] = principal.Email;
		entity.IsResolved = true;
	}

	private PickerEntity CreateSecurityGroupPickerEntity(SPPrincipalInfo principal)
	{
		if (principal == null)
		{
			throw new ArgumentNullException("principal");
		}
		PickerEntity pickerEntity = CreatePickerEntity();
		PopulateSecurityGroupPickerEntity(principal, pickerEntity);
		return pickerEntity;
	}

	internal static void PopulateSecurityGroupPickerEntity(SPPrincipalInfo principal, PickerEntity entity)
	{
		if (principal == null)
		{
			throw new ArgumentNullException("principal");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		string text = principal.SID;
		if (string.IsNullOrEmpty(text))
		{
			text = new NTAccount(principal.LoginName).Translate(typeof(SecurityIdentifier)).Value;
		}
		entity.Claim = CreateSecurityGroupClaim(text);
		entity.EntityType = SecurityGroupEntityType;
		entity.EntityGroupName = SPResource.GetString("ClaimProvider_EntityGroupDisplayName_SecurityGroup");
		entity.DisplayText = principal.DisplayName;
		entity.Description = principal.LoginName;
		entity.EntityData[PeopleEditorEntityDataKeys.Email] = principal.Email;
		entity.IsResolved = true;
	}

	private PickerEntity CreatePickerEntity(SPPrincipalInfo principal)
	{
		if (principal == null)
		{
			throw new ArgumentNullException("principal");
		}
		PickerEntity result = null;
		if (principal.PrincipalType == SPPrincipalType.User)
		{
			result = CreateUserPickerEntity(principal);
		}
		else if (principal.PrincipalType == SPPrincipalType.DistributionList)
		{
			result = CreateDistributionListPickerEntity(principal);
		}
		else if (principal.PrincipalType == SPPrincipalType.SecurityGroup)
		{
			result = CreateSecurityGroupPickerEntity(principal);
		}
		else
		{
			ULS.SendTraceTag(1634481526u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "Unknown principal type '{0}'.", new object[1] { Enum.GetName(typeof(SPPrincipalType), principal.PrincipalType) }));
		}
		return result;
	}

	private static SPPrincipalType ConvertEntityTypeToPrincipalTypes(string entityType)
	{
		SPPrincipalType result = SPPrincipalType.None;
		if (entityType == null)
		{
			throw new ArgumentNullException("entityTypes");
		}
		if (SPClaimEntityTypes.Equals(UserEntityType, entityType))
		{
			result = SPPrincipalType.User;
		}
		else if (SPClaimEntityTypes.Equals(DistributionListEntityType, entityType))
		{
			result = SPPrincipalType.DistributionList;
		}
		else if (SPClaimEntityTypes.Equals(SecurityGroupEntityType, entityType))
		{
			result = SPPrincipalType.SecurityGroup;
		}
		return result;
	}

	private static SPPrincipalType ConvertEntityTypeToPrincipalTypes(string[] entityTypes)
	{
		SPPrincipalType sPPrincipalType = SPPrincipalType.None;
		if (entityTypes == null)
		{
			sPPrincipalType = SPPrincipalType.All;
		}
		else
		{
			foreach (string entityType in entityTypes)
			{
				sPPrincipalType |= ConvertEntityTypeToPrincipalTypes(entityType);
			}
		}
		return sPPrincipalType;
	}

	internal static bool IsClaimResolvable(SPClaim claim)
	{
		return IsClaimResolvable(null, claim);
	}

	internal static bool IsClaimResolvable(SPWebApplication webApplication, SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		bool flag = false;
		if (SPClaimTypes.Equals(UserClaimType, claim.ClaimType) && SPClaimValueTypes.Equals(UserClaimValueType, claim.ValueType) && SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, claim.OriginalIssuer))
		{
			flag = true;
		}
		if (!flag && SPClaimTypes.Equals(DistributionListClaimType, claim.ClaimType) && SPClaimValueTypes.Equals(DistributionListClaimValueType, claim.ValueType) && SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.ClaimProvider, claim.OriginalIssuer) && string.Equals(SPOriginalIssuers.GetIssuerIdentifier(claim.OriginalIssuer), SPClaimProviderNames.ActiveDirectory, StringComparison.OrdinalIgnoreCase))
		{
			flag = true;
		}
		if (!flag && SPClaimTypes.Equals(SecurityGroupClaimType, claim.ClaimType) && SPClaimValueTypes.Equals(SecurityGroupClaimValueType, claim.ValueType) && SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, claim.OriginalIssuer))
		{
			flag = true;
		}
		if (!flag && SPClaimTypes.Equals(EmailClaimType, claim.ClaimType) && SPClaimValueTypes.Equals(EmailClaimValueType, claim.ValueType))
		{
			if (SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, claim.OriginalIssuer))
			{
				flag = true;
			}
			else if (IsEmailResolveDisabled(webApplication))
			{
				flag = false;
			}
			else if (SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.SecurityTokenService, claim.OriginalIssuer))
			{
				flag = true;
			}
		}
		return flag;
	}

	private static SPWeb GetCachedWebIfPossible(Uri context, SPSite site)
	{
		string text = "";
		Uri uri = null;
		SPWeb sPWeb = null;
		if (context == null)
		{
			ULS.SendTraceTag(1079197u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "No context for web.");
			return null;
		}
		if (SPContext.Current != null && SPContext.Current.Web != null)
		{
			sPWeb = SPContext.Current.Web;
			text = sPWeb.Url;
			if (!string.IsNullOrEmpty(text))
			{
				uri = new Uri(text);
			}
			if (uri != null && uri.IsAbsoluteUri && Uri.Compare(uri, context, UriComponents.AbsoluteUri, UriFormat.SafeUnescaped, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return sPWeb;
			}
		}
		if (site != null)
		{
			sPWeb = site.OpenWeb();
		}
		if (sPWeb != null && !sPWeb.Exists)
		{
			sPWeb = null;
		}
		return sPWeb;
	}

	protected override void FillDefaultLocalizedDisplayName(CultureInfo culture, out string localizedName)
	{
		if (culture == null)
		{
			throw new ArgumentNullException("culture");
		}
		localizedName = SPResource.GetString(culture, "ClaimProvider_ActiveDirectory_DisplayName");
	}

	protected override void FillSchema(SPProviderSchema schema)
	{
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.Email, SPResource.GetString("ClaimProvider_SchemaElementNames_Email"), SPSchemaElementType.TableViewOnly));
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.JobTitle, SPResource.GetString("ClaimProvider_SchemaElementNames_JobTitle"), SPSchemaElementType.Both));
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.Department, SPResource.GetString("ClaimProvider_SchemaElementNames_Department"), SPSchemaElementType.Both));
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.SIPAddress, SPResource.GetString("ClaimProvider_SchemaElementNames_SIPAddress"), SPSchemaElementType.TableViewOnly));
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.WorkPhone, SPResource.GetString("ClaimProvider_SchemaElementNames_WorkPhone"), SPSchemaElementType.TableViewOnly));
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.Location, SPResource.GetString("ClaimProvider_SchemaElementNames_Location"), SPSchemaElementType.TableViewOnly));
	}

	protected override void FillClaimTypes(List<string> claimTypes)
	{
		claimTypes.Add(DistributionListClaimType);
		claimTypes.Add(SecurityGroupClaimType);
		claimTypes.Add(UserClaimType);
	}

	protected override void FillClaimValueTypes(List<string> claimValueTypes)
	{
		claimValueTypes.Add(DistributionListClaimValueType);
		claimValueTypes.Add(SecurityGroupClaimValueType);
		claimValueTypes.Add(UserClaimValueType);
	}

	protected override void FillEntityTypes(List<string> entityTypes)
	{
		entityTypes.Add(DistributionListEntityType);
		entityTypes.Add(SecurityGroupEntityType);
		entityTypes.Add(UserEntityType);
	}

	protected override void FillClaimsForEntity(Uri context, SPClaim entity, List<SPClaim> claims)
	{
		throw new NotSupportedException();
	}

	protected override void FillHierarchy(Uri context, string[] entityTypes, string hierarchyNodeID, int numberOfLevels, SPProviderHierarchyTree hierarchy)
	{
		throw new NotImplementedException();
	}

	internal static IList<SPPrincipalInfo> ResolvePrincipalInfo(Uri context, SPPrincipalType principalType, bool inputIsEmailOnly, bool disableEmailResolve, bool resolveIncludesUpnProperty, string resolveInput, out bool resolved)
	{
		ULS.SendTraceTag(4776132u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Calling AD FillResolve. Context: '{0}', InputIsEmailOnly: '{1}', ResolveInput: '{2}'.", context, inputIsEmailOnly, resolveInput);
		SPWeb web = null;
		SPSite site = null;
		IList<SPPrincipalInfo> list = new List<SPPrincipalInfo>();
		resolved = false;
		if (IsNT4StyleAccountName(resolveInput))
		{
			web = null;
			site = null;
			ULS.SendTraceTag(4776133u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "The UseSiteScopeForClaimOperations flight is on and input is windows account name so we are discarding web level scoping for AD resolve. Uri: '{0}', ResolveInput: '{1}'.", context, resolveInput);
		}
		else
		{
			GetSiteAndWebForContext(context, out site, out web);
		}
		try
		{
			SPWebApplication webApp = SPWebApplication.Lookup(context);
			SPPrincipalInfo sPPrincipalInfo = SPUtility.ResolveWindowsPrincipal(web, webApp, resolveInput, principalType, inputIsEmailOnly, resolveIncludesUpnProperty);
			if (sPPrincipalInfo != null)
			{
				if (inputIsEmailOnly && MatchType.EmailAddress == sPPrincipalInfo.MatchType && disableEmailResolve)
				{
					ULS.SendTraceTag(2466693u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, "Dicarding match '{0}' for input '{1}' because it is email match and feature is disabled.", sPPrincipalInfo.LoginName, resolveInput);
				}
				else
				{
					resolved = true;
					list.Add(sPPrincipalInfo);
				}
			}
			else if (!inputIsEmailOnly)
			{
				int maxCount = 10;
				bool reachMaxCount = false;
				list = ((web == null) ? SPUtility.SearchWindowsPrincipals(webApp, resolveInput, resolveIncludesUpnProperty, principalType, maxCount, out reachMaxCount) : SPUtility.SearchPrincipals(web, resolveInput, resolveIncludesUpnProperty, principalType, SPPrincipalSource.Windows, null, maxCount, out reachMaxCount));
			}
		}
		catch
		{
			throw;
		}
		finally
		{
			site?.Dispose();
		}
		return list;
	}

	private void FillResolve(Uri context, string[] entityTypes, bool inputIsEmailOnly, string resolveInput, List<PickerEntity> resolved)
	{
		FillResolve(context, null, entityTypes, inputIsEmailOnly, resolveInput, resolved);
	}

	private void FillResolve(Uri context, SPWebApplication webApplication, string[] entityTypes, bool inputIsEmailOnly, string resolveInput, List<PickerEntity> resolved)
	{
		SPPrincipalType principalType = ConvertEntityTypeToPrincipalTypes(entityTypes);
		bool resolved2 = false;
		IList<SPPrincipalInfo> list = null;
		bool flag = false;
		if (webApplication == null)
		{
			webApplication = SPWebApplication.Lookup(context);
		}
		flag = IsEmailResolveDisabled(webApplication);
		ULS.SendTraceTag(9244890u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Email resolve disable value is '{0}'", flag);
		list = ResolvePrincipalInfo(context, principalType, inputIsEmailOnly, flag, resolveIncludesUpnProperty: false, resolveInput, out resolved2);
		PickerEntity pickerEntity = null;
		if (list == null)
		{
			return;
		}
		if (resolved2 && 1 == list.Count && (pickerEntity = CreatePickerEntity(list[0])) != null)
		{
			resolved.Add(pickerEntity);
			ULS.SendTraceTag(1634481712u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, "Returning AD resolve match '{0}' for input '{1}'.", pickerEntity.Key, resolveInput);
		}
		else
		{
			if (inputIsEmailOnly)
			{
				return;
			}
			List<PickerEntity> list2 = new List<PickerEntity>();
			foreach (SPPrincipalInfo item in list)
			{
				if (inputIsEmailOnly && MatchType.EmailAddress == item.MatchType && flag)
				{
					ULS.SendTraceTag(2466694u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, "Dicarding match '{0}' for input '{1}' because it is email match and feature is disabled.", item.LoginName, resolveInput);
					continue;
				}
				pickerEntity = CreatePickerEntity(item);
				if (pickerEntity != null)
				{
					list2.Add(pickerEntity);
					ULS.SendTraceTag(1634481713u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, "Returning AD resolve search match '{0}' for input '{1}'.", pickerEntity.Key, resolveInput);
				}
			}
			if (list2.Count == 1 && list2[0].Claim != null && SPClaim.EqualClaimValues(list2[0].Claim.Value, resolveInput))
			{
				resolved.Add(list2[0]);
			}
			else if (list2.Count > 0)
			{
				pickerEntity = CreatePickerEntity();
				pickerEntity.IsResolved = false;
				pickerEntity.DisplayText = resolveInput;
				pickerEntity.MultipleMatches.AddRange(list2);
				resolved.Add(pickerEntity);
			}
		}
	}

	protected override void FillResolve(Uri context, string[] entityTypes, string resolveInput, List<PickerEntity> resolved)
	{
		FillResolve(context, entityTypes, inputIsEmailOnly: false, resolveInput, resolved);
	}

	protected override void FillResolve(Uri context, string[] entityTypes, SPClaim resolveInput, List<PickerEntity> resolved)
	{
		SPWebApplication webApplication = SPWebApplication.Lookup(context);
		if (IsClaimResolvable(webApplication, resolveInput))
		{
			SPPrincipalType pricipalType = ConvertEntityTypeToPrincipalTypes(entityTypes);
			if (AreClaimTypeAndPrincipalTypeCompatible(resolveInput.ClaimType, pricipalType))
			{
				bool inputIsEmailOnly = SPClaimTypes.Equals(EmailClaimType, resolveInput.ClaimType);
				FillResolve(context, webApplication, entityTypes, inputIsEmailOnly, resolveInput.Value, resolved);
			}
		}
	}

	internal static IList<SPPrincipalInfo> SearchPrincipalInfo(Uri context, SPPrincipalType principalType, string searchPattern, bool searchUpnProperty, string hierarchyNodeID, int maxCount)
	{
		SPWeb sPWeb = null;
		SPSite sPSite = null;
		IList<SPPrincipalInfo> result = new List<SPPrincipalInfo>();
		if (!SPThreadContext.Items.Contains("SPActiveDirectoryClaimProviderIgnoreContext"))
		{
			bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
			try
			{
				SPSecurity.CatchAccessDeniedException = false;
				sPSite = ((!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.FixForImpersonationIssue)) ? new SPSite(context.AbsoluteUri, SPUserToken.SystemAccount) : new SPSite(context.AbsoluteUri));
				sPWeb = GetCachedWebIfPossible(context, sPSite);
			}
			catch
			{
				if (sPSite != null)
				{
					sPSite.Dispose();
					sPWeb = null;
				}
			}
			finally
			{
				SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
			}
		}
		try
		{
			bool reachMaxCount = false;
			if (sPWeb != null)
			{
				result = SPUtility.SearchPrincipals(sPWeb, searchPattern, searchUpnProperty, principalType, SPPrincipalSource.Windows, null, maxCount, out reachMaxCount);
			}
			else
			{
				SPWebApplication webApp = SPWebApplication.Lookup(context);
				result = SPUtility.SearchWindowsPrincipals(webApp, searchPattern, searchUpnProperty, principalType, maxCount, out reachMaxCount);
			}
		}
		catch
		{
			throw;
		}
		finally
		{
			sPSite?.Dispose();
		}
		return result;
	}

	protected override void FillSearch(Uri context, string[] entityTypes, string searchPattern, string hierarchyNodeID, int maxCount, SPProviderHierarchyTree searchTree)
	{
		SPPrincipalType principalType = ConvertEntityTypeToPrincipalTypes(entityTypes);
		IList<SPPrincipalInfo> list = SearchPrincipalInfo(context, principalType, searchPattern, searchUpnProperty: false, hierarchyNodeID, maxCount);
		PickerEntity pickerEntity = null;
		foreach (SPPrincipalInfo item in list)
		{
			pickerEntity = CreatePickerEntity(item);
			if (pickerEntity != null)
			{
				searchTree.AddEntity(pickerEntity);
			}
		}
	}

	public static bool IsUserClaim(SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		return IsUserClaim(claim.ClaimType, claim.Value, claim.ValueType, claim.OriginalIssuer);
	}

	public static bool IsUserClaim(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		if (claimType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (claimValue == null)
		{
			throw new ArgumentNullException("claimValue");
		}
		if (claimValueType == null)
		{
			throw new ArgumentNullException("claimValueType");
		}
		if (claimOriginalIssuer == null)
		{
			throw new ArgumentNullException("claimOriginalIssuer");
		}
		bool result = false;
		if (SPClaimTypes.Equals(UserClaimType, claimType) && SPClaimTypes.Equals(UserClaimValueType, claimValueType) && SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, claimOriginalIssuer))
		{
			result = true;
		}
		return result;
	}

	public static SPClaim CreateUserClaim(string samAccountName)
	{
		if (samAccountName == null)
		{
			throw new ArgumentNullException("samAccountName");
		}
		return new SPClaim(UserClaimType, samAccountName, UserClaimValueType, SPOriginalIssuers.Format(SPOriginalIssuerType.Windows));
	}

	internal static bool IsUserKeyClaim(SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		return IsUserKeyClaim(claim.ClaimType, claim.Value, claim.ValueType, claim.OriginalIssuer);
	}

	internal static bool IsUserKeyClaim(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		if (claimType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (claimValue == null)
		{
			throw new ArgumentNullException("claimValue");
		}
		if (claimValueType == null)
		{
			throw new ArgumentNullException("claimValueType");
		}
		if (claimOriginalIssuer == null)
		{
			throw new ArgumentNullException("claimOriginalIssuer");
		}
		bool result = false;
		if (SPClaimTypes.Equals("http://schemas.microsoft.com/ws/2008/06/identity/claims/primarysid", claimType) && SPClaimTypes.Equals("http://www.w3.org/2001/XMLSchema#string", claimValueType) && SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, claimOriginalIssuer))
		{
			result = true;
		}
		return result;
	}

	public static bool IsDistributionListClaim(SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		return IsDistributionListClaim(claim.ClaimType, claim.Value, claim.ValueType, claim.OriginalIssuer);
	}

	internal static SPClaim CreateUserKeyClaim(string userSid)
	{
		if (userSid == null)
		{
			throw new ArgumentNullException("userSid");
		}
		return new SPClaim("http://schemas.microsoft.com/ws/2008/06/identity/claims/primarysid", userSid, "http://www.w3.org/2001/XMLSchema#string", SPOriginalIssuers.Format(SPOriginalIssuerType.Windows));
	}

	public static string GetFullUserKeyFromUserSid(string userSid)
	{
		if (userSid == null)
		{
			throw new ArgumentNullException("userSid");
		}
		string text = null;
		SPClaim sPClaim = CreateUserKeyClaim(userSid);
		return SPClaimEncodingManager.ConvertClaimToMembership(sPClaim.ClaimType, sPClaim.Value, sPClaim.ValueType, sPClaim.OriginalIssuer);
	}

	public static bool IsDistributionListClaim(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		if (claimType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (claimValue == null)
		{
			throw new ArgumentNullException("claimValue");
		}
		if (claimValueType == null)
		{
			throw new ArgumentNullException("claimValueType");
		}
		if (claimOriginalIssuer == null)
		{
			throw new ArgumentNullException("claimOriginalIssuer");
		}
		bool result = false;
		if (SPClaimTypes.Equals(DistributionListClaimType, claimType) && SPClaimTypes.Equals(DistributionListClaimValueType, claimValueType) && SPOriginalIssuers.Equals(SPOriginalIssuers.Format(SPOriginalIssuerType.ClaimProvider, SPClaimProviderNames.ActiveDirectory), claimOriginalIssuer))
		{
			result = true;
		}
		return result;
	}

	public static SPClaim CreateDistributionListClaim(string distributionListSid)
	{
		if (distributionListSid == null)
		{
			throw new ArgumentNullException("distributionListSid");
		}
		return new SPClaim(DistributionListClaimType, distributionListSid, DistributionListClaimValueType, SPOriginalIssuers.Format(SPOriginalIssuerType.ClaimProvider, SPClaimProviderNames.ActiveDirectory));
	}

	public static bool IsSecurityGroupClaim(SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		return IsSecurityGroupClaim(claim.ClaimType, claim.Value, claim.ValueType, claim.OriginalIssuer);
	}

	public static bool IsSecurityGroupClaim(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		if (claimType == null)
		{
			throw new ArgumentNullException("claimType");
		}
		if (claimValue == null)
		{
			throw new ArgumentNullException("claimValue");
		}
		if (claimValueType == null)
		{
			throw new ArgumentNullException("claimValueType");
		}
		if (claimOriginalIssuer == null)
		{
			throw new ArgumentNullException("claimOriginalIssuer");
		}
		bool result = false;
		if (SPClaimTypes.Equals(SecurityGroupClaimType, claimType) && SPClaimTypes.Equals(SecurityGroupClaimValueType, claimValueType) && SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, claimOriginalIssuer))
		{
			result = true;
		}
		return result;
	}

	public static SPClaim CreateSecurityGroupClaim(string securityGroupSid)
	{
		if (securityGroupSid == null)
		{
			throw new ArgumentNullException("securityGroupSid");
		}
		if (securityGroupSid.Equals("S-1-5-11", StringComparison.OrdinalIgnoreCase))
		{
			return SPAllUserClaimProvider.CreateIdentityProviderClaim(SPIdentityProviderTypes.Windows, null);
		}
		return new SPClaim(SecurityGroupClaimType, securityGroupSid, SecurityGroupClaimValueType, SPOriginalIssuers.Format(SPOriginalIssuerType.Windows));
	}

	public static NTAccount GetNTAccountFromClaim(SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		if (!IsUserClaim(claim) && !IsSecurityGroupClaim(claim))
		{
			throw new ArgumentException(null, "claim");
		}
		return GetNTAccountFromClaim(claim.ClaimType, claim.Value, claim.ValueType, claim.OriginalIssuer);
	}

	public static NTAccount GetNTAccountFromClaim(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		if (!IsUserClaim(claimType, claimValue, claimValueType, claimOriginalIssuer) && !IsSecurityGroupClaim(claimType, claimValue, claimValueType, claimOriginalIssuer))
		{
			throw new ArgumentException(null, "claim");
		}
		return new NTAccount(claimValue);
	}

	public static SecurityIdentifier GetSecurityIdentifierFromClaim(SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		if (!IsUserClaim(claim) && !IsSecurityGroupClaim(claim))
		{
			throw new ArgumentException(null, "claim");
		}
		return GetSecurityIdentifierFromClaim(claim.ClaimType, claim.Value, claim.ValueType, claim.OriginalIssuer);
	}

	public static SecurityIdentifier GetSecurityIdentifierFromClaim(string claimType, string claimValue, string claimValueType, string claimOriginalIssuer)
	{
		if (!IsUserClaim(claimType, claimValue, claimValueType, claimOriginalIssuer) && !IsSecurityGroupClaim(claimType, claimValue, claimValueType, claimOriginalIssuer))
		{
			throw new ArgumentException(null, "claim");
		}
		NTAccount nTAccount = new NTAccount(claimValue);
		return nTAccount.Translate(typeof(SecurityIdentifier)) as SecurityIdentifier;
	}
}
