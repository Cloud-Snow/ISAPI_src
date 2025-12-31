using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Microsoft.Office.Server.Directory;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Groups;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Administration.Claims;

public sealed class FederatedDirectoryClaimProvider : SPClaimProvider
{
	internal static readonly string InternalName = "FederatedDirectoryClaimProvider";

	private static readonly List<Tuple<string, string>> SyntheticTenantHosts = new List<Tuple<string, string>>
	{
		new Tuple<string, string>("spoam", "^spoam[0-9a-fA-F]{32}((\\-my)|(\\-admin))?\\."),
		new Tuple<string, string>("synthetic-", "^synthetic-(\\{){0,1}[0-9a-fA-F]{8}\\-[0-9a-fA-F]{4}\\-[0-9a-fA-F]{4}\\-[0-9a-fA-F]{4}\\-[0-9a-fA-F]{12}(\\}){0,1}\\."),
		new Tuple<string, string>("a830edad9050849XAMHB", "^a830edad9050849XAMHB[0-9a-zA-Z]{7}\\.")
	};

	internal static string UnifiedGroupClaimType => SPClaimTypes.ModernGroupClaimType;

	internal static string UnifiedGroupClaimValueType => "http://www.w3.org/2001/XMLSchema#string";

	internal static string UnifiedGroupEntityType => SPClaimEntityTypes.SecurityGroup;

	internal static string FederatedDirectoryUserClaimType => SPClaimTypes.FederatedDirectoryUserId;

	internal static string FederatedDirectoryUserClaimValueType => "http://www.w3.org/2001/XMLSchema#string";

	public override string Name => InternalName;

	public override bool SupportsEntityInformation => true;

	public override bool SupportsHierarchy => false;

	public override bool SupportsResolve => true;

	public override bool SupportsSearch => true;

	public override bool SupportsDynamicClaims => true;

	public FederatedDirectoryClaimProvider(string displayName)
		: base(displayName)
	{
	}

	protected override void FillDefaultLocalizedDisplayName(CultureInfo culture, out string localizedName)
	{
		if (culture == null)
		{
			throw new ArgumentNullException("culture");
		}
		localizedName = SPResource.GetString(culture, "FederatedDirectoryClaimProviderDisplayName");
	}

	protected override void FillClaimTypes(List<string> claimTypes)
	{
		claimTypes.Add(UnifiedGroupClaimType);
		claimTypes.Add(FederatedDirectoryUserClaimType);
	}

	protected override void FillClaimValueTypes(List<string> claimValueTypes)
	{
		claimValueTypes.Add(UnifiedGroupClaimValueType);
		claimValueTypes.Add(FederatedDirectoryUserClaimValueType);
	}

	protected override void FillEntityTypes(List<string> entityTypes)
	{
		entityTypes.Add(UnifiedGroupEntityType);
	}

	protected override void FillSchema(SPProviderSchema schema)
	{
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.DisplayName, SPResource.GetString(CultureInfo.CurrentUICulture, "ClaimProvider_SchemaElementNames_Email"), SPSchemaElementType.TableViewOnly));
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.Email, SPResource.GetString(CultureInfo.CurrentUICulture, "ClaimProvider_SchemaElementNames_Email"), SPSchemaElementType.TableViewOnly));
	}

	protected override void FillClaimsForEntity(Uri context, SPClaim entity, List<SPClaim> claims)
	{
		ULS.SendTraceTag(4498062u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Filling login claims. Context Uri: '{0}' Entity: '{1}'.", context, entity.ToString(full: true));
		using (new SPMonitoredScope("FederatedDirectoryClaimProvider.FillClaimsForEntity", TraceSeverity.Medium))
		{
			if (!SPGroupFlights.FederatedDirectoryClaimProviderFeatureEnabled)
			{
				ULS.SendTraceTag(4498063u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FederatedDirectoryClaimProvider.FillClaimsForEntity: Claim provider is not enabled because the federated directory claim provider feature is not on. Skipping this operation.");
				return;
			}
			ULS.SendTraceTag(4498064u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FederatedDirectoryClaimProvider.FillClaimsForEntity: Claim provider is enabled. Executing this operation.");
			if (!SPClaimProviderManager.IsUserIdentifierClaim(entity))
			{
				ULS.SendTraceTag(4498065u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The supplied entity is not an STS-issued user identifier claim. Context Uri: '{0}' Entity: '{1}'.", context, entity.ToString(full: true));
				return;
			}
			SPClaim sPClaim = SPClaimProviderManager.DecodeUserIdentifierClaim(entity);
			if (sPClaim == null)
			{
				ULS.SendTraceTag(4498066u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Could not decode user identifier claim. Context Uri: '{0}' Entity: '{1}'.", context, entity.ToString(full: true));
				return;
			}
			if (SPGlobal.GetIsSPO(defaultValue: false))
			{
				if (SPActiveDirectoryClaimProvider.IsUserClaim(sPClaim))
				{
					ULS.SendTraceTag(4498067u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "The supplied entity is a Windows user, which we do not augment. Context Uri: '{0}' Entity: '{1}'", context, entity.ToString(full: true));
					return;
				}
				if (IsUriSynthetic(context))
				{
					ULS.SendTraceTag(5902738u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "The supplied context Uri represents a synthetic tenant and is not supported by the federated directory. Stopping augmentation. Context Uri: '{0}' Entity: '{1}'", context, entity.ToString(full: true));
					return;
				}
			}
			if (!SPGroupFlights.PrefetchEnabledForUser(sPClaim.Value))
			{
				return;
			}
			ULS.SendTraceTag(6169759u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Async prefetch is enabled for this user. Retrieving the federated directory user object on a worker thread. User claim value: '{0}'.", sPClaim.Value);
			try
			{
				PrefetchFederatedDirectoryUser(context, sPClaim);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8451858u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Error on prefetch. User: '{0}', Exception: '{1}'.", sPClaim.Value, ex);
			}
		}
	}

	protected override void FillHierarchy(Uri context, string[] entityTypes, string hierarchyNodeID, int numberOfLevels, SPProviderHierarchyTree hierarchy)
	{
		throw new NotImplementedException();
	}

	protected override void FillResolve(Uri context, string[] entityTypes, string resolveInput, List<PickerEntity> resolved)
	{
		ULS.SendTraceTag(4498077u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Resolving string. Context Uri: '{0}' Resolve Input: '{1}'.", context, resolveInput);
		using (new SPMonitoredScope("FederatedDirectoryClaimProvider.FillResolve", TraceSeverity.Medium))
		{
			if (!SPGroupFlights.FederatedDirectoryClaimProviderFeatureEnabled)
			{
				ULS.SendTraceTag(4498078u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FederatedDirectoryClaimProvider.FillResolve: Claim provider is not enabled because the federated directory claim provider feature is not on. Skipping this operation.");
				return;
			}
			ULS.SendTraceTag(4498079u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FederatedDirectoryClaimProvider.FillResolve: Claim provider is enabled. Executing this operation.");
			if (!SPClaimProvider.EntityTypesContain(entityTypes, UnifiedGroupEntityType))
			{
				ULS.SendTraceTag(4498080u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Resolving does not include Unified Group entity type. Context Uri: '{0}' Entity Type: '{1}' Resolve Input: '{2}'.", context, UnifiedGroupEntityType, resolveInput);
			}
			else
			{
				FillResolveUsingRelationships(context, resolveInput, resolved);
			}
		}
	}

	protected override void FillResolve(Uri context, string[] entityTypes, SPClaim resolveInput, List<PickerEntity> resolved)
	{
		ULS.SendTraceTag(4498112u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Resolving claim. Context Uri: '{0}' Resolve Input: '{1}'.", context, resolveInput.ToString(full: true));
		if (!SPGroupFlights.FederatedDirectoryClaimProviderFeatureEnabled)
		{
			ULS.SendTraceTag(5019348u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FederatedDirectoryClaimProvider.FillResolve: Claim provider is not enabled because the federated directory claim provider feature is not on. Skipping this operation.");
		}
		else if (!IsClaimResolvable(resolveInput))
		{
			ULS.SendTraceTag(4498113u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Claim is not resolvable. Context Uri: '{0}' Resolve Input: '{1}'.", context, resolveInput.ToString(full: true));
		}
		else
		{
			FillResolve(context, entityTypes, resolveInput.Value, resolved);
		}
	}

	protected override void FillSearch(Uri context, string[] entityTypes, string searchPattern, string hierarchyNodeID, int maxCount, SPProviderHierarchyTree searchTree)
	{
		ULS.SendTraceTag(5871006u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Searching. Context Uri: '{0}' Search Pattern: '{1}'.", context, searchPattern);
		using (new SPMonitoredScope("FederatedDirectoryClaimProvider.FillSearch", TraceSeverity.Medium))
		{
			if (!SPGroupFlights.FederatedDirectoryClaimProviderFeatureEnabled)
			{
				ULS.SendTraceTag(4498114u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FederatedDirectoryClaimProvider.FillSearch: Claim provider is not enabled because the federated directory claim provider feature is not on. Skipping this operation.");
				return;
			}
			ULS.SendTraceTag(4498115u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FederatedDirectoryClaimProvider.FillSearch: Claim provider is enabled. Executing this operation.");
			if (!SPClaimProvider.EntityTypesContain(entityTypes, UnifiedGroupEntityType))
			{
				ULS.SendTraceTag(5871007u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Search does not include Unified Group entity type. Context Uri: {0} Entity Type: {1} Search pattern: {2}", context, UnifiedGroupEntityType, searchPattern);
				return;
			}
			List<PickerEntity> list = SearchForGroups(context, searchPattern);
			if (list == null)
			{
				ULS.SendTraceTag(5871008u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "FederatedDirectoryClaimProvider.FillSearch: SearchForGroups returned a null list.");
				return;
			}
			foreach (PickerEntity item in list)
			{
				searchTree.AddEntity(item);
			}
		}
	}

	protected override bool IsDynamicClaim(Uri context, SPClaim claim)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		if (!SPGroupFlights.FederatedDirectoryClaimProviderFeatureEnabled)
		{
			ULS.SendTraceTag(4498116u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "FederatedDirectoryClaimProvider.IsDynamicClaim: Claim provider should not have been called because the federated directory claim provider feature is not on. This is an informational message only. Executing this operation.");
		}
		else
		{
			ULS.SendTraceTag(4498117u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FederatedDirectoryClaimProvider.IsDynamicClaim: Claim provider is enabled. Executing this operation.");
		}
		return IsClaimResolvable(claim);
	}

	protected override BitArray GetDynamicClaimsForEntity(Uri context, SPClaim entity, List<SPClaim> inputClaims)
	{
		BitArray bitArray = null;
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("JustInTimeAugmentation", TaggingUtilities.ReserveTag(6672589u), TaggingUtilities.ReserveTag(6672590u), TaggingUtilities.ReserveTag(6672591u), SPLogType.Diagnostic))
		{
			using (new SPMonitoredScope("FederatedDirectoryClaimProvider.GetDynamicClaimsForEntity", TraceSeverity.Medium))
			{
				if (!SPClaimTypes.Equals(SPClaimTypes.UserLogonName, entity.ClaimType) && !SPClaimTypes.Equals(SPClaimTypes.UserPrincipalName, entity.ClaimType))
				{
					ULS.SendTraceTag(6333134u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "The supplied claim is not either a UPN or user login claim. Context URI: '{0}' Entity: '{1}'.", context, entity.ToString(full: true));
					bitArray = new BitArray(inputClaims.Count);
				}
				else if (SPActiveDirectoryClaimProvider.IsUserClaim(entity))
				{
					ULS.SendTraceTag(6672592u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "The supplied entity is a Windows user, which we do not augment. Context Uri: '{0}' Entity: '{1}'", context, entity.ToString(full: true));
					bitArray = new BitArray(inputClaims.Count);
				}
				else if (!SPGroupFlights.DynamicAugmentationEnabledForUser(entity.Value))
				{
					ULS.SendTraceTag(6333135u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "Dynamic augmentation is currently not enabled. Returning a zeroed bitmask. This tag is expected during related flight status changes. It is not expected frequently or regularly. Context URI: '{0}'.", context);
					bitArray = new BitArray(inputClaims.Count);
				}
				else
				{
					List<KeyValuePair<Guid, string>?> list = CreateLinkTuplesFromClaims(inputClaims);
					if (list == null)
					{
						ULS.SendTraceTag(6333136u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Link tuple list was null.");
					}
					else if (list.Count != inputClaims.Count)
					{
						ULS.SendTraceTag(6333137u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Link tuple list was unexpected size. Claims: '{0}' Tuples: '{1}'.", inputClaims.Count, list.Count);
					}
					else
					{
						DirectorySession federatedDirectorySession = GetFederatedDirectorySession(context);
						if (federatedDirectorySession == null)
						{
							ULS.SendTraceTag(6333138u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "DirectorySession is null, cannot check unified group claims. Context URI: '{0}' Entity: '{1}'.", context, entity.ToString(full: true));
						}
						else
						{
							try
							{
								ULS.SendTraceTag(6333139u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Calling DirectorySession.UserLinksExist. Context URI: '{0}' Entity: '{1}'.", context, entity.ToString(full: true));
								using (new SPMonitoredScope("Calling DirectorySession.UserLinksExist", TraceSeverity.Medium))
								{
									bitArray = federatedDirectorySession.UserLinksExist(entity.Value, list.ToArray());
								}
							}
							catch (Exception ex)
							{
								bitArray = null;
								string text = string.Format(CultureInfo.InvariantCulture, "FederatedDirectoryClaimProvider GetDynamicClaimsForEntity: Federated directory failed while checking user links. Context Uri: '{0}' Entity: '{1}' Exception: '{2}'.", new object[3]
								{
									context,
									entity.ToString(full: true),
									ex.ToString()
								});
								if (FederatedDirectoryUtilities.ErrorHandling.ShouldExceptionCauseEvent(ex))
								{
									ULS.SendMappedEventTag(6333140u, ULSEvent.eventAuthentication_FederatedDirectoryOperationFailed, FederatedDirectoryUtilities.AppendCorrelationId(text));
									sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672593u), ex);
								}
								else
								{
									ULS.SendTraceTag(6333141u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, text);
									sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6672594u), ex);
								}
							}
						}
					}
				}
				if (bitArray == null)
				{
					ULS.SendTraceTag(6333142u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Returning null bitmask. Will reuse cached dynamic claims for this request and retry this call next request. Context URI: '{0}' Resolve Input: '{1}'.", context, entity.ToString(full: true));
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672595u), "NullClaimsBitmask");
				}
				else
				{
					ULS.SendTraceTag(6333143u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Returning bitmask. Context URI: '{0}' Resolve Input: '{1}' Bitmask: '{2}'.", context, entity.ToString(full: true), bitArray.ToBitString());
					sPReliabilityMonitor.Success();
				}
			}
		}
		return bitArray;
	}

	internal static bool IsClaimResolvable(SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		bool result = false;
		if (SPClaimTypes.Equals(UnifiedGroupClaimType, claim.ClaimType) && SPClaimValueTypes.Equals(UnifiedGroupClaimValueType, claim.ValueType))
		{
			string issuerOne = SPOriginalIssuers.Format(SPOriginalIssuerType.ClaimProvider, InternalName);
			result = SPOriginalIssuers.Equals(issuerOne, claim.OriginalIssuer);
		}
		return result;
	}

	private List<KeyValuePair<Guid, string>?> CreateLinkTuplesFromClaims(List<SPClaim> claims)
	{
		List<KeyValuePair<Guid, string>?> list = new List<KeyValuePair<Guid, string>?>();
		if (claims == null)
		{
			ULS.SendTraceTag(6333144u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "CreateLinkTuplesFromClaims: Supplied claims were null.");
		}
		else
		{
			foreach (SPClaim claim in claims)
			{
				Guid groupId = Guid.Empty;
				UserToGroupLinkType linkType = UserToGroupLinkType.Member;
				if (SPUnifiedGroup.TryParseClaim(claim, out groupId, out linkType))
				{
					ULS.SendTraceTag(6333145u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "CreateLinkTuplesFromClaims: Adding tuple. Group ID: '{0}' Link type: '{1}'.", groupId.ToString(), linkType.ToString());
					list.Add(new KeyValuePair<Guid, string>(groupId, Microsoft.SharePoint.Groups.Constants.LinkTypeToFederatedDirectoryLinkTypeMap[linkType]));
				}
				else
				{
					ULS.SendTraceTag(6333146u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "CreateLinkTuplesFromClaims: Claim was not a unified group link tuple. Claim: '{0}'.", (claim == null) ? "Claim was null." : claim.ToString(full: true));
					list.Add(null);
				}
			}
		}
		return list;
	}

	private void PrefetchFederatedDirectoryUser(Uri context, SPClaim userClaim)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6169760u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "PrefetchFederatedDirectoryUser: Context was null. Skipping prefetch.");
			return;
		}
		if (userClaim == null)
		{
			ULS.SendTraceTag(6169761u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "PrefetchFederatedDirectoryUser: User claim was null. Skipping prefetch.");
			return;
		}
		if (string.IsNullOrEmpty(userClaim.Value))
		{
			ULS.SendTraceTag(6169762u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "PrefetchFederatedDirectoryUser: User claim value was null or empty. Skipping prefetch. Value: '{0}'.", (userClaim.Value == null) ? "Null" : "Empty string");
			return;
		}
		SPDiagnosticsState parentThreadState = SPDiagnosticsState.Current;
		Task.Factory.StartNew(delegate
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Prefetch", TaggingUtilities.ReserveTag(6672596u), TaggingUtilities.ReserveTag(6672597u), TaggingUtilities.ReserveTag(6672598u), SPLogType.Diagnostic);
			using (new SPMonitoredScope("FederatedDirectoryClaimProvider.PrefetchFederatedDirectoryUser worker thread", TraceSeverity.Medium))
			{
				using (new SPAsyncThreadDiagnosticsContext(parentThreadState))
				{
					try
					{
						DirectorySession federatedDirectorySession = GetFederatedDirectorySession(context);
						if (federatedDirectorySession == null)
						{
							ULS.SendTraceTag(6169763u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "PrefetchFederatedDirectoryUser (Async): DirectorySession was null, cannot retrieve user. Context Uri: '{0}' User claim: '{1}'.", context.ToString(), userClaim.ToString(full: true));
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672599u), "NullDirectorySession");
						}
						else
						{
							User user = federatedDirectorySession.FindUser(userClaim.Value);
							if (user == null)
							{
								ULS.SendTraceTag(6169792u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "PrefetchFederatedDirectoryUser (Async): Did not find a user directory object for the supplied login. Context Uri: '{0}' Entity: '{1}'", context.ToString(), userClaim.ToString(full: true));
								sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672600u), "NullUser");
							}
							else
							{
								ULS.SendTraceTag(6169793u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "PrefetchFederatedDirectoryUser (Async): Found a user directory object for the supplied login. Context Uri: '{0}' Entity: '{1}'", context.ToString(), userClaim.ToString(full: true));
								sPReliabilityMonitor.Success();
							}
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6169794u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "PrefetchFederatedDirectoryUser (Async): Caught exception prefetching user. Exception: '{0}'.", ex.ToString());
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672601u), ex);
					}
				}
			}
		});
	}

	private static DirectorySession GetFederatedDirectorySession(Uri context, DirectorySessionOptions options = DirectorySessionOptions.None)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (SPGroupFlights.FederatedDirectoryPersistedCacheEnabled)
		{
			options = DirectorySessionOptions.EnablePersistentCacheReads;
		}
		DirectorySession result = null;
		using (new SPMonitoredScope("FederatedDirectoryClaimProvider.GetFederatedDirectorySession", TraceSeverity.Medium))
		{
			try
			{
				if (SPServiceContext.Current == null)
				{
					using SPSite site = new SPSite(context.OriginalString, SPUserToken.SystemAccount);
					SPServiceContext context2 = SPServiceContext.GetContext(site);
					using (new SPServiceContextScope(context2))
					{
						result = new DirectorySession(options);
					}
				}
				else
				{
					result = new DirectorySession(options);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4571616u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "Federated directory session instantiation failed with an exception. Context Uri: {0} Exception: {1}", context, ex.ToString());
			}
		}
		return result;
	}

	private List<PickerEntity> SearchForGroups(Uri context, string queryString)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Search", TaggingUtilities.ReserveTag(6672602u), TaggingUtilities.ReserveTag(6672603u), TaggingUtilities.ReserveTag(6672604u), SPLogType.Diagnostic);
		DirectorySession federatedDirectorySession = GetFederatedDirectorySession(context);
		if (federatedDirectorySession == null)
		{
			ULS.SendTraceTag(5871045u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "DirectorySession is null, cannot search Unified Groups. Context Uri: {0} Query String: {1}", context, queryString);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672605u), "NullDirectorySession");
			return null;
		}
		List<SPUnifiedGroup> list = federatedDirectorySession.FindSPUnifiedGroups(queryString, sPReliabilityMonitor);
		if (list == null)
		{
			ULS.SendTraceTag(5871046u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Federated directory returned a null list for the supplied input. Context Uri: {0} Resolve Input: {1}", context, queryString);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672606u), "FindSPUnifiedGroupsReturnedNull");
			return null;
		}
		sPReliabilityMonitor.Success();
		if (list.Count == 0)
		{
			ULS.SendTraceTag(5871047u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "No Unified Groups were found for the supplied input. Context Uri: {0} Resolve Input: {1}", context, queryString);
			return new List<PickerEntity>();
		}
		ULS.SendTraceTag(5871048u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Unified Groups were found for the supplied input. Context Uri: {0} Resolve Input: {1}. Number of groups found: {2}", context, queryString, list.Count);
		List<PickerEntity> list2 = new List<PickerEntity>();
		foreach (SPUnifiedGroup item in list)
		{
			if (item == null)
			{
				ULS.SendTraceTag(5871049u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "A Group was null in the list returned by FindSPUnifiedGroups. Skipping. Context Uri: {0} Resolve Input: {1}", context, queryString);
				continue;
			}
			PickerEntity pickerEntityForLink = item.GetPickerEntityForLink(UserToGroupLinkType.Member);
			if (pickerEntityForLink == null)
			{
				ULS.SendTraceTag(5871050u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Picker entity creation failed for Unified Group. Skipping. Context Uri: {0} Resolve Input: {1} Group ID: {2}", context, queryString, item.Id);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672607u), "GetPickerEntityForLinkReturnedNull");
			}
			else
			{
				ULS.SendTraceTag(5871051u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Successful picker entity creation for Unified Group. Context Uri: {0} Resolve Input: {1} Group ID: {2} Display Name: {3}", context, queryString, item.Id, pickerEntityForLink.DisplayText);
				list2.Add(pickerEntityForLink);
			}
		}
		return list2;
	}

	private void FillResolveUsingRelationships(Uri context, string resolveInput, List<PickerEntity> resolved)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Resolve", TaggingUtilities.ReserveTag(6672608u), TaggingUtilities.ReserveTag(6672609u), TaggingUtilities.ReserveTag(6672610u), SPLogType.Diagnostic);
		DirectorySession federatedDirectorySession = GetFederatedDirectorySession(context);
		if (federatedDirectorySession == null)
		{
			ULS.SendTraceTag(5871052u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "DirectorySession is null, cannot resolve Unified Group claims. Context Uri: '{0}' Resolve Input: '{1}'.", context, resolveInput);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672611u), "NullDirectorySession");
			return;
		}
		Guid groupId = Guid.Empty;
		UserToGroupLinkType linkType = UserToGroupLinkType.Member;
		if (SPUnifiedGroup.TryParseClaim(resolveInput, out groupId, out linkType))
		{
			ULS.SendTraceTag(5871053u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Parsed the supplied input into a group ID and relation type. Context Uri: '{0}' Resolve Input: '{1}' Group ID: '{2}' Link Type: '{3}'.", context, resolveInput, groupId.ToString(), linkType.ToString());
			SPUnifiedGroup sPUnifiedGroup = federatedDirectorySession.GetSPUnifiedGroup(groupId);
			if (sPUnifiedGroup == null)
			{
				ULS.SendTraceTag(5871054u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Failed to retrieve unified group by ID. Context Uri: '{0}' Resolve Input: '{1}' Group ID: '{2}' Link Type: '{3}'.", context, resolveInput, groupId.ToString(), linkType.ToString());
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672640u), "GetSPUnifiedGroupReturnedNull");
				return;
			}
			PickerEntity pickerEntityForLink = sPUnifiedGroup.GetPickerEntityForLink(linkType);
			if (pickerEntityForLink == null)
			{
				ULS.SendTraceTag(5871055u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Picker entity creation failed for Unified Group. Context Uri: '{0}' Resolve Input: '{1}' Group ID: '{2}' Link Type: '{3}'.", context, resolveInput, groupId.ToString(), linkType.ToString());
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6672641u), "GetPickerEntityForLinkReturnedNull");
			}
			else
			{
				resolved.Add(pickerEntityForLink);
				sPReliabilityMonitor.Success();
			}
		}
		else
		{
			sPReliabilityMonitor.Success();
		}
	}

	private static bool IsUriSynthetic(Uri uri)
	{
		if (uri == null)
		{
			ULS.SendTraceTag(5902741u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "IsUriSynthetic: Supplied URI was null, returning false.");
			return false;
		}
		if (!uri.IsAbsoluteUri)
		{
			ULS.SendTraceTag(5902742u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "IsUriSynthetic: Supplied URI was not absolute, returning false.");
			return false;
		}
		try
		{
			foreach (Tuple<string, string> syntheticTenantHost in SyntheticTenantHosts)
			{
				if (uri.Host.StartsWith(syntheticTenantHost.Item1, StringComparison.OrdinalIgnoreCase))
				{
					Match match = Regex.Match(uri.Host, syntheticTenantHost.Item2, RegexOptions.IgnoreCase);
					if (match == null)
					{
						ULS.SendTraceTag(5902743u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "IsUriSynthetic: Regex match returned null. URI: {0} Regex: {1}", uri, syntheticTenantHost.Item2);
					}
					else if (match.Success)
					{
						ULS.SendTraceTag(5902744u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "IsUriSynthetic: URI belongs to a synthetic tenant. URI: {0} Prefix: {1}", uri, syntheticTenantHost.Item1);
						return true;
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5902745u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "IsUriSynthetic: Error validating URI. Returning false. URI: {0} Exception: {1}", uri, ex.ToString());
		}
		return false;
	}
}
