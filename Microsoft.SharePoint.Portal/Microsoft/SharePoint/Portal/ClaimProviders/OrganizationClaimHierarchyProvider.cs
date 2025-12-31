using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.ClaimProviders;

[Obsolete("This class is no longer supported.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class OrganizationClaimHierarchyProvider : SPClaimHierarchyProvider
{
	public override string Name => StringResourceManager.GetString(LocStringId.ClaimHierarchyProvider_Name_Organizations);

	public OrganizationClaimHierarchyProvider()
	{
	}

	private static bool IsUserProfileApplicationProxyAvailableForContext(SPServiceContext serviceContext)
	{
		UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(serviceContext);
		if (null != proxy)
		{
			return true;
		}
		return false;
	}

	private static bool IsKnownUserClaimType(string claimType)
	{
		if (claimType.Equals(SPClaimTypes.UserIdentifier) || claimType.Equals(SPClaimTypes.UserLogonName))
		{
			return true;
		}
		return false;
	}

	private static bool IsKnownOrganizationClaimType(string claimType)
	{
		if (claimType.Equals(ClaimProvider.OrganizationClaimType))
		{
			return true;
		}
		return false;
	}

	private static string GetNormalizedHierarchyIdentifier(object identifier)
	{
		string text = identifier as string;
		if (!string.IsNullOrEmpty(text))
		{
			text = text.ToLowerInvariant();
		}
		return text;
	}

	internal static SPProviderHierarchyNode AddOrganizationToNode(SPProviderHierarchyElement node, OrganizationProfile organization)
	{
		SPProviderHierarchyNode sPProviderHierarchyNode = CreateHierarchyNode(node, organization);
		node.AddChild(sPProviderHierarchyNode);
		return sPProviderHierarchyNode;
	}

	internal static void AddEntityToTree(ProfileMasterCache cacheTree, SPProviderHierarchyTree providerTree, PickerEntity entity, OrganizationProfile hierarchyOrganization)
	{
		if (cacheTree == null)
		{
			throw new ArgumentNullException("cacheTree");
		}
		if (providerTree == null)
		{
			throw new ArgumentNullException("providerTree");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (hierarchyOrganization == null)
		{
			throw new ArgumentNullException("hierarchyOrganization");
		}
		if (hierarchyOrganization != null)
		{
			ProfileTreeNodeOrganization profileTreeNodeOrganization = cacheTree.GetProfileTreeNodeForOrganization(hierarchyOrganization.RecordId);
			Stack<ProfileTreeNodeOrganization> stack = new Stack<ProfileTreeNodeOrganization>();
			while (profileTreeNodeOrganization != null && ProfileType.Organization == profileTreeNodeOrganization.ParentType && !stack.Contains(profileTreeNodeOrganization))
			{
				stack.Push(profileTreeNodeOrganization);
				profileTreeNodeOrganization = (ProfileTreeNodeOrganization)profileTreeNodeOrganization.GetParent();
			}
			SPProviderHierarchyElement sPProviderHierarchyElement = providerTree;
			if (stack.Count > 0)
			{
				profileTreeNodeOrganization = stack.Pop();
			}
			while (profileTreeNodeOrganization != null && sPProviderHierarchyElement.HasChild(profileTreeNodeOrganization.ProfileId))
			{
				sPProviderHierarchyElement = sPProviderHierarchyElement.GetChild(profileTreeNodeOrganization.ProfileId);
				profileTreeNodeOrganization = null;
				if (stack.Count > 0)
				{
					profileTreeNodeOrganization = stack.Pop();
				}
			}
			SPProviderHierarchyNode sPProviderHierarchyNode = null;
			while (profileTreeNodeOrganization != null)
			{
				sPProviderHierarchyNode = new SPProviderHierarchyNode(providerTree.ProviderName, profileTreeNodeOrganization.DisplayName, profileTreeNodeOrganization.ProfileId, !profileTreeNodeOrganization.HasChildren);
				sPProviderHierarchyElement.AddChild(sPProviderHierarchyNode);
				ULS.SendTraceTag(1701148213u, ULSCat.msoulscat_SPS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "Adding child node '{0}' to tree node '{1}'.", new object[2] { sPProviderHierarchyNode.HierarchyNodeID, sPProviderHierarchyElement.HierarchyNodeID }));
				sPProviderHierarchyElement = sPProviderHierarchyNode;
				profileTreeNodeOrganization = null;
				if (stack.Count > 0)
				{
					profileTreeNodeOrganization = stack.Pop();
				}
			}
			sPProviderHierarchyElement.AddEntity(entity);
			ULS.SendTraceTag(1701148214u, ULSCat.msoulscat_SPS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "Adding entity '{0}' to tree node '{1}'.", new object[2] { entity.Key, sPProviderHierarchyElement.HierarchyNodeID }));
		}
		else
		{
			providerTree.AddEntity(entity);
			ULS.SendTraceTag(1701148215u, ULSCat.msoulscat_SPS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "Adding entity '{0}' to root of tree.", new object[1] { entity.Key }));
		}
	}

	internal static void FillProfileEntitiesFromHierarchyElement(SPProviderHierarchyElement hierarchy, List<PickerEntity> entities, List<string> users)
	{
		FillProfileEntitiesFromHierarchyElement(hierarchy, entities, users, null);
	}

	internal static void FillProfileEntitiesFromHierarchyElement(SPProviderHierarchyElement hierarchy, List<PickerEntity> entities, List<string> users, Dictionary<SPProviderHierarchyElement, List<PickerEntity>> removalDictionary)
	{
		List<PickerEntity> list = new List<PickerEntity>();
		foreach (PickerEntity entityDatum in hierarchy.EntityData)
		{
			if (!IsKnownUserClaimType(entityDatum.Claim.ClaimType) && !IsKnownOrganizationClaimType(entityDatum.Claim.ClaimType))
			{
				continue;
			}
			if (IsKnownUserClaimType(entityDatum.Claim.ClaimType))
			{
				string text = entityDatum.HierarchyIdentifier as string;
				if (!string.IsNullOrEmpty(text))
				{
					users.Add(text);
				}
			}
			entities.Add(entityDatum);
			list.Add(entityDatum);
		}
		removalDictionary?.Add(hierarchy, list);
		if (hierarchy.Children.Length > 0)
		{
			SPProviderHierarchyNode[] children = hierarchy.Children;
			foreach (SPProviderHierarchyElement hierarchy2 in children)
			{
				FillProfileEntitiesFromHierarchyElement(hierarchy2, entities, users, removalDictionary);
			}
		}
		hierarchy.Count = -1;
	}

	internal static SPProviderHierarchyNode CreateHierarchyNode(SPProviderHierarchyElement providerNode, OrganizationProfile organization)
	{
		if (organization == null)
		{
			throw new ArgumentNullException("organization");
		}
		return new SPProviderHierarchyNode(providerNode.ProviderName, organization.DisplayName, organization.RecordId.ToString(CultureInfo.InvariantCulture), !organization.HasChildren);
	}

	internal static ProfileBase GetProfileFromPickerEntity(UserProfileManager userManager, OrganizationProfileManager orgManager, PickerEntity pe)
	{
		ProfileBase result = null;
		if (pe.HierarchyIdentifier != null)
		{
			if (IsKnownUserClaimType(pe.Claim.ClaimType))
			{
				try
				{
					result = userManager.GetUserProfile((string)pe.HierarchyIdentifier);
				}
				catch (UserNotFoundException)
				{
					ULS.SendTraceTag(1701148216u, ULSCat.msoulscat_SPS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "No UserProfile exists for entity {0}.", new object[1] { pe.Key }));
				}
			}
			else if (SPClaimEntityTypes.Equals(ClaimProvider.OrganizationEntityType, pe.EntityType))
			{
				try
				{
					result = orgManager.GetOrganizationProfile((Guid)pe.HierarchyIdentifier);
				}
				catch (OrganizationNotFoundException)
				{
					ULS.SendTraceTag(1701148217u, ULSCat.msoulscat_SPS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "No OrganizationProfile exists for entity {0}.", new object[1] { pe.Key }));
				}
			}
		}
		return result;
	}

	internal static Hashtable GetUserProfilesFromAccountNames(UserProfileManager userManager, List<string> users)
	{
		if (userManager == null)
		{
			throw new ArgumentException("Parameter is null", "userManager");
		}
		if (users == null || users.Count == 0)
		{
			return null;
		}
		long lFailedCount = 0L;
		List<string> accountList = new List<string>(users.Distinct());
		List<UserProfile> bulkUserProfilesByAccount = UserProfileCache.GetBulkUserProfilesByAccount(userManager, accountList, includeNullsForUnresolvableUsers: true, ref lFailedCount);
		Hashtable hashtable = new Hashtable();
		foreach (UserProfile item in bulkUserProfilesByAccount)
		{
			if (item != null)
			{
				string normalizedHierarchyIdentifier = GetNormalizedHierarchyIdentifier(item["AccountName"].Value);
				if (!string.IsNullOrEmpty(normalizedHierarchyIdentifier))
				{
					hashtable.Add(normalizedHierarchyIdentifier, item);
				}
			}
		}
		return hashtable;
	}

	internal static void FillHierarchy(SPServiceContext serviceContext, List<SPProviderHierarchyTree> inHierarchies, SPProviderHierarchyTree result)
	{
		UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(serviceContext);
		Guid rawPartitionID = UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		FillHierarchy(proxy, partitionID, inHierarchies, result);
	}

	internal static void FillHierarchy(UserProfileApplicationProxy proxy, Guid partitionID, List<SPProviderHierarchyTree> inHierarchies, SPProviderHierarchyTree result)
	{
		ProfileMasterCache profileMasterCache = ProfileMasterCache.GetProfileMasterCache(proxy, partitionID);
		UserProfileManager userManager = new UserProfileManager(proxy, partitionID);
		OrganizationProfileManager organizationProfileManager = new OrganizationProfileManager(proxy, partitionID);
		List<PickerEntity> list = new List<PickerEntity>();
		List<string> users = new List<string>();
		Dictionary<SPProviderHierarchyElement, List<PickerEntity>> dictionary = new Dictionary<SPProviderHierarchyElement, List<PickerEntity>>();
		foreach (SPProviderHierarchyTree inHierarchy in inHierarchies)
		{
			FillProfileEntitiesFromHierarchyElement(inHierarchy, list, users, dictionary);
		}
		Hashtable userProfilesFromAccountNames = GetUserProfilesFromAccountNames(userManager, users);
		List<long> list2 = new List<long>();
		foreach (PickerEntity item2 in list)
		{
			string normalizedHierarchyIdentifier = GetNormalizedHierarchyIdentifier(item2.HierarchyIdentifier);
			if (!string.IsNullOrEmpty(normalizedHierarchyIdentifier) && IsKnownUserClaimType(item2.Claim.ClaimType))
			{
				ProfileBase profileBase = (ProfileBase)userProfilesFromAccountNames[normalizedHierarchyIdentifier];
				if (profileBase != null)
				{
					list2.Add(profileBase.RecordId);
				}
			}
		}
		Dictionary<object, List<Guid>> userOrgMapping;
		Dictionary<Guid, OrganizationProfile> bulkOrganizationProfileByUserID = organizationProfileManager.GetBulkOrganizationProfileByUserID(list2, out userOrgMapping);
		foreach (PickerEntity item3 in list)
		{
			ProfileBase profileBase2 = null;
			List<OrganizationProfile> list3 = null;
			string normalizedHierarchyIdentifier2 = GetNormalizedHierarchyIdentifier(item3.HierarchyIdentifier);
			if (!string.IsNullOrEmpty(normalizedHierarchyIdentifier2))
			{
				if (IsKnownUserClaimType(item3.Claim.ClaimType))
				{
					profileBase2 = (ProfileBase)userProfilesFromAccountNames[normalizedHierarchyIdentifier2];
					if (profileBase2 != null)
					{
						userOrgMapping.TryGetValue(profileBase2.RecordId, out var value);
						if (value != null)
						{
							list3 = new List<OrganizationProfile>();
							foreach (Guid item4 in value)
							{
								OrganizationProfile value2 = null;
								bulkOrganizationProfileByUserID.TryGetValue(item4, out value2);
								if (value2 != null && !list3.Contains(value2))
								{
									list3.Add(value2);
								}
							}
						}
					}
				}
				else
				{
					profileBase2 = GetProfileFromPickerEntity(userManager, organizationProfileManager, item3);
					if (profileBase2 is OrganizationProfile item)
					{
						List<OrganizationProfile> list4 = new List<OrganizationProfile>();
						list4.Add(item);
						list3 = list4;
					}
				}
			}
			if (list3 != null)
			{
				foreach (OrganizationProfile item5 in list3)
				{
					AddEntityToTree(profileMasterCache, result, item3, item5);
				}
			}
			else
			{
				result.AddEntity(item3);
			}
		}
		foreach (KeyValuePair<SPProviderHierarchyElement, List<PickerEntity>> item6 in dictionary)
		{
			foreach (PickerEntity item7 in item6.Value)
			{
				item6.Key.EntityData.Remove(item7);
			}
		}
	}

	public override void FillSchema(SPProviderSchema schema)
	{
		if (schema == null)
		{
			throw new ArgumentNullException("schema");
		}
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.Email, SPResource.GetString("ClaimProvider_SchemaElementNames_Email"), SPSchemaElementType.TableViewOnly));
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.JobTitle, SPResource.GetString("ClaimProvider_SchemaElementNames_JobTitle"), SPSchemaElementType.Both));
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.Department, SPResource.GetString("ClaimProvider_SchemaElementNames_Department"), SPSchemaElementType.Both));
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.SIPAddress, SPResource.GetString("ClaimProvider_SchemaElementNames_SIPAddress"), SPSchemaElementType.TableViewOnly));
		schema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.Location, SPResource.GetString("ClaimProvider_SchemaElementNames_Location"), SPSchemaElementType.TableViewOnly));
		schema.AddSchemaElement(new SPSchemaElement(EntityDataKeys.Picture, StringResourceManager.GetString(LocStringId.ClaimProvider_SchemaElementNames_Picture), SPSchemaElementType.DetailViewOnly));
	}

	public override void FillHierarchy(Uri context, List<SPProviderHierarchyTree> inHierarchies, SPProviderHierarchyTree result)
	{
		if (inHierarchies == null)
		{
			throw new ArgumentNullException("inHierarchies");
		}
		if (result == null)
		{
			throw new ArgumentNullException("result");
		}
		if (inHierarchies.Count != 0)
		{
			SPServiceContext serviceContextFromUri = ClaimProvider.GetServiceContextFromUri(context);
			if (!(serviceContextFromUri == null) && IsUserProfileApplicationProxyAvailableForContext(serviceContextFromUri))
			{
				FillHierarchy(serviceContextFromUri, inHierarchies, result);
			}
		}
	}

	public override void FillMetadata(Uri context, SPProviderHierarchyTree hierarchy)
	{
		if (hierarchy == null)
		{
			throw new ArgumentNullException("hierarchy");
		}
		SPServiceContext serviceContextFromUri = ClaimProvider.GetServiceContextFromUri(context);
		if (serviceContextFromUri == null || !IsUserProfileApplicationProxyAvailableForContext(serviceContextFromUri))
		{
			return;
		}
		List<PickerEntity> list = new List<PickerEntity>();
		List<string> users = new List<string>();
		FillProfileEntitiesFromHierarchyElement(hierarchy, list, users);
		if (list == null || list.Count == 0)
		{
			return;
		}
		UserProfileManager userManager = new UserProfileManager(serviceContextFromUri);
		OrganizationProfileManager orgManager = new OrganizationProfileManager(serviceContextFromUri);
		Hashtable userProfilesFromAccountNames = GetUserProfilesFromAccountNames(userManager, users);
		foreach (PickerEntity item in list)
		{
			ProfileBase profileBase = null;
			string normalizedHierarchyIdentifier = GetNormalizedHierarchyIdentifier(item.HierarchyIdentifier);
			if (!string.IsNullOrEmpty(normalizedHierarchyIdentifier))
			{
				if (IsKnownUserClaimType(item.Claim.ClaimType))
				{
					profileBase = (ProfileBase)userProfilesFromAccountNames[normalizedHierarchyIdentifier];
				}
				if (profileBase == null)
				{
					profileBase = GetProfileFromPickerEntity(userManager, orgManager, item);
				}
			}
			if (profileBase != null)
			{
				item.EntityData[PeopleEditorEntityDataKeys.JobTitle] = ClaimProvider.GetProfileValue(profileBase, "Title");
				item.EntityData[PeopleEditorEntityDataKeys.Email] = ClaimProvider.GetProfileValue(profileBase, "WorkEmail");
				item.EntityData[PeopleEditorEntityDataKeys.SIPAddress] = ClaimProvider.GetProfileValue(profileBase, "SPS-SipAddress");
				item.EntityData[EntityDataKeys.Location] = ClaimProvider.GetProfileValue(profileBase, "SPS-Location");
				item.EntityData[EntityDataKeys.Picture] = ClaimProvider.GetProfileValue(profileBase, "PictureURL");
			}
		}
	}

	public override SPProviderHierarchyTree GetHierarchy(Uri context, string hierarchyNodeID, int numberOfLevels)
	{
		SPServiceContext serviceContextFromUri = ClaimProvider.GetServiceContextFromUri(context);
		SPProviderHierarchyTree sPProviderHierarchyTree = new SPProviderHierarchyTree(Name);
		checked
		{
			if (serviceContextFromUri != null && IsUserProfileApplicationProxyAvailableForContext(serviceContextFromUri))
			{
				OrganizationProfileManager organizationProfileManager = new OrganizationProfileManager(serviceContextFromUri);
				SPProviderHierarchyNode sPProviderHierarchyNode = null;
				OrganizationProfile[] array = null;
				if (!string.IsNullOrEmpty(hierarchyNodeID))
				{
					OrganizationProfile organizationProfile = organizationProfileManager.GetOrganizationProfile(Convert.ToInt64(hierarchyNodeID, CultureInfo.InvariantCulture));
					OrganizationProfileValueCollection organizationProfileValueCollection = organizationProfile["PreferredName"];
					sPProviderHierarchyTree.Name = ((organizationProfileValueCollection == null || organizationProfileValueCollection.Value == null) ? string.Empty : (organizationProfileValueCollection.Value as string));
					sPProviderHierarchyTree.IsLeaf = !organizationProfile.HasChildren;
					sPProviderHierarchyTree.HierarchyNodeID = Convert.ToString(organizationProfile.RecordId, CultureInfo.InvariantCulture);
					array = organizationProfile.GetChildren();
				}
				else
				{
					sPProviderHierarchyTree.Name = Name;
					array = organizationProfileManager.GetRootOrganizations(includeUserRooted: true);
				}
				Dictionary<string, OrganizationProfile> dictionary = new Dictionary<string, OrganizationProfile>();
				OrganizationProfile[] array2 = array;
				foreach (OrganizationProfile organizationProfile2 in array2)
				{
					sPProviderHierarchyNode = AddOrganizationToNode(sPProviderHierarchyTree, organizationProfile2);
					dictionary.Add(sPProviderHierarchyNode.HierarchyNodeID, organizationProfile2);
				}
				int num = 1;
				if (num < numberOfLevels)
				{
					IEnumerator enumerator = sPProviderHierarchyTree.Children.GetEnumerator();
					Stack<IEnumerator> stack = new Stack<IEnumerator>();
					enumerator.Reset();
					SPProviderHierarchyElement sPProviderHierarchyElement = null;
					if (enumerator.MoveNext())
					{
						sPProviderHierarchyElement = enumerator.Current as SPProviderHierarchyElement;
						while (true)
						{
							if (sPProviderHierarchyElement != null)
							{
								OrganizationProfile organizationProfile3 = dictionary[sPProviderHierarchyElement.HierarchyNodeID];
								OrganizationProfile[] children = organizationProfile3.GetChildren();
								foreach (OrganizationProfile organizationProfile4 in children)
								{
									sPProviderHierarchyNode = AddOrganizationToNode(sPProviderHierarchyElement, organizationProfile4);
									dictionary.Add(sPProviderHierarchyNode.HierarchyNodeID, organizationProfile4);
								}
								if (num + 1 < numberOfLevels && sPProviderHierarchyElement.HasChildren)
								{
									stack.Push(enumerator);
									enumerator = sPProviderHierarchyElement.Children.GetEnumerator();
									enumerator.Reset();
									num++;
								}
							}
							if (enumerator.MoveNext())
							{
								sPProviderHierarchyElement = enumerator.Current as SPProviderHierarchyElement;
								continue;
							}
							if (stack.Count <= 0)
							{
								break;
							}
							enumerator = stack.Pop();
							num--;
							sPProviderHierarchyElement = null;
						}
					}
				}
			}
			return sPProviderHierarchyTree;
		}
	}
}
