using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CommunitySiteFeatureReceiver : SPFeatureReceiver
{
	private SPLog m_log;

	private SPLog Log
	{
		get
		{
			if (m_log == null)
			{
				m_log = SPLog.GetInstance(GetType());
			}
			return m_log;
		}
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(139298u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.FeatureActivated: begin");
		if (!(properties.Feature.Parent is SPWeb { AllowUnsafeUpdates: var allowUnsafeUpdates } sPWeb))
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_IncorrectScope));
		}
		try
		{
			ULS.SendTraceTag(139299u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.FeatureActivated: begin list update");
			sPWeb.AllowUnsafeUpdates = true;
			if (!sPWeb.IsRootWeb && sPWeb.HasUniqueRoleAssignments)
			{
				sPWeb.AssociatedVisitorGroup = null;
				sPWeb.Update();
			}
			CommunityUtils.CreateDefaultAssociatedGroups(sPWeb);
			FunctionalityEnablers.SetupWebIndexedProperties(sPWeb);
			SPList sPList = FunctionalityEnablers.EnsureCommunityList(sPWeb, FunctionalityEnablers.CommunityListType.DiscussionsList);
			SPContentType sPContentType = sPList.ContentTypes[sPList.ContentTypes.BestMatch(SPBuiltInContentTypeId.Discussion)];
			SPContentType sPContentType2 = sPList.ContentTypes[sPList.ContentTypes.BestMatch(SPBuiltInContentTypeId.Message)];
			FunctionalityEnablers.GetDiscussionListViews(sPList, out var subjectView, out var flatView, out var threadedView, out var repliesView, out var featuredView);
			SPView sPView = subjectView.Clone("$Resources:spscore,Communities_DiscussionViewCategory;", subjectView.RowLimit, subjectView.Paged, bMakeViewDefault: false);
			sPView.Hidden = true;
			sPView.ParameterBindings += "<ParameterBinding Name=\"CategoryID\" Location=\"QueryString(CategoryID)\" DefaultValue=\"\"/>";
			sPList.RootFolder.Properties[CommunitiesConstants.CommunityDiscussionViewCategoryGuid] = sPView.ID.ToString();
			SPView sPView2 = featuredView.Clone("$Resources:spscore,Communities_DiscussionViewCategoryFeaturedFull;", featuredView.RowLimit, featuredView.Paged, bMakeViewDefault: false);
			sPView2.Hidden = true;
			sPView2.ParameterBindings += "<ParameterBinding Name=\"CategoryID\" Location=\"QueryString(CategoryID)\" DefaultValue=\"\"/>";
			SPView sPView3 = sPView2.Clone("$Resources:spscore,Communities_DiscussionViewCategoryFeaturedPreview;", 3u, bPaged: false, bMakeViewDefault: false);
			sPList.RootFolder.Properties[CommunitiesConstants.CommunityDiscussionViewCategoryFeaturedPreviewGuid] = sPView3.ID.ToString();
			SPContentType[] contentTypes = new SPContentType[2] { sPContentType, sPContentType2 };
			SPView[] array = new SPView[8] { subjectView, flatView, threadedView, repliesView, sPView, featuredView, sPView2, sPView3 };
			FunctionalityEnablers.AddTopicPageUrlField(sPList, contentTypes);
			SPList sPList2 = FunctionalityEnablers.EnsureCommunityList(sPWeb, FunctionalityEnablers.CommunityListType.CategoriesList);
			CommunityUtils.SetupPermissionsForList(sPWeb, sPList2);
			FunctionalityEnablers.AddCategoriesFields(sPList, new SPContentType[1] { sPContentType }, array, sPList2, out var categoriesField);
			SPView viewByBaseViewId = sPList.Views.GetViewByBaseViewId("5".ToString());
			if (viewByBaseViewId != null)
			{
				FunctionalityEnablers.AddFieldToView(viewByBaseViewId, categoriesField, 0);
			}
			FunctionalityEnablers.SetupCategoriesListProperties(sPWeb, sPList2);
			SPList sPList3 = FunctionalityEnablers.EnsureCommunityList(sPWeb, FunctionalityEnablers.CommunityListType.MembersList);
			CustomizeMembersListForCommunity(sPWeb, sPList3);
			FunctionalityEnablers.AddMembersFields(sPList, contentTypes, sPList3);
			SPList abuseReportsList = FunctionalityEnablers.EnsureCommunityList(sPWeb, FunctionalityEnablers.CommunityListType.AbuseReportsList);
			FunctionalityEnablers.AddAbuseReportsFields(sPList, contentTypes, abuseReportsList);
			SPList sPList4 = FunctionalityEnablers.EnsureCommunityList(sPWeb, FunctionalityEnablers.CommunityListType.BadgesList);
			CommunityUtils.SetupPermissionsForList(sPWeb, sPList4);
			FunctionalityEnablers.AddBadgesFields(sPList3, sPList4);
			FunctionalityEnablers.AddCommunityContentReputationFields(sPList, new SPContentType[1] { sPContentType }, array);
			FunctionalityEnablers.AddCommunityAuthorReputationLookupFields(sPList, new SPContentType[1] { sPContentType }, array);
			FunctionalityEnablers.AddCommonContentReputationFields(sPList, contentTypes, array);
			FunctionalityEnablers.EnsureContentReputationCustomProperties(sPList);
			FunctionalityEnablers.EnsureContentReputationCustomProperties(sPList3);
			ReputationHelper.SetExperience(sPList, "Likes", skipIfExists: true);
			FunctionalityEnablers.EnsureEventReceivers(sPList);
			FunctionalityEnablers.EnsureEventReceivers(sPList3);
			FunctionalityEnablers.EnsureEventReceivers(sPList4);
			FunctionalityEnablers.EnsureMembersListPreEventReceiver(sPList3);
			FunctionalityEnablers.EnableSearchRedirection(sPContentType2);
			FunctionalityEnablers.EnsureDefaultCategories(sPList2, sPWeb);
			FunctionalityEnablers.EnsureDefaultBadges(sPList4, sPWeb);
			FunctionalityEnablers.SetExplicitForViewFields(new SPView[4] { subjectView, flatView, threadedView, repliesView }, new string[8]
			{
				CommunitiesConstants.AuthorReputationLookupFieldName,
				CommunitiesConstants.AuthorNumOfRepliesLookupFieldName,
				CommunitiesConstants.AuthorNumOfPostsLookupFieldName,
				CommunitiesConstants.AuthorNumOfBestResponsesLookupFieldName,
				CommunitiesConstants.AuthorLastActivityLookupFieldName,
				CommunitiesConstants.AuthorMemberStatusIntLookupFieldName,
				RatingsFeatureConstants.RatingsFieldName_RatedBy,
				RatingsFeatureConstants.RatingsFieldName_Ratings
			}, explicitValue: true);
			sPContentType.Update();
			sPContentType2.Update();
			Guid categoryRecentIndex = FunctionalityEnablers.AddDiscussionListIndex(sPList, CommunitiesConstants.Categories_CategoriesLookup_FieldId, SPBuiltInFieldId.DiscussionLastUpdated);
			Guid categoryFeaturedIndex = FunctionalityEnablers.AddDiscussionListIndex(sPList, CommunitiesConstants.Categories_CategoriesLookup_FieldId, SPBuiltInFieldId.IsFeatured);
			FunctionalityEnablers.AddDiscussionListIndex(sPList, CommunitiesConstants.Categories_CategoriesLookup_FieldId, CommunitiesConstants.ContentReputation_Popularity_FieldId);
			FunctionalityEnablers.AddDiscussionListIndex(sPList, CommunitiesConstants.Categories_CategoriesLookup_FieldId, SPBuiltInFieldId.Author);
			FunctionalityEnablers.AddDiscussionListIndex(sPList, CommunitiesConstants.Categories_CategoriesLookup_FieldId, SPBuiltInFieldId.IsAnswered);
			FunctionalityEnablers.UpdateDiscussionCategoryViewQueries(sPView, sPView2, sPView3, categoryRecentIndex, categoryFeaturedIndex);
			FunctionalityEnablers.EnsureCommunityPageNameProperties(sPWeb, sPList, sPList3);
			sPList.AllowDeletion = false;
			sPList.FetchPropertyBagForListView = true;
			sPList3.FetchPropertyBagForListView = true;
			CommunityUtils.RemoveEventReceiver(sPList, "Microsoft.SharePoint.DiscussionListEventReceiver");
			FunctionalityEnablers.AddFeedIntegrationFields(sPList);
			sPList.Update();
			sPList3.Update();
			SPView[] array2 = array;
			foreach (SPView sPView4 in array2)
			{
				sPView4.Update();
			}
			FunctionalityEnablers.EnableCommunityDiscussionListJsLink(sPWeb);
			FunctionalityEnablers.FixUpLikesFieldJSLink(sPWeb);
			ProvisionCommunitySitePages(sPWeb);
			CustomizeQuickLaunch(sPWeb);
			EnsureIndexesOnMembersList(sPList3);
			UpdateQueryAndPageLimitInViews(sPList3);
			ToggleListsAllowDeletion(sPWeb, allowDeletion: false);
			ULS.SendTraceTag(139328u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.FeatureActivated: end list update");
		}
		finally
		{
			sPWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
		ULS.SendTraceTag(139329u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.FeatureActivated: end");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1115785u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.FeatureDeactivating: begin");
		if (!(properties.Feature.Parent is SPWeb web))
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_IncorrectScope));
		}
		CleanupQuickLaunch(web);
		ToggleListsAllowDeletion(web, allowDeletion: true);
		DeactivateDependentFeatures(web);
		ULS.SendTraceTag(1115786u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.FeatureDeactivating: end");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		ULS.SendTraceTag(1622557u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.FeatureUpgrading: begin");
		if (!(properties.Feature.Parent is SPWeb sPWeb))
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_IncorrectScope));
		}
		if (string.Equals(upgradeActionName, "AddStatusIntField", StringComparison.Ordinal))
		{
			Log.InfoTag(2467796u, "Begin B2BUpgrade_AddStatusIntField() [SPSite Url=" + sPWeb.Url + "]");
			B2BUpgrade_AddStatusIntField(sPWeb);
			Log.InfoTag(2467797u, "End B2BUpgrade_AddStatusIntField() [SPSite Url=" + sPWeb.Url + "]");
		}
		if (string.Equals(upgradeActionName, "FixupQLHomePageUrl", StringComparison.Ordinal))
		{
			Log.InfoTag(2467798u, "Begin B2BUpgrade_FixupQLHomePageUrl() [SPSite Url=" + sPWeb.Url + "]");
			B2BUpgrade_FixupQLHomePageUrl(sPWeb);
			Log.InfoTag(2467799u, "End B2BUpgrade_FixupQLHomePageUrl() [SPSite Url=" + sPWeb.Url + "]");
		}
		if (string.Equals(upgradeActionName, "AddMembersListPreEventReceiver", StringComparison.Ordinal))
		{
			Log.InfoTag(2467800u, "Begin AddMembersListPreEventReceiver() [SPSite Url=" + sPWeb.Url + "]");
			AddMembersListPreEventReceiver(sPWeb);
			Log.InfoTag(2467801u, "End AddMembersListPreEventReceiver() [SPSite Url=" + sPWeb.Url + "]");
		}
		if (string.Equals(upgradeActionName, "RemoveDiscussionListEventReceivers", StringComparison.Ordinal))
		{
			Log.InfoTag(2467802u, "Begin RemoveDiscussionListEventReceivers() [SPSite Url=" + sPWeb.Url + "]");
			RemoveDiscussionListEventReceivers(sPWeb);
			Log.InfoTag(2467803u, "End RemoveDiscussionListEventReceivers() [SPSite Url=" + sPWeb.Url + "]");
		}
		if (string.Equals(upgradeActionName, "RemoveTileViewDependency", StringComparison.Ordinal))
		{
			Log.InfoTag(2467804u, "Begin RemoveTileViewDependency() [SPSite Url=" + sPWeb.Url + "]");
			RemoveTileViewDependency(sPWeb);
			Log.InfoTag(2467805u, "End RemoveTileViewDependency() [SPSite Url=" + sPWeb.Url + "]");
		}
		if (string.Equals(upgradeActionName, "AddTopicPageUrlField", StringComparison.Ordinal))
		{
			Log.InfoTag(2467806u, "Begin AddTopicPageUrlField() [SPSite Url=" + sPWeb.Url + "]");
			SPList communityList = FunctionalityEnablers.GetCommunityList(sPWeb, FunctionalityEnablers.CommunityListType.DiscussionsList);
			SPContentType sPContentType = communityList.ContentTypes[communityList.ContentTypes.BestMatch(SPBuiltInContentTypeId.Discussion)];
			SPContentType sPContentType2 = communityList.ContentTypes[communityList.ContentTypes.BestMatch(SPBuiltInContentTypeId.Message)];
			SPContentType[] contentTypes = new SPContentType[2] { sPContentType, sPContentType2 };
			FunctionalityEnablers.AddTopicPageUrlField(communityList, contentTypes);
			Log.InfoTag(2467807u, "End AddTopicPageUrlField() [SPSite Url=" + sPWeb.Url + "]");
		}
		if (string.Equals(upgradeActionName, "EnsureWebIndexedProperties", StringComparison.Ordinal))
		{
			Log.InfoTag(2467810u, "Begin EnsureWebIndexedProperties() [SPSite Url=" + sPWeb.Url + "]");
			FunctionalityEnablers.SetupWebIndexedProperties(sPWeb);
			Log.InfoTag(2467811u, "End EnsureWebIndexedProperties() [SPSite Url=" + sPWeb.Url + "]");
		}
		if (string.Equals(upgradeActionName, "UpdateFeedIntegrationFields", StringComparison.Ordinal))
		{
			Log.InfoTag(2476120u, "Begin B2BUpgrade_UpdateFeedIntegrationFields() [SPSite Url=" + sPWeb.Url + "]");
			AddFeedIntegrationFields(sPWeb);
			Log.InfoTag(2476121u, "End B2BUpgrade_UpdateFeedIntegrationFields() [SPSite Url=" + sPWeb.Url + "]");
		}
		if (string.Equals(upgradeActionName, "UpdateMembersList", StringComparison.Ordinal))
		{
			Log.InfoTag(2889691u, "Begin B2BUpgrade_UpdateMembersList() [SPSite Url=" + sPWeb.Url + "]");
			UpdateMembersList(sPWeb);
			Log.InfoTag(2889692u, "End B2BUpgrade_UpdateMembersList() [SPSite Url=" + sPWeb.Url + "]");
		}
		ULS.SendTraceTag(1622561u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.FeatureUpgrading: end");
	}

	private static void B2BUpgrade_AddStatusIntField(SPWeb web)
	{
		SPField sPField = FunctionalityEnablers.TryGetField(web.AvailableFields, CommunitiesConstants.CommunityMembership_MemberStatusInt_FieldId);
		if (sPField != null)
		{
			SPList communityList = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.MembersList);
			if (communityList != null)
			{
				if (!communityList.Fields.ContainsField("MemberStatusInt"))
				{
					communityList.Fields.Add(sPField);
					ULS.SendTraceTag(1622558u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.FeatureUpgrading: Added MemberStatusInt field to the Members list for web: {0}", web.Url);
				}
				UpdateMemberStatusInListItems(web, communityList);
				bool flag = false;
				foreach (SPFieldIndex fieldIndex in communityList.FieldIndexes)
				{
					if (fieldIndex.FieldCount == 1 && fieldIndex.GetField(0).Equals(sPField.Id))
					{
						flag = true;
						break;
					}
				}
				if (!flag)
				{
					communityList.FieldIndexes.Add(sPField);
					communityList.Update();
				}
				UpdateListViews(communityList, sPField);
			}
			else
			{
				ULS.SendTraceTag(1622559u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "CommunitySiteFeatureReceiver.FeatureUpgrading: Members list is not available at the web: {0}", web.Url);
			}
		}
		else
		{
			ULS.SendTraceTag(1622560u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "CommunitySiteFeatureReceiver.FeatureUpgrading: MemberStatusInt field is not available at the web: {0}", web.Url);
		}
	}

	private static void B2BUpgrade_FixupQLHomePageUrl(SPWeb web)
	{
		SPNavigationNodeCollection quickLaunch = web.Navigation.QuickLaunch;
		SPList sPList = web.Lists.EnsureSitePagesLibrary();
		string strB = sPList.RootFolder.Url + "/" + StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Home_PageName, web.UICulture) + ".aspx";
		string url = web.Url;
		if (!CommunityUtils.IsCommunitySite(web) || quickLaunch == null)
		{
			return;
		}
		foreach (SPNavigationNode item in quickLaunch)
		{
			if (string.CompareOrdinal(item.Url, strB) == 0)
			{
				item.Url = url;
				item.Update();
				break;
			}
		}
	}

	private static void UpdateListViews(SPList membersList, SPField memberStatusIntField)
	{
		SPView viewByBaseViewID = CommunityUtils.GetViewByBaseViewID(membersList, "1");
		if (viewByBaseViewID != null)
		{
			viewByBaseViewID.Query = "<Where><Eq><FieldRef Name=\"MemberStatusInt\" Ascending=\"FALSE\"/><Value Type=\"Integer\">1</Value></Eq></Where>";
			viewByBaseViewID.Update();
		}
		SPView viewByBaseViewID2 = CommunityUtils.GetViewByBaseViewID(membersList, "2");
		if (viewByBaseViewID2 != null)
		{
			viewByBaseViewID2.Query = "<Where><Eq><FieldRef Name=\"MemberStatusInt\" Ascending=\"FALSE\"/><Value Type=\"Integer\">1</Value></Eq></Where><OrderBy><FieldRef Name=\"ReputationScore\" Ascending=\"FALSE\"/></OrderBy>";
			viewByBaseViewID2.Update();
		}
		SPView viewByBaseViewID3 = CommunityUtils.GetViewByBaseViewID(membersList, "3");
		if (viewByBaseViewID3 != null)
		{
			viewByBaseViewID3.Query = "<Where><Eq><FieldRef Name=\"MemberStatusInt\" Ascending=\"FALSE\"/><Value Type=\"Integer\">1</Value></Eq></Where><OrderBy><FieldRef Name=\"Created\" Ascending=\"FALSE\"/></OrderBy>";
			viewByBaseViewID3.Update();
		}
		SPView sPView = CommunityUtils.GetViewByBaseViewID(membersList, "4");
		if (sPView == null)
		{
			SPView uncustomizedViewByBaseViewId = membersList.GetUncustomizedViewByBaseViewId(int.Parse("4", CultureInfo.InvariantCulture));
			sPView = uncustomizedViewByBaseViewId.Clone("$Resources:spscore,MembersViewAdmin;", uncustomizedViewByBaseViewId.RowLimit, uncustomizedViewByBaseViewId.Paged, uncustomizedViewByBaseViewId.DefaultView);
		}
		else
		{
			sPView.ViewFields.Add(memberStatusIntField);
			sPView.ViewFields.Delete("MemberStatus");
		}
		sPView.Update();
		SPView viewByBaseViewID4 = CommunityUtils.GetViewByBaseViewID(membersList, "5");
		if (viewByBaseViewID4 == null)
		{
			SPView uncustomizedViewByBaseViewId2 = membersList.GetUncustomizedViewByBaseViewId(int.Parse("5", CultureInfo.InvariantCulture));
			viewByBaseViewID4 = uncustomizedViewByBaseViewId2.Clone("$Resources:spscore,SingleMemberView;", uncustomizedViewByBaseViewId2.RowLimit, uncustomizedViewByBaseViewId2.Paged, uncustomizedViewByBaseViewId2.DefaultView);
			viewByBaseViewID4.Update();
		}
	}

	private static void UpdateMemberStatusInListItems(SPWeb web, SPList membersList)
	{
		SPListItemCollection items = membersList.GetItems();
		StringBuilder stringBuilder = new StringBuilder();
		string format = "<Method>\r\n                                                            <SetList Scope=\"Request\">{0}</SetList>\r\n                                                            <SetVar Name=\"ID\">{1}</SetVar>\r\n                                                            <SetVar Name=\"Cmd\">Save</SetVar>\r\n                                                            <SetVar Name=\"urn:schemas-microsoft-com:office:office#MemberStatusInt\">1</SetVar>\r\n                                                          </Method>";
		foreach (SPListItem item in items)
		{
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, format, new object[2]
			{
				membersList.ID,
				item.ID.ToString(CultureInfo.InvariantCulture)
			}));
		}
		string command = string.Format(CultureInfo.InvariantCulture, "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Batch>{0}</Batch>", new object[1] { stringBuilder.ToString() });
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(web.ID);
			sPWeb.ProcessBatchData(command);
		});
	}

	private static void AddMembersListPreEventReceiver(SPWeb web)
	{
		SPList communityList = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.MembersList);
		if (communityList != null)
		{
			FunctionalityEnablers.EnsureMembersListPreEventReceiver(communityList);
			return;
		}
		ULS.SendTraceTag(2889693u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "CommunitySiteFeatureReceiver.FeatureUpgrading: Members list is not available at the web: {0}", web.Url);
	}

	private static void RemoveDiscussionListEventReceivers(SPWeb web)
	{
		SPList communityList = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.DiscussionsList);
		if (communityList != null)
		{
			CommunityUtils.RemoveEventReceiver(communityList, "Microsoft.SharePoint.DiscussionListEventReceiver");
		}
	}

	private static void RemoveTileViewDependency(SPWeb web)
	{
		SPList communityList = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.MembersList);
		if (communityList != null)
		{
			for (int i = 1; i <= 5; i = checked(i + 1))
			{
				SPView viewByBaseViewId = communityList.Views.GetViewByBaseViewId(i.ToString(CultureInfo.InvariantCulture));
				if (viewByBaseViewId != null)
				{
					RemoveTileViewJSLink(viewByBaseViewId);
				}
			}
		}
		SPList communityList2 = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.CategoriesList);
		if (communityList2 != null)
		{
			SPView viewByBaseViewId2 = communityList2.Views.GetViewByBaseViewId("3");
			if (viewByBaseViewId2 != null)
			{
				RemoveTileViewJSLink(viewByBaseViewId2);
			}
		}
	}

	private static void RemoveTileViewJSLink(SPView view)
	{
		if (!string.IsNullOrEmpty(view.JSLink))
		{
			string text = view.JSLink.ToUpperInvariant();
			if (text.Contains("|SP.UI.TILEVIEW.JS"))
			{
				view.JSLink = text.Replace("|SP.UI.TILEVIEW.JS", string.Empty);
				view.Update();
			}
		}
	}

	private static void AddFeedIntegrationFields(SPWeb web)
	{
		SPList communityList = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.DiscussionsList);
		if (communityList != null)
		{
			FunctionalityEnablers.AddFeedIntegrationFields(communityList);
			communityList.Update();
		}
		else
		{
			ULS.SendTraceTag(2418120u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "CommunitySiteFeatureReceiver.AddFeedIntegrationFields: Discussion list is not available at the web: {0}", web.Url);
		}
	}

	private static void EnsureIndexesOnMembersList(SPList membersList)
	{
		EnsureIndex(membersList, CommunitiesConstants.CommunityMembership_ReputationScore_FieldId);
		EnsureIndex(membersList, SPBuiltInFieldId.Title);
		EnsureIndex(membersList, SPBuiltInFieldId.Created);
	}

	private static void UpdateMembersList(SPWeb web)
	{
		SPList communityList = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.MembersList);
		if (communityList != null)
		{
			UpdateReputationScoreForInactiveMembers(communityList);
			EnsureIndexesOnMembersList(communityList);
			UpdateQueryAndPageLimitInViews(communityList);
		}
	}

	private static void UpdateReputationScoreForInactiveMembers(SPList membersList)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<Where><Eq><FieldRef Name='" + CommunitiesConstants.StatusIntFieldName + "'/><Value Type='Integer'>" + CommunitiesConstants.MemberStatusInt_Inactive + "</Value></Eq></Where>";
		SPListItemCollection items = membersList.GetItems(sPQuery);
		foreach (SPListItem item in items)
		{
			int num = BaseCommunityEventHandler.ParseAsInt(item[CommunitiesConstants.CommunityMembership_ReputationScore_FieldId]);
			if (num >= 0)
			{
				item[CommunitiesConstants.CommunityMembership_ReputationScore_FieldId] = CommunityUtils.GetReputationScoreForStatusChange(CommunitiesConstants.MemberStatusInt_Inactive, num);
				item.Update();
			}
		}
	}

	private static void EnsureIndex(SPList membersList, Guid fieldId)
	{
		SPField sPField = membersList.Fields[fieldId];
		if (sPField == null)
		{
			return;
		}
		bool flag = false;
		foreach (SPFieldIndex fieldIndex in membersList.FieldIndexes)
		{
			if (fieldIndex.FieldCount == 1 && fieldIndex.GetField(0).Equals(sPField.Id))
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			ULS.SendTraceTag(2889694u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.UpdateMembersList: Adding index for {0} field", sPField.InternalName);
			membersList.FieldIndexes.Add(sPField);
			membersList.Update();
		}
	}

	private static void UpdateQueryAndPageLimitInViews(SPList membersList)
	{
		for (int i = 0; i < membersList.Views.Count; i = checked(i + 1))
		{
			SPView sPView = membersList.Views[i];
			try
			{
				if (sPView.BaseViewID == "1")
				{
					ULS.SendTraceTag(2889695u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.UpdateMembersList: Updating view at: {0}", sPView.Url);
					sPView.Paged = true;
					sPView.RowLimit = 20u;
					sPView.Query = "<Where><Geq><FieldRef Name=\"ReputationScore\" /><Value Type=\"Number\">0</Value></Geq></Where><OrderBy UseIndexForOrderBy=\"TRUE\" Override=\"TRUE\" />";
					sPView.Update();
				}
				else if (sPView.BaseViewID == "2")
				{
					ULS.SendTraceTag(2889696u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySiteFeatureReceiver.UpdateMembersList: Updating view at: {0}", sPView.Url);
					sPView.Query = "<Where><Geq><FieldRef Name=\"ReputationScore\" /><Value Type=\"Number\">0</Value></Geq></Where><OrderBy UseIndexForOrderBy=\"TRUE\" Override=\"TRUE\" />";
					sPView.Update();
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(2889697u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "CommunitySiteFeatureReceiver.UpdateMembersList: Unable to update view at: {0} because of exception: {1}", sPView.Url, ex);
			}
		}
	}

	private static void CustomizeMembersListForCommunity(SPWeb web, SPList membersList)
	{
		CommunityUtils.SetupPermissionsForList(web, membersList);
		AddOwnerToMembersList(web);
		membersList.Update();
	}

	private static void AddOwnerToMembersList(SPWeb web)
	{
		if (web.Site.SystemAccount.ID != web.CurrentUser.ID)
		{
			EventChangeRecord eventChangeRecord = new EventChangeRecord(web);
			CommunityUtils.EnsureUserInMembersList(eventChangeRecord, web.CurrentUser);
			eventChangeRecord.UpdateDirtyItems();
		}
	}

	private static void ProvisionCommunitySitePages(SPWeb web)
	{
		SPListCollection lists = web.Lists;
		SPList sPList = null;
		SPList sPList2 = null;
		if (lists != null)
		{
			sPList = lists.EnsureSitePagesLibrary();
			sPList2 = lists.EnsureSiteAssetsLibrary();
		}
		if (sPList == null || sPList2 == null)
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "ListGone"));
		}
		if (sPList.BaseTemplate != SPListTemplateType.WebPageLibrary)
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "OnlyInWikiLibraries"));
		}
		CommunityUtils.SetupPermissionsForList(web, sPList);
		ProvisionCommunityHomePage(web, sPList);
		ProvisionCommunityAboutUsPage(web, sPList);
		ProvisionCommunityPages(web, sPList);
	}

	private static void ProvisionCommunityAboutUsPage(SPWeb web, SPList wikiList)
	{
		string text = wikiList.RootFolder.Url + "/" + StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_AboutUs_PageName, web.UICulture) + ".aspx";
		SPFile file = web.GetFile(text);
		if (!file.Exists)
		{
			file = SPUtility.CreateNewWikiPage(wikiList, text);
			using WikiPageBuilder wikiPageBuilder = new WikiPageBuilder(file);
			wikiPageBuilder.Init();
			wikiPageBuilder.StartColumn("width: 66.6%");
			wikiPageBuilder.Write(CommunitiesConstants.AboutUsRulesHeadingHtmlFormat, SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_AboutUs_Rules_Part1, web.UICulture)));
			AboutUsWebPart aboutUsWebPart = new AboutUsWebPart();
			aboutUsWebPart.ChromeType = PartChromeType.None;
			aboutUsWebPart.Title = "$Resources:spscore,AboutUs_WebPart_Title";
			wikiPageBuilder.AddWebPart(aboutUsWebPart);
			wikiPageBuilder.Write(CommunitiesConstants.AboutUsDescriptionFormat, SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_AboutUs_Rules_Part2, web.UICulture)));
			wikiPageBuilder.Write(CommunitiesConstants.AboutUsRulesHtmlFormat, SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_AboutUs_Rules_Part4, web.UICulture)), SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_AboutUs_Rules_Part6, web.UICulture)), SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_AboutUs_Rules_Part7, web.UICulture)), SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_AboutUs_Rules_Part8, web.UICulture)), SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_AboutUs_Rules_Part9, web.UICulture)), SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_AboutUs_Rules_Part11, web.UICulture)));
			wikiPageBuilder.CloseColumn();
			RenderRightColumn(web, wikiPageBuilder, RightColumnWebPartOptions.Dashboard | RightColumnWebPartOptions.AdminTools | RightColumnWebPartOptions.Members | RightColumnWebPartOptions.Join | RightColumnWebPartOptions.Links, "2");
			wikiPageBuilder.Save();
		}
	}

	private static void ProvisionCommunityHomePage(SPWeb web, SPList wikiList)
	{
		string text = wikiList.RootFolder.Url + "/" + StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Home_PageName, web.UICulture) + ".aspx";
		SPFile file = web.GetFile(text);
		if (!file.Exists)
		{
			file = SPUtility.CreateNewWikiPage(wikiList, text);
			using WikiPageBuilder wikiPageBuilder = new WikiPageBuilder(file);
			wikiPageBuilder.Init();
			wikiPageBuilder.StartColumn("width: 66.6%");
			wikiPageBuilder.Write(CommunitiesConstants.WikiPageHtmlDivFormat, CommunitiesConstants.HomePageWelcomeDivClass, SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_HomePage_WelcomeContent, web.UICulture)));
			SPList communityList = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.DiscussionsList);
			if (communityList != null)
			{
				wikiPageBuilder.AddListViewWebPart(communityList, communityList.DefaultView);
			}
			wikiPageBuilder.CloseColumn();
			RenderRightColumn(web, wikiPageBuilder, RightColumnWebPartOptions.Dashboard | RightColumnWebPartOptions.AdminTools | RightColumnWebPartOptions.Members | RightColumnWebPartOptions.Join, "2");
			wikiPageBuilder.Save();
		}
		if (CommunityUtils.IsCommunitySite(web))
		{
			SPFolder rootFolder = web.RootFolder;
			rootFolder.WelcomePage = text;
			rootFolder.Update();
		}
	}

	private static void ProvisionCommunityPage(SPWeb web, SPList wikiList, string pageName, SPList[] list, SPView[] view, RightColumnWebPartOptions rightColumnWebPartOptions, string membersListBaseViewId, string[] webPartName = null, string welcomeContent = null)
	{
		string text = wikiList.RootFolder.Url + "/" + pageName + ".aspx";
		SPFile file = web.GetFile(text);
		if (file.Exists)
		{
			return;
		}
		file = SPUtility.CreateNewWikiPage(wikiList, text);
		using WikiPageBuilder wikiPageBuilder = new WikiPageBuilder(file);
		wikiPageBuilder.Init();
		wikiPageBuilder.StartColumn("width: 66.6%");
		if (!string.IsNullOrEmpty(welcomeContent))
		{
			wikiPageBuilder.Write(welcomeContent);
		}
		for (int i = 0; i < list.Length; i = checked(i + 1))
		{
			if (webPartName != null)
			{
				wikiPageBuilder.AddListViewWebPart(list[i], view[i], webPartName[i]);
			}
			else
			{
				wikiPageBuilder.AddListViewWebPart(list[i], view[i]);
			}
		}
		wikiPageBuilder.AddNewParagraph();
		wikiPageBuilder.CloseColumn();
		RenderRightColumn(web, wikiPageBuilder, rightColumnWebPartOptions, membersListBaseViewId);
		wikiPageBuilder.Save();
	}

	private static void ProvisionCommunityPages(SPWeb web, SPList wikiList)
	{
		SPList communityList = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.DiscussionsList);
		SPList communityList2 = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.CategoriesList);
		SPList communityList3 = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.MembersList);
		SPView viewByBaseViewID = CommunityUtils.GetViewByBaseViewID(communityList, "2");
		SPView viewByBaseViewID2 = CommunityUtils.GetViewByBaseViewID(communityList2, "4");
		SPView viewByBaseViewID3 = CommunityUtils.GetViewByBaseViewID(communityList2, "3");
		SPView viewFromListPropertiesByGuid = CommunityUtils.GetViewFromListPropertiesByGuid(communityList, CommunitiesConstants.CommunityDiscussionViewCategoryGuid);
		SPView viewFromListPropertiesByGuid2 = CommunityUtils.GetViewFromListPropertiesByGuid(communityList, CommunitiesConstants.CommunityDiscussionViewCategoryFeaturedPreviewGuid);
		string welcomeContent = string.Format(CultureInfo.CurrentCulture, CommunitiesConstants.WikiPageHtmlDivFormat, new object[2]
		{
			CommunitiesConstants.HomePageWelcomeDivClass,
			SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_CategoriesPage_WelcomeContent, web.UICulture))
		});
		ProvisionCommunityPage(web, wikiList, StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Topic_PageName, web.UICulture), new SPList[1] { communityList }, new SPView[1] { viewByBaseViewID }, RightColumnWebPartOptions.AdminTools, null);
		ProvisionCommunityPage(web, wikiList, StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Category_PageName, web.UICulture), new SPList[3] { communityList2, communityList, communityList }, new SPView[3] { viewByBaseViewID3, viewFromListPropertiesByGuid2, viewFromListPropertiesByGuid }, RightColumnWebPartOptions.AdminTools | RightColumnWebPartOptions.Members, "2", new string[3] { null, "$Resources:spscore,Communities_FeaturedDiscussions_WebPart_Title;", null });
		ProvisionCommunityPage(web, wikiList, StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Categories_PageName, web.UICulture), new SPList[1] { communityList2 }, new SPView[1] { viewByBaseViewID2 }, RightColumnWebPartOptions.Dashboard | RightColumnWebPartOptions.AdminTools | RightColumnWebPartOptions.Members, "2", null, welcomeContent);
		ProvisionCommunityPage(web, wikiList, StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Members_PageName, web.UICulture), new SPList[1] { communityList3 }, new SPView[1] { CommunityUtils.GetViewByBaseViewID(communityList3, "1") }, RightColumnWebPartOptions.MyMembership | RightColumnWebPartOptions.AdminTools | RightColumnWebPartOptions.Join, null);
	}

	private static void RenderRightColumn(SPWeb web, WikiPageBuilder builder, RightColumnWebPartOptions rightColumnWebpartOptions, string membersListBaseViewId)
	{
		builder.StartColumn("width: 33.3%");
		if (rightColumnWebpartOptions.HasFlag(RightColumnWebPartOptions.AdminTools))
		{
			CommunityAdminWebPart communityAdminWebPart = new CommunityAdminWebPart();
			communityAdminWebPart.ChromeType = PartChromeType.None;
			communityAdminWebPart.Title = "$Resources:spscore,CommunityAdmin_WebPart_Title";
			builder.AddWebPart(communityAdminWebPart);
		}
		if (rightColumnWebpartOptions.HasFlag(RightColumnWebPartOptions.Join))
		{
			CommunityJoinWebPart communityJoinWebPart = new CommunityJoinWebPart();
			communityJoinWebPart.ChromeType = PartChromeType.None;
			communityJoinWebPart.Title = "$Resources:spscore,CommunityJoin_WebPart_Title";
			builder.AddWebPart(communityJoinWebPart);
		}
		if (rightColumnWebpartOptions.HasFlag(RightColumnWebPartOptions.Dashboard))
		{
			DashboardWebPart dashboardWebPart = new DashboardWebPart();
			dashboardWebPart.ChromeType = PartChromeType.None;
			dashboardWebPart.Title = "$Resources:spscore,Dashboard_WebPart_Title";
			builder.AddWebPart(dashboardWebPart);
		}
		if (rightColumnWebpartOptions.HasFlag(RightColumnWebPartOptions.MyMembership))
		{
			MyMembershipWebPart myMembershipWebPart = new MyMembershipWebPart();
			myMembershipWebPart.ChromeType = PartChromeType.None;
			myMembershipWebPart.Title = "$Resources:spscore,MyMembership_WebPart_Title";
			builder.AddWebPart(myMembershipWebPart);
		}
		if (rightColumnWebpartOptions.HasFlag(RightColumnWebPartOptions.Members))
		{
			SPList communityList = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.MembersList);
			if (communityList != null)
			{
				SPView viewByBaseViewID = CommunityUtils.GetViewByBaseViewID(communityList, membersListBaseViewId);
				if (viewByBaseViewID != null)
				{
					builder.AddListViewWebPart(communityList, viewByBaseViewID, null, true);
				}
			}
		}
		if (rightColumnWebpartOptions.HasFlag(RightColumnWebPartOptions.Links))
		{
			BlogLinksWebPart blogLinksWebPart = new BlogLinksWebPart();
			blogLinksWebPart.ChromeType = PartChromeType.None;
			SPList communityList2 = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.DiscussionsList);
			if (communityList2 != null)
			{
				blogLinksWebPart.ListId = communityList2.ID;
				blogLinksWebPart.HideAlertMeLink = true;
				builder.AddWebPart(blogLinksWebPart);
			}
		}
		builder.CloseColumn();
	}

	private static void CustomizeQuickLaunch(SPWeb web)
	{
		SPNavigationNodeCollection sPNavigationNodeCollection = web.Navigation.QuickLaunch;
		SPList sPList = web.Lists.EnsureSitePagesLibrary();
		checked
		{
			if (CommunityUtils.IsCommunitySite(web))
			{
				if (sPNavigationNodeCollection != null)
				{
					for (int num = sPNavigationNodeCollection.Count - 1; num >= 0; num--)
					{
						if (sPNavigationNodeCollection[num] != null)
						{
							sPNavigationNodeCollection[num].Delete();
						}
					}
				}
			}
			else
			{
				SPNavigationNode sPNavigationNode = sPNavigationNodeCollection.AddAsLast(new SPNavigationNode("$Resources:spscore,Community_QuickLaunch", string.Empty));
				sPNavigationNodeCollection = sPNavigationNode.Children;
			}
			string url = sPList.RootFolder.Url + "/" + StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Home_PageName, web.UICulture) + ".aspx";
			sPNavigationNodeCollection.AddAsLast(new SPNavigationNode("$Resources:spscore,Home_QuickLaunch", url));
			string url2 = sPList.RootFolder.Url + "/" + StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Categories_PageName, web.UICulture) + ".aspx";
			sPNavigationNodeCollection.AddAsLast(new SPNavigationNode("$Resources:spscore,Categories_QuickLaunch", url2));
			string url3 = sPList.RootFolder.Url + "/" + StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Members_PageName, web.UICulture) + ".aspx";
			sPNavigationNodeCollection.AddAsLast(new SPNavigationNode("$Resources:spscore,Members_QuickLaunch", url3));
			string url4 = sPList.RootFolder.Url + "/" + StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_AboutUs_PageName, web.UICulture) + ".aspx";
			sPNavigationNodeCollection.AddAsLast(new SPNavigationNode("$Resources:spscore,About_QuickLaunch", url4));
		}
	}

	private static void CleanupQuickLaunch(SPWeb web)
	{
		if (CommunityUtils.IsCommunitySite(web))
		{
			return;
		}
		SPNavigationNodeCollection quickLaunch = web.Navigation.QuickLaunch;
		if (quickLaunch == null)
		{
			return;
		}
		checked
		{
			for (int num = quickLaunch.Count - 1; num >= 0; num--)
			{
				if (quickLaunch[num] != null && quickLaunch[num].Title.Equals(SPUtility.GetLocalizedString("$Resources:spscore,Community_QuickLaunch", null, (uint)CultureInfo.CurrentUICulture.LCID), StringComparison.CurrentCulture))
				{
					quickLaunch[num].Delete();
					break;
				}
			}
		}
	}

	private void ToggleListsAllowDeletion(SPWeb web, bool allowDeletion)
	{
		FunctionalityEnablers.CommunityListType[] array = new FunctionalityEnablers.CommunityListType[5]
		{
			FunctionalityEnablers.CommunityListType.DiscussionsList,
			FunctionalityEnablers.CommunityListType.MembersList,
			FunctionalityEnablers.CommunityListType.CategoriesList,
			FunctionalityEnablers.CommunityListType.BadgesList,
			FunctionalityEnablers.CommunityListType.AbuseReportsList
		};
		foreach (FunctionalityEnablers.CommunityListType communityListType in array)
		{
			SPList communityList = FunctionalityEnablers.GetCommunityList(web, communityListType);
			ToggleListAllowDeletion(communityList, allowDeletion);
			if (communityListType == FunctionalityEnablers.CommunityListType.DiscussionsList)
			{
				FunctionalityEnablers.UpdateMemberField(communityList, required: false);
			}
		}
	}

	private static void ToggleListAllowDeletion(SPList list, bool allowDeletion)
	{
		if (list != null && list.AllowDeletion != allowDeletion)
		{
			list.AllowDeletion = allowDeletion;
			list.Update();
		}
	}

	private static void DeactivateDependentFeatures(SPWeb web)
	{
		Guid[] array = new Guid[4]
		{
			CommunitiesConstants.DiscussionBoardList_FeatureId,
			CommunitiesConstants.MembersList_FeatureId,
			CommunitiesConstants.CategoriesList_FeatureId,
			CommunitiesConstants.AbuseReportsList_FeatureId
		};
		Guid[] array2 = array;
		foreach (Guid featureId in array2)
		{
			try
			{
				web.Features.Remove(featureId, force: true);
			}
			catch (InvalidOperationException)
			{
			}
		}
	}
}
