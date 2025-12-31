using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

internal static class FunctionalityEnablers
{
	public enum CommunityListType
	{
		None,
		DiscussionsList,
		CategoriesList,
		MembersList,
		BadgesList,
		AbuseReportsList
	}

	public static CommunityListType GetCommunityListType(SPListItem item)
	{
		CommunityListType result = CommunityListType.None;
		if (item.ParentList.TemplateFeatureId == CommunitiesConstants.DiscussionBoardList_FeatureId)
		{
			result = CommunityListType.DiscussionsList;
		}
		else if (item.ParentList.TemplateFeatureId == CommunitiesConstants.CategoriesList_FeatureId)
		{
			result = CommunityListType.CategoriesList;
		}
		else if (item.ParentList.TemplateFeatureId == CommunitiesConstants.MembersList_FeatureId)
		{
			result = CommunityListType.MembersList;
		}
		else if (item.ParentList.TemplateFeatureId == CommunitiesConstants.CustomList_FeatureId)
		{
			result = CommunityListType.BadgesList;
		}
		else if (item.ParentList.TemplateFeatureId == CommunitiesConstants.AbuseReportsList_FeatureId)
		{
			result = CommunityListType.AbuseReportsList;
		}
		return result;
	}

	public static SPList GetCommunityList(SPWeb parentWeb, CommunityListType listType, bool bLogError = true)
	{
		return GetKnownList(parentWeb, GetCommunityListPath(parentWeb, listType), bLogError);
	}

	public static string GetCommunityListRelativePath(SPWeb parentWeb, CommunityListType listType)
	{
		return GetKnownListRelativePath(parentWeb, GetCommunityListPath(parentWeb, listType));
	}

	private static SPList GetKnownList(SPWeb parentWeb, string listPath, bool bLogError = true)
	{
		SPList sPList = null;
		string knownListRelativePath = GetKnownListRelativePath(parentWeb, listPath);
		string text = SPUrlUtility.CombineUrl(parentWeb.Url, knownListRelativePath);
		sPList = TryGetList(parentWeb, text);
		if (bLogError && sPList == null)
		{
			ULS.SendTraceTag(1598744u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, "CommunitySiteFeatureReceiver.GetKnownList failed to find list at: {0}", text);
		}
		return sPList;
	}

	private static string GetCommunityListPath(SPWeb parentWeb, CommunityListType listType)
	{
		string text = string.Empty;
		switch (listType)
		{
		case CommunityListType.DiscussionsList:
			text = "$Resources:spscore,communityDiscussions_Folder";
			break;
		case CommunityListType.MembersList:
			text = "$Resources:spscore,members_Folder";
			break;
		case CommunityListType.CategoriesList:
			text = "$Resources:spscore,categories_Folder";
			break;
		case CommunityListType.BadgesList:
			text = "$Resources:spscore,badges_Folder";
			break;
		case CommunityListType.AbuseReportsList:
			text = "$Resources:spscore,abuseReports_Folder";
			break;
		}
		if (!string.IsNullOrEmpty(text))
		{
			return SPUtility.GetLocalizedString(text, null, parentWeb.Language);
		}
		return null;
	}

	private static string GetKnownListRelativePath(SPWeb parentWeb, string listPath)
	{
		return SPUrlUtility.CombineUrl(SPUtility.GetLocalizedString("$Resources:core,lists_Folder", null, parentWeb.Language), listPath);
	}

	public static SPList EnsureCommunityList(SPWeb parentWeb, CommunityListType listType)
	{
		Guid guid = Guid.Empty;
		LocStringId lsid = LocStringId.Null;
		SPList communityList = GetCommunityList(parentWeb, listType, bLogError: false);
		if (communityList == null)
		{
			switch (listType)
			{
			case CommunityListType.DiscussionsList:
				guid = CommunitiesConstants.DiscussionBoardList_FeatureId;
				lsid = LocStringId.Communities_FeatureActivation_DiscussionListRequiredInWeb;
				break;
			case CommunityListType.MembersList:
				guid = CommunitiesConstants.MembersList_FeatureId;
				lsid = LocStringId.Communities_FeatureActivation_MembersListRequiredInWeb;
				break;
			case CommunityListType.CategoriesList:
				return CreateCategoryList(parentWeb);
			case CommunityListType.AbuseReportsList:
				guid = CommunitiesConstants.AbuseReportsList_FeatureId;
				lsid = LocStringId.Communities_FeatureActivation_AbuseReportsListRequiredInWeb;
				break;
			case CommunityListType.BadgesList:
				return CreateBadgesList(parentWeb);
			}
			if (Guid.Empty != guid)
			{
				try
				{
					if (parentWeb.Features[guid] != null)
					{
						parentWeb.Features.Remove(guid, force: true);
					}
					parentWeb.Features.Add(guid, force: true);
				}
				catch (InvalidOperationException)
				{
				}
				communityList = GetCommunityList(parentWeb, listType);
				if (communityList == null)
				{
					ULS.SendTraceTag(4456655u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, "FunctionalityEnablers.EnsureCommunityList failed to ensure list: {0}", Enum.GetName(typeof(CommunityListType), listType));
					throw new SPException(StringResourceManager.GetString(lsid));
				}
			}
		}
		return communityList;
	}

	private static SPList CreateCategoryList(SPWeb parentWeb)
	{
		SPFeature sPFeature = parentWeb.Features[CommunitiesConstants.CategoriesList_FeatureId];
		if (sPFeature == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_CategoriesListRequired));
		}
		Guid uniqueID = parentWeb.Lists.Add("$Resources:spscore,CategoriesListInstance_Title", "$Resources:spscore,CategoriesListInstance_Desc", GetCommunityListRelativePath(parentWeb, CommunityListType.CategoriesList), CommunitiesConstants.CategoriesList_FeatureId.ToString(), CommunitiesConstants.CategoriesList_TemplateType, "100", SPListTemplate.QuickLaunchOptions.Off);
		SPList sPList = parentWeb.Lists[uniqueID];
		SPField sPField = TryGetField(sPList.Fields, SPBuiltInFieldId.Title);
		SPField sPField2 = TryGetField(sPList.Fields, CommunitiesConstants.CategoriesList_Desc_FieldId);
		SPField sPField3 = TryGetField(sPList.Fields, CommunitiesConstants.CategoriesList_Image_FieldId);
		if (sPField == null || sPField2 == null || sPField3 == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_CategoriesListFieldsMissing));
		}
		sPField.Title = "$Resources:spscore,CategoriesList_TitleFieldName";
		sPField.Description = "$Resources:spscore,CategoriesList_TitleFieldDescription";
		sPField2.Description = "$Resources:spscore,CategoriesList_DescFieldDescription";
		sPField3.Description = "$Resources:spscore,CategoriesList_ImageFieldDescription";
		sPField.Update();
		sPField2.Update();
		sPField3.Update();
		ULS.SendTraceTag(139330u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "FunctionalityEnablers.CreateCategoryList: Categories List Created");
		return sPList;
	}

	public static void EnableCommunityDiscussionListJsLink(SPWeb web)
	{
		SPList communityList = GetCommunityList(web, CommunityListType.DiscussionsList);
		SPViewCollection views = communityList.Views;
		for (int i = 0; i < views.Count; i = checked(i + 1))
		{
			SPView sPView = views[i];
			if (!string.IsNullOrEmpty(sPView.JSLink))
			{
				sPView.JSLink += "|sp.ui.communities.js";
				sPView.Update();
			}
		}
	}

	public static void AddCategoriesFields(SPList parentList, SPContentType[] contentTypes, SPView[] views, SPList categoriesList, out SPFieldLookup categoriesField)
	{
		SPWeb parentWeb = parentList.ParentWeb;
		SPFieldCollection availableFields = parentWeb.AvailableFields;
		SPField sPField = TryGetField(availableFields, CommunitiesConstants.Categories_CategoriesLookup_FieldId);
		if (sPField == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
		}
		categoriesField = sPField as SPFieldLookup;
		if (categoriesField == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_CategoriesFieldMustBeLookup));
		}
		if (!parentList.Fields.Contains(categoriesField.Id))
		{
			categoriesField.LookupList = categoriesList.ID.ToString();
			categoriesField.Required = true;
			parentList.Fields.Add(categoriesField);
		}
		AddFieldToContentTypes(contentTypes, categoriesField);
		AddFieldToViews(views, categoriesField);
	}

	public static void SetupCategoriesListProperties(SPWeb web, SPList categoriesList)
	{
		Hashtable properties = categoriesList.RootFolder.Properties;
		if (properties == null)
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "ItemGone"));
		}
		properties["CategoryPageName"] = StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Category_PageName, web.UICulture);
		categoriesList.FetchPropertyBagForListView = true;
		categoriesList.RootFolder.Update();
		categoriesList.Update();
	}

	public static void AddTopicPageUrlField(SPList parentList, SPContentType[] contentTypes)
	{
		SPWeb parentWeb = parentList.ParentWeb;
		SPField sPField = TryGetField(parentWeb.AvailableFields, new Guid("F841E7C6-0491-449f-86DF-9DAE475E2132"));
		if (sPField == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
		}
		if (sPField != null)
		{
			if (!parentList.Fields.Contains(sPField.Id))
			{
				string strName = parentList.Fields.Add(sPField);
				sPField = parentList.Fields.GetFieldByInternalName(strName);
			}
			AddFieldToContentTypes(contentTypes, sPField);
		}
	}

	public static Guid AddDiscussionListIndex(SPList parentList, Guid primaryFieldID, Guid secondaryFieldID)
	{
		SPFieldCollection fields = parentList.Fields;
		SPField sPField = TryGetField(fields, primaryFieldID);
		SPField sPField2 = TryGetField(fields, secondaryFieldID);
		if (sPField == null || sPField2 == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
		}
		return EnsureCompositeIndex(parentList, sPField, sPField2);
	}

	public static void EnsureCommunityPageNameProperties(SPWeb web, SPList discussionList, SPList membersList)
	{
		discussionList.RootFolder.Properties["CategoryPage"] = StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Category_PageName, web.UICulture);
		discussionList.RootFolder.Properties["HomePage"] = StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Home_PageName, web.UICulture);
		discussionList.RootFolder.Properties["TopicPage"] = StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Topic_PageName, web.UICulture);
		membersList.RootFolder.Properties["MembersPage"] = StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_Members_PageName, web.UICulture);
	}

	public static void AddMembersFields(SPList parentList, SPContentType[] contentTypes, SPList membersList)
	{
		SPWeb parentWeb = parentList.ParentWeb;
		SPFieldCollection availableFields = parentWeb.AvailableFields;
		SPField sPField = TryGetField(availableFields, CommunitiesConstants.Members_MemberLookup_FieldId);
		if (sPField == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
		}
		SPFieldLookup sPFieldLookup = sPField as SPFieldLookup;
		if (!parentList.Fields.Contains(sPFieldLookup.Id))
		{
			sPFieldLookup.LookupList = membersList.ID.ToString();
			sPFieldLookup.Indexed = true;
			sPFieldLookup.RelationshipDeleteBehavior = SPRelationshipDeleteBehavior.Restrict;
			parentList.Fields.Add(sPFieldLookup);
		}
		else
		{
			UpdateMemberField(parentList, required: true);
		}
		AddFieldToContentTypes(contentTypes, sPFieldLookup);
	}

	public static void UpdateMemberField(SPList parentList, bool required)
	{
		SPField sPField = parentList.Fields[CommunitiesConstants.Members_MemberLookup_FieldId];
		if (sPField != null)
		{
			SPFieldLookup sPFieldLookup = sPField as SPFieldLookup;
			sPFieldLookup.RelationshipDeleteBehavior = (required ? SPRelationshipDeleteBehavior.Restrict : SPRelationshipDeleteBehavior.None);
			sPField.Update();
		}
	}

	public static void AddAbuseReportsFields(SPList parentList, SPContentType[] contentTypes, SPList abuseReportsList)
	{
		SPWeb parentWeb = parentList.ParentWeb;
		SPFieldCollection availableFields = parentWeb.AvailableFields;
		SPField sPField = TryGetField(availableFields, CommunitiesConstants.AbuseReports_TitleOrBody_FieldId);
		if (!parentList.Fields.Contains(sPField.Id))
		{
			parentList.Fields.Add(sPField);
		}
		AddFieldToContentTypes(contentTypes, sPField);
		SPField field = TryGetField(availableFields, CommunitiesConstants.AbuseReports_Count_FieldId);
		if (!parentList.Fields.Contains(sPField.Id))
		{
			parentList.Fields.Add(field);
		}
		AddFieldToContentTypes(contentTypes, field);
		SPField sPField2 = TryGetField(availableFields, CommunitiesConstants.AbuseReports_Lookup_FieldId);
		if (sPField2 == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
		}
		SPFieldLookup sPFieldLookup = sPField2 as SPFieldLookup;
		if (!parentList.Fields.Contains(sPFieldLookup.Id))
		{
			sPFieldLookup.LookupList = abuseReportsList.ID.ToString();
			parentList.Fields.Add(sPFieldLookup);
		}
		AddFieldToContentTypes(contentTypes, sPFieldLookup);
		FixUpSecondaryLookupToLookupList(parentList, abuseReportsList, CommunitiesConstants.AbuseReports_Comments_FieldId, CommunitiesConstants.AbuseReportsCommentsLookupFieldName, CommunitiesConstants.AbuseReports_Lookup_FieldId, contentTypes);
		FixUpSecondaryLookupToLookupList(parentList, abuseReportsList, CommunitiesConstants.AbuseReports_Reporter_FieldId, CommunitiesConstants.AbuseReportsReporterLookupFieldName, CommunitiesConstants.AbuseReports_Lookup_FieldId, contentTypes);
	}

	private static void FixUpSecondaryLookupToLookupList(SPList parentList, SPList lookupList, Guid lookupFieldId, string secondaryFieldName, Guid primaryFieldId, SPContentType[] contentTypes)
	{
		string strName = parentList.Fields.AddDependentLookup(secondaryFieldName, primaryFieldId);
		if (!(parentList.Fields.GetFieldByInternalName(strName) is SPFieldLookup sPFieldLookup))
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
		}
		SPField sPField = TryGetField(lookupList.Fields, lookupFieldId);
		if (sPField == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
		}
		sPFieldLookup.AllowDeletion = false;
		sPFieldLookup.LookupField = sPField.InternalName;
		sPFieldLookup.Hidden = true;
		sPFieldLookup.Update();
		AddFieldToContentTypes(contentTypes, sPFieldLookup);
	}

	public static void EnableDisableAbuseReports(SPWeb web, bool bEnable)
	{
		SPList communityList = GetCommunityList(web, CommunityListType.DiscussionsList);
		SPViewCollection views = communityList.Views;
		SPField[] fields = new SPField[4]
		{
			communityList.Fields.GetFieldByInternalName(CommunitiesConstants.AbuseReportsCountFieldName),
			communityList.Fields.GetFieldByInternalName(CommunitiesConstants.AbuseReportsLookupFieldName),
			communityList.Fields.GetFieldByInternalName(CommunitiesConstants.AbuseReportsReporterLookupFieldName),
			communityList.Fields.GetFieldByInternalName(CommunitiesConstants.AbuseReportsCommentsLookupFieldName)
		};
		string[] baseViewIds = new string[4] { "3", "2", "1", "4" };
		SPView abuseReportsView = CommunityUtils.GetAbuseReportsView(communityList);
		if (bEnable)
		{
			AddFieldsToViews(views, fields, baseViewIds);
			if (abuseReportsView == null)
			{
				SPView viewByBaseViewID = CommunityUtils.GetViewByBaseViewID(communityList, "6");
				abuseReportsView = viewByBaseViewID.Clone("$Resources:spscore,Communities_AbuseReportsViewName", viewByBaseViewID.RowLimit, viewByBaseViewID.Paged, bMakeViewDefault: false);
				abuseReportsView.Query += "<Where><Gt><FieldRef Name=\"AbuseReportsCount\"/><Value Type=\"Number\">0</Value></Gt></Where><OrderBy UseIndexForOrderBy=\"TRUE\"><FieldRef Name=\"AbuseReportsCount\" Ascending=\"FALSE\"/></OrderBy>";
				abuseReportsView.ViewFields.Add(CommunitiesConstants.DiscussionTitleOrBodyFieldName);
				abuseReportsView.ViewFields.Add(CommunitiesConstants.AbuseReportsCountFieldName);
				abuseReportsView.JSLink = "core.js|sp.js|sp.ui.discussions.js|sp.ui.communities.js";
				abuseReportsView.Update();
				web.AllProperties[CommunitiesConstants.CommunityAbuseReportsViewGuid] = abuseReportsView.ID.ToString();
			}
			UpdateAbuseReportsCustomAction(web, bAdd: true);
		}
		else
		{
			RemoveFieldsFromViews(views, fields, baseViewIds);
			if (abuseReportsView != null)
			{
				communityList.Views.Delete(abuseReportsView.ID);
				communityList.Update();
				web.AllProperties[CommunitiesConstants.CommunityAbuseReportsViewGuid] = string.Empty;
			}
			UpdateAbuseReportsCustomAction(web, bAdd: false);
		}
	}

	private static void UpdateAbuseReportsCustomAction(SPWeb web, bool bAdd)
	{
		checked
		{
			if (bAdd)
			{
				if (!web.AllProperties.ContainsKey(CommunitiesConstants.CommunityReportAbuseCustomActionGuidKey))
				{
					SPUserCustomAction sPUserCustomAction = web.UserCustomActions.Add();
					sPUserCustomAction.Location = "Microsoft.SharePoint.SiteSettings";
					sPUserCustomAction.Group = "CommunitySettings";
					sPUserCustomAction.Sequence = 12;
					sPUserCustomAction.Title = SPUtility.GetLocalizedString("$Resources:spscore,SiteSettings_ManageReportedContent_Title;", "core", (uint)web.UICulture.LCID);
					sPUserCustomAction.Description = SPUtility.GetLocalizedString("$Resources:spscore,SiteSettings_ManageReportedContent_Tooltip;", "core", (uint)web.UICulture.LCID);
					sPUserCustomAction.Url = CommunityUtils.GetMonitorReportedContentUrl(web);
					sPUserCustomAction.Update();
					web.AllProperties[CommunitiesConstants.CommunityReportAbuseCustomActionGuidKey] = sPUserCustomAction.Id.ToString();
				}
			}
			else
			{
				if (!web.AllProperties.ContainsKey(CommunitiesConstants.CommunityReportAbuseCustomActionGuidKey))
				{
					return;
				}
				string text = web.AllProperties[CommunitiesConstants.CommunityReportAbuseCustomActionGuidKey].ToString();
				if (!string.IsNullOrEmpty(text))
				{
					SPUserCustomAction sPUserCustomAction2 = web.UserCustomActions[new Guid(text)];
					if (sPUserCustomAction2 != null)
					{
						sPUserCustomAction2.Delete();
						web.AllProperties.Remove(CommunitiesConstants.CommunityReportAbuseCustomActionGuidKey);
					}
				}
			}
		}
	}

	private static SPList CreateBadgesList(SPWeb parentWeb)
	{
		Guid uniqueID = parentWeb.Lists.Add("$Resources:spscore,BadgesListInstance_Title", "$Resources:spscore,BadgesListInstance_Desc", GetCommunityListRelativePath(parentWeb, CommunityListType.BadgesList), CommunitiesConstants.CustomList_FeatureId.ToString(), 100, "100", SPListTemplate.QuickLaunchOptions.Off);
		SPList sPList = parentWeb.Lists[uniqueID];
		sPList.AllowDeletion = false;
		sPList.Hidden = true;
		SPField sPField = TryGetField(sPList.Fields, SPBuiltInFieldId.Title);
		sPField.Title = "$Resources:spscore,BadgesList_TitleFieldName";
		sPField.Update();
		sPList.Update();
		ULS.SendTraceTag(919181u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "FunctionalityEnablers.EnsureBadgesList: Badges List Created");
		return sPList;
	}

	public static void AddBadgesFields(SPList membersList, SPList badgesList)
	{
		SPFieldCollection availableFields = membersList.ParentWeb.AvailableFields;
		SPField sPField = TryGetField(availableFields, CommunitiesConstants.CommunityMembership_GiftedBadgeLookup_FieldId);
		if (sPField == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_GiftedBadgesFieldsMissing));
		}
		SPFieldLookup sPFieldLookup = sPField as SPFieldLookup;
		if (!membersList.Fields.Contains(sPFieldLookup.Id))
		{
			sPFieldLookup.LookupList = badgesList.ID.ToString();
			sPFieldLookup.Indexed = true;
			membersList.Fields.Add(sPFieldLookup);
		}
		SPField sPField2 = TryGetField(availableFields, CommunitiesConstants.CommunityMembership_GiftedBadgeText_FieldId);
		if (sPField2 == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_GiftedBadgesFieldsMissing));
		}
		SPFieldText sPFieldText = sPField2 as SPFieldText;
		if (!membersList.Fields.Contains(sPFieldText.Id))
		{
			membersList.Fields.Add(sPFieldText);
		}
		SPContentType sPContentType = membersList.ContentTypes[membersList.ContentTypes.BestMatch(new SPContentTypeId(CommunitiesConstants.CommunityMember_ContentTypeId))];
		SPContentType[] contentTypes = new SPContentType[1] { sPContentType };
		AddFieldToContentTypes(contentTypes, sPFieldLookup);
		AddFieldToContentTypes(contentTypes, sPFieldText);
		sPContentType.Update();
		for (int i = 0; i < membersList.Views.Count; i = checked(i + 1))
		{
			SPView sPView = membersList.Views[i];
			if (sPView.BaseViewID == "4")
			{
				AddFieldToViews(new SPView[1] { sPView }, sPFieldLookup);
			}
			else
			{
				AddFieldToViews(new SPView[1] { sPView }, sPFieldText);
			}
			sPView.Update();
		}
	}

	public static void AddCommunityContentReputationFields(SPList parentList, SPContentType[] contentTypes, SPView[] views)
	{
		AddFields(new Guid[3]
		{
			CommunitiesConstants.ContentReputation_Popularity_FieldId,
			CommunitiesConstants.ContentReputation_DescendantLikesCount_FieldId,
			CommunitiesConstants.ContentReputation_DescendantRatingsCount_FieldId
		}, parentList, contentTypes, views);
		AddFields(new Guid[1] { CommunitiesConstants.ContentReputation_LastRatedOrLikedBy_FieldId }, parentList, null);
		SPField sPField = TryGetField(parentList.Fields, CommunitiesConstants.ContentReputation_DescendantLikesCount_FieldId);
		SPView viewByBaseViewId = parentList.Views.GetViewByBaseViewId("5".ToString());
		if (sPField != null && viewByBaseViewId != null)
		{
			int index = ((viewByBaseViewId.ViewFields.Count >= 2) ? checked(viewByBaseViewId.ViewFields.Count - 2) : 0);
			AddFieldToView(viewByBaseViewId, sPField, index);
		}
	}

	public static void AddCommunityAuthorReputationLookupFields(SPList parentList, SPContentType[] contentTypes, SPView[] views)
	{
		FixupReputationSecondaryLookups(parentList, contentTypes, views);
	}

	public static void AddCommonContentReputationFields(SPList parentList, SPContentType[] contentTypes, SPView[] views)
	{
		SPView[] views2 = null;
		SPView[] views3 = null;
		string experience = ReputationHelper.GetExperience(parentList, addProperty: true);
		if (string.Compare(experience, "Ratings", StringComparison.OrdinalIgnoreCase) == 0)
		{
			views3 = views;
		}
		else
		{
			views2 = views;
		}
		AddFields(new Guid[2]
		{
			CommunitiesConstants.ContentReputation_LikesCount_FieldId,
			CommunitiesConstants.ContentReputation_LikedBy_FieldId
		}, parentList, contentTypes, views2);
		AddFields(new Guid[4]
		{
			RatingsFeatureConstants.RatingsFieldGuid_AverageRating,
			RatingsFeatureConstants.RatingsFieldGuid_RatingCount,
			RatingsFeatureConstants.RatingsFieldGuid_RatedBy,
			RatingsFeatureConstants.RatingsFieldGuid_Ratings
		}, parentList, contentTypes, views3);
	}

	internal static void AddFeedIntegrationFields(SPList parentList)
	{
		if (!parentList.Fields.Contains(CommunityUtils.HashTagsFieldGuid))
		{
			parentList.Fields.AddFieldAsXml(CreateFieldXml("HashTags", string.Empty, CommunityUtils.HashTagsFieldInternalName, CommunityUtils.HashTagsFieldInternalName, CommunityUtils.HashTagsFieldGuid.ToString(), "TaxonomyFieldTypeMulti", hidden: true));
			if (parentList.Fields.GetFieldByInternalName(CommunityUtils.HashTagsFieldInternalName) is TaxonomyField taxonomyField)
			{
				taxonomyField.TermSetId = CommunityUtils.HashTagsTermSetId;
				taxonomyField.AllowMultipleValues = true;
				taxonomyField.ShowInDisplayForm = false;
				taxonomyField.ShowInNewForm = false;
				taxonomyField.ShowInEditForm = false;
				taxonomyField.ShowInViewForms = false;
				taxonomyField.Hidden = true;
				taxonomyField.Update();
			}
			else
			{
				ULS.SendTraceTag(2476122u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "FunctionalityEnablers.AddFeedIntegrationFields: Failed to create the hashtag field");
			}
		}
	}

	private static string CreateFieldXml(string displayName, string description, string staticName, string internalName, string fieldGuid, string type, bool hidden)
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Field");
		xmlElement.SetAttribute("Type", type);
		xmlElement.SetAttribute("DisplayName", displayName);
		xmlElement.SetAttribute("StaticName", staticName);
		xmlElement.SetAttribute("Name", internalName);
		xmlElement.SetAttribute("ID", fieldGuid);
		xmlElement.SetAttribute("Description", description);
		xmlElement.SetAttribute("CanToggleHidden", "TRUE");
		xmlElement.SetAttribute("Hidden", hidden ? "TRUE" : "FALSE");
		return xmlElement.OuterXml;
	}

	private static List<NGenKeyValuePair<string, string>> GetReputationCustomPropertiesDefaults(uint lcid)
	{
		List<NGenKeyValuePair<string, string>> list = new List<NGenKeyValuePair<string, string>>();
		list.Add(new NGenKeyValuePair<string, string>(CommunitiesConstants.achievementPointsEnabled, bool.TrueString));
		list.Add(new NGenKeyValuePair<string, string>(CommunitiesConstants.displayAchievementAsImage, bool.TrueString));
		list.Add(new NGenKeyValuePair<string, string>(CommunitiesConstants.achievementPoints, ReputationConstants.PeopleReputationScores.NewPost + ";" + ReputationConstants.PeopleReputationScores.Reply + ";" + ReputationConstants.PeopleReputationScores.Like + ";" + ReputationConstants.PeopleReputationScores.BestResponse));
		list.Add(new NGenKeyValuePair<string, string>(CommunitiesConstants.levelThresholds, CommunitiesConstants.PeopleReputation_Level1 + ";" + CommunitiesConstants.PeopleReputation_Level2 + ";" + CommunitiesConstants.PeopleReputation_Level3 + ";" + CommunitiesConstants.PeopleReputation_Level4 + ";" + CommunitiesConstants.PeopleReputation_Level5));
		list.Add(new NGenKeyValuePair<string, string>(CommunitiesConstants.level1Text, SPUtility.GetLocalizedString("$Resources:spscore,PeopleReputation_Level1Text", null, lcid)));
		list.Add(new NGenKeyValuePair<string, string>(CommunitiesConstants.level2Text, SPUtility.GetLocalizedString("$Resources:spscore,PeopleReputation_Level2Text", null, lcid)));
		list.Add(new NGenKeyValuePair<string, string>(CommunitiesConstants.level3Text, SPUtility.GetLocalizedString("$Resources:spscore,PeopleReputation_Level3Text", null, lcid)));
		list.Add(new NGenKeyValuePair<string, string>(CommunitiesConstants.level4Text, SPUtility.GetLocalizedString("$Resources:spscore,PeopleReputation_Level4Text", null, lcid)));
		list.Add(new NGenKeyValuePair<string, string>(CommunitiesConstants.level5Text, SPUtility.GetLocalizedString("$Resources:spscore,PeopleReputation_Level5Text", null, lcid)));
		return list;
	}

	public static void EnsureContentReputationCustomProperties(SPList parentList)
	{
		bool flag = false;
		Hashtable properties = parentList.RootFolder.Properties;
		foreach (NGenKeyValuePair<string, string> reputationCustomPropertiesDefault in GetReputationCustomPropertiesDefaults(checked((uint)parentList.ParentWeb.UICulture.LCID)))
		{
			if (!properties.ContainsKey(reputationCustomPropertiesDefault.Key))
			{
				properties.Add(reputationCustomPropertiesDefault.Key, reputationCustomPropertiesDefault.Value);
				flag = true;
			}
		}
		if (flag)
		{
			parentList.RootFolder.Update();
		}
	}

	public static void EnsureEventReceivers(SPList parentList)
	{
		string fullName = Assembly.GetExecutingAssembly().FullName;
		string fullName2 = typeof(CommunityEventReceiver).FullName;
		AddEventReceiver(parentList, SPEventReceiverType.ItemAdding, fullName, fullName2);
		AddEventReceiver(parentList, SPEventReceiverType.ItemUpdating, fullName, fullName2);
		AddEventReceiver(parentList, SPEventReceiverType.ItemDeleting, fullName, fullName2);
		AddEventReceiver(parentList, SPEventReceiverType.ItemAdded, fullName, fullName2);
		AddEventReceiver(parentList, SPEventReceiverType.ItemUpdated, fullName, fullName2);
		AddEventReceiver(parentList, SPEventReceiverType.ItemDeleted, fullName, fullName2);
	}

	public static void EnsureMembersListPreEventReceiver(SPList membersList)
	{
		string fullName = Assembly.GetExecutingAssembly().FullName;
		string fullName2 = typeof(MembersListPreEventReceiver).FullName;
		AddEventReceiver(membersList, SPEventReceiverType.ItemUpdating, fullName, fullName2);
	}

	public static void EnableSearchRedirection(SPContentType messageContentType)
	{
		messageContentType.DisplayFormUrl = SPUtility.ContextLayoutsFolder + "/CommunitySearchRedirector.aspx";
	}

	public static void EnsureDefaultCategories(SPList categoriesList, SPWeb web)
	{
		if (categoriesList == null)
		{
			throw new ArgumentNullException("categoriesList");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (categoriesList.Items.Count == 0)
		{
			SPListItem sPListItem = categoriesList.AddItem();
			sPListItem[SPBuiltInFieldId.Title] = SPUtility.GetLocalizedString("$Resources:spscore,CategoriesList_DefaultCategory_Title", null, web.Language);
			sPListItem[CommunitiesConstants.CategoriesList_Desc_FieldId] = SPUtility.GetLocalizedString("$Resources:spscore,CategoriesList_DefaultCategory_Desc", null, web.Language);
			sPListItem.Update();
			ULS.SendTraceTag(2369361u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "FunctionalityEnablers.EnsureDefaultCategories: Default categories created");
		}
		else
		{
			ULS.SendTraceTag(2369362u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "FunctionalityEnablers.EnsureDefaultCategories: Existing categories present. No default category created.");
		}
	}

	public static void EnsureDefaultBadges(SPList badgesList, SPWeb web)
	{
		if (badgesList == null)
		{
			throw new ArgumentNullException("badgesList");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (badgesList.Items.Count == 0)
		{
			SPListItem sPListItem = badgesList.AddItem();
			SPListItem sPListItem2 = badgesList.AddItem();
			sPListItem[SPBuiltInFieldId.Title] = SPUtility.GetLocalizedString("$Resources:spscore,BadgesList_DefaultBadge1", null, web.Language);
			sPListItem2[SPBuiltInFieldId.Title] = SPUtility.GetLocalizedString("$Resources:spscore,BadgesList_DefaultBadge2", null, web.Language);
			sPListItem.Update();
			sPListItem2.Update();
			ULS.SendTraceTag(2369363u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "FunctionalityEnablers.EnsureDefaultBadges: Default badges created");
		}
		else
		{
			ULS.SendTraceTag(2369364u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "FunctionalityEnablers.EnsureDefaultBadges: Existing badges present. No default badges created.");
		}
	}

	private static void AddFields(Guid[] fields, SPList parentList, SPContentType[] contentTypes, SPView[] views = null)
	{
		SPWeb parentWeb = parentList.ParentWeb;
		SPFieldCollection availableFields = parentWeb.AvailableFields;
		foreach (Guid fieldId in fields)
		{
			SPField sPField = TryGetField(availableFields, fieldId);
			if (sPField == null)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
			}
			if (!parentList.Fields.Contains(sPField.Id))
			{
				parentList.Fields.Add(sPField);
			}
			AddFieldToContentTypes(contentTypes, sPField);
			if (views != null)
			{
				AddFieldToViews(views, sPField);
			}
		}
	}

	internal static void AddFields(Guid[] fields, SPList parentList, SPContentType[] contentTypes, IEnumerable<SPView> views)
	{
		SPWeb parentWeb = parentList.ParentWeb;
		SPFieldCollection availableFields = parentWeb.AvailableFields;
		foreach (Guid fieldId in fields)
		{
			SPField sPField = TryGetField(availableFields, fieldId);
			if (sPField == null)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
			}
			if (!parentList.Fields.Contains(sPField.Id))
			{
				parentList.Fields.Add(sPField);
			}
			AddFieldToContentTypes(contentTypes, sPField);
			if (views != null)
			{
				AddFieldToViews(views, sPField);
			}
		}
	}

	private static void AddEventReceiver(SPList parentList, SPEventReceiverType receiverType, string assembly, string className)
	{
		bool flag = false;
		foreach (SPEventReceiverDefinition eventReceiver in parentList.EventReceivers)
		{
			if (eventReceiver.Type == receiverType && eventReceiver.Assembly == assembly && eventReceiver.Class == className)
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			parentList.EventReceivers.Add(receiverType, assembly, className);
		}
	}

	private static void AddFieldToContentTypes(SPContentType[] contentTypes, SPField field)
	{
		SPFieldLink fieldLink = new SPFieldLink(field);
		if (contentTypes == null)
		{
			return;
		}
		foreach (SPContentType sPContentType in contentTypes)
		{
			if (sPContentType.FieldLinks[field.Id] == null)
			{
				sPContentType.FieldLinks.Add(fieldLink);
			}
		}
	}

	private static void AddFieldToViews(SPView[] views, SPField field)
	{
		foreach (SPView sPView in views)
		{
			if (sPView != null && !sPView.ViewFields.Exists(field.InternalName))
			{
				sPView.ViewFields.Add(field);
			}
		}
	}

	private static void AddFieldToViews(IEnumerable<SPView> views, SPField field)
	{
		foreach (SPView view in views)
		{
			if (view != null && !view.ViewFields.Exists(field.InternalName))
			{
				view.ViewFields.Add(field);
			}
		}
	}

	internal static void AddFieldToView(SPView view, SPField field, int index)
	{
		if (!view.ViewFields.Exists(field.InternalName))
		{
			view.ViewFields.Add(field);
			if (index > -1 || index < view.ViewFields.Count)
			{
				view.ViewFields.MoveFieldTo(field.StaticName, index);
			}
			view.Update();
		}
	}

	internal static void AddFieldsToViews(SPViewCollection views, SPField[] fields, string[] baseViewIds)
	{
		List<SPView> list = new List<SPView>();
		foreach (SPView view in views)
		{
			if (view == null || Array.IndexOf(baseViewIds, view.BaseViewID) == -1)
			{
				continue;
			}
			bool flag = false;
			foreach (SPField sPField in fields)
			{
				if (!view.ViewFields.Exists(sPField.InternalName))
				{
					view.ViewFields.Add(sPField);
					flag = true;
				}
			}
			if (flag)
			{
				list.Add(view);
			}
		}
		foreach (SPView item in list)
		{
			item.Update();
		}
	}

	private static void RemoveFieldsFromViews(SPViewCollection views, SPField[] fields, string[] baseViewIds)
	{
		List<SPView> list = new List<SPView>();
		foreach (SPView view in views)
		{
			if (view == null || Array.IndexOf(baseViewIds, view.BaseViewID) == -1)
			{
				continue;
			}
			bool flag = false;
			foreach (SPField sPField in fields)
			{
				if (view.ViewFields.Exists(sPField.InternalName))
				{
					view.ViewFields.Delete(sPField);
					flag = true;
				}
			}
			if (flag)
			{
				list.Add(view);
			}
		}
		foreach (SPView item in list)
		{
			item.Update();
		}
	}

	private static Guid EnsureCompositeIndex(SPList parentList, SPField primaryField, SPField secondaryField)
	{
		Guid result = Guid.Empty;
		bool flag = false;
		foreach (SPFieldIndex fieldIndex in parentList.FieldIndexes)
		{
			if (fieldIndex.FieldCount == 2 && fieldIndex.GetField(0).Equals(primaryField.Id) && fieldIndex.GetField(1).Equals(secondaryField.Id))
			{
				result = fieldIndex.Id;
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			result = parentList.FieldIndexes.Add(primaryField, secondaryField);
			string key = "Index:" + primaryField.InternalName + "|" + secondaryField.InternalName;
			parentList.RootFolder.Properties[key] = result.ToString();
		}
		return result;
	}

	private static void FixupReputationSecondaryLookups(SPList parentList, SPContentType[] contentTypes, SPView[] views)
	{
		List<NGenKeyValuePair<Guid, string>> list = new List<NGenKeyValuePair<Guid, string>>();
		list.Add(new NGenKeyValuePair<Guid, string>(CommunitiesConstants.CommunityMembership_ReputationScore_FieldId, CommunitiesConstants.AuthorReputationLookupFieldName));
		list.Add(new NGenKeyValuePair<Guid, string>(CommunitiesConstants.CommunityMembership_NumReplies_FieldId, CommunitiesConstants.AuthorNumOfRepliesLookupFieldName));
		list.Add(new NGenKeyValuePair<Guid, string>(CommunitiesConstants.CommunityMembership_NumDiscussions_FieldId, CommunitiesConstants.AuthorNumOfPostsLookupFieldName));
		list.Add(new NGenKeyValuePair<Guid, string>(CommunitiesConstants.CommunityMembership_NumBestResponses_FieldId, CommunitiesConstants.AuthorNumOfBestResponsesLookupFieldName));
		list.Add(new NGenKeyValuePair<Guid, string>(CommunitiesConstants.CommunityMembership_LastActivity_FieldId, CommunitiesConstants.AuthorLastActivityLookupFieldName));
		list.Add(new NGenKeyValuePair<Guid, string>(SPBuiltInFieldId.Created, CommunitiesConstants.AuthorMemberSinceLookupFieldName));
		list.Add(new NGenKeyValuePair<Guid, string>(CommunitiesConstants.SiteMembership_StatusInt_FieldId, CommunitiesConstants.AuthorMemberStatusIntLookupFieldName));
		list.Add(new NGenKeyValuePair<Guid, string>(CommunitiesConstants.CommunityMembership_GiftedBadgeText_FieldId, CommunitiesConstants.AuthorGiftedBadgeLookupFieldName));
		foreach (NGenKeyValuePair<Guid, string> item in list)
		{
			FixUpSecondaryLookup(parentList, item.Key, item.Value, CommunitiesConstants.Members_MemberLookup_FieldId, contentTypes, views);
		}
	}

	private static void FixUpSecondaryLookup(SPList parentList, Guid lookupFieldId, string secondaryFieldName, Guid primaryFieldId, SPContentType[] contentTypes, SPView[] views)
	{
		string strName = parentList.Fields.AddDependentLookup(secondaryFieldName, primaryFieldId);
		if (!(parentList.Fields.GetFieldByInternalName(strName) is SPFieldLookup sPFieldLookup))
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
		}
		SPList communityList = GetCommunityList(parentList.ParentWeb, CommunityListType.MembersList);
		SPField sPField = TryGetField(communityList.Fields, lookupFieldId);
		if (sPField == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
		}
		sPFieldLookup.LookupField = sPField.InternalName;
		sPFieldLookup.AllowDeletion = false;
		sPFieldLookup.Hidden = true;
		sPFieldLookup.Update();
		AddFieldToContentTypes(contentTypes, sPFieldLookup);
		AddFieldToViews(views, sPFieldLookup);
	}

	internal static void FixUpLikesFieldJSLink(SPWeb web)
	{
		SPList communityList = GetCommunityList(web, CommunityListType.DiscussionsList);
		SPField sPField = TryGetField(communityList.Fields, CommunitiesConstants.ContentReputation_LikesCount_FieldId);
		sPField.JSLink = "sp.ui.reputation.js";
		sPField.Update();
	}

	internal static void GetDiscussionListViews(SPList discussionList, out SPView subjectView, out SPView flatView, out SPView threadedView, out SPView repliesView, out SPView featuredView)
	{
		subjectView = null;
		flatView = null;
		threadedView = null;
		repliesView = null;
		featuredView = null;
		foreach (SPView view in discussionList.Views)
		{
			switch (view.BaseViewID)
			{
			case "3":
				subjectView = view;
				break;
			case "2":
				flatView = view;
				break;
			case "1":
				threadedView = view;
				break;
			case "4":
				repliesView = view;
				break;
			case "7":
				featuredView = view;
				break;
			}
		}
	}

	internal static void RemoveFieldsFromViews(Guid[] fields, SPList parentList, SPView[] views)
	{
		SPWeb parentWeb = parentList.ParentWeb;
		SPFieldCollection availableFields = parentWeb.AvailableFields;
		foreach (Guid fieldId in fields)
		{
			SPField sPField = TryGetField(availableFields, fieldId);
			if (sPField == null)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
			}
			foreach (SPView sPView in views)
			{
				if (sPView != null && sPView.ViewFields.Exists(sPField.InternalName))
				{
					sPView.ViewFields.Delete(sPField);
				}
			}
		}
	}

	internal static void RemoveFieldsFromViews(Guid[] fields, SPList parentList, IEnumerable<SPView> views)
	{
		SPWeb parentWeb = parentList.ParentWeb;
		SPFieldCollection availableFields = parentWeb.AvailableFields;
		foreach (Guid fieldId in fields)
		{
			SPField sPField = TryGetField(availableFields, fieldId);
			if (sPField == null)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_SiteLevelFieldsRequired));
			}
			foreach (SPView view in views)
			{
				if (view != null && view.ViewFields.Exists(sPField.InternalName))
				{
					view.ViewFields.Delete(sPField);
				}
			}
		}
	}

	internal static void SetExplicitForViewFields(SPView[] views, string[] fieldNames, bool explicitValue)
	{
		foreach (SPView sPView in views)
		{
			if (sPView != null)
			{
				ReputationHelper.SetViewFieldAttribute(sPView, fieldNames, "Explicit", explicitValue.ToString().ToUpperInvariant());
			}
		}
	}

	internal static SPField TryGetField(SPFieldCollection fieldCollection, Guid fieldId)
	{
		SPField result = null;
		Exception ex = null;
		try
		{
			result = fieldCollection[fieldId];
		}
		catch (ArgumentException ex2)
		{
			ex = ex2;
		}
		if (ex != null)
		{
			ULS.SendTraceTag(139331u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "FunctionalityEnablers.TryGetField failed: {0}", ex.ToString());
			result = null;
		}
		return result;
	}

	internal static SPList TryGetList(SPWeb parentWeb, string url)
	{
		SPList result = null;
		Exception ex = null;
		try
		{
			result = parentWeb.GetList(url);
		}
		catch (DirectoryNotFoundException ex2)
		{
			ex = ex2;
		}
		catch (FileNotFoundException ex3)
		{
			ex = ex3;
		}
		catch (ArgumentException ex4)
		{
			ex = ex4;
		}
		if (ex != null)
		{
			ULS.SendTraceTag(139332u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunitySiteFeatureReceiver.TryGetList failed: {0}", ex.ToString());
			result = null;
		}
		return result;
	}

	internal static void UpdateDiscussionCategoryViewQueries(SPView discussionsByCategoryView, SPView categoryFeaturedFull, SPView categoryFeaturedPreview, Guid categoryRecentIndex, Guid categoryFeaturedIndex)
	{
		discussionsByCategoryView.Query = string.Format(CultureInfo.InvariantCulture, "<OrderBy Override=\"TRUE\" UseIndexForOrderBy=\"TRUE\" /><WithIndex ID=\"{0}\"><And>{1}{2}</And></WithIndex>", new object[3] { categoryRecentIndex, "<Eq><FieldRef LookupId=\"TRUE\" Name=\"CategoriesLookup\"/><Value Type=\"Number\">{CategoryID}</Value></Eq>", "<Geq><FieldRef Name=\"DiscussionLastUpdated\"/><Value Type=\"DateTime\" StorageTZ=\"TRUE\">1900-01-01T00:00:00Z</Value></Geq>" });
		categoryFeaturedFull.Query = string.Format(CultureInfo.InvariantCulture, "<OrderBy Override=\"TRUE\" UseIndexForOrderBy=\"TRUE\" /><WithIndex ID=\"{0}\"><And>{1}{2}</And></WithIndex>", new object[3] { categoryFeaturedIndex, "<Eq><FieldRef LookupId=\"TRUE\" Name=\"CategoriesLookup\"/><Value Type=\"Number\">{CategoryID}</Value></Eq>", "<Eq><FieldRef Name=\"IsFeatured\"></FieldRef><Value Type=\"Integer\">1</Value></Eq>" });
		categoryFeaturedPreview.Query = categoryFeaturedFull.Query;
	}

	internal static void SetupWebIndexedProperties(SPWeb web)
	{
		SPList communityList = GetCommunityList(web, CommunityListType.DiscussionsList);
		SPList communityList2 = GetCommunityList(web, CommunityListType.MembersList);
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.WexLegacyCommunityTimeUpdate))
		{
			web.AllProperties["Community_TopicsCount"] = communityList.RootFolder.ItemCount.ToString(CultureInfo.InvariantCulture);
			if (!web.IndexedPropertyKeys.Contains("Community_TopicsCount"))
			{
				web.IndexedPropertyKeys.Add("Community_TopicsCount");
			}
			int num = checked(communityList.ItemCount - communityList.RootFolder.ItemCount);
			web.AllProperties["Community_RepliesCount"] = num.ToString(CultureInfo.InvariantCulture);
			if (!web.IndexedPropertyKeys.Contains("Community_RepliesCount"))
			{
				web.IndexedPropertyKeys.Add("Community_RepliesCount");
			}
		}
		web.AllProperties["Community_MembersCount"] = communityList2.ItemCount.ToString(CultureInfo.InvariantCulture);
		if (!web.IndexedPropertyKeys.Contains("Community_MembersCount"))
		{
			web.IndexedPropertyKeys.Add("Community_MembersCount");
		}
		web.Update();
	}
}
