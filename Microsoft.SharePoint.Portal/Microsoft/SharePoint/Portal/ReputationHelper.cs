using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal static class ReputationHelper
{
	internal static void DisableReputation(SPList list)
	{
		HideAllReputationFields(list);
		SetExperience(list, string.Empty);
		if (list.BaseTemplate != SPListTemplateType.DiscussionBoard)
		{
			return;
		}
		List<SPView> list2 = new List<SPView>();
		foreach (SPView view in list.Views)
		{
			list2.Add(view);
		}
		FunctionalityEnablers.RemoveFieldsFromViews(new Guid[4]
		{
			CommunitiesConstants.ContentReputation_Popularity_FieldId,
			CommunitiesConstants.ContentReputation_DescendantLikesCount_FieldId,
			CommunitiesConstants.ContentReputation_DescendantRatingsCount_FieldId,
			CommunitiesConstants.ContentReputation_LastRatedOrLikedBy_FieldId
		}, list, list2);
		CommunityUtils.RemoveEventReceiver(list, typeof(CommunityEventReceiver).FullName);
		foreach (SPView item in list2)
		{
			if (item.JSLink != null)
			{
				item.JSLink = item.JSLink.Replace("|sp.ui.communities.js", "");
			}
			item.Update();
		}
	}

	internal static bool ContainsFields(SPList list, List<NGenKeyValuePair<Guid, string>> fields)
	{
		bool result = true;
		SPField sPField = null;
		foreach (NGenKeyValuePair<Guid, string> field in fields)
		{
			sPField = FunctionalityEnablers.TryGetField(list.Fields, field.Key);
			if (sPField == null)
			{
				result = false;
				break;
			}
		}
		return result;
	}

	internal static Control FindNestedControl(string controlID, Control rootControl)
	{
		if (rootControl.ID == controlID)
		{
			return rootControl;
		}
		foreach (Control control2 in rootControl.Controls)
		{
			Control control = FindNestedControl(controlID, control2);
			if (control != null)
			{
				return control;
			}
		}
		return null;
	}

	internal static void EnableReputation(SPList list, string experience, bool upgrade = false)
	{
		BasicReputationHelper.EnableReputation(list, experience, upgrade);
		if (list.BaseTemplate != SPListTemplateType.DiscussionBoard)
		{
			return;
		}
		SPContentType sPContentType = list.ContentTypes[list.ContentTypes.BestMatch(SPBuiltInContentTypeId.Discussion)];
		List<SPView> list2 = new List<SPView>();
		SPView sPView = null;
		foreach (SPView view in list.Views)
		{
			if (view.BaseViewID == "1")
			{
				if (!string.IsNullOrEmpty(view.JSLink))
				{
					sPView = view;
				}
			}
			else
			{
				list2.Add(view);
			}
		}
		if (sPView != null)
		{
			sPView.JSLink = "";
			sPView.Update();
		}
		FunctionalityEnablers.AddFields(new Guid[4]
		{
			CommunitiesConstants.ContentReputation_Popularity_FieldId,
			CommunitiesConstants.ContentReputation_DescendantLikesCount_FieldId,
			CommunitiesConstants.ContentReputation_DescendantRatingsCount_FieldId,
			CommunitiesConstants.ContentReputation_LastRatedOrLikedBy_FieldId
		}, list, new SPContentType[1] { sPContentType }, list2);
		FunctionalityEnablers.EnsureEventReceivers(list);
		foreach (SPView item in list2)
		{
			if (item.JSLink != null)
			{
				item.JSLink += "|sp.ui.communities.js";
			}
			else
			{
				item.JSLink = "sp.ui.communities.js";
			}
			item.Update();
		}
		sPContentType.Update();
	}

	internal static void SwitchReputation(SPList list, string newExperience, string oldExperience)
	{
		List<SPView> list2 = new List<SPView>();
		if (list.BaseTemplate == SPListTemplateType.DiscussionBoard || list.BaseTemplate == SPListTemplateType.Posts)
		{
			foreach (SPView view in list.Views)
			{
				if (list.BaseTemplate != SPListTemplateType.DiscussionBoard || !(view.BaseViewID == "1"))
				{
					list2.Add(view);
				}
			}
		}
		else
		{
			list2.Add(list.Views[list.DefaultView.ID]);
		}
		SPField sPField = null;
		foreach (SPView item in list2)
		{
			bool flag = false;
			List<string> list3 = new List<string>();
			foreach (NGenKeyValuePair<Guid, string> reputationAllField in RatingsFeatureConstants.reputationAllFields)
			{
				bool flag2 = false;
				sPField = FunctionalityEnablers.TryGetField(list.Fields, reputationAllField.Key);
				if (sPField == null)
				{
					continue;
				}
				if (reputationAllField.Value == newExperience && (reputationAllField.Key == RatingsFeatureConstants.RatingsFieldGuid_AverageRating || reputationAllField.Key == RatingsFeatureConstants.RatingsFieldGuid_RatedBy || reputationAllField.Key == RatingsFeatureConstants.RatingsFieldGuid_Ratings || reputationAllField.Key == CommunitiesConstants.ContentReputation_LikesCount_FieldId || reputationAllField.Key == CommunitiesConstants.ContentReputation_LikedBy_FieldId) && !item.ViewFields.Exists(sPField.InternalName))
				{
					item.ViewFields.Add(sPField.InternalName);
					flag = true;
					if (reputationAllField.Key == CommunitiesConstants.ContentReputation_LikesCount_FieldId || reputationAllField.Key == RatingsFeatureConstants.RatingsFieldGuid_AverageRating)
					{
						if (string.IsNullOrEmpty(sPField.JSLink))
						{
							sPField.JSLink = "sp.ui.reputation.js";
							flag2 = true;
						}
						if (sPField.ShowInDisplayForm == false)
						{
							sPField.ShowInDisplayForm = true;
							flag2 = true;
						}
					}
					if (sPField.Id == CommunitiesConstants.ContentReputation_LikedBy_FieldId || sPField.Id == RatingsFeatureConstants.RatingsFieldGuid_RatedBy || sPField.Id == RatingsFeatureConstants.RatingsFieldGuid_Ratings)
					{
						list3.Add(sPField.InternalName);
					}
				}
				else if (reputationAllField.Value == oldExperience && item.ViewFields.Exists(sPField.InternalName))
				{
					if ((reputationAllField.Key == CommunitiesConstants.ContentReputation_LikesCount_FieldId || reputationAllField.Key == RatingsFeatureConstants.RatingsFieldGuid_AverageRating) && sPField.ShowInDisplayForm == true)
					{
						sPField.ShowInDisplayForm = false;
						flag2 = true;
					}
					item.ViewFields.Delete(sPField.InternalName);
					flag = true;
				}
				if (flag2)
				{
					sPField.Update();
				}
			}
			if (flag)
			{
				item.Update();
			}
			if (list3.Count > 0)
			{
				SetViewFieldAttribute(item, list3.ToArray(), "Explicit", bool.TrueString.ToUpperInvariant());
				item.Update();
			}
		}
		for (int i = 0; i < list.Views.Count; i = checked(i + 1))
		{
			SPView sPView2 = list.Views[i];
			if (list.BaseTemplate != SPListTemplateType.DiscussionBoard || !(sPView2.BaseViewID == "1"))
			{
				if (sPView2.JSLink != null)
				{
					sPView2.JSLink += "|sp.ui.communities.js";
				}
				sPView2.Update();
			}
		}
		SetExperience(list, newExperience);
	}

	internal static string GetExperience(SPList list, bool addProperty)
	{
		return BasicReputationHelper.GetExperience(list, addProperty);
	}

	internal static void SetExperience(SPList list, string experience, bool skipIfExists = false)
	{
		BasicReputationHelper.SetExperience(list, experience, skipIfExists);
	}

	internal static void SetViewFieldAttribute(SPView view, string[] fieldNames, string attributeName, string attributeValue)
	{
		BasicReputationHelper.SetViewFieldAttribute(view, fieldNames, attributeName, attributeValue);
	}

	internal static bool ItemCreatedByUser(EventChangeRecord record, SPListItem item, SPUser user)
	{
		bool result = false;
		if (user != null)
		{
			SPFieldUserValue user2 = record.GetUser(item[SPBuiltInFieldId.Author].ToString());
			if (user2 != null && user2.User != null)
			{
				result = user.ID == user2.User.ID;
			}
		}
		return result;
	}

	internal static bool ItemCreatedByUser(EventChangeRecord record, SPList list, int itemId, SPUser user)
	{
		bool result = false;
		if (itemId != 0)
		{
			SPListItem itemById = list.GetItemById(itemId);
			if (itemById != null)
			{
				result = ItemCreatedByUser(record, itemById, user);
			}
		}
		return result;
	}

	internal static bool ItemsCreatedBySameUser(EventChangeRecord record, SPListItem item1, SPListItem item2)
	{
		bool result = false;
		if (item1 != null && item2 != null)
		{
			SPFieldUserValue user = record.GetUser(item1[SPBuiltInFieldId.Author].ToString());
			SPFieldUserValue user2 = record.GetUser(item2[SPBuiltInFieldId.Author].ToString());
			if (user != null && user.User != null && user2 != null && user2.User != null)
			{
				result = user.User.ID == user2.User.ID;
			}
		}
		return result;
	}

	internal static bool ItemsCreatedBySameUser(EventChangeRecord record, string replyAuthor, SPListItem topic)
	{
		bool result = false;
		SPFieldUserValue user = record.GetUser(replyAuthor);
		if (user != null && user.User != null && topic != null)
		{
			SPFieldUserValue user2 = record.GetUser(topic[SPBuiltInFieldId.Author].ToString());
			if (user2 != null && user2.User != null)
			{
				result = user.User.ID == user2.User.ID;
			}
		}
		return result;
	}

	internal static double CalculatePopularity(SPListItem item)
	{
		int num = 0;
		if (item.Fields.Contains(CommunitiesConstants.ContentReputation_DescendantRatingsCount_FieldId))
		{
			num = BaseCommunityEventHandler.ParseAsInt(item[CommunitiesConstants.ContentReputation_DescendantRatingsCount_FieldId]);
		}
		int num2 = 0;
		if (item.Fields.Contains(CommunitiesConstants.ContentReputation_DescendantLikesCount_FieldId))
		{
			num2 = BaseCommunityEventHandler.ParseAsInt(item[CommunitiesConstants.ContentReputation_DescendantLikesCount_FieldId]);
		}
		int num3 = 0;
		if (item.Folder != null)
		{
			num3 = item.Folder.ItemCount;
		}
		double num4 = 1.0;
		if (item.Fields.Contains(SPBuiltInFieldId.Created) && BaseCommunityEventHandler.ParseAsDateTime(item[SPBuiltInFieldId.Created], out var convertedValue))
		{
			SPUser currentUser = item.Web.CurrentUser;
			SPTimeZone sPTimeZone = ((currentUser != null && currentUser.RegionalSettings != null) ? currentUser.RegionalSettings.TimeZone : item.Web.RegionalSettings.TimeZone);
			DateTime dateTime = sPTimeZone?.LocalTimeToUTC(convertedValue) ?? convertedValue;
			DateTime dateTime2 = sPTimeZone?.LocalTimeToUTC(item.Web.Created) ?? item.Web.Created;
			double totalDays = (dateTime - dateTime2).TotalDays;
			num4 = ((totalDays < 1.0) ? 1.0 : totalDays);
		}
		int num5 = checked(num + num2 + 5 * num3);
		return ((num5 > 0) ? Math.Log10(num5) : 0.0) + 0.05 * num4;
	}

	private static void HideAllReputationFields(SPList list)
	{
		bool flag = false;
		SPView sPView = null;
		for (int i = 0; i < list.Views.Count; i = checked(i + 1))
		{
			sPView = list.Views[i];
			SPField sPField = null;
			foreach (NGenKeyValuePair<Guid, string> reputationAllField in RatingsFeatureConstants.reputationAllFields)
			{
				sPField = FunctionalityEnablers.TryGetField(list.Fields, reputationAllField.Key);
				if (sPField != null && sPView.ViewFields.Exists(sPField.InternalName))
				{
					if ((reputationAllField.Key == CommunitiesConstants.ContentReputation_LikesCount_FieldId || reputationAllField.Key == RatingsFeatureConstants.RatingsFieldGuid_AverageRating) && sPField.ShowInDisplayForm == true)
					{
						sPField.ShowInDisplayForm = false;
						sPField.Update();
					}
					sPView.ViewFields.Delete(sPField.InternalName);
					flag = true;
				}
			}
			if (flag)
			{
				sPView.Update();
				flag = false;
			}
		}
	}

	private static int[] GetReputationLevels(Hashtable properties)
	{
		int[] array = new int[5]
		{
			CommunitiesConstants.PeopleReputation_Level1,
			CommunitiesConstants.PeopleReputation_Level2,
			CommunitiesConstants.PeopleReputation_Level3,
			CommunitiesConstants.PeopleReputation_Level4,
			CommunitiesConstants.PeopleReputation_Level5
		};
		if (properties != null && properties.ContainsKey(CommunitiesConstants.levelThresholds))
		{
			string text = properties[CommunitiesConstants.levelThresholds] as string;
			if (!string.IsNullOrEmpty(text))
			{
				string[] array2 = text.Split(';');
				if (array2 != null && array2.Length == 5)
				{
					for (int i = 0; i < 5; i = checked(i + 1))
					{
						if (int.TryParse(array2[i], out var result))
						{
							array[i] = result;
						}
					}
				}
			}
		}
		return array;
	}

	internal static int GetReputationLevel(Hashtable properties, int reputation)
	{
		int result = 0;
		int[] reputationLevels = GetReputationLevels(properties);
		if (reputation > reputationLevels[4])
		{
			result = 5;
		}
		else if (reputation > reputationLevels[3])
		{
			result = 4;
		}
		else if (reputation > reputationLevels[2])
		{
			result = 3;
		}
		else if (reputation > reputationLevels[1])
		{
			result = 2;
		}
		else if (reputation > reputationLevels[0])
		{
			result = 1;
		}
		return result;
	}
}
