using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.SharePoint.Portal;

internal class CategoriesListCommunityEventHandler : BaseCommunityEventHandler
{
	internal override Guid[] RequiredFields => new Guid[8]
	{
		CommunitiesConstants.Categories_CategoriesLookup_FieldId,
		SPBuiltInFieldId.LastReplyBy,
		SPBuiltInFieldId.DiscussionLastUpdated,
		SPBuiltInFieldId.ParentFolderId,
		SPBuiltInFieldId.ID,
		SPBuiltInFieldId.Created,
		SPBuiltInFieldId.Author,
		SPBuiltInFieldId.ItemChildCount
	};

	internal override int HandledTemplateType => 108;

	internal override void HandleEvent(SPItemEventProperties properties, EventChangeRecord record)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Update Categories List", TaggingUtilities.ReserveTag(5247175u), TaggingUtilities.ReserveTag(5247177u), TaggingUtilities.ReserveTag(5247180u));
		try
		{
			SPList list = record.GetList("properties");
			if (!CommunityUtils.IsCommunityDiscussionList(list))
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5247176u), "Expected failure. No action performed as it is not a Community Discussion List");
				return;
			}
			SPList list2 = record.GetList("categories", () => FunctionalityEnablers.GetCommunityList(record.Web, FunctionalityEnablers.CommunityListType.CategoriesList));
			if (list2 == null)
			{
				sPReliabilityMonitor.Success();
				return;
			}
			int num = BaseCommunityEventHandler.ParseAsInt(BaseCommunityEventHandler.GetSignificantValue(record[SPBuiltInFieldId.ParentFolderId]));
			bool flag = num == 0;
			SPFieldLookupValue sPFieldLookupValue = null;
			SPFieldLookupValue sPFieldLookupValue2 = null;
			SPFieldLookupValue sPFieldLookupValue3 = null;
			if (flag)
			{
				NGenKeyValuePair<string, string> nGenKeyValuePair = BaseCommunityEventHandler.ParseAsString(record[CommunitiesConstants.Categories_CategoriesLookup_FieldId]);
				sPFieldLookupValue = new SPFieldLookupValue(nGenKeyValuePair.Key);
				sPFieldLookupValue2 = new SPFieldLookupValue(nGenKeyValuePair.Value);
				if (record.EventType == SPEventReceiverType.ItemAdded && string.IsNullOrEmpty(nGenKeyValuePair.Value) && record[SPBuiltInFieldId.ID].Value != null)
				{
					SPListItem listItem = record.GetListItem(list, BaseCommunityEventHandler.ParseAsInt(record[SPBuiltInFieldId.ID].Value));
					if (listItem != null)
					{
						sPFieldLookupValue2 = new SPFieldLookupValue(Convert.ToString(listItem[CommunitiesConstants.Categories_CategoriesLookup_FieldId], CultureInfo.InvariantCulture));
					}
				}
			}
			else
			{
				SPListItem listItem2 = record.GetListItem(list, num);
				if (listItem2.Fields.Contains(CommunitiesConstants.Categories_CategoriesLookup_FieldId))
				{
					string fieldValue = Convert.ToString(listItem2[CommunitiesConstants.Categories_CategoriesLookup_FieldId], CultureInfo.InvariantCulture);
					sPFieldLookupValue3 = new SPFieldLookupValue(fieldValue);
				}
			}
			if (record.EventType == SPEventReceiverType.ItemAdded)
			{
				if (flag && sPFieldLookupValue2.LookupId != 0)
				{
					SPListItem listItem3 = record.GetListItem(list2, sPFieldLookupValue2.LookupId);
					ApplyCategory(record, listItem3);
					if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.WexLegacyCommunityTimeUpdate))
					{
						CommunityUtils.UpdateCategoryNameAndUrlInWebPropertyBag(record.Web, listItem3);
					}
				}
				else if (!flag && sPFieldLookupValue3.LookupId != 0)
				{
					SPListItem listItem4 = record.GetListItem(list2, sPFieldLookupValue3.LookupId);
					ReplyAdded(record, listItem4);
					if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.WexLegacyCommunityTimeUpdate))
					{
						CommunityUtils.UpdateCategoryNameAndUrlInWebPropertyBag(record.Web, listItem4);
					}
				}
				sPReliabilityMonitor.Success();
			}
			else if (record.EventType == SPEventReceiverType.ItemDeleted)
			{
				if (flag && sPFieldLookupValue.LookupId != 0)
				{
					ULS.SendTraceTag(7985231u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "GL_test: Delete topic from category. Old categoryId is: " + sPFieldLookupValue.LookupId);
					SPListItem listItem5 = record.GetListItem(list2, sPFieldLookupValue.LookupId);
					RemoveCategory(record, listItem5);
				}
				else if (!flag && sPFieldLookupValue3.LookupId != 0)
				{
					SPListItem listItem6 = record.GetListItem(list2, sPFieldLookupValue3.LookupId);
					ReplyDeleted(record, listItem6);
				}
				sPReliabilityMonitor.Success();
			}
			else if (record.EventType == SPEventReceiverType.ItemUpdated)
			{
				if (flag && sPFieldLookupValue2.LookupId != sPFieldLookupValue.LookupId)
				{
					if (sPFieldLookupValue2.LookupId != 0)
					{
						SPListItem listItem7 = record.GetListItem(list2, sPFieldLookupValue2.LookupId);
						ApplyCategory(record, listItem7);
					}
					if (sPFieldLookupValue.LookupId != 0)
					{
						SPListItem listItem8 = record.GetListItem(list2, sPFieldLookupValue.LookupId);
						RemoveCategory(record, listItem8);
					}
				}
				sPReliabilityMonitor.Success();
			}
			else
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5247178u), "Expected failure. Invalid record event type.");
				ULS.SendTraceTag(3465299u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CategoriesListCommunityEventHandler.HandleEvent: Invalid record event type");
			}
		}
		catch (Exception ex)
		{
			string text = "Unexpected exception when updating categories list: " + ex.Message;
			sPReliabilityMonitor.UnexpectedFailure(text);
			ULS.SendTraceTag(5247181u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, text);
			throw;
		}
	}

	private static void ApplyCategory(EventChangeRecord record, SPListItem category)
	{
		int num = BaseCommunityEventHandler.ParseAsInt(category[CommunitiesConstants.CategoriesList_TopicCount_FieldId]);
		int num2 = BaseCommunityEventHandler.ParseAsInt(category[CommunitiesConstants.CategoriesList_ReplyCount_FieldId]);
		BaseCommunityEventHandler.ParseAsDateTime(category[CommunitiesConstants.CategoriesList_LastPostDate_FieldId], out var convertedValue);
		int num3 = BaseCommunityEventHandler.ParseAsInt(record[SPBuiltInFieldId.ItemChildCount].Value);
		BaseCommunityEventHandler.ParseAsDateTime(record[SPBuiltInFieldId.DiscussionLastUpdated].Value, out var convertedValue2);
		BaseCommunityEventHandler.ParseAsDateTime(record[SPBuiltInFieldId.Created].Value, out var convertedValue3);
		checked
		{
			category[CommunitiesConstants.CategoriesList_TopicCount_FieldId] = num + 1;
			category[CommunitiesConstants.CategoriesList_ReplyCount_FieldId] = num2 + num3;
			DateTime dateTime = convertedValue;
			object value = null;
			if (convertedValue2.CompareTo(dateTime) > 0)
			{
				dateTime = convertedValue2;
				value = record[SPBuiltInFieldId.LastReplyBy].Value;
			}
			if (convertedValue3.CompareTo(dateTime) > 0)
			{
				dateTime = convertedValue3;
				value = record[SPBuiltInFieldId.Author].Value;
			}
			if (!dateTime.Equals(DateTime.MinValue))
			{
				category[CommunitiesConstants.CategoriesList_LastPostDate_FieldId] = dateTime;
				category[CommunitiesConstants.CategoriesList_LastPostBy_FieldId] = value;
			}
			record.AddDirtyItem(category, incrementListItemVersion: false);
		}
	}

	private static void RemoveCategory(EventChangeRecord record, SPListItem category)
	{
		checked
		{
			try
			{
				ULS.SendTraceTag(7985232u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "GL_test: remove discussion count from category: ");
				int num = BaseCommunityEventHandler.ParseAsInt(category[CommunitiesConstants.CategoriesList_TopicCount_FieldId]);
				int num2 = BaseCommunityEventHandler.ParseAsInt(category[CommunitiesConstants.CategoriesList_ReplyCount_FieldId]);
				int num3 = BaseCommunityEventHandler.ParseAsInt(record[SPBuiltInFieldId.ItemChildCount].Key);
				ULS.SendTraceTag(7985233u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "GL_test: discussion count from category before updated: " + num3);
				category[CommunitiesConstants.CategoriesList_TopicCount_FieldId] = ((num > 0) ? (--num) : 0);
				category[CommunitiesConstants.CategoriesList_ReplyCount_FieldId] = ((num2 > num3) ? (num2 - num3) : 0);
				ULS.SendTraceTag(7985234u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "GL_test: discussion count from category after updated: " + category[CommunitiesConstants.CategoriesList_TopicCount_FieldId]);
				record.AddDirtyItem(category, incrementListItemVersion: false);
			}
			catch (Exception ex)
			{
				string output = "GL_test: Unexpected exception when removing category count: " + ex.Message;
				ULS.SendTraceTag(7985235u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, output);
				throw;
			}
		}
	}

	private static void ReplyAdded(EventChangeRecord record, SPListItem category)
	{
		int num = BaseCommunityEventHandler.ParseAsInt(category[CommunitiesConstants.CategoriesList_ReplyCount_FieldId]);
		category[CommunitiesConstants.CategoriesList_ReplyCount_FieldId] = checked(num + 1);
		category[CommunitiesConstants.CategoriesList_LastPostDate_FieldId] = record[SPBuiltInFieldId.Created].Value;
		category[CommunitiesConstants.CategoriesList_LastPostBy_FieldId] = record[SPBuiltInFieldId.Author].Value;
		record.AddDirtyItem(category, incrementListItemVersion: false);
	}

	private static void ReplyDeleted(EventChangeRecord record, SPListItem category)
	{
		int num = BaseCommunityEventHandler.ParseAsInt(category[CommunitiesConstants.CategoriesList_ReplyCount_FieldId]);
		category[CommunitiesConstants.CategoriesList_ReplyCount_FieldId] = ((num > 0) ? (num = checked(num - 1)) : 0);
		record.AddDirtyItem(category, incrementListItemVersion: false);
	}
}
