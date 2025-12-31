using System;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.SharePoint.Portal;

internal class ReputationCommunityEventHandler : BaseCommunityEventHandler
{
	internal override Guid[] RequiredFields => new Guid[9]
	{
		CommunitiesConstants.ContentReputation_LikesCount_FieldId,
		CommunitiesConstants.ContentReputation_LikedBy_FieldId,
		SPBuiltInFieldId.BestAnswerId,
		CommunitiesConstants.ContentReputation_LastRatedOrLikedBy_FieldId,
		RatingsFeatureConstants.RatingsFieldGuid_Ratings,
		SPBuiltInFieldId.ID,
		SPBuiltInFieldId.Author,
		SPBuiltInFieldId.Created,
		SPBuiltInFieldId.Modified
	};

	internal override int HandledTemplateType => 108;

	internal override void HandleEvent(SPItemEventProperties properties, EventChangeRecord record)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Update Reputation Score", TaggingUtilities.ReserveTag(5247182u), TaggingUtilities.ReserveTag(5247183u), TaggingUtilities.ReserveTag(5247188u));
		try
		{
			SPList list = record.GetList("properties");
			if (!CommunityUtils.IsCommunityDiscussionList(list))
			{
				sPReliabilityMonitor.Success();
				return;
			}
			SPList list2 = record.GetList("members", () => FunctionalityEnablers.GetCommunityList(record.Web, FunctionalityEnablers.CommunityListType.MembersList));
			if (list2 == null || (record.EventType != SPEventReceiverType.ItemAdded && record.EventType != SPEventReceiverType.ItemUpdated && record.EventType != SPEventReceiverType.ItemDeleted))
			{
				return;
			}
			object significantValue = BaseCommunityEventHandler.GetSignificantValue(record[SPBuiltInFieldId.Author]);
			if (significantValue == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5247184u), "Unexpected Failure. Unexpected author for the item (none provided)");
				ULS.SendTraceTag(139269u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "ReputationCommunityEventHandler.HandleEvent: unexpected author for the item (none provided).");
				return;
			}
			SPListItem sPListItem = null;
			sPListItem = ((record.EventType != SPEventReceiverType.ItemAdded) ? BaseCommunityEventHandler.GetAuthor(record, significantValue.ToString(), addMember: false) : BaseCommunityEventHandler.GetAuthor(record, significantValue.ToString(), addMember: true));
			if (sPListItem == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5247185u), "unexpected Member item for the user (none provided).");
				ULS.SendTraceTag(139270u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "ReputationCommunityEventHandler.HandleEvent: unexpected Member item for the user (none provided).");
			}
			else if (record.EventType == SPEventReceiverType.ItemAdded)
			{
				HandleItemAdded(record, list, sPListItem);
				object significantValue2 = BaseCommunityEventHandler.GetSignificantValue(record[SPBuiltInFieldId.Created]);
				UpdateLastActivityDate(record, record.Web.CurrentUser, significantValue2);
				sPReliabilityMonitor.Success();
			}
			else if (record.EventType == SPEventReceiverType.ItemUpdated)
			{
				HandleItemUpdated(record, list, sPListItem);
				object significantValue3 = BaseCommunityEventHandler.GetSignificantValue(record[SPBuiltInFieldId.Modified]);
				UpdateLastActivityDate(record, record.Web.CurrentUser, significantValue3);
				sPReliabilityMonitor.Success();
			}
			else if (record.EventType == SPEventReceiverType.ItemDeleted)
			{
				HandleItemDeleted(record, list, sPListItem);
				sPReliabilityMonitor.Success();
			}
			else
			{
				SPReliabilityMonitorBase.WriteFailureTag(TaggingUtilities.ReserveTag(8914582u), "Expected Failure. Invalid record event");
				ULS.SendTraceTag(3465301u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "ReputationCommunityEventHandler.HandleEvent: Invalid record event type");
			}
		}
		catch (Exception ex)
		{
			string text = "Unexpected exception when updating reputation score: " + ex.Message;
			sPReliabilityMonitor.UnexpectedFailure(text);
			ULS.SendTraceTag(5247189u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, text);
			throw;
		}
	}

	internal override void HandlePreEvent(EventChangeRecord record, SPItemEventProperties properties)
	{
		if (properties.EventType == SPEventReceiverType.ItemAdding && CommunityUtils.IsCommunityDiscussionList(properties.List))
		{
			SPListItem author = BaseCommunityEventHandler.GetAuthor(record, properties.CurrentUserId.ToString(CultureInfo.InvariantCulture), addMember: false);
			if (author == null)
			{
				ULS.SendTraceTag(1872150u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ReputationCommunityEventHandler.HandlePreEvent: unexpected Member item for the user (none provided).");
			}
			else
			{
				properties.AfterProperties[CommunitiesConstants.MemberLookupFieldName] = author.ID;
			}
		}
	}

	private static void HandleItemAdded(EventChangeRecord record, SPList list, SPListItem memberItem)
	{
		int num = BaseCommunityEventHandler.ParseAsInt(record[SPBuiltInFieldId.ID].Value);
		SPListItem sPListItem = null;
		if (num == 0)
		{
			ULS.SendTraceTag(292108u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ReputationCommunityEventHandler.HandleEvent: unexpected item (none provided).");
		}
		else
		{
			sPListItem = record.GetListItem(list, num);
			if (sPListItem == null)
			{
				ULS.SendTraceTag(292109u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ReputationCommunityEventHandler.HandleEvent: unexpected item (none provided).");
			}
			else
			{
				SPListItem sPListItem2 = sPListItem;
				if (sPListItem2.Fields.Contains(CommunitiesConstants.Categories_CategoriesLookup_FieldId) && sPListItem2[CommunitiesConstants.Members_MemberLookup_FieldId] == null)
				{
					sPListItem2[CommunitiesConstants.Members_MemberLookup_FieldId] = memberItem.ID;
					record.AddDirtyItem(sPListItem2);
				}
			}
		}
		int num2 = BaseCommunityEventHandler.ParseAsInt(BaseCommunityEventHandler.GetSignificantValue(record[SPBuiltInFieldId.ParentFolderId]));
		SPListItem sPListItem3 = null;
		if (num2 != 0)
		{
			sPListItem3 = record.GetListItem(list, num2);
			if (sPListItem3 == null)
			{
				ULS.SendTraceTag(139272u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ReputationCommunityEventHandler.HandleEvent: unexpected parent folder of the item (none provided).");
			}
			else
			{
				HandleReplyAdded(record, list, sPListItem, sPListItem3, memberItem);
			}
		}
		else
		{
			HandleTopicAdded(record, list, memberItem);
		}
	}

	private static void HandleReplyAdded(EventChangeRecord record, SPList list, SPListItem item, SPListItem parentFolder, SPListItem memberItem)
	{
		int num = BaseCommunityEventHandler.ParseAsInt(memberItem[CommunitiesConstants.CommunityMembership_NumReplies_FieldId]);
		memberItem[CommunitiesConstants.CommunityMembership_NumReplies_FieldId] = (num = checked(num + 1));
		if (!ReputationHelper.ItemsCreatedBySameUser(record, item, parentFolder) && CommunityReputationConstants.GetAchievementPointSystemEnabled(list))
		{
			BaseCommunityEventHandler.AdjustReputationScore(memberItem, CommunityReputationConstants.GetPeopleReputationScores(list).Reply);
		}
		record.AddDirtyItem(memberItem);
	}

	private static void HandleTopicAdded(EventChangeRecord record, SPList list, SPListItem memberItem)
	{
		int num = BaseCommunityEventHandler.ParseAsInt(memberItem[CommunitiesConstants.CommunityMembership_NumDiscussions_FieldId]);
		memberItem[CommunitiesConstants.CommunityMembership_NumDiscussions_FieldId] = (num = checked(num + 1));
		if (CommunityReputationConstants.GetAchievementPointSystemEnabled(list))
		{
			BaseCommunityEventHandler.AdjustReputationScore(memberItem, CommunityReputationConstants.GetPeopleReputationScores(list).NewPost);
		}
		record.AddDirtyItem(memberItem);
	}

	private static void HandleItemUpdated(EventChangeRecord record, SPList list, SPListItem memberItem)
	{
		int itemId = BaseCommunityEventHandler.ParseAsInt(BaseCommunityEventHandler.GetSignificantValue(record[SPBuiltInFieldId.ID]));
		HandleLikesChange(record, list, memberItem, itemId);
		HandleRatingsChange(record, list, memberItem, itemId);
		BaseCommunityEventHandler.HandleBestResponseChange(record, list);
	}

	private static void HandleLikesChange(EventChangeRecord record, SPList list, SPListItem memberItem, int itemId)
	{
		int likesCountChange = GetLikesCountChange(record, excludeAuthor: false);
		if (likesCountChange == 0)
		{
			return;
		}
		object significantValue = BaseCommunityEventHandler.GetSignificantValue(record[CommunitiesConstants.ContentReputation_LastRatedOrLikedBy_FieldId]);
		if (!ReputationHelper.ItemsCreatedBySameUser(record, significantValue.ToString(), record.GetListItem(list, itemId)))
		{
			if (CommunityReputationConstants.GetAchievementPointSystemEnabled(list))
			{
				BaseCommunityEventHandler.AdjustReputationScore(memberItem, checked(likesCountChange * CommunityReputationConstants.GetPeopleReputationScores(list).VotedUp));
			}
			record.AddDirtyItem(memberItem);
		}
	}

	private static void HandleRatingsChange(EventChangeRecord record, SPList list, SPListItem memberItem, int itemId)
	{
		int ratingsChange = GetRatingsChange(record);
		if (ratingsChange == 0)
		{
			return;
		}
		object significantValue = BaseCommunityEventHandler.GetSignificantValue(record[CommunitiesConstants.ContentReputation_LastRatedOrLikedBy_FieldId]);
		if (!ReputationHelper.ItemsCreatedBySameUser(record, significantValue.ToString(), record.GetListItem(list, itemId)))
		{
			if (CommunityReputationConstants.GetAchievementPointSystemEnabled(list))
			{
				BaseCommunityEventHandler.AdjustReputationScore(memberItem, checked(ratingsChange * CommunityReputationConstants.GetPeopleReputationScores(list).VotedUp));
			}
			record.AddDirtyItem(memberItem);
		}
	}

	private static void HandleItemDeleted(EventChangeRecord record, SPList list, SPListItem memberItem)
	{
		try
		{
			int num = BaseCommunityEventHandler.ParseAsInt(BaseCommunityEventHandler.GetSignificantValue(record[SPBuiltInFieldId.ParentFolderId]));
			if (num != 0)
			{
				SPListItem listItem = record.GetListItem(list, num);
				if (listItem == null)
				{
					ULS.SendTraceTag(316550u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ReputationCommunityEventHandler.HandleEvent: unexpected parent folder of the item (none provided).");
				}
				else
				{
					HandleReplyDeleted(record, list, listItem, memberItem);
				}
			}
			else
			{
				HandleTopicDeleted(record, list, memberItem);
			}
		}
		catch (Exception ex)
		{
			string output = "GL_test: Unexpected exception when deleting items " + ex.Message;
			ULS.SendTraceTag(7985237u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, output);
			throw;
		}
	}

	private static void HandleReplyDeleted(EventChangeRecord record, SPList list, SPListItem parentFolder, SPListItem memberItem)
	{
		object significantValue = BaseCommunityEventHandler.GetSignificantValue(record[SPBuiltInFieldId.Author]);
		int likesCountChange = GetLikesCountChange(record, excludeAuthor: true);
		int num = BaseCommunityEventHandler.ParseAsInt(memberItem[CommunitiesConstants.CommunityMembership_NumReplies_FieldId]);
		checked
		{
			memberItem[CommunitiesConstants.CommunityMembership_NumReplies_FieldId] = ((num > 0) ? (--num) : 0);
			if (!ReputationHelper.ItemsCreatedBySameUser(record, significantValue.ToString(), record.GetListItem(list, parentFolder.ID)) && CommunityReputationConstants.GetAchievementPointSystemEnabled(list))
			{
				int num2 = 0;
				num2 = CommunityReputationConstants.GetPeopleReputationScores(list).Reply;
				num2 -= likesCountChange * CommunityReputationConstants.GetPeopleReputationScores(list).VotedUp;
				BaseCommunityEventHandler.AdjustReputationScore(memberItem, -num2);
			}
			record.AddDirtyItem(memberItem);
		}
	}

	private static void HandleReplyDeleted(EventChangeRecord record, object replyAuthor, object topicAuthor, int likesChange, SPList list)
	{
		checked
		{
			try
			{
				SPListItem author = BaseCommunityEventHandler.GetAuthor(record, replyAuthor.ToString(), addMember: false);
				SPListItem sPListItem = author;
				int num = BaseCommunityEventHandler.ParseAsInt(sPListItem[CommunitiesConstants.CommunityMembership_NumReplies_FieldId]);
				sPListItem[CommunitiesConstants.CommunityMembership_NumReplies_FieldId] = ((num > 0) ? (--num) : 0);
				if (string.Compare(replyAuthor.ToString(), topicAuthor.ToString(), StringComparison.OrdinalIgnoreCase) != 0 && CommunityReputationConstants.GetAchievementPointSystemEnabled(list))
				{
					int num2 = 0;
					num2 = CommunityReputationConstants.GetPeopleReputationScores(list).Reply;
					num2 += likesChange * CommunityReputationConstants.GetPeopleReputationScores(list).VotedUp;
					BaseCommunityEventHandler.AdjustReputationScore(sPListItem, -num2);
				}
				record.AddDirtyItem(sPListItem);
				ULS.SendTraceTag(7985238u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "GL_test: Delete reply completed");
			}
			catch (Exception ex)
			{
				string output = "GL_test: Unexpected exception when deleting replies " + ex.Message;
				ULS.SendTraceTag(7985239u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, output);
				throw;
			}
		}
	}

	private static void HandleTopicDeleted(EventChangeRecord record, SPList list, SPListItem memberItem)
	{
		checked
		{
			try
			{
				int likesCountChange = GetLikesCountChange(record, excludeAuthor: true);
				int num = BaseCommunityEventHandler.ParseAsInt(memberItem[CommunitiesConstants.CommunityMembership_NumDiscussions_FieldId]);
				memberItem[CommunitiesConstants.CommunityMembership_NumDiscussions_FieldId] = ((num > 0) ? (--num) : 0);
				if (CommunityReputationConstants.GetAchievementPointSystemEnabled(list))
				{
					int num2 = 0;
					num2 = CommunityReputationConstants.GetPeopleReputationScores(list).NewPost;
					num2 -= likesCountChange * CommunityReputationConstants.GetPeopleReputationScores(list).VotedUp;
					BaseCommunityEventHandler.AdjustReputationScore(memberItem, -num2);
				}
				record.AddDirtyItem(memberItem);
				ULS.SendTraceTag(7985240u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "GL_test: Delete topic completed");
				if (record.ChildItems == null)
				{
					return;
				}
				foreach (ItemCache childItem in record.ChildItems)
				{
					HandleReplyDeleted(record, childItem.Author, BaseCommunityEventHandler.GetSignificantValue(record[SPBuiltInFieldId.Author]), childItem.LikesCount, list);
				}
			}
			catch (Exception ex)
			{
				string output = "GL_test: Unexpected exception when deleting topics " + ex.Message;
				ULS.SendTraceTag(7985241u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, output);
				throw;
			}
		}
	}

	private static int GetLikesCountChange(EventChangeRecord record, bool excludeAuthor)
	{
		int num = 0;
		NGenKeyValuePair<int, int> nGenKeyValuePair = BaseCommunityEventHandler.ParseAsInt(record[CommunitiesConstants.ContentReputation_LikesCount_FieldId]);
		checked
		{
			num = nGenKeyValuePair.Value - nGenKeyValuePair.Key;
			if (excludeAuthor)
			{
				string text = BaseCommunityEventHandler.GetSignificantValue(record[SPBuiltInFieldId.Author]) as string;
				SPFieldUserValue sPFieldUserValue = null;
				if (!string.IsNullOrEmpty(text))
				{
					sPFieldUserValue = record.GetUser(text);
					SPFieldUserValueCollection sPFieldUserValueCollection = BaseCommunityEventHandler.GetSignificantValue(record[CommunitiesConstants.ContentReputation_LikedBy_FieldId]) as SPFieldUserValueCollection;
					if (sPFieldUserValue != null && sPFieldUserValueCollection != null)
					{
						foreach (SPFieldUserValue item in sPFieldUserValueCollection)
						{
							if (item.User.ID == sPFieldUserValue.User.ID)
							{
								num++;
								break;
							}
						}
					}
				}
			}
			return num;
		}
	}

	private static int GetRatingsChange(EventChangeRecord record)
	{
		int result = 0;
		NGenKeyValuePair<string, string> nGenKeyValuePair = BaseCommunityEventHandler.ParseAsString(record[RatingsFeatureConstants.RatingsFieldGuid_Ratings]);
		checked
		{
			if (string.Compare(nGenKeyValuePair.Key, nGenKeyValuePair.Value, StringComparison.OrdinalIgnoreCase) != 0)
			{
				string[] array = nGenKeyValuePair.Key.Split(new char[1] { CommunitiesConstants.ratingValuesDelimiter }, StringSplitOptions.RemoveEmptyEntries);
				string[] array2 = nGenKeyValuePair.Value.Split(new char[1] { CommunitiesConstants.ratingValuesDelimiter }, StringSplitOptions.RemoveEmptyEntries);
				if (array2.Length == array.Length + 1)
				{
					if (int.TryParse(array2[array2.Length - 1], out var result2) && result2 > 3)
					{
						result = 1;
					}
					else
					{
						ULS.SendTraceTag(791061u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ReputationCommunityEventHandler.GetRatingsChange: unexpected value for new rating: " + array2[array2.Length - 1]);
					}
				}
				else if (array2.Length == array.Length)
				{
					for (int i = 0; i < array2.Length; i++)
					{
						if (!(array[i] != array2[i]))
						{
							continue;
						}
						if (int.TryParse(array[i], out var result3) && int.TryParse(array2[i], out var result4))
						{
							if (result3 <= 3 && result4 > 3)
							{
								result = 1;
							}
							else if (result3 > 3 && result4 <= 3)
							{
								result = -1;
							}
						}
						else
						{
							ULS.SendTraceTag(791062u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ReputationCommunityEventHandler.GetRatingsChange: unexpected value for ratings: " + array[i] + " ; " + array2[i]);
						}
					}
				}
				else
				{
					StringBuilder stringBuilder = new StringBuilder();
					stringBuilder.AppendLine("ReputationCommunityEventHandler.GetRatingsChange: unexpected value for ratings.");
					stringBuilder.AppendLine("Before: " + array);
					stringBuilder.AppendLine("After: " + array2);
					ULS.SendTraceTag(791063u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, stringBuilder.ToString());
				}
			}
			return result;
		}
	}

	private static void UpdateLastActivityDate(EventChangeRecord record, SPUser user, object lastActivity)
	{
		SPListItem membersListItemForUser = CommunityUtils.GetMembersListItemForUser(record, user);
		if (membersListItemForUser != null)
		{
			SPListItem sPListItem = membersListItemForUser;
			sPListItem[CommunitiesConstants.CommunityMembership_LastActivity_FieldId] = lastActivity;
			record.AddDirtyItem(sPListItem);
		}
	}
}
