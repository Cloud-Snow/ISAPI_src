using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ReputationModel;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public static class ElevatedPrivilegesHelper
{
	public delegate void RunElevatedDelegate();

	private enum RatingUsageKind
	{
		ItemLike,
		ItemRate,
		ItemUnlike
	}

	internal static int SetLike(SPListItem item, bool like)
	{
		int result = 0;
		if (item.Web.CurrentUser == null)
		{
			object obj = item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId];
			if (obj != null)
			{
				result = ParseAsInt(obj);
			}
		}
		else
		{
			result = SetLike(item, like, item.Web.CurrentUser.ID, item.Web.CurrentUser.LoginName);
		}
		return result;
	}

	internal static int SetLike(SPListItem item, bool like, int userId, string loginName, bool performElevatedUpdate = true)
	{
		if (item == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_ItemRequired), 0);
		}
		VerifyLikeAction(item);
		LogByTemplate(item, (!like) ? RatingUsageKind.ItemUnlike : RatingUsageKind.ItemLike);
		SPFieldUserValueCollection likedBy = item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikedBy_FieldId] as SPFieldUserValueCollection;
		int num = 0;
		object obj = item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId];
		if (obj != null)
		{
			num = ParseAsInt(obj);
		}
		_ = 0;
		if (like)
		{
			if (likedBy == null)
			{
				likedBy = new SPFieldUserValueCollection();
			}
			else if (GetUserIndex(likedBy, userId) > -1)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_DuplicateUserIDForLikeAction), 3);
			}
			likedBy.Add(new SPFieldUserValue(item.Web, userId, loginName));
		}
		else
		{
			if (likedBy == null)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_UserNotFoundForUnlike), 5);
			}
			int userIndex = GetUserIndex(likedBy, userId);
			if (userIndex <= -1)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_UserNotFoundForUnlike), 5);
			}
			likedBy.RemoveAt(userIndex);
		}
		if (performElevatedUpdate)
		{
			RunElevated(item, delegate
			{
				if (item != null)
				{
					item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikedBy_FieldId] = likedBy;
					item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId] = likedBy.Count;
					if (item.Fields.Contains(Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LastRatedOrLikedBy_FieldId))
					{
						SPFieldUserValue sPFieldUserValue = new SPFieldUserValue(item.ParentList.ParentWeb, userId, loginName);
						if (sPFieldUserValue != null && sPFieldUserValue.User != null)
						{
							item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LastRatedOrLikedBy_FieldId] = sPFieldUserValue.User;
						}
					}
					item.SystemUpdate();
				}
			});
		}
		else
		{
			item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikedBy_FieldId] = likedBy;
			item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId] = likedBy.Count;
		}
		return likedBy.Count;
	}

	internal static List<string> GetLikerAccountNames(SPListItem item, int nMax = 0)
	{
		List<string> list = new List<string>();
		SPFieldUserValueCollection sPFieldUserValueCollection = item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikedBy_FieldId] as SPFieldUserValueCollection;
		if (sPFieldUserValueCollection == null)
		{
			ULS.SendTraceTag(2364448u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SpxMvl.GetLikerAccountNames({0}) unable to retrieve likedBy, retrying", nMax);
			sPFieldUserValueCollection = new SPFieldUserValueCollection(item.Web, (string)item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikedBy_FieldId]);
		}
		if (sPFieldUserValueCollection != null)
		{
			int num = 0;
			foreach (SPFieldUserValue item2 in sPFieldUserValueCollection)
			{
				list.Add(item2.User.LoginName);
				if (nMax > 0 && (num = checked(num + 1)) >= nMax)
				{
					break;
				}
			}
		}
		ULS.SendTraceTag(2364449u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SpxMvl.GetLikerAccountNames() returning {0} of {1} likers", nMax, sPFieldUserValueCollection?.Count ?? 0);
		return list;
	}

	internal static double SetRating(SPListItem item, int rating)
	{
		double avgRating = 0.0;
		if (item == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_ItemRequired), 0);
		}
		if (rating < 1 || rating > 5)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_InvalidRating), 6);
		}
		LogByTemplate(item, RatingUsageKind.ItemRate);
		SPContext context = SPContext.Current;
		if (context == null)
		{
			context = SPContext.GetContext(item.ParentList.ParentWeb);
		}
		VerifyRateAction(item);
		SPFieldUserValueCollection ratedBy = item[Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_RatedBy] as SPFieldUserValueCollection;
		string ratings = item[Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_Ratings] as string;
		if (item.Web.CurrentUser != null)
		{
			int userid = item.Web.CurrentUser.ID;
			string loginName = item.Web.CurrentUser.LoginName;
			int num = ParseAsInt(item[Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_AverageRating]);
			if (ratedBy == null && num > 0)
			{
				ratedBy = new SPFieldUserValueCollection();
				MigrateSocialRatingsForItem(item, ref ratedBy, ref ratings);
			}
			if (ratedBy == null || ratedBy.Count == 0)
			{
				if (ratedBy == null)
				{
					ratedBy = new SPFieldUserValueCollection();
				}
				ratedBy.Add(new SPFieldUserValue(item.Web, userid, loginName));
				ratings = rating.ToString(CultureInfo.InvariantCulture) + Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.ratingValuesDelimiter;
			}
			else
			{
				int num2 = ratedBy.FindIndex((SPFieldUserValue user) => user.User.ID == userid);
				string[] array = ratings.Split(new char[1] { Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.ratingValuesDelimiter }, StringSplitOptions.RemoveEmptyEntries);
				bool flag = true;
				if (ratedBy.Count != array.Length)
				{
					flag = false;
					ratedBy.Clear();
					ratings = string.Empty;
				}
				if (num2 != -1 && flag)
				{
					array[num2] = rating.ToString(CultureInfo.InvariantCulture);
					ratings = string.Join(Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.ratingValuesDelimiter.ToString(), array);
					ratings += Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.ratingValuesDelimiter;
				}
				else
				{
					ratedBy.Add(new SPFieldUserValue(item.Web, userid, loginName));
					ratings = ratings + rating.ToString(CultureInfo.InvariantCulture) + Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.ratingValuesDelimiter;
				}
			}
			RunElevated(item, delegate
			{
				if (item != null)
				{
					item[Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_Ratings] = ratings;
					item[Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_RatedBy] = ratedBy;
					item[Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_RatingCount] = ratedBy.Count;
					avgRating = CalculateAverageRating(ratedBy, ratings);
					item[Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_AverageRating] = avgRating;
					if (item.Fields.Contains(Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LastRatedOrLikedBy_FieldId) && context.Web.CurrentUser != null)
					{
						item[Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LastRatedOrLikedBy_FieldId] = context.Web.CurrentUser;
					}
					item.SystemUpdate();
				}
			});
		}
		return avgRating;
	}

	public static void RunElevated(SPListItem item, RunElevatedDelegate myDelegate)
	{
		SPWeb web = item.Web;
		string lockIndexHelper = Microsoft.Office.Server.ReputationModel.ElevatedLocks.GetLockIndexHelper(item);
		RunElevated(web, lockIndexHelper, myDelegate);
	}

	public static void RunElevated(SPList list, RunElevatedDelegate myDelegate)
	{
		SPWeb parentWeb = list.ParentWeb;
		string lockIndexHelper = Microsoft.Office.Server.ReputationModel.ElevatedLocks.GetLockIndexHelper(list);
		RunElevated(parentWeb, lockIndexHelper, myDelegate);
	}

	public static void RunElevated(SPWeb web, string theLockIndex, RunElevatedDelegate myDelegate)
	{
		ULS.SendTraceTag(893005u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ElevatedPrivilegesHelper.RunElevated: begin");
		if (myDelegate == null)
		{
			throw new ArgumentNullException("myDelegate");
		}
		web.ValidateFormDigest();
		object obj = Microsoft.Office.Server.ReputationModel.ElevatedLocks.GetLock(theLockIndex);
		try
		{
			lock (obj)
			{
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
				{
					myDelegate();
				}
			}
		}
		finally
		{
			Microsoft.Office.Server.ReputationModel.ElevatedLocks.ReleaseLock(theLockIndex);
		}
		ULS.SendTraceTag(893006u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ElevatedPrivilegesHelper.RunElevated: end");
	}

	public static SPListItem AddElevatedItem(SPList list)
	{
		using SPSite sPSite = new SPSite(list.ParentWeb.Site.ID);
		using SPWeb sPWeb = sPSite.OpenWeb(list.ParentWeb.ID);
		SPList sPList = sPWeb.Lists[list.ID];
		SPListItem sPListItem = null;
		if (sPList != null)
		{
			return sPList.Items.Add();
		}
		throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_ListNotFound), 1);
	}

	private static void VerifyLikeAction(SPListItem item)
	{
		if (!item.Fields.Contains(Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikedBy_FieldId) || !item.Fields.Contains(Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId))
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_FieldsRequired), 4);
		}
	}

	private static void VerifyRateAction(SPListItem item)
	{
		if (!item.Fields.Contains(Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_AverageRating) || !item.Fields.Contains(Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_RatingCount) || !item.Fields.Contains(Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_RatedBy) || !item.Fields.Contains(Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_Ratings))
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_FieldsRequired), 7);
		}
	}

	private static double CalculateAverageRating(SPFieldUserValueCollection ratedBy, string ratings)
	{
		double num = 0.0;
		string[] array = ratings.Split(new char[1] { Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.ratingValuesDelimiter }, StringSplitOptions.RemoveEmptyEntries);
		for (int i = 0; i < array.Length; i = checked(i + 1))
		{
			if (int.TryParse(array[i], NumberStyles.None, CultureInfo.InvariantCulture, out var result))
			{
				num += (double)result;
			}
		}
		return num / (double)array.Length;
	}

	private static int GetUserIndex(SPFieldUserValueCollection users, int userId)
	{
		int result = -1;
		for (int i = 0; i < users.Count; i = checked(i + 1))
		{
			SPFieldUserValue sPFieldUserValue = users[i];
			if (sPFieldUserValue.User != null && sPFieldUserValue.User.ID == userId)
			{
				result = i;
			}
		}
		return result;
	}

	private static int ParseAsInt(object obj)
	{
		int num = 0;
		bool flag = false;
		try
		{
			num = Convert.ToInt32(obj, CultureInfo.InvariantCulture);
			flag = true;
		}
		catch (FormatException)
		{
			num = 0;
		}
		catch (InvalidCastException)
		{
			num = 0;
		}
		catch (OverflowException)
		{
			num = 0;
		}
		if (!flag)
		{
			ULS.SendTraceTag(893007u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "BaseCommunityEventHandler.ParseAsInt: unexpected value to be converted: " + obj.ToString());
		}
		return num;
	}

	private static void MigrateSocialRatingsForItem(SPListItem item, ref SPFieldUserValueCollection ratedBy, ref string ratings)
	{
		SPServiceContext sPServiceContext = SPServiceContext.Current;
		if (sPServiceContext == null)
		{
			sPServiceContext = SPServiceContext.GetContext(item.Web.Site);
		}
		SocialRatingManager socialRatingManager = new SocialRatingManager(sPServiceContext);
		string ratingUrl = GetRatingUrl(item);
		IEnumerable<SocialRating> ratingsOnUrl = socialRatingManager.GetRatingsOnUrl(new Uri(ratingUrl), bypassSecurityTrimming: true);
		if (ratingsOnUrl == null)
		{
			return;
		}
		IEnumerator<SocialRating> enumerator = ratingsOnUrl.GetEnumerator();
		ratedBy = new SPFieldUserValueCollection();
		SPFieldUserValue sPFieldUserValue = null;
		SPUser sPUser = null;
		SocialRating socialRating = null;
		try
		{
			while (enumerator.MoveNext())
			{
				socialRating = enumerator.Current;
				string text = socialRating.Owner.AccountName;
				if (item.Web.Site.WebApplication.UseClaimsAuthentication && !SPClaimProviderManager.IsEncodedClaim(text))
				{
					if (text.IndexOf('\\') == -1)
					{
						ULS.SendTraceTag(2741921u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "ElevatedPrivilegesHelper.MoveSocialRatingsForItem: Invalid user found in UPA with account name: " + text);
					}
					else
					{
						SPClaim sPClaim = SPActiveDirectoryClaimProvider.CreateUserClaim(text);
						if (sPClaim != null)
						{
							text = sPClaim.ToEncodedString();
						}
					}
				}
				sPUser = item.Web.AllUsers[text];
				sPFieldUserValue = new SPFieldUserValue(item.Web, sPUser.ID, sPUser.LoginName);
				if (sPFieldUserValue != null)
				{
					ratedBy.Add(sPFieldUserValue);
					ratings = ratings + socialRating.Rating.ToString(CultureInfo.InvariantCulture) + Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.ratingValuesDelimiter;
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(893008u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, ("ElevatedPrivilegesHelper.MoveSocialRatingsForItem: User with the account name " + socialRating != null) ? socialRating.Owner.AccountName : ("<n/a> cannot be found: " + ex.Message));
		}
		catch (InvalidOperationException ex2)
		{
			ULS.SendTraceTag(1861194u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ElevatedPrivilegesHelper.MoveSocialRatingsForItem: Current SocialRating cannot be found although MoveNext() returned true: " + ex2.Message);
		}
	}

	private static string GetRatingUrl(SPListItem item)
	{
		string empty = string.Empty;
		if (item.FileSystemObjectType == SPFileSystemObjectType.Folder)
		{
			return HttpEncodingUtility.UrlPathEncode(item.ParentList.ParentWeb.Url + "/" + item.Folder.Url);
		}
		if (item.ParentList.BaseType == SPBaseType.DocumentLibrary)
		{
			return HttpEncodingUtility.UrlPathEncode(item.ParentList.ParentWeb.Url + "/" + item.Url);
		}
		return string.Format(CultureInfo.InvariantCulture, "{0}/_layouts/listform.aspx?PageType=4&ListId={1}&ID={2}", new object[3]
		{
			item.ParentList.ParentWeb.Url,
			"{" + item.ParentList.ID.ToString() + "}",
			item.ID
		});
	}

	private static void LogByTemplate(SPListItem listItem, RatingUsageKind usageKind)
	{
		string text = null;
		string text2 = null;
		SPList parentList = listItem.ParentList;
		if (parentList != null && parentList.BaseType == SPBaseType.GenericList)
		{
			switch (parentList.BaseTemplate)
			{
			case SPListTemplateType.Categories:
			{
				string text9 = "Blog";
				string text10 = "Content Management.Content.Blog.Categories.";
				switch (usageKind)
				{
				case RatingUsageKind.ItemLike:
					text = text9 + "Active";
					text2 = text10 + "Item.Like.Set";
					break;
				case RatingUsageKind.ItemRate:
					text = text9 + "Active";
					text2 = text10 + "Item.Rating.Set";
					break;
				case RatingUsageKind.ItemUnlike:
					text = text9 + "Active";
					text2 = text10 + "Item.Like.Undo";
					break;
				}
				break;
			}
			case SPListTemplateType.Comments:
			{
				string text7 = "Blog";
				string text8 = "Content Management.Content.Blog.Comments.";
				switch (usageKind)
				{
				case RatingUsageKind.ItemLike:
					text = text7 + "Active";
					text2 = text8 + "Item.Like.Set";
					break;
				case RatingUsageKind.ItemRate:
					text = text7 + "Active";
					text2 = text8 + "Item.Rating.Set";
					break;
				case RatingUsageKind.ItemUnlike:
					text = text7 + "Active";
					text2 = text8 + "Item.Like.Undo";
					break;
				}
				break;
			}
			case SPListTemplateType.Posts:
			{
				string text5 = "Blog";
				string text6 = "Content Management.Content.Blog.Posts.";
				switch (usageKind)
				{
				case RatingUsageKind.ItemLike:
					text = text5 + "Active";
					text2 = text6 + "Item.Like.Set";
					break;
				case RatingUsageKind.ItemRate:
					text = text5 + "Active";
					text2 = text6 + "Item.Rating.Set";
					break;
				case RatingUsageKind.ItemUnlike:
					text = text5 + "Active";
					text2 = text6 + "Item.Like.Undo";
					break;
				}
				break;
			}
			case SPListTemplateType.WebPageLibrary:
			{
				string text3 = "Wiki";
				string text4 = "Content Management.Content.Wiki.";
				switch (usageKind)
				{
				case RatingUsageKind.ItemLike:
					text = text3 + "Active";
					text2 = text4 + "Item.Like.Set";
					break;
				case RatingUsageKind.ItemRate:
					text = text3 + "Active";
					text2 = text4 + "Item.Rating.Set";
					break;
				case RatingUsageKind.ItemUnlike:
					text = text3 + "Active";
					text2 = text4 + "Item.Like.Undo";
					break;
				}
				break;
			}
			}
		}
		if (text != null)
		{
			SPUserEngagement.WriteLog(text);
		}
		if (text2 != null)
		{
			SPFeatureUseProvider.LogFeatureUse(text2);
		}
	}
}
