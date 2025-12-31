using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.ServiceModel;
using System.Web.Script.Services;
using System.Web.Services;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.SocialData;

[Obsolete("This class is deprecated")]
[ScriptService]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[WebService(Namespace = "http://microsoft.com/webservices/SharePointPortalServer/SocialDataService", Description = "Social Data Service")]
[WebServiceBinding(ConformsTo = WsiProfiles.BasicProfile1_1)]
public sealed class SocialDataService : WebService
{
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public abstract class SocialDataDetail
	{
		private string m_url;

		private string m_owner;

		private DateTime m_lmt;

		private string m_title;

		public string Url
		{
			get
			{
				return m_url;
			}
			set
			{
				m_url = value;
			}
		}

		public string Owner
		{
			get
			{
				return m_owner;
			}
			set
			{
				m_owner = value;
			}
		}

		public DateTime LastModifiedTime
		{
			get
			{
				return m_lmt;
			}
			set
			{
				m_lmt = value;
			}
		}

		public string Title
		{
			get
			{
				return m_title;
			}
			set
			{
				m_title = value;
			}
		}

		internal SocialDataDetail()
		{
		}

		internal SocialDataDetail(SocialData data)
		{
			Url = data.Url.AbsoluteUri;
			Owner = (string)data.Owner["AccountName"].Value;
			LastModifiedTime = data.LastModifiedTime;
			Title = data.Title;
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public sealed class SocialCommentDetail : SocialDataDetail
	{
		private string m_comment;

		private bool m_isHighPriority;

		public string Comment
		{
			get
			{
				return m_comment;
			}
			set
			{
				m_comment = value;
			}
		}

		public bool IsHighPriority
		{
			get
			{
				return m_isHighPriority;
			}
			set
			{
				m_isHighPriority = value;
			}
		}

		internal SocialCommentDetail()
		{
		}

		internal SocialCommentDetail(SocialComment comment)
			: base(comment)
		{
			Comment = comment.Comment;
			IsHighPriority = comment.IsHighPriority;
		}

		internal static SocialCommentDetail[] DetailsFromSocialComments(SocialComment[] comments)
		{
			List<SocialCommentDetail> list = new List<SocialCommentDetail>();
			foreach (SocialComment comment in comments)
			{
				list.Add(new SocialCommentDetail(comment));
			}
			return list.ToArray();
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public sealed class SocialRatingDetail : SocialDataDetail
	{
		private int m_rating;

		public int Rating
		{
			get
			{
				return m_rating;
			}
			set
			{
				m_rating = value;
			}
		}

		internal SocialRatingDetail()
		{
		}

		internal SocialRatingDetail(SocialRating rating)
			: base(rating)
		{
			Rating = rating.Rating;
		}

		internal static SocialRatingDetail[] DetailsFromSocialRatings(SocialRating[] ratings)
		{
			List<SocialRatingDetail> list = new List<SocialRatingDetail>();
			foreach (SocialRating rating in ratings)
			{
				list.Add(new SocialRatingDetail(rating));
			}
			return list.ToArray();
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public sealed class SocialRatingAverageDetail
	{
		private string m_url;

		private float m_average;

		private DateTime m_lmt;

		private long m_Count;

		private int m_CurrentUserRating;

		public string Url
		{
			get
			{
				return m_url;
			}
			set
			{
				m_url = value;
			}
		}

		public float Average
		{
			get
			{
				return m_average;
			}
			set
			{
				m_average = value;
			}
		}

		public DateTime LastModifiedTime
		{
			get
			{
				return m_lmt;
			}
			set
			{
				m_lmt = value;
			}
		}

		public long Count
		{
			get
			{
				return m_Count;
			}
			set
			{
				m_Count = value;
			}
		}

		public int CurrentUserRating
		{
			get
			{
				return m_CurrentUserRating;
			}
			set
			{
				m_CurrentUserRating = value;
			}
		}

		internal SocialRatingAverageDetail()
		{
		}

		internal SocialRatingAverageDetail(SocialRatingAverage ratingAverage, SocialRating currentUserRating)
		{
			Url = ratingAverage.Url.AbsoluteUri;
			Average = ratingAverage.Average;
			LastModifiedTime = ratingAverage.LastModifiedTime;
			Count = ratingAverage.Count;
			CurrentUserRating = currentUserRating.Rating;
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public sealed class TermDetail
	{
		private Guid m_id;

		private string m_name;

		public Guid Id
		{
			get
			{
				return m_id;
			}
			set
			{
				m_id = value;
			}
		}

		public string Name
		{
			get
			{
				return m_name;
			}
			set
			{
				m_name = value;
			}
		}

		internal TermDetail()
		{
		}

		internal TermDetail(Term term)
		{
			Id = term.Id;
			Name = term.Name;
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public sealed class SocialTagDetail : SocialDataDetail
	{
		private TermDetail m_term;

		private bool m_isPrivate;

		public TermDetail Term
		{
			get
			{
				return m_term;
			}
			set
			{
				m_term = value;
			}
		}

		public bool IsPrivate
		{
			get
			{
				return m_isPrivate;
			}
			set
			{
				m_isPrivate = value;
			}
		}

		internal SocialTagDetail()
		{
		}

		internal SocialTagDetail(SocialTag tag)
			: base(tag)
		{
			Term = new TermDetail(tag.Term);
			IsPrivate = tag.IsPrivate;
		}

		internal static SocialTagDetail[] DetailsFromSocialTags(SocialTag[] tags)
		{
			List<SocialTagDetail> list = new List<SocialTagDetail>();
			foreach (SocialTag tag in tags)
			{
				list.Add(new SocialTagDetail(tag));
			}
			return list.ToArray();
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public sealed class SocialUrlDetail
	{
		private string m_url;

		private long m_count;

		public string Url
		{
			get
			{
				return m_url;
			}
			set
			{
				m_url = value;
			}
		}

		public long Count
		{
			get
			{
				return m_count;
			}
			set
			{
				m_count = value;
			}
		}

		internal SocialUrlDetail()
		{
		}

		internal SocialUrlDetail(SocialUrl url)
		{
			Url = url.Url.AbsoluteUri;
			Count = url.Count;
		}

		internal static SocialUrlDetail[] DetailsFromSocialUrls(SocialUrl[] urls)
		{
			List<SocialUrlDetail> list = new List<SocialUrlDetail>();
			foreach (SocialUrl url in urls)
			{
				list.Add(new SocialUrlDetail(url));
			}
			return list.ToArray();
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public sealed class SocialTermDetail
	{
		private TermDetail m_term;

		private long m_count;

		public TermDetail Term
		{
			get
			{
				return m_term;
			}
			set
			{
				m_term = value;
			}
		}

		public long Count
		{
			get
			{
				return m_count;
			}
			set
			{
				m_count = value;
			}
		}

		internal SocialTermDetail()
		{
		}

		internal SocialTermDetail(SocialTerm term)
		{
			Term = new TermDetail(term.Term);
			Count = term.Count;
		}

		internal static SocialTermDetail[] DetailsFromSocialTerms(SocialTerm[] terms)
		{
			List<SocialTermDetail> list = new List<SocialTermDetail>();
			foreach (SocialTerm term in terms)
			{
				list.Add(new SocialTermDetail(term));
			}
			return list.ToArray();
		}
	}

	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public abstract class DeletedSocialDataDetail
	{
		private string m_url;

		private string m_owner;

		private DateTime m_delTime;

		public string Url
		{
			get
			{
				return m_url;
			}
			set
			{
				m_url = value;
			}
		}

		public string Owner
		{
			get
			{
				return m_owner;
			}
			set
			{
				m_owner = value;
			}
		}

		public DateTime DeletedTime
		{
			get
			{
				return m_delTime;
			}
			set
			{
				m_delTime = value;
			}
		}

		internal DeletedSocialDataDetail()
		{
		}

		internal DeletedSocialDataDetail(DeletedSocialData data)
		{
			Url = data.Url.AbsoluteUri;
			Owner = (string)data.Owner["AccountName"].Value;
			DeletedTime = data.DeletedTime;
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public sealed class DeletedSocialTagDetail : DeletedSocialDataDetail
	{
		private Guid m_termID;

		public Guid TermID
		{
			get
			{
				return m_termID;
			}
			set
			{
				m_termID = value;
			}
		}

		internal DeletedSocialTagDetail()
		{
		}

		internal DeletedSocialTagDetail(DeletedSocialTag tag)
			: base(tag)
		{
			TermID = tag.TermID;
		}

		internal static DeletedSocialTagDetail[] DetailsFrom(DeletedSocialTag[] tags)
		{
			List<DeletedSocialTagDetail> list = new List<DeletedSocialTagDetail>();
			foreach (DeletedSocialTag tag in tags)
			{
				list.Add(new DeletedSocialTagDetail(tag));
			}
			return list.ToArray();
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public sealed class DeletedSocialCommentDetail : DeletedSocialDataDetail
	{
		private DateTime m_lmt;

		public DateTime LastModifiedTime
		{
			get
			{
				return m_lmt;
			}
			set
			{
				m_lmt = value;
			}
		}

		internal DeletedSocialCommentDetail()
		{
		}

		internal DeletedSocialCommentDetail(DeletedSocialComment comment)
			: base(comment)
		{
			LastModifiedTime = comment.LastModifiedTime;
		}

		internal static DeletedSocialCommentDetail[] DetailsFrom(DeletedSocialComment[] comments)
		{
			List<DeletedSocialCommentDetail> list = new List<DeletedSocialCommentDetail>();
			foreach (DeletedSocialComment comment in comments)
			{
				list.Add(new DeletedSocialCommentDetail(comment));
			}
			return list.ToArray();
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public sealed class DeletedSocialRatingDetail : DeletedSocialDataDetail
	{
		internal DeletedSocialRatingDetail()
		{
		}

		internal DeletedSocialRatingDetail(DeletedSocialRating rating)
			: base(rating)
		{
		}

		internal static DeletedSocialRatingDetail[] DetailsFrom(DeletedSocialRating[] ratings)
		{
			List<DeletedSocialRatingDetail> list = new List<DeletedSocialRatingDetail>();
			foreach (DeletedSocialRating rating in ratings)
			{
				list.Add(new DeletedSocialRatingDetail(rating));
			}
			return list.ToArray();
		}
	}

	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public class SocialReplicationData
	{
		public SocialTagDetail[] Tags { get; set; }

		public SocialCommentDetail[] Comments { get; set; }

		public SocialRatingDetail[] Ratings { get; set; }

		public DeletedSocialTagDetail[] DeletedTags { get; set; }

		public DeletedSocialCommentDetail[] DeletedComments { get; set; }

		public DeletedSocialRatingDetail[] DeletedRatings { get; set; }
	}

	private const string DeprecationMessage = "This service operation is deprecated, you should remove the call by October 15th 2014";

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public int CountCommentsOfUser(string userAccountName)
	{
		TagsAndNotesDeprecationStub("CountCommentsOfUser");
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		return socialCommentManager.GetCount(userProfileManager.GetUserProfile(userAccountName));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public int CountCommentsOnUrl(string url)
	{
		TagsAndNotesDeprecationStub("CountCommentsOnUrl");
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		return socialCommentManager.GetCount(new Uri(url));
	}

	[Obsolete("This method is being deprecated")]
	[WebMethod]
	public int CountCommentsOfUserOnUrl(string userAccountName, string url)
	{
		TagsAndNotesDeprecationStub("CountCommentsOfUserOnUrl");
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		return socialCommentManager.GetCount(userProfileManager.GetUserProfile(userAccountName), new Uri(url));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialCommentDetail[] GetCommentsOfUser(string userAccountName, int? maximumItemsToReturn, int? startIndex)
	{
		TagsAndNotesDeprecationStub("GetCommentsOfUser");
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		return SocialCommentDetail.DetailsFromSocialComments(socialCommentManager.GetComments(userProfileManager.GetUserProfile(userAccountName), maximumItemsToReturn ?? 0, startIndex ?? 0));
	}

	[Obsolete("This method is being deprecated")]
	[WebMethod]
	public SocialCommentDetail[] GetCommentsOnUrl(string url, int? maximumItemsToReturn, int? startIndex, DateTime? excludeItemsTime)
	{
		TagsAndNotesDeprecationStub("GetCommentsOnUrl");
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		return SocialCommentDetail.DetailsFromSocialComments(socialCommentManager.GetComments(new Uri(url), maximumItemsToReturn ?? 0, startIndex ?? 0, excludeItemsTime ?? DateTime.MinValue));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialCommentDetail[] GetCommentsOfUserOnUrl(string userAccountName, string url)
	{
		TagsAndNotesDeprecationStub("GetCommentsOfUserOnUrl");
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		return SocialCommentDetail.DetailsFromSocialComments(socialCommentManager.GetComments(userProfileManager.GetUserProfile(userAccountName), new Uri(url)));
	}

	[Obsolete("This method is being deprecated")]
	[WebMethod]
	public SocialCommentDetail AddComment(string url, string comment, bool? isHighPriority, string title)
	{
		TagsAndNotesDeprecationStub("AddComment");
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		if (socialCommentManager.AddCommentWebServiceDisabled)
		{
			throw new InvalidOperationException(StringResourceManager.GetString("SocialCommentWebServicesDisabled"));
		}
		return new SocialCommentDetail(socialCommentManager.AddComment(new Uri(url), comment, isHighPriority ?? false, title));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public DateTime UpdateComment(string url, DateTime lastModifiedTime, string comment, bool isHighPriority)
	{
		TagsAndNotesDeprecationStub("UpdateComment");
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		if (socialCommentManager.AddCommentWebServiceDisabled)
		{
			throw new InvalidOperationException(StringResourceManager.GetString("SocialCommentWebServicesDisabled"));
		}
		return socialCommentManager.UpdateComment(new Uri(url), lastModifiedTime, comment, isHighPriority);
	}

	[Obsolete("This method is being deprecated")]
	[WebMethod]
	public void DeleteComment(string url, DateTime lastModifiedTime)
	{
		TagsAndNotesDeprecationStub("DeleteComment");
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		socialCommentManager.DeleteComment(new Uri(url), lastModifiedTime);
	}

	[WebMethod]
	public int CountRatingsOnUrl(string url)
	{
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		return socialRatingManager.GetCount(new Uri(url));
	}

	[WebMethod]
	public SocialRatingDetail[] GetRatingsOfUser(string userAccountName)
	{
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		return SocialRatingDetail.DetailsFromSocialRatings(socialRatingManager.GetRatings(userProfileManager.GetUserProfile(userAccountName)));
	}

	[WebMethod]
	public SocialRatingDetail[] GetRatingsOnUrl(string url)
	{
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		return SocialRatingDetail.DetailsFromSocialRatings(socialRatingManager.GetRatings(new Uri(url)));
	}

	[WebMethod]
	public SocialRatingDetail GetRatingOnUrl(string url)
	{
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		return new SocialRatingDetail(socialRatingManager.GetRating(new Uri(url)));
	}

	[WebMethod]
	public SocialRatingDetail GetRatingOfUserOnUrl(string userAccountName, string url)
	{
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		return new SocialRatingDetail(socialRatingManager.GetRating(userProfileManager.GetUserProfile(userAccountName), new Uri(url)));
	}

	[WebMethod]
	public DateTime SetRating(string url, int rating, string title, FeedbackData analysisDataEntry)
	{
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		return socialRatingManager.SetRating(new Uri(url), rating, title, analysisDataEntry);
	}

	[WebMethod]
	public void DeleteRating(string url)
	{
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		socialRatingManager.DeleteRating(new Uri(url));
	}

	[WebMethod]
	public SocialRatingAverageDetail GetRatingAverageOnUrl(string url)
	{
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		return new SocialRatingAverageDetail(socialRatingManager.GetAverage(new Uri(url)), socialRatingManager.GetRating(new Uri(url)));
	}

	[WebMethod]
	public void PropagateRating(string url)
	{
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		socialRatingManager.PropagateRating(new Uri(url));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public int CountTagsOfUser(string userAccountName)
	{
		TagsAndNotesDeprecationStub("CountTagsOfUser");
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return socialTagManager.GetCount(userProfileManager.GetUserProfile(userAccountName));
	}

	[Obsolete("This method is being deprecated")]
	[WebMethod]
	public SocialTermDetail[] GetTagTerms(int? maximumItemsToReturn)
	{
		TagsAndNotesDeprecationStub("GetTagTerms");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return SocialTermDetail.DetailsFromSocialTerms(socialTagManager.GetTerms(maximumItemsToReturn ?? 0));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialTermDetail[] GetTagTermsOfUser(string userAccountName, int? maximumItemsToReturn)
	{
		TagsAndNotesDeprecationStub("GetTagTermsOfUser");
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return SocialTermDetail.DetailsFromSocialTerms(socialTagManager.GetTerms(userProfileManager.GetUserProfile(userAccountName), maximumItemsToReturn ?? 0));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialTermDetail[] GetTagTermsOnUrl(string url, int? maximumItemsToReturn)
	{
		TagsAndNotesDeprecationStub("GetTagTermsOnUrl");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return SocialTermDetail.DetailsFromSocialTerms(socialTagManager.GetTerms(new Uri(url), maximumItemsToReturn ?? 0));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialTermDetail[] GetAllTagTerms(int? maximumItemsToReturn)
	{
		TagsAndNotesDeprecationStub("GetAllTagTerms");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return SocialTermDetail.DetailsFromSocialTerms(socialTagManager.GetAllTerms(maximumItemsToReturn ?? 0));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialTermDetail[] GetAllTagTermsForUrlFolder(string urlFolder, int maximumItemsToReturn)
	{
		TagsAndNotesDeprecationStub("GetAllTagTermsForUrlFolder");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return SocialTermDetail.DetailsFromSocialTerms(socialTagManager.GetAllTerms(new Uri(urlFolder), maximumItemsToReturn));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialTagDetail[] GetTags(string url)
	{
		TagsAndNotesDeprecationStub("GetTags");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return SocialTagDetail.DetailsFromSocialTags(socialTagManager.GetTags(new Uri(url)));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialTagDetail[] GetTagsOfUser(string userAccountName, int? maximumItemsToReturn, int? startIndex)
	{
		TagsAndNotesDeprecationStub("GetTagsOfUser");
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return SocialTagDetail.DetailsFromSocialTags(socialTagManager.GetTags(userProfileManager.GetUserProfile(userAccountName), maximumItemsToReturn ?? 0, startIndex ?? 0));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public string[] GetTagUrls(Guid termID)
	{
		TagsAndNotesDeprecationStub("GetTagUrls");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		List<string> list = new List<string>();
		Uri[] urls = socialTagManager.GetUrls(termID);
		foreach (Uri uri in urls)
		{
			list.Add(uri.AbsoluteUri);
		}
		return list.ToArray();
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public string[] GetTagUrlsByKeyword(string keyword)
	{
		TagsAndNotesDeprecationStub("GetTagUrlsByKeyword");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		List<string> list = new List<string>();
		Uri[] urls = socialTagManager.GetUrls(keyword);
		foreach (Uri uri in urls)
		{
			list.Add(uri.AbsoluteUri);
		}
		return list.ToArray();
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public string[] GetTagUrlsOfUser(Guid termID, string userAccountName)
	{
		TagsAndNotesDeprecationStub("GetTagUrlsOfUser");
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		List<string> list = new List<string>();
		Uri[] urls = socialTagManager.GetUrls(termID, userProfileManager.GetUserProfile(userAccountName));
		foreach (Uri uri in urls)
		{
			list.Add(uri.AbsoluteUri);
		}
		return list.ToArray();
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public string[] GetTagUrlsOfUserByKeyword(string keyword, string userAccountName)
	{
		TagsAndNotesDeprecationStub("GetTagUrlsOfUserByKeyword");
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		List<string> list = new List<string>();
		Uri[] urls = socialTagManager.GetUrls(keyword, userProfileManager.GetUserProfile(userAccountName));
		foreach (Uri uri in urls)
		{
			list.Add(uri.AbsoluteUri);
		}
		return list.ToArray();
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialUrlDetail[] GetAllTagUrls(Guid termID)
	{
		TagsAndNotesDeprecationStub("GetAllTagUrls");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return SocialUrlDetail.DetailsFromSocialUrls(socialTagManager.GetAllUrls(termID));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialUrlDetail[] GetAllTagUrlsByKeyword(string keyword)
	{
		TagsAndNotesDeprecationStub("GetAllTagUrlsByKeyword");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return SocialUrlDetail.DetailsFromSocialUrls(socialTagManager.GetAllUrls(keyword));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialTagDetail AddTag(string url, Guid termID, string title, bool? isPrivate)
	{
		TagsAndNotesDeprecationStub("AddTag");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return new SocialTagDetail(socialTagManager.AddTag(new Uri(url), termID, title, isPrivate ?? false));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialTagDetail AddTagByKeyword(string url, string keyword, string title, bool? isPrivate)
	{
		TagsAndNotesDeprecationStub("AddTagByKeyword");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		return new SocialTagDetail(socialTagManager.AddTag(new Uri(url), keyword, title, isPrivate ?? false));
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public void DeleteTag(string url, Guid termID)
	{
		TagsAndNotesDeprecationStub("DeleteTag");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		socialTagManager.DeleteTag(new Uri(url), termID);
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public void DeleteTagByKeyword(string url, string keyword)
	{
		TagsAndNotesDeprecationStub("DeleteTagByKeyword");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		socialTagManager.DeleteTag(new Uri(url), keyword);
	}

	[Obsolete("This method is being deprecated")]
	[WebMethod]
	public void DeleteTags(string url)
	{
		TagsAndNotesDeprecationStub("DeleteTags");
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		socialTagManager.DeleteTags((url != null) ? new Uri(url) : null);
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialReplicationData GetSocialDataForIncrementalReplication(DateTime startTime, DateTime endTime)
	{
		TagsAndNotesDeprecationStub("GetSocialDataForIncrementalReplication");
		SocialReplicationData socialReplicationData = new SocialReplicationData();
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		SocialComment[] commentsForReplication = socialCommentManager.GetCommentsForReplication(startTime, endTime);
		DeletedSocialComment[] deletedComments = socialCommentManager.GetDeletedComments(startTime, endTime);
		socialReplicationData.Comments = SocialCommentDetail.DetailsFromSocialComments(commentsForReplication);
		socialReplicationData.DeletedComments = DeletedSocialCommentDetail.DetailsFrom(deletedComments);
		SocialTag[] tagsForReplication = socialTagManager.GetTagsForReplication(startTime, endTime);
		DeletedSocialTag[] deletedTags = socialTagManager.GetDeletedTags(startTime, endTime);
		socialReplicationData.Tags = SocialTagDetail.DetailsFromSocialTags(tagsForReplication);
		socialReplicationData.DeletedTags = DeletedSocialTagDetail.DetailsFrom(deletedTags);
		SocialRating[] ratingsForReplication = socialRatingManager.GetRatingsForReplication(startTime, endTime);
		DeletedSocialRating[] deletedRatings = socialRatingManager.GetDeletedRatings(startTime, endTime);
		socialReplicationData.Ratings = SocialRatingDetail.DetailsFromSocialRatings(ratingsForReplication);
		socialReplicationData.DeletedRatings = DeletedSocialRatingDetail.DetailsFrom(deletedRatings);
		return socialReplicationData;
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialReplicationData GetSocialDataForFullReplication(string userAccountName)
	{
		TagsAndNotesDeprecationStub("GetSocialDataForFullReplication");
		SocialReplicationData socialReplicationData = new SocialReplicationData();
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		UserProfile userProfile = userProfileManager.GetUserProfile(userAccountName);
		SocialComment[] commentsForReplication = socialCommentManager.GetCommentsForReplication(userProfile);
		socialReplicationData.Comments = SocialCommentDetail.DetailsFromSocialComments(commentsForReplication);
		SocialTag[] tagsForReplication = socialTagManager.GetTagsForReplication(userProfile);
		socialReplicationData.Tags = SocialTagDetail.DetailsFromSocialTags(tagsForReplication);
		SocialRating[] ratingsForReplication = socialRatingManager.GetRatingsForReplication(userProfile);
		socialReplicationData.Ratings = SocialRatingDetail.DetailsFromSocialRatings(ratingsForReplication);
		return socialReplicationData;
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public bool ReplicateIncrementalSocialData(SocialReplicationData changes)
	{
		TagsAndNotesDeprecationStub("ReplicateIncrementalSocialData");
		if (changes == null)
		{
			throw new ArgumentNullException("changes");
		}
		bool result = true;
		if ((changes.Comments != null || changes.DeletedComments != null) && !ReplicateComments(changes.Comments, changes.DeletedComments))
		{
			result = false;
		}
		if ((changes.Tags != null || changes.DeletedTags != null) && !ReplicateTags(changes.Tags, changes.DeletedTags))
		{
			result = false;
		}
		if ((changes.Ratings != null || changes.DeletedRatings != null) && !ReplicateRatings(changes.Ratings, changes.DeletedRatings))
		{
			result = false;
		}
		return result;
	}

	[Obsolete("This method is  deprecated")]
	[WebMethod]
	public bool ReplicateFullSocialData(string userAccountName, SocialReplicationData changes)
	{
		TagsAndNotesDeprecationStub("ReplicateFullSocialData");
		if (string.IsNullOrEmpty(userAccountName))
		{
			throw new ArgumentNullException("userAccountName");
		}
		if (changes == null)
		{
			throw new ArgumentNullException("changes");
		}
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		UserProfile userProfile;
		try
		{
			userProfile = userProfileManager.GetUserProfile(userAccountName);
		}
		catch (UserNotFoundException ex)
		{
			ULS.SendTraceTag(1714973240u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateFullSocialData:User Not Found:{0}.{1}.", userAccountName, ex);
			return false;
		}
		if ((changes.DeletedComments != null && changes.DeletedComments.Length > 0) || (changes.DeletedTags != null && changes.DeletedTags.Length > 0) || (changes.DeletedRatings != null && changes.DeletedRatings.Length > 0))
		{
			ULS.SendTraceTag(1714973241u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateFullSocialData:Can not include any deleted data.");
			return false;
		}
		SocialCommentDetail[] comments = changes.Comments;
		foreach (SocialCommentDetail socialCommentDetail in comments)
		{
			if (!string.Equals(socialCommentDetail.Owner, userAccountName, StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(1714973281u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateFullSocialData:Can not include other user's comments({0}!={1}).", socialCommentDetail.Owner, userAccountName);
				return false;
			}
		}
		SocialTagDetail[] tags = changes.Tags;
		foreach (SocialTagDetail socialTagDetail in tags)
		{
			if (!string.Equals(socialTagDetail.Owner, userAccountName, StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(1714973282u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateFullSocialData:Can not include other user's tags({0}!={1}).", socialTagDetail.Owner, userAccountName);
				return false;
			}
		}
		SocialRatingDetail[] ratings = changes.Ratings;
		foreach (SocialRatingDetail socialRatingDetail in ratings)
		{
			if (!string.Equals(socialRatingDetail.Owner, userAccountName, StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(1714973283u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateFullSocialData:Can not include other user's ratings({0}!={1}).", socialRatingDetail.Owner, userAccountName);
				return false;
			}
		}
		SocialDataManager socialDataManager = new SocialCommentManager(SPServiceContext.Current);
		socialDataManager.BulkDeleteSocialDataOfUser(userProfile);
		bool result = true;
		if (changes.Comments != null && !ReplicateComments(changes.Comments, null))
		{
			result = false;
		}
		if (changes.Tags != null && !ReplicateTags(changes.Tags, null))
		{
			result = false;
		}
		if (changes.Ratings != null && !ReplicateRatings(changes.Ratings, null))
		{
			result = false;
		}
		return result;
	}

	private static void TagsAndNotesDeprecationStub(string operationName)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation))
		{
			ULS.SendTraceTag(6566489u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, operationName);
			throw new FaultException("This service operation is deprecated, you should remove the call by October 15th 2014");
		}
	}

	private static bool ReplicateTags(SocialTagDetail[] liveTags, DeletedSocialTagDetail[] deletedTags)
	{
		bool result = true;
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		if (deletedTags != null)
		{
			foreach (DeletedSocialTagDetail deletedSocialTagDetail in deletedTags)
			{
				try
				{
					UserProfile userProfile = userProfileManager.GetUserProfile(deletedSocialTagDetail.Owner);
					DeletedSocialTag deletedTag = new DeletedSocialTag(userProfile, new Uri(deletedSocialTagDetail.Url), deletedSocialTagDetail.DeletedTime, deletedSocialTagDetail.TermID);
					socialTagManager.ReplicateDeletedTag(deletedTag);
				}
				catch (UserNotFoundException ex)
				{
					ULS.SendTraceTag(1714973284u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateTags:User Not Found(RecordID={0}).{1}.", deletedSocialTagDetail.Owner, ex);
					result = false;
				}
			}
		}
		if (liveTags != null)
		{
			foreach (SocialTagDetail socialTagDetail in liveTags)
			{
				try
				{
					UserProfile userProfile2 = userProfileManager.GetUserProfile(socialTagDetail.Owner);
					SocialTag liveTag = new SocialTag(socialTagManager, userProfile2, new Uri(socialTagDetail.Url), socialTagDetail.LastModifiedTime, socialTagDetail.Term.Id, socialTagDetail.Term.Name, socialTagDetail.Title, socialTagDetail.IsPrivate);
					socialTagManager.ReplicateLiveTag(liveTag);
				}
				catch (UserNotFoundException ex2)
				{
					ULS.SendTraceTag(1714973285u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateTags:User Not Found(AccountName={0}).{1}.", socialTagDetail.Owner, ex2);
					result = false;
				}
			}
		}
		return result;
	}

	private static bool ReplicateComments(SocialCommentDetail[] liveComments, DeletedSocialCommentDetail[] deletedComments)
	{
		bool result = true;
		SocialCommentManager socialCommentManager = new SocialCommentManager(SPServiceContext.Current);
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		if (deletedComments != null)
		{
			foreach (DeletedSocialCommentDetail deletedSocialCommentDetail in deletedComments)
			{
				try
				{
					UserProfile userProfile = userProfileManager.GetUserProfile(deletedSocialCommentDetail.Owner);
					DeletedSocialComment deletedComment = new DeletedSocialComment(userProfile, new Uri(deletedSocialCommentDetail.Url), deletedSocialCommentDetail.DeletedTime, deletedSocialCommentDetail.LastModifiedTime);
					socialCommentManager.ReplicateDeletedComment(deletedComment);
				}
				catch (UserNotFoundException ex)
				{
					ULS.SendTraceTag(1714973286u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateComments:User Not Found(RecordID={0}).{1}.", deletedSocialCommentDetail.Owner, ex);
					result = false;
				}
			}
		}
		if (liveComments != null)
		{
			foreach (SocialCommentDetail socialCommentDetail in liveComments)
			{
				try
				{
					UserProfile userProfile2 = userProfileManager.GetUserProfile(socialCommentDetail.Owner);
					SocialComment liveComment = new SocialComment(socialCommentManager, -1L, userProfile2, new Uri(socialCommentDetail.Url), socialCommentDetail.LastModifiedTime, socialCommentDetail.Comment, socialCommentDetail.IsHighPriority, socialCommentDetail.Title);
					socialCommentManager.ReplicateLiveComment(liveComment);
				}
				catch (UserNotFoundException ex2)
				{
					ULS.SendTraceTag(1714973287u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateComments:User Not Found(AccountName={0}).{1}.", socialCommentDetail.Owner, ex2);
					result = false;
				}
			}
		}
		return result;
	}

	private static bool ReplicateRatings(SocialRatingDetail[] liveRatings, DeletedSocialRatingDetail[] deletedRatings)
	{
		bool result = true;
		SocialRatingManager socialRatingManager = new SocialRatingManager(SPServiceContext.Current);
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.Current);
		if (deletedRatings != null)
		{
			foreach (DeletedSocialRatingDetail deletedSocialRatingDetail in deletedRatings)
			{
				try
				{
					UserProfile userProfile = userProfileManager.GetUserProfile(deletedSocialRatingDetail.Owner);
					DeletedSocialRating deletedRating = new DeletedSocialRating(userProfile, new Uri(deletedSocialRatingDetail.Url), deletedSocialRatingDetail.DeletedTime);
					socialRatingManager.ReplicateDeletedRating(deletedRating);
				}
				catch (UserNotFoundException ex)
				{
					ULS.SendTraceTag(1714973288u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateRatings:User Not Found(RecordID={0}).{1}.", deletedSocialRatingDetail.Owner, ex);
					result = false;
				}
			}
		}
		if (liveRatings != null)
		{
			foreach (SocialRatingDetail socialRatingDetail in liveRatings)
			{
				try
				{
					UserProfile userProfile2 = userProfileManager.GetUserProfile(socialRatingDetail.Owner);
					SocialRating liveRating = new SocialRating(socialRatingManager, userProfile2, new Uri(socialRatingDetail.Url), socialRatingDetail.LastModifiedTime, checked(socialRatingDetail.Rating * 20), socialRatingDetail.Title);
					socialRatingManager.ReplicateLiveRating(liveRating);
				}
				catch (UserNotFoundException ex2)
				{
					ULS.SendTraceTag(1714973289u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "ReplicateRatings:User Not Found(AccountName={0}).{1}.", socialRatingDetail.Owner, ex2);
					result = false;
				}
			}
		}
		return result;
	}
}
