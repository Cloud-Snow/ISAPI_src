using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.ServiceModel;
using System.Web;
using System.Web.Script.Services;
using System.Web.Services;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SocialData;

[Obsolete("This Web-Service is deprecated")]
[ScriptService]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[WebServiceBinding(ConformsTo = WsiProfiles.BasicProfile1_1)]
public sealed class SocialDataInternalService : WebService
{
	[Obsolete("This class is deprecated")]
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public class TermChange
	{
		private int m_changetype;

		private Guid m_termid;

		private string m_term;

		private bool m_isPrivate;

		public int ChangeType
		{
			get
			{
				return m_changetype;
			}
			set
			{
				m_changetype = value;
			}
		}

		public Guid TermID
		{
			get
			{
				return m_termid;
			}
			set
			{
				m_termid = value;
			}
		}

		public string Term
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
	}

	[Obsolete("This class is deprecated")]
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public class SocialTagInternal
	{
		public string Term { get; set; }

		public string TermFullPathName { get; set; }

		public Guid TermID { get; set; }

		public string Path { get; set; }

		public bool IsPrivate { get; set; }

		internal SocialTagInternal()
		{
		}

		internal SocialTagInternal(SocialTag tag)
		{
			Term = tag.Term.Name;
			TermID = tag.Term.Id;
			IsPrivate = tag.IsPrivate;
			Path = tag.Term.GetPath();
			TermFullPathName = tag.Term.Name;
			if (tag.Term.TermSet != null)
			{
				TermFullPathName = string.Format(CultureInfo.InvariantCulture, "[{0}:{1}]", new object[2]
				{
					tag.Term.TermSet.Name,
					tag.Term.GetPath()
				});
			}
		}

		internal SocialTagInternal(SocialTerm term)
		{
			Term = term.Term.Name;
			TermID = term.Term.Id;
			Path = term.Term.GetPath();
			TermFullPathName = term.Term.Name;
			if (term.Term.TermSet != null)
			{
				TermFullPathName = string.Format(CultureInfo.InvariantCulture, "[{0}:{1}]", new object[2]
				{
					term.Term.TermSet.Name,
					term.Term.GetPath()
				});
			}
		}
	}

	[Obsolete("This class is deprecated")]
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public class SocialTagEnvelopeInternal
	{
		private SocialTagInternal[] m_mytags;

		private SocialTagInternal[] m_othertags;

		public SocialTagInternal[] MyTags
		{
			get
			{
				return m_mytags;
			}
			set
			{
				m_mytags = value;
			}
		}

		public SocialTagInternal[] OtherTags
		{
			get
			{
				return m_othertags;
			}
			set
			{
				m_othertags = value;
			}
		}

		internal SocialTagEnvelopeInternal()
		{
		}

		internal SocialTagEnvelopeInternal(Uri uri, int maxOtherTerm)
		{
			SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
			SocialTag[] tags = socialTagManager.GetTags(uri);
			ConvertSocialTagToInternalFormat(tags);
			SocialTerm[] terms = socialTagManager.GetTerms(uri, maxOtherTerm);
			ConvertSocialTermToInternalFormat(terms);
		}

		private void ConvertSocialTagToInternalFormat(SocialTag[] tags)
		{
			if (tags != null && tags.Length != 0)
			{
				MyTags = new SocialTagInternal[tags.Length];
				for (int i = 0; i < tags.Length; i = checked(i + 1))
				{
					MyTags[i] = new SocialTagInternal(tags[i]);
				}
			}
		}

		private void ConvertSocialTermToInternalFormat(SocialTerm[] terms)
		{
			if (terms != null && terms.Length != 0)
			{
				OtherTags = new SocialTagInternal[terms.Length];
				for (int i = 0; i < terms.Length; i = checked(i + 1))
				{
					OtherTags[i] = new SocialTagInternal(terms[i]);
				}
			}
		}
	}

	[Obsolete("This class is deprecated")]
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public class SocialUrlInternalInfo
	{
		private SocialUrlInternal[] m_socialurlinternal;

		public SocialUrlInternal[] SocialUrlInternal
		{
			get
			{
				return m_socialurlinternal;
			}
			set
			{
				m_socialurlinternal = value;
			}
		}

		public SocialUrlInternalInfo()
		{
		}

		internal SocialUrlInternalInfo(SocialUrlInternal[] socialurlinternal)
		{
			SocialUrlInternal = socialurlinternal;
		}
	}

	[Obsolete("This class is deprecated")]
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public class SocialUrlInternal
	{
		private Uri m_url;

		private long m_count;

		private string m_title;

		private string m_imageurl;

		private DateTime m_lastmodifiedtime;

		public Uri Url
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

		public string ImageUrl
		{
			get
			{
				return m_imageurl;
			}
			set
			{
				m_imageurl = value;
			}
		}

		public DateTime LastModifiedTime
		{
			get
			{
				return m_lastmodifiedtime;
			}
			set
			{
				m_lastmodifiedtime = value;
			}
		}

		public SocialUrlInternal()
		{
		}

		internal SocialUrlInternal(Uri url, long count, string title, DateTime lastModifedTime)
		{
			Url = url;
			Count = count;
			Title = title;
			ImageUrl = SPUtility.MapToIcon(SPContext.Current.Web, url.AbsoluteUri, string.Empty, IconSize.Size32);
			LastModifiedTime = lastModifedTime;
		}
	}

	private const string DeprecationMessage = "This service operation is deprecated, you should remove the call by October 15th 2014";

	public SocialDataInternalService()
	{
		base.Context.Response.AppendHeader("X-Content-Type-Options", "nosniff");
	}

	[WebMethod]
	public string GetNormalizedPageUrl(string pageUrl)
	{
		TagsAndNotesDeprecationStub("GetNormalizedPageUrl");
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(string.Empty);
		}
		Uri pageUri = Microsoft.Office.Server.SocialData.SocialItemUrlNormalizer.GetPageUri(new Uri(pageUrl), HttpContext.Current);
		return pageUri.AbsoluteUri;
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialTagEnvelopeInternal GetSocialTagInternal(string targetPage, int maximumItemsToReturn)
	{
		TagsAndNotesDeprecationStub("GetSocialTagInternal");
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(string.Empty);
		}
		Uri uri = new Uri(targetPage);
		return new SocialTagEnvelopeInternal(uri, maximumItemsToReturn);
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialTagEnvelopeInternal ManageTagInternal(string targetPage, string title, TermChange[] changes, int maximumItemsToReturn)
	{
		TagsAndNotesDeprecationStub("ManageTagInternal");
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(string.Empty);
		}
		if (string.IsNullOrEmpty(targetPage))
		{
			throw new ArgumentNullException("targetPage");
		}
		if (changes == null)
		{
			throw new ArgumentNullException("changes");
		}
		Uri url = new Uri(targetPage);
		if (changes.Length == 0)
		{
			return null;
		}
		SocialTagManager socialTagManager = new SocialTagManager();
		foreach (TermChange termChange in changes)
		{
			if (termChange.ChangeType == 0 || termChange.ChangeType == 1)
			{
				socialTagManager.AddTag(url, termChange.TermID, termChange.Term, title, termChange.IsPrivate);
			}
			else if (termChange.ChangeType == 2)
			{
				socialTagManager.DeleteTag(url, termChange.TermID);
			}
			else if (termChange.ChangeType == 3)
			{
				socialTagManager.UpdateTag(url, termChange.TermID, null, termChange.IsPrivate);
			}
		}
		return GetSocialTagInternal(targetPage, maximumItemsToReturn);
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public SocialUrlInternalInfo GetUrlsTaggedWith(string term, int scopeday)
	{
		TagsAndNotesDeprecationStub("GetUrlsTaggedWith");
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(string.Empty);
		}
		DateTime date = DateTime.Now.AddDays(scopeday);
		DateTime value = SPContext.Current.Web.RegionalSettings.TimeZone.LocalTimeToUTC(date);
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		SocialUrl[] allUrlsTaggedWith = socialTagManager.GetAllUrlsTaggedWith(new Guid(term), value);
		if (allUrlsTaggedWith == null || allUrlsTaggedWith.Length == 0)
		{
			return null;
		}
		SocialUrlInternal[] array = new SocialUrlInternal[allUrlsTaggedWith.Length];
		for (int i = 0; i < allUrlsTaggedWith.Length; i = checked(i + 1))
		{
			array[i] = ConvertSocialUrlToInternal(allUrlsTaggedWith[i]);
		}
		return new SocialUrlInternalInfo(array);
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public List<string[][]> GetTaggedItemsBySearch(string termID, int max)
	{
		TagsAndNotesDeprecationStub("GetTaggedItemsBySearch");
		try
		{
			if (!SPUtility.ValidateFormDigest())
			{
				throw new SPException(string.Empty);
			}
			List<string[][]> list = new List<string[][]>();
			SearchServiceApplicationProxy proxy = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current);
			using (KeywordQuery keywordQuery = new KeywordQuery(proxy))
			{
				keywordQuery.RowLimit = max;
				keywordQuery.TrimDuplicates = false;
				keywordQuery.ResultTypes = ResultType.RelevantResults;
				keywordQuery.SelectProperties.AddRange(new string[3] { "title", "popularsocialtags", "path" });
				keywordQuery.QueryText = "SocialTagId:\"" + termID + "\"";
				ResultTableCollection resultTableCollection = keywordQuery.Execute();
				ResultTable resultTable = resultTableCollection[ResultType.RelevantResults];
				if (resultTable.RowCount > 0)
				{
					int ordinal = resultTable.GetOrdinal("title");
					int ordinal2 = resultTable.GetOrdinal("path");
					int ordinal3 = resultTable.GetOrdinal("popularsocialtags");
					while (resultTable.Read())
					{
						string text = resultTable.GetString(ordinal);
						string text2 = resultTable.GetString(ordinal2);
						string popularSocialTagsValue = resultTable.GetString(ordinal3);
						List<string> list2 = ParsePopularSocialTags(popularSocialTagsValue);
						string text3 = SPUtility.MapToIcon(SPContext.Current.Web, text2, string.Empty, IconSize.Size32);
						list.Add(new string[2][]
						{
							new string[3] { text, text2, text3 },
							list2.ToArray()
						});
					}
				}
			}
			return list;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731226992u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.VerboseEx, "SocialDataInternalService.GetTaggedItemsBySearch error: {0}", ex);
			throw;
		}
	}

	private static List<string> ParsePopularSocialTags(string popularSocialTagsValue)
	{
		List<string> list = new List<string>();
		if (!string.IsNullOrEmpty(popularSocialTagsValue))
		{
			string[] array = popularSocialTagsValue.Split(new string[1] { ";#" }, StringSplitOptions.RemoveEmptyEntries);
			string[] array2 = array;
			foreach (string text in array2)
			{
				int num = text.LastIndexOf("||", StringComparison.OrdinalIgnoreCase);
				string item = text.Substring(checked(num + 2));
				list.Add(item);
			}
		}
		return list;
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public void AddQuickTag(string targetPage, string title, int quickTagId)
	{
		TagsAndNotesDeprecationStub("AddQuickTag");
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(string.Empty);
		}
		if (string.IsNullOrEmpty(targetPage))
		{
			throw new ArgumentNullException("targetPage");
		}
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		socialTagManager.AddQuickTag(culrure: (SPContext.Current == null || SPContext.Current.Web == null) ? null : new CultureInfo(checked((int)SPContext.Current.Web.RegionalSettings.LocaleId)), tag: (Microsoft.Office.Server.SocialData.QuickTag)quickTagId, url: new Uri(targetPage), title: title);
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public int GetAvailableSocialItemTypeMask()
	{
		TagsAndNotesDeprecationStub("GetAvailableSocialItemTypeMask");
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(string.Empty);
		}
		Microsoft.Office.Server.SocialData.SocialItemType availableSocialItemType = Microsoft.Office.Server.SocialData.SocialDataGlobal.GetAvailableSocialItemType(HttpContext.Current);
		return checked((int)availableSocialItemType);
	}

	[Obsolete("This method is deprecated")]
	[WebMethod]
	public string GetSocialNotification(string targetPage)
	{
		TagsAndNotesDeprecationStub("GetSocialNotification");
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(string.Empty);
		}
		if (string.IsNullOrEmpty(targetPage))
		{
			throw new ArgumentNullException("targetPage");
		}
		SocialTagManager socialTagManager = new SocialTagManager(SPServiceContext.Current);
		SocialCommentManager socialCommentManager = new SocialCommentManager();
		Uri url = new Uri(targetPage);
		return checked(socialCommentManager.GetCountInternal(null, url) + socialTagManager.GetCountInternal(null, url)).ToString(CultureInfo.InvariantCulture);
	}

	private static void TagsAndNotesDeprecationStub(string operationName)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation))
		{
			ULS.SendTraceTag(6566488u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, operationName);
			throw new FaultException("This service operation is deprecated, you should remove the call by October 15th 2014");
		}
	}

	private static SocialUrlInternal ConvertSocialUrlToInternal(SocialUrl src)
	{
		return new SocialUrlInternal(src.Url, src.Count, src.Title, src.LastModifiedTime);
	}
}
