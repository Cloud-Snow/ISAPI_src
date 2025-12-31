using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.Office.Server.Search.Extended.Administration.Facade;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal class FeaturedContentHelper : Microsoft.Office.Server.Search.Extended.Administration.Facade.KeywordHelper
{
	private Keyword _keyword;

	private FeaturedContent _featuredContent;

	internal string FeaturedContentTitle
	{
		get
		{
			if (_featuredContent == null)
			{
				return "";
			}
			return _featuredContent.Name;
		}
	}

	internal string FeaturedContentUrl
	{
		get
		{
			if (_featuredContent == null)
			{
				return "";
			}
			return _featuredContent.Uri.ToString();
		}
	}

	internal DateTime? FeaturedContentStartDate
	{
		get
		{
			if (_featuredContent == null)
			{
				return null;
			}
			return _featuredContent.StartDate;
		}
	}

	internal DateTime? FeaturedContentEndDate
	{
		get
		{
			if (_featuredContent == null)
			{
				return null;
			}
			return _featuredContent.EndDate;
		}
	}

	internal string FeaturedContentStartDateString
	{
		get
		{
			if (_featuredContent == null)
			{
				return "";
			}
			return _featuredContent.StartDate.ToString();
		}
	}

	internal string FeaturedContentEndDateString
	{
		get
		{
			if (_featuredContent == null)
			{
				return "";
			}
			return _featuredContent.EndDate.ToString();
		}
	}

	internal string FeaturedContentKeywordTerm
	{
		get
		{
			if (_featuredContent != null)
			{
				return _featuredContent.Keyword.Term;
			}
			return "";
		}
	}

	internal ArrayList UserConexts
	{
		get
		{
			ArrayList arrayList = new ArrayList();
			if (_featuredContent != null)
			{
				foreach (Context context in _featuredContent.Contexts)
				{
					arrayList.Add(context.Name);
				}
			}
			return arrayList;
		}
	}

	internal FeaturedContentHelper(string siteID)
		: base(siteID)
	{
	}

	internal FeaturedContentHelper(string SiteID, SPServiceContext ServiceContext)
		: base(SiteID, ServiceContext)
	{
	}

	internal bool InitFeaturedContentHelper(string keyWordTerm, string featuredContentName)
	{
		bool result = false;
		_featuredContent = null;
		try
		{
			base.Title = keyWordTerm;
			if (_keyword == null)
			{
				_keyword = GetKeyword(keyWordTerm);
			}
			if (_keyword != null && !string.IsNullOrEmpty(featuredContentName))
			{
				_featuredContent = _keyword.FeaturedContent.GetFeaturedContent(featuredContentName);
				result = true;
			}
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			_lastError = ex.Message;
			ULS.SendExceptionTag(1684813685u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
		return result;
	}

	internal bool KeywordExists(string keyWordTerm)
	{
		_keyword = GetKeyword(keyWordTerm);
		if (_keyword != null && _keyword.Term.Equals(keyWordTerm))
		{
			return true;
		}
		return false;
	}

	internal bool FeaturedContentExists(string featuredContentName)
	{
		if (!string.IsNullOrEmpty(featuredContentName) && _keyword.FeaturedContent.GetFeaturedContent(featuredContentName) != null)
		{
			return true;
		}
		return false;
	}

	internal ArrayList GetFeaturedContentNames(string keyWordTerm)
	{
		ArrayList arrayList = new ArrayList();
		_keyword = GetKeyword(keyWordTerm);
		try
		{
			IEnumerator<FeaturedContent> enumerator = _keyword.FeaturedContent.GetEnumerator();
			enumerator.Reset();
			enumerator.MoveNext();
			while (enumerator.Current != null)
			{
				arrayList.Add(enumerator.Current.Name);
				enumerator.MoveNext();
			}
			return arrayList;
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			_lastError = ex.Message;
			ULS.SendExceptionTag(1684813686u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
	}

	internal bool AddFeaturedConent(string keyWordTerm, string title, string url, ArrayList userContexts, DateTime? startDate, DateTime? endDate)
	{
		bool result = true;
		try
		{
			_keyword = GetKeyword(keyWordTerm);
			FeaturedContent featuredContent = _keyword.AddFeaturedContent(title);
			if (featuredContent != null)
			{
				featuredContent.Uri = new Uri(url);
				if (startDate.HasValue)
				{
					featuredContent.StartDate = startDate;
				}
				if (endDate.HasValue)
				{
					featuredContent.EndDate = endDate;
				}
				AttachContexts(featuredContent, userContexts);
				ULS.SendTraceTag(1684813687u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Added new featured content '" + title + "', for keyword '" + keyWordTerm + "'");
			}
			else
			{
				result = false;
				ULS.SendTraceTag(1684813688u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Adding new featured content '" + title + "', for keyword '" + keyWordTerm + "' failed");
			}
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			_lastError = ex.Message;
			ULS.SendTraceTag(1684813689u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Exception adding featuredcontent: " + _lastError);
			ULS.SendExceptionTag(1684813690u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
		return result;
	}

	internal bool ModifyFeaturedConent(string keyWordTerm, string featuredContentName, string newName, string url, ArrayList contexts, DateTime? startDate, DateTime? endDate)
	{
		bool result = true;
		if (InitFeaturedContentHelper(keyWordTerm, featuredContentName))
		{
			if (_featuredContent == null)
			{
				ULS.SendTraceTag(1684813872u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Attempt to modify featured content '" + featuredContentName + "' has failed. Creating a new featured content with the same name.");
				result = AddFeaturedConent(keyWordTerm, newName, url, contexts, startDate, endDate);
			}
			else
			{
				try
				{
					_featuredContent.Name = newName;
					_featuredContent.Uri = new Uri(url);
					_featuredContent.StartDate = startDate;
					_featuredContent.EndDate = endDate;
					AttachContexts(_featuredContent, contexts);
					ULS.SendTraceTag(1684813873u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Modifie featured content '" + featuredContentName + "' for keyword '" + keyWordTerm + "'.");
				}
				catch (Exception ex)
				{
					if (ex is AdminException)
					{
						throw;
					}
					result = false;
					_lastError = ex.Message;
					ULS.SendTraceTag(1684813874u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Modify featured content '" + featuredContentName + "' failed. exception was thrown updating the featued content.");
					ULS.SendExceptionTag(1684813875u, ULSCat.msoulscat_SEARCH_Admin, ex);
					throw;
				}
			}
		}
		else
		{
			result = false;
			_lastError = "Could not load featuredContent: " + featuredContentName;
			ULS.SendTraceTag(1684813876u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Modify featured content '" + featuredContentName + "' failed.");
		}
		return result;
	}

	internal bool DeleteFeaturedContent(string featuredContentName)
	{
		return DeleteKeywordChild(Microsoft.Office.Server.Search.Extended.Administration.Facade.ChildType.FeaturedContent, featuredContentName);
	}

	private void AttachContexts(FeaturedContent fc, ArrayList contexts)
	{
		fc.Contexts.Clear();
		foreach (string context in contexts)
		{
			Context cx = _searchSettingsGroup.Contexts[context];
			if (!fc.Contexts.ContainsContext(context))
			{
				fc.AttachContext(cx);
			}
		}
	}
}
