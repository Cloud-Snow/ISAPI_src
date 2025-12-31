using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Extended.Administration.Common;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.Office.Server.Search.Extended.Administration.Facade;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal class BestBetHelper : Microsoft.Office.Server.Search.Extended.Administration.Facade.KeywordHelper
{
	private BestBet _bestBet;

	private BestBet _bestBetObj;

	internal BestBetHelper(string siteID)
		: base(siteID)
	{
	}

	internal BestBetHelper()
	{
	}

	internal BestBetHelper(string SiteID, SPServiceContext ServiceContext)
		: base(SiteID, ServiceContext)
	{
	}

	internal bool CheckBestBetDuplicate(string keyword, string bestBetName)
	{
		BestBetCollection bestBets = GetKeyword(keyword).BestBets;
		try
		{
			if (bestBets.ContainsBestBet(bestBetName))
			{
				base.HelperExceptionMap = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_BestBetExists;
				return true;
			}
			return false;
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813665u, ULSCatBase.msoulscat_Unknown, ex);
			throw;
		}
	}

	private BestBet GetBestBet(string bestBetText)
	{
		if (_bestBet == null)
		{
			_bestBet = base.Key.BestBets.GetBestBet(bestBetText);
		}
		return _bestBet;
	}

	internal string GetBestBetTitle(string bestBetText)
	{
		return GetBestBet(bestBetText).Name;
	}

	internal DateTime? BestBetStartDate()
	{
		if (_bestBetObj == null)
		{
			return null;
		}
		return _bestBetObj.StartDate;
	}

	internal DateTime? BestBetEndDate()
	{
		if (_bestBetObj == null)
		{
			return null;
		}
		return _bestBetObj.EndDate;
	}

	internal Dictionary<string, object> GetSingleBestBet(string keywordName, string bestBetName)
	{
		try
		{
			_bestBetObj = GetKeyword(keywordName).BestBets.GetBestBet(bestBetName);
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendTraceTag(1684813666u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "No BestBet " + bestBetName + " was found for Keyword " + keywordName + ".");
			base.HelperExceptionMap = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_FailedGetBestBet;
			throw;
		}
		if (_bestBetObj == null)
		{
			ULS.SendTraceTag(1684813667u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "BestBet " + bestBetName + " was returned as null.");
			base.HelperExceptionMap = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_FailedGetBestBet;
			return null;
		}
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Title", _bestBetObj.Name);
		if (!string.IsNullOrEmpty(_bestBetObj.Description))
		{
			dictionary.Add("Description", _bestBetObj.Description);
		}
		else
		{
			dictionary.Add("Description", "");
		}
		if (!string.IsNullOrEmpty(_bestBetObj.Uri.ToString()))
		{
			dictionary.Add("Url", _bestBetObj.Uri.ToString());
		}
		else
		{
			dictionary.Add("Url", "");
		}
		dictionary.Add("StartDate", _bestBetObj.StartDate.ToString());
		dictionary.Add("EndDate", _bestBetObj.EndDate.ToString());
		List<string> list = new List<string>();
		foreach (Context context in _bestBetObj.Contexts)
		{
			list.Add(context.Name);
		}
		dictionary.Add("UserContexts", list);
		return dictionary;
	}

	internal bool SaveBestBet(Mode AddNew, string keywordName, string bestBetNameURL, string bestBetName, string bestBetDesc, string url, DateTime? startDt, DateTime? endDt, string[] userCtxArr)
	{
		BestBet bestBet = null;
		switch (AddNew)
		{
		case Mode.Add:
			if (GetKeyword(keywordName).BestBets.ContainsBestBet(bestBetName))
			{
				ULS.SendTraceTag(1684813668u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "BestBet " + bestBetName + " already exists for " + keywordName + ".");
				return false;
			}
			bestBet = GetKeyword(keywordName).BestBets.AddBestBet(bestBetName);
			break;
		case Mode.Edit:
			if (!string.Equals(bestBetNameURL, bestBetName, StringComparison.OrdinalIgnoreCase) && GetKeyword(keywordName).BestBets.ContainsBestBet(bestBetName))
			{
				ULS.SendTraceTag(1731226680u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "BestBet " + bestBetName + " does not exist for " + keywordName + ".");
				return false;
			}
			bestBet = GetKeyword(keywordName).BestBets.GetBestBet(bestBetNameURL);
			bestBet.Name = bestBetName;
			break;
		}
		bestBet.Description = bestBetDesc;
		bestBet.Uri = new Uri(url);
		bestBet.StartDate = startDt;
		bestBet.EndDate = endDt;
		bestBet.Contexts.Clear();
		foreach (string context in userCtxArr)
		{
			Context context2 = _searchSettingsGroup.Contexts.GetContext(context);
			bestBet.AttachContext(context2);
		}
		return true;
	}
}
