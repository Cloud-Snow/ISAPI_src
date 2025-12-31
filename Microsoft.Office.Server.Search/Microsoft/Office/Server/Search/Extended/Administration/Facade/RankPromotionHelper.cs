using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Extended.Administration.Common;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Extended.Administration.Facade;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal sealed class RankPromotionHelper : Microsoft.Office.Server.Search.Extended.Administration.Facade.AdminOMHelperBase
{
	private Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException _promotionException = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_NoException;

	internal Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException PromotionException => _promotionException;

	internal RankPromotionHelper(string siteID)
		: base(siteID)
	{
	}

	internal RankPromotionHelper(string SiteID, SPServiceContext ServiceContext)
		: base(SiteID, ServiceContext)
	{
	}

	internal Dictionary<string, object> GetPromotion(string promoName, string keyword, Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode promoMode)
	{
		Promotion promotion = null;
		DateTime? dateTime = null;
		DateTime? dateTime2 = null;
		Dictionary<string, object> dictionary = null;
		try
		{
			if (string.IsNullOrEmpty(keyword))
			{
				promotion = _searchSettingsGroup.PromotionsWithoutKeyword.GetPromotion(promoName);
				if (promotion == null)
				{
					_promotionException = ((promoMode == Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.B) ? Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_FailedGetSiteBoost : Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_FailedGetSiteDemotion);
				}
			}
			else
			{
				if (_searchSettingsGroup.Keywords.GetKeyword(keyword) == null)
				{
					_promotionException = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_FailedGetKeyword;
					return dictionary;
				}
				promotion = _searchSettingsGroup.Keywords.GetKeyword(keyword).Promotions[promoName];
				if (promotion == null)
				{
					_promotionException = ((promoMode == Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.B) ? Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_FailedGetKeywordBoost : Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_FailedGetKeywordDemotion);
				}
			}
			if (promotion != null)
			{
				dictionary = new Dictionary<string, object>();
				List<string> list = new List<string>();
				List<string> list2 = new List<string>();
				dictionary.Add("Title", string.Empty);
				dictionary.Add("Urls", list);
				dictionary.Add("UserContexts", list2);
				dictionary.Add("StartDate", dateTime);
				dictionary.Add("EndDate", dateTime2);
				dictionary["Title"] = promotion.Name;
				if (string.IsNullOrEmpty(keyword))
				{
					IEnumerator<PromotedLocation> promotedLocationEnumerator = promotion.PromotedItems.GetPromotedLocationEnumerator();
					while (promotedLocationEnumerator.MoveNext())
					{
						list.Add(promotedLocationEnumerator.Current.Uri.ToString());
					}
				}
				else
				{
					IEnumerator<PromotedDocument> promotedDocumentEnumerator = promotion.PromotedItems.GetPromotedDocumentEnumerator();
					while (promotedDocumentEnumerator.MoveNext())
					{
						list.Add(promotedDocumentEnumerator.Current.DocumentId);
					}
				}
				foreach (Context context in promotion.Contexts)
				{
					list2.Add(context.Name);
				}
				dictionary["StartDate"] = promotion.StartDate;
				dictionary["EndDate"] = promotion.EndDate;
			}
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813934u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
		return dictionary;
	}

	internal bool SavePromotion(string newPromoName, string[] urlArr, string[] userCtxArr, DateTime? startDt, DateTime? endDt, string keyword, Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode promoMode, string oldPromoName)
	{
		bool result = false;
		Promotion promotion = null;
		int boostValue = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.SITE_BOOST_VALUE;
		try
		{
			if (string.IsNullOrEmpty(keyword))
			{
				switch (promoMode)
				{
				case Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.B:
					boostValue = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.SITE_BOOST_VALUE;
					break;
				case Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.D:
					boostValue = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.SITE_DEMOTION_VALUE;
					break;
				}
				if (!string.IsNullOrEmpty(oldPromoName))
				{
					if (string.Compare(newPromoName, oldPromoName, ignoreCase: true, CultureInfo.CurrentCulture) != 0 && _searchSettingsGroup.PromotionsWithoutKeyword.ContainsPromotion(newPromoName))
					{
						_promotionException = ((promoMode == Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.B) ? Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_SiteBoost_Exists : Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_SiteDemotion_Exists);
						return false;
					}
					promotion = _searchSettingsGroup.PromotionsWithoutKeyword.GetPromotion(oldPromoName);
				}
				else
				{
					if (_searchSettingsGroup.PromotionsWithoutKeyword.ContainsPromotion(newPromoName))
					{
						_promotionException = ((promoMode == Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.B) ? Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_SiteBoost_Exists : Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_SiteDemotion_Exists);
						return false;
					}
					promotion = _searchSettingsGroup.PromotionsWithoutKeyword.AddPromotion(newPromoName);
				}
				if (promotion != null)
				{
					promotion.Name = newPromoName;
					promotion.BoostValue = boostValue;
					promotion.StartDate = startDt;
					promotion.EndDate = endDt;
					promotion.PromotedItems.Clear();
					foreach (string uriString in urlArr)
					{
						Uri uri = new Uri(uriString);
						promotion.PromotedItems.AddPromotedLocation(uri);
					}
					promotion.Contexts.Clear();
					foreach (string context in userCtxArr)
					{
						Context context2 = _searchSettingsGroup.Contexts.GetContext(context);
						promotion.AttachContext(context2);
					}
					result = true;
				}
			}
			else
			{
				switch (promoMode)
				{
				case Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.B:
					boostValue = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.KEYWORD_BOOST_VALUE;
					break;
				case Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.D:
					boostValue = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminConstants.KEYWORD_DEMOTION_VALUE;
					break;
				}
				if (_searchSettingsGroup.Keywords.GetKeyword(keyword) == null)
				{
					_promotionException = Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_FailedGetKeyword;
					return false;
				}
				if (!string.IsNullOrEmpty(oldPromoName))
				{
					if (string.Compare(newPromoName, oldPromoName, ignoreCase: true, CultureInfo.CurrentCulture) != 0 && _searchSettingsGroup.Keywords.GetKeyword(keyword).Promotions.ContainsPromotion(newPromoName))
					{
						_promotionException = ((promoMode == Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.B) ? Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_KeywordBoost_Exists : Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_KeywordDemotion_Exists);
						return false;
					}
					promotion = _searchSettingsGroup.Keywords.GetKeyword(keyword).Promotions[oldPromoName];
				}
				else
				{
					if (_searchSettingsGroup.Keywords[keyword].Promotions.ContainsPromotion(newPromoName))
					{
						_promotionException = ((promoMode == Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.B) ? Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_KeywordBoost_Exists : Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminException.FSAdmin_Exception_KeywordDemotion_Exists);
						return false;
					}
					promotion = _searchSettingsGroup.Keywords[keyword].AddPromotion(newPromoName);
				}
				if (promotion != null)
				{
					promotion.Name = newPromoName;
					promotion.BoostValue = boostValue;
					promotion.StartDate = startDt;
					promotion.EndDate = endDt;
					promotion.PromotedItems.Clear();
					promotion.PromotedItems.AddPromotedDocument(urlArr[0]);
					promotion.Contexts.Clear();
					foreach (string context3 in userCtxArr)
					{
						Context cx = _searchSettingsGroup.Contexts[context3];
						promotion.AttachContext(cx);
					}
					result = true;
				}
			}
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813935u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
		return result;
	}

	internal bool KeywordExists(string keyWordTerm)
	{
		Keyword keyword = _searchSettingsGroup.Keywords.GetKeyword(keyWordTerm);
		if (keyword != null && keyword.Term.Equals(keyWordTerm))
		{
			return true;
		}
		return false;
	}

	internal DataTable GetGlobalPromotions(string searchValue, int offset, int pageSize, string sortExpr, ref int totalRecords, Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode promoMode)
	{
		try
		{
			DataTable dataTable = new DataTable();
			dataTable.Locale = CultureInfo.InvariantCulture;
			dataTable.Columns.Add("Title", typeof(string));
			dataTable.Columns.Add("TitleUrlEncoded", typeof(string));
			SortDirection sortDirection = SortDirection.Ascending;
			if (sortExpr.Trim().Length > 0)
			{
				string[] array = Regex.Split(sortExpr.Trim(), " ");
				if (array[1] != "asc")
				{
					sortDirection = SortDirection.Descending;
				}
			}
			IEnumerator<Promotion> enumerator;
			if (promoMode == Microsoft.Office.Server.Search.Extended.Administration.Common.PromotionMode.B)
			{
				totalRecords = _searchSettingsGroup.GetPromotionsWithoutKeyword(searchValue).PromotionCount;
				enumerator = _searchSettingsGroup.GetPromotionsWithoutKeyword(searchValue).GetPromotionEnumerator(PromotionSortField.Name, sortDirection, offset, pageSize);
			}
			else
			{
				totalRecords = _searchSettingsGroup.GetPromotionsWithoutKeyword(searchValue).DemotionCount;
				enumerator = _searchSettingsGroup.GetPromotionsWithoutKeyword(searchValue).GetDemotionEnumerator(PromotionSortField.Name, sortDirection, offset, pageSize);
			}
			while (enumerator.MoveNext())
			{
				Promotion current = enumerator.Current;
				DataRow dataRow = dataTable.NewRow();
				dataRow["Title"] = current.Name;
				dataRow["TitleUrlEncoded"] = SPHttpUtility.UrlKeyValueEncode(current.Name);
				dataTable.Rows.Add(dataRow);
			}
			return dataTable;
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813936u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
	}

	internal bool DeleteGlobalPromotion(string promoName)
	{
		bool flag = false;
		PromotionCollection promotionCollection = null;
		try
		{
			promotionCollection = _searchSettingsGroup.GetPromotionsWithoutKeyword(promoName);
			if (promotionCollection != null && promotionCollection.ContainsPromotion(promoName))
			{
				promotionCollection.RemovePromotion(promoName);
				flag = true;
			}
		}
		catch (Exception ex)
		{
			if (ex is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813937u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw;
		}
		return true;
	}
}
