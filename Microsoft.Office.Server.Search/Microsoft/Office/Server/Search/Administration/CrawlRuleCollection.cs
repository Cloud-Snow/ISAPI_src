using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CrawlRuleCollection : IEnumerable<CrawlRule>, IEnumerable
{
	private Content parent;

	private List<CrawlRule> rules;

	/// <summary>Gets the parent <see cref="T:Microsoft.Office.Server.Search.Administration.Content" /> object for the crawl rule collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Content" /> object that represents the parent of the crawl rule collection.</returns>
	public Content Parent => parent;

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer representing the number of crawl rules in the collection.</returns>
	public int Count => rules.Count;

	/// <summary>Gets a <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> object from collection, based on the specified path.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> object that represents the crawl rule.</returns>
	/// <param name="path">A string that contains the URL for the path.</param>
	public CrawlRule this[string path]
	{
		get
		{
			foreach (CrawlRule rule in rules)
			{
				if (string.Equals(rule.Path, path, StringComparison.OrdinalIgnoreCase))
				{
					return rule;
				}
			}
			ULS.SendTraceTag(1684813423u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlRule '{0}' not found.", path);
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { path }));
		}
	}

	/// <summary>Gets a <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> object from collection, based on the specified priority.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> object that represents the crawl rule.</returns>
	/// <param name="priority">A 32-bit integer that specifies the priority.</param>
	public CrawlRule this[int priority] => rules[priority];

	internal CrawlRuleCollection(Content parent)
	{
		this.parent = parent;
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(this.parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		InitCache();
	}

	private void InitCache()
	{
		rules = new List<CrawlRule>();
		CrawlRuleInternal[] crawlRuleList = parent.SearchApplication.SearchApi.GetCrawlRuleList();
		for (int i = 0; i < crawlRuleList.Length; i++)
		{
			CrawlRuleType type = ((crawlRuleList[i].type != 0) ? CrawlRuleType.ExclusionRule : CrawlRuleType.InclusionRule);
			CrawlRuleAuthenticationType authenticationType;
			try
			{
				authenticationType = (CrawlRuleAuthenticationType)crawlRuleList[i].authenticationType;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1684813418u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The rule authentication type ({0}) is not supported. {1}", crawlRuleList[i].authenticationType, ex.Message);
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidAuthenticationType), new object[2]
				{
					crawlRuleList[i].path,
					crawlRuleList[i].authenticationType
				}));
			}
			CrawlRule crawlRule = new CrawlRule(this, type, crawlRuleList[i].path, rules.Count);
			crawlRule.SetAuthenticationType(authenticationType);
			crawlRule.SetAccountName(crawlRuleList[i].accountName);
			crawlRule.AccountLastModified = crawlRuleList[i].accountLastModified;
			crawlRule.SuppressIndexing = crawlRuleList[i].suppressIndexing;
			crawlRule.FollowComplexUrls = crawlRuleList[i].followComplexUrls;
			crawlRule.CrawlAsHttp = crawlRuleList[i].crawlAsHttp;
			crawlRule.IsAdvancedRegularExpression = crawlRuleList[i].isAdvancedRegularExpression;
			crawlRule.AuthUrl = crawlRuleList[i].authUrl;
			crawlRule.AuthData = crawlRuleList[i].authData;
			crawlRule.MiscData = crawlRuleList[i].miscData;
			crawlRule.PluggableSecurityTrimmerId = crawlRuleList[i].pluggableSecurityTrimmerId;
			rules.Add(crawlRule);
		}
	}

	internal void Remove(CrawlRule rule)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		parent.SearchApplication.SearchApi.RemoveCrawlRule(rule.GathererPath);
		rules.Remove(rule);
	}

	internal Microsoft.Office.Server.Search.Administration.SiteRestrictionCollection GetHiddenRuleCollection()
	{
		return new Microsoft.Office.Server.Search.Administration.SiteRestrictionCollection(parent);
	}

	IEnumerator<CrawlRule> IEnumerable<CrawlRule>.GetEnumerator()
	{
		return rules.GetEnumerator();
	}

	/// <summary>Returns an enumerator that can be used to access the items in the crawl rule collection.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	public IEnumerator GetEnumerator()
	{
		return rules.GetEnumerator();
	}

	public CrawlRule Create(CrawlRuleType type, bool isAdvancedRegularExpression, string path)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		if (!Enum.IsDefined(typeof(CrawlRuleType), type))
		{
			throw new InvalidEnumArgumentException("type", (int)type, typeof(CrawlRuleType));
		}
		if (!CrawlRule.VerifyPath(path))
		{
			ULS.SendTraceTag(1684813419u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Crawl rule path ('{0}') is not valid.", path);
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlRulePath), new object[1] { path }));
		}
		string path2 = parent.SearchApplication.SearchApi.AddCrawlRule(type == CrawlRuleType.InclusionRule, isAdvancedRegularExpression, path);
		InitCache();
		return this[path2];
	}

	/// <summary>Creates a crawl rule.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> object.</returns>
	/// <param name="type">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRuleType" /> enumeration specifying the type of crawl rule.</param>
	/// <param name="path">A string that contains the path URL for the crawl rule.</param>
	public CrawlRule Create(CrawlRuleType type, string path)
	{
		return Create(type, isAdvancedRegularExpression: false, path);
	}

	/// <summary>Sets the priority for a crawl rule.</summary>
	/// <param name="rule">The <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> object to set the priority for. </param>
	/// <param name="priority">A 32-bit integer between 1 and the value of the <see cref="P:Microsoft.Office.Server.Search.Administration.CrawlRuleCollection.Count" /> property of the <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRuleCollection" /> object, that specifies the priority setting for the crawl rule.</param>
	public void SetPriority(CrawlRule rule, int priority)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		if (rule == null)
		{
			throw new ArgumentNullException("rule");
		}
		if (priority < 0 || priority >= rules.Count)
		{
			ULS.SendTraceTag(1684813420u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The rule priority ({0}) must be between 0 and {1}", priority, rules.Count);
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlRulePriority), new object[1] { rules.Count }));
		}
		int num = rule.Priority - priority;
		if (num == 0)
		{
			ULS.SendTraceTag(1684813421u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Trying to move the rule ('{0}') to the same priority ({1}).", rule.Path, priority);
			return;
		}
		parent.SearchApplication.SearchApi.SetCrawlRulePriority(rule.GathererPath, rule.Priority, priority);
		int priority2 = rule.Priority;
		if (num > 0)
		{
			for (int num2 = priority2; num2 > priority2 - num; num2--)
			{
				CrawlRule value = rules[num2 - 1];
				rules[num2 - 1] = rules[num2];
				rules[num2] = value;
				rules[num2].SetPriority(num2);
				rules[num2 - 1].SetPriority(num2 - 1);
			}
		}
		else
		{
			for (int i = priority2; i < priority2 - num; i++)
			{
				CrawlRule value2 = rules[i + 1];
				rules[i + 1] = rules[i];
				rules[i] = value2;
				rules[i].SetPriority(i);
				rules[i + 1].SetPriority(i + 1);
			}
		}
	}

	/// <summary>Tests a specified URL against all crawl rules in the collection, and returns a <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> object representing the crawl rule that was triggered for the URL.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> object.</returns>
	/// <param name="url">A string that specifies the URL to test.</param>
	public CrawlRule Test(string url)
	{
		string empty = string.Empty;
		empty = parent.SearchApplication.SearchApi.TestCrawlRules(url);
		if (string.IsNullOrEmpty(empty))
		{
			ULS.SendTraceTag(1684813422u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "The rule test url is empty.");
			return null;
		}
		empty = CrawlRule.DecodePath(empty);
		return this[empty];
	}

	/// <summary>Returns a Boolean value that indicates whether the specified crawl rule exists in the collection.</summary>
	/// <returns>true if the specified crawl rule exists; otherwise, false.</returns>
	/// <param name="path">A string that contains the path of the crawl rule.</param>
	public bool Exists(string path)
	{
		if (string.IsNullOrEmpty(path))
		{
			return false;
		}
		foreach (CrawlRule rule in rules)
		{
			if (string.Equals(rule.Path, path, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	/// <summary>Removes a list of content items from search results without requiring a re-crawl of the content.</summary>
	/// <param name="files">An array of System.Uri objects representing the files to remove from the search results.</param>
	public void RemoveFromResults(Uri[] files)
	{
		throw new NotImplementedException("Please use CrawlLog.RemoveFromSearchResults instead.");
	}
}
