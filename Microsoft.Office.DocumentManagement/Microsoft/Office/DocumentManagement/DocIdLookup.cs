using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;

namespace Microsoft.Office.DocumentManagement;

/// <summary>Looks up the value of a target <see cref="T:Microsoft.Office.DocumentManagement.DocumentId" /> object. </summary>
public abstract class DocIdLookup
{
	private const string SitePropSearchScope = "docidlookup_searchscope";

	/// <summary>Sets the search scope for the current <see cref="T:Microsoft.Office.DocumentManagement.DocIdLookup" /> object.</summary>
	/// <param name="site">The <see cref="T:Microsoft.SharePoint.SPSite" /> object to be searched.</param>
	/// <param name="scope">A string that specifies the scope to be searched.</param>
	public static void SetSearchScope(SPSite site, string scope)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.RootWeb == null || site.RootWeb.Properties == null)
		{
			throw new ArgumentException("site.RootWeb.Properties");
		}
		site.RootWeb.Properties["docidlookup_searchscope"] = scope;
		site.RootWeb.Properties.Update();
	}

	/// <summary>Gets the search scope for the current <see cref="T:Microsoft.Office.DocumentManagement.DocIdLookup" /> object.</summary>
	/// <param name="site">The <see cref="T:Microsoft.SharePoint.SPSite" /> object to be searched.</param>
	public static string GetSearchScope(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.RootWeb == null || site.RootWeb.Properties == null)
		{
			throw new ArgumentException("site.RootWeb.Properties");
		}
		return site.RootWeb.Properties["docidlookup_searchscope"];
	}

	internal static string GetDocIdFilter(string docId)
	{
		return string.Format(CultureInfo.InvariantCulture, "docid:{0} OR dlcdocid:{1}", new object[2] { docId, docId });
	}

	/// <summary>Looks up the specified <see cref="T:Microsoft.Office.DocumentManagement.DocumentId" /> object.</summary>
	/// <param name="site">The <see cref="T:Microsoft.SharePoint.SPSite" /> object to be searched.</param>
	/// <param name="docId">A string representing the value of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentId" /> object.</param>
	public static string[] DoSearch(SPSite site, string docId)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		List<string> list = new List<string>();
		try
		{
			if (CommonUtility.GetSearchApplicationProxy(site) != null)
			{
				int num = 1;
				KeywordQuery keywordQuery = new KeywordQuery(site);
				using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
				{
					try
					{
						if (site.RootWeb == null)
						{
							throw new ArgumentException("site.RootWeb");
						}
						if (site.RootWeb.AllProperties.ContainsKey("docidlookup_searchscope"))
						{
							keywordQuery.HiddenConstraints = " scope:\"" + (string)site.RootWeb.AllProperties["docidlookup_searchscope"] + '"';
						}
					}
					catch (UnauthorizedAccessException)
					{
					}
				}
				keywordQuery.QueryText = GetDocIdFilter(docId);
				keywordQuery.KeywordInclusion = KeywordInclusion.AnyKeyword;
				if ((num & 1) != 0)
				{
					keywordQuery.ResultTypes |= ResultType.RelevantResults;
				}
				keywordQuery.TrimDuplicates = false;
				ResultTableCollection resultTableCollection = keywordQuery.Execute();
				if ((num & 1) != 0)
				{
					ResultTable resultTable = resultTableCollection[ResultType.RelevantResults];
					while (resultTable.Read())
					{
						string text = null;
						for (int i = 0; i < resultTable.FieldCount; i++)
						{
							string name = resultTable.GetName(i);
							switch (name.ToUpperInvariant())
							{
							case "DAV:HREF":
							case "PATH":
								text = resultTable.GetString(i);
								break;
							}
						}
						if (!string.IsNullOrEmpty(text))
						{
							list.Add(text);
						}
					}
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(8914909u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Default search by doc id failed with exception: {0}. Stacktrace: {1}.", ex2.Message, ex2.StackTrace);
		}
		return list.ToArray();
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.DocIdLookup" /> object.</summary>
	protected DocIdLookup()
	{
	}
}
