using System;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Provides a control that renders CAML generator with column filter.</summary>
public class ColumnFilterCAMLGeneratorControl : WebControl
{
	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Load" /> event.</summary>
	/// <param name="e">The <see cref="E:System.EventArgs" /> object that contains the event data.</param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!string.IsNullOrEmpty(Context.Request.QueryString["ProcessQStringToCAML"]))
		{
			SPList sPList = (SPList)Context.Items["SPList"];
			string text = (string)Context.Items["ProcessedViewXml"];
			if (sPList != null && !string.IsNullOrEmpty(text))
			{
				Context.Items["ProcessedViewXml"] = GetIndexedXmlFromFilteredXml(sPList, text, Context.Request.QueryString["IndexKey"]);
			}
		}
	}

	private static string GetIndexedXmlFromFilteredXml(SPList list, string strViewXml, string strIndex)
	{
		ParsedCamlQuery parsedQuery = new ParsedCamlQuery(strViewXml);
		IndexedQueryCollection applicableIndexedQueries = IndexedQuery.GetApplicableIndexedQueries(parsedQuery, list);
		if (applicableIndexedQueries == null || applicableIndexedQueries.Count == 0)
		{
			return strViewXml;
		}
		IndexedQuery indexedQuery;
		if (strIndex == null)
		{
			indexedQuery = applicableIndexedQueries[0];
		}
		else
		{
			indexedQuery = applicableIndexedQueries[strIndex];
			if (indexedQuery == null)
			{
				return strViewXml;
			}
		}
		return indexedQuery.GenerateIndexedQueryXml();
	}

	/// <summary>Initializes a new instance of a <see cref="T:Microsoft.Office.Server.WebControls.ColumnFilterCAMLGeneratorControl" /> class.</summary>
	public ColumnFilterCAMLGeneratorControl()
	{
	}
}
