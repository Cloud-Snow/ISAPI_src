using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.NaturalLanguage.Core.Interfaces;
using Microsoft.NaturalLanguage.KeywordExtraction;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Utilities;

internal class KeyphraseUtility
{
	public static string[] ExtractKeywords(SPListItem listItem)
	{
		List<string> list = new List<string>();
		if (listItem != null)
		{
			try
			{
				ContentItem contentItem = new ContentItem(string.Empty, CultureInfo.InvariantCulture);
				contentItem.Type = ContentType.Document;
				contentItem.Title = listItem.Title;
				if (string.IsNullOrWhiteSpace(contentItem.Title))
				{
					contentItem.Title = listItem.Name;
				}
				KeywordExtractor keywordExtractor = new KeywordExtractor();
				keywordExtractor.ShortTextMode = true;
				IEnumerable<Keyword> enumerable = keywordExtractor.Extract(contentItem);
				foreach (Keyword item in enumerable)
				{
					list.Add("\"" + item.KeywordString + "\"");
				}
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(1946901u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "Argument Exception in KeyphraseUtilities: " + ex.Message);
			}
		}
		return list.ToArray();
	}
}
