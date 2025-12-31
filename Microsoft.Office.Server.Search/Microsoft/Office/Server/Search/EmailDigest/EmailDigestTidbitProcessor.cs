using System;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Ceres.SearchAnalytics.Analytics.GraphIndexFeeder;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.EmailDigest;

internal static class EmailDigestTidbitProcessor
{
	private const string ULSPrefix = "EmailDigestTidbitProcessor::";

	private static Regex regExp;

	public static Microsoft.Office.Server.Search.EmailDigest.TidbitData GetTidbitData(Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument document)
	{
		if (document == null)
		{
			ULS.SendTraceTag(7644183u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "EmailDigestTidbitProcessor::Document object is null");
			return new Microsoft.Office.Server.Search.EmailDigest.TidbitData();
		}
		if (document.EmailDigestEdge != null)
		{
			return ProcessEdge(document);
		}
		ULS.SendTraceTag(7644184u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestTidbitProcessor::Couldn't get tidbit data, falling back to the Author property");
		return PopulateAuthorProperties(null, document);
	}

	internal static Microsoft.Office.Server.Search.EmailDigest.TidbitData ProcessEdge(Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument document)
	{
		if (document.EmailDigestEdge == null || document.EmailDigestEdge.Properties == null)
		{
			ULS.SendTraceTag(7644185u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestTidbitProcessor::Couldn't find edge data");
			return new Microsoft.Office.Server.Search.EmailDigest.TidbitData();
		}
		ULS.SendTraceTag(7644186u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestTidbitProcessor::Selected document's strongest edge with weight {0} and action {1}", document.EmailDigestEdge.Properties.Weight, document.EmailDigestEdge.Properties.Action);
		Microsoft.Office.Server.Search.EmailDigest.TidbitData tidbitData = new Microsoft.Office.Server.Search.EmailDigest.TidbitData();
		switch ((GraphIndexFeederSchema.EdgeType)document.EmailDigestEdge.Properties.Action)
		{
		case GraphIndexFeederSchema.EdgeType.ViewedTidbit:
			tidbitData.GraphEdgeType = 1036;
			tidbitData.NumberOfActors = GetIdFromBlob(document.EmailDigestEdge);
			tidbitData.UserAction = GetUserActionString(GraphIndexFeederSchema.EdgeType.ViewedTidbit, tidbitData.NumberOfActors);
			ULS.SendTraceTag(7644187u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestTidbitProcessor::ViewedTidbit: NumberOfActors {0}, UserAction {1}", tidbitData.NumberOfActors, tidbitData.UserAction);
			break;
		case GraphIndexFeederSchema.EdgeType.LikedTidbit:
			tidbitData.GraphEdgeType = 1037;
			tidbitData.NumberOfActors = GetIdFromBlob(document.EmailDigestEdge);
			tidbitData.UserAction = GetUserActionString(GraphIndexFeederSchema.EdgeType.LikedTidbit, tidbitData.NumberOfActors);
			ULS.SendTraceTag(7644188u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestTidbitProcessor::LikedTidbit: NumberOfActors {0}, UserAction {1}", tidbitData.NumberOfActors, tidbitData.UserAction);
			break;
		case GraphIndexFeederSchema.EdgeType.ModifiedTidbit:
			tidbitData.GraphEdgeType = 1039;
			tidbitData.IndexUserId = GetIdFromBlob(document.EmailDigestEdge);
			tidbitData.UserAction = GetUserActionString(GraphIndexFeederSchema.EdgeType.ModifiedTidbit, DateTime.Parse(document.EmailDigestEdge.Properties.Time).ToString("MMMM dd yyyy"));
			ULS.SendTraceTag(7644189u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestTidbitProcessor::ModifiedTidbit: IndexUserId {0}, UserAction {1}", tidbitData.IndexUserId, tidbitData.UserAction);
			break;
		case GraphIndexFeederSchema.EdgeType.InFeed:
			ULS.SendTraceTag(7644190u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestTidbitProcessor::InFeed");
			tidbitData.GraphEdgeType = 1021;
			tidbitData = PopulateAuthorProperties(tidbitData, document);
			break;
		default:
			ULS.SendTraceTag(7644191u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestTidbitProcessor::Not defined edge type");
			tidbitData = PopulateAuthorProperties(null, document);
			break;
		}
		ULS.SendTraceTag(7644192u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestTidbitProcessor::Finished parsing edge");
		return tidbitData;
	}

	internal static Microsoft.Office.Server.Search.EmailDigest.TidbitData PopulateAuthorProperties(Microsoft.Office.Server.Search.EmailDigest.TidbitData tidbit, Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument document)
	{
		if (tidbit != null)
		{
			tidbit.Person = document.Author;
			tidbit.UserAction = GetUserActionString(GraphIndexFeederSchema.EdgeType.ModifiedTidbit, DateTime.Parse(document.EmailDigestEdge.Properties.Time).ToString("MMMM dd yyyy"));
			ULS.SendTraceTag(7644193u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestTidbitProcessor::PopulateAuthorProperties: UserAction {0}", tidbit.UserAction);
			return tidbit;
		}
		ULS.SendTraceTag(7644194u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestTidbitProcessor::PopulateAuthorProperties for null tidbit");
		Microsoft.Office.Server.Search.EmailDigest.TidbitData tidbitData = new Microsoft.Office.Server.Search.EmailDigest.TidbitData();
		tidbitData.Person = document.Author;
		return tidbitData;
	}

	internal static string GetUserActionString(GraphIndexFeederSchema.EdgeType graphEdgeType, string userActionString)
	{
		switch (graphEdgeType)
		{
		case GraphIndexFeederSchema.EdgeType.ViewedTidbit:
		{
			string localizedCountValue2 = Microsoft.SharePoint.Utilities.SPLocUtility.GetLocalizedCountValue(Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.TidbitStrings()[graphEdgeType], Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.IntervalStrings()["ViewedTidbitIntervals"], int.Parse(userActionString));
			return string.Format(localizedCountValue2, userActionString);
		}
		case GraphIndexFeederSchema.EdgeType.LikedTidbit:
		{
			string localizedCountValue = Microsoft.SharePoint.Utilities.SPLocUtility.GetLocalizedCountValue(Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.TidbitStrings()[graphEdgeType], Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.IntervalStrings()["LikedTidbitIntervals"], int.Parse(userActionString));
			return string.Format(localizedCountValue, userActionString);
		}
		default:
			return string.Format(Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.TidbitStrings()[graphEdgeType], userActionString);
		}
	}

	private static string GetIdFromBlob(Microsoft.Office.Server.Search.EmailDigest.EmailDigestEdge strongestEdge)
	{
		if (strongestEdge == null || strongestEdge.Properties.Blob == null)
		{
			ULS.SendTraceTag(7644195u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestTidbitProcessor::Blob is null");
			return string.Empty;
		}
		if (strongestEdge.Properties.Blob.Length == 0)
		{
			ULS.SendTraceTag(7644224u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestTidbitProcessor::Found empty Edge blob");
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (int item in strongestEdge.Properties.Blob.AsEnumerable())
		{
			stringBuilder.Append((char)item);
		}
		string input = stringBuilder.ToString();
		regExp = new Regex("(\\d+)", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.Singleline);
		Match match = regExp.Match(input);
		if (match.Success)
		{
			ULS.SendTraceTag(7644225u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestTidbitProcessor::Blob extracted: {0}", match.Groups[1].ToString());
		}
		if (!match.Success)
		{
			return string.Empty;
		}
		return match.Groups[1].ToString();
	}
}
