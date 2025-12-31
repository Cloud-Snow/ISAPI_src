using System;
using System.Data.SqlClient;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Query;

internal class ImportMapRecord
{
	public const string RecType_QueryRule = "QueryRule";

	public const string RecType_QueryRuleGroup = "QueryRuleGroup";

	public const string RecType_Source = "Source";

	public const string RecType_ResultType = "ResultType";

	public const string RecType_BestBet = "BestBet";

	public const string RecType_UserSegment = "UserSegment";

	public Guid PackageId;

	public Guid OriginalId;

	public Guid ImportedId;

	public Microsoft.Office.Server.Search.Query.ImportMapRecordType Type;

	public Guid OwnerId;

	public bool StoreInSql;

	public ImportMapRecord(Guid packageId, Guid originalId, Guid importedId, Microsoft.Office.Server.Search.Query.ImportMapRecordType type, Guid ownerId, bool storeInSql)
	{
		OriginalId = originalId;
		ImportedId = importedId;
		Type = type;
		OwnerId = ownerId;
		StoreInSql = storeInSql;
	}

	public ImportMapRecord(SqlDataReader reader)
	{
		OwnerId = (reader.IsDBNull(reader.GetOrdinal("OwnerId")) ? Guid.Empty : ((Guid)reader["OwnerId"]));
		OriginalId = (reader.IsDBNull(reader.GetOrdinal("OriginalId")) ? Guid.Empty : ((Guid)reader["OriginalId"]));
		ImportedId = (reader.IsDBNull(reader.GetOrdinal("ImportedId")) ? Guid.Empty : ((Guid)reader["ImportedId"]));
		string text = (reader.IsDBNull(reader.GetOrdinal("RecordType")) ? "" : ((string)reader["RecordType"])).ToLower();
		if (text == "QueryRule".ToLower())
		{
			Type = Microsoft.Office.Server.Search.Query.ImportMapRecordType.QueryRule;
			return;
		}
		if (text == "QueryRuleGroup".ToLower())
		{
			Type = Microsoft.Office.Server.Search.Query.ImportMapRecordType.QueryRuleGroup;
			return;
		}
		if (text == "Source".ToLower())
		{
			Type = Microsoft.Office.Server.Search.Query.ImportMapRecordType.Source;
			return;
		}
		if (text == "ResultType".ToLower())
		{
			Type = Microsoft.Office.Server.Search.Query.ImportMapRecordType.ResultType;
			return;
		}
		if (text == "BestBet".ToLower())
		{
			Type = Microsoft.Office.Server.Search.Query.ImportMapRecordType.BestBet;
			return;
		}
		if (text == "UserSegment".ToLower())
		{
			Type = Microsoft.Office.Server.Search.Query.ImportMapRecordType.UserSegment;
			return;
		}
		string text2 = $"ImportMapRecord - Invalid record type : {text}";
		ULS.SendTraceTag(1974670u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text2);
		throw new InvalidCastException(text2);
	}

	public static string RecTypeToString(Microsoft.Office.Server.Search.Query.ImportMapRecordType type)
	{
		switch (type)
		{
		case Microsoft.Office.Server.Search.Query.ImportMapRecordType.Source:
			return "Source";
		case Microsoft.Office.Server.Search.Query.ImportMapRecordType.QueryRule:
			return "QueryRule";
		case Microsoft.Office.Server.Search.Query.ImportMapRecordType.QueryRuleGroup:
			return "QueryRuleGroup";
		case Microsoft.Office.Server.Search.Query.ImportMapRecordType.ResultType:
			return "ResultType";
		case Microsoft.Office.Server.Search.Query.ImportMapRecordType.BestBet:
			return "BestBet";
		case Microsoft.Office.Server.Search.Query.ImportMapRecordType.UserSegment:
			return "UserSegment";
		default:
		{
			string text = $"ImportMapRecord - unimplemented conversion for record type : {Enum.GetName(typeof(Microsoft.Office.Server.Search.Query.ImportMapRecordType), type)}";
			ULS.SendTraceTag(1974671u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
			throw new InvalidCastException(text);
		}
		}
	}
}
