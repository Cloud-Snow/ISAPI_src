using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.Query", ServerTypeId = "{506fbb38-b10c-4cb3-80a0-9003a85b56ed}")]
public class Query : ClientObject
{
	[Remote]
	public int BlockDedupeMode
	{
		get
		{
			CheckUninitializedProperty("BlockDedupeMode");
			return (int)base.ObjectData.Properties["BlockDedupeMode"];
		}
		set
		{
			base.ObjectData.Properties["BlockDedupeMode"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "BlockDedupeMode", value));
			}
		}
	}

	[Remote]
	public bool BypassResultTypes
	{
		get
		{
			CheckUninitializedProperty("BypassResultTypes");
			return (bool)base.ObjectData.Properties["BypassResultTypes"];
		}
		set
		{
			base.ObjectData.Properties["BypassResultTypes"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "BypassResultTypes", value));
			}
		}
	}

	[Remote]
	public string ClientType
	{
		get
		{
			CheckUninitializedProperty("ClientType");
			return (string)base.ObjectData.Properties["ClientType"];
		}
		set
		{
			base.ObjectData.Properties["ClientType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ClientType", value));
			}
		}
	}

	[Remote]
	public int Culture
	{
		get
		{
			CheckUninitializedProperty("Culture");
			return (int)base.ObjectData.Properties["Culture"];
		}
		set
		{
			base.ObjectData.Properties["Culture"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Culture", value));
			}
		}
	}

	[Remote]
	public int DesiredSnippetLength
	{
		get
		{
			CheckUninitializedProperty("DesiredSnippetLength");
			return (int)base.ObjectData.Properties["DesiredSnippetLength"];
		}
		set
		{
			base.ObjectData.Properties["DesiredSnippetLength"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DesiredSnippetLength", value));
			}
		}
	}

	[Remote]
	public bool EnableInterleaving
	{
		get
		{
			CheckUninitializedProperty("EnableInterleaving");
			return (bool)base.ObjectData.Properties["EnableInterleaving"];
		}
		set
		{
			base.ObjectData.Properties["EnableInterleaving"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableInterleaving", value));
			}
		}
	}

	[Remote]
	public bool EnableNicknames
	{
		get
		{
			CheckUninitializedProperty("EnableNicknames");
			return (bool)base.ObjectData.Properties["EnableNicknames"];
		}
		set
		{
			base.ObjectData.Properties["EnableNicknames"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableNicknames", value));
			}
		}
	}

	[Remote]
	public bool EnableOrderingHitHighlightedProperty
	{
		get
		{
			CheckUninitializedProperty("EnableOrderingHitHighlightedProperty");
			return (bool)base.ObjectData.Properties["EnableOrderingHitHighlightedProperty"];
		}
		set
		{
			base.ObjectData.Properties["EnableOrderingHitHighlightedProperty"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableOrderingHitHighlightedProperty", value));
			}
		}
	}

	[Remote]
	public bool EnablePhonetic
	{
		get
		{
			CheckUninitializedProperty("EnablePhonetic");
			return (bool)base.ObjectData.Properties["EnablePhonetic"];
		}
		set
		{
			base.ObjectData.Properties["EnablePhonetic"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnablePhonetic", value));
			}
		}
	}

	[Remote]
	public bool EnableQueryRules
	{
		get
		{
			CheckUninitializedProperty("EnableQueryRules");
			return (bool)base.ObjectData.Properties["EnableQueryRules"];
		}
		set
		{
			base.ObjectData.Properties["EnableQueryRules"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableQueryRules", value));
			}
		}
	}

	[Remote]
	public bool EnableStemming
	{
		get
		{
			CheckUninitializedProperty("EnableStemming");
			return (bool)base.ObjectData.Properties["EnableStemming"];
		}
		set
		{
			base.ObjectData.Properties["EnableStemming"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableStemming", value));
			}
		}
	}

	[Remote]
	public bool GenerateBlockRankLog
	{
		get
		{
			CheckUninitializedProperty("GenerateBlockRankLog");
			return (bool)base.ObjectData.Properties["GenerateBlockRankLog"];
		}
		set
		{
			base.ObjectData.Properties["GenerateBlockRankLog"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "GenerateBlockRankLog", value));
			}
		}
	}

	[Remote]
	public int HitHighlightedMultivaluePropertyLimit
	{
		get
		{
			CheckUninitializedProperty("HitHighlightedMultivaluePropertyLimit");
			return (int)base.ObjectData.Properties["HitHighlightedMultivaluePropertyLimit"];
		}
		set
		{
			base.ObjectData.Properties["HitHighlightedMultivaluePropertyLimit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "HitHighlightedMultivaluePropertyLimit", value));
			}
		}
	}

	[Remote]
	public StringCollection HitHighlightedProperties
	{
		get
		{
			StringCollection stringCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("HitHighlightedProperties", out var value))
			{
				stringCollection = (StringCollection)value;
			}
			else
			{
				stringCollection = new StringCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "HitHighlightedProperties"));
				base.ObjectData.ClientObjectProperties["HitHighlightedProperties"] = stringCollection;
			}
			return stringCollection;
		}
	}

	[Remote]
	public bool IgnoreSafeQueryPropertiesTemplateUrl
	{
		get
		{
			CheckUninitializedProperty("IgnoreSafeQueryPropertiesTemplateUrl");
			return (bool)base.ObjectData.Properties["IgnoreSafeQueryPropertiesTemplateUrl"];
		}
		set
		{
			base.ObjectData.Properties["IgnoreSafeQueryPropertiesTemplateUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IgnoreSafeQueryPropertiesTemplateUrl", value));
			}
		}
	}

	[Remote]
	public string ImpressionID
	{
		get
		{
			CheckUninitializedProperty("ImpressionID");
			return (string)base.ObjectData.Properties["ImpressionID"];
		}
		set
		{
			base.ObjectData.Properties["ImpressionID"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ImpressionID", value));
			}
		}
	}

	[Remote]
	public int MaxSnippetLength
	{
		get
		{
			CheckUninitializedProperty("MaxSnippetLength");
			return (int)base.ObjectData.Properties["MaxSnippetLength"];
		}
		set
		{
			base.ObjectData.Properties["MaxSnippetLength"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MaxSnippetLength", value));
			}
		}
	}

	[Remote]
	public QueryPersonalizationData PersonalizationData
	{
		get
		{
			QueryPersonalizationData queryPersonalizationData;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("PersonalizationData", out var value))
			{
				queryPersonalizationData = (QueryPersonalizationData)value;
			}
			else
			{
				queryPersonalizationData = new QueryPersonalizationData(base.Context, new ObjectPathProperty(base.Context, base.Path, "PersonalizationData"));
				base.ObjectData.ClientObjectProperties["PersonalizationData"] = queryPersonalizationData;
			}
			return queryPersonalizationData;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["PersonalizationData"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PersonalizationData", value));
			}
		}
	}

	[Remote]
	public bool ProcessBestBets
	{
		get
		{
			CheckUninitializedProperty("ProcessBestBets");
			return (bool)base.ObjectData.Properties["ProcessBestBets"];
		}
		set
		{
			base.ObjectData.Properties["ProcessBestBets"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ProcessBestBets", value));
			}
		}
	}

	[Remote]
	public bool ProcessPersonalFavorites
	{
		get
		{
			CheckUninitializedProperty("ProcessPersonalFavorites");
			return (bool)base.ObjectData.Properties["ProcessPersonalFavorites"];
		}
		set
		{
			base.ObjectData.Properties["ProcessPersonalFavorites"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ProcessPersonalFavorites", value));
			}
		}
	}

	[Remote]
	public string QueryTag
	{
		get
		{
			CheckUninitializedProperty("QueryTag");
			return (string)base.ObjectData.Properties["QueryTag"];
		}
		set
		{
			base.ObjectData.Properties["QueryTag"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "QueryTag", value));
			}
		}
	}

	[Remote]
	public string QueryTemplate
	{
		get
		{
			CheckUninitializedProperty("QueryTemplate");
			return (string)base.ObjectData.Properties["QueryTemplate"];
		}
		set
		{
			base.ObjectData.Properties["QueryTemplate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "QueryTemplate", value));
			}
		}
	}

	[Remote]
	public IDictionary<string, bool> QueryTemplateParameters
	{
		get
		{
			CheckUninitializedProperty("QueryTemplateParameters");
			return (IDictionary<string, bool>)base.ObjectData.Properties["QueryTemplateParameters"];
		}
	}

	[Remote]
	public string QueryText
	{
		get
		{
			CheckUninitializedProperty("QueryText");
			return (string)base.ObjectData.Properties["QueryText"];
		}
		set
		{
			base.ObjectData.Properties["QueryText"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "QueryText", value));
			}
		}
	}

	[Remote]
	public string RankingModelId
	{
		get
		{
			CheckUninitializedProperty("RankingModelId");
			return (string)base.ObjectData.Properties["RankingModelId"];
		}
		set
		{
			base.ObjectData.Properties["RankingModelId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RankingModelId", value));
			}
		}
	}

	[Remote]
	public string ResultsUrl
	{
		get
		{
			CheckUninitializedProperty("ResultsUrl");
			return (string)base.ObjectData.Properties["ResultsUrl"];
		}
		set
		{
			base.ObjectData.Properties["ResultsUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ResultsUrl", value));
			}
		}
	}

	[Remote]
	public int RowLimit
	{
		get
		{
			CheckUninitializedProperty("RowLimit");
			return (int)base.ObjectData.Properties["RowLimit"];
		}
		set
		{
			base.ObjectData.Properties["RowLimit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RowLimit", value));
			}
		}
	}

	[Remote]
	public int RowsPerPage
	{
		get
		{
			CheckUninitializedProperty("RowsPerPage");
			return (int)base.ObjectData.Properties["RowsPerPage"];
		}
		set
		{
			base.ObjectData.Properties["RowsPerPage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RowsPerPage", value));
			}
		}
	}

	[Remote]
	public string SafeQueryPropertiesTemplateUrl
	{
		get
		{
			CheckUninitializedProperty("SafeQueryPropertiesTemplateUrl");
			return (string)base.ObjectData.Properties["SafeQueryPropertiesTemplateUrl"];
		}
		set
		{
			base.ObjectData.Properties["SafeQueryPropertiesTemplateUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SafeQueryPropertiesTemplateUrl", value));
			}
		}
	}

	[Remote]
	public bool ShowPeopleNameSuggestions
	{
		get
		{
			CheckUninitializedProperty("ShowPeopleNameSuggestions");
			return (bool)base.ObjectData.Properties["ShowPeopleNameSuggestions"];
		}
		set
		{
			base.ObjectData.Properties["ShowPeopleNameSuggestions"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ShowPeopleNameSuggestions", value));
			}
		}
	}

	[Remote]
	public Guid SourceId
	{
		get
		{
			CheckUninitializedProperty("SourceId");
			return (Guid)base.ObjectData.Properties["SourceId"];
		}
		set
		{
			base.ObjectData.Properties["SourceId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SourceId", value));
			}
		}
	}

	[Remote]
	public int StartRow
	{
		get
		{
			CheckUninitializedProperty("StartRow");
			return (int)base.ObjectData.Properties["StartRow"];
		}
		set
		{
			base.ObjectData.Properties["StartRow"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StartRow", value));
			}
		}
	}

	[Remote]
	public int SummaryLength
	{
		get
		{
			CheckUninitializedProperty("SummaryLength");
			return (int)base.ObjectData.Properties["SummaryLength"];
		}
		set
		{
			base.ObjectData.Properties["SummaryLength"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SummaryLength", value));
			}
		}
	}

	[Remote]
	public int Timeout
	{
		get
		{
			CheckUninitializedProperty("Timeout");
			return (int)base.ObjectData.Properties["Timeout"];
		}
		set
		{
			base.ObjectData.Properties["Timeout"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Timeout", value));
			}
		}
	}

	[Remote]
	public int TotalRowsExactMinimum
	{
		get
		{
			CheckUninitializedProperty("TotalRowsExactMinimum");
			return (int)base.ObjectData.Properties["TotalRowsExactMinimum"];
		}
		set
		{
			base.ObjectData.Properties["TotalRowsExactMinimum"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalRowsExactMinimum", value));
			}
		}
	}

	[Remote]
	public bool TrimDuplicates
	{
		get
		{
			CheckUninitializedProperty("TrimDuplicates");
			return (bool)base.ObjectData.Properties["TrimDuplicates"];
		}
		set
		{
			base.ObjectData.Properties["TrimDuplicates"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TrimDuplicates", value));
			}
		}
	}

	[Remote]
	public int UILanguage
	{
		get
		{
			CheckUninitializedProperty("UILanguage");
			return (int)base.ObjectData.Properties["UILanguage"];
		}
		set
		{
			base.ObjectData.Properties["UILanguage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UILanguage", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Query(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "BlockDedupeMode":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BlockDedupeMode"] = reader.ReadInt32();
			break;
		case "BypassResultTypes":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BypassResultTypes"] = reader.ReadBoolean();
			break;
		case "ClientType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ClientType"] = reader.ReadString();
			break;
		case "Culture":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Culture"] = reader.ReadInt32();
			break;
		case "DesiredSnippetLength":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DesiredSnippetLength"] = reader.ReadInt32();
			break;
		case "EnableInterleaving":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableInterleaving"] = reader.ReadBoolean();
			break;
		case "EnableNicknames":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableNicknames"] = reader.ReadBoolean();
			break;
		case "EnableOrderingHitHighlightedProperty":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableOrderingHitHighlightedProperty"] = reader.ReadBoolean();
			break;
		case "EnablePhonetic":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnablePhonetic"] = reader.ReadBoolean();
			break;
		case "EnableQueryRules":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableQueryRules"] = reader.ReadBoolean();
			break;
		case "EnableStemming":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableStemming"] = reader.ReadBoolean();
			break;
		case "GenerateBlockRankLog":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GenerateBlockRankLog"] = reader.ReadBoolean();
			break;
		case "HitHighlightedMultivaluePropertyLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HitHighlightedMultivaluePropertyLimit"] = reader.ReadInt32();
			break;
		case "HitHighlightedProperties":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("HitHighlightedProperties", HitHighlightedProperties, reader);
			HitHighlightedProperties.FromJson(reader);
			break;
		case "IgnoreSafeQueryPropertiesTemplateUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IgnoreSafeQueryPropertiesTemplateUrl"] = reader.ReadBoolean();
			break;
		case "ImpressionID":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ImpressionID"] = reader.ReadString();
			break;
		case "MaxSnippetLength":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MaxSnippetLength"] = reader.ReadInt32();
			break;
		case "PersonalizationData":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("PersonalizationData", PersonalizationData, reader);
			PersonalizationData.FromJson(reader);
			break;
		case "ProcessBestBets":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProcessBestBets"] = reader.ReadBoolean();
			break;
		case "ProcessPersonalFavorites":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProcessPersonalFavorites"] = reader.ReadBoolean();
			break;
		case "QueryTag":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["QueryTag"] = reader.ReadString();
			break;
		case "QueryTemplate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["QueryTemplate"] = reader.ReadString();
			break;
		case "QueryTemplateParameters":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["QueryTemplateParameters"] = reader.ReadDictionary<bool>();
			break;
		case "QueryText":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["QueryText"] = reader.ReadString();
			break;
		case "RankingModelId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RankingModelId"] = reader.ReadString();
			break;
		case "ResultsUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ResultsUrl"] = reader.ReadString();
			break;
		case "RowLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RowLimit"] = reader.ReadInt32();
			break;
		case "RowsPerPage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RowsPerPage"] = reader.ReadInt32();
			break;
		case "SafeQueryPropertiesTemplateUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SafeQueryPropertiesTemplateUrl"] = reader.ReadString();
			break;
		case "ShowPeopleNameSuggestions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShowPeopleNameSuggestions"] = reader.ReadBoolean();
			break;
		case "SourceId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SourceId"] = reader.ReadGuid();
			break;
		case "StartRow":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartRow"] = reader.ReadInt32();
			break;
		case "SummaryLength":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SummaryLength"] = reader.ReadInt32();
			break;
		case "Timeout":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Timeout"] = reader.ReadInt32();
			break;
		case "TotalRowsExactMinimum":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalRowsExactMinimum"] = reader.ReadInt32();
			break;
		case "TrimDuplicates":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TrimDuplicates"] = reader.ReadBoolean();
			break;
		case "UILanguage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UILanguage"] = reader.ReadInt32();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<QuerySuggestionResults> GetQuerySuggestionsWithResults(int iNumberOfQuerySuggestions, int iNumberOfResultSuggestions, bool fPreQuerySuggestions, bool fHitHighlighting, bool fCapitalizeFirstLetters, bool fPrefixMatchAllTerms)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetQuerySuggestionsWithResults", new object[6] { iNumberOfQuerySuggestions, iNumberOfResultSuggestions, fPreQuerySuggestions, fHitHighlighting, fCapitalizeFirstLetters, fPrefixMatchAllTerms });
		context.AddQuery(clientAction);
		ClientResult<QuerySuggestionResults> clientResult = new ClientResult<QuerySuggestionResults>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<QueryAutoCompletionResults> GetQueryCompletions(int numberOfCompletions, string selectedSources, int cursorPosition)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetQueryCompletions", new object[3] { numberOfCompletions, selectedSources, cursorPosition });
		context.AddQuery(clientAction);
		ClientResult<QueryAutoCompletionResults> clientResult = new ClientResult<QueryAutoCompletionResults>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
