using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

internal class EcmDocumentRouterRuleCondition
{
	internal const string ColumnAttribute = "Column";

	internal const string OperatorAttribute = "Operator";

	internal const string ValueAttribute = "Value";

	private string columnName;

	private string op;

	private object matchValue;

	private SPFieldType columnType;

	private string columnTypeAsStringIfInvalid;

	internal string ColumnName => columnName;

	internal string Operator => op;

	internal object MatchValue => matchValue;

	internal SPFieldType ColumnType => columnType;

	internal string ColumnTypeAsStringIfInvalid => columnTypeAsStringIfInvalid;

	internal EcmDocumentRouterRuleCondition(string columnName, string op, string matchValue, SPFieldType columnType, string typeAsString)
	{
		this.columnName = columnName;
		this.op = op;
		this.matchValue = matchValue;
		this.columnType = columnType;
		columnTypeAsStringIfInvalid = typeAsString;
	}

	internal static bool IsValidFieldForRuleConditions(SPField field)
	{
		if (field == null)
		{
			return false;
		}
		SPFieldType type = field.Type;
		if (type == SPFieldType.URL || type == SPFieldType.Calculated || type == SPFieldType.User)
		{
			return false;
		}
		return true;
	}
}
