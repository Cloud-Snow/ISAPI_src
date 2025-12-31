namespace Microsoft.Office.Server.Search.Query.Throttling;

internal class QueryExclusionRule
{
	internal string Property { get; private set; }

	internal string Operator { get; private set; }

	internal string Value { get; private set; }

	internal QueryExclusionRule(string exclusionProperty, string exclusionOperator, string exclusionValue)
	{
		Property = exclusionProperty;
		Operator = exclusionOperator;
		Value = exclusionValue;
	}

	public override string ToString()
	{
		return $"{Property}{Operator}{Value}";
	}
}
