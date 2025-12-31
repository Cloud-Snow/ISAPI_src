using System;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
internal class ContainsConstraint : Microsoft.Office.Server.Search.Query.Constraint
{
	private string m_strProperty;

	private string m_value;

	private Microsoft.Office.Server.Search.Query.ContainsBehavior m_behavior;

	public string Property => m_strProperty;

	public string Value => m_value;

	public Microsoft.Office.Server.Search.Query.ContainsBehavior Behavior => m_behavior;

	public ContainsConstraint(string strProperty, string value, Microsoft.Office.Server.Search.Query.ContainsBehavior behavior)
	{
		m_strProperty = strProperty;
		m_value = value;
		m_behavior = behavior;
	}
}
