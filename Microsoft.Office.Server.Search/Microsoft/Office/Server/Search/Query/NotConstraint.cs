using System;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
internal class NotConstraint : Microsoft.Office.Server.Search.Query.Constraint
{
	private Microsoft.Office.Server.Search.Query.Constraint m_constraint;

	public Microsoft.Office.Server.Search.Query.Constraint Child => m_constraint;

	public NotConstraint(Microsoft.Office.Server.Search.Query.Constraint constraint)
	{
		m_constraint = constraint;
	}
}
