using System;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
internal abstract class ValueConstraint : Microsoft.Office.Server.Search.Query.Constraint
{
	private string m_strProperty;

	private object m_value;

	private Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM m_op;

	internal Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM Op => m_op;

	public string Property => m_strProperty;

	public object Value => m_value;

	internal ValueConstraint(string strProperty, object value, Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM op)
	{
		m_strProperty = strProperty;
		m_value = value;
		m_op = op;
	}
}
