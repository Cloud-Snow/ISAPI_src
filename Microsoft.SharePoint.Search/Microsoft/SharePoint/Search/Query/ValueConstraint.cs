using System;
using Microsoft.SharePoint.Search.Administration;

namespace Microsoft.SharePoint.Search.Query;

[Serializable]
internal abstract class ValueConstraint : Constraint
{
	private string m_strProperty;

	private object m_value;

	private Microsoft.SharePoint.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM m_op;

	internal Microsoft.SharePoint.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM Op => m_op;

	public string Property => m_strProperty;

	public object Value => m_value;

	internal ValueConstraint(string strProperty, object value, Microsoft.SharePoint.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM op)
	{
		m_strProperty = strProperty;
		m_value = value;
		m_op = op;
	}
}
