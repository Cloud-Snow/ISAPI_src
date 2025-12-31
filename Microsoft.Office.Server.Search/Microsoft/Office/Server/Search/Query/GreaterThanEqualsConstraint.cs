using System;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
internal class GreaterThanEqualsConstraint : Microsoft.Office.Server.Search.Query.ValueConstraint
{
	public GreaterThanEqualsConstraint(string strProperty, object value)
		: base(strProperty, value, Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM.DBOP_greater_equal)
	{
	}
}
