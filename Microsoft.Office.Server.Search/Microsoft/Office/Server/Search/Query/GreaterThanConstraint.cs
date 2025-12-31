using System;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
internal class GreaterThanConstraint : Microsoft.Office.Server.Search.Query.ValueConstraint
{
	public GreaterThanConstraint(string strProperty, object value)
		: base(strProperty, value, Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM.DBOP_greater)
	{
	}
}
