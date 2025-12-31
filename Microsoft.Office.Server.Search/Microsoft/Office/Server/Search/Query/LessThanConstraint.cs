using System;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
internal class LessThanConstraint : Microsoft.Office.Server.Search.Query.ValueConstraint
{
	public LessThanConstraint(string strProperty, object value)
		: base(strProperty, value, Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM.DBOP_less)
	{
	}
}
