using System;
using Microsoft.SharePoint.Search.Administration;

namespace Microsoft.SharePoint.Search.Query;

[Serializable]
internal class GreaterThanEqualsConstraint : ValueConstraint
{
	public GreaterThanEqualsConstraint(string strProperty, object value)
		: base(strProperty, value, Microsoft.SharePoint.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM.DBOP_greater_equal)
	{
	}
}
