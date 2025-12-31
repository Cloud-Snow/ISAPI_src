using System;
using Microsoft.SharePoint.Search.Administration;

namespace Microsoft.SharePoint.Search.Query;

[Serializable]
internal class NotEqualsConstraint : ValueConstraint
{
	public NotEqualsConstraint(string strProperty, object value)
		: base(strProperty, value, Microsoft.SharePoint.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM.DBOP_not_equal)
	{
	}
}
