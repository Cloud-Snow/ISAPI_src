using System;
using Microsoft.SharePoint.Search.Administration;

namespace Microsoft.SharePoint.Search.Query;

[Serializable]
internal class EqualsConstraint : ValueConstraint
{
	public EqualsConstraint(string strProperty, object value)
		: base(strProperty, value, Microsoft.SharePoint.Search.Administration.UnsafeNativeMethods.DBCOMMANDOPENUM.DBOP_equal)
	{
	}
}
