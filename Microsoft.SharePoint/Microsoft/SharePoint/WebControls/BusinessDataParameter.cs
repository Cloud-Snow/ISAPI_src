using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Initialization parameter for the operator of a <see cref="T:Microsoft.SharePoint.WebControls.BdcDataSource" /> query.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class BusinessDataParameter : Parameter
{
	private FilterOperator op;

	/// <summary>Sets or returns an enumeration that represents the operator for a <see cref="T:Microsoft.SharePoint.WebControls.BdcDataSource" /> query.</summary>
	/// <returns>Returns <see cref="T:Microsoft.SharePoint.WebControls.FilterOperator" />.</returns>
	public FilterOperator Operator
	{
		get
		{
			return op;
		}
		set
		{
			op = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.BusinessDataParameter" />.</summary>
	public BusinessDataParameter()
	{
		base.ConvertEmptyStringToNull = false;
		op = FilterOperator.Equals;
	}
}
