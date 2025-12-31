using System.CodeDom;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents an expression builder for returning an HTML-encoded resource string.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPHtmlEncodedResourceExpressionBuilder : SPEncodedResourceExpressionBuilder
{
	protected override CodeMethodReferenceExpression EncodeMethod => new CodeMethodReferenceExpression(new CodeTypeReferenceExpression(typeof(SPHttpUtility)), "HtmlEncode");

	protected override string Encode(string str)
	{
		return SPHttpUtility.HtmlEncode(str);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPHtmlEncodedResourceExpressionBuilder" /> class.</summary>
	public SPHtmlEncodedResourceExpressionBuilder()
	{
	}
}
