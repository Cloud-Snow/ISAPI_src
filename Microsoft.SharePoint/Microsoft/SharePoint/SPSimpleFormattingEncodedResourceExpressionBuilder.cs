using System.CodeDom;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents an expression builder that returns an encoded resource string with simple text formatting.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSimpleFormattingEncodedResourceExpressionBuilder : SPEncodedResourceExpressionBuilder
{
	protected override CodeMethodReferenceExpression EncodeMethod => new CodeMethodReferenceExpression(new CodeTypeReferenceExpression(typeof(SPHttpUtility)), "HtmlEncodeAllowSimpleTextFormatting");

	protected override string Encode(string str)
	{
		return SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(str);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPSimpleFormattingEncodedResourceExpressionBuilder" /> class.</summary>
	public SPSimpleFormattingEncodedResourceExpressionBuilder()
	{
	}
}
