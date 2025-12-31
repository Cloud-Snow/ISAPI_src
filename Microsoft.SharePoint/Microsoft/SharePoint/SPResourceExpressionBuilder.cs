using System.Security.Permissions;
using System.Web;
using System.Web.Compilation;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Evaluates expressions during Windows SharePoint Services page parsing. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPResourceExpressionBuilder : ResourceExpressionBuilder
{
	/// <summary>Returns an object that represents a resource string.</summary>
	/// <returns>An object that represents a resource string.</returns>
	/// <param name="target"></param>
	/// <param name="entry"></param>
	/// <param name="parsedData">The object that contains parsed data as returned by the System.Web.Compilation.ExpressionBuilder.ParseExpression method.</param>
	/// <param name="context">Contextual information for the evaluation of the expression.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override object EvaluateExpression(object target, BoundPropertyEntry entry, object parsedData, ExpressionBuilderContext context)
	{
		if (entry.PropertyInfo != null)
		{
			return base.EvaluateExpression(target, entry, parsedData, context);
		}
		if (!(parsedData is ResourceExpressionFields resourceExpressionFields))
		{
			return null;
		}
		if (string.IsNullOrEmpty(resourceExpressionFields.ClassKey))
		{
			return HttpContext.GetLocalResourceObject(context.VirtualPath, resourceExpressionFields.ResourceKey, null);
		}
		return HttpContext.GetGlobalResourceObject(resourceExpressionFields.ClassKey, resourceExpressionFields.ResourceKey, null);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPResourceExpressionBuilder" /> class.</summary>
	public SPResourceExpressionBuilder()
	{
	}
}
