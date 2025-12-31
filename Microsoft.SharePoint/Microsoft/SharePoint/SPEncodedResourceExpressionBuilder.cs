using System.CodeDom;
using System.Security.Permissions;
using System.Web;
using System.Web.Compilation;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents an expression builder for returning an encoded resource.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPEncodedResourceExpressionBuilder : SPResourceExpressionBuilder
{
	/// <summary>Gets a reference to a method.</summary>
	/// <returns>A System.CodeDom.CodeMethodReferenceExpression object that represents a reference to a method.</returns>
	protected abstract CodeMethodReferenceExpression EncodeMethod { get; }

	/// <summary>Encodes the specified string.</summary>
	/// <returns>An encoded string.</returns>
	/// <param name="str">A string to encode.</param>
	protected abstract string Encode(string str);

	/// <summary>Returns the encoded expression.</summary>
	/// <returns>A System.CodeDom.CodeExpression object that represents the encoded expression.</returns>
	/// <param name="entry">Information about the property that is bound to the expression.</param>
	/// <param name="parsedData">The object that contains parsed data as returned by the System.Web.Compilation.ExpressionBuilder.ParseExpression method.</param>
	/// <param name="context">Contextual information for the evaluation of the expression.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override CodeExpression GetCodeExpression(BoundPropertyEntry entry, object parsedData, ExpressionBuilderContext context)
	{
		CodeExpression codeExpression = base.GetCodeExpression(entry, parsedData, context);
		if (entry.Type == typeof(string))
		{
			CodeCastExpression codeCastExpression = new CodeCastExpression(typeof(string), codeExpression);
			CodeMethodInvokeExpression codeMethodInvokeExpression = new CodeMethodInvokeExpression(EncodeMethod, codeCastExpression);
			codeExpression = codeMethodInvokeExpression;
		}
		return codeExpression;
	}

	/// <summary>Returns the encoded resource string.</summary>
	/// <returns>An object that represents the encoded resource string.</returns>
	/// <param name="target">The object that contains the expression.</param>
	/// <param name="entry">Information about the property that is bound to the expression.</param>
	/// <param name="parsedData">The object that contains parsed data as returned by the System.Web.Compilation.ExpressionBuilder.ParseExpression method.</param>
	/// <param name="context">Contextual information for the evaluation of the expression.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override object EvaluateExpression(object target, BoundPropertyEntry entry, object parsedData, ExpressionBuilderContext context)
	{
		object obj = base.EvaluateExpression(target, entry, parsedData, context);
		if (entry.Type == typeof(string) && obj is string str)
		{
			return Encode(str);
		}
		return obj;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPEncodedResourceExpressionBuilder" /> class.</summary>
	protected SPEncodedResourceExpressionBuilder()
	{
	}
}
