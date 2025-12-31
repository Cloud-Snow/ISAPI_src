using System;
using System.CodeDom;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.Compilation;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>An expression editor class that helps controls that are using this class to be displayed correctly.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ExpressionEditor(typeof(SPUrlExpressionEditor))]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPUrlExpressionBuilder : ExpressionBuilder
{
	/// <summary>Supports the Evaluate method, which is required to work with pages that do not compile (no-compile pages).</summary>
	/// <returns>true</returns>
	public override bool SupportsEvaluate
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return true;
		}
	}

	/// <summary>Returns an object that represents the parsed expression.</summary>
	/// <returns>A System.Object containing the parsed representation of the expression.</returns>
	/// <param name="expression">The value of the declarative expression.</param>
	/// <param name="propertyType">The type of the property bound to by the expression.</param>
	/// <param name="context">Contextual information for the evaluation of the expression.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override object ParseExpression(string expression, Type propertyType, ExpressionBuilderContext context)
	{
		CommonUtilities.ConfirmNotNull(expression, "expression");
		return EvaluateUrlExpression(expression);
	}

	/// <summary>Returns an object that represents an evaluated expression.</summary>
	/// <returns>A System.Object that represents the evaluated expression.</returns>
	/// <param name="target">The object containing the expression.</param>
	/// <param name="entry">The object that represents information about the property bound to by the expression.</param>
	/// <param name="parsedData">The object containing parsed data as returned by the <see cref="M:Microsoft.SharePoint.Publishing.WebControls.SPUrlExpressionBuilder.ParseExpression(System.String,System.Type,System.Web.Compilation.ExpressionBuilderContext)" /> method.</param>
	/// <param name="context">Contextual information for the evaluation of the expression.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override object EvaluateExpression(object target, BoundPropertyEntry entry, object parsedData, ExpressionBuilderContext context)
	{
		CommonUtilities.ConfirmNotNull(entry, "entry");
		return EvaluateUrlExpression(entry.Expression);
	}

	/// <summary>Returns code that is used during page execution to obtain the evaluated expression.</summary>
	/// <returns>A System.CodeDom.CodeExpression used for property assignment.</returns>
	/// <param name="entry">The object that represents information about the property bound to by the expression.</param>
	/// <param name="parsedData">The object containing parsed data as returned by the <see cref="M:Microsoft.SharePoint.Publishing.WebControls.SPUrlExpressionBuilder.ParseExpression(System.String,System.Type,System.Web.Compilation.ExpressionBuilderContext)" /> method</param>
	/// <param name="context">Contextual information for the evaluation of the expression</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override CodeExpression GetCodeExpression(BoundPropertyEntry entry, object parsedData, ExpressionBuilderContext context)
	{
		CommonUtilities.ConfirmNotNull(entry, "entry");
		CommonUtilities.ConfirmNotNull(entry.Expression, "entry.Expression");
		CodeExpression codeExpression = new CodeMethodInvokeExpression(parameters: new CodeExpression[1]
		{
			new CodePrimitiveExpression(entry.Expression.Trim())
		}, targetObject: new CodeTypeReferenceExpression(GetType()), methodName: "EvaluateUrlExpression");
		if (entry.PropertyInfo != null)
		{
			Type declaringType = entry.DeclaringType;
			PropertyDescriptor propertyDescriptor = TypeDescriptor.GetProperties(declaringType)[entry.PropertyInfo.Name];
			codeExpression = new CodeCastExpression(propertyDescriptor.PropertyType, codeExpression);
		}
		return codeExpression;
	}

	/// <summary>Converts a URL containing one or more URL tokens into a server-relative URL.</summary>
	/// <returns>A System.String containing the server-relative URL.</returns>
	/// <param name="expression">The URL containing the URL tokens.</param>
	public static object EvaluateUrlExpression(string expression)
	{
		string text = SPUtility.GetServerRelativeUrlFromPrefixedUrl(expression);
		checked
		{
			for (int num = text.IndexOf("~language", 0, StringComparison.OrdinalIgnoreCase); num > 0; num = text.IndexOf("~language", 0, StringComparison.OrdinalIgnoreCase))
			{
				StringBuilder stringBuilder = new StringBuilder(text.Substring(0, num));
				CultureInfo currentUICulture = Thread.CurrentThread.CurrentUICulture;
				stringBuilder.Append(currentUICulture.Name);
				if (num + 9 < text.Length)
				{
					stringBuilder.Append(text.Substring(num + 9));
				}
				text = stringBuilder.ToString();
			}
			return text;
		}
	}

	/// <summary>Constructs the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.SPUrlExpressionBuilder" /> class.</summary>
	public SPUrlExpressionBuilder()
	{
	}
}
