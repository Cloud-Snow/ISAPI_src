using System;
using System.Security.Permissions;
using System.Web.UI.Design;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Defines a set of properties and methods for evaluating an expression that contains ~site, ~site and/or ~language that is associated with a control property at design time. </summary>
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPUrlExpressionEditor : ExpressionEditor
{
	/// <summary>Evaluates an expression string and provides the design-time value for a control property.</summary>
	/// <returns>A <see cref="T:System.String" /> object that represents the expression string that was evaluated, if the expression evaluation succeeded; otherwise, a null reference.</returns>
	/// <param name="expression">An expression string to evaluate. The expression does not include the expression prefix.</param>
	/// <param name="parseTimeData">This parameter is not currently in use.</param>
	/// <param name="propertyType">A string to evaluate that identifies the type of property.</param>
	/// <param name="serviceProvider">This parameter is not currently in use.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override object EvaluateExpression(string expression, object parseTimeData, Type propertyType, IServiceProvider serviceProvider)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(expression, "expression");
		return SPUrlExpressionBuilder.EvaluateUrlExpression(expression);
	}

	/// <summary>Constructs a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.SPUrlExpressionEditor" /> object.</summary>
	public SPUrlExpressionEditor()
	{
	}
}
