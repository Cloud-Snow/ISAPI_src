using System;
using System.CodeDom;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Workflow.Activities.Rules;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Represents a reference to a data type.</summary>
public class WorkflowCodeTypeReferenceExpression : CodeTypeReferenceExpression, IRuleExpression
{
	private string name;

	private List<AuthorizedType> m_authorizedTypes = null;

	/// <summary>Gets or sets the fully qualified .NET assembly name.</summary>
	/// <returns>A fully qualified .NET assembly name.</returns>
	public string QualifiedName
	{
		get
		{
			return name;
		}
		set
		{
			name = value;
		}
	}

	private List<AuthorizedType> AuthorizedTypes
	{
		get
		{
			if (m_authorizedTypes == null)
			{
				m_authorizedTypes = SPWorkflowManager.GetAuthorizedTypesNoSite("System.Workflow.ComponentModel.WorkflowCompiler/authorizedTypes/");
			}
			return m_authorizedTypes;
		}
	}

	/// <summary>Initializes a new instance of the WorkflowCodeTypeReferenceExpression class.</summary>
	public WorkflowCodeTypeReferenceExpression()
	{
	}

	/// <summary>Initializes a new instance of the WorkflowCodeTypeReferenceExpression class with the fully qualified .NET assembly name.</summary>
	/// <param name="qualifiedName">A string that represents the fully qualified name of the assembly.</param>
	public WorkflowCodeTypeReferenceExpression(string qualifiedName)
		: base(qualifiedName)
	{
		name = qualifiedName;
	}

	/// <summary>Initializes a new instance of the WorkflowCodeTypeReferenceExpression class with a specific data type.</summary>
	/// <param name="type">A .NET data type.</param>
	public WorkflowCodeTypeReferenceExpression(Type type)
		: base(type)
	{
		name = type.AssemblyQualifiedName;
	}

	/// <summary>Used to analyze how the workflow uses fields and properties in the context type.</summary>
	/// <param name="analysis">The RuleAnalysis method that is used to store fields and properties that are read by a workflow condition or action.</param>
	/// <param name="isRead">true if the expression is being read from; false if the expression is not being read from.</param>
	/// <param name="isWritten">true if the expression is written to; false if the expression is not being written to.</param>
	/// <param name="qualifier">The path of a field or property.</param>
	public void AnalyzeUsage(RuleAnalysis analysis, bool isRead, bool isWritten, RulePathQualifier qualifier)
	{
	}

	/// <summary>Creates a deep copy of the current WorkflowCodeTypeReferenceExpression. A deep copy copies both the object and the content of all the pointers included in that object (unlike a "shallow" copy, which is a bitwise copy).</summary>
	/// <returns>A deep copy of the current WorkflowCodeTypeReferenceExpression.</returns>
	public CodeExpression Clone()
	{
		return new WorkflowCodeTypeReferenceExpression(name);
	}

	/// <summary>Decompiles the custom expression into string form.</summary>
	/// <param name="stringBuilder">A mutable string for the decompiled expression. This method must append the decompiled syntax for this subexpression.</param>
	/// <param name="parentExpression">The parent code expression. This can be used to determine operator precedence and whether this subexpression must be expressed in parentheses.</param>
	public void Decompile(StringBuilder stringBuilder, CodeExpression parentExpression)
	{
		stringBuilder.Append(GetType().Name);
		stringBuilder.Append("(\"");
		stringBuilder.Append(name);
		stringBuilder.Append("\")");
	}

	/// <summary>Initiates the evaluation of the WorkflowCodeTypeReferenceExpression.</summary>
	/// <returns>The RuleExpressionResult that indicates the result of the rule execution.</returns>
	/// <param name="execution">The RuleExecution that is used to execute the expression.</param>
	public RuleExpressionResult Evaluate(RuleExecution execution)
	{
		return new RuleLiteralResult(System.Type.GetType(name));
	}

	/// <summary>Compares the current expression to another expression to determine whether they are equal.</summary>
	/// <returns>true to show that the expressions are equal; otherwise, the value is false.</returns>
	/// <param name="expression">The expression that is used to compare to the current expression.</param>
	public bool Match(CodeExpression expression)
	{
		WorkflowCodeTypeReferenceExpression workflowCodeTypeReferenceExpression = expression as WorkflowCodeTypeReferenceExpression;
		return name == workflowCodeTypeReferenceExpression.name;
	}

	/// <summary>Verifies that the WorkflowCodeTypeExpression is configured correctly and has no errors.</summary>
	/// <returns>The RuleExpressionInfo for the expression.</returns>
	/// <param name="validation">The RuleValidation that is used to manage the validation process.</param>
	/// <param name="isWritten">true if the expression is being written to; false if the expression is not being written to.</param>
	public RuleExpressionInfo Validate(RuleValidation validation, bool isWritten)
	{
		if (name == null)
		{
			ValidationError item = new ValidationError("WorkflowCodeTypeReferenceExpression must have a type specified", 0);
			validation.Errors.Add(item);
			return null;
		}
		if (isWritten)
		{
			ValidationError item = new ValidationError("Can't write to WorkflowCodeTypeReferenceExpression", 0);
			validation.Errors.Add(item);
			return null;
		}
		bool flag = true;
		Type type = System.Type.GetType(name);
		if (type == null)
		{
			ValidationError item = new ValidationError(string.Format(CultureInfo.InvariantCulture, "Couldn't find type {0} for WorkflowCodeTypeReferenceExpression", new object[1] { name }), 0);
			validation.Errors.Add(item);
			return null;
		}
		if (type.AssemblyQualifiedName != name && type.Assembly == GetType().Assembly)
		{
			name = type.AssemblyQualifiedName;
		}
		if (AuthorizedTypes != null)
		{
			flag = false;
			foreach (AuthorizedType authorizedType in AuthorizedTypes)
			{
				if (authorizedType.RegularExpression.IsMatch(name))
				{
					flag = string.Compare(bool.TrueString, authorizedType.Authorized, StringComparison.OrdinalIgnoreCase) == 0;
					if (!flag)
					{
						break;
					}
				}
			}
		}
		if (!flag)
		{
			ValidationError item = new ValidationError("The type: \"" + name + "\" is not authorized for use in Workflow Rules or Conditions", 363);
			validation.Errors.Add(item);
			return null;
		}
		return new RuleExpressionInfo(type);
	}
}
