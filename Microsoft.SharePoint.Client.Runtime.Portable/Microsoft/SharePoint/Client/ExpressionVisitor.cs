using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq.Expressions;

namespace Microsoft.SharePoint.Client;

internal class ExpressionVisitor
{
	public virtual Expression Visit(Expression exp)
	{
		if (exp == null)
		{
			return exp;
		}
		switch (exp.NodeType)
		{
		case ExpressionType.Add:
		case ExpressionType.AddChecked:
		case ExpressionType.And:
		case ExpressionType.AndAlso:
		case ExpressionType.ArrayIndex:
		case ExpressionType.Coalesce:
		case ExpressionType.Divide:
		case ExpressionType.Equal:
		case ExpressionType.ExclusiveOr:
		case ExpressionType.GreaterThan:
		case ExpressionType.GreaterThanOrEqual:
		case ExpressionType.LeftShift:
		case ExpressionType.LessThan:
		case ExpressionType.LessThanOrEqual:
		case ExpressionType.Modulo:
		case ExpressionType.Multiply:
		case ExpressionType.MultiplyChecked:
		case ExpressionType.NotEqual:
		case ExpressionType.Or:
		case ExpressionType.OrElse:
		case ExpressionType.Power:
		case ExpressionType.RightShift:
		case ExpressionType.Subtract:
		case ExpressionType.SubtractChecked:
			return VisitBinary((BinaryExpression)exp);
		case ExpressionType.ArrayLength:
		case ExpressionType.Convert:
		case ExpressionType.ConvertChecked:
		case ExpressionType.Negate:
		case ExpressionType.NegateChecked:
		case ExpressionType.Not:
		case ExpressionType.Quote:
		case ExpressionType.TypeAs:
			return VisitUnary((UnaryExpression)exp);
		case ExpressionType.Call:
			return VisitMethodCall((MethodCallExpression)exp);
		case ExpressionType.Conditional:
			return VisitConditional((ConditionalExpression)exp);
		case ExpressionType.Constant:
			return VisitConstant((ConstantExpression)exp);
		case ExpressionType.Invoke:
			return VisitInvocation((InvocationExpression)exp);
		case ExpressionType.Lambda:
			return VisitLambda((LambdaExpression)exp);
		case ExpressionType.ListInit:
			return VisitListInit((ListInitExpression)exp);
		case ExpressionType.MemberAccess:
			return VisitMemberAccess((MemberExpression)exp);
		case ExpressionType.MemberInit:
			return VisitMemberInit((MemberInitExpression)exp);
		case ExpressionType.New:
			return VisitNew((NewExpression)exp);
		case ExpressionType.NewArrayInit:
		case ExpressionType.NewArrayBounds:
			return VisitNewArray((NewArrayExpression)exp);
		case ExpressionType.Parameter:
			return VisitParameter((ParameterExpression)exp);
		case ExpressionType.TypeIs:
			return VisitTypeIs((TypeBinaryExpression)exp);
		default:
			throw new ArgumentException();
		}
	}

	public virtual Expression VisitBinary(BinaryExpression exp)
	{
		Expression expression = Visit(exp.Left);
		Expression expression2 = Visit(exp.Right);
		if (expression == exp.Left && expression2 == exp.Right)
		{
			return exp;
		}
		return Expression.MakeBinary(exp.NodeType, expression, expression2, exp.IsLiftedToNull, exp.Method);
	}

	public virtual MemberBinding VisitBinding(MemberBinding binding)
	{
		return binding.BindingType switch
		{
			MemberBindingType.Assignment => VisitMemberAssignment((MemberAssignment)binding), 
			MemberBindingType.ListBinding => VisitMemberListBinding((MemberListBinding)binding), 
			MemberBindingType.MemberBinding => VisitMemberMemberBinding((MemberMemberBinding)binding), 
			_ => throw new ArgumentException(), 
		};
	}

	public virtual IEnumerable<MemberBinding> VisitBindingList(ReadOnlyCollection<MemberBinding> original)
	{
		List<MemberBinding> list = null;
		for (int i = 0; i < original.Count; i++)
		{
			MemberBinding memberBinding = VisitBinding(original[i]);
			if (list != null)
			{
				list.Add(memberBinding);
			}
			else if (memberBinding != original[i])
			{
				list = new List<MemberBinding>();
				for (int j = 0; j < i; j++)
				{
					list.Add(original[j]);
				}
				list.Add(memberBinding);
			}
		}
		if (list != null)
		{
			return list;
		}
		return original;
	}

	public virtual Expression VisitConditional(ConditionalExpression exp)
	{
		Expression expression = Visit(exp.Test);
		Expression expression2 = Visit(exp.IfTrue);
		Expression expression3 = Visit(exp.IfFalse);
		if (expression == exp.Test && expression2 == exp.IfTrue && expression3 == exp.IfFalse)
		{
			return exp;
		}
		return Expression.Condition(expression, expression2, expression3);
	}

	public virtual Expression VisitConstant(ConstantExpression exp)
	{
		return exp;
	}

	public virtual ElementInit VisitElementInitializer(ElementInit initializer)
	{
		ReadOnlyCollection<Expression> readOnlyCollection = VisitExpressionList(initializer.Arguments);
		if (readOnlyCollection != initializer.Arguments)
		{
			return Expression.ElementInit(initializer.AddMethod, readOnlyCollection);
		}
		return initializer;
	}

	public virtual IEnumerable<ElementInit> VisitElementInitializerList(ReadOnlyCollection<ElementInit> original)
	{
		List<ElementInit> list = null;
		for (int i = 0; i < original.Count; i++)
		{
			ElementInit elementInit = VisitElementInitializer(original[i]);
			if (list != null)
			{
				list.Add(elementInit);
			}
			else if (elementInit != original[i])
			{
				list = new List<ElementInit>();
				for (int j = 0; j < i; j++)
				{
					list.Add(original[j]);
				}
				list.Add(elementInit);
			}
		}
		if (list != null)
		{
			return list;
		}
		return original;
	}

	public virtual ReadOnlyCollection<Expression> VisitExpressionList(ReadOnlyCollection<Expression> original)
	{
		List<Expression> list = null;
		int i = 0;
		for (int count = original.Count; i < count; i++)
		{
			Expression expression = Visit(original[i]);
			if (list != null)
			{
				list.Add(expression);
			}
			else if (expression != original[i])
			{
				list = new List<Expression>(count);
				for (int j = 0; j < i; j++)
				{
					list.Add(original[j]);
				}
				list.Add(expression);
			}
		}
		if (list != null)
		{
			return new ReadOnlyCollection<Expression>(list);
		}
		return original;
	}

	public virtual Expression VisitInvocation(InvocationExpression iv)
	{
		IEnumerable<Expression> enumerable = VisitExpressionList(iv.Arguments);
		Expression expression = Visit(iv.Expression);
		if (enumerable == iv.Arguments && expression == iv.Expression)
		{
			return iv;
		}
		return Expression.Invoke(expression, enumerable);
	}

	public virtual Expression VisitLambda(LambdaExpression exp)
	{
		Expression expression = Visit(exp.Body);
		if (expression != exp.Body)
		{
			return Expression.Lambda(exp.Type, expression, exp.Parameters);
		}
		return exp;
	}

	public virtual Expression VisitListInit(ListInitExpression init)
	{
		NewExpression newExpression = VisitNew(init.NewExpression);
		IEnumerable<ElementInit> enumerable = VisitElementInitializerList(init.Initializers);
		if (newExpression == init.NewExpression && enumerable == init.Initializers)
		{
			return init;
		}
		return Expression.ListInit(newExpression, enumerable);
	}

	public virtual Expression VisitMemberAccess(MemberExpression m)
	{
		Expression expression = Visit(m.Expression);
		if (expression != m.Expression)
		{
			return Expression.MakeMemberAccess(expression, m.Member);
		}
		return m;
	}

	public virtual MemberAssignment VisitMemberAssignment(MemberAssignment assignment)
	{
		Expression expression = Visit(assignment.Expression);
		if (expression != assignment.Expression)
		{
			return Expression.Bind(assignment.Member, expression);
		}
		return assignment;
	}

	public virtual Expression VisitMemberInit(MemberInitExpression init)
	{
		NewExpression newExpression = VisitNew(init.NewExpression);
		IEnumerable<MemberBinding> enumerable = VisitBindingList(init.Bindings);
		if (newExpression == init.NewExpression && enumerable == init.Bindings)
		{
			return init;
		}
		return Expression.MemberInit(newExpression, enumerable);
	}

	public virtual MemberListBinding VisitMemberListBinding(MemberListBinding binding)
	{
		IEnumerable<ElementInit> enumerable = VisitElementInitializerList(binding.Initializers);
		if (enumerable != binding.Initializers)
		{
			return Expression.ListBind(binding.Member, enumerable);
		}
		return binding;
	}

	public virtual MemberMemberBinding VisitMemberMemberBinding(MemberMemberBinding binding)
	{
		IEnumerable<MemberBinding> enumerable = VisitBindingList(binding.Bindings);
		if (enumerable != binding.Bindings)
		{
			return Expression.MemberBind(binding.Member, enumerable);
		}
		return binding;
	}

	public virtual Expression VisitMethodCall(MethodCallExpression m)
	{
		Expression expression = Visit(m.Object);
		IEnumerable<Expression> enumerable = VisitExpressionList(m.Arguments);
		if (expression == m.Object && enumerable == m.Arguments)
		{
			return m;
		}
		return Expression.Call(expression, m.Method, enumerable);
	}

	public virtual NewExpression VisitNew(NewExpression nex)
	{
		IEnumerable<Expression> enumerable = VisitExpressionList(nex.Arguments);
		if (enumerable == nex.Arguments)
		{
			return nex;
		}
		if (nex.Members != null)
		{
			return Expression.New(nex.Constructor, enumerable, nex.Members);
		}
		return Expression.New(nex.Constructor, enumerable);
	}

	public virtual Expression VisitNewArray(NewArrayExpression na)
	{
		IEnumerable<Expression> enumerable = VisitExpressionList(na.Expressions);
		if (enumerable == na.Expressions)
		{
			return na;
		}
		if (na.NodeType == ExpressionType.NewArrayInit)
		{
			return Expression.NewArrayInit(na.Type.GetElementType(), enumerable);
		}
		return Expression.NewArrayBounds(na.Type.GetElementType(), enumerable);
	}

	public virtual Expression VisitParameter(ParameterExpression p)
	{
		return p;
	}

	public virtual Expression VisitTypeIs(TypeBinaryExpression b)
	{
		Expression expression = Visit(b.Expression);
		if (expression != b.Expression)
		{
			return Expression.TypeIs(expression, b.TypeOperand);
		}
		return b;
	}

	public virtual Expression VisitUnary(UnaryExpression u)
	{
		Expression expression = Visit(u.Operand);
		if (expression != u.Operand)
		{
			return Expression.MakeUnary(u.NodeType, expression, u.Type, u.Method);
		}
		return u;
	}
}
