using System;
using System.Collections.Generic;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection;

namespace Microsoft.SharePoint.Client;

internal sealed class ClientQueryProvider : IQueryProvider
{
	IQueryable<TElement> IQueryProvider.CreateQuery<TElement>(Expression expression)
	{
		if (expression == null)
		{
			throw new ArgumentNullException("expression");
		}
		if (!typeof(IQueryable<TElement>).IsAssignableFrom(expression.Type))
		{
			throw new ArgumentOutOfRangeException("expression");
		}
		return new ClientQueryable<TElement>(this, expression);
	}

	IQueryable IQueryProvider.CreateQuery(Expression expression)
	{
		if (expression == null)
		{
			throw new ArgumentNullException("expression");
		}
		Type elementType = ExpressionUtility.GetElementType(expression.Type);
		if (elementType == null)
		{
			return null;
		}
		try
		{
			object obj = Activator.CreateInstance(typeof(ClientQueryable<>).MakeGenericType(elementType), this, expression);
			return (IQueryable)obj;
		}
		catch (TargetInvocationException ex)
		{
			throw ex.InnerException;
		}
	}

	TResult IQueryProvider.Execute<TResult>(Expression expression)
	{
		if (expression == null)
		{
			throw new ArgumentNullException("expression");
		}
		return ExecuteExpression<TResult>(expression);
	}

	object IQueryProvider.Execute(Expression expression)
	{
		if (expression == null)
		{
			throw new ArgumentNullException("expression");
		}
		MethodInfo methodInfo = GetType().GetMethod("ExecuteExpression", BindingFlags.Static | BindingFlags.NonPublic).MakeGenericMethod(expression.Type);
		return methodInfo.Invoke(null, new object[1] { expression });
	}

	private static TResult ExecuteExpression<TResult>(Expression expression)
	{
		ReplaceQueryableCollectionWithEnumerableCollectionExpressionVisitor replaceQueryableCollectionWithEnumerableCollectionExpressionVisitor = new ReplaceQueryableCollectionWithEnumerableCollectionExpressionVisitor();
		Expression body = replaceQueryableCollectionWithEnumerableCollectionExpressionVisitor.Visit(expression);
		Expression<Func<TResult>> expression2 = Expression.Lambda<Func<TResult>>(body, (IEnumerable<ParameterExpression>)null);
		return expression2.Compile()();
	}
}
