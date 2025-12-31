using System;
using System.Linq;
using System.Linq.Expressions;

namespace Microsoft.SharePoint.Client;

internal sealed class ReplaceQueryableCollectionWithEnumerableCollectionExpressionVisitor : ExpressionVisitor
{
	public override Expression VisitConstant(ConstantExpression exp)
	{
		if (exp.Value is ClientObjectCollection && exp.Value is IQueryable)
		{
			Type elementType = ExpressionUtility.GetElementType(exp.Value.GetType());
			Type type = typeof(EnumerableClientObjectCollection<>).MakeGenericType(elementType);
			object obj = Activator.CreateInstance(type, exp.Value);
			Type type2 = typeof(EnumerableQuery<>).MakeGenericType(elementType);
			object value = Activator.CreateInstance(type2, obj);
			return Expression.Constant(value);
		}
		return base.VisitConstant(exp);
	}
}
