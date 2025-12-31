using System;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection;

namespace Microsoft.SharePoint.Client;

public static class ClientObjectQueryableExtension
{
	internal const string IncludeMethodName = "Include";

	internal const string IncludeWithDefaultPropertiesName = "IncludeWithDefaultProperties";

	public static IQueryable<TSource> Include<TSource>(this IQueryable<TSource> clientObjects, params Expression<Func<TSource, object>>[] retrievals) where TSource : ClientObject
	{
		if (clientObjects == null)
		{
			throw new ArgumentNullException("clientObjects");
		}
		if (retrievals == null)
		{
			throw new ArgumentNullException("retrievals");
		}
		NewArrayExpression newArrayExpression = Expression.NewArrayInit(typeof(Expression<Func<TSource, object>>), retrievals);
		MethodInfo declaredMethod = typeof(ClientObjectQueryableExtension).GetTypeInfo().GetDeclaredMethod("Include");
		return clientObjects.Provider.CreateQuery<TSource>(Expression.Call(null, declaredMethod.MakeGenericMethod(typeof(TSource)), new Expression[2] { clientObjects.Expression, newArrayExpression }));
	}

	public static IQueryable<TSource> IncludeWithDefaultProperties<TSource>(this IQueryable<TSource> clientObjects, params Expression<Func<TSource, object>>[] retrievals) where TSource : ClientObject
	{
		if (clientObjects == null)
		{
			throw new ArgumentNullException("clientObjects");
		}
		if (retrievals == null)
		{
			throw new ArgumentNullException("retrievals");
		}
		NewArrayExpression newArrayExpression = Expression.NewArrayInit(typeof(Expression<Func<TSource, object>>), retrievals);
		MethodInfo declaredMethod = typeof(ClientObjectQueryableExtension).GetTypeInfo().GetDeclaredMethod("IncludeWithDefaultProperties");
		return clientObjects.Provider.CreateQuery<TSource>(Expression.Call(null, declaredMethod.MakeGenericMethod(typeof(TSource)), new Expression[2] { clientObjects.Expression, newArrayExpression }));
	}
}
