using Microsoft.Data.Edm;
using Microsoft.Data.OData;

namespace Microsoft.SharePoint.Client.Rest;

internal static class JsonLightUtility
{
	internal static void LightupJsonLightWriter(RESTfulQuery query, ODataFeed feed, object entity, ProxyContext proxyContext)
	{
		if (query != null && query.QueryableExpression != null && query.QueryableExpression.OfTypeFilter != null)
		{
			ServerStub serverStub = ProxyMap.GetServerStub(query.QueryableExpression.OfTypeFilter, proxyContext.ServiceHost);
			LightupJsonLightWriter(feed, entity, proxyContext, serverStub.TargetTypeScriptClientFullName);
		}
		else
		{
			LightupJsonLightWriter(feed, entity, proxyContext, null);
		}
	}

	internal static void LightupJsonLightWriter(ODataItem item, object entity, ProxyContext proxyContext, string expectedTypeName)
	{
		ServerStub serverStub = ProxyMap.GetServerStub(entity.GetType(), proxyContext.ServiceHost);
		string entityTypeFullName = serverStub.GetEntityTypeFullName(entity, proxyContext);
		LightupJsonLightWriter(item, entityTypeFullName, proxyContext, expectedTypeName);
	}

	internal static void LightupJsonLightWriter(ODataItem item, string entityTypeFullName, ProxyContext proxyContext, string expectedTypeName)
	{
		IEdmEntityType edmEntityType = ((IEdmModel)proxyContext.EdmModel).FindDeclaredType(entityTypeFullName) as IEdmEntityType;
		ClientCallableEdmModelBuilder instance = ClientCallableEdmModelBuilder.GetInstance(proxyContext);
		IEdmEntitySet orCreateEntitySet = instance.GetOrCreateEntitySet(instance.EntityContainer, edmEntityType);
		string elementTypeFullName = orCreateEntitySet.ElementType.FullName();
		string entitySetFullName = orCreateEntitySet.Container.FullName() + "." + orCreateEntitySet.Name;
		LightupJsonLightWriter(item, proxyContext, expectedTypeName, elementTypeFullName, entitySetFullName);
	}

	internal static void LightupJsonLightWriter(RESTfulQuery query, ODataFeed feed, ProxyContext proxyContext, string elementTypeFullName, string entitySetFullName)
	{
		if (query != null && query.QueryableExpression != null && query.QueryableExpression.OfTypeFilter != null)
		{
			ServerStub serverStub = ProxyMap.GetServerStub(query.QueryableExpression.OfTypeFilter, proxyContext.ServiceHost);
			LightupJsonLightWriter(feed, proxyContext, serverStub.TargetTypeScriptClientFullName, elementTypeFullName, entitySetFullName);
		}
		else
		{
			LightupJsonLightWriter(feed, proxyContext, null, elementTypeFullName, entitySetFullName);
		}
	}

	internal static void LightupJsonLightWriter(ODataItem item, ProxyContext proxyContext, string expectedTypeName, string elementTypeFullName, string entitySetFullName)
	{
		LightupJsonLightWriter(item, proxyContext, expectedTypeName, elementTypeFullName, entitySetFullName, null);
	}

	private static void LightupJsonLightWriter(ODataItem item, ProxyContext proxyContext, string expectedTypeName, string elementTypeFullName, string entitySetFullName, bool? isSingleton)
	{
		ODataFeedAndEntrySerializationInfo oDataFeedAndEntrySerializationInfo = new ODataFeedAndEntrySerializationInfo();
		oDataFeedAndEntrySerializationInfo.EntitySetElementTypeName = elementTypeFullName;
		oDataFeedAndEntrySerializationInfo.EntitySetName = entitySetFullName;
		oDataFeedAndEntrySerializationInfo.ExpectedTypeName = ((expectedTypeName != null) ? expectedTypeName : elementTypeFullName);
		if (item.GetType() == typeof(ODataEntry))
		{
			((ODataEntry)item).SetSerializationInfo(oDataFeedAndEntrySerializationInfo);
		}
		else
		{
			((ODataFeed)item).SetSerializationInfo(oDataFeedAndEntrySerializationInfo);
		}
	}
}
