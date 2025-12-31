using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WebParts;

[ScriptType("SP.WebParts.LimitedWebPartManager", ServerTypeId = "{ac641ade-62df-49c9-af8e-abda6278e920}")]
public sealed class LimitedWebPartManager : ClientObject
{
	[Remote]
	public bool HasPersonalizedParts
	{
		get
		{
			CheckUninitializedProperty("HasPersonalizedParts");
			return (bool)base.ObjectData.Properties["HasPersonalizedParts"];
		}
	}

	[Remote]
	public PersonalizationScope Scope
	{
		get
		{
			CheckUninitializedProperty("Scope");
			return (PersonalizationScope)base.ObjectData.Properties["Scope"];
		}
	}

	[Remote]
	public WebPartDefinitionCollection WebParts
	{
		get
		{
			WebPartDefinitionCollection webPartDefinitionCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("WebParts", out var value))
			{
				webPartDefinitionCollection = (WebPartDefinitionCollection)value;
			}
			else
			{
				webPartDefinitionCollection = new WebPartDefinitionCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "WebParts"));
				base.ObjectData.ClientObjectProperties["WebParts"] = webPartDefinitionCollection;
			}
			return webPartDefinitionCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LimitedWebPartManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "HasPersonalizedParts":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasPersonalizedParts"] = reader.ReadBoolean();
			break;
		case "Scope":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Scope"] = reader.ReadEnum<PersonalizationScope>();
			break;
		case "WebParts":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("WebParts", WebParts, reader);
			WebParts.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public WebPartDefinition AddWebPart(WebPart webPart, string zoneId, int zoneIndex)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (webPart == null)
			{
				throw ClientUtility.CreateArgumentNullException("webPart");
			}
			if (zoneId == null)
			{
				throw ClientUtility.CreateArgumentNullException("zoneId");
			}
			if (zoneId != null && zoneId.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("zoneId");
			}
			if (zoneId != null && zoneId.Length > 64)
			{
				throw ClientUtility.CreateArgumentException("zoneId");
			}
			if (zoneIndex < 0)
			{
				throw ClientUtility.CreateArgumentException("zoneIndex");
			}
		}
		WebPartDefinition webPartDefinition = new WebPartDefinition(context, new ObjectPathMethod(context, base.Path, "AddWebPart", new object[3] { webPart, zoneId, zoneIndex }));
		webPartDefinition.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(webPartDefinition.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, webPartDefinition);
		context.AddQuery(objectIdentityQuery);
		return webPartDefinition;
	}

	[Remote]
	public WebPartDefinition ImportWebPart(string webPartXml)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (webPartXml == null)
			{
				throw ClientUtility.CreateArgumentNullException("webPartXml");
			}
			if (webPartXml != null && webPartXml.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("webPartXml");
			}
		}
		WebPartDefinition webPartDefinition = new WebPartDefinition(context, new ObjectPathMethod(context, base.Path, "ImportWebPart", new object[1] { webPartXml }));
		webPartDefinition.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(webPartDefinition.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, webPartDefinition);
		context.AddQuery(objectIdentityQuery);
		return webPartDefinition;
	}
}
