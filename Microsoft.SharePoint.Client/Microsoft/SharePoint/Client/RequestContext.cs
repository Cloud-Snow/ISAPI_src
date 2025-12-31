using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RequestContext", ServerTypeId = "{3747adcd-a3c3-41b9-bfab-4a64dd2f1e0a}")]
internal sealed class RequestContext : ClientObject
{
	[Remote]
	public List List
	{
		get
		{
			List list;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("List", out var value))
			{
				list = (List)value;
			}
			else
			{
				list = new List(base.Context, new ObjectPathProperty(base.Context, base.Path, "List"));
				base.ObjectData.ClientObjectProperties["List"] = list;
			}
			return list;
		}
	}

	[Remote]
	public Site Site
	{
		get
		{
			Site site;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Site", out var value))
			{
				site = (Site)value;
			}
			else
			{
				site = new Site(base.Context, new ObjectPathProperty(base.Context, base.Path, "Site"));
				base.ObjectData.ClientObjectProperties["Site"] = site;
			}
			return site;
		}
	}

	[Remote]
	public Web Web
	{
		get
		{
			Web web;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Web", out var value))
			{
				web = (Web)value;
			}
			else
			{
				web = new Web(base.Context, new ObjectPathProperty(base.Context, base.Path, "Web"));
				base.ObjectData.ClientObjectProperties["Web"] = web;
			}
			return web;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RequestContext(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "List":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("List", List, reader);
			List.FromJson(reader);
			break;
		case "Site":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Site", Site, reader);
			Site.FromJson(reader);
			break;
		case "Web":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Web", Web, reader);
			Web.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public RequestContext GetRemoteContext()
	{
		ClientRuntimeContext context = base.Context;
		return new RequestContext(context, new ObjectPathMethod(context, base.Path, "GetRemoteContext", null));
	}

	[Remote]
	public static RequestContext GetCurrent(ClientRuntimeContext Context)
	{
		object value = null;
		if (!Context.StaticObjects.TryGetValue("Microsoft$SharePoint$SPContext$Current", out value))
		{
			value = new RequestContext(Context, new ObjectPathStaticProperty(Context, "{3747adcd-a3c3-41b9-bfab-4a64dd2f1e0a}", "Current"));
			Context.StaticObjects["Microsoft$SharePoint$SPContext$Current"] = value;
		}
		return (RequestContext)value;
	}
}
