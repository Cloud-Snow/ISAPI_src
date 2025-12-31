using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.Navigation", ServerTypeId = "{d6aa87a7-71b3-4bbe-bca7-00ab1bd7d37f}")]
public sealed class Navigation : ClientObject
{
	[Remote]
	public NavigationNodeCollection QuickLaunch
	{
		get
		{
			NavigationNodeCollection navigationNodeCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("QuickLaunch", out var value))
			{
				navigationNodeCollection = (NavigationNodeCollection)value;
			}
			else
			{
				navigationNodeCollection = new NavigationNodeCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "QuickLaunch"));
				base.ObjectData.ClientObjectProperties["QuickLaunch"] = navigationNodeCollection;
			}
			return navigationNodeCollection;
		}
	}

	[Remote]
	public NavigationNodeCollection TopNavigationBar
	{
		get
		{
			NavigationNodeCollection navigationNodeCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TopNavigationBar", out var value))
			{
				navigationNodeCollection = (NavigationNodeCollection)value;
			}
			else
			{
				navigationNodeCollection = new NavigationNodeCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "TopNavigationBar"));
				base.ObjectData.ClientObjectProperties["TopNavigationBar"] = navigationNodeCollection;
			}
			return navigationNodeCollection;
		}
	}

	[Remote]
	public bool UseShared
	{
		get
		{
			CheckUninitializedProperty("UseShared");
			return (bool)base.ObjectData.Properties["UseShared"];
		}
		set
		{
			base.ObjectData.Properties["UseShared"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UseShared", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Navigation(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "QuickLaunch":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("QuickLaunch", QuickLaunch, reader);
			QuickLaunch.FromJson(reader);
			break;
		case "TopNavigationBar":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TopNavigationBar", TopNavigationBar, reader);
			TopNavigationBar.FromJson(reader);
			break;
		case "UseShared":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UseShared"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}

	[Remote]
	public NavigationNode GetNodeById(int id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, NavigationNode> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetNodeById", out var value))
		{
			dictionary = (Dictionary<int, NavigationNode>)value;
		}
		else
		{
			dictionary = new Dictionary<int, NavigationNode>();
			base.ObjectData.MethodReturnObjects["GetNodeById"] = dictionary;
		}
		NavigationNode value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new NavigationNode(context, new ObjectPathMethod(context, base.Path, "GetNodeById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}
}
