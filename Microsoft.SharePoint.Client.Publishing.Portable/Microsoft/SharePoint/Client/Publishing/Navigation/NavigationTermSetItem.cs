using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client.Taxonomy;

namespace Microsoft.SharePoint.Client.Publishing.Navigation;

[ScriptType("SP.Publishing.Navigation.NavigationTermSetItem", ServerTypeId = "{f99351d7-e3f3-4185-a0ca-d0426ff83fde}")]
public class NavigationTermSetItem : ClientObject
{
	[Remote]
	public CustomizableString CatalogTargetUrlForChildTerms
	{
		get
		{
			CustomizableString customizableString;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CatalogTargetUrlForChildTerms", out var value))
			{
				customizableString = (CustomizableString)value;
			}
			else
			{
				customizableString = new CustomizableString(base.Context, new ObjectPathProperty(base.Context, base.Path, "CatalogTargetUrlForChildTerms"));
				base.ObjectData.ClientObjectProperties["CatalogTargetUrlForChildTerms"] = customizableString;
			}
			return customizableString;
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public bool IsReadOnly
	{
		get
		{
			CheckUninitializedProperty("IsReadOnly");
			return (bool)base.ObjectData.Properties["IsReadOnly"];
		}
	}

	[Remote]
	public NavigationLinkType LinkType
	{
		get
		{
			CheckUninitializedProperty("LinkType");
			return (NavigationLinkType)base.ObjectData.Properties["LinkType"];
		}
		set
		{
			base.ObjectData.Properties["LinkType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LinkType", value));
			}
		}
	}

	[Remote]
	public CustomizableString TargetUrlForChildTerms
	{
		get
		{
			CustomizableString customizableString;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TargetUrlForChildTerms", out var value))
			{
				customizableString = (CustomizableString)value;
			}
			else
			{
				customizableString = new CustomizableString(base.Context, new ObjectPathProperty(base.Context, base.Path, "TargetUrlForChildTerms"));
				base.ObjectData.ClientObjectProperties["TargetUrlForChildTerms"] = customizableString;
			}
			return customizableString;
		}
	}

	[Remote]
	public string TaxonomyName
	{
		get
		{
			CheckUninitializedProperty("TaxonomyName");
			return (string)base.ObjectData.Properties["TaxonomyName"];
		}
	}

	[Remote]
	public NavigationTermCollection Terms
	{
		get
		{
			NavigationTermCollection navigationTermCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Terms", out var value))
			{
				navigationTermCollection = (NavigationTermCollection)value;
			}
			else
			{
				navigationTermCollection = new NavigationTermCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Terms"));
				base.ObjectData.ClientObjectProperties["Terms"] = navigationTermCollection;
			}
			return navigationTermCollection;
		}
	}

	[Remote]
	public CustomizableString Title
	{
		get
		{
			CustomizableString customizableString;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Title", out var value))
			{
				customizableString = (CustomizableString)value;
			}
			else
			{
				customizableString = new CustomizableString(base.Context, new ObjectPathProperty(base.Context, base.Path, "Title"));
				base.ObjectData.ClientObjectProperties["Title"] = customizableString;
			}
			return customizableString;
		}
	}

	[Remote]
	public NavigationTermSetView View
	{
		get
		{
			NavigationTermSetView navigationTermSetView;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("View", out var value))
			{
				navigationTermSetView = (NavigationTermSetView)value;
			}
			else
			{
				navigationTermSetView = new NavigationTermSetView(base.Context, new ObjectPathProperty(base.Context, base.Path, "View"));
				base.ObjectData.ClientObjectProperties["View"] = navigationTermSetView;
			}
			return navigationTermSetView;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public NavigationTermSetItem(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CatalogTargetUrlForChildTerms":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CatalogTargetUrlForChildTerms", CatalogTargetUrlForChildTerms, reader);
			CatalogTargetUrlForChildTerms.FromJson(reader);
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "IsReadOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsReadOnly"] = reader.ReadBoolean();
			break;
		case "LinkType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LinkType"] = reader.ReadEnum<NavigationLinkType>();
			break;
		case "TargetUrlForChildTerms":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TargetUrlForChildTerms", TargetUrlForChildTerms, reader);
			TargetUrlForChildTerms.FromJson(reader);
			break;
		case "TaxonomyName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TaxonomyName"] = reader.ReadString();
			break;
		case "Terms":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Terms", Terms, reader);
			Terms.FromJson(reader);
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Title", Title, reader);
			Title.FromJson(reader);
			break;
		case "View":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("View", View, reader);
			View.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<string> GetResolvedDisplayUrl(string browserQueryString)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetResolvedDisplayUrl", new object[1] { browserQueryString });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public TermStore GetTaxonomyTermStore()
	{
		//IL_001a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0020: Expected O, but got Unknown
		ClientRuntimeContext context = base.Context;
		TermStore val = new TermStore(context, (ObjectPath)new ObjectPathMethod(context, base.Path, "GetTaxonomyTermStore", null));
		((ClientObject)(object)val).Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(((ClientObject)(object)val).Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, val);
		context.AddQuery(objectIdentityQuery);
		return val;
	}

	[Remote]
	public NavigationTerm CreateTerm(string termName, NavigationLinkType linkType, Guid termId)
	{
		ClientRuntimeContext context = base.Context;
		NavigationTerm navigationTerm = new NavigationTerm(context, new ObjectPathMethod(context, base.Path, "CreateTerm", new object[3] { termName, linkType, termId }));
		navigationTerm.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTerm.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTerm);
		context.AddQuery(objectIdentityQuery);
		return navigationTerm;
	}
}
