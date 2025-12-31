using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics.CodeAnalysis;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.User", ServerTypeId = "{78b0d0c6-22df-4dd8-8af9-6835c67d5987}")]
public class User : ClientObject
{
	[Remote]
	public string AboutMe
	{
		get
		{
			CheckUninitializedProperty("AboutMe");
			return (string)base.ObjectData.Properties["AboutMe"];
		}
	}

	[Remote]
	public string Alias
	{
		get
		{
			CheckUninitializedProperty("Alias");
			return (string)base.ObjectData.Properties["Alias"];
		}
		set
		{
			base.ObjectData.Properties["Alias"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Alias", value));
			}
		}
	}

	[Remote]
	public DateTime Birthday
	{
		get
		{
			CheckUninitializedProperty("Birthday");
			return (DateTime)base.ObjectData.Properties["Birthday"];
		}
	}

	[Remote]
	public string DisplayName
	{
		get
		{
			CheckUninitializedProperty("DisplayName");
			return (string)base.ObjectData.Properties["DisplayName"];
		}
		set
		{
			base.ObjectData.Properties["DisplayName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DisplayName", value));
			}
		}
	}

	[Remote]
	public DateTime HireDate
	{
		get
		{
			CheckUninitializedProperty("HireDate");
			return (DateTime)base.ObjectData.Properties["HireDate"];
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
	public IList<string> Interests
	{
		get
		{
			CheckUninitializedProperty("Interests");
			return (IList<string>)base.ObjectData.Properties["Interests"];
		}
	}

	[Remote]
	public string Mail
	{
		get
		{
			CheckUninitializedProperty("Mail");
			return (string)base.ObjectData.Properties["Mail"];
		}
		set
		{
			base.ObjectData.Properties["Mail"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Mail", value));
			}
		}
	}

	[Remote]
	public GroupCollection Membership
	{
		get
		{
			GroupCollection groupCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Membership", out var value))
			{
				groupCollection = (GroupCollection)value;
			}
			else
			{
				groupCollection = new GroupCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Membership"));
				base.ObjectData.ClientObjectProperties["Membership"] = groupCollection;
			}
			return groupCollection;
		}
	}

	[Remote]
	public string MySite
	{
		get
		{
			CheckUninitializedProperty("MySite");
			return (string)base.ObjectData.Properties["MySite"];
		}
	}

	[Remote]
	public IList<string> PastProjects
	{
		get
		{
			CheckUninitializedProperty("PastProjects");
			return (IList<string>)base.ObjectData.Properties["PastProjects"];
		}
	}

	[Remote]
	public string PointPublishingPersonalSiteUrl
	{
		get
		{
			CheckUninitializedProperty("PointPublishingPersonalSiteUrl");
			return (string)base.ObjectData.Properties["PointPublishingPersonalSiteUrl"];
		}
		set
		{
			base.ObjectData.Properties["PointPublishingPersonalSiteUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PointPublishingPersonalSiteUrl", value));
			}
		}
	}

	[Remote]
	public string PreferredName
	{
		get
		{
			CheckUninitializedProperty("PreferredName");
			return (string)base.ObjectData.Properties["PreferredName"];
		}
	}

	[Remote]
	public string PrincipalName
	{
		get
		{
			CheckUninitializedProperty("PrincipalName");
			return (string)base.ObjectData.Properties["PrincipalName"];
		}
		set
		{
			base.ObjectData.Properties["PrincipalName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PrincipalName", value));
			}
		}
	}

	[Remote]
	public PropertyDictionary Properties
	{
		get
		{
			PropertyDictionary propertyDictionary;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Properties", out var value))
			{
				propertyDictionary = (PropertyDictionary)value;
			}
			else
			{
				propertyDictionary = new PropertyDictionary(base.Context, new ObjectPathProperty(base.Context, base.Path, "Properties"));
				base.ObjectData.ClientObjectProperties["Properties"] = propertyDictionary;
			}
			return propertyDictionary;
		}
	}

	[Remote]
	public GroupCollection RankedMembership
	{
		get
		{
			GroupCollection groupCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("RankedMembership", out var value))
			{
				groupCollection = (GroupCollection)value;
			}
			else
			{
				groupCollection = new GroupCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "RankedMembership"));
				base.ObjectData.ClientObjectProperties["RankedMembership"] = groupCollection;
			}
			return groupCollection;
		}
	}

	[Remote]
	public IList<string> Responsibilities
	{
		get
		{
			CheckUninitializedProperty("Responsibilities");
			return (IList<string>)base.ObjectData.Properties["Responsibilities"];
		}
	}

	[Remote]
	public IList<string> Schools
	{
		get
		{
			CheckUninitializedProperty("Schools");
			return (IList<string>)base.ObjectData.Properties["Schools"];
		}
	}

	[Remote]
	public IList<string> Skills
	{
		get
		{
			CheckUninitializedProperty("Skills");
			return (IList<string>)base.ObjectData.Properties["Skills"];
		}
	}

	[Remote]
	public IList<string> Tags
	{
		get
		{
			CheckUninitializedProperty("Tags");
			return (IList<string>)base.ObjectData.Properties["Tags"];
		}
	}

	[Remote]
	public Guid TenantInstanceId
	{
		get
		{
			CheckUninitializedProperty("TenantInstanceId");
			return (Guid)base.ObjectData.Properties["TenantInstanceId"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public User(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[SuppressMessage("Microsoft.Maintainability", "CA1502:AvoidExcessiveComplexity")]
	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "AboutMe":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AboutMe"] = reader.ReadString();
			break;
		case "Alias":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Alias"] = reader.ReadString();
			break;
		case "Birthday":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Birthday"] = reader.ReadDateTime();
			break;
		case "DisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayName"] = reader.ReadString();
			break;
		case "HireDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HireDate"] = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "Interests":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Interests"] = reader.ReadList<string>();
			break;
		case "Mail":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Mail"] = reader.ReadString();
			break;
		case "Membership":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Membership", Membership, reader);
			Membership.FromJson(reader);
			break;
		case "MySite":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MySite"] = reader.ReadString();
			break;
		case "PastProjects":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PastProjects"] = reader.ReadList<string>();
			break;
		case "PointPublishingPersonalSiteUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PointPublishingPersonalSiteUrl"] = reader.ReadString();
			break;
		case "PreferredName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PreferredName"] = reader.ReadString();
			break;
		case "PrincipalName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PrincipalName"] = reader.ReadString();
			break;
		case "Properties":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Properties", Properties, reader);
			Properties.FromJson(reader);
			break;
		case "RankedMembership":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RankedMembership", RankedMembership, reader);
			RankedMembership.FromJson(reader);
			break;
		case "Responsibilities":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Responsibilities"] = reader.ReadList<string>();
			break;
		case "Schools":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Schools"] = reader.ReadList<string>();
			break;
		case "Skills":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Skills"] = reader.ReadList<string>();
			break;
		case "Tags":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Tags"] = reader.ReadList<string>();
			break;
		case "TenantInstanceId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TenantInstanceId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}

	[Remote]
	public void Commit()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Commit", null);
		context.AddQuery(query);
	}
}
