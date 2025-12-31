using System;
using System.Collections.ObjectModel;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TaxonomyField", ServerTypeId = "{0831c0f3-c1b9-4d8a-a339-0160f42257b4}")]
public class TaxonomyField : FieldLookup
{
	[Remote]
	public Guid AnchorId
	{
		get
		{
			CheckUninitializedProperty("AnchorId");
			return (Guid)base.ObjectData.Properties["AnchorId"];
		}
		set
		{
			base.ObjectData.Properties["AnchorId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AnchorId", value));
			}
		}
	}

	[Remote]
	public bool CreateValuesInEditForm
	{
		get
		{
			CheckUninitializedProperty("CreateValuesInEditForm");
			return (bool)base.ObjectData.Properties["CreateValuesInEditForm"];
		}
		set
		{
			base.ObjectData.Properties["CreateValuesInEditForm"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CreateValuesInEditForm", value));
			}
		}
	}

	[Remote]
	public bool IsAnchorValid
	{
		get
		{
			CheckUninitializedProperty("IsAnchorValid");
			return (bool)base.ObjectData.Properties["IsAnchorValid"];
		}
	}

	[Remote]
	public bool IsKeyword
	{
		get
		{
			CheckUninitializedProperty("IsKeyword");
			return (bool)base.ObjectData.Properties["IsKeyword"];
		}
		set
		{
			base.ObjectData.Properties["IsKeyword"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsKeyword", value));
			}
		}
	}

	[Remote]
	public bool IsPathRendered
	{
		get
		{
			CheckUninitializedProperty("IsPathRendered");
			return (bool)base.ObjectData.Properties["IsPathRendered"];
		}
		set
		{
			base.ObjectData.Properties["IsPathRendered"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsPathRendered", value));
			}
		}
	}

	[Remote]
	public bool IsTermSetValid
	{
		get
		{
			CheckUninitializedProperty("IsTermSetValid");
			return (bool)base.ObjectData.Properties["IsTermSetValid"];
		}
	}

	[Remote]
	public bool Open
	{
		get
		{
			CheckUninitializedProperty("Open");
			return (bool)base.ObjectData.Properties["Open"];
		}
		set
		{
			base.ObjectData.Properties["Open"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Open", value));
			}
		}
	}

	[Remote]
	public Guid SspId
	{
		get
		{
			CheckUninitializedProperty("SspId");
			return (Guid)base.ObjectData.Properties["SspId"];
		}
		set
		{
			base.ObjectData.Properties["SspId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SspId", value));
			}
		}
	}

	[Remote]
	public string TargetTemplate
	{
		get
		{
			CheckUninitializedProperty("TargetTemplate");
			return (string)base.ObjectData.Properties["TargetTemplate"];
		}
		set
		{
			base.ObjectData.Properties["TargetTemplate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TargetTemplate", value));
			}
		}
	}

	[Remote]
	public Guid TermSetId
	{
		get
		{
			CheckUninitializedProperty("TermSetId");
			return (Guid)base.ObjectData.Properties["TermSetId"];
		}
		set
		{
			base.ObjectData.Properties["TermSetId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TermSetId", value));
			}
		}
	}

	[Remote]
	public Guid TextField
	{
		get
		{
			CheckUninitializedProperty("TextField");
			return (Guid)base.ObjectData.Properties["TextField"];
		}
	}

	[Remote]
	public bool UserCreated
	{
		get
		{
			CheckUninitializedProperty("UserCreated");
			return (bool)base.ObjectData.Properties["UserCreated"];
		}
		set
		{
			base.ObjectData.Properties["UserCreated"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UserCreated", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TaxonomyField(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AnchorId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AnchorId"] = reader.ReadGuid();
			break;
		case "CreateValuesInEditForm":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CreateValuesInEditForm"] = reader.ReadBoolean();
			break;
		case "IsAnchorValid":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsAnchorValid"] = reader.ReadBoolean();
			break;
		case "IsKeyword":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsKeyword"] = reader.ReadBoolean();
			break;
		case "IsPathRendered":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsPathRendered"] = reader.ReadBoolean();
			break;
		case "IsTermSetValid":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsTermSetValid"] = reader.ReadBoolean();
			break;
		case "Open":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Open"] = reader.ReadBoolean();
			break;
		case "SspId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SspId"] = reader.ReadGuid();
			break;
		case "TargetTemplate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TargetTemplate"] = reader.ReadString();
			break;
		case "TermSetId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TermSetId"] = reader.ReadGuid();
			break;
		case "TextField":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TextField"] = reader.ReadGuid();
			break;
		case "UserCreated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UserCreated"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}

	[Remote]
	public virtual ClientResult<string> GetFieldValueAsText(object value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFieldValueAsText", new object[1] { value });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<TaxonomyFieldValue> GetFieldValueAsTaxonomyFieldValue(string value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFieldValueAsTaxonomyFieldValue", new object[1] { value });
		context.AddQuery(clientAction);
		ClientResult<TaxonomyFieldValue> clientResult = new ClientResult<TaxonomyFieldValue>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public TaxonomyFieldValueCollection GetFieldValueAsTaxonomyFieldValueCollection(string value)
	{
		ClientRuntimeContext context = base.Context;
		return new TaxonomyFieldValueCollection(context, new ObjectPathMethod(context, base.Path, "GetFieldValueAsTaxonomyFieldValueCollection", new object[1] { value }));
	}

	[Remote]
	public void SetFieldValueByTerm(ListItem item, Term term, int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetFieldValueByTerm", new object[3] { item, term, lcid });
		context.AddQuery(query);
	}

	[Remote]
	public void SetFieldValueByTermCollection(ListItem item, TermCollection terms, int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetFieldValueByTermCollection", new object[3] { item, terms, lcid });
		context.AddQuery(query);
	}

	[Remote]
	public void SetFieldValueByCollection(ListItem item, Collection<Term> terms, int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetFieldValueByCollection", new object[3] { item, terms, lcid });
		context.AddQuery(query);
	}

	[Remote]
	public void SetFieldValueByValue(ListItem item, TaxonomyFieldValue taxValue)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetFieldValueByValue", new object[2] { item, taxValue });
		context.AddQuery(query);
	}

	[Remote]
	public void SetFieldValueByValueCollection(ListItem item, TaxonomyFieldValueCollection taxValueCollection)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetFieldValueByValueCollection", new object[2] { item, taxValueCollection });
		context.AddQuery(query);
	}

	[Remote]
	public virtual ClientResult<string> GetFieldValueAsHtml(object value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFieldValueAsHtml", new object[1] { value });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<string> GetValidatedString(object value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetValidatedString", new object[1] { value });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
