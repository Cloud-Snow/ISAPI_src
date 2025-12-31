namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Stores workflow field names and their values as name and value pairs.</summary>
public class WorkflowDataField
{
	private string _name;

	private string _type;

	/// <summary>Stores the name of the workflow field variable.</summary>
	/// <returns>The name of the workflow field.</returns>
	public string Name
	{
		get
		{
			return _name;
		}
		set
		{
			_name = value;
		}
	}

	/// <summary>The .NET data type that is associated with a workflow field.</summary>
	/// <returns>A string that represents a .NET data type.</returns>
	public string Type
	{
		get
		{
			return _type;
		}
		set
		{
			_type = value;
		}
	}

	/// <summary>Initializes a new instance of the WorkflowDataField class</summary>
	public WorkflowDataField()
	{
	}

	/// <summary>Initializes a new instance of the WorkflowDataField class.</summary>
	/// <param name="name">The name of the workflow data field.</param>
	/// <param name="type">The type of workflow data field.</param>
	public WorkflowDataField(string name, string type)
	{
		Name = name;
		Type = type;
	}
}
