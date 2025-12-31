namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents the actions that are performed on a specified ConsoleNode object when it is added to an existing ConsoleNodeCollection.</summary>
public enum ConfigMenuOptions
{
	/// <summary>Adds a ConsoleNode to the current ConsoleNodeCollection without modifying any existing ConsoleNodes in the collection.</summary>
	Add,
	/// <summary>The ConsoleNode being added will replace another ConsoleNode in the current ConsoleNodeCollection which has a specified ID.</summary>
	Replace,
	/// <summary>The ConsoleNode being added modifies properties of another ConsoleNode in the current ConsoleNodeCollection that has a specified ID. Other properties remain unchanged unless they are specifically modified.</summary>
	Modify,
	/// <summary>Adds a ConsoleNode to the collection, which causes an existing ConsoleNode in the current ConsoleNodeCollection to be removed.</summary>
	Delete
}
