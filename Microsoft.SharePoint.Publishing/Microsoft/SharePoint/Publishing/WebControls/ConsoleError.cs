using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Describes a page error that resulted from authoring or editing operations.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ConsoleError
{
	private string message;

	private ConsoleNode providedActions;

	private bool alreadyEncoded;

	/// <summary>Message for the user, including a description or additional details about the error that occurred.</summary>
	/// <returns>A string that represents a message for the user.</returns>
	public string Message => message;

	/// <summary>Actions that should be displayed as part of this error message.</summary>
	/// <returns>A ConsoleNode that represents the list of actions to suggest to the user.</returns>
	public ConsoleNode Actions => providedActions;

	internal bool AlreadyEncoded
	{
		get
		{
			return alreadyEncoded;
		}
		set
		{
			alreadyEncoded = value;
		}
	}

	private ConsoleError()
	{
		message = string.Empty;
		providedActions = new ConsoleNode();
	}

	/// <summary>Returns an instance of the ConsoleError class with a text message set to a specified value.</summary>
	/// <param name="message">String that represents the text message to be conveyed to the user.</param>
	public ConsoleError(string message)
	{
		this.message = message;
		providedActions = new ConsoleNode();
	}

	/// <summary>Returns an instance of the ConsoleError class with a text message set to a specified value; includes suggested actions for the user to perform.</summary>
	/// <param name="message">String that represents the text message to be conveyed to the user.</param>
	/// <param name="actions">ConsoleNode for which each child ConsoleNode represents an action to be suggested to the user in context of the error.</param>
	public ConsoleError(string message, ConsoleNode actions)
	{
		this.message = message;
		providedActions = actions;
	}
}
