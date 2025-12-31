using System.Collections.Generic;

namespace Microsoft.SharePoint.Taxonomy.WebServices;

public class SuggestionGroupReturnObject
{
	private string header;

	private bool isNewKeyword;

	private List<SuggestionReturnObject> suggestions;

	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.List`1" />
	/// .</returns>
	public List<SuggestionReturnObject> Suggestions => suggestions;

	public bool IsNewKeyword
	{
		get
		{
			return isNewKeyword;
		}
		set
		{
			isNewKeyword = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Header
	{
		get
		{
			return header;
		}
		set
		{
			header = value;
		}
	}

	/// <param name="value"></param>
	public void ApplySuggestions(List<SuggestionReturnObject> value)
	{
		suggestions = value;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.SuggestionGroupReturnObject" /> object.</summary>
	public SuggestionGroupReturnObject()
	{
	}
}
