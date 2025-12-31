using System.Collections.Generic;

namespace Microsoft.SharePoint.Taxonomy.WebServices;

public class DisambiguationInstanceReturnObject
{
	private string id;

	private string defaultLabel;

	private List<string> termsetAndPaths;

	private string description;

	private string synonyms;

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Id
	{
		get
		{
			return id;
		}
		set
		{
			id = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string DefaultLabel
	{
		get
		{
			return defaultLabel;
		}
		set
		{
			defaultLabel = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.List`1" />
	/// .</returns>
	public List<string> TermsetAndPaths => termsetAndPaths;

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Description
	{
		get
		{
			return description;
		}
		set
		{
			description = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Synonyms
	{
		get
		{
			return synonyms;
		}
		set
		{
			synonyms = value;
		}
	}

	/// <summary>Applies term set and path values to a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.DisambiguationInstanceReturnObject" /> object.</summary>
	/// <param name="value"></param>
	public void ApplyTermsetAndPaths(List<string> value)
	{
		termsetAndPaths = value;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.DisambiguationInstanceReturnObject" /> object.</summary>
	public DisambiguationInstanceReturnObject()
	{
	}
}
