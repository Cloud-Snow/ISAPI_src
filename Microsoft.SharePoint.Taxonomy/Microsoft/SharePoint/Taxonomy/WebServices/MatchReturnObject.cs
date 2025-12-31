using System.Collections.Generic;

namespace Microsoft.SharePoint.Taxonomy.WebServices;

public class MatchReturnObject
{
	private bool isAmbiguous;

	private List<DisambiguationInstanceReturnObject> disambiguationData;

	private string id;

	private string defaultLabel;

	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.List`1" />
	/// .</returns>
	public List<DisambiguationInstanceReturnObject> DisambiguationData => disambiguationData;

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool IsAmbiguous
	{
		get
		{
			return isAmbiguous;
		}
		set
		{
			isAmbiguous = value;
		}
	}

	/// <summary>The ID of a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.MatchReturnObject" /> object.</summary>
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

	/// <param name="value"></param>
	public void ApplyDisambiguationData(List<DisambiguationInstanceReturnObject> value)
	{
		disambiguationData = value;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.MatchReturnObject" /> object.</summary>
	public MatchReturnObject()
	{
	}
}
