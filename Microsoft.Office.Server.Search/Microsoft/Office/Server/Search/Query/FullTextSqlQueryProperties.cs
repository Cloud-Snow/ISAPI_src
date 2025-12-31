using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents the properties for a search query using the Search SQL syntax.</summary>
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
public sealed class FullTextSqlQueryProperties : QueryProperties
{
	internal override int QueryTextMaxLength => 4096;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.FullTextSqlQueryProperties" /> class.</summary>
	public FullTextSqlQueryProperties()
	{
	}

	internal override PropertyBag BuildBag()
	{
		return new PropertyBag<FullTextSqlQueryProperties>(this);
	}

	public override object Clone()
	{
		FullTextSqlQueryProperties fullTextSqlQueryProperties = new FullTextSqlQueryProperties();
		InternalClone(fullTextSqlQueryProperties);
		return fullTextSqlQueryProperties;
	}
}
