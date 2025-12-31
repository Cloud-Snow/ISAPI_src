using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.RefinementUtilities;

[DataContract]
internal class RefinementConfiguration
{
	[DataMember(Name = "refinerConfigurations")]
	public Microsoft.Office.Server.Search.RefinementUtilities.RefinerConfiguration[] refinerConfigurations;

	public RefinementConfiguration(Microsoft.Office.Server.Search.RefinementUtilities.RefinerConfiguration[] refinerConfigurations)
	{
		this.refinerConfigurations = refinerConfigurations;
	}

	public RefinementConfiguration()
		: this(new Microsoft.Office.Server.Search.RefinementUtilities.RefinerConfiguration[0])
	{
	}
}
