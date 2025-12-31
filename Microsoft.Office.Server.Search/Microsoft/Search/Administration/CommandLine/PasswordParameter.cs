namespace Microsoft.Search.Administration.CommandLine;

internal class PasswordParameter : Microsoft.Search.Administration.CommandLine.Parameter
{
	private Microsoft.Search.Administration.CommandLine.AccountParameter dependentParameter;

	internal override bool IsMissing
	{
		get
		{
			if (dependentParameter != null && !dependentParameter.NeedPassword)
			{
				m_Fields[0].Required = false;
			}
			return base.IsMissing;
		}
	}

	internal PasswordParameter(Microsoft.Search.Administration.CommandLine.AccountParameter dependentParameter, string name)
		: base(name, new Microsoft.Search.Administration.CommandLine.Field(null, required: true), new Microsoft.Search.Administration.CommandLine.NonEmptyValidator())
	{
		this.dependentParameter = dependentParameter;
	}
}
