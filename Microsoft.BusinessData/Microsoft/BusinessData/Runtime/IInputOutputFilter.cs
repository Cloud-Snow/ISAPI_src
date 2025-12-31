namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents a filter that has both an input value and an output value.</summary>
public interface IInputOutputFilter : IUserInputFilter, IOutputFilter, IFilter
{
}
