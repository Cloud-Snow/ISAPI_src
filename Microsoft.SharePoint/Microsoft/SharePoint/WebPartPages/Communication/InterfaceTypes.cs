using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Provides a set of constant fields for specifying the interface type of a Web Part connection interface.</summary>
[Obsolete("Use ConnectionProvider or ConnectionConsumer attribute to create ConnectionPoint instead.")]
public sealed class InterfaceTypes
{
	/// <summary>Represents the interface type of the IRowConsumer Web Part connection interface. This field is constant.</summary>
	public const string IRowConsumer = "IRowConsumer";

	/// <summary>Represents the interface type of the IRowProvider Web Part connection interface. This field is constant.</summary>
	public const string IRowProvider = "IRowProvider";

	/// <summary>Represents the interface type of the ICellConsumer Web Part connection interface. This field is constant.</summary>
	public const string ICellConsumer = "ICellConsumer";

	/// <summary>Represents the interface type of the ICellProvider Web Part connection interface. This field is constant.</summary>
	public const string ICellProvider = "ICellProvider";

	/// <summary>Represents the interface type of the IFilterConsumer Web Part connection interface. This field is constant.</summary>
	public const string IFilterConsumer = "IFilterConsumer";

	/// <summary>Represents the interface type of the IFilterProvider Web Part connection interface. This field is constant.</summary>
	public const string IFilterProvider = "IFilterProvider";

	/// <summary>Represents the interface type of the IListConsumer Web Part connection interface. This field is constant.</summary>
	public const string IListConsumer = "IListConsumer";

	/// <summary>Represents the interface type of the IListProvider Web Part connection interface. This field is constant.</summary>
	public const string IListProvider = "IListProvider";

	/// <summary>Represents the interface type of the IParametersInConsumer Web Part connection interface. This field is constant.</summary>
	public const string IParametersInConsumer = "IParametersInConsumer";

	/// <summary>Represents the interface type of the IParametersInProvider Web Part connection interface. This field is constant.</summary>
	public const string IParametersInProvider = "IParametersInProvider";

	/// <summary>Represents the interface type of the IParametersOutConsumer Web Part connection interface. This field is constant.</summary>
	public const string IParametersOutConsumer = "IParametersOutConsumer";

	/// <summary>Represents the interface type of the IParametersOutProvider Web Part connection interface. This field is constant.</summary>
	public const string IParametersOutProvider = "IParametersOutProvider";

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.InterfaceTypes" /> class.</summary>
	public InterfaceTypes()
	{
	}
}
