namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents the type of a <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object.</summary>
public enum MethodInstanceType
{
	/// <summary>A special method that returns instances of an entity. Finder methods are static methods. </summary>
	Finder = 1,
	/// <summary>A special method that returns a single entity instance. SpecificFinder methods are nonstatic methods and require the ID of an .entity instance. </summary>
	SpecificFinder,
	/// <summary>Returns a named collection of field values for an entity.</summary>
	ViewAccessor,
	/// <summary>Used to invoke in the back-end line-of-business (LOB) application that is not one of the methods described previously. </summary>
	GenericInvoker,
	/// <summary>Returns the list of IDs (unique keys) for each entity that should be searchable. This enables indexing of the entities whose IDs the IDEnumerator method returns. </summary>
	IdEnumerator,
	/// <summary>A special method that is optimized to return a single piece of data from the backend application.</summary>
	Scalar,
	/// <summary>A special method that returns the rights a user has on one or more entity instances. A right can be a single bit or a collection of bits. The rights, once determined, can be used by Business Data client applications via the Entity.CheckAccess method.</summary>
	AccessChecker
}
