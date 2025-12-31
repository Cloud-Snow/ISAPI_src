using System;
using System.IO;
using System.ServiceModel;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Represents a core Windows Communication Foundation (WCF) Web service running in Microsoft SharePoint Foundation 2010 at the site level. </summary>
[ServiceContract]
[XmlSerializerFormat]
public interface IRemoteExecutionService
{
	/// <summary>Executes the specified MethodInstance object in the Business Data Catalog metadata.</summary>
	/// <returns>A stream that contains the results of the execution. The shape of the stream depends on the specific shim that executed the method.</returns>
	/// <param name="dataClassNamespace">Namespace of the DataClass object that contains the MethodInstance to execute.</param>
	/// <param name="dataClassName">Name of the DataClass object that contains the MethodInstance to execute.</param>
	/// <param name="dataClassVersion">The version of the DataClass object that contains the MethodInstance to execute.</param>
	/// <param name="lobSystemInstanceName">The name of the LobSystemInstance object against which the MethodInstance is executed.</param>
	/// <param name="methodInstanceName">The name of the MethodInstance to execute.</param>
	/// <param name="callerLcid">The locale ID of the caller. The implementation of this interface should use this value to send error messages in the language corresponding to the given locale ID.
	/// </param>
	/// <param name="serializedOverrideArgs">The arguments of the method in XML serialized format based on the metadata.</param>
	[FaultContract(typeof(ArgumentException))]
	[FaultContract(typeof(ArgumentNullException))]
	[FaultContract(typeof(ArgumentOutOfRangeException))]
	[FaultContract(typeof(BdcSerializedExceptionState))]
	[FaultContract(typeof(InvalidOperationException))]
	[OperationContract]
	Stream ExecuteBdcMethod(string dataClassNamespace, string dataClassName, string dataClassVersion, string lobSystemInstanceName, string methodInstanceName, int callerLcid, string[] serializedOverrideArgs);
}
