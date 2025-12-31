using System;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint;

[ClassInterface(ClassInterfaceType.None)]
[Guid("BDEADF24-C265-11d0-BCED-00A0C90AB50F")]
internal class SPManagedObjectFactory : ISPManagedObjectFactory
{
	public object GetObject(ManagedObjectType objType)
	{
		return objType switch
		{
			ManagedObjectType.FeatureManager => new SPFeatureManager(), 
			ManagedObjectType.ManagedCodeInterop => new SPManagedCodeInterop(), 
			ManagedObjectType.EventManager => new SPEventManager(), 
			ManagedObjectType.WorkflowAssociationIO => new Microsoft.SharePoint.Workflow.SPWorkflowAssociationIO(), 
			ManagedObjectType.SPPageParserNativeProvider => new SPPageParserNativeProvider(), 
			ManagedObjectType.CoordinatedStreamBufferFactory => new SPCoordinatedStreamBufferFactory(), 
			ManagedObjectType.SPSqlClient => new SPSqlClient(), 
			_ => throw new ArgumentException(), 
		};
	}
}
