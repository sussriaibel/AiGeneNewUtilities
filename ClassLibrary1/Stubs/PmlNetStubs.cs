using System;

// Minimal stubs for Aveva.Core.PMLNet types used by project when vendor assemblies are not present.
// Included only when IncludeMicrostation property is not set (see csproj conditional).
namespace Aveva.Core.PMLNet
{
    [AttributeUsage(AttributeTargets.Method | AttributeTargets.Class | AttributeTargets.Assembly, AllowMultiple = false)]
    public class PMLNetCallableAttribute : Attribute
    {
        public PMLNetCallableAttribute() { }
    }

    // No placeholder marker type: only the attribute is required for compilation stubs.
}
