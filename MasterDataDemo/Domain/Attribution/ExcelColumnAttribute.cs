using System;

namespace MasterDataDemo.Domain.Attribution
{
    [AttributeUsage(AttributeTargets.Property)]
    public class ExcelColumnAttribute : Attribute
    {
        public string name  { get; }
        public bool IsRequired { get; }

        public ExcelColumnAttribute(string name, bool isRequired = false)
        {
            this.name = name;
            this.IsRequired = isRequired;
        }
    }
}
