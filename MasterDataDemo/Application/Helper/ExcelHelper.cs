using MasterDataDemo.Domain.Attribution;

namespace MasterDataDemo.Application.Helper
{
    public static class ExcelHelper
    {
        public static Dictionary<string, string> GetMappingFromAttributes<T>()
        {
            var mapping = new Dictionary<string, string>();
            var properties = typeof(T).GetProperties();

            foreach (var prop in properties)
            {
                var attr = prop.GetCustomAttributes(typeof(ExcelColumnAttribute), true)
                               .FirstOrDefault() as ExcelColumnAttribute;

                if (attr != null)
                {
                    mapping.Add(attr.name, prop.Name);
                }
            }
            return mapping;
        }
    }
}
