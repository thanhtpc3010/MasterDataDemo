namespace MasterDataDemo.Domain
{
    public class Port
    {
        public int Id { get; set; }
        public string PortCode { get; set; } required
        public string PortName { get; set; } required
        public string Nation { get; set; }
        public bool? IsActive { get; set; }
        public DateTime OpenDay {  get; set; }
    }
}
