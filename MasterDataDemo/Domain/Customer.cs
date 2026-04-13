namespace MasterDataDemo.Domain
{
    public class Customer
    {
        public int Id { get; set; }
        public string CustomerCode { get; set; } 
        public string CustomerName { get; set; } 

        public string Nation { get; set; }
        public string Email { get; set; }

        public decimal CreditLimit { get; set; }
    }
}
