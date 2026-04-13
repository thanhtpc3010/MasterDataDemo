using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace MasterDataDemo.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class Update : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropPrimaryKey(
                name: "PK_Ports",
                table: "Ports");

            migrationBuilder.RenameColumn(
                name: "PortId",
                table: "Ports",
                newName: "PortCode");

            migrationBuilder.RenameIndex(
                name: "IX_Ports_PortId",
                table: "Ports",
                newName: "IX_Ports_PortCode");

            migrationBuilder.RenameColumn(
                name: "CustomerId",
                table: "Customers",
                newName: "CustomerCode");

            migrationBuilder.RenameIndex(
                name: "IX_Customers_CustomerId",
                table: "Customers",
                newName: "IX_Customers_CustomerCode");

            migrationBuilder.AddColumn<int>(
                name: "Id",
                table: "Ports",
                type: "int",
                nullable: false,
                defaultValue: 0)
                .Annotation("SqlServer:Identity", "1, 1");

            migrationBuilder.AddPrimaryKey(
                name: "PK_Ports",
                table: "Ports",
                column: "Id");
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropPrimaryKey(
                name: "PK_Ports",
                table: "Ports");

            migrationBuilder.DropColumn(
                name: "Id",
                table: "Ports");

            migrationBuilder.RenameColumn(
                name: "PortCode",
                table: "Ports",
                newName: "PortId");

            migrationBuilder.RenameIndex(
                name: "IX_Ports_PortCode",
                table: "Ports",
                newName: "IX_Ports_PortId");

            migrationBuilder.RenameColumn(
                name: "CustomerCode",
                table: "Customers",
                newName: "CustomerId");

            migrationBuilder.RenameIndex(
                name: "IX_Customers_CustomerCode",
                table: "Customers",
                newName: "IX_Customers_CustomerId");

            migrationBuilder.AddPrimaryKey(
                name: "PK_Ports",
                table: "Ports",
                column: "PortId");
        }
    }
}
