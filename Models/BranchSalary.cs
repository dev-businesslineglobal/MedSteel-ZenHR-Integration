using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{





    public class BranchSalary
    {
        public object[] allowed_actions { get; set; }
        public Pagination pagination { get; set; }
        public DatumBR[] data { get; set; }
    }

    public class Pagination
    {
        public int current_page { get; set; }
        public int per_page { get; set; }
        public int total_entries { get; set; }
        public int total_pages { get; set; }
    }

    public class DatumBR
    {
        public int id { get; set; }
        public Employee employee { get; set; }
        public Professional_Datum professional_datum { get; set; }
        public Financial_Datum financial_datum { get; set; }
        public float days_worked { get; set; }
        public int month { get; set; }
        public int year { get; set; }
        public string from_date { get; set; }
        public string to_date { get; set; }
        public string status { get; set; }
        public object incomes_and_deductions { get; set; }
        public object company_contributions { get; set; }
        public object part_time_transactions { get; set; }
        public int professional_datum_id { get; set; }
        public object out_of_payroll { get; set; }
        public float absence { get; set; }
        public int financial_datum_id { get; set; }
        public string timeoff_balance { get; set; }
        public float overtime_duration { get; set; }
        public int salary_batch_id { get; set; }
        public string integration_request_status { get; set; }
        public string salary_differences { get; set; }
        public string total_income { get; set; }
        public string total_deductions { get; set; }
        public Deduction_Transactions[] deduction_transactions { get; set; }
        public object[] income_transactions { get; set; }
        public object[] extra_salary_payments { get; set; }
        public Absence_Details[] absence_details { get; set; }
        public Basic_Salary1 basic_salary { get; set; }
        public Ss_Salary1 ss_salary { get; set; }
        public Worth_Salary worth_salary { get; set; }
        public Total_Salary total_salary { get; set; }
        public Net_Income net_income { get; set; }
        public Net_Deduction net_deduction { get; set; }
        public Absence_Amount absence_amount { get; set; }
        public Part_Time_Salary part_time_salary { get; set; }
        public Total_In_Advanced_Social_Security total_in_advanced_social_security { get; set; }
        public Salary_Transactions[] salary_transactions { get; set; }
        public DateTime created_at { get; set; }
        public DateTime updated_at { get; set; }
    }

    public class Employee
    {
        public int id { get; set; }
        public int branch_id { get; set; }
        public string employment_number { get; set; }
        public string email { get; set; }
        public string username { get; set; }
        public User user { get; set; }
        public string birthdate { get; set; }
        public string hiring_date { get; set; }
        public string fixing_date { get; set; }
        public string termination_date { get; set; }
        public object _fixed { get; set; }
        public string gender { get; set; }
        public string marital_status { get; set; }
        public string mobile_number { get; set; }
        public string number { get; set; }
        public string ext_number { get; set; }
        public string personal_email { get; set; }
        public string religion { get; set; }
        public bool citizen { get; set; }
        public string labour_card { get; set; }
        public string end_of_contract { get; set; }
        public string mol_number { get; set; }
        public string resident_id { get; set; }
        public object labour_card_expiry { get; set; }
        public string passport_number { get; set; }
        public string passport_issue_date { get; set; }
        public string address { get; set; }
        public string contract_type { get; set; }
        public string contract_end_date { get; set; }
        public string[] nationalities { get; set; }
        public string national_id { get; set; }
        public bool active { get; set; }
        public string sponsor_id { get; set; }
        public string sponsor_name { get; set; }
        public object[] integration_maps { get; set; }
        public DateTime created_at { get; set; }
        public DateTime updated_at { get; set; }
        public string logo { get; set; }
    }

    public class User
    {
        public int id { get; set; }
        public Short_Name short_name { get; set; }
        public Name name { get; set; }
        public Picture picture { get; set; }
    }

    public class Short_Name
    {
        public string en { get; set; }
        public string ar { get; set; }
    }

    public class Name
    {
        public En en { get; set; }
        public Ar ar { get; set; }
    }

    public class En
    {
        public string last_name { get; set; }
        public string first_name { get; set; }
        public string third_name { get; set; }
        public string second_name { get; set; }
    }

    public class Ar
    {
        public string last_name { get; set; }
        public string first_name { get; set; }
        public string third_name { get; set; }
        public string second_name { get; set; }
    }

    public class Picture
    {
        public string url { get; set; }
    }

    public class Professional_Datum
    {
        public int id { get; set; }
        public int employee_id { get; set; }
        public string employment_number { get; set; }
        public bool outsourced { get; set; }
        public string effective_on { get; set; }
        public string expires_on { get; set; }
        public Position position { get; set; }
        public Department department { get; set; }

        public Segment segment { get; set; }
        public DateTime created_at { get; set; }
        public DateTime updated_at { get; set; }
    }

    public class Manager
    {
        public int id { get; set; }
        public string name { get; set; }
    }

    public class Position
    {
        public int? id { get; set; }
        public string name { get; set; }
    }

    public class Work_Location
    {
        public int id { get; set; }
        public string name { get; set; }
    }

    public class Department
    {
        public int? id { get; set; }
        public string name { get; set; }
    }

    public class Section
    {
        public int id { get; set; }
        public string name { get; set; }
    }

    public class Main_Project
    {
        public int id { get; set; }
        public string name { get; set; }
    }

    public class Work_Type
    {
        public int id { get; set; }
        public string name { get; set; }
    }

    public class Hierarchy_Group
    {
        public int id { get; set; }
        public string name { get; set; }
    }

    public class Division
    {
        public object id { get; set; }
        public object name { get; set; }
    }

    public class Business_Unit
    {
        public object id { get; set; }
        public object name { get; set; }
    }

    public class Segment
    {
        public int? id { get; set; }
        public string name { get; set; } 
    }

    public class Supervisor
    {
        public int? id { get; set; }
        public string name { get; set; }
    }

    public class Financial_Datum
    {
        public int id { get; set; }
        public Employee1 employee { get; set; }
        public object payment_method { get; set; }
        public bool resident { get; set; }
        public bool taxable { get; set; }
        public int salary_count { get; set; }
        public bool personal_exemption { get; set; }
        public bool family_exemption { get; set; }
        public Other_Exemption other_exemption { get; set; }
        public Basic_Salary basic_salary { get; set; }
        public Ss_Salary ss_salary { get; set; }
        public string ss_participation_date { get; set; }
        public string package_type { get; set; }
        public string status { get; set; }
        public string effective_on { get; set; }
        public string expires_on { get; set; }
        public string created_at { get; set; }
        public DateTime updated_at { get; set; }
        public Recurring_Transactions[] recurring_transactions { get; set; }
    }

    public class Employee1
    {
        public int id { get; set; }
    }

    public class Other_Exemption
    {
        public float amount { get; set; }
        public string currency { get; set; }
    }

    public class Basic_Salary
    {
        public float amount { get; set; }
        public string currency { get; set; }
    }

    public class Ss_Salary
    {
        public float amount { get; set; }
        public string currency { get; set; }
    }

    public class Recurring_Transactions
    {
        public int id { get; set; }
        public Amount amount { get; set; }
        public Financial_Transaction_Type financial_transaction_type { get; set; }
        public string start_date { get; set; }
        public object end_date { get; set; }
        public DateTime created_at { get; set; }
        public DateTime updated_at { get; set; }
    }

    public class Amount
    {
        public float amount { get; set; }
    }

    public class Financial_Transaction_Type
    {
        public int id { get; set; }
        public Name1 name { get; set; }
        public float amount { get; set; }
        public string payroll_status { get; set; }
        public bool is_fixed { get; set; }
        public bool one_time { get; set; }
        public string direction { get; set; }
        public object min { get; set; }
        public object max { get; set; }
        public bool ability_to_request { get; set; }
        public bool exempted { get; set; }
        public bool pro_rata { get; set; }
        public bool mandatory_notes { get; set; }
        public bool hiring_termination_pro_rata { get; set; }
        public bool include_in_fixed_income { get; set; }
        public bool included_in_ss { get; set; }
        public bool active { get; set; }
        public object gl_account_number { get; set; }
        public object clearance_account { get; set; }
        public object[] integration_maps { get; set; }
        public DateTime created_at { get; set; }
        public DateTime updated_at { get; set; }
    }

    public class Name1
    {
        public string ar { get; set; }
        public string en { get; set; }
    }

    public class Basic_Salary1
    {
        public float amount { get; set; }
        public string currency { get; set; }
        public string exchange_amount { get; set; }
    }

    public class Ss_Salary1
    {
        public float amount { get; set; }
        public string currency { get; set; }
        public string exchange_amount { get; set; }
    }

    public class Worth_Salary
    {
        public float amount { get; set; }
        public string currency { get; set; }
        public string exchange_amount { get; set; }
    }

    public class Total_Salary
    {
        public float amount { get; set; }
        public string currency { get; set; }
        public string exchange_amount { get; set; }
    }

    public class Net_Income
    {
        public float amount { get; set; }
        public string currency { get; set; }
        public string exchange_amount { get; set; }
    }

    public class Net_Deduction
    {
        public float amount { get; set; }
        public string currency { get; set; }
        public string exchange_amount { get; set; }
    }

    public class Absence_Amount
    {
        public float amount { get; set; }
        public string currency { get; set; }
        public string exchange_amount { get; set; }
    }

    public class Part_Time_Salary
    {
        public float amount { get; set; }
        public string currency { get; set; }
        public string exchange_amount { get; set; }
    }

    public class Total_In_Advanced_Social_Security
    {
        public float amount { get; set; }
        public string currency { get; set; }
        public string exchange_amount { get; set; }
    }

    public class Deduction_Transactions
    {
        public string name { get; set; }
        public string amount { get; set; }
        public string type { get; set; }
        public string link { get; set; }
    }

    public class Absence_Details
    {
        public int id { get; set; }
        public float days { get; set; }
        public string absence_type { get; set; }
        public string salaryable_type { get; set; }
        public int salaryable_id { get; set; }
        public string amount_currency { get; set; }
        public float amount { get; set; }
        public string exchange_amount { get; set; }
    }

    public class Salary_Transactions
    {
        public int id { get; set; }
        public Amount1 amount { get; set; }
        public Full_Amount full_amount { get; set; }
        public Deducted_Amount deducted_amount { get; set; }
        public Absence_Amount1 absence_amount { get; set; }
        public Unpaid_Amount unpaid_amount { get; set; }
        public Difference_Amount difference_amount { get; set; }
        public string transaction_type { get; set; }
        public string payroll_status { get; set; }
        public bool? exempted { get; set; }
        public object taxed { get; set; }
        public Reference_Object reference_object { get; set; }
        public int object_id { get; set; }
        public string object_type { get; set; }
        public Transaction transaction { get; set; }
        public object gl_identifier { get; set; }
        public object clearance_account { get; set; }
    }

    public class Amount1
    {
        public float fils { get; set; }
        public string currency { get; set; }
    }

    public class Full_Amount
    {
        public float fils { get; set; }
        public string currency { get; set; }
    }

    public class Deducted_Amount
    {
        public float fils { get; set; }
        public string currency { get; set; }
    }

    public class Absence_Amount1
    {
        public float fils { get; set; }
        public string currency { get; set; }
    }

    public class Unpaid_Amount
    {
        public float fils { get; set; }
        public string currency { get; set; }
    }

    public class Difference_Amount
    {
        public float fils { get; set; }
        public string currency { get; set; }
    }

    public class Reference_Object
    {
        public int id { get; set; }
        public string type { get; set; }
        public Name2 name { get; set; }
    }

    public class Name2
    {
        public string en { get; set; }
        public string ar { get; set; }
    }

    public class Transaction
    {
        public float? amount { get; set; }
        public object amount_currency { get; set; }
        public int id { get; set; }
        public object effective_date { get; set; }
        public object notes { get; set; }
        public object class_name { get; set; }
    }




}
