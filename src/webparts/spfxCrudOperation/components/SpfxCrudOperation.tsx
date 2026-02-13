import * as React from 'react';
import type { ISpfxCrudOperationProps } from './ISpfxCrudOperationProps';
import { getsp } from '../pnpConfig';
import { SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';

interface IEmployee {
    ID?: number;
    Title: string;
    Departments: string;  // CHANGÉ: Department -> Departments
    Experience: string;
    IsActive: boolean;
}

interface ISpfxCrudOperationState {
    employees: IEmployee[];
    currentEmployee: IEmployee | null;
    title: string;
    departments: string;  // CHANGÉ: department -> departments
    experience: string;
    isActive: boolean;
    isLoading: boolean;
    error: string | null;
}

export default class SpfxCrudOperation extends React.Component<ISpfxCrudOperationProps, ISpfxCrudOperationState> {
    private sp: SPFI;
    private listName: string;

    constructor(props: ISpfxCrudOperationProps) {
        super(props);
        
        this.state = {
            employees: [],
            currentEmployee: null,
            title: '',
            departments: '',  // CHANGÉ
            experience: '',
            isActive: false,  // CHANGÉ: true -> false
            isLoading: false,
            error: null
        };

        this.sp = getsp();
        this.listName = 'EmployeeSpfx';  // CORRIGÉ: Nom exact de votre liste !
    }

    public componentDidMount(): void {
        this.loadEmployees().catch((error) => console.error(error));
    }

    private loadEmployees = async (): Promise<void> => {
        this.setState({ isLoading: true, error: null });
        try {
            const items = await this.sp.web.lists.getByTitle(this.listName)  // CORRIGÉ: utilise this.listName
                .items.select("Id", "Title", "Departments", "Experience", "IsActive")();  // CHANGÉ: Department -> Departments
            
            const employees: IEmployee[] = items.map(item => ({
                ID: item.Id,
                Title: item.Title,
                Departments: item.Departments,  // CHANGÉ
                Experience: item.Experience,
                IsActive: item.IsActive
            }));
            
            this.setState({ employees, isLoading: false });
        } catch (error) {
            this.setState({ 
                error: `Error loading employees: ${error instanceof Error ? error.message : 'Unknown error'}`,
                isLoading: false 
            });
        }
    }

    private addEmployee = async (): Promise<void> => {
        if (!this.state.title.trim() || !this.state.departments.trim()) {  // CHANGÉ
            alert('Please enter both name and department');
            return;
        }

        this.setState({ isLoading: true, error: null });
        try {
            const employeeData = {
                Title: this.state.title,
                Departments: this.state.departments,  // CHANGÉ
                Experience: this.state.experience || '0',
                IsActive: this.state.isActive
            };

            await this.sp.web.lists.getByTitle(this.listName).items.add(employeeData);
            
            this.setState({ 
                title: '', 
                departments: '',  // CHANGÉ
                experience: '', 
                isActive: false,  // CHANGÉ
                isLoading: false 
            });
            
            this.loadEmployees();
            alert('Employee added successfully!');
        } catch (error) {
            this.setState({ 
                error: `Error adding employee: ${error instanceof Error ? error.message : 'Unknown error'}`,
                isLoading: false 
            });
        }
    }

    private updateEmployee = async (): Promise<void> => {
        if (!this.state.currentEmployee || !this.state.title.trim() || !this.state.departments.trim()) {  // CHANGÉ
            alert('Please select an employee and fill all fields');
            return;
        }

        this.setState({ isLoading: true, error: null });
        try {
            const employeeData = {
                Title: this.state.title,
                Departments: this.state.departments,  // CHANGÉ
                Experience: this.state.experience || '0',
                IsActive: this.state.isActive
            };

            await this.sp.web.lists.getByTitle(this.listName)
                .items.getById(this.state.currentEmployee.ID!)
                .update(employeeData);
            
            this.setState({ 
                title: '', 
                departments: '',  // CHANGÉ
                experience: '', 
                isActive: false,  // CHANGÉ
                currentEmployee: null,
                isLoading: false 
            });
            
            this.loadEmployees();
            alert('Employee updated successfully!');
        } catch (error) {
            this.setState({ 
                error: `Error updating employee: ${error instanceof Error ? error.message : 'Unknown error'}`,
                isLoading: false 
            });
        }
    }

    private deleteEmployee = async (id: number): Promise<void> => {
        if (!window.confirm('Are you sure you want to delete this employee?')) {
            return;
        }

        this.setState({ isLoading: true, error: null });
        try {
            await this.sp.web.lists.getByTitle(this.listName).items.getById(id).delete();
            this.setState({ isLoading: false });
            this.loadEmployees();
            alert('Employee deleted successfully!');
        } catch (error) {
            this.setState({ 
                error: `Error deleting employee: ${error instanceof Error ? error.message : 'Unknown error'}`,
                isLoading: false 
            });
        }
    }

    private selectEmployee = (employee: IEmployee): void => {
        this.setState({
            currentEmployee: employee,
            title: employee.Title,
            departments: employee.Departments,  // CHANGÉ
            experience: employee.Experience || '',
            isActive: employee.IsActive
        });
    }

    private cancelEdit = (): void => {
        this.setState({
            currentEmployee: null,
            title: '',
            departments: '',  // CHANGÉ
            experience: '',
            isActive: false  // CHANGÉ
        });
    }

    public render(): React.ReactElement<ISpfxCrudOperationProps> {
        const { 
            employees, 
            currentEmployee, 
            title, 
            departments,  // CHANGÉ
            experience, 
            isActive, 
            isLoading, 
            error 
        } = this.state;

        return (
            <div style={{ padding: '20px', fontFamily: 'Segoe UI, Tahoma, Geneva, Verdana, sans-serif' }}>
                <h1 style={{ color: '#0078d4', borderBottom: '2px solid #0078d4', paddingBottom: '10px' }}>
                    SPFx CRUD Operations - EmployeeSpfx
                </h1>
                
                {error && (
                    <div style={{ color: 'red', padding: '10px', margin: '10px 0', backgroundColor: '#ffeeee' }}>
                        <strong>Error:</strong> {error}
                    </div>
                )}

                {/* Employee Form */}
                <div style={{ padding: '20px', margin: '20px 0', backgroundColor: '#f5f5f5', borderRadius: '5px' }}>
                    <h3>{currentEmployee ? 'Edit Employee' : 'Add New Employee'}</h3>
                    
                    <div style={{ marginBottom: '10px' }}>
                        <input
                            type="text"
                            placeholder="Employee Name *"
                            value={title}
                            onChange={(e) => this.setState({ title: e.target.value })}
                            disabled={isLoading}
                            style={{ width: '100%', padding: '8px', marginBottom: '10px' }}
                        />
                        
                        <input
                            type="text"
                            placeholder="Department *"
                            value={departments}  // CHANGÉ
                            onChange={(e) => this.setState({ departments: e.target.value })}  // CHANGÉ
                            disabled={isLoading}
                            style={{ width: '100%', padding: '8px', marginBottom: '10px' }}
                        />
                        
                        <input
                            type="text"
                            placeholder="Experience (Years)"
                            value={experience}
                            onChange={(e) => this.setState({ experience: e.target.value })}
                            disabled={isLoading}
                            style={{ width: '100%', padding: '8px', marginBottom: '10px' }}
                        />
                        
                        <label style={{ display: 'block', marginBottom: '10px' }}>
                            <input
                                type="checkbox"
                                checked={isActive}
                                onChange={(e) => this.setState({ isActive: e.target.checked })}
                                disabled={isLoading}
                            />
                            {' '}Active Employee
                        </label>
                    </div>

                    <div>
                        {currentEmployee ? (
                            <>
                                <button 
                                    onClick={this.updateEmployee} 
                                    disabled={isLoading || !title.trim() || !departments.trim()}  // CHANGÉ
                                    style={{ padding: '8px 16px', marginRight: '10px' }}
                                >
                                    {isLoading ? 'Updating...' : 'Update Employee'}
                                </button>
                                <button 
                                    onClick={this.cancelEdit} 
                                    disabled={isLoading}
                                    style={{ padding: '8px 16px' }}
                                >
                                    Cancel
                                </button>
                            </>
                        ) : (
                            <button 
                                onClick={this.addEmployee} 
                                disabled={isLoading || !title.trim() || !departments.trim()}  // CHANGÉ
                                style={{ padding: '8px 16px' }}
                            >
                                {isLoading ? 'Adding...' : 'Add Employee'}
                            </button>
                        )}
                    </div>
                </div>

                {/* Employees List */}
                <div>
                    <h3>Employee List</h3>
                    
                    {isLoading && employees.length === 0 ? (
                        <p>Loading employees...</p>
                    ) : employees.length === 0 ? (
                        <p>No employees found. Add your first employee above.</p>
                    ) : (
                        <table style={{ width: '100%', borderCollapse: 'collapse' }}>
                            <thead>
                                <tr style={{ backgroundColor: '#0078d4', color: 'white' }}>
                                    <th style={{ padding: '12px', textAlign: 'left' }}>ID</th>
                                    <th style={{ padding: '12px', textAlign: 'left' }}>Name</th>
                                    <th style={{ padding: '12px', textAlign: 'left' }}>Department</th>
                                    <th style={{ padding: '12px', textAlign: 'left' }}>Experience</th>
                                    <th style={{ padding: '12px', textAlign: 'left' }}>Status</th>
                                    <th style={{ padding: '12px', textAlign: 'left' }}>Actions</th>
                                </tr>
                            </thead>
                            <tbody>
                                {employees.map((employee) => (
                                    <tr 
                                        key={employee.ID} 
                                        style={{ 
                                            borderBottom: '1px solid #ddd',
                                            backgroundColor: currentEmployee?.ID === employee.ID ? '#e6f3ff' : 'transparent'
                                        }}
                                    >
                                        <td style={{ padding: '12px' }}>{employee.ID}</td>
                                        <td style={{ padding: '12px' }}>{employee.Title}</td>
                                        <td style={{ padding: '12px' }}>{employee.Departments}</td>  {/* CHANGÉ */}
                                        <td style={{ padding: '12px' }}>{employee.Experience || '-'}</td>
                                        <td style={{ padding: '12px' }}>
                                            <span style={{ 
                                                padding: '4px 8px', 
                                                backgroundColor: employee.IsActive ? '#4caf50' : '#f44336',
                                                color: 'white',
                                                borderRadius: '4px'
                                            }}>
                                                {employee.IsActive ? 'Active' : 'Inactive'}
                                            </span>
                                        </td>
                                        <td style={{ padding: '12px' }}>
                                            <button 
                                                onClick={() => this.selectEmployee(employee)}
                                                disabled={isLoading}
                                                style={{ 
                                                    padding: '6px 12px', 
                                                    marginRight: '8px',
                                                    backgroundColor: '#0078d4',
                                                    color: 'white',
                                                    border: 'none',
                                                    borderRadius: '4px',
                                                    cursor: 'pointer'
                                                }}
                                            >
                                                Edit
                                            </button>
                                            <button 
                                                onClick={() => this.deleteEmployee(employee.ID!)}
                                                disabled={isLoading}
                                                style={{ 
                                                    padding: '6px 12px',
                                                    backgroundColor: '#dc3545',
                                                    color: 'white',
                                                    border: 'none',
                                                    borderRadius: '4px',
                                                    cursor: 'pointer'
                                                }}
                                            >
                                                Delete
                                            </button>
                                        </td>
                                    </tr>
                                ))}
                            </tbody>
                        </table>
                    )}
                </div>

                <p style={{ marginTop: '20px', color: '#666' }}>
                    This web part is configured to use list: <strong>{this.listName}</strong>
                </p>
            </div>
        );
    }
}