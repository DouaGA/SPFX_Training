import * as React from 'react';
// @ts-ignore
import styles from './Dashboard.module.scss';
import { IDashboardProps, IDepartmentStat, IActivityLog } from './IDashboardProps';
import { getSP } from '../pnpConfig';
import { SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';

interface IDashboardState {
  totalEmployees: number;
  activeEmployees: number;
  inactiveEmployees: number;
  departmentStats: IDepartmentStat[];
  recentActivities: IActivityLog[];
  isLoading: boolean;
  error: string | undefined;
}

export default class Dashboard extends React.Component<IDashboardProps, IDashboardState> {
  private sp: SPFI;
  private listName: string;

  constructor(props: IDashboardProps) {
    super(props);
    
    this.state = {
      totalEmployees: 0,
      activeEmployees: 0,
      inactiveEmployees: 0,
      departmentStats: [],
      recentActivities: [],
      isLoading: true,
      error: undefined
    };

    this.sp = getSP();
    this.listName = this.props.listName || 'EmployeeSpfx';
  }

  public componentDidMount(): void {
    void this.loadDashboardData();
  }

  private loadDashboardData = async (): Promise<void> => {
    this.setState({ isLoading: true, error: undefined });
    try {
      console.log("Chargement des données pour la liste:", this.listName);
      
      const items = await this.sp.web.lists.getByTitle(this.listName)
        .items.select("Id", "Title", "Departments", "Experience", "IsActive", "Created")();
      
      console.log("Données chargées:", items.length, "employés");
      
      const employees = items.map(item => ({
        ID: item.Id,
        Title: item.Title,
        Departments: item.Departments,
        Experience: item.Experience,
        IsActive: item.IsActive,
        Created: item.Created
      }));

      // STATISTIQUES
      const totalEmployees = employees.length;
      const activeEmployees = employees.filter(e => e.IsActive).length;
      const inactiveEmployees = totalEmployees - activeEmployees;

      // STATS PAR DÉPARTEMENT
      const deptMap = new Map<string, { total: number; active: number }>();
      
      employees.forEach((emp) => {
        if (!deptMap.has(emp.Departments)) {
          deptMap.set(emp.Departments, { total: 0, active: 0 });
        }
        const dept = deptMap.get(emp.Departments);
        if (dept) {
          dept.total++;
          if (emp.IsActive) dept.active++;
        }
      });

      const departmentStats: IDepartmentStat[] = [];
      let index = 0;
      deptMap.forEach((stats, name) => {
        departmentStats.push({
          name,
          count: stats.total,
          activeCount: stats.active,
          percentage: totalEmployees > 0 ? Math.round((stats.total / totalEmployees) * 100) : 0,
          color: `hsl(${index * 45 % 360}, 70%, 60%)`
        });
        index++;
      });
      
      departmentStats.sort((a, b) => b.count - a.count);

      // ACTIVITÉS RÉCENTES
      const recentActivities: IActivityLog[] = employees
        .sort((a, b) => new Date(b.Created).getTime() - new Date(a.Created).getTime())
        .slice(0, 5)
        .map(emp => ({
          id: emp.ID,
          action: 'add' as const,
          employeeName: emp.Title,
          department: emp.Departments,
          timestamp: new Date(emp.Created)
        }));

      this.setState({
        totalEmployees,
        activeEmployees,
        inactiveEmployees,
        departmentStats,
        recentActivities,
        isLoading: false
      });

    } catch (error) {
      console.error("Erreur Dashboard:", error);
      this.setState({
        error: `Erreur: ${error instanceof Error ? error.message : 'Erreur inconnue'}`,
        isLoading: false
      });
    }
  }

  public render(): React.ReactElement<IDashboardProps> {
    const { 
      totalEmployees, 
      activeEmployees, 
      inactiveEmployees, 
      departmentStats, 
      recentActivities,
      isLoading, 
      error 
    } = this.state;

    const activePercentage = totalEmployees > 0 ? Math.round((activeEmployees / totalEmployees) * 100) : 0;

    if (isLoading) {
      return (
        <div className={styles.dashboard}>
          <div className={styles.loadingContainer}>
            <div className={styles.spinner}></div>
            <p>Chargement du dashboard...</p>
          </div>
        </div>
      );
    }

    return (
      <div className={styles.dashboard}>
        <div className={styles.container}>
          
          {/* HEADER */}
          <div className={styles.header}>
            <div className={styles.titleSection}>
              <h1>📊 Dashboard - {this.listName}</h1>
              <p className={styles.subtitle}>
                {totalEmployees} employés • {activeEmployees} actifs • {departmentStats.length} départements
              </p>
            </div>
            <div className={styles.dateBox}>
              <div className={styles.dateDay}>
                {new Date().toLocaleDateString('fr-FR', { day: 'numeric', month: 'long', year: 'numeric' })}
              </div>
              <div className={styles.dateTime}>
                {new Date().toLocaleTimeString('fr-FR')}
              </div>
            </div>
          </div>

          {/* ERROR */}
          {error && (
            <div className={styles.errorAlert}>
              <span>⚠️</span>
              <strong>{error}</strong>
            </div>
          )}

          {/* KPI CARDS */}
          <div className={styles.kpiGrid}>
            <div className={`${styles.kpiCard} ${styles.totalCard}`}>
              <div className={styles.kpiIcon}>👥</div>
              <div className={styles.kpiContent}>
                <span className={styles.kpiValue}>{totalEmployees}</span>
                <span className={styles.kpiLabel}>Total Employés</span>
              </div>
            </div>

            <div className={`${styles.kpiCard} ${styles.activeCard}`}>
              <div className={styles.kpiIcon}>✅</div>
              <div className={styles.kpiContent}>
                <span className={styles.kpiValue}>{activeEmployees}</span>
                <span className={styles.kpiLabel}>Employés Actifs</span>
              </div>
              <div className={styles.kpiTrend}>
                <span className={styles.trendUp}>{activePercentage}%</span>
              </div>
            </div>

            <div className={`${styles.kpiCard} ${styles.inactiveCard}`}>
              <div className={styles.kpiIcon}>⭕</div>
              <div className={styles.kpiContent}>
                <span className={styles.kpiValue}>{inactiveEmployees}</span>
                <span className={styles.kpiLabel}>Employés Inactifs</span>
              </div>
            </div>

            <div className={`${styles.kpiCard} ${styles.deptCard}`}>
              <div className={styles.kpiIcon}>🏢</div>
              <div className={styles.kpiContent}>
                <span className={styles.kpiValue}>{departmentStats.length}</span>
                <span className={styles.kpiLabel}>Départements</span>
              </div>
            </div>
          </div>

          {/* DÉPARTEMENTS */}
          <div className={styles.departmentSection}>
            <div className={styles.sectionHeader}>
              <h2>🏢 Répartition par Département</h2>
              <div className={styles.totalBadge}>
                {totalEmployees} employés
              </div>
            </div>

            <div className={styles.departmentGrid}>
              {departmentStats.map((dept, index) => (
                <div key={index} className={styles.departmentCard}>
                  <div className={styles.departmentHeader}>
                    <div className={styles.departmentColor} style={{ background: dept.color }}></div>
                    <span className={styles.departmentName}>{dept.name}</span>
                    <span className={styles.departmentCount}>{dept.count}</span>
                  </div>
                  <div className={styles.progressContainer}>
                    <div className={styles.progressBar}>
                      <div 
                        className={styles.progressFill} 
                        style={{ width: `${dept.percentage}%`, background: dept.color }}
                      ></div>
                    </div>
                    <div className={styles.progressStats}>
                      <span>👥 {dept.count} total</span>
                      <span>✅ {dept.activeCount} actifs</span>
                      <span>📊 {dept.percentage}%</span>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>

          {/* ACTIVITÉS RÉCENTES */}
          <div className={styles.activitySection}>
            <div className={styles.sectionHeader}>
              <h2>⏱️ Activités Récentes</h2>
              <button className={styles.refreshButton} onClick={() => this.loadDashboardData()}>
                ⟳ Actualiser
              </button>
            </div>

            <div className={styles.activityFeed}>
              {recentActivities.length > 0 ? (
                recentActivities.map((activity, index) => (
                  <div key={index} className={styles.activityItem}>
                    <div className={`${styles.activityIcon} ${styles.add}`}>
                      ➕
                    </div>
                    <div className={styles.activityContent}>
                      <div className={styles.activityMessage}>
                        <strong>{activity.employeeName}</strong> • {activity.department}
                      </div>
                      <div className={styles.activityTime}>
                        Nouvel employé ajouté • {activity.timestamp.toLocaleDateString('fr-FR')}
                      </div>
                    </div>
                  </div>
                ))
              ) : (
                <div className={styles.noActivity}>
                  <span>📭</span>
                  <p>Aucune activité récente</p>
                </div>
              )}
            </div>
          </div>

          {/* RÉSUMÉ */}
          <div className={styles.summaryGrid}>
            <div className={styles.summaryCard}>
              <div className={styles.summaryIcon}>📈</div>
              <div className={styles.summaryContent}>
                <h4>Taux d'activité</h4>
                <div className={styles.summaryValue}>{activePercentage}%</div>
                <div className={styles.summaryProgress}>
                  <div className={styles.summaryProgressFill} style={{ width: `${activePercentage}%` }}></div>
                </div>
              </div>
            </div>

            <div className={styles.summaryCard}>
              <div className={styles.summaryIcon}>🎯</div>
              <div className={styles.summaryContent}>
                <h4>Département principal</h4>
                <div className={styles.summaryValue}>
                  {departmentStats[0]?.name || 'N/A'}
                </div>
                <div className={styles.summarySubtext}>
                  {departmentStats[0]?.count || 0} employés
                </div>
              </div>
            </div>

            <div className={styles.summaryCard}>
              <div className={styles.summaryIcon}>⚖️</div>
              <div className={styles.summaryContent}>
                <h4>Moyenne par dépt</h4>
                <div className={styles.summaryValue}>
                  {departmentStats.length > 0 ? Math.round(totalEmployees / departmentStats.length) : 0}
                </div>
                <div className={styles.summarySubtext}>
                  employés par département
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    );
  }
}