import * as React from 'react';
// @ts-ignore
import styles from './Notifications.module.scss';
import { INotificationsProps, INotification } from './INotificationsProps'; // CORRIGÉ
import { getSP } from '../pnpConfig'; // CORRIGÉ
import { SPFI } from '@pnp/sp'; // CORRIGÉ
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';

interface INotificationsState {
  notifications: INotification[];
  unreadCount: number;
  isLoading: boolean;
  error: string | undefined;
  showAll: boolean;
}

export default class Notifications extends React.Component<INotificationsProps, INotificationsState> {
  private sp: SPFI;
  private listName: string;
  private refreshInterval: number | undefined;

  constructor(props: INotificationsProps) {
    super(props);
    
    this.state = {
      notifications: [],
      unreadCount: 0,
      isLoading: true,
      error: undefined,
      showAll: false
    };

    this.sp = getSP();
    this.listName = this.props.listName || 'EmployeeSpfx';
  }

  public componentDidMount(): void {
    void this.loadNotifications();
    
    this.refreshInterval = window.setInterval(() => {
      void this.loadNotifications();
    }, 30000);
  }

  public componentWillUnmount(): void {
    if (this.refreshInterval !== undefined) {
      clearInterval(this.refreshInterval);
      this.refreshInterval = undefined;
    }
  }

  private loadNotifications = async (): Promise<void> => {
    if (!this.sp) return;
    
    this.setState({ isLoading: true, error: undefined });
    
    try {
      const items = await this.sp.web.lists.getByTitle(this.listName)
        .items.select("Id", "Title", "Departments", "Experience", "IsActive", "Created", "Modified")
        .orderBy("Created", false)();
      
      const notifications: INotification[] = [];
      const now = new Date();
      const oneDayAgo = new Date(now.getTime() - 24 * 60 * 60 * 1000);
      
      // Utiliser forEach qui est supporté
      items.forEach((item: any) => {
        const created = new Date(item.Created);
        const modified = new Date(item.Modified);
        
        if (created > oneDayAgo) {
          notifications.push({
            id: item.Id * 100 + 1,
            type: 'success',
            title: '🎉 Nouvel employé',
            message: `${item.Title} a rejoint l'équipe ${item.Departments}`,
            employeeName: item.Title,
            employeeId: item.Id,
            department: item.Departments,
            timestamp: created,
            read: false
          });
        }
        
        if (modified > oneDayAgo && modified.getTime() !== created.getTime()) {
          notifications.push({
            id: item.Id * 100 + 2,
            type: 'info',
            title: '✏️ Mise à jour',
            message: `Les informations de ${item.Title} ont été modifiées`,
            employeeName: item.Title,
            employeeId: item.Id,
            department: item.Departments,
            timestamp: modified,
            read: false
          });
        }
        
        if (!item.IsActive) {
          notifications.push({
            id: item.Id * 100 + 3,
            type: 'warning',
            title: '⚠️ Employé inactif',
            message: `${item.Title} (${item.Departments}) est actuellement inactif`,
            employeeName: item.Title,
            employeeId: item.Id,
            department: item.Departments,
            timestamp: modified,
            read: false
          });
        }
        
        const exp = parseInt(item.Experience) || 0;
        if (exp >= 8) {
          notifications.push({
            id: item.Id * 100 + 4,
            type: 'info',
            title: '🌟 Expert',
            message: `${item.Title} a ${exp} ans d'expérience dans ${item.Departments}`,
            employeeName: item.Title,
            employeeId: item.Id,
            department: item.Departments,
            timestamp: modified,
            read: false
          });
        }
      });
      
      // Remplacer sort() par un tri manuel si nécessaire
      // Mais sort() fonctionne généralement
      notifications.sort((a, b) => b.timestamp.getTime() - a.timestamp.getTime());
      
      const limitedNotifications = notifications.slice(0, 50);
      
      this.setState({
        notifications: limitedNotifications,
        unreadCount: this.countUnread(limitedNotifications), // Utiliser une fonction
        isLoading: false
      });

    } catch (error) {
      this.setState({
        error: `Erreur chargement: ${error instanceof Error ? error.message : 'Erreur inconnue'}`,
        isLoading: false
      });
    }
  };

  // Fonction helper pour compter les non lus
  private countUnread = (notifications: INotification[]): number => {
    let count = 0;
    for (let i = 0; i < notifications.length; i++) {
      if (!notifications[i].read) {
        count++;
      }
    }
    return count;
  };

  private markAsRead = (id: number): void => {
    this.setState(prevState => {
      const newNotifications = [];
      for (let i = 0; i < prevState.notifications.length; i++) {
        if (prevState.notifications[i].id === id) {
          newNotifications.push({ ...prevState.notifications[i], read: true });
        } else {
          newNotifications.push(prevState.notifications[i]);
        }
      }
      
      return {
        notifications: newNotifications,
        unreadCount: Math.max(0, prevState.unreadCount - 1)
      };
    });
  };

  private markAllAsRead = (): void => {
    this.setState(prevState => {
      const newNotifications = [];
      for (let i = 0; i < prevState.notifications.length; i++) {
        newNotifications.push({ ...prevState.notifications[i], read: true });
      }
      
      return {
        notifications: newNotifications,
        unreadCount: 0
      };
    });
  };

  private deleteNotification = (id: number): void => {
    this.setState(prevState => {
      // Trouver la notification sans find()
      let notification: INotification | undefined = undefined;
      let notificationIndex = -1;
      
      for (let i = 0; i < prevState.notifications.length; i++) {
        if (prevState.notifications[i].id === id) {
          notification = prevState.notifications[i];
          notificationIndex = i;
          break;
        }
      }
      
      // Filtrer sans filter()
      const newNotifications: INotification[] = [];
      for (let i = 0; i < prevState.notifications.length; i++) {
        if (i !== notificationIndex) {
          newNotifications.push(prevState.notifications[i]);
        }
      }
      
      const wasUnread = notification && !notification.read;
      
      return {
        notifications: newNotifications,
        unreadCount: wasUnread ? Math.max(0, prevState.unreadCount - 1) : prevState.unreadCount
      };
    });
  };

  private getIconForType = (type: string): string => {
    switch(type) {
      case 'success': return '✅';
      case 'warning': return '⚠️';
      case 'error': return '❌';
      default: return 'ℹ️';
    }
  };

  private getColorForType = (type: string): string => {
    switch(type) {
      case 'success': return '#4caf50';
      case 'warning': return '#ff9800';
      case 'error': return '#f44336';
      default: return '#2196f3';
    }
  };

  private handleRefresh = (): void => {
    void this.loadNotifications();
  };

  public render(): React.ReactElement<INotificationsProps> {
    const { notifications, unreadCount, isLoading, error, showAll } = this.state;
    
    // Afficher 5 ou toutes
    const displayedNotifications: INotification[] = [];
    const limit = showAll ? notifications.length : Math.min(5, notifications.length);
    for (let i = 0; i < limit; i++) {
      displayedNotifications.push(notifications[i]);
    }

    return (
      <div className={styles.notifications}>
        <div className={styles.container}>
          
          {/* Header */}
          <div className={styles.header}>
            <div className={styles.titleSection}>
              <h1>🔔 Notifications - {this.listName}</h1>
              <p className={styles.subtitle}>
                {unreadCount} non lue{unreadCount > 1 ? 's' : ''}
              </p>
            </div>
            <div className={styles.actions}>
              {unreadCount > 0 && (
                <button className={styles.markAllButton} onClick={this.markAllAsRead}>
                  ✅ Tout marquer comme lu
                </button>
              )}
              <button onClick={this.handleRefresh}>
                ⟳ Actualiser
              </button>
            </div>
          </div>

          {/* Error */}
          {error && (
            <div className={styles.errorAlert}>
              <span>⚠️</span>
              <strong>{error}</strong>
            </div>
          )}

          {/* Loading */}
          {isLoading ? (
            <div className={styles.loadingContainer}>
              <div className={styles.spinner}></div>
              <p>Chargement des notifications...</p>
            </div>
          ) : (
            <>
              {/* Notifications List */}
              <div className={styles.notificationsList}>
                {displayedNotifications.length > 0 ? (
                  displayedNotifications.map((notif, index) => (
                    <div 
                      key={notif.id || index} 
                      className={`${styles.notificationItem} ${!notif.read ? styles.unread : ''}`}
                      onClick={() => this.markAsRead(notif.id)}
                    >
                      <div 
                        className={styles.notificationIcon}
                        style={{ backgroundColor: `${this.getColorForType(notif.type)}20` }}
                      >
                        {this.getIconForType(notif.type)}
                      </div>
                      <div className={styles.notificationContent}>
                        <div className={styles.notificationHeader}>
                          <h3>{notif.title}</h3>
                          <span className={styles.notificationTime}>
                            {notif.timestamp.toLocaleDateString('fr-FR', {
                              hour: '2-digit',
                              minute: '2-digit',
                              day: 'numeric',
                              month: 'short'
                            })}
                          </span>
                        </div>
                        <p className={styles.notificationMessage}>{notif.message}</p>
                        {notif.employeeName && (
                          <div className={styles.notificationMeta}>
                            <span className={styles.employeeName}>👤 {notif.employeeName}</span>
                            <span className={styles.department}>🏢 {notif.department}</span>
                          </div>
                        )}
                      </div>
                      <button 
                        className={styles.deleteButton}
                        onClick={(e) => {
                          e.stopPropagation();
                          this.deleteNotification(notif.id);
                        }}
                      >
                        ✕
                      </button>
                    </div>
                  ))
                ) : (
                  <div className={styles.emptyState}>
                    <span>🔔</span>
                    <p>Aucune notification</p>
                  </div>
                )}
              </div>

              {/* Show More/Less */}
              {notifications.length > 5 && (
                <div className={styles.showMoreContainer}>
                  <button 
                    className={styles.showMoreButton}
                    onClick={() => this.setState({ showAll: !showAll })}
                  >
                    {showAll ? '▼ Voir moins' : `▶ Voir plus (${notifications.length - 5} autres)`}
                  </button>
                </div>
              )}
            </>
          )}
        </div>
      </div>
    );
  }
}