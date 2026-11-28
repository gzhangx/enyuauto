export interface FreedCampLoginParams {
    username: string;
    password: string;
}

export interface LoginResponse {
    Cookie: string;
}

export interface ProjectTaskParams {
    id?: string;
    h_parent_id?: string;
    project_id?: string;
    //task_group_id: string;
    description?: string;
    assigned_to_id?: string;
    due_ts?: number;
    start_date?: string;
    due_date?: string;
    time_from?: '00:00',
    time_to?: '00:00',
    title?: string;
    status?: number;
    status_id?: number;
    status_title?: string; //'Completed': 1, No Progress: 0
    completed_ts?: number;
    created_ts?: number;
    start_ts?: number;
    assigned_to_fullname?: string;
    /** FreedCamp task detail page, when the API includes it. */
    url?: string;
    app_id?: string; //2
    "priority": 2;
    priority_title?: string; //'Medium'
    description_processed?: string;
    comments?: FreedCampComment[];
    /** Set when FreedCamp notifications include an unread comment on this task. */
    hasUnreadComment?: boolean;
}

export interface FreedCampComment {
    id?: string;
    description?: string;
    text?: string;
    comment?: string;
    created_ts?: number;
    created_by_fullname?: string;
    user_full_name?: string;
    created_by_id?: string;
    /** True when this comment is unread for the signed-in FreedCamp user. */
    f_unread?: boolean;
    likes_count?: number;
    /** True when the signed-in FreedCamp user has liked this comment. */
    f_liked?: boolean;
}

export interface CreateTaskResponse {
    result: any;
    id: number;
}

export interface FreedCampProcessor {
    doPostAttachment: (taskId: string, params: ProjectTaskParams) => Promise<any>;
    createTask: (projectAndGroup: ProjectTaskParams, title: string, start_date: string, due_date: string) => Promise<CreateTaskResponse>;
    deleteTask: (taskId: string | number) => Promise<any>;
    getSessionCurrentData(): Promise<ICurrentSessionData>;
    getTasksForProjects(projectId: string, pageNumber: number): Promise<IProjectTasksResult>;
    getTask(taskId: string | number): Promise<ProjectTaskParams>;
    addComment(taskId: string | number, description: string): Promise<any>;
    likeComment(commentId: string | number, liked: boolean, description?: string, taskId?: string | number): Promise<any>;
    getUnreadCommentTaskIds(): Promise<string[]>;
}

export interface IUserInfo {
    user_id: string;
    full_name: string;
    email: string;
}

export interface IProjectInfo {
    project_id: string;
    //group_id: string;
    project_name: string; //文字二校 （Second Proofread)
    group_name: string; //EnYu_2026
}

export interface ICurrentSessionData {
    data: {
        users: IUserInfo[];
        projects: IProjectInfo[];
    }
}


export interface FreedCampOps {
    login: (prm: FreedCampLoginParams) => Promise<LoginResponse>;
    getProcessor: (loginResponse: LoginResponse) => FreedCampProcessor;
}

export interface IProjectTasksResult {
    tasks: ProjectTaskParams[];
}