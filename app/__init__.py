import os
import secrets
from flask import Flask, current_app
from sqlalchemy import inspect, text
from .extensions import csrf, db, login_manager, migrate
from config import Config


def create_app(test_config=None):
    app = Flask(__name__)
    app.config.from_object(Config)
    if test_config:
        app.config.update(test_config)
    os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)
    os.makedirs(os.path.join(app.config["UPLOAD_FOLDER"], "videos"), exist_ok=True)
    os.makedirs(os.path.join(app.config["UPLOAD_FOLDER"], "chat-files"), exist_ok=True)
    os.makedirs(os.path.join(app.config["UPLOAD_FOLDER"], "task-files"), exist_ok=True)
    os.makedirs(os.path.join(app.config["UPLOAD_FOLDER"], "submissions"), exist_ok=True)
    os.makedirs(os.path.join(app.config["UPLOAD_FOLDER"], "problem-statements"), exist_ok=True)
    os.makedirs(os.path.join(app.config["UPLOAD_FOLDER"], "phase-problem-statements"), exist_ok=True)
    os.makedirs(os.path.join(app.config["UPLOAD_FOLDER"], "prototype-photos"), exist_ok=True)
    db.init_app(app)
    login_manager.init_app(app)
    csrf.init_app(app)
    migrate.init_app(app, db)

    from . import models
    from .routes import main
    app.register_blueprint(main)
    register_template_context(app)

    with app.app_context():
        db.create_all()
        ensure_member_schema()
        ensure_user_profile_schema()
        ensure_chat_schema()
        ensure_certificate_dispatch_schema()
        seed_initial_data()
        ensure_team_problem_statement_content()

    return app


def ensure_team_problem_statement_content():
    from .models import TeamProblemStatement, TeamProblemStatementContent

    max_bytes = current_app.config["PROJECT_SHARED_MEDIA_MAX_BYTES"]
    upload_folder = os.path.abspath(current_app.config["UPLOAD_FOLDER"])
    roots = (
        upload_folder,
        os.path.dirname(upload_folder),
        os.path.abspath(os.path.join(current_app.root_path, os.pardir, "uploads")),
    )
    migrated = False
    for statement in TeamProblemStatement.query.order_by(TeamProblemStatement.id):
        if statement.stored_content:
            continue
        filename = os.path.basename(statement.filename.replace("\\", "/"))
        if not filename:
            continue
        path = next(
            (
                os.path.join(root, "problem-statements", filename)
                for root in roots
                if os.path.isfile(
                    os.path.join(root, "problem-statements", filename)
                )
            ),
            None,
        )
        if path is None or os.path.getsize(path) > max_bytes:
            continue
        with open(path, "rb") as statement_file:
            contents = statement_file.read(max_bytes + 1)
        if contents:
            statement.stored_content = TeamProblemStatementContent(data=contents)
            migrated = True
    if migrated:
        db.session.commit()


def ensure_chat_schema():
    message_columns = {
        column["name"] for column in inspect(db.engine).get_columns("team_chat_message")
    }
    additions = {
        "attachment_storage_name": "VARCHAR(255)",
        "attachment_original_name": "VARCHAR(255)",
        "edited_at": "TIMESTAMP",
    }
    for column, definition in additions.items():
        if column not in message_columns:
            db.session.execute(
                text(f"ALTER TABLE team_chat_message ADD COLUMN {column} {definition}")
            )


def ensure_member_schema():
    member_columns = {
        column["name"] for column in inspect(db.engine).get_columns("team_member")
    }
    additions = {
        "department": "VARCHAR(100) NOT NULL DEFAULT ''",
        "year": "VARCHAR(30) NOT NULL DEFAULT ''",
        "division": "VARCHAR(10) NOT NULL DEFAULT ''",
        "active": "BOOLEAN NOT NULL DEFAULT TRUE",
        "user_id": "INTEGER REFERENCES user(id)",
    }
    for column, definition in additions.items():
        if column not in member_columns:
            db.session.execute(
                text(f"ALTER TABLE team_member ADD COLUMN {column} {definition}")
            )
    request_columns = {
        column["name"]
        for column in inspect(db.engine).get_columns(
            "team_member_change_request"
        )
    }
    if "leader_user_id" not in request_columns:
        quoted_request_table = db.engine.dialect.identifier_preparer.quote(
            "team_member_change_request"
        )
        quoted_user_table = db.engine.dialect.identifier_preparer.quote("user")
        db.session.execute(
            text(
                f"ALTER TABLE {quoted_request_table} "
                f"ADD COLUMN leader_user_id INTEGER REFERENCES "
                f"{quoted_user_table}(id)"
            )
        )
    team_columns = {
        column["name"] for column in inspect(db.engine).get_columns("team")
    }
    if "division" not in team_columns:
        db.session.execute(
            text("ALTER TABLE team ADD COLUMN division VARCHAR(10) NOT NULL DEFAULT ''")
        )
    evaluation_columns = {
        column["name"] for column in inspect(db.engine).get_columns("evaluation")
    }
    if "approved" not in evaluation_columns:
        db.session.execute(
            text("ALTER TABLE evaluation ADD COLUMN approved BOOLEAN NOT NULL DEFAULT FALSE")
        )
    if "approved_by" not in evaluation_columns:
        db.session.execute(
            text("ALTER TABLE evaluation ADD COLUMN approved_by INTEGER")
        )
    if "approved_at" not in evaluation_columns:
        db.session.execute(
            text("ALTER TABLE evaluation ADD COLUMN approved_at TIMESTAMP")
        )
    from .models import Evaluation

    unattributed_approvals = Evaluation.query.filter_by(approved=True).filter(
        Evaluation.approved_by.is_(None),
        Evaluation.approved_at.is_(None),
    )
    for evaluation in unattributed_approvals:
        evaluation.approved = False
    db.session.commit()


def ensure_user_profile_schema():
    user_columns = {
        column["name"] for column in inspect(db.engine).get_columns("user")
    }
    additions = {
        "email": "VARCHAR(150) NOT NULL DEFAULT ''",
        "phone": "VARCHAR(40) NOT NULL DEFAULT ''",
        "prn": "VARCHAR(60) NOT NULL DEFAULT ''",
        "roll_number": "VARCHAR(40) NOT NULL DEFAULT ''",
        "department": "VARCHAR(100) NOT NULL DEFAULT ''",
        "academic_year": "VARCHAR(30) NOT NULL DEFAULT ''",
        "division": "VARCHAR(10) NOT NULL DEFAULT ''",
    }
    for column, definition in additions.items():
        if column not in user_columns:
            quoted_user_table = db.engine.dialect.identifier_preparer.quote("user")
            db.session.execute(
                text(
                    f"ALTER TABLE {quoted_user_table} "
                    f"ADD COLUMN {column} {definition}"
                )
            )
    db.session.commit()


def ensure_certificate_dispatch_schema():
    certificate_columns = {
        column["name"] for column in inspect(db.engine).get_columns("certificate")
    }
    if "dispatch_status" not in certificate_columns:
        db.session.execute(
            text(
                "ALTER TABLE certificate ADD COLUMN dispatch_status "
                "VARCHAR(20) NOT NULL DEFAULT 'dispatched'"
            )
        )
    if "dispatched_at" not in certificate_columns:
        db.session.execute(
            text("ALTER TABLE certificate ADD COLUMN dispatched_at TIMESTAMP")
        )
    db.session.commit()


def register_template_context(app):
    from .rich_text import sanitize_rich_text

    app.add_template_filter(sanitize_rich_text, "rich_text")

    @app.context_processor
    def inject_site_branding():
        from flask_login import current_user
        from .models import AcademicYear, SiteSetting
        settings = {setting.key: setting.value for setting in SiteSetting.query.all()}
        academic_year = AcademicYear.query.filter_by(active=True).first()

        def branding_asset(setting_key, default_filename):
            filename = settings.get(setting_key, "")
            uploaded_path = os.path.join(
                app.config["UPLOAD_FOLDER"], "branding", filename
            )
            return (
                filename
                if filename and os.path.isfile(uploaded_path)
                else default_filename
            )

        unread_notifications = 0
        recent_notifications = []
        if current_user.is_authenticated:
            from .models import UserNotification
            unread_query = UserNotification.query.filter_by(
                user_id=current_user.id, read=False
            )
            unread_notifications = unread_query.count()
            recent_notifications = unread_query.order_by(
                UserNotification.created_at.desc()
            ).limit(3).all()
        return {
            "college_header": settings.get(
                "college_header", "N K Orchid College of Engineering and Technology"
            ) or "N K Orchid College of Engineering and Technology",
            "college_subtitle": settings.get("college_subtitle") or "Solapur",
            "active_academic_year": academic_year.year if academic_year else 2026,
            "club_logo": branding_asset("club_logo", "club_logo.jpg"),
            "college_logo": branding_asset("college_logo", "college_logo.png"),
            "college_banner_image": branding_asset(
                "college_banner_image", "header.png"
            ),
            "unread_notification_count": unread_notifications,
            "recent_notifications": recent_notifications,
            "notification_count_label": (
                "notification" if unread_notifications == 1 else "notifications"
            ),
        }


def seed_initial_data():
    from .models import (
        AcademicYear,
        CoordinatorDomainAssignment,
        CoordinatorTeamAssignment,
        Domain,
        AdminEvaluation,
        Evaluation,
        MentorTeamAssignment,
        MentorEvaluation,
        PhaseAdminEvaluation,
        PhaseJudgeEvaluation,
        PhaseMentorEvaluation,
        PhaseTeamAssignment,
        PhaseProblemStatement,
        PhaseUserAssignment,
        ProjectPhase,
        SiteSetting,
        Team,
        TeamMember,
        TeamProblemStatement,
        User,
    )
    from .extensions import db
    db.create_all()
    domains = [
        ("D01", "IoT & Robotics / Multimedia Group"),
        ("D02", "CodeWave Group"),
        ("D03", "Cyber Security Group"),
        ("D04", "Data Science Group"),
        ("D05", "Neural Techgenix (AI) Group"),
    ]
    for code, name in domains:
        if not Domain.query.filter_by(code=code).first():
            db.session.add(Domain(code=code, name=name))
    db.session.commit()
    domain_ids = {d.code: d.id for d in Domain.query.all()}
    for i in range(1, 28):
        code = f"FT_{i:02d}"
        team = Team.query.filter_by(team_code=code).first()
        if not team:
            team = Team(team_code=code, name=code, domain_id=None)
            db.session.add(team)
            db.session.flush()
        if not User.query.filter_by(username=code).first() and not User.query.filter_by(
            role="team_leader", team_id=team.id
        ).first():
            user = User(username=code, role="team_leader", display_name=code, team_id=team.id)
            user.set_password(
                current_app.config["TEAM_INITIAL_PASSWORD"] or secrets.token_urlsafe(9)
            )
            db.session.add(user)
    admin_username = current_app.config["BOOTSTRAP_ADMIN_USERNAME"]
    admin = User.query.filter_by(username=admin_username).first()
    if admin and admin.role != "admin":
        raise RuntimeError(
            f"Configured admin username {admin_username!r} belongs to a non-admin account."
        )

    legacy_admin = (
        User.query.filter_by(username="admin").first()
        if admin_username != "admin"
        else None
    )
    if admin is None and legacy_admin:
        bootstrap_password = current_app.config["BOOTSTRAP_ADMIN_PASSWORD"]
        if not bootstrap_password:
            raise RuntimeError(
                "Set BOOTSTRAP_ADMIN_PASSWORD before migrating the legacy admin account."
            )
        admin = legacy_admin
        admin.username = admin_username
        admin.role = "admin"
        admin.set_password(bootstrap_password)
    elif admin is None:
        bootstrap_password = current_app.config["BOOTSTRAP_ADMIN_PASSWORD"]
        if not bootstrap_password:
            raise RuntimeError(
                "Set BOOTSTRAP_ADMIN_PASSWORD before creating the admin account."
            )
        admin = User(
            username=admin_username,
            role="admin",
            display_name="Super Admin",
        )
        admin.set_password(bootstrap_password)
        db.session.add(admin)
    elif legacy_admin:
        legacy_admin.active = False
    from .models import CertificateType

    for name in (
        "Certificate of Participation",
        "Certificate of Winner",
        "Certificate of Appreciation - Coordinator",
        "Certificate of Appreciation - Mentor",
        "Certificate of Appreciation - Club Head and Judges",
    ):
        if not CertificateType.query.filter_by(name=name).first():
            db.session.add(CertificateType(name=name))
    db.session.commit()

    active_year = AcademicYear.query.filter_by(active=True).order_by(
        AcademicYear.year.desc()
    ).first()
    initial_year = AcademicYear.query.filter_by(year=2026).first()
    if initial_year is None:
        initial_year = AcademicYear(
            year=2026,
            active=active_year is None,
        )
        db.session.add(initial_year)
        db.session.flush()
    if active_year is None:
        initial_year.active = True
        db.session.commit()

    phase = ProjectPhase.query.filter_by(
        academic_year_id=initial_year.id, phase_number=1
    ).first()
    if phase is None:
        phase = ProjectPhase(
            academic_year_id=initial_year.id,
            phase_number=1,
            name="Phase 1",
        )
        db.session.add(phase)
        db.session.commit()

    phase_seed_marker = SiteSetting.query.filter_by(
        key="phase-2026-phase-1-legacy-data-seeded"
    ).first()
    seed_legacy_phase_data = phase_seed_marker is None
    for team in Team.query.order_by(Team.id).all():
        assignment = PhaseTeamAssignment.query.filter_by(
            phase_id=phase.id, team_id=team.id
        ).first()
        if assignment is None:
            assignment = PhaseTeamAssignment(
                phase_id=phase.id,
                team_id=team.id,
                project_title=team.project_title or "",
                abstract=team.abstract or "",
                problem_statement=team.problem_statement or "",
                objectives=team.objectives or "",
                technologies=team.technologies or "",
            )
            db.session.add(assignment)
            db.session.flush()
        elif not seed_legacy_phase_data:
            continue

        phase_users = {
            (user.id, "team_leader")
            for user in User.query.filter_by(team_id=team.id, role="team_leader")
        }
        phase_users.update(
            (member.user_id, "team_member")
            for member in TeamMember.query.filter_by(team_id=team.id).all()
            if member.user_id
        )
        phase_users.update(
            (user.id, "team_member")
            for user in User.query.filter_by(team_id=team.id, role="team_member")
        )
        phase_users.update(
            (link.coordinator_id, "coordinator")
            for link in CoordinatorTeamAssignment.query.filter_by(
                team_id=team.id
            ).all()
        )
        if team.domain_id:
            phase_users.update(
                (link.coordinator_id, "coordinator")
                for link in CoordinatorDomainAssignment.query.filter_by(
                    domain_id=team.domain_id
                ).all()
            )
        phase_users.update(
            (link.mentor_id, "mentor")
            for link in MentorTeamAssignment.query.filter_by(team_id=team.id).all()
        )
        for user_id, role in phase_users:
            if not PhaseUserAssignment.query.filter_by(
                phase_team_assignment_id=assignment.id,
                user_id=user_id,
                role=role,
            ).first():
                db.session.add(
                    PhaseUserAssignment(
                        phase_team_assignment_id=assignment.id,
                        user_id=user_id,
                        role=role,
                    )
                )
        for statement in TeamProblemStatement.query.filter_by(
            team_id=team.id
        ).all():
            if not PhaseProblemStatement.query.filter_by(
                phase_team_assignment_id=assignment.id,
                filename=statement.filename,
            ).first():
                db.session.add(
                    PhaseProblemStatement(
                        phase_team_assignment_id=assignment.id,
                        filename=statement.filename,
                        original_name=statement.original_name,
                        uploaded_by=None,
                        storage_folder="problem-statements",
                    )
                )
        old_admin_evaluation = AdminEvaluation.query.filter_by(
            team_id=team.id
        ).first()
        if old_admin_evaluation and not PhaseAdminEvaluation.query.filter_by(
            phase_team_assignment_id=assignment.id
        ).first():
            db.session.add(
                PhaseAdminEvaluation(
                    phase_team_assignment_id=assignment.id,
                    development=old_admin_evaluation.development,
                    teamwork=old_admin_evaluation.teamwork,
                    documentation=old_admin_evaluation.documentation,
                    discipline=old_admin_evaluation.discipline,
                    feasibility=old_admin_evaluation.feasibility,
                    total=old_admin_evaluation.total,
                    finalized=old_admin_evaluation.finalized,
                )
            )
        for old_evaluation in Evaluation.query.filter_by(team_id=team.id).all():
            if not PhaseJudgeEvaluation.query.filter_by(
                phase_team_assignment_id=assignment.id,
                judge_id=old_evaluation.judge_id,
            ).first():
                db.session.add(
                    PhaseJudgeEvaluation(
                        phase_team_assignment_id=assignment.id,
                        judge_id=old_evaluation.judge_id,
                        problem=old_evaluation.problem,
                        innovation=old_evaluation.innovation,
                        implementation=old_evaluation.implementation,
                        prototype=old_evaluation.prototype,
                        impact=old_evaluation.impact,
                        presentation=old_evaluation.presentation,
                        qa=old_evaluation.qa,
                        total=old_evaluation.total,
                        finalized=old_evaluation.finalized,
                        approved=old_evaluation.approved,
                        approved_by=old_evaluation.approved_by,
                        approved_at=old_evaluation.approved_at,
                        submitted_at=old_evaluation.submitted_at,
                    )
                )
        for old_mentor_evaluation in MentorEvaluation.query.filter_by(
            team_id=team.id
        ).all():
            if not PhaseMentorEvaluation.query.filter_by(
                phase_team_assignment_id=assignment.id,
                mentor_id=old_mentor_evaluation.mentor_id,
            ).first():
                db.session.add(
                    PhaseMentorEvaluation(
                        phase_team_assignment_id=assignment.id,
                        mentor_id=old_mentor_evaluation.mentor_id,
                        development=old_mentor_evaluation.development,
                        teamwork=old_mentor_evaluation.teamwork,
                        documentation=old_mentor_evaluation.documentation,
                        discipline=old_mentor_evaluation.discipline,
                        feasibility=old_mentor_evaluation.feasibility,
                        total=old_mentor_evaluation.total,
                        status=old_mentor_evaluation.status,
                        submitted_at=old_mentor_evaluation.submitted_at,
                        reviewed_at=old_mentor_evaluation.reviewed_at,
                        reviewed_by=old_mentor_evaluation.reviewed_by,
                    )
                )
    db.session.commit()
    if seed_legacy_phase_data:
        db.session.add(SiteSetting(
            key="phase-2026-phase-1-legacy-data-seeded",
            value="true",
        ))
        db.session.commit()
