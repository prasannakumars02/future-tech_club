import csv
import io
import json
import os
import re
import sqlite3
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from unittest.mock import MagicMock, patch

from openpyxl import Workbook
import pymupdf
import qrcode
from PIL import Image

from app import (
    create_app,
    ensure_member_schema,
    ensure_team_problem_statement_content,
    seed_initial_data,
)
from app.extensions import db
from app.onlyoffice import decode_onlyoffice_token, encode_onlyoffice_token
from app.routes import certificate_verification_url, merged_certificate_docx
from app.models import (
    AcademicYear,
    AdminEvaluation,
    AdminChatMessage,
    Announcement,
    AuditLog,
    Attendance,
    Certificate,
    CertificateTemplate,
    CertificateType,
    CoordinatorDomainAssignment,
    DomainResultPublication,
    CoordinatorTeamAssignment,
    Domain,
    Evaluation,
    JudgeAssignment,
    MentorTeamAssignment,
    MentorEvaluation,
    Nomination,
    PhaseAdminEvaluation,
    PhaseJudgeEvaluation,
    PhaseMentorEvaluation,
    PhaseProblemStatement,
    PhaseProjectPhoto,
    PhaseProjectPhotoContent,
    PhaseTeamAssignment,
    PhaseUserAssignment,
    ProjectPhase,
    ProjectVideo,
    SiteSetting,
    Team,
    TeamProblemStatement,
    TeamSubmission,
    TeamChatMessage,
    TeamMember,
    TeamMemberChangeRequest,
    TeamTask,
    TaskDeadlineReminder,
    WorkTask,
    WorkTaskAssignment,
    UserNotification,
    User,
    Winner,
)
from scripts.import_student_roster import import_roster, load_roster


class CoreWorkflowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.upload_dir = tempfile.TemporaryDirectory()
        cls.app = create_app(
            {
                "TESTING": True,
                "WTF_CSRF_ENABLED": False,
                "SQLALCHEMY_DATABASE_URI": "sqlite://",
                "UPLOAD_FOLDER": cls.upload_dir.name,
                "TEAM_INITIAL_PASSWORD": "ChangeMe123!",
                "BOOTSTRAP_ADMIN_USERNAME": "admin",
                "BOOTSTRAP_ADMIN_PASSWORD": "Admin@12345!",
            }
        )

    @classmethod
    def tearDownClass(cls):
        with cls.app.app_context():
            db.session.remove()
            db.drop_all()
            db.engine.dispose()
        cls.upload_dir.cleanup()

    def setUp(self):
        with self.app.app_context():
            db.drop_all()
            db.create_all()
            seed_initial_data()
        self.client = self.app.test_client()

    def login(self, username, password):
        with self.app.app_context():
            user = User.query.filter_by(username=username).first()
            role = user.role if user else "admin"
        return self.client.post(
            "/login",
            data={"username": username, "password": password, "role": role},
        )

    def test_team_members_see_only_approved_total_before_leaderboard(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team.domain_id = Domain.query.order_by(Domain.id).first().id
            judge = User(username="visibility_judge", role="judge")
            judge.set_password("JudgePassword123!")
            db.session.add(judge)
            db.session.flush()
            db.session.add_all([
                Evaluation(
                    team_id=team.id,
                    judge_id=judge.id,
                    total=52,
                    finalized=True,
                    approved=True,
                ),
                AdminEvaluation(team_id=team.id, total=36, finalized=True),
                DomainResultPublication(
                    domain_id=team.domain_id,
                    published_by=User.query.filter_by(role="admin").first().id,
                ),
            ])
            member = User(
                username="visibility_member",
                role="team_member",
                team_id=team.id,
                display_name="Visible Member",
            )
            member.set_password("MemberPassword123!")
            db.session.add(TeamMember(
                team_id=team.id,
                full_name="Visible Member",
                prn="VISIBILITY001",
                user=member,
            ))
            db.session.commit()

        self.assertEqual(self.login("FT_01", "ChangeMe123!").status_code, 302)
        leader_page = self.client.get("/team")
        self.assertEqual(leader_page.status_code, 200)
        self.assertIn(b"88.0 / 100", leader_page.data)
        self.assertNotIn(b"/ 60", leader_page.data)
        self.assertNotIn(b"/ 40", leader_page.data)
        self.assertIn(b"Published ranking", leader_page.data)

        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "visibility_member",
            "password": "MemberPassword123!",
            "role": "team_member",
        }).status_code, 302)
        member_before_leaderboard = member_client.get("/member")
        self.assertIn(b"88.0 / 100", member_before_leaderboard.data)
        self.assertNotIn(b"/ 60", member_before_leaderboard.data)
        self.assertNotIn(b"/ 40", member_before_leaderboard.data)

        with self.app.app_context():
            db.session.add(SiteSetting(
                key="final_leaderboard_published", value="true"
            ))
            db.session.commit()
        leader_page = self.client.get("/team")
        self.assertIn(b"final leaderboard score", leader_page.data)
        self.assertIn(b"88.0 / 100", leader_page.data)
        member_page = member_client.get("/member")
        self.assertIn(b"Final leaderboard results", member_page.data)
        self.assertIn(b"88.0 / 100", member_page.data)

    def test_mentor_sees_only_approved_evaluation_marks(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            mentor = User(
                username="approved_score_mentor",
                role="mentor",
                display_name="Approved Score Mentor",
            )
            mentor.set_password("MentorPassword123!")
            judge = User(
                username="approved_score_judge",
                role="judge",
                display_name="Approved Score Judge",
            )
            judge.set_password("JudgePassword123!")
            pending_mentor = User(username="pending_score_mentor", role="mentor")
            pending_mentor.set_password("PendingMentorPassword123!")
            db.session.add_all([mentor, judge, pending_mentor])
            db.session.flush()
            db.session.add_all([
                MentorTeamAssignment(mentor_id=mentor.id, team_id=team.id),
                Evaluation(
                    team_id=team.id,
                    judge_id=judge.id,
                    total=54,
                    finalized=True,
                    approved=True,
                ),
                AdminEvaluation(team_id=team.id, total=35, finalized=True),
                MentorEvaluation(
                    team_id=team.id,
                    mentor_id=mentor.id,
                    total=32,
                    status="Approved",
                ),
                MentorEvaluation(
                    team_id=team.id,
                    mentor_id=pending_mentor.id,
                    total=17,
                    status="Pending",
                ),
            ])
            db.session.commit()

        self.assertEqual(self.login(
            "approved_score_mentor", "MentorPassword123!"
        ).status_code, 302)
        page = self.client.get("/role/Mentor")
        self.assertEqual(page.status_code, 200)
        self.assertIn(b"Approved evaluation marks", page.data)
        self.assertIn(b"Approved Score Judge", page.data)
        self.assertIn(b"54.0 / 60", page.data)
        self.assertIn(b"35.0 / 40", page.data)
        self.assertIn(b"32.0 / 40", page.data)
        self.assertIn(b"89.0 / 100", page.data)
        self.assertNotIn(b"17.0 / 40", page.data)

    def test_coordinator_sees_judge_marks_only_after_admin_approval(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            coordinator = User(
                username="approved_score_coordinator",
                role="coordinator",
                display_name="Approved Score Coordinator",
            )
            coordinator.set_password("CoordinatorPassword123!")
            judge = User(
                username="coordinator_score_judge",
                role="judge",
                display_name="Coordinator Score Judge",
            )
            judge.set_password("JudgePassword123!")
            db.session.add_all([coordinator, judge])
            db.session.flush()
            db.session.add_all([
                CoordinatorTeamAssignment(
                    coordinator_id=coordinator.id,
                    team_id=team.id,
                ),
                Evaluation(
                    team_id=team.id,
                    judge_id=judge.id,
                    problem=7,
                    total=51,
                    finalized=True,
                    approved=False,
                ),
            ])
            db.session.commit()
            evaluation_id = Evaluation.query.one().id

        self.assertEqual(self.login(
            "approved_score_coordinator", "CoordinatorPassword123!"
        ).status_code, 302)
        pending_page = self.client.get("/role/Coordinator")
        self.assertEqual(pending_page.status_code, 200)
        self.assertNotIn(b"Approved evaluation marks", pending_page.data)
        self.assertNotIn(b"Coordinator Score Judge", pending_page.data)

        with self.app.app_context():
            evaluation = db.session.get(Evaluation, evaluation_id)
            evaluation.approved = True
            db.session.commit()
        approved_page = self.client.get("/role/Coordinator")
        self.assertIn(b"Approved evaluation marks", approved_page.data)
        self.assertIn(b"Coordinator Score Judge", approved_page.data)
        self.assertIn(b"51.0 / 60", approved_page.data)
        self.assertIn(b"7.0 / 8", approved_page.data)

    def test_team_member_can_edit_shared_project_details_only(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team.name = "Original Team Name"
            team.leader_name = "Original Team Leader"
            member = User(
                username="project_details_member",
                role="team_member",
                team_id=team.id,
            )
            member.set_password("MemberPassword123!")
            db.session.add(member)
            db.session.commit()
            team_id = team.id

        self.assertEqual(self.login(
            "project_details_member", "MemberPassword123!"
        ).status_code, 302)
        page = self.client.get("/member")
        self.assertEqual(page.status_code, 200)
        self.assertIn(b"Update shared project details", page.data)
        response = self.client.post(
            "/team/project-details",
            data={
                "project_title": "Member Project Title",
                "abstract": "Shared project abstract",
                "problem_statement": "Shared problem statement",
                "objectives": "Shared objectives",
                "technologies": "Python and Flask",
                "name": "Unauthorized Team Rename",
                "leader_name": "Unauthorized Leader Change",
            },
        )
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            team = db.session.get(Team, team_id)
            self.assertEqual(team.project_title, "Member Project Title")
            self.assertIn("Shared project abstract", team.abstract)
            self.assertIn("Shared problem statement", team.problem_statement)
            self.assertIn("Shared objectives", team.objectives)
            self.assertEqual(team.technologies, "Python and Flask")
            self.assertEqual(team.name, "Original Team Name")
            self.assertEqual(team.leader_name, "Original Team Leader")

    def test_admin_can_delete_approved_admin_40_mark_evaluation(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            evaluation = AdminEvaluation(
                team_id=team.id,
                development=10,
                teamwork=9,
                documentation=8,
                discipline=6,
                feasibility=6,
                total=39,
                finalized=True,
            )
            db.session.add(evaluation)
            db.session.commit()
            team_id = team.id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        evaluation_page = self.client.get(
            f"/admin/admin-evaluation/{team_id}"
        )
        self.assertEqual(evaluation_page.status_code, 200)
        self.assertIn(b"Delete approved 40 marks", evaluation_page.data)
        overview_page = self.client.get("/admin/overview/admin-scores")
        self.assertIn(b"Delete", overview_page.data)

        self.client.post("/logout")
        self.assertEqual(self.login("FT_01", "ChangeMe123!").status_code, 302)
        self.assertEqual(
            self.client.post(
                f"/admin/admin-evaluation/{team_id}/delete"
            ).status_code,
            403,
        )

        self.client.post("/logout")
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.post(
            f"/admin/admin-evaluation/{team_id}/delete"
        )
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            self.assertIsNone(
                AdminEvaluation.query.filter_by(team_id=team_id).first()
            )

    def test_admin_can_unapprove_finalized_admin_40_mark_evaluation(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            evaluation = AdminEvaluation(
                team_id=team.id,
                development=10,
                teamwork=9,
                documentation=8,
                discipline=6,
                feasibility=6,
                total=39,
                finalized=True,
            )
            db.session.add(evaluation)
            db.session.commit()
            team_id = team.id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        evaluation_page = self.client.get(f"/admin/admin-evaluation/{team_id}")
        self.assertEqual(evaluation_page.status_code, 200)
        self.assertIn(b"Unapprove 40 marks", evaluation_page.data)
        overview_page = self.client.get("/admin/overview/admin-scores")
        self.assertIn(b"Unapprove 40 marks", overview_page.data)

        response = self.client.post(
            f"/admin/admin-evaluation/{team_id}/reopen"
        )
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            evaluation = AdminEvaluation.query.filter_by(team_id=team_id).one()
            self.assertFalse(evaluation.finalized)
        overview_page = self.client.get("/admin/overview/admin-scores")
        self.assertIn("Entered · not approved".encode(), overview_page.data)
        self.assertNotIn(b"Unapprove 40 marks", overview_page.data)

    def test_team_tasks_and_group_or_direct_chat_are_team_scoped(self):
        with self.app.app_context():
            team_one = Team.query.filter_by(team_code="FT_01").one()
            team_two = Team.query.filter_by(team_code="FT_02").one()
            member_one = User(
                username="workspace_member_one",
                role="team_member",
                team_id=team_one.id,
                display_name="Member One",
            )
            member_one.set_password("MemberPassword123!")
            member_two = User(
                username="workspace_member_two",
                role="team_member",
                team_id=team_two.id,
                display_name="Member Two",
            )
            member_two.set_password("MemberPassword123!")
            leader_one = User(
                username="workspace_leader_one",
                role="team_leader",
                team_id=team_one.id,
                display_name="Leader One",
            )
            leader_one.set_password("LeaderPassword123!")
            leader_two = User(
                username="workspace_leader_two",
                role="team_leader",
                team_id=team_two.id,
                display_name="Leader Two",
            )
            leader_two.set_password("LeaderPassword123!")
            mentor = User(username="workspace_mentor", role="mentor")
            mentor.set_password("MentorPassword123!")
            db.session.add_all([
                member_one, member_two, leader_one, leader_two, mentor
            ])
            db.session.add_all([
                TeamMember(
                    team_id=team_one.id,
                    full_name="Member One",
                    prn="WORKSPACE001",
                    user=member_one,
                ),
                TeamMember(
                    team_id=team_two.id,
                    full_name="Member Two",
                    prn="WORKSPACE002",
                    user=member_two,
                ),
            ])
            db.session.flush()
            db.session.add(MentorTeamAssignment(
                mentor_id=mentor.id, team_id=team_one.id
            ))
            db.session.commit()
            team_one_id = team_one.id
            member_one_id = member_one.id
            member_two_id = member_two.id
            leader_one_id = leader_one.id
            leader_two_id = leader_two.id
            mentor_id = mentor.id

        mentor_client = self.app.test_client()
        self.assertEqual(mentor_client.post("/login", data={
            "username": "workspace_mentor",
            "password": "MentorPassword123!",
            "role": "mentor",
        }).status_code, 302)
        response = mentor_client.post(
            f"/teams/{team_one_id}/tasks",
            data={
                "title": "Prepare demo",
                "description": "Check the live prototype.",
                "assignee_id": member_one_id,
            },
        )
        self.assertEqual(response.status_code, 302)
        workspace_page = mentor_client.get(f"/teams/{team_one_id}/workspace")
        self.assertIn(b"Leader One", workspace_page.data)
        self.assertIn(b"Member One", workspace_page.data)
        self.assertIn(b"Assign to team leader or member", workspace_page.data)
        leader_task_response = mentor_client.post(
            f"/teams/{team_one_id}/tasks",
            data={
                "title": "Review team plan",
                "assignee_id": leader_one_id,
            },
        )
        self.assertEqual(leader_task_response.status_code, 302)
        with self.app.app_context():
            self.assertTrue(TeamTask.query.filter_by(
                team_id=team_one_id,
                assignee_id=leader_one_id,
                title="Review team plan",
            ).first())
            self.assertTrue(UserNotification.query.filter_by(
                user_id=leader_one_id,
                title="New task: Review team plan",
            ).first())
        self.assertEqual(mentor_client.post(
            f"/teams/{team_one_id}/tasks",
            data={
                "title": "Reject other team leader",
                "assignee_id": leader_two_id,
            },
        ).status_code, 404)
        mentor_client.post(
            f"/teams/{team_one_id}/chat", data={"body": "Hello team"}
        )
        mentor_client.post(
            f"/teams/{team_one_id}/chat",
            data={"body": "Private note", "recipient_id": str(member_one_id)},
        )
        with self.app.app_context():
            task_id = TeamTask.query.filter_by(title="Prepare demo").one().id
            self.assertEqual(TeamChatMessage.query.count(), 4)
            member_notifications = UserNotification.query.filter_by(
                user_id=member_one_id
            ).all()
            self.assertTrue(any(
                item.title == "New chat message"
                and "Private note" not in item.body
                and "mentor" in item.body.lower()
                for item in member_notifications
            ))
            self.assertTrue(any(
                item.title == "New chat message" and "group chat" in item.body
                for item in member_notifications
            ))
            self.assertTrue(any(
                item.title == "New task: Prepare demo"
                for item in member_notifications
            ))

        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "workspace_member_one",
            "password": "MemberPassword123!",
            "role": "team_member",
        }).status_code, 302)
        group_page = member_client.get(f"/teams/{team_one_id}/chat/messages")
        self.assertTrue(any(
            message["body"] == "Hello team"
            for message in group_page.json["messages"]
        ))
        direct_page = member_client.get(
            f"/teams/{team_one_id}/chat/messages?recipient_id={mentor_id}"
        )
        self.assertEqual(direct_page.json["messages"][0]["body"], "Private note")
        self.assertEqual(member_client.post(
            f"/tasks/{task_id}/status", data={"status": "Completed"}
        ).status_code, 302)
        with self.app.app_context():
            self.assertEqual(db.session.get(TeamTask, task_id).status, "Completed")

        other_client = self.app.test_client()
        self.assertEqual(other_client.post("/login", data={
            "username": "workspace_member_two",
            "password": "MemberPassword123!",
            "role": "team_member",
        }).status_code, 302)
        self.assertEqual(
            other_client.get(f"/teams/{team_one_id}/workspace").status_code, 404
        )
        self.assertEqual(other_client.post(
            f"/tasks/{task_id}/status", data={"status": "Completed"}
        ).status_code, 404)
        self.assertEqual(other_client.post(
            f"/teams/{team_one_id}/chat", data={"body": "Not allowed"}
        ).status_code, 404)
        with self.app.app_context():
            self.assertEqual(TeamChatMessage.query.count(), 4)
            self.assertFalse(any(
                item.title == "New chat message"
                and "Not allowed" in item.body
                for item in UserNotification.query.all()
            ))
            self.assertNotEqual(
                db.session.get(User, member_two_id).team_id, team_one_id
            )

    def test_project_and_club_tasks_support_role_assignments_and_file_submissions(self):
        with self.app.app_context():
            team_one = Team.query.filter_by(team_code="FT_01").one()
            team_two = Team.query.filter_by(team_code="FT_02").one()
            member_one = User(
                username="worktask_member_one",
                role="team_member",
                team_id=team_one.id,
                display_name="Project Member",
            )
            member_one.set_password("MemberPassword123!")
            member_two = User(
                username="worktask_member_two",
                role="team_member",
                team_id=team_two.id,
                display_name="Other Project Member",
            )
            member_two.set_password("MemberPassword123!")
            mentor = User(
                username="worktask_mentor",
                role="mentor",
                display_name="Project Mentor",
            )
            mentor.set_password("MentorPassword123!")
            db.session.add_all([member_one, member_two, mentor])
            db.session.flush()
            db.session.add(TeamMember(
                team_id=team_one.id,
                full_name="Project Member",
                prn="WORKTASKMEMBER001",
                email="project.member@example.edu",
                phone="+91 9876543210",
                user=member_one,
            ))
            db.session.add(MentorTeamAssignment(
                mentor_id=mentor.id, team_id=team_one.id
            ))
            db.session.commit()
            team_one_id = team_one.id
            member_one_id = member_one.id
            member_two_id = member_two.id

        mentor_client = self.app.test_client()
        self.assertEqual(mentor_client.post("/login", data={
            "username": "worktask_mentor",
            "password": "MentorPassword123!",
            "role": "mentor",
        }).status_code, 302)
        with patch.dict(self.app.config, {
            "TASK_EMAIL_SMTP_HOST": "smtp.example.edu",
            "TASK_EMAIL_SMTP_PORT": 587,
            "TASK_EMAIL_SMTP_USERNAME": "",
            "TASK_EMAIL_SMTP_PASSWORD": "",
            "TASK_EMAIL_FROM": "future-techclub@orchidengg.ac.in",
            "TASK_SMS_AUTH_KEY": "test-auth-key",
            "TASK_SMS_TEMPLATE_ID": "approved-template",
        }):
            with patch("app.routes.smtplib.SMTP") as smtp_factory:
                smtp_client = MagicMock()
                smtp_factory.return_value.__enter__.return_value = smtp_client
                sms_response = MagicMock()
                sms_response.__enter__.return_value = sms_response
                sms_response.read.return_value = b'{"data":{"type":"success"}}'
                with patch(
                    "app.routes.urllib.request.urlopen",
                    return_value=sms_response,
                ) as sms_request:
                    project_created = mentor_client.post(
                        f"/teams/{team_one_id}/work-tasks",
                        data={
                            "title": "Prepare project documentation",
                            "description": "Submit the updated code and setup notes.",
                            "due_date": "2027-01-15",
                            "assignee_ids": [str(member_one_id)],
                            "reference_file": (io.BytesIO(b"starter code"), "starter.py"),
                        },
                        content_type="multipart/form-data",
                    )
                smtp_factory.assert_called_once()
                smtp_client.starttls.assert_called_once()
                smtp_client.send_message.assert_called_once()
                sent_email = smtp_client.send_message.call_args.args[0]
                self.assertEqual(
                    sent_email["From"],
                    "future-techclub@orchidengg.ac.in",
                )
                self.assertEqual(sent_email["To"], "project.member@example.edu")
                self.assertEqual(
                    sent_email["Subject"],
                    "Task assigned: Prepare project documentation",
                )
                email_body = sent_email.get_content()
                self.assertIn("Submit the updated code and setup notes.", email_body)
                self.assertIn("15 Jan 2027", email_body)
                sms_request.assert_called_once()
                sms_request_object = sms_request.call_args.args[0]
                sms_payload = json.loads(sms_request_object.data)
                self.assertEqual(
                    sms_request_object.full_url,
                    "https://control.msg91.com/api/v5/flow",
                )
                self.assertEqual(
                    sms_request_object.get_header("Authkey"),
                    "test-auth-key",
                )
                self.assertEqual(
                    sms_request_object.get_header("Content-type"),
                    "application/json",
                )
                self.assertEqual(sms_payload["template_id"], "approved-template")
                self.assertEqual(sms_payload["recipients"], [{
                    "mobiles": "919876543210",
                    "VAR1": "Prepare project documentation",
                }])
        self.assertEqual(project_created.status_code, 302)
        workspace = mentor_client.get(f"/teams/{team_one_id}/workspace")
        self.assertIn(b"Prepare project documentation", workspace.data)

        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "worktask_member_one",
            "password": "MemberPassword123!",
            "role": "team_member",
        }).status_code, 302)
        dashboard_page = member_client.get("/member")
        self.assertIn(b"New task: Prepare project documentation", dashboard_page.data)
        self.assertIn(b"1 unread notification", dashboard_page.data)
        self.assertIn(b'aria-label="1 unread notification"', dashboard_page.data)
        task_page = member_client.get("/tasks")
        self.assertIn(b"Prepare project documentation", task_page.data)
        self.assertIn(b"New task: Prepare project documentation", task_page.data)
        with self.app.app_context():
            project_task = WorkTask.query.one()
            project_task_id = project_task.id
            assignment = WorkTaskAssignment.query.filter_by(
                task_id=project_task.id, user_id=member_one_id
            ).one()
            assignment_id = assignment.id
            self.assertEqual(project_task.reference_original_name, "starter.py")
            self.assertTrue(UserNotification.query.filter_by(
                user_id=member_one_id,
                title="New task: Prepare project documentation",
            ).first())
            self.assertFalse(UserNotification.query.filter_by(
                user_id=member_one_id,
                title="New task: Prepare project documentation",
                read=True,
            ).first())
            self.assertTrue(TeamChatMessage.query.filter(
                TeamChatMessage.team_id == team_one_id,
                TeamChatMessage.body.contains("Project task assigned"),
            ).first())
        self.assertEqual(mentor_client.post(
            f"/teams/{team_one_id}/work-tasks",
            data={
                "title": "Invalid cross-team task",
                "assignee_ids": [str(member_two_id)],
            },
        ).status_code, 400)
        reference = member_client.get(
            f"/work-tasks/{project_task_id}/files/reference"
        )
        self.assertEqual(reference.data, b"starter code")
        reference.close()

        submitted = member_client.post(
            f"/work-tasks/{project_task_id}/submit",
            data={"deliverable_file": (io.BytesIO(b"print('done')"), "solution.py")},
            content_type="multipart/form-data",
        )
        self.assertEqual(submitted.status_code, 302)
        with self.app.app_context():
            assignment = db.session.get(WorkTaskAssignment, assignment_id)
            self.assertEqual(assignment.status, "Submitted")
            self.assertEqual(assignment.deliverable_original_name, "solution.py")
        download = member_client.get(
            f"/work-tasks/{project_task_id}/files/deliverable/{assignment_id}"
        )
        self.assertEqual(download.data, b"print('done')")
        download.close()

        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        task_page_before_search = admin_client.get("/tasks")
        self.assertNotIn(b"worktask_member_two", task_page_before_search.data)
        self.assertNotIn(
            b"Type at least 2 characters to search active accounts.",
            task_page_before_search.data,
        )
        club_search = admin_client.get(
            "/tasks/search-users?q=worktask_member&scope=club"
        )
        self.assertEqual(club_search.status_code, 200)
        self.assertEqual(
            {user["id"] for user in club_search.json["users"]},
            {member_one_id, member_two_id},
        )
        project_search = admin_client.get(
            f"/tasks/search-users?q=worktask_member&scope=project&team_id={team_one_id}"
        )
        self.assertEqual(project_search.status_code, 200)
        self.assertEqual(
            {user["id"] for user in project_search.json["users"]},
            {member_one_id},
        )
        self.assertEqual(
            member_client.get("/tasks/search-users?q=worktask_member").status_code,
            403,
        )
        club_created = admin_client.post(
            "/tasks/create",
            data={
                "scope": "club",
                "title": "Club-wide preparation",
                "target_roles": ["team_member"],
            },
        )
        self.assertEqual(club_created.status_code, 302)
        admin_project_created = admin_client.post(
            "/tasks/create",
            data={
                "scope": "project",
                "team_id": str(team_one_id),
                "title": "Admin project review",
                "all_project_users": "1",
            },
        )
        self.assertEqual(admin_project_created.status_code, 302)
        admin_tasks = admin_client.get("/tasks")
        self.assertIn(b"Club-wide preparation", admin_tasks.data)
        self.assertIn(b"Admin project review", admin_tasks.data)
        with self.app.app_context():
            club_task = WorkTask.query.filter_by(scope="club").one()
            admin_project = WorkTask.query.filter_by(
                title="Admin project review"
            ).one()
            self.assertTrue(WorkTaskAssignment.query.filter_by(
                task_id=club_task.id, user_id=member_one_id
            ).first())
            self.assertTrue(WorkTaskAssignment.query.filter_by(
                task_id=club_task.id, user_id=member_two_id
            ).first())
            self.assertTrue(WorkTaskAssignment.query.filter_by(
                task_id=admin_project.id, user_id=member_one_id
            ).first())
        other_client = self.app.test_client()
        self.assertEqual(other_client.post("/login", data={
            "username": "worktask_member_two",
            "password": "MemberPassword123!",
            "role": "team_member",
        }).status_code, 302)
        self.assertEqual(other_client.get(
            f"/work-tasks/{project_task_id}/files/deliverable/{assignment_id}"
        ).status_code, 404)
        self.assertEqual(other_client.post(
            f"/teams/{team_one_id}/work-tasks",
            data={
                "title": "Cross-team task",
                "assignee_ids": [str(member_two_id)],
            },
        ).status_code, 404)

    def test_deadline_reminders_are_deduplicated_and_include_chat_and_email(self):
        today = datetime.today().date()
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            admin = User.query.filter_by(username="admin").one()
            member = User(
                username="deadline_member",
                role="team_member",
                team_id=team.id,
                email="deadline.member@example.edu",
            )
            member.set_password("DeadlinePassword123!")
            db.session.add(member)
            db.session.flush()
            db.session.add(TeamMember(
                team_id=team.id,
                full_name="Deadline Member",
                prn="DEADLINE001",
                user=member,
            ))
            for title, due_date, status in (
                ("Due today", today, "Open"),
                ("Due tomorrow", today + timedelta(days=1), "Open"),
                ("Already completed", today, "Completed"),
            ):
                task = WorkTask(
                    scope="project",
                    team_id=team.id,
                    assigner_id=admin.id,
                    title=title,
                    description=f"Instructions for {title.lower()}.",
                    due_date=due_date,
                )
                db.session.add(task)
                db.session.flush()
                db.session.add(WorkTaskAssignment(
                    task_id=task.id,
                    user_id=member.id,
                    status=status,
                ))
            db.session.add(TeamTask(
                team_id=team.id,
                assignee_id=member.id,
                assigner_id=admin.id,
                title="Team task deadline",
                description="Review the project plan.",
                due_date=today + timedelta(days=1),
            ))
            member_id = member.id
            db.session.commit()

        member_client = self.app.test_client()
        with patch.dict(self.app.config, {
            "TASK_EMAIL_SMTP_HOST": "smtp.example.edu",
            "TASK_EMAIL_SMTP_PORT": 587,
            "TASK_EMAIL_SMTP_USERNAME": "",
            "TASK_EMAIL_SMTP_PASSWORD": "",
            "TASK_EMAIL_FROM": "mailer@example.edu",
        }):
            with patch("app.routes.smtplib.SMTP") as smtp_factory:
                smtp_server = MagicMock()
                smtp_factory.return_value.__enter__.return_value = smtp_server
                self.assertEqual(member_client.post("/login", data={
                    "username": "deadline_member",
                    "password": "DeadlinePassword123!",
                    "role": "team_member",
                }).status_code, 302)
                first_page = member_client.get("/tasks")
                self.assertEqual(first_page.status_code, 200)
                self.assertIn(b"Due today", first_page.data)
                self.assertIn(b"Due tomorrow", first_page.data)
                self.assertIn(b"Already completed", first_page.data)
                self.assertEqual(smtp_server.send_message.call_count, 3)
                subjects = {
                    call.args[0]["Subject"]
                    for call in smtp_server.send_message.call_args_list
                }
                self.assertEqual(subjects, {
                    "Task deadline today: Due today",
                    "Task deadline tomorrow: Due tomorrow",
                    "Task deadline tomorrow: Team task deadline",
                })
                reminder_bodies = [
                    call.args[0].get_content()
                    for call in smtp_server.send_message.call_args_list
                ]
                self.assertTrue(any(
                    "Instructions for due today." in body
                    for body in reminder_bodies
                ))
                second_page = member_client.get("/tasks")
                self.assertEqual(second_page.status_code, 200)
                self.assertEqual(smtp_server.send_message.call_count, 3)
        with self.app.app_context():
            self.assertEqual(TaskDeadlineReminder.query.count(), 3)
            notifications = UserNotification.query.filter_by(
                user_id=member_id
            ).all()
            self.assertEqual(
                sum(notification.title.startswith("Task deadline") for notification in notifications),
                3,
            )
            group_messages = TeamChatMessage.query.filter(
                TeamChatMessage.body.like("%Automated task deadline reminder%")
            ).all()
            self.assertEqual(len(group_messages), 3)
            self.assertTrue(any("due today" in message.body for message in group_messages))
            self.assertTrue(any("due tomorrow" in message.body for message in group_messages))

    def test_task_assignment_roles_follow_admin_mentor_coordinator_leader_flow(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team_two = Team.query.filter_by(team_code="FT_02").one()
            users = {}
            for key, role, assigned_team in (
                ("member", "team_member", team),
                ("other_member", "team_member", team_two),
                ("leader", "team_leader", team),
                ("mentor", "mentor", None),
                ("coordinator", "coordinator", None),
                ("judge", "judge", None),
            ):
                user = User(
                    username=f"taskflow_{key}",
                    role=role,
                    team_id=assigned_team.id if assigned_team else None,
                    display_name=f"Task Flow {key}",
                )
                user.set_password("TaskFlowPassword123!")
                db.session.add(user)
                users[key] = user
            db.session.flush()
            db.session.add_all([
                MentorTeamAssignment(
                    mentor_id=users["mentor"].id,
                    team_id=team.id,
                ),
                CoordinatorTeamAssignment(
                    coordinator_id=users["coordinator"].id,
                    team_id=team.id,
                ),
            ])
            db.session.commit()
            team_id = team.id
            user_ids = {key: user.id for key, user in users.items()}

        def login_task_user(key, role):
            client = self.app.test_client()
            response = client.post("/login", data={
                "username": f"taskflow_{key}",
                "password": "TaskFlowPassword123!",
                "role": role,
            })
            self.assertEqual(response.status_code, 302)
            return client

        mentor_client = login_task_user("mentor", "mentor")
        mentor_workspace = mentor_client.get(f"/teams/{team_id}/workspace")
        for key in ("coordinator", "leader", "member"):
            self.assertIn(f"Task Flow {key}".encode(), mentor_workspace.data)
        self.assertNotIn(b"Task Flow mentor", mentor_workspace.data)
        self.assertNotIn(b"Task Flow other_member", mentor_workspace.data)
        mentor_all = mentor_client.post(
            f"/teams/{team_id}/work-tasks",
            data={"title": "Mentor assignment", "all_project_users": "1"},
        )
        self.assertEqual(mentor_all.status_code, 302)
        self.assertEqual(mentor_client.post(
            f"/teams/{team_id}/work-tasks",
            data={
                "title": "Mentor cannot assign to self",
                "assignee_ids": [str(user_ids["mentor"])],
            },
        ).status_code, 400)

        coordinator_client = login_task_user("coordinator", "coordinator")
        coordinator_all = coordinator_client.post(
            f"/teams/{team_id}/work-tasks",
            data={"title": "Coordinator assignment", "all_project_users": "1"},
        )
        self.assertEqual(coordinator_all.status_code, 302)
        self.assertEqual(coordinator_client.post(
            f"/teams/{team_id}/work-tasks",
            data={
                "title": "Coordinator cannot assign to mentor",
                "assignee_ids": [str(user_ids["mentor"])],
            },
        ).status_code, 400)

        leader_client = login_task_user("leader", "team_leader")
        leader_all = leader_client.post(
            f"/teams/{team_id}/work-tasks",
            data={"title": "Leader assignment", "all_project_users": "1"},
        )
        self.assertEqual(leader_all.status_code, 302)
        self.assertEqual(leader_client.post(
            f"/teams/{team_id}/work-tasks",
            data={
                "title": "Leader cannot assign to coordinator",
                "assignee_ids": [str(user_ids["coordinator"])],
            },
        ).status_code, 400)
        mentor_legacy = mentor_client.post(
            f"/teams/{team_id}/tasks",
            data={
                "title": "Mentor legacy assignment",
                "assignee_id": user_ids["coordinator"],
            },
        )
        self.assertEqual(mentor_legacy.status_code, 302)
        leader_legacy = mentor_client.post(
            f"/teams/{team_id}/tasks",
            data={
                "title": "Leader receives task",
                "assignee_id": user_ids["leader"],
            },
        )
        self.assertEqual(leader_legacy.status_code, 302)
        coordinator_legacy = coordinator_client.post(
            f"/teams/{team_id}/tasks",
            data={
                "title": "Coordinator legacy assignment",
                "assignee_id": user_ids["leader"],
            },
        )
        self.assertEqual(coordinator_legacy.status_code, 302)
        leader_to_member = leader_client.post(
            f"/teams/{team_id}/tasks",
            data={
                "title": "Leader legacy assignment",
                "assignee_id": user_ids["member"],
            },
        )
        self.assertEqual(leader_to_member.status_code, 302)
        self.assertEqual(leader_client.post(
            f"/teams/{team_id}/tasks",
            data={
                "title": "Leader cannot assign coordinator",
                "assignee_id": user_ids["coordinator"],
            },
        ).status_code, 404)
        with self.app.app_context():
            leader_task_id = TeamTask.query.filter_by(
                title="Leader receives task"
            ).one().id
        self.assertEqual(leader_client.post(
            f"/tasks/{leader_task_id}/status",
            data={"status": "Completed"},
        ).status_code, 302)

        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        admin_task = admin_client.post(
            "/tasks/create",
            data={
                "scope": "club",
                "title": "Admin eligible roles",
                "target_roles": [
                    "admin", "mentor", "coordinator", "team_leader",
                    "team_member", "judge",
                ],
            },
        )
        self.assertEqual(admin_task.status_code, 400)
        admin_task = admin_client.post(
            "/tasks/create",
            data={
                "scope": "club",
                "title": "Admin eligible roles",
                "target_roles": [
                    "admin", "mentor", "coordinator", "team_leader",
                    "team_member",
                ],
            },
        )
        self.assertEqual(admin_task.status_code, 302)

        with self.app.app_context():
            task_assignee_roles = {
                task.title: {
                    db.session.get(User, assignment.user_id).role
                    for assignment in task.assignments
                }
                for task in WorkTask.query.filter(
                    WorkTask.title.in_([
                        "Mentor assignment",
                        "Coordinator assignment",
                        "Leader assignment",
                    ])
                ).all()
            }
            self.assertEqual(
                task_assignee_roles["Mentor assignment"],
                {"coordinator", "team_leader", "team_member"},
            )
            self.assertEqual(
                task_assignee_roles["Coordinator assignment"],
                {"team_leader", "team_member"},
            )
            self.assertEqual(
                task_assignee_roles["Leader assignment"],
                {"team_member"},
            )
            admin_assignments = WorkTaskAssignment.query.join(
                WorkTask, WorkTask.id == WorkTaskAssignment.task_id
            ).filter(WorkTask.title == "Admin eligible roles").all()
            admin_assigned_roles = {
                db.session.get(User, assignment.user_id).role
                for assignment in admin_assignments
            }
            self.assertEqual(
                admin_assigned_roles,
                {"admin", "mentor", "coordinator", "team_leader", "team_member"},
            )

    def test_team_chat_supports_any_file_live_polling_and_five_minute_edits(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            member = User(
                username="chat_file_member",
                role="team_member",
                team_id=team.id,
            )
            member.set_password("MemberPassword123!")
            db.session.add(TeamMember(
                team_id=team.id,
                full_name="Chat File Member",
                prn="CHATFILE001",
                user=member,
            ))
            db.session.commit()
            team_id = team.id

        self.assertEqual(self.login("FT_01", "ChangeMe123!").status_code, 302)
        response = self.client.post(
            f"/teams/{team_id}/chat",
            data={
                "body": "See this file",
                "attachment": (io.BytesIO(b"arbitrary file contents"), "notes.anything"),
            },
            headers={"Accept": "application/json"},
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 200)
        message = response.json["message"]
        self.assertEqual(message["attachment_name"], "notes.anything")
        self.assertTrue(message["can_edit"])
        message_id = message["id"]
        poll = self.client.get(f"/teams/{team_id}/chat/messages")
        self.assertEqual(poll.status_code, 200)
        self.assertEqual(poll.json["messages"][0]["body"], "See this file")
        download = self.client.get(message["attachment_url"])
        self.assertEqual(download.status_code, 200)
        self.assertIn(b"attachment", download.headers.get("Content-Disposition", "").lower().encode())
        self.assertEqual(download.data, b"arbitrary file contents")
        download.close()

        edited = self.client.post(
            f"/team-chat/{message_id}/edit",
            data={"body": "Updated text"},
            headers={"Accept": "application/json"},
        )
        self.assertEqual(edited.status_code, 200)
        self.assertEqual(edited.json["message"]["body"], "Updated text")
        self.assertTrue(edited.json["message"]["edited"])
        with self.app.app_context():
            stored_message = db.session.get(TeamChatMessage, message_id)
            stored_message.sent_at = datetime.utcnow() - timedelta(minutes=6)
            db.session.commit()
        expired_edit = self.client.post(
            f"/team-chat/{message_id}/edit",
            data={"body": "Too late"},
        )
        self.assertEqual(expired_edit.status_code, 409)
        with patch("app.routes.CHAT_FILE_MAX_BYTES", 4):
            oversized = self.client.post(
                f"/teams/{team_id}/chat",
                data={
                    "attachment": (io.BytesIO(b"12345"), "too-big.bin"),
                },
                headers={"Accept": "application/json"},
                content_type="multipart/form-data",
            )
        self.assertEqual(oversized.status_code, 413)

        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "chat_file_member",
            "password": "MemberPassword123!",
            "role": "team_member",
        }).status_code, 302)
        member_download = member_client.get(message["attachment_url"])
        self.assertEqual(member_download.status_code, 200)
        member_download.close()
        with open(
            os.path.join(
                os.path.dirname(__file__),
                "..",
                "app",
                "static",
                "js",
                "chat.js",
            ),
            encoding="utf-8",
        ) as chat_script:
            self.assertIn("setInterval(refreshMessages, 1000)", chat_script.read())

    def test_admin_can_impersonate_accounts_in_view_only_and_full_audited_modes(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            target = User(
                username="impersonation_member",
                role="team_member",
                display_name="Impersonation Member",
                team_id=team.id,
            )
            target.set_password("MemberPassword123!")
            db.session.add(target)
            db.session.commit()
            target_id = target.id
            admin_id = User.query.filter_by(username="admin").one().id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        dashboard_page = self.client.get("/admin")
        self.assertIn(b'href="/admin/certificates"', dashboard_page.data)
        self.assertIn(b"Certificate Management", dashboard_page.data)
        self.assertIn(b">Certificates</a>", dashboard_page.data)
        self.assertNotIn(b"All user accounts", dashboard_page.data)
        self.assertNotIn(b"Accounts and credentials", dashboard_page.data)
        self.assertIn(b"User Access", dashboard_page.data)
        self.assertIn(b'href="/admin/users#user-access"', dashboard_page.data)
        self.assertIn(b"/admin/users#user-access", dashboard_page.data)
        self.assertIn(b'href="/dashboard"', dashboard_page.data)
        self.assertIn(b'aria-label="Back to dashboard"', dashboard_page.data)
        self.assertIn(b'class="collapse navbar-collapse" id="siteNavigation"', dashboard_page.data)
        self.assertIn(b'data-bs-target="#siteNavigation"', dashboard_page.data)
        self.assertNotIn(b"navbar-expand-lg", dashboard_page.data)
        self.assertLess(
            dashboard_page.data.index(b'aria-label="Back to dashboard"'),
            dashboard_page.data.index(b'class="navbar-toggler"'),
        )
        self.assertGreater(
            dashboard_page.data.index(b"User Access"),
            dashboard_page.data.index(b'id="siteNavigation"'),
        )
        account_page = self.client.get("/admin/users")
        self.assertIn(b"View-only", account_page.data)
        self.assertIn(b"Full access", account_page.data)
        self.assertIn(b"No fixed time limit", account_page.data)
        self.assertNotIn(b"30 minutes", account_page.data)

        started = self.client.post(
            f"/admin/users/{target_id}/impersonate",
            data={"mode": "view_only"},
        )
        self.assertEqual(started.status_code, 302)
        with self.client.session_transaction() as browser_session:
            browser_session["admin_impersonation_expires_at"] = 1
        member_dashboard = self.client.get("/member")
        self.assertEqual(member_dashboard.status_code, 200)
        self.assertIn(b"Admin impersonation", member_dashboard.data)
        self.assertIn(b"no fixed time limit", member_dashboard.data)
        self.assertEqual(
            self.client.post(
                "/account/profile",
                data={
                    "display_name": "Changed in read-only mode",
                    "email": "changed@example.edu",
                    "phone": "",
                },
            ).status_code,
            403,
        )
        self.assertEqual(
            self.client.post("/admin/impersonation/upgrade").status_code,
            302,
        )
        upgraded_dashboard = self.client.get("/member")
        self.assertEqual(upgraded_dashboard.status_code, 200)
        self.assertIn(b"full access", upgraded_dashboard.data)
        self.assertIn(b"Actions are audit-logged", upgraded_dashboard.data)
        self.assertEqual(
            self.client.post(
                "/account/profile",
                data={
                    "display_name": "Updated after switching access",
                    "prn": "IMPERSONATION001",
                    "roll_number": "12",
                    "department": "Computer Science and Engineering",
                    "year": "FY",
                    "division": "A",
                    "email": "switched@example.edu",
                    "phone": "",
                },
            ).status_code,
            302,
        )
        with self.app.app_context():
            switched_target = db.session.get(User, target_id)
            self.assertEqual(
                switched_target.display_name,
                "Updated after switching access",
            )
            self.assertTrue(AuditLog.query.filter_by(
                user_id=admin_id,
                action="Upgraded admin impersonation to full access",
            ).first())
        self.assertEqual(
            self.client.post("/admin/impersonation/end").status_code,
            302,
        )
        self.assertEqual(self.client.get("/admin").status_code, 200)

        self.assertEqual(
            self.client.post(
                f"/admin/users/{target_id}/impersonate",
                data={"mode": "full_access"},
            ).status_code,
            302,
        )
        self.assertEqual(
            self.client.post(
                "/account/profile",
                data={
                    "display_name": "Updated by administrator",
                    "prn": "IMPERSONATION001",
                    "roll_number": "12",
                    "department": "Computer Science and Engineering",
                    "year": "FY",
                    "division": "A",
                    "email": "updated@example.edu",
                    "phone": "+919876543210",
                },
            ).status_code,
            302,
        )
        with self.app.app_context():
            updated_target = db.session.get(User, target_id)
            self.assertEqual(updated_target.display_name, "Updated by administrator")
            self.assertTrue(AuditLog.query.filter(
                AuditLog.user_id == admin_id,
                AuditLog.action == "Impersonated POST request",
                AuditLog.details.contains("impersonation_member"),
            ).first())
        self.assertEqual(
            self.client.post("/admin/impersonation/end").status_code,
            302,
        )
        self.assertEqual(self.client.get("/admin").status_code, 200)

    def test_admin_cannot_impersonate_unassigned_student_account(self):
        with self.app.app_context():
            target = User(
                username="unassigned_student",
                role="team_member",
                display_name="Unassigned Student",
            )
            target.set_password("MemberPassword123!")
            db.session.add(target)
            db.session.commit()
            target_id = target.id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.post(
            f"/admin/users/{target_id}/impersonate",
            data={"mode": "full_access"},
        )
        self.assertEqual(response.status_code, 302)
        self.assertTrue(response.location.endswith("/admin/users#user-access"))
        with self.client.session_transaction() as browser_session:
            self.assertNotIn("admin_impersonation_admin_id", browser_session)
        admin_page = self.client.get(response.location)
        self.assertEqual(admin_page.status_code, 200)
        self.assertIn(b"Assign it to a team before opening its dashboard", admin_page.data)

    def test_full_access_impersonation_opens_assigned_student_and_staff_dashboards(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            targets = [
                User(
                    username="impersonation_leader",
                    role="team_leader",
                    team_id=team.id,
                    display_name="Impersonation Leader",
                ),
                User(
                    username="impersonation_student",
                    role="team_member",
                    team_id=team.id,
                    display_name="Impersonation Student",
                ),
                User(
                    username="impersonation_mentor",
                    role="mentor",
                    display_name="Impersonation Mentor",
                ),
                User(
                    username="impersonation_coordinator",
                    role="coordinator",
                    display_name="Impersonation Coordinator",
                ),
            ]
            for target in targets:
                target.set_password("ImpersonationPassword123!")
            db.session.add_all(targets)
            db.session.flush()
            db.session.add_all([
                MentorTeamAssignment(
                    mentor_id=targets[2].id,
                    team_id=team.id,
                ),
                CoordinatorTeamAssignment(
                    coordinator_id=targets[3].id,
                    team_id=team.id,
                ),
            ])
            target_ids = [target.id for target in targets]
            db.session.commit()

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        for target_id in target_ids:
            response = self.client.post(
                f"/admin/users/{target_id}/impersonate",
                data={"mode": "full_access"},
                follow_redirects=True,
            )
            self.assertEqual(response.status_code, 200)
            self.assertIn(b"Admin impersonation", response.data)
            self.assertIn(b"full access", response.data.lower())
            returned = self.client.post(
                "/admin/impersonation/end",
                follow_redirects=True,
            )
            self.assertEqual(returned.status_code, 200)
            self.assertIn(b"Exhibition dashboard", returned.data)

    def test_stale_admin_account_action_upgrades_same_view_only_target(self):
        with self.app.app_context():
            targets = [
                User(username="view_only_target", role="mentor", active=True),
                User(username="other_view_only_target", role="coordinator", active=True),
            ]
            for target in targets:
                target.set_password("ImpersonationPassword123!")
            db.session.add_all(targets)
            db.session.commit()
            target_ids = [target.id for target in targets]

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        view_only = self.client.post(
            f"/admin/users/{target_ids[0]}/impersonate",
            data={"mode": "view_only"},
            follow_redirects=True,
        )
        self.assertEqual(view_only.status_code, 200)
        self.assertIn(b"view only", view_only.data.lower())

        stale_admin_action = self.client.post(
            f"/admin/users/{target_ids[0]}/impersonate",
            data={"mode": "full_access"},
            follow_redirects=True,
        )
        self.assertEqual(stale_admin_action.status_code, 200)
        self.assertIn(b"full access", stale_admin_action.data.lower())
        with self.client.session_transaction() as browser_session:
            self.assertEqual(
                browser_session["admin_impersonation_target_id"],
                target_ids[0],
            )
            self.assertEqual(
                browser_session["admin_impersonation_mode"],
                "full_access",
            )

        self.assertEqual(
            self.client.post("/admin/impersonation/end").status_code,
            302,
        )
        self.assertEqual(self.client.get("/admin").status_code, 200)
        self.assertEqual(
            self.client.post(
                f"/admin/users/{target_ids[0]}/impersonate",
                data={"mode": "view_only"},
            ).status_code,
            302,
        )
        other_account_action = self.client.post(
            f"/admin/users/{target_ids[1]}/impersonate",
            data={"mode": "full_access"},
            follow_redirects=True,
        )
        self.assertEqual(other_account_action.status_code, 200)
        self.assertIn(b"Return to Admin", other_account_action.data)
        with self.client.session_transaction() as browser_session:
            self.assertEqual(
                browser_session["admin_impersonation_target_id"],
                target_ids[0],
            )
            self.assertEqual(
                browser_session["admin_impersonation_mode"],
                "view_only",
            )

    def test_team_project_details_keep_rich_text_and_remove_unsafe_html(self):
        project_details = (
            '<p style="text-align: center; position: fixed; color: rgb(1, 2, 3)">'
            "Reduce water waste</p><ul><li>Monitor usage</li>"
            "<li><strong>Detect leaks</strong></li></ul>"
            '<font size="5" color="#ff0000">Important</font>'
            '<a href="https://example.com" onclick="alert(1)">Project source</a>'
            '<a href="javascript:alert(1)">Unsafe link</a>'
            '<table><tbody><tr><th>Technology</th><td colspan="2">Python</td></tr></tbody></table>'
            "<script>alert('unsafe')</script>"
            "<img src=x onerror=alert('unsafe')>"
        )
        self.assertEqual(self.login("FT_01", "ChangeMe123!").status_code, 302)
        response = self.client.post(
            "/team/update",
            data={
                "name": "FT_01",
                "problem_statement": project_details,
                "department": "Computer Science and Engineering",
                "year": "FY",
                "division": "A",
            },
        )
        self.assertEqual(response.status_code, 302)

        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            self.assertEqual(
                team.problem_statement,
                '<p style="text-align: center; color: rgb(1, 2, 3)">'
                "Reduce water waste</p><ul><li>Monitor usage</li>"
                "<li><strong>Detect leaks</strong></li></ul>"
                '<span style="color: #ff0000; font-size: 18pt">Important</span>'
                '<a href="https://example.com">Project source</a><a>Unsafe link</a>'
                '<table><tbody><tr><th>Technology</th><td colspan="2">Python</td></tr></tbody></table>',
            )

        team_page = self.client.get("/team")
        self.assertIn(b"Bulleted list", team_page.data)
        self.assertIn(b"Text color", team_page.data)
        self.assertIn(b"Highlight color", team_page.data)
        self.assertIn(b"Insert table", team_page.data)
        self.assertIn(b"Merge cells", team_page.data)
        self.assertIn(b"Table rows", team_page.data)
        self.assertIn(b"Table columns", team_page.data)
        self.assertIn(b"Insert link", team_page.data)
        self.assertIn(b"Undo", team_page.data)
        self.assertIn(b"Indent", team_page.data)
        self.assertIn(b"Clear formatting", team_page.data)
        self.assertIn(
            b'<p style="text-align: center; color: rgb(1, 2, 3)">'
            b"Reduce water waste</p><ul><li>Monitor usage</li>"
            b"<li><strong>Detect leaks</strong></li></ul>"
            b'<span style="color: #ff0000; font-size: 18pt">Important</span>'
            b'<a href="https://example.com">Project source</a><a>Unsafe link</a>'
            b'<table><tbody><tr><th>Technology</th><td colspan="2">Python</td></tr></tbody></table>',
            team_page.data,
        )
        self.assertNotIn(b"<script>", team_page.data)
        self.assertNotIn(b"onerror", team_page.data)
        self.client.post("/logout")
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        admin_team_page = self.client.get("/admin/teams")
        self.assertEqual(admin_team_page.status_code, 200)
        self.assertIn(b"data-rich-editor", admin_team_page.data)
        self.assertIn(b"Numbered list", admin_team_page.data)

    def test_admin_can_search_any_account_and_users_can_reply_with_private_files(self):
        with self.app.app_context():
            target = User(
                username="searchable_judge",
                role="judge",
                display_name="Searchable Judge",
                email="judge@example.edu",
            )
            target.set_password("JudgePassword123!")
            unrelated = User(
                username="unrelated_member",
                role="team_member",
                display_name="Unrelated Member",
            )
            unrelated.set_password("MemberPassword123!")
            db.session.add_all([target, unrelated])
            db.session.commit()
            target_id = target.id
            unrelated_id = unrelated.id
            admin_id = User.query.filter_by(role="admin").first().id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        search_page = self.client.get("/admin/chats?q=Searchable%20Judge")
        self.assertEqual(search_page.status_code, 200)
        self.assertIn(b"Searchable Judge", search_page.data)
        self.assertNotIn(b"Unrelated Member", search_page.data)
        judge_filter = self.client.get("/admin/chats?role=judge")
        self.assertIn(b"Searchable Judge", judge_filter.data)
        self.assertNotIn(b"Unrelated Member", judge_filter.data)
        member_filter = self.client.get("/admin/chats?role=team_member")
        self.assertIn(b"Unrelated Member", member_filter.data)
        self.assertNotIn(b"Searchable Judge", member_filter.data)
        self.assertEqual(self.client.get("/admin/chats?role=invalid").status_code, 400)
        selected_page = self.client.get(f"/admin/chats?user_id={target_id}")
        self.assertEqual(selected_page.status_code, 200)
        self.assertIn(b"Font size", selected_page.data)
        self.assertIn(b"Increase message font size", selected_page.data)
        self.assertNotIn(b"Any file type", selected_page.data)
        sent = self.client.post(
            f"/admin/chats/{target_id}/send",
            data={
                "body": "Admin private note",
                "attachment": (io.BytesIO(b"private admin attachment"), "brief.bin"),
            },
            headers={"Accept": "application/json"},
            content_type="multipart/form-data",
        )
        self.assertEqual(sent.status_code, 200)
        admin_message = sent.json["message"]
        self.assertEqual(admin_message["attachment_name"], "brief.bin")
        admin_message_id = admin_message["id"]

        target_client = self.app.test_client()
        self.assertEqual(target_client.post("/login", data={
            "username": "searchable_judge",
            "password": "JudgePassword123!",
            "role": "judge",
        }).status_code, 302)
        inbox = target_client.get(f"/chats?admin_id={admin_id}")
        self.assertEqual(inbox.status_code, 200)
        target_history = target_client.get("/account/history")
        self.assertEqual(target_history.status_code, 200)
        self.assertIn(b"New chat message", target_history.data)
        self.assertIn(b"admin", target_history.data.lower())
        self.assertNotIn(b"Admin private note", target_history.data)
        self.assertEqual(
            target_client.get(f"/account/history?user_id={unrelated_id}").status_code,
            403,
        )
        messages = target_client.get(f"/chats/{admin_id}/messages")
        self.assertEqual(messages.json["messages"][0]["body"], "Admin private note")
        admin_attachment = target_client.get(admin_message["attachment_url"])
        self.assertEqual(admin_attachment.data, b"private admin attachment")
        admin_attachment.close()
        reply = target_client.post(
            f"/chats/{admin_id}/send",
            data={"body": "I received it"},
            headers={"Accept": "application/json"},
        )
        self.assertEqual(reply.status_code, 200)
        admin_messages = self.client.get(f"/admin/chats/{target_id}/messages")
        self.assertEqual(
            [message["body"] for message in admin_messages.json["messages"]],
            ["Admin private note", "I received it"],
        )
        admin_history = self.client.get("/account/history")
        self.assertEqual(admin_history.status_code, 200)
        self.assertIn(b"User activity history", admin_history.data)
        self.assertIn(b"searchable_judge", admin_history.data)
        selected_history = self.client.get(
            f"/account/history?user_id={target_id}"
        )
        self.assertEqual(selected_history.status_code, 200)
        self.assertIn(b"New chat message", selected_history.data)
        self.assertNotIn(b"Admin private note", selected_history.data)

        unrelated_client = self.app.test_client()
        self.assertEqual(unrelated_client.post("/login", data={
            "username": "unrelated_member",
            "password": "MemberPassword123!",
            "role": "team_member",
        }).status_code, 302)
        self.assertEqual(
            unrelated_client.get(admin_message["attachment_url"]).status_code, 404
        )
        self.assertEqual(
            unrelated_client.post(
                f"/admin/chat-messages/{admin_message_id}/edit",
                data={"body": "Unauthorized"},
            ).status_code,
            403,
        )
        with self.app.app_context():
            message = db.session.get(AdminChatMessage, admin_message_id)
            message.sent_at = datetime.utcnow() - timedelta(minutes=6)
            db.session.commit()
        self.assertEqual(
            self.client.post(
                f"/admin/chat-messages/{admin_message_id}/edit",
                data={"body": "Too late"},
            ).status_code,
            409,
        )
        with self.app.app_context():
            self.assertNotEqual(
                db.session.get(User, target_id).id,
                db.session.get(User, unrelated_id).id,
            )

    def test_role_based_direct_chat_contacts_are_scoped_and_enforced(self):
        with self.app.app_context():
            team_one = Team.query.filter_by(team_code="FT_01").one()
            team_two = Team.query.filter_by(team_code="FT_02").one()
            accounts = {}
            for key, role, team in (
                ("mentor_a", "mentor", None),
                ("mentor_b", "mentor", None),
                ("coordinator_a", "coordinator", None),
                ("coordinator_b", "coordinator", None),
                ("leader_a", "team_leader", team_one),
                ("leader_b", "team_leader", team_two),
                ("member_a", "team_member", team_one),
                ("member_b", "team_member", team_two),
                ("judge", "judge", None),
            ):
                user = User(
                    username=f"rolechat_{key}",
                    role=role,
                    team_id=team.id if team else None,
                    display_name=f"RoleChat {key}",
                )
                user.set_password("RoleChatPassword123!")
                db.session.add(user)
                accounts[key] = user
            db.session.flush()
            db.session.add_all([
                MentorTeamAssignment(
                    mentor_id=accounts["mentor_a"].id,
                    team_id=team_one.id,
                ),
                MentorTeamAssignment(
                    mentor_id=accounts["mentor_b"].id,
                    team_id=team_two.id,
                ),
                CoordinatorTeamAssignment(
                    coordinator_id=accounts["coordinator_a"].id,
                    team_id=team_one.id,
                ),
                CoordinatorTeamAssignment(
                    coordinator_id=accounts["coordinator_b"].id,
                    team_id=team_two.id,
                ),
            ])
            db.session.commit()
            account_ids = {key: user.id for key, user in accounts.items()}
            account_names = {
                key: f"RoleChat {key}".encode()
                for key in accounts
            }

        def signed_in_account(key, role):
            client = self.app.test_client()
            response = client.post("/login", data={
                "username": f"rolechat_{key}",
                "password": "RoleChatPassword123!",
                "role": role,
            })
            self.assertEqual(response.status_code, 302)
            return client

        role_expectations = {
            "mentor_a": (
                "mentor",
                {"mentor_b", "coordinator_a", "coordinator_b", "leader_a", "leader_b", "member_a"},
                {"member_b", "judge"},
            ),
            "coordinator_a": (
                "coordinator",
                {"mentor_a", "mentor_b", "coordinator_b", "leader_a", "member_a"},
                {"leader_b", "member_b", "judge"},
            ),
            "leader_a": (
                "team_leader",
                {"mentor_a", "mentor_b", "coordinator_a", "member_a"},
                {"coordinator_b", "leader_b", "member_b", "judge"},
            ),
            "member_a": (
                "team_member",
                {"mentor_a", "mentor_b", "coordinator_a", "leader_a"},
                {"coordinator_b", "leader_b", "member_b", "judge"},
            ),
            "judge": (
                "judge",
                set(),
                {"mentor_a", "coordinator_a", "leader_a", "member_a"},
            ),
        }
        for key, (role, expected, excluded) in role_expectations.items():
            with self.subTest(role=role):
                client = signed_in_account(key, role)
                dashboard = client.get("/dashboard", follow_redirects=True)
                self.assertEqual(dashboard.status_code, 200)
                inbox = client.get("/chats")
                self.assertEqual(inbox.status_code, 200)
                for contact in expected:
                    self.assertIn(account_names[contact], inbox.data)
                for contact in excluded:
                    self.assertNotIn(account_names[contact], inbox.data)
                denied_contact = excluded.pop() if excluded else None
                if denied_contact:
                    self.assertEqual(
                        client.get(
                            f"/chats?user_id={account_ids[denied_contact]}"
                        ).status_code,
                        404,
                    )

        mentor_client = signed_in_account("mentor_a", "mentor")
        allowed_contact_id = account_ids["member_a"]
        allowed_page = mentor_client.get(f"/chats?user_id={allowed_contact_id}")
        self.assertEqual(allowed_page.status_code, 200)
        allowed_send = mentor_client.post(
            f"/chats/{allowed_contact_id}/send",
            data={"body": "Mentor to assigned member"},
            headers={"Accept": "application/json"},
        )
        self.assertEqual(allowed_send.status_code, 200)
        self.assertEqual(
            mentor_client.get(
                f"/chats/{account_ids['member_b']}/messages"
            ).status_code,
            404,
        )

        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        self.assertEqual(
            admin_client.get("/dashboard", follow_redirects=True).status_code,
            200,
        )
        admin_chat_page = admin_client.get("/admin/chats")
        for contact in account_names:
            self.assertIn(account_names[contact], admin_chat_page.data)

    def test_seed_migrates_legacy_admin_account_to_configured_username(self):
        with self.app.app_context(), patch.dict(
            self.app.config,
            {
                "BOOTSTRAP_ADMIN_USERNAME": "24062231242187",
                "BOOTSTRAP_ADMIN_PASSWORD": "@24062231242187",
            },
        ):
            seed_initial_data()
            admin = User.query.filter_by(username="24062231242187").one()
            self.assertEqual(admin.role, "admin")
            self.assertTrue(admin.check_password("@24062231242187"))
            self.assertIsNone(User.query.filter_by(username="admin").first())

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 200)
        self.assertEqual(self.login("24062231242187", "@24062231242187").status_code, 302)

    def test_import_student_roster_creates_team_scoped_student_logins(self):
        roster = load_roster()
        self.assertEqual(len(roster), 130)
        self.assertEqual(import_roster(roster, self.app), 130)
        with self.app.app_context():
            member = User.query.filter_by(username="SM26_1_033").one()
            member.set_password("ChangedMemberPassword123!")
            db.session.commit()
        self.assertEqual(import_roster(roster, self.app), 130)
        with self.app.app_context():
            seed_initial_data()

        with self.app.app_context():
            self.assertEqual(TeamMember.query.count(), 130)
            self.assertEqual(User.query.filter_by(role="team_leader").count(), 27)
            self.assertEqual(User.query.filter_by(role="team_member").count(), 103)
            self.assertIsNone(User.query.filter_by(username="FT_01").first())
            leader = User.query.filter_by(username="SM26_1_094").one()
            member = User.query.filter_by(username="SM26_1_033").one()
            team = Team.query.filter_by(team_code="FT_01").one()
            self.assertEqual(leader.role, "team_leader")
            self.assertEqual(leader.team_id, team.id)
            self.assertTrue(leader.check_password("FT_01"))
            self.assertEqual(member.role, "team_member")
            self.assertEqual(member.team_id, team.id)
            self.assertTrue(member.check_password("ChangedMemberPassword123!"))
            self.assertEqual(
                User.query.filter_by(role="team_leader").count(),
                27,
            )
            self.assertEqual(team.domain.code, "D05")
            self.assertEqual(team.leader_name, "Navgire Pratiksha")

    def create_judge_assignment(self, team_code="FT_01"):
        with self.app.app_context():
            judge = User(
                username="judge_test",
                role="judge",
                display_name="Test Judge",
            )
            judge.set_password("JudgePassword123!")
            team = Team.query.filter_by(team_code=team_code).one()
            db.session.add(judge)
            db.session.flush()
            db.session.add(JudgeAssignment(judge_id=judge.id, team_id=team.id))
            db.session.commit()
            return team.id

    def test_judges_can_only_evaluate_assigned_teams_and_finalized_scores_lock(self):
        assigned_team_id = self.create_judge_assignment()
        with self.app.app_context():
            unassigned_team_id = Team.query.filter_by(team_code="FT_02").one().id
        self.assertEqual(self.login("judge_test", "JudgePassword123!").status_code, 302)

        dashboard = self.client.get("/judge")
        self.assertIn(b"FT_01", dashboard.data)
        self.assertNotIn(b"FT_02", dashboard.data)
        self.assertEqual(self.client.get(f"/judge/evaluate/{unassigned_team_id}").status_code, 404)

        marks = {
            "problem": 8,
            "innovation": 10,
            "implementation": 12,
            "prototype": 15,
            "impact": 5,
            "presentation": 5,
            "qa": 5,
        }
        self.assertEqual(
            self.client.post(f"/judge/evaluate/{assigned_team_id}", data=marks).status_code,
            302,
        )
        with self.app.app_context():
            evaluation = Evaluation.query.one()
            self.assertTrue(evaluation.finalized)
            self.assertFalse(evaluation.approved)
        self.assertEqual(
            self.client.post(f"/judge/evaluate/{assigned_team_id}", data=marks).status_code,
            409,
        )
        dashboard = self.client.get("/judge")
        self.assertIn(b"1</h2><div class=\"stat-label\">Awaiting admin approval", dashboard.data)
        self.assertIn(b"0</h2><div class=\"stat-label\">Remaining", dashboard.data)
        self.assertIn(b"60.0 / 60", dashboard.data)
        score_page = self.client.get(f"/judge/evaluate/{assigned_team_id}")
        self.assertIn(b"waiting for admin approval", score_page.data)
        self.assertIn(b"Submitted marks", score_page.data)
        self.assertIn(b'<td class="text-end">8.0</td>', score_page.data)
        self.assertEqual(
            self.client.post(
                f"/judge/evaluate/{assigned_team_id}/reopen",
                data={"csrf_token": "test-token"},
            ).status_code,
            302,
        )
        reopened_page = self.client.get(f"/judge/evaluate/{assigned_team_id}")
        self.assertIn(b"Update the marks below and submit again", reopened_page.data)
        updated_marks = dict(marks, problem=7)
        self.assertEqual(
            self.client.post(
                f"/judge/evaluate/{assigned_team_id}",
                data=updated_marks,
            ).status_code,
            302,
        )
        with self.app.app_context():
            evaluation = Evaluation.query.one()
            self.assertEqual(evaluation.total, 59)
            self.assertEqual(evaluation.problem, 7)
            self.assertTrue(evaluation.finalized)
            self.assertFalse(evaluation.approved)
            evaluation_id = evaluation.id

        self.client.post("/logout")
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        admin_dashboard = self.client.get("/admin")
        self.assertIn(b"Judge marks awaiting approval", admin_dashboard.data)
        self.assertIn(b"59.0 / 60", admin_dashboard.data)
        self.assertEqual(
            self.client.post(
                f"/admin/judge-evaluations/{evaluation_id}/approve",
                data={"csrf_token": "test-token"},
            ).status_code,
            302,
        )
        with self.app.app_context():
            evaluation = Evaluation.query.one()
            self.assertTrue(evaluation.approved)
            self.assertEqual(
                evaluation.approver.username,
                "admin",
            )

        with self.app.app_context():
            additional_team = Team.query.filter_by(team_code="FT_02").one()
            additional_team.domain_id = Domain.query.order_by(Domain.id).first().id
            judge_id = User.query.filter_by(username="judge_test").one().id
            db.session.add(
                JudgeAssignment(judge_id=judge_id, team_id=additional_team.id)
            )
            db.session.add(
                Evaluation(
                    team_id=additional_team.id,
                    judge_id=judge_id,
                    total=50,
                    finalized=True,
                )
            )
            db.session.commit()
            returned_evaluation_id = Evaluation.query.filter_by(
                team_id=additional_team.id
            ).one().id
            returned_team_id = additional_team.id
        self.assertEqual(
            self.client.post(
                f"/admin/judge-evaluations/{returned_evaluation_id}/return",
                data={"csrf_token": "test-token"},
            ).status_code,
            302,
        )
        with self.app.app_context():
            returned_evaluation = db.session.get(Evaluation, returned_evaluation_id)
            self.assertFalse(returned_evaluation.finalized)
            self.assertFalse(returned_evaluation.approved)

        self.client.post("/logout")
        self.assertEqual(self.login("judge_test", "JudgePassword123!").status_code, 302)
        self.assertEqual(
            self.client.post(
                f"/judge/evaluate/{assigned_team_id}/reopen",
                data={"csrf_token": "test-token"},
            ).status_code,
            409,
        )
        approved_page = self.client.get(f"/judge/evaluate/{assigned_team_id}")
        self.assertIn(b"Evaluation submitted.", approved_page.data)
        self.assertEqual(self.client.get(f"/judge/evaluate/{returned_team_id}").status_code, 200)

    def test_startup_does_not_treat_unattributed_judge_marks_as_approved(self):
        with self.app.app_context():
            teams = Team.query.filter(
                Team.team_code.in_(["FT_01", "FT_02"])
            ).order_by(Team.team_code).all()
            judge_one = User(username="approval_migration_judge_one", role="judge")
            judge_one.set_password("JudgePassword123!")
            judge_two = User(username="approval_migration_judge_two", role="judge")
            judge_two.set_password("JudgePassword123!")
            admin = User.query.filter_by(role="admin").one()
            db.session.add_all([judge_one, judge_two])
            db.session.flush()
            legacy_mark = Evaluation(
                team_id=teams[0].id,
                judge_id=judge_one.id,
                total=55,
                finalized=True,
                approved=True,
            )
            admin_approved_mark = Evaluation(
                team_id=teams[1].id,
                judge_id=judge_two.id,
                total=58,
                finalized=True,
                approved=True,
                approved_by=admin.id,
                approved_at=datetime.utcnow(),
            )
            db.session.add_all([legacy_mark, admin_approved_mark])
            db.session.commit()
            legacy_mark_id = legacy_mark.id
            admin_approved_mark_id = admin_approved_mark.id

            ensure_member_schema()
            db.session.expire_all()

            self.assertFalse(
                db.session.get(Evaluation, legacy_mark_id).approved
            )
            self.assertTrue(
                db.session.get(Evaluation, admin_approved_mark_id).approved
            )

    def test_judge_evaluation_must_be_approved_before_rankings_and_freeze_blocks_approval(self):
        team_id = self.create_judge_assignment()
        with self.app.app_context():
            team = db.session.get(Team, team_id)
            team.domain_id = Domain.query.order_by(Domain.id).first().id
            team.registration_status = "Approved"
            db.session.add(
                AdminEvaluation(team_id=team_id, total=40, finalized=True)
            )
            db.session.commit()
        self.assertEqual(self.login("judge_test", "JudgePassword123!").status_code, 302)
        marks = {
            "problem": 8,
            "innovation": 10,
            "implementation": 12,
            "prototype": 15,
            "impact": 5,
            "presentation": 5,
            "qa": 5,
        }
        self.client.post(f"/judge/evaluate/{team_id}", data=marks)
        self.client.post("/logout")
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        self.client.post("/admin/nominate")
        with self.app.app_context():
            self.assertEqual(Nomination.query.count(), 0)
        with self.app.app_context():
            evaluation_id = Evaluation.query.one().id
        self.assertEqual(
            self.client.post(
                f"/admin/judge-evaluations/{evaluation_id}/approve",
                data={"csrf_token": "test-token"},
            ).status_code,
            302,
        )
        self.client.post("/admin/nominate")
        with self.app.app_context():
            self.assertEqual(Nomination.query.count(), 1)
        self.client.post("/admin/publish-nominations")
        self.assertEqual(
            self.client.post(
                f"/admin/judge-evaluations/{evaluation_id}/approve",
                data={"csrf_token": "test-token"},
            ).status_code,
            409,
        )

    def test_admin_score_overview_shows_pending_inputs_and_adjustment_controls(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team.domain_id = Domain.query.order_by(Domain.id).first().id
            judge = User(username="overview_judge", role="judge", display_name="Overview Judge")
            judge.set_password("JudgePassword123!")
            mentor = User(username="overview_mentor", role="mentor", display_name="Overview Mentor")
            mentor.set_password("MentorPassword123!")
            db.session.add_all([judge, mentor])
            db.session.flush()
            db.session.add_all([
                JudgeAssignment(judge_id=judge.id, team_id=team.id),
                MentorTeamAssignment(mentor_id=mentor.id, team_id=team.id),
                Evaluation(
                    team_id=team.id,
                    judge_id=judge.id,
                    problem=7,
                    innovation=8,
                    implementation=9,
                    prototype=10,
                    impact=4,
                    presentation=3,
                    qa=2,
                    total=43,
                    finalized=True,
                    approved=False,
                ),
                MentorEvaluation(
                    team_id=team.id,
                    mentor_id=mentor.id,
                    development=9,
                    teamwork=8,
                    documentation=7,
                    discipline=6,
                    feasibility=5,
                    total=35,
                    status="Pending",
                ),
            ])
            team_id = team.id
            db.session.commit()
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        dashboard = self.client.get("/admin")
        for section in (
            "mentors", "coordinators", "teams", "members", "pending-teams",
            "judge-pending", "judge-approved", "admin-scores", "mentor-proposals",
            "videos", "winners", "scores",
        ):
            self.assertIn(f"/admin/overview/{section}".encode(), dashboard.data)
            self.assertEqual(
                self.client.get(f"/admin/overview/{section}").status_code,
                200,
                section,
            )
        judge_review_page = self.client.get("/admin/overview/judge-approved")
        self.assertIn(b"Judge evaluation marks &amp; approval", judge_review_page.data)
        self.assertIn(b"43.0", judge_review_page.data)
        self.assertIn(b"Awaiting approval", judge_review_page.data)
        self.assertIn(b"Approve marks", judge_review_page.data)
        self.assertIn(b"Edit marks", judge_review_page.data)
        self.assertIn(b"Mentor 40-mark proposals", dashboard.data)
        self.assertIn(b"Judge marks awaiting approval", dashboard.data)
        self.assertIn(b"Review / adjust", dashboard.data)
        self.assertIn(b"Approve marks", dashboard.data)
        score_page = self.client.get("/admin/overview/scores")
        self.assertEqual(score_page.status_code, 200)
        self.assertIn(b"Team_Id", score_page.data)
        self.assertIn(b"Leader", score_page.data)
        self.assertIn(b"40 marks", score_page.data)
        self.assertIn(b"60 marks", score_page.data)
        self.assertIn(b"100 marks", score_page.data)
        self.assertIn(b"35.0", score_page.data)
        self.assertIn(b"43.0", score_page.data)
        self.assertIn(b"78.0", score_page.data)
        with self.app.app_context():
            evaluation_id = Evaluation.query.one().id
            proposal_id = MentorEvaluation.query.one().id
        self.assertEqual(
            self.client.post(
                f"/admin/judge-evaluations/{evaluation_id}/edit",
                data={
                    "problem": "8",
                    "innovation": "8",
                    "implementation": "9",
                    "prototype": "10",
                    "impact": "4",
                    "presentation": "3",
                    "qa": "2",
                },
            ).status_code,
            302,
        )
        self.assertEqual(
            self.client.post(
                f"/admin/admin-evaluation/{team_id}",
                data={
                    "mentor_evaluation_id": str(proposal_id),
                    "development": "10",
                    "teamwork": "8",
                    "documentation": "7",
                    "discipline": "6",
                    "feasibility": "5",
                },
            ).status_code,
            302,
        )
        with self.app.app_context():
            self.assertTrue(Evaluation.query.one().approved)
            self.assertEqual(Evaluation.query.one().total, 44)
            self.assertEqual(AdminEvaluation.query.one().total, 36)
            self.assertEqual(MentorEvaluation.query.one().status, "Approved")
            evaluation_id = Evaluation.query.one().id
        admin_score_page = self.client.get("/admin/overview/admin-scores")
        self.assertIn(b"Admin marks", admin_score_page.data)
        self.assertIn(b"/ 40", admin_score_page.data)
        self.assertIn(b"36.0", admin_score_page.data)
        self.assertNotIn(b"60 marks", admin_score_page.data)
        self.assertNotIn(b"100 marks", admin_score_page.data)
        self.assertNotIn(b"43.0", admin_score_page.data)
        approved_page = self.client.get("/admin/overview/judge-approved")
        self.assertIn(b"Confirm approval", approved_page.data)
        self.assertIn(b"Edit marks", approved_page.data)
        self.assertEqual(
            self.client.post(
                f"/admin/judge-evaluations/{evaluation_id}/approve",
                data={"csrf_token": "test-token"},
            ).status_code,
            302,
        )
        with self.app.app_context():
            self.assertTrue(Evaluation.query.one().approved)

    def test_admin_can_cancel_all_published_results_and_return_to_score_review(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            domain = Domain.query.order_by(Domain.id).first()
            team.domain_id = domain.id
            admin = User.query.filter_by(role="admin").first()
            db.session.add_all([
                Nomination(team_id=team.id, rank=1, published=True),
                Winner(team_id=team.id, published=True),
                DomainResultPublication(domain_id=domain.id, published_by=admin.id),
                Announcement(
                    title=f"Domain Results Announced: {domain.code}",
                    body="Published scores",
                ),
                Announcement(
                    title="Final Winners & Leaderboard Announced",
                    body="Published winner",
                ),
                UserNotification(
                    user_id=admin.id,
                    title="Domain nominations published",
                    body="Published",
                ),
                UserNotification(
                    user_id=admin.id,
                    title=f"{domain.code} results announced",
                    body="Published",
                ),
                SiteSetting(key="nominations_published", value="true"),
                SiteSetting(key="nominations_generated", value="true"),
                SiteSetting(key="final_leaderboard_published", value="true"),
            ])
            db.session.commit()
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.post("/admin/cancel-published-results")
        self.assertEqual(response.status_code, 302)
        self.assertEqual(self.client.get("/admin").status_code, 200)
        with self.app.app_context():
            self.assertFalse(Nomination.query.one().published)
            self.assertEqual(Winner.query.count(), 0)
            self.assertEqual(DomainResultPublication.query.count(), 0)
            self.assertEqual(
                Announcement.query.filter(
                    Announcement.title.like("Domain Results Announced:%")
                ).count(),
                0,
            )
            self.assertEqual(
                db.session.get(SiteSetting, "nominations_published").value,
                "false",
            )
            self.assertEqual(
                db.session.get(SiteSetting, "nominations_generated").value,
                "false",
            )
            self.assertEqual(
                db.session.get(SiteSetting, "final_leaderboard_published").value,
                "false",
            )
        regenerated = self.client.post("/admin/nominate")
        self.assertEqual(regenerated.status_code, 302)

    def test_team_leader_is_limited_to_team_dashboard_and_admin_is_forbidden(self):
        self.assertEqual(self.login("FT_01", "ChangeMe123!").status_code, 302)
        response = self.client.get("/team")
        self.assertIn(b"FT_01", response.data)
        self.assertEqual(self.client.get("/admin").status_code, 403)

    def test_team_dashboard_roster_includes_leader_and_counts_them(self):
        with self.app.app_context():
            team = Team(team_code="FT_99", leader_name="Visible Team Leader")
            db.session.add(team)
            db.session.flush()
            leader = User(
                username="team_list_leader",
                role="team_leader",
                display_name="Visible Team Leader",
                team_id=team.id,
            )
            leader.set_password("Leader123!")
            db.session.add(leader)
            db.session.add_all([
                TeamMember(
                    team_id=team.id,
                    full_name=f"Roster Student {index}",
                    prn=f"LISTTEST00{index}",
                )
                for index in range(1, 4)
            ])
            db.session.commit()

        self.assertEqual(
            self.login("team_list_leader", "Leader123!").status_code,
            302,
        )
        response = self.client.get("/team")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"4 in your team", response.data)
        self.assertIn(b"Visible Team Leader", response.data)
        self.assertIn(b"Username: team_list_leader", response.data)
        self.assertIn(b"Team Leader", response.data)
        self.assertIn(b"Roster Student 3", response.data)

    def test_team_rosters_do_not_duplicate_a_registered_team_leader(self):
        with self.app.app_context():
            team = Team(team_code="FT_99", leader_name="Visible Team Leader")
            db.session.add(team)
            db.session.flush()
            leader = User(
                username="roster_duplicate_leader",
                role="team_leader",
                display_name="Visible Team Leader",
                team_id=team.id,
            )
            leader.set_password("Leader123!")
            db.session.add(leader)
            db.session.add_all([
                TeamMember(
                    team_id=team.id,
                    full_name=" visible team leader ",
                    prn="MATCHLEADER001",
                    user=leader,
                ),
                TeamMember(
                    team_id=team.id,
                    full_name="Other Student",
                    prn="MATCHLEADER002",
                ),
            ])
            db.session.commit()
            team_id = team.id

        self.assertEqual(
            self.login("roster_duplicate_leader", "Leader123!").status_code,
            302,
        )
        dashboard_response = self.client.get("/team")
        self.assertEqual(dashboard_response.status_code, 200)
        dashboard_text = dashboard_response.get_data(as_text=True)
        dashboard_roster = dashboard_text.split(
            "<h3>Registered students</h3>", 1
        )[1].split("</section>", 1)[0]
        self.assertIn("2 in your team", dashboard_roster)
        self.assertEqual(dashboard_roster.count("Visible Team Leader"), 1)
        self.assertIn("MATCHLEADER001", dashboard_roster)
        self.assertIn("Team Leader", dashboard_roster)

        admin_client = self.app.test_client()
        self.assertEqual(
            admin_client.post("/login", data={
                "username": "admin",
                "password": "Admin@12345!",
                "role": "admin",
            }).status_code,
            302,
        )
        details_response = admin_client.get(f"/teams/{team_id}/details")
        self.assertEqual(details_response.status_code, 200)
        details_text = details_response.get_data(as_text=True)
        members_roster = details_text.split(
            '<h4 class="mt-4">Members · 2</h4>', 1
        )[1].split("</section>", 1)[0]
        self.assertEqual(members_roster.count("Visible Team Leader"), 1)
        self.assertIn("MATCHLEADER001", members_roster)
        self.assertIn("Team Leader", members_roster)

    def test_leaders_and_members_cannot_manage_team_members(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            member_user = User(username="roster_member", role="team_member", team_id=team.id)
            member_user.set_password("MemberPassword123!")
            db.session.add(TeamMember(
                team_id=team.id,
                full_name="Roster Member",
                prn="ROSTER001",
                user=member_user,
            ))
            db.session.commit()
            member_id = TeamMember.query.filter_by(prn="ROSTER001").one().id

        self.assertEqual(self.login("FT_01", "ChangeMe123!").status_code, 302)
        leader_dashboard = self.client.get("/team")
        self.assertEqual(leader_dashboard.status_code, 200)
        self.assertNotIn(b"People make the project", leader_dashboard.data)
        self.assertNotIn(b"Add team member", leader_dashboard.data)
        self.assertEqual(self.client.post(
            "/team/members",
            data={"full_name": "Unauthorized", "prn": "UNAUTHORIZED001"},
        ).status_code, 403)
        self.assertEqual(self.client.post(
            f"/team/members/{member_id}",
            data={"full_name": "Unauthorized"},
        ).status_code, 403)

        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "roster_member",
            "password": "MemberPassword123!",
            "role": "team_member",
        }).status_code, 302)
        member_dashboard = member_client.get("/member")
        self.assertEqual(member_dashboard.status_code, 200)
        self.assertNotIn(b"People make the project", member_dashboard.data)
        self.assertEqual(member_client.post(
            "/team/members",
            data={"full_name": "Unauthorized", "prn": "UNAUTHORIZED002"},
        ).status_code, 403)
        with self.app.app_context():
            self.assertEqual(TeamMember.query.count(), 1)
            self.assertEqual(TeamMemberChangeRequest.query.count(), 0)

    def test_admin_approval_required_for_staff_roster_changes(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            coordinator = User(
                username="roster_coordinator",
                role="coordinator",
                display_name="Roster Coordinator",
            )
            coordinator.set_password("CoordinatorPassword123!")
            db.session.add(coordinator)
            db.session.flush()
            db.session.add(CoordinatorTeamAssignment(
                coordinator_id=coordinator.id,
                team_id=team.id,
            ))
            db.session.commit()
            team_id = team.id

        self.assertEqual(self.login("roster_coordinator", "CoordinatorPassword123!").status_code, 302)
        request_response = self.client.post(
            "/team/members",
            data={
                "team_id": team_id,
                "full_name": "Asha Student",
                "prn": "PRN/2026/001",
                "roll_number": "12",
                "department": "Computer Science and Engineering",
                "year": "FY",
                "division": "A",
                "email": "asha@example.edu",
                "phone": "9000000000",
            },
        )
        self.assertEqual(request_response.status_code, 302)
        with self.app.app_context():
            change_request = TeamMemberChangeRequest.query.one()
            self.assertEqual(change_request.status, "Pending")
            self.assertIsNone(TeamMember.query.filter_by(prn="PRN/2026/001").first())
            request_id = change_request.id

        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        approved = admin_client.post(
            f"/admin/team-member-requests/{request_id}",
            data={
                "decision": "approve",
                "username": "admin_assigned_student",
                "password": "TemporaryPass123!",
            },
        )
        self.assertEqual(approved.status_code, 302)
        with self.app.app_context():
            member = TeamMember.query.filter_by(prn="PRN/2026/001").one()
            self.assertEqual(member.user.username, "admin_assigned_student")
            self.assertNotEqual(member.user.username, member.prn)
            member_id = member.id
            member_user_id = member.user_id
            self.assertEqual(member.user.role, "team_member")
            self.assertEqual(member.user.team_id, team_id)

        coordinator_client = self.app.test_client()
        self.assertEqual(coordinator_client.post("/login", data={
            "username": "roster_coordinator",
            "password": "CoordinatorPassword123!",
            "role": "coordinator",
        }).status_code, 302)
        edit_response = coordinator_client.post(
            f"/team/members/{member_id}",
            data={
                "full_name": "Asha Updated",
                "prn": "PRN/2026/001",
                "roll_number": "13",
                "department": "Computer Science and Engineering",
                "year": "SY",
                "division": "B",
                "email": "asha-updated@example.edu",
                "phone": "9000000001",
            },
        )
        self.assertEqual(edit_response.status_code, 302)
        with self.app.app_context():
            change_request = TeamMemberChangeRequest.query.filter_by(
                action="update"
            ).one()
            self.assertEqual(change_request.status, "Pending")
            self.assertEqual(db.session.get(TeamMember, member_id).full_name, "Asha Student")
            edit_request_id = change_request.id

        admin_client.post(
            f"/admin/team-member-requests/{edit_request_id}",
            data={"decision": "approve"},
        )
        with self.app.app_context():
            member = db.session.get(TeamMember, member_id)
            self.assertEqual(member.full_name, "Asha Updated")
            self.assertEqual(member.year, "SY")
            self.assertEqual(member.user.email, "asha-updated@example.edu")

        coordinator_client.post(
            f"/team/members/{member_id}",
            data={"action": "remove"},
        )
        with self.app.app_context():
            removal_request_id = TeamMemberChangeRequest.query.filter_by(
                action="remove"
            ).one().id
            self.assertTrue(db.session.get(TeamMember, member_id).active)
        admin_client.post(
            f"/admin/team-member-requests/{removal_request_id}",
            data={"decision": "approve"},
        )
        with self.app.app_context():
            member = db.session.get(TeamMember, member_id)
            self.assertFalse(member.active)
            self.assertFalse(db.session.get(User, member_user_id).active)
            self.assertEqual(len(member.team.members), 0)

    def test_mentor_and_coordinator_additions_need_admin_credentials_and_approval(self):
        with self.app.app_context():
            teams = [
                Team(team_code="FT_98", name="Mentor-only group"),
                Team(team_code="FT_99", name="Coordinator-only group"),
            ]
            mentor = User(
                username="requesting_mentor",
                role="mentor",
                display_name="Requesting Mentor",
            )
            mentor.set_password("MentorPassword123!")
            coordinator = User(
                username="requesting_coordinator",
                role="coordinator",
                display_name="Requesting Coordinator",
            )
            coordinator.set_password("CoordinatorPassword123!")
            db.session.add_all([*teams, mentor, coordinator])
            db.session.flush()
            db.session.add_all([
                MentorTeamAssignment(mentor_id=mentor.id, team_id=teams[0].id),
                CoordinatorTeamAssignment(
                    coordinator_id=coordinator.id,
                    team_id=teams[1].id,
                ),
            ])
            team_ids = [team.id for team in teams]
            db.session.commit()

        requests = []
        for role, username, password, team_id, prn in (
            ("Mentor", "requesting_mentor", "MentorPassword123!", team_ids[0], "MENTORREQ001"),
            ("Coordinator", "requesting_coordinator", "CoordinatorPassword123!", team_ids[1], "COORDREQ001"),
        ):
            client = self.app.test_client()
            self.assertEqual(client.post("/login", data={
                "username": username,
                "password": password,
                "role": role.lower(),
            }).status_code, 302)
            dashboard = client.get(f"/role/{role}")
            self.assertIn(f"FT_{98 if role == 'Mentor' else 99}".encode(), dashboard.data)
            self.assertIn(b"Request a member addition", dashboard.data)
            self.assertNotIn(b'name="username"', dashboard.data)
            self.assertEqual(client.post("/team/members", data={
                "team_id": team_id,
                "full_name": f"{role} Requested Student",
                "prn": prn,
                "department": "Computer Science and Engineering",
                "year": "FY",
                "division": "A",
            }).status_code, 302)
            with self.app.app_context():
                change_request = TeamMemberChangeRequest.query.filter_by(
                    action="add",
                    prn=prn,
                ).one()
                self.assertEqual(change_request.status, "Pending")
                self.assertIsNone(User.query.filter_by(
                    username=f"{role.lower()}_assigned_student"
                ).first())
                self.assertIsNone(TeamMember.query.filter_by(prn=prn).first())
                requests.append(change_request.id)

        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        admin_dashboard = admin_client.get("/admin")
        self.assertIn(b"Admin-assigned username", admin_dashboard.data)
        self.assertIn(b"Temporary password", admin_dashboard.data)
        for index, request_id in enumerate(requests):
            username = (
                "mentor_assigned_student"
                if index == 0
                else "coordinator_assigned_student"
            )
            password = "AdminTemporary123!"
            self.assertEqual(admin_client.post(
                f"/admin/team-member-requests/{request_id}",
                data={
                    "decision": "approve",
                    "username": username,
                    "password": password,
                },
            ).status_code, 302)
            with self.app.app_context():
                account = User.query.filter_by(username=username).one()
                self.assertEqual(account.role, "team_member")
                self.assertTrue(account.check_password(password))
                self.assertEqual(
                    account.member_record.prn,
                    "MENTORREQ001" if index == 0 else "COORDREQ001",
                )

    def test_member_can_update_prn_without_changing_admin_assigned_username(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            member_user = User(
                username="admin_assigned_username",
                role="team_member",
                team_id=team.id,
                display_name="PRN Owner",
                prn="OLDPRN001",
            )
            member_user.set_password("MemberPassword123!")
            db.session.add(member_user)
            db.session.flush()
            member = TeamMember(
                team_id=team.id,
                full_name="PRN Owner",
                prn="OLDPRN001",
                department="Computer Science and Engineering",
                year="FY",
                division="A",
                user=member_user,
            )
            db.session.add(member)
            db.session.commit()
            member_id = member.id
            user_id = member_user.id

        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "admin_assigned_username",
            "password": "MemberPassword123!",
            "role": "team_member",
        }).status_code, 302)
        dashboard = member_client.get("/member")
        self.assertIn(b'name="prn"', dashboard.data)
        self.assertEqual(member_client.post("/member/profile", data={
            "prn": "NEWPRN001",
            "full_name": "PRN Owner",
            "roll_number": "",
            "department": "Computer Science and Engineering",
            "year": "FY",
            "division": "A",
            "email": "",
            "phone": "",
        }).status_code, 302)
        with self.app.app_context():
            user = db.session.get(User, user_id)
            member = db.session.get(TeamMember, member_id)
            self.assertEqual(user.username, "admin_assigned_username")
            self.assertEqual(user.prn, "NEWPRN001")
            self.assertEqual(member.prn, "NEWPRN001")

    def test_admin_can_correct_student_prn_and_duplicate_values_are_rejected(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            student = User(
                username="prn_correction_student",
                role="team_member",
                display_name="PRN Correction Student",
                team_id=team.id,
                prn="OLDPRN001",
            )
            student.set_password("StudentPassword123!")
            duplicate = TeamMember(
                team_id=team.id,
                full_name="Existing PRN Owner",
                prn="TAKENPRN001",
            )
            duplicate_account = User(
                username="prn_duplicate_account",
                role="judge",
                prn="TAKENPRN002",
                display_name="Duplicate Account Owner",
            )
            duplicate_account.set_password("DuplicatePassword123!")
            db.session.add_all([student, duplicate, duplicate_account])
            db.session.flush()
            member = TeamMember(
                team_id=team.id,
                full_name="PRN Correction Student",
                prn="OLDPRN001",
                user=student,
            )
            db.session.add(member)
            user_id = student.id
            db.session.commit()

        admin = self.app.test_client()
        self.assertEqual(admin.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        accounts = admin.get("/admin/users")
        self.assertIn(b"Edit PRN", accounts.data)
        duplicate_member_response = admin.post(
            f"/admin/users/{user_id}/prn",
            data={"prn": "TAKENPRN001"},
            follow_redirects=True,
        )
        self.assertEqual(duplicate_member_response.status_code, 200)
        self.assertIn(b"Existing PRN Owner", duplicate_member_response.data)
        self.assertIn(b"FT_01", duplicate_member_response.data)
        with self.app.app_context():
            student = db.session.get(User, user_id)
            self.assertEqual(student.prn, "OLDPRN001")
            self.assertEqual(student.member_record.prn, "OLDPRN001")

        duplicate_user_response = admin.post(
            f"/admin/users/{user_id}/prn",
            data={"prn": "TAKENPRN002"},
            follow_redirects=True,
        )
        self.assertEqual(duplicate_user_response.status_code, 200)
        self.assertIn(b"prn_duplicate_account", duplicate_user_response.data)
        self.assertIn(b"judge", duplicate_user_response.data)
        with self.app.app_context():
            student = db.session.get(User, user_id)
            self.assertEqual(student.prn, "OLDPRN001")
            self.assertEqual(student.member_record.prn, "OLDPRN001")

        self.assertEqual(admin.post(
            f"/admin/users/{user_id}/prn",
            data={"prn": "NEWPRN123"},
        ).status_code, 302)
        with self.app.app_context():
            student = db.session.get(User, user_id)
            self.assertEqual(student.username, "prn_correction_student")
            self.assertEqual(student.prn, "NEWPRN123")
            self.assertEqual(student.member_record.prn, "NEWPRN123")

    def test_admin_can_release_inactive_same_student_duplicate_prn_without_losing_attendance(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            admin_user = User.query.filter_by(username="admin").one()
            student = User(
                username="prn_orphan_correction_student",
                role="team_member",
                display_name="Shashank Jagdish Madur",
                team_id=team.id,
                prn="OLDPRN002",
            )
            student.set_password("StudentPassword123!")
            member = TeamMember(
                team_id=team.id,
                full_name="Shashank Jagdish Madur",
                prn="OLDPRN002",
                department="Computer Science and Engineering",
                year="SY",
                division="A",
                user=student,
            )
            stale_member = TeamMember(
                team_id=team.id,
                full_name="Shashank Madur",
                prn="TAKENPRN003",
                active=False,
            )
            db.session.add_all([member, stale_member])
            db.session.flush()
            stale_member_id = stale_member.id
            db.session.add(Attendance(
                member_id=stale_member.id,
                event_date=datetime(2026, 3, 11).date(),
                status="present",
                marked_by=admin_user.id,
            ))
            user_id = student.id
            db.session.commit()

        admin = self.app.test_client()
        self.assertEqual(admin.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        response = admin.post(
            f"/admin/users/{user_id}/prn",
            data={"prn": "TAKENPRN003"},
            follow_redirects=True,
        )
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"historical attendance was retained", response.data)

        with self.app.app_context():
            student = db.session.get(User, user_id)
            stale_member = db.session.get(TeamMember, stale_member_id)
            self.assertEqual(student.prn, "TAKENPRN003")
            self.assertEqual(student.member_record.prn, "TAKENPRN003")
            self.assertEqual(stale_member.prn, f"ARCHIVED-{stale_member_id}")
            self.assertFalse(stale_member.active)
            self.assertEqual(
                Attendance.query.filter_by(member_id=stale_member_id).count(),
                1,
            )

    def test_admin_can_edit_complete_member_profile_and_team(self):
        with self.app.app_context():
            teams = Team.query.filter(
                Team.team_code.in_(["FT_01", "FT_02"])
            ).all()
            team_ids = {team.team_code: team.id for team in teams}
            old_assignment = PhaseTeamAssignment.query.filter_by(
                team_id=team_ids["FT_01"]
            ).join(ProjectPhase).first()
            new_assignment = PhaseTeamAssignment.query.filter_by(
                team_id=team_ids["FT_02"]
            ).join(ProjectPhase).first()
            student = User(
                username="profile_edit_member",
                role="team_member",
                display_name="Old Member Name",
                team_id=team_ids["FT_01"],
                prn="PROFILEEDIT001",
                email="old@example.test",
            )
            student.set_password("ProfileEdit123!")
            member = TeamMember(
                team_id=team_ids["FT_01"],
                full_name="Old Member Name",
                prn="PROFILEEDIT001",
                department="Computer Science and Engineering",
                year="FY",
                division="A",
                user=student,
            )
            db.session.add(member)
            db.session.flush()
            db.session.add(PhaseUserAssignment(
                phase_team_assignment_id=old_assignment.id,
                user_id=student.id,
                role="team_member",
            ))
            user_id = student.id
            old_assignment_id = old_assignment.id
            new_assignment_id = new_assignment.id
            db.session.commit()

        admin = self.app.test_client()
        self.assertEqual(admin.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        accounts = admin.get("/admin/users")
        self.assertIn(b"Edit profile", accounts.data)
        self.assertIn(b'name="roll_number"', accounts.data)

        rejected_duplicate_username = admin.post(
            f"/admin/users/{user_id}/profile",
            data={
                "username": "admin",
                "display_name": "Updated Member",
                "role": "team_member",
                "team_id": str(team_ids["FT_02"]),
                "prn": "PROFILEEDIT002",
                "department": "Computer Science and Engineering",
                "year": "SY",
                "division": "B",
            },
        )
        self.assertEqual(rejected_duplicate_username.status_code, 302)
        with self.app.app_context():
            self.assertEqual(
                db.session.get(User, user_id).username,
                "profile_edit_member",
            )

        updated = admin.post(
            f"/admin/users/{user_id}/profile",
            data={
                "username": "profile_edit_member_new",
                "display_name": "Updated Member Name",
                "role": "team_member",
                "team_id": str(team_ids["FT_02"]),
                "prn": "PROFILEEDIT002",
                "roll_number": "R-42",
                "department": "Computer Science and Engineering",
                "year": "SY",
                "division": "B",
                "email": "updated@example.test",
                "phone": "+1 555 0100",
            },
        )
        self.assertEqual(updated.status_code, 302)
        with self.app.app_context():
            student = db.session.get(User, user_id)
            member = student.member_record
            self.assertEqual(student.username, "profile_edit_member_new")
            self.assertEqual(student.display_name, "Updated Member Name")
            self.assertEqual(student.team_id, team_ids["FT_02"])
            self.assertEqual(student.prn, "PROFILEEDIT002")
            self.assertEqual(student.email, "updated@example.test")
            self.assertEqual(student.phone, "+1 555 0100")
            self.assertEqual(member.team_id, team_ids["FT_02"])
            self.assertEqual(member.full_name, "Updated Member Name")
            self.assertEqual(member.prn, "PROFILEEDIT002")
            self.assertEqual(member.roll_number, "R-42")
            self.assertEqual(member.year, "SY")
            self.assertEqual(member.division, "B")
            self.assertIsNone(PhaseUserAssignment.query.filter_by(
                phase_team_assignment_id=old_assignment_id,
                user_id=user_id,
                role="team_member",
            ).first())
            self.assertIsNotNone(PhaseUserAssignment.query.filter_by(
                phase_team_assignment_id=new_assignment_id,
                user_id=user_id,
                role="team_member",
            ).first())

    def test_admin_profile_edit_changes_role_and_preserves_completed_roster_history(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            phase = ProjectPhase.query.filter_by(
                academic_year_id=AcademicYear.query.filter_by(
                    active=True
                ).first().id
            ).order_by(ProjectPhase.phase_number).first()
            assignment = PhaseTeamAssignment.query.filter_by(
                team_id=team.id,
                phase_id=phase.id,
            ).one()
            team_id = team.id
            phase_id = phase.id
            student = User(
                username="profile_role_change_member",
                role="team_member",
                display_name="Role Change Student",
                team_id=team.id,
                prn="ROLECHANGE001",
            )
            student.set_password("RoleChange123!")
            member = TeamMember(
                team_id=team.id,
                full_name="Role Change Student",
                prn="ROLECHANGE001",
                department="Computer Science and Engineering",
                year="FY",
                division="A",
                user=student,
            )
            db.session.add(member)
            db.session.flush()
            user_id = student.id
            assignment_id = assignment.id
            db.session.commit()

        admin = self.app.test_client()
        self.assertEqual(admin.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        missing_team = admin.post(
            f"/admin/users/{user_id}/profile",
            data={
                "username": "profile_role_change_member",
                "display_name": "Role Change Student",
                "role": "mentor",
                "email": "",
                "phone": "",
            },
        )
        self.assertEqual(missing_team.status_code, 302)
        with self.app.app_context():
            self.assertEqual(
                db.session.get(User, user_id).role,
                "team_member",
            )
        changed = admin.post(
            f"/admin/users/{user_id}/profile",
            data={
                "username": "profile_role_change_mentor",
                "display_name": "Role Change Student",
                "role": "mentor",
                "team_ids": [str(team_id)],
                "email": "mentor@example.test",
                "phone": "",
            },
        )
        self.assertEqual(changed.status_code, 302)
        with self.app.app_context():
            student = db.session.get(User, user_id)
            self.assertEqual(student.role, "mentor")
            self.assertIsNone(student.team_id)
            self.assertFalse(student.member_record.active)
            self.assertIsNotNone(MentorTeamAssignment.query.filter_by(
                mentor_id=user_id,
                team_id=team_id,
            ).first())
            self.assertIsNotNone(PhaseUserAssignment.query.filter_by(
                phase_team_assignment_id=assignment_id,
                user_id=user_id,
                role="mentor",
            ).first())

            db.session.get(ProjectPhase, phase_id).completed = True
            db.session.commit()

        blocked_role_change = admin.post(
            f"/admin/users/{user_id}/profile",
            data={
                "username": "profile_role_change_mentor",
                "display_name": "Role Change Student",
                "role": "coordinator",
                "team_ids": [str(team_id)],
                "email": "mentor@example.test",
                "phone": "",
            },
        )
        self.assertEqual(blocked_role_change.status_code, 302)
        with self.app.app_context():
            self.assertEqual(db.session.get(User, user_id).role, "mentor")
            self.assertIsNotNone(PhaseUserAssignment.query.filter_by(
                phase_team_assignment_id=assignment_id,
                user_id=user_id,
                role="mentor",
            ).first())

    def test_admin_delete_member_removes_roster_entry_and_disables_login(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            member_user = User(
                username="roster_delete_member",
                role="team_member",
                team_id=team.id,
                display_name="Roster Delete Member",
            )
            member_user.set_password("MemberPassword123!")
            member = TeamMember(
                team_id=team.id,
                full_name="Roster Delete Member",
                prn="ROSTERDELETE001",
                user=member_user,
            )
            db.session.add(member)
            db.session.commit()
            member_id = member.id
            member_user_id = member_user.id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        teams_page = self.client.get("/admin/teams")
        self.assertIn(b"Delete member", teams_page.data)
        self.assertEqual(self.client.post(
            f"/admin/team-members/{member_id}/remove"
        ).status_code, 302)
        with self.app.app_context():
            member = db.session.get(TeamMember, member_id)
            self.assertFalse(member.active)
            self.assertNotIn(member, member.team.members)
            self.assertFalse(db.session.get(User, member_user_id).active)

    def test_admin_can_create_team_leader_and_member_for_selected_team(self):
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        with self.app.app_context():
            teams = Team.query.filter(Team.team_code.in_(["FT_01", "FT_02"])).order_by(Team.team_code).all()
            team_ids = {team.team_code: team.id for team in teams}

        leader_response = self.client.post("/admin/users", data={
            "username": "custom_ft_leader",
            "display_name": "Custom Team Leader",
            "role": "team_leader",
            "team_id": str(team_ids["FT_02"]),
            "password": "LeaderPass12",
        })
        self.assertEqual(leader_response.status_code, 302)
        member_response = self.client.post("/admin/users", data={
            "username": "custom_ft_member",
            "display_name": "Custom Team Member",
            "role": "team_member",
            "team_id": str(team_ids["FT_02"]),
            "full_name": "Custom Team Member",
            "prn": "CUSTOM002",
            "department": "Computer Science and Engineering",
            "year": "FY",
            "division": "B",
            "password": "MemberPass1!",
        })
        self.assertEqual(member_response.status_code, 302)

        with self.app.app_context():
            leader = User.query.filter_by(username="custom_ft_leader").one()
            member_account = User.query.filter_by(username="custom_ft_member").one()
            member = TeamMember.query.filter_by(user_id=member_account.id).one()
            self.assertEqual(leader.team_id, team_ids["FT_02"])
            self.assertEqual(member_account.team_id, team_ids["FT_02"])
            self.assertEqual(member.team_id, team_ids["FT_02"])
            self.assertEqual(member.prn, "CUSTOM002")
            self.assertEqual(member.department, "Computer Science and Engineering")
            self.assertEqual(member.year, "FY")
            self.assertEqual(member.division, "B")
            self.assertEqual(member_account.prn, "CUSTOM002")
            self.assertEqual(member_account.academic_year, "FY")
            self.assertEqual(member_account.division, "B")
        accounts_page = self.client.get("/admin/users")
        self.assertIn(b"Search accounts", accounts_page.data)
        self.assertIn(b"PRN number", accounts_page.data)
        self.assertIn(b"data-account-search=", accounts_page.data)
        self.assertIn(b"CUSTOM002", accounts_page.data)
        self.assertIn(b"Computer Science and Engineering", accounts_page.data)
        self.assertIn(b"Division B", accounts_page.data)

    def test_existing_username_updates_only_when_both_role_and_password_change(self):
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        with self.app.app_context():
            teams = Team.query.filter(
                Team.team_code.in_(["FT_01", "FT_02", "FT_03"])
            ).all()
            team_ids = {team.team_code: team.id for team in teams}
        initial = {
            "username": "role_change_user",
            "display_name": "Role Change User",
            "role": "mentor",
            "team_ids": [str(team_ids["FT_01"]), str(team_ids["FT_02"])],
            "password": "InitPass12",
        }
        self.assertEqual(self.client.post("/admin/users", data=initial).status_code, 302)

        same_role = dict(initial, password="Changed1234")
        self.client.post("/admin/users", data=same_role)
        same_password = dict(
            initial,
            role="coordinator",
            team_ids=[str(team_ids["FT_03"])],
        )
        self.client.post("/admin/users", data=same_password)
        with self.app.app_context():
            account = User.query.filter_by(username="role_change_user").one()
            self.assertEqual(account.role, "mentor")
            self.assertTrue(account.check_password("InitPass12"))

        updated = dict(
            initial,
            role="coordinator",
            team_ids=[str(team_ids["FT_03"])],
            password="NewRole1234",
        )
        self.client.post("/admin/users", data=updated)
        with self.app.app_context():
            account = User.query.filter_by(username="role_change_user").one()
            self.assertEqual(account.role, "coordinator")
            self.assertTrue(account.check_password("NewRole1234"))
            self.assertEqual(
                {assignment.team_id for assignment in account.coordinator_team_assignments},
                {team_ids["FT_03"]},
            )
            self.assertEqual(account.mentor_team_assignments, [])

    def test_admin_dashboard_member_count_includes_team_leader(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team.leader_name = "Dashboard Team Leader"
            db.session.add_all(
                [
                    TeamMember(
                        team_id=team.id,
                        full_name=f"Dashboard Member {index}",
                        prn=f"DASHBOARD-MEMBER-{index}",
                    )
                    for index in range(1, 4)
                ]
            )
            db.session.commit()

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.get("/admin")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b'data-label="Members">4</td>', response.data)
        self.assertIn(
            b'<h2>4</h2><div class="stat-label">Members</div>',
            response.data,
        )
        members_response = self.client.get("/admin/overview/members")
        self.assertEqual(members_response.status_code, 200)
        self.assertIn(b"Dashboard Team Leader", members_response.data)
        self.assertIn(b"<td>Team Leader</td>", members_response.data)

    def test_admin_dashboard_does_not_count_registered_leader_twice(self):
        with self.app.app_context():
            team = Team(team_code="FT_99", leader_name="Registered Team Leader")
            db.session.add(team)
            db.session.flush()
            db.session.add_all([
                TeamMember(
                    team_id=team.id,
                    full_name="registered team leader",
                    prn="ADMINLEADER001",
                ),
                TeamMember(
                    team_id=team.id,
                    full_name="Another Registered Student",
                    prn="ADMINLEADER002",
                ),
            ])
            db.session.commit()

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.get("/admin")
        self.assertEqual(response.status_code, 200)
        team_row = next(
            row for row in response.data.split(b"<tr>")
            if b">FT_99</strong>" in row
        )
        self.assertIn(b'data-label="Members">2</td>', team_row)
        self.assertIn(
            b'<h2>2</h2><div class="stat-label">Members</div>',
            response.data,
        )
        members_response = self.client.get("/admin/overview/members")
        team_member_rows = [
            row for row in members_response.data.split(b"<tr>")
            if b"<td>FT_99</td>" in row
        ]
        self.assertEqual(len(team_member_rows), 2)
        self.assertTrue(
            any(b"<td>Team Leader</td>" in row for row in team_member_rows)
        )
        teams_response = self.client.get("/admin/overview/teams")
        self.assertEqual(teams_response.status_code, 200)
        team_row = next(
            row for row in teams_response.data.split(b"<tr>")
            if b"<strong>FT_99</strong>" in row
        )
        self.assertIn(b"<td>2</td>", team_row)

    def test_coordinator_dashboard_member_count_includes_unregistered_leader(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team.leader_name = "Dashboard Team Leader"
            db.session.add_all(
                [
                    TeamMember(
                        team_id=team.id,
                        full_name=f"Dashboard Member {index}",
                        prn=f"COORDINATOR-DASHBOARD-{index}",
                    )
                    for index in range(1, 4)
                ]
            )
            coordinator = User(
                username="dashboard_count_coordinator",
                role="coordinator",
                display_name="Dashboard Count Coordinator",
            )
            coordinator.set_password("Coordinator123!")
            leader = User(
                username="dashboard_count_leader",
                role="team_leader",
                display_name="Dashboard Team Leader",
                team_id=team.id,
                prn="COORDINATOR-LEADER-PRN",
                roll_number="12",
                email="leader@example.edu",
                phone="1234567890",
                department="Computer Science",
                academic_year="TY",
                division="A",
            )
            leader.set_password("Leader123!")
            db.session.add_all([coordinator, leader])
            db.session.flush()
            db.session.add(
                CoordinatorTeamAssignment(
                    coordinator_id=coordinator.id,
                    team_id=team.id,
                )
            )
            db.session.commit()

        self.assertEqual(
            self.login("dashboard_count_coordinator", "Coordinator123!").status_code,
            302,
        )
        response = self.client.get("/role/Coordinator")
        self.assertEqual(response.status_code, 200)
        dashboard_text = response.get_data(as_text=True)
        self.assertIn(
            '<h2>4</h2><div class="stat-label">Registered students</div>',
            dashboard_text,
        )
        self.assertIn("TEAM MEMBERS · 4", dashboard_text)
        self.assertIn("Dashboard Team Leader", dashboard_text)
        self.assertIn(
            "Team Leader · Username: dashboard_count_leader",
            dashboard_text,
        )
        self.assertIn("COORDINATOR-LEADER-PRN · Roll 12", dashboard_text)
        self.assertIn("leader@example.edu", dashboard_text)
        self.assertIn("Phone: 1234567890", dashboard_text)
        self.assertEqual(dashboard_text.count("Request member detail changes"), 4)

    def test_team_leader_detail_changes_require_admin_approval(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team.leader_name = "Leader Before"
            coordinator = User(
                username="leader_edit_coordinator",
                role="coordinator",
                display_name="Leader Edit Coordinator",
            )
            coordinator.set_password("Coordinator123!")
            leader = User(
                username="leader_edit_account",
                role="team_leader",
                display_name="Leader Before",
                team_id=team.id,
                prn="LEADER-BEFORE-PRN",
                roll_number="10",
                department="Computer Science and Engineering",
                academic_year="FY",
                division="A",
            )
            leader.set_password("Leader123!")
            db.session.add_all([coordinator, leader])
            db.session.flush()
            db.session.add(
                CoordinatorTeamAssignment(
                    coordinator_id=coordinator.id,
                    team_id=team.id,
                )
            )
            db.session.commit()
            team_id = team.id
            leader_id = leader.id

        coordinator_client = self.app.test_client()
        self.assertEqual(coordinator_client.post("/login", data={
            "username": "leader_edit_coordinator",
            "password": "Coordinator123!",
            "role": "coordinator",
        }).status_code, 302)
        response = coordinator_client.post(
            f"/teams/{team_id}/leader-details",
            data={
                "full_name": "Leader After",
                "prn": "LEADER-AFTER-PRN",
                "roll_number": "11",
                "department": "Computer Science and Engineering",
                "year": "SY",
                "division": "B",
                "email": "leader-after@example.edu",
                "phone": "9000000011",
            },
        )
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            change_request = TeamMemberChangeRequest.query.one()
            self.assertEqual(change_request.action, "update_leader")
            self.assertIsNone(change_request.member_id)
            self.assertEqual(change_request.leader_user_id, leader_id)
            self.assertEqual(
                db.session.get(User, leader_id).display_name,
                "Leader Before",
            )
            request_id = change_request.id

        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        admin_dashboard = admin_client.get("/admin")
        self.assertIn(b"Update team leader", admin_dashboard.data)
        self.assertIn(b"Leader After", admin_dashboard.data)
        approval = admin_client.post(
            f"/admin/team-member-requests/{request_id}",
            data={"decision": "approve"},
        )
        self.assertEqual(approval.status_code, 302)
        with self.app.app_context():
            leader = db.session.get(User, leader_id)
            team = db.session.get(Team, team_id)
            change_request = db.session.get(TeamMemberChangeRequest, request_id)
            self.assertEqual(leader.display_name, "Leader After")
            self.assertEqual(leader.prn, "LEADER-AFTER-PRN")
            self.assertEqual(leader.academic_year, "SY")
            self.assertEqual(team.leader_name, "Leader After")
            self.assertEqual(team.year, "SY")
            self.assertEqual(change_request.status, "Approved")

    def test_admin_can_clear_exact_resolved_roster_history_without_changing_roster(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_27").one()
            coordinator = User(
                username="history_coordinator",
                role="coordinator",
                display_name="Prathamesh Patil",
            )
            coordinator.set_password("CoordinatorPass123!")
            db.session.add(coordinator)
            db.session.flush()
            db.session.add(
                CoordinatorTeamAssignment(
                    coordinator_id=coordinator.id,
                    team_id=team.id,
                )
            )
            members = {
                name: TeamMember(
                    team_id=team.id,
                    full_name=name,
                    prn=f"HISTORY-{index}",
                )
                for index, name in enumerate(
                    (
                        "Shreya Basawaraj Nandargi",
                        "Gayatri Subhash Teli",
                        "Anjali Satish Dindure",
                        "Sandeep Hiremath",
                    ),
                    start=1,
                )
            }
            db.session.add_all(members.values())
            db.session.flush()
            requests = [
                TeamMemberChangeRequest(
                    team_id=team.id,
                    requested_by=coordinator.id,
                    action=action,
                    status=status,
                    member=members.get(name) if action != "add" else None,
                    full_name=name if action == "add" else "",
                )
                for action, status, name in (
                    ("remove", "Approved", "Shreya Basawaraj Nandargi"),
                    ("remove", "Approved", "Gayatri Subhash Teli"),
                    ("remove", "Approved", "Anjali Satish Dindure"),
                    ("remove", "Approved", "Sandeep Hiremath"),
                    ("remove", "Rejected", "Gayatri Subhash Teli"),
                    ("update", "Rejected", "Sandeep Hiremath"),
                    ("update", "Rejected", "Shreya Basawaraj Nandargi"),
                    ("update", "Rejected", "Anjali Satish Dindure"),
                    ("add", "Rejected", "Gayatri Subhash Teli"),
                    ("update", "Rejected", "Sandeep Hiremath"),
                )
            ]
            pending_request = TeamMemberChangeRequest(
                team_id=team.id,
                requested_by=coordinator.id,
                action="update",
                status="Pending",
                member=members["Sandeep Hiremath"],
            )
            db.session.add_all(requests + [pending_request])
            db.session.commit()
            request_ids = [
                change_request.id
                for change_request in TeamMemberChangeRequest.query.filter_by(
                    requested_by=coordinator.id,
                    team_id=team.id,
                )
                .filter(TeamMemberChangeRequest.status.in_(("Approved", "Rejected")))
                .all()
            ]
            user_id = coordinator.id
            team_id = team.id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        users_page = self.client.get("/admin/users")
        self.assertEqual(users_page.status_code, 200)
        self.assertIn(b"Delete 10 FT_27 history rows", users_page.data)
        incomplete_selection = self.client.post(
            f"/admin/users/{user_id}/teams/{team_id}/roster-history",
            data={"request_ids": [str(request_id) for request_id in request_ids[:9]]},
        )
        self.assertEqual(incomplete_selection.status_code, 400)
        response = self.client.post(
            f"/admin/users/{user_id}/teams/{team_id}/roster-history",
            data={"request_ids": [str(request_id) for request_id in request_ids]},
        )
        self.assertEqual(response.status_code, 302)

        with self.app.app_context():
            remaining_requests = TeamMemberChangeRequest.query.filter_by(
                requested_by=user_id,
                team_id=team_id,
            ).all()
            self.assertEqual(len(remaining_requests), 1)
            self.assertEqual(remaining_requests[0].status, "Pending")
            self.assertEqual(
                TeamMember.query.filter_by(team_id=team_id, active=True).count(),
                4,
            )

    def test_admin_dashboard_shows_mentor_coordinator_counts_status_and_teams(self):
        with self.app.app_context():
            teams = Team.query.filter(
                Team.team_code.in_(["FT_01", "FT_02"])
            ).order_by(Team.team_code).all()
            mentor = User(
                username="dashboard_mentor",
                role="mentor",
                display_name="Dashboard Mentor",
                email="dashboard.mentor@example.edu",
                phone="+919876543210",
            )
            mentor.set_password("MentorPass12")
            coordinator = User(
                username="dashboard_coordinator",
                role="coordinator",
                display_name="Dashboard Coordinator",
                email="dashboard.coordinator@example.edu",
                active=False,
            )
            coordinator.set_password("CoordPass12")
            team_leader = User(
                username="dashboard_leader",
                role="team_leader",
                display_name="Dashboard Team Leader",
                email="dashboard.leader@example.edu",
                phone="+919123456780",
                team_id=teams[0].id,
            )
            team_leader.set_password("LeaderPass12")
            judge = User(
                username="dashboard_judge",
                role="judge",
                display_name="Dashboard Judge",
                email="dashboard.judge@example.edu",
            )
            judge.set_password("JudgePass12")
            db.session.add_all([mentor, coordinator, team_leader, judge])
            db.session.flush()
            db.session.add_all(
                [
                    MentorTeamAssignment(mentor_id=mentor.id, team_id=teams[0].id),
                    CoordinatorTeamAssignment(
                        coordinator_id=coordinator.id,
                        team_id=teams[1].id,
                    ),
                ]
            )
            db.session.commit()

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.get("/admin")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Mentors", response.data)
        self.assertIn(b"Coordinators", response.data)
        self.assertLess(
            response.data.index(b"Mentors"),
            response.data.index(b"Team portfolio"),
        )
        self.assertIn(b"Dashboard Mentor", response.data)
        self.assertIn(b"Dashboard Coordinator", response.data)
        self.assertIn(b"dashboard_mentor", response.data)
        self.assertIn(b"dashboard_coordinator", response.data)
        self.assertIn(b"All user accounts", response.data)
        self.assertIn(b"Open dashboard as", response.data)
        self.assertIn(b"Open as user", response.data)
        self.assertIn(b"View-only", response.data)
        self.assertIn(b"Full access", response.data)
        self.assertIn(b"dashboard.leader@example.edu", response.data)
        self.assertIn(b"dashboard.judge@example.edu", response.data)
        self.assertIn(b"dashboard.mentor@example.edu", response.data)
        self.assertIn(b"+919123456780", response.data)
        self.assertIn(b"Inactive", response.data)
        self.assertIn(b"FT_01", response.data)
        self.assertIn(b"FT_02", response.data)

    def test_admin_dashboard_shows_distinct_student_and_faculty_logins(self):
        with self.app.app_context():
            teams = Team.query.filter(
                Team.team_code.in_(["FT_01", "FT_02"])
            ).order_by(Team.team_code).all()
            student = User(
                username="login_count_student",
                role="team_member",
                display_name="Login Count Student",
                team_id=teams[0].id,
            )
            leader = User(
                username="login_count_leader",
                role="team_leader",
                display_name="Login Count Leader",
                team_id=teams[0].id,
            )
            mentor = User(
                username="login_count_mentor",
                role="mentor",
                display_name="Login Count Mentor",
            )
            coordinator = User(
                username="login_count_coordinator",
                role="coordinator",
                display_name="Login Count Coordinator",
            )
            judge = User(
                username="login_count_judge",
                role="judge",
                display_name="Login Count Judge",
            )
            accounts = [student, leader, mentor, coordinator, judge]
            for account in accounts:
                account.set_password("LoginCountTest123!")
            db.session.add_all(accounts)
            db.session.flush()
            db.session.add_all([
                AuditLog(user_id=student.id, action="Logged in"),
                AuditLog(user_id=student.id, action="Logged in"),
                AuditLog(
                    user_id=student.id,
                    action="Logged in",
                    created_at=datetime(2026, 12, 16, 10, 0),
                ),
                AuditLog(user_id=leader.id, action="Logged in"),
                AuditLog(user_id=mentor.id, action="Logged in"),
                AuditLog(user_id=coordinator.id, action="Logged in"),
                AuditLog(user_id=judge.id, action="Logged in"),
            ])
            db.session.commit()

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        dashboard = self.client.get("/admin")
        self.assertEqual(dashboard.status_code, 200)
        self.assertIn(b"View user activity", dashboard.data)
        self.assertIn(b'href="/account/history"', dashboard.data)
        self.assertIn(
            b'<h2>2</h2><div class="stat-label">Students logged in</div>',
            dashboard.data,
        )
        self.assertIn(
            b'<h2>3</h2><div class="stat-label">Faculty logged in</div>',
            dashboard.data,
        )
        activity = self.client.get("/account/history")
        self.assertEqual(activity.status_code, 200)
        self.assertIn(b"User activity history", activity.data)
        self.assertIn(b"Login Count Student", activity.data)
        self.assertIn(b"Logged in", activity.data)
        self.assertIn(b"16 Dec 2026, 03:30 PM IST", activity.data)

    def test_admin_can_download_complete_backup_with_database_exports_and_uploads(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            judge = User(username="backup_judge", role="judge")
            judge.set_password("BackupJudge123!")
            second_judge = User(username="backup_judge_two", role="judge")
            second_judge.set_password("BackupJudgeTwo123!")
            pending_judge = User(username="backup_pending_judge", role="judge")
            pending_judge.set_password("BackupPendingJudge123!")
            mentor = User(username="backup_mentor", role="mentor")
            mentor.set_password("BackupMentor123!")
            db.session.add_all([judge, second_judge, pending_judge, mentor])
            db.session.flush()
            db.session.add_all([
                AdminEvaluation(
                    team_id=team.id,
                    development=9,
                    total=9,
                    finalized=True,
                ),
                Evaluation(
                    team_id=team.id,
                    judge_id=judge.id,
                    problem=7,
                    total=7,
                    finalized=True,
                    approved=True,
                ),
                Evaluation(
                    team_id=team.id,
                    judge_id=second_judge.id,
                    problem=9,
                    total=9,
                    finalized=True,
                    approved=True,
                ),
                Evaluation(
                    team_id=team.id,
                    judge_id=pending_judge.id,
                    problem=10,
                    total=60,
                    finalized=True,
                    approved=False,
                ),
                MentorEvaluation(
                    team_id=team.id,
                    mentor_id=mentor.id,
                    development=6,
                    total=6,
                    status="Pending",
                ),
                TeamProblemStatement(
                    team_id=team.id,
                    filename="backup-problem-statement.pdf",
                    original_name="problem-statement.pdf",
                    uploaded_by="Backup Admin",
                    uploaded_by_role="admin",
                ),
            ])
            db.session.commit()
        marker_path = os.path.join(self.upload_dir.name, "backup-export-marker.txt")
        with open(marker_path, "w", encoding="utf-8") as marker_file:
            marker_file.write("uploaded event file")
        problem_statement_directory = os.path.join(
            self.upload_dir.name, "problem-statements"
        )
        os.makedirs(problem_statement_directory, exist_ok=True)
        problem_statement_path = os.path.join(
            problem_statement_directory, "backup-problem-statement.pdf"
        )
        with open(problem_statement_path, "wb") as statement_file:
            statement_file.write(b"%PDF-1.7\nbackup problem statement")
        try:
            anonymous_client = self.app.test_client()
            self.assertEqual(anonymous_client.get("/admin/data").status_code, 302)
            self.assertEqual(
                anonymous_client.get("/admin/data/backup").status_code,
                302,
            )
            self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
            data_page = self.client.get("/admin/data")
            self.assertEqual(data_page.status_code, 200)
            self.assertIn(b"Download complete backup", data_page.data)
            self.assertIn(b"Data & backups", self.client.get("/admin").data)
            response = self.client.get("/admin/data/backup")
            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.mimetype, "application/zip")
            with zipfile.ZipFile(io.BytesIO(response.data)) as backup:
                file_names = set(backup.namelist())
                self.assertIn(
                    "database/future_tech_innovision.sqlite",
                    file_names,
                )
                self.assertIn("database/schema.sql", file_names)
                self.assertIn("data/team.csv", file_names)
                self.assertIn("data/team_problem_statement.csv", file_names)
                self.assertIn("data/evaluation_question_marks.csv", file_names)
                self.assertIn(
                    "data/approved_evaluation_100_marks.csv", file_names
                )
                self.assertIn("uploads/backup-export-marker.txt", file_names)
                self.assertIn(
                    "uploads/problem-statements/backup-problem-statement.pdf",
                    file_names,
                )
                manifest = json.loads(backup.read("manifest.json"))
                self.assertTrue(manifest["database_snapshot_included"])
                self.assertEqual(
                    manifest["question_wise_score_export"],
                    "data/evaluation_question_marks.csv",
                )
                self.assertEqual(
                    manifest["approved_100_mark_evaluation_export"],
                    "data/approved_evaluation_100_marks.csv",
                )
                score_rows = list(csv.DictReader(io.StringIO(
                    backup.read("data/evaluation_question_marks.csv").decode("utf-8-sig")
                )))
                judge_problem_row = next(
                    row for row in score_rows
                    if row["evaluation_type"] == "judge"
                    and row["question"] == "Problem Identification & Relevance"
                )
                self.assertEqual(judge_problem_row["marks"], "7.0")
                self.assertEqual(judge_problem_row["maximum"], "8")
                admin_development_row = next(
                    row for row in score_rows
                    if row["evaluation_type"] == "admin"
                    and row["question"] == "Project Development & Progress"
                )
                self.assertEqual(admin_development_row["marks"], "9.0")
                mentor_development_row = next(
                    row for row in score_rows
                    if row["evaluation_type"] == "mentor"
                    and row["question"] == "Project Development & Progress"
                )
                self.assertEqual(mentor_development_row["marks"], "6.0")
                summary_rows = list(csv.DictReader(io.StringIO(
                    backup.read(
                        "data/approved_evaluation_100_marks.csv"
                    ).decode("utf-8-sig")
                )))
                team_score_row = next(
                    row for row in summary_rows if row["team_code"] == "FT_01"
                )
                self.assertEqual(team_score_row["approved_judge_count"], "2")
                self.assertEqual(
                    team_score_row["judge_problem_average_out_of_8"], "8.0"
                )
                self.assertEqual(team_score_row["judge_score_out_of_60"], "8.0")
                self.assertEqual(
                    team_score_row["admin_development_out_of_10"], "9.0"
                )
                self.assertEqual(team_score_row["admin_score_out_of_40"], "9.0")
                self.assertEqual(
                    team_score_row["approved_total_out_of_100"], "17.0"
                )
                self.assertEqual(team_score_row["completion_status"], "Complete")
                self.assertEqual(
                    manifest["password_hashes_in_user_csv"],
                    "redacted",
                )
                with tempfile.TemporaryDirectory() as snapshot_directory:
                    snapshot_path = os.path.join(
                        snapshot_directory, "database.sqlite"
                    )
                    with open(snapshot_path, "wb") as snapshot_file:
                        snapshot_file.write(
                            backup.read("database/future_tech_innovision.sqlite")
                        )
                    snapshot_connection = sqlite3.connect(snapshot_path)
                    try:
                        tables = {
                            row[0]
                            for row in snapshot_connection.execute(
                                "SELECT name FROM sqlite_master WHERE type='table'"
                            )
                        }
                        self.assertIn("team", tables)
                        self.assertIn("user", tables)
                    finally:
                        snapshot_connection.close()
                user_rows = list(
                    csv.DictReader(
                        io.StringIO(
                            backup.read("data/user.csv").decode("utf-8-sig")
                        )
                    )
                )
                admin_row = next(row for row in user_rows if row["username"] == "admin")
                self.assertEqual(admin_row["password_hash"], "")
        finally:
            if os.path.exists(marker_path):
                os.remove(marker_path)
            if os.path.exists(problem_statement_path):
                os.remove(problem_statement_path)

    def test_admin_team_details_show_project_files_and_evaluation_action(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team.registration_status = "Pending"
            team.project_title = "Team Details Project"
            team.abstract = "Project overview text"
            submission = TeamSubmission(
                team_id=team.id,
                submission_type="ppt",
                filename="presentation.pptx",
                original_name="Team Presentation.pptx",
            )
            video = ProjectVideo(team_id=team.id, filename="presentation.mp4")
            db.session.add_all([submission, video])
            db.session.commit()
            team_id = team.id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.get(f"/teams/{team_id}/details")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Team Details Project", response.data)
        self.assertIn(b"Project overview text", response.data)
        self.assertIn(b"Team Presentation.pptx", response.data)
        self.assertIn(b"Watch presentation video", response.data)
        self.assertIn(b"Enter / review admin marks", response.data)
        self.assertIn(b"Team registration status", response.data)
        self.assertIn(b"Current status: Pending", response.data)
        active_status_response = self.client.post(
            f"/admin/approve/{team_id}",
            data={"status": "Approved", "return_to": "team_details"},
            follow_redirects=True,
        )
        self.assertEqual(active_status_response.status_code, 200)
        self.assertIn(b"Current status: Active", active_status_response.data)
        self.assertIn(b"status updated to Active", active_status_response.data)
        with self.app.app_context():
            self.assertEqual(
                db.session.get(Team, team_id).registration_status,
                "Approved",
            )
        pending_status_response = self.client.post(
            f"/admin/approve/{team_id}",
            data={"status": "Pending", "return_to": "team_details"},
            follow_redirects=True,
        )
        self.assertEqual(pending_status_response.status_code, 200)
        self.assertIn(b"Current status: Pending", pending_status_response.data)
        evaluation_response = self.client.get(
            f"/admin/admin-evaluation/{team_id}"
        )
        self.assertEqual(evaluation_response.status_code, 200)
        self.assertIn(b"Team and project details", evaluation_response.data)
        self.assertIn(b"Team Presentation.pptx", evaluation_response.data)
        self.assertIn(b"Watch presentation video", evaluation_response.data)
        for section in ("teams", "pending-teams"):
            overview_response = self.client.get(f"/admin/overview/{section}")
            self.assertEqual(overview_response.status_code, 200)
            self.assertIn(
                f'href="/teams/{team_id}/details"><strong>FT_01'.encode(),
                overview_response.data,
            )

    def test_team_details_roster_includes_leader_in_total_and_list(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team.leader_name = "Team Details Leader"
            team.department = "Computer Science and Engineering"
            team.year = "TY"
            team.division = "B"
            team.email = "team-details-leader@example.test"
            team.phone = "555-0101"
            leader = User(
                username="team_details_leader",
                role="team_leader",
                display_name="Team Details Leader",
                team_id=team.id,
                prn="TEAMDETAILSLEADER001",
                roll_number="17",
            )
            leader.set_password("Leader123!")
            db.session.add(leader)
            db.session.add_all(
                [
                    TeamMember(
                        team_id=team.id,
                        full_name=f"Team Details Member {index}",
                        prn=f"TEAM-DETAILS-{index}",
                    )
                    for index in range(1, 4)
                ]
            )
            db.session.commit()
            team_id = team.id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.get(f"/teams/{team_id}/details")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Members \xc2\xb7 4", response.data)
        self.assertIn(b"Team Details Leader", response.data)
        self.assertIn(b"Team Leader", response.data)
        self.assertIn(b"Username: team_details_leader", response.data)
        self.assertIn(b"TEAMDETAILSLEADER001 \xc2\xb7 Roll 17", response.data)
        self.assertIn(
            b"Computer Science and Engineering \xc2\xb7 TY \xc2\xb7 Division B",
            response.data,
        )
        self.assertIn(b"team-details-leader@example.test", response.data)
        self.assertIn(b"Phone: 555-0101", response.data)
        for index in range(1, 4):
            self.assertIn(f"Team Details Member {index}".encode(), response.data)

    def test_public_home_and_domain_show_project_details_only_after_clicking(self):
        with self.app.app_context():
            domain = Domain.query.order_by(Domain.id).first()
            team = Team.query.filter_by(team_code="FT_01").one()
            team.domain_id = domain.id
            team.project_title = "Domain Details Project"
            team.leader_name = "Domain Leader"
            team.department = "Computer Science"
            team.year = "Third Year"
            team.email = "leader-private@example.test"
            team.phone = "leader-private-phone"
            team.abstract = "Public project abstract"
            phase_assignment = PhaseTeamAssignment.query.filter_by(
                team_id=team.id
            ).join(ProjectPhase).order_by(ProjectPhase.phase_number).first()
            phase_assignment.project_title = "Domain Details Project"
            phase_assignment.abstract = "Public project abstract"
            phase_assignment.problem_statement = "Public problem statement"
            phase_assignment.objectives = "Public project objectives"
            phase_assignment.technologies = "Python and Flask"
            member = TeamMember(
                team_id=team.id,
                full_name="Domain Member",
                prn="PRIVATEPRN01",
                email="member-private@example.test",
                phone="member-private-phone",
            )
            member_user = User(
                username="domain_member",
                role="team_member",
                display_name="Domain Member",
                team_id=team.id,
            )
            member_user.set_password("MemberPassword123!")
            mentor = User(
                username="domain_mentor",
                role="mentor",
                display_name="Assigned Domain Mentor",
            )
            mentor.set_password("MentorPassword123!")
            coordinator = User(
                username="domain_coordinator",
                role="coordinator",
                display_name="Assigned Domain Coordinator",
                email="coordinator-private@example.test",
                phone="coordinator-private-phone",
            )
            coordinator.set_password("CoordinatorPassword123!")
            leader = User.query.filter_by(
                team_id=team.id,
                role="team_leader",
            ).one()
            leader.display_name = "Domain Leader"
            judge = User(
                username="domain_judge",
                role="judge",
                display_name="Assigned Domain Judge",
            )
            judge.set_password("JudgePassword123!")
            draft_judge = User(
                username="draft_domain_judge",
                role="judge",
                display_name="Draft Domain Judge",
            )
            draft_judge.set_password("DraftJudgePassword123!")
            db.session.add_all([
                member,
                member_user,
                mentor,
                coordinator,
                judge,
                draft_judge,
            ])
            db.session.flush()
            member.user = member_user
            if not PhaseUserAssignment.query.filter_by(
                phase_team_assignment_id=phase_assignment.id,
                user_id=member_user.id,
                role="team_member",
            ).first():
                db.session.add(PhaseUserAssignment(
                    phase_team_assignment_id=phase_assignment.id,
                    user_id=member_user.id,
                    role="team_member",
                ))
            for participant, role in (
                (leader, "team_leader"),
                (leader, "team_member"),
                (mentor, "mentor"),
                (coordinator, "coordinator"),
            ):
                if not PhaseUserAssignment.query.filter_by(
                    phase_team_assignment_id=phase_assignment.id,
                    user_id=participant.id,
                    role=role,
                ).first():
                    db.session.add(PhaseUserAssignment(
                        phase_team_assignment_id=phase_assignment.id,
                        user_id=participant.id,
                        role=role,
                    ))
            db.session.add_all([
                MentorTeamAssignment(mentor_id=mentor.id, team_id=team.id),
                CoordinatorDomainAssignment(
                    coordinator_id=coordinator.id,
                    domain_id=domain.id,
                ),
                JudgeAssignment(judge_id=judge.id, team_id=team.id),
                Evaluation(
                    team_id=team.id,
                    judge_id=judge.id,
                    total=33,
                    finalized=True,
                    approved=True,
                ),
                AdminEvaluation(team_id=team.id, total=36, finalized=False),
                PhaseAdminEvaluation(
                    phase_team_assignment_id=phase_assignment.id,
                    total=36,
                    finalized=True,
                ),
                PhaseJudgeEvaluation(
                    phase_team_assignment_id=phase_assignment.id,
                    judge_id=judge.id,
                    total=33,
                    finalized=True,
                    approved=True,
                ),
                PhaseJudgeEvaluation(
                    phase_team_assignment_id=phase_assignment.id,
                    judge_id=draft_judge.id,
                    total=55,
                    finalized=True,
                    approved=False,
                ),
            ])
            domain_id = domain.id
            public_assignment_id = phase_assignment.id
            public_year_id = phase_assignment.phase.academic_year_id
            public_phase_id = phase_assignment.phase_id
            db.session.commit()

        home_page = self.client.get("/")
        self.assertIn(f"/domains/{domain_id}".encode(), home_page.data)
        self.assertIn(b"View all project details &amp; photos", home_page.data)
        self.assertIn(b"Domain Details Project", home_page.data)
        self.assertNotIn(b"Public project abstract", home_page.data)
        self.assertNotIn(b"Public problem statement", home_page.data)

        public_page = self.client.get(f"/domains/{domain_id}")
        self.assertEqual(public_page.status_code, 200)
        self.assertIn(b"Domain Details Project", public_page.data)
        self.assertIn(b"View all project details &amp; photos", public_page.data)
        self.assertIn(
            f"/projects/public/{public_assignment_id}?year_id={public_year_id}&amp;phase_id={public_phase_id}".encode(),
            public_page.data,
        )
        self.assertNotIn(b"Registered team members", public_page.data)
        self.assertNotIn(b"Domain Member", public_page.data)
        self.assertNotIn(b"Public project abstract", public_page.data)
        self.assertNotIn(b"Public problem statement", public_page.data)
        self.assertNotIn(b"Public project objectives", public_page.data)
        self.assertNotIn(b"Python and Flask", public_page.data)
        self.assertNotIn(b"leader-private@example.test", public_page.data)
        self.assertNotIn(b"Assigned Domain Mentor", public_page.data)
        self.assertNotIn(b"Assigned Domain Coordinator", public_page.data)
        self.assertNotIn(b"Assigned Domain Judge", public_page.data)
        self.assertNotIn(b"36.0 / 40", public_page.data)
        self.assertNotIn(b"33.0 / 60", public_page.data)
        self.assertNotIn(b"69.0 / 100", public_page.data)
        self.assertNotIn(b"PRIVATEPRN01", public_page.data)
        self.assertNotIn(b"domain_member", public_page.data)
        self.assertNotIn(b"member-private@example.test", public_page.data)
        self.assertNotIn(b"member-private-phone", public_page.data)
        self.assertNotIn(b"coordinator-private@example.test", public_page.data)
        self.assertNotIn(b"coordinator-private-phone", public_page.data)

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        admin_page = self.client.get(f"/domains/{domain_id}")
        self.assertIn(b"View all project details &amp; photos", admin_page.data)
        self.assertNotIn(b"PRIVATEPRN01", admin_page.data)
        self.assertNotIn(b"Domain Member", admin_page.data)
        self.assertNotIn(b"member-private@example.test", admin_page.data)
        self.assertNotIn(b"member-private-phone", admin_page.data)
        self.assertNotIn(b"Login: domain_member", admin_page.data)

        detail_page = self.app.test_client().get(
            f"/projects/public/{public_assignment_id}"
            f"?year_id={public_year_id}&phase_id={public_phase_id}"
        )
        self.assertEqual(detail_page.status_code, 200)
        self.assertIn(b"Public project abstract", detail_page.data)
        self.assertIn(b"Problem statement", detail_page.data)
        self.assertIn(b"Abstract", detail_page.data)
        self.assertIn(b"Problem statement (PS)", detail_page.data)
        self.assertIn(b"Public project objectives", detail_page.data)
        self.assertIn(b"Technologies used", detail_page.data)
        self.assertIn(b"Python and Flask", detail_page.data)
        self.assertIn(b"Domain Leader", detail_page.data)
        self.assertIn(b"Team Leader", detail_page.data)
        self.assertIn(b"Team Leader \xc2\xb7 Team Member", detail_page.data)
        self.assertIn(b"Domain Member", detail_page.data)
        self.assertIn(b"Team Member", detail_page.data)
        self.assertIn(b"Assigned Domain Mentor", detail_page.data)
        self.assertIn(b"Mentor", detail_page.data)
        self.assertIn(b"Assigned Domain Coordinator", detail_page.data)
        self.assertIn(b"Coordinator", detail_page.data)
        self.assertIn(b"69.0 / 100", detail_page.data)
        self.assertEqual(detail_page.data.count(b"Domain Leader"), 1)
        participant_positions = [
            detail_page.data.index(b"Domain Leader"),
            detail_page.data.index(b"Domain Member"),
            detail_page.data.index(b"Assigned Domain Coordinator"),
            detail_page.data.index(b"Assigned Domain Mentor"),
        ]
        self.assertEqual(participant_positions, sorted(participant_positions))
        self.assertNotIn(b"PRIVATEPRN01", detail_page.data)
        self.assertNotIn(b"domain_member", detail_page.data)
        self.assertNotIn(b"domain_mentor", detail_page.data)
        self.assertNotIn(b"domain_coordinator", detail_page.data)
        self.assertNotIn(b"member-private@example.test", detail_page.data)
        self.assertNotIn(b"coordinator-private@example.test", detail_page.data)
        self.assertNotIn(b"member-private-phone", detail_page.data)
        self.assertNotIn(b"coordinator-private-phone", detail_page.data)
        self.assertNotIn(b"33.0 / 60", detail_page.data)
        self.assertNotIn(b"36.0 / 40", detail_page.data)

    def test_public_project_detail_shows_empty_project_sections(self):
        with self.app.app_context():
            assignment = PhaseTeamAssignment.query.join(ProjectPhase).order_by(
                ProjectPhase.phase_number
            ).first()
            assignment.abstract = ""
            assignment.problem_statement = ""
            assignment.objectives = ""
            assignment.technologies = ""
            assignment_id = assignment.id
            year_id = assignment.phase.academic_year_id
            phase_id = assignment.phase_id
            db.session.commit()

        response = self.app.test_client().get(
            f"/projects/public/{assignment_id}?year_id={year_id}&phase_id={phase_id}"
        )
        self.assertEqual(response.status_code, 200)
        for label in (
            b"Abstract",
            b"Problem statement (PS)",
            b"Objectives",
            b"Technologies used",
        ):
            self.assertIn(label, response.data)
        self.assertEqual(response.data.count(b"Not provided yet."), 4)

    def test_public_project_detail_explains_unavailable_media_without_broken_links(self):
        with self.app.app_context():
            assignment = PhaseTeamAssignment.query.join(ProjectPhase).order_by(
                ProjectPhase.phase_number
            ).first()
            admin = User.query.filter_by(role="admin").first()
            photo = PhaseProjectPhoto(
                phase_team_assignment_id=assignment.id,
                filename="missing-public-prototype.png",
                original_name="prototype.png",
                uploaded_by=admin.id,
            )
            statement = PhaseProblemStatement(
                phase_team_assignment_id=assignment.id,
                filename="missing-public-statement.pdf",
                original_name="problem-statement.pdf",
                uploaded_by=admin.id,
            )
            db.session.add_all([photo, statement])
            db.session.commit()
            assignment_id = assignment.id
            photo_id = photo.id
            statement_id = statement.id
            year_id = assignment.phase.academic_year_id
            phase_id = assignment.phase_id

        response = self.app.test_client().get(
            f"/projects/public/{assignment_id}"
            f"?year_id={year_id}&phase_id={phase_id}"
        )
        self.assertEqual(response.status_code, 200)
        self.assertIn(
            b"Previously uploaded prototype photos are unavailable",
            response.data,
        )
        self.assertIn(
            b"uploaded problem statement PDF is unavailable",
            response.data,
        )
        self.assertNotIn(f"/project-photos/{photo_id}".encode(), response.data)
        self.assertNotIn(
            f"/project-problem-statements/{statement_id}".encode(),
            response.data,
        )

    def test_team_problem_statement_is_public_and_survives_upload_file_loss(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            assignment = PhaseTeamAssignment.query.filter_by(
                team_id=team.id
            ).join(ProjectPhase).order_by(ProjectPhase.phase_number).first()
            team_id = team.id
            assignment_id = assignment.id
            year_id = assignment.phase.academic_year_id
            phase_id = assignment.phase_id

        leader = self.app.test_client()
        self.assertEqual(leader.post("/login", data={
            "username": "FT_01",
            "password": "ChangeMe123!",
            "role": "team_leader",
        }).status_code, 302)
        pdf_data = b"%PDF-1.7\npublic team problem statement"
        upload = leader.post(
            f"/teams/{team_id}/problem-statements",
            data={"file": (io.BytesIO(pdf_data), "public-problem-statement.pdf")},
            content_type="multipart/form-data",
        )
        self.assertEqual(upload.status_code, 302)

        with self.app.app_context():
            statement = TeamProblemStatement.query.filter_by(
                team_id=team_id
            ).one()
            statement_id = statement.id
            filename = statement.filename
            self.assertEqual(statement.stored_content.data, pdf_data)
            os.remove(os.path.join(
                self.upload_dir.name, "problem-statements", filename
            ))
            other_assignment = PhaseTeamAssignment.query.filter(
                PhaseTeamAssignment.team_id != team_id,
                PhaseTeamAssignment.phase_id == phase_id,
            ).first()
            other_assignment_id = other_assignment.id

        public_client = self.app.test_client()
        detail = public_client.get(
            f"/projects/public/{assignment_id}"
            f"?year_id={year_id}&phase_id={phase_id}"
        )
        self.assertEqual(detail.status_code, 200)
        self.assertIn(b"public-problem-statement.pdf", detail.data)
        self.assertIn(
            (
                f"/projects/public/{assignment_id}/problem-statements/"
                f"{statement_id}"
            ).encode(),
            detail.data,
        )
        self.assertNotIn(
            b"uploaded problem statement PDF is unavailable", detail.data
        )

        public_pdf = public_client.get(
            f"/projects/public/{assignment_id}/problem-statements/{statement_id}"
            f"?year_id={year_id}&phase_id={phase_id}"
        )
        self.assertEqual(public_pdf.status_code, 200)
        self.assertEqual(public_pdf.data, pdf_data)
        self.assertTrue(public_pdf.headers["Content-Disposition"].startswith(
            "attachment;"
        ))
        unrelated_assignment_pdf = public_client.get(
            f"/projects/public/{other_assignment_id}/problem-statements/{statement_id}"
            f"?year_id={year_id}&phase_id={phase_id}"
        )
        self.assertEqual(unrelated_assignment_pdf.status_code, 404)

        admin = self.app.test_client()
        self.assertEqual(admin.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        backup_response = admin.get("/admin/data/backup")
        self.assertEqual(backup_response.status_code, 200)
        backup_path = (
            f"uploads/problem-statements/{statement_id}-"
            "public-problem-statement.pdf"
        )
        with zipfile.ZipFile(io.BytesIO(backup_response.data)) as backup:
            self.assertEqual(backup.read(backup_path), pdf_data)

    def test_existing_team_problem_statement_file_is_backfilled_to_database(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            filename = "existing-team-problem-statement.pdf"
            statement = TeamProblemStatement(
                team_id=team.id,
                filename=filename,
                original_name=filename,
                uploaded_by="Team Leader",
                uploaded_by_role="team_leader",
            )
            db.session.add(statement)
            db.session.commit()
            path = os.path.join(
                self.upload_dir.name, "problem-statements", filename
            )
            with open(path, "wb") as saved_pdf:
                saved_pdf.write(b"%PDF-1.7\nlegacy uploaded file")

            ensure_team_problem_statement_content()
            self.assertEqual(
                statement.stored_content.data,
                b"%PDF-1.7\nlegacy uploaded file",
            )

    def test_leader_prototype_photo_appears_in_public_and_assigned_dashboards(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team.domain_id = Domain.query.order_by(Domain.id).first().id
            assignment = PhaseTeamAssignment.query.filter_by(
                team_id=team.id
            ).join(ProjectPhase).order_by(ProjectPhase.phase_number).first()
            assignment.project_title = "Public photo project"
            assignment.abstract = "Leader's public project update"
            assignment.problem_statement = "Public problem statement"
            leader = User.query.filter_by(
                team_id=team.id,
                role="team_leader",
            ).one()
            member = User(
                username="photo_member",
                role="team_member",
                display_name="Private Photo Member",
                team_id=team.id,
            )
            member.set_password("PhotoMemberPassword123!")
            mentor = User(
                username="photo_mentor",
                role="mentor",
                display_name="Photo Mentor",
            )
            mentor.set_password("PhotoMentorPassword123!")
            coordinator = User(
                username="photo_coordinator",
                role="coordinator",
                display_name="Photo Coordinator",
            )
            coordinator.set_password("PhotoCoordinatorPassword123!")
            db.session.add_all([member, mentor, coordinator])
            db.session.flush()
            db.session.add_all([
                PhaseUserAssignment(
                    phase_team_assignment_id=assignment.id,
                    user_id=member.id,
                    role="team_member",
                ),
                PhaseUserAssignment(
                    phase_team_assignment_id=assignment.id,
                    user_id=mentor.id,
                    role="mentor",
                ),
                PhaseUserAssignment(
                    phase_team_assignment_id=assignment.id,
                    user_id=coordinator.id,
                    role="coordinator",
                ),
            ])
            assignment_id = assignment.id
            year_id = assignment.phase.academic_year_id
            phase_id = assignment.phase_id
            db.session.commit()

        leader_client = self.app.test_client()
        self.assertEqual(leader_client.post("/login", data={
            "username": "FT_01",
            "password": "ChangeMe123!",
            "role": "team_leader",
        }).status_code, 302)
        oversized_photo = leader_client.post(
            f"/projects/{assignment_id}/photos",
            data={
                "photo": (
                    io.BytesIO(
                        b"\x89PNG\r\n\x1a\n"
                        + b"x" * self.app.config["PROJECT_SHARED_MEDIA_MAX_BYTES"]
                    ),
                    "oversized.png",
                )
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(oversized_photo.status_code, 400)
        image_buffer = io.BytesIO()
        Image.new("RGB", (4, 4), color="blue").save(image_buffer, format="PNG")
        image_buffer.seek(0)
        second_image_buffer = io.BytesIO()
        Image.new("RGB", (5, 5), color="green").save(
            second_image_buffer,
            format="PNG",
        )
        second_image_buffer.seek(0)
        upload_response = leader_client.post(
            f"/projects/{assignment_id}/photos",
            data={
                "photos": [
                    (image_buffer, "prototype.png"),
                    (second_image_buffer, "prototype-two.png"),
                ]
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(upload_response.status_code, 302)
        too_many_images = []
        for index in range(7):
            buffer = io.BytesIO()
            Image.new("RGB", (4, 4), color="blue").save(buffer, format="PNG")
            buffer.seek(0)
            too_many_images.append((buffer, f"prototype-{index}.png"))
        too_many_response = leader_client.post(
            f"/projects/{assignment_id}/photos",
            data={"photos": too_many_images},
            content_type="multipart/form-data",
        )
        self.assertEqual(too_many_response.status_code, 400)

        with self.app.app_context():
            photos = PhaseProjectPhoto.query.filter_by(
                phase_team_assignment_id=assignment_id
            ).order_by(PhaseProjectPhoto.id).all()
            self.assertEqual(len(photos), 2)
            photo_id = photos[0].id

        public_client = self.app.test_client()
        public_home = public_client.get(
            f"/?year_id={year_id}&phase_id={phase_id}"
        )
        self.assertEqual(public_home.status_code, 200)
        self.assertIn(b"View all project details &amp; photos", public_home.data)
        self.assertIn(b"Public photo project", public_home.data)
        self.assertNotIn(b"Leader&#39;s public project update", public_home.data)
        self.assertNotIn(b"Public problem statement", public_home.data)
        self.assertNotIn(f"/project-photos/{photo_id}".encode(), public_home.data)
        public_gallery = public_client.get(
            f"/projects/public?year_id={year_id}&phase_id={phase_id}"
        )
        self.assertEqual(public_gallery.status_code, 200)
        self.assertIn(b"View all project details &amp; photos", public_gallery.data)
        self.assertIn(b"Public photo project", public_gallery.data)
        self.assertNotIn(b"Leader&#39;s public project update", public_gallery.data)
        self.assertNotIn(b"Public problem statement", public_gallery.data)
        self.assertNotIn(f"/project-photos/{photo_id}".encode(), public_gallery.data)
        self.assertIn(
            f"/projects/public/{assignment_id}?year_id={year_id}&amp;phase_id={phase_id}".encode(),
            public_gallery.data,
        )
        public_detail = public_client.get(
            f"/projects/public/{assignment_id}"
            f"?year_id={year_id}&phase_id={phase_id}"
        )
        self.assertEqual(public_detail.status_code, 200)
        self.assertIn(b"Leader's public project update", public_detail.data)
        self.assertIn(f"/project-photos/{photo_id}".encode(), public_detail.data)
        self.assertIn(b"Private Photo Member", public_detail.data)
        public_photo = public_client.get(f"/project-photos/{photo_id}")
        photo_bytes = public_photo.get_data()
        public_photo.close()
        self.assertEqual(public_photo.status_code, 200)
        self.assertTrue(photo_bytes.startswith(b"\x89PNG\r\n\x1a\n"))
        with self.app.app_context():
            photo = db.session.get(PhaseProjectPhoto, photo_id)
            os.remove(os.path.join(
                self.upload_dir.name, "prototype-photos", photo.filename
            ))
        photo_after_local_file_loss = public_client.get(
            f"/project-photos/{photo_id}"
        )
        self.assertEqual(photo_after_local_file_loss.status_code, 200)
        self.assertEqual(photo_after_local_file_loss.get_data(), photo_bytes)
        photo_after_local_file_loss.close()

        member_client = self.app.test_client()
        dashboard_cases = [
            (leader_client, "/team"),
            (member_client, "/member"),
            (self.app.test_client(), "/role/Mentor"),
            (self.app.test_client(), "/role/Coordinator"),
        ]
        credentials = [
            None,
            ("photo_member", "PhotoMemberPassword123!", "team_member"),
            ("photo_mentor", "PhotoMentorPassword123!", "mentor"),
            ("photo_coordinator", "PhotoCoordinatorPassword123!", "coordinator"),
        ]
        for (client, path), account in zip(dashboard_cases, credentials):
            if account:
                username, password, role = account
                self.assertEqual(client.post("/login", data={
                    "username": username,
                    "password": password,
                    "role": role,
                }).status_code, 302)
            dashboard = client.get(path)
            self.assertEqual(dashboard.status_code, 200)
            self.assertIn(f"/project-photos/{photo_id}".encode(), dashboard.data)
            if path in {"/team", "/member"}:
                self.assertIn(b"Upload 1", dashboard.data)
                self.assertIn(b"final prototype photos", dashboard.data)
            else:
                self.assertNotIn(b"Upload 1", dashboard.data)

        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        admin_dashboard = admin_client.get("/admin")
        self.assertEqual(admin_dashboard.status_code, 200)
        self.assertIn(f"/project-photos/{photo_id}".encode(), admin_dashboard.data)
        self.assertIn(b"Prototype photo for FT_01", admin_dashboard.data)
        self.assertIn(b"<strong>FT_01</strong>", admin_dashboard.data)
        backup_response = admin_client.get("/admin/data/backup")
        self.assertEqual(backup_response.status_code, 200)
        with zipfile.ZipFile(io.BytesIO(backup_response.data)) as backup:
            stored_photo_path = (
                f"uploads/prototype-photos/{photo_id}-prototype.png"
            )
            self.assertIn(stored_photo_path, backup.namelist())
            self.assertEqual(backup.read(stored_photo_path), photo_bytes)

        with self.app.app_context():
            assignment = db.session.get(PhaseTeamAssignment, assignment_id)
            assignment.phase.completed = True
            db.session.commit()
        for dashboard_client, dashboard_path in (
            (leader_client, "/team"),
            (member_client, "/member"),
        ):
            dashboard = dashboard_client.get(dashboard_path)
            self.assertEqual(dashboard.status_code, 200)
            self.assertNotIn(b"Upload 1", dashboard.data)

    def test_admin_assigned_staff_and_leader_can_delete_phase_photos(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            assignment = PhaseTeamAssignment.query.filter_by(
                team_id=team.id
            ).join(ProjectPhase).order_by(ProjectPhase.phase_number).first()
            leader = User.query.filter_by(
                team_id=team.id,
                role="team_leader",
            ).one()
            member = User(
                username="photo_delete_member",
                role="team_member",
                display_name="Photo Delete Member",
                team_id=team.id,
            )
            member.set_password("PhotoDeleteMember123!")
            mentor = User(
                username="photo_delete_mentor",
                role="mentor",
                display_name="Photo Delete Mentor",
            )
            mentor.set_password("PhotoDeleteMentor123!")
            coordinator = User(
                username="photo_delete_coordinator",
                role="coordinator",
                display_name="Photo Delete Coordinator",
            )
            coordinator.set_password("PhotoDeleteCoordinator123!")
            db.session.add_all([member, mentor, coordinator])
            db.session.flush()
            db.session.add_all([
                PhaseUserAssignment(
                    phase_team_assignment_id=assignment.id,
                    user_id=member.id,
                    role="team_member",
                ),
                PhaseUserAssignment(
                    phase_team_assignment_id=assignment.id,
                    user_id=mentor.id,
                    role="mentor",
                ),
                PhaseUserAssignment(
                    phase_team_assignment_id=assignment.id,
                    user_id=coordinator.id,
                    role="coordinator",
                ),
            ])
            assignment_id = assignment.id
            db.session.commit()

        delete_cases = (
            ("admin", "Admin@12345!", "admin", "/admin"),
            ("FT_01", "ChangeMe123!", "team_leader", "/team"),
            (
                "photo_delete_mentor",
                "PhotoDeleteMentor123!",
                "mentor",
                "/role/Mentor",
            ),
            (
                "photo_delete_coordinator",
                "PhotoDeleteCoordinator123!",
                "coordinator",
                "/role/Coordinator",
            ),
        )
        for username, password, role, dashboard_path in delete_cases:
            with self.app.app_context():
                filename = f"delete-{role}.png"
                photo = PhaseProjectPhoto(
                    phase_team_assignment_id=assignment_id,
                    filename=filename,
                    original_name=filename,
                    uploaded_by=User.query.filter_by(username=username).one().id,
                )
                photo.stored_content = PhaseProjectPhotoContent(
                    data=b"stored prototype photo"
                )
                db.session.add(photo)
                db.session.commit()
                photo_id = photo.id
                photo_path = os.path.join(
                    self.upload_dir.name, "prototype-photos", filename
                )
                with open(photo_path, "wb") as saved_photo:
                    saved_photo.write(b"stored prototype photo")

            client = self.app.test_client()
            self.assertEqual(client.post("/login", data={
                "username": username,
                "password": password,
                "role": role,
            }).status_code, 302)
            dashboard = client.get(dashboard_path)
            self.assertEqual(dashboard.status_code, 200)
            self.assertIn(b"Delete photo", dashboard.data)
            deleted = client.post(
                f"/projects/{assignment_id}/photos/{photo_id}/delete"
            )
            self.assertEqual(deleted.status_code, 302)
            with self.app.app_context():
                self.assertIsNone(db.session.get(PhaseProjectPhoto, photo_id))
                self.assertIsNone(
                    db.session.get(PhaseProjectPhotoContent, photo_id)
                )
                self.assertFalse(os.path.exists(photo_path))

        with self.app.app_context():
            member_photo = PhaseProjectPhoto(
                phase_team_assignment_id=assignment_id,
                filename="member-cannot-delete.png",
                original_name="member-cannot-delete.png",
                uploaded_by=User.query.filter_by(
                    username="photo_delete_member"
                ).one().id,
            )
            member_photo.stored_content = PhaseProjectPhotoContent(
                data=b"member photo"
            )
            db.session.add(member_photo)
            db.session.commit()
            member_photo_id = member_photo.id

        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "photo_delete_member",
            "password": "PhotoDeleteMember123!",
            "role": "team_member",
        }).status_code, 302)
        member_dashboard = member_client.get("/member")
        self.assertNotIn(b"Delete photo", member_dashboard.data)
        denied = member_client.post(
            f"/projects/{assignment_id}/photos/{member_photo_id}/delete"
        )
        self.assertEqual(denied.status_code, 403)
        with self.app.app_context():
            self.assertIsNotNone(
                db.session.get(PhaseProjectPhoto, member_photo_id)
            )

    def test_public_media_routes_find_files_on_render_disk_parent_root(self):
        legacy_media_root = os.path.join(self.upload_dir.name, "legacy-layout")
        configured_upload_folder = os.path.join(
            legacy_media_root,
            "uploads",
        )
        photo_directory = os.path.join(legacy_media_root, "prototype-photos")
        pdf_directory = os.path.join(
            legacy_media_root,
            "phase-problem-statements",
        )
        os.makedirs(photo_directory, exist_ok=True)
        os.makedirs(pdf_directory, exist_ok=True)
        photo_filename = f"legacy-photo-{os.urandom(8).hex()}.png"
        pdf_filename = f"legacy-statement-{os.urandom(8).hex()}.pdf"
        photo_bytes = b"\x89PNG\r\n\x1a\nlegacy photo bytes"
        pdf_bytes = b"%PDF-1.7\nlegacy PDF bytes"
        with open(os.path.join(photo_directory, photo_filename), "wb") as file:
            file.write(photo_bytes)
        with open(os.path.join(pdf_directory, pdf_filename), "wb") as file:
            file.write(pdf_bytes)

        with self.app.app_context():
            assignment = PhaseTeamAssignment.query.join(Team).filter(
                Team.team_code == "FT_01"
            ).first()
            admin = User.query.filter_by(role="admin").one()
            photo = PhaseProjectPhoto(
                phase_team_assignment_id=assignment.id,
                filename=photo_filename,
                original_name="legacy prototype.png",
                uploaded_by=admin.id,
            )
            statement = PhaseProblemStatement(
                phase_team_assignment_id=assignment.id,
                filename=pdf_filename,
                original_name="legacy problem statement.pdf",
                uploaded_by=admin.id,
            )
            db.session.add_all([photo, statement])
            db.session.commit()
            photo_id = photo.id
            statement_id = statement.id

        with patch.dict(
            self.app.config,
            {"UPLOAD_FOLDER": configured_upload_folder},
        ):
            photo_response = self.client.get(f"/project-photos/{photo_id}")
            self.assertEqual(photo_response.status_code, 200)
            self.assertEqual(photo_response.get_data(), photo_bytes)
            photo_response.close()
            pdf_response = self.client.get(
                f"/project-problem-statements/{statement_id}"
            )
            self.assertEqual(pdf_response.status_code, 200)
            self.assertEqual(pdf_response.get_data(), pdf_bytes)
            pdf_response.close()

    def test_phase_roster_checkbox_form_saves_four_members_and_staff_selections(self):
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        roster_page = self.client.get("/admin/project-cycles")
        self.assertEqual(roster_page.status_code, 200)
        self.assertIn(b'aria-label="Select team member accounts"', roster_page.data)
        self.assertIn(b'aria-label="Select coordinator accounts"', roster_page.data)
        self.assertIn(b'aria-label="Select mentor accounts"', roster_page.data)
        self.assertIn(b'name="user_ids"', roster_page.data)

        with self.app.app_context():
            assignment = PhaseTeamAssignment.query.join(Team).filter(
                Team.team_code == "FT_01"
            ).first()
            members = [
                User(
                    username=f"roster_member_{index}",
                    role="team_member",
                    team_id=assignment.team_id,
                    active=True,
                    display_name=f"Roster Member {index}",
                )
                for index in range(4)
            ]
            for member in members:
                member.set_password("RosterMemberPassword123!")
            db.session.add_all(members)
            db.session.flush()
            member_ids = [member.id for member in members]
            assignment_id = assignment.id
            db.session.commit()

        response = self.client.post("/admin/project-cycles", data={
            "action": "assign-users",
            "phase_team_assignment_id": str(assignment_id),
            "role": "team_member",
            "user_ids": [str(user_id) for user_id in member_ids],
        })
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            assigned_ids = {
                link.user_id
                for link in PhaseUserAssignment.query.filter_by(
                    phase_team_assignment_id=assignment_id,
                    role="team_member",
                ).all()
            }
            self.assertEqual(assigned_ids, set(member_ids))

    def test_admin_creates_mentors_and_coordinators_with_one_or_two_selected_teams(self):
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        accounts_page = self.client.get("/admin/users")
        self.assertEqual(accounts_page.status_code, 200)
        self.assertIn(b'id="staff-team-fields"', accounts_page.data)
        self.assertIn(b'name="team_ids"', accounts_page.data)
        with self.app.app_context():
            teams = Team.query.filter(
                Team.team_code.in_(["FT_01", "FT_02", "FT_03"])
            ).order_by(Team.team_code).all()
            team_ids = {team.team_code: team.id for team in teams}

        for role, username in (("mentor", "selected_mentor"), ("coordinator", "selected_coordinator")):
            response = self.client.post("/admin/users", data={
                "username": username,
                "display_name": username.replace("_", " ").title(),
                "role": role,
                "team_ids": [str(team_ids["FT_01"]), str(team_ids["FT_03"])],
                "password": "StaffPass12",
            })
            self.assertEqual(response.status_code, 302)

        with self.app.app_context():
            mentor = User.query.filter_by(username="selected_mentor").one()
            coordinator = User.query.filter_by(username="selected_coordinator").one()
            self.assertEqual(
                {assignment.team_id for assignment in mentor.mentor_team_assignments},
                {team_ids["FT_01"], team_ids["FT_03"]},
            )
            self.assertEqual(
                {assignment.team_id for assignment in coordinator.coordinator_team_assignments},
                {team_ids["FT_01"], team_ids["FT_03"]},
            )

        single_team_mentor = self.client.post("/admin/users", data={
            "username": "single_team_mentor",
            "display_name": "Single Team Mentor",
            "role": "mentor",
            "team_ids": [str(team_ids["FT_02"])],
            "password": "MentorPasswordLongerThanTwelve123!",
        })
        self.assertEqual(single_team_mentor.status_code, 302)
        with self.app.app_context():
            mentor = User.query.filter_by(username="single_team_mentor").one()
            self.assertTrue(
                mentor.check_password("MentorPasswordLongerThanTwelve123!")
            )
            self.assertEqual(
                {assignment.team_id for assignment in mentor.mentor_team_assignments},
                {team_ids["FT_02"]},
            )

        assignments_page = self.client.get("/admin/role-assignments")
        self.assertIn(b"Assign one or two teams to each mentor", assignments_page.data)
        with self.app.app_context():
            mentor_id = User.query.filter_by(username="selected_mentor").one().id
        single_team_assignment = self.client.post(
            "/admin/role-assignments/mentor",
            data={
                "mentor_id": str(mentor_id),
                "team_ids": [str(team_ids["FT_02"])],
                "csrf_token": "test-token",
            },
        )
        self.assertEqual(single_team_assignment.status_code, 302)
        with self.app.app_context():
            mentor = db.session.get(User, mentor_id)
            self.assertEqual(
                {assignment.team_id for assignment in mentor.mentor_team_assignments},
                {team_ids["FT_02"]},
            )

        single_team_coordinator = self.client.post("/admin/users", data={
            "username": "single_team_coordinator",
            "display_name": "Single Team Coordinator",
            "role": "coordinator",
            "team_ids": [str(team_ids["FT_02"])],
            "password": "StaffPass12",
        })
        self.assertEqual(single_team_coordinator.status_code, 302)
        with self.app.app_context():
            coordinator = User.query.filter_by(
                username="single_team_coordinator"
            ).one()
            self.assertEqual(
                {assignment.team_id for assignment in coordinator.coordinator_team_assignments},
                {team_ids["FT_02"]},
            )

        missing_assignment = self.client.post("/admin/users", data={
            "username": "unassigned_mentor",
            "role": "mentor",
            "password": "StaffPass12",
        })
        self.assertEqual(missing_assignment.status_code, 302)
        with self.app.app_context():
            self.assertIsNone(User.query.filter_by(username="unassigned_mentor").first())

    def test_coordinator_can_be_assigned_one_or_two_teams_and_access_is_scoped(self):
        with self.app.app_context():
            teams = Team.query.filter(Team.team_code.in_(["FT_01", "FT_02", "FT_03"])).order_by(Team.team_code).all()
            for team, title in zip(teams, ("Assigned One", "Assigned Two", "Unassigned Three")):
                team.project_title = title
            coordinator = User(username="two_team_coordinator", role="coordinator")
            coordinator.set_password("CoordinatorPassword123!")
            db.session.add(coordinator)
            db.session.commit()
            coordinator_id = coordinator.id
            team_ids = [team.id for team in teams]

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        single = self.client.post(
            "/admin/role-assignments/coordinator",
            data={"coordinator_id": coordinator_id, "team_ids": [str(team_ids[0])]},
        )
        self.assertEqual(single.status_code, 302)
        with self.app.app_context():
            self.assertEqual(CoordinatorTeamAssignment.query.count(), 1)

        self.client.post("/logout")
        self.assertEqual(
            self.login("two_team_coordinator", "CoordinatorPassword123!").status_code,
            302,
        )
        dashboard = self.client.get("/role/Coordinator")
        self.assertIn(b"Assigned One", dashboard.data)
        self.assertNotIn(b"Assigned Two", dashboard.data)
        self.assertNotIn(b"Unassigned Three", dashboard.data)

        self.client.post("/logout")
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)

        saved = self.client.post(
            "/admin/role-assignments/coordinator",
            data={"coordinator_id": coordinator_id, "team_ids": [str(team_ids[0]), str(team_ids[1])]},
        )
        self.assertEqual(saved.status_code, 302)
        self.client.post("/logout")
        self.assertEqual(
            self.login("two_team_coordinator", "CoordinatorPassword123!").status_code,
            302,
        )
        dashboard = self.client.get("/role/Coordinator")
        self.assertIn(b"Assigned One", dashboard.data)
        self.assertIn(b"Assigned Two", dashboard.data)
        self.assertNotIn(b"Unassigned Three", dashboard.data)

    def test_mentor_and_coordinator_dashboards_only_expose_assigned_records(self):
        with self.app.app_context():
            first_team = Team.query.filter_by(team_code="FT_01").one()
            second_team = Team.query.filter_by(team_code="FT_02").one()
            first_domain = Domain.query.order_by(Domain.id).first()
            first_team.domain_id = first_domain.id
            second_team.domain_id = first_domain.id
            first_team.project_title = "Assigned Project One"
            second_team.project_title = "Private Project Two"
            db.session.add_all(
                [
                    TeamMember(team_id=first_team.id, full_name="Assigned Student", prn="SCOPE001"),
                    TeamMember(team_id=second_team.id, full_name="Private Student", prn="SCOPE002"),
                ]
            )
            mentor = User(username="scoped_mentor", role="mentor", display_name="Assigned Mentor")
            mentor.set_password("MentorPassword123!")
            coordinator = User(username="scoped_coordinator", role="coordinator", display_name="Assigned Coordinator")
            coordinator.set_password("CoordinatorPassword123!")
            db.session.add_all([mentor, coordinator])
            db.session.flush()
            db.session.add(MentorTeamAssignment(mentor_id=mentor.id, team_id=first_team.id))
            db.session.add(
                CoordinatorTeamAssignment(
                    coordinator_id=coordinator.id,
                    team_id=first_team.id,
                )
            )
            db.session.commit()
            first_team_id = first_team.id
            phase_assignment_id = PhaseTeamAssignment.query.filter_by(
                team_id=first_team.id
            ).join(ProjectPhase).order_by(ProjectPhase.phase_number).first().id

        self.assertEqual(self.login("scoped_mentor", "MentorPassword123!").status_code, 302)
        mentor_view = self.client.get("/role/Mentor")
        self.assertIn(b"Assigned Project One", mentor_view.data)
        self.assertIn(b"Assigned Student", mentor_view.data)
        self.assertNotIn(b"Private Project Two", mentor_view.data)
        self.assertNotIn(b"Private Student", mentor_view.data)

        self.client.post("/logout")
        self.assertEqual(
            self.login("scoped_coordinator", "CoordinatorPassword123!").status_code,
            302,
        )
        coordinator_view = self.client.get("/role/Coordinator")
        self.assertIn(b"Assigned Project One", coordinator_view.data)
        self.assertNotIn(b"Private Project Two", coordinator_view.data)
        self.assertIn(b"Request a member addition", coordinator_view.data)
        self.assertIn(b"Computer Science and Engineering", coordinator_view.data)
        self.assertIn(b'<option value="FY">FY</option>', coordinator_view.data)
        self.assertNotIn(b'name="phase_team_assignment_id"', coordinator_view.data)
        coordinator_registration = self.client.post(
            "/team/members",
            data={
                "team_id": str(first_team_id),
                "phase_team_assignment_id": str(phase_assignment_id),
                "full_name": "Coordinator Registered Student",
                "prn": "COORD/2026/001",
                "roll_number": "14",
                "department": "Computer Science and Engineering",
                "year": "B-Tech",
                "division": "A",
                "email": "coordinator-registered@example.edu",
                "phone": "9000000003",
            },
        )
        self.assertEqual(coordinator_registration.status_code, 302)
        coordinator_request_page = self.client.get("/role/Coordinator")
        self.assertIn(b"Member addition request sent", coordinator_request_page.data)
        with self.app.app_context():
            change_request = TeamMemberChangeRequest.query.filter_by(
                action="add", prn="COORD/2026/001"
            ).one()
            self.assertIsNone(TeamMember.query.filter_by(prn="COORD/2026/001").first())
            request_id = change_request.id
        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        self.assertEqual(admin_client.post(
            f"/admin/team-member-requests/{request_id}",
            data={
                "decision": "approve",
                "username": "coordinator_added_member",
                "password": "TemporaryPass123!",
            },
        ).status_code, 302)
        with self.app.app_context():
            coordinator_member = TeamMember.query.filter_by(prn="COORD/2026/001").one()
            coordinator_member_id = coordinator_member.id
        coordinator_edit = self.client.post(
            f"/team/members/{coordinator_member_id}",
            data={
                "full_name": "Coordinator Edited Student",
                "prn": "COORD/2026/001",
                "roll_number": "15",
                "department": "Computer Science and Engineering",
                "year": "SY",
                "division": "B",
                "email": "coordinator-edited@example.edu",
                "phone": "9000000005",
            },
        )
        self.assertEqual(coordinator_edit.status_code, 302)
        with self.app.app_context():
            edit_request = TeamMemberChangeRequest.query.filter_by(
                action="update", member_id=coordinator_member_id
            ).one()
            self.assertEqual(edit_request.status, "Pending")
            self.assertEqual(
                db.session.get(TeamMember, coordinator_member_id).full_name,
                "Coordinator Registered Student",
            )
            edit_request_id = edit_request.id
        self.assertEqual(admin_client.post(
            f"/admin/team-member-requests/{edit_request_id}",
            data={"decision": "approve"},
        ).status_code, 302)
        with self.app.app_context():
            edited_member = db.session.get(TeamMember, coordinator_member_id)
            self.assertEqual(edited_member.full_name, "Coordinator Edited Student")
            self.assertEqual(edited_member.roll_number, "15")

    def test_project_videos_are_only_visible_to_admin_and_assigned_roles(self):
        with self.app.app_context():
            first_team = Team.query.filter_by(team_code="FT_01").one()
            second_team = Team.query.filter_by(team_code="FT_02").one()
            first_domain = Domain.query.order_by(Domain.id).first()
            first_team.domain_id = first_domain.id
            second_team.domain_id = first_domain.id
            mentor = User(username="video_mentor", role="mentor", display_name="Mentor")
            mentor.set_password("MentorPassword123!")
            coordinator = User(username="video_coordinator", role="coordinator", display_name="Coordinator")
            coordinator.set_password("CoordinatorPassword123!")
            db.session.add_all([mentor, coordinator])
            db.session.flush()
            db.session.add(MentorTeamAssignment(mentor_id=mentor.id, team_id=first_team.id))
            db.session.add(
                CoordinatorTeamAssignment(
                    coordinator_id=coordinator.id,
                    team_id=first_team.id,
                )
            )
            db.session.add_all(
                [
                    ProjectVideo(team_id=first_team.id, filename="first.mp4"),
                    ProjectVideo(team_id=second_team.id, filename="second.mp4"),
                ]
            )
            db.session.commit()
            first_id = ProjectVideo.query.filter_by(team_id=first_team.id).one().id
            second_id = ProjectVideo.query.filter_by(team_id=second_team.id).one().id
            video_dir = os.path.join(self.upload_dir.name, "videos")
            os.makedirs(video_dir, exist_ok=True)
            with open(os.path.join(video_dir, "first.mp4"), "wb") as file:
                file.write(b"assigned video")
            with open(os.path.join(video_dir, "second.mp4"), "wb") as file:
                file.write(b"private video")

        self.assertEqual(self.login("video_mentor", "MentorPassword123!").status_code, 302)
        response = self.client.get(f"/team/video/{first_id}")
        self.assertEqual(response.status_code, 200)
        response.close()
        self.assertEqual(self.client.get(f"/team/video/{second_id}").status_code, 403)
        self.client.post("/logout")
        self.assertEqual(
            self.login("video_coordinator", "CoordinatorPassword123!").status_code,
            302,
        )
        response = self.client.get(f"/team/video/{first_id}")
        self.assertEqual(response.status_code, 200)
        response.close()
        self.assertEqual(self.client.get(f"/team/video/{second_id}").status_code, 403)
        self.client.post("/logout")
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.get(f"/team/video/{second_id}")
        self.assertEqual(response.status_code, 200)
        response.close()

    def test_team_leader_can_upload_video_during_registration_and_assigned_users_can_watch(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            member_user = User(
                username="early_video_member",
                role="team_member",
                display_name="Team Member",
                team_id=team.id,
            )
            member_user.set_password("TeamMemberPassword123!")
            member = TeamMember(
                team_id=team.id,
                full_name="Team Member",
                prn="EARLYVIDEO001",
                user=member_user,
            )
            mentor = User(username="early_video_mentor", role="mentor")
            mentor.set_password("MentorPassword123!")
            coordinator = User(username="early_video_coordinator", role="coordinator")
            coordinator.set_password("CoordinatorPassword123!")
            db.session.add_all([member, mentor, coordinator])
            db.session.flush()
            db.session.add_all([
                MentorTeamAssignment(mentor_id=mentor.id, team_id=team.id),
                CoordinatorTeamAssignment(coordinator_id=coordinator.id, team_id=team.id),
            ])
            db.session.commit()

        self.assertEqual(self.login("FT_01", "ChangeMe123!").status_code, 302)
        team_page = self.client.get("/team")
        self.assertEqual(team_page.status_code, 200)
        self.assertIn(b"Upload or replace your MP4 presentation", team_page.data)
        self.assertIn(b"Team name", team_page.data)
        self.assertNotIn(b"Project presentation video (optional)", team_page.data)
        response = self.client.post("/team/update", data={
            "name": "Registration Team Name",
            "project_title": "Project with video",
            "department": "Computer Science and Engineering",
            "year": "FY",
            "division": "A",
        })
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            self.assertEqual(team.name, "Registration Team Name")
            self.assertEqual(team.email, "")
            self.assertEqual(ProjectVideo.query.filter_by(team_id=team.id).count(), 0)
        response = self.client.post("/team/video", data={
            "video": (io.BytesIO(b"\x00\x00\x00\x18ftypisomregistration video"), "demo.mp4"),
        }, content_type="multipart/form-data")
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            video = ProjectVideo.query.join(Team).filter(Team.team_code == "FT_01").one()
            video_id = video.id
            previous_filename = video.filename
            self.assertEqual(video.team.project_title, "Project with video")
        replacement = self.client.post("/team/video", data={
            "video": (io.BytesIO(b"\x00\x00\x00\x18ftypisomreplacement video"), "replacement.mp4"),
        }, content_type="multipart/form-data")
        self.assertEqual(replacement.status_code, 302)
        with self.app.app_context():
            video = ProjectVideo.query.join(Team).filter(Team.team_code == "FT_01").one()
            self.assertEqual(video.id, video_id)
            self.assertNotEqual(video.filename, previous_filename)
            self.assertFalse(os.path.exists(os.path.join(
                self.upload_dir.name, "videos", previous_filename
            )))

        for username, password, role, dashboard in (
            ("early_video_member", "TeamMemberPassword123!", "team_member", "/member"),
            ("early_video_mentor", "MentorPassword123!", "mentor", "/role/Mentor"),
            ("early_video_coordinator", "CoordinatorPassword123!", "coordinator", "/role/Coordinator"),
        ):
            viewer = self.app.test_client()
            self.assertEqual(viewer.post("/login", data={
                "username": username,
                "password": password,
                "role": role,
            }).status_code, 302)
            page = viewer.get(dashboard)
            self.assertEqual(page.status_code, 200)
            self.assertIn(f"/team/video/{video_id}".encode(), page.data)
            playback = viewer.get(f"/team/video/{video_id}")
            self.assertEqual(playback.status_code, 200)
            playback.close()

    def test_team_submissions_support_ppt_and_documentation_with_team_scoped_downloads(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            other_team = Team.query.filter_by(team_code="FT_02").one()
            member_user = User(
                username="submission_member",
                role="team_member",
                display_name="Team Member",
                team_id=team.id,
            )
            member_user.set_password("TeamMemberPassword123!")
            member = TeamMember(
                team_id=team.id,
                full_name="Team Member",
                prn="SUBMISSION001",
                user=member_user,
            )
            mentor = User(username="submission_mentor", role="mentor")
            mentor.set_password("MentorPassword123!")
            coordinator = User(username="submission_coordinator", role="coordinator")
            coordinator.set_password("CoordinatorPassword123!")
            other_leader = User.query.filter_by(team_id=other_team.id).first()
            db.session.add_all([member, mentor, coordinator])
            db.session.flush()
            db.session.add_all([
                MentorTeamAssignment(mentor_id=mentor.id, team_id=team.id),
                CoordinatorTeamAssignment(
                    coordinator_id=coordinator.id,
                    team_id=team.id,
                ),
            ])
            db.session.commit()

        self.assertEqual(self.login("FT_01", "ChangeMe123!").status_code, 302)
        for submission_type, filename, content in (
            ("ppt", "presentation.pptx", b"PPTX content"),
            ("documentation", "project-report.pdf", b"PDF content"),
        ):
            response = self.client.post(
                f"/team/submissions/{submission_type}",
                data={"file": (io.BytesIO(content), filename)},
                content_type="multipart/form-data",
            )
            self.assertEqual(response.status_code, 302)
        oversized_pdf = self.client.post(
            "/team/submissions/documentation",
            data={
                "file": (
                    io.BytesIO(
                        b"%PDF-1.7\n"
                        + b"x" * self.app.config["PROJECT_SHARED_MEDIA_MAX_BYTES"]
                    ),
                    "oversized.pdf",
                )
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(oversized_pdf.status_code, 302)

        with self.app.app_context():
            submissions = TeamSubmission.query.join(Team).filter(
                Team.team_code == "FT_01"
            ).order_by(TeamSubmission.submission_type).all()
            self.assertEqual(
                {submission.submission_type for submission in submissions},
                {"ppt", "documentation"},
            )
            submission_ids = {
                submission.submission_type: submission.id for submission in submissions
            }
            submission_filenames = {
                submission.submission_type: submission.filename
                for submission in submissions
            }

        team_page = self.client.get("/team")
        self.assertIn(b"PPT submission", team_page.data)
        self.assertIn(b"Project documentation", team_page.data)
        self.assertIn(b"presentation.pptx", team_page.data)
        self.assertIn(b"project-report.pdf", team_page.data)

        for username, password, role, dashboard in (
            ("submission_member", "TeamMemberPassword123!", "team_member", "/member"),
            ("submission_mentor", "MentorPassword123!", "mentor", "/role/Mentor"),
            ("submission_coordinator", "CoordinatorPassword123!", "coordinator", "/role/Coordinator"),
        ):
            viewer = self.app.test_client()
            self.assertEqual(viewer.post("/login", data={
                "username": username,
                "password": password,
                "role": role,
            }).status_code, 302)
            page = viewer.get(dashboard)
            self.assertEqual(page.status_code, 200)
            for submission_type in ("ppt", "documentation"):
                download = viewer.get(
                    f"/team/submissions/{submission_ids[submission_type]}"
                )
                self.assertEqual(download.status_code, 200)
                self.assertEqual(
                    download.data,
                    b"PPTX content" if submission_type == "ppt" else b"PDF content",
                )
                download.close()

        other_viewer = self.app.test_client()
        self.assertEqual(other_viewer.post("/login", data={
            "username": "FT_02",
            "password": "ChangeMe123!",
            "role": "team_leader",
        }).status_code, 302)
        self.assertEqual(
            other_viewer.get(
                f"/team/submissions/{submission_ids['ppt']}"
            ).status_code,
            403,
        )
        self.assertEqual(
            self.client.post(
                "/team/submissions/ppt",
                data={"file": (io.BytesIO(b"bad type"), "report.pdf")},
                content_type="multipart/form-data",
            ).status_code,
            302,
        )
        with self.app.app_context():
            submission = db.session.get(
                TeamSubmission, submission_ids["ppt"]
            )
            self.assertEqual(submission.filename, submission_filenames["ppt"])

        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        admin_monitor = admin_client.get("/admin/monitor")
        self.assertEqual(admin_monitor.status_code, 200)
        self.assertIn(b"Download PPT", admin_monitor.data)
        self.assertIn(b"Download project documentation", admin_monitor.data)
        for submission_type in ("ppt", "documentation"):
            admin_download = admin_client.get(
                f"/team/submissions/{submission_ids[submission_type]}"
            )
            self.assertEqual(admin_download.status_code, 200)
            admin_download.close()
        task_page = admin_client.get("/tasks")
        self.assertEqual(task_page.status_code, 200)
        self.assertIn(b"Email: Not configured", task_page.data)
        self.assertIn(b"SMS: Not configured", task_page.data)
        self.assertIn(b"Manage all accounts", admin_monitor.data)

    def test_problem_statement_pdfs_are_shared_with_team_and_assigned_staff(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            member_user = User(
                username="problem_statement_member",
                role="team_member",
                display_name="Problem Statement Member",
                team_id=team.id,
            )
            member_user.set_password("MemberPassword123!")
            member = TeamMember(
                team_id=team.id,
                full_name="Problem Statement Member",
                prn="PROBLEMSTATEMENT001",
                user=member_user,
            )
            mentor = User(
                username="problem_statement_mentor",
                role="mentor",
                display_name="Problem Statement Mentor",
            )
            mentor.set_password("MentorPassword123!")
            coordinator = User(
                username="problem_statement_coordinator",
                role="coordinator",
                display_name="Problem Statement Coordinator",
            )
            coordinator.set_password("CoordinatorPassword123!")
            db.session.add_all([member, mentor, coordinator])
            db.session.flush()
            db.session.add_all([
                MentorTeamAssignment(mentor_id=mentor.id, team_id=team.id),
                CoordinatorTeamAssignment(
                    coordinator_id=coordinator.id,
                    team_id=team.id,
                ),
            ])
            team_id = team.id
            db.session.commit()

        uploaders = (
            ("FT_01", "ChangeMe123!", "team_leader"),
            ("admin", "Admin@12345!", "admin"),
            ("problem_statement_mentor", "MentorPassword123!", "mentor"),
            (
                "problem_statement_coordinator",
                "CoordinatorPassword123!",
                "coordinator",
            ),
        )
        oversized_client = self.app.test_client()
        self.assertEqual(oversized_client.post("/login", data={
            "username": "FT_01",
            "password": "ChangeMe123!",
            "role": "team_leader",
        }).status_code, 302)
        oversized_pdf = oversized_client.post(
            f"/teams/{team_id}/problem-statements",
            data={
                "file": (
                    io.BytesIO(
                        b"%PDF-1.7\n"
                        + b"x" * self.app.config["PROJECT_SHARED_MEDIA_MAX_BYTES"]
                    ),
                    "oversized.pdf",
                )
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(oversized_pdf.status_code, 302)
        with self.app.app_context():
            self.assertEqual(
                TeamProblemStatement.query.filter_by(team_id=team_id).count(),
                0,
            )
        for username, password, role in uploaders:
            uploader = self.app.test_client()
            self.assertEqual(uploader.post("/login", data={
                "username": username,
                "password": password,
                "role": role,
            }).status_code, 302)
            response = uploader.post(
                f"/teams/{team_id}/problem-statements",
                data={
                    "file": (
                        io.BytesIO(b"%PDF-1.7\nteam problem statement"),
                        f"{role}-problem-statement.pdf",
                    )
                },
                content_type="multipart/form-data",
            )
            self.assertEqual(response.status_code, 302)

        with self.app.app_context():
            statements = TeamProblemStatement.query.filter_by(
                team_id=team_id
            ).order_by(TeamProblemStatement.id).all()
            self.assertEqual(len(statements), 4)
            statement_ids = [statement.id for statement in statements]
            self.assertEqual(
                {statement.uploaded_by_role for statement in statements},
                {"admin", "team_leader", "mentor", "coordinator"},
            )

        viewers = (
            ("FT_01", "ChangeMe123!", "team_leader", "/team"),
            (
                "problem_statement_member",
                "MemberPassword123!",
                "team_member",
                "/member",
            ),
            (
                "problem_statement_mentor",
                "MentorPassword123!",
                "mentor",
                "/role/Mentor",
            ),
            (
                "problem_statement_coordinator",
                "CoordinatorPassword123!",
                "coordinator",
                "/role/Coordinator",
            ),
        )
        for username, password, role, dashboard in viewers:
            viewer = self.app.test_client()
            self.assertEqual(viewer.post("/login", data={
                "username": username,
                "password": password,
                "role": role,
            }).status_code, 302)
            page = viewer.get(dashboard)
            self.assertEqual(page.status_code, 200)
            self.assertIn(b"Team problem statements", page.data)
            self.assertNotIn(b"Upload a problem statement PDF", page.data)
            if role == "team_leader":
                self.assertIn(b"Delete PDF", page.data)
            elif role in {"mentor", "coordinator"}:
                self.assertIn(b"Replace PDF", page.data)
            elif role == "team_member":
                self.assertNotIn(b"Replace PDF", page.data)
                self.assertNotIn(b"Delete PDF", page.data)
            for statement_id in statement_ids:
                download = viewer.get(
                    f"/teams/problem-statements/{statement_id}"
                )
                self.assertEqual(download.status_code, 200)
                self.assertTrue(download.data.startswith(b"%PDF-1.7"))
                download.close()

        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "problem_statement_member",
            "password": "MemberPassword123!",
            "role": "team_member",
        }).status_code, 302)
        denied_upload = member_client.post(
            f"/teams/{team_id}/problem-statements",
            data={"file": (io.BytesIO(b"%PDF-1.7\n"), "member.pdf")},
            content_type="multipart/form-data",
        )
        self.assertEqual(denied_upload.status_code, 403)
        self.assertEqual(
            member_client.post(
                f"/teams/problem-statements/{statement_ids[0]}/delete"
            ).status_code,
            403,
        )

        coordinator_client = self.app.test_client()
        self.assertEqual(coordinator_client.post("/login", data={
            "username": "problem_statement_coordinator",
            "password": "CoordinatorPassword123!",
            "role": "coordinator",
        }).status_code, 302)
        with self.app.app_context():
            replaced_file = db.session.get(
                TeamProblemStatement, statement_ids[0]
            ).filename
        replaced = coordinator_client.post(
            f"/teams/{team_id}/problem-statements",
            data={
                "replace_statement_id": str(statement_ids[0]),
                "file": (io.BytesIO(b"%PDF-1.7\nreplacement contents"),
                         "coordinator-replacement.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(replaced.status_code, 302)
        with self.app.app_context():
            statement = db.session.get(TeamProblemStatement, statement_ids[0])
            self.assertEqual(statement.original_name, "coordinator-replacement.pdf")
            self.assertEqual(statement.uploaded_by_role, "coordinator")
            self.assertEqual(
                statement.stored_content.data,
                b"%PDF-1.7\nreplacement contents",
            )
            replacement_file = statement.filename
        statement_directory = os.path.join(
            self.upload_dir.name, "problem-statements"
        )
        self.assertFalse(os.path.exists(
            os.path.join(statement_directory, replaced_file)
        ))
        replacement_download = coordinator_client.get(
            f"/teams/problem-statements/{statement_ids[0]}"
        )
        self.assertEqual(
            replacement_download.data,
            b"%PDF-1.7\nreplacement contents",
        )
        replacement_download.close()

        leader_client = self.app.test_client()
        self.assertEqual(leader_client.post("/login", data={
            "username": "FT_01",
            "password": "ChangeMe123!",
            "role": "team_leader",
        }).status_code, 302)
        denied_replace = leader_client.post(
            f"/teams/{team_id}/problem-statements",
            data={
                "replace_statement_id": str(statement_ids[0]),
                "file": (io.BytesIO(b"%PDF-1.7\nleader replacement"),
                         "leader-replacement.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(denied_replace.status_code, 403)
        denied_additional_upload = leader_client.post(
            f"/teams/{team_id}/problem-statements",
            data={"file": (io.BytesIO(b"%PDF-1.7\n"), "additional.pdf")},
            content_type="multipart/form-data",
        )
        self.assertEqual(denied_additional_upload.status_code, 409)
        deleted = leader_client.post(
            f"/teams/problem-statements/{statement_ids[0]}/delete"
        )
        self.assertEqual(deleted.status_code, 302)
        with self.app.app_context():
            self.assertIsNone(
                db.session.get(TeamProblemStatement, statement_ids[0])
            )
        self.assertFalse(os.path.exists(
            os.path.join(statement_directory, replacement_file)
        ))

        other_team_viewer = self.app.test_client()
        self.assertEqual(other_team_viewer.post("/login", data={
            "username": "FT_02",
            "password": "ChangeMe123!",
            "role": "team_leader",
        }).status_code, 302)
        self.assertEqual(
            other_team_viewer.get(
                f"/teams/problem-statements/{statement_ids[1]}"
            ).status_code,
            403,
        )
        self.assertEqual(
            other_team_viewer.post(
                f"/teams/{team_id}/problem-statements",
                data={"file": (io.BytesIO(b"%PDF-1.7\n"), "other.pdf")},
                content_type="multipart/form-data",
            ).status_code,
            404,
        )

        invalid_uploader = self.app.test_client()
        self.assertEqual(invalid_uploader.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        for filename, contents in (
            ("not-a-pdf.txt", b"%PDF-1.7\n"),
            ("invalid.pdf", b"not a PDF"),
        ):
            response = invalid_uploader.post(
                f"/teams/{team_id}/problem-statements",
                data={"file": (io.BytesIO(contents), filename)},
                content_type="multipart/form-data",
            )
            self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            self.assertEqual(
                TeamProblemStatement.query.filter_by(team_id=team_id).count(),
                3,
            )

    def test_seeded_team_accounts_receive_separate_random_passwords_by_default(self):
        configured_password = self.app.config["TEAM_INITIAL_PASSWORD"]
        self.app.config["TEAM_INITIAL_PASSWORD"] = None
        generated = [f"RandFT{index:02d}Pass" for index in range(27)]
        try:
            with self.app.app_context():
                db.drop_all()
                db.create_all()
                with patch("app.secrets.token_urlsafe", side_effect=generated):
                    seed_initial_data()
                first = User.query.filter_by(username="FT_01").one()
                second = User.query.filter_by(username="FT_02").one()
                self.assertTrue(first.check_password(generated[0]))
                self.assertTrue(second.check_password(generated[1]))
                self.assertFalse(second.check_password(generated[0]))
        finally:
            self.app.config["TEAM_INITIAL_PASSWORD"] = configured_password

    def test_password_change_requires_four_characters_without_a_maximum(self):
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        long_password = "PasswordLongerThanTwelveCharacters123!"
        response = self.client.post(
            "/account/password",
            data={
                "current_password": "Admin@12345!",
                "new_password": long_password,
                "confirm_password": long_password,
            },
        )
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            self.assertTrue(User.query.filter_by(username="admin").one().check_password(long_password))
        too_short = self.client.post(
            "/account/password",
            data={
                "current_password": long_password,
                "new_password": "abc",
                "confirm_password": "abc",
            },
        )
        self.assertEqual(too_short.status_code, 200)
        too_long = self.client.post(
            "/account/password",
            data={
                "current_password": long_password,
                "new_password": "PasswordIsTooLong",
                "confirm_password": "PasswordIsTooLong",
            },
        )
        self.assertEqual(too_long.status_code, 302)
        with self.app.app_context():
            self.assertTrue(
                User.query.filter_by(username="admin").one().check_password(
                    "PasswordIsTooLong"
                )
            )
        self.assertEqual(self.client.get("/admin").status_code, 200)

    def test_admin_password_reset_invalidates_the_users_existing_session(self):
        team_client = self.app.test_client()
        self.assertEqual(
            team_client.post(
                "/login",
                data={"username": "FT_01", "password": "ChangeMe123!", "role": "team_leader"},
            ).status_code,
            302,
        )
        self.assertEqual(team_client.get("/team").status_code, 200)

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        with self.app.app_context():
            team_user = User.query.filter_by(username="FT_01").one()
            team_user_id = team_user.id
        reset_response = self.client.post(
            f"/admin/users/{team_user_id}/password",
            data={"password": "FreshPasswordLongerThanTwelve123!"},
        )
        self.assertEqual(reset_response.status_code, 302)
        self.assertEqual(team_client.get("/team").status_code, 302)
        refreshed_client = self.app.test_client()
        self.assertEqual(
            refreshed_client.post(
                "/login",
                data={
                    "username": "FT_01",
                    "password": "FreshPasswordLongerThanTwelve123!",
                    "role": "team_leader",
                },
            ).status_code,
            302,
        )

    def test_login_throttles_repeated_failed_attempts(self):
        for _ in range(10):
            self.assertEqual(self.login("missing_user", "wrong").status_code, 200)
        self.assertEqual(self.login("missing_user", "wrong").status_code, 429)

    def test_login_requires_the_selected_role_to_match_account(self):
        response = self.client.get("/login")
        self.assertIn(b'name="role"', response.data)
        self.assertIn(b'data-password-toggle', response.data)
        self.assertIn(b'data-password-toggle-button', response.data)
        self.assertEqual(
            self.client.post(
                "/login",
                data={
                    "username": "admin",
                    "password": "Admin@12345!",
                    "role": "mentor",
                },
            ).status_code,
            200,
        )
        self.assertEqual(
            self.client.post(
                "/login",
                data={
                    "username": "admin",
                    "password": "Admin@12345!",
                    "role": "admin",
                },
            ).status_code,
            302,
        )

    def test_public_login_and_authenticated_pages_keep_the_same_background_theme(self):
        self.assertIn(b'<body class="dashboard-space">', self.client.get("/").data)
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        self.assertIn(
            b'<body class="dashboard-space">',
            self.client.get("/admin").data,
        )
        self.assertEqual(self.client.post("/logout").status_code, 302)
        self.assertIn(
            b'<body class="dashboard-space">',
            self.client.get("/login").data,
        )

    def test_admin_team_management_displays_only_final_approved_scores(self):
        with self.app.app_context():
            teams = Team.query.filter(
                Team.team_code.in_(["FT_01", "FT_02"])
            ).order_by(Team.team_code).all()
            db.session.add_all(
                [
                    AdminEvaluation(
                        team_id=teams[0].id,
                        total=34,
                        finalized=True,
                    ),
                    AdminEvaluation(
                        team_id=teams[1].id,
                        total=25,
                        finalized=False,
                    ),
                ]
            )
            db.session.commit()
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.get("/admin/teams")
        self.assertIn(b"Approved 40 marks", response.data)
        self.assertIn(b"34.0 / 40", response.data)
        self.assertIn(b"Awaiting approval", response.data)

    def test_rankings_are_not_public_before_publication(self):
        response = self.client.get("/rankings")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"The final leaderboard will be announced here by the admin", response.data)
        self.assertNotIn(b"Total Marks / 100", response.data)
        visitor = self.app.test_client()
        self.assertEqual(visitor.post("/admin/publish-leaderboard").status_code, 302)

    def test_nominations_include_all_eligible_teams_when_domain_has_fewer_than_three(self):
        eligible_counts = [2, 3, 3, 3, 3]
        team_counts = [3, 3, 3, 3, 3]
        with self.app.app_context():
            judge = User(username="ranking_judge", role="judge", display_name="Judge")
            judge.set_password("RankingJudgePassword123!")
            db.session.add(judge)
            db.session.flush()
            team_number = 1
            for domain_index, (domain, team_count) in enumerate(
                zip(Domain.query.order_by(Domain.id), team_counts)
            ):
                for position in range(team_count):
                    team = Team.query.filter_by(team_code=f"FT_{team_number:02d}").one()
                    team.domain_id = domain.id
                    team.registration_status = "Approved"
                    if domain_index == 0 and position == 2:
                        team_number += 1
                        continue
                    db.session.add(JudgeAssignment(judge_id=judge.id, team_id=team.id))
                    db.session.add(
                        Evaluation(
                            team_id=team.id,
                            judge_id=judge.id,
                            total=60 - position,
                            finalized=True,
                            approved=True,
                        )
                    )
                    db.session.add(
                        AdminEvaluation(
                            team_id=team.id,
                            development=10,
                            teamwork=10,
                            documentation=8,
                            discipline=6,
                            feasibility=6,
                            total=40,
                            finalized=True,
                        )
                    )
                    team_number += 1
            db.session.commit()

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        self.assertEqual(self.client.post("/admin/nominate").status_code, 302)
        with self.app.app_context():
            nominations = Nomination.query.all()
            self.assertEqual(len(nominations), sum(eligible_counts))
            for domain, allocation in zip(
                Domain.query.order_by(Domain.id), eligible_counts
            ):
                domain_nominations = [
                    nomination for nomination in nominations
                    if nomination.team.domain_id == domain.id
                ]
                self.assertEqual(len(domain_nominations), allocation)
                self.assertEqual(
                    [nomination.rank for nomination in sorted(domain_nominations, key=lambda row: row.rank)],
                    list(range(1, allocation + 1)),
                )

        self.assertEqual(self.client.post("/admin/publish-nominations").status_code, 302)
        rankings = self.client.get("/rankings")
        self.assertEqual(rankings.status_code, 200)
        self.assertIn(b"Admin preview only", rankings.data)
        self.assertIn(b"Total Marks / 100", rankings.data)
        self.assertNotIn(b"Final Winners &amp; Leaderboard Announced", rankings.data)

        with self.app.app_context():
            domain_winner_ids = [
                Nomination.query.join(Team).filter(
                    Team.domain_id == domain.id,
                    Nomination.rank == 1,
                    Nomination.published.is_(True),
                ).one().team_id
                for domain in Domain.query.order_by(Domain.id)
            ]
        for team_id in domain_winner_ids:
            self.assertEqual(self.client.post(
                "/admin/winner",
                data={"team_id": str(team_id)},
            ).status_code, 302)

        self.client.post("/logout")
        public_before_announcement = self.app.test_client()
        rankings = public_before_announcement.get("/rankings")
        self.assertIn(b"The final leaderboard will be announced here by the admin", rankings.data)
        self.assertNotIn(b"Total Marks / 100", rankings.data)
        self.assertEqual(public_before_announcement.get("/announcements").status_code, 200)

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        self.assertEqual(self.client.post("/admin/publish-leaderboard").status_code, 302)
        rankings = self.client.get("/rankings")
        self.assertIn(b"The event admin has announced the final winners", rankings.data)
        self.assertIn(b"Winner", rankings.data)
        announcement_page = self.client.get("/announcements")
        self.assertIn(b"Final Winners &amp; Leaderboard Announced", announcement_page.data)
        self.assertEqual(self.client.post("/admin/approve/1", data={"status": "Rejected"}).status_code, 409)

    def test_nominations_include_eligible_teams_when_other_domains_are_empty(self):
        with self.app.app_context():
            domain = Domain.query.order_by(Domain.id).first()
            judge = User(username="ineligible_judge", role="judge", display_name="Judge")
            judge.set_password("IneligibleJudgePassword123!")
            db.session.add(judge)
            db.session.flush()
            for team_code in ("FT_01", "FT_02"):
                team = Team.query.filter_by(team_code=team_code).one()
                team.domain_id = domain.id
                team.registration_status = "Approved"
                db.session.add(JudgeAssignment(judge_id=judge.id, team_id=team.id))
                db.session.add(
                    Evaluation(
                        team_id=team.id,
                        judge_id=judge.id,
                        total=60,
                        finalized=True,
                        approved=True,
                    )
                )
                db.session.add(
                    AdminEvaluation(
                        team_id=team.id,
                        development=10,
                        teamwork=10,
                        documentation=8,
                        discipline=6,
                        feasibility=6,
                        total=40,
                        finalized=True,
                    )
                )
            db.session.commit()
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        self.assertEqual(self.client.post("/admin/nominate").status_code, 302)
        with self.app.app_context():
            nominations = Nomination.query.order_by(Nomination.rank).all()
            self.assertEqual(len(nominations), 2)
            self.assertEqual([item.rank for item in nominations], [1, 2])
            self.assertEqual(
                {item.team.team_code for item in nominations},
                {"FT_01", "FT_02"},
            )

    def test_mentor_score_requires_admin_approval_and_staff_only_visibility(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            mentor = User(
                username="score_mentor",
                role="mentor",
                display_name="Score Mentor",
            )
            mentor.set_password("Mentor123")
            coordinator = User(
                username="score_coordinator",
                role="coordinator",
                display_name="Score Coordinator",
            )
            coordinator.set_password("Coord123")
            member = User(
                username="score_member",
                role="team_member",
                display_name="Score Member",
                team_id=team.id,
            )
            member.set_password("Member123")
            db.session.add_all([mentor, coordinator, member])
            db.session.flush()
            db.session.add(MentorTeamAssignment(mentor_id=mentor.id, team_id=team.id))
            db.session.add(CoordinatorTeamAssignment(
                coordinator_id=coordinator.id,
                team_id=team.id,
            ))
            db.session.commit()
            team_id = team.id

        self.assertEqual(self.login("score_mentor", "Mentor123").status_code, 302)
        proposal_response = self.client.post(
            f"/mentor/evaluate/{team_id}",
            data={
                "development": "9",
                "teamwork": "8",
                "documentation": "7",
                "discipline": "6",
                "feasibility": "5",
            },
        )
        self.assertEqual(proposal_response.status_code, 302)
        with self.app.app_context():
            proposal = MentorEvaluation.query.one()
            self.assertEqual(proposal.status, "Pending")
            self.assertEqual(proposal.total, 35)
            self.assertIsNone(AdminEvaluation.query.filter_by(team_id=team_id).first())

        mentor_dashboard = self.client.get("/role/Mentor")
        self.assertIn(b"35.0 / 40", mentor_dashboard.data)
        self.assertNotIn(b"Approved evaluation marks", mentor_dashboard.data)
        self.client.post("/logout")
        self.assertEqual(self.login("score_coordinator", "Coord123").status_code, 302)
        coordinator_dashboard = self.client.get("/role/Coordinator")
        self.assertIn(b"35.0 / 40", coordinator_dashboard.data)
        self.assertIn(b"Mentor-submitted proposal", coordinator_dashboard.data)
        self.assertNotIn(b"Send proposal to admin", coordinator_dashboard.data)
        coordinator_team_details = self.client.get(f"/teams/{team_id}/details")
        self.assertEqual(coordinator_team_details.status_code, 200)
        self.assertIn(b"Project development &amp; progress", coordinator_team_details.data)
        self.assertNotIn(b"Review / approve this 40-mark proposal", coordinator_team_details.data)

        self.client.post("/logout")
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        with self.app.app_context():
            proposal_id = MentorEvaluation.query.one().id
        review_response = self.client.post(
            f"/admin/admin-evaluation/{team_id}",
            data={
                "mentor_evaluation_id": str(proposal_id),
                "development": "8",
                "teamwork": "8",
                "documentation": "7",
                "discipline": "5",
                "feasibility": "5",
            },
        )
        self.assertEqual(review_response.status_code, 302)
        with self.app.app_context():
            final_score = AdminEvaluation.query.filter_by(team_id=team_id).one()
            proposal = MentorEvaluation.query.one()
            self.assertTrue(final_score.finalized)
            self.assertEqual(final_score.total, 33)
            self.assertEqual(proposal.status, "Approved")
            self.assertEqual(proposal.reviewed_by, User.query.filter_by(username="admin").one().id)

        self.client.post("/logout")
        self.assertEqual(self.login("score_coordinator", "Coord123").status_code, 302)
        coordinator_dashboard = self.client.get("/role/Coordinator")
        self.assertIn(b"33.0 / 40", coordinator_dashboard.data)
        self.client.post("/logout")
        self.assertEqual(self.login("FT_01", "ChangeMe123!").status_code, 302)
        team_dashboard = self.client.get("/team")
        self.assertNotIn(b"33.0 / 40", team_dashboard.data)
        self.client.post("/logout")
        self.assertEqual(self.login("score_member", "Member123").status_code, 302)
        member_dashboard = self.client.get("/member")
        self.assertNotIn(b"33.0 / 40", member_dashboard.data)

    def test_admin_can_create_admin_and_add_or_safely_delete_teams(self):
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        account_response = self.client.post(
            "/admin/users",
            data={
                "username": "second_admin",
                "display_name": "Second Administrator",
                "role": "admin",
                "password": "Admin1234",
            },
        )
        self.assertEqual(account_response.status_code, 302)
        with self.app.app_context():
            self.assertEqual(User.query.filter_by(username="second_admin", role="admin").count(), 1)

        create_response = self.client.post(
            "/admin/teams/create",
            data={
                "team_code": "FT_28",
                "name": "New Team",
                "leader_name": "New Leader",
            },
        )
        self.assertEqual(create_response.status_code, 302)
        with self.app.app_context():
            new_team = Team.query.filter_by(team_code="FT_28").one()
            leader = User.query.filter_by(username="FT_28").one()
            self.assertEqual(leader.role, "team_leader")
            self.assertEqual(leader.team_id, new_team.id)
            new_team_id = new_team.id
        self.assertEqual(
            self.client.post(f"/admin/teams/{new_team_id}/delete").status_code,
            302,
        )
        with self.app.app_context():
            self.assertIsNone(Team.query.filter_by(team_code="FT_28").first())
            self.assertIsNone(User.query.filter_by(username="FT_28").first())
            protected_team = Team(team_code="FT_29", name="Scored Team")
            db.session.add(protected_team)
            db.session.flush()
            db.session.add(AdminEvaluation(team_id=protected_team.id, finalized=True))
            db.session.commit()
            protected_team_id = protected_team.id
        self.client.post(f"/admin/teams/{protected_team_id}/delete")
        with self.app.app_context():
            self.assertIsNotNone(db.session.get(Team, protected_team_id))

    def test_domain_results_publish_individually_and_notify_team_stakeholders(self):
        with self.app.app_context():
            domain = Domain.query.order_by(Domain.id).first()
            judge = User(username="domain_judge", role="judge")
            judge.set_password("Judge123")
            mentor = User(username="domain_mentor", role="mentor")
            mentor.set_password("Mentor123")
            coordinator = User(username="domain_coordinator", role="coordinator")
            coordinator.set_password("Coord123")
            member = User(
                username="domain_member",
                role="team_member",
                display_name="Domain Member",
                team_id=Team.query.filter_by(team_code="FT_01").one().id,
            )
            member.set_password("Member123")
            db.session.add_all([judge, mentor, coordinator, member])
            db.session.flush()
            for team_code in ("FT_01", "FT_02"):
                team = Team.query.filter_by(team_code=team_code).one()
                team.domain_id = domain.id
                team.registration_status = "Approved"
                db.session.add(JudgeAssignment(judge_id=judge.id, team_id=team.id))
                db.session.add(Evaluation(
                    team_id=team.id,
                    judge_id=judge.id,
                    total=60,
                    finalized=True,
                    approved=True,
                ))
                db.session.add(AdminEvaluation(
                    team_id=team.id,
                    total=40,
                    finalized=True,
                ))
            ineligible_team = Team.query.filter_by(team_code="FT_03").one()
            ineligible_team.domain_id = domain.id
            ineligible_team.registration_status = "Approved"
            first_team = Team.query.filter_by(team_code="FT_01").one()
            db.session.add(MentorTeamAssignment(
                mentor_id=mentor.id,
                team_id=first_team.id,
            ))
            db.session.add(CoordinatorTeamAssignment(
                coordinator_id=coordinator.id,
                team_id=first_team.id,
            ))
            db.session.commit()
            domain_id = domain.id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        self.client.post("/admin/nominate")
        self.client.post("/admin/publish-nominations")
        self.client.post("/logout")
        public_client = self.app.test_client()
        hidden_results = public_client.get("/rankings")
        self.assertNotIn(b"FT_01", hidden_results.data)
        self.assertEqual(
            self.login("admin", "Admin@12345!").status_code,
            302,
        )
        self.client.post(f"/admin/publish-domain-result/{domain_id}")
        with self.app.app_context():
            self.assertEqual(DomainResultPublication.query.filter_by(domain_id=domain_id).count(), 1)
            self.assertGreaterEqual(
                UserNotification.query.filter_by(title=f"{domain.code} results announced").count(),
                3,
            )
            unselected_leader = User.query.filter_by(username="FT_03").one()
            nomination_notice = UserNotification.query.filter_by(
                user_id=unselected_leader.id,
                title="Domain nominations published",
            ).one()
            self.assertIn("was not selected", nomination_notice.body)
        self.client.post("/logout")
        visible_results = public_client.get("/rankings")
        self.assertIn(b"FT_01", visible_results.data)
        self.assertNotIn(b"FT_03", visible_results.data)
        self.assertEqual(self.login("FT_01", "ChangeMe123!").status_code, 302)
        self.assertIn(b"Published ranking", self.client.get("/team").data)
        self.client.post("/logout")
        self.assertEqual(self.login("domain_member", "Member123").status_code, 302)
        self.assertIn(b"Published ranking", self.client.get("/member").data)
        self.client.post("/logout")
        self.assertEqual(self.login("domain_mentor", "Mentor123").status_code, 302)
        self.assertIn(b"Published ranking", self.client.get("/role/Mentor").data)
        self.client.post("/logout")
        self.assertEqual(self.login("domain_coordinator", "Coord123").status_code, 302)
        self.assertIn(b"Published ranking", self.client.get("/role/Coordinator").data)

    def test_certificate_verification_url_uses_canonical_public_domain(self):
        with patch.dict(
            self.app.config,
            {"CERTIFICATE_PUBLIC_BASE_URL": "https://certificates.example.org/"},
        ):
            with self.app.test_request_context("/"):
                self.assertEqual(
                    certificate_verification_url("FTI26-EXAMPLE"),
                    "https://certificates.example.org/certificate/FTI26-EXAMPLE",
                )

    def test_certificate_data_persists_when_initial_data_is_seeded(self):
        with self.app.app_context():
            certificate_type = CertificateType.query.filter_by(
                name="Certificate of Participation"
            ).one()
            template = CertificateTemplate(
                certificate_type=certificate_type,
                event_name="FUTURE-TECH INNOVISION 2026",
                event_date="7 November 2026",
                recipient_role="team_member",
                background_file="temporary.png",
            )
            certificate = Certificate(
                certificate_id="PERSIST-CERTIFICATE",
                type=certificate_type,
                template=template,
                recipient_name="Persistent Recipient",
            )
            db.session.add(certificate)
            db.session.commit()
            seed_initial_data()
            self.assertEqual(Certificate.query.count(), 1)
            self.assertEqual(CertificateTemplate.query.count(), 1)
            self.assertEqual(CertificateType.query.count(), 5)

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        health = self.client.get("/healthz")
        self.assertEqual(health.status_code, 200)
        self.assertEqual(health.json, {"status": "ok"})
        certificate_page = self.client.get("/admin/certificates")
        self.assertEqual(certificate_page.status_code, 200)
        for type_name in (
            "Certificate of Participation",
            "Certificate of Winner",
            "Certificate of Appreciation - Coordinator",
            "Certificate of Appreciation - Mentor",
            "Certificate of Appreciation - Club Head and Judges",
        ):
            self.assertIn(type_name.encode(), certificate_page.data)
        self.assertEqual(
            self.client.get("/admin/certificate-template-starter").status_code,
            200,
        )

    def test_demo_certificate_is_dispatched_listed_and_deletable(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            domain = Domain.query.order_by(Domain.id).first()
            team.domain_id = domain.id
            team.project_title = "Demo smart project"
            student = User(
                username="demo_student",
                role="team_member",
                display_name="Demo Student",
                team_id=team.id,
                email="demo_student@example.edu",
            )
            student.set_password("Student123")
            db.session.add(student)
            db.session.flush()
            db.session.add(TeamMember(
                team_id=team.id,
                full_name="Demo Student",
                prn="DEMO-STUDENT-PRN",
                user_id=student.id,
                email=student.email,
            ))
            db.session.commit()
            student_id = student.id
            expected_domain_name = domain.name

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        image_buffer = io.BytesIO()
        Image.new("RGB", (842, 595), "white").save(image_buffer, format="PNG")
        image_buffer.seek(0)
        template_response = self.client.post(
            "/admin/certificates",
            data={
                "action": "template",
                "event_name": "FUTURE-TECH INNOVISION 2026",
                "event_date": "7 November 2026",
                "event_venue": "N K Orchid College",
                "type_name": "Certificate of Participation",
                "recipient_role": "team_member",
                "positions_json": "{}",
                "template_file": (image_buffer, "demo-background.png"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(
            template_response.status_code,
            302,
            template_response.get_data(as_text=True),
        )
        with self.app.app_context():
            template = CertificateTemplate.query.one()
            template_id = template.id
        self.assertEqual(
            self.client.post(
                f"/admin/certificate-templates/{template_id}/approve"
            ).status_code,
            302,
        )
        page = self.client.get("/admin/certificates")
        self.assertIn(b"Generate and send a demo certificate", page.data)
        self.assertIn(b"demo_student", page.data)
        demo_response = self.client.post(
            "/admin/certificates",
            data={
                "action": "demo_issue",
                "template_id": str(template_id),
                "user_id": str(student_id),
            },
        )
        self.assertEqual(demo_response.status_code, 302)
        with self.app.app_context():
            certificate = Certificate.query.one()
            certificate_db_id = certificate.id
            certificate_id = certificate.certificate_id
            self.assertEqual(certificate.user_id, student_id)
            self.assertEqual(certificate.team_code, "FT_01")
            self.assertEqual(certificate.dispatch_status, "dispatched")
            fields = json.loads(certificate.fields_json)
            self.assertEqual(fields["domain_name"], expected_domain_name)
            self.assertTrue(UserNotification.query.filter_by(
                user_id=student_id,
                title="Demo certificate dispatched: Certificate of Participation",
            ).first())
        issued_page = self.client.get("/admin/certificates")
        self.assertIn(certificate_id.encode(), issued_page.data)
        self.assertIn(b"Delete this issued certificate?", issued_page.data)
        self.client.post("/logout")
        self.assertEqual(self.login("demo_student", "Student123").status_code, 302)
        self.assertIn(
            certificate_id.encode(),
            self.client.get("/member").data,
        )
        pdf_response = self.client.get(f"/certificate/{certificate_id}/download")
        self.assertEqual(pdf_response.status_code, 200)
        self.assertIn(
            certificate_id,
            pymupdf.open(stream=pdf_response.data, filetype="pdf")[0].get_text(),
        )
        self.client.post("/logout")
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        deletion = self.client.post(
            f"/admin/certificates/{certificate_db_id}/delete"
        )
        self.assertEqual(deletion.status_code, 302)
        with self.app.app_context():
            self.assertIsNone(db.session.get(Certificate, certificate_db_id))
        self.assertNotIn(
            f"/certificate/{certificate_id}/download".encode(),
            self.client.get("/admin/certificates").data,
        )

    def test_certificate_template_csv_mapping_download_and_admin_delete(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            member = User(
                username="csv_student",
                role="team_member",
                display_name="CSV Student",
                team_id=team.id,
            )
            member.set_password("Student123")
            db.session.add(member)
            db.session.commit()
            team_id = team.id
            member_user_id = member.id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        starter = self.client.get(
            "/admin/certificate-template-starter"
            "?type_name=Certificate%20of%20Participation"
        )
        self.assertEqual(starter.status_code, 200)
        starter_document = zipfile.ZipFile(io.BytesIO(starter.data))
        self.assertIn(
            b"&lt;name&gt;",
            starter_document.read("word/document.xml"),
        )
        certificate_page = self.client.get("/admin/certificates")
        self.assertEqual(certificate_page.status_code, 200)
        self.assertIn(b'name="template_docx"', certificate_page.data)
        self.assertIn(b"Word source file (optional)", certificate_page.data)
        self.assertIn(b"data-background-picker", certificate_page.data)
        self.assertIn(b"data-separate-background-toggle", certificate_page.data)
        self.assertIn(b"data-use-separate-background", certificate_page.data)
        self.assertIn(b"data-add-text", certificate_page.data)
        self.assertIn(b"data-text-color", certificate_page.data)
        self.assertIn(b"data-field-style-target", certificate_page.data)
        self.assertIn(b"data-field-style-color", certificate_page.data)
        self.assertIn(b"data-field-style-bold", certificate_page.data)
        self.assertIn(b"data-field-style-italic", certificate_page.data)
        docx_preview = self.client.post(
            "/admin/certificate-template/docx-preview",
            data={"template_docx": (io.BytesIO(starter.data), "preview.docx")},
            content_type="multipart/form-data",
        )
        self.assertEqual(docx_preview.status_code, 200)
        self.assertGreater(docx_preview.json["token_count"], 0)
        self.assertTrue(any(
            token["token"] == "name"
            for paragraph in docx_preview.json["paragraphs"]
            for token in paragraph["tokens"]
        ))
        image_buffer = io.BytesIO()
        Image.new("RGB", (842, 595), (25, 40, 60)).save(image_buffer, format="PNG")
        image_buffer.seek(0)
        template_response = self.client.post(
            "/admin/certificates",
            data={
                "action": "template",
                "event_name": "FUTURE-TECH INNOVISION 2026",
                "event_date": "2 November 2026",
                "event_venue": "N K Orchid College",
                "type_name": "Certificate of Participation",
                "recipient_role": "team_member",
                "positions_json": json.dumps({
                    "recipient_name": {
                        "x": 61,
                        "y": 17,
                        "size": 24,
                        "font": "Helvetica",
                        "align": "center",
                        "color": "#cc1100",
                        "bold": True,
                        "italic": True,
                    },
                    "qr": {"x": 18, "y": 82, "size": 6},
                    "docx_field_styles": {
                        "name": {
                            "font": "Courier New",
                            "size": 18,
                            "color": "#aa1122",
                            "bold": True,
                            "italic": True,
                        },
                    },
                    "docx_text_mappings": [{
                        "paragraph_index": 2,
                        "text": "This certificate is presented to",
                        "field": "recipient_role",
                    }],
                    "cover_zones": [{
                        "x": 20,
                        "y": 20,
                        "width": 20,
                        "height": 10,
                        "color": "#ffffff",
                    }],
                    "custom_texts": [{
                        "id": "event-caption",
                        "text": "Awarded by {{event_name}}",
                        "x": 50,
                        "y": 50,
                        "size": 20,
                        "color": "#5326a7",
                        "font": "Times",
                        "bold": True,
                        "italic": False,
                        "align": "center",
                    }],
                }),
                "template_file": (image_buffer, "canva-template.png"),
                "template_docx": (io.BytesIO(starter.data), "editable-template.docx"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(template_response.status_code, 302)
        with self.app.app_context():
            template = CertificateTemplate.query.one()
            template_id = template.id
            self.assertFalse(template.approved)
            self.assertTrue(template.document_file.endswith(".docx"))
        saved_document = self.client.get(
            f"/admin/certificate-templates/{template_id}/document"
        )
        self.assertEqual(saved_document.status_code, 200)
        downloaded_document = saved_document.get_data()
        saved_document.close()
        self.assertEqual(downloaded_document, starter.data)
        self.client.post(f"/admin/certificate-templates/{template_id}/approve")
        incorrect_csv = io.BytesIO(
            b"Serial,Full Name,Team,Project,Domain\n"
            b"1,Alice Example,FT_01,Smart Sensor,IoT Group\n"
        )
        incorrect_mapping = self.client.post(
            "/admin/certificates",
            data={
                "action": "import_csv",
                "template_id": str(template_id),
                "username_column": "Serial",
                "recipient_name_column": "Full Name",
                "team_code_column": "Team",
                "project_title_column": "Project",
                "domain_column": "Domain",
                "recipient_csv": (incorrect_csv, "incorrect-recipients.csv"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(incorrect_mapping.status_code, 400)
        self.assertIn(b"exact login username (not a serial number", incorrect_mapping.data)
        long_recipient_name = "Alice Example " * 18
        csv_buffer = io.BytesIO(
            (
                " Student_ID , Name , Team_ID , Title , Domain , Venue , Event , Date , Role , Day \n"
                f"csv_student,{long_recipient_name},FT_01,Smart Sensor,"
                "IoT Group,Orchid Auditorium,CSV Event Override,3 November 2026,"
                "Project Leader,Monday\n"
            ).encode()
        )
        imported = self.client.post(
            "/admin/certificates",
            data={
                "action": "import_csv",
                "template_id": str(template_id),
                "recipient_csv": (csv_buffer, "recipients.csv"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(imported.status_code, 302)
        with self.app.app_context():
            certificate = Certificate.query.one()
            self.assertEqual(certificate.recipient_name, long_recipient_name.strip())
            self.assertEqual(certificate.template_id, template_id)
            certificate_fields = json.loads(certificate.fields_json)
            self.assertEqual(certificate_fields["recipient_role"], "Project Leader")
            self.assertEqual(certificate_fields["event_day"], "Monday")
            certificate_db_id = certificate.id
            certificate_id = certificate.certificate_id
            self.assertEqual(certificate.dispatch_status, "pending")
            self.assertTrue(certificate_id.startswith("FTI26-"))
            self.assertEqual(len(certificate_id), 38)
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.append([
            "Username", "Name", "Team_ID", "Title", "Domain", "Event", "Date",
            "Role", "Day",
            "Venue", "Email",
        ])
        worksheet.append([
            "csv_student", long_recipient_name.strip(), "FT_01", "Smart Sensor",
            "IoT Group", "CSV Event Override", "3 November 2026",
            "Project Leader", "Monday",
            "Orchid Auditorium", "csv_student@example.edu",
        ])
        excel_buffer = io.BytesIO()
        workbook.save(excel_buffer)
        excel_data = excel_buffer.getvalue()
        preview = self.client.post(
            "/admin/certificate-spreadsheet-headers",
            data={
                "recipient_csv": (io.BytesIO(excel_data), "recipients.xlsx"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(preview.status_code, 200)
        self.assertIn("Username", preview.json["headers"])
        invalid_preview = self.client.post(
            "/admin/certificate-spreadsheet-headers",
            data={
                "recipient_csv": (io.BytesIO(b"not an Excel workbook"), "invalid.xlsx"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(invalid_preview.status_code, 400)
        self.assertIn("valid .xlsx", invalid_preview.json["message"])
        with patch.dict(self.app.config, {
            "TASK_EMAIL_SMTP_HOST": "smtp.example.edu",
            "TASK_EMAIL_SMTP_PORT": 587,
            "TASK_EMAIL_SMTP_USERNAME": "mailer@example.edu",
            "TASK_EMAIL_SMTP_PASSWORD": "test-password",
            "TASK_EMAIL_FROM": "mailer@example.edu",
        }):
            excel_import = self.client.post(
                "/admin/certificates",
                data={
                    "action": "import_csv",
                    "template_id": str(template_id),
                    "email_column": "Email",
                    "recipient_csv": (
                        io.BytesIO(excel_data),
                        "recipients.xlsx",
                    ),
                },
                content_type="multipart/form-data",
            )
        self.assertEqual(excel_import.status_code, 302)
        with self.app.app_context():
            self.assertEqual(Certificate.query.count(), 1)
            certificate = Certificate.query.one()
            self.assertNotEqual(certificate.certificate_id, certificate_id)
            certificate_id = certificate.certificate_id
            self.assertEqual(certificate.dispatch_status, "pending")
        certificate_management = self.client.get("/admin/certificates")
        self.assertIn(b"Replace background (optional)", certificate_management.data)
        self.assertIn(b"Recipient email", certificate_management.data)
        self.assertIn(b"Approve and dispatch", certificate_management.data)
        self.assertIn(b".xlsx", certificate_management.data)
        self.assertIn(b"Generated certificates", certificate_management.data)
        self.assertIn(b"Download Word", certificate_management.data)
        self.client.post("/logout")
        self.assertEqual(self.login("csv_student", "Student123").status_code, 302)
        member_dashboard = self.client.get("/member")
        self.assertNotIn(certificate_id.encode(), member_dashboard.data)
        self.assertEqual(
            self.client.get(f"/certificate/{certificate_id}/download").status_code,
            403,
        )
        self.client.post("/logout")
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        with patch.dict(self.app.config, {
            "TASK_EMAIL_SMTP_HOST": "smtp.example.edu",
            "TASK_EMAIL_SMTP_PORT": 587,
            "TASK_EMAIL_SMTP_USERNAME": "mailer@example.edu",
            "TASK_EMAIL_SMTP_PASSWORD": "test-password",
            "TASK_EMAIL_FROM": "mailer@example.edu",
        }):
            with patch("app.routes.smtplib.SMTP") as smtp_factory:
                smtp_server = MagicMock()
                smtp_factory.return_value.__enter__.return_value = smtp_server
                dispatched = self.client.post(
                    "/admin/certificates/dispatch",
                    data={"scope": "user", "user_id": str(member_user_id)},
                )
        self.assertEqual(dispatched.status_code, 302)
        smtp_server.send_message.assert_called_once()
        email_message = smtp_server.send_message.call_args.args[0]
        self.assertEqual(email_message["To"], "csv_student@example.edu")
        attachments = list(email_message.iter_attachments())
        self.assertEqual(len(attachments), 1)
        self.assertEqual(attachments[0].get_content_type(), "application/pdf")
        self.assertTrue(attachments[0].get_payload(decode=True).startswith(b"%PDF"))
        with self.app.app_context():
            saved_certificate = db.session.get(Certificate, certificate_db_id)
            self.assertEqual(saved_certificate.dispatch_status, "dispatched")
            self.assertIsNotNone(saved_certificate.dispatched_at)
            self.assertTrue(UserNotification.query.filter_by(
                user_id=member_user_id,
                title="Certificate dispatched: Certificate of Participation",
            ).first())
        self.client.post("/logout")
        self.assertEqual(self.login("csv_student", "Student123").status_code, 302)
        member_dashboard = self.client.get("/member")
        self.assertIn(b"Download Word", member_dashboard.data)
        pdf_response = self.client.get(f"/certificate/{certificate_id}/download")
        self.assertEqual(pdf_response.status_code, 200)
        document = pymupdf.open(stream=pdf_response.data, filetype="pdf")
        certificate_text = document[0].get_text()
        self.assertIn(certificate_id, certificate_text)
        self.assertGreaterEqual(len(document[0].get_images()), 2)
        self.assertEqual(certificate_text.count("Alice"), 18, certificate_text)
        self.assertEqual(certificate_text.count("Example"), 18, certificate_text)
        name_spans = [
            span
            for block in document[0].get_text("dict")["blocks"]
            for line in block.get("lines", [])
            for span in line["spans"]
            if "Alice" in span["text"]
        ]
        self.assertTrue(name_spans)
        self.assertTrue(all(span["color"] == 0xCC1100 for span in name_spans))
        self.assertTrue(all("Bold" in span["font"] for span in name_spans))
        self.assertTrue(all("Oblique" in span["font"] for span in name_spans))
        number_spans = [
            span
            for block in document[0].get_text("dict")["blocks"]
            for line in block.get("lines", [])
            for span in line["spans"]
            if certificate_id in span["text"]
        ]
        qr_images = [
            image["bbox"]
            for image in document[0].get_image_info()
            if (
                abs(
                    (image["bbox"][2] - image["bbox"][0])
                    - (image["bbox"][3] - image["bbox"][1])
                ) < 1
                and image["bbox"][2] - image["bbox"][0]
                < document[0].rect.width * 0.2
            )
        ]
        self.assertTrue(number_spans)
        self.assertTrue(qr_images)
        self.assertGreaterEqual(number_spans[0]["bbox"][1], qr_images[-1][3])
        self.assertIn("IoT Group", document[0].get_text())
        self.assertIn("FT_01", document[0].get_text())
        self.assertIn("Smart Sensor", document[0].get_text())
        self.assertIn("Orchid Auditorium", document[0].get_text())
        self.assertIn("CSV Event Override", document[0].get_text())
        self.assertIn("Awarded by CSV Event Override", document[0].get_text())
        self.assertIn("3 November 2026", document[0].get_text())
        rendered_page = document[0].get_pixmap()
        cover_x = int(rendered_page.width * 0.2)
        cover_y = int(rendered_page.height * 0.2)
        cover_offset = (cover_y * rendered_page.width + cover_x) * rendered_page.n
        self.assertGreaterEqual(
            min(rendered_page.samples[cover_offset:cover_offset + 3]),
            245,
        )
        document.close()
        word_response = self.client.get(
            f"/certificate/{certificate_id}/word-download"
        )
        self.assertEqual(word_response.status_code, 200)
        merged_docx = zipfile.ZipFile(io.BytesIO(word_response.data))
        merged_xml = merged_docx.read("word/document.xml")
        self.assertIn(b"Courier New", merged_xml)
        self.assertIn(b"AA1122", merged_xml)
        self.assertIn(b"Project Leader", merged_xml)
        self.assertNotIn(b"This certificate is presented to", merged_xml)
        self.assertIn(b"<w:b w:val=\"1\"", merged_xml)
        self.assertIn(b"<w:i w:val=\"1\"", merged_xml)
        word_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        drawing_ns = (
            "http://schemas.openxmlformats.org/drawingml/2006/"
            "wordprocessingDrawing"
        )
        merged_root = ET.fromstring(merged_xml)
        anchors = merged_root.findall(f".//{{{drawing_ns}}}anchor")
        self.assertTrue(anchors)
        position_h = anchors[-1].find(f"{{{drawing_ns}}}positionH")
        position_v = anchors[-1].find(f"{{{drawing_ns}}}positionV")
        extent = anchors[-1].find(f"{{{drawing_ns}}}extent")
        page_size = merged_root.find(f".//{{{word_ns}}}sectPr/{{{word_ns}}}pgSz")
        self.assertIsNotNone(position_h)
        self.assertIsNotNone(position_v)
        self.assertIsNotNone(extent)
        self.assertIsNotNone(page_size)
        page_width_emu = int(page_size.get(f"{{{word_ns}}}w")) * 635
        page_height_emu = int(page_size.get(f"{{{word_ns}}}h")) * 635
        expected_qr_size = int(page_width_emu * 6 / 100)
        expected_qr_left = int(page_width_emu * 18 / 100 - int(extent.get("cx")) / 2)
        expected_qr_top = int(page_height_emu * 82 / 100 - expected_qr_size / 2)
        self.assertAlmostEqual(
            int(position_h.findtext(f"{{{drawing_ns}}}posOffset")),
            expected_qr_left,
            delta=2,
        )
        self.assertAlmostEqual(
            int(position_v.findtext(f"{{{drawing_ns}}}posOffset")),
            expected_qr_top,
            delta=2,
        )
        self.assertGreater(int(extent.get("cx")), expected_qr_size)
        self.assertGreater(int(extent.get("cy")), expected_qr_size)
        self.assertIn(long_recipient_name.strip().encode(), merged_xml)
        self.assertNotIn(certificate_id.encode(), merged_xml)
        self.assertNotIn(b"&lt;name&gt;", merged_xml)
        self.assertNotIn(b"&lt;qr&gt;", merged_xml)
        qr_image_names = [
            name for name in merged_docx.namelist()
            if name.startswith("word/media/certificate-qr-")
        ]
        self.assertEqual(len(qr_image_names), 1)
        merged_qr = Image.open(io.BytesIO(merged_docx.read(qr_image_names[0])))
        self.assertGreater(merged_qr.width, merged_qr.height)
        self.assertGreater(
            sum(
                1
                for pixel in merged_qr.crop(
                    (0, merged_qr.width // 3, merged_qr.width, merged_qr.height)
                ).convert("RGB").getdata()
                if max(pixel) < 100
            ),
            0,
        )
        merged_docx.close()
        self.client.post("/logout")
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        updated_template = self.client.post(
            f"/admin/certificate-templates/{template_id}/edit",
            data={
                "event_name": "Updated Event Design",
                "event_date": "4 November 2026",
                "event_venue": "Updated Venue",
                "recipient_role": "team_member",
                "positions_json": "{}",
            },
        )
        self.assertEqual(updated_template.status_code, 302)
        with self.app.app_context():
            saved_certificate = db.session.get(Certificate, certificate_db_id)
            snapshot = json.loads(saved_certificate.template_snapshot_json)
            self.assertEqual(snapshot["event_name"], "FUTURE-TECH INNOVISION 2026")
            self.assertTrue(snapshot["document_file"])
            self.assertTrue(
                os.path.isfile(
                    os.path.join(
                        self.upload_dir.name,
                        "certificate_templates",
                        snapshot["background_file"],
                    )
                )
            )
            self.assertTrue(
                os.path.isfile(
                    os.path.join(
                        self.upload_dir.name,
                        "certificate_templates",
                        snapshot["document_file"],
                    )
                )
            )
        old_design_download = self.client.get(
            f"/certificate/{certificate_id}/download"
        )
        self.assertEqual(old_design_download.status_code, 200)
        old_design_pdf = pymupdf.open(
            stream=old_design_download.data,
            filetype="pdf",
        )
        self.assertIn("CSV Event Override", old_design_pdf[0].get_text())
        old_design_pdf.close()
        old_design_word = self.client.get(
            f"/certificate/{certificate_id}/word-download"
        )
        self.assertEqual(old_design_word.status_code, 200)
        self.assertIn(
            long_recipient_name.strip().encode(),
            zipfile.ZipFile(io.BytesIO(old_design_word.data)).read(
                "word/document.xml"
            ),
        )
        self.assertEqual(
            self.client.post(
                f"/admin/certificate-templates/{template_id}/delete"
            ).status_code,
            302,
        )
        preserved_word = self.client.get(
            f"/certificate/{certificate_id}/word-download"
        )
        self.assertEqual(preserved_word.status_code, 200)
        self.client.post(f"/admin/certificates/{certificate_db_id}/delete")
        with self.app.app_context():
            self.assertIsNone(db.session.get(Certificate, certificate_db_id))

    def test_word_only_certificate_template_creates_pdf_and_renders_certificate(self):
            self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
            starter = self.client.get(
                "/admin/certificate-template-starter"
                "?type_name=Certificate%20of%20Participation"
            )
            self.assertEqual(starter.status_code, 200)

            pdf_document = pymupdf.open()
            pdf_document.new_page(width=842, height=595)
            rendered_pdf = pdf_document.tobytes()
            pdf_document.close()

            with patch(
                "app.routes.convert_certificate_docx_to_pdf",
                return_value=rendered_pdf,
            ) as convert_docx:
                preview = self.client.post(
                    "/admin/certificate-template/docx-preview-pdf",
                    data={
                        "template_docx": (
                            io.BytesIO(starter.data),
                            "preview.docx",
                        ),
                    },
                    content_type="multipart/form-data",
                )
                self.assertEqual(preview.status_code, 200)
                self.assertEqual(preview.mimetype, "application/pdf")
                self.assertTrue(preview.data.startswith(b"%PDF"))
                self.assertEqual(
                    convert_docx.call_args.args[0],
                    starter.data,
                )

                created = self.client.post(
                    "/admin/certificates",
                    data={
                        "action": "template",
                        "event_name": "FUTURE-TECH INNOVISION 2026",
                        "event_date": "7 November 2026",
                        "event_venue": "N K Orchid College",
                        "type_name": "Certificate of Participation",
                        "recipient_role": "team_member",
                        "positions_json": "{}",
                        "template_docx": (
                            io.BytesIO(starter.data),
                            "word-only.docx",
                        ),
                    },
                    content_type="multipart/form-data",
                )
                self.assertEqual(created.status_code, 302, created.get_data(as_text=True))

                with self.app.app_context():
                    template = CertificateTemplate.query.one()
                    self.assertTrue(template.background_file.endswith(".pdf"))
                    self.assertTrue(template.document_file.endswith(".docx"))
                    positions = json.loads(template.positions_json)
                    self.assertTrue(positions["docx_pdf_primary"])
                    template_id = template.id
                    certificate_type_id = template.type_id
                    certificate = Certificate(
                        certificate_id="FTI26-WORDONLY-TEST",
                        type_id=certificate_type_id,
                        template_id=template_id,
                        recipient_name="Word Only Recipient",
                        recipient_role="Team Member",
                        team_code="FT_01",
                        fields_json=json.dumps({
                            "event_name": "FUTURE-TECH INNOVISION 2026",
                        }),
                        dispatch_status="dispatched",
                        template_snapshot_json=json.dumps({
                            "background_file": template.background_file,
                            "document_file": template.document_file,
                            "positions_json": template.positions_json,
                            "page_width": template.page_width,
                            "page_height": template.page_height,
                        }),
                    )
                    db.session.add(certificate)
                    db.session.commit()

                download = self.client.get(
                    "/certificate/FTI26-WORDONLY-TEST/download"
                )
                self.assertEqual(download.status_code, 200)
                self.assertEqual(download.mimetype, "application/pdf")
                self.assertEqual(download.data, rendered_pdf)

    def test_merged_word_certificate_keeps_opc_default_namespaces(self):
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        starter = self.client.get(
            "/admin/certificate-template-starter"
            "?type_name=Certificate%20of%20Participation"
        )
        self.assertEqual(starter.status_code, 200)
        merged = merged_certificate_docx(
            io.BytesIO(starter.data),
            {
                "recipient_name": "Test Recipient",
                "certificate_id": "FTI26-MERGE-TEST",
            },
            "https://example.test/certificates/FTI26-MERGE-TEST",
        )
        with zipfile.ZipFile(merged) as archive:
            relationships = archive.read("word/_rels/document.xml.rels")
            content_types = archive.read("[Content_Types].xml")
        self.assertIn(
            b'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"',
            relationships,
        )
        self.assertIn(
            b'xmlns="http://schemas.openxmlformats.org/package/2006/content-types"',
            content_types,
        )
        self.assertNotIn(b"ns0:", relationships)
        self.assertNotIn(b"ns0:", content_types)

    def test_onlyoffice_editor_saves_word_and_invalidates_approval(self):
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        starter = self.client.get(
            "/admin/certificate-template-starter"
            "?type_name=Certificate%20of%20Participation"
        )
        self.assertEqual(starter.status_code, 200)
        pdf_document = pymupdf.open()
        pdf_document.new_page(width=842, height=595)
        rendered_pdf = pdf_document.tobytes()
        pdf_document.close()
        with patch(
            "app.routes.convert_certificate_docx_to_pdf",
            return_value=rendered_pdf,
        ):
            created = self.client.post(
                "/admin/certificates",
                data={
                    "action": "template",
                    "event_name": "FUTURE-TECH INNOVISION 2026",
                    "event_date": "7 November 2026",
                    "event_venue": "N K Orchid College",
                    "type_name": "Certificate of Participation",
                    "recipient_role": "team_member",
                    "positions_json": "{}",
                    "template_docx": (
                        io.BytesIO(starter.data),
                        "onlyoffice-word.docx",
                    ),
                },
                content_type="multipart/form-data",
            )
        self.assertEqual(created.status_code, 302)
        with self.app.app_context():
            template = CertificateTemplate.query.one()
            template_id = template.id
            old_document_file = template.document_file
            old_background_file = template.background_file
            db.session.add(Certificate(
                certificate_id="FTI26-ONLYOFFICE-HISTORY",
                type_id=template.type_id,
                template_id=template.id,
                recipient_name="Historical Recipient",
                recipient_role="Team Member",
                dispatch_status="dispatched",
            ))
            db.session.commit()
        self.assertEqual(
            self.client.post(
                f"/admin/certificate-templates/{template_id}/approve"
            ).status_code,
            302,
        )
        certificate_page = self.client.get("/admin/certificates")
        self.assertEqual(certificate_page.status_code, 200)
        self.assertIn(
            b"The in-page Word editor will be available",
            certificate_page.data,
        )

        previous_server_url = self.app.config.get("ONLYOFFICE_SERVER_URL", "")
        previous_secret = self.app.config.get("ONLYOFFICE_JWT_SECRET", "")
        self.app.config.update(
            ONLYOFFICE_SERVER_URL="https://docs.example.test",
            ONLYOFFICE_JWT_SECRET="a-test-onlyoffice-secret",
        )
        try:
            config_response = self.client.get(
                f"/admin/certificate-templates/{template_id}/editor-config"
            )
            self.assertEqual(config_response.status_code, 200)
            editor = config_response.get_json()
            editor_config = editor["config"]
            token_payload = decode_onlyoffice_token(
                editor_config["token"], "a-test-onlyoffice-secret"
            )
            self.assertEqual(token_payload["document"]["key"], editor_config["document"]["key"])
            self.assertEqual(
                editor_config["document"]["url"].split("/", 3)[2],
                "localhost",
            )
            signed_document = self.client.get(
                editor_config["document"]["url"].split("localhost", 1)[1]
            )
            self.assertEqual(signed_document.status_code, 200)
            self.assertTrue(signed_document.data.startswith(b"PK"))
            signed_document.close()

            callback_body = {
                "key": editor_config["document"]["key"],
                "status": 2,
                "url": "https://docs.example.test/edited-certificate.docx",
            }
            callback_token = encode_onlyoffice_token(
                callback_body, "a-test-onlyoffice-secret"
            )
            rejected_callback = self.client.post(
                f"/onlyoffice/certificate-templates/{template_id}/callback"
                f"?key={callback_body['key']}",
                json=callback_body,
                headers={"Authorization": "Bearer invalid-token"},
            )
            self.assertEqual(rejected_callback.status_code, 403)
            download = MagicMock()
            download.__enter__.return_value = download
            download.geturl.return_value = callback_body["url"]
            download.read.return_value = starter.data
            office_opener = MagicMock()
            office_opener.open.return_value = download
            with (
                patch(
                    "app.routes.urllib.request.build_opener",
                    return_value=office_opener,
                ),
                patch(
                    "app.routes.convert_certificate_docx_to_pdf",
                    return_value=rendered_pdf,
                ),
            ):
                callback_response = self.client.post(
                    f"/onlyoffice/certificate-templates/{template_id}/callback"
                    f"?key={callback_body['key']}",
                    json=callback_body,
                    headers={"Authorization": f"Bearer {callback_token}"},
                )
            self.assertEqual(callback_response.status_code, 200)
            self.assertEqual(callback_response.get_json(), {"error": 0})
            with self.app.app_context():
                template = db.session.get(CertificateTemplate, template_id)
                self.assertFalse(template.approved)
                self.assertNotEqual(template.document_file, editor["revision"])
                historical = Certificate.query.filter_by(
                    certificate_id="FTI26-ONLYOFFICE-HISTORY"
                ).one()
                snapshot = json.loads(historical.template_snapshot_json)
                self.assertEqual(snapshot["document_file"], old_document_file)
                self.assertEqual(snapshot["background_file"], old_background_file)
                self.assertTrue(
                    os.path.isfile(
                        os.path.join(
                            self.app.config["UPLOAD_FOLDER"],
                            "certificate_templates",
                            old_document_file,
                        )
                    )
                )
                self.assertTrue(
                    os.path.isfile(
                        os.path.join(
                            self.app.config["UPLOAD_FOLDER"],
                            "certificate_templates",
                            template.document_file,
                        )
                    )
                )
        finally:
            self.app.config.update(
                ONLYOFFICE_SERVER_URL=previous_server_url,
                ONLYOFFICE_JWT_SECRET=previous_secret,
            )

    def test_deleting_template_preserves_issued_certificate_download(self):
        image_buffer = io.BytesIO()
        Image.new("RGB", (524, 724), "white").save(image_buffer, format="PNG")
        background_filename = "delete-template-preserved.png"
        template_directory = os.path.join(
            self.upload_dir.name, "certificate_templates"
        )
        os.makedirs(template_directory, exist_ok=True)
        with open(os.path.join(template_directory, background_filename), "wb") as file:
            file.write(image_buffer.getvalue())

        with self.app.app_context():
            certificate_type = CertificateType.query.filter_by(
                name="Certificate of Participation"
            ).one()
            template = CertificateTemplate(
                type_id=certificate_type.id,
                event_name="FUTURE-TECH INNOVISION 2026",
                event_date="2 November 2026",
                event_venue="Orchid Auditorium",
                recipient_role="team_member",
                background_file=background_filename,
                positions_json=json.dumps({
                    "custom_texts": [{
                        "id": "award-line",
                        "text": "Presented at {{event_name}}",
                        "x": 50,
                        "y": 35,
                        "size": 20,
                        "color": "#20242c",
                        "font": "Helvetica",
                        "bold": True,
                        "italic": False,
                        "align": "center",
                    }],
                }),
                page_width=524,
                page_height=724,
                approved=True,
            )
            db.session.add(template)
            db.session.flush()
            template_id = template.id
            certificate = Certificate(
                certificate_id="FTI26-TEMPLATEDELETE",
                type_id=certificate_type.id,
                recipient_name="Preserved Recipient",
                recipient_role="Team Member",
                template_id=template.id,
                fields_json=json.dumps({"domain_name": "CodeWave"}),
            )
            db.session.add(certificate)
            db.session.commit()
            certificate_id = certificate.certificate_id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        page = self.client.get("/admin/certificates")
        self.assertIn(b"Delete template", page.data)
        self.assertEqual(
            self.client.post(
                f"/admin/certificate-templates/{template_id}/delete"
            ).status_code,
            302,
        )
        with self.app.app_context():
            self.assertIsNone(db.session.get(CertificateTemplate, template_id))
            preserved = Certificate.query.filter_by(
                certificate_id=certificate_id
            ).one()
            self.assertIsNone(preserved.template_id)
            snapshot = json.loads(preserved.template_snapshot_json)
            self.assertEqual(snapshot["background_file"], background_filename)
            self.assertTrue(
                os.path.isfile(os.path.join(template_directory, background_filename))
            )
        download = self.client.get(f"/certificate/{certificate_id}/download")
        self.assertEqual(download.status_code, 200)
        document = pymupdf.open(stream=download.data, filetype="pdf")
        self.assertIn("Presented at FUTURE-TECH INNOVISION 2026", document[0].get_text())
        document.close()

    def test_bulk_certificate_deletion_allows_template_editing_again(self):
        with self.app.app_context():
            certificate_type = CertificateType.query.filter_by(
                name="Certificate of Appreciation - Mentor"
            ).one()
            template = CertificateTemplate(
                type_id=certificate_type.id,
                event_name="FUTURE-TECH INNOVISION 2026",
                event_date="2 November 2026",
                event_venue="Orchid Auditorium",
                recipient_role="mentor",
                background_file="bulk-template.png",
                positions_json="{}",
                approved=True,
            )
            db.session.add(template)
            db.session.flush()
            certificate = Certificate(
                certificate_id="FTI26-BULKDELETE",
                type_id=certificate_type.id,
                recipient_name="Delete Me",
                recipient_role="Team Member",
                template_id=template.id,
                file_path="bulk-certificate.pdf",
            )
            db.session.add(certificate)
            db.session.commit()
            template_id = template.id
        certificate_path = os.path.join(
            self.upload_dir.name, "certificates", "bulk-certificate.pdf"
        )
        with open(certificate_path, "wb") as file:
            file.write(b"%PDF test")

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        self.assertEqual(
            self.client.post("/admin/certificates/delete-all").status_code,
            302,
        )
        with self.app.app_context():
            self.assertEqual(Certificate.query.count(), 0)
            self.assertIsNotNone(db.session.get(CertificateTemplate, template_id))
        self.assertFalse(os.path.exists(certificate_path))
        edited = self.client.post(
            f"/admin/certificate-templates/{template_id}/edit",
            data={
                "event_name": "Updated Event",
                "event_date": "3 November 2026",
                "event_venue": "Updated Venue",
                "recipient_role": "mentor",
                "positions_json": "{}",
            },
        )
        self.assertEqual(edited.status_code, 302)

    def test_portrait_role_certificate_keeps_reference_page_shape(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            account = User(
                username="portrait_member",
                role="team_member",
                team_id=team.id,
            )
            account.set_password("PortraitPass12")
            db.session.add(account)
            db.session.commit()

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        portrait = Image.new("RGB", (524, 724), "white")
        image_buffer = io.BytesIO()
        portrait.save(image_buffer, format="PNG")
        image_buffer.seek(0)
        saved = self.client.post(
            "/admin/certificates",
            data={
                "action": "template",
                "event_name": "FUTURE-TECH INNOVISION 2026",
                "event_date": "2 November 2026",
                "event_venue": "Orchid Auditorium",
                "type_name": "Certificate of Participation",
                "recipient_role": "team_member",
                "positions_json": "{}",
                "template_file": (image_buffer, "portrait-template.png"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(saved.status_code, 302)
        with self.app.app_context():
            template = CertificateTemplate.query.one()
            self.assertEqual(template.recipient_role, "team_member")
            self.assertAlmostEqual(template.page_width / template.page_height, 524 / 724)
            template_id = template.id
        certificate_page = self.client.get("/admin/certificates")
        self.assertEqual(certificate_page.status_code, 200)
        self.assertIn(b"Certificate studio", certificate_page.data)
        self.assertIn(b"recipient_name", certificate_page.data)
        self.assertIn(b"certificate_number", certificate_page.data)
        self.client.post(f"/admin/certificate-templates/{template_id}/approve")
        csv_buffer = io.BytesIO(
            b"Username,Full Name,Team,Project,Domain\n"
            b"portrait_member,Portrait Student,FT_01,Smart Sensor,"
            b"IoT & Robotics / Multimedia Group\n"
        )
        issued = self.client.post(
            "/admin/certificates",
            data={
                "action": "import_csv",
                "template_id": str(template_id),
                "username_column": "Username",
                "recipient_name_column": "Full Name",
                "team_code_column": "Team",
                "project_title_column": "Project",
                "domain_column": "Domain",
                "recipient_csv": (csv_buffer, "portrait-recipients.csv"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(issued.status_code, 302)
        with self.app.app_context():
            certificate = Certificate.query.one()
            certificate_id = certificate.certificate_id
            account_id = certificate.user_id
        self.assertEqual(self.client.post(
            "/admin/certificates/dispatch",
            data={"scope": "user", "user_id": str(account_id)},
        ).status_code, 302)
        self.client.post("/logout")
        self.assertEqual(self.login("portrait_member", "PortraitPass12").status_code, 302)
        pdf = self.client.get(f"/certificate/{certificate_id}/download")
        self.assertEqual(pdf.status_code, 200)
        document = pymupdf.open(stream=pdf.data, filetype="pdf")
        page = document[0].rect
        self.assertAlmostEqual(page.width / page.height, 524 / 724, places=2)
        self.assertIn("Portrait Student", document[0].get_text())
        document.close()

    def test_post_forms_reject_requests_without_csrf_tokens(self):
        self.app.config["WTF_CSRF_ENABLED"] = True
        try:
            response = self.client.post(
                "/login",
                data={"username": "admin", "password": "Admin@12345!"},
            )
            self.assertEqual(response.status_code, 400)
        finally:
            self.app.config["WTF_CSRF_ENABLED"] = False

    def test_admin_workflow_templates_render(self):
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        with self.app.app_context():
            team_id = Team.query.filter_by(team_code="FT_01").one().id
            judge = User(
                username="assignment_page_judge",
                role="judge",
                display_name="Assignment Page Judge",
            )
            judge.set_password("AssignmentPagePassword123!")
            db.session.add(judge)
            db.session.flush()
            db.session.add(JudgeAssignment(judge_id=judge.id, team_id=team_id))
            db.session.commit()
        assignment_page = self.client.get("/admin/judge-assignments")
        self.assertEqual(assignment_page.status_code, 200)
        self.assertIn(b"Assignment Page Judge", assignment_page.data)
        self.assertIn(
            f'value="{team_id}" checked'.encode(),
            assignment_page.data,
        )
        for path in (
            "/admin",
            "/admin/teams",
            "/admin/users",
            "/admin/judge-assignments",
            "/admin/role-assignments",
            "/admin/branding",
            "/admin/monitor",
            "/admin/announcements",
            f"/admin/admin-evaluation/{team_id}",
            "/account/password",
        ):
            with self.subTest(path=path):
                response = self.client.get(path)
                self.assertEqual(response.status_code, 200)
                if path == "/admin/teams":
                    self.assertIn(b"Project Management", response.data)
                    self.assertIn(b"admin-team-table", response.data)
                if path == "/admin/users":
                    self.assertIn(b"Select one or two teams for this coordinator.", response.data)

    def test_default_branding_assets_render_without_uploaded_files(self):
        with self.app.app_context():
            db.session.add_all(
                [
                    SiteSetting(key="college_logo", value="college_logo.jpg"),
                    SiteSetting(key="club_logo", value="club_logo.png"),
                    SiteSetting(
                        key="college_banner_image", value="old_uploaded_header.png"
                    ),
                ]
            )
            db.session.commit()

        response = self.client.get("/login")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"/branding/college_logo.png", response.data)
        self.assertIn(b"/branding/club_logo.jpg", response.data)
        self.assertIn(b"/branding/header.png", response.data)
        self.assertIn(b"/static/branding/favicon.png?v=1", response.data)

        for filename in ("college_logo.png", "club_logo.jpg", "header.png"):
            with self.subTest(filename=filename):
                asset = self.client.get(f"/branding/{filename}")
                self.assertEqual(asset.status_code, 200)
                self.assertGreater(len(asset.data), 0)
                asset.close()

    def test_coordinator_can_only_mark_attendance_for_assigned_teams(self):
        with self.app.app_context():
            teams = Team.query.filter(Team.team_code.in_(["FT_01", "FT_02"])).order_by(Team.team_code).all()
            first_member = TeamMember(team_id=teams[0].id, full_name="Assigned Student", prn="ATTEND001")
            second_member = TeamMember(team_id=teams[1].id, full_name="Other Student", prn="ATTEND002")
            coordinator = User(username="attendance_coordinator", role="coordinator")
            coordinator.set_password("AttendancePassword123!")
            db.session.add_all([first_member, second_member, coordinator])
            db.session.flush()
            db.session.add(CoordinatorTeamAssignment(
                coordinator_id=coordinator.id,
                team_id=teams[0].id,
            ))
            db.session.commit()
            first_member_id, second_member_id = first_member.id, second_member.id

        self.assertEqual(self.login("attendance_coordinator", "AttendancePassword123!").status_code, 302)
        roster = self.client.get("/attendance?event_date=2026-03-10")
        self.assertEqual(roster.status_code, 200)
        self.assertIn(b"Assigned Student", roster.data)
        self.assertNotIn(b"Other Student", roster.data)
        response = self.client.post("/attendance", data={
            "event_date": "2026-03-10",
            f"status_{first_member_id}": "present",
        })
        self.assertEqual(response.status_code, 302)
        denied = self.client.post("/attendance", data={
            "event_date": "2026-03-10",
            f"status_{second_member_id}": "present",
        })
        self.assertEqual(denied.status_code, 403)
        with self.app.app_context():
            record = Attendance.query.one()
            self.assertEqual(record.member_id, first_member_id)
            self.assertEqual(record.status, "present")

    def test_judge_can_only_mark_attendance_for_assigned_teams(self):
        with self.app.app_context():
            teams = Team.query.filter(
                Team.team_code.in_(["FT_01", "FT_02"])
            ).order_by(Team.team_code).all()
            assigned_member = TeamMember(
                team_id=teams[0].id,
                full_name="Judge Assigned Student",
                prn="JUDGEATTEND001",
            )
            other_member = TeamMember(
                team_id=teams[1].id,
                full_name="Judge Other Student",
                prn="JUDGEATTEND002",
            )
            judge = User(username="attendance_judge", role="judge")
            judge.set_password("JudgeAttendance1")
            db.session.add_all([assigned_member, other_member, judge])
            db.session.flush()
            db.session.add(
                JudgeAssignment(judge_id=judge.id, team_id=teams[0].id)
            )
            db.session.commit()
            assigned_member_id, other_member_id = assigned_member.id, other_member.id

        self.assertEqual(
            self.login("attendance_judge", "JudgeAttendance1").status_code, 302
        )
        dashboard = self.client.get("/judge")
        self.assertEqual(dashboard.status_code, 200)
        self.assertIn(b"Take attendance", dashboard.data)
        roster = self.client.get("/attendance?event_date=2026-03-11")
        self.assertEqual(roster.status_code, 200)
        self.assertIn(b"Judge Assigned Student", roster.data)
        self.assertNotIn(b"Judge Other Student", roster.data)
        accepted = self.client.post(
            "/attendance",
            data={
                "event_date": "2026-03-11",
                f"status_{assigned_member_id}": "present",
            },
        )
        self.assertEqual(accepted.status_code, 302)
        denied = self.client.post(
            "/attendance",
            data={
                "event_date": "2026-03-11",
                f"status_{other_member_id}": "present",
            },
        )
        self.assertEqual(denied.status_code, 403)

    def test_admin_can_delete_announcement_and_account(self):
        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        with self.app.app_context():
            account = User(username="remove_me", role="mentor", display_name="Remove Me")
            account.set_password("DeletePass1")
            announcement = Announcement(title="Temporary update", body="Remove this update")
            db.session.add_all([account, announcement])
            db.session.commit()
            account_id, announcement_id = account.id, announcement.id

        accounts_page = self.client.get("/admin/users")
        self.assertEqual(accounts_page.status_code, 200)
        self.assertIn(b"Delete", accounts_page.data)
        self.assertEqual(
            self.client.post(f"/admin/users/{account_id}/delete").status_code, 302
        )
        self.assertEqual(
            self.client.post(
                f"/admin/announcements/{announcement_id}/delete"
            ).status_code,
            302,
        )
        with self.app.app_context():
            self.assertIsNone(db.session.get(User, account_id))
            self.assertIsNone(db.session.get(Announcement, announcement_id))

    def test_deleting_member_account_preserves_inactive_roster_history(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            admin = User.query.filter_by(role="admin").one()
            member_user = User(
                username="member_to_delete",
                role="team_member",
                team_id=team.id,
                display_name="Member To Delete",
            )
            member_user.set_password("MemberPassword123!")
            db.session.add(member_user)
            db.session.flush()
            member = TeamMember(
                team_id=team.id,
                full_name="Member To Delete",
                prn="DELETE001",
                user=member_user,
            )
            db.session.add(member)
            db.session.flush()
            attendance = Attendance(
                member_id=member.id,
                event_date=datetime(2026, 3, 11).date(),
                status="present",
                marked_by=admin.id,
            )
            db.session.add(attendance)
            db.session.commit()
            member_user_id = member_user.id
            member_id = member.id
            attendance_id = attendance.id

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.post(f"/admin/users/{member_user_id}/delete")
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            self.assertIsNone(db.session.get(User, member_user_id))
            member = db.session.get(TeamMember, member_id)
            self.assertFalse(member.active)
            self.assertIsNone(member.user_id)
            self.assertIsNotNone(db.session.get(Attendance, attendance_id))
            self.assertNotIn(member, member.team.members)

    def test_admin_announcement_sends_in_app_notification_to_active_users(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            recipient = User(
                username="broadcast_member",
                role="team_member",
                display_name="Broadcast Member",
                team_id=team.id,
            )
            recipient.set_password("BroadcastPassword123!")
            db.session.add(recipient)
            db.session.flush()
            recipient_id = recipient.id
            inactive_recipient = User(
                username="inactive_broadcast_member",
                role="team_member",
                active=False,
                team_id=team.id,
            )
            inactive_recipient.set_password("InactiveBroadcastPassword123!")
            db.session.add(inactive_recipient)
            db.session.commit()

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        published = self.client.post("/admin/announcements", data={
            "title": "Club-wide notification test",
            "body": "Please review this update in your account.",
            "notify_all_active": "1",
        })
        self.assertEqual(published.status_code, 200)
        with self.app.app_context():
            notification = UserNotification.query.filter_by(
                user_id=recipient_id,
                title="Club-wide notification test",
            ).one()
            notification_id = notification.id
            self.assertFalse(notification.read)
            self.assertFalse(UserNotification.query.join(
                User, UserNotification.user_id == User.id
            ).filter(
                User.username == "inactive_broadcast_member",
                UserNotification.title == "Club-wide notification test",
            ).first())

        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "broadcast_member",
            "password": "BroadcastPassword123!",
            "role": "team_member",
        }).status_code, 302)
        page = member_client.get("/")
        self.assertIn(b"Club-wide notification test", page.data)
        self.assertIn(b"Please review this update in your account.", page.data)
        self.assertIn(b"Mark as read", page.data)
        self.assertEqual(self.client.post(
            f"/account/notifications/{notification_id}/read"
        ).status_code, 404)
        with self.app.app_context():
            self.assertFalse(db.session.get(UserNotification, notification_id).read)
        marked = member_client.post(
            f"/account/notifications/{notification_id}/read",
            headers={"Referer": "/"},
        )
        self.assertEqual(marked.status_code, 302)
        updated_page = member_client.get("/")
        self.assertNotIn(b"Mark as read", updated_page.data)
        with self.app.app_context():
            self.assertTrue(db.session.get(UserNotification, notification_id).read)

    def test_eligible_certificates_render_pdf_and_are_recipient_scoped(self):
        image_buffer = io.BytesIO()
        Image.new("RGB", (524, 724), "white").save(image_buffer, format="PNG")
        background_filename = "eligible-certificate-template.png"
        template_directory = os.path.join(
            self.upload_dir.name, "certificate_templates"
        )
        os.makedirs(template_directory, exist_ok=True)
        with open(os.path.join(template_directory, background_filename), "wb") as file:
            file.write(image_buffer.getvalue())
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            team.domain_id = Domain.query.order_by(Domain.id).first().id
            domain_id = team.domain_id
            account = User(username="certificate_member", role="team_member", team_id=team.id)
            account.set_password("CertificatePassword123!")
            member = TeamMember(
                team_id=team.id,
                full_name="Certificate Student",
                prn="CERT001",
                user=account,
            )
            db.session.add(member)
            db.session.commit()
            account_id = account.id
            certificate_type = CertificateType.query.filter_by(
                name="Certificate of Participation"
            ).one()
            certificate_type_id = certificate_type.id
            for certificate_type_name in (
                "Certificate of Participation",
                "Certificate of Winner",
                "Certificate of Appreciation - Mentor",
                "Certificate of Appreciation - Coordinator",
            ):
                template_type = CertificateType.query.filter_by(
                    name=certificate_type_name
                ).one()
                recipient_role = (
                    "team_member"
                    if certificate_type_name in {
                        "Certificate of Participation",
                        "Certificate of Winner",
                    }
                    else "mentor"
                    if "Mentor" in certificate_type_name
                    else "coordinator"
                )
                db.session.add(CertificateTemplate(
                    type_id=template_type.id,
                    event_name="FUTURE-TECH INNOVISION 2026",
                    event_date="2 November 2026",
                    event_venue="Orchid Auditorium",
                    recipient_role=recipient_role,
                    background_file=background_filename,
                    positions_json="{}",
                    page_width=524,
                    page_height=724,
                    approved=True,
                ))
            db.session.commit()

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        issued = self.client.post("/admin/certificates", data={
            "action": "eligible",
            "type_id": certificate_type_id,
        })
        self.assertEqual(issued.status_code, 302)
        with self.app.app_context():
            certificate = Certificate.query.filter_by(user_id=account_id).one()
            certificate_id = certificate.certificate_id
            layout_certificate_ids = []
            for certificate_type_name, suffix in (
                ("Certificate of Winner", "WINNER"),
                ("Certificate of Appreciation - Mentor", "MENTOR"),
                ("Certificate of Appreciation - Coordinator", "COORD"),
            ):
                certificate_type = CertificateType.query.filter_by(
                    name=certificate_type_name
                ).one()
                template_id = CertificateTemplate.query.filter_by(
                    type_id=certificate_type.id
                ).one().id
                layout_id = f"FTI26-LAYOUT-{suffix}"
                db.session.add(Certificate(
                    certificate_id=layout_id,
                    type_id=certificate_type.id,
                    recipient_name="Certificate Student",
                    recipient_role="Team Member",
                    team_code="FT_01",
                    user_id=account_id,
                    template_id=template_id,
                ))
                layout_certificate_ids.append(layout_id)
            db.session.commit()

        self.assertEqual(self.client.post(
            "/admin/certificates/dispatch",
            data={"scope": "domain", "domain_id": str(domain_id)},
        ).status_code, 302)
        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "certificate_member",
            "password": "CertificatePassword123!",
            "role": "team_member",
        }).status_code, 302)
        pdf = member_client.get(f"/certificate/{certificate_id}/download")
        self.assertEqual(pdf.status_code, 200)
        self.assertEqual(pdf.mimetype, "application/pdf")
        self.assertTrue(pdf.data.startswith(b"%PDF"))
        generated_pdf = pymupdf.open(stream=pdf.data, filetype="pdf")
        self.assertEqual(generated_pdf.page_count, 1)
        certificate_text = " ".join(generated_pdf[0].get_text().split())
        self.assertIn("Certificate Student", certificate_text)
        self.assertIn(certificate_id, certificate_text)
        self.assertNotIn("Pratiksha Prakash Paul", certificate_text)
        self.assertIn("2 November 2026", certificate_text)
        for layout_id in layout_certificate_ids:
            response = member_client.get(f"/certificate/{layout_id}/download")
            self.assertEqual(response.status_code, 200)
            layout_pdf = pymupdf.open(stream=response.data, filetype="pdf")
            self.assertEqual(layout_pdf.page_count, 1)
            self.assertIn("Certificate Student", layout_pdf[0].get_text())
        other_client = self.app.test_client()
        self.assertEqual(other_client.post("/login", data={
            "username": "FT_02",
            "password": "ChangeMe123!",
            "role": "team_leader",
        }).status_code, 302)
        self.assertEqual(
            other_client.get(f"/certificate/{certificate_id}/download").status_code,
            403,
        )

    def test_admin_certificate_zip_matches_student_ids_and_scopes_downloads(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            account = User(
                username="zip_certificate_member",
                role="team_member",
                display_name="Zip Student",
                team_id=team.id,
            )
            account.set_password("ZipCertificatePassword123!")
            member = TeamMember(
                team_id=team.id,
                full_name="Zip Student",
                prn="ZIPSTUDENT001",
                user=account,
            )
            db.session.add(member)
            leader_team = Team.query.filter_by(team_code="FT_02").one()
            leader_account = User(
                username="zip_certificate_leader",
                role="team_leader",
                display_name="Zip Team Leader",
                team_id=leader_team.id,
            )
            leader_account.set_password("ZipLeaderPassword123!")
            db.session.add(TeamMember(
                team_id=leader_team.id,
                full_name="Zip Team Leader",
                prn="ZIPLEADER001",
                user=leader_account,
            ))
            db.session.commit()
            account_id = account.id
            leader_account_id = leader_account.id
            type_id = CertificateType.query.filter_by(
                name="Certificate of Participation"
            ).one().id

        def make_pdf(text):
            document = pymupdf.open()
            page = document.new_page()
            page.insert_text((72, 72), text)
            return document.tobytes()

        archive_buffer = io.BytesIO()
        pdf_bytes = make_pdf("Student certificate")
        leader_pdf_bytes = make_pdf("Team leader certificate")
        with zipfile.ZipFile(archive_buffer, "w") as archive:
            archive.writestr("ZIPLEADER001.pdf", leader_pdf_bytes)
            archive.writestr("UNKNOWN_STUDENT.pdf", make_pdf("Unmatched"))
        archive_buffer.seek(0)

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        response = self.client.post("/admin/certificates", data={
            "action": "upload_files",
            "type_id": str(type_id),
            "certificate_files": [
                (io.BytesIO(pdf_bytes), "ZIPSTUDENT001.pdf"),
                (archive_buffer, "student_certificates.zip"),
            ],
        }, content_type="multipart/form-data")
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            certificate = Certificate.query.filter_by(user_id=account_id).one()
            certificate_id = certificate.certificate_id
            self.assertTrue(certificate.file_path)
            leader_certificate = Certificate.query.filter_by(
                user_id=leader_account_id
            ).one()
            leader_certificate_id = leader_certificate.certificate_id

        self.assertEqual(self.client.post(
            "/admin/certificates/dispatch",
            data={"scope": "all"},
        ).status_code, 302)
        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "zip_certificate_member",
            "password": "ZipCertificatePassword123!",
            "role": "team_member",
        }).status_code, 302)
        member_page = member_client.get("/member")
        self.assertIn(b"Certificate of Participation", member_page.data)
        downloaded = member_client.get(f"/certificate/{certificate_id}/download")
        self.assertEqual(downloaded.status_code, 200)
        self.assertIn(
            "filename=ZIPSTUDENT001.pdf",
            downloaded.headers["Content-Disposition"],
        )
        with pymupdf.open(stream=downloaded.data, filetype="pdf") as stamped_pdf:
            page = stamped_pdf[0]
            self.assertIn(certificate_id, page.get_text())
            self.assertIn("Certificate No.", page.get_text())
            images = page.get_images()
            self.assertGreaterEqual(len(images), 1)
            qr_rect = page.get_image_rects(images[0][0])[0]
            self.assertLess(qr_rect.x0, page.rect.width * 0.1)
            self.assertGreater(qr_rect.y1, page.rect.height - 110)
        self.assertIn(b"Certificate of Participation", member_page.data)
        verification = member_client.get(f"/certificate/{certificate_id}")
        self.assertEqual(verification.status_code, 200)
        self.assertIn(b"Certificate verified", verification.data)
        self.assertIn(b"Zip Student", verification.data)
        self.assertIn(certificate_id.encode(), verification.data)
        lookup = member_client.get(
            f"/verify-certificate?certificate_id={certificate_id}"
        )
        self.assertEqual(lookup.status_code, 200)
        self.assertIn(b"Certificate verified", lookup.data)
        invalid_lookup = member_client.get(
            "/verify-certificate?certificate_id=FTI26-NOT-A-REAL-CERTIFICATE"
        )
        self.assertEqual(invalid_lookup.status_code, 200)
        self.assertIn(b"Certificate not found", invalid_lookup.data)
        downloaded.close()

        leader_client = self.app.test_client()
        self.assertEqual(leader_client.post("/login", data={
            "username": "zip_certificate_leader",
            "password": "ZipLeaderPassword123!",
            "role": "team_leader",
        }).status_code, 302)
        leader_page = leader_client.get("/team")
        self.assertIn(b"Certificate of Participation", leader_page.data)
        leader_download = leader_client.get(
            f"/certificate/{leader_certificate_id}/download"
        )
        self.assertEqual(leader_download.status_code, 200)
        self.assertIn(
            "filename=ZIPLEADER001.pdf",
            leader_download.headers["Content-Disposition"],
        )
        with pymupdf.open(
            stream=leader_download.data,
            filetype="pdf",
        ) as leader_stamped_pdf:
            self.assertIn(leader_certificate_id, leader_stamped_pdf[0].get_text())
            self.assertIn(
                "Team leader certificate",
                leader_stamped_pdf[0].get_text(),
            )
        leader_download.close()

        other_client = self.app.test_client()
        self.assertEqual(other_client.post("/login", data={
            "username": "FT_02",
            "password": "ChangeMe123!",
            "role": "team_leader",
        }).status_code, 302)
        self.assertEqual(
            other_client.get(f"/certificate/{certificate_id}/download").status_code,
            403,
        )

    def test_pdf_certificate_import_can_select_recipients_from_student_list(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            selected = User(
                username="SELECTED001",
                role="team_member",
                display_name="Selected Student",
                team_id=team.id,
            )
            selected.set_password("SelectedStudentPassword123!")
            other = User(
                username="NOTSELECTED001",
                role="team_member",
                display_name="Other Student",
                team_id=team.id,
            )
            other.set_password("OtherStudentPassword123!")
            db.session.add_all([
                TeamMember(
                    team_id=team.id,
                    full_name="Selected Student",
                    prn="SELECTED-PRN",
                    user=selected,
                ),
                TeamMember(
                    team_id=team.id,
                    full_name="Other Student",
                    prn="NOTSELECTED-PRN",
                    user=other,
                ),
            ])
            db.session.commit()
            selected_user_id = selected.id
            certificate_type_id = CertificateType.query.filter_by(
                name="Certificate of Participation"
            ).one().id

        def make_pdf(text):
            document = pymupdf.open()
            page = document.new_page()
            page.insert_text((72, 72), text)
            return document.tobytes()

        archive_buffer = io.BytesIO()
        with zipfile.ZipFile(archive_buffer, "w") as archive:
            archive.writestr("SELECTED001.pdf", make_pdf("Selected student"))
            archive.writestr("NOTSELECTED001.pdf", make_pdf("Other student"))
        archive_buffer.seek(0)

        self.assertEqual(self.login("admin", "Admin@12345!").status_code, 302)
        admin_page = self.client.get("/admin/certificates")
        self.assertIn(b"Select recipients from active student list", admin_page.data)
        self.assertIn(b"Selected Student", admin_page.data)
        self.assertIn(b"SELECTED-PRN", admin_page.data)
        response = self.client.post(
            "/admin/certificates",
            data={
                "action": "upload_files",
                "type_id": str(certificate_type_id),
                "pdf_recipient_scope": "selected",
                "pdf_recipient_user_ids": str(selected_user_id),
                "certificate_files": (archive_buffer, "student_certificates.zip"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            certificates = Certificate.query.filter_by(
                type_id=certificate_type_id
            ).all()
            self.assertEqual(len(certificates), 1)
            self.assertEqual(certificates[0].user_id, selected_user_id)
            self.assertEqual(certificates[0].dispatch_status, "pending")
            certificate_id = certificates[0].certificate_id
        self.assertEqual(
            self.client.post(
                "/admin/certificates/dispatch",
                data={"scope": "user", "user_id": str(selected_user_id)},
            ).status_code,
            302,
        )
        student_client = self.app.test_client()
        self.assertEqual(student_client.post("/login", data={
            "username": "SELECTED001",
            "password": "SelectedStudentPassword123!",
            "role": "team_member",
        }).status_code, 302)
        response = student_client.get(f"/certificate/{certificate_id}/download")
        self.assertEqual(response.status_code, 200)
        with pymupdf.open(stream=response.data, filetype="pdf") as stamped_pdf:
            self.assertIn("Certificate No.", stamped_pdf[0].get_text())
            self.assertIn(certificate_id, stamped_pdf[0].get_text())
        response.close()

    def test_member_can_update_own_profile_and_public_announcements_render(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            account = User(username="profile_member", role="team_member", team_id=team.id)
            account.set_password("ProfilePassword123!")
            db.session.add(TeamMember(
                team_id=team.id,
                full_name="Profile Student",
                prn="PROFILE001",
                user=account,
            ))
            db.session.commit()
        self.assertEqual(self.client.post("/login", data={
            "username": "profile_member",
            "password": "ProfilePassword123!",
            "role": "team_member",
        }).status_code, 302)
        self.assertEqual(self.client.post("/member/profile", data={
            "full_name": "Updated Student",
            "email": "updated@example.edu",
            "department": "Computer Science and Engineering",
            "year": "FY",
            "division": "A",
        }).status_code, 302)
        with self.app.app_context():
            member = TeamMember.query.filter_by(prn="PROFILE001").one()
            self.assertEqual(member.full_name, "Updated Student")
            self.assertEqual(member.year, "FY")
            self.assertEqual(member.division, "A")
        self.assertEqual(self.client.get("/announcements").status_code, 200)

    def test_all_roles_can_edit_own_profile_without_changing_access(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            roles = ("team_leader", "team_member", "mentor", "coordinator", "judge")
            users = {}
            for role in roles:
                username = f"profile_{role}"
                user = User(
                    username=username,
                    role=role,
                    display_name=f"Before {role}",
                    team_id=team.id if role in {"team_leader", "team_member"} else None,
                )
                user.set_password("ProfilePassword123!")
                db.session.add(user)
                if role == "team_member":
                    db.session.add(TeamMember(
                        team_id=team.id,
                        full_name=user.display_name,
                        prn="PROFILE_MEMBER_1",
                        user=user,
                    ))
                users[role] = username
            db.session.commit()

        for role, username in users.items():
            client = self.app.test_client()
            self.assertEqual(client.post("/login", data={
                "username": username,
                "password": "ProfilePassword123!",
                "role": role,
            }).status_code, 302)
            profile_page = client.get("/account/profile")
            self.assertEqual(profile_page.status_code, 200)
            if role in {"team_leader", "team_member", "coordinator"}:
                self.assertIn(b"PRN number", profile_page.data)
                self.assertIn(b"Roll number", profile_page.data)
                self.assertIn(b"Computer Science and Engineering", profile_page.data)
                self.assertIn(b'<option value="FY"', profile_page.data)
                self.assertIn(b'<option value="A"', profile_page.data)
                missing_prn = client.post("/account/profile", data={
                    "display_name": f"Updated {role}",
                    "prn": "",
                    "roll_number": f"ROLL_{role.upper()}",
                    "email": f"{role}@example.edu",
                    "phone": "+1 (555) 010-1234",
                    "department": "Computer Science and Engineering",
                    "year": "FY",
                    "division": "B",
                })
                self.assertEqual(missing_prn.status_code, 400)
            else:
                self.assertNotIn(b"PRN number", profile_page.data)
            response = client.post("/account/profile", data={
                "display_name": f"Updated {role}",
                "prn": f"PROFILE_{role.upper()}",
                "roll_number": f"ROLL_{role.upper()}",
                "email": f"{role}@example.edu",
                "phone": "+1 (555) 010-1234",
                "department": "Computer Science and Engineering",
                "year": "FY",
                "division": "B",
            })
            self.assertEqual(response.status_code, 302)

        with self.app.app_context():
            for role, username in users.items():
                user = User.query.filter_by(username=username).one()
                self.assertEqual(user.display_name, f"Updated {role}")
                self.assertEqual(user.email, f"{role}@example.edu")
                self.assertEqual(user.phone, "+1 (555) 010-1234")
                self.assertEqual(user.role, role)
                self.assertEqual(user.username, username)
                if role in {"team_leader", "team_member"}:
                    self.assertEqual(user.team_id, Team.query.filter_by(team_code="FT_01").one().id)
                if role == "team_member":
                    self.assertEqual(user.member_record.full_name, "Updated team_member")
                    self.assertEqual(
                        user.member_record.department,
                        "Computer Science and Engineering",
                    )
                    self.assertEqual(user.member_record.year, "FY")
                    self.assertEqual(user.member_record.division, "B")
                    self.assertEqual(user.academic_year, "FY")
                    self.assertEqual(user.division, "B")
                    self.assertEqual(user.member_record.email, user.email)
                    self.assertEqual(user.member_record.prn, "PROFILE_TEAM_MEMBER")
                    self.assertEqual(
                        user.member_record.roll_number,
                        "ROLL_TEAM_MEMBER",
                    )
                elif role in {"team_leader", "coordinator"}:
                    self.assertEqual(user.prn, f"PROFILE_{role.upper()}")
                    self.assertEqual(user.roll_number, f"ROLL_{role.upper()}")
                    self.assertEqual(
                        user.department,
                        "Computer Science and Engineering",
                    )
                    self.assertEqual(user.academic_year, "FY")
                    self.assertEqual(user.division, "B")
                elif role in {"mentor", "judge"}:
                    self.assertFalse(user.prn)

    def test_profile_rejects_invalid_contact_details(self):
        with self.app.app_context():
            user = User(username="invalid_profile", role="judge", display_name="Original Name")
            user.set_password("ProfilePassword123!")
            db.session.add(user)
            db.session.commit()
        self.assertEqual(self.login("invalid_profile", "ProfilePassword123!").status_code, 302)
        response = self.client.post("/account/profile", data={
            "display_name": "Changed Name",
            "email": "not-an-email",
            "phone": "555-0100",
        })
        self.assertEqual(response.status_code, 400)
        with self.app.app_context():
            user = User.query.filter_by(username="invalid_profile").one()
            self.assertEqual(user.display_name, "Original Name")
            self.assertEqual(user.email, "")

    def test_phase_evaluations_are_separate_and_require_admin_approval(self):
        with self.app.app_context():
            team = Team.query.filter_by(team_code="FT_01").one()
            first_assignment = PhaseTeamAssignment.query.filter_by(
                team_id=team.id
            ).join(ProjectPhase).order_by(ProjectPhase.phase_number).first()
            judge = User(username="phase_judge", role="judge")
            judge.set_password("PhaseJudgePassword123!")
            mentor = User(username="phase_mentor", role="mentor")
            mentor.set_password("PhaseMentorPassword123!")
            coordinator = User(username="phase_coordinator", role="coordinator")
            coordinator.set_password("PhaseCoordinatorPassword123!")
            db.session.add_all([judge, mentor, coordinator])
            db.session.flush()
            db.session.add_all([
                JudgeAssignment(judge_id=judge.id, team_id=team.id),
                PhaseUserAssignment(
                    phase_team_assignment_id=first_assignment.id,
                    user_id=mentor.id,
                    role="mentor",
                ),
                PhaseUserAssignment(
                    phase_team_assignment_id=first_assignment.id,
                    user_id=coordinator.id,
                    role="coordinator",
                ),
            ])
            db.session.commit()
            assignment_id = first_assignment.id
            judge_id = judge.id

        judge_client = self.app.test_client()
        self.assertEqual(judge_client.post("/login", data={
            "username": "phase_judge",
            "password": "PhaseJudgePassword123!",
            "role": "judge",
        }).status_code, 302)
        judge_submission = judge_client.post(
            f"/projects/{assignment_id}/evaluation",
            data={
                "action": "submit-judge",
                "problem": "8",
                "innovation": "10",
                "implementation": "12",
                "prototype": "15",
                "impact": "5",
                "presentation": "5",
                "qa": "5",
            },
        )
        self.assertEqual(judge_submission.status_code, 302)
        with self.app.app_context():
            submitted = PhaseJudgeEvaluation.query.filter_by(
                phase_team_assignment_id=assignment_id,
                judge_id=judge_id,
            ).one()
            self.assertEqual(submitted.total, 60)
            self.assertFalse(submitted.approved)
            evaluation_id = submitted.id

        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        admin_dashboard = admin_client.get("/admin")
        self.assertEqual(admin_dashboard.status_code, 200)
        self.assertIn(b"Year & phase evaluation approvals", admin_dashboard.data)
        self.assertIn(b'href="#phase-judge-approvals"', admin_dashboard.data)
        self.assertIn(b"Awaiting approval", admin_dashboard.data)
        self.assertIn(b"Review judge marks", admin_dashboard.data)
        admin_response = admin_client.post(
            f"/projects/{assignment_id}/evaluation",
            data={
                "action": "save-admin",
                "development": "10",
                "teamwork": "10",
                "documentation": "8",
                "discipline": "6",
                "feasibility": "6",
            },
        )
        self.assertEqual(admin_response.status_code, 302)
        approval_response = admin_client.post(
            f"/projects/{assignment_id}/evaluation",
            data={
                "action": "approve-judge",
                "evaluation_id": str(evaluation_id),
            },
        )
        self.assertEqual(approval_response.status_code, 302)
        refreshed_admin_dashboard = admin_client.get("/admin")
        self.assertEqual(refreshed_admin_dashboard.status_code, 200)
        self.assertIn(b"Approved", refreshed_admin_dashboard.data)
        self.assertIn(b"View evaluation", refreshed_admin_dashboard.data)
        self.assertIn(b'Phase judge approvals</div>', refreshed_admin_dashboard.data)
        self.assertIn(b'href="#phase-judge-approvals"', refreshed_admin_dashboard.data)

        with self.app.app_context():
            self.assertEqual(
                PhaseAdminEvaluation.query.filter_by(
                    phase_team_assignment_id=assignment_id
                ).one().total,
                40,
            )
            self.assertTrue(
                PhaseJudgeEvaluation.query.filter_by(
                    id=evaluation_id
                ).one().approved
            )
            team = Team.query.filter_by(team_code="FT_01").one()
            another_year = AcademicYear(year=2027, active=False)
            db.session.add(another_year)
            db.session.flush()
            later_phase = ProjectPhase(
                academic_year_id=another_year.id,
                phase_number=1,
                name="Phase 1",
            )
            db.session.add(later_phase)
            db.session.flush()
            later_assignment = PhaseTeamAssignment(
                phase_id=later_phase.id,
                team_id=team.id,
            )
            db.session.add(later_assignment)
            db.session.commit()
            self.assertIsNone(
                PhaseAdminEvaluation.query.filter_by(
                    phase_team_assignment_id=later_assignment.id
                ).first()
            )
            self.assertIsNone(
                PhaseJudgeEvaluation.query.filter_by(
                    phase_team_assignment_id=later_assignment.id
                ).first()
            )

        for username, password, role in (
            ("phase_mentor", "PhaseMentorPassword123!", "mentor"),
            ("phase_coordinator", "PhaseCoordinatorPassword123!", "coordinator"),
        ):
            staff_client = self.app.test_client()
            self.assertEqual(staff_client.post("/login", data={
                "username": username,
                "password": password,
                "role": role,
            }).status_code, 302)
            staff_evaluation = staff_client.get(
                f"/projects/{assignment_id}/evaluation"
            )
            self.assertEqual(staff_evaluation.status_code, 200)
            self.assertIn(b"Approved judge average", staff_evaluation.data)
            self.assertIn(b"60.0", staff_evaluation.data)
            self.assertIn(b"100.0", staff_evaluation.data)

        self.assertEqual(admin_client.get(
            f"/projects/{assignment_id}/evaluation"
        ).status_code, 200)
        leader_client = self.app.test_client()
        self.assertEqual(leader_client.post("/login", data={
            "username": "FT_01",
            "password": "ChangeMe123!",
            "role": "team_leader",
        }).status_code, 302)
        leader_page = leader_client.get(
            f"/projects/{assignment_id}/evaluation"
        )
        self.assertEqual(leader_page.status_code, 200)
        self.assertIn(b"100.0", leader_page.data)
        self.assertNotIn(b"Admin / 40", leader_page.data)
        self.assertNotIn(b"Judge \xc2\xb7", leader_page.data)
        with self.app.app_context():
            PhaseTeamAssignment.query.filter_by(id=assignment_id).one().phase.completed = True
            db.session.commit()
        locked_score = admin_client.post(
            f"/projects/{assignment_id}/evaluation",
            data={
                "action": "save-admin",
                "development": "10",
                "teamwork": "10",
                "documentation": "8",
                "discipline": "6",
                "feasibility": "6",
            },
        )
        self.assertEqual(locked_score.status_code, 409)
        locked_project = leader_client.post(
            f"/projects/{assignment_id}/details",
            data={"project_title": "Should not change"},
        )
        self.assertEqual(locked_project.status_code, 409)
        backup_response = admin_client.get("/admin/data/backup")
        self.assertEqual(backup_response.status_code, 200)
        with zipfile.ZipFile(io.BytesIO(backup_response.data)) as backup:
            question_rows = list(csv.DictReader(io.StringIO(
                backup.read("data/evaluation_question_marks.csv").decode("utf-8-sig")
            )))
            judge_problem = next(
                row for row in question_rows
                if row["team_code"] == "FT_01"
                and row["academic_year"] == "2026"
                and row["evaluation_type"] == "judge"
                and row["question"] == "Problem Identification & Relevance"
            )
            self.assertEqual(judge_problem["marks"], "8.0")
            self.assertEqual(judge_problem["approval_status"], "Approved")
            summary_rows = list(csv.DictReader(io.StringIO(
                backup.read(
                    "data/approved_evaluation_100_marks.csv"
                ).decode("utf-8-sig")
            )))
            phase_result = next(
                row for row in summary_rows
                if row["team_code"] == "FT_01"
                and row["academic_year"] == "2026"
            )
            self.assertEqual(phase_result["approved_total_out_of_100"], "100.0")

    def test_phase_problem_statement_permissions_and_completion_lock(self):
        with self.app.app_context():
            assignment = PhaseTeamAssignment.query.join(Team).filter(
                Team.team_code == "FT_01"
            ).first()
            assignment_id = assignment.id
        leader_client = self.app.test_client()
        self.assertEqual(leader_client.post("/login", data={
            "username": "FT_01",
            "password": "ChangeMe123!",
            "role": "team_leader",
        }).status_code, 302)

        oversized_pdf = leader_client.post(
            f"/projects/{assignment_id}/problem-statements",
            data={
                "file": (
                    io.BytesIO(
                        b"%PDF-1.7\n"
                        + b"x" * self.app.config["PROJECT_SHARED_MEDIA_MAX_BYTES"]
                    ),
                    "oversized.pdf",
                )
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(oversized_pdf.status_code, 400)
        upload = leader_client.post(
            f"/projects/{assignment_id}/problem-statements",
            data={"file": (io.BytesIO(b"%PDF-1.7\nphase statement"), "problem.pdf")},
            content_type="multipart/form-data",
        )
        self.assertEqual(upload.status_code, 302)
        with self.app.app_context():
            statement = PhaseProblemStatement.query.filter_by(
                phase_team_assignment_id=assignment_id
            ).one()
            statement_id = statement.id
        second_upload = leader_client.post(
            f"/projects/{assignment_id}/problem-statements",
            data={"file": (io.BytesIO(b"%PDF-1.7\nreplacement"), "replace.pdf")},
            content_type="multipart/form-data",
        )
        self.assertEqual(second_upload.status_code, 409)
        replacement = leader_client.post(
            f"/projects/{assignment_id}/problem-statements",
            data={
                "replace_statement_id": str(statement_id),
                "file": (io.BytesIO(b"%PDF-1.7\nreplacement"), "replace.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(replacement.status_code, 403)
        download_response = leader_client.get(
            f"/project-problem-statements/{statement_id}"
        )
        self.assertEqual(download_response.status_code, 200)
        pdf_bytes = download_response.get_data()
        self.assertTrue(pdf_bytes.startswith(b"%PDF-1.7"))
        download_response.close()
        with self.app.app_context():
            statement = db.session.get(PhaseProblemStatement, statement_id)
            os.remove(os.path.join(
                self.upload_dir.name,
                "phase-problem-statements",
                statement.filename,
            ))
        pdf_after_local_file_loss = leader_client.get(
            f"/project-problem-statements/{statement_id}"
        )
        self.assertEqual(pdf_after_local_file_loss.status_code, 200)
        self.assertEqual(pdf_after_local_file_loss.get_data(), pdf_bytes)
        pdf_after_local_file_loss.close()
        admin_client = self.app.test_client()
        self.assertEqual(admin_client.post("/login", data={
            "username": "admin",
            "password": "Admin@12345!",
            "role": "admin",
        }).status_code, 302)
        admin_phase_page = admin_client.get(
            f"/projects?assignment_id={assignment_id}"
        )
        self.assertEqual(admin_phase_page.status_code, 200)
        self.assertNotIn(b"Upload or replace PDF", admin_phase_page.data)
        self.assertIn(b"Choose replacement PDF", admin_phase_page.data)
        self.assertIn(b"Final prototype photos", admin_phase_page.data)
        with self.app.app_context():
            PhaseTeamAssignment.query.filter_by(id=assignment_id).one().phase.completed = True
            db.session.commit()
        delete = leader_client.post(
            f"/projects/{assignment_id}/problem-statements/{statement_id}/delete"
        )
        self.assertEqual(delete.status_code, 409)
        read_only_page = leader_client.get(
            f"/projects/{assignment_id}/evaluation"
        )
        self.assertEqual(read_only_page.status_code, 200)

    def test_previous_phase_is_private_to_its_roster_and_read_only(self):
        with self.app.app_context():
            academic_year = AcademicYear.query.filter_by(active=True).one()
            phase_one = ProjectPhase.query.filter_by(
                academic_year_id=academic_year.id,
                phase_number=1,
            ).one()
            phase_one.completed = True
            phase_two = ProjectPhase(
                academic_year_id=academic_year.id,
                phase_number=2,
                name="Phase 2",
            )
            db.session.add(phase_two)
            ft01 = Team.query.filter_by(team_code="FT_01").one()
            ft04 = Team.query.filter_by(team_code="FT_04").one()
            phase_one_ft01 = PhaseTeamAssignment.query.filter_by(
                phase_id=phase_one.id,
                team_id=ft01.id,
            ).one()
            phase_one_ft01.project_title = "Historic FT01 project"
            phase_one_ft01.abstract = "Historic FT01 project update"
            phase_one_ft04 = PhaseTeamAssignment.query.filter_by(
                phase_id=phase_one.id,
                team_id=ft04.id,
            ).one()
            phase_one_ft04.project_title = "Unassigned FT04 project"
            phase_two_ft04 = PhaseTeamAssignment(
                phase=phase_two,
                team_id=ft04.id,
                project_title="Current FT04 project",
            )
            member = User(
                username="phase_history_member",
                role="team_member",
                display_name="Private Member Name",
                team_id=ft04.id,
            )
            member.set_password("HistoryPassword123!")
            db.session.add_all([phase_two_ft04, member])
            db.session.flush()
            db.session.add_all([
                PhaseUserAssignment(
                    phase_team_assignment_id=phase_one_ft01.id,
                    user_id=member.id,
                    role="team_member",
                ),
                PhaseUserAssignment(
                    phase_team_assignment_id=phase_two_ft04.id,
                    user_id=member.id,
                    role="team_member",
                ),
            ])
            db.session.commit()
            year_id = academic_year.id
            phase_id = phase_one.id
            historic_assignment_id = phase_one_ft01.id
            unassigned_assignment_id = phase_one_ft04.id

        member_client = self.app.test_client()
        self.assertEqual(member_client.post("/login", data={
            "username": "phase_history_member",
            "password": "HistoryPassword123!",
            "role": "team_member",
        }).status_code, 302)
        history_page = member_client.get(
            f"/projects?year_id={year_id}&phase_id={phase_id}"
            f"&assignment_id={historic_assignment_id}"
        )
        self.assertEqual(history_page.status_code, 200)
        self.assertIn(b"Historic FT01 project", history_page.data)
        self.assertNotIn(b"Unassigned FT04 project", history_page.data)
        self.assertIn(b"Previous phase", history_page.data)
        self.assertNotIn(b"Save this phase", history_page.data)

        hidden_assignment = member_client.get(
            f"/projects?assignment_id={unassigned_assignment_id}"
        )
        self.assertEqual(hidden_assignment.status_code, 404)
        edit_attempt = member_client.post(
            f"/projects/{historic_assignment_id}/details",
            data={"project_title": "Edited historical project"},
        )
        self.assertEqual(edit_attempt.status_code, 409)

        public_page = self.client.get(
            f"/?year_id={year_id}&phase_id={phase_id}"
        )
        self.assertEqual(public_page.status_code, 200)
        self.assertIn(b"Historic FT01 project", public_page.data)
        self.assertIn(b"Unassigned FT04 project", public_page.data)
        self.assertIn(b"View all project details &amp; photos", public_page.data)
        self.assertNotIn(b"Historic FT01 project update", public_page.data)
        self.assertNotIn(b"Private Member Name", public_page.data)
        self.assertNotIn(b"Marks", public_page.data)


if __name__ == "__main__":
    unittest.main()
