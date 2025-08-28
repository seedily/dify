import json
import logging

import datetime
import io
import pandas as pd
from flask import send_file
from datetime import timezone, timedelta

from flask_restful import Resource, fields, marshal_with, reqparse
from flask_restful.inputs import int_range
from werkzeug.exceptions import BadRequest, InternalServerError, NotFound

import services
from controllers.service_api import api
from controllers.service_api.app.error import NotChatAppError
from controllers.service_api.wraps import FetchUserArg, WhereisUserArg, validate_app_token
from core.app.entities.app_invoke_entities import InvokeFrom
from fields.conversation_fields import message_file_fields
from fields.message_fields import agent_thought_fields, feedback_fields
from fields.raws import FilesContainedField
from libs.helper import TimestampField, uuid_value
from models.model import App, AppMode, EndUser
from services.errors.message import (
    FirstMessageNotExistsError,
    MessageNotExistsError,
    SuggestedQuestionsAfterAnswerDisabledError,
)
from services.message_service import MessageService



class MessageExportApi(Resource):
    @validate_app_token(fetch_user_arg=FetchUserArg(fetch_from=WhereisUserArg.QUERY))
    def get(self, app_model: App, end_user: EndUser):
        app_mode = AppMode.value_of(app_model.mode)
        if app_mode not in {AppMode.CHAT, AppMode.AGENT_CHAT, AppMode.ADVANCED_CHAT}:
            raise NotChatAppError()

        parser = reqparse.RequestParser()
        parser.add_argument("conversation_id", type=uuid_value, location="args")
        parser.add_argument("start_date", required=True, type=str, location="args")
        parser.add_argument("end_date", required=True, type=str, location="args")
        parser.add_argument("qa_keyword", type=str, location="args")
        parser.add_argument("retrieve_keyword", type=str, location="args")
        parser.add_argument("user_feedback", type=str, location="args")
        parser.add_argument("admin_feedback", type=str, location="args")
        args = parser.parse_args()

        try:
            # Convert string dates to datetime objects
            start_date_str = args.get("start_date")
            end_date_str = args.get("end_date")

            # Try parsing ISO format (YYYY-MM-DDThh:mm:ss)
            try:
                start_date = datetime.datetime.fromisoformat(start_date_str.replace('Z', '+00:00'))
            except:
                # For simple date format (YYYY-MM-DD), add 00:00:00
                try:
                    start_date = datetime.datetime.strptime(start_date_str, "%Y-%m-%d")
                    start_date = start_date.replace(hour=0, minute=0, second=0)
                except:
                    raise BadRequest("Invalid start_date format. Use YYYY-MM-DD or YYYY-MM-DDThh:mm:ss")

            try:
                end_date = datetime.datetime.fromisoformat(end_date_str.replace('Z', '+00:00'))
            except:
                # For simple date format (YYYY-MM-DD), add 23:59:59
                try:
                    end_date = datetime.datetime.strptime(end_date_str, "%Y-%m-%d")
                    end_date = end_date.replace(hour=23, minute=59, second=59)
                except:
                    raise BadRequest("Invalid end_date format. Use YYYY-MM-DD or YYYY-MM-DDThh:mm:ss")

            # Call MessageService.filter_messages method with datetime objects
            messages = MessageService.filter_messages(
                app_model=app_model,
                user=end_user,
                created_at_start=start_date,
                created_at_end=end_date,
                conversation_id=args.get("conversation_id"),
                qa_keyword=args.get("qa_keyword"),
                retrieve_keyword=args.get("retrieve_keyword"),
                user_feedback=args.get("user_feedback"),
                admin_feedback=args.get("admin_feedback"),
            )
            logging.info(f"find messages size: {len(messages)}")

            # Define column order for better readability
            columns_order = [
                "id", "conversation_id", "created_at", "query", "answer",
                "user_feedback_rating", "admin_feedback_rating",
                "parent_message_id", "inputs", "message_files", "agent_thoughts",
                "retriever_resources"
            ]

            # Prepare Excel data with all message attributes
            excel_data = []
            for message in messages:
                # Create a base dictionary with all potential message attributes
                message_data = {
                    "id": message.id,
                    "conversation_id": message.conversation_id,
                    "created_at": message.created_at.strftime("%Y-%m-%d %H:%M:%S") if hasattr(message,
                                                                                              "created_at") else "",
                    "query": message.query,
                    "answer": message.answer,
                    "status": message.status if hasattr(message, "status") else "completed",
                    "error": message.error if hasattr(message, "error") else None,
                    "parent_message_id": message.parent_message_id if hasattr(message, "parent_message_id") else None,
                }

                # Add inputs data (might be complex objects)
                if hasattr(message, "inputs") and message.inputs:
                    try:
                        message_data["inputs"] = json.dumps(message.inputs, ensure_ascii=False, indent=2)
                    except:
                        message_data["inputs"] = str(message.inputs)

                # Add retriever resources if available
                if hasattr(message, "message_metadata") and message.message_metadata:
                    try:
                        metadata = json.loads(message.message_metadata)
                        message_data["retriever_resources"] = json.dumps(
                            metadata.get("retriever_resources", []),
                            ensure_ascii=False,
                            indent=2
                        )
                    except:
                        message_data["retriever_resources"] = None

                # Add feedback data
                if message.user_feedback:
                    message_data["user_feedback_rating"] = message.user_feedback.rating
                else:
                    message_data["user_feedback_rating"] = None

                # Add admin feedback data
                if message.admin_feedback:
                    message_data["admin_feedback_rating"] = message.admin_feedback.rating
                else:
                    message_data["admin_feedback_rating"] = None

                # Add agent thoughts data if available
                if hasattr(message, "agent_thoughts") and message.agent_thoughts:
                    try:
                        message_data["agent_thoughts"] = json.dumps(
                            [{
                                "thought": thought.thought,
                                "action": thought.action,
                                "action_input": thought.action_input,
                                "observation": thought.observation
                            } for thought in message.agent_thoughts],
                            ensure_ascii=False,
                            indent=2
                        )
                    except:
                        message_data["agent_thoughts"] = str(message.agent_thoughts)

                # Add message files data if available
                if hasattr(message, "message_files") and message.message_files:
                    try:
                        message_data["message_files"] = json.dumps(
                            [{
                                "url": file.url,
                                "belongs_to": file.belongs_to,
                                "type": file.type,
                                "name": file.name
                            } for file in message.message_files],
                            ensure_ascii=False,
                            indent=2
                        )
                    except:
                        message_data["message_files"] = str(message.message_files)

                excel_data.append(message_data)

            # Create DataFrame with ordered columns
            df = pd.DataFrame(excel_data)

            # Reorder columns if they exist in the DataFrame
            available_columns = [col for col in columns_order if col in df.columns]
            # Add any columns not in our predefined order at the end
            other_columns = [col for col in df.columns if col not in columns_order]
            final_columns = available_columns + other_columns

            df = df[final_columns]

            # Create Excel file with formatting
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                df.to_excel(writer, sheet_name='Messages', index=False)

                # Get workbook and worksheet objects for formatting
                workbook = writer.book
                worksheet = writer.sheets['Messages']

                # Add formats
                header_format = workbook.add_format({
                    'bold': True,
                    'text_wrap': True,
                    'valign': 'top',
                    'bg_color': '#D9E1F2',
                    'border': 1
                })

                # Apply header format
                for col_num, value in enumerate(df.columns.values):
                    worksheet.write(0, col_num, value, header_format)

                # Set column widths
                for i, col in enumerate(df.columns):
                    max_width = max(
                        df[col].astype(str).map(len).max(),
                        len(col)
                    )
                    # Limit width to prevent extremely wide columns
                    col_width = min(max_width + 2, 50)
                    worksheet.set_column(i, i, col_width)

            output.seek(0)

            tz_east8 = timezone(timedelta(hours=8))
            current_time_east8 = datetime.datetime.now(tz_east8)
            current_timestamp = current_time_east8.strftime("%Y%m%d_%H%M%S")

            # Add timezone indicator to filename
            filename = f"messages_export_UTC+8_{current_timestamp}.xlsx"
            return send_file(
                output,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                as_attachment=True,
                download_name=filename
            )

        except services.errors.conversation.ConversationNotExistsError:
            raise NotFound("Conversation Not Exists.")
        except Exception as e:
            logging.exception("Failed to export messages to Excel.")
            raise InternalServerError(str(e))


class MessageListApi(Resource):
    message_fields = {
        "id": fields.String,
        "conversation_id": fields.String,
        "parent_message_id": fields.String,
        "inputs": FilesContainedField,
        "query": fields.String,
        "answer": fields.String(attribute="re_sign_file_url_answer"),
        "message_files": fields.List(fields.Nested(message_file_fields)),
        "feedback": fields.Nested(feedback_fields, attribute="user_feedback", allow_null=True),
        "retriever_resources": fields.Raw(
            attribute=lambda obj: json.loads(obj.message_metadata).get("retriever_resources", [])
            if obj.message_metadata
            else []
        ),
        "created_at": TimestampField,
        "agent_thoughts": fields.List(fields.Nested(agent_thought_fields)),
        "status": fields.String,
        "error": fields.String,
    }

    message_infinite_scroll_pagination_fields = {
        "limit": fields.Integer,
        "has_more": fields.Boolean,
        "data": fields.List(fields.Nested(message_fields)),
    }

    @validate_app_token(fetch_user_arg=FetchUserArg(fetch_from=WhereisUserArg.QUERY))
    @marshal_with(message_infinite_scroll_pagination_fields)
    def get(self, app_model: App, end_user: EndUser):
        app_mode = AppMode.value_of(app_model.mode)
        if app_mode not in {AppMode.CHAT, AppMode.AGENT_CHAT, AppMode.ADVANCED_CHAT}:
            raise NotChatAppError()

        parser = reqparse.RequestParser()
        parser.add_argument("conversation_id", required=True, type=uuid_value, location="args")
        parser.add_argument("first_id", type=uuid_value, location="args")
        parser.add_argument("limit", type=int_range(1, 100), required=False, default=20, location="args")
        args = parser.parse_args()

        try:
            return MessageService.pagination_by_first_id(
                app_model, end_user, args["conversation_id"], args["first_id"], args["limit"]
            )
        except services.errors.conversation.ConversationNotExistsError:
            raise NotFound("Conversation Not Exists.")
        except FirstMessageNotExistsError:
            raise NotFound("First Message Not Exists.")


class MessageFeedbackApi(Resource):
    @validate_app_token(fetch_user_arg=FetchUserArg(fetch_from=WhereisUserArg.JSON, required=True))
    def post(self, app_model: App, end_user: EndUser, message_id):
        message_id = str(message_id)

        parser = reqparse.RequestParser()
        parser.add_argument("rating", type=str, choices=["like", "dislike", None], location="json")
        parser.add_argument("content", type=str, location="json")
        args = parser.parse_args()

        try:
            MessageService.create_feedback(
                app_model=app_model,
                message_id=message_id,
                user=end_user,
                rating=args.get("rating"),
                content=args.get("content"),
            )
        except MessageNotExistsError:
            raise NotFound("Message Not Exists.")

        return {"result": "success"}


class AppGetFeedbacksApi(Resource):
    @validate_app_token
    def get(self, app_model: App):
        """Get All Feedbacks of an app"""
        parser = reqparse.RequestParser()
        parser.add_argument("page", type=int, default=1, location="args")
        parser.add_argument("limit", type=int_range(1, 101), required=False, default=20, location="args")
        args = parser.parse_args()
        feedbacks = MessageService.get_all_messages_feedbacks(app_model, page=args["page"], limit=args["limit"])
        return {"data": feedbacks}


class MessageSuggestedApi(Resource):
    @validate_app_token(fetch_user_arg=FetchUserArg(fetch_from=WhereisUserArg.QUERY, required=True))
    def get(self, app_model: App, end_user: EndUser, message_id):
        message_id = str(message_id)
        app_mode = AppMode.value_of(app_model.mode)
        if app_mode not in {AppMode.CHAT, AppMode.AGENT_CHAT, AppMode.ADVANCED_CHAT}:
            raise NotChatAppError()

        try:
            questions = MessageService.get_suggested_questions_after_answer(
                app_model=app_model, user=end_user, message_id=message_id, invoke_from=InvokeFrom.SERVICE_API
            )
        except MessageNotExistsError:
            raise NotFound("Message Not Exists.")
        except SuggestedQuestionsAfterAnswerDisabledError:
            raise BadRequest("Suggested Questions Is Disabled.")
        except Exception:
            logging.exception("internal server error.")
            raise InternalServerError()

        return {"result": "success", "data": questions}


api.add_resource(MessageExportApi, "/messages/export")
api.add_resource(MessageListApi, "/messages")
api.add_resource(MessageFeedbackApi, "/messages/<uuid:message_id>/feedbacks")
api.add_resource(MessageSuggestedApi, "/messages/<uuid:message_id>/suggested")
api.add_resource(AppGetFeedbacksApi, "/app/feedbacks")
