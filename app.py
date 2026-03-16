"""Flask application for Calendar Meeting Availability Finder."""

import uuid
from datetime import datetime, timedelta
from flask import Flask, render_template, redirect, request, session, url_for, jsonify
import msal

import config
from graph_client import search_users, list_users, get_schedule, find_available_slots, format_slots_for_copy

app = Flask(__name__)
app.secret_key = config.FLASK_SECRET_KEY


def _build_msal_app(cache=None):
    return msal.ConfidentialClientApplication(
        config.AZURE_CLIENT_ID,
        authority=config.AUTHORITY,
        client_credential=config.AZURE_CLIENT_SECRET,
        token_cache=cache,
    )


def _build_auth_url(scopes=None, state=None):
    return _build_msal_app().get_authorization_request_url(
        scopes or config.SCOPES,
        state=state or str(uuid.uuid4()),
        redirect_uri=url_for("auth_callback", _external=True),
    )


def _get_token_from_cache():
    cache = msal.SerializableTokenCache()
    if session.get("token_cache"):
        cache.deserialize(session["token_cache"])

    cca = _build_msal_app(cache=cache)
    accounts = cca.get_accounts()
    if accounts:
        result = cca.acquire_token_silent(config.SCOPES, account=accounts[0])
        session["token_cache"] = cache.serialize()
        return result
    return None


@app.route("/")
def index():
    token = _get_token_from_cache()
    authenticated = token is not None
    return render_template("index.html", authenticated=authenticated)


@app.route("/login")
def login():
    state = str(uuid.uuid4())
    session["auth_state"] = state
    auth_url = _build_auth_url(state=state)
    return redirect(auth_url)


@app.route("/auth/callback")
def auth_callback():
    if request.args.get("state") != session.get("auth_state"):
        return redirect(url_for("index"))

    if "error" in request.args:
        return render_template(
            "error.html",
            error=request.args.get("error"),
            description=request.args.get("error_description"),
        )

    if request.args.get("code"):
        cache = msal.SerializableTokenCache()
        result = _build_msal_app(cache=cache).acquire_token_by_authorization_code(
            request.args["code"],
            scopes=config.SCOPES,
            redirect_uri=url_for("auth_callback", _external=True),
        )
        if "error" in result:
            return render_template(
                "error.html",
                error=result.get("error"),
                description=result.get("error_description"),
            )
        session["token_cache"] = cache.serialize()

    return redirect(url_for("index"))


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("index"))


@app.route("/api/users")
def api_users():
    token = _get_token_from_cache()
    if not token:
        return jsonify({"error": "Not authenticated"}), 401

    query = request.args.get("q", "").strip()
    try:
        if query:
            users = search_users(token["access_token"], query)
        else:
            users = list_users(token["access_token"])
    except Exception as e:
        return jsonify({"error": str(e)}), 500

    return jsonify({"users": users})


@app.route("/api/availability", methods=["POST"])
def api_availability():
    token = _get_token_from_cache()
    if not token:
        return jsonify({"error": "Not authenticated"}), 401

    data = request.get_json()
    emails = data.get("emails", [])
    duration = int(data.get("duration", 30))
    start_date = data.get("start_date")
    end_date = data.get("end_date")
    timezone = data.get("timezone", "Eastern Standard Time")
    work_start = int(data.get("work_start", 9))
    work_end = int(data.get("work_end", 17))

    if not emails:
        return jsonify({"error": "No users selected"}), 400
    if not start_date or not end_date:
        return jsonify({"error": "Date range is required"}), 400

    start_dt = f"{start_date}T00:00:00"
    end_dt = f"{end_date}T23:59:59"

    try:
        schedules = get_schedule(
            token["access_token"], emails, start_dt, end_dt, timezone
        )

        available = find_available_slots(
            schedules, start_date, end_date, duration, work_start, work_end
        )

        copyable_text = format_slots_for_copy(available)

        return jsonify({
            "available": available,
            "copyable_text": copyable_text,
            "participants": emails,
            "duration": duration,
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=config.PORT, debug=True)
