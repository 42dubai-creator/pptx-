import os
from flask import Flask, render_template, url_for, flash, redirect, request, \
    send_from_directory, abort, jsonify
from flask_login import LoginManager, login_user, login_required, logout_user, current_user
from flask_bcrypt import Bcrypt
from dotenv import load_dotenv

# ── Resolve base directory (works with gunicorn & python flaskapp.py) ─────────
_HERE = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(_HERE, '.env'))

from forms import RegistrationForm, LoginForm
from database import db
from models import User
from utils.gpt_generate import chat_development
from utils.text_pp import parse_response, create_ppt, _GEN_DIR

# ── App factory ────────────────────────────────────────────────────────────────
app = Flask(__name__, template_folder='templates', static_folder='static')
app.config['SECRET_KEY'] = os.getenv('SECRET_KEY', 'change-me-in-production')
app.config['SQLALCHEMY_DATABASE_URI'] = (
    os.getenv('DATABASE_URL') or
    f"sqlite:///{os.path.join(_HERE, 'instance', 'site.db')}"
)
# Fix postgres:// → postgresql:// (Railway uses the old prefix)
if app.config['SQLALCHEMY_DATABASE_URI'].startswith('postgres://'):
    app.config['SQLALCHEMY_DATABASE_URI'] = app.config[
        'SQLALCHEMY_DATABASE_URI'].replace('postgres://', 'postgresql://', 1)

app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

bcrypt = Bcrypt(app)
db.init_app(app)

login_manager = LoginManager()
login_manager.login_view = 'login'
login_manager.init_app(app)


@login_manager.user_loader
def load_user(user_id):
    return db.session.get(User, int(user_id))


# ── Routes ─────────────────────────────────────────────────────────────────────

@app.route('/')
@app.route('/home')
def home():
    return render_template('home.html', user=current_user)


@app.route('/profile')
@login_required
def profile():
    return render_template('profile.html')


@app.route('/register', methods=['GET', 'POST'])
def register():
    if current_user.is_authenticated:
        return redirect(url_for('generate'))
    form = RegistrationForm()
    if form.validate_on_submit():
        hashed = bcrypt.generate_password_hash(form.password.data).decode('utf-8')
        user = User(username=form.username.data,
                    email=form.email.data,
                    password=hashed)
        db.session.add(user)
        db.session.commit()
        login_user(user, remember=True)
        flash('Account created successfully! Welcome aboard.', 'success')
        return redirect(url_for('generate'))
    return render_template('register.html', title='Register', form=form, user=current_user)


@app.route('/login', methods=['GET', 'POST'])
def login():
    if current_user.is_authenticated:
        return redirect(url_for('generate'))
    form = LoginForm()
    if form.validate_on_submit():
        user = User.query.filter_by(email=form.email.data).first()
        if user and bcrypt.check_password_hash(user.password, form.password.data):
            login_user(user, remember=form.remember.data)
            return redirect(request.args.get('next') or url_for('generate'))
        flash('Login unsuccessful. Please check your email and password.', 'danger')
    return render_template('login.html', title='Login', form=form, user=current_user)


@app.route('/logout')
@login_required
def logout():
    logout_user()
    return redirect(url_for('login'))


@app.route('/go/<token>')
def magic_link(token):
    """Personal direct-access link — auto-login for the owner."""
    expected = os.getenv('MAGIC_TOKEN', '')
    if not expected or token != expected:
        abort(403)
    user = User.query.order_by(User.id).first()
    if user is None:
        flash('No account found. Please register first.', 'warning')
        return redirect(url_for('register'))
    login_user(user, remember=True)
    return redirect(url_for('generate'))


@app.route('/generator', methods=['GET', 'POST'])
@login_required
def generate():
    if request.method == 'POST':
        number_of_slide    = request.form.get('number_of_slide', '5')
        user_text          = request.form.get('user_text', '')
        template_choice    = request.form.get('template_choice', 'research')
        presentation_title = request.form.get('presentation_title', 'Presentation')
        presenter_name     = request.form.get('presenter_name', '')
        insert_image       = request.form.get('insert_image') == 'true'
        mode               = request.form.get('mode', 'general')

        if mode == 'research':
            user_message = (
                f"Create a professional academic research PowerPoint presentation. "
                f"Number of slides: {number_of_slide}. "
                f"Research topic / content: {user_text}. "
                f"Each slide must have a unique academic title, structured bullet-point "
                f"content, and a relevant keyword. Follow academic writing standards."
            )
        else:
            user_message = (
                f"I want you to come up with the idea for the PowerPoint. "
                f"The number of slides is {number_of_slide}. "
                f"The content is: {user_text}. "
                f"The title of content for each slide must be unique, "
                f"and extract the most important keyword within two words for each slide. "
                f"Summarize the content for each slide."
            )

        try:
            assistant_response = chat_development(user_message, mode=mode)
            slides_content     = parse_response(assistant_response)
            create_ppt(slides_content, template_choice,
                       presentation_title, presenter_name, insert_image)
            return jsonify({
                'status': 'success',
                'download_url': url_for('download_file',
                                        filename='generated_presentation.pptx')
            })
        except Exception as e:
            return jsonify({'status': 'error', 'message': str(e)}), 500

    return render_template('generator.html', title='Generate')


@app.route('/download/<filename>')
@login_required
def download_file(filename):
    try:
        return send_from_directory(_GEN_DIR, filename, as_attachment=True)
    except FileNotFoundError:
        abort(404)


# ── Init DB & run ──────────────────────────────────────────────────────────────
with app.app_context():
    db.create_all()

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=int(os.getenv('PORT', 5001)), debug=False)
