document.addEventListener('DOMContentLoaded', () => {
    // --- UI Elements ---
    const loginPanel = document.getElementById('loginPanel');
    const signupPanel = document.getElementById('signupPanel');
    
    const showSignupBtn = document.getElementById('showSignupBtn');
    const showLoginBtn = document.getElementById('showLoginBtn');
    
    // Forms
    const loginForm = document.getElementById('loginForm');
    const signupForm = document.getElementById('signupForm');

    // Password Toggles
    const togglePasswords = document.querySelectorAll('.toggle-password');

    // Password Strength
    const signupPassword = document.getElementById('signupPassword');
    const strengthBar = document.querySelector('.password-strength');

    // --- Event Listeners: UI ---

    // Toggle Panels
    showSignupBtn.addEventListener('click', (e) => {
        e.preventDefault();
        loginPanel.classList.remove('active');
        signupPanel.classList.add('active');
    });

    showLoginBtn.addEventListener('click', (e) => {
        e.preventDefault();
        signupPanel.classList.remove('active');
        loginPanel.classList.add('active');
    });

    // Toggle Password Visibility
    togglePasswords.forEach(icon => {
        icon.addEventListener('click', function() {
            const input = this.previousElementSibling;
            if (input.type === 'password') {
                input.type = 'text';
                this.classList.remove('fa-eye-slash');
                this.classList.add('fa-eye');
            } else {
                input.type = 'password';
                this.classList.remove('fa-eye');
                this.classList.add('fa-eye-slash');
            }
        });
    });

    // Password Strength Meter
    signupPassword.addEventListener('input', function() {
        const val = this.value;
        if (val.length > 0) {
            strengthBar.style.display = 'block';
        } else {
            strengthBar.style.display = 'none';
        }
        
        strengthBar.classList.remove('strength-weak', 'strength-medium', 'strength-strong');
        
        // Simple strength calculation
        let strength = 0;
        if (val.length >= 8) strength += 1;
        if (val.match(/[a-z]+/)) strength += 1;
        if (val.match(/[A-Z]+/)) strength += 1;
        if (val.match(/[0-9]+/)) strength += 1;
        if (val.match(/[$@#&!]+/)) strength += 1;

        if (strength <= 2) {
            strengthBar.classList.add('strength-weak');
        } else if (strength <= 4) {
            strengthBar.classList.add('strength-medium');
        } else {
            strengthBar.classList.add('strength-strong');
        }
    });

    // --- Validation & Submission ---

    function showToast(message, type = 'success') {
        const container = document.getElementById('toastContainer');
        const toast = document.createElement('div');
        toast.className = `toast ${type}`;
        
        const iconClass = type === 'success' ? 'fa-circle-check' : 'fa-circle-exclamation';
        
        toast.innerHTML = `
            <i class="fa-solid ${iconClass} toast-icon"></i>
            <div class="toast-content">
                <p>${message}</p>
            </div>
        `;
        
        container.appendChild(toast);
        
        // Trigger animation
        setTimeout(() => toast.classList.add('show'), 10);
        
        // Remove after 3 seconds
        setTimeout(() => {
            toast.classList.remove('show');
            setTimeout(() => toast.remove(), 300);
        }, 3000);
    }

    loginForm.addEventListener('submit', (e) => {
        e.preventDefault();
        
        const email = document.getElementById('loginEmail').value;
        const password = document.getElementById('loginPassword').value;

        if (!email || !password) {
            showToast('Please fill in all fields', 'error');
            return;
        }

        // Check for admin credentials
        const safeEmail = email.trim().toLowerCase();
        if (safeEmail === 'admin@example.com' && password === 'admin@123') {
            window.location.href = '../admin/';
            return;
        } else {
            showToast('Successfully logged in! Redirecting...');
            setTimeout(() => {
                window.location.href = '../user/';
            }, 1000);
        }
        
        document.getElementById('loginPassword').value = '';
    });

    signupForm.addEventListener('submit', (e) => {
        e.preventDefault();
        
        const name = document.getElementById('signupName').value;
        const email = document.getElementById('signupEmail').value;
        const password = document.getElementById('signupPassword').value;

        if (password.length < 8) {
            showToast('Password must be at least 8 characters long', 'error');
            document.getElementById('signupPassword').classList.add('input-invalid');
            return;
        }
        document.getElementById('signupPassword').classList.remove('input-invalid');

        // Capture data and simulate DB insertion by storing it in localStorage
        const newUser = {
            id: Date.now(),
            name: name,
            email: email,
            role: 'User',
            status: 'active',
            joined: new Date().toLocaleDateString('en-US', { month: 'short', day: '2-digit', year: 'numeric' }),
            avatar: `https://ui-avatars.com/api/?name=${encodeURIComponent(name)}&background=random`
        };

        // Fetch existing users from localStorage or initialize empty array
        const storedUsers = JSON.parse(localStorage.getItem('registeredUsers')) || [];
        storedUsers.push(newUser);
        
        // Save back to localStorage
        localStorage.setItem('registeredUsers', JSON.stringify(storedUsers));

        showToast('Registration successful! Check Admin dashboard.');
        
        // Clear password and switch to login
        signupForm.reset();
        setTimeout(() => {
            signupPanel.classList.remove('active');
            loginPanel.classList.add('active');
        }, 1500);
    });
});
