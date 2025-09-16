import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.backends._backend_tk import NavigationToolbar2Tk
import re

class DataPlotterApp:
    """
    A self-contained Python application for selecting a data file (CSV/XLSX),
    editing a plotting script, and saving the resulting Matplotlib plot.
    """
    def __init__(self, root):
        self.root = root
        self.root.title("Data Plotter")
        self.root.geometry("1200x800")
        
        # --- Data members ---
        self.file_path = None
        self.df = None
        self.fig = None
        self.ax = None
        self.canvas = None
        self.toolbar = None
        self.canvas_frame = None
        self.target_size = (8, 6)  # Default target size for saving
        
        # Predefined figure sizes and themes
        self.figure_sizes = {
            "Small (6x4)": (6, 4),
            "Medium (8x6)": (8, 6),
            "Large (10x8)": (10, 8),
            "Wide (12x6)": (12, 6),
            "Square (8x8)": (8, 8),
            "Presentation (16x9)": (16, 9)
        }
        
        self.plot_themes = [
            "default", "classic", "ggplot", "seaborn-v0_8", "seaborn-v0_8-darkgrid",
            "seaborn-v0_8-whitegrid", "bmh", "dark_background", "fivethirtyeight",
            "grayscale", "seaborn-v0_8-bright", "seaborn-v0_8-colorblind",
            "seaborn-v0_8-dark", "seaborn-v0_8-muted", "seaborn-v0_8-pastel",
            "tableau-colorblind10"
        ]

        # --- Default plotting script ---
        self.default_script = (
            "# Welcome to the Data Plotter!\n"
            "# The data from your file is loaded into a pandas DataFrame called 'df'.\n"
            "# The matplotlib plot axes are available as 'ax'.\n\n"
            "# TIP: Try changing the Figure Size and Theme dropdowns above!\n"
            "# Different themes work better with different figure sizes.\n\n"
            "# --- Example Script ---\n"
            "# This script creates an enhanced plot of your data.\n\n"
            "if df is not None and not df.empty and len(df.columns) >= 2:\n"
            "    col1 = df.columns[0]\n"
            "    col2 = df.columns[1]\n"
            "    \n"
            "    # Create a line plot with markers\n"
            "    ax.plot(df[col1], df[col2], marker='o', linewidth=2.5, \n"
            "            markersize=8, label=f'{col2} vs {col1}', alpha=0.8)\n"
            "    \n"
            "    # Add a third column if available\n"
            "    if len(df.columns) >= 3:\n"
            "        col3 = df.columns[2]\n"
            "        ax.plot(df[col1], df[col3], marker='s', linewidth=2.5, \n"
            "                markersize=8, label=f'{col3} vs {col1}', alpha=0.8)\n"
            "    \n"
            "    # Customize the plot\n"
            "    ax.set_title(f'Enhanced Data Visualization\\n(Try different themes and sizes!)', \n"
            "                 fontsize=14, fontweight='bold')\n"
            "    ax.set_xlabel(f'Column: {col1}', fontsize=12)\n"
            "    ax.set_ylabel('Values', fontsize=12)\n"
            "    ax.legend(frameon=True, fancybox=True, shadow=True)\n"
            "    ax.grid(True, alpha=0.3, linestyle='--')\n"
            "    \n"
            "    # Add some styling that works well with themes\n"
            "    ax.tick_params(labelsize=10)\n"
            "else:\n"
            "    ax.text(0.5, 0.5, 'Please select a valid data file\\nand ensure it has at least two columns.',"
            " horizontalalignment='center', verticalalignment='center', fontsize=12)\n"
        )
        
        # --- UI Layout ---
        self._setup_ui()

    def _setup_ui(self):
        """Initializes and places all UI components."""
        # Main layout frames - make both frames equal height
        top_frame = tk.Frame(self.root)
        top_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        bottom_frame = tk.Frame(self.root)
        bottom_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # Create the three main panes
        self._create_data_pane(top_frame)
        self._create_script_pane(top_frame)
        self._create_output_pane(bottom_frame)

    def _create_data_pane(self, parent):
        """Creates the file selection pane."""
        data_pane = tk.LabelFrame(parent, text="1. Data Selection", padx=10, pady=10, width=300)
        data_pane.pack(side=tk.LEFT, fill=tk.Y, padx=5)
        data_pane.pack_propagate(False)  # Maintain fixed width

        select_button = tk.Button(data_pane, text="Select XLSX or CSV File", command=self.select_file)
        select_button.pack(pady=10)

        self.file_label = tk.Label(data_pane, text="No file selected", wraplength=280)
        self.file_label.pack(pady=10)

        generate_button = tk.Button(data_pane, text="Generate Plot", command=self.generate_plot, bg="#c8e6c9", font=("Arial", 10, "bold"))
        generate_button.pack(pady=20)
        
    def _create_script_pane(self, parent):
        """Creates the script editing pane."""
        script_pane = tk.LabelFrame(parent, text="2. Python Plotting Script", padx=10, pady=10)
        script_pane.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=5)
        
        # Create script editor with Python syntax highlighting
        self.script_editor = scrolledtext.ScrolledText(
            script_pane, 
            width=80,  # Increased width
            height=25,  # Increased height 
            wrap=tk.NONE,  # No word wrapping for code
            font=("Consolas", 10),  # Monospace font for coding
            bg="#f8f8f8",  # Light background
            fg="#000000",  # Black text
            insertbackground="#000000",  # Black cursor
            selectbackground="#316AC5",  # Blue selection
            selectforeground="white",
            tabs="    "  # 4-space tabs
        )
        self.script_editor.pack(fill=tk.BOTH, expand=True)
        self.script_editor.insert(tk.INSERT, self.default_script)
        
        # Add Python syntax highlighting
        self._setup_syntax_highlighting()
        
    def _setup_syntax_highlighting(self):
        """Sets up basic Python syntax highlighting for the script editor."""
        # Define color schemes for different syntax elements
        self.script_editor.tag_configure("keyword", foreground="#0000FF", font=("Consolas", 10, "bold"))
        self.script_editor.tag_configure("string", foreground="#008000")
        self.script_editor.tag_configure("comment", foreground="#808080", font=("Consolas", 10, "italic"))
        self.script_editor.tag_configure("number", foreground="#FF8000")
        self.script_editor.tag_configure("function", foreground="#800080")
        self.script_editor.tag_configure("builtin", foreground="#0000AA")
        
        # Python keywords
        self.keywords = {
            'and', 'as', 'assert', 'break', 'class', 'continue', 'def', 'del', 
            'elif', 'else', 'except', 'exec', 'finally', 'for', 'from', 'global', 
            'if', 'import', 'in', 'is', 'lambda', 'not', 'or', 'pass', 'print', 
            'raise', 'return', 'try', 'while', 'with', 'yield', 'True', 'False', 'None'
        }
        
        # Python built-in functions
        self.builtins = {
            'abs', 'all', 'any', 'ascii', 'bin', 'bool', 'bytearray', 'bytes', 
            'callable', 'chr', 'classmethod', 'compile', 'complex', 'delattr', 
            'dict', 'dir', 'divmod', 'enumerate', 'eval', 'exec', 'filter', 
            'float', 'format', 'frozenset', 'getattr', 'globals', 'hasattr', 
            'hash', 'help', 'hex', 'id', 'input', 'int', 'isinstance', 
            'issubclass', 'iter', 'len', 'list', 'locals', 'map', 'max', 
            'memoryview', 'min', 'next', 'object', 'oct', 'open', 'ord', 
            'pow', 'property', 'range', 'repr', 'reversed', 'round', 'set', 
            'setattr', 'slice', 'sorted', 'staticmethod', 'str', 'sum', 'super', 
            'tuple', 'type', 'vars', 'zip'
        }
        
        # Bind events for real-time highlighting
        self.script_editor.bind('<KeyRelease>', self._on_text_change)
        self.script_editor.bind('<ButtonRelease>', self._on_text_change)
        
        # Initial highlighting
        self._highlight_syntax()
    
    def _on_text_change(self, event=None):
        """Called when text changes to update syntax highlighting."""
        # Debounce rapid changes
        if hasattr(self, '_highlight_timer'):
            self.root.after_cancel(self._highlight_timer)
        self._highlight_timer = self.root.after(100, self._highlight_syntax)
    
    def _highlight_syntax(self):
        """Apply syntax highlighting to the script editor."""
        import re
        
        # Get all text
        content = self.script_editor.get("1.0", tk.END)
        
        # Clear existing tags
        for tag in ["keyword", "string", "comment", "number", "function", "builtin"]:
            self.script_editor.tag_remove(tag, "1.0", tk.END)
        
        # Highlight comments (lines starting with #)
        for match in re.finditer(r'#.*$', content, re.MULTILINE):
            start = f"1.0+{match.start()}c"
            end = f"1.0+{match.end()}c"
            self.script_editor.tag_add("comment", start, end)
        
        # Highlight strings (both single and double quotes)
        for match in re.finditer(r'(["\'])(?:(?=(\\?))\2.)*?\1', content):
            start = f"1.0+{match.start()}c"
            end = f"1.0+{match.end()}c"
            self.script_editor.tag_add("string", start, end)
        
        # Highlight numbers
        for match in re.finditer(r'\b\d+\.?\d*\b', content):
            start = f"1.0+{match.start()}c"
            end = f"1.0+{match.end()}c"
            self.script_editor.tag_add("number", start, end)
        
        # Highlight keywords
        for keyword in self.keywords:
            pattern = r'\b' + re.escape(keyword) + r'\b'
            for match in re.finditer(pattern, content):
                start = f"1.0+{match.start()}c"
                end = f"1.0+{match.end()}c"
                self.script_editor.tag_add("keyword", start, end)
        
        # Highlight built-in functions
        for builtin in self.builtins:
            pattern = r'\b' + re.escape(builtin) + r'\b'
            for match in re.finditer(pattern, content):
                start = f"1.0+{match.start()}c"
                end = f"1.0+{match.end()}c"
                self.script_editor.tag_add("builtin", start, end)
        
        # Highlight function definitions and calls
        for match in re.finditer(r'\b(\w+)\s*\(', content):
            start = f"1.0+{match.start(1)}c"
            end = f"1.0+{match.end(1)}c"
            self.script_editor.tag_add("function", start, end)

    def _create_output_pane(self, parent):
        """Creates the plot display pane."""
        output_pane = tk.LabelFrame(parent, text="3. Plot Output", padx=10, pady=10)
        output_pane.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Control frame for dropdowns
        control_frame = tk.Frame(output_pane)
        control_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 10))
        
        # Figure size dropdown
        size_label = tk.Label(control_frame, text="Figure Size:")
        size_label.pack(side=tk.LEFT, padx=(0, 5))
        
        self.size_var = tk.StringVar(value="Medium (8x6)")
        size_dropdown = ttk.Combobox(control_frame, textvariable=self.size_var, 
                                   values=list(self.figure_sizes.keys()), 
                                   state="readonly", width=15)
        size_dropdown.pack(side=tk.LEFT, padx=(0, 20))
        size_dropdown.bind("<<ComboboxSelected>>", self.on_settings_change)
        
        # Theme dropdown
        theme_label = tk.Label(control_frame, text="Theme:")
        theme_label.pack(side=tk.LEFT, padx=(0, 5))
        
        self.theme_var = tk.StringVar(value="default")
        theme_dropdown = ttk.Combobox(control_frame, textvariable=self.theme_var,
                                    values=self.plot_themes, 
                                    state="readonly", width=20)
        theme_dropdown.pack(side=tk.LEFT)
        theme_dropdown.bind("<<ComboboxSelected>>", self.on_settings_change)

        # Create canvas frame with fixed size
        self.canvas_frame = tk.Frame(output_pane, width=600, height=500, bg='white')
        self.canvas_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.canvas_frame.pack_propagate(False)  # Prevent frame from shrinking

        # Initialize with proper aspect ratio handling
        selected_size = self.figure_sizes[self.size_var.get()]
        aspect_ratio = selected_size[0] / selected_size[1]
        
        # Fixed frame dimensions (in pixels)
        frame_width = 600
        frame_height = 500
        frame_aspect = frame_width / frame_height
        
        # Calculate canvas size in pixels that maintains aspect ratio within the frame
        if aspect_ratio > frame_aspect:
            # Width-limited: use full frame width, adjust height
            canvas_width = frame_width
            canvas_height = int(frame_width / aspect_ratio)
        else:
            # Height-limited: use full frame height, adjust width
            canvas_height = frame_height
            canvas_width = int(frame_height * aspect_ratio)
        
        # Calculate figure size in inches (matplotlib DPI is typically 100)
        dpi = 100
        fig_width = canvas_width / dpi
        fig_height = canvas_height / dpi
        
        # Create initial figure
        self.fig, self.ax = plt.subplots(figsize=(fig_width, fig_height), dpi=dpi)
        self.target_size = selected_size
        
        self.canvas = FigureCanvasTkAgg(self.fig, master=self.canvas_frame)
        canvas_widget = self.canvas.get_tk_widget()
        canvas_widget.config(width=canvas_width, height=canvas_height)
        canvas_widget.pack(expand=True)  # Center it, but don't fill

        # Matplotlib navigation toolbar
        self.toolbar = NavigationToolbar2Tk(self.canvas, output_pane)
        self.toolbar.update()
        
        # Create the save pane
        self._create_save_pane(parent)
        
        # Initial plot draw
        self.generate_plot(is_initial_call=True)

    def _create_save_pane(self, parent):
        """Creates the save options pane."""
        save_pane = tk.LabelFrame(parent, text="4. Save Options", padx=10, pady=10)
        save_pane.pack(side=tk.RIGHT, fill=tk.Y, padx=5)
        
        # Title label
        title_label = tk.Label(save_pane, text="Export Figure", font=("Arial", 12, "bold"))
        title_label.pack(pady=(0, 15))
        
        # Format selection
        format_label = tk.Label(save_pane, text="Select Format:", font=("Arial", 10))
        format_label.pack(pady=(0, 5))
        
        # Format buttons with icons/styling
        save_png_button = tk.Button(
            save_pane, 
            text="📷 Save as PNG", 
            command=lambda: self.save_plot('png'),
            bg="#e3f2fd",
            font=("Arial", 10),
            width=15,
            relief=tk.RAISED,
            borderwidth=2
        )
        save_png_button.pack(pady=5)
        
        save_svg_button = tk.Button(
            save_pane, 
            text="🎨 Save as SVG", 
            command=lambda: self.save_plot('svg'),
            bg="#f3e5f5",
            font=("Arial", 10),
            width=15,
            relief=tk.RAISED,
            borderwidth=2
        )
        save_svg_button.pack(pady=5)
        
        # Additional format - PDF
        save_pdf_button = tk.Button(
            save_pane, 
            text="📄 Save as PDF", 
            command=lambda: self.save_plot('pdf'),
            bg="#fff3e0",
            font=("Arial", 10),
            width=15,
            relief=tk.RAISED,
            borderwidth=2
        )
        save_pdf_button.pack(pady=5)
        
        # Separator
        separator = tk.Frame(save_pane, height=2, bg="gray")
        separator.pack(fill=tk.X, pady=15)
        
        # Quality/DPI settings for raster formats
        quality_label = tk.Label(save_pane, text="PNG Quality (DPI):", font=("Arial", 9))
        quality_label.pack(pady=(0, 5))
        
        self.dpi_var = tk.StringVar(value="300")
        dpi_frame = tk.Frame(save_pane)
        dpi_frame.pack()
        
        dpi_options = ["150", "300", "600"]
        for dpi in dpi_options:
            rb = tk.Radiobutton(dpi_frame, text=dpi, variable=self.dpi_var, value=dpi, font=("Arial", 8))
            rb.pack(side=tk.LEFT, padx=2)
        
        # Status label for save operations
        self.save_status_label = tk.Label(save_pane, text="", font=("Arial", 8), fg="green")
        self.save_status_label.pack(pady=(15, 0))

    def select_file(self):
        """Opens a file dialog to select a data file."""
        filetypes = [
            ('Data files', '*.xlsx;*.csv'),
            ('Excel files', '*.xlsx'),
            ('CSV files', '*.csv'),
            ('All files', '*.*')
        ]
        path = filedialog.askopenfilename(title="Select a data file", filetypes=filetypes)
        if path:
            self.file_path = path
            self.file_label.config(text=f"Selected: {self.file_path.split('/')[-1]}")
            try:
                if self.file_path.endswith('.csv'):
                    self.df = pd.read_csv(self.file_path)
                elif self.file_path.endswith('.xlsx'):
                    self.df = pd.read_excel(self.file_path)
                else:
                    self.df = None
                messagebox.showinfo("Success", "Data loaded successfully!")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load file:\n{e}")
                self.df = None

    def on_settings_change(self, event=None):
        """Called when figure size or theme dropdown changes."""
        self.update_figure_settings()
        self.generate_plot()

    def update_figure_settings(self):
        """Updates the figure size and theme based on dropdown selections."""
        # Get selected size and theme
        selected_size_name = self.size_var.get()
        selected_theme = self.theme_var.get()
        selected_size = self.figure_sizes[selected_size_name]
        
        # Apply theme
        if selected_theme != "default":
            plt.style.use(selected_theme)
        else:
            plt.style.use('default')
        
        # Clear the old canvas and toolbar
        if self.canvas:
            self.canvas.get_tk_widget().destroy()
        if self.toolbar:
            self.toolbar.destroy()
        
        # Calculate aspect ratio from selected size for proper scaling
        aspect_ratio = selected_size[0] / selected_size[1]
        
        # Fixed frame dimensions (in pixels)
        frame_width = 600
        frame_height = 400
        frame_aspect = frame_width / frame_height
        
        # Calculate canvas size in pixels that maintains aspect ratio within the frame
        if aspect_ratio > frame_aspect:
            # Width-limited: use full frame width, adjust height
            canvas_width = frame_width
            canvas_height = int(frame_width / aspect_ratio)
        else:
            # Height-limited: use full frame height, adjust width
            canvas_height = frame_height
            canvas_width = int(frame_height * aspect_ratio)
        
        # Calculate figure size in inches (matplotlib DPI is typically 100)
        dpi = 100
        fig_width = canvas_width / dpi
        fig_height = canvas_height / dpi
        
        # Create new figure with calculated size
        self.fig, self.ax = plt.subplots(figsize=(fig_width, fig_height), dpi=dpi)
        
        # Store the actual target size for saving (not display size)
        self.target_size = selected_size
        
        # Create new canvas in the fixed frame
        self.canvas = FigureCanvasTkAgg(self.fig, master=self.canvas_frame)
        canvas_widget = self.canvas.get_tk_widget()
        
        # Configure canvas to maintain aspect ratio and center it
        canvas_widget.config(width=canvas_width, height=canvas_height)
        canvas_widget.pack(expand=True)  # Center it, but don't fill
        
        # Create new toolbar - attach to output pane, not canvas frame
        if self.canvas_frame and self.canvas_frame.master:
            output_pane = self.canvas_frame.master
            self.toolbar = NavigationToolbar2Tk(self.canvas, output_pane)
            self.toolbar.update()

    def generate_plot(self, is_initial_call=False):
        """Executes the user script to generate the plot."""
        if not is_initial_call and self.df is None:
            messagebox.showwarning("Warning", "Please select and load a data file first.")
            return
            
        script_content = self.script_editor.get("1.0", tk.END)
        
        # Clear the previous plot
        if self.ax:
            self.ax.clear()

        # Define the scope for exec
        local_scope = {
            'df': self.df,
            'ax': self.ax,
            'plt': plt
        }
        
        try:
            # Execute the user's script
            exec(script_content, {}, local_scope)
        except Exception as e:
            if self.ax:
                self.ax.text(0.5, 0.5, f"Error in script:\n{e}",
                           horizontalalignment='center', verticalalignment='center', color='red')
            messagebox.showerror("Script Error", f"An error occurred in your script:\n{e}")

        if self.fig:
            self.fig.tight_layout()
        if self.canvas:
            self.canvas.draw()

    def save_plot(self, file_format):
        """Saves the current plot to a file."""
        if not self.fig:
            messagebox.showwarning("Warning", "No plot to save. Please generate a plot first.")
            return

        # Get DPI setting for raster formats
        dpi = int(self.dpi_var.get()) if file_format in ['png', 'jpg', 'jpeg'] else None
        
        filetypes = [
            (f'{file_format.upper()} files', f'*.{file_format}'),
            ('All files', '*.*')
        ]
        
        path = filedialog.asksaveasfilename(
            defaultextension=f'.{file_format}',
            filetypes=filetypes,
            title=f"Save plot as {file_format.upper()}"
        )
        
        if path:
            try:
                # Create a new figure with the target size for saving
                if hasattr(self, 'target_size'):
                    save_fig, save_ax = plt.subplots(figsize=self.target_size)
                    
                    # Copy the current plot content to the save figure
                    # Get the script content and execute it on the save axes
                    script_content = self.script_editor.get("1.0", tk.END)
                    local_scope = {
                        'df': self.df,
                        'ax': save_ax,
                        'plt': plt
                    }
                    
                    try:
                        exec(script_content, {}, local_scope)
                        save_fig.tight_layout()
                        
                        # Save with appropriate settings
                        if dpi:
                            save_fig.savefig(path, dpi=dpi, bbox_inches='tight')
                        else:
                            save_fig.savefig(path, bbox_inches='tight')
                        
                        # Close the temporary figure
                        plt.close(save_fig)
                    except Exception as e:
                        plt.close(save_fig)
                        raise e
                else:
                    # Fallback to current figure if target_size not available
                    if dpi:
                        self.fig.savefig(path, dpi=dpi, bbox_inches='tight')
                    else:
                        self.fig.savefig(path, bbox_inches='tight')
                
                # Update status label
                filename = path.split('/')[-1].split('\\')[-1]  # Handle both Unix and Windows paths
                self.save_status_label.config(text=f"✓ Saved: {filename}", fg="green")
                
                # Clear status after 3 seconds
                self.root.after(3000, lambda: self.save_status_label.config(text=""))
                
                messagebox.showinfo("Success", f"Plot saved successfully to:\n{path}")
            except Exception as e:
                self.save_status_label.config(text="✗ Save failed", fg="red")
                messagebox.showerror("Error", f"Failed to save plot:\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = DataPlotterApp(root)
    root.mainloop()