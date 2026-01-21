import re
import json
import matplotlib.pyplot as plt
from agentic_ai.agentic_report_generation import call_claude_agent
from matplotlib.patches import FancyBboxPatch
import textwrap


def analyst_extract_plot_data(report_text):
    """
    Agentic Function: Asks the LLM to find placeholders and
    map them to the specific table data found in the report.
    """
    analyst_prompt = f"""
    You are a Data Analyst. Look at the report below and perform two tasks:
    1. Identify all [INSERT_DISSOLUTION_PLOT:Batch=...] placeholders.
    2. Extract the 'Time' and 'Mean' dissolution data from the tables for those specific batches.

    Return ONLY a JSON object in this format:
    {{
      "0.125mg": {{"time": [0, 5, 15, 30, 45], "values": [0, 67, 88, 95, 96]}},
      ...
    }}

    REPORT TEXT:
    {report_text}
    """
    # Call your LLM agent
    response = call_claude_agent("You are a JSON data extractor.", [{"role": "user", "content": analyst_prompt}])
    clean_json = re.sub(r"```json|```", "", response).strip()
    return json.loads(clean_json)

def generate_professional_plots(data_json, output_dir):
    """
    Generates high-quality, labeled PNGs with X and Y axes.
    """
    plot_map = {}

    # Generate Individual Plots
    for strength, data in data_json.items():
        plt.figure(figsize=(6, 4))
        plt.plot(data["time"], data["values"], marker='o', color='blue', linewidth=2)

        # Professional Labeling
        plt.title(f"Dissolution Profile: {strength}", fontsize=12, fontweight='bold')
        plt.xlabel("Time (minutes)", fontsize=10)
        plt.ylabel("% Dissolved", fontsize=10)
        plt.ylim(0, 105) # Standards for dissolution
        plt.grid(True, linestyle='--', alpha=0.7)

        file_path = f"{output_dir}/plot_{strength}.png"
        plt.savefig(file_path, dpi=300, bbox_inches='tight')
        plt.close()
        plot_map[strength] = file_path

    # Generate Comparison Plot
    if len(data_json) > 1:
        plt.figure(figsize=(8, 5))
        for strength, data in data_json.items():
            plt.plot(data["time"], data["values"], marker='s', label=f"Strength: {strength}")

        plt.title("Comparative Dissolution Profiles", fontsize=14, fontweight='bold')
        plt.xlabel("Time (minutes)")
        plt.ylabel("% Dissolved")
        plt.legend(loc='lower right')
        plt.grid(True, linestyle='--', alpha=0.6)

        comp_path = f"{output_dir}/plot_comparison.png"
        plt.savefig(comp_path, dpi=300, bbox_inches='tight')
        plt.close()
        plot_map["All_Batches"] = comp_path

    return plot_map


def create_manufacturing_flowchart(flow_data, output_path, title="Manufacturing Process Flow"):

    n_steps = len(flow_data)

    # REDUCED: Changed multiplier from 2.0 to 1.2 to shorten overall figure
    fig_height = 2 + (n_steps * 1.2)

    fig_width_in = 7.5
    fig, ax = plt.subplots(figsize=(fig_width_in, fig_height), dpi=450)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, fig_height * 2)
    ax.axis('off')

    # Title
    ax.text(5, fig_height * 2 - 0.5, title, fontsize=14, fontweight='bold', ha='center', va='top')

    # Column Layout
    col_positions = {'step': 0.5, 'description': 3.5}
    col_widths = {'step': 2.5, 'description': 6.0}

    header_y = fig_height * 2 - 1.5
    header_height = 0.8
    headers = {'step': 'Process step', 'description': 'Process description\n↓'}

    # Header Row
    for col_name, x_pos in col_positions.items():
        header_box = FancyBboxPatch((x_pos, header_y - header_height), col_widths[col_name], header_height,
            boxstyle="round,pad=0.02", edgecolor='black', facecolor='#D3D3D3', linewidth=1.5)
        ax.add_patch(header_box)
        ax.text(x_pos + col_widths[col_name] / 2, header_y - header_height / 2, headers[col_name],
                fontsize=10, fontweight='bold', ha='center', va='center')

    # --- KEY CHANGES START HERE ---

    # REDUCED: row_height from 3.2 to 1.8 (makes blocks thinner and closer)
    row_height = 1.8
    current_y = header_y - header_height - 0.3 # Reduced padding from header

    for idx, step_data in enumerate(flow_data):
        row_y = current_y - (idx * row_height)

        # REDUCED: height calculation (row_height - 0.5) to make boxes look proportional
        box_h = row_height - 0.5

        # Left Column: Process Step Box
        step_box = FancyBboxPatch((col_positions['step'], row_y - box_h),
            col_widths['step'], box_h, boxstyle="round,pad=0.02", edgecolor='black', facecolor='white')
        ax.add_patch(step_box)

        wrapped_step = '\n'.join(textwrap.wrap(step_data.get('step', '').upper(), width=15))
        ax.text(col_positions['step'] + col_widths['step'] / 2, row_y - box_h / 2,
                wrapped_step, fontsize=9, fontweight='bold', ha='center', va='center')

        # Right Column: Process Description Box
        desc_box = FancyBboxPatch((col_positions['description'], row_y - box_h),
            col_widths['description'], box_h, boxstyle="round,pad=0.02", edgecolor='black', facecolor='white')
        ax.add_patch(desc_box)

        description = step_data.get('desc', step_data.get('description', 'N/A'))
        wrapped_desc = '\n'.join(textwrap.wrap(description, width=50))

        ax.text(col_positions['description'] + col_widths['description'] / 2, row_y - box_h / 2,
                wrapped_desc, fontsize=8.5, ha='center', va='center')

        # Flow Arrow: Positioned specifically between the slimmer boxes
        if idx < n_steps - 1:
            arrow_start_y = row_y - box_h
            ax.annotate('', xy=(col_positions['description'] + col_widths['description'] / 2, arrow_start_y - 0.4),
                xytext=(col_positions['description'] + col_widths['description'] / 2, arrow_start_y),
                arrowprops=dict(arrowstyle='->', lw=1.5, color='black'))

    # --- KEY CHANGES END HERE ---

    plt.savefig(output_path, dpi=300, bbox_inches='tight', facecolor='white')
    plt.close()
    return output_path