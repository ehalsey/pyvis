import win32com.client

# Launch Visio application
visio = win32com.client.Dispatch("Visio.Application")
visio.Visible = False  # Run in background; set to True for debugging

# Create a new document based on the Basic Flowchart template
doc = visio.Documents.Add("C:\source\pyvis\BasicFlowchart.vst")

# Get the active page
page = doc.Pages.Item(1)

# Open the Basic Flowchart Shapes stencil
stencil = visio.Documents.Add("Basic Flowchart Shapes.vss")

# Define positions: centered at x=4.5, y starting from 11 and decreasing by 1.5 for each stage
x_pos = 4.5
y_start = 11.0
y_step = 1.5

# Add Start shape
start_shape = page.Drop(stencil.Masters("Start/End"), x_pos, y_start)
start_shape.Text = "Start: Referral to Payment"

# List of stages for process shapes
stages = [
    "Stage 1: Referral Intake\nInput: Referrals (faxes/emails)\nProcess: Manual entry into system\nOutput: Patient records updated",
    "Stage 2: Scheduling\nInput: Patient details\nProcess: Book appointments via calendar\nOutput: Booked appointments",
    "Stage 3: Patient-Provider Encounter\nInput: Scheduled appointment\nProcess: Clinical documentation, code selection\nOutput: Signed notes and charge slips",
    "Stage 4: Charge Flow to Billing\nInput: Signed charges\nProcess: Enter into billing queue\nOutput: Charges ready for scrubbing",
    "Stage 5: Claim Scrubbing and Transmission\nInput: Approved charges\nProcess: Check errors, submit claims\nOutput: Transmitted claims",
    "Stage 6: Claims Adjudication\nInput: Transmitted claims\nProcess: Payer review, EOB generation\nOutput: Payment decision",
    "Stage 7: Payment Posting\nInput: ERAs/Manual payments\nProcess: Post payments, update ledgers\nOutput: Updated patient ledgers",
    "Stage 8: Collections\nInput: Aged accounts\nProcess: Follow-up, appeals\nOutput: Resolved balances"
]

# Add process shapes for each stage
process_shapes = []
y_pos = y_start - y_step
for stage_text in stages:
    shape = page.Drop(stencil.Masters("Process"), x_pos, y_pos)
    shape.Text = stage_text
    process_shapes.append(shape)
    y_pos -= y_step

# Add End shape
end_shape = page.Drop(stencil.Masters("Start/End"), x_pos, y_pos)
end_shape.Text = "End: Payment Collected"

# Connect shapes with dynamic connectors
all_shapes = [start_shape] + process_shapes + [end_shape]

for i in range(len(all_shapes) - 1):
    connector = page.Drop(stencil.Masters("Dynamic connector"), 0, 0)
    # Glue connector begin to bottom of current shape
    connector.Cells("BeginX").GlueTo(all_shapes[i].Cells("Connections.X3"))  # X3 is typically bottom center for process shapes
    connector.Cells("BeginY").GlueTo(all_shapes[i].Cells("Connections.Y3"))
    # Glue connector end to top of next shape
    connector.Cells("EndX").GlueTo(all_shapes[i+1].Cells("Connections.X1"))  # X1 is top center
    connector.Cells("EndY").GlueTo(all_shapes[i+1].Cells("Connections.Y1"))

# Optional: Add a title at the top
title_shape = page.Drop(stencil.Masters("Process"), x_pos, y_start + 1.5)
title_shape.Text = "Charge Flow: From Referral to Payment"
title_shape.Cells("Width").Formula = "4 in"  # Widen for title

# Save the document
doc.SaveAs("medical_billing_flow.vsdx")

# Clean up
doc.Close()
visio.Quit()